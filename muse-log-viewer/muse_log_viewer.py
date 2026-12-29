#!/usr/bin/env python3
"""Muse log viewer v0.1.0

ダウンロードした Muse のチャットログ (エクスポート zip 内の manifest.json) を
ブログ風の時系列で表示し、検索、チャット選択表示、メッセージの移動と
マージができるローカル Web UI。標準ライブラリのみで動く。
待ち受けは 127.0.0.1 のみ。元のエクスポートファイルは書き換えない。
"""
import argparse
import hashlib
import html
import json
import logging
import mimetypes
import os
import re
import sqlite3
import sys
import threading
import time
import uuid
import webbrowser
import zipfile
from datetime import datetime, timedelta, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

VERSION = "0.1.0"
APP_NAME = "Muse log viewer"
DEFAULT_PORT = 39189
MAIN_CHAT_ID = "main"
JST = timezone(timedelta(hours=9), "JST")
PALETTE = [
    "#2563eb", "#dc2626", "#059669", "#d97706", "#7c3aed", "#db2777",
    "#0891b2", "#65a30d", "#ea580c", "#4f46e5", "#0d9488", "#b45309",
    "#be185d", "#1d4ed8", "#15803d", "#9333ea",
]
WIDGET_RE = re.compile(r"\[\[hatch_widget:[^\]]+\]\]")

log = logging.getLogger("muse_log_viewer")


def setup_logging(data_dir):
    data_dir.mkdir(parents=True, exist_ok=True)
    log.setLevel(logging.INFO)
    log.handlers.clear()
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    fh = logging.FileHandler(data_dir / "app.log", encoding="utf-8")
    fh.setFormatter(fmt)
    log.addHandler(fh)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    log.addHandler(sh)


def parse_time(value):
    """ISO8601 文字列を aware datetime にする。失敗したら None。"""
    if not value or not isinstance(value, str):
        return None
    text = value.strip()
    if text.endswith("Z"):
        text = text[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(text)
    except ValueError:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt


def fmt_jst(ts, with_date=True):
    dt = datetime.fromtimestamp(ts, JST)
    if with_date:
        return dt.strftime("%Y-%m-%d %H:%M")
    return dt.strftime("%H:%M")


def safe_attachment_name(bundled_path):
    base = Path(bundled_path.replace("\\", "/")).name
    base = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", base).strip() or "file"
    digest = hashlib.sha1(bundled_path.encode("utf-8")).hexdigest()[:12]
    return digest + "-" + base


def is_safe_zip_path(name):
    p = name.replace("\\", "/")
    if p.startswith("/") or re.match(r"^[A-Za-z]:", p):
        return False
    parts = [x for x in p.split("/") if x not in ("", ".")]
    return ".." not in parts


class Store:
    def __init__(self, data_dir, app_dir=None):
        self.data_dir = Path(data_dir)
        self.app_dir = Path(app_dir) if app_dir else Path(__file__).resolve().parent
        self.data_dir.mkdir(parents=True, exist_ok=True)
        (self.data_dir / "attachments").mkdir(exist_ok=True)
        self.db_path = self.data_dir / "muse-log-viewer.sqlite3"
        self.lock = threading.RLock()
        self.conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self._init_schema()
        self._auto_import_mapping()

    def close(self):
        with self.lock:
            self.conn.close()

    def _init_schema(self):
        with self.lock, self.conn:
            self.conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS chats (
                    id TEXT PRIMARY KEY,
                    name TEXT NOT NULL,
                    kind TEXT NOT NULL DEFAULT 'side',
                    color TEXT NOT NULL DEFAULT '#2563eb',
                    visible INTEGER NOT NULL DEFAULT 1,
                    sort_order INTEGER NOT NULL DEFAULT 0
                );
                CREATE TABLE IF NOT EXISTS messages (
                    turn_id TEXT PRIMARY KEY,
                    role TEXT NOT NULL,
                    content TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    created_ts REAL NOT NULL,
                    chat_id TEXT NOT NULL,
                    original_chat_id TEXT NOT NULL,
                    manually_moved INTEGER NOT NULL DEFAULT 0,
                    channels TEXT NOT NULL DEFAULT ''
                );
                CREATE INDEX IF NOT EXISTS idx_messages_ts ON messages(created_ts);
                CREATE INDEX IF NOT EXISTS idx_messages_chat_ts ON messages(chat_id, created_ts);
                CREATE TABLE IF NOT EXISTS resources (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    turn_id TEXT NOT NULL,
                    kind TEXT NOT NULL DEFAULT '',
                    uri TEXT NOT NULL DEFAULT '',
                    label TEXT NOT NULL DEFAULT '',
                    mime_type TEXT NOT NULL DEFAULT '',
                    bundled_path TEXT NOT NULL DEFAULT '',
                    local_path TEXT NOT NULL DEFAULT '',
                    size_bytes INTEGER,
                    UNIQUE(turn_id, kind, uri, bundled_path)
                );
                CREATE TABLE IF NOT EXISTS mapping_assignments (
                    turn_id TEXT PRIMARY KEY,
                    chat_id TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS moves (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    created_at TEXT NOT NULL,
                    description TEXT NOT NULL,
                    undone INTEGER NOT NULL DEFAULT 0
                );
                CREATE TABLE IF NOT EXISTS move_items (
                    move_id INTEGER NOT NULL,
                    turn_id TEXT NOT NULL,
                    from_chat_id TEXT NOT NULL,
                    to_chat_id TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );
                """
            )
            self.conn.execute(
                "INSERT OR IGNORE INTO chats(id, name, kind, color, visible, sort_order)"
                " VALUES (?, ?, 'main', ?, 1, 0)",
                (MAIN_CHAT_ID, "メインチャット", PALETTE[0]),
            )

    # --- settings ---
    def get_setting(self, key, default=""):
        with self.lock:
            row = self.conn.execute(
                "SELECT value FROM settings WHERE key=?", (key,)
            ).fetchone()
        return row["value"] if row else default

    def set_setting(self, key, value):
        with self.lock, self.conn:
            self.conn.execute(
                "INSERT INTO settings(key, value) VALUES(?, ?)"
                " ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (key, value),
            )

    # --- chats ---
    def list_chats(self):
        with self.lock:
            rows = self.conn.execute(
                """
                SELECT c.*, COUNT(m.turn_id) AS n,
                       MIN(m.created_ts) AS min_ts, MAX(m.created_ts) AS max_ts
                FROM chats c LEFT JOIN messages m ON m.chat_id = c.id
                GROUP BY c.id
                ORDER BY c.sort_order, c.name
                """
            ).fetchall()
        return [dict(r) for r in rows]

    def ensure_chat(self, chat_id, name, kind="side"):
        with self.lock:
            row = self.conn.execute(
                "SELECT * FROM chats WHERE id=?", (chat_id,)
            ).fetchone()
            if row:
                return dict(row)
            count = self.conn.execute("SELECT COUNT(*) AS n FROM chats").fetchone()["n"]
            color = PALETTE[count % len(PALETTE)]
            with self.conn:
                self.conn.execute(
                    "INSERT INTO chats(id, name, kind, color, visible, sort_order)"
                    " VALUES (?, ?, ?, ?, 1, ?)",
                    (chat_id, name or chat_id, kind, color, count),
                )
            return dict(
                self.conn.execute("SELECT * FROM chats WHERE id=?", (chat_id,)).fetchone()
            )

    def create_chat(self, name):
        chat_id = "chat-" + uuid.uuid4().hex[:16]
        return self.ensure_chat(chat_id, name, "side")

    def set_visibility(self, visible_ids):
        with self.lock, self.conn:
            self.conn.execute("UPDATE chats SET visible=0")
            for cid in visible_ids:
                self.conn.execute("UPDATE chats SET visible=1 WHERE id=?", (cid,))

    def update_chat(self, chat_id, name, color):
        if not re.fullmatch(r"#[0-9a-fA-F]{6}", color or ""):
            color = PALETTE[0]
        with self.lock, self.conn:
            if name:
                self.conn.execute(
                    "UPDATE chats SET name=?, color=? WHERE id=?", (name, color, chat_id)
                )
            else:
                self.conn.execute(
                    "UPDATE chats SET color=? WHERE id=?", (color, chat_id)
                )

    # --- import ---
    def _auto_import_mapping(self):
        path = self.app_dir / "chat-mapping.json"
        if not path.is_file():
            return
        try:
            raw = path.read_bytes()
            digest = hashlib.sha256(raw).hexdigest()
            if self.get_setting("auto_mapping_sha256") == digest:
                return
            data = json.loads(raw.decode("utf-8-sig"))
            result = self.import_mapping_data(data)
            self.set_setting("auto_mapping_sha256", digest)
            log.info("対応表を自動で読み込みました: %s", result)
        except Exception:
            log.exception("対応表の自動読み込みに失敗しました: %s", path)

    def import_mapping_data(self, data):
        if not isinstance(data, dict):
            raise ValueError("対応表の形式が違います")
        chats = data.get("chats") or []
        assignments = data.get("assignments") or {}
        if not isinstance(assignments, dict):
            raise ValueError("対応表の assignments が違います")
        created = 0
        for entry in chats:
            if not isinstance(entry, dict):
                continue
            cid = entry.get("chat_id") or entry.get("id")
            if not cid:
                continue
            if cid == MAIN_CHAT_ID or entry.get("kind") == "main":
                # 対応表側のメインチャット識別子は道具側の main へ寄せる
                self._remember_main_alias(cid)
                continue
            before = self.conn.execute(
                "SELECT COUNT(*) AS n FROM chats WHERE id=?", (cid,)
            ).fetchone()["n"]
            self.ensure_chat(cid, entry.get("title") or entry.get("name") or cid,
                             entry.get("kind") or "side")
            if not before:
                created += 1
        applied = 0
        skipped_manual = 0
        stored = 0
        with self.lock, self.conn:
            for turn_id, cid in assignments.items():
                target = self._resolve_chat_alias(cid)
                if target != MAIN_CHAT_ID:
                    exists = self.conn.execute(
                        "SELECT 1 FROM chats WHERE id=?", (target,)
                    ).fetchone()
                    if not exists:
                        continue
                self.conn.execute(
                    "INSERT INTO mapping_assignments(turn_id, chat_id) VALUES(?, ?)"
                    " ON CONFLICT(turn_id) DO UPDATE SET chat_id=excluded.chat_id",
                    (turn_id, target),
                )
                stored += 1
                row = self.conn.execute(
                    "SELECT chat_id, manually_moved FROM messages WHERE turn_id=?",
                    (turn_id,),
                ).fetchone()
                if row is None:
                    continue
                if row["manually_moved"]:
                    skipped_manual += 1
                    continue
                if row["chat_id"] != target:
                    self.conn.execute(
                        "UPDATE messages SET chat_id=?, original_chat_id=?"
                        " WHERE turn_id=?",
                        (target, target, turn_id),
                    )
                    applied += 1
        return {"chats_created": created, "stored": stored,
                "applied": applied, "skipped_manual": skipped_manual}

    def _remember_main_alias(self, cid):
        aliases = set(filter(None, self.get_setting("main_aliases").split(",")))
        aliases.add(cid)
        self.set_setting("main_aliases", ",".join(sorted(aliases)))

    def _resolve_chat_alias(self, cid):
        aliases = set(filter(None, self.get_setting("main_aliases").split(",")))
        if cid in aliases:
            return MAIN_CHAT_ID
        return cid

    def import_manifest_data(self, data, zip_file=None, ignored_files=0):
        if not isinstance(data, dict) or not isinstance(data.get("turns"), list):
            raise ValueError("manifest.json の形式が違います (turns がありません)")
        result = {"new": 0, "duplicate": 0, "unreadable": 0,
                  "ignored_files": ignored_files, "attachments": 0,
                  "attachment_missing": 0, "total_turns": len(data["turns"])}
        zip_names = set(zip_file.namelist()) if zip_file is not None else set()
        with self.lock:
            for turn in data["turns"]:
                if not isinstance(turn, dict):
                    result["unreadable"] += 1
                    continue
                turn_id = turn.get("turn_id")
                role = turn.get("role")
                content = turn.get("content")
                dt = parse_time(turn.get("created_at"))
                if not turn_id or role not in ("user", "assistant") \
                        or not isinstance(content, str) or dt is None:
                    result["unreadable"] += 1
                    continue
                exists = self.conn.execute(
                    "SELECT 1 FROM messages WHERE turn_id=?", (turn_id,)
                ).fetchone()
                if exists:
                    result["duplicate"] += 1
                else:
                    chat_id = MAIN_CHAT_ID
                    mapped = self.conn.execute(
                        "SELECT chat_id FROM mapping_assignments WHERE turn_id=?",
                        (turn_id,),
                    ).fetchone()
                    if mapped:
                        chat_id = mapped["chat_id"]
                    channels = turn.get("channels")
                    with self.conn:
                        self.conn.execute(
                            "INSERT INTO messages(turn_id, role, content, created_at,"
                            " created_ts, chat_id, original_chat_id, manually_moved,"
                            " channels) VALUES (?, ?, ?, ?, ?, ?, ?, 0, ?)",
                            (turn_id, role, content, turn.get("created_at"),
                             dt.timestamp(), chat_id, chat_id,
                             json.dumps(channels, ensure_ascii=False)
                             if channels is not None else ""),
                        )
                    result["new"] += 1
                resources = turn.get("resources")
                if isinstance(resources, list):
                    for res in resources:
                        if not isinstance(res, dict):
                            result["unreadable"] += 1
                            continue
                        self._import_resource(turn_id, res, zip_file, zip_names, result)
        log.info("取り込み結果: %s", result)
        return result

    def _import_resource(self, turn_id, res, zip_file, zip_names, result):
        kind = res.get("kind") or ""
        uri = res.get("uri") or ""
        label = res.get("label") or ""
        mime = res.get("mime_type") or ""
        bundled = res.get("bundled_file_path") or ""
        size = res.get("size_bytes")
        try:
            size = int(size) if size is not None else None
        except (TypeError, ValueError):
            size = None
        local_path = ""
        if bundled and zip_file is not None:
            if bundled in zip_names and is_safe_zip_path(bundled):
                dest_name = safe_attachment_name(bundled)
                dest = self.data_dir / "attachments" / dest_name
                if not dest.exists():
                    try:
                        with zip_file.open(bundled) as src, open(dest, "wb") as out:
                            while True:
                                chunk = src.read(1024 * 256)
                                if not chunk:
                                    break
                                out.write(chunk)
                        result["attachments"] += 1
                    except Exception:
                        log.exception("添付の展開に失敗しました: %s", bundled)
                        result["attachment_missing"] += 1
                if dest.exists():
                    local_path = dest_name
            else:
                result["attachment_missing"] += 1
        with self.conn:
            self.conn.execute(
                "INSERT OR IGNORE INTO resources(turn_id, kind, uri, label,"
                " mime_type, bundled_path, local_path, size_bytes)"
                " VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (turn_id, kind, uri, label, mime, bundled, local_path, size),
            )
            if local_path:
                self.conn.execute(
                    "UPDATE resources SET local_path=? WHERE turn_id=? AND kind=?"
                    " AND uri=? AND bundled_path=? AND local_path=''",
                    (local_path, turn_id, kind, uri, bundled),
                )

    def import_zip_path(self, path):
        with zipfile.ZipFile(path) as zf:
            names = zf.namelist()
            manifest_names = [n for n in names
                              if n == "manifest.json" or n.endswith("/manifest.json")]
            if not manifest_names:
                raise ValueError("zip の中に manifest.json がありません")
            manifest_name = sorted(manifest_names, key=len)[0]
            data = json.loads(zf.read(manifest_name).decode("utf-8-sig"))
            # 添付として展開する分を除き、チャット以外は無視として数える
            bundled = set()
            for turn in data.get("turns", []):
                if isinstance(turn, dict):
                    for res in turn.get("resources") or []:
                        if isinstance(res, dict) and res.get("bundled_file_path"):
                            bundled.add(res["bundled_file_path"])
            ignored = sum(1 for n in names
                          if not n.endswith("/") and n != manifest_name
                          and n not in bundled)
            return self.import_manifest_data(data, zip_file=zf, ignored_files=ignored)

    def import_file_path(self, path):
        path = Path(path)
        if not path.is_file():
            raise ValueError("ファイルが見つかりません: " + str(path))
        if zipfile.is_zipfile(path):
            return self.import_zip_path(path)
        data = json.loads(path.read_bytes().decode("utf-8-sig"))
        if isinstance(data, dict) and "assignments" in data:
            return {"mapping": self.import_mapping_data(data)}
        return self.import_manifest_data(data)

    # --- move / undo ---
    def move_messages(self, turn_ids, dest_chat_id, description=None):
        turn_ids = list(dict.fromkeys(turn_ids))
        moved = []
        with self.lock:
            dest = self.conn.execute(
                "SELECT name FROM chats WHERE id=?", (dest_chat_id,)
            ).fetchone()
            if dest is None:
                raise ValueError("移動先のチャットがありません")
            rows = []
            for tid in turn_ids:
                row = self.conn.execute(
                    "SELECT turn_id, chat_id FROM messages WHERE turn_id=?", (tid,)
                ).fetchone()
                if row and row["chat_id"] != dest_chat_id:
                    rows.append(row)
            if not rows:
                return {"moved": 0, "move_id": None}
            desc = description or "%d件を「%s」へ移動" % (len(rows), dest["name"])
            with self.conn:
                cur = self.conn.execute(
                    "INSERT INTO moves(created_at, description) VALUES (?, ?)",
                    (datetime.now(JST).isoformat(), desc),
                )
                move_id = cur.lastrowid
                for row in rows:
                    self.conn.execute(
                        "INSERT INTO move_items(move_id, turn_id, from_chat_id,"
                        " to_chat_id) VALUES (?, ?, ?, ?)",
                        (move_id, row["turn_id"], row["chat_id"], dest_chat_id),
                    )
                    self.conn.execute(
                        "UPDATE messages SET chat_id=?, manually_moved=1"
                        " WHERE turn_id=?",
                        (dest_chat_id, row["turn_id"]),
                    )
                    moved.append(row["turn_id"])
        return {"moved": len(moved), "move_id": move_id}

    def restore_original(self, turn_ids):
        turn_ids = list(dict.fromkeys(turn_ids))
        with self.lock:
            rows = []
            for tid in turn_ids:
                row = self.conn.execute(
                    "SELECT turn_id, chat_id, original_chat_id FROM messages"
                    " WHERE turn_id=?", (tid,)
                ).fetchone()
                if row and row["chat_id"] != row["original_chat_id"]:
                    rows.append(row)
            if not rows:
                return {"moved": 0, "move_id": None}
            with self.conn:
                cur = self.conn.execute(
                    "INSERT INTO moves(created_at, description) VALUES (?, ?)",
                    (datetime.now(JST).isoformat(),
                     "%d件を元のチャットへ戻す" % len(rows)),
                )
                move_id = cur.lastrowid
                for row in rows:
                    self.conn.execute(
                        "INSERT INTO move_items(move_id, turn_id, from_chat_id,"
                        " to_chat_id) VALUES (?, ?, ?, ?)",
                        (move_id, row["turn_id"], row["chat_id"],
                         row["original_chat_id"]),
                    )
                    self.conn.execute(
                        "UPDATE messages SET chat_id=?, manually_moved=0"
                        " WHERE turn_id=?",
                        (row["original_chat_id"], row["turn_id"]),
                    )
        return {"moved": len(rows), "move_id": move_id}

    def undo_last_move(self):
        with self.lock:
            move = self.conn.execute(
                "SELECT * FROM moves WHERE undone=0 ORDER BY id DESC LIMIT 1"
            ).fetchone()
            if move is None:
                return {"undone": 0, "description": ""}
            items = self.conn.execute(
                "SELECT * FROM move_items WHERE move_id=?", (move["id"],)
            ).fetchall()
            with self.conn:
                for item in items:
                    row = self.conn.execute(
                        "SELECT original_chat_id FROM messages WHERE turn_id=?",
                        (item["turn_id"],),
                    ).fetchone()
                    manual = 0
                    if row and row["original_chat_id"] != item["from_chat_id"]:
                        manual = 1
                    self.conn.execute(
                        "UPDATE messages SET chat_id=?, manually_moved=?"
                        " WHERE turn_id=?",
                        (item["from_chat_id"], manual, item["turn_id"]),
                    )
                self.conn.execute(
                    "UPDATE moves SET undone=1 WHERE id=?", (move["id"],)
                )
        return {"undone": len(items), "description": move["description"]}

    def list_moves(self, limit=10):
        with self.lock:
            rows = self.conn.execute(
                "SELECT * FROM moves ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
        return [dict(r) for r in rows]

    # --- query ---
    def _attach_resources(self, messages):
        if not messages:
            return messages
        ids = [m["turn_id"] for m in messages]
        by_turn = {}
        with self.lock:
            for i in range(0, len(ids), 500):
                part = ids[i:i + 500]
                marks = ",".join("?" * len(part))
                rows = self.conn.execute(
                    "SELECT * FROM resources WHERE turn_id IN (%s) ORDER BY id" % marks,
                    part,
                ).fetchall()
                for r in rows:
                    by_turn.setdefault(r["turn_id"], []).append(dict(r))
        for m in messages:
            m["resources"] = by_turn.get(m["turn_id"], [])
        return messages

    def query_messages(self, chat_ids=None, order="desc", limit=200,
                       date_from=None, date_to=None):
        where = []
        params = []
        if chat_ids is not None:
            if not chat_ids:
                return [], 0
            where.append("m.chat_id IN (%s)" % ",".join("?" * len(chat_ids)))
            params.extend(chat_ids)
        if date_from is not None:
            where.append("m.created_ts >= ?")
            params.append(date_from)
        if date_to is not None:
            where.append("m.created_ts < ?")
            params.append(date_to)
        clause = ("WHERE " + " AND ".join(where)) if where else ""
        direction = "DESC" if order == "desc" else "ASC"
        with self.lock:
            total = self.conn.execute(
                "SELECT COUNT(*) AS n FROM messages m " + clause, params
            ).fetchone()["n"]
            rows = self.conn.execute(
                "SELECT m.*, c.name AS chat_name, c.color AS chat_color"
                " FROM messages m JOIN chats c ON c.id = m.chat_id "
                + clause
                + " ORDER BY m.created_ts %s, m.turn_id %s LIMIT ?"
                % (direction, direction),
                params + [limit],
            ).fetchall()
        return self._attach_resources([dict(r) for r in rows]), total

    def context_messages(self, turn_id, before=60, after=60):
        with self.lock:
            focus = self.conn.execute(
                "SELECT created_ts FROM messages WHERE turn_id=?", (turn_id,)
            ).fetchone()
            if focus is None:
                return []
            ts = focus["created_ts"]
            rows_before = self.conn.execute(
                "SELECT m.*, c.name AS chat_name, c.color AS chat_color"
                " FROM messages m JOIN chats c ON c.id = m.chat_id"
                " WHERE m.created_ts < ? OR (m.created_ts = ? AND m.turn_id < ?)"
                " ORDER BY m.created_ts DESC, m.turn_id DESC LIMIT ?",
                (ts, ts, turn_id, before),
            ).fetchall()
            rows_after = self.conn.execute(
                "SELECT m.*, c.name AS chat_name, c.color AS chat_color"
                " FROM messages m JOIN chats c ON c.id = m.chat_id"
                " WHERE m.created_ts > ? OR (m.created_ts = ? AND m.turn_id >= ?)"
                " ORDER BY m.created_ts ASC, m.turn_id ASC LIMIT ?",
                (ts, ts, turn_id, after + 1),
            ).fetchall()
        rows = list(reversed([dict(r) for r in rows_before])) \
            + [dict(r) for r in rows_after]
        return self._attach_resources(rows)

    def search_messages(self, query, role="", chat_ids=None,
                        date_from=None, date_to=None, limit=200):
        terms, excludes = parse_search_query(query)
        where = []
        params = []
        for term in terms:
            where.append("m.content LIKE ? ESCAPE '\\'")
            params.append("%" + escape_like(term) + "%")
        for term in excludes:
            where.append("m.content NOT LIKE ? ESCAPE '\\'")
            params.append("%" + escape_like(term) + "%")
        if role in ("user", "assistant"):
            where.append("m.role = ?")
            params.append(role)
        if chat_ids is not None:
            if not chat_ids:
                return [], 0, terms
            where.append("m.chat_id IN (%s)" % ",".join("?" * len(chat_ids)))
            params.extend(chat_ids)
        if date_from is not None:
            where.append("m.created_ts >= ?")
            params.append(date_from)
        if date_to is not None:
            where.append("m.created_ts < ?")
            params.append(date_to)
        clause = ("WHERE " + " AND ".join(where)) if where else ""
        with self.lock:
            total = self.conn.execute(
                "SELECT COUNT(*) AS n FROM messages m " + clause, params
            ).fetchone()["n"]
            rows = self.conn.execute(
                "SELECT m.*, c.name AS chat_name, c.color AS chat_color"
                " FROM messages m JOIN chats c ON c.id = m.chat_id "
                + clause
                + " ORDER BY m.created_ts DESC, m.turn_id DESC LIMIT ?",
                params + [limit],
            ).fetchall()
        return self._attach_resources([dict(r) for r in rows]), total, terms

    def month_counts(self, chat_ids):
        if not chat_ids:
            return []
        with self.lock:
            rows = self.conn.execute(
                "SELECT created_ts FROM messages WHERE chat_id IN (%s)"
                % ",".join("?" * len(chat_ids)),
                list(chat_ids),
            ).fetchall()
        counts = {}
        for r in rows:
            dt = datetime.fromtimestamp(r["created_ts"], JST)
            key = dt.strftime("%Y-%m")
            counts[key] = counts.get(key, 0) + 1
        return sorted(counts.items(), reverse=True)

    def stats(self):
        with self.lock:
            total = self.conn.execute(
                "SELECT COUNT(*) AS n FROM messages").fetchone()["n"]
            chats = self.conn.execute(
                "SELECT COUNT(*) AS n FROM chats").fetchone()["n"]
        return {"messages": total, "chats": chats}


def parse_search_query(query):
    terms = []
    excludes = []
    for token in (query or "").split():
        if token.startswith("-") and len(token) > 1:
            excludes.append(token[1:])
        elif token:
            terms.append(token)
    return terms, excludes


def escape_like(term):
    return term.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")


# --- Markdown の最小描画 ---
def _inline(text):
    # text はエスケープ済み
    codes = []

    def keep_code(m):
        codes.append("<code>" + m.group(1) + "</code>")
        return "\x00%d\x00" % (len(codes) - 1)

    text = re.sub(r"`([^`]+)`", keep_code, text)

    def link(m):
        label, url = m.group(1), m.group(2)
        if url.startswith(("http://", "https://", "mailto:")):
            return '<a href="%s" target="_blank" rel="noopener">%s</a>' % (url, label)
        return label

    text = re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)", link, text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", text)
    text = re.sub(
        r"(?<![\"=])(https?://[^\s<]+)",
        r'<a href="\1" target="_blank" rel="noopener">\1</a>', text)
    for i, code in enumerate(codes):
        text = text.replace("\x00%d\x00" % i, code)
    return text


def render_markdown(content):
    lines = content.split("\n")
    out = []
    in_code = False
    code_lines = []
    list_tag = None

    def close_list():
        nonlocal list_tag
        if list_tag:
            out.append("</%s>" % list_tag)
            list_tag = None

    for line in lines:
        stripped = line.strip()
        if stripped.startswith("```"):
            if in_code:
                out.append("<pre><code>%s</code></pre>"
                           % html.escape("\n".join(code_lines)))
                code_lines = []
                in_code = False
            else:
                close_list()
                in_code = True
            continue
        if in_code:
            code_lines.append(line)
            continue
        if not stripped:
            close_list()
            continue
        heading = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if heading:
            close_list()
            level = min(len(heading.group(1)) + 2, 6)
            out.append("<h%d>%s</h%d>"
                       % (level, _inline(html.escape(heading.group(2))), level))
            continue
        bullet = re.match(r"^[-*・]\s+(.*)$", stripped)
        numbered = re.match(r"^\d+[.)]\s+(.*)$", stripped)
        if bullet or numbered:
            tag = "ul" if bullet else "ol"
            if list_tag != tag:
                close_list()
                out.append("<%s>" % tag)
                list_tag = tag
            item = (bullet or numbered).group(1)
            out.append("<li>%s</li>" % _inline(html.escape(item)))
            continue
        close_list()
        if stripped.startswith(">"):
            out.append("<blockquote>%s</blockquote>"
                       % _inline(html.escape(stripped.lstrip("> "))))
        else:
            out.append("<p>%s</p>" % _inline(html.escape(line)))
    if in_code:
        out.append("<pre><code>%s</code></pre>"
                   % html.escape("\n".join(code_lines)))
    close_list()
    return "\n".join(out)


def highlight_html(rendered, terms):
    if not terms:
        return rendered
    pattern = re.compile(
        "(" + "|".join(re.escape(html.escape(t)) for t in terms if t) + ")",
        re.IGNORECASE)
    parts = re.split(r"(<[^>]+>)", rendered)
    for i, part in enumerate(parts):
        if part and not part.startswith("<"):
            parts[i] = pattern.sub(r"<mark>\1</mark>", part)
    return "".join(parts)


def render_message_body(content, terms=None):
    has_widget = bool(WIDGET_RE.search(content))
    text = WIDGET_RE.sub("", content).strip()
    if len(text) > 1200 or text.count("\n") > 24:
        preview = text[:600]
        body = highlight_html(render_markdown(preview), terms)
        body += ("<details><summary>長文の続きを開く</summary>%s</details>"
                 % highlight_html(render_markdown(text), terms))
    else:
        body = highlight_html(render_markdown(text), terms)
    if has_widget:
        body += '<div class="widget-note">選択肢カード</div>'
    return body


CSS = """
body{font-family:"Yu Gothic UI","Hiragino Sans",sans-serif;margin:0;background:#f6f7f9;color:#1f2430}
header{background:#1f2430;color:#fff;padding:10px 16px;display:flex;gap:16px;align-items:center;flex-wrap:wrap}
header h1{font-size:18px;margin:0}
header .status{font-size:13px;color:#cbd5e1}
header form{margin-left:auto}
.layout{display:flex;align-items:flex-start}
aside{width:300px;flex:0 0 300px;padding:12px;position:sticky;top:0;max-height:100vh;overflow:auto;box-sizing:border-box}
main{flex:1;padding:12px 20px 90px;min-width:0;box-sizing:border-box}
.panel{background:#fff;border:1px solid #dde1e8;border-radius:8px;padding:12px;margin-bottom:12px}
.panel h2{font-size:15px;margin:0 0 8px}
.chat-row{display:flex;gap:6px;align-items:flex-start;padding:5px 0;border-bottom:1px solid #eef0f4}
.chat-row .dot{width:14px;height:14px;border-radius:3px;margin-top:3px;flex:0 0 14px}
.chat-row .meta{font-size:12px;color:#667085}
.chat-row details{font-size:12px}
.day-head{display:flex;gap:12px;align-items:center;margin:22px 0 8px}
.day-head h2{font-size:17px;margin:0}
.msg{background:#fff;border:1px solid #dde1e8;border-left:5px solid #999;border-radius:8px;padding:10px 14px;margin:8px 0}
.msg.focus{outline:3px solid #f59e0b}
.msg-head{display:flex;gap:10px;align-items:center;font-size:13px;color:#475467;flex-wrap:wrap}
.msg-head .who{font-weight:700;color:#1f2430}
.msg-head .chat-name{font-weight:700}
.msg p{margin:6px 0;line-height:1.65;word-break:break-word}
.msg pre{background:#f1f3f6;padding:10px;overflow:auto;border-radius:6px}
.msg code{background:#f1f3f6;padding:1px 4px;border-radius:4px}
.msg pre code{background:none;padding:0}
.msg blockquote{border-left:3px solid #cbd5e1;margin:6px 0;padding-left:10px;color:#475467}
.msg img.att{max-width:480px;max-height:480px;display:block;margin:8px 0;border:1px solid #dde1e8;border-radius:6px}
mark{background:#fde68a;padding:0 1px}
.widget-note{display:inline-block;font-size:12px;color:#667085;border:1px solid #dde1e8;border-radius:999px;padding:2px 10px;margin-top:6px}
.refs{font-size:13px;margin-top:8px}
.refs li{margin:2px 0}
.move-bar{position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:2px solid #1f2430;padding:10px 16px;display:flex;gap:10px;align-items:center;flex-wrap:wrap;z-index:10}
.move-bar .count{font-weight:700}
button,input,select{font:inherit;padding:5px 8px}
button{cursor:pointer}
.flash{background:#ecfdf5;border:1px solid #6ee7b7;border-radius:8px;padding:10px 14px;margin:12px 0}
.error{background:#fef2f2;border:1px solid #fca5a5;border-radius:8px;padding:10px 14px;margin:12px 0}
.small{font-size:12px;color:#667085}
.months a{margin-right:8px;white-space:nowrap}
@media(max-width:800px){.layout{flex-direction:column}aside{width:auto;flex:none;position:static;max-height:none}}
"""

JS = """
let lastChecked=null;
function updateCount(){
  const n=document.querySelectorAll('input.sel:checked').length;
  document.getElementById('sel-count').textContent=n+'件選択中';
}
document.addEventListener('change',function(e){
  if(e.target.classList.contains('sel')){updateCount();}
});
document.addEventListener('click',function(e){
  const box=e.target;
  if(!box.classList || !box.classList.contains('sel'))return;
  const boxes=Array.from(document.querySelectorAll('input.sel'));
  if(e.shiftKey && lastChecked && lastChecked!==box){
    const a=boxes.indexOf(lastChecked), b=boxes.indexOf(box);
    const lo=Math.min(a,b), hi=Math.max(a,b);
    for(let i=lo;i<=hi;i++){boxes[i].checked=box.checked;}
  }
  lastChecked=box;
  updateCount();
});
function selectDay(date){
  document.querySelectorAll('input.sel[data-date="'+date+'"]').forEach(function(b){b.checked=true;});
  updateCount();
}
function selectAllShown(){
  document.querySelectorAll('input.sel').forEach(function(b){b.checked=true;});
  updateCount();
}
function toggleVisible(){
  const body=new URLSearchParams();
  document.querySelectorAll('input[name="visible"]:checked').forEach(function(b){body.append('visible',b.value);});
  fetch('/visibility',{method:'POST',body:body}).then(function(){location.reload();});
}
function clearSelection(){
  document.querySelectorAll('input.sel').forEach(function(b){b.checked=false;});
  updateCount();
}
"""


def esc(value):
    return html.escape(str(value), quote=True)


def render_resources(msg):
    images = []
    files = []
    refs = []
    for res in msg.get("resources", []):
        if res["kind"] == "image" and res["local_path"]:
            images.append(
                '<img class="att" src="/attachments/%d" alt="%s" loading="lazy">'
                % (res["id"], esc(res["label"])))
        elif res["kind"] == "file" and res["local_path"]:
            files.append(
                '<li><a href="/attachments/%d?download=1">ファイル: %s</a></li>'
                % (res["id"], esc(res["label"] or res["bundled_path"])))
        elif res["kind"] == "citation" and res["uri"].startswith(("http://", "https://")):
            refs.append(
                '<li><a href="%s" target="_blank" rel="noopener">%s</a></li>'
                % (esc(res["uri"]), esc(res["label"] or res["uri"])))
        elif res["bundled_path"] and not res["local_path"]:
            files.append("<li>添付は未展開です: %s</li>"
                         % esc(res["label"] or res["bundled_path"]))
    out = "".join(images)
    if files:
        out += '<ul class="refs">' + "".join(files) + "</ul>"
    if refs:
        out += ('<details class="refs"><summary>引用リンク %d件</summary><ul>%s</ul></details>'
                % (len(refs), "".join(refs)))
    return out


def render_messages(messages, terms=None, focus_id=None):
    out = []
    current_date = None
    for msg in messages:
        dt = datetime.fromtimestamp(msg["created_ts"], JST)
        date_key = dt.strftime("%Y-%m-%d")
        if date_key != current_date:
            current_date = date_key
            out.append(
                '<div class="day-head"><h2>%s</h2>'
                '<button type="button" onclick="selectDay(\'%s\')">この日をすべて選択</button></div>'
                % (esc(dt.strftime("%Y年%m月%d日")), date_key))
        who = "あなた" if msg["role"] == "user" else "Muse"
        focus_cls = " focus" if focus_id and msg["turn_id"] == focus_id else ""
        out.append(
            '<article class="msg%s" id="msg-%s" style="border-left-color:%s">'
            '<div class="msg-head">'
            '<label><input type="checkbox" class="sel" name="sel" value="%s" data-date="%s"> 選択</label>'
            '<span class="who">%s</span><span>%s</span>'
            '<span class="chat-name" style="color:%s">%s</span>'
            '<a class="small" href="/?focus=%s#msg-%s">前後を見る</a>'
            '</div><div class="body">%s</div>%s</article>'
            % (focus_cls, esc(msg["turn_id"]), esc(msg["chat_color"]),
               esc(msg["turn_id"]), date_key, who,
               esc(fmt_jst(msg["created_ts"])),
               esc(msg["chat_color"]), esc(msg["chat_name"]),
               quote(msg["turn_id"]), quote(msg["turn_id"]),
               render_message_body(msg["content"], terms),
               render_resources(msg)))
    return "\n".join(out)


def render_page(store, params, flash="", error=""):
    chats = store.list_chats()
    visible_ids = [c["id"] for c in chats if c["visible"]]
    stats = store.stats()
    order = params.get("order", ["desc"])[0]
    if order not in ("asc", "desc"):
        order = "desc"
    try:
        limit = max(10, min(int(params.get("limit", ["200"])[0]), 5000))
    except ValueError:
        limit = 200
    query = params.get("q", [""])[0].strip()
    focus_id = params.get("focus", [""])[0]
    month = params.get("month", [""])[0]

    terms = []
    heading = "時系列"
    if focus_id:
        messages = store.context_messages(focus_id)
        total = len(messages)
        heading = "選択したメッセージの前後"
    elif query or params.get("search", [""])[0]:
        role = params.get("role", [""])[0]
        scope = params.get("scope", ["visible"])[0]
        if scope == "all":
            scope_ids = None
        elif scope.startswith("chat:"):
            scope_ids = [scope[5:]]
        else:
            scope_ids = visible_ids
        date_from = date_param_to_ts(params.get("from", [""])[0])
        date_to = date_param_to_ts(params.get("to", [""])[0], end=True)
        messages, total, terms = store.search_messages(
            query, role=role, chat_ids=scope_ids,
            date_from=date_from, date_to=date_to, limit=limit)
        heading = "検索結果"
    else:
        date_from = date_to = None
        if re.fullmatch(r"\d{4}-\d{2}", month or ""):
            year, mon = int(month[:4]), int(month[5:7])
            start = datetime(year, mon, 1, tzinfo=JST)
            end = datetime(year + (mon == 12), mon % 12 + 1, 1, tzinfo=JST)
            date_from, date_to = start.timestamp(), end.timestamp()
            heading = "%d年%d月の時系列" % (year, mon)
        messages, total = store.query_messages(
            chat_ids=visible_ids, order=order, limit=limit,
            date_from=date_from, date_to=date_to)

    # 左側: チャット選択
    chat_rows = []
    for c in chats:
        period = ""
        if c["min_ts"]:
            period = "%s から %s" % (fmt_jst(c["min_ts"]), fmt_jst(c["max_ts"]))
        chat_rows.append(
            '<div class="chat-row">'
            '<input type="checkbox" name="visible" value="%s"%s onchange="toggleVisible()">'
            '<span class="dot" style="background:%s"></span>'
            '<div><div>%s</div><div class="meta">%d件 %s</div>'
            '<details><summary>名前と色を変更</summary>'
            '<form method="post" action="/chat-update">'
            '<input type="hidden" name="chat_id" value="%s">'
            '<input type="text" name="name" value="%s" size="18">'
            '<input type="color" name="color" value="%s">'
            '<button type="submit">保存</button></form></details>'
            '</div></div>'
            % (esc(c["id"]), " checked" if c["visible"] else "",
               esc(c["color"]), esc(c["name"]), c["n"], esc(period),
               esc(c["id"]), esc(c["name"]), esc(c["color"])))

    months = store.month_counts(visible_ids)
    month_links = " ".join(
        '<a href="/?month=%s&order=asc">%s (%d件)</a>' % (m, m, n)
        for m, n in months)

    dest_options = "".join(
        '<option value="%s">%s</option>' % (esc(c["id"]), esc(c["name"]))
        for c in chats)
    scope_options = ('<option value="visible">表示中のチャット</option>'
                     '<option value="all">全チャット</option>'
                     + "".join('<option value="chat:%s">%s</option>'
                               % (esc(c["id"]), esc(c["name"])) for c in chats))

    moves = store.list_moves(5)
    move_rows = "".join(
        "<li>%s %s%s</li>" % (esc(m["created_at"][:16].replace("T", " ")),
                              esc(m["description"]),
                              " (取り消し済み)" if m["undone"] else "")
        for m in moves) or "<li>まだありません</li>"

    more_link = ""
    if not focus_id and total > len(messages):
        q = dict((k, v[0]) for k, v in params.items())
        q["limit"] = str(limit + 200)
        more_link = ('<p><a href="/?%s">もっと見る (全%d件中%d件を表示中)</a></p>'
                     % (esc("&".join("%s=%s" % (k, quote(v)) for k, v in q.items())),
                        total, len(messages)))

    flash_html = ('<div class="flash">%s</div>' % esc(flash)) if flash else ""
    error_html = ('<div class="error">%s</div>' % esc(error)) if error else ""
    empty_note = ""
    if stats["messages"] == 0:
        empty_note = ('<div class="panel"><h2>まだ取り込まれていません</h2>'
                      '<p>左側の取り込みから、エクスポートzipか manifest.json を指定してください。</p></div>')

    return """<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>%s v%s</title><style>%s</style></head><body>
<header><h1>%s</h1><span class="status">起動中 v%s / メッセージ %d件 / チャット %d件 / このPCの中だけで表示しています</span>
<form method="post" action="/exit" onsubmit="return confirm('終了しますか')"><button type="submit">終了</button></form></header>
<div class="layout">
<aside>
<div class="panel"><h2>表示するチャット</h2>
%s
<form method="post" action="/visibility-preset">
<button name="preset" value="all">すべて表示</button>
<button name="preset" value="none">すべて隠す</button>
<button name="preset" value="main">メインチャットだけ</button>
</form></div>
<div class="panel"><h2>検索</h2>
<form method="get" action="/">
<input type="hidden" name="search" value="1">
<p><input type="text" name="q" value="%s" placeholder="キーワード" style="width:92%%"></p>
<p class="small">空白で区切ると両方を含むものだけ出ます。マイナスを付けた語は除外します。例: honto セール -ガチャ</p>
<p><select name="scope">%s</select></p>
<p><select name="role"><option value="">発言者: 両方</option>
<option value="user">あなた</option><option value="assistant">Muse</option></select></p>
<p class="small">期間 <input type="date" name="from" value="%s"> から <input type="date" name="to" value="%s"> まで</p>
<button type="submit">検索する</button> <a href="/">時系列へ戻る</a>
</form></div>
<div class="panel"><h2>年月へ移動</h2><div class="months">%s</div></div>
<div class="panel"><h2>取り込み</h2>
<form method="post" action="/import-upload" enctype="multipart/form-data">
<p class="small">エクスポートzip、manifest.json、対応表 chat-mapping.json のどれでも指定できます。</p>
<input type="file" name="file"><br><button type="submit">ファイルを取り込む</button></form>
<form method="post" action="/import-path">
<p class="small">大きなzipは、PC上のパスを貼る方が速いです。</p>
<input type="text" name="path" placeholder="C:\\Users\\...\\export.zip" style="width:92%%"><br>
<button type="submit">パスのファイルを取り込む</button></form>
<p class="small">再取り込みでは重複を除き、新しい分だけ足します。移動済みの所属は保たれます。zip内のワークスペースファイルは無視し、件数を表示します。</p>
</div>
<div class="panel"><h2>移動の履歴</h2><ul>%s</ul>
<form method="post" action="/undo"><button type="submit">直前の移動を取り消す</button></form></div>
</aside>
<main>
%s%s%s
<h2>%s (%d件)</h2>
<p><a href="/?order=desc">新しい順</a> / <a href="/?order=asc">古い順</a>
<button type="button" onclick="selectAllShown()">表示中をすべて選択</button>
<button type="button" onclick="clearSelection()">選択を外す</button></p>
<form method="post" action="/move" id="move-form">
%s
%s
<div class="move-bar"><span class="count" id="sel-count">0件選択中</span>
<label>移動先 <select name="dest">%s</select></label>
<label>新しいサイドチャット名 <input type="text" name="new_name" placeholder="名前を入れると新規作成"></label>
<button type="submit" name="action" value="move">選択したメッセージを移動する</button>
<button type="submit" name="action" value="restore">元のチャットへ戻す</button>
<span class="small">Shiftを押しながらチェックすると範囲選択できます</span></div>
</form>
</main></div>
<script>%s</script>
</body></html>""" % (
        APP_NAME, VERSION, CSS, APP_NAME, VERSION,
        stats["messages"], stats["chats"],
        "\n".join(chat_rows),
        esc(query), scope_options,
        esc(params.get("from", [""])[0]), esc(params.get("to", [""])[0]),
        month_links or "まだありません",
        move_rows,
        flash_html, error_html, empty_note,
        esc(heading), total,
        render_messages(messages, terms, focus_id) or "<p>表示するメッセージがありません。</p>",
        more_link,
        dest_options,
        JS,
    )


def date_param_to_ts(value, end=False):
    if not value or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        return None
    dt = datetime.strptime(value, "%Y-%m-%d").replace(tzinfo=JST)
    if end:
        dt += timedelta(days=1)
    return dt.timestamp()


# --- HTTP サーバ ---
def import_result_message(result):
    if "mapping" in result:
        m = result["mapping"]
        return ("対応表を読み込みました。チャットを%d件作成、対応を%d件保存、"
                "振り分けを%d件適用、手で移動済みのため%d件はそのままにしました。"
                % (m["chats_created"], m["stored"], m["applied"],
                   m["skipped_manual"]))
    return ("取り込みが終わりました。新規%d件、重複%d件、読めなかったもの%d件、"
            "チャット以外として無視したファイル%d件、展開した添付%d件、"
            "見つからなかった添付%d件。"
            % (result["new"], result["duplicate"], result["unreadable"],
               result["ignored_files"], result["attachments"],
               result["attachment_missing"]))


class Handler(BaseHTTPRequestHandler):
    server_version = "MuseLogViewer/" + VERSION
    protocol_version = "HTTP/1.1"

    @property
    def store(self):
        return self.server.store

    def log_message(self, fmt, *args):
        log.info("%s %s", self.address_string(), fmt % args)

    def send_html(self, body, status=200):
        data = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def redirect(self, location):
        self.send_response(303)
        self.send_header("Location", location)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def read_form(self):
        length = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(length) if length else b""
        return parse_qs(raw.decode("utf-8", "replace"))

    def do_GET(self):
        parsed = urlparse(self.path)
        params = parse_qs(parsed.query)
        try:
            if parsed.path == "/":
                flash = params.get("msg", [""])[0]
                error = params.get("err", [""])[0]
                self.send_html(render_page(self.store, params, flash, error))
            elif parsed.path.startswith("/attachments/"):
                self.serve_attachment(parsed.path, params)
            elif parsed.path == "/health":
                self.send_html("ok %s v%s" % (APP_NAME, VERSION))
            else:
                self.send_html("<p>見つかりません。</p>", status=404)
        except Exception:
            log.exception("GET %s で失敗しました", self.path)
            self.send_html("<p>表示に失敗しました。data/app.log を確認してください。</p>",
                           status=500)

    def serve_attachment(self, path, params):
        m = re.fullmatch(r"/attachments/(\d+)", path)
        if not m:
            self.send_html("<p>見つかりません。</p>", status=404)
            return
        with self.store.lock:
            row = self.store.conn.execute(
                "SELECT * FROM resources WHERE id=?", (int(m.group(1)),)
            ).fetchone()
        if row is None or not row["local_path"]:
            self.send_html("<p>添付がありません。</p>", status=404)
            return
        attach_dir = (self.store.data_dir / "attachments").resolve()
        target = (attach_dir / row["local_path"]).resolve()
        if attach_dir not in target.parents or not target.is_file():
            self.send_html("<p>添付がありません。</p>", status=404)
            return
        data = target.read_bytes()
        mime = row["mime_type"] or mimetypes.guess_type(target.name)[0] \
            or "application/octet-stream"
        self.send_response(200)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(data)))
        if params.get("download"):
            filename = row["label"] or target.name
            self.send_header(
                "Content-Disposition",
                "attachment; filename*=UTF-8''" + quote(filename))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/visibility":
                form = self.read_form()
                self.store.set_visibility(form.get("visible", []))
                self.redirect("/")
            elif parsed.path == "/visibility-preset":
                form = self.read_form()
                preset = form.get("preset", [""])[0]
                chats = self.store.list_chats()
                if preset == "all":
                    self.store.set_visibility([c["id"] for c in chats])
                elif preset == "main":
                    self.store.set_visibility([MAIN_CHAT_ID])
                else:
                    self.store.set_visibility([])
                self.redirect("/")
            elif parsed.path == "/chat-update":
                form = self.read_form()
                self.store.update_chat(
                    form.get("chat_id", [""])[0],
                    form.get("name", [""])[0].strip(),
                    form.get("color", [""])[0])
                self.redirect("/?msg=" + quote("チャットの名前と色を保存しました。"))
            elif parsed.path == "/move":
                form = self.read_form()
                selected = form.get("sel", [])
                if not selected:
                    self.redirect("/?err=" + quote("メッセージが選択されていません。"))
                    return
                if form.get("action", [""])[0] == "restore":
                    result = self.store.restore_original(selected)
                    msg = "%d件を元のチャットへ戻しました。" % result["moved"]
                else:
                    new_name = form.get("new_name", [""])[0].strip()
                    if new_name:
                        dest = self.store.create_chat(new_name)["id"]
                    else:
                        dest = form.get("dest", [""])[0]
                    result = self.store.move_messages(selected, dest)
                    msg = "%d件を移動しました。" % result["moved"]
                self.redirect("/?msg=" + quote(msg))
            elif parsed.path == "/undo":
                self.read_form()
                result = self.store.undo_last_move()
                if result["undone"]:
                    msg = "取り消しました: %s" % result["description"]
                else:
                    msg = "取り消せる移動がありません。"
                self.redirect("/?msg=" + quote(msg))
            elif parsed.path == "/import-path":
                form = self.read_form()
                path = form.get("path", [""])[0].strip().strip('"')
                result = self.store.import_file_path(path)
                self.redirect("/?msg=" + quote(import_result_message(result)))
            elif parsed.path == "/import-upload":
                result = self.handle_upload()
                self.redirect("/?msg=" + quote(import_result_message(result)))
            elif parsed.path == "/exit":
                self.read_form()
                self.send_html("<p>終了しました。このタブは閉じてください。</p>")
                threading.Thread(target=self.server.shutdown, daemon=True).start()
            else:
                self.send_html("<p>見つかりません。</p>", status=404)
        except Exception as exc:
            log.exception("POST %s で失敗しました", self.path)
            self.redirect("/?err=" + quote("失敗しました: %s" % exc))

    def handle_upload(self):
        content_type = self.headers.get("Content-Type") or ""
        m = re.search(r"boundary=([^;]+)", content_type)
        if not m:
            raise ValueError("アップロードの形式が違います")
        boundary = m.group(1).strip().strip('"').encode()
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            raise ValueError("ファイルが指定されていません")
        tmp_dir = self.store.data_dir / "tmp"
        tmp_dir.mkdir(exist_ok=True)
        raw_path = tmp_dir / ("upload-" + uuid.uuid4().hex + ".raw")
        remaining = length
        with open(raw_path, "wb") as out:
            while remaining > 0:
                chunk = self.rfile.read(min(1024 * 256, remaining))
                if not chunk:
                    break
                out.write(chunk)
                remaining -= len(chunk)
        try:
            file_path = extract_multipart_file(raw_path, boundary, tmp_dir)
            if file_path is None:
                raise ValueError("ファイルが指定されていません")
            try:
                return self.store.import_file_path(file_path)
            finally:
                file_path.unlink(missing_ok=True)
        finally:
            raw_path.unlink(missing_ok=True)


def extract_multipart_file(raw_path, boundary, tmp_dir):
    """multipart 本体をファイル上で走査し、file 部だけを取り出す。"""
    data = raw_path.read_bytes() if raw_path.stat().st_size < 64 * 1024 * 1024 else None
    if data is None:
        # 大きい場合はメモリへ全部載せず、区切り位置だけを探す
        return _extract_multipart_large(raw_path, boundary, tmp_dir)
    delimiter = b"--" + boundary
    parts = data.split(delimiter)
    for part in parts:
        if b'name="file"' not in part:
            continue
        head, sep, body = part.partition(b"\r\n\r\n")
        if not sep:
            continue
        if body.endswith(b"\r\n"):
            body = body[:-2]
        if not body:
            return None
        name_m = re.search(rb'filename="([^"]*)"', head)
        suffix = Path(name_m.group(1).decode("utf-8", "replace")).suffix \
            if name_m else ""
        out = tmp_dir / ("import-" + uuid.uuid4().hex + suffix)
        out.write_bytes(body)
        return out
    return None


def _extract_multipart_large(raw_path, boundary, tmp_dir):
    delimiter = b"--" + boundary
    with open(raw_path, "rb") as f:
        head = f.read(1024 * 1024)
        idx = head.find(b'name="file"')
        if idx < 0:
            return None
        sep = head.find(b"\r\n\r\n", idx)
        if sep < 0:
            return None
        name_m = re.search(rb'filename="([^"]*)"', head[:sep])
        suffix = Path(name_m.group(1).decode("utf-8", "replace")).suffix \
            if name_m else ""
        start = sep + 4
        # 末尾の区切りを探す
        size = raw_path.stat().st_size
        tail_len = min(size, 1024 * 1024)
        f.seek(size - tail_len)
        tail = f.read()
        end_marker = b"\r\n" + delimiter
        end_rel = tail.rfind(end_marker)
        if end_rel < 0:
            return None
        end = size - tail_len + end_rel
        if end <= start:
            return None
        out = tmp_dir / ("import-" + uuid.uuid4().hex + suffix)
        f.seek(start)
        remaining = end - start
        with open(out, "wb") as dst:
            while remaining > 0:
                chunk = f.read(min(1024 * 256, remaining))
                if not chunk:
                    break
                dst.write(chunk)
                remaining -= len(chunk)
        return out


def make_server(store, port=DEFAULT_PORT):
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    server.store = store
    server.daemon_threads = True
    return server


def main(argv=None):
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("command", nargs="?", default="serve")
    parser.add_argument("--port", type=int,
                        default=int(os.environ.get("MLV_PORT", DEFAULT_PORT)))
    parser.add_argument("--data-dir",
                        default=os.environ.get("MLV_DATA_DIR", ""))
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args(argv)
    app_dir = Path(__file__).resolve().parent
    data_dir = Path(args.data_dir) if args.data_dir else app_dir / "data"
    setup_logging(data_dir)
    store = Store(data_dir, app_dir=app_dir)
    try:
        server = make_server(store, args.port)
    except OSError as exc:
        log.error("起動できませんでした。ポート %d が使用中かもしれません: %s",
                  args.port, exc)
        print("起動できませんでした。既に起動しているか、ポート %d が"
              "使用中かもしれません。" % args.port)
        return 1
    actual_port = server.server_address[1]
    url = "http://127.0.0.1:%d/" % actual_port
    stats = store.stats()
    log.info("%s v%s 起動中 %s メッセージ%d件 チャット%d件",
             APP_NAME, VERSION, url, stats["messages"], stats["chats"])
    print("%s v%s 起動中" % (APP_NAME, VERSION))
    print("ブラウザで開くアドレス: %s" % url)
    print("終了は画面の終了ボタンか、この画面で Ctrl+C です。")
    if not args.no_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        store.close()
        log.info("終了しました")
    return 0


if __name__ == "__main__":
    sys.exit(main())
