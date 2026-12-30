#!/usr/bin/env python3
"""Muse log viewer v0.2.0

ダウンロードした Muse のチャットログ (エクスポート zip 内の manifest.json) を
ブログ風の時系列で表示し、検索、チャット選択表示、メッセージの移動と
マージができるローカル Web UI。標準ライブラリのみで動く。
待ち受けは 127.0.0.1 のみ。元のエクスポートファイルは書き換えない。
"""
import argparse
import calendar as calendar_module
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

VERSION = "0.2.0"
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
    if sys.stdout is not None:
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


GROUP_ORDER = ["開発", "監視", "毎朝", "その他"]


def default_group_name(name, kind="side"):
    """チャット名の接頭辞から初期グループを決める。メインは単独表示。"""
    if kind == "main":
        return ""
    text = (name or "").strip()
    for prefix in ("開発", "監視", "毎朝"):
        if text.startswith(prefix + ":") or text.startswith(prefix + "："):
            return prefix
    return "その他"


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
                    sort_order INTEGER NOT NULL DEFAULT 0,
                    group_name TEXT NOT NULL DEFAULT ''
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
            # v0.1.0 のDBへの移行: グループ列を足し、接頭辞から初期値を入れる
            columns = [r["name"] for r in self.conn.execute(
                "PRAGMA table_info(chats)").fetchall()]
            if "group_name" not in columns:
                self.conn.execute(
                    "ALTER TABLE chats ADD COLUMN group_name"
                    " TEXT NOT NULL DEFAULT ''")
            for row in self.conn.execute(
                    "SELECT id, name, kind FROM chats WHERE group_name=''"
            ).fetchall():
                group = default_group_name(row["name"], row["kind"])
                if group:
                    self.conn.execute(
                        "UPDATE chats SET group_name=? WHERE id=?",
                        (group, row["id"]))
            self.conn.execute(
                "INSERT OR IGNORE INTO chats(id, name, kind, color, visible,"
                " sort_order, group_name) VALUES (?, ?, 'main', ?, 1, 0, '')",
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

    def ensure_chat(self, chat_id, name, kind="side", group_name=None):
        with self.lock:
            row = self.conn.execute(
                "SELECT * FROM chats WHERE id=?", (chat_id,)
            ).fetchone()
            if row:
                return dict(row)
            count = self.conn.execute("SELECT COUNT(*) AS n FROM chats").fetchone()["n"]
            color = PALETTE[count % len(PALETTE)]
            if group_name is None:
                group_name = default_group_name(name or chat_id, kind)
            with self.conn:
                self.conn.execute(
                    "INSERT INTO chats(id, name, kind, color, visible,"
                    " sort_order, group_name) VALUES (?, ?, ?, ?, 1, ?, ?)",
                    (chat_id, name or chat_id, kind, color, count, group_name),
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

    def update_chat(self, chat_id, name, color, group_name=None):
        if not re.fullmatch(r"#[0-9a-fA-F]{6}", color or ""):
            color = PALETTE[0]
        with self.lock, self.conn:
            row = self.conn.execute(
                "SELECT name, kind FROM chats WHERE id=?", (chat_id,)
            ).fetchone()
            if row is None:
                return
            new_name = name or row["name"]
            if group_name is None:
                group_name = default_group_name(new_name, row["kind"]) \
                    if row["kind"] != "main" else ""
                # 既存グループを勝手に変えない: 空欄で送られたときだけ初期値
                current = self.conn.execute(
                    "SELECT group_name FROM chats WHERE id=?", (chat_id,)
                ).fetchone()["group_name"]
                group_name = current or group_name
            elif row["kind"] == "main":
                group_name = ""
            elif not group_name.strip():
                group_name = default_group_name(new_name, row["kind"])
            self.conn.execute(
                "UPDATE chats SET name=?, color=?, group_name=? WHERE id=?",
                (new_name, color, group_name.strip(), chat_id),
            )

    def set_group_visibility(self, group_name, visible):
        with self.lock, self.conn:
            self.conn.execute(
                "UPDATE chats SET visible=? WHERE group_name=? AND kind<>'main'",
                (1 if visible else 0, group_name),
            )

    def collapsed_groups(self):
        try:
            value = json.loads(self.get_setting("collapsed_groups", "[]"))
            return set(value) if isinstance(value, list) else set()
        except ValueError:
            return set()

    def set_group_collapsed(self, group_name, collapsed):
        groups = self.collapsed_groups()
        if collapsed:
            groups.add(group_name)
        else:
            groups.discard(group_name)
        self.set_setting("collapsed_groups",
                         json.dumps(sorted(groups), ensure_ascii=False))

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
                             entry.get("kind") or "side",
                             group_name=entry.get("group") or entry.get("group_name"))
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

    def day_counts(self, chat_ids, year, month):
        """表示中チャットの、その月の日ごとの件数。"""
        if not chat_ids:
            return {}
        start = datetime(year, month, 1, tzinfo=JST)
        end = datetime(year + (month == 12), month % 12 + 1, 1, tzinfo=JST)
        with self.lock:
            rows = self.conn.execute(
                "SELECT created_ts FROM messages WHERE chat_id IN (%s)"
                " AND created_ts >= ? AND created_ts < ?"
                % ",".join("?" * len(chat_ids)),
                list(chat_ids) + [start.timestamp(), end.timestamp()],
            ).fetchall()
        counts = {}
        for r in rows:
            day = datetime.fromtimestamp(r["created_ts"], JST).day
            counts[day] = counts.get(day, 0) + 1
        return counts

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

    index = 0
    while index < len(lines):
        line = lines[index]
        index += 1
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
        if stripped.startswith("|") and index < len(lines) \
                and re.fullmatch(r"\|?[\s:|-]+\|?", lines[index].strip()) \
                and "-" in lines[index]:
            close_list()
            header = [c.strip() for c in stripped.strip("|").split("|")]
            index += 1  # 区切り行を飛ばす
            rows_html = []
            while index < len(lines) and lines[index].strip().startswith("|"):
                cells = [c.strip() for c in lines[index].strip().strip("|").split("|")]
                index += 1
                rows_html.append("<tr>" + "".join(
                    "<td>%s</td>" % _inline(html.escape(c)) for c in cells) + "</tr>")
            out.append(
                '<div class="table-wrap"><table><thead><tr>%s</tr></thead>'
                '<tbody>%s</tbody></table></div>'
                % ("".join("<th>%s</th>" % _inline(html.escape(c)) for c in header),
                   "".join(rows_html)))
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
*{box-sizing:border-box}
body{font-family:"Yu Gothic UI","Hiragino Sans",sans-serif;margin:0;background:#f6f7f9;color:#1f2430;overflow-x:hidden}
header{background:#1f2430;color:#fff;padding:10px 16px;display:flex;gap:10px 16px;align-items:center;flex-wrap:wrap}
header h1{font-size:18px;margin:0;overflow-wrap:anywhere}
header .status{font-size:13px;color:#cbd5e1;overflow-wrap:anywhere}
header form{margin-left:auto}
.layout{display:flex;align-items:flex-start;width:100%}
aside{width:320px;flex:0 1 320px;min-width:0;padding:12px;position:sticky;top:0;max-height:100vh;overflow:auto}
main{flex:1 1 auto;padding:12px 20px 110px;min-width:0}
.panel{background:#fff;border:1px solid #dde1e8;border-radius:8px;padding:12px;margin-bottom:12px;min-width:0}
.panel h2{font-size:15px;margin:0 0 8px;overflow-wrap:anywhere}
.chat-group{margin:10px 0 4px}
.group-head{display:flex;gap:6px;align-items:center;background:#eef2f7;border:1px solid #dde1e8;border-radius:6px;padding:6px 8px;min-width:0}
.group-head .gname{font-weight:700;overflow-wrap:anywhere;min-width:0}
.group-head .meta{font-size:12px;color:#667085;white-space:nowrap}
.group-head form{margin-left:auto;flex:0 0 auto}
.group-head button{padding:2px 8px;font-size:12px;white-space:nowrap}
.chat-row{display:flex;gap:6px;align-items:flex-start;padding:5px 0 5px 10px;border-bottom:1px solid #eef0f4;min-width:0}
.chat-row.main-row{padding-left:0}
.chat-row .dot{width:14px;height:14px;border-radius:3px;margin-top:3px;flex:0 0 14px}
.chat-row .chat-main{min-width:0;flex:1 1 auto}
.chat-row .chat-title{overflow-wrap:anywhere;line-height:1.4}
.chat-row .meta{font-size:12px;color:#667085;overflow-wrap:anywhere}
.chat-row details{font-size:12px;min-width:0}
.chat-row details input[type=text]{width:100%;max-width:100%;margin:2px 0}
.preset-row{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}
.day-head{display:flex;gap:12px;align-items:center;flex-wrap:wrap;margin:22px 0 8px}
.day-head h2{font-size:17px;margin:0}
.msg{background:#fff;border:1px solid #dde1e8;border-left:5px solid #999;border-radius:8px;padding:10px 14px;margin:8px 0;min-width:0;overflow-wrap:anywhere}
.msg.focus{outline:3px solid #f59e0b}
.msg-head{display:flex;gap:8px 10px;align-items:center;font-size:13px;color:#475467;flex-wrap:wrap;min-width:0}
.msg-head .who{font-weight:700;color:#1f2430}
.msg-head .chat-name{font-weight:700;overflow-wrap:anywhere;min-width:0}
.msg p,.msg li,.msg blockquote{margin:6px 0;line-height:1.65;overflow-wrap:anywhere;word-break:break-word}
.msg ul,.msg ol{padding-left:24px;margin:6px 0}
.msg a{overflow-wrap:anywhere;word-break:break-all}
.msg pre{background:#f1f3f6;padding:10px;overflow-x:auto;max-width:100%;border-radius:6px}
.msg code{background:#f1f3f6;padding:1px 4px;border-radius:4px;overflow-wrap:anywhere}
.msg pre code{background:none;padding:0;overflow-wrap:normal}
.msg blockquote{border-left:3px solid #cbd5e1;margin:6px 0;padding-left:10px;color:#475467}
.msg img.att{max-width:min(480px,100%);max-height:480px;width:auto;height:auto;display:block;margin:8px 0;border:1px solid #dde1e8;border-radius:6px}
.table-wrap{overflow-x:auto;max-width:100%;margin:8px 0}
.msg table{border-collapse:collapse;max-width:100%}
.msg th,.msg td{border:1px solid #dde1e8;padding:5px 8px;text-align:left;overflow-wrap:anywhere;vertical-align:top}
mark{background:#fde68a;padding:0 1px}
.widget-note{display:inline-block;font-size:12px;color:#667085;border:1px solid #dde1e8;border-radius:999px;padding:2px 10px;margin-top:6px}
.refs{font-size:13px;margin-top:8px;overflow-wrap:anywhere}
.refs ul{padding-left:20px}
.refs li{margin:2px 0;overflow-wrap:anywhere}
.move-bar{position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:2px solid #1f2430;padding:10px 16px;display:flex;gap:8px 10px;align-items:center;flex-wrap:wrap;z-index:10;max-height:45vh;overflow:auto}
.move-bar .count{font-weight:700;white-space:nowrap}
.move-bar label{display:flex;gap:6px;align-items:center;flex-wrap:wrap;min-width:0}
.move-bar select,.move-bar input{max-width:min(260px,80vw)}
button,input,select{font:inherit;padding:5px 8px;max-width:100%}
button{cursor:pointer;white-space:normal;overflow-wrap:anywhere}
.flash{background:#ecfdf5;border:1px solid #6ee7b7;border-radius:8px;padding:10px 14px;margin:12px 0;overflow-wrap:anywhere}
.error{background:#fef2f2;border:1px solid #fca5a5;border-radius:8px;padding:10px 14px;margin:12px 0;overflow-wrap:anywhere}
.small{font-size:12px;color:#667085;overflow-wrap:anywhere}
.months a{display:inline-block;margin:0 8px 4px 0;white-space:nowrap}
.search-panel{position:sticky;top:0;z-index:5;box-shadow:0 2px 8px rgba(31,36,48,.08)}
.search-row{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.search-row input[type=text]{flex:1 1 220px;min-width:0}
.search-row select{flex:0 1 auto;min-width:0}
.calendar{width:100%;border-collapse:collapse;table-layout:fixed}
.calendar th,.calendar td{border:1px solid #e4e7ec;text-align:center;padding:4px 2px;font-size:13px;vertical-align:top}
.calendar th{background:#eef2f7}
.calendar td.empty{background:#f9fafb}
.calendar td.today{outline:2px solid #2563eb;outline-offset:-2px}
.calendar td.selected{background:#dbeafe}
.calendar .dnum{display:block;font-weight:700}
.calendar .dcount{display:block;font-size:11px;color:#475467}
.calendar a{color:inherit;text-decoration:none;display:block;overflow-wrap:anywhere}
.calendar a:hover{text-decoration:underline}
.cal-nav{display:flex;gap:8px;align-items:center;justify-content:space-between;margin-bottom:8px;flex-wrap:wrap}
.cal-nav .cal-title{font-weight:700}
@media(max-width:900px){.layout{flex-direction:column}aside{width:100%;flex:none;position:static;max-height:none}main{width:100%;padding:12px 12px 130px}.search-panel{position:static}}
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
function toggleGroup(box){
  const body=new URLSearchParams();
  body.append('group',box.dataset.group);
  body.append('visible',box.checked?'1':'0');
  fetch('/group-visibility',{method:'POST',body:body}).then(function(){location.reload();});
}
document.addEventListener('DOMContentLoaded',function(){
  document.querySelectorAll('input.group-check[data-state="partial"]').forEach(function(b){b.indeterminate=true;});
  updateCount();
});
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


def _chat_row(c, group_names):
    period = ""
    if c["min_ts"]:
        period = "%s から %s" % (fmt_jst(c["min_ts"]), fmt_jst(c["max_ts"]))
    datalist = "".join('<option value="%s">' % esc(g) for g in group_names)
    main_cls = " main-row" if c["kind"] == "main" else ""
    group_field = ""
    if c["kind"] != "main":
        group_field = (
            '<label>グループ <input type="text" name="group_name" value="%s"'
            ' list="group-names" placeholder="例: 開発"></label>'
            % esc(c.get("group_name") or ""))
    return (
        '<div class="chat-row%s">'
        '<input type="checkbox" name="visible" value="%s"%s onchange="toggleVisible()">'
        '<span class="dot" style="background:%s"></span>'
        '<div class="chat-main"><div class="chat-title">%s</div>'
        '<div class="meta">%d件 %s</div>'
        '<details><summary>名前・色・グループを変更</summary>'
        '<form method="post" action="/chat-update">'
        '<input type="hidden" name="chat_id" value="%s">'
        '<label>名前 <input type="text" name="name" value="%s"></label>'
        '%s'
        '<label>色 <input type="color" name="color" value="%s"></label> '
        '<button type="submit">保存</button></form></details>'
        '</div></div>'
        % (main_cls, esc(c["id"]), " checked" if c["visible"] else "",
           esc(c["color"]), esc(c["name"]), c["n"], esc(period),
           esc(c["id"]), esc(c["name"]), group_field, esc(c["color"])))


def render_chat_groups(store, chats):
    group_names = sorted({c.get("group_name") or "その他" for c in chats
                          if c["kind"] != "main"},
                         key=lambda g: (GROUP_ORDER.index(g)
                                        if g in GROUP_ORDER else len(GROUP_ORDER), g))
    collapsed = store.collapsed_groups()
    out = []
    main_chats = [c for c in chats if c["kind"] == "main"]
    for c in main_chats:
        out.append(_chat_row(c, group_names))
    for group in group_names:
        members = [c for c in chats
                   if c["kind"] != "main"
                   and (c.get("group_name") or "その他") == group]
        if not members:
            continue
        visible_count = sum(1 for c in members if c["visible"])
        if visible_count == 0:
            state, checked = "none", ""
        elif visible_count == len(members):
            state, checked = "all", " checked"
        else:
            state, checked = "partial", " checked"
        total_msgs = sum(c["n"] for c in members)
        is_collapsed = group in collapsed
        out.append(
            '<div class="chat-group">'
            '<div class="group-head">'
            '<input type="checkbox" class="group-check" data-group="%s"'
            ' data-state="%s"%s onchange="toggleGroup(this)"'
            ' title="グループ内を一気に表示・非表示">'
            '<span class="gname">%s</span>'
            '<span class="meta">%dチャット・%d件</span>'
            '<form method="post" action="/group-collapse">'
            '<input type="hidden" name="group" value="%s">'
            '<input type="hidden" name="collapsed" value="%s">'
            '<button type="submit">%s</button></form>'
            '</div>%s</div>'
            % (esc(group), state, checked, esc(group), len(members),
               total_msgs, esc(group), "0" if is_collapsed else "1",
               "開く" if is_collapsed else "閉じる",
               "" if is_collapsed else "".join(
                   _chat_row(c, group_names) for c in members)))
    datalist = ('<datalist id="group-names">%s</datalist>'
                % "".join('<option value="%s">' % esc(g) for g in group_names))
    return "\n".join(out) + datalist


def render_calendar(store, visible_ids, cal_value, selected_date):
    months = store.month_counts(visible_ids)
    if re.fullmatch(r"\d{4}-\d{2}", cal_value or ""):
        year, month = int(cal_value[:4]), int(cal_value[5:7])
        if not 1 <= month <= 12:
            year, month = datetime.now(JST).year, datetime.now(JST).month
    elif selected_date and re.fullmatch(r"\d{4}-\d{2}-\d{2}", selected_date):
        year, month = int(selected_date[:4]), int(selected_date[5:7])
    elif months:
        latest = months[0][0]
        year, month = int(latest[:4]), int(latest[5:7])
    else:
        now = datetime.now(JST)
        year, month = now.year, now.month
    counts = store.day_counts(visible_ids, year, month)
    prev_year, prev_month = (year - 1, 12) if month == 1 else (year, month - 1)
    next_year, next_month = (year + 1, 1) if month == 12 else (year, month + 1)
    today = datetime.now(JST).strftime("%Y-%m-%d")
    weeks = calendar_module.Calendar(firstweekday=6).monthdayscalendar(year, month)
    rows = []
    for week in weeks:
        cells = []
        for day in week:
            if day == 0:
                cells.append('<td class="empty"></td>')
                continue
            date_key = "%04d-%02d-%02d" % (year, month, day)
            count = counts.get(day, 0)
            cls = []
            if date_key == today:
                cls.append("today")
            if date_key == selected_date:
                cls.append("selected")
            inner = ('<span class="dnum">%d</span>'
                     '<span class="dcount">%s</span>'
                     % (day, ("%d件" % count) if count else ""))
            if count:
                inner = ('<a href="/?date=%s&cal=%04d-%02d&order=asc"'
                         ' title="%s の %d件を表示">%s</a>'
                         % (date_key, year, month, date_key, count, inner))
            cells.append('<td class="%s">%s</td>' % (" ".join(cls), inner))
        rows.append("<tr>" + "".join(cells) + "</tr>")
    clear = ""
    if selected_date:
        clear = '<p><a href="/">日付の絞り込みを解除する</a></p>'
    return (
        '<div class="cal-nav">'
        '<a href="/?cal=%04d-%02d">前の月</a>'
        '<span class="cal-title">%d年%d月</span>'
        '<a href="/?cal=%04d-%02d">次の月</a></div>'
        '<table class="calendar"><thead><tr>'
        '<th>日</th><th>月</th><th>火</th><th>水</th><th>木</th><th>金</th><th>土</th>'
        '</tr></thead><tbody>%s</tbody></table>'
        '<p class="small">件数は表示中のチャットで数えています。件数がある日を押すと、その日だけ表示します。</p>%s'
        % (prev_year, prev_month, year, month, next_year, next_month,
           "".join(rows), clear))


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
    selected_date = params.get("date", [""])[0]
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", selected_date or ""):
        selected_date = ""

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
        if selected_date:
            date_from = date_param_to_ts(selected_date)
            date_to = date_param_to_ts(selected_date, end=True)
            heading = "%s の時系列" % selected_date
        elif re.fullmatch(r"\d{4}-\d{2}", month or ""):
            year, mon = int(month[:4]), int(month[5:7])
            start = datetime(year, mon, 1, tzinfo=JST)
            end = datetime(year + (mon == 12), mon % 12 + 1, 1, tzinfo=JST)
            date_from, date_to = start.timestamp(), end.timestamp()
            heading = "%d年%d月の時系列" % (year, mon)
        messages, total = store.query_messages(
            chat_ids=visible_ids, order=order, limit=limit,
            date_from=date_from, date_to=date_to)

    months = store.month_counts(visible_ids)
    month_links = " ".join(
        '<a href="/?month=%s&order=asc">%s (%d件)</a>' % (m, m, n)
        for m, n in months)
    calendar_html = render_calendar(
        store, visible_ids, params.get("cal", [""])[0], selected_date)

    dest_options = "".join(
        '<option value="%s">%s</option>' % (esc(c["id"]), esc(c["name"]))
        for c in chats)
    scope_value = params.get("scope", ["visible"])[0]
    role_value = params.get("role", [""])[0]

    def sel_attr(value, current):
        return " selected" if value == current else ""

    scope_options = (
        '<option value="visible"%s>表示中のチャット</option>'
        '<option value="all"%s>全チャット</option>'
        % (sel_attr("visible", scope_value), sel_attr("all", scope_value))
        + "".join('<option value="chat:%s"%s>%s</option>'
                  % (esc(c["id"]), sel_attr("chat:" + c["id"], scope_value),
                     esc(c["name"])) for c in chats))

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

    search_panel = """
<div class="panel search-panel"><h2>検索</h2>
<form method="get" action="/">
<input type="hidden" name="search" value="1">
<div class="search-row">
<input type="text" name="q" value="%s" placeholder="キーワード">
<select name="scope">%s</select>
<select name="role"><option value=""%s>発言者: 両方</option>
<option value="user"%s>あなた</option><option value="assistant"%s>Muse</option></select>
<label class="small">期間 <input type="date" name="from" value="%s"> から
<input type="date" name="to" value="%s"> まで</label>
<button type="submit">検索する</button> <a href="/">時系列へ戻る</a>
</div>
<p class="small">空白で区切ると両方を含むものだけ出ます。マイナスを付けた語は除外します。例: honto セール -ガチャ</p>
</form></div>
""" % (esc(query), scope_options,
       sel_attr("", role_value), sel_attr("user", role_value),
       sel_attr("assistant", role_value),
       esc(params.get("from", [""])[0]), esc(params.get("to", [""])[0]))

    return """<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>%s v%s</title><style>%s</style></head><body>
<header><h1>%s</h1><span class="status">起動中 v%s / ポート %d / メッセージ %d件 / チャット %d件 / このPCの中だけで表示しています</span>
<form method="post" action="/exit" onsubmit="return confirm('終了しますか')"><button type="submit">終了</button></form></header>
<div class="layout">
<aside>
<div class="panel"><h2>表示するチャット</h2>
<p class="small">グループ見出しのチェックで、グループ内を一気に表示・非表示できます。</p>
%s
<form method="post" action="/visibility-preset" class="preset-row">
<button name="preset" value="all">すべて表示</button>
<button name="preset" value="none">すべて隠す</button>
<button name="preset" value="main">メインチャットだけ</button>
</form></div>
<div class="panel"><h2>カレンダー</h2>
%s
<h2 style="margin-top:14px">年月へ移動</h2><div class="months">%s</div></div>
<div class="panel"><h2>取り込み</h2>
<form method="post" action="/import-upload" enctype="multipart/form-data">
<p class="small">エクスポートzip、manifest.json、対応表 chat-mapping.json のどれでも指定できます。</p>
<input type="file" name="file"><br><button type="submit">ファイルを取り込む</button></form>
<form method="post" action="/import-path">
<p class="small">大きなzipは、PC上のパスを貼る方が速いです。</p>
<input type="text" name="path" placeholder="C:\\Users\\...\\export.zip" style="width:100%%"><br>
<button type="submit">パスのファイルを取り込む</button></form>
<p class="small">再取り込みでは重複を除き、新しい分だけ足します。移動済みの所属は保たれます。zip内のワークスペースファイルは無視し、件数を表示します。</p>
</div>
<div class="panel"><h2>移動の履歴</h2><ul>%s</ul>
<form method="post" action="/undo"><button type="submit">直前の移動を取り消す</button></form></div>
</aside>
<main>
%s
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
        getattr(store, "server_port", DEFAULT_PORT),
        stats["messages"], stats["chats"],
        render_chat_groups(store, chats),
        calendar_html,
        month_links or "まだありません",
        move_rows,
        search_panel,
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
            elif parsed.path == "/group-visibility":
                form = self.read_form()
                self.store.set_group_visibility(
                    form.get("group", [""])[0],
                    form.get("visible", ["0"])[0] == "1")
                self.redirect("/")
            elif parsed.path == "/group-collapse":
                form = self.read_form()
                self.store.set_group_collapsed(
                    form.get("group", [""])[0],
                    form.get("collapsed", ["0"])[0] == "1")
                self.redirect("/")
            elif parsed.path == "/chat-update":
                form = self.read_form()
                self.store.update_chat(
                    form.get("chat_id", [""])[0],
                    form.get("name", [""])[0].strip(),
                    form.get("color", [""])[0],
                    group_name=form.get("group_name", [None])[0])
                self.redirect("/?msg=" + quote("チャットの名前・色・グループを保存しました。"))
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


# --- Windows システムトレイ (ctypes のみ。Mail Case Manager と同じ仕様) ---
_tray_balloon = {"show": None, "pending": [], "shown_at": 0.0}
_tray_balloon_lock = threading.Lock()
_tray_state = {"set_ready": None, "ready": False, "stop": None}
TRAY_BALLOON_GAP_SECONDS = 5.0


def _show_tray_balloon_now(show, title, text):
    with _tray_balloon_lock:
        _tray_balloon["shown_at"] = time.monotonic()
    try:
        show(title, text)
    except Exception:
        pass


def tray_balloon(title, text, wait_for_gap=False):
    with _tray_balloon_lock:
        show = _tray_balloon.get("show")
        if show is None:
            _tray_balloon["pending"].append((title, text))
            return
        gap = TRAY_BALLOON_GAP_SECONDS - (
            time.monotonic() - _tray_balloon["shown_at"])
    if wait_for_gap and gap > 0:
        timer = threading.Timer(
            gap, _show_tray_balloon_now, args=(show, title, text))
        timer.daemon = True
        timer.start()
        return
    _show_tray_balloon_now(show, title, text)


def _register_tray_balloon(show):
    with _tray_balloon_lock:
        _tray_balloon["show"] = show
        pending = _tray_balloon["pending"]
        _tray_balloon["pending"] = []
        return pending


def tray_set_ready():
    _tray_state["ready"] = True
    set_ready = _tray_state.get("set_ready")
    if set_ready is not None:
        try:
            set_ready()
        except Exception:
            pass


def tray_stop():
    stop = _tray_state.get("stop")
    if stop is not None:
        try:
            stop()
        except Exception:
            pass


def run_tray_icon(url, on_exit, initial_message=None):
    """トレイアイコンを表示する。使えない環境では False を返す。"""
    if sys.platform != "win32":
        return False
    try:
        import ctypes
        from ctypes import wintypes
    except Exception:
        return False
    user32 = ctypes.windll.user32
    shell32 = ctypes.windll.shell32
    kernel32 = ctypes.windll.kernel32

    WM_USER = 0x0400
    WM_TRAY = WM_USER + 1
    WM_RBUTTONUP = 0x0205
    WM_LBUTTONDBLCLK = 0x0203
    WM_LBUTTONUP = 0x0202
    NIN_BALLOONUSERCLICK = 0x0405
    NIM_MODIFY = 1
    NIF_INFO = 0x10
    WM_COMMAND = 0x0111
    WM_DESTROY = 0x0002
    WM_CLOSE = 0x0010
    NIM_ADD, NIM_DELETE = 0, 2
    NIF_MESSAGE, NIF_ICON, NIF_TIP = 0x01, 0x02, 0x04
    ID_OPEN, ID_EXIT, ID_COPY = 1001, 1002, 1003

    class NOTIFYICONDATA(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD), ("hWnd", wintypes.HWND),
            ("uID", wintypes.UINT), ("uFlags", wintypes.UINT),
            ("uCallbackMessage", wintypes.UINT), ("hIcon", wintypes.HICON),
            ("szTip", wintypes.WCHAR * 128),
            ("dwState", wintypes.DWORD), ("dwStateMask", wintypes.DWORD),
            ("szInfo", wintypes.WCHAR * 256),
            ("uTimeoutOrVersion", wintypes.UINT),
            ("szInfoTitle", wintypes.WCHAR * 64),
            ("dwInfoFlags", wintypes.DWORD),
            ("guidItem", ctypes.c_byte * 16),
            ("hBalloonIcon", wintypes.HICON),
        ]

    class WNDCLASS(ctypes.Structure):
        _fields_ = [
            ("style", wintypes.UINT), ("lpfnWndProc", ctypes.c_void_p),
            ("cbClsExtra", ctypes.c_int), ("cbWndExtra", ctypes.c_int),
            ("hInstance", wintypes.HINSTANCE), ("hIcon", wintypes.HICON),
            ("hCursor", wintypes.HANDLE), ("hbrBackground", wintypes.HANDLE),
            ("lpszMenuName", wintypes.LPCWSTR),
            ("lpszClassName", wintypes.LPCWSTR),
        ]

    user32.CreatePopupMenu.restype = wintypes.HMENU
    user32.AppendMenuW.argtypes = [wintypes.HMENU, wintypes.UINT,
                                   ctypes.c_size_t, wintypes.LPCWSTR]
    user32.TrackPopupMenu.argtypes = [wintypes.HMENU, wintypes.UINT,
                                      ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                      wintypes.HWND, ctypes.c_void_p]
    user32.DestroyMenu.argtypes = [wintypes.HMENU]
    user32.GetCursorPos.argtypes = [ctypes.POINTER(wintypes.POINT)]
    user32.SetForegroundWindow.argtypes = [wintypes.HWND]
    user32.LoadIconW.restype = wintypes.HICON
    user32.LoadIconW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR]
    user32.CreateWindowExW.restype = wintypes.HWND
    user32.CreateWindowExW.argtypes = [
        wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
        ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, ctypes.c_void_p]
    user32.RegisterClassW.argtypes = [ctypes.c_void_p]
    user32.DefWindowProcW.restype = ctypes.c_ssize_t
    user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT,
                                      wintypes.WPARAM, wintypes.LPARAM]
    user32.GetMessageW.argtypes = [ctypes.POINTER(wintypes.MSG),
                                   wintypes.HWND, wintypes.UINT, wintypes.UINT]
    user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT,
                                    wintypes.WPARAM, wintypes.LPARAM]
    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.SetClipboardData.restype = wintypes.HANDLE
    user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
    kernel32.GetModuleHandleW.restype = wintypes.HINSTANCE
    kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
    kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    shell32.Shell_NotifyIconW.argtypes = [wintypes.DWORD, ctypes.c_void_p]

    WNDPROC = ctypes.WINFUNCTYPE(
        ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT,
        wintypes.WPARAM, wintypes.LPARAM)
    state = {"hwnd": None, "nid": None}
    IDI_APPLICATION, IDI_EXCLAMATION = 32512, 32515

    def load_icon(icon_id):
        return user32.LoadIconW(None, ctypes.cast(icon_id, wintypes.LPCWSTR))

    def set_ready():
        nid = state.get("nid")
        if nid is None or state.get("ready"):
            return
        state["ready"] = True
        nid.hIcon = load_icon(IDI_APPLICATION)
        nid.szTip = "%s %s 起動済み" % (APP_NAME, VERSION)
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
        shell32.Shell_NotifyIconW(NIM_MODIFY, ctypes.byref(nid))

    def show_balloon(title, text):
        nid = state.get("nid")
        if nid is None:
            return
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP | NIF_INFO
        nid.szInfoTitle = title
        nid.szInfo = text
        nid.dwInfoFlags = 0x01
        shell32.Shell_NotifyIconW(NIM_MODIFY, ctypes.byref(nid))

    def copy_url_to_clipboard():
        CF_UNICODETEXT = 13
        GMEM_MOVEABLE = 0x0002
        if not user32.OpenClipboard(state["hwnd"]):
            return False
        try:
            user32.EmptyClipboard()
            data = (url + "\0").encode("utf-16-le")
            handle = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(data))
            if not handle:
                return False
            ptr = kernel32.GlobalLock(handle)
            ctypes.memmove(ptr, data, len(data))
            kernel32.GlobalUnlock(handle)
            return bool(user32.SetClipboardData(CF_UNICODETEXT, handle))
        finally:
            user32.CloseClipboard()

    def cleanup():
        if state["nid"] is not None:
            shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(state["nid"]))
            state["nid"] = None
        if _tray_state.get("set_ready") is set_ready:
            _tray_state["set_ready"] = None
        if _tray_state.get("stop") is stop:
            _tray_state["stop"] = None
        with _tray_balloon_lock:
            if _tray_balloon.get("show") is show_balloon:
                _tray_balloon["show"] = None

    def stop():
        if state.get("hwnd"):
            user32.PostMessageW(state["hwnd"], WM_CLOSE, 0, 0)

    def wnd_proc(hwnd, msg, wparam, lparam):
        if msg == WM_TRAY:
            if lparam in (NIN_BALLOONUSERCLICK, WM_LBUTTONDBLCLK):
                webbrowser.open(url)
            elif lparam == WM_LBUTTONUP:
                if copy_url_to_clipboard():
                    show_balloon(APP_NAME, "URLをコピーしました: %s" % url)
            elif lparam == WM_RBUTTONUP:
                menu = user32.CreatePopupMenu()
                user32.AppendMenuW(menu, 0, ID_OPEN, "画面を開く")
                user32.AppendMenuW(menu, 0, ID_COPY, "URLをコピー")
                user32.AppendMenuW(menu, 0, ID_EXIT, "終了")
                point = wintypes.POINT()
                user32.GetCursorPos(ctypes.byref(point))
                user32.SetForegroundWindow(hwnd)
                user32.TrackPopupMenu(menu, 0x0002, point.x, point.y,
                                      0, hwnd, None)
                user32.DestroyMenu(menu)
            return 0
        if msg == WM_COMMAND:
            if wparam == ID_OPEN:
                webbrowser.open(url)
            elif wparam == ID_COPY:
                if copy_url_to_clipboard():
                    show_balloon(APP_NAME, "URLをコピーしました: %s" % url)
            elif wparam == ID_EXIT:
                cleanup()
                user32.PostQuitMessage(0)
                threading.Thread(target=on_exit, daemon=True).start()
            return 0
        if msg in (WM_DESTROY, WM_CLOSE):
            cleanup()
            user32.PostQuitMessage(0)
            return 0
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    proc = WNDPROC(wnd_proc)
    hinstance = kernel32.GetModuleHandleW(None)
    wnd_class = WNDCLASS()
    wnd_class.lpfnWndProc = ctypes.cast(proc, ctypes.c_void_p)
    wnd_class.hInstance = hinstance
    wnd_class.lpszClassName = "MuseLogViewerTray"
    if not user32.RegisterClassW(ctypes.byref(wnd_class)):
        return False
    hwnd = user32.CreateWindowExW(
        0, "MuseLogViewerTray", APP_NAME, 0, 0, 0, 0, 0,
        None, None, hinstance, None)
    if not hwnd:
        return False
    state["hwnd"] = hwnd
    starting = initial_message is not None and not _tray_state["ready"]
    state["ready"] = not starting
    nid = NOTIFYICONDATA()
    nid.cbSize = ctypes.sizeof(NOTIFYICONDATA)
    nid.hWnd = hwnd
    nid.uID = 1
    nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
    nid.uCallbackMessage = WM_TRAY
    nid.hIcon = load_icon(IDI_EXCLAMATION if starting else IDI_APPLICATION)
    nid.szTip = ("%s %s 起動中…" % (APP_NAME, VERSION) if starting
                 else "%s %s 起動済み" % (APP_NAME, VERSION))
    state["nid"] = nid
    if not shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid)):
        return False
    log.info("システムトレイにアイコンを表示しました")
    pending = _register_tray_balloon(show_balloon)
    _tray_state["set_ready"] = set_ready
    _tray_state["stop"] = stop
    if _tray_state["ready"]:
        set_ready()
    if pending:
        for title, text in pending:
            _show_tray_balloon_now(show_balloon, title, text)
    elif _tray_state["ready"] or initial_message is None:
        _show_tray_balloon_now(
            show_balloon, APP_NAME,
            "起動しました。クリックで画面を開きます: %s" % url)
    else:
        _show_tray_balloon_now(show_balloon, APP_NAME, initial_message)
    msg = wintypes.MSG()
    while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
        user32.TranslateMessage(ctypes.byref(msg))
        user32.DispatchMessageW(ctypes.byref(msg))
    cleanup()
    return True


class DataDirLock:
    """データフォルダごとに一つのプロセスだけ起動する。"""

    def __init__(self, data_dir):
        self.path = Path(data_dir) / ".lock"
        self._fh = None

    def acquire(self):
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            fh = open(self.path, "a+b")
        except OSError:
            return False
        try:
            if sys.platform == "win32":
                import msvcrt
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            fh.close()
            return False
        self._fh = fh
        try:
            fh.seek(0)
            fh.truncate()
            fh.write(str(os.getpid()).encode("ascii"))
            fh.flush()
        except OSError:
            pass
        return True

    def release(self):
        if self._fh is not None:
            try:
                self._fh.close()
            except OSError:
                pass
            self._fh = None


def make_server(store, port=DEFAULT_PORT):
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    server.store = store
    store.server_port = server.server_address[1]
    server.daemon_threads = True
    return server


def _health_check(port):
    """既に起動しているのがこのアプリかを確認する。"""
    try:
        import urllib.request
        with urllib.request.urlopen(
                "http://127.0.0.1:%d/health" % port, timeout=2) as resp:
            return APP_NAME.encode() in resp.read(4096)
    except Exception:
        return False


def main(argv=None):
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("command", nargs="?", default="serve")
    parser.add_argument("--port", type=int,
                        default=int(os.environ.get("MLV_PORT", DEFAULT_PORT)),
                        help="ポート番号 (既定: %d。Mail Case Manager の"
                             " 39187 とは別です)" % DEFAULT_PORT)
    parser.add_argument("--data-dir",
                        default=os.environ.get("MLV_DATA_DIR", ""))
    parser.add_argument("--no-browser", action="store_true",
                        help="起動時にブラウザを開かない")
    parser.add_argument("--no-tray", action="store_true",
                        help="システムトレイアイコンを表示しない")
    args = parser.parse_args(argv)
    app_dir = Path(__file__).resolve().parent
    data_dir = Path(args.data_dir) if args.data_dir else app_dir / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    if sys.stdout is None or sys.stderr is None:
        # pythonw.exe (コンソールなし): 出力をログへ送り、起動失敗が
        # 無言で消えないようにする
        log_file = open(data_dir / "app.log", "a", encoding="utf-8",
                        buffering=1)
        sys.stdout = sys.stderr = log_file
    setup_logging(data_dir)
    url = "http://127.0.0.1:%d/" % args.port

    data_lock = DataDirLock(data_dir)
    if not data_lock.acquire():
        message = ("%s はすでに起動しています。二重起動のため終了します。"
                   "画面を開きます: %s" % (APP_NAME, url))
        log.warning(message)
        print(message, flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        return 2

    server_holder = {}
    tray_started = False

    def tray_exit():
        server = server_holder.get("server")
        if server is not None:
            server.shutdown()
        else:
            os._exit(0)

    try:
        if not args.no_tray and sys.platform == "win32":
            # DB初期化の前にトレイアイコンを出し、起動中と分かるようにする
            threading.Thread(
                target=run_tray_icon,
                args=(url, tray_exit,
                      "起動中です。準備ができたらお知らせします。"),
                daemon=True).start()
            tray_started = True
        try:
            store = Store(data_dir, app_dir=app_dir)
        except Exception:
            log.exception("起動に失敗しました")
            tray_balloon(APP_NAME,
                         "起動に失敗しました。data/app.log を確認してください。")
            time.sleep(1.5 if tray_started else 0)
            return 1
        try:
            server = make_server(store, args.port)
        except OSError as exc:
            if _health_check(args.port):
                message = ("すでに起動しています: %s 二重起動のため"
                           "終了します。" % url)
                log.warning(message)
                print(message, flush=True)
                tray_balloon(APP_NAME, message)
                if not args.no_browser:
                    webbrowser.open(url)
                time.sleep(1.5 if tray_started else 0)
                store.close()
                return 0
            log.error("起動できませんでした。ポート %d が使用中かもしれません: %s",
                      args.port, exc)
            tray_balloon(
                APP_NAME,
                "ポート %d が使用中のため起動できませんでした。"
                "data/app.log を確認してください。" % args.port)
            time.sleep(1.5 if tray_started else 0)
            store.close()
            return 1
        server_holder["server"] = server
        actual_port = server.server_address[1]
        url = "http://127.0.0.1:%d/" % actual_port
        stats = store.stats()
        log.info("%s v%s 起動中 %s メッセージ%d件 チャット%d件",
                 APP_NAME, VERSION, url, stats["messages"], stats["chats"])
        print("%s v%s 起動済み" % (APP_NAME, VERSION), flush=True)
        print("ブラウザで開くアドレス: %s" % url, flush=True)
        print("終了はトレイメニューか画面の終了ボタンです。", flush=True)
        if tray_started:
            tray_set_ready()
            tray_balloon(
                APP_NAME,
                "起動しました。クリックで画面を開きます: %s" % url,
                wait_for_gap=True)
        if not args.no_browser:
            threading.Timer(0.5, lambda: webbrowser.open(url)).start()
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
        finally:
            tray_stop()
            server.server_close()
            store.close()
            log.info("終了しました")
        return 0
    finally:
        data_lock.release()


if __name__ == "__main__":
    sys.exit(main())
