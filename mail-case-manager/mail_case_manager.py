#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Mail Case Manager - local-only email case management (reference format).

Reads mail already stored by Sylpheed / Thunderbird / Becky! / Outlook,
indexes metadata + body text in a local SQLite database, and manages each
thread as a "case" (status / priority / due date / memo / tags).

The original messages and attachments are NOT copied.  Only metadata, the
extracted body text (for search) and a locator pointing at the original are
stored.  On every scan, messages are matched by Message-ID (falling back to
a content hash), so moving a message to a subfolder in the mail client is
followed automatically: the stored location is updated and the case data
(status, memo, ...) is kept.

Runs entirely on the local PC: by default the web UI binds to 127.0.0.1
only, so nobody else can reach it.  Extra client IPs can be allow-listed
(one by one, CIDR allowed); only then does it also listen on the LAN, and
every request from a non-listed IP is rejected with 403.
Python 3.10+ standard library only, except Outlook PST/OST reading which
needs the optional ``pypff`` module (libpff-python / libpff-python-windows)
and .msg reading which needs the optional ``extract-msg`` package.
"""

from __future__ import annotations

import argparse
import base64
import contextlib
import functools
import hashlib
import html
import ipaddress
import json
import mimetypes
import os
import quopri
import re
import secrets
import sqlite3
import sys
import threading
import time
import traceback
import urllib.parse
import webbrowser
import zlib
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
from email import policy
from email.header import decode_header
from email.parser import BytesParser
from email.utils import getaddresses, parsedate_to_datetime
from html.parser import HTMLParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

APP_NAME = "Mail Case Manager"
DEFAULT_PORT = 39187
VERSION = "0.9.17"
STATUSES = ["未対応", "対応中", "保留", "完了"]
PRIORITIES = ["高", "中", "低"]


def status_rank(value) -> int:
    """Sort rank of a status; unknown values sort last."""
    return STATUSES.index(value) if value in STATUSES else len(STATUSES)


def priority_rank(value) -> int:
    """Sort rank of a priority; blank/unknown sort after 低."""
    return PRIORITIES.index(value) if value in PRIORITIES else len(PRIORITIES)


def display_priority(value) -> str:
    """Priority as shown in the UI.

    Priority cannot be set to none any more; a legacy blank (or
    unknown) value is shown as 中 without rewriting the stored
    value until the user actually changes or saves it."""
    return value if value in PRIORITIES else "中"


# --------------------------------------------------------------------------
# Timing log (startup / first page diagnosis)
# --------------------------------------------------------------------------
# First-page slowness on a multi-GB mailbox could not be pinned down
# from warm-cache measurements, so the few moments that matter --
# process start, tray icon, Store init, server ready, and the first
# list page with its breakdown -- are timed into data/app.log.
# Later list pages log only their total, so the log stays small.

_PROCESS_START = time.monotonic()
_timing_log_path: Path | None = None
_timing_lock = threading.Lock()


def set_timing_log_path(path: Path | None) -> None:
    global _timing_log_path
    _timing_log_path = path


def log_timing(label: str, seconds: float | None = None,
               detail: str = "") -> None:
    """Append one timing line to data/app.log.  Never raises."""
    path = _timing_log_path
    if path is None:
        return
    elapsed = time.monotonic() - _PROCESS_START
    parts = [f"[timing] {datetime.now():%Y-%m-%d %H:%M:%S} {label}"]
    if seconds is not None:
        parts.append(f"{seconds:.3f}秒")
    parts.append(f"(起動から {elapsed:.3f}秒)")
    if detail:
        parts.append(detail)
    try:
        with _timing_lock:
            path.parent.mkdir(parents=True, exist_ok=True)
            with open(path, "a", encoding="utf-8") as fh:
                fh.write(" ".join(parts) + "\n")
    except OSError:
        pass
PAGE_SIZES = [10, 20, 30, 40, 50, 100]
ACCENT_PRESETS = {
    "#23406b": "紺 (既定)",
    "#1f6f5b": "深緑",
    "#7a3b2e": "茶",
    "#5b3a8e": "紫",
    "#8e2f4f": "臙脂",
    "#205e7a": "青緑",
    "#4a4a4a": "灰",
    "#8a6d1f": "金茶",
}
DEFAULT_ACCENT = "#23406b"
SEARCH_FIELDS = {
    "all": "全体 (件名・差出人・宛先・本文)",
    "subject": "件名",
    "sender": "差出人",
    "recipients": "宛先",
    "body": "本文",
}
CASE_HEADERS = {
    "subject": "件名",
    "sender": "差出人",
    "recipients": "宛先",
    "date": "日時",
    "locations": "保存場所",
    "attachments": "添付",
}
DEFAULT_CASE_HEADERS = list(CASE_HEADERS)


def break_date(text: str) -> str:
    """Escape a formatted date and break after the year and the weekday."""
    return esc(text).replace("年", "年<br>", 1).replace(") ", ")<br>")


def valid_accent(value: str) -> str:
    value = (value or "").strip()
    if re.fullmatch(r"#[0-9a-fA-F]{6}", value):
        return value.lower()
    if re.fullmatch(r"[a-zA-Z]{3,24}", value):
        return value.lower()
    return DEFAULT_ACCENT
@functools.lru_cache(maxsize=16384)
def _parse_tags_cached(value: str) -> tuple:
    parts = re.split(r"[,、;；]", value)
    return tuple(dict.fromkeys(t.strip() for t in parts if t.strip()))


def parse_tags(value) -> list[str]:
    """Split a tag string (comma / Japanese comma / semicolon separated)
    or a list of such strings into a de-duplicated tag list.

    The split is cached: tag aggregate scans parse every distinct
    tag string in the database, which dominated their cost on a
    cache miss.  A fresh list is returned so callers may mutate it."""
    if isinstance(value, (list, tuple)):
        parts = []
        for item in value:
            parts.extend(parse_tags(item))
        return list(dict.fromkeys(parts))
    return list(_parse_tags_cached(value or ""))


def format_tags(tags) -> str:
    return ", ".join(parse_tags(tags))


# Selectable list columns: key -> header label (title column is always shown)
LIST_COLUMNS = {
    "status": "ステータス",
    "priority": "優先度",
    "due": "期限",
    "tags": "タグ",
    "sender": "最新差出人",
    "count": "通数",
    "last_date": "最新日時",
    "snippet": "本文冒頭",
}
DEFAULT_COLUMNS = ["status", "priority", "due", "sender", "count", "last_date", "snippet"]
SOURCE_TYPES = {
    "sylpheed": "Sylpheed",
    "thunderbird": "Thunderbird",
    "becky": "Becky!",
    "outlook": "Outlook",
}


# --------------------------------------------------------------------------
# Data structures
# --------------------------------------------------------------------------

@dataclass
class Source:
    id: int | None
    name: str
    type: str
    path: str
    enabled: bool = True
    exclude_dirs: str = ""
    last_scan_at: str | None = None
    last_scan_result: str | None = None
    last_full_scan_at: str | None = None
    last_full_scan_seconds: float | None = None
    last_full_scan_result: str | None = None
    last_quick_scan_at: str | None = None
    last_quick_scan_seconds: float | None = None
    last_quick_scan_result: str | None = None


@dataclass
class ParsedMail:
    message_id: str = ""
    references: list[str] = field(default_factory=list)
    in_reply_to: str = ""
    subject: str = ""
    sender: str = ""
    recipients: str = ""
    to: str = ""
    cc: str = ""
    headers: list = field(default_factory=list)  # [name, value] pairs
    date_iso: str = ""
    body_text: str = ""
    attachments: list[dict] = field(default_factory=list)  # name, content_type, size


@dataclass
class FoundMessage:
    """One message found by a scanner, with a locator to the original."""

    folder_path: str
    locator: dict
    raw: bytes | None = None          # RFC 822 bytes when available
    parsed: ParsedMail | None = None  # pre-parsed (Outlook PST/MSG)


class SourceError(Exception):
    """Fatal problem with a source (missing path, missing optional library)."""


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------

def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def clean_text(value) -> str:
    if value is None:
        return ""
    text = str(value)
    if any(0xdc80 <= ord(ch) <= 0xdcff for ch in text):
        # Raw 8-bit header bytes (e.g. Shift_JIS written directly in
        # the header) arrive as surrogates; recover the original
        # bytes and decode them instead of losing them.
        text = decode_bytes(text.encode("ascii", "surrogateescape"))
    # Remove any remaining surrogates so SQLite/HTML stay happy.
    text = text.encode("utf-8", "replace").decode("utf-8", "replace")
    return text.replace("\x00", "").strip()


def _decode_score(text: str) -> int:
    score = 0
    for ch in text:
        code = ord(ch)
        if 0x3040 <= code <= 0x30ff or 0x4e00 <= code <= 0x9fff:
            score += 3
        elif 0xff01 <= code <= 0xff60:
            score += 1
        elif code == 0xfffd or code < 0x20 and ch not in "\n\r\t":
            score -= 10
        elif 0xff61 <= code <= 0xff9f or 0xe000 <= code <= 0xf8ff:
            score -= 3
    return score

def _decode_iso2022_lenient(data: bytes) -> str:
    """ISO-2022-JP decoding that also accepts NEC special characters.

    Some senders put characters such as Roman numerals into an
    ISO-2022-JP stream even though they are not in JIS X 0208; the
    pair for such a character is unassigned there but assigned in
    JIS X 0213 / JIS X 0212.  Decode pair by pair and fall back to
    those tables for pairs JIS X 0208 does not have."""
    out = []
    i = 0
    jis = False
    while i < len(data):
        if data[i:i + 1] == b"\x1b":
            seq = data[i:i + 4]
            if seq[:3] in (b"\x1b$B", b"\x1b$@"):
                jis = True
                i += 3
                continue
            if seq[:3] in (b"\x1b(B", b"\x1b(J"):
                jis = False
                i += 3
                continue
            if seq[:4] in (b"\x1b$(C", b"\x1b$(Q", b"\x1b$(O"):
                # Already-designated supplementary plane: let the
                # matching codec handle the rest of this segment.
                end = data.find(b"\x1b", i + 4)
                if end < 0:
                    end = len(data)
                codec = {b"C": "iso2022_jp_2", b"Q": "iso2022_jp_2004",
                         b"O": "iso2022_jp_3"}[seq[3:4]]
                out.append(data[i:end].decode(codec, "replace"))
                i = end
                continue
            i += 1
            continue
        if jis and i + 1 < len(data) and data[i + 1:i + 2] != b"\x1b":
            # Fast path: decode the whole JIS run at once.  The
            # pair-by-pair fallback below is for runs containing a
            # character JIS X 0208 lacks; running it over a whole
            # large body because of one such character took
            # minutes and looked like a frozen scan.
            end = data.find(b"\x1b", i)
            if end < 0:
                end = len(data)
            run = data[i:end]
            if len(run) % 2:
                run = run[:-1]
            try:
                out.append((b"\x1b$B" + run + b"\x1b(B").decode(
                    "iso2022_jp"))
                i += len(run)
                continue
            except UnicodeDecodeError:
                pass
            pair = data[i:i + 2]
            for prefix, codec in ((b"\x1b$B", "iso2022_jp"),
                                  (b"\x1b$(Q", "iso2022_jp_2004"),
                                  (b"\x1b$(C", "iso2022_jp_2")):
                try:
                    out.append((prefix + pair + b"\x1b(B").decode(codec))
                    break
                except UnicodeDecodeError:
                    continue
            else:
                out.append("\ufffd")
            i += 2
            continue
        out.append(data[i:i + 1].decode("ascii", "replace"))
        i += 1
    return "".join(out)


def decode_bytes(data: bytes, charset: str | None = None) -> str:
    """Decode mail bytes, tolerating a wrong declared charset.

    The declared charset is only a hint: some mail declares one
    encoding while the body is written in another, and a wrong
    decoding often succeeds as mojibake.  Try the plausible Japanese
    encodings and keep the most plausible result."""
    if b"\x1b$" in data or b"\x1b(" in data:
        try:
            return data.decode("iso2022_jp")
        except UnicodeDecodeError:
            return _decode_iso2022_lenient(data)
    candidates = []
    for enc in [charset, "utf-8", "iso-2022-jp", "cp932", "euc-jp"]:
        if enc and enc.lower() not in [c.lower() for c in candidates]:
            candidates.append(enc)
    # Scoring every candidate over a multi-MB body is wasted
    # work; a sample decides the encoding just as well, and only
    # the winner is decoded in full.
    sample = data if len(data) <= 65536 else data[:65536]
    best = None
    for index, enc in enumerate(candidates):
        try:
            text = sample.decode(enc)
        except (UnicodeDecodeError, LookupError):
            # A sample cut mid-character fails strict decoding;
            # retry the sample leniently for scoring only.
            try:
                text = sample.decode(enc, "replace")
            except LookupError:
                continue
        # Small bonus for the declared charset and earlier candidates
        # so ties keep the declared interpretation.
        score = _decode_score(text) + (6 if index == 0 and charset else 0) \
            - index
        if best is None or score > best[0]:
            best = (score, text, enc)
    if best is not None:
        if sample is data:
            return best[1]
        try:
            return data.decode(best[2])
        except (UnicodeDecodeError, LookupError):
            return data.decode(best[2], "replace")
    # Broken sequences must never abort a scan.
    for enc in candidates:
        try:
            return data.decode(enc, "replace")
        except LookupError:
            continue
    return data.decode("utf-8", "replace")


_ENCODED_WORD_RE = re.compile(
    r"=\?([^?\s]+)\?([bBqQ])\?([^?]*)\?=")


def _repair_jis_escapes(text: str) -> str:
    """Repair ISO-2022-JP text whose ESC bytes were stripped.

    Some subjects arrive with the escape character lost, leaving the
    JIS shift sequence visible, e.g. $B3X(B for one kanji.  Rebuild
    ESC $ B ... ESC ( B around each run of JIS byte pairs and decode
    it; leave runs that do not decode cleanly untouched."""
    if "$B" not in text and "$@" not in text:
        return text
    out = []
    i = 0
    while i < len(text):
        if text[i:i + 2] in ("$B", "$@"):
            j = i + 2
            pairs = []
            while j + 1 < len(text) + 1 and j + 2 <= len(text):
                pair = text[j:j + 2]
                if len(pair) < 2 or pair in ("(B", "(J"):
                    break
                if not all(0x21 <= ord(c) <= 0x7e for c in pair):
                    break
                pairs.append(pair)
                j += 2
            closed = text[j:j + 2] in ("(B", "(J")
            terminated = closed or j >= len(text) or ord(text[j]) > 0x7e
            if pairs and terminated:
                raw = (b"\x1b" + text[i:i + 2].encode("ascii")
                       + "".join(pairs).encode("ascii") + b"\x1b(B")
                try:
                    decoded = raw.decode("iso2022_jp")
                except UnicodeDecodeError:
                    decoded = ""
                if decoded and "\ufffd" not in decoded:
                    out.append(decoded)
                    if closed:
                        j += 2
                    i = j
                    continue
        out.append(text[i])
        i += 1
    return "".join(out)


def decode_encoded_words(text: str) -> str:
    """Decode any MIME encoded-words left in text.

    The header parser normally decodes these, but some mail (and some
    Outlook/PST subject values) leaves an encoded-word in the middle
    of an otherwise decoded subject, e.g. raw =?ISO-2022-JP?B?...?=
    showing in the list.  Decode those remnants wherever they appear;
    leave anything undecodable untouched."""
    if not text or ("=?" not in text and "$B" not in text
                    and "$@" not in text):
        return text
    text = _repair_jis_escapes(text)
    # A stray "=" soft-break between encoded-words (the ==?== then
    # newline then space =?ISO... shape) is a folding artifact.
    text = re.sub(r"(?<!\?)=\s*\n\s*(?==\?)", "", text)
    # Whitespace between adjacent encoded-words is folding, not text.
    text = re.sub(r"(?<=\?=)\s+(?==\?)", "", text)
    if "=?" not in text:
        return text

    def repl(match):
        charset, encoding, payload = match.groups()
        try:
            if encoding.lower() == "b":
                compact = re.sub(r"\s+", "", payload).rstrip("=")
                compact += "=" * (-len(compact) % 4)
                raw = base64.b64decode(compact, validate=True)
            else:
                raw = quopri.decodestring(
                    payload.replace("_", " ").encode("ascii", "replace"))
        except Exception:
            return match.group(0)
        return decode_bytes(raw, charset)

    return _ENCODED_WORD_RE.sub(repl, text)


def _decode_raw_header(raw_value: str) -> str:
    """Decode a raw header value, including 8-bit bytes written
    directly (Shift_JIS, EUC-JP, raw ISO-2022-JP) without an
    encoded-word wrapper."""
    if any(0xdc80 <= ord(ch) <= 0xdcff for ch in raw_value) \
            or "\x1b" in raw_value:
        text = decode_bytes(raw_value.encode("ascii", "surrogateescape"))
        return decode_encoded_words(clean_text(text))
    return decode_encoded_words(clean_text(raw_value))


def _raw_header_text(msg, name: str):
    """Decoded raw header when it contains 8-bit bytes, else None.
    The parsed header object mangles such bytes before we see them,
    so the raw form is the only place they survive."""
    for key, raw_value in msg.raw_items():
        if key.lower() != name.lower():
            continue
        if any(0xdc80 <= ord(ch) <= 0xdcff for ch in raw_value) \
                or "\x1b" in raw_value:
            return _decode_raw_header(raw_value)
        return None
    return None


def format_address_header(msg, name: str) -> str:
    """Address header as plain text without quoting escapes.

    str() of a parsed address header quotes display names that
    contain special characters and escapes inner double quotes as
    backslash-quote, which showed up literally in the Cc line.
    Format from the parsed addresses instead."""
    raw_text = _raw_header_text(msg, name)
    if raw_text is None:
        for key, raw_value in msg.raw_items():
            if key.lower() == name.lower():
                raw_text = _decode_raw_header(raw_value)
                break
    if raw_text is not None:
        if ":" in raw_text.split("<")[0] and "@" not in raw_text.split(":")[0]:
            # Group syntax: keep the raw text rather than dropping parts.
            return raw_text.replace('\\"', '"')
        parts = []
        for display, spec in getaddresses([raw_text]):
            display = clean_text(display).strip('"')
            spec = clean_text(spec)
            if display and spec:
                parts.append(f"{display} <{spec}>")
            elif spec or display:
                parts.append(spec or display)
        if parts:
            return ", ".join(parts)
        return raw_text.replace('\\"', '"')
    value = msg.get(name)
    # A colon in the address can be parsed as group syntax and parts
    # dropped; keep the raw text in that case.
    groups = getattr(value, "groups", None) or ()
    if getattr(value, "defects", None) or any(
            getattr(g, "display_name", None) for g in groups):
        return decode_encoded_words(safe_header_text(msg, name)).replace('\\"', '"')
    addresses = getattr(value, "addresses", None)
    if addresses:
        parts = []
        for addr in addresses:
            display = clean_text(getattr(addr, "display_name", "") or "")
            spec = clean_text(getattr(addr, "addr_spec", "") or "")
            if display and spec:
                parts.append(f"{display} <{spec}>")
            elif spec or display:
                parts.append(spec or display)
        if parts:
            return ", ".join(parts)
    return decode_encoded_words(safe_header_text(msg, name)).replace('\\"', '"')


def safe_header_text(msg, name: str) -> str:
    """Header value as text; broken encoded-words decode with replacement
    instead of raising (e.g. truncated ISO-2022-JP in Subject/From)."""
    raw_text = _raw_header_text(msg, name)
    if raw_text is not None:
        return raw_text
    value = msg.get(name)
    if value is None:
        return ""
    try:
        return decode_encoded_words(clean_text(str(value)))
    except Exception:
        pass
    for key, raw_value in msg.raw_items():
        if key.lower() != name.lower():
            continue
        try:
            parts = []
            for chunk, charset in decode_header(raw_value):
                if isinstance(chunk, bytes):
                    parts.append(decode_bytes(chunk, charset))
                else:
                    parts.append(chunk)
            return decode_encoded_words(clean_text("".join(parts)))
        except Exception:
            raw = raw_value.encode("ascii", "surrogateescape")
            return clean_text(decode_bytes(raw))
    return ""


class _HTMLToText(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self._skip += 1
        if tag in ("br", "p", "div", "tr", "li"):
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style") and self._skip:
            self._skip -= 1

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)


def html_to_text(markup: str) -> str:
    parser = _HTMLToText()
    try:
        parser.feed(markup)
    except Exception:
        return re.sub(r"<[^>]+>", " ", markup)
    text = "".join(parser.parts)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def normalize_subject(subject: str) -> str:
    text = decode_encoded_words(clean_text(subject))
    while True:
        stripped = re.sub(r"^\s*(re|fw|fwd|返信|転送)\s*(\[\d+\])?\s*[:：]\s*",
                          "", text, flags=re.IGNORECASE)
        if stripped == text:
            return text
        text = stripped


def extract_message_ids(value: str) -> list[str]:
    return [m.strip() for m in re.findall(r"<([^<>]+)>", value or "") if m.strip()]


def parse_date(value: str) -> str:
    if not value:
        return ""
    try:
        dt = parsedate_to_datetime(value)
    except (TypeError, ValueError):
        return ""
    if dt is None:
        return ""
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc).isoformat(timespec="seconds")


def format_date(iso: str) -> str:
    if not iso:
        return ""
    try:
        dt = datetime.fromisoformat(iso)
    except ValueError:
        return iso
    local = dt.astimezone()
    weekday = "月火水木金土日"[local.weekday()]
    return (f"{local.year}年{local.month}月{local.day}日({weekday}) "
            f"{local.hour}時{local.minute:02d}分")


def previous_fiscal_year_start(today) -> str:
    """April 1 of the previous fiscal year (fiscal year starts April)."""
    fiscal_year = today.year if today.month >= 4 else today.year - 1
    return f"{fiscal_year - 1}-04-01"


def case_title(case, mode: str) -> tuple[str, str]:
    """(shown title, tooltip) for latest/first subject display."""
    try:
        latest = decode_encoded_words(case["latest_subject"] or case["title"])
        first = decode_encoded_words(case["first_subject"] or case["title"])
    except (KeyError, IndexError):
        return decode_encoded_words(case["title"]), ""
    if mode == "first":
        return first, (f"最新の件名: {latest}" if latest != first else "")
    return latest, (f"最初の件名: {first}" if first != latest else "")


def encode_headers(pairs) -> bytes:
    """Stored form of the header list: zlib-compressed JSON.

    Headers are bulky and highly repetitive (Received chains and the
    like), so plain JSON was a large share of the database.  The Z1
    prefix marks the compressed form; decode_headers also accepts
    the plain JSON text older versions stored.
    """
    raw = json.dumps(pairs, ensure_ascii=False).encode("utf-8")
    return b"Z1" + zlib.compress(raw, 6)


def decode_headers(value) -> list:
    """Header pairs from the stored form (compressed or legacy JSON)."""
    try:
        if isinstance(value, (bytes, bytearray)):
            data = bytes(value)
            if data[:2] == b"Z1":
                data = zlib.decompress(data[2:])
            pairs = json.loads(data.decode("utf-8"))
        elif value:
            pairs = json.loads(value)
        else:
            return []
    except (ValueError, TypeError, zlib.error, UnicodeDecodeError):
        return []
    if not isinstance(pairs, list):
        return []
    return [[str(p[0]), str(p[1])] for p in pairs
            if isinstance(p, (list, tuple)) and len(p) == 2]


def snippet_from_body(body: str) -> str:
    """List-page body preview, derived at display time.

    This used to be stored per message; deriving it from the body
    prefix the list query already fetches saves the duplicate copy.
    """
    return re.sub(r"\s+", " ", body or "")[:200]


def fmt_bytes(value) -> str:
    try:
        size = float(value)
    except (TypeError, ValueError):
        return str(value)
    for unit in ("bytes", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            if unit == "bytes":
                return f"{int(size):,} bytes"
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"


def fmt_num(value) -> str:
    try:
        return f"{int(value):,}"
    except (TypeError, ValueError):
        return str(value)


def format_elapsed(seconds: int) -> str:
    seconds = max(0, int(seconds))
    hours, rest = divmod(seconds, 3600)
    minutes, secs = divmod(rest, 60)
    if hours:
        return f"{hours}時間{minutes}分{secs}秒"
    if minutes:
        return f"{minutes}分{secs}秒"
    return f"{secs}秒"


def format_scan_duration(seconds) -> str:
    if seconds is None:
        return "所要時間不明"
    if seconds < 1:
        return "1秒未満"
    return format_elapsed(round(seconds))


def scan_record_html(label: str, at, seconds, result) -> str:
    """One full/quick scan record for the sources list."""
    if not at:
        return f"{esc(label)}: 未実施"
    error_note = " エラーあり" if result and "エラー" in result else ""
    return (f"{esc(label)}: {esc(format_date(at))}{error_note}<br>"
            f"<span class='small'>所要時間 "
            f"{esc(format_scan_duration(seconds))}"
            + (f" / {esc(result)}" if result else "")
            + "</span>")


# --------------------------------------------------------------------------
# RFC 822 parsing
# --------------------------------------------------------------------------

def _part_text(part) -> str:
    try:
        payload = part.get_payload(decode=True)
    except Exception:
        payload = None
    if payload:
        return decode_bytes(payload, part.get_content_charset())
    try:
        content = part.get_content()
        if isinstance(content, str):
            return content
        if isinstance(content, bytes):
            return decode_bytes(content, part.get_content_charset())
    except Exception:
        pass
    raw_payload = part.get_payload()
    return raw_payload if isinstance(raw_payload, str) else ""


def safe_filename(part) -> str:
    try:
        return decode_encoded_words(clean_text(part.get_filename()))
    except Exception:
        return ""


def parse_raw_mail(raw: bytes) -> ParsedMail:
    # compat32: policy.default re-parses every header through
    # the header registry on each access, which dominates scan
    # time.  Headers are decoded from their raw form instead.
    msg = BytesParser(policy=policy.compat32).parsebytes(raw)
    parsed = ParsedMail()
    parsed.message_id = (extract_message_ids(safe_header_text(msg, "Message-ID")) or [""])[0]
    parsed.references = extract_message_ids(safe_header_text(msg, "References"))
    in_reply = extract_message_ids(safe_header_text(msg, "In-Reply-To"))
    parsed.in_reply_to = in_reply[0] if in_reply else ""
    parsed.subject = safe_header_text(msg, "Subject") or "(件名なし)"
    parsed.sender = format_address_header(msg, "From")
    parsed.to = format_address_header(msg, "To")
    parsed.cc = format_address_header(msg, "Cc")
    parsed.recipients = ", ".join(v for v in (parsed.to, parsed.cc) if v)
    parsed.headers = [[clean_text(name), _decode_raw_header(raw_value)]
                      for name, raw_value in msg.raw_items()]
    parsed.date_iso = parse_date(safe_header_text(msg, "Date"))

    plain_parts: list[str] = []
    html_parts: list[str] = []
    if msg.is_multipart():
        parts = list(msg.walk())
    else:
        parts = [msg]
    for part in parts:
        if part.is_multipart():
            continue
        content_type = part.get_content_type()
        disposition = safe_header_text(part, "Content-Disposition").lower()
        filename = safe_filename(part)
        if filename or "attachment" in disposition:
            payload = part.get_payload(decode=True) or b""
            parsed.attachments.append({
                "name": filename or "(名前なし)",
                "content_type": content_type,
                "size": len(payload),
            })
        elif content_type == "text/plain":
            plain_parts.append(_part_text(part))
        elif content_type == "text/html":
            html_parts.append(_part_text(part))
    if plain_parts:
        parsed.body_text = "\n".join(p.strip() for p in plain_parts if p.strip())
    elif html_parts:
        parsed.body_text = html_to_text("\n".join(html_parts))
    parsed.body_text = parsed.body_text.strip()
    return parsed


def attachment_bytes_from_raw(raw: bytes, index: int) -> tuple[str, str, bytes] | None:
    # compat32: policy.default re-parses every header through
    # the header registry on each access, which dominates scan
    # time.  Headers are decoded from their raw form instead.
    msg = BytesParser(policy=policy.compat32).parsebytes(raw)
    parts = list(msg.walk()) if msg.is_multipart() else [msg]
    attachments = []
    for part in parts:
        if part.is_multipart():
            continue
        disposition = safe_header_text(part, "Content-Disposition").lower()
        if safe_filename(part) or "attachment" in disposition:
            attachments.append(part)
    if index < 0 or index >= len(attachments):
        return None
    part = attachments[index]
    data = part.get_payload(decode=True) or b""
    name = safe_filename(part) or f"attachment-{index + 1}"
    return name, part.get_content_type(), data


def identity_and_thread(parsed: ParsedMail) -> tuple[str, str, str]:
    """Return (identity_key, thread_key, content_hash)."""
    basis = "\n".join([
        parsed.subject, parsed.sender, parsed.date_iso, parsed.body_text[:4000],
    ])
    content_hash = hashlib.sha256(basis.encode("utf-8", "replace")).hexdigest()
    if parsed.message_id:
        identity = f"mid:{parsed.message_id}"
    else:
        identity = f"hash:{content_hash}"
    if parsed.references:
        thread = f"mid:{parsed.references[0]}"
    elif parsed.in_reply_to:
        thread = f"mid:{parsed.in_reply_to}"
    else:
        thread = identity
    return identity, thread, content_hash


# --------------------------------------------------------------------------
# Scanners: each yields FoundMessage and appends human-readable errors.
# A locator is a JSON-able dict that read_original() can resolve later.
# --------------------------------------------------------------------------

def _rel_folder(root: Path, directory: Path) -> str:
    try:
        rel = directory.relative_to(root)
    except ValueError:
        return directory.name
    parts = [p for p in rel.parts if p not in (".", "")]
    return "/".join(parts) if parts else root.name


def rewrite_path_prefix(value: str, old_root: str, new_root: str) -> str:
    """Replace a leading old_root in a stored path with new_root.

    Matching is case-insensitive and separator-insensitive so a move
    like d:\\mail to e:\\mail rewrites d:\\mail\\inbox\\1 but not
    d:\\mailbox\\1."""
    if not value or not old_root:
        return value
    old = old_root.rstrip("\\/")
    new = new_root.rstrip("\\/")
    normalized = value.replace("\\", "/")
    old_norm = old.replace("\\", "/")
    if normalized.lower() == old_norm.lower():
        return new
    if normalized.lower().startswith(old_norm.lower() + "/"):
        rest = normalized[len(old_norm):]
        sep = "\\" if "\\" in new_root else "/"
        return new + rest.replace("/", sep)
    return value


def parse_exclude_dirs(value: str) -> list[str]:
    """Excluded subdirectories, one per line, relative to the source root.
    A bare name matches a folder of that name at any depth; a path with
    a slash matches that relative path and everything under it."""
    entries = []
    for line in (value or "").splitlines():
        entry = line.strip().replace("\\", "/").strip("/")
        if entry.startswith("./"):
            entry = entry[2:]
        if entry and entry not in entries:
            entries.append(entry)
    return entries


def _is_excluded(rel_path: str, entries: list[str]) -> bool:
    rel = rel_path.strip("/")
    if not rel:
        return False
    parts = rel.split("/")
    for entry in entries:
        if "/" in entry:
            if rel == entry or rel.startswith(entry + "/"):
                return True
        elif entry in parts:
            return True
    return False


def _prune_excluded(root: Path, dirpath: str, dirnames: list[str],
                    source: Source) -> None:
    entries = parse_exclude_dirs(source.exclude_dirs)
    if not entries:
        return
    kept = []
    for name in dirnames:
        try:
            rel = (Path(dirpath) / name).relative_to(root).as_posix()
        except ValueError:
            rel = name
        if not _is_excluded(rel, entries):
            kept.append(name)
    dirnames[:] = kept


# --- Sylpheed (MH format: one numbered file per message) -------------------

def _newer_than(path: Path, since: float | None) -> bool:
    if since is None:
        return True
    try:
        return path.stat().st_mtime > since
    except OSError:
        return True


def scan_sylpheed(source: Source, errors: list[str], since: float | None = None):
    root = Path(source.path).expanduser()
    if not root.is_dir():
        raise SourceError(f"Sylpheed のフォルダが見つかりません: {root}")
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if not d.startswith(".sylpheed")]
        _prune_excluded(root, dirpath, dirnames, source)
        directory = Path(dirpath)
        for name in sorted(filenames):
            if re.fullmatch(r"\d+", name) or name.lower().endswith(".eml"):
                path = directory / name
                if not _newer_than(path, since):
                    continue
                try:
                    raw = path.read_bytes()
                except OSError as exc:
                    errors.append(f"{path}: {exc}")
                    continue
                if not raw.strip():
                    continue
                yield FoundMessage(
                    folder_path=_rel_folder(root, directory),
                    locator={"kind": "file", "path": str(path)},
                    raw=raw,
                )


# --- Thunderbird (mbox files and Maildir) ----------------------------------

_MBOX_FROM = re.compile(
    rb"^From (?:-|\S+@\S+|\S+) (?:Mon|Tue|Wed|Thu|Fri|Sat|Sun) ", re.MULTILINE)


def decode_modified_utf7(name: str) -> str:
    """Decode IMAP modified UTF-7 used in Thunderbird folder file names."""
    def repl(match: re.Match) -> str:
        chunk = match.group(1)
        if chunk == "":
            return "&"
        b64 = chunk.replace(",", "/")
        b64 += "=" * (-len(b64) % 4)
        try:
            return base64.b64decode(b64).decode("utf-16-be")
        except Exception:
            return match.group(0)
    return re.sub(r"&([A-Za-z0-9+,]*)-", repl, name)


def _thunderbird_folder(root: Path, file_path: Path) -> str:
    try:
        rel = file_path.relative_to(root)
    except ValueError:
        rel = Path(file_path.name)
    parts = []
    for part in rel.parts:
        if part.endswith(".sbd"):
            part = part[:-4]
        parts.append(decode_modified_utf7(part))
    return "/".join(parts)


def _iter_mbox(path: Path, errors: list[str]):
    """Yield (offset, raw_bytes) for each message in an mbox file."""
    try:
        data = path.read_bytes()
    except OSError as exc:
        errors.append(f"{path}: {exc}")
        return
    starts = [m.start() for m in _MBOX_FROM.finditer(data)]
    if not starts:
        # A single message without a From_ separator line.
        if b":" in data[:200]:
            yield 0, data
        return
    for i, start in enumerate(starts):
        end = starts[i + 1] if i + 1 < len(starts) else len(data)
        chunk = data[start:end]
        newline = chunk.find(b"\n")
        raw = chunk[newline + 1:] if newline >= 0 else b""
        raw = raw.rstrip(b"\r\n") + b"\n"
        # Skip messages flagged as expunged/deleted in Thunderbird.
        status_match = re.search(rb"(?im)^X-Mozilla-Status:\s*([0-9a-fA-F]+)", raw[:4096])
        if status_match:
            try:
                if int(status_match.group(1), 16) & 0x0008:
                    continue
            except ValueError:
                pass
        yield start, raw


def scan_thunderbird(source: Source, errors: list[str], since: float | None = None):
    root = Path(source.path).expanduser()
    if root.is_file():
        files = [root]
        base = root.parent
    elif root.is_dir():
        files = []
        base = root
        skip_ext = {".msf", ".dat", ".json", ".sqlite", ".mab", ".html",
                    ".css", ".js", ".ini", ".log", ".bak", ".tmp"}
        for dirpath, dirnames, filenames in os.walk(root):
            _prune_excluded(root, dirpath, dirnames, source)
            directory = Path(dirpath)
            # Maildir: messages live in cur/ and new/ subfolders.
            if directory.name in ("cur", "new"):
                folder = _thunderbird_folder(base, directory.parent)
                for name in sorted(filenames):
                    path = directory / name
                    if not _newer_than(path, since):
                        continue
                    try:
                        raw = path.read_bytes()
                    except OSError as exc:
                        errors.append(f"{path}: {exc}")
                        continue
                    if raw.strip():
                        yield FoundMessage(
                            folder_path=folder,
                            locator={"kind": "file", "path": str(path)},
                            raw=raw,
                        )
                dirnames[:] = []
                continue
            for name in sorted(filenames):
                path = directory / name
                if path.suffix.lower() in skip_ext:
                    continue
                if path.suffix == "" or path.suffix.lower() in (".mbox", ".mbx"):
                    files.append(path)
    else:
        raise SourceError(f"Thunderbird のパスが見つかりません: {root}")
    for path in files:
        if not _newer_than(path, since):
            continue
        folder = _thunderbird_folder(base, path)
        for offset, raw in _iter_mbox(path, errors):
            if not raw.strip():
                continue
            yield FoundMessage(
                folder_path=folder,
                locator={"kind": "range", "path": str(path),
                         "offset": offset, "length": len(raw)},
                raw=raw,
            )


# --- Becky! (.bmf files, dot-terminated messages) ---------------------------
# Format confirmed from Mozilla's Becky! importer (nsBeckyMail.cpp):
# messages are concatenated in .bmf files, each terminated by a line that
# contains only ".", body lines starting with ".." are dot-stuffed, and a
# body line "X-Becky-Include: <relative path>" references an attachment
# file stored under the sibling "#Attach" folder.

_BECKY_SKIP_DIRS = {"#attach", "#tml", "addrbook", "#reply", "#forward"}


def _becky_folder(root: Path, directory: Path) -> str:
    try:
        rel = directory.relative_to(root)
    except ValueError:
        rel = Path(directory.name)
    parts = []
    for part in rel.parts:
        if part.lower().endswith(".mb"):
            part = part[:-3]
        part = part.lstrip("!#") or part
        parts.append(part)
    return "/".join(parts) if parts else root.name


def becky_segment_to_raw(segment: bytes, folder_dir: Path) -> bytes:
    """Rebuild RFC 822 bytes from one .bmf message segment."""
    lines = segment.splitlines()
    out: list[bytes] = []
    in_header = True
    for line in lines:
        if in_header:
            out.append(line)
            if line == b"":
                in_header = False
            continue
        if line == b".":
            break
        if line.lower().startswith(b"x-becky-include:"):
            rel = line.split(b":", 1)[1].strip().decode("utf-8", "replace")
            # The reference comes from mail content, so it must not be
            # able to point outside #Attach (../ or an absolute path
            # would import arbitrary local files as an attachment).
            attach_root = (folder_dir / "#Attach").resolve()
            attach = (attach_root / Path(rel.replace("\\", "/"))).resolve()
            if attach != attach_root and attach_root in attach.parents:
                try:
                    out.append(attach.read_bytes().rstrip(b"\r\n"))
                except OSError:
                    pass  # attachment file missing; keep the rest
            continue
        if line.startswith(b".."):
            line = line[1:]
        out.append(line)
    return b"\r\n".join(out) + b"\r\n"


def _iter_bmf(path: Path, errors: list[str]):
    """Yield (offset, segment_bytes) for each message in a .bmf file."""
    try:
        data = path.read_bytes()
    except OSError as exc:
        errors.append(f"{path}: {exc}")
        return
    pos = 0
    length = len(data)
    while pos < length:
        # Skip blank lines between messages.
        while pos < length and data[pos:pos + 1] in (b"\r", b"\n"):
            pos += 1
        if pos >= length:
            break
        start = pos
        in_header = True
        end = length
        cursor = pos
        while cursor < length:
            newline = data.find(b"\n", cursor)
            line_end = length if newline < 0 else newline + 1
            line = data[cursor:line_end].rstrip(b"\r\n")
            if in_header and line == b"":
                in_header = False
            elif not in_header and line == b".":
                end = line_end
                break
            cursor = line_end
        else:
            end = length
        segment = data[start:end]
        if segment.strip():
            yield start, segment
        pos = end


def scan_becky(source: Source, errors: list[str], since: float | None = None):
    root = Path(source.path).expanduser()
    if not root.is_dir():
        raise SourceError(f"Becky! のデータフォルダが見つかりません: {root}")
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d.lower() not in _BECKY_SKIP_DIRS]
        _prune_excluded(root, dirpath, dirnames, source)
        directory = Path(dirpath)
        for name in sorted(filenames):
            if not name.lower().endswith(".bmf"):
                continue
            path = directory / name
            if not _newer_than(path, since):
                continue
            folder = _becky_folder(root, directory)
            for offset, segment in _iter_bmf(path, errors):
                yield FoundMessage(
                    folder_path=folder,
                    locator={"kind": "becky", "path": str(path),
                             "offset": offset, "length": len(segment),
                             "folder_dir": str(directory)},
                    raw=becky_segment_to_raw(segment, directory),
                )


# --- Outlook (PST/OST via optional pypff, or .eml/.msg folders) ------------

def _pst_message_to_parsed(message) -> ParsedMail:
    parsed = ParsedMail()
    headers_raw = getattr(message, "transport_headers", None)
    if headers_raw:
        if isinstance(headers_raw, str):
            headers_raw = headers_raw.encode("utf-8", "replace")
        header_mail = parse_raw_mail(headers_raw + b"\r\n\r\n")
        parsed.message_id = header_mail.message_id
        parsed.references = header_mail.references
        parsed.in_reply_to = header_mail.in_reply_to
        parsed.subject = header_mail.subject
        parsed.sender = header_mail.sender
        parsed.recipients = header_mail.recipients
        parsed.to = header_mail.to
        parsed.cc = header_mail.cc
        parsed.headers = header_mail.headers
        parsed.date_iso = header_mail.date_iso
    if not parsed.subject or parsed.subject == "(件名なし)":
        parsed.subject = decode_encoded_words(clean_text(getattr(message, "subject", ""))) or "(件名なし)"
    if not parsed.sender:
        name = clean_text(getattr(message, "sender_name", ""))
        addr = clean_text(getattr(message, "sender_email_address", ""))
        parsed.sender = f"{name} <{addr}>" if name and addr else (name or addr)
    if not parsed.date_iso:
        for attr in ("delivery_time", "client_submit_time", "creation_time"):
            value = getattr(message, attr, None)
            if isinstance(value, datetime):
                if value.tzinfo is None:
                    value = value.replace(tzinfo=timezone.utc)
                parsed.date_iso = value.astimezone(timezone.utc).isoformat(timespec="seconds")
                break
    body = getattr(message, "plain_text_body", None)
    if body:
        parsed.body_text = decode_bytes(body) if isinstance(body, bytes) else clean_text(body)
    if not parsed.body_text:
        html_body = getattr(message, "html_body", None)
        if html_body:
            text = decode_bytes(html_body) if isinstance(html_body, bytes) else str(html_body)
            parsed.body_text = html_to_text(text)
    parsed.body_text = parsed.body_text.strip()
    try:
        count = int(getattr(message, "number_of_attachments", 0) or 0)
    except (TypeError, ValueError):
        count = 0
    attachments = getattr(message, "attachments", None)
    if attachments is not None:
        try:
            iterator = list(attachments)
        except TypeError:
            iterator = [attachments.get_attachment(i) for i in range(count)] \
                if hasattr(attachments, "get_attachment") else []
        for att in iterator:
            name = clean_text(getattr(att, "name", "")) or "(名前なし)"
            size = getattr(att, "size", 0) or 0
            parsed.attachments.append({
                "name": name,
                "content_type": mimetypes.guess_type(name)[0] or "application/octet-stream",
                "size": int(size),
            })
    return parsed


def _walk_pst_folder(folder, folder_path: str, exclude: list[str] | None = None):
    name = clean_text(getattr(folder, "name", ""))
    current = f"{folder_path}/{name}" if folder_path and name else (name or folder_path)
    if exclude and _is_excluded(current, exclude):
        return
    for message in getattr(folder, "sub_messages", []) or []:
        yield current, message
    for sub in getattr(folder, "sub_folders", []) or []:
        yield from _walk_pst_folder(sub, current, exclude)


def _open_pst(path: Path):
    try:
        import pypff  # type: ignore
    except ImportError as exc:
        raise SourceError(
            "Outlook の PST/OST を読むには pypff が必要です。"
            "Windows では `pip install libpff-python-windows`、"
            "それ以外では `pip install libpff-python` を実行してください。"
        ) from exc
    pst = pypff.file()
    pst.open(str(path))
    return pst


def scan_outlook(source: Source, errors: list[str], since: float | None = None):
    root = Path(source.path).expanduser()
    if root.is_file() and root.suffix.lower() in (".pst", ".ost"):
        if not _newer_than(root, since):
            return
        pst = _open_pst(root)
        try:
            root_folder = pst.get_root_folder()
            for folder_path, message in _walk_pst_folder(root_folder, "",
                                 parse_exclude_dirs(source.exclude_dirs)):
                parsed = _pst_message_to_parsed(message)
                yield FoundMessage(
                    folder_path=folder_path or root.name,
                    locator={"kind": "pst", "path": str(root),
                             "folder_path": folder_path,
                             "identifier": getattr(message, "identifier", None),
                             "internet_message_id": parsed.message_id},
                    parsed=parsed,
                )
        finally:
            try:
                pst.close()
            except Exception:
                pass
        return
    if root.is_dir():
        for dirpath, _dirnames, filenames in os.walk(root):
            _prune_excluded(root, dirpath, _dirnames, source)
            directory = Path(dirpath)
            for name in sorted(filenames):
                path = directory / name
                if not _newer_than(path, since):
                    continue
                suffix = path.suffix.lower()
                if suffix == ".eml":
                    try:
                        raw = path.read_bytes()
                    except OSError as exc:
                        errors.append(f"{path}: {exc}")
                        continue
                    yield FoundMessage(
                        folder_path=_rel_folder(root, directory),
                        locator={"kind": "file", "path": str(path)},
                        raw=raw,
                    )
                elif suffix == ".msg":
                    yield FoundMessage(
                        folder_path=_rel_folder(root, directory),
                        locator={"kind": "msg", "path": str(path)},
                        parsed=_parse_msg_file(path, errors),
                    )
        return
    raise SourceError(f"Outlook のパスが見つかりません: {root}")


def _parse_msg_file(path: Path, errors: list[str]) -> ParsedMail:
    try:
        import extract_msg  # type: ignore
    except ImportError:
        errors.append(
            f"{path}: .msg を読むには extract-msg が必要です "
            "(`pip install extract-msg`)")
        return ParsedMail(subject=f"(未解析: {path.name})")
    parsed = ParsedMail()
    try:
        with extract_msg.Message(str(path)) as msg:
            parsed.subject = decode_encoded_words(clean_text(getattr(msg, "subject", ""))) or "(件名なし)"
            parsed.sender = clean_text(getattr(msg, "sender", ""))
            parsed.to = clean_text(getattr(msg, "to", ""))
            parsed.cc = clean_text(getattr(msg, "cc", ""))
            parsed.recipients = ", ".join(
                v for v in (parsed.to, parsed.cc) if v)
            date_value = getattr(msg, "date", None)
            if isinstance(date_value, datetime):
                if date_value.tzinfo is None:
                    date_value = date_value.replace(tzinfo=timezone.utc)
                parsed.date_iso = date_value.astimezone(timezone.utc).isoformat(timespec="seconds")
            message_id = clean_text(getattr(msg, "messageId", "") or
                                    getattr(msg, "message_id", ""))
            parsed.message_id = (extract_message_ids(message_id) or [message_id])[0]
            parsed.body_text = clean_text(getattr(msg, "body", ""))
            for att in getattr(msg, "attachments", []) or []:
                name = clean_text(getattr(att, "longFilename", "") or
                                  getattr(att, "shortFilename", "")) or "(名前なし)"
                data = getattr(att, "data", b"") or b""
                parsed.attachments.append({
                    "name": name,
                    "content_type": mimetypes.guess_type(name)[0] or "application/octet-stream",
                    "size": len(data) if isinstance(data, (bytes, bytearray)) else 0,
                })
    except Exception as exc:  # extract-msg raises various errors
        errors.append(f"{path}: {exc}")
        parsed.subject = f"(未解析: {path.name})"
    return parsed


SCANNERS = {
    "sylpheed": scan_sylpheed,
    "thunderbird": scan_thunderbird,
    "becky": scan_becky,
    "outlook": scan_outlook,
}

def _count_mbox_messages(path: Path) -> int:
    count = 0
    tail = b""
    with open(path, "rb") as fh:
        while True:
            chunk = fh.read(8 * 1024 * 1024)
            if not chunk:
                break
            data = tail + chunk
            count += len(_MBOX_FROM.findall(data))
            tail = data[-128:]
    return count


def count_source_messages(source: Source, since: float | None = None) -> int | None:
    """Best-effort total message count for progress display (None=unknown)."""
    root = Path(source.path).expanduser()
    try:
        if source.type == "sylpheed":
            total = 0
            for dirpath, dirnames, filenames in os.walk(root):
                dirnames[:] = [d for d in dirnames
                               if not d.startswith(".sylpheed")]
                _prune_excluded(root, dirpath, dirnames, source)
                total += sum(1 for name in filenames
                             if (re.fullmatch(r"\d+", name)
                                 or name.lower().endswith(".eml"))
                             and _newer_than(Path(dirpath) / name, since))
            return total
        if source.type == "thunderbird":
            if root.is_file():
                return _count_mbox_messages(root) if _newer_than(root, since) else 0
            skip_ext = {".msf", ".dat", ".json", ".sqlite", ".mab", ".html",
                        ".css", ".js", ".ini", ".log", ".bak", ".tmp"}
            total = 0
            for dirpath, dirnames, filenames in os.walk(root):
                _prune_excluded(root, dirpath, dirnames, source)
                directory = Path(dirpath)
                if directory.name in ("cur", "new"):
                    total += sum(1 for name in filenames
                                 if _newer_than(directory / name, since))
                    dirnames[:] = []
                    continue
                for name in filenames:
                    path = directory / name
                    if path.suffix.lower() in skip_ext:
                        continue
                    if (path.suffix == "" or path.suffix.lower() in (".mbox", ".mbx")) \
                            and _newer_than(path, since):
                        total += _count_mbox_messages(path)
            return total
        if source.type == "becky":
            total = 0
            for dirpath, dirnames, filenames in os.walk(root):
                dirnames[:] = [d for d in dirnames
                               if d.lower() not in _BECKY_SKIP_DIRS]
                _prune_excluded(root, dirpath, dirnames, source)
                for name in filenames:
                    if name.lower().endswith(".bmf") and _newer_than(
                            Path(dirpath) / name, since):
                        data = (Path(dirpath) / name).read_bytes()
                        total += data.count(b"\n.\r\n") + data.count(b"\n.\n")
            return total
        if source.type == "outlook":
            if root.is_dir():
                total = 0
                for dirpath, dirnames, filenames in os.walk(root):
                    _prune_excluded(root, dirpath, dirnames, source)
                    total += sum(1 for name in filenames
                                 if name.lower().endswith((".eml", ".msg"))
                                 and _newer_than(Path(dirpath) / name, since))
                return total
            if not _newer_than(root, since):
                return 0
            pst = _open_pst(root)
            try:
                return sum(1 for _ in _walk_pst_folder(
                    pst.get_root_folder(), "",
                    parse_exclude_dirs(source.exclude_dirs)))
            finally:
                try:
                    pst.close()
                except Exception:
                    pass
    except Exception:
        return None
    return None



def read_original_raw(locator: dict) -> bytes | None:
    """Return RFC 822 bytes for file/range/becky locators, else None."""
    kind = locator.get("kind")
    try:
        if kind == "file":
            return Path(locator["path"]).read_bytes()
        if kind == "range":
            with open(locator["path"], "rb") as fh:
                fh.seek(int(locator["offset"]))
                data = fh.read(int(locator["length"]) + 4096)
            # The stored length covers the message body; re-split to be safe
            # when the mbox changed since the scan.
            newline = data.find(b"\n")
            if data.startswith(b"From ") and newline >= 0:
                data = data[newline + 1:]
            return data[: int(locator["length"])] if len(data) > int(locator["length"]) else data
        if kind == "becky":
            with open(locator["path"], "rb") as fh:
                fh.seek(int(locator["offset"]))
                segment = fh.read(int(locator["length"]))
            return becky_segment_to_raw(segment, Path(locator["folder_dir"]))
    except OSError:
        return None
    return None


def read_original_attachment(locator: dict, index: int) -> tuple[str, str, bytes] | None:
    kind = locator.get("kind")
    if kind in ("file", "range", "becky"):
        raw = read_original_raw(locator)
        return attachment_bytes_from_raw(raw, index) if raw else None
    if kind == "pst":
        pst = _open_pst(Path(locator["path"]))
        try:
            target_id = locator.get("internet_message_id") or ""
            target_identifier = locator.get("identifier")
            for _folder, message in _walk_pst_folder(pst.get_root_folder(), ""):
                parsed = _pst_message_to_parsed(message)
                if (target_id and parsed.message_id == target_id) or \
                        (target_identifier is not None and
                         getattr(message, "identifier", None) == target_identifier):
                    attachments = getattr(message, "attachments", None)
                    items = list(attachments) if attachments is not None else []
                    if index < 0 or index >= len(items):
                        return None
                    att = items[index]
                    name = clean_text(getattr(att, "name", "")) or f"attachment-{index + 1}"
                    size = int(getattr(att, "size", 0) or 0)
                    data = b""
                    if hasattr(att, "read_buffer"):
                        try:
                            att.seek_offset(0)
                        except Exception:
                            pass
                        data = att.read_buffer(size) or b""
                    elif hasattr(att, "get_data"):
                        data = att.get_data() or b""
                    elif hasattr(att, "data"):
                        data = att.data or b""
                    if isinstance(data, str):
                        data = data.encode("utf-8", "replace")
                    return (name,
                            mimetypes.guess_type(name)[0] or "application/octet-stream",
                            data)
            return None
        finally:
            try:
                pst.close()
            except Exception:
                pass
    if kind == "msg":
        try:
            import extract_msg  # type: ignore
        except ImportError:
            return None
        try:
            with extract_msg.Message(locator["path"]) as msg:
                attachments = list(getattr(msg, "attachments", []) or [])
                if index < 0 or index >= len(attachments):
                    return None
                att = attachments[index]
                name = clean_text(getattr(att, "longFilename", "") or
                                  getattr(att, "shortFilename", "")) or f"attachment-{index + 1}"
                data = getattr(att, "data", b"") or b""
                return (name,
                        mimetypes.guess_type(name)[0] or "application/octet-stream",
                        bytes(data))
        except Exception:
            return None
    return None


# --------------------------------------------------------------------------
# Database
# --------------------------------------------------------------------------

SCHEMA = """
CREATE TABLE IF NOT EXISTS sources (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL,
    type TEXT NOT NULL,
    path TEXT NOT NULL,
    enabled INTEGER NOT NULL DEFAULT 1,
    exclude_dirs TEXT NOT NULL DEFAULT '',
    last_scan_at TEXT,
    last_scan_result TEXT,
    last_full_scan_at TEXT,
    last_full_scan_seconds REAL,
    last_full_scan_result TEXT,
    last_quick_scan_at TEXT,
    last_quick_scan_seconds REAL,
    last_quick_scan_result TEXT
);
CREATE TABLE IF NOT EXISTS cases (
    id INTEGER PRIMARY KEY,
    thread_key TEXT NOT NULL UNIQUE,
    title TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT '未対応',
    priority TEXT NOT NULL DEFAULT '中',
    due_date TEXT,
    memo TEXT NOT NULL DEFAULT '',
    tags TEXT NOT NULL DEFAULT '',
    new_flag INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    last_message_at TEXT
);
CREATE TABLE IF NOT EXISTS messages (
    id INTEGER PRIMARY KEY,
    identity_key TEXT NOT NULL UNIQUE,
    message_id TEXT NOT NULL DEFAULT '',
    content_hash TEXT NOT NULL DEFAULT '',
    case_id INTEGER NOT NULL REFERENCES cases(id),
    subject TEXT NOT NULL DEFAULT '',
    sender TEXT NOT NULL DEFAULT '',
    recipients TEXT NOT NULL DEFAULT '',
    to_text TEXT NOT NULL DEFAULT '',
    cc_text TEXT NOT NULL DEFAULT '',
    headers_json TEXT NOT NULL DEFAULT '[]',
    date_iso TEXT NOT NULL DEFAULT '',
    body_text TEXT NOT NULL DEFAULT '',
    snippet TEXT NOT NULL DEFAULT '',
    attachments_json TEXT NOT NULL DEFAULT '[]',
    first_seen_at TEXT NOT NULL,
    last_seen_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS locations (
    id INTEGER PRIMARY KEY,
    message_id INTEGER NOT NULL REFERENCES messages(id),
    source_id INTEGER NOT NULL REFERENCES sources(id),
    folder_path TEXT NOT NULL DEFAULT '',
    container TEXT NOT NULL DEFAULT '',
    locator_json TEXT NOT NULL DEFAULT '{}',
    present INTEGER NOT NULL DEFAULT 1,
    last_seen_at TEXT NOT NULL,
    UNIQUE(message_id, source_id, folder_path, container)
);
CREATE INDEX IF NOT EXISTS idx_messages_case ON messages(case_id);
CREATE INDEX IF NOT EXISTS idx_locations_source ON locations(source_id, present);
CREATE INDEX IF NOT EXISTS idx_locations_message ON locations(message_id, present);
CREATE INDEX IF NOT EXISTS idx_messages_date ON messages(date_iso);
CREATE INDEX IF NOT EXISTS idx_messages_case_date ON messages(case_id, date_iso);
CREATE INDEX IF NOT EXISTS idx_cases_order ON cases(new_flag DESC, last_message_at DESC);
CREATE INDEX IF NOT EXISTS idx_cases_last ON cases(last_message_at DESC, id DESC);
CREATE INDEX IF NOT EXISTS idx_cases_status ON cases(status, last_message_at DESC);
CREATE INDEX IF NOT EXISTS idx_cases_list_order ON cases(
    new_flag DESC,
    (CASE status WHEN '未対応' THEN 0 WHEN '対応中' THEN 1
         WHEN '保留' THEN 2 ELSE 3 END),
    (CASE priority WHEN '高' THEN 0 WHEN '中' THEN 1
         WHEN '低' THEN 2 ELSE 3 END),
    (COALESCE(due_date, '9999-12-31')),
    last_message_at DESC, id DESC);
CREATE INDEX IF NOT EXISTS idx_cases_tags ON cases(tags) WHERE tags <> '';
CREATE INDEX IF NOT EXISTS idx_cases_tags_status
    ON cases(tags, status) WHERE tags <> '';
CREATE INDEX IF NOT EXISTS idx_cases_stats
    ON cases(status, new_flag, due_date);
CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS case_aliases (
    thread_key TEXT PRIMARY KEY,
    case_id INTEGER NOT NULL REFERENCES cases(id)
);
CREATE TABLE IF NOT EXISTS tag_rules (
    id INTEGER PRIMARY KEY,
    tag TEXT NOT NULL,
    field TEXT NOT NULL DEFAULT 'all',
    keyword TEXT NOT NULL,
    regex INTEGER NOT NULL DEFAULT 0,
    cond_json TEXT NOT NULL DEFAULT '',
    set_status TEXT NOT NULL DEFAULT '',
    enabled INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS allowed_ips (
    id INTEGER PRIMARY KEY,
    network TEXT NOT NULL UNIQUE,
    note TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
);
-- Aggregate epoch: bumped by triggers whenever a write can change
-- the list-page aggregates (stats, default count, tag tallies).
-- A persisted aggregate snapshot (see Store._save_agg_snapshot) is
-- trusted on the next launch only while the epoch is unchanged, so
-- the first page does not have to rescan a multi-GB database just
-- to count cases.  Writes that cannot affect the aggregates --
-- header compression, snippet clearing, title sync, priority and
-- memo edits, location moves -- do not bump it.
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_cases_insert
AFTER INSERT ON cases BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_cases_delete
AFTER DELETE ON cases BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_cases_update
AFTER UPDATE OF status, tags, new_flag, due_date ON cases
WHEN OLD.status <> NEW.status OR OLD.tags <> NEW.tags
  OR OLD.new_flag <> NEW.new_flag
  OR OLD.due_date IS NOT NEW.due_date BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_messages_insert
AFTER INSERT ON messages BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_messages_delete
AFTER DELETE ON messages BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_messages_update
AFTER UPDATE OF case_id, date_iso ON messages
WHEN OLD.case_id <> NEW.case_id OR OLD.date_iso <> NEW.date_iso BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_tag_rules_insert
AFTER INSERT ON tag_rules BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_tag_rules_delete
AFTER DELETE ON tag_rules BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
CREATE TRIGGER IF NOT EXISTS trg_agg_epoch_tag_rules_update
AFTER UPDATE OF tag ON tag_rules
WHEN OLD.tag <> NEW.tag BEGIN
    INSERT INTO settings(key, value) VALUES ('agg_epoch', '1')
    ON CONFLICT(key) DO UPDATE SET value = CAST(value AS INTEGER) + 1;
END;
"""


def default_data_dir() -> Path:
    script_dir = Path(__file__).resolve().parent
    candidate = script_dir / "data"
    try:
        candidate.mkdir(parents=True, exist_ok=True)
        probe = candidate / ".write-test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return candidate
    except OSError:
        base = os.environ.get("LOCALAPPDATA") or str(Path.home())
        fallback = Path(base) / "MailCaseManager"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


COND_FIELDS = [
    ("keyword", "全体(件名・差出人・宛先・本文)"),
    ("subject", "件名"),
    ("sender", "差出人"),
    ("to", "To"),
    ("cc", "Cc"),
    ("recipients", "ToまたはCc"),
    ("body", "本文"),
    ("attachment", "添付ファイル名"),
    ("folder", "フォルダ名"),
]


def split_cond_terms(value: str) -> list[str]:
    """Split a condition field into space-separated terms.

    A double-quoted stretch is one term even when it contains
    spaces; inside quotes, \\" is a literal quote.  An unclosed
    quote takes the rest of the value as one term."""
    terms: list[str] = []
    current: list[str] = []
    in_quotes = False
    started = False
    chars = list(value or "")
    index = 0
    while index < len(chars):
        char = chars[index]
        if in_quotes:
            if char == "\\" and index + 1 < len(chars) \
                    and chars[index + 1] == '"':
                current.append('"')
                index += 2
                continue
            if char == '"':
                in_quotes = False
            else:
                current.append(char)
        elif char == '"':
            in_quotes = True
            started = True
        elif char.isspace():
            if started or current:
                term = "".join(current)
                if term:
                    terms.append(term)
                current = []
                started = False
        else:
            current.append(char)
            started = True
        index += 1
    term = "".join(current)
    if term:
        terms.append(term)
    return terms


def cond_terms(cond: dict, key: str) -> list[str]:
    """Terms for one condition field.

    Conditions saved before multi-term support have no
    multi_terms marker and no per-field joiner; their value is
    one phrase, spaces included, exactly as it behaved when
    saved.  A regex is likewise always one whole pattern."""
    value = (cond.get(key) or "").strip()
    if not value:
        return []
    if cond.get("regex"):
        return [value]
    if cond.get("multi_terms") or f"{key}_terms_joiner" in cond:
        return split_cond_terms(value)
    return [value]


def cond_terms_joiner(cond: dict, key: str) -> str:
    """How the terms inside one field combine: 'AND' or 'OR'."""
    return "OR" if cond.get(f"{key}_terms_joiner") == "OR" else "AND"


def cond_from_form(form: dict) -> dict:
    """Advanced-search-style condition dict from form fields."""
    cond = {key: (form.get(key) or "").strip() for key, _ in COND_FIELDS}
    cond["header_name"] = (form.get("header_name") or "").strip()
    cond["header_value"] = (form.get("header_value") or "").strip()
    cond["joiner"] = "OR" if form.get("joiner") == "OR" else "AND"
    cond["regex"] = form.get("regex") == "1"
    cond["case_sensitive"] = form.get("case_sensitive") == "1"
    # Multi-term fields: space-separated terms per field, each
    # field choosing whether all terms or any term must match.
    # The marker distinguishes these from conditions saved
    # before multi-term support, whose spaces are one phrase.
    cond["multi_terms"] = True
    for key, _label in COND_FIELDS + [("header_value", "")]:
        mode = form.get(f"{key}_match")
        cond[f"{key}_match"] = (
            mode if mode in ("exact", "exclude") else "partial")
        cond[f"{key}_terms_joiner"] = (
            "OR" if form.get(f"{key}_terms_joiner") == "OR" else "AND")
    return cond


def validate_cond(cond: dict) -> None:
    """Raise ValueError unless the condition specifies something valid."""
    values = [cond.get(key) or "" for key, _ in COND_FIELDS]
    has_terms = any(cond_terms(cond, key) for key, _ in COND_FIELDS)
    if not has_terms and not (cond.get("header_name")
                              and cond_terms(cond, "header_value")):
        raise ValueError("条件を1つ以上指定してください")
    positive = any(
        cond_terms(cond, key) and cond.get(f"{key}_match") != "exclude"
        for key, _label in COND_FIELDS)
    if cond.get("header_name") and cond_terms(cond, "header_value") \
            and cond.get("header_value_match") != "exclude":
        positive = True
    if not positive:
        raise ValueError(
            "「含まれない」条件だけでは指定できません。"
            "含まれる条件も指定してください")
    if cond.get("header_value") and not re.fullmatch(
            r"[!#$%&'*+\-.^_`|~0-9A-Za-z]+", cond.get("header_name") or ""):
        raise ValueError(f"ヘッダ名が不正です: {cond.get('header_name')}")
    if cond.get("regex"):
        for value in values + [cond.get("header_value") or ""]:
            if value:
                try:
                    re.compile(value)
                except re.error as exc:
                    raise ValueError(f"正規表現が不正です: {exc}") from exc


def _cond_field_summary(cond: dict, key: str, label: str) -> str:
    terms = cond_terms(cond, key)
    if len(terms) > 1:
        inner = " / " if cond_terms_joiner(cond, key) == "OR" else " + "
        text = f"{label}: [{inner.join(terms)}]"
    else:
        text = f"{label}: {cond.get(key, '')}"
    if cond.get(f"{key}_match") == "exclude":
        text += " (含まれない)"
    elif not cond.get("regex") and cond.get(f"{key}_match") == "exact":
        text += " (完全一致)"
    return text


def cond_summary(cond: dict) -> str:
    parts = [_cond_field_summary(cond, key, label)
             for key, label in COND_FIELDS if cond_terms(cond, key)]
    if cond.get("header_name") and cond_terms(cond, "header_value"):
        parts.append(_cond_field_summary(
            cond, "header_value", cond["header_name"]))
    joiner = " / " if cond.get("joiner") == "OR" else " + "
    text = joiner.join(parts)
    if cond.get("regex"):
        text += " (正規表現)"
    if cond.get("case_sensitive"):
        text += " (大文字小文字を区別)"
    return text


def cond_match_select_html(values: dict, key: str) -> str:
    mode = values.get(f"{key}_match", "partial")
    options = "".join(
        f"<option value='{v}'{' selected' if mode == v else ''}>{label}</option>"
        for v, label in (("partial", "部分一致"), ("exact", "完全一致"),
                     ("exclude", "含まれない")))
    return f"<select name='{key}_match' title='一致方法'>{options}</select>"


def cond_terms_joiner_select_html(values: dict, key: str) -> str:
    mode = values.get(f"{key}_terms_joiner", "AND")
    options = "".join(
        f"<option value='{v}'{' selected' if mode == v else ''}>{label}</option>"
        for v, label in (("AND", "全て一致"), ("OR", "どれか一致")))
    return (f"<select name='{key}_terms_joiner' "
            f"title='複数語の組み合わせ'>{options}</select>")


def cond_inputs_html(values: dict | None = None) -> str:
    """Form inputs for an advanced-search-style condition."""
    values = values or {}
    rows = "".join(
        f"<label>{label} <input name='{key}' size='36' "
        f"value=\"{esc(values.get(key, ''))}\"></label> "
        + cond_match_select_html(values, key) + " "
        + cond_terms_joiner_select_html(values, key) + "<br>"
        for key, label in COND_FIELDS)
    joiner = values.get("joiner", "AND")
    joiner_options = "".join(
        f"<option value='{v}'{' selected' if joiner == v else ''}>{label}</option>"
        for v, label in (("AND", "すべての条件に一致(AND)"),
                         ("OR", "いずれかの条件に一致(OR)")))
    regex_mark = " checked" if values.get("regex") else ""
    case_mark = " checked" if values.get("case_sensitive") else ""
    return (
        rows
        + f"<label>任意ヘッダ <input name='header_name' size='22' "
          f"list='header-names' placeholder='例: X-Mailer' "
          f"value=\"{esc(values.get('header_name', ''))}\"></label> "
          f"<label>の値 <input name='header_value' size='32' "
          f"value=\"{esc(values.get('header_value', ''))}\"></label> "
          + cond_match_select_html(values, "header_value") + " "
          + cond_terms_joiner_select_html(values, "header_value")
          + "<br><span class='small'>各項目にスペース区切りで複数語を"
            "指定でき、項目ごとに全て一致かどれか一致かを選べます。"
            "スペースを含む語は二重引用符で囲んでください。"
            "各項目では「含まれない」も選べますが、"
            "「含まれない」だけの条件は指定できません。"
            "正規表現を使う場合は全体が一つのパターンになります。"
            "</span><br>"
          f"<label>条件の組み合わせ <select name='joiner'>"
          f"{joiner_options}</select></label> "
          f"<label><input type='checkbox' name='regex' value='1'{regex_mark}> "
          f"正規表現を使う</label> "
          f"<label><input type='checkbox' name='case_sensitive' value='1'"
          f"{case_mark}> 大文字小文字を区別</label>")


def _lower_thread_priority() -> None:
    """Run the calling background thread below normal priority.

    Migration, index refill and aggregate prewarming compete with
    the first page load for disk and CPU on a multi-GB mailbox;
    on Windows, below-normal priority lets foreground page loads
    win that contention.  No-op elsewhere."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        # THREAD_PRIORITY_BELOW_NORMAL = -1
        kernel32.SetThreadPriority(kernel32.GetCurrentThread(), -1)
    except Exception:
        pass



class BackgroundWorkRunning(ValueError):
    """Optimization was refused because background work is running.

    This is a wait-and-retry state, not a failure, so the UI
    words it that way instead of reporting an optimization error.
    """

class Store:
    # Seconds background migration / index refill wait after
    # startup before touching the disk, so the first page load
    # gets the disk to itself.  wait_*() cancels the wait.
    BACKGROUND_DELAY = 30.0

    def __init__(self, data_dir: Path,
                 background_delay: float | None = None):
        self.data_dir = data_dir
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = self.data_dir / "mail_cases.sqlite3"
        self.conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        # WAL + NORMAL synchronous: scans commit in batches, and a
        # power loss can at worst lose the last batch, which the next
        # scan re-imports.  Much faster than fsync per message.
        try:
            self.conn.execute("PRAGMA journal_mode = WAL")
            self.conn.execute("PRAGMA synchronous = NORMAL")
            # Keep the -wal file from staying huge after a big scan;
            # checkpoints also run explicitly at scan end and exit.
            self.conn.execute("PRAGMA journal_size_limit = 8388608")
            self.conn.execute("PRAGMA busy_timeout = 30000")
            # The default page cache (2MB) is tiny next to a
            # multi-GB mailbox: the first list page after startup
            # re-reads the case/message indexes from disk.  A
            # larger cache plus mmap keeps those index pages
            # resident across page loads.
            self.conn.execute("PRAGMA cache_size = -131072")
            self.conn.execute("PRAGMA mmap_size = 268435456")
            self.conn.execute("PRAGMA temp_store = MEMORY")
        except sqlite3.Error:
            pass
        # Compiled-pattern cache: REGEXP/REGEXPI run once per row, so
        # recompiling (or even re-looking-up) the pattern each time is
        # measurable on a full scan.
        self._regex_cache: dict = {}
        self._register_functions(self.conn)
        # Top-page search runs the same message search twice (count and
        # list); cache the ids until a scan changes the messages.
        self._search_cache: dict = {}
        self._search_generation = 0
        # Read-through cache for list-page aggregates (case count,
        # stats, tag tallies).  Keyed by the connection's total
        # change count, so any write through this connection --
        # scan, status change, tagging, deletion -- invalidates
        # every entry without each write path having to remember.
        # Returning from a case page to the list then reuses the
        # aggregates instead of rescanning all cases.
        self._agg_cache: dict = {}
        self._agg_cache_changes = -1
        # Aggregate keys currently being computed (by a page load or
        # the prewarm thread), so a second request for the same
        # aggregate waits for that result instead of running the
        # same cold scan again and doubling the disk contention.
        self._agg_inflight: dict = {}
        # Bumped by small writes that adjust the cache in place,
        # so an aggregate computed across such a write is not
        # stored over the adjustment.
        self._agg_generation = 0
        # Aggregate epoch (see the trg_agg_epoch_* triggers) each
        # cache entry was computed at.  Entries whose epoch still
        # matches the database can be persisted as a snapshot and
        # restored on the next launch.
        self._agg_cache_epoch: dict = {}
        self._snapshot_timer: threading.Timer | None = None
        self._settings_cache: dict | None = None
        self._tag_rules_cache = None
        self.fts_trigram = False
        self._fts_trigram_capable = False
        self._fts_external = False
        self._fts_rebuild_needed = False
        self._fts_reset_needed = False
        self._fts_rebuilding = False
        # Messages changed while the index refills in the background:
        # id -> the indexed values before the change (None for a mail
        # that was not indexed yet).  The old values are needed to
        # remove stale terms from an external-content index, whose
        # plain DELETE reads the already-updated content row.
        self._fts_dirty: dict[int, tuple | None] = {}
        self._fts_rebuild_thread: threading.Thread | None = None
        self._storage_migrating = False
        self._storage_thread: threading.Thread | None = None
        self._prewarm_thread: threading.Thread | None = None
        self._background_delay = (self.BACKGROUND_DELAY
                                  if background_delay is None
                                  else background_delay)
        self._background_wake = threading.Event()
        self._scan_active = 0
        # Visible state of the background index refill / storage
        # migration, shown on the sources page so the user can
        # tell whether they are still running (optimization is
        # refused meanwhile) and how far they have got.  Guarded
        # by its own lock: the status must stay readable while
        # optimization holds the store lock.
        self._bg_lock = threading.Lock()
        self._bg_status = {
            "fts": {"state": "done", "done": 0, "total": 0},
            "storage": {"state": "done", "done": 0, "total": 0},
        }
        self.lock = threading.RLock()
        with self.lock:
            self.conn.executescript(SCHEMA)
            # Columns added after the first release.
            for table, column, ddl in (
                    ("sources", "exclude_dirs",
                     "ALTER TABLE sources ADD COLUMN exclude_dirs "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("sources", "last_full_scan_at",
                     "ALTER TABLE sources ADD COLUMN "
                     "last_full_scan_at TEXT"),
                    ("sources", "last_full_scan_seconds",
                     "ALTER TABLE sources ADD COLUMN "
                     "last_full_scan_seconds REAL"),
                    ("sources", "last_full_scan_result",
                     "ALTER TABLE sources ADD COLUMN "
                     "last_full_scan_result TEXT"),
                    ("sources", "last_quick_scan_at",
                     "ALTER TABLE sources ADD COLUMN "
                     "last_quick_scan_at TEXT"),
                    ("sources", "last_quick_scan_seconds",
                     "ALTER TABLE sources ADD COLUMN "
                     "last_quick_scan_seconds REAL"),
                    ("sources", "last_quick_scan_result",
                     "ALTER TABLE sources ADD COLUMN "
                     "last_quick_scan_result TEXT"),
                    ("messages", "to_text",
                     "ALTER TABLE messages ADD COLUMN to_text "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("messages", "cc_text",
                     "ALTER TABLE messages ADD COLUMN cc_text "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("messages", "headers_json",
                     "ALTER TABLE messages ADD COLUMN headers_json "
                     "TEXT NOT NULL DEFAULT '[]'"),
                    ("tag_rules", "cond_json",
                     "ALTER TABLE tag_rules ADD COLUMN cond_json "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("tag_rules", "set_status",
                     "ALTER TABLE tag_rules ADD COLUMN set_status "
                     "TEXT NOT NULL DEFAULT ''")):
                cols = [r[1] for r in self.conn.execute(
                    f"PRAGMA table_info({table})")]
                if column not in cols:
                    self.conn.execute(ddl)
            # Carry the single legacy scan record over to the
            # full/quick split where possible.  The legacy time
            # was the scan start and its duration is unknown, so
            # only the time and result move across.  Rows that
            # already have a split record are left alone.
            self.conn.execute(
                "UPDATE sources SET last_quick_scan_at = last_scan_at, "
                "last_quick_scan_result = last_scan_result "
                "WHERE last_full_scan_at IS NULL "
                "AND last_quick_scan_at IS NULL "
                "AND last_scan_at IS NOT NULL "
                "AND last_scan_result LIKE 'クイックスキャン:%'")
            self.conn.execute(
                "UPDATE sources SET last_full_scan_at = last_scan_at, "
                "last_full_scan_result = last_scan_result "
                "WHERE last_full_scan_at IS NULL "
                "AND last_quick_scan_at IS NULL "
                "AND last_scan_at IS NOT NULL")
            self.fts = self._init_fts()
            self.conn.commit()
            # Restore the persisted aggregate snapshot when no
            # aggregate-affecting write happened since it was saved
            # (epoch unchanged), so the first list page does not
            # rescan the whole database to count cases.
            self._load_agg_snapshot()
            storage_done = self._stored_setting(
                "storage_migration_done") == "1"
            try:
                storage_cursor = int(self._stored_setting(
                    "storage_migration_cursor") or 0)
            except ValueError:
                storage_cursor = 0
        with self.lock:
            try:
                max_message_id = self.conn.execute(
                    "SELECT COALESCE(MAX(id), 0) FROM messages"
                ).fetchone()[0]
            except sqlite3.Error:
                max_message_id = 0
        if self._fts_rebuild_needed:
            self._bg_set("fts", state="waiting", done=0,
                         total=int(max_message_id))
            # Refilling the index can take a while with many mails.
            # Doing it here would delay the tray icon and the web UI
            # with no visible sign of life, so refill in the
            # background and let search fall back to a plain scan
            # until the index is ready.
            self._fts_rebuilding = True
            self._fts_rebuild_thread = threading.Thread(
                target=self._rebuild_fts, daemon=True)
            self._fts_rebuild_thread.start()
        # Compress legacy plain-JSON headers and clear the stored
        # snippet column in the background.  Completion is recorded
        # in settings, so later startups do not rescan the whole
        # messages table just to find nothing left to do; an
        # interrupted run resumes from its saved cursor.  Rows
        # written by current versions are already in the new form,
        # so once the flag is set no legacy row can appear.
        if not storage_done:
            self._bg_set("storage", state="waiting",
                         done=int(storage_cursor),
                         total=int(max_message_id))
            self._storage_migrating = True
            self._storage_thread = threading.Thread(
                target=self._migrate_storage, args=(storage_cursor,),
                daemon=True)
            self._storage_thread.start()

    def _stored_setting(self, key: str) -> str:
        """Read one setting straight from the table (init-time use,
        before the settings cache exists).  Caller holds the lock."""
        try:
            row = self.conn.execute(
                "SELECT value FROM settings WHERE key = ?",
                (key,)).fetchone()
        except sqlite3.Error:
            return ""
        return row[0] if row else ""

    def _write_setting_external(self, conn, key: str,
                                value: str) -> None:
        """Persist a setting from a background thread's connection.
        The caller commits, then calls _sync_settings_cache.

        The cache sync must not happen here: this connection holds
        a write transaction at this point, and taking the store
        lock while holding it deadlocks against a UI thread that
        holds the lock and is waiting for the database."""
        conn.execute(
            "INSERT INTO settings(key, value) VALUES (?, ?) "
            "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            (key, value))

    def _sync_settings_cache(self, pairs: dict) -> None:
        with self.lock:
            if self._settings_cache is not None:
                self._settings_cache.update(pairs)

    def _bg_set(self, kind: str, **fields) -> None:
        with self._bg_lock:
            self._bg_status[kind].update(fields)

    def background_status(self) -> dict:
        """Snapshot of background refill/migration for the UI."""
        with self._bg_lock:
            items = {kind: dict(value)
                     for kind, value in self._bg_status.items()}
        labels = {"fts": "インデックス再構築",
                  "storage": "データ移行"}
        lines = []
        running = False
        for kind in ("fts", "storage"):
            item = items[kind]
            state = item["state"]
            total = int(item.get("total") or 0)
            done = min(int(item.get("done") or 0), total) if total else 0
            percent = int(done * 100 / total) if total else None
            item["percent"] = percent
            if state in ("waiting", "running", "finishing"):
                running = True
                if state == "waiting":
                    detail = "開始待ちです"
                elif self._scan_active:
                    detail = "スキャン中は一時停止しています"
                elif state == "finishing" or percent == 100:
                    # Every row is processed but the catch-up and
                    # completion record are still pending; saying
                    # "実行中です (100%...)" left the user unsure
                    # whether it had finished or stalled.
                    detail = ("全件処理済みで仕上げ中です。"
                              "まもなく完了します")
                elif percent is not None:
                    detail = f"実行中です ({percent}%、{fmt_num(done)} / {fmt_num(total)})"
                else:
                    detail = "実行中です"
                lines.append(f"{labels[kind]}は{detail}。")
            elif state == "error":
                lines.append(
                    f"{labels[kind]}はエラーで止まりました。"
                    "次回起動時に続きから再開します。")
            else:
                lines.append(f"{labels[kind]}は完了しています。")
        if running:
            lines.append(
                "終わるまで最適化は実行できません。"
                "失敗ではありませんので、完了後に押してください。")
        return {"running": running, "items": items,
                "message": " ".join(lines)}

    def _wait_scan_idle(self) -> None:
        # Background migration/refill must not compete with a scan
        # for the single SQLite writer lock: each side grabbing the
        # lock in turn made the scan wait out its 30-second
        # busy_timeout while holding the store lock, freezing the
        # list page and the progress display.  The scan is the
        # foreground job the user is watching, so background work
        # simply pauses until it finishes (progress is saved).
        while self._scan_active:
            time.sleep(0.5)

    def _run_background_write(self, conn, work):
        """Run one background write batch, retrying while locked.

        BEGIN IMMEDIATE takes the write lock before any read, so
        the batch cannot hit the WAL read-snapshot upgrade failure
        (SQLITE_BUSY_SNAPSHOT, which busy_timeout does not retry)
        when a scan commits in between.  The store lock is not
        held: foreground writers simply wait out the short batch
        through their own busy_timeout."""
        while True:
            self._wait_scan_idle()
            try:
                conn.execute("BEGIN IMMEDIATE")
                result = work()
                conn.execute("COMMIT")
                return result
            except sqlite3.OperationalError as exc:
                if conn.in_transaction:
                    conn.execute("ROLLBACK")
                if "locked" not in str(exc).lower():
                    raise
                # A foreground write is waiting for the same lock;
                # back off long enough for it to get in first.
                time.sleep(0.5)
            except Exception:
                if conn.in_transaction:
                    conn.execute("ROLLBACK")
                raise

    @staticmethod
    def _adapt_batch(size: int, elapsed: float) -> int:
        """Size the next background batch to a few hundred
        milliseconds of work.  A fixed 1000-row batch held the
        SQLite write lock for seconds to minutes on a cold
        multi-GB database, starving foreground writes past
        their busy_timeout."""
        if elapsed > 0.5:
            return max(10, size // 2)
        if elapsed < 0.1:
            return min(1000, size * 2)
        return size

    @staticmethod
    def _background_yield(elapsed: float) -> None:
        """Sleep half as long as the batch just took (capped), so
        the foreground gets regular gaps to write in without
        stretching the background work out too far."""
        time.sleep(min(0.5, max(0.02, elapsed / 2)))

    def _background_wait(self, kind: str = "") -> None:
        """Hold background work back briefly after startup.

        The first page load after launch reads cold index pages
        from a multi-GB database; migration and index refill
        starting at the same moment compete for the same disk
        and can stretch that first page to minutes.  The delay
        gives the foreground a head start; progress is saved, so
        short sessions still advance the work once the delay
        passes, and wait_*() skips the delay entirely."""
        _lower_thread_priority()
        if self._background_delay > 0:
            self._background_wake.wait(self._background_delay)
        if kind:
            self._bg_set(kind, state="running")

    def _migrate_storage(self, cursor: int = 0) -> None:
        self._background_wait("storage")
        # Own connection: sharing one sqlite3 connection between
        # threads is not safe even with a lock around most uses.
        # The scan walks message ids once, in order, remembering
        # where it stopped; the previous form re-scanned from the
        # first row for every batch (quadratic on a large mailbox)
        # while holding the store lock, which starved startup and
        # the web UI for minutes.  No store lock is held here, and
        # each batch is a short write transaction (see
        # _run_background_write), so scans and page loads proceed
        # beside it.  The guarded UPDATEs lose gracefully to a
        # concurrent scan rewrite of the same row.
        conn = sqlite3.connect(str(self.db_path), timeout=30)
        conn.isolation_level = None
        conn.row_factory = sqlite3.Row
        try:
            # Short busy_timeout: background work yields to
            # foreground writes instead of queueing ahead of them.
            conn.execute("PRAGMA busy_timeout = 2000")
            conn.execute("PRAGMA synchronous = NORMAL")
            batch_size = 100
            while True:
                started = time.monotonic()
                # Read and decode outside the write transaction:
                # holding the write lock through a thousand header
                # decodes starved foreground writes for minutes.
                rows = conn.execute(
                    "SELECT id, snippet <> '' AS has_snippet, "
                    "typeof(headers_json) = 'text' "
                    "AS legacy_headers, "
                    "CASE WHEN typeof(headers_json) = 'text' "
                    "THEN headers_json END AS headers_json "
                    "FROM messages WHERE id > ? "
                    "ORDER BY id LIMIT ?", (cursor, batch_size)).fetchall()
                if not rows:
                    self._bg_set("storage", state="finishing",
                                 done=cursor)
                    def finish():
                        self._write_setting_external(
                            conn, "storage_migration_done", "1")
                        self._write_setting_external(
                            conn, "storage_migration_cursor",
                            str(cursor))
                    self._run_background_write(conn, finish)
                    self._sync_settings_cache({
                        "storage_migration_done": "1",
                        "storage_migration_cursor": str(cursor)})
                    self._bg_set("storage", state="done", done=cursor)
                    break
                updates = []
                for row in rows:
                    if row["legacy_headers"]:
                        updates.append((
                            "UPDATE messages SET snippet = '', "
                            "headers_json = ? WHERE id = ? "
                            "AND typeof(headers_json) = 'text'",
                            (encode_headers(decode_headers(
                                row["headers_json"])), row["id"])))
                    elif row["has_snippet"]:
                        updates.append((
                            "UPDATE messages SET snippet = '' "
                            "WHERE id = ? AND snippet <> ''",
                            (row["id"],)))
                new_cursor = int(rows[-1]["id"])

                def batch(updates=updates, new_cursor=new_cursor):
                    for sql, params in updates:
                        conn.execute(sql, params)
                    self._write_setting_external(
                        conn, "storage_migration_cursor",
                        str(new_cursor))

                self._run_background_write(conn, batch)
                cursor = new_cursor
                self._sync_settings_cache(
                    {"storage_migration_cursor": str(cursor)})
                self._bg_set("storage", done=cursor)
                elapsed = time.monotonic() - started
                batch_size = self._adapt_batch(batch_size, elapsed)
                self._background_yield(elapsed)
        except Exception:
            # A vanished data folder (shutdown racing the thread)
            # is not worth a traceback; anything else is.  The
            # saved cursor lets the next startup resume.
            if self.db_path.exists():
                traceback.print_exc()
            self._bg_set("storage", state="error")
        finally:
            conn.close()
            with self.lock:
                self._storage_migrating = False

    def wait_storage_migration(self, timeout: float | None = None) -> bool:
        self._background_wake.set()
        thread = self._storage_thread
        if thread is not None:
            thread.join(timeout)
        return not self._storage_migrating

    def checkpoint_wal(self) -> None:
        """Fold the -wal file back into the database and truncate it."""
        with self.lock:
            try:
                self.conn.commit()
                self.conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            except sqlite3.Error:
                pass

    def close(self) -> None:
        self.checkpoint_wal()
        with self.lock:
            self.conn.close()

    def db_info(self) -> dict:
        """Database size figures for the sources page."""
        def file_size(path: Path) -> int:
            try:
                return path.stat().st_size
            except OSError:
                return 0
        with self.lock:
            page_size = self.conn.execute(
                "PRAGMA page_size").fetchone()[0]
            page_count = self.conn.execute(
                "PRAGMA page_count").fetchone()[0]
            freelist = self.conn.execute(
                "PRAGMA freelist_count").fetchone()[0]
            breakdown = []
            try:
                # dbstat is not in every SQLite build; the page and
                # freelist figures above are the fallback.
                breakdown = [(r[0], int(r[1])) for r in self.conn.execute(
                    "SELECT name, SUM(pgsize) FROM dbstat "
                    "GROUP BY name ORDER BY 2 DESC LIMIT 8")]
            except sqlite3.Error:
                breakdown = []
        return {
            "db_bytes": file_size(self.db_path),
            "wal_bytes": file_size(
                self.db_path.with_name(self.db_path.name + "-wal")),
            "page_size": page_size,
            "page_count": page_count,
            "freelist_pages": freelist,
            "freelist_bytes": freelist * page_size,
            "breakdown": breakdown,
            "fts_external": self._fts_external,
            "fts_rebuilding": self._fts_rebuilding,
            "storage_migrating": self._storage_migrating,
        }

    def optimize_db(self, on_stage=None, on_heartbeat=None) -> dict:
        """Reclaim space: FTS optimize, VACUUM, WAL truncate.

        Both stages rewrite large parts of a multi-GB mailbox and
        neither reports a percentage; on the real mailbox the whole
        run took hours, not the minutes first estimated.  Report
        the current stage through on_stage and liveness through
        on_heartbeat (SQLite progress handler, which fires during
        both stages), and log each stage's duration so a slow run
        can be attributed afterwards.  Needs roughly the database
        size again in free disk space.  Returns before/after sizes.
        """
        def stage(label):
            if on_stage is not None:
                on_stage(label)
            return time.monotonic()

        def heartbeat():
            if on_heartbeat is not None:
                on_heartbeat()
            return 0

        with self.lock:
            if self._fts_rebuilding or self._storage_migrating:
                raise BackgroundWorkRunning(
                    "インデックス再構築またはデータ移行が終わるまで"
                    "最適化は実行できません。失敗ではありませんので、"
                    "完了後に押してください。")
            before = self.db_info()
            self.conn.commit()
            self.conn.set_progress_handler(heartbeat, 10000)
            try:
                if self.fts:
                    started = stage("検索インデックスを整理中")
                    self.conn.execute(
                        "INSERT INTO messages_fts(messages_fts) "
                        "VALUES ('optimize')")
                    self.conn.commit()
                    log_timing("最適化: 検索インデックス整理完了",
                               time.monotonic() - started)
                started = stage("データベースファイルを書き直し中")
                self.conn.execute("VACUUM")
                log_timing("最適化: ファイル書き直し完了",
                           time.monotonic() - started)
            finally:
                self.conn.set_progress_handler(None, 0)
            self.conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            self._agg_cache.clear()
            self._agg_cache_epoch.clear()
            self._clear_search_cache()
            after = self.db_info()
        return {"before": before, "after": after}

    @staticmethod
    def _fts_ddl(name: str, trigram: bool, external: bool) -> str:
        # External content: messages itself is the content table, so
        # subject/sender/recipients/body are not stored a second time
        # inside the index.  Only the trigram postings remain.
        content = ", content='messages', content_rowid='id'" if external else ""
        tokenize = ", tokenize='trigram'" if trigram else ""
        return (f"CREATE VIRTUAL TABLE {name} USING fts5("
                f"subject, sender, recipients, body_text{content}{tokenize})")

    def _create_fts(self, name: str = "messages_fts", conn=None) -> bool:
        """Create the index table, preferring trigram external content."""
        conn = conn or self.conn
        for trigram, external in ((True, True), (True, False),
                                  (False, True), (False, False)):
            try:
                conn.execute(self._fts_ddl(name, trigram, external))
            except sqlite3.Error:
                continue
            if name == "messages_fts":
                self._fts_trigram_capable = trigram
                self._fts_external = external
            return True
        return False

    def _fts_indexed_count(self) -> int:
        # COUNT(*) on an external-content table counts the content
        # table, indexed or not; the docsize shadow counts documents
        # actually in the index.
        if self._fts_external:
            try:
                return self.conn.execute(
                    "SELECT COUNT(*) FROM messages_fts_docsize"
                ).fetchone()[0]
            except sqlite3.Error:
                pass
        return self.conn.execute(
            "SELECT COUNT(*) FROM messages_fts").fetchone()[0]

    def _init_fts(self) -> bool:
        # The trigram index is what makes substring search fast, but it
        # only helps if searches actually use it and if it covers every
        # searchable column (recipients was missing before v0.4.5, so an
        # old table is rebuilt and refilled from messages).  Indexes
        # created before v0.8.7 also stored a second copy of every
        # indexed column; those are migrated to external content.
        #
        # Startup must stay fast on a multi-GB mailbox, so nothing
        # heavy runs here: dropping or refilling the index happens
        # in the background thread, and once a refill has completed
        # (recorded in settings) later startups trust the index --
        # scans keep it in step -- instead of counting both tables
        # on every launch.  Search falls back to a plain scan while
        # a refill is running.
        row = self.conn.execute(
            "SELECT sql FROM sqlite_master "
            "WHERE type = 'table' AND name = 'messages_fts'").fetchone()
        existing = row[0] if row else ""
        usable = bool(existing) and "recipients" in existing
        external = "content=" in existing.replace(" ", "").lower()
        self._fts_trigram_capable = "trigram" in existing
        if usable and external:
            self._fts_external = True
            if self._stored_setting("fts_index_ready") == "1":
                self.fts_trigram = self._fts_trigram_capable
                return True
        elif existing:
            # Old shape (missing columns, or storing its own copy of
            # every column): replace it in the background.  The old
            # table can be gigabytes, so dropping it here would
            # hold startup for minutes.
            self._fts_external = True
            self._fts_reset_needed = True
            self._fts_rebuild_needed = True
            self._write_setting_external(
                self.conn, "fts_index_ready", "0")
            print("全文検索インデックスを外部コンテンツ形式へ"
                  "移行します(バックグラウンド実行)",
                  file=sys.stderr, flush=True)
            return True
        else:
            # No index yet (fresh database): creating the empty
            # table is cheap, so do it now.
            if not self._create_fts():
                return False
        try:
            fts_count = self._fts_indexed_count()
            msg_count = self.conn.execute(
                "SELECT COUNT(*) FROM messages").fetchone()[0]
        except sqlite3.Error:
            return False
        if fts_count == msg_count:
            self.fts_trigram = self._fts_trigram_capable
            self._write_setting_external(
                self.conn, "fts_index_ready", "1")
            return True
        # A partly filled index (an earlier refill was interrupted
        # by shutdown) is resumed, not dropped: the refill inserts
        # only the documents still missing, so progress survives
        # restarts.  More documents than messages means orphans
        # that cannot be removed selectively from an external
        # index, so that case resets the table in the background.
        if fts_count > msg_count:
            self._fts_reset_needed = True
        self._fts_rebuild_needed = True
        self._write_setting_external(self.conn, "fts_index_ready", "0")
        print(f"全文検索インデックスを作り直しています"
              f"({msg_count} 通、バックグラウンド実行)",
              file=sys.stderr, flush=True)
        return True

    def _rebuild_fts(self) -> None:
        self._background_wait("fts")
        conn = sqlite3.connect(str(self.db_path), timeout=30)
        conn.isolation_level = None
        try:
            # Short busy_timeout: background work yields to
            # foreground writes instead of queueing ahead of them.
            conn.execute("PRAGMA busy_timeout = 2000")
            conn.execute("PRAGMA synchronous = NORMAL")
            if self._fts_reset_needed:
                # Replacing the table can mean dropping gigabytes;
                # that is exactly why it happens here and not during
                # startup.  Until the new table exists, scans record
                # their changes as dirty and search scans plainly.
                def reset():
                    conn.execute("DROP TABLE IF EXISTS messages_fts")
                    conn.execute(
                        "DROP TABLE IF EXISTS messages_fts_new")
                    if not self._create_fts(conn=conn):
                        raise sqlite3.Error(
                            "全文検索インデックスを作成できませんでした")
                self._run_background_write(conn, reset)
                with self.lock:
                    self._fts_reset_needed = False
            # Documents already in the index, so a resumed refill
            # only inserts what is still missing.  For external
            # content the table itself reads through to messages,
            # so the docsize shadow is the only place that knows
            # what is indexed.
            if self._fts_external:
                missing = ("LEFT JOIN messages_fts_docsize d "
                           "ON d.id = m.id WHERE d.id IS NULL")
            else:
                missing = ("LEFT JOIN messages_fts f "
                           "ON f.rowid = m.id WHERE f.rowid IS NULL")
            insert_missing = (
                "INSERT INTO messages_fts"
                "(rowid, subject, sender, recipients, body_text) "
                "SELECT m.id, m.subject, m.sender, m.recipients, "
                f"m.body_text FROM messages m {missing}")
            last_id = 0
            batch_size = 100
            while True:
                started = time.monotonic()
                # Pick the id range outside the write transaction
                # so the write lock is held only for the insert.
                ids = [r[0] for r in conn.execute(
                    "SELECT id FROM messages WHERE id > ? "
                    "ORDER BY id LIMIT ?", (last_id, batch_size))]
                if not ids:
                    break

                def refill_batch(start=last_id, end=ids[-1]):
                    conn.execute(
                        insert_missing + " AND m.id > ? AND m.id <= ?",
                        (start, end))

                self._run_background_write(conn, refill_batch)
                last_id = ids[-1]
                self._bg_set("fts", done=last_id)
                if len(ids) < batch_size:
                    break
                elapsed = time.monotonic() - started
                batch_size = self._adapt_batch(batch_size, elapsed)
                self._background_yield(elapsed)
            self._bg_set("fts", state="finishing", done=last_id)
            while True:
                # Catch up mails scanned while refilling, plus any
                # that arrived after their batch had passed.  The
                # batches above covered every id up to last_id and
                # changes to those rows are tracked in _fts_dirty,
                # so only newer ids need the missing check; the
                # unbounded form re-scanned the whole messages
                # table joined against the index at 100%, which
                # on a large mailbox kept the display sitting at
                # 100% for a long while after the refill itself
                # was done.
                self._run_background_write(
                    conn, lambda start=last_id: conn.execute(
                        insert_missing + " AND m.id > ?", (start,)))
                with self.lock:
                    # Apply in chunks: a scan during the refill can
                    # leave many dirty rows, and one unbounded
                    # transaction would hold the write lock (and
                    # the 100% display) for a long stretch.
                    dirty = dict(list(self._fts_dirty.items())[:500])
                    for message_id in dirty:
                        del self._fts_dirty[message_id]
                    if not dirty:
                        # Flip the flag under the lock so a scan
                        # cannot slip a dirty entry in after the
                        # check and before normal upserts resume.
                        self._fts_rebuilding = False
                        self.fts_trigram = self._fts_trigram_capable
                        self._clear_search_cache()
                        break

                def apply_dirty(dirty=dirty):
                    for message_id, old in dirty.items():
                        if old is not None:
                            # Remove the terms indexed from the old
                            # values; a plain DELETE would read the
                            # already-updated content row and miss
                            # them.
                            conn.execute(
                                "INSERT INTO messages_fts(messages_fts, "
                                "rowid, subject, sender, recipients, "
                                "body_text) "
                                "VALUES ('delete', ?, ?, ?, ?, ?)",
                                (message_id, *old))
                        else:
                            conn.execute(
                                "DELETE FROM messages_fts "
                                "WHERE rowid = ?", (message_id,))
                        conn.execute(
                            "INSERT INTO messages_fts"
                            "(rowid, subject, sender, recipients, "
                            "body_text) "
                            "SELECT id, subject, sender, recipients, "
                            "body_text FROM messages WHERE id = ?",
                            (message_id,))

                try:
                    self._run_background_write(conn, apply_dirty)
                except Exception:
                    with self.lock:
                        for message_id, old in dirty.items():
                            self._fts_dirty.setdefault(message_id, old)
                    raise
            # Record completion so later startups skip the count
            # check and trust the index scans maintain.
            self._run_background_write(
                conn, lambda: self._write_setting_external(
                    conn, "fts_index_ready", "1"))
            self._sync_settings_cache({"fts_index_ready": "1"})
            self._bg_set("fts", state="done")
            print("全文検索インデックスの作り直しが終わりました",
                  file=sys.stderr, flush=True)
        except Exception:
            traceback.print_exc()
            self._bg_set("fts", state="error")
            with self.lock:
                self._fts_rebuilding = False
        finally:
            conn.close()

    def wait_fts_rebuild(self, timeout: float | None = None) -> bool:
        self._background_wake.set()
        thread = self._fts_rebuild_thread
        if thread is not None:
            thread.join(timeout)
        return not self._fts_rebuilding

    # -- sources ---------------------------------------------------------
    def add_source(self, name: str, type_: str, path: str,
                   exclude_dirs: str = "") -> int:
        if type_ not in SOURCE_TYPES:
            raise ValueError(f"不明な種別です: {type_}")
        with self.lock:
            cur = self.conn.execute(
                "INSERT INTO sources(name, type, path, exclude_dirs) "
                "VALUES (?, ?, ?, ?)",
                (name or SOURCE_TYPES[type_], type_, path,
                 "\n".join(parse_exclude_dirs(exclude_dirs))))
            self.conn.commit()
            return int(cur.lastrowid)

    def update_source(self, source_id: int, name: str,
                      new_path: str) -> int:
        """Rename a source and/or move its path.

        Stored original locations under the old path are rewritten to
        the new path so attachments open immediately and the next scan
        matches the same locations. Returns locations rewritten."""
        new_path = (new_path or "").strip()
        if not new_path:
            raise ValueError("パスを指定してください")
        with self.lock, self.conn:
            row = self.conn.execute(
                "SELECT name, path FROM sources WHERE id = ?",
                (source_id,)).fetchone()
            if row is None:
                return 0
            old_path = row["path"]
            self.conn.execute(
                "UPDATE sources SET name = ?, path = ? WHERE id = ?",
                (name.strip() or row["name"], new_path, source_id))
            rewritten = 0
            if old_path.rstrip("\\/").lower() != new_path.rstrip("\\/").lower():
                locations = self.conn.execute(
                    "SELECT id, container, locator_json FROM locations "
                    "WHERE source_id = ?", (source_id,)).fetchall()
                for loc in locations:
                    container = rewrite_path_prefix(
                        loc["container"], old_path, new_path)
                    try:
                        locator = json.loads(loc["locator_json"] or "{}")
                    except ValueError:
                        locator = {}
                    changed = container != loc["container"]
                    for key in ("path", "folder_dir"):
                        if isinstance(locator.get(key), str):
                            updated = rewrite_path_prefix(
                                locator[key], old_path, new_path)
                            if updated != locator[key]:
                                locator[key] = updated
                                changed = True
                    if changed:
                        self.conn.execute(
                            "UPDATE locations SET container = ?, "
                            "locator_json = ? WHERE id = ?",
                            (container,
                             json.dumps(locator, ensure_ascii=False),
                             loc["id"]))
                        rewritten += 1
            self.conn.commit()
            return rewritten

    def set_source_exclude_dirs(self, source_id: int, exclude_dirs: str) -> None:
        with self.lock:
            self.conn.execute(
                "UPDATE sources SET exclude_dirs = ? WHERE id = ?",
                ("\n".join(parse_exclude_dirs(exclude_dirs)), source_id))
            self.conn.commit()

    def delete_source(self, source_id: int) -> None:
        with self.lock, self.conn:
            self.conn.execute("DELETE FROM locations WHERE source_id = ?", (source_id,))
            self.conn.execute("DELETE FROM sources WHERE id = ?", (source_id,))
            self.conn.commit()

    def list_sources(self) -> list[Source]:
        with self.lock:
            rows = self.conn.execute("SELECT * FROM sources ORDER BY id").fetchall()
        return [Source(id=r["id"], name=r["name"], type=r["type"], path=r["path"],
                       enabled=bool(r["enabled"]),
                       exclude_dirs=r["exclude_dirs"] or "",
                       last_scan_at=r["last_scan_at"],
                       last_scan_result=r["last_scan_result"],
                       last_full_scan_at=r["last_full_scan_at"],
                       last_full_scan_seconds=r["last_full_scan_seconds"],
                       last_full_scan_result=r["last_full_scan_result"],
                       last_quick_scan_at=r["last_quick_scan_at"],
                       last_quick_scan_seconds=r["last_quick_scan_seconds"],
                       last_quick_scan_result=r["last_quick_scan_result"])
                for r in rows]

    def get_source(self, source_id: int) -> Source | None:
        for source in self.list_sources():
            if source.id == source_id:
                return source
        return None

    # -- allowed client IPs ------------------------------------------------
    def list_allowed_ips(self) -> list[dict]:
        with self.lock:
            rows = self.conn.execute(
                "SELECT * FROM allowed_ips ORDER BY id").fetchall()
        return [dict(r) for r in rows]

    def add_allowed_ip(self, value: str, note: str = "") -> int:
        try:
            network = ipaddress.ip_network(value.strip(), strict=False)
        except ValueError:
            raise ValueError(f"IPアドレスとして解釈できません: {value}")
        if network.prefixlen == 0:
            raise ValueError("全アドレス許可 (0.0.0.0/0 等) は登録できません")
        with self.lock:
            cur = self.conn.execute(
                "INSERT OR IGNORE INTO allowed_ips(network, note, created_at) "
                "VALUES (?, ?, ?)", (str(network), note, now_iso()))
            self.conn.commit()
            return int(cur.lastrowid)

    def delete_allowed_ip(self, allowed_id: int) -> None:
        with self.lock:
            self.conn.execute("DELETE FROM allowed_ips WHERE id = ?",
                              (allowed_id,))
            self.conn.commit()

    def is_ip_allowed(self, client_ip: str) -> bool:
        try:
            address = ipaddress.ip_address(client_ip)
        except ValueError:
            return False
        if address.is_loopback:
            return True
        for entry in self.list_allowed_ips():
            network = ipaddress.ip_network(entry["network"])
            if address.version == network.version and address in network:
                return True
        return False

    def has_external_allowed_ip(self) -> bool:
        for entry in self.list_allowed_ips():
            if not ipaddress.ip_network(entry["network"]).is_loopback:
                return True
        return False

    # -- scanning ---------------------------------------------------------
    @contextlib.contextmanager
    def _scan_write_txn(self):
        # BEGIN IMMEDIATE with a short busy_timeout, releasing the
        # store lock between attempts.  Waiting out the full
        # 30-second busy_timeout while holding the store lock
        # froze every page (settings reads take the lock) and the
        # progress display whenever another writer held the
        # database.  The lock stays held from the successful BEGIN
        # through the item, so no other store-connection writer
        # can commit the scan batch from underneath it.
        while True:
            self.lock.acquire()
            try:
                if not self.conn.in_transaction:
                    self.conn.execute("PRAGMA busy_timeout = 250")
                    try:
                        self.conn.execute("BEGIN IMMEDIATE")
                    finally:
                        self.conn.execute("PRAGMA busy_timeout = 30000")
                break
            except sqlite3.OperationalError as exc:
                self.lock.release()
                if "locked" not in str(exc).lower():
                    raise
                time.sleep(0.2)
            except BaseException:
                self.lock.release()
                raise
        try:
            yield
        finally:
            self.lock.release()

    def scan_source(self, source: Source, progress=None,
                    quick: bool = False) -> dict:
        with self.lock:
            self._scan_active += 1
        try:
            return self._scan_source_inner(source, progress, quick)
        finally:
            with self.lock:
                self._scan_active -= 1

    def _scan_source_inner(self, source: Source, progress=None,
                           quick: bool = False) -> dict:
        scan_started = time.monotonic()
        scanner = SCANNERS[source.type]
        since = None
        if quick and source.last_scan_at:
            try:
                since = (datetime.fromisoformat(source.last_scan_at).timestamp()
                         - 120)
            except ValueError:
                since = None
        def report(found_count, total_count, current=""):
            if progress is None:
                return
            try:
                progress(source.name, found_count, total_count,
                         current=current)
            except TypeError:
                progress(source.name, found_count, total_count)

        report(0, None)
        total = count_source_messages(source, since=since)
        report(0, total)
        errors: list[str] = []
        found = new_messages = updated = 0
        seen_locations: set[tuple[int, str, str]] = set()
        started = now_iso()
        batch_started = time.monotonic()
        try:
            iterator = scanner(source, errors, since=since)
            last_report = 0.0
            for item in iterator:
                item_started = time.monotonic()
                current = str(item.locator.get("path", item.folder_path))
                if item_started - last_report > 0.5:
                    # Name the mail being processed, so a stall on
                    # one huge or broken mail is visible in the
                    # progress display instead of a frozen count.
                    report(found, total, current=current)
                    last_report = item_started
                try:
                    parsed = item.parsed if item.parsed is not None else parse_raw_mail(item.raw or b"")
                    identity, thread, content_hash = identity_and_thread(parsed)
                    with self._scan_write_txn():
                        self.conn.execute("SAVEPOINT scan_item")
                        container = str(item.locator.get("path", ""))
                        locator_json = json.dumps(
                            item.locator, ensure_ascii=False)
                        message_id, is_new = self._upsert_message(
                            identity, thread, content_hash, parsed,
                            item.folder_path, source_id=source.id,
                            locator_json=locator_json)
                        self.conn.execute(
                            """
                            INSERT INTO locations(message_id, source_id, folder_path,
                                                  container, locator_json, present, last_seen_at)
                            VALUES (?, ?, ?, ?, ?, 1, ?)
                            ON CONFLICT(message_id, source_id, folder_path, container)
                            DO UPDATE SET locator_json = excluded.locator_json,
                                          present = 1,
                                          last_seen_at = excluded.last_seen_at
                            """,
                            (message_id, source.id, item.folder_path, container,
                             locator_json, started))
                        self.conn.execute("RELEASE scan_item")
                        # Commit in batches: committing (and fsyncing)
                        # per message dominates scan time.  Also cut
                        # the batch by time: the write transaction
                        # stays open across file reads and parsing
                        # between items, and holding the write lock
                        # through a slow stretch starves foreground
                        # writes (badge clicks) past their timeout.
                        if found % 200 == 199 or \
                                time.monotonic() - batch_started > 0.5:
                            self.conn.commit()
                            batch_started = time.monotonic()
                except Exception as exc:
                    # One broken message must not abort the whole scan.
                    with self.lock:
                        try:
                            self.conn.execute("ROLLBACK TO scan_item")
                            self.conn.execute("RELEASE scan_item")
                        except sqlite3.Error:
                            self.conn.rollback()
                    errors.append(f"{item.locator.get('path', item.folder_path)}: {exc}")
                    continue
                seen_locations.add((message_id, item.folder_path, container))
                found += 1
                item_seconds = time.monotonic() - item_started
                if item_seconds > 5:
                    log_timing("スキャンの遅いメール", item_seconds,
                               detail=f"{current} "
                               f"({len(item.raw or b'')} bytes)")
                if found % 20 == 0:
                    report(found, total, current=current)
                    last_report = time.monotonic()
                if is_new:
                    new_messages += 1
                else:
                    updated += 1
        except SourceError as exc:
            errors.append(str(exc))
        with self.lock:
            self.conn.commit()
        missing = 0
        # When anything failed to read (source gone, drive not
        # connected, one broken file), locations that were not
        # seen this time may simply be unread, not deleted.
        # Marking them missing could lead to deleting their
        # records, so skip the missing judgement entirely.
        # The judgement touches every location row; collect the
        # missing ids on a read connection and update in chunks
        # that release the store lock in between, so the list
        # page and progress stay responsive at scan end too.
        if since is None and not errors:
            report(found, total, current="欠落判定中")
            conn = self._read_connection()
            try:
                missing_ids = [
                    row["id"] for row in conn.execute(
                        "SELECT id, message_id, folder_path, container "
                        "FROM locations WHERE source_id = ? "
                        "AND present = 1", (source.id,))
                    if (row["message_id"], row["folder_path"],
                        row["container"]) not in seen_locations]
            finally:
                conn.close()
            for offset in range(0, len(missing_ids), 1000):
                chunk = missing_ids[offset:offset + 1000]
                with self._scan_write_txn():
                    self.conn.executemany(
                        "UPDATE locations SET present = 0 WHERE id = ?",
                        [(i,) for i in chunk])
                    self.conn.commit()
                missing += len(chunk)
                report(found, total, current="欠落判定中")
        result = (f"検出 {fmt_num(found)} 通 / 新規 {fmt_num(new_messages)} 通 / "
                  f"既存 {fmt_num(updated)} 通 / "
                  f"見つからなくなった場所 {fmt_num(missing)} 件")
        if quick:
            result = "クイックスキャン: " + result
        if errors:
            result += f" / エラー {len(errors)} 件: " + "; ".join(errors[:5])
            if since is None:
                result += " / エラーのため欠落判定は行っていません"
        # Only advance the quick-scan basis when the scan completed
        # without errors; otherwise files that could not be read this
        # time would fall behind the basis and quick scans would skip
        # them for good.
        finished_at = now_iso()
        duration_seconds = time.monotonic() - scan_started
        # The full/quick records note when the scan ended and how
        # long it took, errors included: the result text carries
        # the error count, so an errored run is not shown as a
        # clean completion.  Only the quick-scan basis
        # (last_scan_at) stays put on errors, as before.
        kind = "quick" if quick else "full"
        with self._scan_write_txn():
            self.conn.execute(
                "UPDATE sources SET last_scan_at = ?, "
                "last_scan_result = ?, "
                f"last_{kind}_scan_at = ?, "
                f"last_{kind}_scan_seconds = ?, "
                f"last_{kind}_scan_result = ? WHERE id = ?",
                (started if not errors else source.last_scan_at,
                 result, finished_at, duration_seconds, result,
                 source.id))
            self.conn.commit()
        # A scan can grow the -wal file by a lot; fold it back now
        # instead of leaving it until the next checkpoint.
        self.checkpoint_wal()
        return {"source": source.name, "found": found, "new": new_messages,
                "updated": updated, "missing_locations": missing,
                "errors": errors, "quick": quick,
                "finished_at": finished_at,
                "duration_seconds": duration_seconds}

    def scan_all(self, progress=None, quick: bool = False) -> list[dict]:
        return [self.scan_source(s, progress=progress, quick=quick)
                for s in self.list_sources() if s.enabled]

    def _upsert_message(self, identity: str, thread: str, content_hash: str,
                        parsed: ParsedMail,
                        folder_path: str = "", source_id: int = 0,
                        locator_json: str = "") -> tuple[int, bool]:
        self._clear_search_cache()
        row = self.conn.execute(
            "SELECT * FROM messages WHERE identity_key = ?", (identity,)).fetchone()
        if row is not None and parsed.message_id and \
                row["content_hash"] != content_hash and \
                row["body_text"] != parsed.body_text:
            # Same Message-ID but a different body. When this very
            # location already holds the existing row it is the same
            # mail edited in place, so update it; from any other
            # location it is a different mail reusing the Message-ID
            # (or a copy that diverged), and overwriting would lose
            # one of the two bodies. Keep both under a derived key.
            # Compare the full locator, not just the container file:
            # two different mails can share one mbox/.bmf container.
            same_location = self.conn.execute(
                "SELECT 1 FROM locations WHERE message_id = ? "
                "AND source_id = ? AND locator_json = ?",
                (row["id"], source_id, locator_json)).fetchone()
            if not same_location:
                identity = f"{identity}#{content_hash[:8]}"
                row = self.conn.execute(
                    "SELECT * FROM messages WHERE identity_key = ?",
                    (identity,)).fetchone()
                if row is not None and row["body_text"] != parsed.body_text:
                    # Derived key taken by yet another body: lengthen.
                    identity = f"{identity}#{content_hash[8:16]}"
                    row = self.conn.execute(
                        "SELECT * FROM messages WHERE identity_key = ?",
                        (identity,)).fetchone()
        attachments_json = json.dumps(parsed.attachments, ensure_ascii=False)
        headers_json = encode_headers(parsed.headers)
        if row is None:
            # A thread manually merged into another case keeps an alias
            # so later mail in that thread joins the merged case
            # instead of splitting off again.
            case_row = self.conn.execute(
                "SELECT c.* FROM case_aliases a JOIN cases c ON c.id = a.case_id "
                "WHERE a.thread_key = ?", (thread,)).fetchone()
            if case_row is None:
                case_row = self.conn.execute(
                    "SELECT * FROM cases WHERE thread_key = ?", (thread,)).fetchone()
            if case_row is None:
                cur = self.conn.execute(
                    "INSERT INTO cases(thread_key, title, created_at, updated_at, "
                    "last_message_at) VALUES (?, ?, ?, ?, ?)",
                    (thread, normalize_subject(parsed.subject) or parsed.subject,
                     now_iso(), now_iso(), parsed.date_iso or None))
                case_id = int(cur.lastrowid)
                case_had_messages = False
            else:
                case_id = int(case_row["id"])
                case_had_messages = self.conn.execute(
                    "SELECT COUNT(*) AS c FROM messages WHERE case_id = ?",
                    (case_id,)).fetchone()["c"] > 0
            cur = self.conn.execute(
                """
                INSERT INTO messages(identity_key, message_id, content_hash, case_id,
                                     subject, sender, recipients, to_text, cc_text,
                                     headers_json, date_iso, body_text,
                                     snippet, attachments_json, first_seen_at, last_seen_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (identity, parsed.message_id, content_hash, case_id, parsed.subject,
                 parsed.sender, parsed.recipients, parsed.to, parsed.cc,
                 headers_json, parsed.date_iso, parsed.body_text,
                 '', attachments_json, now_iso(), now_iso()))
            message_id = int(cur.lastrowid)
            self._fts_upsert(message_id, parsed)
            set_status = self._apply_tag_rules_to_case(
                case_id, parsed, folder_path)
            self.conn.execute(
                "UPDATE cases SET updated_at = ?, "
                "last_message_at = MAX(COALESCE(last_message_at, ''), ?), "
                "new_flag = CASE WHEN ? THEN 1 ELSE new_flag END WHERE id = ?",
                (now_iso(), parsed.date_iso or "",
                 1 if case_had_messages and not set_status else 0, case_id))
            self._sync_case_title(case_id)
            return message_id, True
        message_id = int(row["id"])
        changed = (row["content_hash"] != content_hash or
                   row["subject"] != parsed.subject or
                   row["sender"] != parsed.sender or
                   row["recipients"] != parsed.recipients or
                   row["body_text"] != parsed.body_text)
        if not changed and row["to_text"] == parsed.to \
                and row["cc_text"] == parsed.cc \
                and row["headers_json"] == headers_json \
                and row["date_iso"] == parsed.date_iso \
                and row["attachments_json"] == attachments_json:
            # Unchanged mail: rewriting the row (body included) on
            # every rescan is wasted work. The case title can still
            # be stale from before a subject repair, so sync it.
            self._sync_case_title(int(row["case_id"]))
            return message_id, False
        self.conn.execute(
            """
            UPDATE messages SET content_hash = ?, subject = ?, sender = ?,
                   recipients = ?, to_text = ?, cc_text = ?, headers_json = ?,
                   date_iso = ?, body_text = ?, snippet = ?,
                   attachments_json = ?, last_seen_at = ?
            WHERE id = ?
            """,
            (content_hash, parsed.subject, parsed.sender, parsed.recipients,
             parsed.to, parsed.cc, headers_json,
             parsed.date_iso, parsed.body_text, '', attachments_json,
             now_iso(), message_id))
        if changed:
            self._fts_upsert(
                message_id, parsed,
                old=(row["subject"], row["sender"], row["recipients"],
                     row["body_text"]))
        self._sync_case_title(int(row["case_id"]))
        return message_id, False

    def _fts_upsert(self, message_id: int, parsed: ParsedMail,
                    old: tuple | None = None) -> None:
        if not self.fts:
            return
        if self._fts_rebuilding:
            # The background refill owns the index right now; it
            # re-indexes these ids when it catches up.  Keep the
            # first old values seen: those are what may be indexed.
            if message_id not in self._fts_dirty:
                self._fts_dirty[message_id] = old
            return
        if old is not None:
            self.conn.execute(
                "INSERT INTO messages_fts(messages_fts, rowid, subject, "
                "sender, recipients, body_text) "
                "VALUES ('delete', ?, ?, ?, ?, ?)", (message_id, *old))
        self.conn.execute(
            "INSERT INTO messages_fts(rowid, subject, sender, recipients, body_text) "
            "VALUES (?, ?, ?, ?, ?)",
            (message_id, parsed.subject, parsed.sender, parsed.recipients,
             parsed.body_text))

    # -- queries ------------------------------------------------------------
    def _register_functions(self, conn) -> None:
        """Search helper functions, registered on the store
        connection and on every read connection (advanced search
        runs on a read connection so it does not hold the store
        lock for minutes on a large mailbox)."""
        def regexp(pat, val, flags=0):
            if not val:
                return 0
            key = (pat, flags)
            rx = self._regex_cache.get(key)
            if rx is None:
                if len(self._regex_cache) > 64:
                    self._regex_cache.clear()
                rx = re.compile(pat, flags)
                self._regex_cache[key] = rx
            return 1 if rx.search(val) else 0

        conn.create_function(
            "REGEXP", 2, lambda pat, val: regexp(pat, val))
        conn.create_function(
            "REGEXPI", 2, lambda pat, val: regexp(pat, val, re.I))

        def header_match(headers_json, name, value, regex,
                         case_sensitive, exact=0):
            pairs = decode_headers(headers_json)
            wanted = (name or "").lower()
            for pair in pairs:
                if len(pair) != 2 or str(pair[0]).lower() != wanted:
                    continue
                text = str(pair[1])
                if regex:
                    if re.search(value, text,
                                 0 if case_sensitive else re.I):
                        return 1
                elif exact:
                    if (value == text if case_sensitive
                            else value.lower() == text.lower()):
                        return 1
                elif (value in text if case_sensitive
                      else value.lower() in text.lower()):
                    return 1
            return 0

        conn.create_function("HEADERMATCH", 6, header_match)

        def header_match_terms(headers_json, name, terms_json, joiner,
                               regex, case_sensitive, exact=0):
            # All terms are judged against one header value, so
            # an AND of two terms cannot be satisfied by two
            # different headers that share the name.
            try:
                terms = json.loads(terms_json or "[]")
            except ValueError:
                return 0
            if not terms:
                return 0
            pairs = decode_headers(headers_json)
            wanted = (name or "").lower()
            for pair in pairs:
                if len(pair) != 2 or str(pair[0]).lower() != wanted:
                    continue
                text = str(pair[1])
                hits = []
                for value in terms:
                    if regex:
                        hits.append(re.search(
                            value, text,
                            0 if case_sensitive else re.I) is not None)
                    elif exact:
                        hits.append(value == text if case_sensitive
                                    else value.lower() == text.lower())
                    else:
                        hits.append(value in text if case_sensitive
                                    else value.lower() in text.lower())
                if any(hits) if joiner == "OR" else all(hits):
                    return 1
            return 0

        conn.create_function("HEADERMATCHTERMS", 7, header_match_terms)
        conn.create_function(
            "PYCONTAINS", 3,
            lambda val, needle, cs: 1 if val and (
                needle in val if cs else needle.lower() in val.lower()) else 0)
        conn.create_function(
            "PYEXACT", 3,
            lambda val, needle, cs: 1 if val is not None and (
                val == needle if cs
                else str(val).lower() == needle.lower()) else 0)

        def attachment_exact(attachments_json, value, case_sensitive):
            try:
                items = json.loads(attachments_json or "[]")
            except (ValueError, TypeError):
                return 0
            for item in items if isinstance(items, list) else []:
                name = str(item.get("name", "")) \
                    if isinstance(item, dict) else ""
                if (name == value if case_sensitive
                        else name.lower() == value.lower()):
                    return 1
            return 0

        conn.create_function("ATTACHMENTEXACT", 3, attachment_exact)
        # Exact tag membership: tags are stored as one separated
        # string, and a LIKE would also match a longer tag that
        # merely contains the wanted name.  parse_tags is cached
        # per distinct tag string, so scanning cases stays cheap.
        conn.create_function(
            "HASTAG", 2,
            lambda tags, tag: 1 if tag in parse_tags(tags) else 0,
            deterministic=True)

    def _clear_search_cache(self) -> None:
        # The generation lets a top search that computed outside
        # the store lock tell that a scan/delete invalidated the
        # cache while it ran, so it does not store a stale result.
        self._search_generation += 1
        self._search_cache.clear()

    def _read_connection(self):
        """A short-lived read connection for aggregate/list queries.

        Running these on the store connection meant holding the
        store lock for the whole cold scan, which blocked small
        foreground writes (clearing a new-arrival badge) behind
        it; and a write waiting on the database lock held the
        store lock in turn, blocking the next page.  A separate
        connection reads a WAL snapshot without either lock.
        Background migration/refill write from other connections
        and never move this connection's total_changes, so they
        do not invalidate the aggregate cache either."""
        conn = sqlite3.connect(str(self.db_path), timeout=30)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA busy_timeout = 30000")
            conn.execute("PRAGMA cache_size = -131072")
            conn.execute("PRAGMA mmap_size = 268435456")
        except sqlite3.Error:
            pass
        self._register_functions(conn)
        return conn

    def _cached(self, key, compute):
        """Aggregate cache.  compute(conn) runs on a read
        connection without the store lock.  Any write through the
        store connection since the entries were stored
        (total_changes moved) drops them, except the small row
        updates that adjust the cache in place (see
        _note_small_write)."""
        while True:
            with self.lock:
                changes = self.conn.total_changes
                generation = self._agg_generation
                if self._scan_active and key in self._agg_cache:
                    # A scan commits every fraction of a second, so
                    # total_changes keeps moving and every list page
                    # would recompute cold aggregates against the
                    # disk the scan is thrashing.  Serve the values
                    # from before the scan until it finishes.
                    return self._agg_cache[key]
                if changes != self._agg_cache_changes:
                    self._agg_cache.clear()
                    self._agg_cache_epoch.clear()
                    self._agg_cache_changes = changes
                if key in self._agg_cache:
                    return self._agg_cache[key]
                event = self._agg_inflight.get(key)
                if event is None:
                    event = threading.Event()
                    self._agg_inflight[key] = event
                    break
            # Another thread (page load or prewarm) is computing
            # this aggregate; wait for it instead of duplicating
            # the cold scan.  The lock is not held while waiting.
            event.wait(30)
        try:
            conn = self._read_connection()
            try:
                epoch = self._agg_epoch(conn)
                value = compute(conn)
                epoch_stable = self._agg_epoch(conn) == epoch
            finally:
                conn.close()
        except BaseException:
            with self.lock:
                self._agg_inflight.pop(key, None)
                event.set()
            raise
        with self.lock:
            self._agg_inflight.pop(key, None)
            event.set()
            if self.conn.total_changes == changes \
                    and self._agg_generation == generation:
                if len(self._agg_cache) > 64:
                    self._agg_cache.clear()
                    self._agg_cache_epoch.clear()
                self._agg_cache[key] = value
                if epoch_stable:
                    self._agg_cache_epoch[key] = epoch
                else:
                    self._agg_cache_epoch.pop(key, None)
        if key[0] in ("stats", "count", "all_tags",
                      "tag_status_counts"):
            self._schedule_agg_snapshot()
        return value

    @staticmethod
    def _agg_epoch(conn) -> int:
        try:
            row = conn.execute(
                "SELECT value FROM settings WHERE key = 'agg_epoch'"
            ).fetchone()
            return int(row[0]) if row else 0
        except (sqlite3.Error, ValueError):
            return -1

    def _note_small_write(self, adjust=None, drop=None) -> None:
        """Keep the aggregate cache across a small row update.

        The write went through the store connection, so
        total_changes moved and _cached would drop every entry,
        making the next list page recompute all aggregates --
        tens of seconds on a cold multi-GB database after a
        single badge click.  Instead, re-baseline the change
        count, let adjust(cache) fix the entries the write
        affects, and drop only the entries drop(key) selects.
        Caller holds the lock."""
        self._agg_generation += 1
        self._agg_cache_changes = self.conn.total_changes
        if adjust is not None:
            adjust(self._agg_cache)
        for key in [k for k in self._agg_cache if k[0] == "list"]:
            del self._agg_cache[key]
            self._agg_cache_epoch.pop(key, None)
        if drop is not None:
            for key in [k for k in self._agg_cache if drop(k)]:
                del self._agg_cache[key]
                self._agg_cache_epoch.pop(key, None)
        # Entries kept (or adjusted) above are valid at the new
        # epoch the write just created.
        epoch = self._agg_epoch(self.conn)
        for key in self._agg_cache:
            if key in self._agg_cache_epoch:
                self._agg_cache_epoch[key] = epoch
        self._schedule_agg_snapshot()

    def _after_bulk_write(self, stale_before: bool, drop=None) -> None:
        """Cache bookkeeping after a multi-row write.  Caller
        holds the lock and has committed.  Like _write_small, but
        for writes that loop over rows: only the aggregates the
        write can affect are dropped, instead of every entry
        (which made the next list page recompute all of them)."""
        if stale_before:
            self._agg_cache.clear()
            self._agg_cache_epoch.clear()
            self._agg_cache_changes = self.conn.total_changes
        else:
            self._note_small_write(drop=drop)

    # -- persisted aggregate snapshot --------------------------------------
    # The first list page after launch otherwise pays the cold
    # count/stats/tag scans over a multi-GB database, and opening
    # the page before prewarming finishes just waits for the same
    # scans.  Persisting the default view's aggregates, tagged
    # with the aggregate epoch they were computed at, lets the
    # next launch serve them instantly when nothing that affects
    # them was written in between (triggers bump the epoch).

    def _schedule_agg_snapshot(self) -> None:
        """Save the snapshot a few seconds after aggregates settle,
        coalescing bursts (prewarm computes four in a row)."""
        with self.lock:
            if self._snapshot_timer is not None:
                self._snapshot_timer.cancel()
            timer = threading.Timer(3.0, self._save_agg_snapshot)
            timer.daemon = True
            self._snapshot_timer = timer
            timer.start()

    def _save_agg_snapshot(self) -> None:
        """Persist snapshot-eligible cache entries at the current
        epoch.  Entries computed at an older epoch are skipped, so
        a stale value is never saved under a fresh epoch."""
        try:
            with self.lock:
                epoch = self._agg_epoch(self.conn)
                if epoch < 0:
                    return
                snapshot: dict = {"epoch": epoch}
                for key, value in self._agg_cache.items():
                    if self._agg_cache_epoch.get(key) != epoch:
                        continue
                    if key[0] == "stats":
                        snapshot["stats"] = {"date": key[1],
                                             "value": value}
                    elif key[0] == "count" and key[1:9] == (
                            "", "", 0, "", False, False, "all", False) \
                            and key[11] == "" and key[12] == "has":
                        snapshot.setdefault("counts", []).append(
                            {"date_from": key[9], "date_to": key[10],
                             "value": value})
                    elif key[0] == "all_tags":
                        snapshot["all_tags"] = value
                    elif key[0] == "tag_status_counts":
                        snapshot["tag_status_counts"] = {
                            "tags": list(key[1]),
                            "value": {tag: list(pair) for tag, pair
                                      in value.items()}}
                if len(snapshot) <= 1:
                    return
                payload = json.dumps(snapshot, ensure_ascii=False)
            # Write without the store lock: a settings upsert is
            # tiny, and holding the lock through a busy_timeout
            # wait would stall page loads behind it.
            conn = sqlite3.connect(str(self.db_path), timeout=30)
            try:
                conn.execute("PRAGMA busy_timeout = 5000")
                conn.execute(
                    "INSERT INTO settings(key, value) VALUES (?, ?) "
                    "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                    ("agg_snapshot", payload))
                conn.commit()
            finally:
                conn.close()
            with self.lock:
                if self._settings_cache is not None:
                    self._settings_cache["agg_snapshot"] = payload
        except Exception:
            # A snapshot is only an optimization; the next launch
            # simply recomputes the aggregates.
            pass

    def _load_agg_snapshot(self) -> None:
        """Restore persisted aggregates into the cache when the
        epoch is unchanged.  Caller holds the lock (init time)."""
        try:
            raw = self._stored_setting("agg_snapshot")
            if not raw:
                return
            snapshot = json.loads(raw)
            epoch = self._agg_epoch(self.conn)
            if epoch < 0 or snapshot.get("epoch") != epoch:
                return
            entries = {}
            stats = snapshot.get("stats")
            if isinstance(stats, dict) and isinstance(
                    stats.get("value"), dict):
                entries[("stats", stats.get("date", ""))] = stats["value"]
            counts = snapshot.get("counts")
            if not isinstance(counts, list):
                counts = [snapshot.get("count")]
            for count in counts:
                if isinstance(count, dict) and isinstance(
                        count.get("value"), int):
                    entries[("count", "", "", 0, "", False, False,
                             "all", False, count.get("date_from", ""),
                             count.get("date_to", ""),
                             "", "has")] = count["value"]
            if isinstance(snapshot.get("all_tags"), list):
                entries[("all_tags",)] = snapshot["all_tags"]
            tsc = snapshot.get("tag_status_counts")
            if isinstance(tsc, dict) and isinstance(
                    tsc.get("value"), dict):
                entries[("tag_status_counts",
                         tuple(tsc.get("tags") or []))] = {
                    tag: list(pair) for tag, pair
                    in tsc["value"].items()}
            if not entries:
                return
            self._agg_cache.update(entries)
            for key in entries:
                self._agg_cache_epoch[key] = epoch
            self._agg_cache_changes = self.conn.total_changes
            log_timing("集計スナップショット読み込み",
                       detail=f"{len(entries)} 件")
        except Exception:
            pass

    def stats(self) -> dict:
        # Overdue depends on the calendar day, so the day is
        # part of the key even when nothing was written.
        return dict(self._cached(
            ("stats", datetime.now().date().isoformat()),
            self._stats_uncached))

    def _stats_uncached(self, conn=None) -> dict:
        # conn: a prewarm thread's own connection; then the store
        # lock is not held while the aggregate scans.
        with self.lock if conn is None else contextlib.nullcontext():
            conn = conn or self.conn
            row = conn.execute(
                "SELECT COUNT(*) AS cases, "
                "SUM(status != '完了') AS open_cases, "
                "SUM(new_flag = 1) AS new_cases, "
                "SUM(status != '完了' AND due_date IS NOT NULL "
                "AND due_date < date('now', 'localtime')) AS overdue "
                "FROM cases").fetchone()
            messages = conn.execute(
                "SELECT COUNT(*) FROM messages").fetchone()[0]
            return {"cases": row["cases"], "open_cases": row["open_cases"] or 0,
                    "new_cases": row["new_cases"] or 0,
                    "overdue": row["overdue"] or 0, "messages": messages}

    def start_prewarm(self) -> None:
        """Warm the first list page's aggregates in the background.

        The aggregate cache starts empty every launch, so the
        first page pays the cold count/stats/tag scans over a
        multi-GB database (cold index pages included).  Computing
        the default view's aggregates right after startup, on a
        separate connection without the store lock, moves that
        cost into the gap before the user opens the page and
        pulls the index pages into the OS cache."""
        if self._prewarm_thread is not None:
            return
        self._prewarm_thread = threading.Thread(
            target=self._prewarm, daemon=True)
        self._prewarm_thread.start()

    def wait_prewarm(self, timeout: float | None = None) -> bool:
        thread = self._prewarm_thread
        if thread is not None:
            thread.join(timeout)
            return not thread.is_alive()
        return True

    def _prewarm(self) -> None:
        _lower_thread_priority()
        started = time.monotonic()
        try:
            today = datetime.now().date()
            date_from = (self.get_setting("default_date_from", "")
                         or previous_fiscal_year_start(today))
            date_to = today.isoformat()
            try:
                page_size = int(self.get_setting("page_size", "20"))
            except ValueError:
                page_size = 20
            if page_size not in PAGE_SIZES:
                page_size = 20
            # Go through _cached so a page opened while prewarming
            # waits for these results instead of running the same
            # cold scans a second time in parallel.  Each step is
            # timed separately: on the real mailbox the whole
            # prewarm took 11.8 seconds, and which step dominates
            # decides the fix.  If a scan starts meanwhile, stop:
            # the scan is the foreground job, pages serve the
            # aggregates already cached, and prewarm reads would
            # only compete for the same disk.
            steps = [
                ("統計", lambda: self.stats()),
                ("件数", lambda: self.count_cases(
                    date_from=date_from, date_to=date_to)),
                ("タグ", lambda: self.all_tags()),
                # Also run the default first-page list query so
                # its index and message pages are in the OS
                # cache; the rows themselves are not cached.
                ("一覧", lambda: self.list_cases(
                    limit=page_size, date_from=date_from,
                    date_to=date_to)),
            ]
            timings = []
            for label, step in steps:
                if self._scan_active:
                    log_timing("集計先読み中断", time.monotonic() - started,
                               detail="スキャン開始のため "
                               + " ".join(timings))
                    return
                step_started = time.monotonic()
                step()
                timings.append(
                    f"{label} {time.monotonic() - step_started:.3f}秒")
            if not self._scan_active:
                # Persist now, not only on the debounce timer, so a
                # short session still leaves a snapshot for next
                # time.  Skipped during a scan: the write would
                # queue behind the scan batches.
                self._save_agg_snapshot()
            log_timing("集計先読み完了", time.monotonic() - started,
                       detail=" ".join(timings))
        except Exception:
            # Prewarming is an optimization; the first page simply
            # computes the aggregates itself if this fails.
            if self.db_path.exists():
                traceback.print_exc()

    def _case_where(self, query: str, status: str, source_id: int,
                    folder: str, only_new: bool, only_missing: bool,
                    query_field: str = "all", query_regex: bool = False,
                    date_from: str = "", date_to: str = "",
                    tag: str = "", tag_mode: str = "has"):
        clauses: list[str] = []
        params: list = []
        if status:
            clauses.append("c.status = ?")
            params.append(status)
        if only_new:
            clauses.append("c.new_flag = 1")
        if source_id:
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m JOIN locations l ON l.message_id = m.id "
                "WHERE m.case_id = c.id AND l.source_id = ? AND l.present = 1)")
            params.append(source_id)
        if folder:
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m JOIN locations l ON l.message_id = m.id "
                "WHERE m.case_id = c.id AND l.folder_path LIKE ? AND l.present = 1)")
            params.append(f"%{folder}%")
        if only_missing:
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m WHERE m.case_id = c.id AND NOT EXISTS "
                "(SELECT 1 FROM locations l WHERE l.message_id = m.id AND l.present = 1))")
        if date_from or date_to:
            # Cases with at least one mail in the range. date_iso is UTC;
            # compare by calendar date with a day of slack on both ends.
            # The bounds are precomputed as ISO strings so the
            # comparison is a plain range on date_iso and the
            # (case_id, date_iso) index can seek instead of evaluating
            # date() for every mail of every case.  date_iso is stored
            # as a UTC ISO timestamp, so string order is time order;
            # the empty string (unknown date) never matches, as with
            # date('') being NULL.
            conds, dparams = ["m.date_iso <> ''"], []
            try:
                if date_from:
                    conds.append("m.date_iso >= ?")
                    dparams.append((date.fromisoformat(date_from)
                                    - timedelta(days=1)).isoformat())
                if date_to:
                    conds.append("m.date_iso < ?")
                    dparams.append((date.fromisoformat(date_to)
                                    + timedelta(days=2)).isoformat())
            except ValueError:
                # An unparseable bound matched nothing before
                # (date(?) was NULL); keep that.
                return None, []
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m WHERE m.case_id = c.id AND "
                + " AND ".join(conds) + ")")
            params.extend(dparams)
        if tag and tag_mode == "not":
            # Cases without the tag are the majority, so an id
            # list would be huge; test membership per case
            # instead (parse_tags is cached per tag string).
            clauses.append("NOT HASTAG(c.tags, ?)")
            params.append(tag)
        elif tag:
            # Count and list both build the condition; share the
            # tagged-id scan between them (and across requests
            # until something is written).
            tagged = self._cached(("tag_ids", tag), lambda conn: [
                int(r[0]) for r in conn.execute(
                    "SELECT id, tags FROM cases WHERE tags <> ''"
                ).fetchall() if tag in parse_tags(r[1])])
            if not tagged:
                return None, []
            clauses.append(
                "c.id IN (" + ",".join("?" * len(tagged)) + ")")
            params.extend(tagged)
        if query:
            message_ids = self._search_message_ids(query, query_field, query_regex)
            if not message_ids:
                return None, []
            placeholders = ",".join("?" * len(message_ids))
            clauses.append(
                f"c.id IN (SELECT case_id FROM messages WHERE id IN ({placeholders}))")
            params.extend(message_ids)
        where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        return where, params

    def search_cases(self, cond: dict, limit: int = 500):
        """Advanced search. cond keys: keyword, subject, sender, recipients,
        body, attachment, folder, date_from, date_to, status,
        tag with tag_mode ('has' default, or 'not' for cases
        without that tag), has_attachment, only_new,
        only_missing, joiner ('AND'/'OR'),
        regex (bool), case_sensitive (bool), per-field match
        modes '<field>_match' / 'header_value_match' ('partial'
        default, or 'exact'; regex takes precedence over the mode),
        and per-field term joiners '<field>_terms_joiner' /
        'header_value_terms_joiner' ('AND' default, or 'OR') for
        the space-separated terms of a multi_terms condition
        (see cond_terms; a regex stays one whole pattern).
        Returns case rows with match_count. Raises ValueError on a
        bad regex."""
        started = time.monotonic()
        use_regex = bool(cond.get("regex"))
        case_sensitive = bool(cond.get("case_sensitive"))

        def exact_mode(key: str) -> bool:
            return cond.get(f"{key}_match") == "exact"

        def exclude_mode(key: str) -> bool:
            return cond.get(f"{key}_match") == "exclude"

        def negate(key: str, sql: str, params: list,
                   terms: list[str], columns: list[str]):
            """Field clause for an exclude (含まれない) condition.

            The whole field clause is negated, so with 全て一致 it
            means "not all of the terms are present" and with
            どれか一致 "none of the terms is present", judged
            within the one mail like every other condition.  When
            every term is indexable the negation runs as an FTS
            anti-join instead of a LIKE scan over every body, so
            an exclude-only search does not read all mail text.
            An exclude part never narrows FTS candidates: it is
            verified against candidates from positive parts."""
            if (columns and not use_regex and not case_sensitive
                    and self.fts and self.fts_trigram
                    and terms and all(indexable(t) for t in terms)):
                groups = []
                for term in terms:
                    phrase = '"' + term.replace('"', '""') + '"'
                    groups.append("(" + " OR ".join(
                        f"{c} : {phrase}" for c in columns) + ")")
                joiner = cond_terms_joiner(cond, key)
                match_expr = f" {joiner} ".join(groups)
                return ("m.id NOT IN (SELECT rowid FROM messages_fts "
                        "WHERE messages_fts MATCH ?)", [match_expr])
            return f"NOT ({sql})", params

        def expr(column: str, value: str, exact: bool = False):
            if use_regex:
                try:
                    re.compile(value)
                except re.error as exc:
                    raise ValueError(f"正規表現が不正です: {exc}") from exc
                func = "REGEXP" if case_sensitive else "REGEXPI"
                return f"{func}(?, {column})", [value]
            if exact:
                if case_sensitive:
                    return f"{column} = ?", [value]
                if self._native_match_ok(value):
                    return f"{column} = ? COLLATE NOCASE", [value]
                return (f"PYEXACT({column}, ?, ?)", [value, 0])
            if case_sensitive:
                return f"instr({column}, ?) > 0", [value]
            if self._native_match_ok(value):
                clause, pattern = self._like_clause(column, value)
                return clause, [pattern]
            return (f"PYCONTAINS({column}, ?, ?)", [value, 0])

        def combine(clauses_params, joiner: str):
            clauses = [sql for sql, _p in clauses_params]
            params = []
            for _sql, p in clauses_params:
                params.extend(p)
            if len(clauses) == 1:
                return clauses[0], params
            return "(" + f" {joiner} ".join(clauses) + ")", params

        def indexable(term: str) -> bool:
            return len(term) >= 3 and self._native_match_ok(term)

        def fts_narrowing(key: str, terms: list[str],
                          columns: list[str]):
            """FTS expression narrowing this field, plus whether
            it fully covers the field clause.

            With terms joined by AND, the indexable terms alone
            narrow the candidates and the SQL clause still checks
            the rest.  With OR, narrowing is only sound when
            every term is indexable, since a match may come from
            any one of them.  A covered partial field needs no
            re-verification: a trigram phrase match is a
            substring match, and re-checking it with LIKE over
            every candidate body was what made sender+body
            searches take minutes."""
            if use_regex:
                return None, False
            joiner = cond_terms_joiner(cond, key)
            usable = [term for term in terms if indexable(term)]
            if not usable or (joiner == "OR" and len(usable) < len(terms)):
                return None, False
            groups = []
            for term in usable:
                phrase = '"' + term.replace('"', '""') + '"'
                groups.append("(" + " OR ".join(
                    f"{c} : {phrase}" for c in columns) + ")")
            covered = (len(usable) == len(terms)
                       and not exact_mode(key) and not case_sensitive)
            return f" {joiner} ".join(groups), covered

        field_map = {
            "subject": "m.subject",
            "sender": "m.sender",
            "to": "m.to_text",
            "cc": "m.cc_text",
            "recipients": "m.recipients",
            "body": "m.body_text",
            "attachment": "m.attachments_json",
        }
        # Each part: (sql, params, fts_expr, fts_covered).
        parts: list[tuple[str, list, str | None, bool]] = []
        keyword_terms = cond_terms(cond, "keyword")
        if keyword_terms:
            term_clauses = []
            for term in keyword_terms:
                term_clauses.append(combine(
                    [expr(column, term, exact_mode("keyword"))
                     for column in ("m.subject", "m.sender",
                                    "m.recipients", "m.body_text")],
                    "OR"))
            sql, params = combine(
                term_clauses, cond_terms_joiner(cond, "keyword"))
            if exclude_mode("keyword"):
                sql, params = negate(
                    "keyword", sql, params, keyword_terms,
                    ["subject", "sender", "recipients", "body_text"])
                parts.append((sql, params, None, False))
            else:
                fts_expr, covered = fts_narrowing(
                    "keyword", keyword_terms,
                    ["subject", "sender", "recipients", "body_text"])
                parts.append((sql, params, fts_expr, covered))
        for key, column in field_map.items():
            terms = cond_terms(cond, key)
            if not terms:
                continue
            if key == "attachment" and exact_mode(key) \
                    and not use_regex:
                sql, params = combine(
                    [("ATTACHMENTEXACT(m.attachments_json, ?, ?)",
                      [term, 1 if case_sensitive else 0])
                     for term in terms],
                    cond_terms_joiner(cond, key))
                parts.append((sql, params, None, False))
                continue
            sql, params = combine(
                [expr(column, term, exact_mode(key)) for term in terms],
                cond_terms_joiner(cond, key))
            if exclude_mode(key):
                fts_columns = ([{"body": "body_text"}.get(key, key)]
                               if key in ("subject", "sender",
                                          "recipients", "body")
                               else [])
                sql, params = negate(key, sql, params, terms,
                                     fts_columns)
                parts.append((sql, params, None, False))
                continue
            fts_expr, covered = (None, False)
            if key in ("subject", "sender", "recipients", "body"):
                fts_expr, covered = fts_narrowing(
                    key, terms, [{"body": "body_text"}.get(key, key)])
            parts.append((sql, params, fts_expr, covered))
        header_name = (cond.get("header_name") or "").strip()
        header_terms = cond_terms(cond, "header_value")
        if header_name and header_terms:
            if not re.fullmatch(r"[!#$%&'*+\-.^_`|~0-9A-Za-z]+", header_name):
                raise ValueError(f"ヘッダ名が不正です: {header_name}")
            if use_regex:
                try:
                    re.compile(header_terms[0])
                except re.error as exc:
                    raise ValueError(f"正規表現が不正です: {exc}") from exc
            header_sql = \
                "HEADERMATCHTERMS(m.headers_json, ?, ?, ?, ?, ?, ?)"
            if exclude_mode("header_value"):
                header_sql = f"NOT ({header_sql})"
            parts.append((
                header_sql,
                [header_name, json.dumps(header_terms, ensure_ascii=False),
                 cond_terms_joiner(cond, "header_value"),
                 1 if use_regex else 0,
                 1 if case_sensitive else 0,
                 1 if exact_mode("header_value") else 0], None, False))
        folder_terms = cond_terms(cond, "folder")
        if folder_terms:
            inner, params = combine(
                [expr("l.folder_path", term, exact_mode("folder"))
                 for term in folder_terms],
                cond_terms_joiner(cond, "folder"))
            folder_sql = ("EXISTS (SELECT 1 FROM locations l "
                          f"WHERE l.message_id = m.id AND {inner})")
            if exclude_mode("folder"):
                folder_sql = f"NOT ({folder_sql})"
            parts.append((folder_sql, params, None, False))

        joiner = "OR" if cond.get("joiner") == "OR" else "AND"
        # Case-level conditions (status, new flag, tag) do not
        # narrow which mails count as matches; message-level
        # ones (date, attachment, missing) do.  Keeping them
        # apart lets the no-text-condition path below drive
        # from cases and count matching mails per picked case.
        case_where: list[str] = []
        case_params: list = []
        msg_where: list[str] = []
        msg_params: list = []
        if cond.get("date_from"):
            msg_where.append("m.date_iso >= ?")
            msg_params.append(cond["date_from"])
        if cond.get("date_to"):
            msg_where.append("m.date_iso < date(?, '+1 day')")
            msg_params.append(cond["date_to"])
        if cond.get("status"):
            case_where.append("c.status = ?")
            case_params.append(cond["status"])
        if cond.get("tag"):
            # Exact tag membership, has or has-not.  The
            # uncorrelated subquery is materialized once
            # instead of testing HASTAG for every joined mail.
            neg = "NOT " if cond.get("tag_mode") == "not" else ""
            case_where.append(
                f"c.id {neg}IN (SELECT id FROM cases "
                "WHERE HASTAG(tags, ?))")
            case_params.append(cond["tag"])
        if cond.get("has_attachment"):
            msg_where.append("m.attachments_json != '[]'")
        if cond.get("only_new"):
            case_where.append("c.new_flag = 1")
        if cond.get("only_missing"):
            msg_where.append(
                "NOT EXISTS (SELECT 1 FROM locations l "
                "WHERE l.message_id = m.id AND l.present = 1)")
        extra_where = case_where + msg_where
        extra_params = case_params + msg_params

        # With AND joining, every indexable condition narrows the
        # candidates through the trigram index at once (sender AND
        # body intersect in the index, instead of one condition's
        # candidates being LIKE-scanned for the other).  OR joining
        # cannot, because other conditions may match outside the
        # candidates.  Exact-mode conditions still narrow (an exact
        # match contains the phrase) but keep their exact clause.
        candidate_match = ""
        covered: set[int] = set()
        if (not use_regex and joiner == "AND"
                and self.fts and self.fts_trigram):
            match_parts = []
            for index, (_sql, _params, fts_expr, fts_covered) \
                    in enumerate(parts):
                if fts_expr is None:
                    continue
                match_parts.append(f"({fts_expr})")
                if fts_covered:
                    covered.add(index)
            if match_parts:
                candidate_match = " AND ".join(match_parts)

        def build_where(skip_covered: bool):
            clauses, params = [], []
            active = [(sql, p) for index, (sql, p, _fts, _cov)
                      in enumerate(parts)
                      if not (skip_covered and index in covered)]
            if active:
                clauses.append(
                    "(" + f" {joiner} ".join(sql for sql, _p in active)
                    + ")")
                for _sql, p in active:
                    params.extend(p)
            clauses.extend(extra_where)
            params.extend(extra_params)
            return clauses, params

        def run(conn, use_candidates: bool):
            clauses, params = build_where(use_candidates)
            join = " JOIN cand f ON f.mid = m.id" if use_candidates else ""
            # Phase 1 picks the cases only.  Selecting c.* and the
            # per-case subqueries in the same query made SQLite
            # evaluate them for every matching group before the
            # LIMIT, which dominated common-term searches.
            sql = ("SELECT c.id AS cid, COUNT(m.id) AS match_count "
                   "FROM cases c JOIN messages m ON m.case_id = c.id"
                   + join)
            if clauses:
                sql += " WHERE " + " AND ".join(clauses)
            sql += (" GROUP BY c.id ORDER BY c.last_message_at DESC, "
                    "c.id DESC LIMIT ?")
            picked = conn.execute(sql, params + [limit]).fetchall()
            return finish(conn, picked)

        def run_case_driven(conn):
            """No text condition: drive from cases in
            last-message order and stop at the limit.

            The joined form scanned every mail in the date
            range through the date index, grouped all of them
            by case in a temp B-tree, then sorted every group
            before the LIMIT could apply; on a multi-GB
            mailbox with most mail before the end date that
            took minutes, while the top page (EXISTS per case,
            page-sized) answered at once.  Here each scanned
            case costs one (case_id, date_iso) index probe,
            and the match count is computed only for the
            picked cases."""
            msg_cond = (" AND " + " AND ".join(msg_where)
                        if msg_where else "")
            clauses = list(case_where)
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m "
                "WHERE m.case_id = c.id" + msg_cond + ")")
            sql = ("SELECT c.id AS cid, "
                   "(SELECT COUNT(*) FROM messages m "
                   "WHERE m.case_id = c.id" + msg_cond + ") "
                   "AS match_count FROM cases c WHERE "
                   + " AND ".join(clauses)
                   + " ORDER BY c.last_message_at DESC, c.id DESC "
                     "LIMIT ?")
            picked = conn.execute(
                sql, msg_params + case_params + msg_params
                + [limit]).fetchall()
            return finish(conn, picked)

        def finish(conn, picked):
            if not picked:
                return []
            ids = [int(r["cid"]) for r in picked]
            placeholders = ",".join("?" * len(ids))
            details = {
                int(r["id"]): dict(r)
                for r in conn.execute(
                    f"""
                    SELECT c.*,
                           (SELECT COUNT(*) FROM messages mm
                            WHERE mm.case_id = c.id) AS message_count,
                           (SELECT mm.subject FROM messages mm
                            WHERE mm.case_id = c.id
                            ORDER BY mm.date_iso DESC, mm.id DESC LIMIT 1)
                               AS latest_subject,
                           (SELECT mm.subject FROM messages mm
                            WHERE mm.case_id = c.id
                            ORDER BY mm.date_iso ASC, mm.id ASC LIMIT 1)
                               AS first_subject
                    FROM cases c WHERE c.id IN ({placeholders})
                    """, ids)}
            rows = []
            for r in picked:
                row = details.get(int(r["cid"]))
                if row is not None:
                    row["match_count"] = r["match_count"]
                    rows.append(row)
            return rows

        # A read connection, not the store lock: a long search must
        # not block badge clicks and page loads behind it (and
        # background writes do not block it either, under WAL).
        conn = self._read_connection()
        try:
            if candidate_match:
                # Materialize candidates in a temp table: the
                # planner then scans the messages case index and
                # probes the temp table instead of fetching every
                # candidate message row, and an empty candidate
                # set is known before the main query runs.
                conn.execute(
                    "CREATE TEMP TABLE cand (mid INTEGER PRIMARY KEY)")
                conn.execute(
                    "INSERT INTO cand SELECT rowid FROM messages_fts "
                    "WHERE messages_fts MATCH ?", (candidate_match,))
                count = conn.execute(
                    "SELECT COUNT(*) FROM cand").fetchone()[0]
                rows = run(conn, True) if count else []
            elif not parts:
                rows = run_case_driven(conn)
            else:
                rows = run(conn, False)
            # No exact-scan fallback when the index yields
            # nothing: fts_trigram is only true once the index is
            # complete and maintained, and a trigram phrase match
            # is a substring match, so an empty candidate set is
            # a true no-hit.  The old fallback re-scanned every
            # body with LIKE in exactly that case, which took
            # minutes on a large mailbox for a search with no
            # results at all.
        finally:
            conn.close()
            log_timing(
                "詳細検索", time.monotonic() - started,
                f"結果 {len(rows) if 'rows' in locals() else 0} 件 / "
                f"FTS候補絞り込み {'あり' if candidate_match else 'なし'} / "
                f"組み合わせ {joiner}"
                + (" / 正規表現" if use_regex else ""))
        return rows

    def count_cases(self, query: str = "", status: str = "", source_id: int = 0,
                    folder: str = "", only_new: bool = False,
                    only_missing: bool = False, query_field: str = "all",
                    query_regex: bool = False, date_from: str = "",
                    date_to: str = "", tag: str = "",
                    tag_mode: str = "has") -> int:
        # The count scans every case against the conditions (the
        # default date range alone makes it an EXISTS per case),
        # while the list itself stops after one page.  Cache it
        # until the next write; see _cached.
        key = ("count", query, status, source_id, folder, only_new,
               only_missing, query_field, query_regex, date_from,
               date_to, tag, tag_mode)
        return self._cached(key, lambda conn: self._count_cases_uncached(
            query, status, source_id, folder, only_new, only_missing,
            query_field, query_regex, date_from, date_to, tag,
            tag_mode, conn=conn))

    def _count_cases_uncached(self, query, status, source_id, folder,
                              only_new, only_missing, query_field,
                              query_regex, date_from, date_to, tag,
                              tag_mode="has", conn=None) -> int:
        where, params = self._case_where(query, status, source_id, folder,
                                         only_new, only_missing,
                                         query_field, query_regex,
                                         date_from, date_to, tag, tag_mode)
        if where is None:
            return 0
        # Without a status/tag/query filter the planner scans the
        # thread_key index, whose order is unrelated to case_id,
        # so the date EXISTS probes jump around the
        # (case_id, date_iso) index; a rowid scan keeps them
        # local and was faster cold on a large database.
        # A tag-not filter matches most cases, so it counts
        # like no tag filter: a rowid scan, not an index walk.
        indexed = ("" if (status or query
                          or (tag and tag_mode != "not"))
                   else " NOT INDEXED")
        with self.lock if conn is None else contextlib.nullcontext():
            return (conn or self.conn).execute(
                f"SELECT COUNT(*) FROM cases c{indexed} {where}",
                params).fetchone()[0]

    def list_cases(self, query: str = "", status: str = "", source_id: int = 0,
                   folder: str = "", only_new: bool = False,
                   only_missing: bool = False, limit: int = 200,
                   offset: int = 0, sort: str = "",
                   query_field: str = "all",
                   query_regex: bool = False, date_from: str = "",
                   date_to: str = "", tag: str = "",
                   tag_mode: str = "has") -> list[dict]:
        # Cache the page rows like the aggregates: reloading the
        # top page otherwise re-runs the whole list query (page
        # selection plus per-case detail subqueries fetching
        # bodies) against a multi-GB database every time, even
        # though nothing changed.  Any write through the store
        # connection drops the cache (total_changes), small row
        # updates drop just the list entries (see
        # _note_small_write), and during a scan the pre-scan page
        # is served like the pre-scan aggregates.
        key = ("list", query, status, source_id, folder, only_new,
               only_missing, limit, offset, sort, query_field,
               query_regex, date_from, date_to, tag, tag_mode)

        def compute(conn):
            built = self._list_cases_query(
                query, status, source_id, folder, only_new,
                only_missing, limit, offset, sort, query_field,
                query_regex, date_from, date_to, tag, tag_mode)
            if built is None:
                return []
            sql, params = built
            return [dict(r) for r in conn.execute(sql, params)]

        return list(self._cached(key, compute))

    def _list_cases_query(self, query, status, source_id, folder,
                          only_new, only_missing, limit, offset, sort,
                          query_field, query_regex, date_from, date_to,
                          tag, tag_mode="has"):
        where, params = self._case_where(query, status, source_id, folder,
                                         only_new, only_missing,
                                         query_field, query_regex,
                                         date_from, date_to, tag, tag_mode)
        if where is None:
            return None
        if sort == "last_asc":
            order_by = "c.last_message_at ASC"
        elif sort == "last_desc":
            order_by = "c.last_message_at DESC"
        else:
            order_by = ("c.new_flag DESC, "
                        "CASE c.status WHEN '未対応' THEN 0 WHEN '対応中' THEN 1 "
                        "WHEN '保留' THEN 2 ELSE 3 END, "
                        "CASE c.priority WHEN '高' THEN 0 WHEN '中' THEN 1 "
                        "WHEN '低' THEN 2 ELSE 3 END, "
                        "COALESCE(c.due_date, '9999-12-31'), "
                        "c.last_message_at DESC")
        # Pick the page of case ids first, then evaluate the detail
        # subqueries only for those rows. Evaluating them for every
        # matching case makes deep pages (and large mailboxes) slow.
        # The inner order is repeated outside so ties keep their
        # page order; id breaks remaining ties deterministically.
        sql = f"""
            SELECT c.*,
                   (SELECT COUNT(*) FROM messages m WHERE m.case_id = c.id) AS message_count,
                   (SELECT m.sender FROM messages m WHERE m.case_id = c.id
                    ORDER BY m.date_iso DESC LIMIT 1) AS last_sender,
                   (SELECT substr(m.body_text, 1, 2000) FROM messages m
                    WHERE m.case_id = c.id
                    ORDER BY m.date_iso DESC, m.id DESC LIMIT 1) AS last_body,
                   (SELECT m.subject FROM messages m WHERE m.case_id = c.id
                    ORDER BY m.date_iso DESC, m.id DESC LIMIT 1)
                       AS latest_subject,
                   (SELECT m.subject FROM messages m WHERE m.case_id = c.id
                    ORDER BY m.date_iso ASC, m.id ASC LIMIT 1)
                       AS first_subject
            FROM cases c
            WHERE c.id IN (SELECT c.id FROM cases c {where}
                           ORDER BY {order_by}, c.id DESC
                           LIMIT ? OFFSET ?)
            ORDER BY {order_by}, c.id DESC
        """
        params.extend([limit, offset])
        return sql, params

    @staticmethod
    def _native_match_ok(term: str) -> bool:
        # LIKE and the trigram index fold case for ASCII only, while
        # PYCONTAINS folds Unicode. They agree unless the term itself
        # has non-ASCII cased letters (full-width Latin, accents).
        return not any(ord(c) > 127 and c.lower() != c.upper()
                       for c in term)

    @staticmethod
    def _like_clause(column: str, term: str):
        pattern = "%" + term.replace("\\", "\\\\").replace(
            "%", "\\%").replace("_", "\\_") + "%"
        return f"{column} LIKE ? ESCAPE '\\'", pattern

    def _fts_match_expr(self, terms: list[str], columns: list[str]) -> str:
        # One quoted phrase per term; a trigram phrase match is a
        # substring match, so candidates are a superset of the exact
        # matches and still get verified below.
        parts = []
        for term in terms:
            phrase = '"' + term.replace('"', '""') + '"'
            parts.append("(" + " OR ".join(
                f"{c} : {phrase}" for c in columns) + ")")
        return " AND ".join(parts)

    def _search_message_ids(self, query: str, field: str = "all",
                            use_regex: bool = False) -> list[int]:
        columns = {
            "subject": ["subject"], "sender": ["sender"],
            "recipients": ["recipients"], "body": ["body_text"],
        }.get(field, ["subject", "sender", "recipients", "body_text"])
        query = query.strip()
        if not query:
            return []
        cache_key = (query, field, use_regex)
        with self.lock:
            cached = self._search_cache.get(cache_key)
            if cached is not None:
                return list(cached)
            generation = self._search_generation
        if use_regex:
            try:
                re.compile(query)
            except re.error as exc:
                raise ValueError(f"正規表現が不正です: {exc}") from exc
        # Run on a read connection without the store lock, like the
        # advanced search: holding the lock for a whole top search
        # blocked badge clicks and page loads behind it, and a
        # write waiting on the database lock held the store lock
        # in turn.  Under WAL the read snapshot is not blocked by
        # background migration/refill writes either.
        started = time.monotonic()
        conn = self._read_connection()
        try:
            if use_regex:
                clause = "(" + " OR ".join(
                    f"REGEXPI(?, {c})" for c in columns) + ")"
                rows = conn.execute(
                    f"SELECT id FROM messages WHERE {clause} "
                    "ORDER BY date_iso DESC, id DESC LIMIT 5000",
                    [query] * len(columns)).fetchall()
                result = [int(r[0]) for r in rows]
                fts_used = False
            else:
                result, fts_used = self._search_message_ids_plain(
                    query, columns, conn)
        finally:
            conn.close()
            log_timing(
                "トップ検索", time.monotonic() - started,
                f"対象 {field} / "
                f"結果 {len(result) if 'result' in locals() else 0} 件 / "
                f"FTS候補絞り込み "
                f"{'あり' if 'fts_used' in locals() and fts_used else 'なし'}"
                + (" / 正規表現" if use_regex else ""))
        with self.lock:
            if self._search_generation == generation:
                if len(self._search_cache) > 32:
                    self._clear_search_cache()
                self._search_cache[cache_key] = list(result)
        return result

    def _search_message_ids_plain(self, query: str,
                                  columns: list[str],
                                  conn) -> tuple[list[int], bool]:
        # A term prefixed with - excludes mail containing it in
        # the searched field, judged within the one mail like the
        # positive terms.  A lone - stays a literal term.
        raw_terms = [t for t in re.split(r"\s+", query) if t]
        terms = [t for t in raw_terms
                 if not (t.startswith("-") and len(t) > 1)]
        excluded = [t[1:] for t in raw_terms
                    if t.startswith("-") and len(t) > 1]

        def exact_clause(term: str):
            if self._native_match_ok(term):
                sub, sub_params = [], []
                for c in columns:
                    clause, pattern = self._like_clause(c, term)
                    sub.append(clause)
                    sub_params.append(pattern)
                return "(" + " OR ".join(sub) + ")", sub_params
            return ("(" + " OR ".join(
                f"PYCONTAINS({c}, ?, 0)" for c in columns) + ")",
                [term] * len(columns))

        def absence_clauses(neg_terms):
            clauses, params = [], []
            for term in neg_terms:
                clause, sub_params = exact_clause(term)
                clauses.append(f"NOT {clause}")
                params.extend(sub_params)
            return clauses, params

        def indexable(term: str) -> bool:
            return len(term) >= 3 and self._native_match_ok(term)

        def fts_group(term: str) -> str:
            phrase = '"' + term.replace('"', '""') + '"'
            return "(" + " OR ".join(
                f"{c} : {phrase}" for c in columns) + ")"

        fts_ready = bool(self.fts and self.fts_trigram)
        # Excluded terms that the index can answer are folded
        # into the MATCH expression as a NOT, so no body is read
        # to reject them; short excluded terms are verified
        # exactly on the candidates instead.
        neg_indexed = [t for t in excluded if indexable(t)] \
            if fts_ready else []
        neg_exact = [t for t in excluded if t not in neg_indexed]

        if not terms:
            # Exclusion only: newest mail not containing the
            # excluded terms, capped like a positive search.
            if neg_indexed and not neg_exact:
                match_expr = " OR ".join(
                    fts_group(t) for t in neg_indexed)
                rows = conn.execute(
                    "SELECT id FROM messages WHERE id NOT IN "
                    "(SELECT rowid FROM messages_fts "
                    "WHERE messages_fts MATCH ?) "
                    "ORDER BY date_iso DESC, id DESC LIMIT 5000",
                    (match_expr,)).fetchall()
                return [int(r[0]) for r in rows], True
            clauses, params = absence_clauses(excluded)
            rows = conn.execute(
                f"SELECT id FROM messages WHERE {' AND '.join(clauses)} "
                "ORDER BY date_iso DESC, id DESC LIMIT 5000",
                params).fetchall()
            return [int(r[0]) for r in rows], False

        # The trigram index needs at least 3 characters per term, so
        # short terms (a 2-character Japanese word, say) cannot use
        # it; longer terms in the same query still narrow the
        # candidates.  Terms with non-ASCII cased letters cannot
        # use it either (the index folds ASCII case only).
        covered = [t for t in terms if indexable(t)]
        uncovered = [t for t in terms if t not in covered]
        if fts_ready and covered:
            # Trust the completed index, as the advanced search
            # already does: a trigram phrase match is a substring
            # match (punctuation in an address included), so the
            # candidates for the covered terms are exact for those
            # terms and a superset for the whole query.  The old
            # code re-verified every candidate with LIKE over all
            # columns, and when no candidate verified it fell
            # through to a full LIKE scan of every body -- an
            # address search with no hits took minutes on a large
            # mailbox.  Only the uncovered terms still need exact
            # verification, and an empty result is a true no-hit.
            match_expr = self._fts_match_expr(covered, columns)
            if neg_indexed:
                match_expr = ("(" + match_expr + ") NOT ("
                              + " OR ".join(fts_group(t)
                                            for t in neg_indexed)
                              + ")")
            if not uncovered and not neg_exact:
                rows = conn.execute(
                    "SELECT rowid FROM messages_fts "
                    "WHERE messages_fts MATCH ? "
                    "ORDER BY rowid LIMIT 5000",
                    (match_expr,)).fetchall()
                return [int(r[0]) for r in rows], True
            clauses, params = [], []
            for term in uncovered:
                clause, sub_params = exact_clause(term)
                clauses.append(clause)
                params.extend(sub_params)
            neg_clauses, neg_params = absence_clauses(neg_exact)
            clauses.extend(neg_clauses)
            params.extend(neg_params)
            exact = " AND ".join(clauses)
            result: list[int] = []
            offset = 0
            while len(result) < 5000:
                candidates = [int(r[0]) for r in conn.execute(
                    "SELECT rowid FROM messages_fts "
                    "WHERE messages_fts MATCH ? "
                    "ORDER BY rowid LIMIT 5000 OFFSET ?",
                    (match_expr, offset)).fetchall()]
                if not candidates:
                    break
                offset += len(candidates)
                placeholders = ",".join("?" * len(candidates))
                rows = conn.execute(
                    f"SELECT id FROM messages "
                    f"WHERE id IN ({placeholders}) AND {exact} "
                    "ORDER BY id",
                    candidates + params).fetchall()
                result.extend(int(r[0]) for r in rows)
                if len(candidates) < 5000:
                    break
            return result[:5000], True
        # No usable index term (all terms short or non-native, or
        # the index is still rebuilding): exact scan.  The date
        # index order lets a common term stop at the 5000 cap
        # without reading every body.
        clauses, params = [], []
        for term in terms:
            clause, sub_params = exact_clause(term)
            clauses.append(clause)
            params.extend(sub_params)
        neg_clauses, neg_params = absence_clauses(excluded)
        clauses.extend(neg_clauses)
        params.extend(neg_params)
        rows = conn.execute(
            f"SELECT id FROM messages WHERE {' AND '.join(clauses)} "
            "ORDER BY date_iso DESC, id DESC LIMIT 5000",
            params).fetchall()
        return [int(r[0]) for r in rows], False

    def get_case(self, case_id: int) -> sqlite3.Row | None:
        # Include the first/latest message subjects so the detail page
        # derives its heading from the messages like the list does.
        # cases.title is fixed at creation time and can keep a garbled
        # subject from an old import even after a rescan repaired the
        # message subjects.
        with self.lock:
            return self.conn.execute(
                """
                SELECT c.*,
                       (SELECT mm.subject FROM messages mm
                        WHERE mm.case_id = c.id
                        ORDER BY mm.date_iso DESC, mm.id DESC LIMIT 1)
                           AS latest_subject,
                       (SELECT mm.subject FROM messages mm
                        WHERE mm.case_id = c.id
                        ORDER BY mm.date_iso ASC, mm.id ASC LIMIT 1)
                           AS first_subject
                FROM cases c WHERE c.id = ?
                """, (case_id,)).fetchone()

    def _sync_case_title(self, case_id: int) -> None:
        """Keep cases.title following the oldest message subject.

        The title is set when the case is created; without this, a
        rescan that repairs a garbled subject (or an older mail
        joining the thread) leaves the stored title stale.
        """
        row = self.conn.execute(
            """
            SELECT c.title,
                   (SELECT mm.subject FROM messages mm
                    WHERE mm.case_id = c.id
                    ORDER BY mm.date_iso ASC, mm.id ASC LIMIT 1)
                       AS first_subject
            FROM cases c WHERE c.id = ?
            """, (case_id,)).fetchone()
        if row is None or not row["first_subject"]:
            return
        title = normalize_subject(row["first_subject"]) \
            or row["first_subject"]
        if title != row["title"]:
            self.conn.execute(
                "UPDATE cases SET title = ? WHERE id = ?",
                (title, case_id))

    def case_messages(self, case_id: int) -> list[sqlite3.Row]:
        with self.lock:
            return self.conn.execute(
                "SELECT * FROM messages WHERE case_id = ? ORDER BY date_iso, id",
                (case_id,)).fetchall()

    def message_locations(self, message_id: int) -> list[sqlite3.Row]:
        with self.lock:
            return self.conn.execute(
                """
                SELECT l.*, s.name AS source_name, s.type AS source_type
                FROM locations l JOIN sources s ON s.id = l.source_id
                WHERE l.message_id = ? ORDER BY l.present DESC, s.id
                """, (message_id,)).fetchall()

    def get_message(self, message_id: int) -> sqlite3.Row | None:
        with self.lock:
            return self.conn.execute(
                "SELECT * FROM messages WHERE id = ?", (message_id,)).fetchone()

    def update_case(self, case_id: int, status: str, priority: str,
                    due_date: str, memo: str, tags: str) -> None:
        if status not in STATUSES:
            status = "未対応"
        if priority not in PRIORITIES:
            priority = "中"
        self._write_small(
            "UPDATE cases SET status = ?, priority = ?, due_date = ?, "
            "memo = ?, tags = ?, new_flag = 0, updated_at = ? "
            "WHERE id = ?",
            (status, priority, due_date or None, memo,
             format_tags(tags), now_iso(), case_id),
            drop=lambda key: key[0] in (
                "stats", "count", "all_tags", "tag_counts",
                "tag_status_counts", "tag_ids"))

    # -- settings ---------------------------------------------------------
    def get_setting(self, key: str, default: str = "") -> str:
        # Every page reads several settings; load them once and
        # keep the copy current in set_setting.  This process is
        # the only writer.
        with self.lock:
            if self._settings_cache is None:
                self._settings_cache = {
                    r[0]: r[1] for r in self.conn.execute(
                        "SELECT key, value FROM settings")}
            return self._settings_cache.get(key, default)

    def _write_small(self, sql: str, params, adjust=None,
                     drop=None) -> int:
        """One small foreground UPDATE, retrying while locked.

        Background migration/refill batches hold the SQLite write
        lock; with the store connection's 30-second busy_timeout
        a badge click used to wait that long holding the store
        lock (blocking every page behind it) and then fail.
        Here each attempt waits at most a few seconds, the store
        lock is released between attempts so pages keep loading,
        and the aggregate cache is adjusted in place instead of
        being dropped (see _note_small_write)."""
        deadline = time.monotonic() + 60
        while True:
            try:
                with self.lock:
                    # If an earlier write already moved
                    # total_changes past the cache, the entries are
                    # stale for reasons this write does not know
                    # about; re-baselining would preserve them.
                    stale_before = (
                        self.conn.total_changes
                        != self._agg_cache_changes)
                    self.conn.execute("PRAGMA busy_timeout = 3000")
                    try:
                        cur = self.conn.execute(sql, params)
                        rowcount = cur.rowcount
                        self.conn.commit()
                    finally:
                        self.conn.execute("PRAGMA busy_timeout = 30000")
                    if stale_before:
                        self._agg_cache.clear()
                        self._agg_cache_epoch.clear()
                        self._agg_cache_changes = \
                            self.conn.total_changes
                    else:
                        self._note_small_write(adjust, drop)
                    return rowcount
            except sqlite3.OperationalError as exc:
                if "locked" not in str(exc).lower() \
                        or time.monotonic() >= deadline:
                    with self.lock:
                        self.conn.rollback()
                    raise
                with self.lock:
                    self.conn.rollback()
                time.sleep(0.2)

    def set_setting(self, key: str, value: str) -> None:
        if self.get_setting(key, "\0missing") == value:
            return
        self._write_small(
            "INSERT INTO settings(key, value) VALUES (?, ?) "
            "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            (key, value))
        with self.lock:
            if self._settings_cache is not None:
                self._settings_cache[key] = value

    # -- bulk status updates ----------------------------------------------
    def clear_new_flag(self, case_id: int) -> None:
        cleared = self._write_small(
            "UPDATE cases SET new_flag = 0 WHERE id = ? "
            "AND new_flag = 1", (case_id,),
            drop=lambda key: key[0] == "count" and key[5])
        if cleared:
            with self.lock:
                for key, value in self._agg_cache.items():
                    if key[0] == "stats" and isinstance(value, dict):
                        value["new_cases"] = max(
                            0, value.get("new_cases", 0) - cleared)

    def update_case_priority(self, case_id: int, priority: str) -> bool:
        # Priority always has a value; blank (none) is not settable.
        if priority not in PRIORITIES:
            return False
        # Priority is not part of any cached aggregate.
        return self._write_small(
            "UPDATE cases SET priority = ?, updated_at = ? WHERE id = ?",
            (priority, now_iso(), case_id)) > 0

    def update_case_due(self, case_id: int, due_date: str) -> bool:
        if due_date:
            try:
                datetime.strptime(due_date, "%Y-%m-%d")
            except ValueError:
                return False
        # Only the overdue figure in stats can change.
        return self._write_small(
            "UPDATE cases SET due_date = ?, updated_at = ? WHERE id = ?",
            (due_date or None, now_iso(), case_id),
            drop=lambda key: key[0] == "stats") > 0

    def update_case_tags(self, case_id: int, tags) -> list[str] | None:
        """Replace one case's tags (list-page tag dropdown).

        Returns the saved tag list, or None when the case does not
        exist.  The new-arrival flag is left alone, as with bulk
        tagging: tagging is not reading."""
        wanted = parse_tags(tags)
        changed = self._write_small(
            "UPDATE cases SET tags = ?, updated_at = ? WHERE id = ?",
            (format_tags(wanted), now_iso(), case_id),
            drop=lambda key: key[0] in ("all_tags", "tag_counts",
                                         "tag_status_counts", "tag_ids")
            or (key[0] == "count" and len(key) > 11 and key[11]))
        return wanted if changed else None

    def bulk_update_status(self, case_ids: list[int], status: str) -> int:
        if status not in STATUSES or not case_ids:
            return 0
        placeholders = ",".join("?" * len(case_ids))
        # Status feeds stats, filtered counts and per-tag status
        # counts; tag lists themselves do not change.
        return self._write_small(
            f"UPDATE cases SET status = ?, new_flag = 0, updated_at = ? "
            f"WHERE id IN ({placeholders})",
            [status, now_iso(), *case_ids],
            drop=lambda key: key[0] in ("stats", "count",
                                         "tag_status_counts"))

    def bulk_update_status_by_date(self, status: str, date_from: str = "",
                                   date_to: str = "",
                                   current_status: str = "") -> int:
        """Update cases whose latest message date falls in the range."""
        if status not in STATUSES or not (date_from or date_to):
            return 0
        clauses, params = [], []
        if date_from:
            clauses.append("date(last_message_at) >= date(?)")
            params.append(date_from)
        if date_to:
            clauses.append("date(last_message_at) <= date(?)")
            params.append(date_to)
        if current_status:
            clauses.append("status = ?")
            params.append(current_status)
        with self.lock:
            stale_before = (self.conn.total_changes
                            != self._agg_cache_changes)
            cur = self.conn.execute(
                "UPDATE cases SET status = ?, new_flag = 0, updated_at = ? WHERE "
                + " AND ".join(clauses),
                [status, now_iso(), *params])
            self.conn.commit()
            if cur.rowcount:
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "stats", "count", "tag_status_counts"))
            return cur.rowcount

    def count_missing_messages(self) -> int:
        with self.lock:
            return self.conn.execute(
                "SELECT COUNT(*) FROM messages m WHERE NOT EXISTS "
                "(SELECT 1 FROM locations l WHERE l.message_id = m.id "
                "AND l.present = 1)").fetchone()[0]

    def _delete_messages(self, ids: list[int]) -> tuple[int, int]:
        """Delete message records; cases left empty are deleted too.
        Caller holds the lock. Returns (messages, cases) deleted."""
        if not ids:
            return 0, 0
        placeholders = ",".join("?" * len(ids))
        case_ids = [int(r[0]) for r in self.conn.execute(
            f"SELECT DISTINCT case_id FROM messages "
            f"WHERE id IN ({placeholders})", ids)]
        self.conn.execute(
            f"DELETE FROM locations WHERE message_id IN ({placeholders})",
            ids)
        if self.fts and self._fts_rebuilding:
            # The refill thread owns the index; hand it the old
            # values so it can remove these documents when it
            # catches up (the content rows are about to disappear,
            # and an external-content index cannot reconstruct the
            # indexed terms without them).
            for r in self.conn.execute(
                    f"SELECT id, subject, sender, recipients, body_text "
                    f"FROM messages WHERE id IN ({placeholders})", ids):
                if int(r[0]) not in self._fts_dirty:
                    self._fts_dirty[int(r[0])] = (
                        r[1], r[2], r[3], r[4])
        elif self.fts:
            # Before the content rows go: a plain DELETE on an
            # external-content index reads the old values from them.
            try:
                self.conn.execute(
                    f"DELETE FROM messages_fts WHERE rowid IN ({placeholders})",
                    ids)
            except Exception:
                pass
        self.conn.execute(
            f"DELETE FROM messages WHERE id IN ({placeholders})", ids)
        cases_deleted = 0
        for case_id in case_ids:
            remaining = self.conn.execute(
                "SELECT COUNT(*) FROM messages WHERE case_id = ?",
                (case_id,)).fetchone()[0]
            if remaining:
                self.conn.execute(
                    "UPDATE cases SET last_message_at = "
                    "(SELECT MAX(date_iso) FROM messages "
                    "WHERE case_id = ?) WHERE id = ?",
                    (case_id, case_id))
            else:
                self.conn.execute(
                    "DELETE FROM case_aliases WHERE case_id = ?",
                    (case_id,))
                self.conn.execute(
                    "DELETE FROM cases WHERE id = ?", (case_id,))
                cases_deleted += 1
        self.conn.commit()
        self._clear_search_cache()
        return len(ids), cases_deleted

    def delete_missing_messages(self) -> tuple[int, int]:
        """Delete DB records of mail whose original is gone everywhere."""
        with self.lock, self.conn:
            ids = [int(r[0]) for r in self.conn.execute(
                "SELECT m.id FROM messages m WHERE NOT EXISTS "
                "(SELECT 1 FROM locations l WHERE l.message_id = m.id "
                "AND l.present = 1)")]
            return self._delete_messages(ids)

    def delete_missing_message(self, message_id: int) -> tuple[bool, int | None]:
        """Delete one missing-original message record.
        Returns (deleted, case_id); case_id is None when the case
        itself was deleted with it."""
        with self.lock, self.conn:
            row = self.conn.execute(
                "SELECT case_id FROM messages m WHERE m.id = ? AND NOT EXISTS "
                "(SELECT 1 FROM locations l WHERE l.message_id = m.id "
                "AND l.present = 1)", (message_id,)).fetchone()
            if row is None:
                return False, None
            case_id = int(row[0])
            _, cases_deleted = self._delete_messages([message_id])
            return True, (None if cases_deleted else case_id)

    def missing_by_folder(self) -> list[sqlite3.Row]:
        """Missing-original counts grouped by source and folder."""
        with self.lock:
            return self.conn.execute(
                "SELECT l.source_id, s.name AS source_name, l.folder_path, "
                "COUNT(DISTINCT m.id) AS count "
                "FROM messages m "
                "JOIN locations l ON l.message_id = m.id AND l.present = 0 "
                "JOIN sources s ON s.id = l.source_id "
                "WHERE NOT EXISTS (SELECT 1 FROM locations p "
                "WHERE p.message_id = m.id AND p.present = 1) "
                "GROUP BY l.source_id, l.folder_path "
                "ORDER BY s.id, l.folder_path").fetchall()

    def delete_missing_in_folder(self, source_id: int,
                                 folder_path: str) -> tuple[int, int]:
        """Delete missing-original mail recorded under one folder."""
        with self.lock, self.conn:
            ids = [int(r[0]) for r in self.conn.execute(
                "SELECT DISTINCT m.id FROM messages m "
                "JOIN locations l ON l.message_id = m.id AND l.present = 0 "
                "WHERE l.source_id = ? AND l.folder_path = ? "
                "AND NOT EXISTS (SELECT 1 FROM locations p "
                "WHERE p.message_id = m.id AND p.present = 1)",
                (source_id, folder_path))]
            return self._delete_messages(ids)

    # -- tags -------------------------------------------------------------
    def all_tags(self) -> list[str]:
        """Every tag in use on a case or named by an auto-tag rule."""
        return list(self._cached(("all_tags",),
                                 self._all_tags_uncached))

    def _all_tags_uncached(self, conn=None) -> list[str]:
        with self.lock if conn is None else contextlib.nullcontext():
            conn = conn or self.conn
            tags: list[str] = []
            # Untagged cases are usually the majority; let SQL skip
            # them and collapse identical tag strings before parsing.
            for (value,) in conn.execute(
                    "SELECT DISTINCT tags FROM cases WHERE tags <> ''"):
                tags.extend(parse_tags(value))
            for (value,) in conn.execute(
                    "SELECT DISTINCT tag FROM tag_rules WHERE tag <> ''"):
                tags.extend(parse_tags(value))
            return sorted(set(tags))

    def tag_counts(self) -> list[tuple[str, int]]:
        return list(self._cached(("tag_counts",),
                                 self._tag_counts_uncached))

    def _tag_counts_uncached(self, conn=None) -> list[tuple[str, int]]:
        counts: dict[str, int] = {}
        with self.lock if conn is None else contextlib.nullcontext():
            for value, count in (conn or self.conn).execute(
                    "SELECT tags, COUNT(*) FROM cases WHERE tags <> '' "
                    "GROUP BY tags"):
                for tag in parse_tags(value):
                    counts[tag] = counts.get(tag, 0) + count
        return sorted(counts.items())

    def tag_status_counts(self, tags: list[str]) -> dict:
        """Per tag: (cases with status 未対応, all cases)."""
        cached = self._cached(
            ("tag_status_counts", tuple(tags)),
            lambda conn: self._tag_status_counts_uncached(tags,
                                                          conn=conn))
        return {tag: list(pair) for tag, pair in cached.items()}

    def _tag_status_counts_uncached(self, tags: list[str],
                                    conn=None) -> dict:
        result = {tag: [0, 0] for tag in tags}
        if not tags:
            return result
        with self.lock if conn is None else contextlib.nullcontext():
            for value, status, count in (conn or self.conn).execute(
                    "SELECT tags, status, COUNT(*) FROM cases "
                    "WHERE tags <> '' GROUP BY tags, status"):
                for tag in parse_tags(value):
                    if tag in result:
                        result[tag][1] += count
                        if status == "未対応":
                            result[tag][0] += count
        return result

    def bulk_update_tags(self, case_ids: list[int], tags,
                         remove: bool = False) -> int:
        """Add tags to (or remove them from) the selected cases.
        Returns how many cases actually changed. The new-arrival flag
        is left alone: tagging is not reading."""
        wanted = parse_tags(tags)
        if not case_ids or not wanted:
            return 0
        with self.lock:
            stale_before = (self.conn.total_changes
                            != self._agg_cache_changes)
            changed = 0
            try:
                for case_id in dict.fromkeys(case_ids):
                    row = self.conn.execute(
                        "SELECT tags FROM cases WHERE id = ?",
                        (case_id,)).fetchone()
                    if row is None:
                        continue
                    current = parse_tags(row[0])
                    if remove:
                        updated = [t for t in current
                                   if t not in wanted]
                    else:
                        updated = current + [
                            t for t in wanted if t not in current]
                    if updated != current:
                        self.conn.execute(
                            "UPDATE cases SET tags = ?, "
                            "updated_at = ? WHERE id = ?",
                            (format_tags(updated), now_iso(), case_id))
                        changed += 1
            except Exception:
                self.conn.rollback()
                raise
            self.conn.commit()
            if changed:
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "all_tags", "tag_counts", "tag_status_counts",
                        "tag_ids")
                    or (key[0] == "count" and len(key) > 11
                        and key[11]))
            return changed

    # -- auto-tag rules ---------------------------------------------------
    def list_tag_rules(self) -> list[sqlite3.Row]:
        with self.lock:
            return self.conn.execute(
                "SELECT * FROM tag_rules ORDER BY id").fetchall()

    def add_tag_rule(self, tag: str, field: str, keyword: str,
                     regex: bool = False) -> int:
        tags = parse_tags(tag)
        keyword = (keyword or "").strip()
        if not tags or not keyword:
            raise ValueError("タグと検索語の両方を指定してください")
        if field not in SEARCH_FIELDS:
            field = "all"
        if regex:
            try:
                re.compile(keyword)
            except re.error as exc:
                raise ValueError(f"正規表現が不正です: {exc}") from exc
        with self.lock, self.conn:
            cur = None
            for one in tags:
                cur = self.conn.execute(
                    "INSERT INTO tag_rules(tag, field, keyword, regex, created_at) "
                    "VALUES (?, ?, ?, ?, ?)",
                    (one, field, keyword, 1 if regex else 0, now_iso()))
            self.conn.commit()
            self._tag_rules_cache = None
            return int(cur.lastrowid)

    def add_tag_rule_cond(self, tag: str, cond: dict,
                          set_status: str = "") -> int:
        """Add an auto-tag rule with an advanced-search-style condition.

        set_status, when given, is also applied to matching cases
        (for mail that should start out 完了, say)."""
        tags = parse_tags(tag)
        if not tags:
            raise ValueError("付けるタグを指定してください")
        if set_status and set_status not in STATUSES:
            raise ValueError(f"ステータスが不正です: {set_status}")
        validate_cond(cond)
        with self.lock, self.conn:
            cur = None
            for one in tags:
                cur = self.conn.execute(
                    "INSERT INTO tag_rules(tag, field, keyword, regex, "
                    "cond_json, set_status, created_at) "
                    "VALUES (?, 'all', ?, ?, ?, ?, ?)",
                    (one, cond_summary(cond),
                     1 if cond.get("regex") else 0,
                     json.dumps(cond, ensure_ascii=False),
                     set_status, now_iso()))
            self.conn.commit()
            self._tag_rules_cache = None
            return int(cur.lastrowid)

    @staticmethod
    def rule_cond(rule) -> dict:
        """Condition dict for a rule row (legacy rows included)."""
        raw = rule["cond_json"] if "cond_json" in rule.keys() else ""
        if raw:
            try:
                return json.loads(raw)
            except ValueError:
                pass
        cond = {key: "" for key, _ in COND_FIELDS}
        field = rule["field"] if rule["field"] in cond else "keyword"
        cond["keyword" if field == "all" else field] = rule["keyword"]
        cond.update({"header_name": "", "header_value": "",
                     "joiner": "AND", "regex": bool(rule["regex"]),
                     "case_sensitive": False})
        return cond

    def delete_tag_rule(self, rule_id: int) -> None:
        with self.lock:
            self.conn.execute("DELETE FROM tag_rules WHERE id = ?", (rule_id,))
            self.conn.commit()
            self._tag_rules_cache = None

    def _enabled_tag_rules(self):
        if self._tag_rules_cache is None:
            self._tag_rules_cache = self.conn.execute(
                "SELECT * FROM tag_rules WHERE enabled = 1").fetchall()
        return self._tag_rules_cache

    @staticmethod
    def _cond_matches(cond: dict, values: dict, headers: list) -> bool:
        """Evaluate an advanced-search-style condition on one mail.

        Mirrors search_cases: space-separated terms inside a
        field combine by that field's terms joiner, fields
        combine by the condition joiner, exact mode and case
        sensitivity apply per term, and a regex is one whole
        pattern that overrides the match mode."""
        regex = bool(cond.get("regex"))
        case_sensitive = bool(cond.get("case_sensitive"))

        def hit(key: str, needle: str, text: str) -> bool:
            text = text or ""
            if regex:
                return re.search(
                    needle, text,
                    0 if case_sensitive else re.I) is not None
            if cond.get(f"{key}_match") == "exact":
                return (needle == text if case_sensitive
                        else needle.lower() == text.lower())
            if case_sensitive:
                return needle in text
            return needle.lower() in text.lower()

        def combine(key: str, hits: list[bool]) -> bool:
            return (any(hits) if cond_terms_joiner(cond, key) == "OR"
                    else all(hits))

        results = []

        def add(key: str, value: bool) -> None:
            if cond.get(f"{key}_match") == "exclude":
                value = not value
            results.append(value)

        keyword_terms = cond_terms(cond, "keyword")
        if keyword_terms:
            add("keyword", combine("keyword", [
                any(hit("keyword", term, values.get(field, ""))
                    for field in ("subject", "sender",
                                  "recipients", "body"))
                for term in keyword_terms]))
        for key, _label in COND_FIELDS:
            if key == "keyword":
                continue
            terms = cond_terms(cond, key)
            if not terms:
                continue
            if key == "attachment" and not regex \
                    and cond.get("attachment_match") == "exact":
                names = values.get("attachment_names")
                if names is None:
                    names = [values.get("attachment", "")]
                add(key, combine(key, [
                    any(hit(key, term, name) for name in names)
                    for term in terms]))
                continue
            add(key, combine(key, [
                hit(key, term, values.get(key, "")) for term in terms]))
        if cond.get("header_name") and cond_terms(cond, "header_value"):
            wanted = cond["header_name"].lower()
            terms = cond_terms(cond, "header_value")
            # Terms are judged against one header value, as in
            # HEADERMATCHTERMS, not spread across same-name
            # headers.
            add("header_value", any(
                str(name).lower() == wanted
                and combine("header_value", [
                    hit("header_value", term, str(value))
                    for term in terms])
                for name, value in headers))
        if not results:
            return False
        return any(results) if cond.get("joiner") == "OR" else all(results)

    def _apply_tag_rules_to_case(self, case_id: int, parsed,
                                 folder_path: str = "") -> str:
        """Tag a case when a newly scanned mail matches a rule.
        Caller holds the scan transaction; no commit here.
        Returns the status a matched rule set, or ''."""
        rules = self._enabled_tag_rules()
        if not rules:
            return ""
        values = {"subject": parsed.subject, "sender": parsed.sender,
                  "to": parsed.to, "cc": parsed.cc,
                  "recipients": parsed.recipients, "body": parsed.body_text,
                  "attachment": " ".join(
                      a.get("name", "") for a in parsed.attachments),
                  "attachment_names": [
                      a.get("name", "") for a in parsed.attachments],
                  "folder": folder_path}
        matched = [r for r in rules
                   if self._cond_matches(self.rule_cond(r), values,
                                         parsed.headers)]
        if not matched:
            return ""
        row = self.conn.execute(
            "SELECT tags FROM cases WHERE id = ?",
            (case_id,)).fetchone()
        if row is None:
            return ""
        current = parse_tags(row[0])
        updated = current + [r["tag"] for r in matched
                             if r["tag"] not in current]
        set_status = ""
        for rule in matched:
            if rule["set_status"] in STATUSES:
                set_status = rule["set_status"]
        if updated != current or set_status:
            self.conn.execute(
                "UPDATE cases SET tags = ?"
                + (", status = ?" if set_status else "")
                + " WHERE id = ?",
                (format_tags(updated), set_status, case_id)
                if set_status else (format_tags(updated), case_id))
        return set_status

    def apply_tag_rules_to_existing(self, date_from: str = "",
                                    date_to: str = "",
                                    status: str = "",
                                    folder: str = "",
                                    tags=None) -> int:
        """Apply every enabled rule to mail already imported, optionally
        limited to a mail date range, case status, and folder.
        Returns how many cases gained a tag."""
        changed_cases: set[int] = set()
        for rule in self._enabled_tag_rules():
            if tags is not None and rule["tag"] not in tags:
                continue
            cond = dict(self.rule_cond(rule))
            cond.update({"date_from": date_from, "date_to": date_to,
                         "status": status,
                         "has_attachment": False, "only_new": False,
                         "only_missing": False})
            if folder:
                # One folder name, spaces included: quote it so a
                # multi-term condition does not split it, and drop
                # the rule's folder match mode with it.  A legacy
                # condition already treats the value as one phrase.
                if cond.get("multi_terms") \
                        or "folder_terms_joiner" in cond:
                    cond["folder"] = '"' + folder.replace(
                        '"', '\\"') + '"'
                    cond["folder_terms_joiner"] = "AND"
                else:
                    cond["folder"] = folder
                cond["folder_match"] = "partial"
            rows = self.search_cases(cond, limit=100000)
            case_ids = [int(r["id"]) for r in rows]
            set_status = rule["set_status"] \
                if rule["set_status"] in STATUSES else ""
            with self.lock:
                for case_id in case_ids:
                    row = self.conn.execute(
                        "SELECT tags, status FROM cases WHERE id = ?",
                        (case_id,)).fetchone()
                    if row is None:
                        continue
                    if (rule["tag"] not in parse_tags(row[0])
                            or (set_status and row[1] != set_status)):
                        changed_cases.add(case_id)
            self.bulk_update_tags(case_ids, [rule["tag"]])
            if set_status:
                self.bulk_update_status(case_ids, set_status)
        return len(changed_cases)

    def _condition_case_rows(self, cond: dict, date_from: str = "",
                             date_to: str = "", status: str = ""):
        """Cases matching an advanced-search-style condition.

        Shared by the condition-based bulk operations (tag removal
        and new-flag clearing), so their validation -- including
        refusing an exclude-only condition -- stays identical."""
        validate_cond(cond)
        full = dict(cond)
        full.update({"date_from": date_from, "date_to": date_to,
                     "status": status, "has_attachment": False,
                     "only_new": False, "only_missing": False})
        return self.search_cases(full, limit=100000)

    def remove_tags_by_condition(self, cond: dict, tags=None,
                                 date_from: str = "", date_to: str = "",
                                 status: str = "") -> int:
        """Remove tags from cases matching a condition.

        With tags given, only those tags are removed (and only where
        present); without, every tag on matching cases is removed.
        Returns how many cases changed."""
        rows = self._condition_case_rows(cond, date_from, date_to,
                                         status)
        case_ids = [int(r["id"]) for r in rows]
        wanted = parse_tags(tags) if tags else []
        if wanted:
            return self.bulk_update_tags(case_ids, wanted, remove=True)
        changed = 0
        with self.lock, self.conn:
            for case_id in case_ids:
                row = self.conn.execute(
                    "SELECT tags FROM cases WHERE id = ?",
                    (case_id,)).fetchone()
                if row is not None and parse_tags(row[0]):
                    self.conn.execute(
                        "UPDATE cases SET tags = '', updated_at = ? "
                        "WHERE id = ?", (now_iso(), case_id))
                    changed += 1
            self.conn.commit()
        return changed

    def count_new_flag_by_condition(self, cond: dict,
                                    date_from: str = "",
                                    date_to: str = "",
                                    status: str = "") -> dict:
        """How many cases match, and how many of them are new.

        Shown before clearing new flags in bulk, so the user can
        see the target count instead of executing blind."""
        rows = self._condition_case_rows(cond, date_from, date_to,
                                         status)
        return {"matched": len(rows),
                "new_cases": sum(1 for r in rows if r["new_flag"])}

    def clear_new_flag_by_condition(self, cond: dict,
                                    date_from: str = "",
                                    date_to: str = "",
                                    status: str = "") -> int:
        """Clear the new flag on cases matching a condition.

        Returns how many cases had the flag cleared.  The usual
        per-case rules (badge click, case save, status change)
        are unchanged; this is the same clearing done in bulk."""
        rows = self._condition_case_rows(cond, date_from, date_to,
                                         status)
        case_ids = [int(r["id"]) for r in rows if r["new_flag"]]
        if not case_ids:
            return 0
        with self.lock:
            stale_before = (self.conn.total_changes
                            != self._agg_cache_changes)
            changed = 0
            try:
                for start in range(0, len(case_ids), 500):
                    chunk = case_ids[start:start + 500]
                    placeholders = ",".join("?" * len(chunk))
                    cur = self.conn.execute(
                        "UPDATE cases SET new_flag = 0 "
                        f"WHERE id IN ({placeholders}) "
                        "AND new_flag = 1", chunk)
                    changed += cur.rowcount
            except Exception:
                self.conn.rollback()
                raise
            self.conn.commit()
            if changed:
                # Stats carry the new-case count and the only-new
                # filtered count changes; other aggregates (tag
                # tallies, unfiltered counts) do not.
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] == "stats"
                    or (key[0] == "count" and len(key) > 5 and key[5]))
            return changed

    # -- manual merge -------------------------------------------------------
    def merge_cases(self, case_ids: list[int]) -> int | None:
        """Merge the selected cases into the one with the earliest mail.

        Messages move to the surviving case; tags are unioned, memos
        concatenated, the most-open status / highest priority /
        earliest due date wins. Each merged-away thread key is kept
        as an alias so later mail in that thread joins the merged
        case instead of splitting off again. Returns the surviving
        case id, or None when fewer than two cases were given."""
        ids = list(dict.fromkeys(int(i) for i in case_ids))
        if len(ids) < 2:
            return None
        with self.lock, self.conn:
            placeholders = ",".join("?" * len(ids))
            rows = self.conn.execute(
                f"SELECT c.*, (SELECT MIN(m.date_iso) FROM messages m "
                f"WHERE m.case_id = c.id) AS first_date FROM cases c "
                f"WHERE c.id IN ({placeholders})", ids).fetchall()
            if len(rows) < 2:
                return None
            rows.sort(key=lambda r: (r["first_date"] or "9999", r["id"]))
            target = rows[0]
            others = rows[1:]
            tags = parse_tags(target["tags"])
            memos = [target["memo"].strip()] if target["memo"].strip() else []
            status = target["status"] if target["status"] in STATUSES \
                else STATUSES[0]
            # Blank stays a sentinel while comparing, so a real
            # 低 still wins over a legacy blank; the stored result
            # is never blank (see display_priority below).
            priority = target["priority"] \
                if target["priority"] in PRIORITIES else ""
            due_dates = [target["due_date"]] if target["due_date"] else []
            new_flag = int(target["new_flag"])
            last_message_at = target["last_message_at"] or ""
            for row in others:
                for tag in parse_tags(row["tags"]):
                    if tag not in tags:
                        tags.append(tag)
                memo = row["memo"].strip()
                if memo and memo not in memos:
                    memos.append(memo)
                if status_rank(row["status"]) < status_rank(status):
                    status = row["status"]
                if priority_rank(row["priority"]) < priority_rank(priority):
                    priority = row["priority"]
                if row["due_date"]:
                    due_dates.append(row["due_date"])
                new_flag = max(new_flag, int(row["new_flag"]))
                last_message_at = max(last_message_at,
                                      row["last_message_at"] or "")
                self.conn.execute(
                    "UPDATE messages SET case_id = ? WHERE case_id = ?",
                    (target["id"], row["id"]))
                self.conn.execute(
                    "UPDATE case_aliases SET case_id = ? WHERE case_id = ?",
                    (target["id"], row["id"]))
                self.conn.execute(
                    "INSERT INTO case_aliases(thread_key, case_id) VALUES (?, ?) "
                    "ON CONFLICT(thread_key) DO UPDATE SET case_id = excluded.case_id",
                    (row["thread_key"], target["id"]))
                self.conn.execute(
                    "DELETE FROM cases WHERE id = ?", (row["id"],))
            self.conn.execute(
                "UPDATE cases SET status = ?, priority = ?, due_date = ?, "
                "memo = ?, tags = ?, new_flag = ?, last_message_at = ?, "
                "updated_at = ? WHERE id = ?",
                (status, display_priority(priority),
                 min(due_dates) if due_dates else None,
                 "\n\n".join(memos), format_tags(tags), new_flag,
                 last_message_at or None, now_iso(), target["id"]))
            self._sync_case_title(int(target["id"]))
            self.conn.commit()
            self._clear_search_cache()
            return int(target["id"])

    def split_case(self, case_id: int) -> int:
        """Split off mail not reachable from the rest via In-Reply-To /
        References. Returns how many new cases were created.

        Messages are grouped by their Message-ID links (a shared
        References root also links them). The group with the earliest
        mail stays; each other group becomes its own case copying
        status, priority, due date, and tags."""
        with self.lock, self.conn:
            case = self.conn.execute(
                "SELECT * FROM cases WHERE id = ?", (case_id,)).fetchone()
            if case is None:
                return 0
            messages = self.conn.execute(
                "SELECT id, message_id, subject, date_iso, headers_json "
                "FROM messages WHERE case_id = ? ORDER BY date_iso, id",
                (case_id,)).fetchall()
            if len(messages) < 2:
                return 0
            parent = list(range(len(messages)))

            def find(i):
                while parent[i] != i:
                    parent[i] = parent[parent[i]]
                    i = parent[i]
                return i

            def union(a, b):
                ra, rb = find(a), find(b)
                if ra != rb:
                    parent[rb] = ra

            by_message_id = {}
            for i, m in enumerate(messages):
                if m["message_id"]:
                    by_message_id.setdefault(m["message_id"], i)
            root_owner = {}
            for i, m in enumerate(messages):
                pairs = decode_headers(m["headers_json"])
                refs = []
                for name, value in pairs:
                    if name.lower() in ("references", "in-reply-to"):
                        refs.extend(re.findall(r"<([^>]+)>", value))
                for ref in refs:
                    if ref in by_message_id:
                        union(i, by_message_id[ref])
                if refs:
                    if refs[0] in root_owner:
                        union(i, root_owner[refs[0]])
                    else:
                        root_owner[refs[0]] = i
            groups: dict[int, list] = {}
            for i, m in enumerate(messages):
                groups.setdefault(find(i), []).append(m)
            if len(groups) < 2:
                return 0
            ordered = sorted(groups.values(),
                             key=lambda g: (g[0]["date_iso"] or "9999",
                                            g[0]["id"]))
            created = 0
            for group in ordered[1:]:
                first = group[0]
                thread = (f"mid:{first['message_id']}"
                          if first["message_id"]
                          else f"split:{case_id}:{first['id']}")
                self.conn.execute(
                    "DELETE FROM case_aliases WHERE thread_key = ?",
                    (thread,))
                if self.conn.execute(
                        "SELECT 1 FROM cases WHERE thread_key = ?",
                        (thread,)).fetchone():
                    thread = f"{thread}:split{first['id']}"
                cursor = self.conn.execute(
                    "INSERT INTO cases(thread_key, title, status, priority, "
                    "due_date, tags, created_at, updated_at, "
                    "last_message_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (thread,
                     normalize_subject(first["subject"] or "")
                     or first["subject"] or case["title"],
                     case["status"] if case["status"] in STATUSES
                     else STATUSES[0],
                     display_priority(case["priority"]),
                     case["due_date"],
                     case["tags"], now_iso(), now_iso(),
                     max((m["date_iso"] for m in group), default=None)))
                new_id = int(cursor.lastrowid)
                marks = ",".join("?" * len(group))
                self.conn.execute(
                    f"UPDATE messages SET case_id = ? WHERE id IN ({marks})",
                    [new_id, *[m["id"] for m in group]])
                created += 1
            remaining = self.conn.execute(
                "SELECT MAX(date_iso) FROM messages WHERE case_id = ?",
                (case_id,)).fetchone()[0]
            self.conn.execute(
                "UPDATE cases SET last_message_at = ?, updated_at = ? "
                "WHERE id = ?", (remaining, now_iso(), case_id))
            self._sync_case_title(case_id)
            self.conn.commit()
            self._clear_search_cache()
            return created



# --------------------------------------------------------------------------
# Web UI (loopback by default; allow-listed IPs only otherwise)
# --------------------------------------------------------------------------

CSS = """
*{box-sizing:border-box}
body{font-family:"Segoe UI","Hiragino Sans","Noto Sans JP",sans-serif;margin:0;
 background:#f6f7f9;color:#1c2430}
header{background:var(--accent);color:#fff;padding:10px 18px;display:flex;gap:18px;align-items:center;flex-wrap:wrap}
header a{color:#fff;text-decoration:none;font-weight:600}
header nav a{font-weight:400;opacity:.9}
main{width:min(96vw,1800px);margin:18px auto;padding:0 14px 40px}
.card{background:#fff;border:1px solid #dde2ea;border-radius:8px;padding:14px 16px;margin-bottom:14px}
table{width:100%;border-collapse:collapse;background:#fff;table-layout:auto}
th,td{border-bottom:1px solid #e5e9f0;padding:8px;text-align:left;vertical-align:top;font-size:14px;overflow-wrap:anywhere;word-break:break-word}
th{background:#eef2f8}
.badge{display:inline-block;padding:1px 8px;border-radius:10px;background:#e8edf5;font-size:12px}
.top-tag{font-size:15px;font-weight:700;padding:4px 14px;border:2px solid var(--accent);background:#fff;color:var(--accent);text-decoration:none}
.new{background:#ffe1a8;color:#7a4a00;font-weight:700}button.badge.new{cursor:pointer;border:0;font:inherit;font-weight:700}.overdue{background:#ffc9c9}.missing{background:#e0e0e0;color:#666}
.status-0{background:#ffd9d9;color:#7a1f1f}.status-1{background:#d3e5ff;color:#1d4470}
.status-2{background:#ffe9b8;color:#6b5310}.status-3{background:#e0e0e0;color:#666}
tr.done td{background:#f0f0f0;color:#777}
tr.done td a{color:#666}
select.row-status{padding:2px 4px;font-size:13px}
input,select,textarea{padding:6px 8px;border:1px solid #c4ccd8;border-radius:6px;font-size:14px}
button{padding:6px 14px;border:0;border-radius:6px;background:var(--accent);color:#fff;cursor:pointer}
button.sub{background:#e8edf5;color:var(--accent)}
.body{white-space:pre-wrap;word-break:break-word;background:#fbfcfe;border:1px solid #e5e9f0;
 border-radius:6px;padding:12px;font-size:14px;line-height:1.6}
.small{font-size:12px;color:#5a6577}.snippet{color:#5a6577;font-size:13px;position:relative}
.snippet[data-tip]:hover::after{content:attr(data-tip);position:absolute;left:0;top:100%;z-index:20;
 width:480px;max-width:80vw;max-height:320px;overflow:auto;white-space:pre-wrap;word-break:break-word;
 background:#fff;color:#222;border:1px solid #b9c4d6;border-radius:6px;padding:10px 12px;
 box-shadow:0 4px 16px rgba(0,0,0,.18);font-size:13px;line-height:1.6}
select.row-priority{padding:2px 4px;font-size:13px}
input.row-due{padding:2px 4px;font-size:13px}
.due-view{display:block;width:100%;min-height:1.2em;cursor:pointer}
td.col-due{cursor:pointer}
td.col-due:hover{background:#eef2f8}
.due-view:hover{background:#eef2f8}
button.due-clear{padding:2px 8px;font-size:12px;margin-left:4px}
td.col-title{cursor:pointer}
td.col-title:hover{background:#eef2f8}
.tag-menu{position:absolute;z-index:30;background:#fff;border:1px solid #b9c4d6;
 border-radius:6px;box-shadow:0 4px 16px rgba(0,0,0,.18);padding:10px 12px;
 min-width:220px;max-width:min(320px,90vw)}
.tag-menu .tag-menu-list{max-height:240px;overflow:auto;margin-bottom:8px}
.tag-menu label{display:block;padding:3px 2px;cursor:pointer}
.tag-menu label:hover{background:#eef2f8}
.tag-menu .tag-menu-new{display:flex;gap:6px}
.tag-menu .tag-menu-new input{flex:1;min-width:0;padding:4px 6px;font-size:13px}
.tag-menu .tag-menu-new button{padding:4px 10px;font-size:13px}
form.inline{display:inline}.filters{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px}
label{font-size:13px;color:#3c4657}
td.date,th.date{white-space:nowrap;min-width:115px}
table.cases th.col-title,table.cases td.col-title{width:24%;min-width:min(220px,26vw)}
table.cases th.col-sender,table.cases td.col-sender{width:15%;min-width:min(200px,24vw)}
table.cases th.col-snippet,table.cases td.col-snippet{min-width:min(260px,32vw)}
table.cases th.col-status,table.cases td.col-status,
table.cases th.col-priority,table.cases td.col-priority,
table.cases th.col-count,table.cases td.col-count{width:1%;white-space:nowrap}
table.sources{table-layout:fixed}
table.sources td input,table.sources td textarea{max-width:100%}
table.sources td button{margin:2px 2px 2px 0;white-space:nowrap}
details.quote{margin:6px 0}details.quote summary{cursor:pointer;color:#5a6577;font-size:13px;background:#eef2f8;border:1px solid #dde2ea;border-radius:6px;padding:6px 10px}
details.maint-help{display:inline-block;vertical-align:middle;margin-left:6px}
details.maint-help summary{cursor:pointer;list-style:none;color:var(--accent);font-size:18px;line-height:1;padding:4px}
details.maint-help summary::-webkit-details-marker{display:none}
details.maint-help>div{margin-top:8px;max-width:560px;line-height:1.6}
details.maint-help ul{margin:4px 0;padding-left:20px}
"""


def esc(value) -> str:
    return html.escape(clean_text(value), quote=True)


def render_body_html(body: str, fold_quotes: bool = True) -> str:
    """Render a message body, folding long quoted (>) blocks into <details>.

    The whole body stays in one container so line breaks and spacing are
    preserved; only ASCII ">" quote lines are folded (full-width "＞" is
    ordinary text in Japanese mail and is left alone).
    """
    if not fold_quotes:
        return f'<div class="body">{esc(body)}</div>'
    lines = body.split("\n")

    # Quoted originals without ">" markers: a separator line such as
    # "-----Original Message-----" (or a forwarded-message marker, an
    # Outlook underscore rule before From: headers, or an "On ... wrote:"
    # line) and everything after it folds as one block.
    separator = _original_message_start(lines)
    if separator is not None and len(lines) - separator >= 4:
        parts = []
        head = "\n".join(lines[:separator])
        if head.strip():
            parts.append(esc(head))
        count = len(lines) - separator
        parts.append(
            f'<details class="quote"><summary>引用 {count} 行'
            f'(クリックで展開)</summary>'
            f'{esc(chr(10).join(lines[separator:]))}</details>')
        return '<div class="body">' + "\n".join(parts) + "</div>"

    def is_quote(line: str) -> bool:
        return line.lstrip().startswith(">")

    # Only a quoted block at the end of the mail is folded; quoted
    # lines in the middle (inline replies etc.) stay visible. A
    # signature after the quote does not count as a reply, so the
    # quote before it still folds and the signature stays visible.
    last_quote = max((i for i, ln in enumerate(lines) if is_quote(ln)),
                     default=-1)
    if last_quote < 0:
        return f'<div class="body">{esc(body)}</div>'
    trailing = lines[last_quote + 1:]
    sig_start = _signature_start(trailing)
    if sig_start is None:
        return f'<div class="body">{esc(body)}</div>'
    quote_start = last_quote
    while quote_start > 0 and (is_quote(lines[quote_start - 1])
                               or not lines[quote_start - 1].strip()):
        quote_start -= 1
    # Blank lines before the quote belong to the head, not the fold.
    while quote_start <= last_quote and not lines[quote_start].strip():
        quote_start += 1
    quoted = [ln for ln in lines[quote_start:last_quote + 1]
              if is_quote(ln)]
    if len(quoted) < 4:
        return f'<div class="body">{esc(body)}</div>'
    parts: list[str] = []
    head = "\n".join(lines[:quote_start])
    if head:
        parts.append(esc(head))
    parts.append(
        f'<details class="quote"><summary>引用 {len(quoted)} 行'
        f'(クリックで展開)</summary>'
        f'{esc(chr(10).join(lines[quote_start:last_quote + 1]))}</details>')
    signature = "\n".join(trailing[sig_start:])
    if signature.strip():
        parts.append(esc(signature))
    return '<div class="body">' + "\n".join(parts) + "</div>"


_ORIGINAL_SEPARATOR = re.compile(
    r"^\s*[-_=*]{2,}\s*"
    r"(original message|forwarded message|begin forwarded message|"
    r"元のメッセージ|転送メッセージ|転送メール)"
    r"\s*[-_=*]*\s*$", re.IGNORECASE)
_WROTE_LINE = re.compile(
    r"^\s*(on\b.+\bwrote:\s*$|.+さんは書きました:\s*$|"
    r".+さんは書きました：\s*$)", re.IGNORECASE)


def _original_message_start(lines: list[str]) -> int | None:
    for i, line in enumerate(lines):
        if _ORIGINAL_SEPARATOR.match(line) or _WROTE_LINE.match(line):
            return i
        # Outlook style: a long underscore rule, then From:/差出人: headers.
        if re.fullmatch(r"\s*_{10,}\s*", line):
            following = [ln for ln in lines[i + 1:i + 4] if ln.strip()]
            if following and re.match(r"\s*(from|差出人)\s*[:：]",
                                      following[0], re.IGNORECASE):
                return i
    return None


_SIGNATURE_MARKER = re.compile(
    r"[\w.+-]+@[\w-]+(\.[\w-]+)+|https?://|www\.|"
    r"TEL|電話|FAX|携帯|Mobile|〒|\d{3}-\d{4}|"
    r"株式会社|有限会社|合同会社|一般社団法人|大学|研究所|センター",
    re.IGNORECASE)


def _signature_start(trailing: list[str]) -> int | None:
    """Index where a trailing signature starts, or None.

    An empty trailing part (quote at the very end) returns its length.
    A signature is a short block after a separator line ("--" and
    friends), or a short block carrying a signature-like line (mail
    address, phone, affiliation, ...). Anything else is treated as
    reply text, which keeps the quote unfolded.
    """
    first = next((i for i, ln in enumerate(trailing) if ln.strip()), None)
    if first is None:
        return len(trailing)
    block = [ln for ln in trailing[first:] if ln.strip()]
    head = block[0].strip()
    if re.fullmatch(r"--\s*", head):
        return first if len(block) <= 30 else None
    if re.fullmatch(r"[-_=*~#・ー―─━＿＝＊■◆◇○●]{3,}\s*", head):
        return first if len(block) <= 15 else None
    if len(block) <= 10 and any(_SIGNATURE_MARKER.search(ln)
                                 for ln in block):
        return first
    return None


def attachment_disposition(name: str,
                           content_type: str) -> tuple[str, str]:
    """Effective content type and disposition for an attachment.

    Browser-displayable types (PDF, images, plain text, audio, video)
    are served inline so they open in the browser instead of being
    downloaded; everything else downloads. HTML and SVG stay
    downloads because inline they could run script in this app's
    origin. A generic type from the sender is corrected from the
    file name, so a PDF sent as application/octet-stream still
    displays.
    """
    content_type = (content_type or "").split(";")[0].strip().lower()
    guessed = mimetypes.guess_type(name)[0] or ""
    if content_type in ("", "application/octet-stream",
                        "binary/octet-stream") and guessed:
        content_type = guessed
    inline_types = {
        "application/pdf", "text/plain",
        "image/png", "image/jpeg", "image/gif", "image/webp",
        "image/bmp", "image/avif",
    }
    if (content_type in inline_types
            or content_type.startswith(("audio/", "video/"))):
        return content_type, "inline"
    return content_type or "application/octet-stream", "attachment"


MAINTENANCE_EXIT_MESSAGE = (
    "最適化の実行中は終了できません。完了後に終了してください。")

# Registered by serve() so the tray exit callback created before
# the server (and its App) exists can still refuse to exit while
# database optimization is running.  The value is App.try_begin_shutdown.
_exit_guard = {"try_begin": None}


def try_begin_shutdown() -> bool:
    """Claim shutdown unless optimization is running.

    Before serve() registers an App there is no optimization to
    protect (it can only start from the web UI), so exit proceeds.
    """
    check = _exit_guard.get("try_begin")
    return True if check is None else bool(check())


class App:
    def __init__(self, store: Store):
        self.store = store
        self.csrf = secrets.token_hex(16)
        self.server = None
        self.scan_state = {"running": False, "message": "", "source": "",
                           "found": 0, "total": None, "percent": None, "elapsed": 0,
                           "elapsed_text": "0秒", "current": "",
                           "started_at": None, "updated_at": None}
        self.scan_lock = threading.Lock()
        self.maint_state = {"running": False, "message": "",
                            "status": "idle", "started_at": None,
                            "elapsed": 0, "elapsed_text": "0秒"}
        self._shutdown_requested = False
        self._auto_scan_last = time.monotonic()
        self._auto_scan_thread = None
        self._list_views = 0
        self._list_views_lock = threading.Lock()

    def auto_quick_scan_settings(self) -> tuple[bool, float]:
        enabled = self.store.get_setting("auto_quick_scan", "0") == "1"
        try:
            minutes = float(self.store.get_setting(
                "auto_quick_scan_minutes", "10"))
        except ValueError:
            minutes = 10.0
        return enabled, min(max(minutes, 0.05), 1440.0)

    def reset_auto_scan_timer(self) -> None:
        self._auto_scan_last = time.monotonic()

    def auto_scan_tick(self, now: float | None = None) -> bool:
        """Start a quick scan when enabled and the interval elapsed."""
        enabled, minutes = self.auto_quick_scan_settings()
        if not enabled:
            return False
        now = time.monotonic() if now is None else now
        if now - self._auto_scan_last < minutes * 60:
            return False
        if self.start_scan(quick=True):
            self._auto_scan_last = now
            return True
        return False

    def start_auto_scan_thread(self) -> None:
        if self._auto_scan_thread is not None:
            return
        def loop():
            while True:
                time.sleep(15)
                try:
                    self.auto_scan_tick()
                except Exception:
                    pass  # next tick retries; scan errors surface in UI
        self._auto_scan_thread = threading.Thread(target=loop, daemon=True)
        self._auto_scan_thread.start()

    def start_scan(self, source_id: int = 0, quick: bool = False) -> bool:
        with self.scan_lock:
            if self.scan_state["running"] or self.maint_state["running"]:
                return False
            self.scan_state = {"running": True, "message": "スキャン中...",
                               "source": "", "found": 0, "total": None, "percent": None,
                               "elapsed": 0, "elapsed_text": "0秒",
                               "current": "", "started_at": time.time(),
                               "updated_at": time.time()}
        started = time.time()

        def progress(source_name: str, found: int, total=None,
                     current: str = ""):
            percent = (min(100, int(found * 100 / total))
                       if total else None)
            if total:
                detail = f"{fmt_num(total)} 通中 {fmt_num(found)} 通処理済み"
            else:
                detail = f"{fmt_num(found)} 通処理済み"
            with self.scan_lock:
                self.scan_state.update(
                    source=source_name, found=found, total=total,
                    percent=percent,
                    elapsed=int(time.time() - started),
                    elapsed_text=format_elapsed(int(time.time() - started)),
                    current=current, updated_at=time.time(),
                    message=f"スキャン中: {source_name}({detail}"
                            + (f"、{percent}%" if percent is not None else "")
                            + ")"
                            + (f" 処理中: {current}" if current else ""))

        def run():
            try:
                if source_id:
                    source = self.store.get_source(source_id)
                    results = ([self.store.scan_source(
                        source, progress=progress, quick=quick)]
                               if source else [])
                else:
                    results = self.store.scan_all(progress=progress, quick=quick)
                summary = " / ".join(
                    f"{r['source']}: 検出{fmt_num(r['found'])} "
                    f"新規{fmt_num(r['new'])}" for r in results)
                message = summary or "スキャン対象がありません"
            except Exception as exc:  # surfaced in the UI, not swallowed
                message = f"スキャン失敗: {exc}"
            with self.scan_lock:
                self.scan_state = {"running": False, "message": message,
                                   "source": "", "found": 0, "percent": 100,
                                   "current": "", "started_at": None,
                                   "updated_at": time.time(),
                                   "elapsed": int(time.time() - started),
                                   "elapsed_text": format_elapsed(
                                       int(time.time() - started))}

        threading.Thread(target=run, daemon=True).start()
        return True

    def maintenance_running(self) -> bool:
        with self.scan_lock:
            return bool(self.maint_state["running"])

    def try_begin_shutdown(self) -> bool:
        """Claim shutdown, refusing while optimization runs.

        The claim and the maintenance flag share scan_lock with
        start_maintenance, so optimization cannot slip in between
        the check and the actual exit.
        """
        with self.scan_lock:
            if self.maint_state["running"]:
                return False
            self._shutdown_requested = True
            return True

    def start_maintenance(self) -> bool:
        """Run DB optimization in the background (it can take hours
        on a large mailbox, and holds the store lock throughout, so
        scans and edits wait until it finishes)."""
        if self.store.background_status()["running"]:
            # Refused only because background work is still going:
            # say so plainly instead of reporting a failure.
            with self.scan_lock:
                if not self.maint_state["running"]:
                    self.maint_state = {
                        "running": False, "status": "waiting",
                        "message": "最適化はまだ実行できません。"
                                   "インデックス再構築またはデータ移行の"
                                   "完了後に押してください。",
                        "started_at": None,
                        "elapsed": 0, "elapsed_text": "0秒"}
            return False
        with self.scan_lock:
            if (self.maint_state["running"] or self.scan_state["running"]
                    or self._shutdown_requested):
                return False
            self.maint_state = {"running": True, "status": "running",
                                "message": "データベースを最適化中...",
                                "started_at": time.time(),
                                "elapsed": 0, "elapsed_text": "0秒"}
        started = time.time()
        last_heartbeat = [0.0]

        def on_stage(label):
            with self.scan_lock:
                if self.maint_state["running"]:
                    self.maint_state["message"] = (
                        f"データベースを最適化中: {label}...")
                    self.maint_state["updated_at"] = time.time()

        def on_heartbeat():
            # Progress callbacks can fire very often; the screen
            # only needs proof of life about once a second.
            now = time.time()
            if now - last_heartbeat[0] < 1:
                return
            last_heartbeat[0] = now
            with self.scan_lock:
                if self.maint_state["running"]:
                    self.maint_state["updated_at"] = now

        def run():
            try:
                result = self.store.optimize_db(
                    on_stage=on_stage, on_heartbeat=on_heartbeat)
                before = result["before"]["db_bytes"]
                after = result["after"]["db_bytes"]
                message = (f"最適化が終わりました: {fmt_bytes(before)} "
                           f"から {fmt_bytes(after)} になりました")
                status = "done"
            except BackgroundWorkRunning as exc:
                message = str(exc)
                status = "waiting"
            except Exception as exc:  # surfaced in the UI
                message = f"最適化に失敗しました: {exc}"
                status = "failed"
            with self.scan_lock:
                self.maint_state = {
                    "running": False, "status": status,
                    "message": message, "started_at": None,
                    "elapsed": int(time.time() - started),
                    "elapsed_text": format_elapsed(
                        int(time.time() - started))}

        threading.Thread(target=run, daemon=True).start()
        return True


def make_handler(app: App):
    store = app.store

    class Handler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def log_message(self, *_args):  # keep the console quiet
            pass

        # -- helpers ------------------------------------------------------
        def send_html(self, body: str, status: int = 200):
            data = body.encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def redirect(self, location: str):
            self.send_response(303)
            self.send_header("Location", location)
            self.send_header("Content-Length", "0")
            self.end_headers()

        def page(self, title: str, content: str) -> str:
            stats = store.stats()
            access_link = (" &nbsp; <a href=\"/access\">アクセス許可IP</a>"
                           if self.is_loopback_client() else "")
            shutdown_form = (
                f"<form method='post' action='/shutdown' class='inline' "
                f"onsubmit=\"return confirm('Mail Case Manager を終了しますか?')\">"
                f"<input type='hidden' name='csrf' value='{app.csrf}'>"
                f"<button type='submit' class='sub'>終了</button></form>"
                if self.is_loopback_client() else "")
            return f"""<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8">
<title>{esc(title)} - {APP_NAME}</title><link rel="prefetch" href="/search"><style>:root{{--accent:{valid_accent(store.get_setting('accent_color', DEFAULT_ACCENT))}}}{CSS}</style></head><body>
<header><a href="/">{APP_NAME}</a><nav>
<a href="/">案件一覧</a> &nbsp; <a href="/tags">タグ</a> &nbsp; <a href="/sources">メールソース</a>{access_link}</nav>
<span class="small" style="color:#cdd8ea">未完了 {fmt_num(stats['open_cases'])} 件 /
新着あり {fmt_num(stats['new_cases'])} 件 / 期限超過 {fmt_num(stats['overdue'])} 件 /
メール {fmt_num(stats['messages'])} 通</span>{shutdown_form}</header>
<main>{content}</main></body></html>"""

        def read_form(self) -> dict[str, str]:
            length = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(length).decode("utf-8", "replace")
            parsed = urllib.parse.parse_qs(raw, keep_blank_values=True)
            return {k: v[0] for k, v in parsed.items()}

        def read_form_multi(self) -> dict[str, list[str]]:
            length = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(length).decode("utf-8", "replace")
            return urllib.parse.parse_qs(raw, keep_blank_values=True)

        def check_csrf(self, form: dict) -> bool:
            return secrets.compare_digest(form.get("csrf", ""), app.csrf)

        def client_ip(self) -> str:
            return self.client_address[0] if self.client_address else ""

        def is_loopback_client(self) -> bool:
            try:
                return ipaddress.ip_address(self.client_ip()).is_loopback
            except ValueError:
                return False

        def host_allowed(self) -> bool:
            """Reject DNS-rebinding: the Host header must name this
            server itself (loopback, localhost, or an allow-listed
            address) on the port actually being listened on. A
            rebinding site reaches us from 127.0.0.1, so the client
            IP check alone cannot tell it apart from the user."""
            hosts = self.headers.get_all("Host") or []
            if len(hosts) != 1:
                return False
            host = hosts[0].strip().lower()
            if not host or any(c in host for c in " \t@/\\"):
                return False
            port = self.server.server_address[1]
            if host.startswith("["):
                end = host.find("]")
                if end < 0:
                    return False
                name, rest = host[1:end], host[end + 1:]
                if rest and not rest.startswith(":"):
                    return False
                host_port = rest[1:] if rest else ""
            elif ":" in host:
                name, _, host_port = host.rpartition(":")
            else:
                name, host_port = host, ""
            if host_port:
                if not host_port.isdigit() or int(host_port) != port:
                    return False
            elif port != 80:
                return False
            if name == "localhost":
                return True
            try:
                address = ipaddress.ip_address(name)
            except ValueError:
                return False
            return address.is_loopback or store.is_ip_allowed(name)

        def guard_access(self) -> bool:
            """Default-deny: only loopback and allow-listed IPs may proceed."""
            if store.is_ip_allowed(self.client_ip()) and self.host_allowed():
                return True
            body = "403 Forbidden: このIPアドレスからのアクセスは許可されていません。"
            data = body.encode("utf-8")
            self.send_response(403)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            self.close_connection = True
            return False

        # -- GET ------------------------------------------------------------
        def do_GET(self):
            if not self.guard_access():
                return
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            params = {k: v[0] for k, v in urllib.parse.parse_qs(parsed.query, keep_blank_values=True).items()}
            if path == "/":
                self.view_cases(params)
            elif path == "/search":
                self.view_search(params)
            elif path == "/tags":
                self.view_tags(params)
            elif path == "/sources":
                self.view_sources(params)
            elif path == "/access":
                self.view_access(params)
            elif path in ("/api/scan-status", "/api/maintenance-status",
                          "/api/background-status"):
                if path == "/api/background-status":
                    state = store.background_status()
                elif path == "/api/scan-status":
                    state = dict(app.scan_state)
                else:
                    state = dict(app.maint_state)
                    state["background"] = store.background_status()
                if state.get("running") and state.get("started_at"):
                    # Elapsed must keep moving even when one mail
                    # stalls the scan; it used to be recomputed
                    # only on progress updates, so a stall froze
                    # the displayed elapsed time too.
                    elapsed = int(time.time() - state["started_at"])
                    state["elapsed"] = elapsed
                    state["elapsed_text"] = format_elapsed(elapsed)
                    updated = state.get("updated_at")
                    if updated:
                        state["stale_seconds"] = int(
                            time.time() - updated)
                data = json.dumps(state, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            elif re.fullmatch(r"/case/\d+", path):
                self.view_case(int(path.split("/")[2]), params)
            elif re.fullmatch(r"/message/\d+/attachment/\d+", path):
                _, _, mid, _, index = path.split("/")
                self.download_attachment(int(mid), int(index))
            elif re.fullmatch(r"/message/\d+/raw", path):
                self.download_raw(int(path.split("/")[2]))
            else:
                self.send_html(self.page("404", "<div class='card'>見つかりません。</div>"), 404)

        def view_search(self, params: dict):
            fields = [
                ("keyword", "全体(件名・差出人・宛先・本文)"),
                ("subject", "件名"),
                ("sender", "差出人"),
                ("to", "To"),
                ("cc", "Cc"),
                ("recipients", "ToまたはCc"),
                ("body", "本文"),
                ("attachment", "添付ファイル名"),
                ("folder", "フォルダ名"),
            ]
            cond = {key: params.get(key, "") for key, _ in fields}
            cond["multi_terms"] = True
            for key, _label in fields + [("header_value", "")]:
                mode = params.get(f"{key}_match")
                cond[f"{key}_match"] = (
                    mode if mode in ("exact", "exclude") else "partial")
                cond[f"{key}_terms_joiner"] = (
                    "OR" if params.get(f"{key}_terms_joiner") == "OR"
                    else "AND")
            cond["header_name"] = params.get("header_name", "")
            cond["header_value"] = params.get("header_value", "")
            cond.update({
                "date_from": params.get("date_from", ""),
                "date_to": params.get("date_to", ""),
                "status": params.get("status", ""),
                "tag": params.get("tag", ""),
                "tag_mode": ("not" if params.get("tag_mode") == "not"
                             else "has"),
                "has_attachment": params.get("has_attachment") == "1",
                "only_new": params.get("only_new") == "1",
                "only_missing": params.get("only_missing") == "1",
                "joiner": params.get("joiner", "AND"),
                "regex": params.get("regex") == "1",
                "case_sensitive": params.get("case_sensitive") == "1",
            })
            searched = params.get("run") == "1"
            results_html = ""
            if searched:
                try:
                    rows = store.search_cases(cond)
                except ValueError as exc:
                    results_html = f"<p class='warn'>{esc(str(exc))}</p>"
                    rows = []
                if rows:
                    date_q = ""
                    if cond["date_from"] or cond["date_to"]:
                        date_q = "?" + urllib.parse.urlencode(
                            {k: cond[k] for k in ("date_from", "date_to")
                             if cond[k]})
                    title_mode = store.get_setting("title_mode", "latest")
                    trs = "".join(
                        f"<tr><td><a href='/case/{r['id']}{date_q}' "
                        f"title='{esc(case_title(r, title_mode)[1])}'>"
                        f"{esc(case_title(r, title_mode)[0])}</a></td>"
                        f"<td>{esc(r['status'])}</td>"
                        f"<td>{fmt_num(r['match_count'])} 通一致 / "
                        f"全 {fmt_num(r['message_count'])} 通</td>"
                        f"<td class='date'>{break_date(format_date(r['last_message_at'] or ''))}</td></tr>"
                        for r in rows)
                    results_html += (
                        f"<p>{fmt_num(len(rows))} 件の案件が一致しました"
                        + ("(上限500件)" if len(rows) >= 500 else "") + "</p>"
                        "<table><tr><th>案件</th><th>ステータス</th>"
                        "<th>一致</th><th>最新日時</th></tr>"
                        + trs + "</table>")
                elif not results_html:
                    results_html = "<p>一致する案件はありませんでした。</p>"

            def text_input(key, label):
                return (f"<label>{label} <input name='{key}' size='40' "
                        f"value=\"{esc(params.get(key, ''))}\"></label> "
                        + cond_match_select_html(params, key) + " "
                        + cond_terms_joiner_select_html(params, key))

            def check(key, label):
                mark = " checked" if params.get(key) == "1" else ""
                return (f"<label><input type='checkbox' name='{key}' "
                        f"value='1'{mark}> {label}</label>")

            tag_options = "<option value=''>タグ問わず</option>" + "".join(
                f"<option value='{esc(t)}'"
                f"{' selected' if cond['tag'] == t else ''}>{esc(t)}</option>"
                for t in store.all_tags())
            tag_mode_options = "".join(
                f"<option value='{v}'"
                f"{' selected' if cond['tag_mode'] == v else ''}>"
                f"{label}</option>"
                for v, label in (("has", "付いている"),
                                 ("not", "付いていない")))
            status_options = "<option value=''>すべてのステータス</option>" + "".join(
                f"<option{' selected' if cond['status'] == s else ''}>{s}</option>"
                for s in STATUSES)
            joiner_options = "".join(
                f"<option value='{v}'{' selected' if cond['joiner'] == v else ''}>"
                f"{label}</option>"
                for v, label in (("AND", "すべての条件に一致(AND)"),
                                 ("OR", "いずれかの条件に一致(OR)")))
            body = f"""
<div class="card">
<h2>詳細検索</h2>
<form method="get" action="/search">
<input type="hidden" name="run" value="1">
<p>{'<br>'.join(text_input(k, label) for k, label in fields)}<br>
<label>任意ヘッダ <input name="header_name" size="22" list="header-names"
 placeholder="例: X-Mailer" value="{esc(cond['header_name'])}"></label>
<label>の値 <input name="header_value" size="32"
 value="{esc(cond['header_value'])}"></label> {cond_match_select_html(params, 'header_value')} {cond_terms_joiner_select_html(params, 'header_value')}
<datalist id="header-names">
<option value="X-Mailer"><option value="List-Id"><option value="Reply-To">
<option value="Return-Path"><option value="Authentication-Results">
<option value="X-Spam-Status"><option value="Message-ID">
</datalist></p>
<p><label>日付 <input type="date" name="date_from" value="{esc(cond['date_from'])}">
 〜 <input type="date" name="date_to" value="{esc(cond['date_to'])}"></label>
 <label>ステータス <select name="status">{status_options}</select></label>
 <label>タグ <select name="tag">{tag_options}</select></label>
 <select name="tag_mode" title="タグの有無">{tag_mode_options}</select></p>
<p>{check('has_attachment', '添付ありのみ')} {check('only_new', '新着ありのみ')}
 {check('only_missing', '原本なしのみ')}</p>
<p><label>条件の組み合わせ <select name="joiner">{joiner_options}</select></label>
 {check('regex', '正規表現を使う')} {check('case_sensitive', '大文字小文字を区別')}</p>
<p><button type="submit">検索</button>
 <a href="/search">条件をクリア</a> <a href="/">案件一覧へ戻る</a></p>
</form>
<p class="small">正規表現は Python 形式です。例: 件名に「請求|見積」、差出人に「@example\\.com$」。
日付・ステータス・タグ・チェック項目は、組み合わせ設定にかかわらず常に AND です。
タグは「付いていない」を選ぶと、そのタグが付いていない案件だけを検索できます。
各条件ごとに部分一致か完全一致かを選べます。各項目にスペース区切りで
複数語を指定でき、項目ごとに全て一致かどれか一致かを選べます。
スペースを含む語は二重引用符で囲んでください。正規表現を使う場合は、
全体が一つのパターンになり、完全一致・部分一致や複数語の指定より
正規表現が優先されます。各項目では「含まれない」も選べます。
判定は1通のメールの中で行います。たとえば件名に請求を含み、
本文に見積を含まないメール、という指定ができます。</p>
{results_html}
</div>
"""
            self.send_html(self.page("詳細検索", body))

        def view_cases(self, params: dict):
            view_started = time.monotonic()
            query = params.get("q", "")
            query_field = params.get("qfield", "all")
            if query_field not in SEARCH_FIELDS:
                query_field = "all"
            query_regex = params.get("qregex") == "1"
            today_date = datetime.now().date()
            custom_default = store.get_setting("default_date_from", "")
            default_from = (custom_default
                            or previous_fiscal_year_start(today_date))
            date_from = params.get("date_from", default_from)
            date_to = params.get("date_to", today_date.isoformat())
            search_error = ""
            if query_regex and query:
                try:
                    re.compile(query)
                except re.error as exc:
                    search_error = f"正規表現が不正です: {exc}"
            status = params.get("status", "")
            source_id = int(params.get("source") or 0)
            folder = params.get("folder", "")
            only_new = params.get("new") == "1"
            only_missing = params.get("missing") == "1"
            tag_filter = params.get("tag", "")
            tag_mode = ("not" if params.get("tag_mode") == "not"
                        else "has")
            # Page size / columns persist in settings; query params override.
            try:
                page_size = int(params.get("page_size")
                                or store.get_setting("page_size", "20"))
            except ValueError:
                page_size = 20
            if page_size not in PAGE_SIZES:
                page_size = 20
            if params.get("page_size"):
                store.set_setting("page_size", str(page_size))
            saved_columns = store.get_setting(
                "columns", ",".join(DEFAULT_COLUMNS))
            columns = [c for c in saved_columns.split(",") if c in LIST_COLUMNS]
            count_started = time.monotonic()
            total = (0 if search_error else store.count_cases(
                query, status, source_id, folder, only_new, only_missing,
                query_field, query_regex, date_from, date_to, tag_filter,
                tag_mode))
            count_seconds = time.monotonic() - count_started
            pages = max(1, (total + page_size - 1) // page_size)
            try:
                page_no = int(params.get("page") or 1)
            except ValueError:
                page_no = 1
            page_no = min(max(1, page_no), pages)
            sort = params.get("sort", "")
            if sort not in ("last_asc", "last_desc"):
                sort = ""
            title_mode = store.get_setting("title_mode", "latest")
            search_always = store.get_setting("search_always", "0") == "1"
            list_started = time.monotonic()
            cases = ([] if search_error else store.list_cases(
                query, status, source_id, folder, only_new, only_missing,
                limit=page_size, offset=(page_no - 1) * page_size,
                sort=sort, query_field=query_field,
                query_regex=query_regex, date_from=date_from,
                date_to=date_to, tag=tag_filter, tag_mode=tag_mode))
            list_seconds = time.monotonic() - list_started
            html_started = time.monotonic()
            sources = store.list_sources()
            today = datetime.now().strftime("%Y-%m-%d")

            def cell(case, key):
                if key == "status":
                    status_index = (STATUSES.index(case["status"])
                                    if case["status"] in STATUSES else 0)
                    options = "".join(
                        f"<option{' selected' if st == case['status'] else ''}>"
                        f"{st}</option>" for st in STATUSES)
                    select = (
                        f"<select name='row_status_{case['id']}' "
                        f"autocomplete='off' data-status='{esc(case['status'])}' "
                        f"class='row-status status-{status_index}' "
                        f"onfocus=\"this.dataset.prev=this.value\" "
                        f"onchange=\"updateRowStatus(this, {case['id']})\""
                        f">{options}</select>")
                    if case["new_flag"]:
                        select += (
                            f" <button type='button' class='badge new' "
                            f"title='クリックで新着表示を消す' "
                            f"onclick=\"clearNewBadge(this, {case['id']})\""
                            f">新着</button>")
                    return select
                if key == "priority":
                    shown_priority = display_priority(case["priority"])
                    options = "".join(
                        f"<option value='{esc(pr)}'"
                        f"{' selected' if pr == shown_priority else ''}>"
                        f"{esc(pr)}</option>" for pr in PRIORITIES)
                    return (
                        f"<select name='row_priority_{case['id']}' "
                        f"autocomplete='off' data-value='{esc(shown_priority)}' "
                        f"class='row-priority row-field' "
                        f"onfocus=\"this.dataset.prev=this.value\" "
                        f"onchange=\"updateRowField(this, {case['id']}, 'priority')\""
                        f">{options}</select>")
                if key == "due":
                    due = case["due_date"] or ""
                    overdue = (" badge overdue" if due and due < today
                               and case["status"] != "完了" else "")
                    text = ""
                    if due:
                        text = break_date(
                            format_date(due + "T12:00:00+09:00"))
                        text = text.rsplit("<br>", 1)[0]
                    return (
                        f"<span class='due-view{overdue}' "
                        f"title='クリックで期限を変更' "
                        f"onclick=\"editDue(this)\">{text or '&nbsp;'}</span>"
                        f"<span class='due-edit' hidden>"
                        f"<input type='date' name='row_due_{case['id']}' "
                        f"autocomplete='off' data-value='{esc(due)}' "
                        f"data-done='{'1' if case['status'] == '完了' else ''}' "
                        f"class='row-due row-field' value='{esc(due)}' "
                        f"onfocus=\"this.dataset.prev=this.value\" "
                        f"onchange=\"updateRowField(this, {case['id']}, 'due')\">"
                        f"<button type='button' class='sub due-clear' "
                        f"onclick=\"clearDue(this, {case['id']})\">消す</button>"
                        f"</span>")
                if key == "tags":
                    return esc(case["tags"])
                if key == "sender":
                    return esc(case["last_sender"] or "")
                if key == "count":
                    return f"{fmt_num(case['message_count'])} 通"
                if key == "last_date":
                    return break_date(format_date(
                        case["last_message_at"] or ""))
                if key == "snippet":
                    body = ""
                    try:
                        body = case["last_body"] or ""
                    except (KeyError, IndexError):
                        body = ""
                    tip = (f" data-tip='{html.escape(body, quote=True)}'"
                           if body else "")
                    return (f"<span class='snippet'{tip}>"
                            f"{esc(snippet_from_body(body))}</span>")
                return ""

            date_q = ""
            if (date_from, date_to) != (default_from,
                                         today_date.isoformat()):
                date_q = "?" + urllib.parse.urlencode(
                    {k: v for k, v in (("date_from", date_from),
                                       ("date_to", date_to)) if v})
            rows = []
            for case in cases:
                tds = "".join(
                    f"<td class='date col-{key}'>{cell(case, key)}</td>"
                    if key in ("last_date", "due")
                    else f"<td class='col-{key}'>{cell(case, key)}</td>"
                    for key in columns)
                row_class = " class='done'" if case["status"] == "完了" else ""
                shown_title, title_tip = case_title(case, title_mode)
                case_tags = parse_tags(case["tags"])
                tag_badges = " ".join(
                    f"<a class='badge' href='/?tag={urllib.parse.quote(t)}'>"
                    f"{esc(t)}</a>" for t in case_tags)
                tags_json = esc(json.dumps(case_tags, ensure_ascii=False))
                rows.append(
                    f"<tr{row_class}><td><input type='checkbox' name='case_id' "
                    f"value='{case['id']}'></td>"
                    f"<td class='col-title' data-case-id='{case['id']}' "
                    f"data-tags='{tags_json}' "
                    f"title='空白部分のクリックでタグを編集'>"
                    f"<a href='/case/{case['id']}{date_q}' "
                    f"title='{esc(title_tip)}'><strong>"
                    f"{esc(shown_title)}</strong></a>"
                    f"<span class='tag-badges'>"
                    + (f"<br>{tag_badges}" if tag_badges else "")
                    + f"</span></td>{tds}</tr>")
            def header_cell(key):
                if key == "due":
                    return f"<th class='date col-due'>{LIST_COLUMNS[key]}</th>"
                if key != "last_date":
                    return f"<th class='col-{key}'>{LIST_COLUMNS[key]}</th>"
                next_sort = "last_asc" if sort == "last_desc" else "last_desc"
                arrow = {"last_desc": " ▼", "last_asc": " ▲"}.get(sort, "")
                q = dict(params)
                q["sort"] = next_sort
                q.pop("page", None)
                href = "/?" + urllib.parse.urlencode(q)
                return (f"<th class='date col-last_date'><a href='{href}' "
                        f"title='クリックで並び替え'>"
                        f"{LIST_COLUMNS[key]}{arrow}</a></th>")

            header_cells = "".join(header_cell(key) for key in columns)
            colspan = 2 + len(columns)
            status_options = "".join(
                f"<option value='{s}'{' selected' if s == status else ''}>{s}</option>"
                for s in [""] + STATUSES)
            source_options = "<option value='0'>全ソース</option>" + "".join(
                f"<option value='{s.id}'{' selected' if s.id == source_id else ''}>"
                f"{esc(s.name)}</option>" for s in sources)
            size_options = "".join(
                f"<option value='{n}'{' selected' if n == page_size else ''}>"
                f"{n} 件</option>" for n in PAGE_SIZES)
            column_checks = " ".join(
                f"<label><input type='checkbox' name='column' value='{key}'"
                f"{' checked' if key in columns else ''}> {label}</label>"
                for key, label in LIST_COLUMNS.items())
            bulk_status_options = "".join(
                f"<option>{s}</option>" for s in STATUSES)
            tags_started = time.monotonic()
            all_tags = store.all_tags()
            tags_seconds = time.monotonic() - tags_started
            tag_filter_options = "<option value=''>タグ問わず</option>" + "".join(
                f"<option value='{esc(t)}'"
                f"{' selected' if t == tag_filter else ''}>{esc(t)}</option>"
                for t in all_tags)
            tag_mode_options = "".join(
                f"<option value='{v}'"
                f"{' selected' if tag_mode == v else ''}>{label}</option>"
                for v, label in (("has", "付いている"),
                                 ("not", "付いていない")))
            bulk_tag_options = "<option value=''>既存タグから選択</option>" + "".join(
                f"<option value='{esc(t)}'>{esc(t)}</option>" for t in all_tags)
            # One shared tag menu for every row; the known tags ride
            # along once instead of as checkboxes in each row.
            all_tags_json = json.dumps(
                all_tags, ensure_ascii=False).replace("</", "<\\/")
            current_status_options = "<option value=''>現在のステータス問わず</option>" + "".join(
                f"<option value='{s}'>現在「{s}」のみ</option>" for s in STATUSES)

            def page_url(n):
                q = {k: v for k, v in params.items() if k != "page"}
                q["page"] = str(n)
                q["page_size"] = str(page_size)
                return "/?" + urllib.parse.urlencode(q)

            pager_parts = [f"全 {fmt_num(total)} 件 / {fmt_num(page_no)} ページ目"
                           f"(全 {fmt_num(pages)} ページ)"]
            if page_no > 1:
                pager_parts.append(f"<a href='{page_url(page_no - 1)}'>前へ</a>")
            window = sorted(
                set(range(1, min(pages, 5) + 1))
                | set(range(max(1, page_no - 2),
                            min(pages, page_no + 2) + 1))
                | set(range(max(1, pages - 4), pages + 1)))
            prev = 0
            for n in window:
                if prev and n > prev + 1:
                    pager_parts.append("…")
                if n == page_no:
                    pager_parts.append(f"<strong>{fmt_num(n)}</strong>")
                else:
                    pager_parts.append(
                        f"<a href='{page_url(n)}'>{fmt_num(n)}</a>")
                prev = n
            if page_no < pages:
                pager_parts.append(f"<a href='{page_url(page_no + 1)}'>次へ</a>")
            hidden = "".join(
                f"<input type='hidden' name='{esc(k)}' value='{esc(v)}'>"
                for k, v in params.items() if k != "page")
            pager_parts.append(
                f"<form method='get' action='/' class='inline'>{hidden}"
                f"<input name='page' type='number' min='1' max='{pages}' "
                f"size='5' placeholder='ページ'> "
                f"<button type='submit' class='sub'>移動</button></form>")
            pager = " &nbsp; ".join(pager_parts)
            scan_note = ""
            if app.scan_state["message"]:
                scan_note = (f"<div class='card' id='scan-note'>"
                             f"{esc(app.scan_state['message'])}"
                             f"<div id='scan-bar-wrap' style='display:none;"
                             f"background:#e8edf5;border-radius:6px;height:12px;"
                             f"margin-top:8px'><div id='scan-bar' style='height:12px;"
                             f"border-radius:6px;background:var(--accent);width:0%'>"
                             f"</div></div></div>")
            field_options = "".join(
                f"<option value='{k}'{' selected' if k == query_field else ''}>"
                f"{label}</option>" for k, label in SEARCH_FIELDS.items())
            accent = valid_accent(store.get_setting("accent_color", DEFAULT_ACCENT))
            accent_options = "".join(
                f"<option value='{v}'{' selected' if v == accent else ''}>"
                f"{label} {v}</option>" for v, label in ACCENT_PRESETS.items())
            msg = search_error or params.get("msg", "")
            msg_note = f"<div class='card'>{esc(msg)}</div>" if msg else ""
            top_tags = parse_tags(store.get_setting("top_tags", ""))
            # Tag name only; counting cases per top tag on every
            # list page was one more aggregate scan to keep fresh.
            top_tag_chips = "".join(
                f"<a class='badge top-tag' "
                f"href='/?tag={urllib.parse.quote(tag)}'>"
                f"{esc(tag)}</a> "
                for tag in top_tags)
            top_tags_html = (
                f"<p style='margin:8px 0'>{top_tag_chips}</p>"
                if top_tag_chips else "")
            content = f"""
{msg_note}{scan_note}
<div style="display:flex;gap:8px;flex-wrap:wrap;align-items:flex-start">
<details class="card" style="flex:1 1 420px;margin-bottom:8px;padding:8px 12px"{' open' if search_always or query or status or tag_filter or source_id or folder or only_new or only_missing else ''}><summary>検索</summary>
<form class="filters" method="get" action="/">
 <select name="qfield">{field_options}</select>
 <input name="q" value="{esc(query)}" placeholder="検索語 (-語で除外)" size="32">
 <label><input type="checkbox" name="qregex" value="1"{' checked' if query_regex else ''}> 正規表現</label>
 <label>日付 <input type="date" name="date_from" value="{esc(date_from)}"> 以降 〜 <input type="date" name="date_to" value="{esc(date_to)}"> 以前</label>
 <span class="small">日付は片方だけの指定でも構いません。両方空欄なら日付で絞り込みません</span>
 <select name="status">{status_options}</select>
 <select name="tag">{tag_filter_options}</select>
 <select name="tag_mode" title="タグの有無">{tag_mode_options}</select>
 <select name="source">{source_options}</select>
 <input name="folder" value="{esc(folder)}" placeholder="フォルダ名" size="16">
 <label><input type="checkbox" name="new" value="1"{' checked' if only_new else ''}> 新着あり</label>
 <label><input type="checkbox" name="missing" value="1"{' checked' if only_missing else ''}> 原本なし</label>
 <input type="hidden" name="sort" value="{esc(sort)}">
 <button type="submit">検索</button>
 <button type="button" class="sub" onclick="location.href='/'">条件をクリア</button>
 <a href="/search">詳細検索</a>
 <label style="margin-left:auto">表示件数 <select name="page_size">{size_options}</select></label>
</form></details>
<details class="card" style="flex:1 1 320px;margin-bottom:8px;padding:8px 12px"><summary>表示設定</summary>
<form method="post" action="/settings/columns">
 <input type="hidden" name="csrf" value="{app.csrf}">
 {column_checks}
 <button type="submit" class="sub">列を保存</button>
</form>
<form method="post" action="/settings/display" style="margin-top:10px">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>案件名 <select name="title_mode">
  <option value="latest"{' selected' if title_mode != 'first' else ''}>最新の件名</option>
  <option value="first"{' selected' if title_mode == 'first' else ''}>最初の件名</option>
 </select></label>
 <label><input type="checkbox" name="search_always" value="1"{' checked' if search_always else ''}> 検索を常時表示</label>
 <label>検索開始日の既定 <input type="date" name="default_date_from" value="{esc(custom_default)}"></label>
 <label><input type="checkbox" name="clear_default_date" value="1"> 前年度初日に戻す</label>
 <button type="submit" class="sub">表示を保存</button>
 <span class="small">案件名にマウスを乗せると、もう一方の件名が吹き出しで出ます。</span>
</form>
<form method="post" action="/settings/accent" style="margin-top:10px">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>アクセントカラー <select name="preset" onchange="this.form.picker.value=this.value">{accent_options}</select></label>
 <input type="color" name="picker" value="{esc(accent if accent.startswith('#') else DEFAULT_ACCENT)}">
 <input name="custom" placeholder="色名や #rrggbb で直接指定" size="26">
 <button type="submit" class="sub">色を保存</button>
 <span class="small">直接指定が空なら、色ピッカーか一覧の選択を使います。色名は red、teal などの英語名です。</span>
</form></details>
</div>
<form method="post" action="/scan" class="inline">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <button type="submit" class="sub">全ソースを再スキャン</button>
</form>
<form method="post" action="/scan" class="inline">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <input type="hidden" name="quick" value="1">
 <button type="submit" class="sub">クイックスキャン</button>
</form>
<span class="small">移動したメールは再スキャンで自動追従します。新着は一覧の「新着」クリック・保存・ステータス変更で消えます。</span>
<p style="margin:6px 0">{pager}</p>
<form method="post" action="/cases/bulk-status">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <div class="card" style="margin-bottom:8px">
  <strong>チェックした案件への操作</strong>
  <div class="filters" style="margin-top:8px">
   <span>ステータス:</span>
   <select name="status">{bulk_status_options}</select>
   <button type="submit" class="sub"
    onclick="return confirm('チェックした案件のステータスを変更しますか?')">変更する</button>
   <span style="margin-left:16px">統合:</span>
   <button type="submit" class="sub" formaction="/cases/merge"
    onclick="return confirm('チェックした案件を1つにまとめます。いちばん古いメールのある案件が残り、タグは合算、メモは連結されます。分けたくなったら案件画面で分けられます。よろしいですか?')">1つにまとめる</button>
  </div>
  <div class="filters">
   <span>タグ:</span>
   <select name="bulk_tag">{bulk_tag_options}</select>
   <input name="bulk_tags_new" placeholder="新しいタグ (カンマ区切りで複数可)" size="30">
   <button type="submit" class="sub" formaction="/cases/bulk-tags"
    name="tag_action" value="add">付ける</button>
   <button type="submit" class="sub" formaction="/cases/bulk-tags"
    name="tag_action" value="remove"
    onclick="return confirm('チェックした案件から指定したタグを外しますか?')">外す</button>
   <span class="small">自動タグ付けの条件は<a href="/tags">タグ画面</a>で設定できます。</span>
  </div>
 </div>
{top_tags_html}
<table class="cases"><tr><th><input type="checkbox" onclick="document.querySelectorAll('input[name=case_id]').forEach(c=>c.checked=this.checked)"></th><th class="col-title">案件</th>{header_cells}</tr>
{''.join(rows) if rows else f'<tr><td colspan="{colspan}">案件がありません。メールソースを追加してスキャンしてください。</td></tr>'}
</table>
</form>
<div id="tag-menu" class="tag-menu" hidden>
 <div class="small" style="margin-bottom:6px">タグを付ける (チェックで保存)</div>
 <div class="tag-menu-list"></div>
 <div class="tag-menu-new">
  <input type="text" class="tag-menu-input" placeholder="新しいタグ" autocomplete="off">
  <button type="button" class="sub tag-menu-add">追加</button>
 </div>
</div>
<p>{pager}</p>
<div class="card"><h3 style="margin-top:0">日付でステータスを一括変更</h3>
<form method="post" action="/cases/bulk-status-by-date"
 onsubmit="return confirm('条件に合う案件すべてのステータスを変更します。よろしいですか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>最新メール日 <input type="date" name="date_from"> 以降</label>
 <label><input type="date" name="date_to"> 以前</label>
 <select name="current_status">{current_status_options}</select>
 <label>→ <select name="status">{bulk_status_options}</select> に</label>
 <button type="submit" class="sub">一括変更</button>
 <p class="small">日付は「以降」「以前」の片方だけの指定でも構いません。両方空欄なら日付で絞り込みません。</p>
</form></div>
<script>
// Browsers may restore form values on reload/back, which can make a
// row select show a status the case does not have.  Force each select
// back to the server-rendered status.
document.querySelectorAll('select.row-status').forEach(function(select){{
  if (select.dataset.status) {{
    select.value = select.dataset.status;
    select.className = 'row-status status-' + select.selectedIndex;
  }}
}});
document.querySelectorAll('.row-field').forEach(function(field){{
  if (field.dataset.value !== undefined) field.value = field.dataset.value;
}});
function editDue(view){{
  const edit = view.nextElementSibling;
  view.hidden = true;
  edit.hidden = false;
  const input = edit.querySelector('input');
  input.focus();
  if (input.showPicker) {{ try {{ input.showPicker(); }} catch (e) {{}} }}
}}
function renderDue(input){{
  const edit = input.closest('.due-edit');
  const view = edit.previousElementSibling;
  if (input.value) {{
    const d = new Date(input.value + 'T12:00:00');
    const days = ['日','月','火','水','木','金','土'];
    view.textContent = d.getFullYear() + '/' +
      String(d.getMonth() + 1).padStart(2, '0') + '/' +
      String(d.getDate()).padStart(2, '0') +
      '(' + days[d.getDay()] + ')';
    const today = new Date(); today.setHours(0,0,0,0);
    view.className = 'due-view' +
      (d < today && !input.dataset.done ? ' badge overdue' : '');
  }} else {{
    view.innerHTML = '&nbsp;';
    view.className = 'due-view';
  }}
  edit.hidden = true;
  view.hidden = false;
}}
async function clearDue(button, caseId){{
  const input = button.previousElementSibling;
  input.dataset.prev = input.value;
  input.value = '';
  await updateRowField(input, caseId, 'due');
}}
document.querySelectorAll('td.col-due').forEach(function(cell){{
  cell.addEventListener('click', function(event){{
    if (event.target.closest('.due-edit')) return;
    const view = cell.querySelector('.due-view');
    if (view && !view.hidden) editDue(view);
  }});
}});
document.querySelectorAll('.due-edit').forEach(function(edit){{
  edit.addEventListener('focusout', function(event){{
    if (!edit.contains(event.relatedTarget)) {{
      renderDue(edit.querySelector('input'));
    }}
  }});
}});
async function updateRowField(field, caseId, kind){{
  const previous = field.dataset.prev || '';
  const body = new URLSearchParams();
  body.set('csrf', field.form.querySelector('input[name=csrf]').value);
  body.set('value', field.value);
  field.disabled = true;
  try {{
    const response = await fetch('/cases/' + caseId + '/' + kind,
      {{method: 'POST', body: body}});
    if (!response.ok) throw new Error(response.status);
    field.dataset.prev = field.value;
    field.dataset.value = field.value;
  }} catch (e) {{
    field.value = previous;
    alert('変更に失敗しました');
  }} finally {{
    field.disabled = false;
    if (kind === 'due') renderDue(field);
  }}
}}
async function updateRowStatus(select, caseId){{
  const previous = select.dataset.prev || select.value;
  const body = new URLSearchParams();
  body.set('csrf', select.form.querySelector('input[name=csrf]').value);
  body.set('row_status_' + caseId, select.value);
  select.disabled = true;
  try {{
    const response = await fetch('/cases/' + caseId + '/status',
      {{method: 'POST', body: body}});
    if (!response.ok) throw new Error(response.status);
    select.className = 'row-status status-' + select.selectedIndex;
    select.dataset.prev = select.value;
    const row = select.closest('tr');
    if (row) row.classList.toggle('done', select.value === '完了');
    const badge = select.parentElement.querySelector('.badge.new');
    if (badge) badge.remove();
  }} catch (e) {{
    select.value = previous;
    alert('ステータスの変更に失敗しました');
  }} finally {{
    select.disabled = false;
  }}
}}
async function clearNewBadge(button, caseId){{
  const body = new URLSearchParams();
  body.set('csrf', button.form.querySelector('input[name=csrf]').value);
  button.disabled = true;
  try {{
    const response = await fetch('/cases/' + caseId + '/clear-new',
      {{method: 'POST', body: body}});
    if (!response.ok) throw new Error(response.status);
    button.remove();
  }} catch (e) {{
    button.disabled = false;
    alert('新着表示を消せませんでした');
  }}
}}
// Clicking the blank part of a title cell opens a tag dropdown for
// that case, like clicking the due date edits it.  The subject and
// tag links inside the cell keep navigating as before.
const knownTags = {all_tags_json};
const tagMenu = document.getElementById('tag-menu');
let tagMenuCell = null;
let tagMenuSaving = false;
function closeTagMenu(){{
  tagMenu.hidden = true;
  tagMenuCell = null;
}}
function renderTagMenuList(){{
  const current = JSON.parse(tagMenuCell.dataset.tags || '[]');
  const names = knownTags.slice();
  current.forEach(function(tag){{
    if (!names.includes(tag)) names.push(tag);
  }});
  const list = tagMenu.querySelector('.tag-menu-list');
  const scroll = list.scrollTop;
  list.textContent = '';
  if (!names.length) {{
    const note = document.createElement('div');
    note.className = 'small';
    note.textContent = '既存のタグはまだありません';
    list.appendChild(note);
  }}
  names.forEach(function(tag){{
    const label = document.createElement('label');
    const box = document.createElement('input');
    box.type = 'checkbox';
    box.value = tag;
    box.checked = current.includes(tag);
    box.addEventListener('change', function(){{ saveTagMenu(box); }});
    label.appendChild(box);
    label.appendChild(document.createTextNode(' ' + tag));
    list.appendChild(label);
  }});
  list.scrollTop = scroll;
}}
function renderTagBadges(cell, tags){{
  cell.dataset.tags = JSON.stringify(tags);
  const holder = cell.querySelector('.tag-badges');
  holder.textContent = '';
  if (tags.length) {{
    holder.appendChild(document.createElement('br'));
    tags.forEach(function(tag, index){{
      if (index) holder.appendChild(document.createTextNode(' '));
      const link = document.createElement('a');
      link.className = 'badge';
      link.href = '/?tag=' + encodeURIComponent(tag);
      link.textContent = tag;
      holder.appendChild(link);
    }});
  }}
  const row = cell.closest('tr');
  const tagsCell = row ? row.querySelector('td.col-tags') : null;
  if (tagsCell) tagsCell.textContent = tags.join(', ');
}}
async function saveTagMenu(changedBox){{
  if (!tagMenuCell || tagMenuSaving) return;
  const cell = tagMenuCell;
  const desired = Array.from(
    tagMenu.querySelectorAll('.tag-menu-list input:checked')
  ).map(function(box){{ return box.value; }});
  const body = new URLSearchParams();
  body.set('csrf',
    document.querySelector('input[name=csrf]').value);
  desired.forEach(function(tag){{ body.append('tag', tag); }});
  tagMenuSaving = true;
  tagMenu.querySelectorAll('input, button').forEach(function(el){{
    el.disabled = true;
  }});
  try {{
    const response = await fetch(
      '/cases/' + cell.dataset.caseId + '/tags',
      {{method: 'POST', body: body}});
    if (!response.ok) throw new Error(response.status);
    const saved = (await response.json()).tags || [];
    saved.forEach(function(tag){{
      if (!knownTags.includes(tag)) knownTags.push(tag);
    }});
    knownTags.sort();
    renderTagBadges(cell, saved);
    if (tagMenuCell === cell) renderTagMenuList();
  }} catch (e) {{
    if (changedBox) changedBox.checked = !changedBox.checked;
    if (tagMenuCell === cell) renderTagMenuList();
    alert('タグの変更に失敗しました');
  }} finally {{
    tagMenuSaving = false;
    tagMenu.querySelectorAll('input, button').forEach(function(el){{
      el.disabled = false;
    }});
  }}
}}
async function addTagFromMenu(){{
  if (!tagMenuCell || tagMenuSaving) return;
  const input = tagMenu.querySelector('.tag-menu-input');
  const added = input.value.split(/[,、;；]/)
    .map(function(tag){{ return tag.trim(); }})
    .filter(function(tag){{ return tag; }});
  if (!added.length) return;
  const current = JSON.parse(tagMenuCell.dataset.tags || '[]');
  added.forEach(function(tag){{
    if (!current.includes(tag)) current.push(tag);
    if (!knownTags.includes(tag)) knownTags.push(tag);
  }});
  knownTags.sort();
  renderTagMenuList();
  tagMenu.querySelectorAll('.tag-menu-list input').forEach(
    function(box){{ box.checked = current.includes(box.value); }});
  await saveTagMenu(null);
  if (JSON.parse(tagMenuCell.dataset.tags || '[]')
        .some(function(tag){{ return added.includes(tag); }})) {{
    input.value = '';
  }}
  input.focus();
}}
function openTagMenu(cell){{
  if (tagMenuCell === cell && !tagMenu.hidden) {{
    closeTagMenu();
    return;
  }}
  tagMenuCell = cell;
  tagMenu.querySelector('.tag-menu-input').value = '';
  renderTagMenuList();
  tagMenu.hidden = false;
  const rect = cell.getBoundingClientRect();
  const width = tagMenu.offsetWidth;
  tagMenu.style.left = Math.max(8, Math.min(
    rect.left + window.scrollX,
    window.scrollX + document.documentElement.clientWidth - width - 8
  )) + 'px';
  const height = tagMenu.offsetHeight;
  tagMenu.style.top = (rect.bottom + height + 8 > window.innerHeight
      && rect.top > height
    ? rect.top + window.scrollY - height - 4
    : rect.bottom + window.scrollY + 4) + 'px';
}}
document.querySelectorAll('td.col-title').forEach(function(cell){{
  cell.addEventListener('click', function(event){{
    if (event.target.closest(
        'a, button, input, select, textarea, label')) return;
    openTagMenu(cell);
  }});
}});
tagMenu.querySelector('.tag-menu-add').addEventListener(
  'click', addTagFromMenu);
tagMenu.querySelector('.tag-menu-input').addEventListener(
  'keydown', function(event){{
    if (event.key === 'Enter') {{
      event.preventDefault();
      addTagFromMenu();
    }}
  }});
document.addEventListener('click', function(event){{
  if (tagMenu.hidden) return;
  if (tagMenu.contains(event.target)) return;
  if (event.target.closest('td.col-title')) return;
  closeTagMenu();
}});
document.addEventListener('keydown', function(event){{
  if (event.key === 'Escape') closeTagMenu();
}});
async function pollScan(){{
  try {{
    const r = await fetch('/api/scan-status'); const s = await r.json();
    const note = document.getElementById('scan-note');
    if (s.running) {{
      if (note) {{
        note.firstChild.textContent = s.message + '(経過 ' + (s.elapsed_text || s.elapsed + '秒') + ')';
        const wrap = document.getElementById('scan-bar-wrap');
        const bar = document.getElementById('scan-bar');
        if (s.percent !== null && wrap && bar) {{
          wrap.style.display = 'block'; bar.style.width = s.percent + '%';
        }}
      }}
      setTimeout(pollScan, 1000);
    }} else if (s.message && note && !note.dataset.done) {{
      note.dataset.done = '1'; location.reload();
    }}
  }} catch (e) {{}}
}}
if ({'true' if app.scan_state['running'] else 'false'}) pollScan();
</script>"""
            html_seconds = (time.monotonic() - html_started
                            - tags_seconds)
            # page() reads stats for the header; time it separately
            # here so the first-view breakdown shows it.  The call
            # inside page() then hits the aggregate cache.
            stats_started = time.monotonic()
            store.stats()
            stats_seconds = time.monotonic() - stats_started
            page_started = time.monotonic()
            body = self.page("案件一覧", content)
            html_seconds += time.monotonic() - page_started
            with app._list_views_lock:
                app._list_views += 1
                view_no = app._list_views
            total_seconds = time.monotonic() - view_started
            if view_no == 1:
                log_timing(
                    "一覧初回表示", total_seconds,
                    f"件数取得 {count_seconds:.3f}秒 / "
                    f"統計 {stats_seconds:.3f}秒 / "
                    f"一覧取得 {list_seconds:.3f}秒 / "
                    f"タグ集計 {tags_seconds:.3f}秒 / "
                    f"HTML生成 {html_seconds:.3f}秒")
            else:
                # Breakdown on every view, not only the first: a
                # slow reload otherwise leaves no clue which part
                # (count, list query, tags, HTML) took the time.
                log_timing(
                    f"一覧表示 {view_no}回目", total_seconds,
                    f"件数取得 {count_seconds:.3f}秒 / "
                    f"統計 {stats_seconds:.3f}秒 / "
                    f"一覧取得 {list_seconds:.3f}秒 / "
                    f"タグ集計 {tags_seconds:.3f}秒 / "
                    f"HTML生成 {html_seconds:.3f}秒")
            self.send_html(body)

        def view_case(self, case_id: int, params: dict | None = None):
            params = params or {}
            case = store.get_case(case_id)
            if case is None:
                self.send_html(self.page("404", "<div class='card'>案件が見つかりません。</div>"), 404)
                return
            # Heading from the message subjects, like the list, so a
            # stale cases.title (garbled at first import) does not
            # linger here after a rescan repaired the subjects.
            title_mode = store.get_setting("title_mode", "latest")
            shown_title, title_tip = case_title(case, title_mode)
            fold_quotes = store.get_setting("fold_quotes", "1") == "1"
            saved_headers = store.get_setting(
                "case_headers", ",".join(DEFAULT_CASE_HEADERS))
            headers = [h for h in saved_headers.split(",") if h in CASE_HEADERS]
            date_order = store.get_setting("case_date_order", "asc")
            all_messages = store.case_messages(case_id)
            date_from = params.get("date_from", "")
            date_to = params.get("date_to", "")
            show_all = params.get("show_all") == "1"
            range_note = ""
            messages = all_messages
            if (date_from or date_to) and not show_all:
                def in_range(message):
                    try:
                        local = datetime.fromisoformat(
                            message["date_iso"]).astimezone().date().isoformat()
                    except ValueError:
                        return False
                    return ((not date_from or local >= date_from)
                            and (not date_to or local <= date_to))
                messages = [m for m in all_messages if in_range(m)]
                expand_q = urllib.parse.urlencode(
                    {k: v for k, v in (("date_from", date_from),
                                       ("date_to", date_to)) if v}
                    | {"show_all": "1"})
                range_note = (
                    f"<div class='card'>日付範囲 {esc(date_from or '指定なし')}"
                    f" 〜 {esc(date_to or '指定なし')} のメールのみ表示中"
                    f" (全 {fmt_num(len(all_messages))} 通中 "
                    f"{fmt_num(len(messages))} 通) "
                    f"<a href='/case/{case_id}?{expand_q}'>"
                    f"範囲外も含めてすべて表示</a></div>")
            elif date_from or date_to:
                back_q = urllib.parse.urlencode(
                    {k: v for k, v in (("date_from", date_from),
                                       ("date_to", date_to)) if v})
                range_note = (
                    f"<div class='card'>日付範囲外も含めてすべて表示中 "
                    f"<a href='/case/{case_id}?{back_q}'>"
                    f"範囲内のみ表示に戻す</a></div>")
            if date_order == "desc":
                messages = list(reversed(messages))
            blocks = []
            for message in messages:
                locations = store.message_locations(int(message["id"]))
                present = [loc for loc in locations if loc["present"]]
                location_text = "<br>".join(
                    f"{esc(loc['source_name'])} / {esc(loc['folder_path'])}"
                    + ("" if loc["present"] else " <span class='badge missing'>原本なし</span>")
                    for loc in locations) or "場所不明"
                body = message["body_text"]
                body_note = ""
                parsed_raw = None
                if present:
                    locator = json.loads(present[0]["locator_json"])
                    raw = read_original_raw(locator)
                    if raw:
                        parsed_raw = parse_raw_mail(raw)
                        body = parsed_raw.body_text or body
                    else:
                        body_note = "(原本を開けなかったため、保存済み本文を表示しています)"
                else:
                    body_note = "(原本が見つからないため、保存済み本文を表示しています。添付は開けません)"
                attachments = json.loads(message["attachments_json"] or "[]")
                attachment_links = ""
                if attachments:
                    items = []
                    for i, att in enumerate(attachments):
                        label = (f"{esc(att.get('name', ''))} "
                                 f"({fmt_bytes(att.get('size', 0))})")
                        if present:
                            items.append(
                                f"<a href='/message/{message['id']}/attachment/{i}'>{label}</a>")
                        else:
                            items.append(label)
                    attachment_links = "<div>添付: " + " / ".join(items) + "</div>"
                raw_link = (f" <a href='/message/{message['id']}/raw'>.emlで保存</a>"
                            if present and json.loads(present[0]["locator_json"]).get("kind")
                            in ("file", "range", "becky") else "")
                header_lines = []
                if "sender" in headers:
                    header_lines.append(
                        f"差出人: {esc(message['sender'].replace(chr(92) + chr(34), chr(34)))}")
                if "recipients" in headers:
                    if message["to_text"] or message["cc_text"]:
                        if message["to_text"]:
                            header_lines.append(
                                f"To: {esc(message['to_text'].replace(chr(92) + chr(34), chr(34)))}")
                        if message["cc_text"]:
                            header_lines.append(
                                f"Cc: {esc(message['cc_text'].replace(chr(92) + chr(34), chr(34)))}")
                    else:
                        header_lines.append(
                            f"宛先: {esc(message['recipients'])}")
                if "date" in headers:
                    header_lines.append(
                        f"日時: {esc(format_date(message['date_iso']))}")
                if "locations" in headers:
                    header_lines.append(f"保存場所: {location_text}")
                header_pairs = decode_headers(message["headers_json"])
                if not header_pairs and parsed_raw is not None:
                    header_pairs = parsed_raw.headers
                if header_pairs:
                    header_text = "\n".join(
                        f"{name}: {value}" for name, value in header_pairs)
                    all_headers = (
                        "<details><summary>すべてのヘッダを表示</summary>"
                        f"<div class='body'>{esc(header_text)}</div></details>")
                else:
                    all_headers = (
                        "<details><summary>すべてのヘッダを表示</summary>"
                        "<p class='small'>ヘッダ情報が保存されていません。"
                        "通常スキャンを一度行うと取得されます。</p></details>")
                subject_line = (
                    f"<strong>{esc(decode_encoded_words(message['subject']))}</strong>{raw_link}<br>"
                    if "subject" in headers else raw_link)
                delete_form = ""
                if not present:
                    delete_form = (
                        f"<form method='post' "
                        f"action='/message/{message['id']}/delete-missing' "
                        f"class='inline' onsubmit=\"return confirm("
                        f"'このメールの記録を削除します。元に戻せません。"
                        f"よろしいですか?')\">"
                        f"<input type='hidden' name='csrf' value='{app.csrf}'>"
                        f"<button type='submit' class='sub'>"
                        f"このメールの記録を削除</button></form>")
                blocks.append(f"""
<div class="card">
 {subject_line} {delete_form}
 <span class="small">{'<br>'.join(header_lines)}</span>
 {attachment_links if 'attachments' in headers else ''}
 {all_headers}
 {render_body_html(body, fold_quotes)}
 <span class="small">{esc(body_note)}</span>
</div>""")
            status_options = "".join(
                f"<option{' selected' if s == case['status'] else ''}>{s}</option>"
                for s in STATUSES)
            priority_options = "".join(
                f"<option{' selected' if p == display_priority(case['priority']) else ''}>{p}</option>"
                for p in PRIORITIES)
            current_tags = parse_tags(case["tags"])
            tag_checks = " ".join(
                f"<label><input type='checkbox' name='tag_check' "
                f"value='{esc(t)}'{' checked' if t in current_tags else ''}> "
                f"{esc(t)}</label>"
                for t in store.all_tags()) or \
                "<span class='small'>既存タグはまだありません</span>"
            header_checks = " ".join(
                f"<label><input type='checkbox' name='header' value='{key}'"
                f"{' checked' if key in headers else ''}> {label}</label>"
                for key, label in CASE_HEADERS.items())
            content = f"""
<div class="card">
 <h2 style="margin-top:0" title="{esc(title_tip)}">{esc(shown_title)}</h2>
 <form method="post" action="/case/{case_id}/update">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <label>ステータス <select name="status">{status_options}</select></label>
  <label>優先度 <select name="priority">{priority_options}</select></label>
  <label>期限 <input type="date" name="due_date" value="{esc(case['due_date'] or '')}"></label>
  <div style="margin-top:8px">タグ: {tag_checks}</div>
  <label>新しいタグ <input name="tags_new" placeholder="カンマ区切りで複数可" size="30"></label>
  <p><label>メモ<br><textarea name="memo" rows="4" cols="80">{esc(case['memo'])}</textarea></label></p>
  <button type="submit">保存</button>
 </form>
 <form method="post" action="/settings/fold-quotes" class="inline">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <input type="hidden" name="next" value="/case/{case_id}">
  <label><input type="checkbox" name="fold_quotes" value="1"
   {'checked' if fold_quotes else ''} onchange="this.form.submit()">
   引用部分を折りたたむ</label>
 </form>
 <form method="post" action="/settings/case-view" style="margin-top:8px">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <input type="hidden" name="next" value="/case/{case_id}">
  表示するヘッダ: {header_checks}
  <label>日付順 <select name="date_order">
   <option value="asc"{' selected' if date_order == 'asc' else ''}>昇順 (古い順)</option>
   <option value="desc"{' selected' if date_order == 'desc' else ''}>降順 (新しい順)</option>
  </select></label>
  <button type="submit" class="sub">表示を保存</button>
 </form>
 <form method="post" action="/case/{case_id}/split" style="margin-top:8px"
  onsubmit="return confirm('In-Reply-ToやReferencesで辿れないメールを別の案件に分けます。よろしいですか?')">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <button type="submit" class="sub">辿れないメールを分ける</button>
 </form>
</div>
{range_note}
{''.join(blocks)}"""
            self.send_html(self.page(shown_title, content))

        def view_tags(self, params: dict):
            msg = params.get("msg", "")
            msg_note = f"<div class='card'>{esc(msg)}</div>" if msg else ""
            counts = store.tag_counts()
            tag_rows = "".join(
                f"<tr><td>{esc(tag)}</td><td>{fmt_num(count)} 件</td>"
                f"<td><a href='/?tag={urllib.parse.quote(tag)}'>"
                f"このタグの案件を見る</a></td></tr>"
                for tag, count in counts)
            rules = store.list_tag_rules()
            rule_rows = "".join(
                f"<tr><td>{esc(r['tag'])}</td>"
                f"<td>{esc(cond_summary(store.rule_cond(r)))}"
                f"{' / ステータスを「' + esc(r['set_status']) + '」に' if r['set_status'] else ''}</td>"
                f"<td><form method='post' action='/tags/rules/{r['id']}/delete' "
                f"class='inline' onsubmit=\"return confirm('この条件を削除しますか?')\">"
                f"<input type='hidden' name='csrf' value='{app.csrf}'>"
                f"<button type='submit' class='sub'>削除</button></form></td></tr>"
                for r in rules)
            tag_options = "".join(
                f"<option value='{esc(t)}'>" for t in store.all_tags())
            apply_tag_checks = " ".join(
                f"<label><input type='checkbox' name='apply_tag' "
                f"value='{esc(t)}' checked> {esc(t)}</label>"
                for t in dict.fromkeys(r["tag"] for r in rules)) or \
                "<span class='small'>条件がまだありません</span>"
            top_tags = parse_tags(store.get_setting("top_tags", ""))
            top_tag_select_options = "".join(
                f"<option value='{esc(t)}'>{esc(t)}</option>"
                for t in store.all_tags())
            top_tag_checks = " ".join(
                f"<label><input type='checkbox' name='top_tag' "
                f"value='{esc(t)}'{' checked' if t in top_tags else ''}> "
                f"{esc(t)}</label>"
                for t in store.all_tags()) or \
                "<span class='small'>既存タグはまだありません</span>"
            status_options = "<option value=''>すべてのステータス</option>" + "".join(
                f"<option>{st}</option>" for st in STATUSES)
            content = f"""
{msg_note}
<div class="card"><h3 style="margin-top:0">トップページに表示するタグ</h3>
<p class="small">選んだタグを案件一覧の上部にタグ名だけ表示します。</p>
<form method="post" action="/tags/top">
 <input type="hidden" name="csrf" value="{app.csrf}">
 {top_tag_checks}
 <label>ドロップダウンから追加 <select name="top_tag_select">
 <option value="">選択しない</option>{top_tag_select_options}</select></label>
 <label>追加 <input name="top_tags_new" placeholder="カンマ区切りで複数可" size="24"></label>
 <button type="submit" class="sub">保存</button>
</form></div>
<div class="card"><h3 style="margin-top:0">タグ一覧</h3>
<table><tr><th>タグ</th><th>案件数</th><th></th></tr>
{tag_rows or '<tr><td colspan="3">タグはまだありません。案件画面や案件一覧の一括タグ付けで付けられます。</td></tr>'}
</table></div>
<div class="card"><h3 style="margin-top:0">スキャン時の自動タグ付け</h3>
<p class="small">条件に合う新しいメールを取り込んだとき、その案件へ自動でタグを付けます。
条件は詳細検索と同じように指定できます。
すでに取り込んだメールへは、下の「既存メールにも適用」でまとめて付けられます。
条件を複数登録すれば、1つの案件に複数のタグが付きます。</p>
<form method="post" action="/tags/rules/add">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p><label>付けるタグ <input name="tag" list="known-tags" placeholder="例: 請求" size="20"></label></p>
 <datalist id="known-tags">{tag_options}</datalist>
 <p>{cond_inputs_html()}</p>
 <p><label>ステータスも変更 <select name="set_status">
 <option value="">変更しない</option>
 {''.join(f'<option>{st}</option>' for st in STATUSES)}</select></label>
 <span class="small">最初から完了にしたいメールなどに使えます</span></p>
 <button type="submit">条件を追加</button>
</form>
<table style="margin-top:12px"><tr><th>タグ</th><th>条件</th><th></th></tr>
{rule_rows or '<tr><td colspan="3">条件はまだありません。</td></tr>'}
</table>
<form method="post" action="/tags/rules/apply" style="margin-top:12px"
 onsubmit="return confirm('登録した条件を既存メールへ適用しますか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p>適用するタグ {apply_tag_checks}</p>
 <label>メール日付 <input type="date" name="date_from"> 〜
 <input type="date" name="date_to"></label>
 <label>ステータス <select name="status">{status_options}</select></label>
 <label>フォルダ名 <input name="folder" size="16"></label>
 <button type="submit" class="sub">既存メールにも適用</button>
 <span class="small">日付・ステータス・フォルダは空欄なら制限なしです。
 フォルダを指定した場合は条件側のフォルダより優先します。</span>
</form></div>
<div class="card"><h3 style="margin-top:0">条件に合う案件のタグを一括削除</h3>
<p class="small">条件に合う案件からタグを外します。削除するタグを指定すれば
そのタグだけを、空欄ならすべてのタグを外します。元に戻せません。</p>
<form method="post" action="/tags/remove-by-condition"
 onsubmit="return confirm('条件に合う案件のタグを削除します。元に戻せません。よろしいですか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p>{cond_inputs_html()}</p>
 <p><label>メール日付 <input type="date" name="date_from"> 〜
 <input type="date" name="date_to"></label>
 <label>ステータス <select name="status">{status_options}</select></label></p>
 <p><label>削除するタグ <input name="remove_tags" list="known-tags"
 placeholder="空欄ならすべてのタグ" size="28"></label>
 <button type="submit" class="sub">タグを一括削除</button></p>
</form></div>
<div class="card"><h3 style="margin-top:0">条件に合う案件の新着マークを一括削除</h3>
<p class="small">条件に合う案件の新着マークをまとめて消します。
まず対象件数を確認してから実行できます。元に戻せません。</p>
<form method="post" action="/cases/clear-new-by-condition/preview">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p>{cond_inputs_html()}</p>
 <p><label>メール日付 <input type="date" name="date_from"> 〜
 <input type="date" name="date_to"></label>
 <label>ステータス <select name="status">{status_options}</select></label></p>
 <p><button type="submit" class="sub">対象件数を確認</button></p>
</form></div>"""
            self.send_html(self.page("タグ", content))

        def view_sources(self, params: dict):
            sources = store.list_sources()
            rows = []
            for source in sources:
                rows.append(f"""
<tr><td>{esc(source.name)}</td><td>{esc(SOURCE_TYPES.get(source.type, source.type))}</td>
<td>
<form method="post" action="/sources/{source.id}/edit">
<input type="hidden" name="csrf" value="{app.csrf}">
<label class="small">名前 <input name="name" value="{esc(source.name)}" size="18"></label><br>
<label class="small">パス <input name="path" value="{esc(source.path)}" size="42"></label>
<button type="submit" class="sub">保存</button>
<div class="small">メールボックスを移動したときはパスを書き換えて保存してください。保存済みの原本参照も新しいパスへ付け替えます。</div>
</form>
<form method="post" action="/sources/{source.id}/exclude" style="margin-top:6px">
<input type="hidden" name="csrf" value="{app.csrf}">
<label class="small">除外するサブディレクトリ (1行に1つ)<br>
<textarea name="exclude_dirs" rows="2" cols="28">{esc(source.exclude_dirs)}</textarea></label>
<button type="submit" class="sub">保存</button></form></td>
<td>{scan_record_html('通常スキャン', source.last_full_scan_at,
                       source.last_full_scan_seconds,
                       source.last_full_scan_result)}<br>
{scan_record_html('クイックスキャン', source.last_quick_scan_at,
                   source.last_quick_scan_seconds,
                   source.last_quick_scan_result)}</td>
<td><form method="post" action="/scan" class="inline">
<input type="hidden" name="csrf" value="{app.csrf}">
<input type="hidden" name="source_id" value="{source.id}">
<button type="submit" class="sub">スキャン</button></form>
<form method="post" action="/scan" class="inline">
<input type="hidden" name="csrf" value="{app.csrf}">
<input type="hidden" name="source_id" value="{source.id}">
<input type="hidden" name="quick" value="1">
<button type="submit" class="sub">クイック</button></form>
<form method="post" action="/sources/{source.id}/delete" class="inline"
 onsubmit="return confirm('このソースを削除しますか? 案件データは残ります。')">
<input type="hidden" name="csrf" value="{app.csrf}">
<button type="submit" class="sub">削除</button></form></td></tr>""")
            type_options = "".join(
                f"<option value='{key}'>{label}</option>"
                for key, label in SOURCE_TYPES.items())
            scan_note = ""
            if app.scan_state["message"]:
                scan_note = f"<div class='card' id='scan-note'>{esc(app.scan_state['message'])}</div>"
            msg = params.get("msg", "")
            msg_note = f"<div class='card'>{esc(msg)}</div>" if msg else ""
            auto_enabled, auto_minutes = app.auto_quick_scan_settings()
            missing_count = store.count_missing_messages()
            missing_rows = "".join(
                f"<tr><td>{esc(r['source_name'])}</td>"
                f"<td>{esc(r['folder_path'])}</td>"
                f"<td>{fmt_num(r['count'])} 通</td>"
                f"<td><form method='post' "
                f"action='/messages/delete-missing-folder' class='inline' "
                f"onsubmit=\"return confirm('このディレクトリの原本なしメール "
                f"{fmt_num(r['count'])} 通の記録を削除します。元に戻せません。"
                f"よろしいですか?')\">"
                f"<input type='hidden' name='csrf' value='{app.csrf}'>"
                f"<input type='hidden' name='source_id' value='{r['source_id']}'>"
                f"<input type='hidden' name='folder_path' "
                f"value=\"{esc(r['folder_path'])}\">"
                f"<button type='submit' class='sub'>このディレクトリ分を削除</button>"
                f"</form></td></tr>"
                for r in store.missing_by_folder())
            missing_table = (
                "<table style='margin-top:10px'><tr><th>ソース</th>"
                "<th>ディレクトリ</th><th>原本なし</th><th></th></tr>"
                + missing_rows + "</table>") if missing_rows else ""
            info = store.db_info()
            breakdown_html = ""
            if info["breakdown"]:
                breakdown_html = (
                    "<br>内訳の大きい順: " + " / ".join(
                        f"{esc(name)} {fmt_bytes(size)}"
                        for name, size in info["breakdown"]))
            bg_status = store.background_status()
            bg_note = (f"<div class='card' id='bg-note'>背景処理: "
                       f"{esc(bg_status['message'])}</div>")
            maint_message = app.maint_state["message"]
            if app.maint_state["running"]:
                maint_message += ("(経過 "
                                  + app.maint_state["elapsed_text"] + ")")
            maint_note = (f"<div class='card' id='maint-note'>"
                          f"{esc(maint_message)}</div>"
                          if maint_message else
                          "<div class='card' id='maint-note' "
                          "style='display:none'></div>")
            maint_form = ""
            if self.is_loopback_client():
                maint_form = f"""
<form method="post" action="/maintenance/optimize" style="margin-top:8px"
 onsubmit="return confirm('データベースを最適化します。容量が大きい場合は数時間かかることがあり、その間スキャンや編集は待たされ、終了もできません。実行前に data フォルダのバックアップをおすすめします。よろしいですか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <button type="submit" class="sub"{' disabled' if (bg_status['running'] or app.maint_state['running'] or app.scan_state['running']) else ''}>データベースを最適化</button>
 <details class="maint-help"><summary title="押す目安" aria-label="最適化ボタンを押す目安">ⓘ</summary>
 <div class="small">押す目安: 日常的に押すものではありません。
 次のようなときに押してください。
 <ul>
 <li>バージョン更新の移行や大きな再スキャンの後</li>
 <li>原本なしメールの大量削除やソース削除の後</li>
 <li>削除済みデータの残り領域がデータベースの1割を超えたとき</li>
 <li>ファイルが膨らんだ、重くなったと感じたとき</li>
 </ul>
 通常のスキャンのたびに押す必要はありません。</div>
 </details>
</form>"""
            maint_card = f"""
<div class="card"><h3 style="margin-top:0">データベース容量</h3>
<p class="small">データベース {fmt_bytes(info['db_bytes'])} /
WALファイル {fmt_bytes(info['wal_bytes'])} /
削除済みデータの残り領域 {fmt_bytes(info['freelist_bytes'])}
({fmt_num(info['freelist_pages'])} ページ × {fmt_num(info['page_size'])} bytes)
{breakdown_html}</p>
<p class="small">最適化は全文検索インデックスの断片化を解消し、
削除済みデータの残り領域を回収してファイル自体を小さくします。実行中はスキャンや編集が
待たされ、容量が大きい場合は数時間かかることがあります。実行中は現在の工程と、処理が進んでいるかどうかが表示されます。
一時的にデータベースと同程度のディスクの空き容量が必要です。
実行前と、バージョン更新直後の初回起動前には、
data フォルダごとのバックアップをおすすめします。</p>
{maint_form}
</div>"""
            content = f"""
{msg_note}{scan_note}{bg_note}{maint_note}{maint_card}
<div class="card"><h3 style="margin-top:0">定期クイックスキャン</h3>
<form method="post" action="/settings/auto-quick-scan">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label><input type="checkbox" name="enabled" value="1"
  {'checked' if auto_enabled else ''}> バックグラウンドで定期的にクイックスキャンする</label>
 <label>間隔 <input type="number" name="minutes" min="1" max="1440"
  value="{int(auto_minutes)}" size="5"> 分</label>
 <button type="submit" class="sub">保存</button>
 <p class="small">アプリ起動中だけ有効です。保存した時点から間隔を数え、
 スキャン中は重ねて実行しません。</p>
</form>
<form method="post" action="/messages/delete-missing" style="margin-top:10px"
 onsubmit="return confirm('原本のなくなったメール {fmt_num(missing_count)} 通の記録を削除します。メールがなくなった案件はメモやタグごと削除され、元に戻せません。よろしいですか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <button type="submit" class="sub">原本のなくなったメールを削除 ({fmt_num(missing_count)} 通)</button>
 <span class="small">除外フォルダに入ったメールや、一時的に読めなくなった場所のメールも対象になります。
 個別のメールは案件画面から、ディレクトリ単位では下の一覧から削除できます。</span>
</form>
{missing_table}</div>
<div class="card"><h3 style="margin-top:0">メールソースを追加</h3>
<form method="post" action="/sources/add">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>種別 <select name="type">{type_options}</select></label>
 <label>名前 <input name="name" placeholder="例: 仕事用 Sylpheed"></label>
 <p><label>パス <input name="path" size="70" placeholder="メールデータのフォルダ (Outlookは .pst/.ost ファイルも可)"></label></p>
 <p><label>除外するサブディレクトリ (1行に1つ、スキャン先からの相対パス)<br>
 <textarea name="exclude_dirs" rows="3" cols="50" placeholder="例: trash&#10;inbox/old"></textarea></label></p>
 <button type="submit">追加</button>
</form>
<p class="small">
Sylpheed: メールボックスのフォルダ (例: %APPDATA%\\Sylpheed\\Mailboxes\\Mail)<br>
Thunderbird: プロファイル内の Mail / ImapMail フォルダ、またはプロファイルフォルダ<br>
Becky!: データフォルダ (.mb フォルダを含む場所)<br>
Outlook: .pst / .ost ファイル、または .eml / .msg を置いたフォルダ
(PST/OSTには pypff、.msgには extract-msg が必要です)</p>
<p class="small">除外するサブディレクトリは、フォルダ名だけならどの階層でも、
inbox/old のような相対パスならその場所と配下をスキャンしません。
すでに取り込んだメールが除外対象に入ると、次回の通常スキャンで
原本なしとして表示されます。</p></div>
<table class="sources"><colgroup><col style="width:14%"><col style="width:11%"><col style="width:33%"><col style="width:28%"><col style="width:14%"></colgroup><tr><th>名前</th><th>種別</th><th>パス</th><th>最後のスキャン</th><th>操作</th></tr>
{''.join(rows) if rows else '<tr><td colspan="5">ソースがありません。</td></tr>'}
</table>
<script>
let prevScan = {'true' if app.scan_state['running'] else 'false'};
let prevMaint = {'true' if app.maint_state['running'] else 'false'};
let prevBg = {'true' if bg_status['running'] else 'false'};
async function pollStatus(){{
  try {{
    const scan = await (await fetch('/api/scan-status')).json();
    const maint = await (await fetch('/api/maintenance-status')).json();
    const bg = maint.background || {{}};
    const scanNote = document.getElementById('scan-note');
    if (scanNote && scan.running) scanNote.textContent =
      scan.message + '(経過 ' + (scan.elapsed_text || scan.elapsed + '秒') + ')';
    const bgNote = document.getElementById('bg-note');
    if (bgNote && bg.message) bgNote.textContent = '背景処理: ' + bg.message;
    const maintNote = document.getElementById('maint-note');
    if (maintNote && maint.message) {{
      maintNote.style.display = '';
      let suffix = '';
      if (maint.running) {{
        suffix = '(経過 ' + (maint.elapsed_text || maint.elapsed + '秒');
        if (maint.stale_seconds != null)
          suffix += maint.stale_seconds <= 10 ? '、処理は進んでいます'
            : '、処理の応答が' + maint.stale_seconds + '秒ありません';
        suffix += ')';
      }}
      maintNote.textContent = maint.message + suffix;
    }}
    const finished = (prevScan && !scan.running) ||
      (prevMaint && !maint.running) || (prevBg && !bg.running);
    prevScan = scan.running; prevMaint = maint.running; prevBg = bg.running;
    if (finished) {{ location.reload(); return; }}
  }} catch (e) {{}}
  setTimeout(pollStatus, 2000);
}}
pollStatus();
</script>"""
            self.send_html(self.page("メールソース", content))

        def view_access(self, params: dict):
            if not self.is_loopback_client():
                self.send_html(self.page(
                    "アクセス許可IP",
                    "<div class='card'>この画面はこのPCからだけ開けます。</div>"), 403)
                return
            entries = store.list_allowed_ips()
            rows = []
            for entry in entries:
                rows.append(f"""
<tr><td>{esc(entry['network'])}</td><td>{esc(entry['note'])}</td>
<td>{esc(format_date(entry['created_at']))}</td>
<td><form method="post" action="/access/{entry['id']}/delete" class="inline"
 onsubmit="return confirm('このIPの許可を取り消しますか?')">
<input type="hidden" name="csrf" value="{app.csrf}">
<button type="submit" class="sub">削除</button></form></td></tr>""")
            error = params.get("error", "")
            error_note = (f"<div class='card'>{esc(error)}</div>" if error else "")
            current_port = store.get_setting("port", str(DEFAULT_PORT))
            content = f"""
{error_note}
<div class="card"><h3 style="margin-top:0">ポート番号</h3>
<form method="post" action="/settings/port">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>ポート <input name="port" type="number" min="1024" max="65535"
  value="{esc(current_port)}" size="8" required></label>
 <button type="submit" class="sub">保存</button>
 <span class="small">変更はアプリの再起動後に有効になります(既定 {DEFAULT_PORT})。</span>
</form></div>
<div class="card"><h3 style="margin-top:0">アクセス許可IP</h3>
<p class="small">既定では、このPC(127.0.0.1)以外からのアクセスはすべて遮断されます。
別のPCやスマホから開きたい場合だけ、その端末のIPアドレスをここに追加してください。
CIDR表記(例: 192.168.1.0/24)も使えます。追加・削除のうち、外部IPの追加は
アプリの再起動後に有効になります(削除は即時有効)。
許可したIPからは認証なしで開けるようになるため、信頼できる端末だけを登録してください。</p>
<form method="post" action="/access/add">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>IPアドレス <input name="network" placeholder="例: 192.168.1.10" size="24" required></label>
 <label>メモ <input name="note" placeholder="例: ノートPC" size="24"></label>
 <button type="submit">追加</button>
</form></div>
<table><tr><th>許可IP / ネットワーク</th><th>メモ</th><th>追加日</th><th>操作</th></tr>
{''.join(rows) if rows else '<tr><td colspan="4">許可IPはありません(このPCからのみ開けます)。</td></tr>'}
</table>"""
            self.send_html(self.page("アクセス許可IP", content))

        def download_attachment(self, message_id: int, index: int):
            locations = [loc for loc in store.message_locations(message_id) if loc["present"]]
            result = None
            for loc in locations:
                try:
                    result = read_original_attachment(
                        json.loads(loc["locator_json"]), index)
                except SourceError:
                    result = None
                if result:
                    break
            if not result:
                self.send_html(self.page(
                    "添付なし",
                    "<div class='card'>原本から添付を取り出せませんでした。"
                    "再スキャンして場所を更新してください。</div>"), 404)
                return
            name, content_type, data = result
            content_type, disposition = attachment_disposition(
                name, content_type)
            self.send_response(200)
            self.send_header("Content-Type", content_type)
            self.send_header(
                "Content-Disposition",
                f"{disposition}; filename*=UTF-8''"
                + urllib.parse.quote(name))
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def download_raw(self, message_id: int):
            locations = [loc for loc in store.message_locations(message_id) if loc["present"]]
            raw = None
            for loc in locations:
                raw = read_original_raw(json.loads(loc["locator_json"]))
                if raw:
                    break
            if not raw:
                self.send_html(self.page(
                    "原本なし", "<div class='card'>原本が見つかりません。</div>"), 404)
                return
            self.send_response(200)
            self.send_header("Content-Type", "message/rfc822")
            self.send_header("Content-Disposition",
                             f"attachment; filename=message-{message_id}.eml")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

        # -- POST -----------------------------------------------------------
        def do_POST(self):
            if not self.guard_access():
                return
            multi = self.read_form_multi()
            form = {k: v[0] for k, v in multi.items()}
            if not self.check_csrf(form):
                self.send_html(self.page("エラー", "<div class='card'>不正なリクエストです。</div>"), 403)
                return
            path = urllib.parse.urlparse(self.path).path
            if path == "/scan":
                if not app.start_scan(int(form.get("source_id") or 0),
                                      quick=form.get("quick") == "1"):
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        "スキャンまたは最適化の実行中です。終わってから実行してください"))
                else:
                    self.redirect("/sources")
            elif path == "/maintenance/optimize":
                if not self.is_loopback_client():
                    self.send_html(self.page("エラー", "<div class='card'>この操作はこのPCからだけできます。</div>"), 403)
                    return
                if not app.start_maintenance():
                    if store.background_status()["running"]:
                        note = ("最適化はまだ実行できません。"
                                "インデックス再構築またはデータ移行の"
                                "完了後に押してください。")
                    else:
                        note = ("スキャンまたは最適化の実行中です。"
                                "終わってから実行してください")
                    self.redirect("/sources?msg=" +
                                  urllib.parse.quote(note))
                else:
                    self.redirect("/sources")
            elif path == "/sources/add":
                try:
                    store.add_source(form.get("name", ""), form.get("type", ""),
                                     form.get("path", "").strip(),
                                     form.get("exclude_dirs", ""))
                except ValueError:
                    pass
                self.redirect("/sources")
            elif re.fullmatch(r"/sources/\d+/edit", path):
                try:
                    rewritten = store.update_source(
                        int(path.split("/")[2]), form.get("name", ""),
                        form.get("path", ""))
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        f"ソースを保存しました。原本参照 {fmt_num(rewritten)} 件を"
                        "新しいパスへ付け替えました"))
                except ValueError as exc:
                    self.redirect("/sources?msg=" + urllib.parse.quote(str(exc)))
            elif re.fullmatch(r"/sources/\d+/exclude", path):
                store.set_source_exclude_dirs(int(path.split("/")[2]),
                                              form.get("exclude_dirs", ""))
                self.redirect("/sources")
            elif re.fullmatch(r"/sources/\d+/delete", path):
                store.delete_source(int(path.split("/")[2]))
                self.redirect("/sources")
            elif re.fullmatch(r"/case/\d+/update", path):
                case_id = int(path.split("/")[2])
                tags_value = format_tags(
                    multi.get("tag_check", []) + [form.get("tags_new", ""),
                                                  form.get("tags", "")])
                store.update_case(case_id, form.get("status", ""),
                                  form.get("priority", ""), form.get("due_date", ""),
                                  form.get("memo", ""), tags_value)
                self.redirect(f"/case/{case_id}")
            elif path == "/settings/auto-quick-scan":
                try:
                    minutes = int(form.get("minutes") or 10)
                except ValueError:
                    minutes = 10
                minutes = min(max(minutes, 1), 1440)
                store.set_setting("auto_quick_scan",
                                  "1" if form.get("enabled") else "0")
                store.set_setting("auto_quick_scan_minutes", str(minutes))
                app.reset_auto_scan_timer()
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    f"定期クイックスキャンを"
                    f"{'有効' if form.get('enabled') else '無効'}にしました"
                    f" (間隔 {minutes} 分)"))
            elif path == "/messages/delete-missing":
                deleted, cases_deleted = store.delete_missing_messages()
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    f"原本のなくなったメール {fmt_num(deleted)} 通と、"
                    f"空になった案件 {fmt_num(cases_deleted)} 件を削除しました"))
            elif path == "/messages/delete-missing-folder":
                try:
                    source_id = int(form.get("source_id") or 0)
                except ValueError:
                    source_id = 0
                folder_path = form.get("folder_path", "")
                deleted, cases_deleted = store.delete_missing_in_folder(
                    source_id, folder_path)
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    f"{folder_path} の原本なしメール {fmt_num(deleted)} 通と、"
                    f"空になった案件 {fmt_num(cases_deleted)} 件を削除しました"))
            elif re.fullmatch(r"/message/\d+/delete-missing", path):
                deleted, case_id = store.delete_missing_message(
                    int(path.split("/")[2]))
                if deleted and case_id is not None:
                    self.redirect(f"/case/{case_id}")
                elif deleted:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "メールと、空になった案件を削除しました"))
                else:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "原本があるため削除しませんでした"))
            elif re.fullmatch(r"/cases/\d+/(priority|due)", path):
                case_id = int(path.split("/")[2])
                if path.endswith("/priority"):
                    ok = store.update_case_priority(
                        case_id, form.get("value", ""))
                else:
                    ok = store.update_case_due(
                        case_id, form.get("value", ""))
                if ok:
                    self.send_html("ok")
                else:
                    self.send_html("invalid", status=400)
            elif re.fullmatch(r"/cases/\d+/clear-new", path):
                store.clear_new_flag(int(path.split("/")[2]))
                self.send_html("ok")
            elif re.fullmatch(r"/cases/\d+/tags", path):
                case_id = int(path.split("/")[2])
                saved = store.update_case_tags(
                    case_id,
                    multi.get("tag", []) + [form.get("new_tags", "")])
                if saved is None:
                    self.send_html("not found", status=404)
                else:
                    data = json.dumps({"tags": saved},
                                      ensure_ascii=False).encode("utf-8")
                    self.send_response(200)
                    self.send_header(
                        "Content-Type", "application/json; charset=utf-8")
                    self.send_header("Content-Length", str(len(data)))
                    self.end_headers()
                    self.wfile.write(data)
            elif re.fullmatch(r"/cases/\d+/status", path):
                case_id = int(path.split("/")[2])
                store.bulk_update_status(
                    [case_id], form.get(f"row_status_{case_id}", ""))
                referer = self.headers.get("Referer", "")
                parsed_ref = urllib.parse.urlparse(referer)
                back = (parsed_ref.path
                        + (f"?{parsed_ref.query}" if parsed_ref.query else "")
                        if parsed_ref.path == "/" else "/")
                self.redirect(back)
            elif path == "/cases/bulk-status":
                case_ids = [int(v) for v in multi.get("case_id", [])
                            if v.isdigit()]
                changed = store.bulk_update_status(case_ids, form.get("status", ""))
                self.redirect("/?msg=" + urllib.parse.quote(
                    f"{fmt_num(changed)} 件のステータスを「{form.get('status', '')}」に変更しました"))
            elif path == "/cases/bulk-tags":
                case_ids = [int(v) for v in multi.get("case_id", [])
                            if v.isdigit()]
                tags_value = parse_tags([form.get("bulk_tag", ""),
                                         form.get("bulk_tags_new", "")])
                if not case_ids or not tags_value:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "案件にチェックを入れて、タグを選ぶか入力してください"))
                    return
                remove = form.get("tag_action") == "remove"
                changed = store.bulk_update_tags(case_ids, tags_value,
                                                 remove=remove)
                verb = "外しました" if remove else "付けました"
                self.redirect("/?msg=" + urllib.parse.quote(
                    f"{fmt_num(changed)} 件の案件でタグ"
                    f"「{format_tags(tags_value)}」を{verb}"))
            elif re.fullmatch(r"/case/\d+/split", path):
                case_id = int(path.split("/")[2])
                created = store.split_case(case_id)
                if created:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        f"{fmt_num(created)} 件の案件に分けました"))
                else:
                    self.redirect(f"/case/{case_id}")
            elif path == "/cases/merge":
                case_ids = [int(v) for v in multi.get("case_id", [])
                            if v.isdigit()]
                merged_id = store.merge_cases(case_ids)
                if merged_id is None:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "まとめる案件を2件以上チェックしてください"))
                else:
                    self.redirect(f"/case/{merged_id}")
            elif path == "/tags/top":
                chosen = (multi.get("top_tag", [])
                          + parse_tags(form.get("top_tag_select", ""))
                          + parse_tags(form.get("top_tags_new", "")))
                store.set_setting("top_tags", format_tags(
                    list(dict.fromkeys(chosen))))
                self.redirect("/tags?msg=" + urllib.parse.quote(
                    "トップページに表示するタグを保存しました"))
            elif path == "/tags/rules/add":
                try:
                    store.add_tag_rule_cond(
                        form.get("tag", ""), cond_from_form(form),
                        set_status=form.get("set_status", ""))
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        "自動タグ付けの条件を追加しました。"
                        "次回スキャンで新しいメールに適用されます"))
                except ValueError as exc:
                    self.redirect("/tags?msg=" + urllib.parse.quote(str(exc)))
            elif re.fullmatch(r"/tags/rules/\d+/delete", path):
                store.delete_tag_rule(int(path.split("/")[3]))
                self.redirect("/tags?msg=" + urllib.parse.quote(
                    "自動タグ付けの条件を削除しました"))
            elif path == "/tags/rules/apply":
                changed = store.apply_tag_rules_to_existing(
                    date_from=form.get("date_from", ""),
                    date_to=form.get("date_to", ""),
                    status=form.get("status", ""),
                    folder=form.get("folder", ""),
                    tags=multi.get("apply_tag", []))
                self.redirect("/tags?msg=" + urllib.parse.quote(
                    f"既存メールへ適用し、{fmt_num(changed)} 件の案件に"
                    "タグを付けました"))
            elif path == "/tags/remove-by-condition":
                try:
                    changed = store.remove_tags_by_condition(
                        cond_from_form(form),
                        tags=form.get("remove_tags", ""),
                        date_from=form.get("date_from", ""),
                        date_to=form.get("date_to", ""),
                        status=form.get("status", ""))
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        f"{fmt_num(changed)} 件の案件からタグを削除しました"))
                except ValueError as exc:
                    self.redirect("/tags?msg=" + urllib.parse.quote(str(exc)))
            elif path == "/cases/clear-new-by-condition/preview":
                cond = cond_from_form(form)
                try:
                    counts = store.count_new_flag_by_condition(
                        cond, date_from=form.get("date_from", ""),
                        date_to=form.get("date_to", ""),
                        status=form.get("status", ""))
                except ValueError as exc:
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        str(exc)))
                    return
                hidden = "".join(
                    f"<input type='hidden' name='{esc(name)}' "
                    f"value=\"{esc(value)}\">"
                    for name, value in form.items()
                    if name != "csrf")
                summary = esc(cond_summary(cond))
                if form.get("date_from") or form.get("date_to"):
                    summary += esc(
                        f" / メール日付 {form.get('date_from', '')}"
                        f" 〜 {form.get('date_to', '')}")
                if form.get("status"):
                    summary += esc(
                        f" / ステータス {form['status']}")
                content = f"""
<div class="card"><h3 style="margin-top:0">新着マークの一括削除の確認</h3>
<p>条件: {summary}</p>
<p>条件に合う案件は {fmt_num(counts['matched'])} 件で、
そのうち新着マークが付いているのは {fmt_num(counts['new_cases'])} 件です。</p>
<p class="small">実行すると、この {fmt_num(counts['new_cases'])} 件の
新着マークを消します。元に戻せません。</p>
<form method="post" action="/cases/clear-new-by-condition"
 onsubmit="return confirm('新着マークを一括削除します。元に戻せません。よろしいですか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 {hidden}
 <button type="submit" class="sub">新着マークを一括削除</button>
 <a href="/tags">やめる</a>
</form></div>"""
                self.send_html(self.page("新着マークの一括削除", content))
            elif path == "/cases/clear-new-by-condition":
                try:
                    changed = store.clear_new_flag_by_condition(
                        cond_from_form(form),
                        date_from=form.get("date_from", ""),
                        date_to=form.get("date_to", ""),
                        status=form.get("status", ""))
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        f"{fmt_num(changed)} 件の案件の"
                        "新着マークを削除しました"))
                except ValueError as exc:
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        str(exc)))
            elif path == "/cases/bulk-status-by-date":
                if not (form.get("date_from") or form.get("date_to")):
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "日付をどちらか一方は指定してください"))
                    return
                changed = store.bulk_update_status_by_date(
                    form.get("status", ""), form.get("date_from", ""),
                    form.get("date_to", ""), form.get("current_status", ""))
                self.redirect("/?msg=" + urllib.parse.quote(
                    f"日付条件で {fmt_num(changed)} 件のステータスを"
                    f"「{form.get('status', '')}」に変更しました"))
            elif path == "/settings/port":
                if not self.is_loopback_client():
                    self.send_html(self.page("エラー", "<div class='card'>この操作はこのPCからだけできます。</div>"), 403)
                    return
                try:
                    port_value = int(form.get("port", ""))
                except ValueError:
                    port_value = 0
                if 1024 <= port_value <= 65535:
                    store.set_setting("port", str(port_value))
                    self.redirect("/access?error=" + urllib.parse.quote(
                        f"ポートを {port_value} に保存しました。"
                        "再起動後に有効になります。"))
                else:
                    self.redirect("/access?error=" + urllib.parse.quote(
                        "ポートは1024〜65535で指定してください。"))
            elif path == "/settings/fold-quotes":
                store.set_setting(
                    "fold_quotes", "1" if form.get("fold_quotes") else "0")
                nxt = form.get("next", "/")
                self.redirect(nxt if re.fullmatch(r"/case/\d+", nxt) else "/")
            elif path == "/settings/columns":
                chosen = [c for c in multi.get("column", []) if c in LIST_COLUMNS]
                store.set_setting("columns", ",".join(chosen))
                self.redirect("/")
            elif path == "/settings/display":
                mode = form.get("title_mode", "latest")
                store.set_setting("title_mode",
                                  mode if mode in ("latest", "first")
                                  else "latest")
                store.set_setting(
                    "search_always",
                    "1" if form.get("search_always") else "0")
                custom = form.get("default_date_from", "").strip()
                if form.get("clear_default_date") or not re.fullmatch(
                        r"\d{4}-\d{2}-\d{2}", custom):
                    custom = ""
                store.set_setting("default_date_from", custom)
                self.redirect("/")
            elif path == "/settings/accent":
                custom = form.get("custom", "").strip()
                value = custom or form.get("picker", "") or form.get("preset", "")
                store.set_setting("accent_color", valid_accent(value))
                self.redirect("/")
            elif path == "/settings/case-view":
                chosen = [c for c in multi.get("header", []) if c in CASE_HEADERS]
                store.set_setting("case_headers", ",".join(chosen))
                order = form.get("date_order", "asc")
                store.set_setting("case_date_order",
                                  order if order in ("asc", "desc") else "asc")
                nxt = form.get("next", "/")
                self.redirect(nxt if re.fullmatch(r"/case/\d+", nxt) else "/")
            elif path == "/shutdown":
                if not self.is_loopback_client():
                    self.send_html(self.page("エラー", "<div class='card'>この操作はこのPCからだけできます。</div>"), 403)
                    return
                if not app.try_begin_shutdown():
                    self.send_html(self.page(
                        "終了できません",
                        f"<div class='card'>{MAINTENANCE_EXIT_MESSAGE}"
                        "</div>"))
                    return
                self.send_html(self.page(
                    "終了", "<div class='card'>Mail Case Manager を終了しました。"
                    "このタブは閉じてください。</div>"))
                if app.server is not None:
                    threading.Thread(target=app.server.shutdown, daemon=True).start()
            elif path == "/access/add":
                if not self.is_loopback_client():
                    self.send_html(self.page("エラー", "<div class='card'>この操作はこのPCからだけできます。</div>"), 403)
                    return
                try:
                    store.add_allowed_ip(form.get("network", ""),
                                         form.get("note", ""))
                    self.redirect("/access")
                except ValueError as exc:
                    self.redirect("/access?error=" + urllib.parse.quote(str(exc)))
            elif re.fullmatch(r"/access/\d+/delete", path):
                if not self.is_loopback_client():
                    self.send_html(self.page("エラー", "<div class='card'>この操作はこのPCからだけできます。</div>"), 403)
                    return
                store.delete_allowed_ip(int(path.split("/")[2]))
                self.redirect("/access")
            else:
                self.send_html(self.page("404", "<div class='card'>見つかりません。</div>"), 404)

    return Handler

# --------------------------------------------------------------------------
# Windows system tray icon (ctypes only; no extra packages)
# --------------------------------------------------------------------------

_tray_balloon = {"show": None, "pending": [], "shown_at": 0.0}
_tray_balloon_lock = threading.Lock()
# "set_ready" is registered by run_tray_icon; "ready" remembers a
# completion signal that arrived before the tray thread registered,
# so the icon never stays in the starting state by accident.
_tray_state = {"set_ready": None, "ready": False}
# Windows can swallow a second balloon sent right after the first
# one (the starting balloon), so the ready balloon waits until the
# starting one has had time to be seen.
TRAY_BALLOON_GAP_SECONDS = 5.0


def _show_tray_balloon_now(show, title: str, text: str) -> None:
    with _tray_balloon_lock:
        _tray_balloon["shown_at"] = time.monotonic()
    try:
        show(title, text)
    except Exception:
        pass


def tray_balloon(title: str, text: str,
                 wait_for_gap: bool = False) -> None:
    with _tray_balloon_lock:
        show = _tray_balloon.get("show")
        if show is None:
            # The tray thread has not registered yet; queue the
            # balloon instead of dropping it. run_tray_icon flushes
            # the queue as soon as it registers.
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


def _register_tray_balloon(show) -> list:
    """Register the balloon callback and return queued balloons."""
    with _tray_balloon_lock:
        _tray_balloon["show"] = show
        pending = _tray_balloon["pending"]
        _tray_balloon["pending"] = []
        return pending


def tray_set_ready() -> None:
    """Switch the tray icon/tooltip from starting to ready. No-op
    when there is no tray icon."""
    _tray_state["ready"] = True
    set_ready = _tray_state.get("set_ready")
    if set_ready is not None:
        try:
            set_ready()
        except Exception:
            pass


def run_tray_icon(url: str, on_exit,
                  initial_message: str | None = None) -> bool:
    """Show a tray icon with Open / Exit menu. Returns False if unavailable."""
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

    # Explicit prototypes: without them ctypes truncates 64-bit handles
    # and pointers to 32-bit ints, which made the menu text vanish.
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

    # System icons: IDI_APPLICATION when ready, IDI_EXCLAMATION while
    # starting, so the state is visible at a glance in the tray.
    IDI_APPLICATION, IDI_EXCLAMATION = 32512, 32515

    def load_icon(icon_id):
        return user32.LoadIconW(None, ctypes.cast(icon_id, wintypes.LPCWSTR))

    def set_ready():
        nid = state.get("nid")
        if nid is None or state.get("ready"):
            return
        state["ready"] = True
        nid.hIcon = load_icon(IDI_APPLICATION)
        nid.szTip = f"{APP_NAME} {VERSION} 起動済み"
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
        shell32.Shell_NotifyIconW(NIM_MODIFY, ctypes.byref(nid))

    def show_balloon(title: str, text: str):
        nid = state.get("nid")
        if nid is None:
            return
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP | NIF_INFO
        nid.szInfoTitle = title
        nid.szInfo = text
        nid.dwInfoFlags = 0x01  # NIIF_INFO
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
        with _tray_balloon_lock:
            if _tray_balloon.get("show") is show_balloon:
                _tray_balloon["show"] = None

    def wnd_proc(hwnd, msg, wparam, lparam):
        if msg == WM_TRAY:
            if lparam == NIN_BALLOONUSERCLICK:
                webbrowser.open(url)
            elif lparam == WM_LBUTTONDBLCLK:
                webbrowser.open(url)
            elif lparam == WM_LBUTTONUP:
                if copy_url_to_clipboard():
                    show_balloon(APP_NAME, f"URLをコピーしました: {url}")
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
                    show_balloon(APP_NAME, f"URLをコピーしました: {url}")
            elif wparam == ID_EXIT:
                cleanup()
                user32.PostQuitMessage(0)
                threading.Thread(target=on_exit, daemon=True).start()
            return 0
        if msg == WM_DESTROY:
            cleanup()
            user32.PostQuitMessage(0)
            return 0
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    proc = WNDPROC(wnd_proc)  # keep a reference alive
    hinstance = kernel32.GetModuleHandleW(None)
    wnd_class = WNDCLASS()
    wnd_class.lpfnWndProc = ctypes.cast(proc, ctypes.c_void_p)
    wnd_class.hInstance = hinstance
    wnd_class.lpszClassName = "MailCaseManagerTray"
    if not user32.RegisterClassW(ctypes.byref(wnd_class)):
        return False
    hwnd = user32.CreateWindowExW(
        0, "MailCaseManagerTray", APP_NAME, 0, 0, 0, 0, 0,
        None, None, hinstance, None)
    if not hwnd:
        return False
    state["hwnd"] = hwnd
    # An initial_message means the server is not ready yet; without
    # one the tray starts after startup, i.e. already ready. A ready
    # signal that arrived before this thread registered also counts.
    starting = initial_message is not None and not _tray_state["ready"]
    state["ready"] = not starting
    nid = NOTIFYICONDATA()
    nid.cbSize = ctypes.sizeof(NOTIFYICONDATA)
    nid.hWnd = hwnd
    nid.uID = 1
    nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
    nid.uCallbackMessage = WM_TRAY
    nid.hIcon = load_icon(IDI_EXCLAMATION if starting else IDI_APPLICATION)
    nid.szTip = (f"{APP_NAME} {VERSION} 起動中…" if starting
                 else f"{APP_NAME} {VERSION} 起動済み")
    state["nid"] = nid
    if not shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid)):
        return False
    log_timing("トレイ表示")
    pending = _register_tray_balloon(show_balloon)
    _tray_state["set_ready"] = set_ready
    if _tray_state["ready"]:
        set_ready()
    if pending:
        # Balloons queued before registration (for example the
        # ready notice) replace the initial message, which would
        # otherwise overwrite them with a stale starting notice.
        for title, text in pending:
            _show_tray_balloon_now(show_balloon, title, text)
    elif _tray_state["ready"] or initial_message is None:
        _show_tray_balloon_now(
            show_balloon, APP_NAME,
            f"起動しました。クリックで画面を開きます: {url}")
    else:
        _show_tray_balloon_now(show_balloon, APP_NAME, initial_message)
    msg = wintypes.MSG()
    while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
        user32.TranslateMessage(ctypes.byref(msg))
        user32.DispatchMessageW(ctypes.byref(msg))
    cleanup()
    return True


def serve(store: Store, port: int, open_browser: bool = False,
          use_tray: bool = True, tray_started: bool = False,
          on_ready=None) -> None:
    serve_started = time.monotonic()
    set_timing_log_path(store.data_dir / "app.log")
    app = App(store)
    _exit_guard["try_begin"] = app.try_begin_shutdown
    # Default-deny: listen on loopback only unless an external IP is
    # allow-listed; even then, non-listed IPs get 403 on every request.
    bind_host = "0.0.0.0" if store.has_external_allowed_ip() else "127.0.0.1"
    class QuietHTTPServer(ThreadingHTTPServer):
        daemon_threads = True

        def handle_error(self, request, client_address):
            # A browser navigating away mid-response is not an app error.
            exc = sys.exc_info()[1]
            if isinstance(exc, (ConnectionAbortedError, ConnectionResetError,
                                BrokenPipeError)):
                return
            super().handle_error(request, client_address)

    server = QuietHTTPServer((bind_host, port), make_handler(app))
    app.server = server
    app.start_auto_scan_thread()
    # Warm the first list page's aggregates while the user is
    # still reaching for the browser; see Store.start_prewarm.
    store.start_prewarm()
    url = f"http://127.0.0.1:{port}/"
    print(f"{APP_NAME} {VERSION}: {url} (Ctrl+C で終了)")
    if bind_host == "0.0.0.0":
        allowed = ", ".join(e["network"] for e in store.list_allowed_ips())
        print(f"許可IPのみアクセス可: {allowed}(それ以外は403)")
    else:
        print("このPCからのみアクセス可(許可IPを追加すると再起動後に有効)")
    print(f"データフォルダ: {store.data_dir}")
    if on_ready is not None:
        on_ready(server)
    if tray_started:
        tray_set_ready()
        tray_balloon(APP_NAME,
                     f"起動しました。クリックで画面を開きます: {url}",
                     wait_for_gap=True)
    elif use_tray and sys.platform == "win32":
        def tray_exit():
            if not app.try_begin_shutdown():
                tray_balloon(APP_NAME, MAINTENANCE_EXIT_MESSAGE)
                return
            server.shutdown()

        threading.Thread(target=run_tray_icon, args=(url, tray_exit),
                         daemon=True).start()
    if open_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    log_timing("サーバー起動完了", time.monotonic() - serve_started)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n終了しました。")
    finally:
        if _exit_guard.get("try_begin") == app.try_begin_shutdown:
            _exit_guard["try_begin"] = None
        server.server_close()
        # Leave a fresh aggregate snapshot for the next launch.
        store._save_agg_snapshot()
        store.checkpoint_wal()


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("--data-dir", default="",
                        help="データフォルダ (既定: スクリプト隣の data/)")
    sub = parser.add_subparsers(dest="command")
    serve_parser = sub.add_parser("serve", help="ローカルWeb画面を起動")
    serve_parser.add_argument("--port", type=int, default=None,
                              help="ポート番号(既定: 設定値または39187)")
    serve_parser.add_argument("--open-browser", action="store_true",
                              help="起動時にブラウザで画面を開く")
    serve_parser.add_argument("--no-browser", action="store_true",
                              help="(互換用。既定で開きません)")
    serve_parser.add_argument("--no-tray", action="store_true",
                              help="システムトレイアイコンを表示しない")
    scan_parser = sub.add_parser("scan", help="全ソースをスキャン")
    scan_parser.add_argument("--quick", action="store_true",
                             help="前回スキャン以降に更新されたファイルだけ")
    add_parser = sub.add_parser("add-source", help="メールソースを追加")
    add_parser.add_argument("--type", required=True, choices=list(SOURCE_TYPES))
    add_parser.add_argument("--path", required=True)
    add_parser.add_argument("--name", default="")
    sub.add_parser("list-sources", help="メールソース一覧")
    sub.add_parser("stats", help="件数を表示")
    allow_parser = sub.add_parser("allow-ip", help="アクセスを許可するIPを追加")
    allow_parser.add_argument("network", help="IPアドレスまたはCIDR (例: 192.168.1.10)")
    allow_parser.add_argument("--note", default="")
    sub.add_parser("list-allowed-ips", help="許可IP一覧")
    remove_parser = sub.add_parser("remove-allowed-ip", help="許可IPを削除")
    remove_parser.add_argument("id", type=int)
    args = parser.parse_args(argv)

    data_dir = Path(args.data_dir).expanduser() if args.data_dir else default_data_dir()
    command = args.command or "serve"
    if command == "serve":
        set_timing_log_path(data_dir / "app.log")
        log_timing("プロセス開始", detail=f"version {VERSION}")
    if command == "serve" and (sys.stdout is None or sys.stderr is None):
        # pythonw.exe (no console): send output to a log file instead.
        # This must happen before Store() so that a startup failure
        # (index rebuild, locked database, ...) lands in the log
        # instead of vanishing with the process.
        data_dir.mkdir(parents=True, exist_ok=True)
        log = open(data_dir / "app.log", "a", encoding="utf-8",
                   buffering=1)
        sys.stdout = sys.stderr = log
        print(f"{APP_NAME} {VERSION} を起動しています", flush=True)
    tray_started = False
    server_holder: dict = {}
    if command == "serve" and not getattr(args, "no_tray", False) \
            and sys.platform == "win32":
        # Show the tray icon and a starting message immediately,
        # before the database/index initialization below.
        early_port = getattr(args, "port", None) or DEFAULT_PORT
        db_path = data_dir / "mail_cases.sqlite3"
        if not getattr(args, "port", None) and db_path.exists():
            try:
                conn = sqlite3.connect(f"file:{db_path}?mode=ro",
                                       uri=True)
                row = conn.execute(
                    "SELECT value FROM settings WHERE key = 'port'"
                ).fetchone()
                conn.close()
                if row and 1024 <= int(row[0]) <= 65535:
                    early_port = int(row[0])
            except Exception:
                pass

        def early_exit():
            if not try_begin_shutdown():
                tray_balloon(APP_NAME, MAINTENANCE_EXIT_MESSAGE)
                return
            server = server_holder.get("server")
            if server is not None:
                server.shutdown()
            else:
                os._exit(0)

        threading.Thread(
            target=run_tray_icon,
            args=(f"http://127.0.0.1:{early_port}/", early_exit,
                  "起動中です。準備ができたらお知らせします。"),
            daemon=True).start()
        tray_started = True
    store_started = time.monotonic()
    try:
        store = Store(data_dir)
    except Exception:
        traceback.print_exc()
        tray_balloon(APP_NAME,
                     "起動に失敗しました。data/app.log を確認してください。")
        return 1
    if command == "serve":
        log_timing("Store初期化完了", time.monotonic() - store_started)
        port = getattr(args, "port", None)
        if not port:
            try:
                port = int(store.get_setting("port", str(DEFAULT_PORT)))
            except ValueError:
                port = DEFAULT_PORT
            if not (1024 <= port <= 65535):
                port = DEFAULT_PORT
        try:
            serve(store, port,
                  open_browser=getattr(args, "open_browser", False),
                  use_tray=not getattr(args, "no_tray", False),
                  tray_started=tray_started,
                  on_ready=lambda srv: server_holder.update(server=srv))
        except OSError as exc:
            if exc.errno in (98, 10048) or getattr(exc, "winerror", None) == 10048:
                ours = False
                try:
                    import urllib.request
                    with urllib.request.urlopen(
                            f"http://127.0.0.1:{port}/", timeout=2) as resp:
                        ours = APP_NAME.encode() in resp.read(65536)
                except Exception:
                    pass
                if ours:
                    message = (f"すでに起動しています: http://127.0.0.1:{port}/ "
                               "二重起動のため終了します。")
                else:
                    message = (f"ポート {port} は他のプログラムが使用中のため"
                               "起動できませんでした。")
                print(message, flush=True)
                tray_balloon(APP_NAME, message)
                # Give the balloon a moment to show before exiting.
                time.sleep(1.5)
                return 0
            traceback.print_exc()
            return 1
        except Exception:
            traceback.print_exc()
            return 1
    elif command == "scan":
        for result in store.scan_all(quick=args.quick):
            print(f"{result['source']}: 検出 {result['found']} / 新規 {result['new']} / "
                  f"既存 {result['updated']} / 見つからなくなった場所 "
                  f"{result['missing_locations']}")
            for error in result["errors"]:
                print(f"  エラー: {error}", file=sys.stderr)
    elif command == "add-source":
        source_id = store.add_source(args.name, args.type, args.path)
        print(f"追加しました (id={source_id})")
    elif command == "list-sources":
        for source in store.list_sources():
            print(f"{source.id}: {source.name} [{SOURCE_TYPES.get(source.type, source.type)}] "
                  f"{source.path}")
    elif command == "stats":
        for key, value in store.stats().items():
            print(f"{key}: {value}")
    elif command == "allow-ip":
        try:
            store.add_allowed_ip(args.network, args.note)
        except ValueError as exc:
            print(str(exc), file=sys.stderr)
            return 1
        print(f"許可しました: {args.network}(再起動後に有効)")
    elif command == "list-allowed-ips":
        entries = store.list_allowed_ips()
        if not entries:
            print("許可IPはありません(このPCからのみアクセス可)")
        for entry in entries:
            print(f"{entry['id']}: {entry['network']} {entry['note']}".rstrip())
    elif command == "remove-allowed-ip":
        store.delete_allowed_ip(args.id)
        print(f"削除しました (id={args.id})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
