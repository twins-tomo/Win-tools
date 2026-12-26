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
import codecs
import contextlib
import functools
import gzip
import hashlib
import html
import ipaddress
import json
import mimetypes
import os
import quopri
import re
import secrets
import shutil
import socket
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
VERSION = "0.9.34"
# Database schema version, recorded in PRAGMA user_version.
# Bump when a release changes the schema in a way older
# releases cannot safely read; a database newer than this is
# refused instead of being opened (and possibly mangled) by
# an older release.  Databases from before versioning report
# 0 and are treated as this baseline.
SCHEMA_VERSION = 6
# app.log rotation: a few MB each, a few generations, so the
# log cannot grow without bound on a long-lived install.
LOG_MAX_BYTES = 5 * 1024 * 1024
LOG_BACKUPS = 3
# Automatic annotation backups (see Store.backup_annotations).
# Annotations (memo/tag/status/due) are small even gzipped, so
# they are kept daily for two weeks.  There is no automatic
# full database copy: on a multi-GB mailbox that would need
# gigabytes of free space.  Copy the data folder by hand if
# a full backup is wanted.
ANNOTATION_BACKUP_KEEP = 14
ANNOTATION_BACKUP_INTERVAL = 24 * 3600
# Caps that used to be silent literals.  They are module-level so
# tests can shrink them, and every screen that can hit one says so
# instead of presenting a truncated set as the whole result.
TOP_SEARCH_LIMIT = 5000
CONDITION_BULK_LIMIT = 100000
# Rows per chunk in bulk writes.  One unbounded IN (...) list hit
# the SQLite variable limit (999 on older builds, which the
# Windows embeddable Python may still ship) and failed or partly
# applied; chunking also lets the store lock go between chunks.
BULK_CHUNK = 500
# Messages shown on a case page before the reader asks for more.
# A long thread used to re-read, re-verify, and embed every
# message (body and all headers) in one page.
CASE_MESSAGE_PAGE = 50
# Container files larger than this are not pre-counted for the
# scan progress total: counting meant reading a multi-GB mbox or
# .bmf once before the scan read it again.  The progress then
# shows the processed count without a percentage.
COUNT_PRESCAN_LIMIT = 64 * 1024 * 1024
# Bump when parse_raw_mail changes what it extracts, so a rescan
# re-parses mail whose raw bytes are unchanged instead of
# trusting the stored parse (see raw_content_hash).
PARSER_VERSION = 2
# Tag groups nest like bookmark folders.  Five levels keep the
# picker usable on a phone; a tag sits in at most one group.
TAG_GROUP_MAX_DEPTH = 5
TAG_GROUP_VALUE_PREFIX = "group:"
STATUSES = ["未対応", "対応中", "別対応中", "保留", "完了"]
PRIORITIES = ["高", "中", "低"]
# Status select background colors, changeable in the display
# settings (stored as status_colors JSON).  対応中 is a light
# blue, 保留 a light yellow, and 別対応中 a light green by
# default, so the three in-progress states read apart at a
# glance; the text color is derived from the background.
DEFAULT_STATUS_COLORS = {
    "未対応": "#ffd9d9",
    "対応中": "#d3e5ff",
    "別対応中": "#d6f0d8",
    "保留": "#ffe9b8",
    "完了": "#e0e0e0",
}


# CSS color names to hex, so a directly typed name (red,
# teal, ...) can be stored as #rrggbb like the picker value
# and the readable text color can be derived from it.
CSS_COLOR_HEX = {
    name: "#" + code.lower()
    for pair in (
        "aliceblue:f0f8ff antiquewhite:faebd7 aqua:00ffff "
        "aquamarine:7fffd4 azure:f0ffff beige:f5f5dc "
        "bisque:ffe4c4 black:000000 blanchedalmond:ffebcd "
        "blue:0000ff blueviolet:8a2be2 brown:a52a2a "
        "burlywood:deb887 cadetblue:5f9ea0 chartreuse:7fff00 "
        "chocolate:d2691e coral:ff7f50 cornflowerblue:6495ed "
        "cornsilk:fff8dc crimson:dc143c cyan:00ffff "
        "darkblue:00008b darkcyan:008b8b darkgoldenrod:b8860b "
        "darkgray:a9a9a9 darkgreen:006400 darkgrey:a9a9a9 "
        "darkkhaki:bdb76b darkmagenta:8b008b "
        "darkolivegreen:556b2f darkorange:ff8c00 "
        "darkorchid:9932cc darkred:8b0000 darksalmon:e9967a "
        "darkseagreen:8fbc8f darkslateblue:483d8b "
        "darkslategray:2f4f4f darkslategrey:2f4f4f "
        "darkturquoise:00ced1 darkviolet:9400d3 deeppink:ff1493 "
        "deepskyblue:00bfff dimgray:696969 dimgrey:696969 "
        "dodgerblue:1e90ff firebrick:b22222 floralwhite:fffaf0 "
        "forestgreen:228b22 fuchsia:ff00ff gainsboro:dcdcdc "
        "ghostwhite:f8f8ff gold:ffd700 goldenrod:daa520 "
        "gray:808080 green:008000 greenyellow:adff2f "
        "grey:808080 honeydew:f0fff0 hotpink:ff69b4 "
        "indianred:cd5c5c indigo:4b0082 ivory:fffff0 "
        "khaki:f0e68c lavender:e6e6fa lavenderblush:fff0f5 "
        "lawngreen:7cfc00 lemonchiffon:fffacd lightblue:add8e6 "
        "lightcoral:f08080 lightcyan:e0ffff "
        "lightgoldenrodyellow:fafad2 lightgray:d3d3d3 "
        "lightgreen:90ee90 lightgrey:d3d3d3 lightpink:ffb6c1 "
        "lightsalmon:ffa07a lightseagreen:20b2aa "
        "lightskyblue:87cefa lightslategray:778899 "
        "lightslategrey:778899 lightsteelblue:b0c4de "
        "lightyellow:ffffe0 lime:00ff00 limegreen:32cd32 "
        "linen:faf0e6 magenta:ff00ff maroon:800000 "
        "mediumaquamarine:66cdaa mediumblue:0000cd "
        "mediumorchid:ba55d3 mediumpurple:9370db "
        "mediumseagreen:3cb371 mediumslateblue:7b68ee "
        "mediumspringgreen:00fa9a mediumturquoise:48d1cc "
        "mediumvioletred:c71585 midnightblue:191970 "
        "mintcream:f5fffa mistyrose:ffe4e1 moccasin:ffe4b5 "
        "navajowhite:ffdead navy:000080 oldlace:fdf5e6 "
        "olive:808000 olivedrab:6b8e23 orange:ffa500 "
        "orangered:ff4500 orchid:da70d6 palegoldenrod:eee8aa "
        "palegreen:98fb98 paleturquoise:afeeee "
        "palevioletred:db7093 papayawhip:ffefd5 "
        "peachpuff:ffdab9 peru:cd853f pink:ffc0cb plum:dda0dd "
        "powderblue:b0e0e6 purple:800080 rebeccapurple:663399 "
        "red:ff0000 rosybrown:bc8f8f royalblue:4169e1 "
        "saddlebrown:8b4513 salmon:fa8072 sandybrown:f4a460 "
        "seagreen:2e8b57 seashell:fff5ee sienna:a0522d "
        "silver:c0c0c0 skyblue:87ceeb slateblue:6a5acd "
        "slategray:708090 slategrey:708090 snow:fffafa "
        "springgreen:00ff7f steelblue:4682b4 tan:d2b48c "
        "teal:008080 thistle:d8bfd8 tomato:ff6347 "
        "turquoise:40e0d0 violet:ee82ee wheat:f5deb3 "
        "white:ffffff whitesmoke:f5f5f5 yellow:ffff00 "
        "yellowgreen:9acd32").split()
    for name, code in [pair.split(":")]}


def valid_status_color(value) -> str | None:
    """A color as stored #rrggbb, or None when unusable.

    Accepts the picker form, a short #rgb, an rgb() triple,
    and a CSS color name, so the background can be typed
    directly like the accent color instead of only picked.
    """
    text = str(value or "").strip().lower()
    if re.fullmatch(r"#[0-9a-f]{6}", text):
        return text
    if re.fullmatch(r"#[0-9a-f]{3}", text):
        return "#" + "".join(ch * 2 for ch in text[1:])
    match = re.fullmatch(
        r"rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,"
        r"\s*(\d{1,3})\s*\)", text)
    if match:
        parts = [int(part) for part in match.groups()]
        if all(part <= 255 for part in parts):
            return "#%02x%02x%02x" % tuple(parts)
        return None
    return CSS_COLOR_HEX.get(text)


def status_colors_from_setting(raw: str) -> dict:
    """Status background colors from the stored JSON, with
    defaults filling anything missing or invalid, so a
    hand-edited or older setting never breaks the page."""
    colors = dict(DEFAULT_STATUS_COLORS)
    try:
        stored = json.loads(raw or "{}")
    except ValueError:
        stored = {}
    if isinstance(stored, dict):
        for status in STATUSES:
            color = valid_status_color(stored.get(status))
            if color:
                colors[status] = color
    return colors


STATUS_LABEL_MAX_LENGTH = 30


def valid_status_label(value) -> str | None:
    """A display name for a status, or None when unusable:
    blank, overlong, or carrying control characters."""
    text = str(value or "").strip()
    if not text or len(text) > STATUS_LABEL_MAX_LENGTH:
        return None
    if any(ord(ch) < 0x20 or ord(ch) == 0x7f for ch in text):
        return None
    return text


def status_labels_from_setting(raw: str) -> dict:
    """Status display names from the stored JSON, keyed by the
    internal status value.  Only the shown name changes; the
    stored status, sort order, and colors keep using the
    internal values.  Missing, invalid, or duplicated names
    fall back to the default name for that status, so a
    hand-edited or older setting never breaks the page."""
    labels = {}
    try:
        stored = json.loads(raw or "{}")
    except ValueError:
        stored = {}
    if not isinstance(stored, dict):
        stored = {}
    used = set()
    for status in STATUSES:
        label = valid_status_label(stored.get(status)) or status
        if label in used:
            label = status
        labels[status] = label
        used.add(label)
    return labels


def status_label(status, labels: dict | None = None) -> str:
    """Display name of an internal status value.  Unknown
    values (legacy data) show as stored."""
    if labels and status in labels:
        return labels[status]
    return str(status or "")


def status_options_html(labels: dict, selected: str = "",
                        blank_label: str | None = None) -> str:
    """Options for a status select: the value stays the
    internal status, the text is the display name."""
    parts = []
    if blank_label is not None:
        parts.append(
            f"<option value=''"
            f"{' selected' if not selected else ''}>"
            f"{esc(blank_label)}</option>")
    for status in STATUSES:
        parts.append(
            f"<option value='{esc(status)}'"
            f"{' selected' if status == selected else ''}>"
            f"{esc(status_label(status, labels))}</option>")
    return "".join(parts)


def status_text_color(background: str) -> str:
    """Readable text color on a status background: dark on
    the light defaults, white if the user picks a dark one."""
    color = valid_status_color(background) or "#ffffff"
    red, green, blue = (int(color[i:i + 2], 16)
                        for i in (1, 3, 5))
    luminance = (0.299 * red + 0.587 * green
                 + 0.114 * blue) / 255
    return "#1c2430" if luminance > 0.6 else "#ffffff"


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


def rotate_log_file(path: Path) -> None:
    """Rotate app.log when it passes LOG_MAX_BYTES.

    Keeps LOG_BACKUPS generations (app.log.1 .. .N).  Best
    effort: on Windows a rename can fail while pythonw holds
    the file open as stdout, in which case the log simply
    keeps growing until the next start rotates it before
    opening.  Never raises."""
    try:
        if path.stat().st_size < LOG_MAX_BYTES:
            return
    except OSError:
        return
    try:
        oldest = path.with_name(path.name + f".{LOG_BACKUPS}")
        oldest.unlink(missing_ok=True)
        for index in range(LOG_BACKUPS - 1, 0, -1):
            src = path.with_name(path.name + f".{index}")
            if src.exists():
                src.replace(path.with_name(
                    path.name + f".{index + 1}"))
        path.replace(path.with_name(path.name + ".1"))
    except OSError:
        pass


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
            rotate_log_file(path)
            with open(path, "a", encoding="utf-8") as fh:
                fh.write(" ".join(parts) + "\n")
    except OSError:
        pass


def log_error(label: str, exc: BaseException) -> None:
    """Append an error with its traceback to data/app.log.

    Unhandled HTTP exceptions used to drop the connection with
    nothing recorded anywhere; the error page shows the reason
    and this keeps the detail for later diagnosis.  Never
    raises."""
    text = "".join(traceback.format_exception(
        type(exc), exc, exc.__traceback__))
    path = _timing_log_path
    if path is None:
        print(f"[error] {label}: {exc}", file=sys.stderr)
        return
    try:
        with _timing_lock:
            path.parent.mkdir(parents=True, exist_ok=True)
            rotate_log_file(path)
            with open(path, "a", encoding="utf-8") as fh:
                fh.write(f"[error] {datetime.now():%Y-%m-%d %H:%M:%S} "
                         f"{label}\n{text}")
    except OSError:
        pass


@dataclass
class _ScanTiming:
    """Stage totals for one scan run, for the [timing]
    breakdown line written when the scan ends.  A normal scan
    of a large mailbox takes tens of minutes and the slow-mail
    lines alone cannot say where it goes: file reading, the
    unchanged-mail check, re-parsing, or database writes."""

    count_seconds: float = 0.0
    counted: bool = False
    fetch_seconds: float = 0.0
    unchanged_seconds: float = 0.0
    parse_seconds: float = 0.0
    write_seconds: float = 0.0
    missing_seconds: float = 0.0
    missing_ran: bool = False
    finish_seconds: float = 0.0
    # Counted at the skip decision, so a mail that then
    # fails to write is included here but not in found;
    # the error count on the same line explains the gap.
    skipped: int = 0        # unchanged, re-parse skipped
    reparsed: int = 0
    not_eligible: int = 0   # of reparsed: no Message-ID / no raw
    found: int = 0
    errors: int = 0
    cancelled: bool = False
    failed: bool = False    # unexpected exception escaped


def log_scan_timing(source_name: str, quick: bool,
                    timing: _ScanTiming,
                    total_seconds: float) -> None:
    """One [timing] line with the scan stage breakdown.

    Written for every scan end -- completed, with errors,
    cancelled, or cut short by an unexpected exception -- so
    a missing line never has to be interpreted.  The stages
    are disjoint parts of the total; whatever is left
    (progress reporting, locator JSON, error rollback, ...)
    is shown as その他 instead of being silently dropped."""
    def stage(label, seconds, ran=True):
        return (f"{label} {seconds:.3f}秒" if ran
                else f"{label} 未実行")

    known = (timing.count_seconds + timing.fetch_seconds
             + timing.unchanged_seconds + timing.parse_seconds
             + timing.write_seconds + timing.missing_seconds
             + timing.finish_seconds)
    other = max(0.0, total_seconds - known)
    status = ("異常終了" if timing.failed else
              "中止" if timing.cancelled else
              "エラーあり" if timing.errors else "完了")
    kind = "クイック" if quick else "通常"
    detail = " ".join([
        f"ソース:{source_name}", status,
        f"検出 {timing.found}通", f"エラー {timing.errors}件",
        stage("件数確認", timing.count_seconds, timing.counted),
        stage("読み出し", timing.fetch_seconds),
        stage("未変更判定", timing.unchanged_seconds),
        stage("再解析", timing.parse_seconds),
        stage("DB書き込み", timing.write_seconds),
        stage("欠落判定", timing.missing_seconds,
              timing.missing_ran),
        stage("終了処理", timing.finish_seconds),
        stage("その他", other),
        f"省略 {timing.skipped}通",
        f"再解析 {timing.reparsed}通",
        f"(うち省略対象外 {timing.not_eligible}通)",
    ])
    log_timing(f"{kind}スキャン内訳", total_seconds, detail=detail)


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


# The CSS named colors.  Any alphabetic word used to be
# accepted, so a typo silently produced an invalid CSS color
# and the accent simply did not apply, with no sign why.
CSS_COLOR_NAMES = frozenset(
    "aliceblue antiquewhite aqua aquamarine azure beige bisque "
    "black blanchedalmond blue blueviolet brown burlywood "
    "cadetblue chartreuse chocolate coral cornflowerblue "
    "cornsilk crimson cyan darkblue darkcyan darkgoldenrod "
    "darkgray darkgreen darkgrey darkkhaki darkmagenta "
    "darkolivegreen darkorange darkorchid darkred darksalmon "
    "darkseagreen darkslateblue darkslategray darkslategrey "
    "darkturquoise darkviolet deeppink deepskyblue dimgray "
    "dimgrey dodgerblue firebrick floralwhite forestgreen "
    "fuchsia gainsboro ghostwhite gold goldenrod gray green "
    "greenyellow grey honeydew hotpink indianred indigo ivory "
    "khaki lavender lavenderblush lawngreen lemonchiffon "
    "lightblue lightcoral lightcyan lightgoldenrodyellow "
    "lightgray lightgreen lightgrey lightpink lightsalmon "
    "lightseagreen lightskyblue lightslategray lightslategrey "
    "lightsteelblue lightyellow lime limegreen linen magenta "
    "maroon mediumaquamarine mediumblue mediumorchid "
    "mediumpurple mediumseagreen mediumslateblue "
    "mediumspringgreen mediumturquoise mediumvioletred "
    "midnightblue mintcream mistyrose moccasin navajowhite "
    "navy oldlace olive olivedrab orange orangered orchid "
    "palegoldenrod palegreen paleturquoise palevioletred "
    "papayawhip peachpuff peru pink plum powderblue purple "
    "rebeccapurple red rosybrown royalblue saddlebrown salmon "
    "sandybrown seagreen seashell sienna silver skyblue "
    "slateblue slategray slategrey snow springgreen steelblue "
    "tan teal thistle tomato turquoise violet wheat white "
    "whitesmoke yellow yellowgreen".split())


def valid_accent(value: str) -> str:
    value = (value or "").strip()
    if re.fullmatch(r"#[0-9a-fA-F]{6}", value):
        return value.lower()
    if value.lower() in CSS_COLOR_NAMES:
        return value.lower()
    return DEFAULT_ACCENT


def accent_error(value: str) -> str:
    """Why a user-typed accent color is unusable, or ''."""
    value = (value or "").strip()
    if not value:
        return ""
    if re.fullmatch(r"#[0-9a-fA-F]{6}", value) \
            or value.lower() in CSS_COLOR_NAMES:
        return ""
    return ("色は #rrggbb 形式か、red や teal のような英語の"
            f"色名で指定してください: {value}")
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


def parse_tag_group_value(value) -> int:
    """Group id from a picker value like "group:3", else 0.

    Tag pickers that may also select a whole group encode the
    group this way in the same field a plain tag would use, so
    one field carries either choice and the two can never be
    submitted at once by the picker itself."""
    text = str(value or "")
    if text.startswith(TAG_GROUP_VALUE_PREFIX):
        digits = text[len(TAG_GROUP_VALUE_PREFIX):]
        if digits.isascii() and digits.isdigit():
            return int(digits)
    return 0


def parse_tag_selections(value) -> list[str]:
    """Tag search selections: plain tags and "group:<id>"
    values, from a comma-separated string or a list of
    such strings, de-duplicated in order.  A tag name can
    never contain a comma (parse_tags splits on it), so
    the comma form in a URL is unambiguous and old
    single-tag links keep working."""
    return parse_tags(value)


# Tag search combinations: the mode select carries both
# whether the combination must hold or must not, and
# whether the selections combine with AND or OR.  The
# legacy values "has" / "not" (single tag or group, and
# pinned-tag links) still parse, with tag_joiner saying
# how several selections combine.
TAG_SEARCH_MODES = {
    "has_and": ("has", "AND", "全て付いている"),
    "has_or": ("has", "OR", "どれか付いている"),
    "not_or": ("not", "OR", "どれも付いていない"),
    "not_and": ("not", "AND", "全ては付いていない"),
}


def parse_tag_search_mode(mode_value, joiner_value=""):
    """(tag_mode, tag_joiner, select_value) for a request."""
    mode_value = str(mode_value or "")
    if mode_value in TAG_SEARCH_MODES:
        mode, joiner, _label = TAG_SEARCH_MODES[mode_value]
        return mode, joiner, mode_value
    mode = "not" if mode_value == "not" else "has"
    joiner_text = str(joiner_value or "").upper()
    if joiner_text in ("AND", "OR"):
        joiner = joiner_text
    else:
        # Legacy single selection: "has" extends to all of
        # them, "not" to none of them.
        joiner = "OR" if mode == "not" else "AND"
    select = ("not_or" if mode == "not" and joiner == "OR"
              else "not_and" if mode == "not"
              else f"has_{joiner.lower()}")
    return mode, joiner, select


def tag_search_mode_options_html(selected: str) -> str:
    return "".join(
        f"<option value='{value}'"
        f"{' selected' if selected == value else ''}>"
        f"{label}</option>"
        for value, (_mode, _joiner, label)
        in TAG_SEARCH_MODES.items())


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


class ConflictError(ValueError):
    """An edit was based on a stale copy of the record.

    Carries the currently stored values so the page can show
    what it would have overwritten instead of silently
    discarding the other tab/device edit."""

    def __init__(self, message: str, current: dict | None = None):
        super().__init__(message)
        self.current = current or {}


class SchemaTooNewError(RuntimeError):
    """The database was written by a newer release."""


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


# Scoring every candidate decoding character by character in
# Python was the largest single cost of a rescan, where the
# declared charset is almost always right and the other
# candidates are scored only to be discarded.  A translate table
# maps each scored range to a marker character, so the counts
# run in C; the weights are the old loop's, unchanged.
def _decode_score_table() -> dict:
    table = {}
    for lo, hi, marker in ((0x3040, 0x30ff, "\x01"), (0x4e00, 0x9fff, "\x01"),
                           (0xff01, 0xff60, "\x02"), (0xff61, 0xff9f, "\x04"),
                           (0xe000, 0xf8ff, "\x05")):
        for code in range(lo, hi + 1):
            table[code] = marker
    table[0xfffd] = "\x03"
    for code in range(0x20):
        if chr(code) not in "\n\r\t":
            table[code] = "\x03"
    return table


_DECODE_SCORE_TABLE = _decode_score_table()


def _decode_score_and_bad(text: str) -> tuple[int, int]:
    """Plausibility score and count of clearly broken characters.

    Broken means replacement characters, private-use characters
    and stray control characters: the marks of a decoding that
    did not really fit the bytes.  Halfwidth kana are penalised
    in the score but not counted broken, because real cp932
    mail can contain them."""
    marked = text.translate(_DECODE_SCORE_TABLE)
    # Markers are control characters that the table itself
    # remaps, so no original character can be miscounted.
    score = (3 * marked.count("\x01") + marked.count("\x02")
             - 10 * marked.count("\x03")
             - 3 * (marked.count("\x04") + marked.count("\x05")))
    return score, marked.count("\x03") + marked.count("\x05")


def _decode_score(text: str) -> int:
    return _decode_score_and_bad(text)[0]


# Senders that declare gb2312 very often write GBK (the Windows
# code page 936 superset) in reality, and browsers and mailers
# read the gb2312 label as GBK for that reason.  Decoding such
# mail strictly as GB2312 breaks exactly the characters GB2312
# lacks, which for Japanese text is many common kanji.  GB18030
# is a superset of GBK as well, so it is added as a candidate
# whenever a GB-family charset is declared.  The values are the
# Python codec for the declared label itself; some labels
# (gb-2312, x-gbk) are not Python codec names at all.
_GB_CHARSETS = {
    "gb2312": "gb2312",
    "gb-2312": "gb2312",
    "gb-2312-80": "gb2312",
    "iso-ir-58": "gb2312",
    "chinese": "gb2312",
    "csiso58gb231280": "gb2312",
    "euc-cn": "gb2312",
    "gbk": "gbk",
    "x-gbk": "gbk",
    "gb18030": "gb18030",
}


def _gb18030_error(error):
    # A lone 0x80 byte is the euro sign in GBK as written by
    # Windows, but Python's gbk/gb18030 codecs reject it.
    # Trail bytes of a two-byte sequence can also be 0x80; those
    # decode normally and never reach this handler.
    if (isinstance(error, UnicodeDecodeError)
            and error.object[error.start:error.start + 1] == b"\x80"):
        return "€", error.start + 1
    return "\ufffd", max(error.end, error.start + 1)


codecs.register_error("mcm-gb18030", _gb18030_error)


def _try_decode(data: bytes, enc: str) -> str:
    if enc == "gb18030":
        return data.decode(enc, "mcm-gb18030")
    try:
        return data.decode(enc)
    except UnicodeDecodeError:
        return data.decode(enc, "replace")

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
    # Pure ASCII decodes identically under every plausible
    # Japanese encoding, so scoring the candidates only burned
    # time (an English body cost as much as a Japanese one).
    # A declared charset outside that family (utf-16 and the
    # like) still goes through the candidate scoring below.
    declared = (charset or "").strip().strip("\"'").lower() \
        .replace("_", "-")
    gb_declared = _GB_CHARSETS.get(declared)
    if data.isascii() and (gb_declared or declared in (
            "", "utf-8", "us-ascii", "ascii", "iso-2022-jp",
            "cp932", "shift-jis", "shift jis", "sjis", "euc-jp",
            "iso-8859-1", "windows-1252")):
        return data.decode("ascii")
    candidates = []
    encodings = [gb_declared or charset]
    if gb_declared and gb_declared != "gb18030":
        # The corrected reading of a GB-family label (see
        # _GB_CHARSETS); it competes in the scoring below, with
        # one guard against stealing mail whose label is simply
        # wrong and whose body is really cp932 or utf-8.
        encodings.append("gb18030")
    encodings += ["utf-8", "cp932", "euc-jp"]
    for enc in encodings:
        if enc and enc.lower() not in [c.lower() for c in candidates]:
            candidates.append(enc)
    # iso-2022-jp without escape sequences is ASCII plus
    # halfwidth kana; real ISO-2022-JP mail took the escape
    # branch above, so it is not a candidate here unless it is
    # the declared charset (then it is already first).
    # Scoring every candidate over a whole body is wasted work;
    # head/middle/tail windows decide the encoding just as well
    # (a long ASCII greeting cannot hide the Japanese behind
    # it), and only the winner is decoded in full.
    if len(data) <= 16384:
        sample = data
    else:
        middle = len(data) // 2
        sample = (data[:4096] + b"\n" + data[middle:middle + 4096]
                  + b"\n" + data[-4096:])
    # Each result is (score, sample text, encoding, broken count).
    results = []
    for index, enc in enumerate(candidates):
        try:
            # A sample cut mid-character fails strict decoding;
            # _try_decode retries leniently for scoring only.
            text = _try_decode(sample, enc)
        except LookupError:
            continue
        # Small bonus for the declared charset and earlier candidates
        # so ties keep the declared interpretation.
        score, bad = _decode_score_and_bad(text)
        score += (6 if index == 0 and charset else 0) - index
        results.append((score, text, enc, bad))
    if gb_declared and results:
        # GB18030 also decodes cp932 and utf-8 bytes into
        # plausible-looking kanji, often scoring above the true
        # reading, so as a plain candidate it would break the
        # rescue of mail whose gb2312 label is simply wrong.
        # When the declared GB reading is broken but a Japanese
        # candidate reads the sample cleanly and plausibly, that
        # candidate is the true encoding and GB18030 is dropped.
        # Real GBK mail does not read cleanly as any of them:
        # the extension characters that break GB2312 also break
        # or garble the Japanese decodings.  The broken-count
        # allowance covers sample cuts and a few private-use
        # characters in otherwise clean text.
        allowance = 2 if sample is data else 6
        gb_result = next((r for r in results if r[2] == "gb18030"),
                         None)
        if gb_result is not None and results[0][3] > allowance:
            rescue = [r for r in results
                      if r[2] in ("utf-8", "cp932", "euc-jp")
                      and r[3] <= allowance and r[0] > 0
                      and r[0] * 4 >= gb_result[0]]
            if rescue:
                results = [r for r in results if r is not gb_result]
    best = None
    for result in results:
        if best is None or result[0] > best[0]:
            best = result
    if best is not None:
        if sample is data:
            return best[1]
        if gb_declared and best[2] == gb_declared != "gb18030":
            # The sample windows may contain no GBK extension
            # character even when the rest of the body does, and
            # then the declared reading wins on the sample while
            # still breaking characters elsewhere.  GB-declared
            # mail is rare, so compare the full decodings here.
            declared_text = _try_decode(data, best[2])
            gb_text = _try_decode(data, "gb18030")
            if (_decode_score_and_bad(gb_text)[1]
                    < _decode_score_and_bad(declared_text)[1]):
                return gb_text
            return declared_text
        return _try_decode(data, best[2])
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


def local_date_range_utc(date_from: str = "",
                         date_to: str = "") -> tuple[str, str]:
    """UTC ISO bounds for a local calendar-date range.

    Returns (from_iso, to_exclusive_iso), either '' when that
    end is open.  Every date filter (top list, advanced
    search, condition bulk, period bulk) uses these bounds, so
    one date means the same local day everywhere: a mail at
    00:30 Japan time on January 1 belongs to January 1, not to
    December 31 as a plain UTC-date comparison had it, and the
    top list no longer adds a day of slack on both ends.
    Stored date_iso / last_message_at values are UTC ISO
    strings, so string comparison against the bounds is time
    comparison.  Raises ValueError on an unparseable date."""
    start = end = ""
    if date_from:
        day = date.fromisoformat(date_from)
        start = datetime(day.year, day.month, day.day).astimezone() \
            .astimezone(timezone.utc).isoformat(timespec="seconds")
    if date_to:
        day = date.fromisoformat(date_to) + timedelta(days=1)
        end = datetime(day.year, day.month, day.day).astimezone() \
            .astimezone(timezone.utc).isoformat(timespec="seconds")
    return start, end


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


@functools.lru_cache(maxsize=2048)
def _decode_headers_cached(value) -> tuple:
    try:
        if isinstance(value, (bytes, bytearray)):
            data = bytes(value)
            if data[:2] == b"Z1":
                data = zlib.decompress(data[2:])
            pairs = json.loads(data.decode("utf-8"))
        elif value:
            pairs = json.loads(value)
        else:
            return ()
    except (ValueError, TypeError, zlib.error, UnicodeDecodeError):
        return ()
    if not isinstance(pairs, list):
        return ()
    return tuple((str(p[0]), str(p[1])) for p in pairs
                 if isinstance(p, (list, tuple)) and len(p) == 2)


def decode_headers(value) -> list:
    """Header pairs from the stored form (compressed or legacy JSON).

    Cached: an arbitrary-header search decompresses and parses
    the headers of every message, and repeating the search (or
    opening the case afterwards) paid that again each time."""
    try:
        pairs = _decode_headers_cached(
            bytes(value) if isinstance(value, bytearray) else value)
    except TypeError:
        return []
    return [[name, text] for name, text in pairs]


def headers_broken(value) -> bool:
    """Whether a stored headers value cannot be decoded.

    Empty means legitimately absent; anything else that does
    not decode to a list of pairs is damage.  Callers must not
    overwrite a broken value with an empty header list (that
    made the damage permanent) and the case page says so
    instead of pretending the mail has no headers."""
    if value is None or value == "" or value == b"":
        return False
    try:
        if isinstance(value, (bytes, bytearray)):
            data = bytes(value)
            if data[:2] == b"Z1":
                data = zlib.decompress(data[2:])
            pairs = json.loads(data.decode("utf-8"))
        else:
            pairs = json.loads(value)
    except (ValueError, TypeError, zlib.error, UnicodeDecodeError):
        return True
    return not isinstance(pairs, list)


def parse_locator(value) -> tuple[dict, str]:
    """(locator dict, error) from a stored locator_json.

    A broken locator used to raise or be treated as an empty
    dict depending on the caller -- a 500 on the case page in
    one place, a silent overwrite in another.  Every caller
    now gets the reason and keeps the stored value as-is."""
    if isinstance(value, dict):
        return value, ""
    try:
        locator = json.loads(value or "{}")
    except (ValueError, TypeError) as exc:
        return {}, f"原本参照の記録が壊れています: {exc}"
    if not isinstance(locator, dict):
        return {}, "原本参照の記録が壊れています: 形式が不正です"
    return locator, ""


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
    return (f"{esc(label)}: {esc(format_date(at))}終了{error_note}<br>"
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
        # An RFC 2231 filename (filename*=gb2312''...) is decoded
        # by the email package strictly as declared, which breaks
        # GBK bytes the same way the body used to break.  The
        # parameter value still carries the raw bytes (one byte
        # per character), so decode GB-family names ourselves.
        for param, header in (("filename", "content-disposition"),
                              ("name", "content-type")):
            value = part.get_param(param, header=header)
            if value is None:
                continue
            if (isinstance(value, tuple) and len(value) == 3
                    and (value[0] or "").strip().lower()
                    .replace("_", "-") in _GB_CHARSETS):
                try:
                    raw = value[2].encode("latin-1")
                except UnicodeEncodeError:
                    break
                return clean_text(decode_bytes(raw, value[0]))
            break
        return decode_encoded_words(clean_text(part.get_filename()))
    except Exception:
        return ""


# A payload the size formula describes exactly: alphabet and
# whitespace, then at most two padding characters.  Anything
# else (invalid characters the decoder would skip, padding in
# the middle) falls back to decoding.
_BASE64_PAYLOAD_RE = re.compile(
    r"\A[A-Za-z0-9+/ \t\r\n\x0b\x0c]*={0,2}"
    r"[ \t\r\n\x0b\x0c]*\Z")
_QP_ESCAPE_RE = re.compile(r"=([0-9A-Fa-f]{2}|\r\n|\n|\r)")


def _attachment_size(part) -> int:
    """Decoded size of an attachment part, without decoding it.

    Only the size is stored, but get_payload(decode=True)
    materialized the whole attachment just to measure it.
    The common transfer encodings have an exact size formula
    that needs no copy of the payload; any payload the formula
    does not describe falls back to decoding, so the stored
    size is the decoder's size either way."""
    payload = part.get_payload()
    if isinstance(payload, str):
        cte = (part.get("Content-Transfer-Encoding") or "") \
            .strip().lower()
        if cte == "base64" and _BASE64_PAYLOAD_RE.match(payload):
            whitespace = sum(payload.count(ch) for ch in
                             " \t\r\n\x0b\x0c")
            compact_length = len(payload) - whitespace
            if compact_length % 4 != 1:
                tail = payload.rstrip()
                padding = (2 if tail.endswith("==")
                           else 1 if tail.endswith("=") else 0)
                size = (compact_length // 4) * 3 - padding
                remainder = compact_length % 4
                if remainder == 2:
                    size += 1
                elif remainder == 3:
                    size += 2
                return max(size, 0)
        elif cte == "quoted-printable":
            # Each =XX becomes one byte; a soft line break
            # (= at end of line) becomes nothing.  Anything
            # else after = stays literal in quopri, as here.
            try:
                raw_length = len(payload.encode(
                    "ascii", "surrogateescape"))
            except UnicodeEncodeError:
                raw_length = None
            if raw_length is not None:
                escapes = _QP_ESCAPE_RE.subn("", payload)[1]
                soft_crlf = payload.count("=\r\n")
                return raw_length - 2 * escapes - soft_crlf
        elif cte in ("", "7bit", "8bit", "binary"):
            try:
                return len(payload.encode(
                    "ascii", "surrogateescape"))
            except UnicodeEncodeError:
                pass
    try:
        return len(part.get_payload(decode=True) or b"")
    except Exception:
        return 0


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
            parsed.attachments.append({
                "name": filename or "(名前なし)",
                "content_type": content_type,
                "size": _attachment_size(part),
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


def raw_content_hash(raw: bytes) -> str:
    """Hash of the original bytes, tagged with the parser version.

    A normal scan still reads every message in full; when the
    bytes hash to the value stored at the last parse, the parse
    result is necessarily the stored one, so the scan skips
    re-parsing (charset scoring, header decoding, attachment
    measuring, the upsert comparisons) and only re-checks the
    location.  Verification is not weakened for content: any
    byte change re-parses.  What changes is that a parser
    improvement alone does not refresh unchanged mail until
    PARSER_VERSION is bumped, which is why the version is part
    of the hash."""
    return hashlib.sha256(
        f"mcm-parse-v{PARSER_VERSION}\0".encode("ascii")
        + raw).hexdigest()


def _raw_message_id(raw: bytes) -> str:
    """Message-ID from the header block only, or ''.

    Used to find the stored record a raw hash may belong to
    without parsing the whole mail.  Anything this misses or
    reads differently from parse_raw_mail simply falls back to
    a full parse, because the skip also requires the stored
    raw hash to match."""
    head = raw[:65536]
    for separator in (b"\r\n\r\n", b"\n\n", b"\r\r"):
        end = head.find(separator)
        if end >= 0:
            head = head[:end]
            break
    unfolded = re.sub(rb"\r?\n[ \t]+", b" ", head)
    for line in unfolded.splitlines():
        name, colon, value = line.partition(b":")
        if colon and name.strip().lower() == b"message-id":
            text = value.decode("ascii", "replace")
            ids = extract_message_ids(
                decode_encoded_words(clean_text(text)))
            return ids[0] if ids else ""
    return ""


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


def _normalized_addresses(text: str) -> list[str]:
    """Sorted lower-case addresses from a formatted header.

    Copies of one mail in different stores can format the same
    recipients with different display names or order; the
    address list is what tells two mails apart."""
    addresses = sorted(addr.strip().lower()
                       for _name, addr in getaddresses([text or ""])
                       if addr.strip())
    if addresses:
        return addresses
    cleaned = (text or "").strip().lower()
    return [cleaned] if cleaned else []


def _attachment_signature(items) -> list[list]:
    """Sorted (name, size) pairs; order and content type can
    differ between stores for the same mail, name and size are
    what distinguish two mails that share subject and body."""
    signature = []
    for item in items or []:
        if isinstance(item, dict):
            try:
                size = int(item.get("size") or 0)
            except (TypeError, ValueError):
                size = 0
            signature.append([str(item.get("name", "")), size])
    return sorted(signature)


def legacy_content_hash(parsed: ParsedMail) -> str:
    """The pre-expansion content hash: subject, sender, date
    second, and the first 4000 body characters only.  Kept so
    records imported before the expansion can be recognised
    and migrated on rescan instead of duplicated."""
    basis = "\n".join([
        parsed.subject, parsed.sender, parsed.date_iso,
        parsed.body_text[:4000],
    ])
    return hashlib.sha256(basis.encode("utf-8", "replace")).hexdigest()


def identity_and_thread(parsed: ParsedMail) -> tuple[str, str, str]:
    """Return (identity_key, thread_key, content_hash).

    The hash covers the whole body, the To/Cc address lists,
    and attachment names and sizes, not just subject, sender,
    date, and the first 4000 body characters as before: two
    Message-ID-less mails that differ only in recipients, in
    an attachment, or past character 4000 used to collapse
    into one record.  Records stored under the old hash are
    migrated by _upsert_message when a rescan finds them."""
    basis = "\n".join([
        parsed.subject, parsed.sender, parsed.date_iso, parsed.body_text,
        json.dumps(_normalized_addresses(parsed.to), ensure_ascii=False),
        json.dumps(_normalized_addresses(parsed.cc), ensure_ascii=False),
        json.dumps(_attachment_signature(parsed.attachments),
                   ensure_ascii=False),
    ])
    content_hash = hashlib.sha256(
        basis.encode("utf-8", "replace")).hexdigest()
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


def parsed_matches_stored(parsed: ParsedMail, stored: dict) -> bool:
    """Whether a parsed mail is the stored record, comparing
    every field the expanded hash covers.  Used to tell a
    legacy-hash record of this very mail (migrate it) from a
    different mail that merely collided under the old hash
    (keep both)."""
    if (parsed.subject != (stored.get("subject") or "")
            or parsed.sender != (stored.get("sender") or "")
            or parsed.date_iso != (stored.get("date_iso") or "")
            or parsed.body_text != (stored.get("body_text") or "")):
        return False
    if stored.get("to_text") or stored.get("cc_text"):
        if (_normalized_addresses(parsed.to)
                != _normalized_addresses(stored.get("to_text") or "")
                or _normalized_addresses(parsed.cc)
                != _normalized_addresses(stored.get("cc_text") or "")):
            return False
    elif _normalized_addresses(parsed.recipients) \
            != _normalized_addresses(stored.get("recipients") or ""):
        return False
    try:
        stored_attachments = json.loads(
            stored.get("attachments_json") or "[]")
    except (ValueError, TypeError):
        return False
    return (_attachment_signature(parsed.attachments)
            == _attachment_signature(stored_attachments))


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


def _walk_onerror(errors: list[str]):
    """os.walk error callback recording unreadable directories.

    Without onerror, os.walk silently skips a subdirectory it
    cannot list (permission error, a drive hiccup), and every
    mail under it then looks deleted: the missing-original
    judgement would mark them present=0 and a later cleanup
    could delete their records.  Recording the error stops the
    judgement for that scan (see _scan_source_inner) and leaves
    the reason in the scan result.  A directory that cannot be
    listed is an error, not a warning: what is under it is
    unknown, so nothing under it may be judged missing."""
    def onerror(exc: OSError) -> None:
        where = exc.filename or ""
        errors.append(f"{where}: {exc}" if where else str(exc))
    return onerror


def _entry_newer_than(entry, since: float | None) -> bool:
    """_newer_than for a scandir entry.  On Windows the
    entry's stat data comes from the directory enumeration
    itself, so checking the mtime of every file in a
    260,000-message mailbox costs no extra file-system call
    per file; Path.stat() paid one each, twice per quick
    scan (counting, then scanning), and that was most of a
    one-minute quick scan that found nothing new."""
    if since is None:
        return True
    try:
        return entry.stat().st_mtime > since
    except OSError:
        return True


def _walk_entries(root: Path, errors: list[str]):
    """os.walk-shaped walk yielding scandir entries.

    Yields (directory, dirnames, file_entries) top-down in
    name order; pruning dirnames in place controls the
    descent, exactly as with os.walk, and an unreadable
    directory is recorded in errors the same way (see
    _walk_onerror).  Symlinked directories are listed in
    dirnames but not descended, also as os.walk does."""
    try:
        with os.scandir(root) as iterator:
            entries = sorted(iterator, key=lambda e: e.name)
    except OSError as exc:
        _walk_onerror(errors)(exc)
        return
    dirnames = []
    file_entries = []
    subdirs = {}
    for entry in entries:
        try:
            is_dir = entry.is_dir()
        except OSError:
            is_dir = False
        if is_dir:
            dirnames.append(entry.name)
            if not entry.is_symlink():
                subdirs[entry.name] = Path(entry.path)
        else:
            file_entries.append(entry)
    yield root, dirnames, file_entries
    for name in dirnames:
        subdir = subdirs.get(name)
        if subdir is not None:
            yield from _walk_entries(subdir, errors)


def _looks_like_mail(raw: bytes) -> bool:
    """Whether bytes are plausibly an RFC 822 message.

    A mail profile also holds files that are not mail at all
    (Thunderbird cache entries and profile files with no
    extension are the usual ones).  Treating those as unreadable
    mail stopped the missing-original judgement on every scan
    until the file was excluded or deleted, although no mail
    had gone unread.  Content whose first line is not a header
    field is clearly not mail and is reported as a warning
    instead.  Anything header-shaped stays on the error path
    when it cannot be read, so real mail is never waved
    through by this check."""
    # The first line decides: a header field line (or an mbox
    # From_ separator) is mail, whatever binary the body later
    # holds; anything else is not.  A UTF-8 BOM is skipped.
    first = raw[:1024].lstrip(b"\xef\xbb\xbf").splitlines()
    if not first:
        return False
    line = first[0]
    if line.startswith(b"From "):
        return True
    return re.match(rb"[!-9;-~]+:", line) is not None


def _warn_non_mail(warnings: list[str] | None, path) -> None:
    if warnings is not None:
        warnings.append(
            f"{path}: メールではないファイルのため飛ばしました")


def scan_sylpheed(source: Source, errors: list[str], since: float | None = None,
                  warnings: list[str] | None = None):
    root = Path(source.path).expanduser()
    if not root.is_dir():
        raise SourceError(f"Sylpheed のフォルダが見つかりません: {root}")
    for directory, dirnames, entries in _walk_entries(root, errors):
        dirnames[:] = [d for d in dirnames if not d.startswith(".sylpheed")]
        _prune_excluded(root, directory, dirnames, source)
        for entry in entries:
            name = entry.name
            if re.fullmatch(r"\d+", name) or name.lower().endswith(".eml"):
                path = Path(entry.path)
                if not _entry_newer_than(entry, since):
                    continue
                try:
                    raw = path.read_bytes()
                except OSError as exc:
                    errors.append(f"{path}: {exc}")
                    continue
                if not raw.strip():
                    # A numbered message file that is empty is
                    # not a deleted mail, it is an unreadable
                    # one; skipping it silently would let the
                    # missing judgement proceed as if the mail
                    # were gone.
                    errors.append(
                        f"{path}: 空のファイルのため"
                        "読み取れませんでした")
                    continue
                if not _looks_like_mail(raw):
                    _warn_non_mail(warnings, path)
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


def _iter_mbox(path: Path, errors: list[str],
               warnings: list[str] | None = None):
    """Yield (offset, raw_bytes) for each message in an mbox file."""
    try:
        data = path.read_bytes()
    except OSError as exc:
        errors.append(f"{path}: {exc}")
        return
    starts = [m.start() for m in _MBOX_FROM.finditer(data)]
    if not starts:
        # A single message without a From_ separator line.  An
        # empty file is an empty folder, which is normal.  A
        # non-empty file that is not mail-shaped at all (a
        # Thunderbird profile or cache file with no extension)
        # is a warning, not an error: no mail went unread, so
        # the missing-original judgement must not stop for it
        # on every scan.  The warning stays in the scan result.
        if not data.strip():
            return
        if _looks_like_mail(data):
            yield 0, data
        else:
            _warn_non_mail(warnings, path)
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
        if not raw.strip():
            errors.append(
                f"{path}: 空のメールが含まれているため"
                "読み取れませんでした")
            continue
        yield start, raw


def scan_thunderbird(source: Source, errors: list[str], since: float | None = None,
                     warnings: list[str] | None = None):
    root = Path(source.path).expanduser()
    if root.is_file():
        files = [(root, None)]
        base = root.parent
    elif root.is_dir():
        files = []
        base = root
        skip_ext = {".msf", ".dat", ".json", ".sqlite", ".mab", ".html",
                    ".css", ".js", ".ini", ".log", ".bak", ".tmp"}
        for directory, dirnames, entries in _walk_entries(
                root, errors):
            _prune_excluded(root, directory, dirnames, source)
            # Maildir: messages live in cur/ and new/ subfolders.
            if directory.name in ("cur", "new"):
                folder = _thunderbird_folder(base, directory.parent)
                for entry in entries:
                    path = Path(entry.path)
                    if not _entry_newer_than(entry, since):
                        continue
                    try:
                        raw = path.read_bytes()
                    except OSError as exc:
                        errors.append(f"{path}: {exc}")
                        continue
                    if not raw.strip():
                        errors.append(
                            f"{path}: 空のファイルのため"
                            "読み取れませんでした")
                        continue
                    if not _looks_like_mail(raw):
                        _warn_non_mail(warnings, path)
                        continue
                    yield FoundMessage(
                        folder_path=folder,
                        locator={"kind": "file", "path": str(path)},
                        raw=raw,
                    )
                dirnames[:] = []
                continue
            for entry in entries:
                path = Path(entry.path)
                if path.suffix.lower() in skip_ext:
                    continue
                if path.suffix == "" or path.suffix.lower() in (".mbox", ".mbx"):
                    files.append((path, entry))
    else:
        raise SourceError(f"Thunderbird のパスが見つかりません: {root}")
    for path, entry in files:
        newer = (_entry_newer_than(entry, since)
                 if entry is not None
                 else _newer_than(path, since))
        if not newer:
            continue
        folder = _thunderbird_folder(base, path)
        for offset, raw in _iter_mbox(path, errors, warnings):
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


def becky_segment_to_raw(segment: bytes, folder_dir: Path,
                         errors: list[str] | None = None) -> bytes:
    """Rebuild RFC 822 bytes from one .bmf message segment.

    A referenced attachment that cannot be read is reported in
    errors when a list is given (scanning passes one): importing
    the mail without its attachment and saying nothing would
    also let the missing-original judgement proceed on a scan
    that did not actually read everything."""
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
                except OSError as exc:
                    if errors is not None:
                        errors.append(
                            f"{attach}: 添付ファイルを読めません"
                            f"でした ({exc})")
            elif errors is not None:
                errors.append(
                    f"{folder_dir}: 添付参照 {rel} は #Attach の"
                    "外を指しているため読み取りませんでした")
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
        terminated = False
        cursor = pos
        while cursor < length:
            newline = data.find(b"\n", cursor)
            line_end = length if newline < 0 else newline + 1
            line = data[cursor:line_end].rstrip(b"\r\n")
            if in_header and line == b"":
                in_header = False
            elif not in_header and line == b".":
                end = line_end
                terminated = True
                break
            cursor = line_end
        else:
            end = length
        segment = data[start:end]
        if segment.strip():
            if terminated:
                yield start, segment
            else:
                # No dot terminator before EOF: the file is
                # truncated or corrupted.  Importing the partial
                # mail would overwrite the stored body with a
                # cut-off one, and skipping it silently would
                # let the missing judgement proceed.
                errors.append(
                    f"{path}: 終端のないメールが含まれているため"
                    "読み取れませんでした")
        pos = end


def scan_becky(source: Source, errors: list[str], since: float | None = None,
               warnings: list[str] | None = None):
    root = Path(source.path).expanduser()
    if not root.is_dir():
        raise SourceError(f"Becky! のデータフォルダが見つかりません: {root}")
    for directory, dirnames, entries in _walk_entries(root, errors):
        dirnames[:] = [d for d in dirnames if d.lower() not in _BECKY_SKIP_DIRS]
        _prune_excluded(root, directory, dirnames, source)
        for entry in entries:
            if not entry.name.lower().endswith(".bmf"):
                continue
            path = Path(entry.path)
            if not _entry_newer_than(entry, since):
                continue
            folder = _becky_folder(root, directory)
            for offset, segment in _iter_bmf(path, errors):
                if not _looks_like_mail(segment):
                    _warn_non_mail(warnings, path)
                    continue
                yield FoundMessage(
                    folder_path=folder,
                    locator={"kind": "becky", "path": str(path),
                             "offset": offset, "length": len(segment),
                             "folder_dir": str(directory)},
                    raw=becky_segment_to_raw(segment, directory, errors),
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


def scan_outlook(source: Source, errors: list[str], since: float | None = None,
                 warnings: list[str] | None = None):
    root = Path(source.path).expanduser()
    if root.is_file() and root.suffix.lower() in (".pst", ".ost"):
        if not _newer_than(root, since):
            return
        pst = _open_pst(root)
        try:
            root_folder = pst.get_root_folder()
            # One unreadable message (or a folder that stops
            # enumerating) is recorded as an error -- which
            # also stops the missing-original judgement -- and
            # the rest of the PST is still scanned.  It used
            # to abort the whole scan at that message.
            walker = _walk_pst_folder(
                root_folder, "",
                parse_exclude_dirs(source.exclude_dirs))
            while True:
                try:
                    folder_path, message = next(walker)
                except StopIteration:
                    break
                except Exception as exc:
                    errors.append(
                        f"{root}: フォルダの読み取りに失敗しました: {exc}")
                    break
                try:
                    parsed = _pst_message_to_parsed(message)
                except Exception as exc:
                    errors.append(
                        f"{root} ({folder_path or root.name}): "
                        f"メールを解析できませんでした: {exc}")
                    continue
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
        for directory, _dirnames, entries in _walk_entries(
                root, errors):
            _prune_excluded(root, directory, _dirnames, source)
            for entry in entries:
                path = Path(entry.path)
                if not _entry_newer_than(entry, since):
                    continue
                suffix = path.suffix.lower()
                if suffix == ".eml":
                    try:
                        raw = path.read_bytes()
                    except OSError as exc:
                        errors.append(f"{path}: {exc}")
                        continue
                    if not raw.strip():
                        errors.append(
                            f"{path}: 空のファイルのため"
                            "読み取れませんでした")
                        continue
                    if not _looks_like_mail(raw):
                        _warn_non_mail(warnings, path)
                        continue
                    yield FoundMessage(
                        folder_path=_rel_folder(root, directory),
                        locator={"kind": "file", "path": str(path)},
                        raw=raw,
                    )
                elif suffix == ".msg":
                    parsed = _parse_msg_file(path, errors, warnings)
                    if parsed is None:
                        # Recorded in errors, so the missing
                        # judgement stops; no placeholder case
                        # is created for an unparsed file.
                        continue
                    yield FoundMessage(
                        folder_path=_rel_folder(root, directory),
                        locator={"kind": "msg", "path": str(path)},
                        parsed=parsed,
                    )
        return
    raise SourceError(f"Outlook のパスが見つかりません: {root}")


def _parse_msg_file(path: Path, errors: list[str],
                    warnings: list[str] | None = None) -> ParsedMail | None:
    """Parsed .msg, or None with the reason in errors.

    A failure used to return a placeholder mail titled
    "(未解析: ...)", which became a real case with no sender
    or date and then counted as present, so the actual mail
    could later be judged missing.  Returning None keeps the
    error (and with it the stop on missing judgement) without
    inventing a case."""
    try:
        with open(path, "rb") as fh:
            magic = fh.read(8)
    except OSError as exc:
        errors.append(f"{path}: {exc}")
        return None
    if magic != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        # A .msg file is an OLE compound file; anything else
        # with that extension is not mail at all, so it is a
        # warning and does not stop the missing judgement.
        _warn_non_mail(warnings, path)
        return None
    try:
        import extract_msg  # type: ignore
    except ImportError:
        errors.append(
            f"{path}: .msg を読むには extract-msg が必要です "
            "(`pip install extract-msg`)")
        return None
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
        return None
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
            # Only matches starting before the carried tail are
            # counted now; the tail is recounted with the next
            # chunk so a separator straddling the boundary is
            # seen whole, without counting it twice.
            cutoff = max(0, len(data) - 128)
            count += sum(1 for match in _MBOX_FROM.finditer(data)
                         if match.start() < cutoff)
            tail = data[cutoff:]
    count += len(_MBOX_FROM.findall(tail))
    return count


_BMF_END = re.compile(rb"\n\.\r?\n")


def _count_bmf_messages(path: Path) -> int:
    count = 0
    tail = b""
    with open(path, "rb") as fh:
        while True:
            chunk = fh.read(8 * 1024 * 1024)
            if not chunk:
                break
            data = tail + chunk
            cutoff = max(0, len(data) - 4)
            count += sum(1 for match in _BMF_END.finditer(data)
                         if match.start() < cutoff)
            tail = data[cutoff:]
    count += len(_BMF_END.findall(tail))
    return count


def _container_bytes(paths) -> int:
    total = 0
    for path in paths:
        try:
            total += path.stat().st_size
        except OSError:
            pass
    return total


def count_source_messages(source: Source, since: float | None = None) -> int | None:
    """Best-effort total message count for progress display (None=unknown)."""
    root = Path(source.path).expanduser()
    # A directory that cannot be listed makes the total wrong;
    # report unknown instead of a confident undercount.  The
    # scan itself records the error and stops the missing
    # judgement.
    walk_errors: list[str] = []
    try:
        if source.type == "sylpheed":
            total = 0
            for directory, dirnames, entries in _walk_entries(
                    root, walk_errors):
                dirnames[:] = [d for d in dirnames
                               if not d.startswith(".sylpheed")]
                _prune_excluded(root, directory, dirnames, source)
                total += sum(1 for entry in entries
                             if (re.fullmatch(r"\d+", entry.name)
                                 or entry.name.lower().endswith(".eml"))
                             and _entry_newer_than(entry, since))
            return None if walk_errors else total
        if source.type == "thunderbird":
            if root.is_file():
                if not _newer_than(root, since):
                    return 0
                if _container_bytes([root]) > COUNT_PRESCAN_LIMIT:
                    return None
                return _count_mbox_messages(root)
            skip_ext = {".msf", ".dat", ".json", ".sqlite", ".mab", ".html",
                        ".css", ".js", ".ini", ".log", ".bak", ".tmp"}
            total = 0
            containers = []
            for directory, dirnames, entries in _walk_entries(
                    root, walk_errors):
                _prune_excluded(root, directory, dirnames, source)
                if directory.name in ("cur", "new"):
                    total += sum(1 for entry in entries
                                 if _entry_newer_than(entry, since))
                    dirnames[:] = []
                    continue
                for entry in entries:
                    path = Path(entry.path)
                    if path.suffix.lower() in skip_ext:
                        continue
                    if (path.suffix == "" or path.suffix.lower() in (".mbox", ".mbx")) \
                            and _entry_newer_than(entry, since):
                        containers.append(path)
            if walk_errors or _container_bytes(containers) \
                    > COUNT_PRESCAN_LIMIT:
                return None
            total += sum(_count_mbox_messages(path)
                         for path in containers)
            return total
        if source.type == "becky":
            containers = []
            for directory, dirnames, entries in _walk_entries(
                    root, walk_errors):
                dirnames[:] = [d for d in dirnames
                               if d.lower() not in _BECKY_SKIP_DIRS]
                _prune_excluded(root, directory, dirnames, source)
                for entry in entries:
                    if entry.name.lower().endswith(".bmf") \
                            and _entry_newer_than(entry, since):
                        containers.append(Path(entry.path))
            if walk_errors or _container_bytes(containers) \
                    > COUNT_PRESCAN_LIMIT:
                return None
            return sum(_count_bmf_messages(path)
                       for path in containers)
        if source.type == "outlook":
            if root.is_dir():
                total = 0
                for directory, dirnames, entries in _walk_entries(
                        root, walk_errors):
                    _prune_excluded(root, directory, dirnames, source)
                    total += sum(1 for entry in entries
                                 if entry.name.lower().endswith(
                                     (".eml", ".msg"))
                                 and _entry_newer_than(entry, since))
                return None if walk_errors else total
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
    except (OSError, KeyError, TypeError, ValueError):
        return None
    return None


def original_matches(stored: dict, parsed: ParsedMail) -> bool:
    """Whether a re-read original is the stored message.

    A locator can come to point at a different mail without any
    scan noticing: an mbox/.bmf offset shifts when earlier mail
    is expunged, Sylpheed reuses a freed file number, a PST
    identifier is recycled.  Showing that mail's body or
    attachment under this case's headers would be worse than
    showing the stored text, so callers verify before use and
    search the other locations for one that matches.

    Message-ID must agree exactly (present on one side only is
    a mismatch).  With a matching Message-ID the content must
    also agree -- same content hash, or the same body text
    (a copy whose subject encoding differed at scan time) --
    because different mail can reuse a Message-ID, which the
    scan itself keeps as separate records.  Without a
    Message-ID the content hash is the identity, as at scan
    time.  A mail edited in place therefore reports a mismatch
    until the next scan updates the record; that is the safe
    direction."""
    stored_mid = stored.get("message_id") or ""
    if stored_mid or parsed.message_id:
        if stored_mid != parsed.message_id:
            return False
    _identity, _thread, content_hash = identity_and_thread(parsed)
    stored_hash = stored.get("content_hash") or ""
    if stored_hash and content_hash == stored_hash:
        return True
    if stored_hash and legacy_content_hash(parsed) == stored_hash:
        # Stored before the hash covered recipients, attachments,
        # and the whole body.  The old hash alone cannot tell
        # this mail from a colliding one, so compare the fields
        # the new hash covers; a Message-ID mail still falls
        # back to the body comparison below, as a copy in
        # another store may format recipients differently.
        if parsed_matches_stored(parsed, stored):
            return True
        if not stored_mid:
            return False
    if stored_mid:
        return parsed.body_text == (stored.get("body_text") or "")
    if stored_hash:
        return False
    return (parsed.subject == (stored.get("subject") or "")
            and parsed.sender == (stored.get("sender") or "")
            and parsed.date_iso == (stored.get("date_iso") or "")
            and parsed.body_text == (stored.get("body_text") or ""))


def _pst_candidates(locator: dict, stored: dict | None):
    """Yield (parsed, message) PST entries that could be the
    stored mail: by recorded identifier, by the locator's
    Message-ID, or by the stored Message-ID (so a mail whose
    identifier changed is still found in the same PST)."""
    pst = _open_pst(Path(locator["path"]))
    try:
        target_id = locator.get("internet_message_id") or ""
        stored_id = (stored or {}).get("message_id") or ""
        target_identifier = locator.get("identifier")
        for _folder, message in _walk_pst_folder(
                pst.get_root_folder(), ""):
            try:
                parsed = _pst_message_to_parsed(message)
            except Exception:
                continue
            if (target_id and parsed.message_id == target_id) \
                    or (stored_id
                        and parsed.message_id == stored_id) \
                    or (target_identifier is not None and
                        getattr(message, "identifier", None)
                        == target_identifier):
                yield parsed, message
    finally:
        try:
            pst.close()
        except Exception:
            pass


def read_original_attachment(locator: dict, index: int,
                             stored: dict | None = None) -> tuple[str, str, bytes] | None:
    """Attachment bytes from one location, verified against the
    stored message when given: a location that now points at a
    different mail yields None, so the caller can try the next
    location instead of serving the wrong attachment."""
    if not isinstance(locator, dict):
        return None
    kind = locator.get("kind")
    if kind in ("file", "range", "becky"):
        raw = read_original_raw(locator)
        if not raw:
            return None
        if stored is not None and not original_matches(
                stored, parse_raw_mail(raw)):
            return None
        return attachment_bytes_from_raw(raw, index)
    if kind == "pst":
        with contextlib.closing(
                _pst_candidates(locator, stored)) as candidates:
            for parsed, message in candidates:
                if stored is not None and not original_matches(
                        stored, parsed):
                    continue
                if True:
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
    if kind == "msg":
        try:
            import extract_msg  # type: ignore
        except ImportError:
            return None
        if stored is not None:
            errors: list[str] = []
            parsed = _parse_msg_file(
                Path(locator.get("path", "")), errors)
            if parsed is None or errors \
                    or not original_matches(stored, parsed):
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



_WINDOWS_RESERVED_NAMES = frozenset(
    ["con", "prn", "aux", "nul"]
    + [f"com{i}" for i in range(1, 10)]
    + [f"lpt{i}" for i in range(1, 10)])


def sanitize_attachment_filename(name: str, fallback: str) -> str:
    """A file name safe to write on Windows and elsewhere.

    Attachment names come from the sender: path separators
    or a leading drive could otherwise write outside the
    chosen directory, and characters Windows forbids would
    fail the save.  Only the base name survives.
    """
    text = clean_text(name or "").replace("\\", "/")
    text = text.rsplit("/", 1)[-1]
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f\x7f]', "_", text)
    text = text.strip().rstrip(". ")
    if not text or text in (".", ".."):
        text = fallback
    stem, dot, suffix = text.rpartition(".")
    if dot and stem.lower() in _WINDOWS_RESERVED_NAMES:
        text = "_" + text
    elif not dot and text.lower() in _WINDOWS_RESERVED_NAMES:
        text = "_" + text
    return text


def unique_attachment_path(directory: Path, name: str) -> Path:
    """First free path for name, never overwriting.

    A same-named file already there (or saved earlier in
    the same batch) keeps its contents; the new one gets
    " (1)", " (2)", ... before the extension.
    """
    candidate = directory / name
    if not candidate.exists():
        return candidate
    stem, dot, suffix = name.rpartition(".")
    if dot and stem:
        base, ext = stem, "." + suffix
    else:
        base, ext = name, ""
    for number in range(1, 10000):
        candidate = directory / f"{base} ({number}){ext}"
        if not candidate.exists():
            return candidate
    raise ValueError(f"同名ファイルが多すぎます: {name}")


# One folder dialog at a time: a double click, or two tabs,
# must not stack dialogs on the PC screen.  The second request
# is refused with a message instead of opening another one.
_directory_dialog_lock = threading.Lock()


def choose_directory_dialog(initial_dir: str = "") -> str | None:
    """Open the OS folder picker on the PC running this app.

    Returns the chosen directory, or None when the user
    cancels.  Raises ValueError when no dialog can be shown
    (not Windows, a dialog already open, or the shell call
    failing), so the caller can say so instead of silently
    doing nothing.

    The browser cannot hand the server an absolute folder
    path, and the bundled embeddable Python has no tkinter,
    so on Windows the shell folder browser is called through
    ctypes, the same way the tray icon already talks to
    Win32.  The dialog therefore appears on this PC, not on
    the device showing the page; callers keep the operation
    loopback-only so an allowed device cannot pop a dialog
    (or write files) on the PC from elsewhere.
    """
    if sys.platform != "win32":
        raise ValueError(
            "この環境ではフォルダ選択ダイアログを開けません。"
            "保存先を直接入力してください")
    if not _directory_dialog_lock.acquire(blocking=False):
        raise ValueError(
            "保存先を選ぶダイアログがすでに開いています。"
            "そちらで選ぶか、キャンセルしてください")
    try:
        return _choose_directory_dialog_windows(initial_dir)
    finally:
        _directory_dialog_lock.release()


def _choose_directory_dialog_windows(initial_dir: str) -> str | None:
    import ctypes
    from ctypes import wintypes

    shell32 = ctypes.windll.shell32
    ole32 = ctypes.windll.ole32
    user32 = ctypes.windll.user32

    BIF_RETURNONLYFSDIRS = 0x0001
    BIF_NEWDIALOGSTYLE = 0x0040
    BFFM_INITIALIZED = 1
    BFFM_SETSELECTIONW = 0x0400 + 103
    RPC_E_CHANGED_MODE = -2147417850

    class BROWSEINFOW(ctypes.Structure):
        _fields_ = [
            ("hwndOwner", wintypes.HWND),
            ("pidlRoot", ctypes.c_void_p),
            ("pszDisplayName", wintypes.LPWSTR),
            ("lpszTitle", wintypes.LPCWSTR),
            ("ulFlags", wintypes.UINT),
            ("lpfn", ctypes.c_void_p),
            ("lParam", wintypes.LPARAM),
            ("iImage", ctypes.c_int),
        ]

    # Explicit prototypes: without them ctypes truncates
    # 64-bit handles and pointers to 32-bit ints.
    shell32.SHBrowseForFolderW.restype = ctypes.c_void_p
    shell32.SHBrowseForFolderW.argtypes = [ctypes.c_void_p]
    shell32.SHGetPathFromIDListW.restype = wintypes.BOOL
    shell32.SHGetPathFromIDListW.argtypes = [
        ctypes.c_void_p, wintypes.LPWSTR]
    ole32.OleInitialize.restype = ctypes.c_long
    ole32.OleInitialize.argtypes = [ctypes.c_void_p]
    ole32.OleUninitialize.argtypes = []
    ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]
    user32.GetForegroundWindow.restype = wintypes.HWND
    user32.GetForegroundWindow.argtypes = []
    user32.SendMessageW.restype = wintypes.LPARAM
    user32.SendMessageW.argtypes = [
        wintypes.HWND, wintypes.UINT,
        wintypes.WPARAM, wintypes.LPARAM]

    initial = str(initial_dir or "").strip()
    initial_buffer = None
    if initial and Path(initial).expanduser().is_dir():
        initial_buffer = ctypes.create_unicode_buffer(
            str(Path(initial).expanduser()))

    browse_callback_type = ctypes.WINFUNCTYPE(
        ctypes.c_int, wintypes.HWND, wintypes.UINT,
        wintypes.LPARAM, wintypes.LPARAM)

    def browse_callback(hwnd, message, _lparam, _data):
        if message == BFFM_INITIALIZED and initial_buffer is not None:
            user32.SendMessageW(
                hwnd, BFFM_SETSELECTIONW, 1,
                ctypes.cast(initial_buffer, ctypes.c_void_p).value)
        return 0

    # Kept referenced for the whole call: the shell invokes
    # it from its own modal loop on this thread.
    callback = browse_callback_type(browse_callback)
    display_name = ctypes.create_unicode_buffer(260)
    info = BROWSEINFOW()
    # Owning the dialog to the foreground window (the
    # browser the button was clicked in) keeps it in front
    # of that window instead of possibly behind it.
    info.hwndOwner = user32.GetForegroundWindow()
    info.pszDisplayName = ctypes.cast(
        display_name, wintypes.LPWSTR)
    info.lpszTitle = "添付ファイルの保存先を選んでください"
    # New dialog style gives the make-new-folder button;
    # only real file-system folders can be chosen.
    info.ulFlags = BIF_RETURNONLYFSDIRS | BIF_NEWDIALOGSTYLE
    info.lpfn = ctypes.cast(callback, ctypes.c_void_p).value

    # The shell folder browser, in its new dialog style,
    # wants OLE initialized on the calling thread.  A
    # handler thread normally has none; if it is already in
    # another apartment mode, proceed without balancing an
    # initialization we did not make.
    hr = ole32.OleInitialize(None)
    initialized = hr >= 0
    if not initialized and hr != RPC_E_CHANGED_MODE:
        raise ValueError(
            "フォルダ選択ダイアログを開けませんでした "
            f"(初期化エラー {hr})")
    try:
        pidl = shell32.SHBrowseForFolderW(ctypes.byref(info))
        if not pidl:
            return None  # cancelled
        try:
            # Long paths included: the classic MAX_PATH
            # buffer would cut a deep folder off.
            path_buffer = ctypes.create_unicode_buffer(32768)
            if not shell32.SHGetPathFromIDListW(
                    pidl, path_buffer):
                raise ValueError(
                    "選んだフォルダの場所を取得できませんでした")
            return path_buffer.value
        finally:
            ole32.CoTaskMemFree(pidl)
    finally:
        if initialized:
            ole32.OleUninitialize()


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
    label TEXT NOT NULL DEFAULT '',
    memo_markdown INTEGER NOT NULL DEFAULT 0,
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
    last_seen_at TEXT NOT NULL,
    raw_hash TEXT NOT NULL DEFAULT ''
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
         WHEN '別対応中' THEN 2 WHEN '保留' THEN 3 ELSE 4 END),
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
CREATE TABLE IF NOT EXISTS tag_groups (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL,
    parent_id INTEGER REFERENCES tag_groups(id)
);
CREATE TABLE IF NOT EXISTS tag_group_tags (
    tag TEXT PRIMARY KEY,
    group_id INTEGER NOT NULL REFERENCES tag_groups(id)
);
CREATE INDEX IF NOT EXISTS idx_tag_group_tags_group
    ON tag_group_tags(group_id);
CREATE TABLE IF NOT EXISTS tag_memos (
    tag TEXT PRIMARY KEY,
    memo TEXT NOT NULL DEFAULT '',
    markdown INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS tag_group_memos (
    group_id INTEGER PRIMARY KEY REFERENCES tag_groups(id),
    memo TEXT NOT NULL DEFAULT '',
    markdown INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL DEFAULT ''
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


def default_data_dir_info(script_dir: Path | None = None,
                          base_dir: Path | None = None) -> tuple[Path, str]:
    """(data folder, warning) for the default location.

    The folder beside the script is used when writable and a
    per-user folder otherwise.  That switch used to be
    silent: a permission change started the app on an empty
    database and the data looked deleted, and when the
    permission came back the other folder's data was ignored
    just as silently.  Both directions now produce a warning
    naming both folders; nothing is merged or moved."""
    if script_dir is None:
        script_dir = Path(__file__).resolve().parent
    candidate = script_dir / "data"
    base = (str(base_dir) if base_dir is not None
            else os.environ.get("LOCALAPPDATA") or str(Path.home()))
    fallback = Path(base) / "MailCaseManager"
    candidate_db = candidate / "mail_cases.sqlite3"
    fallback_db = fallback / "mail_cases.sqlite3"
    try:
        candidate.mkdir(parents=True, exist_ok=True)
        probe = candidate / ".write-test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
    except OSError:
        fallback.mkdir(parents=True, exist_ok=True)
        warning = ""
        if candidate_db.exists():
            warning = (
                f"データフォルダ {candidate} に書き込めないため、"
                f"別の場所 {fallback} のデータで起動しています。"
                "元のデータが消えたように見える場合は、"
                "フォルダの書き込み権限を確認してください。"
                "二つのデータは自動では統合されません。")
        elif fallback_db.exists():
            warning = (
                f"データフォルダ {candidate} に書き込めないため、"
                f"別の場所 {fallback} のデータで起動しています。")
        return fallback, warning
    warning = ""
    if fallback_db.exists() and candidate_db.exists():
        warning = (
            f"データが {candidate} と {fallback} の両方にあります。"
            f"現在は {candidate} を使っています。"
            "もう一方のデータは表示されません。"
            "自動では統合されませんので、必要な方を確認して"
            "ください。")
    elif fallback_db.exists() and not candidate_db.exists():
        warning = (
            f"以前のデータが {fallback} にありますが、現在は"
            f" {candidate} を使うため表示されません。"
            "必要な場合はアプリを終了してから、"
            "フォルダごと移してください。")
    return candidate, warning


def default_data_dir() -> Path:
    return default_data_dir_info()[0]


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


# --------------------------------------------------------------------------
# Regex safety
#
# Python's re engine backtracks, so a pattern like (a+)+$ against a
# long body that almost matches can occupy a thread for minutes or
# effectively forever, and nothing in the same thread can interrupt
# one re.search call on one row (signals only work on the main
# thread, and Windows has no SIGALRM).  A query deadline alone
# therefore cannot stop the worst case.  The combination used here:
#
# 1. Patterns with the classic catastrophic shapes (a quantified
#    group containing a variable-length repeat, a quantified
#    nullable or ambiguous-alternation group, adjacent overlapping
#    unbounded repeats, a quantified backreference) are refused up
#    front with an explanation, wherever a regex is accepted:
#    top search, advanced search, and auto-tag rules (including
#    rules saved before this check existed, which are reported and
#    skipped at scan time instead of hanging the scan).
# 2. A required literal substring is extracted conservatively from
#    the pattern.  Rows not containing it skip the regex entirely,
#    and when the literal is at least three characters the trigram
#    index narrows the candidates before any regex runs.
# 3. The whole query has a deadline, checked between rows (in the
#    REGEXP functions and the SQLite progress handler) and between
#    fields/rules for auto-tag matching.  It bounds the total work
#    of patterns that are merely slow on many rows; step 1 is what
#    keeps a single row from hanging.
# --------------------------------------------------------------------------

class RegexTimeoutError(ValueError):
    """A regex search exceeded its overall time limit."""


REGEX_QUERY_TIMEOUT = 120.0
_REGEX_MAX_PATTERN = 2000
_regex_deadline_local = threading.local()


@contextlib.contextmanager
def regex_deadline(seconds: float):
    """Bound regex work in this thread to `seconds` from now.

    Nested scopes keep the earliest deadline.  The timed_out flag
    lets callers tell a deadline abort (which SQLite reports only
    as a generic OperationalError) from a real database error."""
    previous = getattr(_regex_deadline_local, "deadline", None)
    deadline = time.monotonic() + seconds
    if previous is not None:
        deadline = min(previous, deadline)
    _regex_deadline_local.deadline = deadline
    _regex_deadline_local.timed_out = False
    _regex_deadline_local.seconds = seconds
    try:
        yield
    finally:
        _regex_deadline_local.deadline = previous


def regex_deadline_exceeded() -> bool:
    deadline = getattr(_regex_deadline_local, "deadline", None)
    if deadline is not None and time.monotonic() > deadline:
        _regex_deadline_local.timed_out = True
        return True
    return False


def regex_timeout_message() -> str:
    seconds = getattr(_regex_deadline_local, "seconds",
                      REGEX_QUERY_TIMEOUT)
    shown = int(seconds) if float(seconds).is_integer() else seconds
    return (f"正規表現検索が時間制限 ({shown}秒) を超えたため"
            "中断しました。条件を絞るか、正規表現を使わない"
            "部分一致検索を使ってください。")


def _regex_parse(pattern: str):
    try:
        from re import _parser as parser
    except ImportError:  # Python 3.10
        import sre_parse as parser  # type: ignore
    return list(parser.parse(pattern))


def _op_name(op) -> str:
    return getattr(op, "name", None) or str(op)


def _is_unbounded(max_count) -> bool:
    # The parser's MAXREPEAT sentinel is not an int count.
    return not isinstance(max_count, int) or max_count > 1000000


def _sub_sequences(op: str, arg):
    """Nested node sequences of one parse node."""
    if op in ("MAX_REPEAT", "MIN_REPEAT"):
        return [arg[2]]
    if op == "SUBPATTERN":
        return [arg[-1]]
    if op == "BRANCH":
        return list(arg[1])
    if op in ("ASSERT", "ASSERT_NOT"):
        return [arg[1]]
    if op == "GROUPREF_EXISTS":
        return [seq for seq in arg[1:] if isinstance(seq, list)]
    return []


def _walk_nodes(seq):
    for op, arg in seq:
        name = _op_name(op)
        yield name, arg
        for sub in _sub_sequences(name, arg):
            yield from _walk_nodes(sub)


def _seq_nullable(seq) -> bool:
    return all(_node_nullable(_op_name(op), arg) for op, arg in seq)


def _node_nullable(op: str, arg) -> bool:
    if op in ("MAX_REPEAT", "MIN_REPEAT"):
        return arg[0] == 0 or _seq_nullable(arg[2])
    if op == "SUBPATTERN":
        return _seq_nullable(arg[-1])
    if op == "BRANCH":
        return any(_seq_nullable(branch) for branch in arg[1])
    if op in ("ASSERT", "ASSERT_NOT", "AT"):
        return True
    return False


def _first_charset(seq):
    """Possible first characters of a sequence, or None when the
    set is broad/unknown (any, a category, a negated class...)."""
    chars: set[str] = set()
    for op, arg in seq:
        name = _op_name(op)
        if name in ("AT", "ASSERT", "ASSERT_NOT"):
            continue
        node_chars = _node_first_charset(name, arg)
        if node_chars is None:
            return None
        chars |= node_chars
        if not _node_nullable(name, arg):
            return chars
    return chars


def _node_first_charset(op: str, arg):
    if op == "LITERAL":
        return {chr(arg)}
    if op == "IN":
        chars = set()
        for sub_op, sub_arg in arg:
            sub_name = _op_name(sub_op)
            if sub_name == "LITERAL":
                chars.add(chr(sub_arg))
            elif sub_name == "RANGE":
                lo, hi = sub_arg[0], sub_arg[1]
                if hi - lo > 128:
                    return None
                chars.update(chr(c) for c in range(lo, hi + 1))
            else:  # NEGATE, CATEGORY, RANGE_UNI_IGNORE, ...
                return None
        return chars
    if op == "SUBPATTERN":
        return _first_charset(arg[-1])
    if op == "BRANCH":
        chars = set()
        for branch in arg[1]:
            branch_chars = _first_charset(branch)
            if branch_chars is None:
                return None
            chars |= branch_chars
        return chars
    if op in ("MAX_REPEAT", "MIN_REPEAT"):
        return _first_charset(arg[2])
    return None  # ANY, NOT_LITERAL, GROUPREF, CATEGORY, ...


def _charsets_overlap(first, second) -> bool:
    if first is None or second is None:
        return True
    return bool(first & second)


@functools.lru_cache(maxsize=256)
def regex_danger_reason(pattern: str) -> str:
    """Why this pattern can backtrack catastrophically, or ''.

    Only the classic shapes are refused; ordinary patterns
    (alternation, quantified groups without inner variable
    repeats, bounded repeats) pass."""
    if len(pattern) > _REGEX_MAX_PATTERN:
        return f"パターンが長すぎます ({_REGEX_MAX_PATTERN}文字まで)"
    try:
        tree = _regex_parse(pattern)
    except Exception:
        return ""  # re.compile reports the syntax error itself

    def check_sequence(seq) -> str:
        # Adjacent overlapping unbounded repeats: a*a*, .*.*,
        # \\w+\\w+ and the like partition the same text many ways.
        last_unbounded = None
        have_unbounded = False
        for op, arg in seq:
            name = _op_name(op)
            if name in ("AT", "ASSERT", "ASSERT_NOT"):
                continue
            if name in ("MAX_REPEAT", "MIN_REPEAT") \
                    and _is_unbounded(arg[1]):
                charset = _first_charset(arg[2])
                if have_unbounded and _charsets_overlap(
                        last_unbounded, charset):
                    return ("同じ文字に一致する無制限の繰り返しが"
                            "連続しています (例: .*.* や a*a*)")
                last_unbounded = charset
                have_unbounded = True
            elif not _node_nullable(name, arg):
                have_unbounded = False
        for op, arg in seq:
            name = _op_name(op)
            if name in ("MAX_REPEAT", "MIN_REPEAT"):
                _min, max_count, inner = arg
                if _is_unbounded(max_count) or max_count > 1:
                    reason = _quantified_group_reason(inner)
                    if reason:
                        return reason
            for sub in _sub_sequences(name, arg):
                reason = check_sequence(sub)
                if reason:
                    return reason
        return ""

    def _quantified_group_reason(inner) -> str:
        # A group repeated more than once whose body can match
        # the same text in several lengths partitions a long
        # near-miss exponentially: (a+)+, (\\w+\\s?)*, (a{2,3})+.
        for name, arg in _walk_nodes(inner):
            if name in ("MAX_REPEAT", "MIN_REPEAT"):
                inner_min, inner_max = arg[0], arg[1]
                if (_is_unbounded(inner_max)
                        or inner_max > max(inner_min, 1)):
                    return ("繰り返しの中に可変長の繰り返しが"
                            "あります (例: (a+)+)")
            elif name == "GROUPREF":
                return "繰り返しの中に後方参照があります"
            elif name == "BRANCH":
                branches = arg[1]
                if any(_seq_nullable(branch) for branch in branches):
                    return ("繰り返しの中の選択肢に空に一致する"
                            "ものがあります (例: (a|aa)+)")
                # One literal branch being a prefix of another
                # (a|ab)+ also partitions ambiguously.  The
                # parser usually factors such branches into a
                # nullable one, caught above; this covers the
                # shapes it leaves alone.  Branches that merely
                # share a first character, like (foo|bar|baz)+,
                # are deterministic and pass.
                literals = [_exact_literal_seq(branch)
                            for branch in branches]
                for i in range(len(literals)):
                    for j in range(len(literals)):
                        if i != j and literals[i] \
                                and literals[j] \
                                and literals[j].startswith(literals[i]):
                            return ("繰り返しの中の選択肢の一方が"
                                    "他方の先頭部分と一致します "
                                    "(例: (a|ab)+)")
        if _seq_nullable(inner):
            return ("繰り返しの対象が空に一致します "
                    "(例: (a?)+)")
        return ""

    return check_sequence(tree)


def validate_regex_pattern(pattern: str) -> None:
    """Raise ValueError for an invalid or dangerous regex."""
    try:
        re.compile(pattern)
    except re.error as exc:
        raise ValueError(f"正規表現が不正です: {exc}") from exc
    reason = regex_danger_reason(pattern)
    if reason:
        raise ValueError(
            f"この正規表現は処理が終わらなくなる恐れがあるため"
            f"使えません: {reason}。繰り返しを入れ子にしない"
            "形に書き換えてください。")


def _exact_literal(op: str, arg):
    """The fixed string this node always matches, or None."""
    if op == "LITERAL":
        return chr(arg)
    if op == "IN":
        chars = _node_first_charset(op, arg)
        if chars is not None and len(chars) == 1:
            return next(iter(chars))
        return None
    if op == "SUBPATTERN":
        return _exact_literal_seq(arg[-1])
    if op in ("MAX_REPEAT", "MIN_REPEAT"):
        min_count, max_count, inner = arg
        if min_count == max_count and 0 < min_count <= 20:
            text = _exact_literal_seq(inner)
            if text is not None and len(text) * min_count <= 64:
                return text * min_count
    return None


def _exact_literal_seq(seq):
    parts = []
    for op, arg in seq:
        name = _op_name(op)
        if name in ("AT", "ASSERT", "ASSERT_NOT"):
            continue
        text = _exact_literal(name, arg)
        if text is None:
            return None
        parts.append(text)
    return "".join(parts)


def _guaranteed_literals(seq) -> list[str]:
    """Substrings every match of this sequence must contain.

    Conservative: literal runs of exact nodes, plus candidates
    from inside groups, lookaheads, repeats that run at least
    once, and the common part of alternation branches.  Anything
    doubtful contributes nothing."""
    candidates: list[str] = []
    run: list[str] = []

    def flush():
        if run:
            candidates.append("".join(run))
            run.clear()

    for op, arg in seq:
        name = _op_name(op)
        if name in ("AT",):
            continue
        exact = _exact_literal(name, arg)
        if exact is not None:
            run.append(exact)
            continue
        flush()
        if name == "SUBPATTERN":
            candidates.extend(_guaranteed_literals(arg[-1]))
        elif name == "ASSERT":
            candidates.extend(_guaranteed_literals(arg[1]))
        elif name in ("MAX_REPEAT", "MIN_REPEAT"):
            if arg[0] >= 1:
                candidates.extend(_guaranteed_literals(arg[2]))
        elif name == "BRANCH":
            branch_candidates = [
                _guaranteed_literals(branch) for branch in arg[1]]
            if branch_candidates and all(branch_candidates):
                # Longest substring common to one guaranteed
                # string of every branch.
                shortest = min(
                    (max(cands, key=len) for cands in branch_candidates),
                    key=len)
                found = ""
                for length in range(len(shortest), 0, -1):
                    for start in range(len(shortest) - length + 1):
                        piece = shortest[start:start + length]
                        if all(any(piece in cand for cand in cands)
                               for cands in branch_candidates):
                            found = piece
                            break
                    if found:
                        break
                if found:
                    candidates.append(found)
    flush()
    return [c for c in candidates if c]


@functools.lru_cache(maxsize=256)
def regex_required_literal(pattern: str) -> str:
    """Longest literal substring every match must contain, or ''."""
    try:
        tree = _regex_parse(pattern)
    except Exception:
        return ""
    candidates = _guaranteed_literals(tree)
    return max(candidates, key=len) if candidates else ""


def regex_literal_present(pattern: str, text: str,
                          case_sensitive: bool) -> bool:
    """False only when the pattern cannot match this text,
    because its required literal is absent."""
    literal = regex_required_literal(pattern)
    if not literal:
        return True
    if case_sensitive and "(?i" not in pattern:
        return literal in text
    return literal.lower() in text.lower()


def regex_search(pattern: str, text: str, flags: int = 0):
    """re.search with the required-literal shortcut and the
    thread deadline checked on both sides of the call.  The
    deadline cannot interrupt the call itself; dangerous
    patterns are refused before they ever reach here."""
    if regex_deadline_exceeded():
        raise RegexTimeoutError(regex_timeout_message())
    if not regex_literal_present(
            pattern, text, not (flags & re.IGNORECASE)):
        return None
    result = re.search(pattern, text, flags)
    if regex_deadline_exceeded():
        raise RegexTimeoutError(regex_timeout_message())
    return result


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
                validate_regex_pattern(value)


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
    if cond.get("_broken"):
        return "(条件の記録が壊れています)"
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
    regex_mark = " checked" if values.get("regex") in (True, "1") else ""
    case_mark = (" checked"
                 if values.get("case_sensitive") in (True, "1")
                 else "")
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
            "添付ファイル名はファイル名だけが対象です。"
            "フォルダ名は、既存メールへの適用や条件一括では現在原本が"
            "ある保存場所のどれか、スキャン時の自動タグ付けでは"
            "そのとき読み取った保存場所で判定します。"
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


class BusyOperationError(ValueError):
    """A destructive or bulk operation was refused because a
    scan or optimization is running (or vice versa).

    Deleting missing-original records, merging/splitting cases,
    editing sources, and condition-based bulk operations must
    not interleave with a scan: the scan is rewriting locations
    and judging what is missing, so a deletion or source edit
    in the middle can act on half-updated state (an automatic
    quick scan makes this reachable without the user starting
    anything).  The refusal carries the reason so the UI shows
    it instead of silently doing nothing."""

def case_edit_token(case) -> str:
    """Fingerprint of the user-editable case fields.

    The case page embeds this; saving compares it with the
    stored row.  A second tab or an allowed device saving in
    between changes the fingerprint, so the stale save is
    refused and shown instead of silently overwriting.
    Content-based, so same-second saves still differ and a
    change that was reverted needs no warning."""
    def field(name):
        try:
            return case[name]
        except (KeyError, IndexError, TypeError):
            return case.get(name) if isinstance(case, dict) else None
    values = [field("status") or "", field("priority") or "",
              field("due_date") or "", field("memo") or "",
              field("label") or "",
              format_tags(field("tags") or "")]
    return hashlib.sha256(
        json.dumps(values, ensure_ascii=False).encode("utf-8")
    ).hexdigest()


def validate_source_path(type_: str, path: str) -> str:
    """A usable source path, or ValueError with the reason.

    An empty path used to be stored as-is and the scanner
    then walked the application folder (Path("") is ".").
    A nonexistent path was accepted and only failed at scan
    time, looking like a successful registration."""
    path = (path or "").strip()
    if not path:
        raise ValueError("パスを指定してください")
    target = Path(path).expanduser()
    if not target.exists():
        raise ValueError(f"パスが見つかりません: {path}")
    if type_ == "outlook":
        if target.is_dir():
            return path
        if target.is_file() and target.suffix.lower() in (
                ".pst", ".ost"):
            return path
        raise ValueError(
            "Outlook は .pst / .ost ファイルか、"
            f".eml / .msg のフォルダを指定してください: {path}")
    if not target.is_dir():
        raise ValueError(
            f"フォルダを指定してください: {path}")
    return path


def _normalized_path(path: str) -> str:
    return os.path.normcase(os.path.abspath(
        str(Path(path or "").expanduser())))


class _PooledReadConnection:
    """A read connection whose close() returns it to the pool.

    Callers keep the old shape (open, query, close in a
    finally) while the underlying connection, and its SQLite
    page cache, survive for the next search or page.  The
    store resets the connection on return: progress handler
    cleared, transaction rolled back so no read snapshot is
    held, and temp tables dropped so the next borrower does
    not inherit a candidate table."""

    __slots__ = ("_store", "_conn", "_returned")

    def __init__(self, store, conn):
        object.__setattr__(self, "_store", store)
        object.__setattr__(self, "_conn", conn)
        object.__setattr__(self, "_returned", False)

    def __getattr__(self, name):
        return getattr(object.__getattribute__(self, "_conn"),
                       name)

    def __setattr__(self, name, value):
        if name in _PooledReadConnection.__slots__:
            object.__setattr__(self, name, value)
        else:
            setattr(object.__getattribute__(self, "_conn"),
                    name, value)

    def close(self) -> None:
        if object.__getattribute__(self, "_returned"):
            return
        object.__setattr__(self, "_returned", True)
        object.__getattribute__(self, "_store") \
            ._release_read_connection(
                object.__getattribute__(self, "_conn"))


class Store:
    # Seconds background migration / index refill wait after
    # startup before touching the disk, so the first page load
    # gets the disk to itself.  wait_*() cancels the wait.
    BACKGROUND_DELAY = 30.0

    def __init__(self, data_dir: Path,
                 background_delay: float | None = None,
                 startup_warning: str = ""):
        self.data_dir = data_dir
        # Shown on every page until the next start: a data
        # folder switch (see default_data_dir_info) must not
        # pass unnoticed.
        self.startup_warning = startup_warning
        self.backup_status = {"message": ""}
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
        self._index_building = False
        self._index_thread: threading.Thread | None = None
        # Cached dbstat breakdown for the sources page: computing
        # it walks every page of a multi-GB database, so it is
        # only computed on request and then reused.
        self._db_breakdown: list = []
        self._db_breakdown_at: float | None = None
        self._db_diagnostics: dict = {}
        # Cases whose title was already synced in the running
        # scan, so an unchanged mail does not re-check it.
        self._title_synced_cases: set[int] | None = None
        # Rows the running scan actually changed (content and
        # case titles), for aggregate cache bookkeeping.
        self._scan_content_changed = 0
        self._scan_title_changed = 0
        self._prewarm_thread: threading.Thread | None = None
        self._prewarm_pending = False
        # Idle read connections kept for reuse (see
        # _read_connection): a fresh connection starts with an
        # empty SQLite page cache, so every search re-read the
        # index pages the previous one had just used.
        self._read_pool: list = []
        self._read_pool_lock = threading.Lock()
        self._cover_prewarmed = False
        self._refill_timer: threading.Timer | None = None
        self._closed = False
        self._background_delay = (self.BACKGROUND_DELAY
                                  if background_delay is None
                                  else background_delay)
        self._background_wake = threading.Event()
        self._scan_active = 0
        # Of the active scans, how many are automatic (periodic)
        # quick scans, and their cancellation events.  A
        # destructive operation stops an automatic scan and
        # waits for it instead of being refused; a manual scan
        # is the user watching, so it still refuses the
        # operation.  _scan_active minus _auto_scan_active is
        # the manual count.
        self._auto_scan_active = 0
        self._auto_scan_cancel_events: set = set()
        self._scan_local = threading.local()
        self._optimizing = False
        self._exclusive_ops = 0
        self._op_lock = threading.Lock()
        # Overall deadline for one regex search (see the regex
        # safety notes); an attribute so tests can shorten it.
        self.regex_timeout = REGEX_QUERY_TIMEOUT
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
            "index": {"state": "done", "done": 0, "total": 0},
        }
        self.lock = threading.RLock()
        with self.lock:
            # Refuse a database from a newer release before
            # touching it: opening it with older code could
            # drop or misread what the newer schema added.
            try:
                found_version = int(self.conn.execute(
                    "PRAGMA user_version").fetchone()[0])
            except (sqlite3.Error, TypeError, ValueError):
                found_version = 0
            if found_version > SCHEMA_VERSION:
                self.conn.close()
                raise SchemaTooNewError(
                    "このデータベースは新しい版の "
                    f"{APP_NAME} で作られています "
                    f"(スキーマ版 {found_version}、この版は "
                    f"{SCHEMA_VERSION} まで対応)。"
                    "古い版では開かずに終了します。"
                    "新しい版で起動してください。"
                    "データは変更していません。")
            self.conn.executescript(SCHEMA)
            # The list-order index expression gained 別対応中;
            # CREATE INDEX IF NOT EXISTS above keeps the old
            # definition on an existing database, and the list
            # query would then sort instead of walking the
            # index.  Rebuild it once when the stored
            # definition lacks the new status.  Cases only, so
            # this is a small index even on a large mailbox.
            index_sql = self.conn.execute(
                "SELECT sql FROM sqlite_master WHERE type = 'index' "
                "AND name = 'idx_cases_list_order'").fetchone()
            if index_sql and "別対応中" not in (index_sql[0] or ""):
                self.conn.execute(
                    "DROP INDEX idx_cases_list_order")
                self.conn.execute(
                    "CREATE INDEX idx_cases_list_order ON cases("
                    "new_flag DESC, "
                    "(CASE status WHEN '未対応' THEN 0 "
                    "WHEN '対応中' THEN 1 WHEN '別対応中' THEN 2 "
                    "WHEN '保留' THEN 3 ELSE 4 END), "
                    "(CASE priority WHEN '高' THEN 0 "
                    "WHEN '中' THEN 1 WHEN '低' THEN 2 ELSE 3 END), "
                    "(COALESCE(due_date, '9999-12-31')), "
                    "last_message_at DESC, id DESC)")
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
                    ("messages", "raw_hash",
                     "ALTER TABLE messages ADD COLUMN raw_hash "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("tag_rules", "cond_json",
                     "ALTER TABLE tag_rules ADD COLUMN cond_json "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("tag_rules", "set_status",
                     "ALTER TABLE tag_rules ADD COLUMN set_status "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("cases", "label",
                     "ALTER TABLE cases ADD COLUMN label "
                     "TEXT NOT NULL DEFAULT ''"),
                    ("cases", "memo_markdown",
                     "ALTER TABLE cases ADD COLUMN memo_markdown "
                     "INTEGER NOT NULL DEFAULT 0"),
                    ("tag_memos", "markdown",
                     "ALTER TABLE tag_memos ADD COLUMN markdown "
                     "INTEGER NOT NULL DEFAULT 0")):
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
            if found_version < SCHEMA_VERSION:
                self.conn.execute(
                    f"PRAGMA user_version = {SCHEMA_VERSION}")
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
        # Partial indexes for attachment-name search and the
        # missing-original list.  Building one scans the whole
        # messages table, so on an existing mailbox it runs in
        # the background with visible state instead of stalling
        # startup; search works without it meanwhile, just by
        # scanning.  On an empty database it is created now.
        missing_indexes = self._missing_partial_indexes()
        if missing_indexes and not max_message_id:
            with self.lock:
                for _name, ddl in missing_indexes:
                    self.conn.execute(ddl)
                self.conn.commit()
            missing_indexes = []
        if missing_indexes:
            self._bg_set("index", state="waiting", done=0,
                         total=len(missing_indexes))
            self._index_building = True
            self._index_thread = threading.Thread(
                target=self._build_partial_indexes,
                args=(missing_indexes,), daemon=True)
            self._index_thread.start()

    # (name, DDL) pairs built in the background on an existing
    # mailbox.  The attachment index covers only mail that has
    # an attachment, so an attachment-name search reads those
    # rows from the index instead of scanning every body page
    # to find attachments_json != '[]'.  The missing index
    # covers only locations already judged missing.  The cover
    # index holds date, case, subject, and sender in date
    # order, so a subject/sender search can walk it newest
    # first and stop at the cap without touching message rows
    # (bodies included) at all; it is tens of MB on a large
    # mailbox, against the body index at gigabytes.
    _PARTIAL_INDEXES = (
        ("idx_messages_cover",
         "CREATE INDEX IF NOT EXISTS idx_messages_cover "
         "ON messages(date_iso DESC, id DESC, case_id, "
         "subject, sender)"),
        ("idx_messages_attachments",
         "CREATE INDEX IF NOT EXISTS idx_messages_attachments "
         "ON messages(case_id, date_iso, attachments_json) "
         "WHERE attachments_json != '[]'"),
        ("idx_locations_missing",
         "CREATE INDEX IF NOT EXISTS idx_locations_missing "
         "ON locations(source_id, folder_path, message_id) "
         "WHERE present = 0"),
    )

    def _missing_partial_indexes(self) -> list:
        with self.lock:
            existing = {row[0] for row in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type = 'index'")}
        return [(name, ddl) for name, ddl in self._PARTIAL_INDEXES
                if name not in existing]

    def _build_partial_indexes(self, indexes) -> None:
        self._background_wait("index")
        conn = sqlite3.connect(str(self.db_path), timeout=30)
        conn.isolation_level = None
        try:
            conn.execute("PRAGMA busy_timeout = 2000")
            conn.execute("PRAGMA synchronous = NORMAL")
            done = 0
            for name, ddl in indexes:
                build_started = time.monotonic()
                while True:
                    self._wait_scan_idle()
                    try:
                        conn.execute(ddl)
                        break
                    except sqlite3.OperationalError as exc:
                        if "locked" not in str(exc).lower():
                            raise
                        time.sleep(0.5)
                # How long the first build actually took on
                # this mailbox, so the next version's estimate
                # rests on the real figure, not a synthetic one.
                log_timing("索引作成", time.monotonic()
                           - build_started, detail=name)
                done += 1
                self._bg_set("index", done=done)
            self._bg_set("index", state="done", done=done)
        except Exception:
            if self.db_path.exists():
                traceback.print_exc()
            self._bg_set("index", state="error")
        finally:
            conn.close()
            with self.lock:
                self._index_building = False
            # The cover index may just have appeared; pull its
            # pages in now instead of on the first search.
            if not self._closed:
                self.start_prewarm()

    def wait_index_build(self, timeout: float | None = None) -> bool:
        self._background_wake.set()
        thread = self._index_thread
        if thread is not None:
            thread.join(timeout)
        return not self._index_building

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
                  "storage": "データ移行",
                  "index": "検索用索引作成"}
        lines = []
        running = False
        for kind in ("fts", "storage", "index"):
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
        broken_raw = ""
        try:
            broken_raw = self.get_setting(
                "storage_migration_broken", "")
        except Exception:
            broken_raw = ""
        if broken_raw:
            try:
                broken_count = int(
                    json.loads(broken_raw).get("count", 0))
            except (ValueError, AttributeError):
                broken_count = 0
            if broken_count:
                lines.append(
                    f"保存済みヘッダが壊れているメールが "
                    f"{fmt_num(broken_count)} 通あります。"
                    "上書きせず保持しています。"
                    "通常スキャンで原本から読み直すと直る"
                    "場合があります。")
        return {"running": running, "items": items,
                "message": " ".join(lines)}

    def exclusive_running(self) -> bool:
        with self._op_lock:
            return self._exclusive_ops > 0

    def begin_scan_session(self, automatic: bool = False) -> dict:
        """Claim a scan slot, refusing during exclusive work.

        The claim is taken synchronously by the caller (the web
        layer claims before spawning the scan thread), so a
        destructive operation arriving in the gap cannot slip
        past a scan that has been started but whose thread has
        not run yet.  An automatic (periodic) session carries a
        cancellation event: an exclusive operation sets it and
        waits for the scan to stop at its next checkpoint
        instead of being refused every time the periodic scan
        happens to be running."""
        session = {"automatic": bool(automatic),
                   "cancel": threading.Event()}
        with self._op_lock:
            if self._optimizing:
                raise BusyOperationError(
                    "最適化中はスキャンを実行できません。"
                    "最適化が終わってから実行してください。")
            if self._exclusive_ops:
                raise BusyOperationError(
                    "一括操作の実行中はスキャンを実行できません。"
                    "終わってから実行してください。")
            self._scan_active += 1
            if automatic:
                self._auto_scan_active += 1
                self._auto_scan_cancel_events.add(session["cancel"])
        return session

    def end_scan_session(self, session: dict) -> None:
        with self._op_lock:
            self._scan_active -= 1
            if session.get("automatic"):
                self._auto_scan_active -= 1
                self._auto_scan_cancel_events.discard(
                    session["cancel"])
            remaining = self._scan_active
        if not remaining:
            # Refill whatever the scan dropped before the
            # user next opens the top page.
            self._schedule_agg_refill()

    def _scan_cancelled(self, session: dict | None) -> bool:
        return bool(session and session.get("automatic")
                    and session["cancel"].is_set())

    @contextlib.contextmanager
    def _exclusive_operation(self):
        """Claim the store for a destructive/bulk operation.

        Refused while a manual scan or optimization is running,
        and while claimed, a scan or optimization cannot start
        either, so the two cannot slip past each other between
        the check and the work.  An automatic (periodic) quick
        scan is different: nobody is watching it, and refusing
        every bulk operation that happens to land inside one
        made the periodic scan a recurring obstacle.  The claim
        is therefore reserved first (so no new scan can start),
        the automatic scan is asked to stop, and the operation
        waits for it to reach a checkpoint -- at most the mail
        or container file currently being read -- and then
        proceeds.  The stopped scan does not advance the
        quick-scan basis, so nothing it had not read yet is
        skipped next time.  Normal per-case edits are not
        exclusive and stay available during a scan, as before."""
        wait_for_auto = False
        with self._op_lock:
            reason = ""
            if self._exclusive_ops:
                reason = ("一括操作の実行中はこの操作を実行"
                          "できません。終わってから実行して"
                          "ください。")
            elif self._optimizing:
                reason = ("最適化中はこの操作を実行できません。"
                          "最適化が終わってから実行してください。")
            elif self._scan_active - self._auto_scan_active > 0:
                reason = ("スキャン中はこの操作を実行できません。"
                          "スキャンが終わってから実行してください。")
            elif getattr(self._scan_local, "session", None) \
                    is not None:
                # Called from inside the automatic scan itself:
                # waiting for it to stop would deadlock.
                reason = ("スキャン中はこの操作を実行できません。"
                          "スキャンが終わってから実行してください。")
            if reason:
                raise BusyOperationError(reason)
            self._exclusive_ops += 1
            if self._auto_scan_active:
                wait_for_auto = True
                for event in list(self._auto_scan_cancel_events):
                    event.set()
        try:
            while wait_for_auto:
                with self._op_lock:
                    if not self._auto_scan_active:
                        break
                time.sleep(0.05)
            yield
        finally:
            with self._op_lock:
                self._exclusive_ops -= 1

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
                broken_ids = []
                for row in rows:
                    if row["legacy_headers"] and headers_broken(
                            row["headers_json"]):
                        # Broken stored headers are kept as-is
                        # and recorded.  Rewriting them as an
                        # empty list made the damage permanent
                        # and hid that anything was wrong.
                        broken_ids.append(int(row["id"]))
                        if row["has_snippet"]:
                            updates.append((
                                "UPDATE messages SET snippet = '' "
                                "WHERE id = ? AND snippet <> ''",
                                (row["id"],)))
                    elif row["legacy_headers"]:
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

                def batch(updates=updates, new_cursor=new_cursor,
                          broken_ids=broken_ids):
                    for sql, params in updates:
                        conn.execute(sql, params)
                    if broken_ids:
                        row = conn.execute(
                            "SELECT value FROM settings WHERE "
                            "key = 'storage_migration_broken'"
                        ).fetchone()
                        known = []
                        if row:
                            try:
                                known = list(json.loads(row[0]).get(
                                    "ids", []))
                            except (ValueError, AttributeError):
                                known = []
                        merged = sorted(set(known) | set(broken_ids))
                        self._write_setting_external(
                            conn, "storage_migration_broken",
                            json.dumps({"count": len(merged),
                                        "ids": merged[:50]}))
                    self._write_setting_external(
                        conn, "storage_migration_cursor",
                        str(new_cursor))

                self._run_background_write(conn, batch)
                cursor = new_cursor
                self._sync_settings_cache(
                    {"storage_migration_cursor": str(cursor)})
                if broken_ids:
                    # The cache copy is stale for the broken
                    # record; drop it so the warning shows.
                    with self.lock:
                        if self._settings_cache is not None:
                            self._settings_cache.pop(
                                "storage_migration_broken", None)
                    log_timing(
                        "データ移行: 壊れたヘッダを保持",
                        detail=f"{len(broken_ids)} 通 "
                               f"(id {broken_ids[:5]})")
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
        """Fold the -wal file back into the database and truncate it.

        Bounded: a reader holding a snapshot (a search or a
        detail page) can keep TRUNCATE waiting, and this runs
        under the store lock at scan end, so an unbounded wait
        froze every page behind it.  A small WAL is left for
        the next checkpoint; a busy one is skipped and retried
        at the next scan end or exit."""
        wal_path = self.db_path.with_name(
            self.db_path.name + "-wal")
        try:
            if wal_path.stat().st_size <= 8 * 1024 * 1024:
                return
        except OSError:
            return
        with self.lock:
            try:
                self.conn.commit()
                self.conn.execute("PRAGMA busy_timeout = 250")
                try:
                    self.conn.execute(
                        "PRAGMA wal_checkpoint(TRUNCATE)")
                finally:
                    self.conn.execute("PRAGMA busy_timeout = 30000")
            except sqlite3.Error:
                pass

    def close(self) -> None:
        with self.lock:
            self._closed = True
            for timer in (self._refill_timer,
                          self._snapshot_timer):
                if timer is not None:
                    timer.cancel()
        with self._read_pool_lock:
            pooled = list(self._read_pool)
            self._read_pool.clear()
        for conn in pooled:
            try:
                conn.close()
            except sqlite3.Error:
                pass
        self.checkpoint_wal()
        with self.lock:
            self.conn.close()

    def db_info(self, breakdown: bool = False) -> dict:
        """Database size figures for the sources page.

        Read on a separate connection without the store lock:
        opening the sources page used to run a dbstat scan of
        every page while holding the lock, freezing other pages
        behind it.  The per-table breakdown is that dbstat scan,
        so it is computed only when asked for and then cached;
        the plain figures are three PRAGMAs."""
        def file_size(path: Path) -> int:
            try:
                return path.stat().st_size
            except OSError:
                return 0
        conn = self._read_connection()
        try:
            page_size = conn.execute(
                "PRAGMA page_size").fetchone()[0]
            page_count = conn.execute(
                "PRAGMA page_count").fetchone()[0]
            freelist = conn.execute(
                "PRAGMA freelist_count").fetchone()[0]
            if breakdown:
                diag_started = time.monotonic()
                try:
                    # dbstat is not in every SQLite build; the
                    # page and freelist figures above are the
                    # fallback.  Every name is read so the
                    # totals below (all indexes, the full-text
                    # index) are exact, not top-8 sums.
                    all_rows = [(r[0], int(r[1]))
                                for r in conn.execute(
                                    "SELECT name, SUM(pgsize) "
                                    "FROM dbstat GROUP BY name "
                                    "ORDER BY 2 DESC")]
                except sqlite3.Error:
                    all_rows = []
                rows = all_rows[:8]
                sizes = dict(all_rows)
                total_bytes = page_size * page_count
                diagnostics = {
                    "index_bytes": sum(
                        size for name, size in all_rows
                        if name.startswith("idx_")),
                    "fts_bytes": sum(
                        size for name, size in all_rows
                        if name.startswith("messages_fts")),
                    "cover_bytes": sizes.get(
                        "idx_messages_cover", 0),
                    "messages_bytes": sizes.get("messages", 0),
                    "total_bytes": total_bytes,
                }
                # Distinct subject/sender counts say how much
                # a dictionary form could save; counted only
                # here, on request, index-only when the cover
                # index exists.
                indexed = (" INDEXED BY idx_messages_cover"
                           if self._cover_index_ready(conn)
                           else "")
                try:
                    diagnostics["messages"] = int(conn.execute(
                        "SELECT COUNT(*) FROM messages"
                    ).fetchone()[0])
                    diagnostics["cases"] = int(conn.execute(
                        "SELECT COUNT(*) FROM cases"
                    ).fetchone()[0])
                    diagnostics["distinct_subjects"] = int(
                        conn.execute(
                            "SELECT COUNT(DISTINCT subject) "
                            f"FROM messages{indexed}"
                        ).fetchone()[0])
                    diagnostics["distinct_senders"] = int(
                        conn.execute(
                            "SELECT COUNT(DISTINCT sender) "
                            f"FROM messages{indexed}"
                        ).fetchone()[0])
                except sqlite3.Error:
                    pass
                with self.lock:
                    self._db_breakdown = rows
                    self._db_breakdown_at = time.time()
                    self._db_diagnostics = diagnostics
                # One log line with the figures a speed
                # question needs, so they can be read back
                # from app.log without reopening the page.
                def share(size):
                    return (f"{size * 100 / total_bytes:.1f}%"
                            if total_bytes else "-")
                log_timing(
                    "容量診断",
                    time.monotonic() - diag_started,
                    detail=(
                        f"DB {fmt_bytes(total_bytes)} / "
                        f"索引合計 "
                        f"{fmt_bytes(diagnostics['index_bytes'])} "
                        f"({share(diagnostics['index_bytes'])}) / "
                        f"全文索引 "
                        f"{fmt_bytes(diagnostics['fts_bytes'])} "
                        f"({share(diagnostics['fts_bytes'])}) / "
                        f"件名・差出人索引 "
                        f"{fmt_bytes(diagnostics['cover_bytes'])} / "
                        f"メール表 "
                        f"{fmt_bytes(diagnostics['messages_bytes'])} / "
                        f"案件 {diagnostics.get('cases', '-')} 件 / "
                        f"メール {diagnostics.get('messages', '-')} 通 / "
                        f"件名の種類 "
                        f"{diagnostics.get('distinct_subjects', '-')} / "
                        f"差出人の種類 "
                        f"{diagnostics.get('distinct_senders', '-')}"))
        finally:
            conn.close()
        with self.lock:
            cached = list(self._db_breakdown)
            cached_at = self._db_breakdown_at
            diagnostics = dict(self._db_diagnostics)
        return {
            "db_bytes": file_size(self.db_path),
            "wal_bytes": file_size(
                self.db_path.with_name(self.db_path.name + "-wal")),
            "page_size": page_size,
            "page_count": page_count,
            "freelist_pages": freelist,
            "freelist_bytes": freelist * page_size,
            "breakdown": cached,
            "breakdown_at": cached_at,
            "diagnostics": diagnostics,
            "fts_external": self._fts_external,
            "fts_rebuilding": self._fts_rebuilding,
            "storage_migrating": self._storage_migrating,
        }


    # -- backup and annotation export ----------------------------------
    @property
    def backup_dir(self) -> Path:
        return self.data_dir / "backups"

    def annotation_payload(self) -> dict:
        """Everything the user typed, without the mail itself.

        Memo, tags, status, priority, and due date live only
        in this database; the mail can be rescanned from the
        mail client but the annotations cannot.  This export
        is the small, frequent backup; restoring from it is
        manual (it is a record to re-apply from).  For a full
        backup, copy the data folder by hand."""
        conn = self._read_connection()
        try:
            cases = [dict(r) for r in conn.execute(
                "SELECT thread_key, title, status, priority, "
                "due_date, memo, label, memo_markdown, tags, new_flag, "
                "created_at, updated_at, last_message_at FROM cases "
                "ORDER BY id")]
            sources = [dict(r) for r in conn.execute(
                "SELECT name, type, path, exclude_dirs, enabled "
                "FROM sources ORDER BY id")]
            rules = [dict(r) for r in conn.execute(
                "SELECT tag, field, keyword, regex, cond_json, "
                "set_status, enabled FROM tag_rules ORDER BY id")]
            allowed = [dict(r) for r in conn.execute(
                "SELECT network, note FROM allowed_ips ORDER BY id")]
            tag_groups = [dict(r) for r in conn.execute(
                "SELECT id, name, parent_id FROM tag_groups "
                "ORDER BY id")]
            tag_group_tags = [dict(r) for r in conn.execute(
                "SELECT tag, group_id FROM tag_group_tags "
                "ORDER BY tag")]
            tag_memos = [dict(r) for r in conn.execute(
                "SELECT tag, memo, markdown, updated_at FROM tag_memos "
                "ORDER BY tag")]
            tag_group_memos = [dict(r) for r in conn.execute(
                "SELECT group_id, memo, markdown, updated_at "
                "FROM tag_group_memos ORDER BY group_id")]
            internal = ("agg_epoch", "agg_snapshot",
                        "storage_migration_done",
                        "storage_migration_cursor",
                        "storage_migration_broken",
                        "fts_index_ready")
            settings = {
                r[0]: r[1] for r in conn.execute(
                    "SELECT key, value FROM settings")
                if r[0] not in internal}
        finally:
            conn.close()
        return {
            "format": "mail-case-manager-annotations",
            "format_version": 1,
            "app_version": VERSION,
            "exported_at": now_iso(),
            "cases": cases,
            "sources": sources,
            "tag_rules": rules,
            "allowed_ips": allowed,
            "tag_groups": tag_groups,
            "tag_group_tags": tag_group_tags,
            "tag_memos": tag_memos,
            "tag_group_memos": tag_group_memos,
            "settings": settings,
        }

    def _backup_files(self, pattern: str) -> list[Path]:
        try:
            files = list(self.backup_dir.glob(pattern))
        except OSError:
            return []
        return sorted(files, key=lambda f: f.stat().st_mtime
                      if f.exists() else 0, reverse=True)

    def backup_info(self) -> dict:
        def describe(files):
            if not files:
                return {"count": 0, "latest": "", "bytes": 0}
            latest = files[0]
            try:
                stat = latest.stat()
                when = datetime.fromtimestamp(
                    stat.st_mtime).strftime("%Y/%m/%d %H:%M")
                size = stat.st_size
            except OSError:
                when, size = "", 0
            return {"count": len(files), "latest": when,
                    "bytes": size, "name": latest.name}
        return {
            "annotations": describe(
                self._backup_files("annotations-*.json.gz")),
            "message": self.backup_status.get("message", ""),
        }

    def _prune_backups(self, pattern: str, keep: int) -> None:
        for old in self._backup_files(pattern)[keep:]:
            try:
                old.unlink()
            except OSError:
                pass

    def backup_annotations(self, force: bool = False) -> dict:
        """Write one gzipped annotation backup, with rotation.

        Automatic runs are due at most once a day; the file
        is small (annotations only), so fourteen generations
        cost little even on a multi-GB mailbox."""
        existing = self._backup_files("annotations-*.json.gz")
        if existing and not force:
            age = time.time() - existing[0].stat().st_mtime
            if age < ANNOTATION_BACKUP_INTERVAL:
                return {"skipped": True,
                        "message": "注釈バックアップは最近のものが"
                                   "あるため省略しました"}
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        for stale in self.backup_dir.glob("*.tmp"):
            try:
                stale.unlink()
            except OSError:
                pass
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        dest = self.backup_dir / f"annotations-{stamp}.json.gz"
        suffix = 1
        while dest.exists():
            suffix += 1
            dest = self.backup_dir / (
                f"annotations-{stamp}-{suffix}.json.gz")
        payload = json.dumps(self.annotation_payload(),
                             ensure_ascii=False).encode("utf-8")
        tmp = dest.with_name(dest.name + ".tmp")
        with gzip.open(tmp, "wb") as fh:
            fh.write(payload)
        tmp.replace(dest)
        self._prune_backups("annotations-*.json.gz",
                            ANNOTATION_BACKUP_KEEP)
        message = (f"注釈バックアップを保存しました: {dest.name} "
                   f"({fmt_bytes(dest.stat().st_size)})")
        self.backup_status["message"] = message
        log_timing("注釈バックアップ", detail=dest.name)
        return {"skipped": False, "path": str(dest),
                "message": message}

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

        # Claim before taking the store lock, so destructive and
        # bulk operations are refused with a reason during the
        # whole run instead of queueing behind the lock and then
        # executing silently hours later.
        with self._op_lock:
            if self._scan_active or self._exclusive_ops \
                    or self._optimizing:
                raise BackgroundWorkRunning(
                    "スキャンまたは一括操作の実行中は最適化を"
                    "実行できません。失敗ではありませんので、"
                    "完了後に押してください。")
            self._optimizing = True
        try:
            return self._optimize_db_inner(stage, heartbeat)
        finally:
            with self._op_lock:
                self._optimizing = False

    def _optimize_db_inner(self, stage, heartbeat) -> dict:
        with self.lock:
            if self._fts_rebuilding or self._storage_migrating \
                    or self._index_building:
                raise BackgroundWorkRunning(
                    "インデックス再構築またはデータ移行が終わるまで"
                    "最適化は実行できません。失敗ではありませんので、"
                    "完了後に押してください。")
            before = self.db_info(breakdown=True)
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
            after = self.db_info(breakdown=True)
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
        with self._exclusive_operation():
            if type_ not in SOURCE_TYPES:
                raise ValueError(f"不明な種別です: {type_}")
            path = validate_source_path(type_, path)
            for existing in self.list_sources():
                if existing.type == type_ and _normalized_path(
                        existing.path) == _normalized_path(path):
                    raise ValueError(
                        f"同じパスがすでに登録されています: "
                        f"{existing.name} ({existing.path})")
            with self.lock:
                cur = self.conn.execute(
                    "INSERT INTO sources(name, type, path, exclude_dirs) "
                    "VALUES (?, ?, ?, ?)",
                    (name or SOURCE_TYPES[type_], type_, path,
                     "\n".join(parse_exclude_dirs(exclude_dirs))))
                self.conn.commit()
                return int(cur.lastrowid)

    def update_source(self, source_id: int, name: str,
                      new_path: str, progress=None) -> int:
        with self._exclusive_operation():
            """Rename a source and/or move its path.

            Stored original locations under the old path are rewritten to
            the new path so attachments open immediately and the next scan
            matches the same locations. Returns locations rewritten.

            Locations are read on a read connection, rewritten
            in chunks that release the lock, and the source row
            itself is updated last: an interrupted run can be
            repeated with the same new path and finishes the
            remaining locations, instead of the old path being
            forgotten halfway.  The old form held the lock for
            every location of the source in one transaction."""
            new_path = (new_path or "").strip()
            if not new_path:
                raise ValueError("パスを指定してください")
            with self.lock:
                row = self.conn.execute(
                    "SELECT name, type, path FROM sources "
                    "WHERE id = ?",
                    (source_id,)).fetchone()
            if row is None:
                raise ValueError(
                    "対象のメールソースが見つかりません。"
                    "すでに削除されている可能性があります")
            old_path = row["path"]
            if _normalized_path(new_path) != _normalized_path(
                    old_path):
                # A rename-only save keeps working while the
                # mailbox drive is disconnected; moving to a
                # new path must point at something real.
                validate_source_path(row["type"], new_path)
                for existing in self.list_sources():
                    if existing.id != source_id \
                            and existing.type == row["type"] \
                            and _normalized_path(existing.path) \
                            == _normalized_path(new_path):
                        raise ValueError(
                            "同じパスがすでに登録されています: "
                            f"{existing.name} ({existing.path})")
            self.last_update_warnings = []
            rewritten = 0
            if old_path.rstrip("\\/").lower() \
                    != new_path.rstrip("\\/").lower():
                conn = self._read_connection()
                try:
                    locations = conn.execute(
                        "SELECT id, container, locator_json "
                        "FROM locations WHERE source_id = ?",
                        (source_id,)).fetchall()
                finally:
                    conn.close()
                updates = []
                broken_locators = 0
                for loc in locations:
                    container = rewrite_path_prefix(
                        loc["container"], old_path, new_path)
                    locator, locator_error = parse_locator(
                        loc["locator_json"])
                    if locator_error:
                        # Keep the broken record byte-for-byte;
                        # replacing it with {} destroyed what
                        # was left of the original reference.
                        broken_locators += 1
                        if container != loc["container"]:
                            updates.append((
                                container, loc["locator_json"],
                                int(loc["id"])))
                        continue
                    changed = container != loc["container"]
                    for key in ("path", "folder_dir"):
                        if isinstance(locator.get(key), str):
                            updated = rewrite_path_prefix(
                                locator[key], old_path, new_path)
                            if updated != locator[key]:
                                locator[key] = updated
                                changed = True
                    if changed:
                        updates.append((
                            container,
                            json.dumps(locator, ensure_ascii=False),
                            int(loc["id"])))
                for chunk in self._chunks(updates):
                    with self.lock:
                        stale_before = (
                            self.conn.total_changes
                            != self._agg_cache_changes)
                        try:
                            self.conn.executemany(
                                "UPDATE locations SET container = ?, "
                                "locator_json = ? WHERE id = ?", chunk)
                            self.conn.commit()
                        except Exception:
                            self.conn.rollback()
                            raise
                        # Locations do not feed the aggregates;
                        # only the missing-by-folder names can
                        # change with a rename, handled below.
                        self._after_bulk_write(stale_before)
                        self._clear_search_cache()
                    rewritten += len(chunk)
                    self._report_progress(
                        progress, rewritten, len(updates),
                        "原本参照の付け替え中")
                if broken_locators:
                    self.last_update_warnings.append(
                        f"原本参照の記録が壊れている場所が "
                        f"{fmt_num(broken_locators)} 件あり、"
                        "その記録は上書きせず保持しました。"
                        "通常スキャンで場所を更新してください")
            with self.lock:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                self.conn.execute(
                    "UPDATE sources SET name = ?, path = ? WHERE id = ?",
                    (name.strip() or row["name"], new_path, source_id))
                self.conn.commit()
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] == "missing_by_folder")
            return rewritten

    def set_source_exclude_dirs(self, source_id: int, exclude_dirs: str) -> None:
        with self._exclusive_operation():
            with self.lock:
                cur = self.conn.execute(
                    "UPDATE sources SET exclude_dirs = ? WHERE id = ?",
                    ("\n".join(parse_exclude_dirs(exclude_dirs)), source_id))
                self.conn.commit()
                if not cur.rowcount:
                    raise ValueError(
                        "対象のメールソースが見つかりません。"
                        "すでに削除されている可能性があります")

    def delete_source(self, source_id: int, progress=None) -> None:
        with self._exclusive_operation():
            if self.get_source(source_id) is None:
                raise ValueError(
                    "対象のメールソースが見つかりません。"
                    "すでに削除されている可能性があります")
            # Chunked by id cursor, releasing the lock between
            # chunks; the source row goes last so an
            # interrupted run can simply be repeated.
            deleted = 0
            while True:
                with self.lock:
                    stale_before = (self.conn.total_changes
                                    != self._agg_cache_changes)
                    try:
                        cur = self.conn.execute(
                            "DELETE FROM locations WHERE id IN "
                            "(SELECT id FROM locations "
                            "WHERE source_id = ? LIMIT ?)",
                            (source_id, BULK_CHUNK))
                        self.conn.commit()
                    except Exception:
                        self.conn.rollback()
                        raise
                    if cur.rowcount:
                        self._after_bulk_write(
                            stale_before,
                            drop=lambda key: key[0] in (
                                "count", "missing_count",
                                "missing_by_folder"))
                        self._clear_search_cache()
                    deleted += cur.rowcount
                self._report_progress(progress, deleted, 0,
                                      "ソース削除中")
                if cur.rowcount < BULK_CHUNK:
                    break
            with self.lock:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                self.conn.execute(
                    "DELETE FROM sources WHERE id = ?", (source_id,))
                self.conn.commit()
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "count", "missing_count",
                        "missing_by_folder"))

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
        if network.is_loopback:
            raise ValueError(
                "このPC自身 (127.0.0.1 / ::1) は登録しなくても"
                "常に開けます")
        for entry in self.list_allowed_ips():
            existing = ipaddress.ip_network(entry["network"])
            if existing.version != network.version:
                continue
            if network.subnet_of(existing):
                raise ValueError(
                    f"すでに許可されています: {entry['network']}"
                    + (f" ({entry['note']})" if entry["note"]
                       else ""))
        with self.lock:
            cur = self.conn.execute(
                "INSERT INTO allowed_ips(network, note, created_at) "
                "VALUES (?, ?, ?)", (str(network), note, now_iso()))
            self.conn.commit()
            return int(cur.lastrowid)

    def delete_allowed_ip(self, allowed_id: int) -> bool:
        with self.lock:
            cur = self.conn.execute(
                "DELETE FROM allowed_ips WHERE id = ?",
                (allowed_id,))
            self.conn.commit()
            return bool(cur.rowcount)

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
                    quick: bool = False, automatic: bool = False,
                    _session: dict | None = None) -> dict:
        own_session = _session is None
        session = (self.begin_scan_session(automatic)
                   if own_session else _session)
        previous = getattr(self._scan_local, "session", None)
        self._scan_local.session = session
        try:
            return self._scan_source_inner(
                source, progress, quick, session)
        finally:
            self._scan_local.session = previous
            if own_session:
                self.end_scan_session(session)

    def _scan_source_inner(self, source: Source, progress=None,
                           quick: bool = False,
                           session: dict | None = None) -> dict:
        # The stage breakdown line goes to data/app.log on
        # every end path, including an unexpected exception
        # escaping the scan, so a scan that produced no line
        # is never a case to guess about.  Timing only: the
        # scan result and behaviour are unchanged.
        timing = _ScanTiming()
        scan_started = time.monotonic()
        try:
            result = self._scan_source_run(
                source, progress, quick, session, timing,
                scan_started)
            timing.found = result["found"]
            timing.errors = len(result["errors"])
            timing.cancelled = result["cancelled"]
        except BaseException:
            timing.failed = True
            raise
        finally:
            log_scan_timing(source.name, quick, timing,
                            time.monotonic() - scan_started)
        return result

    def _scan_source_run(self, source: Source, progress,
                         quick: bool, session: dict | None,
                         timing: _ScanTiming,
                         scan_started: float) -> dict:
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

        # Cancellation checkpoints for an automatic scan an
        # exclusive operation asked to stop: before counting,
        # after counting, before each mail, and between the
        # missing-judgement chunks.  A container file already
        # being read is finished first; nothing half-read is
        # imported.
        cancelled = self._scan_cancelled(session)
        report(0, None)
        total = None
        # A quick scan with a basis skips the pre-count: it
        # walked the whole mailbox (stat per file) just to
        # show a percentage, and on a 260,000-message mailbox
        # that walk alone was most of a one-minute quick scan
        # that found nothing new.  Progress shows the
        # processed count without a percentage instead.  A
        # quick scan without a basis reads everything, like a
        # normal scan, and keeps the count.
        if not cancelled and since is None:
            count_started = time.monotonic()
            total = count_source_messages(source, since=since)
            timing.count_seconds = \
                time.monotonic() - count_started
            timing.counted = True
        cancelled = cancelled or self._scan_cancelled(session)
        report(0, total)
        errors: list[str] = []
        # Warnings (a skipped dangerous tag rule, a file that
        # is clearly not mail) are reported in the result like
        # errors but do not stop the missing-original
        # judgement: no mail went unread.  Only errors do --
        # an unreadable folder above all, where what is under
        # it is unknown.
        warnings = self.dangerous_tag_rule_errors()
        found = new_messages = updated = 0
        # What the scan actually changed, for the aggregate
        # cache bookkeeping at the end: a quick scan that
        # changed nothing must not drop every cached
        # aggregate and make the next top page recompute
        # them all (see _scan_cache_bookkeeping).
        location_changes = 0
        self._scan_content_changed = 0
        self._scan_title_changed = 0
        seen_locations: set[tuple[int, str, str]] = set()
        started = now_iso()
        batch_started = time.monotonic()
        self._title_synced_cases = set()
        iterator = None
        try:
            if not cancelled:
                fetch_started = time.monotonic()
                try:
                    iterator = scanner(source, errors, since=since,
                                       warnings=warnings)
                finally:
                    timing.fetch_seconds += \
                        time.monotonic() - fetch_started
            last_report = 0.0
            while iterator is not None:
                # next() is called explicitly so the wait for
                # the scanner to produce the next mail (file
                # reads, container parsing, and for PST/MSG
                # the pre-parse) is separable from the
                # per-mail work below.
                fetch_started = time.monotonic()
                try:
                    item = next(iterator)
                except StopIteration:
                    item = None
                finally:
                    item_started = time.monotonic()
                    timing.fetch_seconds += \
                        item_started - fetch_started
                if item is None:
                    break
                if self._scan_cancelled(session):
                    cancelled = True
                    break
                current = str(item.locator.get("path", item.folder_path))
                if item_started - last_report > 0.5:
                    # Name the mail being processed, so a stall on
                    # one huge or broken mail is visible in the
                    # progress display instead of a frozen count.
                    report(found, total, current=current)
                    last_report = item_started
                # Stage boundaries for the breakdown line: a
                # few monotonic calls per mail, charged to
                # the stage that was running if the mail
                # fails part-way (see the except below).
                stage = ""
                stage_started = item_started
                try:
                    container = str(item.locator.get("path", ""))
                    locator_json = json.dumps(
                        item.locator, ensure_ascii=False)
                    stage = "unchanged"
                    stage_started = time.monotonic()
                    raw_hash = (raw_content_hash(item.raw)
                                if item.raw else "")
                    # Byte-identical original: the stored parse
                    # is necessarily still right, so only the
                    # location is re-checked below.  This is
                    # what a rescan of an unchanged mailbox
                    # mostly is; parsing every mail again
                    # (charset scoring, header decode, upsert
                    # comparisons) was the bulk of the
                    # 50-minute normal scan.  The lookup is a
                    # short locked SELECT; parsing stays
                    # outside the lock, as before.
                    message_id = None
                    unchanged_case_id = None
                    location_current = False
                    eligible = False
                    if raw_hash:
                        with self.lock:
                            found_unchanged, eligible = \
                                self._unchanged_message_id(
                                    item.raw, raw_hash,
                                    source.id, item.folder_path,
                                    container, locator_json)
                        if found_unchanged is not None:
                            (message_id, unchanged_case_id,
                             location_current) = found_unchanged
                    boundary = time.monotonic()
                    timing.unchanged_seconds += \
                        boundary - stage_started
                    stage_started = boundary
                    if message_id is not None:
                        timing.skipped += 1
                    else:
                        timing.reparsed += 1
                        if not eligible:
                            timing.not_eligible += 1
                    parsed = None
                    if message_id is None:
                        stage = "parse"
                        parsed = item.parsed \
                            if item.parsed is not None else \
                            parse_raw_mail(item.raw or b"")
                        identity, thread, content_hash = \
                            identity_and_thread(parsed)
                        boundary = time.monotonic()
                        timing.parse_seconds += \
                            boundary - stage_started
                        stage_started = boundary
                    stage = "write"
                    # Unchanged mail whose location row already
                    # matches needs no write at all.  Title
                    # repair still runs once per case on a
                    # normal scan; a quick scan leaves it to
                    # the next normal scan, as it leaves the
                    # missing judgement.
                    title_pending = (
                        parsed is None and not quick
                        and unchanged_case_id is not None
                        and (self._title_synced_cases is None
                             or unchanged_case_id
                             not in self._title_synced_cases))
                    if parsed is None and location_current \
                            and not title_pending:
                        is_new = False
                        timing.write_seconds += \
                            time.monotonic() - stage_started
                        stage = ""
                        seen_locations.add(
                            (message_id, item.folder_path,
                             container))
                        found += 1
                        timing.found = found
                        updated += 1
                        if found % 20 == 0:
                            report(found, total, current=current)
                            last_report = time.monotonic()
                        continue
                    with self._scan_write_txn():
                        self.conn.execute("SAVEPOINT scan_item")
                        if parsed is not None:
                            message_id, is_new = self._upsert_message(
                                identity, thread, content_hash, parsed,
                                item.folder_path, source_id=source.id,
                                locator_json=locator_json,
                                raw_hash=raw_hash)
                        else:
                            is_new = False
                            # A stale stored title is still
                            # repaired on rescan, once per case.
                            if title_pending:
                                self._sync_case_title(
                                    unchanged_case_id)
                                if self._title_synced_cases \
                                        is not None:
                                    self._title_synced_cases.add(
                                        unchanged_case_id)
                        # Conditional update: an unchanged
                        # location row is not rewritten (the old
                        # form updated every row and its unread
                        # last_seen_at on every scan, dirtying
                        # the whole locations table each time).
                        cur = self.conn.execute(
                            """
                            INSERT INTO locations(message_id, source_id, folder_path,
                                                  container, locator_json, present, last_seen_at)
                            VALUES (?, ?, ?, ?, ?, 1, ?)
                            ON CONFLICT(message_id, source_id, folder_path, container)
                            DO UPDATE SET locator_json = excluded.locator_json,
                                          present = 1
                            WHERE locations.locator_json != excluded.locator_json
                               OR locations.present != 1
                            """,
                            (message_id, source.id, item.folder_path, container,
                             locator_json, started))
                        if cur.rowcount:
                            location_changes += cur.rowcount
                            self._clear_search_cache()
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
                    timing.write_seconds += \
                        time.monotonic() - stage_started
                    stage = ""
                except Exception as exc:
                    # Charge the interrupted stage, so a scan
                    # full of broken mail still shows where
                    # its time went.
                    if stage:
                        elapsed = \
                            time.monotonic() - stage_started
                        if stage == "unchanged":
                            timing.unchanged_seconds += elapsed
                        elif stage == "parse":
                            timing.parse_seconds += elapsed
                        else:
                            timing.write_seconds += elapsed
                    # One broken message must not abort the whole scan.
                    with self.lock:
                        try:
                            self.conn.execute("ROLLBACK TO scan_item")
                            self.conn.execute("RELEASE scan_item")
                        except sqlite3.Error:
                            self.conn.rollback()
                    errors.append(f"{item.locator.get('path', item.folder_path)}: {exc}")
                    timing.errors = len(errors)
                    continue
                seen_locations.add((message_id, item.folder_path, container))
                found += 1
                timing.found = found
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
            timing.errors = len(errors)
        except Exception as exc:
            # A scanner dying part-way (a PST that stops
            # parsing, a drive that vanishes mid-walk) is an
            # unread remainder, not a completed scan: record
            # it so the missing judgement below is skipped and
            # the reason stays in the result, instead of the
            # scan crashing with nothing recorded.
            errors.append(f"{source.name}: {exc}")
            timing.errors = len(errors)
        finally:
            if iterator is not None:
                close = getattr(iterator, "close", None)
                if close is not None:
                    close()
        cancelled = cancelled or self._scan_cancelled(session)
        # The scanner may have appended errors directly.
        timing.errors = len(errors)
        write_started = time.monotonic()
        try:
            with self.lock:
                self.conn.commit()
        finally:
            timing.write_seconds += \
                time.monotonic() - write_started
        missing = 0
        missing_started = False
        # When anything failed to read (source gone, drive not
        # connected, one broken file), locations that were not
        # seen this time may simply be unread, not deleted.
        # Marking them missing could lead to deleting their
        # records, so skip the missing judgement entirely.
        # The judgement touches every location row; collect the
        # missing ids on a read connection and update in chunks
        # that release the store lock in between, so the list
        # page and progress stay responsive at scan end too.
        if since is None and not errors and not cancelled:
            missing_started = True
            timing.missing_ran = True
            missing_timing_started = time.monotonic()
            try:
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
                    if self._scan_cancelled(session):
                        cancelled = True
                        break
                    chunk = missing_ids[offset:offset + 1000]
                    with self._scan_write_txn():
                        self.conn.executemany(
                            "UPDATE locations SET present = 0 WHERE id = ?",
                            [(i,) for i in chunk])
                        self.conn.commit()
                    missing += len(chunk)
                    report(found, total, current="欠落判定中")
            finally:
                timing.missing_seconds += \
                    time.monotonic() - missing_timing_started
        self._title_synced_cases = None
        finish_started = time.monotonic()
        result = (f"検出 {fmt_num(found)} 通 / 新規 {fmt_num(new_messages)} 通 / "
                  f"既存 {fmt_num(updated)} 通 / "
                  f"見つからなくなった場所 {fmt_num(missing)} 件")
        if quick:
            result = "クイックスキャン: " + result
        if errors:
            result += f" / エラー {len(errors)} 件: " + "; ".join(errors[:5])
            if len(errors) > 5:
                result += f" (ほか {len(errors) - 5} 件)"
            if since is None:
                result += " / エラーのため欠落判定は行っていません"
        if warnings:
            result += (f" / 警告 {len(warnings)} 件: "
                       + "; ".join(warnings[:5]))
            if len(warnings) > 5:
                result += f" (ほか {len(warnings) - 5} 件)"
        cancelled = cancelled or self._scan_cancelled(session)
        if cancelled:
            result += (" / 操作を優先するため定期クイックスキャンを"
                       "中止しました")
            if since is None:
                result += (" / 欠落判定は途中で中止しました"
                           if missing_started else
                           " / 欠落判定は行っていません")
        # Only advance the quick-scan basis when the scan completed
        # without errors and was not stopped for an operation;
        # otherwise files that could not be read this time would
        # fall behind the basis and quick scans would skip them
        # for good.
        finished_at = now_iso()
        duration_seconds = time.monotonic() - scan_started
        # The full/quick records note when the scan ended and how
        # long it took, errors included: the result text carries
        # the error count, so an errored run is not shown as a
        # clean completion.  Only the quick-scan basis
        # (last_scan_at) stays put on errors and on a stopped
        # automatic scan, as before.
        kind = "quick" if quick else "full"
        with self._scan_write_txn():
            self.conn.execute(
                "UPDATE sources SET last_scan_at = ?, "
                "last_scan_result = ?, "
                f"last_{kind}_scan_at = ?, "
                f"last_{kind}_scan_seconds = ?, "
                f"last_{kind}_scan_result = ? WHERE id = ?",
                (started if not errors and not cancelled
                  else source.last_scan_at,
                 result, finished_at, duration_seconds, result,
                 source.id))
            self.conn.commit()
        # A scan can grow the -wal file by a lot; fold it back now
        # instead of leaving it until the next checkpoint.
        self.checkpoint_wal()
        self._scan_cache_bookkeeping(
            self._scan_content_changed,
            location_changes + missing,
            self._scan_title_changed)
        timing.finish_seconds += \
            time.monotonic() - finish_started
        return {"source": source.name, "found": found, "new": new_messages,
                "updated": updated, "missing_locations": missing,
                "errors": errors, "warnings": warnings,
                "quick": quick, "cancelled": cancelled,
                "finished_at": finished_at,
                "duration_seconds": duration_seconds}

    def scan_all(self, progress=None, quick: bool = False,
                 automatic: bool = False,
                 _session: dict | None = None) -> list[dict]:
        # One session spans every source, so an exclusive
        # operation cannot slip in between sources and then
        # collide with the next source's scan; a stopped
        # automatic scan reports each remaining source as
        # cancelled without reading it.
        own_session = _session is None
        session = (self.begin_scan_session(automatic)
                   if own_session else _session)
        previous = getattr(self._scan_local, "session", None)
        self._scan_local.session = session
        try:
            return [self.scan_source(
                        s, progress=progress, quick=quick,
                        _session=session)
                    for s in self.list_sources() if s.enabled]
        finally:
            self._scan_local.session = previous
            if own_session:
                self.end_scan_session(session)

    def _unchanged_message_id(
            self, raw: bytes, raw_hash: str,
            source_id: int = 0, folder_path: str = "",
            container: str = "", locator_json: str = ""
            ) -> tuple[tuple[int, int, bool] | None, bool]:
        """((message id, case id, location current) or None,
        had a Message-ID).

        The first value is set when these exact bytes were
        parsed before.  Caller holds the lock.  The record is
        found by Message-ID identity (including the derived
        keys a reused Message-ID gets), so no extra index is
        needed; mail without a Message-ID always re-parses,
        as its identity is the content itself.  The location
        flag says the stored location row already matches
        this scan's exactly, so the caller can skip the write
        transaction entirely: re-checking a changed
        container's 230,000 unchanged mails used to pay a
        savepoint, a conditional insert, and batch commits
        for every one of them although nothing was written.
        The second value only feeds the scan timing
        breakdown, separating mail that could have been
        skipped from mail that never can."""
        message_id = _raw_message_id(raw)
        if not message_id:
            return None, False
        base = f"mid:{message_id}"
        for row in self.conn.execute(
                "SELECT id, case_id, raw_hash FROM messages "
                "WHERE identity_key = ? OR (identity_key > ? "
                "AND identity_key < ?)",
                (base, base + "#", base + "#\uffff")):
            if row["raw_hash"] and row["raw_hash"] == raw_hash:
                location_current = False
                if source_id:
                    loc = self.conn.execute(
                        "SELECT locator_json, present FROM locations "
                        "WHERE message_id = ? AND source_id = ? "
                        "AND folder_path = ? AND container = ?",
                        (int(row["id"]), source_id, folder_path,
                         container)).fetchone()
                    location_current = bool(
                        loc and loc["present"] == 1
                        and loc["locator_json"] == locator_json)
                return (int(row["id"]), int(row["case_id"]),
                        location_current), True
        return None, True

    def _upsert_message(self, identity: str, thread: str, content_hash: str,
                        parsed: ParsedMail,
                        folder_path: str = "", source_id: int = 0,
                        locator_json: str = "",
                        raw_hash: str = "") -> tuple[int, bool]:
        self._clear_search_cache()
        row = self.conn.execute(
            "SELECT * FROM messages WHERE identity_key = ?", (identity,)).fetchone()
        if row is None and not parsed.message_id:
            # A record imported before the content hash covered
            # recipients, attachments, and the whole body sits
            # under the legacy hash.  If it is this very mail,
            # move it to the new identity in place (case, tags,
            # and memo stay); if it is a different mail that
            # only collided under the old hash, leave it and
            # insert this one separately below, so the pair
            # that was collapsed into one record splits on the
            # next scan that reads both.
            legacy_identity = f"hash:{legacy_content_hash(parsed)}"
            if legacy_identity != identity:
                legacy_row = self.conn.execute(
                    "SELECT * FROM messages WHERE identity_key = ?",
                    (legacy_identity,)).fetchone()
                if legacy_row is not None and parsed_matches_stored(
                        parsed, dict(legacy_row)):
                    self.conn.execute(
                        "UPDATE messages SET identity_key = ? "
                        "WHERE id = ?", (identity, legacy_row["id"]))
                    # The case thread key is the same legacy hash
                    # for a thread of its own; follow the rename
                    # unless another case already holds the new
                    # key.
                    self.conn.execute(
                        "UPDATE cases SET thread_key = ? "
                        "WHERE id = ? AND thread_key = ? "
                        "AND NOT EXISTS (SELECT 1 FROM cases "
                        "WHERE thread_key = ?)",
                        (identity, legacy_row["case_id"],
                         legacy_identity, identity))
                    row = self.conn.execute(
                        "SELECT * FROM messages WHERE id = ?",
                        (legacy_row["id"],)).fetchone()
                elif legacy_row is not None and locator_json \
                        and source_id:
                    # This physical mail was recorded as a
                    # location of the colliding record; it is
                    # about to get its own record, so the stale
                    # location goes now instead of waiting for
                    # a full scan's missing judgement (a quick
                    # scan never runs one).
                    self.conn.execute(
                        "DELETE FROM locations WHERE message_id = ? "
                        "AND source_id = ? AND locator_json = ?",
                        (legacy_row["id"], source_id, locator_json))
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
                                     snippet, attachments_json, first_seen_at, last_seen_at,
                                     raw_hash)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (identity, parsed.message_id, content_hash, case_id, parsed.subject,
                 parsed.sender, parsed.recipients, parsed.to, parsed.cc,
                 headers_json, parsed.date_iso, parsed.body_text,
                 '', attachments_json, now_iso(), now_iso(), raw_hash))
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
            self._scan_content_changed += 1
            return message_id, True
        message_id = int(row["id"])
        # Only fields the FTS index holds count as changed; a
        # content-hash difference alone (the hash basis widened,
        # or only an attachment changed) must not rewrite the
        # index entry for every mail on the first rescan.
        changed = (row["subject"] != parsed.subject or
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
            # A stale-format hash is refreshed on its own, cheaply.
            if row["content_hash"] != content_hash or (
                    raw_hash and row["raw_hash"] != raw_hash):
                self.conn.execute(
                    "UPDATE messages SET content_hash = ?, "
                    "raw_hash = CASE WHEN ? != '' THEN ? "
                    "ELSE raw_hash END WHERE id = ?",
                    (content_hash, raw_hash, raw_hash, message_id))
            # Once per case per scan is enough: a new or
            # changed mail in the same case syncs again itself,
            # and an unchanged mail cannot move the title.
            case_id = int(row["case_id"])
            if self._title_synced_cases is None or \
                    case_id not in self._title_synced_cases:
                self._sync_case_title(case_id)
                if self._title_synced_cases is not None:
                    self._title_synced_cases.add(case_id)
            return message_id, False
        self.conn.execute(
            """
            UPDATE messages SET content_hash = ?, subject = ?, sender = ?,
                   recipients = ?, to_text = ?, cc_text = ?, headers_json = ?,
                   date_iso = ?, body_text = ?, snippet = ?,
                   attachments_json = ?, last_seen_at = ?,
                   raw_hash = CASE WHEN ? != '' THEN ? ELSE raw_hash END
            WHERE id = ?
            """,
            (content_hash, parsed.subject, parsed.sender, parsed.recipients,
             parsed.to, parsed.cc, headers_json,
             parsed.date_iso, parsed.body_text, '', attachments_json,
             now_iso(), raw_hash, raw_hash, message_id))
        if changed:
            self._fts_upsert(
                message_id, parsed,
                old=(row["subject"], row["sender"], row["recipients"],
                     row["body_text"]))
        self._sync_case_title(int(row["case_id"]))
        self._scan_content_changed += 1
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
            # Deadline and required-literal checks around the
            # match: the literal shortcut keeps the regex itself
            # off rows that cannot match, and the deadline bounds
            # the whole query (see the regex safety notes).
            # Raising here aborts the query; the caller converts
            # it back to RegexTimeoutError via the thread flag.
            if regex_deadline_exceeded():
                raise RegexTimeoutError(regex_timeout_message())
            if not regex_literal_present(
                    pat, val, not (flags & re.IGNORECASE)):
                return 0
            key = (pat, flags)
            rx = self._regex_cache.get(key)
            if rx is None:
                if len(self._regex_cache) > 64:
                    self._regex_cache.clear()
                rx = re.compile(pat, flags)
                self._regex_cache[key] = rx
            matched = rx.search(val) is not None
            if regex_deadline_exceeded():
                raise RegexTimeoutError(regex_timeout_message())
            return 1 if matched else 0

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
                    if regex_search(value, text,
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
                        hits.append(regex_search(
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

        def attachment_match(attachments_json, value, regex,
                             case_sensitive, exact):
            # Judged against file names only, one name at a
            # time -- the same meaning the scan-time tag rules
            # use.  The partial match used to run LIKE over the
            # whole attachments JSON, so a term could hit the
            # content type, the size digits, or the JSON syntax
            # itself in search while never matching at scan time.
            try:
                items = json.loads(attachments_json or "[]")
            except (ValueError, TypeError):
                return 0
            for item in items if isinstance(items, list) else []:
                name = str(item.get("name", "")) \
                    if isinstance(item, dict) else ""
                if regex:
                    if regex_search(
                            value, name,
                            0 if case_sensitive else re.I):
                        return 1
                elif exact:
                    if (name == value if case_sensitive
                            else name.lower() == value.lower()):
                        return 1
                elif (value in name if case_sensitive
                        else value.lower() in name.lower()):
                    return 1
            return 0

        conn.create_function("ATTACHMENTMATCH", 5, attachment_match)
        conn.create_function(
            "ATTACHMENTEXACT", 3,
            lambda aj, value, cs: attachment_match(aj, value, 0, cs, 1))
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

    # Idle read connections retained for reuse.  Each carries
    # a 128MB page cache ceiling, so the pool stays small;
    # concurrent borrowers beyond it get a fresh connection
    # that is closed on return instead of retained.
    _READ_POOL_MAX = 4

    def _read_connection(self):
        """A pooled read connection for aggregate/list queries.

        Running these on the store connection meant holding the
        store lock for the whole cold scan, which blocked small
        foreground writes (clearing a new-arrival badge) behind
        it; and a write waiting on the database lock held the
        store lock in turn, blocking the next page.  A separate
        connection reads a WAL snapshot without either lock.
        Background migration/refill write from other connections
        and never move this connection's total_changes, so they
        do not invalidate the aggregate cache either.

        The connection itself is reused (close() returns it):
        a fresh connection has an empty page cache, so every
        search used to re-read the index pages the previous
        search or page had just brought in.  Reuse is safe
        because returning resets it (see
        _release_read_connection); in particular the read
        transaction is rolled back, so the next borrower sees
        current data, not the snapshot the last one held."""
        with self._read_pool_lock:
            conn = (self._read_pool.pop()
                    if self._read_pool else None)
        if conn is None:
            conn = sqlite3.connect(
                str(self.db_path), timeout=30,
                check_same_thread=False)
            conn.row_factory = sqlite3.Row
            try:
                conn.execute("PRAGMA busy_timeout = 30000")
                conn.execute("PRAGMA cache_size = -131072")
                conn.execute("PRAGMA mmap_size = 268435456")
                conn.execute("PRAGMA temp_store = MEMORY")
            except sqlite3.Error:
                pass
            self._register_functions(conn)
        return _PooledReadConnection(self, conn)

    def _release_read_connection(self, conn) -> None:
        """Reset a borrowed read connection and pool it.

        Anything left behind by the borrower -- a regex
        progress handler, an open read transaction holding a
        WAL snapshot, candidate/filter temp tables -- must
        not leak into the next borrower's work.  A connection
        that cannot be reset cleanly is closed instead."""
        try:
            conn.set_progress_handler(None, 0)
            if conn.in_transaction:
                conn.rollback()
            leftovers = conn.execute(
                "SELECT type, name FROM sqlite_temp_master "
                "WHERE type IN ('table', 'view')").fetchall()
            for kind, name in leftovers:
                quoted = '"' + str(name).replace('"', '""') + '"'
                conn.execute(
                    f"DROP {kind.upper()} IF EXISTS temp.{quoted}")
            if conn.in_transaction:
                conn.rollback()
        except sqlite3.Error:
            try:
                conn.close()
            except sqlite3.Error:
                pass
            return
        with self._read_pool_lock:
            keep = (not self._closed
                    and len(self._read_pool) < self._READ_POOL_MAX)
            if keep:
                self._read_pool.append(conn)
        if not keep:
            conn.close()

    @staticmethod
    def _cover_index_ready(conn) -> bool:
        """Whether the subject/sender cover index exists yet.

        It is built in the background on an existing mailbox,
        so searches check and keep the old path until it
        appears; the check itself is one schema lookup."""
        try:
            return conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type = 'index' "
                "AND name = 'idx_messages_cover'").fetchone() \
                is not None
        except sqlite3.Error:
            return False

    @staticmethod
    def _fts_candidate_estimate(conn, match_expr: str,
                                cap: int = 5001) -> int:
        """Candidate count for a MATCH, counted only to cap.

        Route choice (cover-index walk against candidate join)
        needs to know whether a term is common, not its exact
        count, and counting tens of thousands of postings to
        learn that would spend the time being saved.  A
        return of cap means "at least cap"."""
        return int(conn.execute(
            "SELECT COUNT(*) FROM (SELECT 1 FROM messages_fts "
            "WHERE messages_fts MATCH ? LIMIT ?)",
            (match_expr, cap)).fetchone()[0])

    # Newest-mail sample for route choice, and how many of
    # them must match to call a term common without asking
    # the full-text index.  200 of 10,000 is 2 percent, the
    # density at which a 260,000-mail mailbox holds about
    # 5,000 matches, matching the estimate cap above.  The
    # sample is also the whole added cost of a rare term,
    # so it stays at a few milliseconds of index entries.
    _COVER_SAMPLE = 10000
    _COVER_SAMPLE_COMMON = 200

    @classmethod
    def _cover_sample_matches(cls, conn, where: str,
                              params: list) -> int:
        """Matches among the newest sample of the cover index.

        Asking the full-text index whether a term is common
        can itself be the expensive part cold (a common
        address domain's trigram postings), which would spend
        the saving before the cover walk starts.  The cover
        index is prewarmed and sequential, so counting
        matches in its newest entries is cheap; a term common
        in recent mail takes the cover route on that alone.
        A term rare recently but common long ago falls
        through to the capped full-text estimate, so the
        sample never makes that shape slower than before."""
        return int(conn.execute(
            "SELECT COUNT(*) FROM ("
            "SELECT subject, sender, date_iso, case_id "
            "FROM messages INDEXED BY idx_messages_cover "
            "ORDER BY date_iso DESC, id DESC LIMIT ?) m "
            f"WHERE {where}",
            [cls._COVER_SAMPLE] + list(params)).fetchone()[0])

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
        compute_started = time.monotonic()
        try:
            conn = self._read_connection()
            try:
                epoch = self._agg_epoch(conn)
                value = compute(conn)
                epoch_stable = self._agg_epoch(conn) == epoch
            finally:
                conn.close()
            compute_seconds = time.monotonic() - compute_started
            if compute_seconds > 0.5:
                # A slow top page after a detail view or a
                # search is usually one of these recomputes
                # (cache dropped by a write or a finished
                # scan, pages cold).  Name it, so the list
                # breakdown line can be matched to its cause.
                log_timing(
                    "集計再計算", compute_seconds,
                    detail=f"対象 {key[0]}"
                    + (" / スキャン中" if self._scan_active
                       else ""))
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
        if key[0] in ("stats", "count", "all_tags", "tags_by_use",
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
        self._schedule_agg_refill()

    def _scan_cache_bookkeeping(self, content_changed: int,
                                location_changes: int,
                                title_changed: int) -> None:
        """Keep the aggregate cache across a finished scan.

        The scan wrote through the store connection (at
        least the source record), so total_changes moved and
        _cached dropped every entry: the next top page --
        often the automatic reload when a periodic quick
        scan finishes -- recomputed count, stats, tags, and
        the list against cold pages, which is the
        intermittent ten-second top page.  Drop only what
        the scan actually changed and re-baseline, like
        _note_small_write.  A scan that changed nothing
        keeps everything."""
        with self.lock:
            if content_changed:
                drop = ("list", "count", "stats", "all_tags",
                        "tag_counts", "tags_by_use",
                        "tag_status_counts", "tag_ids",
                        "missing_count", "missing_by_folder")
            elif location_changes or title_changed:
                # Locations feed source/folder/missing counts
                # and the list rows; titles feed the rows.
                # Stats and tag tallies do not move.
                drop = ("list", "count", "missing_count",
                        "missing_by_folder")
            else:
                drop = ()
            for key in [k for k in self._agg_cache
                        if k[0] in drop]:
                del self._agg_cache[key]
                self._agg_cache_epoch.pop(key, None)
            self._agg_generation += 1
            self._agg_cache_changes = self.conn.total_changes
            epoch = self._agg_epoch(self.conn)
            for key in self._agg_cache:
                if key in self._agg_cache_epoch:
                    self._agg_cache_epoch[key] = epoch
        if drop:
            self._schedule_agg_refill()

    def _schedule_agg_refill(self) -> None:
        """Refill dropped default aggregates in the
        background, debounced, so the next top page does
        not pay the recompute on the click.  The refill is
        the startup prewarm; entries still cached are
        instant hits, and a page opened meanwhile waits on
        the same computation instead of duplicating it."""
        with self.lock:
            if self._closed or not self.db_path.exists():
                return
            if self._refill_timer is not None:
                self._refill_timer.cancel()
            timer = threading.Timer(1.5, self.start_prewarm)
            timer.daemon = True
            self._refill_timer = timer
            timer.start()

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
            self._schedule_agg_refill()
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
                if self._closed or not self.db_path.exists():
                    return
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
                            and key[11] == "" and key[12] == "has" \
                            and (len(key) <= 13 or not key[13]):
                        snapshot.setdefault("counts", []).append(
                            {"date_from": key[9], "date_to": key[10],
                             # (count, truncated); no query here,
                             # so truncated is always False.
                             "value": value[0]})
                    elif key[0] == "all_tags":
                        snapshot["all_tags"] = value
                    elif key[0] == "tags_by_use":
                        snapshot["tags_by_use"] = [
                            list(pair) for pair in value]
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
                             "", "has")] = (count["value"], False)
            if isinstance(snapshot.get("all_tags"), list):
                entries[("all_tags",)] = snapshot["all_tags"]
            if isinstance(snapshot.get("tags_by_use"), list):
                entries[("tags_by_use",)] = [
                    (str(pair[0]), int(pair[1]))
                    for pair in snapshot["tags_by_use"]
                    if isinstance(pair, (list, tuple))
                    and len(pair) == 2]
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
        pulls the index pages into the OS cache.  Also the
        refill after a write or a scan dropped entries (see
        _schedule_agg_refill): a request that lands while a
        prewarm is running is remembered and rerun after it,
        because the running one may have read the aggregates
        before the drop."""
        with self.lock:
            if self._closed or not self.db_path.exists():
                return
            if self._prewarm_thread is not None \
                    and self._prewarm_thread.is_alive():
                self._prewarm_pending = True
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

    def _prewarm_cover_index(self) -> None:
        """Pull the subject/sender cover index into cache.

        One index-only pass over date/subject/sender brings
        its pages into the OS cache and into the pooled read
        connection that later searches borrow, so the first
        subject/sender search after launch does not pay the
        cold reads.  Once per launch is enough; while the
        index is still being built in the background this is
        a no-op and the build's completion re-runs prewarm."""
        if self._cover_prewarmed or self._scan_active:
            return
        conn = self._read_connection()
        try:
            if not self._cover_index_ready(conn):
                return
            conn.execute(
                "SELECT SUM(length(subject) + length(sender)) "
                "FROM messages INDEXED BY idx_messages_cover"
            ).fetchone()
            self._cover_prewarmed = True
        finally:
            conn.close()

    def _prewarm(self) -> None:
        _lower_thread_priority()
        started = time.monotonic()
        try:
            if self._closed or not self.db_path.exists():
                return
            # Settings through a read connection, not the
            # store connection: a refill timer can fire while
            # the store is being closed, and touching the
            # store connection then is the one unsafe read
            # left in this background path.
            settings = {}
            conn = self._read_connection()
            try:
                settings = {
                    r[0]: r[1] for r in conn.execute(
                        "SELECT key, value FROM settings "
                        "WHERE key IN ('default_date_from', "
                        "'page_size')")}
            finally:
                conn.close()
            today = datetime.now().date()
            date_from = (settings.get("default_date_from", "")
                         or previous_fiscal_year_start(today))
            date_to = today.isoformat()
            try:
                page_size = int(settings.get("page_size", "20"))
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
                ("件名・差出人索引", self._prewarm_cover_index),
                ("統計", lambda: self.stats()),
                ("件数", lambda: self.count_cases(
                    date_from=date_from, date_to=date_to)),
                ("タグ", lambda: self.tags_by_use()),
                # Also run the default first-page list query so
                # its index and message pages are in the OS
                # cache; the rows themselves are not cached.
                ("一覧", lambda: self.list_cases(
                    limit=page_size, date_from=date_from,
                    date_to=date_to)),
            ]
            timings = []
            for label, step in steps:
                if self._closed:
                    return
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
        finally:
            with self.lock:
                pending = self._prewarm_pending
                self._prewarm_pending = False
                if threading.current_thread() \
                        is self._prewarm_thread:
                    self._prewarm_thread = None
            if pending and not self._scan_active:
                self.start_prewarm()

    @staticmethod
    def _tag_selections(tag, tag_group: int = 0) -> list[str]:
        """Selections from the tag field (comma-separated
        plain tags and group:<id> values) plus the legacy
        separate tag_group argument, de-duplicated."""
        selections = parse_tag_selections(tag)
        if tag_group:
            value = f"{TAG_GROUP_VALUE_PREFIX}{int(tag_group)}"
            if value not in selections:
                selections.append(value)
        return selections

    def _tag_combination(self, selections, tag_joiner: str,
                         column: str):
        """SQL predicate and params for the selections
        combined with AND (all) or OR (any).  A group
        selection holds when any tag in the group or its
        subgroups is attached; an empty or unknown group
        never holds.  Negation is the caller's job, so
        not+AND reads "not all of them" and not+OR reads
        "none of them"."""
        predicates = []
        params: list = []
        for selection in selections:
            group_id = parse_tag_group_value(selection)
            if group_id:
                group_tags = self.tags_in_tag_group(group_id)
                if not group_tags:
                    predicates.append("1 = 0")
                else:
                    predicates.append(
                        "(" + " OR ".join(
                            f"HASTAG({column}, ?)"
                            for _ in group_tags) + ")")
                    params.extend(group_tags)
            else:
                predicates.append(f"HASTAG({column}, ?)")
                params.append(selection)
        joiner = "OR" if str(tag_joiner or "").upper() == "OR" \
            else "AND"
        return ("(" + f" {joiner} ".join(predicates) + ")",
                params)

    def _case_where(self, query: str, status: str, source_id: int,
                    folder: str, only_new: bool, only_missing: bool,
                    query_field: str = "all", query_regex: bool = False,
                    date_from: str = "", date_to: str = "",
                    tag: str = "", tag_mode: str = "has",
                    tag_group: int = 0,
                    tag_joiner: str = "AND"):
        clauses: list[str] = []
        params: list = []
        # What each clause is, so the message search can
        # tell a filter that is cheap to materialize first
        # (status, new flag, a positive tag, a date range)
        # from one whose materialization scans every case
        # (folder, source, missing, a negated tag).
        kinds: list[str] = []
        # The date clause is also handed to the message search
        # separately (see _materialize_case_filter): a narrow
        # range can then be built from the date index instead
        # of scanning every case with an EXISTS probe.
        date_clause = ""
        date_start = date_end = ""
        date_param_at = date_param_count = 0
        if status:
            clauses.append("c.status = ?")
            params.append(status)
            kinds.append("status")
        if only_new:
            clauses.append("c.new_flag = 1")
            kinds.append("new")
        # Source and folder filters use a nested EXISTS (case ->
        # its messages -> their locations) rather than a JOIN
        # inside one EXISTS.  The join form let the planner drive
        # from the locations source index and probe messages by
        # id for every location of the source, for every case:
        # counting with a source filter took about two minutes
        # on a synthetic 20,000-case database, against a fraction
        # of a second nested, where each case probes only its
        # own messages (case_id index) and each message only its
        # own locations (message_id index).  The folder filter
        # has the same shape and was only fast by planner luck,
        # so both are pinned to the nested form.
        if source_id:
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m WHERE m.case_id = c.id "
                "AND EXISTS (SELECT 1 FROM locations l "
                "WHERE l.message_id = m.id AND l.source_id = ? "
                "AND l.present = 1))")
            params.append(source_id)
            kinds.append("source")
        if folder:
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m WHERE m.case_id = c.id "
                "AND EXISTS (SELECT 1 FROM locations l "
                "WHERE l.message_id = m.id AND l.folder_path LIKE ? "
                "AND l.present = 1))")
            params.append(f"%{folder}%")
            kinds.append("folder")
        if only_missing:
            kinds.append("missing")
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m WHERE m.case_id = c.id AND NOT EXISTS "
                "(SELECT 1 FROM locations l WHERE l.message_id = m.id AND l.present = 1))")
        if date_from or date_to:
            # Cases with at least one mail in the range, by
            # local calendar date like every other date filter
            # (see local_date_range_utc); this used to add a
            # day of slack on both ends, so the top list and
            # the advanced search disagreed at the edges.  The
            # bounds are precomputed UTC ISO strings so the
            # comparison is a plain range on date_iso and the
            # (case_id, date_iso) index can seek.  The empty
            # string (unknown date) never matches.
            conds, dparams = ["m.date_iso <> ''"], []
            try:
                start, end = local_date_range_utc(date_from, date_to)
            except ValueError:
                # An unparseable bound matched nothing before
                # (date(?) was NULL); keep that.
                return None, [], False
            if start:
                conds.append("m.date_iso >= ?")
                dparams.append(start)
            if end:
                conds.append("m.date_iso < ?")
                dparams.append(end)
            date_clause = (
                "EXISTS (SELECT 1 FROM messages m WHERE m.case_id = c.id AND "
                + " AND ".join(conds) + ")")
            date_start, date_end = start, end
            date_param_at = len(params)
            date_param_count = len(dparams)
            clauses.append(date_clause)
            params.extend(dparams)
            kinds.append("date")
        selections = self._tag_selections(tag, tag_group)
        if selections:
            plain = [t for t in selections
                     if not parse_tag_group_value(t)]
            if tag_mode != "not" and len(plain) == len(selections):
                # Plain tags only: intersect (AND) or union
                # (OR) the cached tagged-id lists, shared
                # between count and list and across requests
                # until something is written.
                id_sets = []
                for one_tag in plain:
                    tagged = self._cached(
                        ("tag_ids", one_tag), lambda conn,
                        one_tag=one_tag: [
                            int(r[0]) for r in conn.execute(
                                "SELECT id, tags FROM cases "
                                "WHERE tags <> ''").fetchall()
                            if one_tag in parse_tags(r[1])])
                    id_sets.append(set(tagged))
                if str(tag_joiner or "").upper() == "OR":
                    combined_ids = set().union(*id_sets)
                else:
                    combined_ids = set.intersection(*id_sets)
                if not combined_ids:
                    return None, [], False
                if len(combined_ids) <= 900:
                    ordered = sorted(combined_ids)
                    clauses.append(
                        "c.id IN ("
                        + ",".join("?" * len(ordered)) + ")")
                    params.extend(ordered)
                else:
                    # Past a few hundred ids a subquery beats
                    # a variable list (and older SQLite builds
                    # cap variables far below a big union).
                    clause, clause_params = \
                        self._tag_combination(
                            selections, tag_joiner, "tags")
                    clauses.append(
                        "c.id IN (SELECT id FROM cases "
                        "WHERE tags <> '' AND (" + clause + "))")
                    params.extend(clause_params)
            elif tag_mode == "not":
                # Cases outside the combination are the
                # majority, so an id list would be huge;
                # test membership per case instead
                # (parse_tags is cached per tag string).
                clause, clause_params = self._tag_combination(
                    selections, tag_joiner, "c.tags")
                clauses.append("NOT " + clause)
                params.extend(clause_params)
            else:
                # A group is involved: a subquery, not an IN
                # list of case ids, for the same variable
                # limit reason as above.
                clause, clause_params = self._tag_combination(
                    selections, tag_joiner, "tags")
                clauses.append(
                    "c.id IN (SELECT id FROM cases "
                    "WHERE tags <> '' AND (" + clause + "))")
                params.extend(clause_params)
            kinds.append(
                "tag_not" if tag_mode == "not" else "tag")
        truncated = False
        if query:
            # The other filters go into the message search, so
            # they apply before its cap instead of after: the
            # cap used to keep the newest matches overall and
            # then drop the ones outside the date/status range,
            # pushing recent in-range cases out of both the
            # count and the list without a word.  The filter
            # is case-level (a case qualifies when it satisfies
            # the clauses, exactly as the outer query judges),
            # so the meaning of each filter is unchanged.
            case_filter = None
            if clauses:
                other_clauses = [c for c in clauses
                                 if c != date_clause]
                other_params = (
                    params[:date_param_at]
                    + params[date_param_at + date_param_count:])
                # Folder/source clauses can be built from
                # the locations side instead of scanning
                # every case (see _materialize_case_filter);
                # hand over that split too.  Params are
                # positional, so walk clauses and kinds
                # together counting each clause's params.
                location_conds: list[str] = []
                location_params: list = []
                rest_clauses: list[str] = []
                rest_params: list = []
                at = 0
                for clause, kind in zip(clauses, kinds):
                    count = clause.count("?")
                    clause_params = params[at:at + count]
                    at += count
                    if kind == "source":
                        location_conds.append("l.source_id = ?")
                        location_params.extend(clause_params)
                    elif kind == "folder":
                        location_conds.append(
                            "l.folder_path LIKE ?")
                        location_params.extend(clause_params)
                    else:
                        rest_clauses.append(clause)
                        rest_params.extend(clause_params)
                case_filter = {
                    "clause": " AND ".join(clauses),
                    "params": list(params),
                    "other_clause": " AND ".join(other_clauses),
                    "other_params": other_params,
                    "date_start": date_start,
                    "date_end": date_end,
                    "kinds": list(kinds),
                    "location_clause": " AND ".join(location_conds),
                    "location_params": location_params,
                    "rest_clause": " AND ".join(rest_clauses),
                    "rest_params": rest_params,
                }
            message_ids, case_ids, truncated = \
                self._search_message_ids(
                    query, query_field, query_regex,
                    case_filter=case_filter)
            if not message_ids:
                return None, [], truncated
            # The search already knows each match's case, so
            # the outer query takes case ids directly instead
            # of looking every matching message row up again
            # (twice: once for the count, once for the list).
            placeholders = ",".join("?" * len(case_ids))
            clauses.append(f"c.id IN ({placeholders})")
            params.extend(case_ids)
        where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        return where, params, truncated

    def search_cases(self, cond: dict, limit: int = 500,
                     light: bool = False, meta: dict | None = None):
        """Advanced search. cond keys: keyword, subject, sender, recipients,
        body, attachment, folder, date_from, date_to, status,
        tag (comma-separated plain tags and group:<id>
        selections) with tag_mode ('has' default, or 'not')
        and tag_joiner ('AND' default for all of them, 'OR'
        for any of them; not+AND is "not all", not+OR is
        "none"), has_attachment, only_new,
        only_missing, joiner ('AND'/'OR'),
        regex (bool), case_sensitive (bool), per-field match
        modes '<field>_match' / 'header_value_match' ('partial'
        default, or 'exact'; regex takes precedence over the mode),
        and per-field term joiners '<field>_terms_joiner' /
        'header_value_terms_joiner' ('AND' default, or 'OR') for
        the space-separated terms of a multi_terms condition
        (see cond_terms; a regex stays one whole pattern).
        Returns case rows with match_count. Raises ValueError on a
        bad regex.  With light=True only id and new_flag come
        back, without match counts or per-case detail lookups:
        the condition-based bulk operations ask for up to
        100,000 cases and only need the ids, and fetching a
        message count and first/latest subject for every one
        of them was pure waste on the preview step.  One row
        past the limit is fetched so meta['truncated'] can say
        whether the limit actually cut anything off; screens
        that show a count must not present a capped set as the
        whole result."""
        started = time.monotonic()
        fetch_limit = limit + 1
        diag: dict = {"path": "", "candidates": None,
                      "candidates_estimate": None,
                      "cand_seconds": 0.0, "folder_seconds": 0.0,
                      "finish_seconds": 0.0}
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
                validate_regex_pattern(value)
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
            searches take minutes.

            A regex is one whole pattern, so it narrows only
            through a required literal substring extracted from
            it (see regex_required_literal): every match contains
            that literal, so the index candidates are a superset
            of the matches and the regex still decides.  This
            also keeps a slow pattern off rows that cannot
            match.  Never covered."""
            if use_regex:
                literal = regex_required_literal(terms[0]) if terms else ""
                if not indexable(literal):
                    return None, False
                phrase = '"' + literal.replace('"', '""') + '"'
                return ("(" + " OR ".join(
                    f"{c} : {phrase}" for c in columns) + ")"), False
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
        # The same conditions in the form used when the
        # filtered cases/messages drive the search (see
        # run_direct): an exclude condition judges the one
        # mail directly instead of building the FTS
        # anti-join list of every excluded mail, and the
        # folder condition probes that mail's locations
        # instead of listing every mail in the folder.
        # Both forms are the definition of the condition,
        # so the result is the same either way.
        parts_direct: list[tuple[str, list]] = []
        # Which field each part judges, so a search made only
        # of subject/sender conditions can take the cover
        # index routes below.
        part_fields: list[str] = []
        folder_spec: dict | None = None

        def add_part(sql, params, fts_expr, covered,
                     direct_sql=None, direct_params=None,
                     field=""):
            parts.append((sql, params, fts_expr, covered))
            parts_direct.append((
                sql if direct_sql is None else direct_sql,
                params if direct_params is None
                else direct_params))
            part_fields.append(field)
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
                direct_sql, direct_params = f"NOT ({sql})", params
                sql, params = negate(
                    "keyword", sql, params, keyword_terms,
                    ["subject", "sender", "recipients", "body_text"])
                add_part(sql, params, None, False,
                         direct_sql, direct_params,
                         field="keyword")
            else:
                fts_expr, covered = fts_narrowing(
                    "keyword", keyword_terms,
                    ["subject", "sender", "recipients", "body_text"])
                add_part(sql, params, fts_expr, covered,
                         field="keyword")
        for key, column in field_map.items():
            terms = cond_terms(cond, key)
            if not terms:
                continue
            if key == "attachment":
                # Every mode judges file names only (see
                # ATTACHMENTMATCH), matching the scan-time rule
                # judgement; the partial/regex forms used to run
                # over the whole attachments JSON here.
                if use_regex:
                    validate_regex_pattern(terms[0])
                sql, params = combine(
                    [("ATTACHMENTMATCH(m.attachments_json, ?, ?, ?, ?)",
                      [term, 1 if use_regex else 0,
                       1 if case_sensitive else 0,
                       1 if exact_mode(key) else 0])
                     for term in terms],
                    cond_terms_joiner(cond, key))
                if exclude_mode(key):
                    direct_sql, direct_params = \
                        f"NOT ({sql})", params
                    sql, params = negate(key, sql, params, terms, [])
                    add_part(sql, params, None, False,
                             direct_sql, direct_params,
                             field=key)
                else:
                    # Skip the JSON parse for the majority of
                    # mail that has no attachment at all.
                    sql = ("(m.attachments_json != '[]' AND "
                           f"({sql}))")
                    add_part(sql, params, None, False, field=key)
                continue
            sql, params = combine(
                [expr(column, term, exact_mode(key)) for term in terms],
                cond_terms_joiner(cond, key))
            if exclude_mode(key):
                # To/Cc cannot use the recipients anti-join: a
                # term present only in Cc must not exclude a
                # mail whose To lacks it.  Positive parts still
                # narrow the candidates this is verified on.
                fts_columns = ([{"body": "body_text"}.get(key, key)]
                               if key in ("subject", "sender",
                                          "recipients", "body")
                               else [])
                direct_sql, direct_params = f"NOT ({sql})", params
                sql, params = negate(key, sql, params, terms,
                                     fts_columns)
                add_part(sql, params, None, False,
                         direct_sql, direct_params, field=key)
                continue
            fts_expr, covered = (None, False)
            if key in ("subject", "sender", "recipients", "body"):
                fts_expr, covered = fts_narrowing(
                    key, terms, [{"body": "body_text"}.get(key, key)])
            elif key in ("to", "cc"):
                # The FTS recipients column holds To and Cc
                # together, so it narrows a To-only or Cc-only
                # condition to a superset of the matches; the
                # to_text/cc_text clause above still decides,
                # which is why this is never "covered".  Without
                # it a To condition scanned every message row
                # of a multi-GB database, bodies included.
                fts_expr, _covered = fts_narrowing(
                    key, terms, ["recipients"])
                covered = False
            add_part(sql, params, fts_expr, covered, field=key)
        header_name = (cond.get("header_name") or "").strip()
        header_terms = cond_terms(cond, "header_value")
        if header_name and header_terms:
            if not re.fullmatch(r"[!#$%&'*+\-.^_`|~0-9A-Za-z]+", header_name):
                raise ValueError(f"ヘッダ名が不正です: {header_name}")
            if use_regex:
                validate_regex_pattern(header_terms[0])
            header_sql = \
                "HEADERMATCHTERMS(m.headers_json, ?, ?, ?, ?, ?, ?)"
            if exclude_mode("header_value"):
                header_sql = f"NOT ({header_sql})"
            add_part(
                header_sql,
                [header_name, json.dumps(header_terms, ensure_ascii=False),
                 cond_terms_joiner(cond, "header_value"),
                 1 if use_regex else 0,
                 1 if case_sensitive else 0,
                 1 if exact_mode("header_value") else 0], None, False,
                field="header_value")
        folder_terms = cond_terms(cond, "folder")
        if folder_terms:
            inner, params = combine(
                [expr("l.folder_path", term, exact_mode("folder"))
                 for term in folder_terms],
                cond_terms_joiner(cond, "folder"))
            # IN over the small locations table, materialized
            # once, instead of an EXISTS probe per message row:
            # the EXISTS form made the planner scan every
            # message of a multi-GB database to test it.  Terms
            # are still judged against one folder path, since
            # the inner clause applies to a single location row.
            # Only locations where the original still is count:
            # a folder the mail was moved out of (present = 0)
            # used to match here while the top list and the
            # scan-time judgement never saw it.
            neg = "NOT " if exclude_mode("folder") else ""
            # The matching message ids go into a temp table
            # once (see _search_cases_run): as a list
            # subquery the planner re-scanned every location
            # for each case the status/tag filter picked,
            # which took seconds when the folder was common
            # and the other filter narrow.  Probing the temp
            # table by id keeps the meaning, OR joining
            # included.
            folder_spec = {"inner": inner, "params": params}
            folder_sql = f"m.id {neg}IN (SELECT mid FROM folder_ids)"
            direct_sql = (
                f"{neg}EXISTS (SELECT 1 FROM locations l "
                f"WHERE l.message_id = m.id AND l.present = 1 "
                f"AND ({inner}))")
            add_part(folder_sql, [], None, False,
                     direct_sql, params, field="folder")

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
        msg_where_kinds: list[str] = []
        if cond.get("date_from") or cond.get("date_to"):
            # Local calendar dates, like every other date
            # filter (see local_date_range_utc); the plain
            # UTC-date comparison put a 00:30 Japan-time mail
            # on the previous day.
            try:
                start, end = local_date_range_utc(
                    cond.get("date_from", ""), cond.get("date_to", ""))
            except ValueError:
                msg_where.append("1 = 0")
                msg_where_kinds.append("date")
            else:
                if start:
                    msg_where.append("m.date_iso >= ?")
                    msg_params.append(start)
                    msg_where_kinds.append("date")
                if end:
                    msg_where.append("m.date_iso < ?")
                    msg_params.append(end)
                    msg_where_kinds.append("date")
        if cond.get("status"):
            case_where.append("c.status = ?")
            case_params.append(cond["status"])
        selections = self._tag_selections(
            cond.get("tags") or cond.get("tag", ""),
            int(cond.get("tag_group") or 0))
        if selections:
            # Exact tag membership, combined all/any and
            # optionally negated.  The uncorrelated subquery
            # is materialized once instead of testing HASTAG
            # for every joined mail.
            clause, clause_params = self._tag_combination(
                selections, cond.get("tag_joiner", "AND"),
                "tags")
            neg = "NOT " if cond.get("tag_mode") == "not" else ""
            case_where.append(
                f"c.id {neg}IN (SELECT id FROM cases "
                "WHERE tags <> '' AND (" + clause + "))")
            case_params.extend(clause_params)
        if cond.get("has_attachment"):
            msg_where.append("m.attachments_json != '[]'")
            msg_where_kinds.append("attachment")
        if cond.get("only_new"):
            case_where.append("c.new_flag = 1")
        if cond.get("only_missing"):
            msg_where.append(
                "NOT EXISTS (SELECT 1 FROM locations l "
                "WHERE l.message_id = m.id AND l.present = 1)")
            msg_where_kinds.append("missing")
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
        # A single condition narrows even under OR joining:
        # there is no other condition that could match outside
        # the candidates.
        if (joiner == "AND" or len(parts) == 1) \
                and self.fts and self.fts_trigram:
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

        # Why this search may scan every message, for the
        # screen to say so instead of just being slow: the
        # trigram index needs 3+ characters, arbitrary headers
        # live in a compressed blob no index covers, and
        # attachment names are only narrowed to mail that has
        # an attachment (partial index).  When another AND
        # condition narrowed the candidates, none of these scan
        # the whole mailbox, so the screen shows the note only
        # when candidate_match is empty.
        full_scan_reasons: list[str] = []
        if header_name and header_terms:
            full_scan_reasons.append("任意ヘッダの条件")
        if cond_terms(cond, "attachment") \
                and not exclude_mode("attachment"):
            full_scan_reasons.append(
                "添付ファイル名の条件 (添付のあるメールだけを走査)")
        for key in ("keyword", "subject", "sender", "to", "cc",
                    "recipients", "body"):
            terms = cond_terms(cond, key)
            if not terms or exclude_mode(key):
                continue
            if use_regex:
                if not indexable(regex_required_literal(terms[0])):
                    full_scan_reasons.append(
                        "必須の文字列を切り出せない正規表現")
            elif exact_mode(key):
                full_scan_reasons.append("完全一致の条件")
            elif any(len(term) < 3 for term in terms):
                full_scan_reasons.append(
                    "2文字以下の検索語 (索引は3文字以上で有効)")
        if joiner == "OR" and len(parts) > 1:
            full_scan_reasons.append("OR組み合わせ")
        full_scan_reasons = list(dict.fromkeys(full_scan_reasons))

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

        def run(conn, use_candidates: bool, cand_count: int = 0):
            clauses, params = build_where(use_candidates)
            # Phase 1 picks the cases only.  Selecting c.* and the
            # per-case subqueries in the same query made SQLite
            # evaluate them for every matching group before the
            # LIMIT, which dominated common-term searches.
            picked_cols = ("c.id AS cid, c.new_flag AS new_flag"
                           if light else
                           "c.id AS cid, COUNT(m.id) AS match_count")
            if use_candidates and cand_count <= 10000:
                # Few candidates: drive from them.  The plain
                # join form scans the whole messages case index
                # probing the temp table, which on a multi-GB
                # database took seconds to minutes even when the
                # index had already narrowed the search to a
                # handful of mails.  CROSS JOIN pins the order.
                # With many candidates the scan-and-probe form
                # wins again, so it stays for those.
                sql = (f"SELECT {picked_cols} FROM cand f "
                       "CROSS JOIN messages m ON m.id = f.mid "
                       "CROSS JOIN cases c ON c.id = m.case_id")
            else:
                join = (" JOIN cand f ON f.mid = m.id"
                        if use_candidates else "")
                sql = (f"SELECT {picked_cols} "
                       "FROM cases c JOIN messages m "
                       "ON m.case_id = c.id" + join)
            if clauses:
                sql += " WHERE " + " AND ".join(clauses)
            sql += (" GROUP BY c.id ORDER BY c.last_message_at DESC, "
                    "c.id DESC LIMIT ?")
            picked = conn.execute(sql, params + [fetch_limit]).fetchall()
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
            if msg_where and not case_where and (
                    cond.get("date_from") or cond.get("date_to")
                    or cond.get("has_attachment")):
                # A narrow, old date range matched few cases
                # but the order scan below still walked every
                # case probing for in-range mail, because the
                # limit was never reached.  Collect the cases
                # from the in-range mail instead when there
                # are few enough of those.
                count = conn.execute(
                    "SELECT COUNT(*) FROM (SELECT 1 FROM messages m "
                    "WHERE " + " AND ".join(msg_where)
                    + " LIMIT 20001)", msg_params).fetchone()[0]
                if count <= 20000:
                    conn.execute(
                        "CREATE TEMP TABLE filt_case "
                        "(id INTEGER PRIMARY KEY)")
                    conn.execute(
                        "INSERT OR IGNORE INTO filt_case "
                        "SELECT m.case_id FROM messages m WHERE "
                        + " AND ".join(msg_where), msg_params)
                    if light:
                        sql = ("SELECT c.id AS cid, "
                               "c.new_flag AS new_flag "
                               "FROM filt_case fc "
                               "CROSS JOIN cases c ON c.id = fc.id "
                               "ORDER BY c.last_message_at DESC, "
                               "c.id DESC LIMIT ?")
                        picked = conn.execute(
                            sql, [fetch_limit]).fetchall()
                    else:
                        sql = ("SELECT c.id AS cid, "
                               "(SELECT COUNT(*) FROM messages m "
                               "WHERE m.case_id = c.id" + msg_cond
                               + ") AS match_count "
                               "FROM filt_case fc "
                               "CROSS JOIN cases c ON c.id = fc.id "
                               "ORDER BY c.last_message_at DESC, "
                               "c.id DESC LIMIT ?")
                        picked = conn.execute(
                            sql, msg_params
                            + [fetch_limit]).fetchall()
                    return finish(conn, picked)
            clauses = list(case_where)
            clauses.append(
                "EXISTS (SELECT 1 FROM messages m "
                "WHERE m.case_id = c.id" + msg_cond + ")")
            if light:
                sql = ("SELECT c.id AS cid, c.new_flag AS new_flag "
                       "FROM cases c WHERE "
                       + " AND ".join(clauses)
                       + " ORDER BY c.last_message_at DESC, c.id DESC "
                         "LIMIT ?")
                picked = conn.execute(
                    sql, case_params + msg_params + [fetch_limit]).fetchall()
            else:
                sql = ("SELECT c.id AS cid, "
                       "(SELECT COUNT(*) FROM messages m "
                       "WHERE m.case_id = c.id" + msg_cond + ") "
                       "AS match_count FROM cases c WHERE "
                       + " AND ".join(clauses)
                       + " ORDER BY c.last_message_at DESC, c.id DESC "
                         "LIMIT ?")
                picked = conn.execute(
                    sql, msg_params + case_params + msg_params
                    + [fetch_limit]).fetchall()
            return finish(conn, picked)

        direct_used = False

        def run_direct(conn):
            """Judge the filtered mail directly, or None.

            When a date range, status, tag, or new-flag
            filter leaves only a small set, building the
            FTS candidate table for a common term (or
            scanning every mail for a 2-character, folder,
            header, or exclude condition) costs far more
            than judging the filtered mail itself.  The
            filtered size is estimated with capped counts
            first, so a wide filter falls back to the
            existing paths without paying for a full count
            or a temp table of most of the mailbox.  Every
            condition keeps its meaning: date, attachment,
            and missing judge the one mail, status, tag,
            and new flag judge its case.
            """
            nonlocal direct_used
            if not parts or not (case_where or msg_where):
                return None
            # With FTS candidates available the bar is
            # higher, because a rare term's candidate set
            # is already tiny; without them the alternative
            # is scanning every mail, so a wider filtered
            # set still wins.
            msg_cap = 10000 if candidate_match else 60000
            case_cap = 10000 if candidate_match else 30000
            picked_cols = ("c.id AS cid, c.new_flag AS new_flag"
                           if light else
                           "c.id AS cid, COUNT(m.id) AS match_count")
            clauses, params = [], []
            if parts_direct:
                clauses.append(
                    "(" + f" {joiner} ".join(
                        sql for sql, _p in parts_direct) + ")")
                for _sql, part_params in parts_direct:
                    params.extend(part_params)
            clauses.extend(msg_where)
            params.extend(msg_params)
            where = " AND ".join(clauses)
            order = (" GROUP BY c.id ORDER BY "
                     "c.last_message_at DESC, c.id DESC LIMIT ?")
            if case_where:
                count = conn.execute(
                    "SELECT COUNT(*) FROM (SELECT 1 FROM cases c "
                    "WHERE " + " AND ".join(case_where)
                    + " LIMIT ?)",
                    case_params + [case_cap + 1]).fetchone()[0]
                if count > case_cap:
                    return None
                conn.execute(
                    "CREATE TEMP TABLE filt_case "
                    "(id INTEGER PRIMARY KEY)")
                conn.execute(
                    "INSERT INTO filt_case SELECT c.id FROM cases c "
                    "WHERE " + " AND ".join(case_where), case_params)
                msg_count = conn.execute(
                    "SELECT COUNT(*) FROM (SELECT 1 FROM filt_case fc "
                    "CROSS JOIN messages m "
                    "INDEXED BY idx_messages_case_date "
                    "ON m.case_id = fc.id LIMIT ?)",
                    (msg_cap + 1,)).fetchone()[0]
                if msg_count > msg_cap:
                    return None
                sql = (f"SELECT {picked_cols} FROM filt_case fc "
                       "CROSS JOIN cases c ON c.id = fc.id "
                       "CROSS JOIN messages m "
                       "INDEXED BY idx_messages_case_date "
                       "ON m.case_id = fc.id WHERE " + where + order)
                picked = conn.execute(
                    sql, params + [fetch_limit]).fetchall()
            else:
                # Message-level filters only: the date index
                # (or the attachment partial index) bounds
                # the set.  A missing-original-only filter
                # has no cheap bound and keeps the old path.
                if not (cond.get("date_from") or cond.get("date_to")
                        or cond.get("has_attachment")):
                    return None
                count = conn.execute(
                    "SELECT COUNT(*) FROM (SELECT 1 FROM messages m "
                    "WHERE " + " AND ".join(msg_where)
                    + " LIMIT ?)",
                    msg_params + [msg_cap + 1]).fetchone()[0]
                if count > msg_cap:
                    return None
                index = ("idx_messages_date"
                         if cond.get("date_from")
                         or cond.get("date_to")
                         else "idx_messages_attachments")
                sql = (f"SELECT {picked_cols} FROM messages m "
                       f"INDEXED BY {index} "
                       "CROSS JOIN cases c ON c.id = m.case_id "
                       "WHERE " + where + order)
                picked = conn.execute(
                    sql, params + [fetch_limit]).fetchall()
            direct_used = True
            diag["path"] = "絞り込み案件から直接判定"
            return finish(conn, picked)

        def finish(conn, picked):
            finish_started = time.monotonic()
            try:
                return finish_rows(conn, picked)
            finally:
                diag["finish_seconds"] += \
                    time.monotonic() - finish_started

        def finish_rows(conn, picked):
            if light:
                return [{"id": int(r["cid"]),
                         "new_flag": int(r["new_flag"])}
                        for r in picked]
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

        cover_used = False

        def run_cover(conn):
            """Subject/sender-only search without the join.

            The candidate path joins every matching mail back
            to its row and groups all of them before the limit
            can cut, which is the slow shape for a common
            subject/sender term, and a 2-character term has no
            candidates at all.  Two shapes avoid it, chosen by
            a capped candidate estimate so a rare term keeps
            the candidate path and does not get slower:

            - Detail search walks cases newest-first, judging
              each case's mail, and stops at the limit.  The
              walk is budgeted: if the limit is not reached
              within the budget and more cases remain, it
              falls back instead of walking the whole mailbox
              for a term that turned out rare in recent cases.
            - The fallback, and condition bulk operations
              (which need every case, so cannot stop early),
              group matches from the cover index alone, then
              join only the distinct cases.

            Narrow status/tag/date filters have already had
            their chance in run_direct, which runs first.
            Every clause is the same parts_direct/msg_where/
            case_where the other paths judge, so the meaning
            is unchanged; only the driving order differs."""
            nonlocal cover_used
            if (use_regex or not parts
                    or any(field not in ("subject", "sender")
                           for field in part_fields)
                    or not self._cover_index_ready(conn)):
                return None
            date_only = all(kind == "date"
                            for kind in msg_where_kinds)
            match_clauses = ["(" + f" {joiner} ".join(
                sql for sql, _p in parts_direct) + ")"]
            match_params: list = []
            for _sql, part_params in parts_direct:
                match_params.extend(part_params)
            match_clauses.extend(msg_where)
            match_params.extend(msg_params)
            match_where = " AND ".join(match_clauses)
            if candidate_match:
                estimate_started = time.monotonic()
                sample = self._cover_sample_matches(
                    conn, match_where, match_params)
                diag["sample_matches"] = sample
                if sample < self._COVER_SAMPLE_COMMON:
                    estimate = self._fts_candidate_estimate(
                        conn, candidate_match)
                    diag["candidates_estimate"] = estimate
                    diag["cand_seconds"] += \
                        time.monotonic() - estimate_started
                    if estimate <= 5000:
                        return None
                else:
                    diag["cand_seconds"] += \
                        time.monotonic() - estimate_started

            def cover_grouping():
                nonlocal cover_used
                if not date_only:
                    return None
                picked_cols = (
                    "c.id AS cid, c.new_flag AS new_flag"
                    if light else
                    "c.id AS cid, g.match_count AS match_count")
                where = ""
                params = list(match_params)
                if case_where:
                    where = (" WHERE "
                             + " AND ".join(case_where))
                    params.extend(case_params)
                picked = conn.execute(
                    f"SELECT {picked_cols} FROM ("
                    "SELECT m.case_id AS cid, COUNT(*) AS match_count "
                    "FROM messages m "
                    "INDEXED BY idx_messages_cover "
                    f"WHERE {match_where} GROUP BY m.case_id) g "
                    "CROSS JOIN cases c ON c.id = g.cid"
                    + where
                    + " ORDER BY c.last_message_at DESC, c.id DESC "
                      "LIMIT ?",
                    params + [fetch_limit]).fetchall()
                cover_used = True
                diag["path"] = "カバー索引集計"
                return finish(conn, picked)

            if light:
                return cover_grouping()
            budget = 10000
            case_clauses = list(case_where)
            exists_sql = (
                "EXISTS (SELECT 1 FROM messages m "
                "WHERE m.case_id = c.id AND " + match_where + ")")
            case_clauses.append(exists_sql)
            # Pick first, count after: the match count is
            # only needed for the picked cases, not for every
            # matching case inside the budget.
            picked = conn.execute(
                "SELECT p.cid AS cid, "
                "(SELECT COUNT(*) FROM messages m "
                "WHERE m.case_id = p.cid AND " + match_where
                + ") AS match_count FROM ("
                "SELECT c.id AS cid, c.last_message_at "
                "FROM (SELECT id, status, tags, new_flag, "
                "last_message_at FROM cases "
                "ORDER BY last_message_at DESC, id DESC "
                "LIMIT ?) c WHERE "
                + " AND ".join(case_clauses)
                + " ORDER BY c.last_message_at DESC, c.id DESC "
                  "LIMIT ?) p "
                "ORDER BY p.last_message_at DESC, p.cid DESC",
                match_params + [budget] + case_params
                + match_params + [fetch_limit]).fetchall()
            if len(picked) >= fetch_limit:
                cover_used = True
                diag["path"] = "案件走査"
                return finish(conn, picked)
            more = conn.execute(
                "SELECT 1 FROM cases "
                "ORDER BY last_message_at DESC, id DESC "
                "LIMIT 1 OFFSET ?", (budget,)).fetchone()
            if more is None:
                # The budget covered every case, so the
                # picked set is complete.
                cover_used = True
                diag["path"] = "案件走査"
                return finish(conn, picked)
            return cover_grouping()

        # A read connection, not the store lock: a long search must
        # not block badge clicks and page loads behind it (and
        # background writes do not block it either, under WAL).
        conn = self._read_connection()
        _regex_deadline_local.timed_out = False
        if use_regex:
            # Abort between rows once the deadline passes, even
            # in stretches where no REGEXP call happens (the
            # progress handler fires on VM instructions).
            conn.set_progress_handler(
                lambda: 1 if regex_deadline_exceeded() else 0, 10000)
        try:
            with (regex_deadline(self.regex_timeout) if use_regex
                  else contextlib.nullcontext()):
                rows = self._search_cases_run(
                    conn, candidate_match, parts, run,
                    run_case_driven, run_direct, folder_spec,
                    run_cover=run_cover, diag=diag)
        except sqlite3.OperationalError:
            if getattr(_regex_deadline_local, "timed_out", False):
                raise RegexTimeoutError(regex_timeout_message())
            raise
        finally:
            conn.close()
            total_seconds = time.monotonic() - started
            # Stage breakdown like the top search: candidate
            # creation, the main join/group/sort (the residue),
            # and fetching picked cases' details.  The light
            # form is the condition bulk operations' search,
            # logged under its own name so the two entrances
            # can be told apart in the log.
            join_seconds = max(
                0.0, total_seconds - diag["cand_seconds"]
                - diag["folder_seconds"]
                - diag["finish_seconds"])
            detail = (
                f"結果 {len(rows) if 'rows' in locals() else 0} 件 / "
                f"経路 {diag['path'] or '-'} / "
                f"FTS候補絞り込み {'あり' if candidate_match else 'なし'} / "
                f"組み合わせ {joiner}")
            if diag["candidates"] is not None:
                detail += f" / 候補 {diag['candidates']} 件"
            if diag["candidates_estimate"] is not None:
                estimate = diag["candidates_estimate"]
                detail += (f" / 候補推定 {estimate} 件"
                           + ("以上" if estimate >= 5001 else ""))
            if diag.get("sample_matches") is not None:
                detail += (f" / 新着標本一致 "
                           f"{diag['sample_matches']} 件")
            detail += (
                f" / 候補作成 {diag['cand_seconds']:.3f}秒")
            if diag["folder_seconds"]:
                detail += (
                    f" / フォルダ作成 "
                    f"{diag['folder_seconds']:.3f}秒")
            detail += (
                f" / 結合・並べ替え・判定 {join_seconds:.3f}秒"
                f" / 詳細取得 {diag['finish_seconds']:.3f}秒")
            if use_regex:
                detail += " / 正規表現"
            log_timing(
                "条件一括検索" if light else "詳細検索",
                total_seconds, detail)
        if meta is not None:
            meta["truncated"] = len(rows) > limit
            meta["full_scan_reasons"] = (
                [] if direct_used or cover_used
                else full_scan_reasons)
            meta["fts_narrowed"] = bool(candidate_match)
            meta["direct_filtered"] = direct_used
            meta["path"] = diag["path"]
            meta["candidates_estimate"] = \
                diag["candidates_estimate"]
        return rows[:limit]

    @staticmethod
    def _search_cases_run(conn, candidate_match, parts, run,
                          run_case_driven, run_direct=None,
                          folder_spec=None, run_cover=None,
                          diag=None):
        diag = diag if diag is not None else {}
        if run_direct is not None:
            rows = run_direct(conn)
            if rows is not None:
                return rows
        if run_cover is not None:
            rows = run_cover(conn)
            if rows is not None:
                return rows
        if folder_spec is not None:
            folder_started = time.monotonic()
            conn.execute(
                "CREATE TEMP TABLE folder_ids "
                "(mid INTEGER PRIMARY KEY)")
            conn.execute(
                "INSERT OR IGNORE INTO folder_ids "
                "SELECT l.message_id FROM locations l "
                "WHERE l.present = 1 AND ("
                + folder_spec["inner"] + ")",
                folder_spec["params"])
            diag["folder_seconds"] = \
                diag.get("folder_seconds", 0.0) \
                + time.monotonic() - folder_started
        if candidate_match:
            # Materialize candidates in a temp table: the
            # planner then scans the messages case index and
            # probes the temp table instead of fetching every
            # candidate message row, and an empty candidate
            # set is known before the main query runs.
            cand_started = time.monotonic()
            conn.execute(
                "CREATE TEMP TABLE cand (mid INTEGER PRIMARY KEY)")
            conn.execute(
                "INSERT INTO cand SELECT rowid FROM messages_fts "
                "WHERE messages_fts MATCH ?", (candidate_match,))
            count = conn.execute(
                "SELECT COUNT(*) FROM cand").fetchone()[0]
            diag["candidates"] = int(count)
            diag["cand_seconds"] = diag.get("cand_seconds", 0.0) \
                + time.monotonic() - cand_started
            diag["path"] = "候補から" if count else "候補なし"
            rows = run(conn, True, count) if count else []
        elif not parts:
            diag["path"] = "案件から"
            rows = run_case_driven(conn)
        else:
            diag["path"] = "全体走査"
            rows = run(conn, False)
        # No exact-scan fallback when the index yields
        # nothing: fts_trigram is only true once the index is
        # complete and maintained, and a trigram phrase match
        # is a substring match, so an empty candidate set is
        # a true no-hit.  The old fallback re-scanned every
        # body with LIKE in exactly that case, which took
        # minutes on a large mailbox for a search with no
        # results at all.
        return rows

    def count_cases(self, query: str = "", status: str = "", source_id: int = 0,
                    folder: str = "", only_new: bool = False,
                    only_missing: bool = False, query_field: str = "all",
                    query_regex: bool = False, date_from: str = "",
                    date_to: str = "", tag: str = "",
                    tag_mode: str = "has",
                    tag_group: int = 0,
                    tag_joiner: str = "AND") -> int:
        return self.count_cases_info(
            query, status, source_id, folder, only_new, only_missing,
            query_field, query_regex, date_from, date_to, tag,
            tag_mode, tag_group, tag_joiner)["count"]

    def count_cases_info(self, query: str = "", status: str = "",
                         source_id: int = 0, folder: str = "",
                         only_new: bool = False,
                         only_missing: bool = False,
                         query_field: str = "all",
                         query_regex: bool = False, date_from: str = "",
                         date_to: str = "", tag: str = "",
                         tag_mode: str = "has",
                         tag_group: int = 0,
                         tag_joiner: str = "AND") -> dict:
        """count_cases plus whether the top-search cap cut the
        matching mail set, in which case the count covers only
        the newest TOP_SEARCH_LIMIT matching mails (after the
        other filters) and the screen must say so."""
        # The count scans every case against the conditions (the
        # default date range alone makes it an EXISTS per case),
        # while the list itself stops after one page.  Cache it
        # until the next write; see _cached.
        key = ("count", query, status, source_id, folder, only_new,
               only_missing, query_field, query_regex, date_from,
               date_to, tag, tag_mode, tag_group, tag_joiner)
        count, truncated = self._cached(
            key, lambda conn: self._count_cases_uncached(
                query, status, source_id, folder, only_new,
                only_missing, query_field, query_regex, date_from,
                date_to, tag, tag_mode, tag_group, tag_joiner,
                conn=conn))
        return {"count": count, "truncated": truncated}

    def _count_cases_uncached(self, query, status, source_id, folder,
                              only_new, only_missing, query_field,
                              query_regex, date_from, date_to, tag,
                              tag_mode="has", tag_group=0,
                              tag_joiner="AND",
                              conn=None) -> tuple:
        where, params, truncated = self._case_where(
            query, status, source_id, folder, only_new, only_missing,
            query_field, query_regex, date_from, date_to, tag,
            tag_mode, tag_group, tag_joiner)
        if where is None:
            return 0, truncated
        # Without a status/tag/query filter the planner scans the
        # thread_key index, whose order is unrelated to case_id,
        # so the date EXISTS probes jump around the
        # (case_id, date_iso) index; a rowid scan keeps them
        # local and was faster cold on a large database.
        # A tag-not filter matches most cases, so it counts
        # like no tag filter: a rowid scan, not an index walk.
        indexed = ("" if (status or query
                          or (tag and tag_mode != "not")
                          or (tag_group and tag_mode != "not"))
                   else " NOT INDEXED")
        with self.lock if conn is None else contextlib.nullcontext():
            count = (conn or self.conn).execute(
                f"SELECT COUNT(*) FROM cases c{indexed} {where}",
                params).fetchone()[0]
            return count, truncated

    def list_cases(self, query: str = "", status: str = "", source_id: int = 0,
                   folder: str = "", only_new: bool = False,
                   only_missing: bool = False, limit: int = 200,
                   offset: int = 0, sort: str = "",
                   query_field: str = "all",
                   query_regex: bool = False, date_from: str = "",
                   date_to: str = "", tag: str = "",
                   tag_mode: str = "has",
                   tag_group: int = 0,
                   tag_joiner: str = "AND") -> list[dict]:
        return self.list_cases_info(
            query, status, source_id, folder, only_new, only_missing,
            limit, offset, sort, query_field, query_regex, date_from,
            date_to, tag, tag_mode, tag_group, tag_joiner)["rows"]

    def list_cases_info(self, query: str = "", status: str = "",
                        source_id: int = 0, folder: str = "",
                        only_new: bool = False,
                        only_missing: bool = False, limit: int = 200,
                        offset: int = 0, sort: str = "",
                        query_field: str = "all",
                        query_regex: bool = False, date_from: str = "",
                        date_to: str = "", tag: str = "",
                        tag_mode: str = "has",
                        tag_group: int = 0,
                        tag_joiner: str = "AND") -> dict:
        """list_cases plus the top-search truncation flag, as
        in count_cases_info."""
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
               query_regex, date_from, date_to, tag, tag_mode,
               tag_group, tag_joiner)

        def compute(conn):
            sql, params, truncated = self._list_cases_query(
                query, status, source_id, folder, only_new,
                only_missing, limit, offset, sort, query_field,
                query_regex, date_from, date_to, tag, tag_mode,
                tag_group, tag_joiner)
            if sql is None:
                return [], truncated
            return ([dict(r) for r in conn.execute(sql, params)],
                    truncated)

        rows, truncated = self._cached(key, compute)
        return {"rows": list(rows), "truncated": truncated}

    def _list_cases_query(self, query, status, source_id, folder,
                          only_new, only_missing, limit, offset, sort,
                          query_field, query_regex, date_from, date_to,
                          tag, tag_mode="has", tag_group=0,
                          tag_joiner="AND"):
        where, params, truncated = self._case_where(
            query, status, source_id, folder, only_new, only_missing,
            query_field, query_regex, date_from, date_to, tag,
            tag_mode, tag_group, tag_joiner)
        if where is None:
            return None, [], truncated
        if sort == "last_asc":
            order_by = "c.last_message_at ASC"
        elif sort == "last_desc":
            order_by = "c.last_message_at DESC"
        else:
            order_by = ("c.new_flag DESC, "
                        "CASE c.status WHEN '未対応' THEN 0 WHEN '対応中' THEN 1 "
                        "WHEN '別対応中' THEN 2 WHEN '保留' THEN 3 ELSE 4 END, "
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
        return sql, params, truncated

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

    # Above this many filtered cases, driving a top search
    # from the filtered cases stops paying: their messages
    # outnumber a typical candidate set.
    _CASE_DRIVEN_MAX = 30000

    def _materialize_case_filter(self, conn, case_filter,
                                 diag: dict) -> int:
        """Build temp table case_filt with the filtered case
        ids and return how many there are.

        The plain form (SELECT c.id FROM cases c WHERE ...)
        scans every case and probes the (case_id, date_iso)
        index for each, even for a one-month range that only
        a thousand cases satisfy.  When the date range holds
        few enough messages, the cases come from the date
        index range instead; a wide range (the default
        fiscal year, say) keeps the case scan, which the
        measurements showed faster there.  Other clauses
        still judge the case itself, so the meaning of each
        filter is unchanged."""
        if diag.get("filter_materialized"):
            return int(diag["filter_cases"])
        started = time.monotonic()
        conn.execute("DROP TABLE IF EXISTS case_filt")
        conn.execute("CREATE TEMP TABLE case_filt "
                     "(id INTEGER PRIMARY KEY)")
        date_start = case_filter.get("date_start") or ""
        date_end = case_filter.get("date_end") or ""
        built = False
        if date_start or date_end:
            conds, dparams = ["m.date_iso <> ''"], []
            if date_start:
                conds.append("m.date_iso >= ?")
                dparams.append(date_start)
            if date_end:
                conds.append("m.date_iso < ?")
                dparams.append(date_end)
            # Capped: a wide range only needs to know it is
            # wide, not exactly how many years of mail it
            # holds.
            in_range = conn.execute(
                "SELECT COUNT(*) FROM (SELECT 1 FROM messages m "
                "WHERE " + " AND ".join(conds) + " LIMIT 60001)",
                dparams).fetchone()[0]
            diag["range_messages"] = int(in_range)
            if in_range <= 60000:
                other = case_filter.get("other_clause") or ""
                join = (" JOIN cases c ON c.id = m.case_id"
                        if other else "")
                where = " AND ".join(conds)
                if other:
                    where += " AND (" + other + ")"
                conn.execute(
                    "INSERT OR IGNORE INTO case_filt "
                    "SELECT m.case_id FROM messages m" + join
                    + " WHERE " + where,
                    dparams + list(case_filter.get(
                        "other_params") or []))
                built = True
        if not built and case_filter.get("location_clause"):
            # Folder/source: collect the cases from the
            # locations side.  Scanning every case and
            # probing its messages and their locations cost
            # seconds when the folder was rare; the location
            # indexes answer directly, and the remaining
            # clauses still judge the case itself.
            rest = case_filter.get("rest_clause") or ""
            where = ("l.present = 1 AND ("
                     + case_filter["location_clause"] + ")")
            if rest:
                where += " AND (" + rest + ")"
            conn.execute(
                "INSERT OR IGNORE INTO case_filt "
                "SELECT m.case_id FROM locations l "
                "JOIN messages m ON m.id = l.message_id "
                "JOIN cases c ON c.id = m.case_id WHERE " + where,
                list(case_filter.get("location_params") or [])
                + list(case_filter.get("rest_params") or []))
            built = True
        if not built:
            conn.execute(
                "INSERT INTO case_filt SELECT c.id FROM cases c "
                "WHERE " + case_filter["clause"],
                list(case_filter["params"]))
        count = conn.execute(
            "SELECT COUNT(*) FROM case_filt").fetchone()[0]
        diag["filter_cases"] = int(count)
        diag["filter_seconds"] = time.monotonic() - started
        diag["filter_materialized"] = True
        return int(count)

    @staticmethod
    def _case_driven_sql(extra_where: str = "",
                         join_cand: bool = False) -> str:
        """Matching messages driven from the filtered cases.

        A one-month filter leaves about a thousand cases;
        walking their messages through the covering
        (case_id, date_iso) index touches a few thousand
        index entries.  The candidate-driven form instead
        joins every index match (tens of thousands for a
        common subject word) back to its message row to get
        the date and case, which on a cold multi-GB database
        is tens of thousands of scattered page reads and
        was the intermittent ten-second top search."""
        sql = ("SELECT m.id, m.case_id FROM case_filt fc "
               "CROSS JOIN messages m "
               "INDEXED BY idx_messages_case_date "
               "ON m.case_id = fc.id")
        if join_cand:
            sql += " JOIN cand ON cand.mid = m.id"
        if extra_where:
            sql += " WHERE " + extra_where
        return sql + " ORDER BY m.date_iso DESC, m.id DESC"

    def _search_message_ids(self, query: str, field: str = "all",
                            use_regex: bool = False,
                            case_filter=None):
        """Newest matching (message ids, case ids), capped,
        plus truncation.

        Every path (FTS, exact scan, regex, exclusion-only)
        returns newest first by mail date and fetches one past
        TOP_SEARCH_LIMIT so the caller can tell the user when
        the cap cut the set.  The FTS path used to return the
        oldest-ingested matches instead, so which mails the
        count and list covered depended on the search route.
        case_filter is the dict from _case_where: the other
        top-page filters, applied to the mail's case before
        the cap.  The case ids ride along so the outer count
        and list queries do not look every matching message
        row up again."""
        columns = {
            "subject": ["subject"], "sender": ["sender"],
            "recipients": ["recipients"], "body": ["body_text"],
        }.get(field, ["subject", "sender", "recipients", "body_text"])
        query = query.strip()
        if not query:
            return [], [], False
        filter_sql, filter_params = "", []
        if case_filter:
            filter_sql = (" AND m.case_id IN (SELECT c.id "
                          "FROM cases c WHERE "
                          + case_filter["clause"] + ")")
            filter_params = list(case_filter["params"])
        cache_key = (query, field, use_regex, filter_sql,
                     tuple(filter_params))
        with self.lock:
            cached = self._search_cache.get(cache_key)
            if cached is not None:
                return (list(cached[0]), list(cached[1]),
                        cached[2])
            generation = self._search_generation
        if use_regex:
            validate_regex_pattern(query)
        # Run on a read connection without the store lock, like the
        # advanced search: holding the lock for a whole top search
        # blocked badge clicks and page loads behind it, and a
        # write waiting on the database lock held the store lock
        # in turn.  Under WAL the read snapshot is not blocked by
        # background migration/refill writes either.
        started = time.monotonic()
        diag: dict = {"path": "", "filter_cases": None,
                      "candidates": None, "range_messages": None,
                      "filter_seconds": 0.0, "cand_seconds": 0.0}
        conn = self._read_connection()
        _regex_deadline_local.timed_out = False
        if use_regex:
            conn.set_progress_handler(
                lambda: 1 if regex_deadline_exceeded() else 0, 10000)
        fetch_limit = TOP_SEARCH_LIMIT + 1
        result: list[int] = []
        case_ids: list[int] = []
        truncated = False
        fts_used = False
        try:
            with (regex_deadline(self.regex_timeout) if use_regex
                  else contextlib.nullcontext()):
                if use_regex:
                    rows, fts_used = self._search_message_ids_regex(
                        query, columns, conn, case_filter,
                        filter_sql, filter_params, diag)
                    truncated = len(rows) > TOP_SEARCH_LIMIT
                    rows = rows[:TOP_SEARCH_LIMIT]
                    result = [int(r[0]) for r in rows]
                    case_ids = list(dict.fromkeys(
                        int(r[1]) for r in rows))
                else:
                    result, case_ids, fts_used, truncated = \
                        self._search_message_ids_plain(
                            query, columns, conn, case_filter,
                            filter_sql, filter_params, diag)
        except sqlite3.OperationalError:
            if getattr(_regex_deadline_local, "timed_out", False):
                raise RegexTimeoutError(regex_timeout_message())
            raise
        finally:
            conn.close()
            # Stage breakdown, not just the total: the slow
            # case was intermittent (cold pages, a scan
            # invalidating the cache), so the log has to show
            # which stage and which path took the time, and
            # how selective the filter and the term were.
            detail = (
                f"対象 {field} / 結果 {len(result)} 件 / "
                f"経路 {diag['path'] or '-'} / "
                f"FTS候補絞り込み {'あり' if fts_used else 'なし'}")
            if diag["candidates"] is not None:
                detail += f" / 候補 {diag['candidates']} 件"
            if diag.get("candidates_estimate") is not None:
                estimate = diag["candidates_estimate"]
                detail += (f" / 候補推定 {estimate} 件"
                           + ("以上" if estimate >= 5001 else ""))
            if diag.get("sample_matches") is not None:
                detail += (f" / 新着標本一致 "
                           f"{diag['sample_matches']} 件")
            if diag["filter_cases"] is not None:
                detail += (f" / 絞り込み案件 "
                           f"{diag['filter_cases']} 件")
            if diag["range_messages"] is not None:
                detail += (f" / 範囲内メール "
                           f"{diag['range_messages']} 通")
            total_seconds = time.monotonic() - started
            # What the named stages do not cover is the main
            # query itself: joining candidates back to mail
            # rows, sorting, and the cap.  Naming the residue
            # is what separates that cost from candidate
            # creation in the log.
            join_seconds = max(0.0, total_seconds
                               - diag["filter_seconds"]
                               - diag["cand_seconds"])
            detail += (
                f" / 絞り込み作成 {diag['filter_seconds']:.3f}秒"
                f" / 候補作成 {diag['cand_seconds']:.3f}秒"
                f" / 結合・並べ替え・その他 {join_seconds:.3f}秒")
            if use_regex:
                detail += " / 正規表現"
            if truncated:
                detail += " / 上限で切り捨て"
            log_timing("トップ検索", total_seconds, detail)
        with self.lock:
            if self._search_generation == generation:
                if len(self._search_cache) > 32:
                    self._clear_search_cache()
                self._search_cache[cache_key] = (
                    list(result), list(case_ids), truncated)
        return result, case_ids, truncated

    def _narrow_filtered_messages(self, conn, case_filter,
                                  diag) -> int | None:
        """Materialize the filter when it is narrow (a date
        range, or a cheap status/tag/new-flag filter), and
        return how many messages the filtered cases hold;
        None when it is wide or expensive to build.

        A ubiquitous term (a body phrase in every mail, say)
        makes the FTS candidate table itself the expensive
        part, however narrow the date filter is.  Judging
        the filtered cases' few thousand messages directly
        skips the candidate table entirely.  The range size
        comes from the date index count inside
        _materialize_case_filter, so a wide range is only
        materialized when the caller already decided to."""
        if not case_filter:
            return None
        has_date = bool(case_filter.get("date_start")
                        or case_filter.get("date_end"))
        kinds = case_filter.get("kinds") or []
        # Without a date range, only filters that are cheap
        # to count and materialize go first: status and
        # new flag by their indexes, a positive tag over
        # the tagged cases only.  A folder, source,
        # missing-original, or negated-tag filter would
        # scan every case to learn it is narrow, which a
        # rare search term does not need; those keep the
        # candidate-first path (and the location-side
        # materialization when it is built later).
        cheap = bool(kinds) and all(
            kind in ("status", "new", "tag", "date")
            for kind in kinds)
        if not has_date and not cheap:
            return None
        if not has_date:
            count = conn.execute(
                "SELECT COUNT(*) FROM (SELECT 1 FROM cases c "
                "WHERE " + case_filter["clause"] + " LIMIT 10001)",
                list(case_filter["params"])).fetchone()[0]
            if count > 10000:
                return None
        case_count = self._materialize_case_filter(
            conn, case_filter, diag)
        if has_date and (diag.get("range_messages") is None
                         or diag["range_messages"] > 60000):
            return None
        if case_count > 10000:
            return None
        count = conn.execute(
            "SELECT COUNT(*) FROM (SELECT 1 FROM case_filt fc "
            "CROSS JOIN messages m "
            "INDEXED BY idx_messages_case_date "
            "ON m.case_id = fc.id LIMIT 20001)").fetchone()[0]
        return int(count) if count <= 20000 else None

    def _search_message_ids_regex(self, query, columns, conn,
                                  case_filter, filter_sql,
                                  filter_params, diag):
        fetch_limit = TOP_SEARCH_LIMIT + 1
        clause = ("(" + " OR ".join(
            f"REGEXPI(?, m.{c})" for c in columns) + ")")
        clause_params = [query] * len(columns)
        if self._narrow_filtered_messages(
                conn, case_filter, diag) is not None:
            diag["path"] = "絞り込み案件から直接判定"
            return conn.execute(
                self._case_driven_sql(clause) + " LIMIT ?",
                clause_params + [fetch_limit]).fetchall(), False
        # Narrow by the pattern's required literal through
        # the trigram index when there is one (see
        # regex_required_literal), so the regex only runs on
        # rows that can match.
        literal = regex_required_literal(query)
        fts_used = bool(
            self.fts and self.fts_trigram
            and len(literal) >= 3
            and self._native_match_ok(literal))
        if fts_used:
            cand_started = time.monotonic()
            conn.execute(
                "CREATE TEMP TABLE cand (mid INTEGER PRIMARY KEY)")
            conn.execute(
                "INSERT INTO cand SELECT rowid FROM messages_fts "
                "WHERE messages_fts MATCH ?",
                (self._fts_match_expr([literal], columns),))
            cand_count = conn.execute(
                "SELECT COUNT(*) FROM cand").fetchone()[0]
            diag["candidates"] = int(cand_count)
            diag["cand_seconds"] = time.monotonic() - cand_started
            if not cand_count:
                diag["path"] = "候補なし"
                return [], True
            if case_filter and cand_count > 4000:
                case_count = self._materialize_case_filter(
                    conn, case_filter, diag)
                if case_count * 4 < cand_count:
                    diag["path"] = "絞り込み案件から"
                    return conn.execute(
                        self._case_driven_sql(clause, True)
                        + " LIMIT ?",
                        clause_params + [fetch_limit]).fetchall(), True
                filter_sql = (" AND m.case_id IN "
                              "(SELECT id FROM case_filt)")
                filter_params = []
            diag["path"] = "候補から"
            return conn.execute(
                "SELECT m.id, m.case_id FROM cand f "
                "CROSS JOIN messages m ON m.id = f.mid "
                f"WHERE {clause}{filter_sql} "
                "ORDER BY m.date_iso DESC, m.id DESC LIMIT ?",
                clause_params + filter_params
                + [fetch_limit]).fetchall(), True
        if case_filter:
            case_count = self._materialize_case_filter(
                conn, case_filter, diag)
            if case_count <= self._CASE_DRIVEN_MAX:
                diag["path"] = "絞り込み案件から"
                return conn.execute(
                    self._case_driven_sql(clause) + " LIMIT ?",
                    clause_params + [fetch_limit]).fetchall(), False
            filter_sql = (" AND m.case_id IN "
                          "(SELECT id FROM case_filt)")
            filter_params = []
        diag["path"] = "全体走査"
        return conn.execute(
            f"SELECT m.id, m.case_id FROM messages m "
            f"WHERE {clause}{filter_sql} "
            "ORDER BY m.date_iso DESC, m.id DESC LIMIT ?",
            clause_params + filter_params
            + [fetch_limit]).fetchall(), False

    def _search_message_ids_plain(self, query: str,
                                  columns: list[str], conn,
                                  case_filter=None,
                                  filter_sql: str = "",
                                  filter_params: list | None = None,
                                  diag: dict | None = None):
        filter_params = filter_params or []
        diag = diag if diag is not None else {}
        fetch_limit = TOP_SEARCH_LIMIT + 1
        filter_state = {"sql": filter_sql,
                        "params": list(filter_params),
                        "cases": None}

        def ensure_filter():
            """Materialize the case filter once; returns the
            filtered case count, or None without a filter."""
            if not case_filter:
                return None
            if filter_state["cases"] is None:
                filter_state["cases"] = \
                    self._materialize_case_filter(
                        conn, case_filter, diag)
                filter_state["sql"] = (
                    " AND m.case_id IN "
                    "(SELECT id FROM case_filt)")
                filter_state["params"] = []
            return filter_state["cases"]

        def capped(rows, fts_used):
            rows = [(int(r[0]), int(r[1])) for r in rows]
            truncated = len(rows) > TOP_SEARCH_LIMIT
            rows = rows[:TOP_SEARCH_LIMIT]
            return ([r[0] for r in rows],
                    list(dict.fromkeys(r[1] for r in rows)),
                    fts_used, truncated)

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
                    clause, pattern = self._like_clause(f"m.{c}", term)
                    sub.append(clause)
                    sub_params.append(pattern)
                return "(" + " OR ".join(sub) + ")", sub_params
            return ("(" + " OR ".join(
                f"PYCONTAINS(m.{c}, ?, 0)" for c in columns) + ")",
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

        def direct_exact():
            """Judge the filtered cases' mail directly, or
            None when the filter is not narrow enough.  The
            exact clauses are the definition of a match, so
            skipping the index changes no result; it only
            avoids building a candidate table that can hold
            most of the mailbox for a common term."""
            if self._narrow_filtered_messages(
                    conn, case_filter, diag) is None:
                return None
            clauses, params = [], []
            for term in terms:
                clause, sub_params = exact_clause(term)
                clauses.append(clause)
                params.extend(sub_params)
            neg_clauses, neg_params = absence_clauses(excluded)
            clauses.extend(neg_clauses)
            params.extend(neg_params)
            diag["path"] = "絞り込み案件から直接判定"
            rows = conn.execute(
                self._case_driven_sql(" AND ".join(clauses))
                + " LIMIT ?",
                params + [fetch_limit]).fetchall()
            return capped(rows, False)

        # Subject/sender searches can walk the cover index
        # newest first and stop at the cap, judging the exact
        # clauses on index entries alone.  That is the fast
        # shape for a common term (the candidate join reads
        # every matching message row before the cap can cut)
        # and for a 2-character term (no trigram candidates
        # exist, so the old path scanned message rows).  A
        # rare indexable term keeps the candidate path, which
        # answers from a handful of postings; the capped
        # estimate is what tells the two apart without
        # counting every posting.  A narrow status/tag/date
        # filter still goes first (direct_exact), as before.
        if columns in (["subject"], ["sender"]) \
                and self._cover_index_ready(conn):
            if case_filter:
                direct = direct_exact()
                if direct is not None:
                    return direct
            covered_terms = [t for t in terms if indexable(t)]
            clauses, params = [], []
            for term in terms:
                clause, sub_params = exact_clause(term)
                clauses.append(clause)
                params.extend(sub_params)
            neg_clauses, neg_params = absence_clauses(excluded)
            clauses.extend(neg_clauses)
            params.extend(neg_params)
            where = " AND ".join(clauses) if clauses else "1 = 1"
            use_cover = True
            if terms and covered_terms and fts_ready:
                estimate_started = time.monotonic()
                sample = self._cover_sample_matches(
                    conn, where, params)
                diag["sample_matches"] = sample
                if sample >= self._COVER_SAMPLE_COMMON:
                    use_cover = True
                else:
                    estimate = self._fts_candidate_estimate(
                        conn, self._fts_match_expr(
                            covered_terms, columns))
                    diag["candidates_estimate"] = estimate
                    use_cover = estimate > TOP_SEARCH_LIMIT
                diag["cand_seconds"] += \
                    time.monotonic() - estimate_started
            if use_cover:
                if case_filter:
                    ensure_filter()
                    where += (" AND m.case_id IN "
                              "(SELECT id FROM case_filt)")
                diag["path"] = "カバー索引走査"
                rows = conn.execute(
                    "SELECT m.id, m.case_id FROM messages m "
                    "INDEXED BY idx_messages_cover "
                    f"WHERE {where} "
                    "ORDER BY m.date_iso DESC, m.id DESC "
                    "LIMIT ?",
                    params + [fetch_limit]).fetchall()
                return capped(rows, False)

        if not terms:
            # Exclusion only: newest mail not containing the
            # excluded terms, capped like a positive search.
            if neg_indexed and not neg_exact:
                direct = direct_exact()
                if direct is not None:
                    return direct
                cand_started = time.monotonic()
                conn.execute(
                    "CREATE TEMP TABLE cand "
                    "(mid INTEGER PRIMARY KEY)")
                conn.execute(
                    "INSERT INTO cand SELECT rowid "
                    "FROM messages_fts WHERE messages_fts MATCH ?",
                    (" OR ".join(fts_group(t)
                                 for t in neg_indexed),))
                diag["candidates"] = int(conn.execute(
                    "SELECT COUNT(*) FROM cand").fetchone()[0])
                diag["cand_seconds"] = \
                    time.monotonic() - cand_started
                case_count = ensure_filter()
                if (case_count is not None
                        and case_count <= self._CASE_DRIVEN_MAX):
                    diag["path"] = "絞り込み案件から"
                    rows = conn.execute(
                        self._case_driven_sql(
                            "m.id NOT IN (SELECT mid FROM cand)")
                        + " LIMIT ?",
                        [fetch_limit]).fetchall()
                else:
                    diag["path"] = "全体走査"
                    rows = conn.execute(
                        "SELECT m.id, m.case_id FROM messages m "
                        "WHERE m.id NOT IN (SELECT mid FROM cand)"
                        f"{filter_state['sql']} "
                        "ORDER BY m.date_iso DESC, m.id DESC "
                        "LIMIT ?",
                        filter_state["params"]
                        + [fetch_limit]).fetchall()
                return capped(rows, True)
            clauses, params = absence_clauses(excluded)
            case_count = ensure_filter()
            if (case_count is not None
                    and case_count <= self._CASE_DRIVEN_MAX):
                diag["path"] = "絞り込み案件から"
                rows = conn.execute(
                    self._case_driven_sql(
                        " AND ".join(clauses)) + " LIMIT ?",
                    params + [fetch_limit]).fetchall()
            else:
                diag["path"] = "全体走査"
                rows = conn.execute(
                    f"SELECT m.id, m.case_id FROM messages m "
                    f"WHERE {' AND '.join(clauses)}"
                    f"{filter_state['sql']} "
                    "ORDER BY m.date_iso DESC, m.id DESC LIMIT ?",
                    params + filter_state["params"]
                    + [fetch_limit]).fetchall()
            return capped(rows, False)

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
            direct = direct_exact()
            if direct is not None:
                return direct
            match_expr = self._fts_match_expr(covered, columns)
            if neg_indexed:
                match_expr = ("(" + match_expr + ") NOT ("
                              + " OR ".join(fts_group(t)
                                            for t in neg_indexed)
                              + ")")
            cand_started = time.monotonic()
            conn.execute(
                "CREATE TEMP TABLE cand (mid INTEGER PRIMARY KEY)")
            conn.execute(
                "INSERT INTO cand SELECT rowid FROM messages_fts "
                "WHERE messages_fts MATCH ?", (match_expr,))
            cand_count = int(conn.execute(
                "SELECT COUNT(*) FROM cand").fetchone()[0])
            diag["candidates"] = cand_count
            diag["cand_seconds"] = time.monotonic() - cand_started
            if not cand_count:
                diag["path"] = "候補なし"
                return [], [], True, False
            # A common term with a narrow filter (a month of
            # mail, say) is the slow shape: joining every
            # candidate back to its message row reads tens of
            # thousands of scattered pages cold, while the
            # filtered cases hold only a few thousand mails.
            # Drive from those cases and probe the candidate
            # table instead.  A rare term keeps the candidate
            # path, and the filter is not even built then.
            case_driven = False
            if case_filter and cand_count > 4000:
                case_count = ensure_filter()
                case_driven = case_count * 4 < cand_count
            diag["path"] = ("絞り込み案件から" if case_driven
                            else "候補から")
            if not uncovered and not neg_exact:
                if case_driven:
                    rows = conn.execute(
                        self._case_driven_sql(join_cand=True)
                        + " LIMIT ?",
                        [fetch_limit]).fetchall()
                else:
                    rows = conn.execute(
                        "SELECT m.id, m.case_id FROM cand f "
                        "CROSS JOIN messages m ON m.id = f.mid "
                        f"WHERE 1 = 1{filter_state['sql']} "
                        "ORDER BY m.date_iso DESC, m.id DESC "
                        "LIMIT ?",
                        filter_state["params"]
                        + [fetch_limit]).fetchall()
                return capped(rows, True)
            clauses, params = [], []
            for term in uncovered:
                clause, sub_params = exact_clause(term)
                clauses.append(clause)
                params.extend(sub_params)
            neg_clauses, neg_params = absence_clauses(neg_exact)
            clauses.extend(neg_clauses)
            params.extend(neg_params)
            exact = " AND ".join(clauses)
            result: list[tuple[int, int]] = []
            if case_driven:
                # The intersection is bounded by the filtered
                # cases' mail, so take it in one ordered pass
                # instead of re-running the join per page.
                candidates = [(int(r[0]), int(r[1]))
                              for r in conn.execute(
                                  self._case_driven_sql(
                                      join_cand=True))]
                for start in range(0, len(candidates), 5000):
                    if len(result) > TOP_SEARCH_LIMIT:
                        break
                    chunk = candidates[start:start + 5000]
                    placeholders = ",".join("?" * len(chunk))
                    rows = conn.execute(
                        f"SELECT m.id, m.case_id FROM messages m "
                        f"WHERE m.id IN ({placeholders}) "
                        f"AND {exact} "
                        "ORDER BY m.date_iso DESC, m.id DESC",
                        [c[0] for c in chunk] + params).fetchall()
                    result.extend((int(r[0]), int(r[1]))
                                  for r in rows)
            else:
                offset = 0
                while len(result) <= TOP_SEARCH_LIMIT:
                    candidates = [int(r[0]) for r in conn.execute(
                        "SELECT m.id FROM cand f "
                        "CROSS JOIN messages m ON m.id = f.mid "
                        f"WHERE 1 = 1{filter_state['sql']} "
                        "ORDER BY m.date_iso DESC, m.id DESC "
                        "LIMIT ? OFFSET ?",
                        filter_state["params"]
                        + [fetch_limit, offset]).fetchall()]
                    if not candidates:
                        break
                    offset += len(candidates)
                    placeholders = ",".join(
                        "?" * len(candidates))
                    rows = conn.execute(
                        f"SELECT m.id, m.case_id FROM messages m "
                        f"WHERE m.id IN ({placeholders}) "
                        f"AND {exact} "
                        "ORDER BY m.date_iso DESC, m.id DESC",
                        candidates + params).fetchall()
                    result.extend((int(r[0]), int(r[1]))
                                  for r in rows)
                    if len(candidates) < fetch_limit:
                        break
            return capped(result, True)
        # No usable index term (all terms short or non-native, or
        # the index is still rebuilding): exact scan.  With a
        # narrow filter the scan only covers the filtered
        # cases' mail; without one, the date index order lets
        # a common term stop at the cap without reading every
        # body.
        clauses, params = [], []
        for term in terms:
            clause, sub_params = exact_clause(term)
            clauses.append(clause)
            params.extend(sub_params)
        neg_clauses, neg_params = absence_clauses(excluded)
        clauses.extend(neg_clauses)
        params.extend(neg_params)
        case_count = ensure_filter()
        if (case_count is not None
                and case_count <= self._CASE_DRIVEN_MAX):
            diag["path"] = "絞り込み案件から"
            rows = conn.execute(
                self._case_driven_sql(" AND ".join(clauses))
                + " LIMIT ?",
                params + [fetch_limit]).fetchall()
        else:
            diag["path"] = "全体走査"
            rows = conn.execute(
                f"SELECT m.id, m.case_id FROM messages m "
                f"WHERE {' AND '.join(clauses)}"
                f"{filter_state['sql']} "
                "ORDER BY m.date_iso DESC, m.id DESC LIMIT ?",
                params + filter_state["params"]
                + [fetch_limit]).fetchall()
        return capped(rows, False)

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
            self._scan_title_changed += 1

    def case_messages(self, case_id: int) -> list[sqlite3.Row]:
        with self.lock:
            return self.conn.execute(
                "SELECT * FROM messages WHERE case_id = ? ORDER BY date_iso, id",
                (case_id,)).fetchall()

    def case_message_index(self, case_id: int) -> list[sqlite3.Row]:
        """Id and date of every message in a case, oldest first.

        The case page filters and stages by this list and only
        loads full rows (body, headers) for the messages it
        actually shows; a long thread used to load all of them
        on every open."""
        with self.lock:
            return self.conn.execute(
                "SELECT id, date_iso FROM messages WHERE case_id = ? "
                "ORDER BY date_iso, id", (case_id,)).fetchall()

    def messages_by_ids(self, message_ids: list[int]) -> list[sqlite3.Row]:
        """Full message rows in the given id order, chunked."""
        by_id: dict[int, sqlite3.Row] = {}
        with self.lock:
            for start in range(0, len(message_ids), BULK_CHUNK):
                chunk = message_ids[start:start + BULK_CHUNK]
                marks = ",".join("?" * len(chunk))
                for row in self.conn.execute(
                        f"SELECT * FROM messages WHERE id IN ({marks})",
                        chunk):
                    by_id[int(row["id"])] = row
        return [by_id[i] for i in message_ids if i in by_id]

    def message_locations(self, message_id: int) -> list[sqlite3.Row]:
        with self.lock:
            return self.conn.execute(
                """
                SELECT l.*, s.name AS source_name, s.type AS source_type
                FROM locations l JOIN sources s ON s.id = l.source_id
                WHERE l.message_id = ? ORDER BY l.present DESC, s.id
                """, (message_id,)).fetchall()

    def locations_for_messages(
            self, message_ids: list[int]) -> dict[int, list]:
        """Locations for many messages in chunked queries.

        The case page asked message_locations once per message
        (and original_status asked again), an N+1 under the
        store lock on every open of a long thread."""
        result: dict[int, list] = {i: [] for i in message_ids}
        with self.lock:
            for start in range(0, len(message_ids), BULK_CHUNK):
                chunk = message_ids[start:start + BULK_CHUNK]
                marks = ",".join("?" * len(chunk))
                for row in self.conn.execute(
                        f"""
                        SELECT l.*, s.name AS source_name,
                               s.type AS source_type
                        FROM locations l
                        JOIN sources s ON s.id = l.source_id
                        WHERE l.message_id IN ({marks})
                        ORDER BY l.present DESC, s.id
                        """, chunk):
                    result[int(row["message_id"])].append(row)
        return result

    def get_message(self, message_id: int) -> sqlite3.Row | None:
        with self.lock:
            return self.conn.execute(
                "SELECT * FROM messages WHERE id = ?", (message_id,)).fetchone()

    def original_status(self, message_id: int, message=None,
                        locations=None) -> dict:
        """Find a present location whose original still is this
        message, verifying each one (see original_matches).

        Returns status 'matched' with the raw bytes (file/range/
        becky), the parsed mail, and the locator of the location
        that matched; 'mismatch' when locations could be read
        but now point at a different mail; 'unreadable' when no
        location could be read; 'missing' when no present
        location is recorded.  Callers show the stored body and
        suppress attachment/raw links on mismatch instead of
        serving another mail's content.  The case page passes
        the message row and locations it already fetched in
        bulk; the verification itself is unchanged."""
        if message is None:
            message = self.get_message(message_id)
        if message is None:
            return {"status": "missing", "raw": None,
                    "parsed": None, "locator": None}
        stored = dict(message)
        if locations is None:
            locations = self.message_locations(message_id)
        present = [loc for loc in locations if loc["present"]]
        if not present:
            return {"status": "missing", "raw": None,
                    "parsed": None, "locator": None}
        saw_mismatch = False
        broken = ""
        for loc in present:
            locator, locator_error = parse_locator(
                loc["locator_json"])
            if locator_error:
                broken = locator_error
                continue
            kind = locator.get("kind")
            if kind in ("file", "range", "becky"):
                raw = read_original_raw(locator)
                if not raw:
                    continue
                parsed = parse_raw_mail(raw)
                if original_matches(stored, parsed):
                    return {"status": "matched", "raw": raw,
                            "parsed": parsed, "locator": locator}
                saw_mismatch = True
            elif kind == "pst":
                try:
                    with contextlib.closing(_pst_candidates(
                            locator, stored)) as candidates:
                        for parsed, _message in candidates:
                            if original_matches(stored, parsed):
                                return {"status": "matched",
                                        "raw": None,
                                        "parsed": parsed,
                                        "locator": locator}
                            saw_mismatch = True
                except Exception:
                    continue
            elif kind == "msg":
                errors: list[str] = []
                parsed = _parse_msg_file(
                    Path(locator.get("path", "")), errors)
                if parsed is None or errors:
                    continue
                if original_matches(stored, parsed):
                    return {"status": "matched", "raw": None,
                            "parsed": parsed, "locator": locator}
                saw_mismatch = True
        return {"status": "mismatch" if saw_mismatch else "unreadable",
                "raw": None, "parsed": None, "locator": None,
                "broken": broken}

    def case_attachment_count(self, case_id: int) -> int:
        with self.lock:
            rows = self.conn.execute(
                "SELECT attachments_json FROM messages "
                "WHERE case_id = ? AND attachments_json != '[]'",
                (case_id,)).fetchall()
        total = 0
        for row in rows:
            try:
                items = json.loads(row[0] or "[]")
            except (ValueError, TypeError):
                continue
            if isinstance(items, list):
                total += len(items)
        return total

    def save_case_attachments(self, case_id: int,
                              directory: str,
                              progress=None) -> dict:
        """Save every attachment of every mail in the case."""
        return self._save_attachments(
            self.case_messages(case_id), directory,
            progress=progress)

    def save_message_attachments(self, message_id: int,
                                 directory: str,
                                 progress=None) -> dict:
        """Save every attachment of one mail."""
        message = self.get_message(message_id)
        if message is None:
            raise ValueError(
                "対象のメールが見つかりません。"
                "すでに削除されている可能性があります")
        return self._save_attachments(
            [message], directory, progress=progress)

    def _save_attachments(self, messages, directory: str,
                          progress=None) -> dict:
        """Save the attachments of the given mails.

        The directory is created when missing.  Existing
        files are never overwritten (see
        unique_attachment_path).  Attachments whose original
        is missing, unreadable, or pointing at a different
        mail are skipped and reported by name, so one bad
        original does not lose the rest.
        """
        target_text = str(directory or "").strip()
        if not target_text:
            raise ValueError("保存先ディレクトリを指定してください")
        target = Path(target_text).expanduser()
        if target.exists() and not target.is_dir():
            raise ValueError(
                f"保存先がディレクトリではありません: {target_text}")
        try:
            target.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise ValueError(
                f"保存先ディレクトリを作れませんでした: {exc}")
        plan = []
        for message in messages:
            try:
                attachments = json.loads(
                    message["attachments_json"] or "[]")
                if not isinstance(attachments, list):
                    attachments = []
            except (ValueError, TypeError):
                attachments = []
            for index, att in enumerate(attachments):
                name = (att.get("name", "")
                        if isinstance(att, dict) else str(att))
                plan.append((message, index, name))
        saved: list[str] = []
        skipped: list[str] = []
        for done, (message, index, stored_name) in enumerate(
                plan, start=1):
            result = None
            locations = [loc for loc in self.message_locations(
                int(message["id"])) if loc["present"]]
            for loc in locations:
                locator, locator_error = parse_locator(
                    loc["locator_json"])
                if locator_error:
                    continue
                try:
                    result = read_original_attachment(
                        locator, index, stored=dict(message))
                except SourceError:
                    result = None
                if result:
                    break
            shown = stored_name or f"attachment-{index + 1}"
            if not result:
                skipped.append(shown)
            else:
                name, _content_type, data = result
                safe = sanitize_attachment_filename(
                    name or stored_name,
                    f"attachment-{index + 1}")
                path = unique_attachment_path(target, safe)
                try:
                    # Exclusive create: the name was free a
                    # moment ago, and another program taking
                    # it meanwhile must not be overwritten.
                    with open(path, "xb") as handle:
                        handle.write(data)
                except FileExistsError:
                    path = unique_attachment_path(target, safe)
                    with open(path, "xb") as handle:
                        handle.write(data)
                except OSError as exc:
                    skipped.append(f"{shown} ({exc})")
                else:
                    saved.append(path.name)
            self._report_progress(
                progress, done, len(plan),
                "添付ファイルを保存中")
        return {"directory": str(target), "saved": saved,
                "skipped": skipped, "total": len(plan)}

    def update_case(self, case_id: int, status: str, priority: str,
                    due_date: str, memo: str, tags: str,
                    expected_token: str | None = None,
                    label: str | None = None):
        if status not in STATUSES:
            raise ValueError(f"ステータスが不正です: {status}")
        if priority not in PRIORITIES:
            raise ValueError(f"優先度が不正です: {priority}")
        if due_date:
            try:
                datetime.strptime(due_date, "%Y-%m-%d")
            except ValueError:
                raise ValueError(f"期限の日付が不正です: {due_date}")
        if label is not None:
            # One short line shown framed in the list; line
            # breaks would break that row layout.
            label = " ".join(str(label).split())
            if len(label) > 100:
                raise ValueError(
                    "ラベルは100文字以内で指定してください")
        with self.lock:
            current = self.conn.execute(
                "SELECT status, priority, due_date, memo, label, "
                "tags, new_flag FROM cases WHERE id = ?",
                (case_id,)).fetchone()
            if current is None:
                raise ValueError(
                    "対象の案件が見つかりません。"
                    "すでに削除されている可能性があります")
            if expected_token is not None and \
                    case_edit_token(current) != expected_token:
                raise ConflictError(
                    "この案件は、画面を開いた後に別のタブや"
                    "端末で変更されています。保存するとその"
                    "変更を上書きするため、保存しませんでした。"
                    "現在の保存内容を確認して、必要なら"
                    "もう一度保存してください。",
                    current=dict(current))
            # Drop only the aggregates the changed fields feed:
            # a memo-only save used to drop stats, count, and
            # tag tallies too, and the next top page paid the
            # whole recompute.  The list rows always drop (see
            # _note_small_write).
            status_changed = current["status"] != status
            tags_changed = parse_tags(current["tags"]) \
                != parse_tags(tags)
            due_changed = (current["due_date"] or "") != due_date
            new_cleared = bool(current["new_flag"])

            def drop(key):
                if key[0] == "stats":
                    return status_changed or due_changed \
                        or new_cleared
                if key[0] == "count":
                    return status_changed or tags_changed \
                        or new_cleared
                if key[0] in ("all_tags", "tag_counts",
                              "tags_by_use", "tag_ids"):
                    return tags_changed
                if key[0] == "tag_status_counts":
                    return tags_changed or status_changed
                return False

            self._write_small(
                "UPDATE cases SET status = ?, priority = ?, due_date = ?, "
                "memo = ?, label = ?, tags = ?, new_flag = 0, "
                "updated_at = ? WHERE id = ?",
                (status, priority, due_date or None, memo,
                 current["label"] if label is None else label,
                 format_tags(tags), now_iso(), case_id),
                drop=drop)
        return True

    # -- settings ---------------------------------------------------------
    def get_setting(self, key: str, default: str = "") -> str:
        # Every page reads several settings; load them once and
        # keep the copy current in set_setting.  This process is
        # the only writer.
        with self.lock:
            if self._settings_cache is None:
                if self._closed:
                    return default
                self._settings_cache = {
                    r[0]: r[1] for r in self.conn.execute(
                        "SELECT key, value FROM settings")}
            return self._settings_cache.get(key, default)

    def status_labels(self) -> dict:
        """Display names for the statuses, from the setting."""
        return status_labels_from_setting(
            self.get_setting("status_labels", ""))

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
    def clear_new_flag(self, case_id: int) -> bool:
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
        return bool(cleared)

    def _check_expected(self, case_id: int, column: str,
                        expected, wanted) -> None:
        """Refuse an in-place edit based on a stale value.

        expected is what the page showed; when the stored
        value is neither that nor already the wanted value,
        another tab/device changed it in between."""
        if expected is None:
            return
        with self.lock:
            row = self.conn.execute(
                f"SELECT {column} FROM cases WHERE id = ?",
                (case_id,)).fetchone()
        if row is None:
            raise ValueError("対象の案件が見つかりません")
        current = row[0] or ""
        if column == "priority":
            current = display_priority(current)
            expected = display_priority(expected)
        if column == "tags":
            if parse_tags(current) == parse_tags(expected) \
                    or parse_tags(current) == parse_tags(wanted):
                return
        elif current == expected or current == (wanted or ""):
            return
        raise ConflictError(
            "この案件は別のタブや端末で変更されています。"
            "画面を更新して現在の内容を確認してください。",
            current={column: current})

    def update_case_priority(self, case_id: int, priority: str,
                             expected: str | None = None) -> bool:
        # Priority always has a value; blank (none) is not settable.
        if priority not in PRIORITIES:
            return False
        self._check_expected(case_id, "priority", expected, priority)
        # Priority is not part of any cached aggregate.
        return self._write_small(
            "UPDATE cases SET priority = ?, updated_at = ? WHERE id = ?",
            (priority, now_iso(), case_id)) > 0

    def update_case_due(self, case_id: int, due_date: str,
                        expected: str | None = None) -> bool:
        if due_date:
            try:
                datetime.strptime(due_date, "%Y-%m-%d")
            except ValueError:
                return False
        self._check_expected(case_id, "due_date", expected, due_date)
        # Only the overdue figure in stats can change.
        return self._write_small(
            "UPDATE cases SET due_date = ?, updated_at = ? WHERE id = ?",
            (due_date or None, now_iso(), case_id),
            drop=lambda key: key[0] == "stats") > 0

    def update_case_tags(self, case_id: int, tags,
                         expected=None) -> list[str] | None:
        """Replace one case's tags (list-page tag dropdown).

        Returns the saved tag list, or None when the case does not
        exist.  The new-arrival flag is left alone, as with bulk
        tagging: tagging is not reading."""
        wanted = parse_tags(tags)
        self._check_expected(case_id, "tags", expected, wanted)
        changed = self._write_small(
            "UPDATE cases SET tags = ?, updated_at = ? WHERE id = ?",
            (format_tags(wanted), now_iso(), case_id),
            drop=lambda key: key[0] in ("all_tags", "tag_counts", "tags_by_use",
                                         "tag_status_counts", "tag_ids")
            or (key[0] == "count" and len(key) > 11 and key[11]))
        return wanted if changed else None

    @staticmethod
    def _chunks(values, size: int | None = None):
        # size defaults through the module constant so tests
        # can shrink it.
        size = BULK_CHUNK if size is None else size
        values = list(values)
        for start in range(0, len(values), size):
            yield values[start:start + size]

    @staticmethod
    def _report_progress(progress, done: int, total: int,
                         label: str) -> None:
        if progress is not None:
            try:
                progress(done, total, label)
            except Exception:
                pass

    def bulk_update_status(self, case_ids: list[int], status: str,
                           progress=None) -> int:
        if status not in STATUSES:
            raise ValueError(f"ステータスが不正です: {status}")
        if not case_ids:
            return 0
        # Chunked: one unbounded IN list hit the SQLite
        # variable limit on large selections, and one statement
        # held the lock for the whole update.  Each chunk
        # commits on its own; re-running after an interruption
        # is harmless because the update is idempotent.
        # Status feeds stats, filtered counts and per-tag
        # status counts; tag lists themselves do not change.
        ids = list(dict.fromkeys(int(i) for i in case_ids))
        changed = 0
        processed = 0
        for chunk in self._chunks(ids):
            placeholders = ",".join("?" * len(chunk))
            changed += self._write_small(
                f"UPDATE cases SET status = ?, new_flag = 0, "
                f"updated_at = ? WHERE id IN ({placeholders})",
                [status, now_iso(), *chunk],
                drop=lambda key: key[0] in ("stats", "count",
                                             "tag_status_counts"))
            processed += len(chunk)
            self._report_progress(progress, processed, len(ids),
                                  "ステータス変更中")
        return changed

    @staticmethod
    def _period_where(date_from: str = "", date_to: str = "",
                      current_status: str = ""):
        """WHERE for the period bulk operations.

        A case is in the period when its latest message date
        falls in the range -- the long-standing meaning of the
        date bulk status change, kept for both period
        operations so one period means one set of cases.  A
        case with mail inside the period but a newer latest
        message outside it is not included.  Both dates empty
        means every case; the screens show the target count
        before executing, which is what makes that safe.
        This differs from the condition-based bulk operations,
        whose mail-date range matches a case when a matching
        mail falls in the range."""
        clauses, params = [], []
        if date_from or date_to:
            # Local calendar dates (see local_date_range_utc);
            # date(last_message_at) compared in UTC, so a case
            # whose latest mail arrived at 00:30 Japan time on
            # January 1 counted as December 31 here while the
            # list showed it on January 1.
            try:
                start, end = local_date_range_utc(date_from, date_to)
            except ValueError:
                clauses.append("1 = 0")
            else:
                if start:
                    clauses.append("last_message_at >= ?")
                    params.append(start)
                if end:
                    clauses.append("last_message_at < ?")
                    params.append(end)
        if current_status:
            clauses.append("status = ?")
            params.append(current_status)
        where = (" WHERE " + " AND ".join(clauses)) if clauses else ""
        return where, params

    def count_cases_by_period(self, date_from: str = "",
                              date_to: str = "",
                              current_status: str = "",
                              status: str = "") -> dict:
        """Target counts for the period bulk operations.

        matched: cases in the period; status_cases: of those,
        cases whose status would change to `status`;
        new_cases: of those, cases with the new flag set.
        Shown before executing so a period-only operation,
        including both dates empty, never runs blind."""
        where, params = self._period_where(
            date_from, date_to, current_status)
        with self.lock:
            row = self.conn.execute(
                "SELECT COUNT(*) AS matched, "
                "COALESCE(SUM(new_flag), 0) AS new_cases, "
                "COALESCE(SUM(status != ?), 0) AS status_cases "
                f"FROM cases{where}",
                [status, *params]).fetchone()
        return {"matched": int(row["matched"]),
                "new_cases": int(row["new_cases"]),
                "status_cases": int(row["status_cases"])}

    def _period_case_ids(self, where: str, params: list,
                         after_id: int) -> list[int]:
        """Next chunk of period target ids past the cursor."""
        clause = (" AND" if where else " WHERE") + " id > ?"
        with self.lock:
            return [int(r[0]) for r in self.conn.execute(
                f"SELECT id FROM cases{where}{clause} "
                "ORDER BY id LIMIT ?",
                [*params, after_id, BULK_CHUNK])]

    def bulk_update_status_by_date(self, status: str, date_from: str = "",
                                   date_to: str = "",
                                   current_status: str = "",
                                   progress=None) -> int:
        with self._exclusive_operation():
            """Update cases whose latest message date falls in the range.

            Both dates empty updates every case; the screen shows
            the count first.  Like every status change this also
            clears the new flag.  Chunked by id cursor so the
            lock is released between chunks and progress can be
            shown; the cursor also keeps a same-status update
            from matching its own rows forever."""
            if status not in STATUSES:
                return 0
            where, params = self._period_where(
                date_from, date_to, current_status)
            total = self.count_cases_by_period(
                date_from, date_to, current_status)["matched"]
            changed = 0
            after_id = 0
            while True:
                ids = self._period_case_ids(where, params, after_id)
                if not ids:
                    break
                after_id = ids[-1]
                marks = ",".join("?" * len(ids))
                with self.lock:
                    stale_before = (self.conn.total_changes
                                    != self._agg_cache_changes)
                    cur = self.conn.execute(
                        "UPDATE cases SET status = ?, new_flag = 0, "
                        f"updated_at = ? WHERE id IN ({marks})",
                        [status, now_iso(), *ids])
                    self.conn.commit()
                    if cur.rowcount:
                        self._after_bulk_write(
                            stale_before,
                            drop=lambda key: key[0] in (
                                "stats", "count",
                                "tag_status_counts"))
                    changed += cur.rowcount
                self._report_progress(progress, changed, total,
                                      "期間でステータス変更中")
            return changed

    def clear_new_flag_by_period(self, date_from: str = "",
                                 date_to: str = "",
                                 current_status: str = "",
                                 progress=None) -> int:
        with self._exclusive_operation():
            """Clear the new flag on cases in the period.

            Same period meaning as bulk_update_status_by_date:
            the case's latest message date in the range, both
            dates empty meaning every case.  Returns how many
            cases had the flag cleared.  Chunked like the
            status form, releasing the lock between chunks."""
            where, params = self._period_where(
                date_from, date_to, current_status)
            where += (" AND" if where else " WHERE") + " new_flag = 1"
            total = self.count_cases_by_period(
                date_from, date_to, current_status)["new_cases"]
            changed = 0
            after_id = 0
            while True:
                ids = self._period_case_ids(where, params, after_id)
                if not ids:
                    break
                after_id = ids[-1]
                marks = ",".join("?" * len(ids))
                with self.lock:
                    stale_before = (self.conn.total_changes
                                    != self._agg_cache_changes)
                    cur = self.conn.execute(
                        "UPDATE cases SET new_flag = 0 "
                        f"WHERE id IN ({marks}) AND new_flag = 1", ids)
                    self.conn.commit()
                    if cur.rowcount:
                        self._after_bulk_write(
                            stale_before,
                            drop=lambda key: key[0] == "stats"
                            or (key[0] == "count" and len(key) > 5
                                and key[5]))
                    changed += cur.rowcount
                self._report_progress(progress, changed, total,
                                      "新着マーク削除中")
            return changed

    def count_missing_messages(self) -> int:
        # Cached like the other aggregates and computed on a
        # read connection: the sources page used to recount
        # this (a probe per message) under the store lock on
        # every open.  Writes that can change it drop the
        # entry; a scan invalidates through total_changes.
        return int(self._cached(
            ("missing_count",),
            lambda conn: conn.execute(
                "SELECT COUNT(*) FROM messages m WHERE NOT EXISTS "
                "(SELECT 1 FROM locations l WHERE l.message_id = m.id "
                "AND l.present = 1)").fetchone()[0]))

    def _delete_messages(self, ids: list[int],
                         progress=None) -> tuple[int, int]:
        """Delete message records; cases left empty are deleted too.

        Chunked, committing and releasing the lock between
        chunks: deleting every missing-original record used to
        be one unbounded IN list (variable limit) under one
        lock hold, with a per-case cleanup query each.  An
        interrupted run leaves the rest for a re-run, which
        finds them the same way.  Returns (messages, cases)
        deleted."""
        ids = list(dict.fromkeys(int(i) for i in ids))
        if not ids:
            return 0, 0
        case_ids: set[int] = set()
        deleted = 0
        for chunk in self._chunks(ids):
            marks = ",".join("?" * len(chunk))
            with self.lock:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                try:
                    case_ids.update(int(r[0]) for r in self.conn.execute(
                        f"SELECT DISTINCT case_id FROM messages "
                        f"WHERE id IN ({marks})", chunk))
                    self.conn.execute(
                        f"DELETE FROM locations "
                        f"WHERE message_id IN ({marks})", chunk)
                    if self.fts and self._fts_rebuilding:
                        # The refill thread owns the index; hand
                        # it the old values so it can remove
                        # these documents when it catches up
                        # (the content rows are about to
                        # disappear, and an external-content
                        # index cannot reconstruct the indexed
                        # terms without them).
                        for r in self.conn.execute(
                                f"SELECT id, subject, sender, "
                                f"recipients, body_text FROM messages "
                                f"WHERE id IN ({marks})", chunk):
                            if int(r[0]) not in self._fts_dirty:
                                self._fts_dirty[int(r[0])] = (
                                    r[1], r[2], r[3], r[4])
                    elif self.fts:
                        # Before the content rows go: a plain
                        # DELETE on an external-content index
                        # reads the old values from them.
                        try:
                            self.conn.execute(
                                f"DELETE FROM messages_fts "
                                f"WHERE rowid IN ({marks})", chunk)
                        except Exception:
                            pass
                    cur = self.conn.execute(
                        f"DELETE FROM messages WHERE id IN ({marks})",
                        chunk)
                    deleted += cur.rowcount
                    self.conn.commit()
                except Exception:
                    self.conn.rollback()
                    raise
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "stats", "count", "all_tags", "tag_counts", "tags_by_use",
                        "tag_status_counts", "tag_ids",
                        "missing_count", "missing_by_folder"))
                self._clear_search_cache()
            self._report_progress(progress, deleted, len(ids),
                                  "原本なしメール削除中")
        cases_deleted = 0
        for chunk in self._chunks(sorted(case_ids)):
            marks = ",".join("?" * len(chunk))
            with self.lock:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                try:
                    remaining = {
                        int(r[0]): r[1] for r in self.conn.execute(
                            f"SELECT case_id, MAX(date_iso) "
                            f"FROM messages WHERE case_id IN ({marks}) "
                            "GROUP BY case_id", chunk)}
                    empty = [c for c in chunk if c not in remaining]
                    self.conn.executemany(
                        "UPDATE cases SET last_message_at = ? "
                        "WHERE id = ?",
                        [(remaining[c], c) for c in chunk
                         if c in remaining])
                    if empty:
                        empty_marks = ",".join("?" * len(empty))
                        self.conn.execute(
                            f"DELETE FROM case_aliases "
                            f"WHERE case_id IN ({empty_marks})", empty)
                        cur = self.conn.execute(
                            f"DELETE FROM cases "
                            f"WHERE id IN ({empty_marks})", empty)
                        cases_deleted += cur.rowcount
                    self.conn.commit()
                except Exception:
                    self.conn.rollback()
                    raise
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "stats", "count", "all_tags", "tag_counts", "tags_by_use",
                        "tag_status_counts", "tag_ids",
                        "missing_count", "missing_by_folder"))
                self._clear_search_cache()
        return deleted, cases_deleted

    def delete_missing_messages(self, progress=None) -> tuple[int, int]:
        with self._exclusive_operation():
            """Delete DB records of mail whose original is gone everywhere."""
            conn = self._read_connection()
            try:
                ids = [int(r[0]) for r in conn.execute(
                    "SELECT m.id FROM messages m WHERE NOT EXISTS "
                    "(SELECT 1 FROM locations l WHERE l.message_id = m.id "
                    "AND l.present = 1)")]
            finally:
                conn.close()
            return self._delete_messages(ids, progress=progress)

    def delete_missing_message(self, message_id: int) -> tuple[bool, int | None]:
        with self._exclusive_operation():
            """Delete one missing-original message record.
            Returns (deleted, case_id); case_id is None when the case
            itself was deleted with it."""
            with self.lock:
                row = self.conn.execute(
                    "SELECT case_id FROM messages m WHERE m.id = ? AND NOT EXISTS "
                    "(SELECT 1 FROM locations l WHERE l.message_id = m.id "
                    "AND l.present = 1)", (message_id,)).fetchone()
            if row is None:
                return False, None
            case_id = int(row[0])
            _, cases_deleted = self._delete_messages([message_id])
            return True, (None if cases_deleted else case_id)

    def missing_by_folder(self) -> list[dict]:
        """Missing-original counts grouped by source and folder.

        Cached and read-connection computed like
        count_missing_messages; rows are dicts so the cached
        value outlives the connection."""
        rows = self._cached(
            ("missing_by_folder",),
            lambda conn: [dict(r) for r in conn.execute(
                "SELECT l.source_id, s.name AS source_name, l.folder_path, "
                "COUNT(DISTINCT m.id) AS count "
                "FROM messages m "
                "JOIN locations l ON l.message_id = m.id AND l.present = 0 "
                "JOIN sources s ON s.id = l.source_id "
                "WHERE NOT EXISTS (SELECT 1 FROM locations p "
                "WHERE p.message_id = m.id AND p.present = 1) "
                "GROUP BY l.source_id, l.folder_path "
                "ORDER BY s.id, l.folder_path")])
        return [dict(r) for r in rows]

    def delete_missing_in_folder(self, source_id: int,
                                 folder_path: str,
                                 progress=None) -> tuple[int, int]:
        with self._exclusive_operation():
            """Delete missing-original mail recorded under one folder."""
            conn = self._read_connection()
            try:
                ids = [int(r[0]) for r in conn.execute(
                    "SELECT DISTINCT m.id FROM messages m "
                    "JOIN locations l ON l.message_id = m.id AND l.present = 0 "
                    "WHERE l.source_id = ? AND l.folder_path = ? "
                    "AND NOT EXISTS (SELECT 1 FROM locations p "
                    "WHERE p.message_id = m.id AND p.present = 1)",
                    (source_id, folder_path))]
            finally:
                conn.close()
            return self._delete_messages(ids, progress=progress)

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
            # A tag with only a memo is still a known tag, so
            # the memo cannot be orphaned out of sight when
            # the last case or rule using the tag goes away.
            for (value,) in conn.execute(
                    "SELECT tag FROM tag_memos WHERE memo <> ''"):
                tags.append(value)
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

    def tags_by_use(self) -> list[tuple[str, int]]:
        """Every known tag with its case count, most used first.

        Tag pickers list tags in this order so the ones reached
        for often sit at the top even as the tag set grows; ties
        fall back to name order.  Tags named only by an auto-tag
        rule count as zero and sink to the end."""
        return list(self._cached(("tags_by_use",),
                                 self._tags_by_use_uncached))

    def _tags_by_use_uncached(self, conn=None) -> list[tuple[str, int]]:
        counts: dict[str, int] = {}
        with self.lock if conn is None else contextlib.nullcontext():
            conn = conn or self.conn
            for value, count in conn.execute(
                    "SELECT tags, COUNT(*) FROM cases WHERE tags <> '' "
                    "GROUP BY tags"):
                for tag in parse_tags(value):
                    counts[tag] = counts.get(tag, 0) + count
            for (value,) in conn.execute(
                    "SELECT DISTINCT tag FROM tag_rules WHERE tag <> ''"):
                for tag in parse_tags(value):
                    counts.setdefault(tag, 0)
            for (value,) in conn.execute(
                    "SELECT tag FROM tag_memos WHERE memo <> ''"):
                counts.setdefault(value, 0)
        return sorted(counts.items(),
                      key=lambda item: (-item[1], item[0]))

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

    # -- tag groups -------------------------------------------------------
    # Groups only organize tags; they never change which tags a
    # case carries.  A tag sits in at most one group, like a
    # bookmark in one folder, so every picker can show each tag
    # exactly once: root groups first, then ungrouped tags.
    def list_tag_groups(self) -> list[dict]:
        with self.lock:
            return [dict(r) for r in self.conn.execute(
                "SELECT id, name, parent_id FROM tag_groups "
                "ORDER BY name, id")]

    def tag_group_members(self) -> dict:
        """Tag name -> group id, for grouped tags only."""
        with self.lock:
            return {r[0]: int(r[1]) for r in self.conn.execute(
                "SELECT tag, group_id FROM tag_group_tags")}

    # -- tag memos --------------------------------------------------------
    # One memo per tag, beside the per-case memo.  The memo
    # keeps the tag known (listed, renameable) even when no
    # case or rule uses it any more; clearing the memo is
    # what removes that last trace.  Removing the tag from
    # cases never touches the memo.  Each memo also remembers
    # whether its Markdown display switch was checked, so it
    # opens the same way next time; a checked switch on an
    # empty memo keeps a row with no text, which does not by
    # itself make the tag known.
    def tag_memos(self) -> dict:
        """Tag name -> memo text, for tags with a memo."""
        with self.lock:
            return {r[0]: r[1] for r in self.conn.execute(
                "SELECT tag, memo FROM tag_memos "
                "WHERE memo <> ''")}

    def tag_memo_markdown(self) -> dict:
        """Tag name -> Markdown switch checked, for rows."""
        with self.lock:
            return {r[0]: bool(r[1]) for r in self.conn.execute(
                "SELECT tag, markdown FROM tag_memos")}

    def get_tag_memo(self, tag: str) -> str:
        with self.lock:
            row = self.conn.execute(
                "SELECT memo FROM tag_memos WHERE tag = ?",
                (tag,)).fetchone()
            return row[0] if row else ""

    @staticmethod
    def _validate_tag_name(tag: str) -> str:
        tag = (tag or "").strip()
        if not tag or parse_tags(tag) != [tag] \
                or any(ord(c) < 32 for c in tag) \
                or tag.startswith(TAG_GROUP_VALUE_PREFIX):
            raise ValueError(
                "タグ名を指定してください。"
                "カンマやセミコロンで区切る形や、"
                f"{TAG_GROUP_VALUE_PREFIX} で始まる名前は"
                "使えません")
        if len(tag) > 200:
            raise ValueError("タグ名は200文字以内にしてください")
        return tag

    def set_tag_memo(self, tag: str, memo: str,
                     markdown: bool | None = None) -> bool:
        """Save one tag memo; blank clears the text.

        Returns True when a memo is stored afterwards.  A
        memo-only tag becomes a known tag, so the tag
        aggregates are dropped like other tag writes.  The
        Markdown switch state is kept unless markdown is
        given; clearing the text keeps a checked switch, so
        the next memo for this tag opens the same way."""
        tag = self._validate_tag_name(tag)
        memo = clean_text(memo)
        drop = lambda key: key[0] in (  # noqa: E731
            "all_tags", "tags_by_use")
        with self.lock:
            row = self.conn.execute(
                "SELECT markdown FROM tag_memos WHERE tag = ?",
                (tag,)).fetchone()
        checked = bool(row[0]) if row else False
        if markdown is not None:
            checked = bool(markdown)
        if memo.strip() or checked:
            self._write_small(
                "INSERT INTO tag_memos"
                "(tag, memo, markdown, updated_at) "
                "VALUES (?, ?, ?, ?) ON CONFLICT(tag) DO UPDATE "
                "SET memo = excluded.memo, "
                "markdown = excluded.markdown, "
                "updated_at = excluded.updated_at",
                (tag, memo if memo.strip() else "",
                 1 if checked else 0, now_iso()), drop=drop)
            return bool(memo.strip())
        self._write_small(
            "DELETE FROM tag_memos WHERE tag = ?", (tag,),
            drop=drop)
        return False

    def set_tag_memo_markdown(self, tag: str,
                              markdown: bool) -> bool:
        """Remember one tag memo's Markdown switch state."""
        tag = self._validate_tag_name(tag)
        drop = lambda key: key[0] in (  # noqa: E731
            "all_tags", "tags_by_use")
        if markdown:
            self._write_small(
                "INSERT INTO tag_memos"
                "(tag, memo, markdown, updated_at) "
                "VALUES (?, '', 1, ?) ON CONFLICT(tag) DO UPDATE "
                "SET markdown = 1, "
                "updated_at = excluded.updated_at",
                (tag, now_iso()), drop=drop)
        else:
            # Unchecking an empty memo leaves nothing to keep.
            self._write_small(
                "DELETE FROM tag_memos WHERE tag = ? "
                "AND memo = ''", (tag,), drop=drop)
            self._write_small(
                "UPDATE tag_memos SET markdown = 0, "
                "updated_at = ? WHERE tag = ?",
                (now_iso(), tag), drop=drop)
        return True

    # -- tag group memos --------------------------------------------------
    # One memo per tag group, shown for every tag filed
    # under the group, including tags in descendant
    # groups.  The memo is keyed by group id, so renaming
    # or reparenting the group keeps it, and moving a tag
    # changes which group memos show for that tag without
    # copying or deleting any memo.  Deleting the group
    # deletes its own memo; descendant groups keep theirs.
    # The Markdown switch is remembered per group memo,
    # like the tag and case memos.
    def tag_group_memos(self) -> dict:
        """Group id -> memo text, for groups with a memo."""
        with self.lock:
            return {int(r[0]): r[1] for r in self.conn.execute(
                "SELECT group_id, memo FROM tag_group_memos "
                "WHERE memo <> ''")}

    def tag_group_memo_markdown(self) -> dict:
        """Group id -> Markdown switch checked, for rows."""
        with self.lock:
            return {int(r[0]): bool(r[1])
                    for r in self.conn.execute(
                        "SELECT group_id, markdown "
                        "FROM tag_group_memos")}

    def get_tag_group_memo(self, group_id: int) -> str:
        with self.lock:
            row = self.conn.execute(
                "SELECT memo FROM tag_group_memos "
                "WHERE group_id = ?", (int(group_id),)).fetchone()
            return row[0] if row else ""

    def _require_tag_group(self, group_id: int) -> int:
        try:
            group_id = int(group_id)
        except (TypeError, ValueError):
            raise ValueError("グループが見つかりません")
        with self.lock:
            row = self.conn.execute(
                "SELECT 1 FROM tag_groups WHERE id = ?",
                (group_id,)).fetchone()
        if row is None:
            raise ValueError(
                "グループが見つかりません。"
                "すでに削除されている可能性があります")
        return group_id

    def set_tag_group_memo(self, group_id: int, memo: str,
                           markdown: bool | None = None) -> bool:
        """Save one tag group memo; blank clears the text.

        Returns True when a memo is stored afterwards.  The
        Markdown switch state is kept unless markdown is
        given; clearing the text keeps a checked switch, so
        the next memo for this group opens the same way."""
        group_id = self._require_tag_group(group_id)
        memo = clean_text(memo)
        with self.lock:
            row = self.conn.execute(
                "SELECT markdown FROM tag_group_memos "
                "WHERE group_id = ?", (group_id,)).fetchone()
        checked = bool(row[0]) if row else False
        if markdown is not None:
            checked = bool(markdown)
        if memo.strip() or checked:
            self._write_small(
                "INSERT INTO tag_group_memos"
                "(group_id, memo, markdown, updated_at) "
                "VALUES (?, ?, ?, ?) "
                "ON CONFLICT(group_id) DO UPDATE "
                "SET memo = excluded.memo, "
                "markdown = excluded.markdown, "
                "updated_at = excluded.updated_at",
                (group_id, memo if memo.strip() else "",
                 1 if checked else 0, now_iso()))
            return bool(memo.strip())
        self._write_small(
            "DELETE FROM tag_group_memos WHERE group_id = ?",
            (group_id,))
        return False

    def set_tag_group_memo_markdown(self, group_id: int,
                                    markdown: bool) -> bool:
        """Remember one group memo's Markdown switch state.

        Returns False when the group does not exist, so the
        caller can answer not-found instead of storing a
        switch for a deleted group."""
        try:
            group_id = self._require_tag_group(group_id)
        except ValueError:
            return False
        if markdown:
            self._write_small(
                "INSERT INTO tag_group_memos"
                "(group_id, memo, markdown, updated_at) "
                "VALUES (?, '', 1, ?) "
                "ON CONFLICT(group_id) DO UPDATE "
                "SET markdown = 1, "
                "updated_at = excluded.updated_at",
                (group_id, now_iso()))
        else:
            # Unchecking an empty memo leaves nothing to keep.
            self._write_small(
                "DELETE FROM tag_group_memos "
                "WHERE group_id = ? AND memo = ''", (group_id,))
            self._write_small(
                "UPDATE tag_group_memos SET markdown = 0, "
                "updated_at = ? WHERE group_id = ?",
                (now_iso(), group_id))
        return True

    def set_case_memo_markdown(self, case_id: int,
                               markdown: bool) -> bool:
        """Remember one case memo's Markdown switch state."""
        return self._write_small(
            "UPDATE cases SET memo_markdown = ? WHERE id = ?",
            (1 if markdown else 0, case_id)) > 0

    @staticmethod
    def _group_children(groups) -> dict:
        children: dict = {}
        for group in groups:
            children.setdefault(group["parent_id"] or 0,
                                []).append(group)
        return children

    def _group_subtree_ids(self, groups, group_id: int) -> list[int]:
        children = self._group_children(groups)
        result = []
        stack = [group_id]
        while stack:
            current = stack.pop()
            if current in result:
                continue
            result.append(current)
            stack.extend(g["id"] for g in children.get(current, []))
        return result

    @staticmethod
    def _group_depth(groups, group_id: int) -> int:
        by_id = {g["id"]: g for g in groups}
        depth = 0
        current = group_id
        while current and current in by_id and depth <= 100:
            depth += 1
            current = by_id[current]["parent_id"] or 0
        return depth

    def _group_subtree_height(self, groups, group_id: int) -> int:
        children = self._group_children(groups)
        heights = [self._group_subtree_height(groups, g["id"])
                   for g in children.get(group_id, [])]
        return 1 + (max(heights) if heights else 0)

    def tag_group_path(self, group_id: int, groups=None) -> str:
        groups = self.list_tag_groups() if groups is None else groups
        by_id = {g["id"]: g for g in groups}
        names = []
        current = group_id
        while current and current in by_id and len(names) <= 100:
            names.append(by_id[current]["name"])
            current = by_id[current]["parent_id"] or 0
        return " / ".join(reversed(names))

    def tags_in_tag_group(self, group_id: int) -> list[str]:
        """Tags in the group and every group below it.

        Group filtering includes descendant groups: pinning a
        parent group is meant to gather everything filed under
        it, not only the tags placed directly in it."""
        if not group_id:
            return []
        groups = self.list_tag_groups()
        if group_id not in {g["id"] for g in groups}:
            return []
        ids = set(self._group_subtree_ids(groups, group_id))
        members = self.tag_group_members()
        return sorted(tag for tag, gid in members.items()
                      if gid in ids)

    def _validate_tag_group(self, groups, name: str,
                            parent_id: int,
                            group_id: int = 0) -> str:
        name = (name or "").strip()
        if not name:
            raise ValueError("グループ名を指定してください")
        if len(name) > 50 or "/" in name or "\n" in name \
                or "'" in name or '"' in name:
            raise ValueError(
                "グループ名は50文字以内で、/ と引用符は"
                "使えません")
        by_id = {g["id"]: g for g in groups}
        if parent_id and parent_id not in by_id:
            raise ValueError(
                "親グループが見つかりません。"
                "すでに削除されている可能性があります")
        if group_id:
            if group_id not in by_id:
                raise ValueError(
                    "グループが見つかりません。"
                    "すでに削除されている可能性があります")
            if parent_id in self._group_subtree_ids(groups,
                                                     group_id):
                raise ValueError(
                    "グループを自分自身や下位グループの下へは"
                    "移動できません")
            height = self._group_subtree_height(groups, group_id)
        else:
            height = 1
        parent_depth = (self._group_depth(groups, parent_id)
                        if parent_id else 0)
        if parent_depth + height > TAG_GROUP_MAX_DEPTH:
            raise ValueError(
                f"グループは{TAG_GROUP_MAX_DEPTH}階層までです")
        for group in groups:
            if group["id"] != group_id \
                    and (group["parent_id"] or 0) == parent_id \
                    and group["name"] == name:
                raise ValueError(
                    "同じ場所に同じ名前のグループがあります")
        return name

    def create_tag_group(self, name: str,
                         parent_id: int = 0) -> int:
        with self.lock, self.conn:
            groups = self.list_tag_groups()
            name = self._validate_tag_group(groups, name, parent_id)
            cur = self.conn.execute(
                "INSERT INTO tag_groups(name, parent_id) "
                "VALUES (?, ?)",
                (name, parent_id or None))
            return int(cur.lastrowid)

    def update_tag_group(self, group_id: int, name: str,
                         parent_id: int = 0) -> None:
        with self.lock, self.conn:
            groups = self.list_tag_groups()
            name = self._validate_tag_group(
                groups, name, parent_id, group_id)
            self.conn.execute(
                "UPDATE tag_groups SET name = ?, parent_id = ? "
                "WHERE id = ?",
                (name, parent_id or None, group_id))

    def delete_tag_group(self, group_id: int) -> bool:
        """Delete one group without deleting any tag.

        Tags directly in it become ungrouped and child groups
        move up to the deleted group's parent, so organizing
        work below it is not lost with it.  The group's own
        memo is deleted with it; descendant groups keep
        theirs.  A pinned entry for the group is removed
        from the top-page setting."""
        with self.lock, self.conn:
            row = self.conn.execute(
                "SELECT parent_id FROM tag_groups WHERE id = ?",
                (group_id,)).fetchone()
            if row is None:
                return False
            self.conn.execute(
                "UPDATE tag_groups SET parent_id = ? "
                "WHERE parent_id = ?", (row[0], group_id))
            self.conn.execute(
                "DELETE FROM tag_group_tags WHERE group_id = ?",
                (group_id,))
            self.conn.execute(
                "DELETE FROM tag_group_memos WHERE group_id = ?",
                (group_id,))
            self.conn.execute(
                "DELETE FROM tag_groups WHERE id = ?", (group_id,))
            pinned = [v for v in self._stored_setting(
                "top_tag_groups").split(",") if v.strip()]
            kept = [v for v in pinned
                    if not (v.strip().isascii()
                            and v.strip().isdigit()
                            and int(v.strip()) == group_id)]
            if kept != pinned:
                self.conn.execute(
                    "INSERT INTO settings(key, value) VALUES (?, ?) "
                    "ON CONFLICT(key) DO UPDATE SET value = ?",
                    ("top_tag_groups", ",".join(kept),
                     ",".join(kept)))
                if self._settings_cache is not None:
                    self._settings_cache["top_tag_groups"] = \
                        ",".join(kept)
            return True

    def assign_tags_to_group(self, tags, group_id: int) -> int:
        """Move tags into a group, or out of any group when
        group_id is 0.  Returns how many tags were named."""
        wanted = parse_tags(tags)
        if not wanted:
            raise ValueError("タグを選んでください")
        with self.lock, self.conn:
            if group_id:
                found = self.conn.execute(
                    "SELECT 1 FROM tag_groups WHERE id = ?",
                    (group_id,)).fetchone()
                if found is None:
                    raise ValueError(
                        "グループが見つかりません。"
                        "すでに削除されている可能性があります")
                self.conn.executemany(
                    "INSERT INTO tag_group_tags(tag, group_id) "
                    "VALUES (?, ?) ON CONFLICT(tag) DO UPDATE "
                    "SET group_id = excluded.group_id",
                    [(tag, group_id) for tag in wanted])
            else:
                self.conn.executemany(
                    "DELETE FROM tag_group_tags WHERE tag = ?",
                    [(tag,) for tag in wanted])
            return len(wanted)

    def rename_tag(self, old: str, new: str) -> dict:
        """Rename one tag everywhere its name is stored.

        Cases carry tags as a comma-joined string, so the
        rewrite runs per distinct tag string containing the
        old name instead of per case.  Auto-tag rules, the
        group membership, the pinned top-page tags, and the
        tag memo follow in the same transaction.  Renaming
        onto a tag that already exists merges the two: cases
        carrying both end up with one copy, the merged tag
        keeps the destination tag's group when it has one
        (otherwise the old tag's group), and two memos are
        concatenated destination first, like a case merge,
        so neither memo is lost.  Returns what changed,
        including whether it was a merge."""
        old = old or ""
        new = (new or "").strip()
        if not old or parse_tags(old) != [old]:
            raise ValueError("変更元のタグが不正です")
        if not new or parse_tags(new) != [new] \
                or any(ord(c) < 32 for c in new) \
                or new.startswith(TAG_GROUP_VALUE_PREFIX):
            raise ValueError(
                "新しいタグ名を指定してください。"
                "カンマやセミコロンで区切る形や、"
                f"{TAG_GROUP_VALUE_PREFIX} で始まる名前は"
                "使えません")
        if len(new) > 200:
            raise ValueError("タグ名は200文字以内にしてください")
        if new == old:
            raise ValueError("新しいタグ名が今と同じです")

        def replaced(tags):
            return parse_tags(
                [new if tag == old else tag for tag in tags])

        with self._exclusive_operation():
            with self.lock:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                try:
                    case_strings = [
                        (value, count) for value, count
                        in self.conn.execute(
                            "SELECT tags, COUNT(*) FROM cases "
                            "WHERE tags LIKE ? ESCAPE '\\' "
                            "GROUP BY tags",
                            ("%" + old.replace("\\", "\\\\")
                             .replace("%", "\\%")
                             .replace("_", "\\_") + "%",))
                        if old in parse_tags(value)]
                    rules = [
                        row for row in self.conn.execute(
                            "SELECT id, tag FROM tag_rules")
                        if old in parse_tags(row[1])]
                    members = {
                        r[0]: int(r[1]) for r in self.conn.execute(
                            "SELECT tag, group_id "
                            "FROM tag_group_tags "
                            "WHERE tag IN (?, ?)", (old, new))}
                    top_tags = parse_tags(
                        self._stored_setting("top_tags"))
                    memos = {
                        r[0]: r[1] for r in self.conn.execute(
                            "SELECT tag, memo FROM tag_memos "
                            "WHERE tag IN (?, ?) "
                            "AND memo <> ''", (old, new))}
                    memo_flags = {
                        r[0]: bool(r[1]) for r in self.conn.execute(
                            "SELECT tag, markdown FROM tag_memos "
                            "WHERE tag IN (?, ?)", (old, new))}
                    if not case_strings and not rules \
                            and old not in members \
                            and old not in top_tags \
                            and old not in memos:
                        raise ValueError(
                            "そのタグが見つかりません。"
                            "すでに名前が変わっている"
                            "可能性があります")
                    merged = (
                        new in members or new in top_tags
                        or new in memos
                        or any(new in parse_tags(value)
                               for value, _count in
                               self.conn.execute(
                                   "SELECT DISTINCT tags "
                                   "FROM cases WHERE tags LIKE ? "
                                   "ESCAPE '\\'",
                                   ("%" + new.replace(
                                       "\\", "\\\\")
                                    .replace("%", "\\%")
                                    .replace("_", "\\_") + "%",)))
                        or any(new in parse_tags(row[0])
                               for row in self.conn.execute(
                                   "SELECT tag FROM tag_rules")))
                    changed_cases = 0
                    now = now_iso()
                    for value, count in case_strings:
                        updated = format_tags(
                            replaced(parse_tags(value)))
                        if updated == value:
                            continue
                        cur = self.conn.execute(
                            "UPDATE cases SET tags = ?, "
                            "updated_at = ? WHERE tags = ?",
                            (updated, now, value))
                        changed_cases += cur.rowcount
                    for rule_id, value in rules:
                        self.conn.execute(
                            "UPDATE tag_rules SET tag = ? "
                            "WHERE id = ?",
                            (format_tags(
                                replaced(parse_tags(value))),
                             rule_id))
                    if old in members:
                        if new in members:
                            self.conn.execute(
                                "DELETE FROM tag_group_tags "
                                "WHERE tag = ?", (old,))
                        else:
                            self.conn.execute(
                                "UPDATE tag_group_tags "
                                "SET tag = ? WHERE tag = ?",
                                (new, old))
                    if old in memos or old in memo_flags:
                        if new in memos or new in memo_flags:
                            # Merged memo keeps the switch when
                            # either side had it checked.
                            combined = memos.get(new, "").strip()
                            extra = memos.get(old, "").strip()
                            if extra and extra != combined:
                                combined = (combined + "\n\n"
                                            + extra
                                            if combined
                                            else extra)
                            checked = (memo_flags.get(old, False)
                                       or memo_flags.get(new,
                                                         False))
                            if combined or checked:
                                self.conn.execute(
                                    "INSERT INTO tag_memos"
                                    "(tag, memo, markdown, "
                                    "updated_at) VALUES (?, ?, ?, ?) "
                                    "ON CONFLICT(tag) DO UPDATE SET "
                                    "memo = excluded.memo, "
                                    "markdown = excluded.markdown, "
                                    "updated_at = "
                                    "excluded.updated_at",
                                    (new, combined,
                                     1 if checked else 0, now))
                            else:
                                self.conn.execute(
                                    "DELETE FROM tag_memos "
                                    "WHERE tag = ?", (new,))
                            self.conn.execute(
                                "DELETE FROM tag_memos "
                                "WHERE tag = ?", (old,))
                        else:
                            self.conn.execute(
                                "UPDATE tag_memos SET tag = ?, "
                                "updated_at = ? WHERE tag = ?",
                                (new, now, old))
                    updated_top = None
                    if old in top_tags:
                        updated_top = format_tags(
                            replaced(top_tags))
                        self.conn.execute(
                            "INSERT INTO settings(key, value) "
                            "VALUES (?, ?) ON CONFLICT(key) "
                            "DO UPDATE SET value = ?",
                            ("top_tags", updated_top,
                             updated_top))
                    self.conn.commit()
                    if updated_top is not None \
                            and self._settings_cache is not None:
                        self._settings_cache["top_tags"] = \
                            updated_top
                except BaseException:
                    self.conn.rollback()
                    raise
                self._tag_rules_cache = None
                self._clear_search_cache()
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "all_tags", "tag_counts", "tags_by_use",
                        "tag_status_counts", "tag_ids")
                    or (key[0] == "count" and len(key) > 11
                        and (key[11]
                             or (len(key) > 13 and key[13]))))
                return {"cases": changed_cases,
                        "rules": len(rules),
                        "memo": old in memos,
                        "merged": bool(merged)}

    def bulk_update_tags(self, case_ids: list[int], tags,
                         remove: bool = False,
                         progress=None) -> int:
        """Add tags to (or remove them from) the selected cases.
        Returns how many cases actually changed. The new-arrival flag
        is left alone: tagging is not reading.

        Chunked with one fetch and one executemany per chunk,
        releasing the lock between chunks; the old form did a
        SELECT and an UPDATE per case under one lock hold.
        tags=None removes every tag (condition bulk removal)."""
        wanted = parse_tags(tags) if tags is not None else None
        if not case_ids or (tags is not None and not wanted):
            return 0
        ids = list(dict.fromkeys(int(i) for i in case_ids))
        changed = 0
        processed = 0
        for chunk in self._chunks(ids):
            marks = ",".join("?" * len(chunk))
            with self.lock:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                try:
                    updates = []
                    for row in self.conn.execute(
                            f"SELECT id, tags FROM cases "
                            f"WHERE id IN ({marks})", chunk):
                        current = parse_tags(row[1])
                        if wanted is None:
                            updated = []
                        elif remove:
                            updated = [t for t in current
                                       if t not in wanted]
                        else:
                            updated = current + [
                                t for t in wanted
                                if t not in current]
                        if updated != current:
                            updates.append(
                                (format_tags(updated), now_iso(),
                                 int(row[0])))
                    if updates:
                        self.conn.executemany(
                            "UPDATE cases SET tags = ?, "
                            "updated_at = ? WHERE id = ?", updates)
                    self.conn.commit()
                except Exception:
                    self.conn.rollback()
                    raise
                if updates:
                    changed += len(updates)
                    self._after_bulk_write(
                        stale_before,
                        drop=lambda key: key[0] in (
                            "all_tags", "tag_counts", "tags_by_use",
                            "tag_status_counts", "tag_ids")
                        or (key[0] == "count" and len(key) > 11
                            and (key[11]
                                 or (len(key) > 13
                                     and key[13]))))
            processed += len(chunk)
            self._report_progress(progress, processed, len(ids),
                                  "タグ一括変更中")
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
            validate_regex_pattern(keyword)
        with self.lock, self.conn:
            stale_before = (self.conn.total_changes
                            != self._agg_cache_changes)
            cur = None
            for one in tags:
                cur = self.conn.execute(
                    "INSERT INTO tag_rules(tag, field, keyword, regex, created_at) "
                    "VALUES (?, ?, ?, ?, ?)",
                    (one, field, keyword, 1 if regex else 0, now_iso()))
            self.conn.commit()
            self._tag_rules_cache = None
            self._after_bulk_write(
                stale_before,
                drop=lambda key: key[0] == "all_tags")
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
            stale_before = (self.conn.total_changes
                            != self._agg_cache_changes)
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
            self._after_bulk_write(
                stale_before,
                drop=lambda key: key[0] == "all_tags")
            return int(cur.lastrowid)

    @staticmethod
    def rule_cond(rule) -> dict:
        """Condition dict for a rule row (legacy rows included)."""
        raw = rule["cond_json"] if "cond_json" in rule.keys() else ""
        if raw:
            try:
                cond = json.loads(raw)
            except ValueError:
                # Do not fall back to the summary keyword:
                # that would apply a different condition
                # than the one registered, silently.
                return {"_broken": True}
            if isinstance(cond, dict):
                return cond
            return {"_broken": True}
        cond = {key: "" for key, _ in COND_FIELDS}
        field = rule["field"] if rule["field"] in cond else "keyword"
        cond["keyword" if field == "all" else field] = rule["keyword"]
        cond.update({"header_name": "", "header_value": "",
                     "joiner": "AND", "regex": bool(rule["regex"]),
                     "case_sensitive": False})
        return cond

    def delete_tag_rule(self, rule_id: int) -> bool:
        with self.lock:
            stale_before = (self.conn.total_changes
                            != self._agg_cache_changes)
            cur = self.conn.execute(
                "DELETE FROM tag_rules WHERE id = ?", (rule_id,))
            self.conn.commit()
            self._tag_rules_cache = None
            self._after_bulk_write(
                stale_before,
                drop=lambda key: key[0] == "all_tags")
            return bool(cur.rowcount)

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
        if cond.get("_broken"):
            return False
        regex = bool(cond.get("regex"))
        case_sensitive = bool(cond.get("case_sensitive"))

        def hit(key: str, needle: str, text: str) -> bool:
            text = text or ""
            if regex:
                # Rules saved before dangerous patterns were
                # refused at registration are stopped here too,
                # so a scan cannot hang on one mail; the scan
                # reports and skips such rules (see scan_source).
                validate_regex_pattern(needle)
                return regex_search(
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
            if key == "attachment":
                # File names only, one name at a time, in every
                # mode -- the same meaning as the search side
                # (ATTACHMENTMATCH).  Partial and regex used to
                # judge the space-joined names here while search
                # judged the whole attachments JSON.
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

    def _rule_error(self, rule) -> str:
        if self.rule_cond(rule).get("_broken"):
            return ("条件の記録が壊れているため適用しません。"
                    "条件を削除して登録し直してください")
        return self._rule_regex_error(rule)

    def _rule_regex_error(self, rule) -> str:
        """Why this rule's regex cannot run, or ''.

        Rules saved before dangerous patterns were refused at
        registration still exist in old databases; they must not
        hang a scan on the first new mail."""
        cond = self.rule_cond(rule)
        if not cond.get("regex"):
            return ""
        for key, _label in COND_FIELDS + [("header_value", "")]:
            value = (cond.get(key) or "").strip()
            if value:
                try:
                    validate_regex_pattern(value)
                except ValueError as exc:
                    return str(exc)
        return ""

    def dangerous_tag_rule_errors(self) -> list[str]:
        """Scan-result lines for rules skipped as dangerous."""
        with self.lock:
            rules = list(self._enabled_tag_rules())
        return [
            f"自動タグ付け条件 (タグ: {rule['tag']}) は"
            f"適用しませんでした: {self._rule_error(rule)}"
            for rule in rules if self._rule_error(rule)]

    def _apply_tag_rules_to_case(self, case_id: int, parsed,
                                 folder_path: str = "") -> str:
        """Tag a case when a newly scanned mail matches a rule.
        Caller holds the scan transaction; no commit here.
        Returns the status a matched rule set, or ''."""
        rules = [r for r in self._enabled_tag_rules()
                 if not self._rule_error(r)]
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
        # Per-mail deadline across all rules and fields; a
        # timeout aborts this mail's import as a scan error
        # instead of stalling the whole scan.
        with regex_deadline(min(self.regex_timeout, 30.0)):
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
                                    tags=None,
                                    meta: dict | None = None,
                                    progress=None) -> int:
        with self._exclusive_operation():
            """Apply every enabled rule to mail already imported, optionally
            limited to a mail date range, case status, and folder.
            Returns how many cases gained a tag or changed status.
            meta['truncated'] says whether any rule matched more
            than CONDITION_BULK_LIMIT cases, so only the newest
            that many were applied."""
            # Refuse dangerous legacy rules before applying any
            # of them, so a failure cannot leave a half-applied
            # set behind; one deadline covers the whole run.
            for rule in self._enabled_tag_rules():
                if tags is not None and rule["tag"] not in tags:
                    continue
                error = self._rule_regex_error(rule)
                if error:
                    raise ValueError(
                        f"自動タグ付け条件 (タグ: {rule['tag']}) は"
                        f"使えない正規表現のため適用しませんでした: "
                        f"{error}")
            with regex_deadline(self.regex_timeout):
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
                    rule_meta: dict = {}
                    rows = self.search_cases(
                        cond, limit=CONDITION_BULK_LIMIT, light=True,
                        meta=rule_meta)
                    if meta is not None and rule_meta.get("truncated"):
                        meta["truncated"] = True
                    case_ids = [int(r["id"]) for r in rows]
                    set_status = rule["set_status"] \
                        if rule["set_status"] in STATUSES else ""
                    # Only cases that actually change are written.
                    # Passing every match to bulk_update_status
                    # cleared the new flag even where tag and
                    # status were already as the rule wants, so
                    # re-applying a rule silently marked unread
                    # cases as read.
                    need_tag: list[int] = []
                    need_status: list[int] = []
                    # One fetch per chunk, lock released between
                    # chunks; the old form selected per case
                    # under one lock hold for up to 100,000
                    # cases per rule.
                    for chunk in self._chunks(case_ids):
                        marks = ",".join("?" * len(chunk))
                        with self.lock:
                            rows_by_id = {
                                int(r[0]): r for r in self.conn.execute(
                                    f"SELECT id, tags, status FROM cases "
                                    f"WHERE id IN ({marks})", chunk)}
                        for case_id in chunk:
                            row = rows_by_id.get(case_id)
                            if row is None:
                                continue
                            if rule["tag"] not in parse_tags(row[1]):
                                need_tag.append(case_id)
                                changed_cases.add(case_id)
                            if set_status and row[2] != set_status:
                                need_status.append(case_id)
                                changed_cases.add(case_id)
                    if need_tag:
                        self.bulk_update_tags(
                            need_tag, [rule["tag"]],
                            progress=progress)
                    if need_status:
                        self.bulk_update_status(
                            need_status, set_status,
                            progress=progress)
                    self._report_progress(
                        progress, len(changed_cases),
                        max(len(changed_cases), 1),
                        f"自動タグ付け適用中 ({rule['tag']})")
                return len(changed_cases)

    def _condition_case_rows(self, cond: dict, date_from: str = "",
                             date_to: str = "", status: str = "",
                             meta: dict | None = None):
        """Cases matching an advanced-search-style condition.

        Shared by the condition-based bulk operations (tag removal
        and new-flag clearing), so their validation -- including
        refusing an exclude-only condition -- stays identical.
        At most CONDITION_BULK_LIMIT cases, newest first;
        meta['truncated'] says when there were more, which the
        screens must show instead of a silent partial run."""
        validate_cond(cond)
        full = dict(cond)
        full.update({"date_from": date_from, "date_to": date_to,
                     "status": status, "has_attachment": False,
                     "only_new": False, "only_missing": False})
        return self.search_cases(full, limit=CONDITION_BULK_LIMIT,
                                 light=True, meta=meta)

    def remove_tags_by_condition(self, cond: dict, tags=None,
                                 date_from: str = "", date_to: str = "",
                                 status: str = "",
                                 meta: dict | None = None,
                                 progress=None) -> int:
        with self._exclusive_operation():
            """Remove tags from cases matching a condition.

            With tags given, only those tags are removed (and only where
            present); without, every tag on matching cases is removed.
            Returns how many cases changed."""
            rows = self._condition_case_rows(cond, date_from, date_to,
                                             status, meta=meta)
            case_ids = [int(r["id"]) for r in rows]
            wanted = parse_tags(tags) if tags else []
            if wanted:
                return self.bulk_update_tags(
                    case_ids, wanted, remove=True, progress=progress)
            return self.bulk_update_tags(
                case_ids, None, progress=progress)

    def count_new_flag_by_condition(self, cond: dict,
                                    date_from: str = "",
                                    date_to: str = "",
                                    status: str = "") -> dict:
        """How many cases match, and how many of them are new.

        Shown before clearing new flags in bulk, so the user can
        see the target count instead of executing blind."""
        meta: dict = {}
        rows = self._condition_case_rows(cond, date_from, date_to,
                                         status, meta=meta)
        return {"matched": len(rows),
                "new_cases": sum(1 for r in rows if r["new_flag"]),
                "truncated": bool(meta.get("truncated"))}

    def clear_new_flag_by_condition(self, cond: dict,
                                    date_from: str = "",
                                    date_to: str = "",
                                    status: str = "",
                                    meta: dict | None = None,
                                    progress=None) -> int:
        with self._exclusive_operation():
            """Clear the new flag on cases matching a condition.

            Returns how many cases had the flag cleared.  The usual
            per-case rules (badge click, case save, status change)
            are unchanged; this is the same clearing done in bulk."""
            rows = self._condition_case_rows(cond, date_from, date_to,
                                             status, meta=meta)
            case_ids = [int(r["id"]) for r in rows if r["new_flag"]]
            if not case_ids:
                return 0
            changed = 0
            processed = 0
            for chunk in self._chunks(case_ids):
                marks = ",".join("?" * len(chunk))
                with self.lock:
                    stale_before = (self.conn.total_changes
                                    != self._agg_cache_changes)
                    try:
                        cur = self.conn.execute(
                            "UPDATE cases SET new_flag = 0 "
                            f"WHERE id IN ({marks}) "
                            "AND new_flag = 1", chunk)
                        self.conn.commit()
                    except Exception:
                        self.conn.rollback()
                        raise
                    if cur.rowcount:
                        # Stats carry the new-case count and
                        # the only-new filtered count changes;
                        # other aggregates do not.
                        self._after_bulk_write(
                            stale_before,
                            drop=lambda key: key[0] == "stats"
                            or (key[0] == "count"
                                and len(key) > 5 and key[5]))
                    changed += cur.rowcount
                processed += len(chunk)
                self._report_progress(progress, processed,
                                      len(case_ids),
                                      "新着マーク削除中")
            return changed

    # -- manual merge -------------------------------------------------------
    def merge_cases(self, case_ids: list[int],
                    progress=None) -> int | None:
        with self._exclusive_operation():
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
            # Atomic under one lock hold (aliases, tags, and
            # message moves must land together), but the fetch
            # is chunked so a large selection cannot hit the
            # variable limit, and only the aggregates a merge
            # can change are dropped afterwards.
            with self.lock, self.conn:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                rows = []
                for chunk in self._chunks(ids):
                    placeholders = ",".join("?" * len(chunk))
                    rows.extend(self.conn.execute(
                        f"SELECT c.*, (SELECT MIN(m.date_iso) "
                        f"FROM messages m WHERE m.case_id = c.id) "
                        f"AS first_date FROM cases c "
                        f"WHERE c.id IN ({placeholders})",
                        chunk).fetchall())
                if len(rows) < 2:
                    return None
                rows.sort(key=lambda r: (r["first_date"] or "9999", r["id"]))
                target = rows[0]
                others = rows[1:]
                tags = parse_tags(target["tags"])
                memos = [target["memo"].strip()] if target["memo"].strip() else []
                labels = ([target["label"].strip()]
                          if target["label"].strip() else [])
                memo_markdown = bool(target["memo_markdown"])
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
                    label = row["label"].strip()
                    if label and label not in labels:
                        labels.append(label)
                    memo_markdown = (memo_markdown
                                     or bool(row["memo_markdown"]))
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
                    "memo = ?, label = ?, memo_markdown = ?, tags = ?, "
                    "new_flag = ?, last_message_at = ?, updated_at = ? "
                    "WHERE id = ?",
                    (status, display_priority(priority),
                     min(due_dates) if due_dates else None,
                     "\n\n".join(memos), " / ".join(labels),
                     1 if memo_markdown else 0,
                     format_tags(tags), new_flag,
                     last_message_at or None, now_iso(), target["id"]))
                self._sync_case_title(int(target["id"]))
                self.conn.commit()
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "stats", "count", "all_tags", "tag_counts", "tags_by_use",
                        "tag_status_counts", "tag_ids"))
                self._clear_search_cache()
                self._report_progress(progress, len(others),
                                      len(others), "案件統合中")
                return int(target["id"])

    def split_case(self, case_id: int, progress=None) -> int:
        with self._exclusive_operation():
            """Split off mail not reachable from the rest via In-Reply-To /
            References. Returns how many new cases were created.

            Messages are grouped by their Message-ID links (a shared
            References root also links them). The group with the earliest
            mail stays; each other group becomes its own case copying
            status, priority, due date, tags, memo, and the new flag.
            This is not an exact undo of a merge: a memo concatenated
            by merging is copied whole to both sides, since which
            part belonged to which original case is no longer known.
            Thread aliases a merge created for a group that splits
            off move to the new case, so the next reply in that
            thread joins the split case instead of returning to
            the original."""
            with self.lock, self.conn:
                stale_before = (self.conn.total_changes
                                != self._agg_cache_changes)
                case = self.conn.execute(
                    "SELECT * FROM cases WHERE id = ?", (case_id,)).fetchone()
                if case is None:
                    return 0
                messages = self.conn.execute(
                    "SELECT id, message_id, identity_key, subject, "
                    "date_iso, headers_json "
                    "FROM messages WHERE case_id = ? ORDER BY date_iso, id",
                    (case_id,)).fetchall()
                if len(messages) < 2:
                    return 0
                broken = [int(m["id"]) for m in messages
                          if headers_broken(m["headers_json"])]
                if broken:
                    # Without the References headers every
                    # mail looks unreachable and the whole
                    # case would shatter into singletons.
                    raise ValueError(
                        "保存済みヘッダが壊れているメールが"
                        f"{fmt_num(len(broken))} 通あるため、"
                        "分割しませんでした。通常スキャンで"
                        "原本から読み直してから実行して"
                        "ください。")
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
                # Thread keys each message would be filed under
                # if it arrived now, plus its own Message-ID key:
                # the alias a merge left for this group, if any,
                # is one of these.
                thread_candidates: list[set[str]] = []
                root_owner = {}
                for i, m in enumerate(messages):
                    pairs = decode_headers(m["headers_json"])
                    references: list[str] = []
                    in_reply: list[str] = []
                    for name, value in pairs:
                        lowered = name.lower()
                        if lowered == "references":
                            references.extend(
                                re.findall(r"<([^>]+)>", value))
                        elif lowered == "in-reply-to":
                            in_reply.extend(
                                re.findall(r"<([^>]+)>", value))
                    refs = references + in_reply
                    for ref in refs:
                        if ref in by_message_id:
                            union(i, by_message_id[ref])
                    if refs:
                        if refs[0] in root_owner:
                            union(i, root_owner[refs[0]])
                        else:
                            root_owner[refs[0]] = i
                    candidates = set()
                    if references:
                        candidates.add(f"mid:{references[0]}")
                    elif in_reply:
                        candidates.add(f"mid:{in_reply[0]}")
                    else:
                        candidates.add(m["identity_key"])
                    if m["message_id"]:
                        candidates.add(f"mid:{m['message_id']}")
                    candidates.add(m["identity_key"])
                    thread_candidates.append(candidates)
                groups: dict[int, list] = {}
                for i, m in enumerate(messages):
                    groups.setdefault(find(i), []).append(i)
                if len(groups) < 2:
                    return 0
                ordered = sorted(
                    groups.values(),
                    key=lambda g: (messages[g[0]]["date_iso"] or "9999",
                                   messages[g[0]]["id"]))
                aliases = {
                    row[0] for row in self.conn.execute(
                        "SELECT thread_key FROM case_aliases "
                        "WHERE case_id = ?", (case_id,))}
                created = 0
                for group_indexes in ordered[1:]:
                    group = [messages[i] for i in group_indexes]
                    first = group[0]
                    candidates: set[str] = set()
                    for i in group_indexes:
                        candidates |= thread_candidates[i]
                    group_aliases = candidates & aliases
                    # Prefer the merged thread's own key (the
                    # References root a future reply will carry),
                    # then the earliest mail's thread key.
                    first_candidates = thread_candidates[group_indexes[0]]
                    preferred = sorted(
                        group_aliases,
                        key=lambda key: (key not in first_candidates,
                                         key))
                    if preferred:
                        thread = preferred[0]
                    elif first["message_id"]:
                        thread = f"mid:{first['message_id']}"
                    else:
                        thread = f"split:{case_id}:{first['id']}"
                    if self.conn.execute(
                            "SELECT 1 FROM cases WHERE thread_key = ?",
                            (thread,)).fetchone():
                        thread = f"{thread}:split{first['id']}"
                    cursor = self.conn.execute(
                        "INSERT INTO cases(thread_key, title, status, "
                        "priority, due_date, memo, label, memo_markdown, "
                        "tags, new_flag, created_at, updated_at, "
                        "last_message_at) "
                        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                        (thread,
                         normalize_subject(first["subject"] or "")
                         or first["subject"] or case["title"],
                         case["status"] if case["status"] in STATUSES
                         else STATUSES[0],
                         display_priority(case["priority"]),
                         case["due_date"],
                         case["memo"], case["label"],
                         int(case["memo_markdown"]),
                         case["tags"], int(case["new_flag"]),
                         now_iso(), now_iso(),
                         max((m["date_iso"] for m in group),
                             default=None)))
                    new_id = int(cursor.lastrowid)
                    for chunk in self._chunks(
                            [int(m["id"]) for m in group]):
                        marks = ",".join("?" * len(chunk))
                        self.conn.execute(
                            f"UPDATE messages SET case_id = ? "
                            f"WHERE id IN ({marks})",
                            [new_id, *chunk])
                    # Aliases belonging to this group follow it;
                    # without this the next reply in the merged
                    # thread was filed back into the original
                    # case.  Aliases matching no group (their
                    # mail is gone) stay with the original.
                    for alias in group_aliases:
                        self.conn.execute(
                            "UPDATE case_aliases SET case_id = ? "
                            "WHERE thread_key = ? AND case_id = ?",
                            (new_id, alias, case_id))
                    created += 1
                remaining = self.conn.execute(
                    "SELECT MAX(date_iso) FROM messages WHERE case_id = ?",
                    (case_id,)).fetchone()[0]
                self.conn.execute(
                    "UPDATE cases SET last_message_at = ?, updated_at = ? "
                    "WHERE id = ?", (remaining, now_iso(), case_id))
                self._sync_case_title(case_id)
                self.conn.commit()
                self._after_bulk_write(
                    stale_before,
                    drop=lambda key: key[0] in (
                        "stats", "count", "all_tags", "tag_counts", "tags_by_use",
                        "tag_status_counts", "tag_ids"))
                self._clear_search_cache()
                self._report_progress(progress, created, created,
                                      "案件分割中")
                return created


# --------------------------------------------------------------------------
# Web UI (loopback by default; allow-listed IPs only otherwise)
# --------------------------------------------------------------------------

CSS = """
*{box-sizing:border-box}
[hidden]{display:none !important}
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
.case-label{display:inline-block;font-size:15px;font-weight:700;line-height:1.35;
 border:2px solid var(--accent);border-radius:6px;padding:2px 10px;
 margin:4px 0 2px;background:#fff;color:var(--accent)}
.fold-cards{display:flex;gap:8px;flex-wrap:wrap;align-items:flex-start}
.fold-cards>details.fold-card{flex:0 1 auto;max-width:100%;margin-bottom:8px;
 padding:8px 12px}
.fold-cards>details.fold-card[open]{flex:1 1 100%}
details.fold-card>summary{cursor:pointer;white-space:nowrap}
details.checked-ops{margin-bottom:8px}
details.checked-ops>summary{cursor:pointer;font-weight:700}
.top-tag{font-size:15px;font-weight:700;padding:4px 14px;border:2px solid var(--accent);background:#fff;color:var(--accent);text-decoration:none}
.top-tag.active{background:var(--accent);color:#fff}
.new{background:#ffe1a8;color:#7a4a00;font-weight:700}button.badge.new{cursor:pointer;border:0;font:inherit;font-weight:700}.overdue{background:#ffc9c9}.missing{background:#e0e0e0;color:#666}
.badge.new-slot{visibility:hidden}
.status-0{background:var(--status-0-bg,#ffd9d9);color:var(--status-0-fg,#7a1f1f)}
.status-1{background:var(--status-1-bg,#d3e5ff);color:var(--status-1-fg,#1d4470)}
.status-2{background:var(--status-2-bg,#d6f0d8);color:var(--status-2-fg,#1c2430)}
.status-3{background:var(--status-3-bg,#ffe9b8);color:var(--status-3-fg,#6b5310)}
.status-4{background:var(--status-4-bg,#e0e0e0);color:var(--status-4-fg,#666)}
tr.status-row-0 td{background:var(--status-0-bg,#ffd9d9);color:var(--status-0-fg,#7a1f1f)}
tr.status-row-1 td{background:var(--status-1-bg,#d3e5ff);color:var(--status-1-fg,#1d4470)}
tr.status-row-2 td{background:var(--status-2-bg,#d6f0d8);color:var(--status-2-fg,#1c2430)}
tr.status-row-3 td{background:var(--status-3-bg,#ffe9b8);color:var(--status-3-fg,#6b5310)}
tr.status-row-4 td{background:var(--status-4-bg,#e0e0e0);color:var(--status-4-fg,#666)}
tr[class*='status-row-'] td a{color:inherit}
tr.done td{color:#777}
tr.done td a{color:#666}
.settings-section{padding:8px 0 2px}
.settings-section:first-of-type{padding-top:2px}
.settings-section h4{margin:0 0 6px;font-size:13px}
hr.settings-sep{border:0;border-top:1px solid #dde2ea;margin:10px 0 2px}
.memo-rendered{background:#fbfcfe;border:1px solid #e5e9f0;border-radius:6px;
 padding:8px 12px;margin:6px 0;font-size:14px;line-height:1.6;overflow-wrap:anywhere}
.memo-plain{white-space:pre-wrap;word-break:break-word}
.memo-rendered>:first-child{margin-top:0}
.memo-rendered>:last-child{margin-bottom:0}
.memo-rendered pre{background:#eef2f8;border-radius:6px;padding:8px 10px;overflow:auto}
.memo-rendered code{background:#eef2f8;border-radius:4px;padding:0 4px}
.memo-rendered pre code{background:none;padding:0}
.memo-rendered blockquote{margin:6px 0;padding:2px 12px;
 border-left:3px solid #c4ccd8;color:#3c4657}
.memo-rendered table{width:auto}
.memo-rendered kbd{background:#eef2f8;border:1px solid #c4ccd8;border-bottom-width:2px;
 border-radius:4px;padding:0 5px;font-family:inherit;font-size:.92em}
.memo-rendered dt{font-weight:700;margin-top:6px}
.memo-rendered dd{margin:2px 0 6px 1.2em}
.memo-rendered details{margin:6px 0}
.memo-rendered summary{cursor:pointer;font-weight:600}
.memo-rendered figure{margin:6px 0}
.memo-cards{display:flex;flex-wrap:wrap;gap:8px;align-items:flex-start;margin:8px 0}
.memo-cards>.memo-card{flex:1 1 100%;margin-bottom:0}
.memo-cards>details.memo-empty-card{flex:0 1 auto;max-width:100%;padding:8px 12px}
.memo-cards>details.memo-empty-card[open]{flex:1 1 100%}
details.memo-empty-card>summary{cursor:pointer;white-space:nowrap;overflow:hidden;
 text-overflow:ellipsis;max-width:calc(100vw - 80px)}
.tag-memo-form textarea,.tag-memo-editor textarea,.tag-group-memo-editor textarea{width:100%;max-width:560px;box-sizing:border-box}
.tag-memo-editor,.tag-group-memo-editor{margin:6px 0}
.memo-view{display:block}
.memo-markdown-label{display:inline-block;margin:4px 0;font-size:13px}
.memo-view textarea{display:block}
select.row-status{padding:2px 4px;font-size:13px}
input,select,textarea{padding:6px 8px;border:1px solid #c4ccd8;border-radius:6px;font-size:14px}
button{padding:6px 14px;border:0;border-radius:6px;background:var(--accent);color:#fff;cursor:pointer}
button.sub{background:#e8edf5;color:var(--accent)}
.body{white-space:pre-wrap;word-break:break-word;background:#fbfcfe;border:1px solid #e5e9f0;
 border-radius:6px;padding:12px;font-size:14px;line-height:1.6}
.small{font-size:12px;color:#5a6577}.snippet{color:#5a6577;font-size:13px;position:relative}
.snippet[data-tip].tip-visible::after{content:attr(data-tip);position:absolute;left:0;top:100%;z-index:20;
 width:480px;max-width:calc(100vw - 24px);max-height:320px;overflow:auto;white-space:pre-wrap;word-break:break-word;
 background:#fff;color:#222;border:1px solid #b9c4d6;border-radius:6px;padding:10px 12px;
 box-shadow:0 4px 16px rgba(0,0,0,.18);font-size:13px;line-height:1.6}
.snippet[data-tip].tip-flip-x.tip-visible::after{left:auto;right:0}
.snippet[data-tip].tip-flip-y.tip-visible::after{top:auto;bottom:100%}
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
.tag-menu .tag-menu-filter{width:100%;padding:4px 6px;font-size:13px;margin-bottom:6px}
.tag-picker{display:inline-flex;gap:4px;align-items:center;flex-wrap:wrap;vertical-align:top}
.tag-picker .tag-filter{width:9em;padding:4px 6px;font-size:13px}
.tag-checks{display:inline-block;max-height:180px;overflow:auto;vertical-align:top}
.tag-checks label{display:inline-block;margin:2px 8px 2px 0}
.tag-tree-picker{position:relative}
.tag-tree-button{background:#fff;color:#1c2430;border:1px solid #c4ccd8;
 padding:5px 10px;font-size:13px;text-align:left}
.tag-tree-panel{position:absolute;left:0;top:calc(100% + 4px);z-index:40;
 background:#fff;border:1px solid #b9c4d6;border-radius:6px;
 box-shadow:0 4px 16px rgba(0,0,0,.18);padding:8px;
 min-width:240px;max-width:min(340px,92vw);max-height:340px;overflow:auto}
.tag-tree-panel .tag-filter{width:100%;margin-bottom:6px}
.tag-group-node{display:block;margin:1px 0}
.tag-group-children{display:block;margin-left:16px;
 border-left:1px solid #dde2ea;padding-left:6px}
button.tag-group-toggle,button.tag-leaf{display:block;width:100%;
 background:none;color:#1c2430;text-align:left;padding:4px 6px;
 font-size:13px;border-radius:4px}
button.tag-group-toggle{font-weight:700}
button.tag-group-toggle:hover,button.tag-leaf:hover,
a.tag-leaf:hover{background:#eef2f8}
a.tag-leaf{display:block;padding:4px 6px;font-size:13px;
 color:#1c2430;text-decoration:none;border-radius:4px}
.tag-leaf.selected{background:#e8edf5;font-weight:700}
.tag-tree-checks{display:block;max-height:220px;overflow:auto;
 min-width:min(320px,88vw)}
.tag-tree-checks label{display:block;padding:3px 2px;cursor:pointer}
.tag-tree-checks label:hover{background:#eef2f8}
.case-tag-list{display:inline-flex;gap:4px;flex-wrap:wrap;align-items:center}
.case-tags .tag-tree-panel .case-tags-new{display:block;margin-top:8px}
.case-tags .tag-tree-panel .case-tags-new input{width:100%;padding:4px 6px;font-size:13px;margin-top:2px}
.top-group{display:inline-flex;align-items:stretch;position:relative;
 margin-right:4px;vertical-align:top}
.top-group .top-tag{border-radius:10px 0 0 10px}
button.top-group-toggle{border:2px solid var(--accent);border-left:0;
 background:#fff;color:var(--accent);border-radius:0 10px 10px 0;
 padding:2px 7px;min-width:26px;font-size:11px;line-height:1}
button.top-group-toggle .top-group-caret{display:inline-block;
 transition:transform .15s ease}
button.top-group-toggle[aria-expanded='true'] .top-group-caret{
 transform:rotate(180deg)}
.top-group.active .top-tag,button.top-group-toggle.active{
 background:var(--accent);color:#fff}
.tag-menu .tag-group-children label{display:block}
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
:focus-visible{outline:3px solid var(--accent);outline-offset:2px}
.warn-note{border-color:#e0b4b4;background:#fff4f4}
.table-wrap{overflow-x:scroll;overflow-y:hidden;
 scrollbar-gutter:stable;-webkit-overflow-scrolling:touch}
.table-wrap>table{min-width:640px}
.table-wrap>table.cases{min-width:960px}
table.sources{min-width:900px}
input,select,textarea{max-width:100%}
textarea{width:min(100%,720px)}
button.due-view{background:none;color:inherit;font:inherit;
 text-align:left;padding:0;border-radius:4px}
.tag-edit-btn{position:absolute;width:1px;height:1px;overflow:hidden;
 clip:rect(0 0 0 0);white-space:nowrap;border:0;padding:0}
.tag-edit-btn:focus-visible{position:static;width:auto;height:auto;
 overflow:visible;clip:auto;padding:1px 8px;font-size:12px;margin-left:6px}
.snippet:focus{outline:3px solid var(--accent);outline-offset:2px}
@media (max-width:700px){
 main{padding:0 6px 32px;margin-top:10px}
 header{padding:8px 10px;gap:8px}
 .card{padding:10px}
 th,td{padding:6px 4px;font-size:13px}
 input[size]{width:100%}
 .filters>*{max-width:100%}
}
"""


def esc(value) -> str:
    return html.escape(clean_text(value), quote=True)


# --------------------------------------------------------------------------
# Memo Markdown (small, safe subset; no external library)
# --------------------------------------------------------------------------
# Memos are user-typed text shown back in the browser, so raw
# HTML in a memo must never become live markup as written:
# every piece of memo text is escaped, and only tags
# generated here, plus a fixed allowlist of common HTML tags
# rebuilt here without their attributes, are emitted.
# Attributes are dropped except a few safe ones (link href
# limited to http, https, and mailto, details open, table
# cell spans and alignment, list numbering, a checkbox input
# forced disabled, and the like); style, class, id, and
# event handlers never pass.  Supported Markdown: headings,
# paragraphs and line breaks, bold, italic, strikethrough,
# inline code, fenced code blocks, block quotes, ordered
# and unordered lists (nested by indentation, with task
# checkboxes), tables, horizontal rules, links, and bare
# http/https URLs.  Images, scripts, and tags outside the
# allowlist are not supported and show as plain text.

_MARKDOWN_LINK_RE = re.compile(
    r"\[([^\]\n]+)\]\(\s*"
    r"([^)\s]+(?:\([^)\s]*\)[^)\s]*)*)"
    r"(?:\s+\"[^\"]*\")?\s*\)")


def _markdown_esc(value) -> str:
    """Escape memo text without trimming it: esc() strips,
    which would eat the spaces around inline markup."""
    text = str(value or "").replace("\x00", "")
    text = text.encode("utf-8", "replace").decode(
        "utf-8", "replace")
    return html.escape(text, quote=True)
_MARKDOWN_AUTOLINK_RE = re.compile(
    r"https?://[^\s<>\"']+")


def _markdown_link_url(url: str) -> str | None:
    url = (url or "").strip()
    lowered = url.lower()
    if lowered.startswith(("http://", "https://", "mailto:")):
        return url
    return None


# Common HTML tags a memo may use in Markdown display.
# Anything else (script, style, iframe, form controls other
# than a disabled checkbox, img, and so on) stays visible
# text.  The tags are rebuilt from scratch in
# _markdown_tag_html, so no attribute written in the memo
# reaches the page unless it is listed there as safe.
_MARKDOWN_INLINE_TAGS = frozenset(
    "a abbr b bdi bdo br cite code data dfn em i ins del kbd "
    "mark q rp rt ruby s samp small span strong sub sup time "
    "u var wbr".split())
_MARKDOWN_BLOCK_TAGS = frozenset(
    "address article aside blockquote caption col colgroup dd "
    "details div dl dt figcaption figure footer h1 h2 h3 h4 "
    "h5 h6 header hgroup hr li main nav ol p pre section "
    "summary table tbody td tfoot th thead tr ul".split())
_MARKDOWN_TAGS = (_MARKDOWN_INLINE_TAGS | _MARKDOWN_BLOCK_TAGS
                  | {"input"})
_MARKDOWN_VOID_TAGS = frozenset("br col hr input wbr".split())
_MARKDOWN_TAG_RE = re.compile(
    r"<\s*(/?)\s*([A-Za-z][A-Za-z0-9-]*)\b"
    r"((?:[^>\"']|\"[^\"]*\"|'[^']*')*?)(/?)>")
_MARKDOWN_ATTR_RE = re.compile(
    r"([A-Za-z_:][A-Za-z0-9_:.-]*)"
    r"(?:\s*=\s*(?:\"([^\"]*)\"|'([^']*)'"
    r"|([^\s\"'`=<>]+)))?")
_MARKDOWN_AUTOLINK_TAG_RE = re.compile(
    r"<((?:https?://|mailto:)[^>\s]+)>")


def _markdown_tag_attrs(attr_text: str) -> dict:
    attrs = {}
    for match in _MARKDOWN_ATTR_RE.finditer(attr_text or ""):
        name = match.group(1).lower()
        if name in attrs:
            continue
        value = match.group(2)
        if value is None:
            value = match.group(3)
        if value is None:
            value = match.group(4)
        attrs[name] = html.unescape(value) \
            if value is not None else None
    return attrs


def _markdown_attr_int(attrs: dict, name: str,
                       low: int, high: int) -> str:
    value = (attrs.get(name) or "").strip()
    if re.fullmatch(r"-?\d+", value):
        number = int(value)
        if low <= number <= high:
            return f" {name}='{number}'"
    return ""


def _markdown_tag_html(match) -> str | None:
    """One allowlisted tag rebuilt with safe attributes.

    Returns None for a tag outside the allowlist, which the
    caller then shows as text.  A closing void tag is
    dropped, except a closing br, which browsers read as a
    line break and so becomes one here too."""
    closing = bool(match.group(1))
    name = match.group(2).lower()
    if name not in _MARKDOWN_TAGS:
        return None
    if closing:
        if name in _MARKDOWN_VOID_TAGS:
            return "<br>" if name == "br" else ""
        return f"</{name}>"
    attrs = _markdown_tag_attrs(match.group(3))
    parts = []
    if name == "input":
        # Only a task checkbox, always disabled, so a memo
        # can show state but never take input.
        if (attrs.get("type") or "").strip().lower() \
                != "checkbox":
            return None
        parts.append(" type='checkbox' disabled")
        if "checked" in attrs:
            parts.append(" checked")
    elif name == "a":
        # Entities are already decoded, so a disguised
        # scheme cannot slip past; whitespace and control
        # characters go before the scheme is judged.
        href = re.sub(r"[\x00-\x20\x7f]", "",
                      attrs.get("href") or "")
        url = _markdown_link_url(href)
        if url:
            parts.append(
                f" href='{_markdown_esc(url)}'"
                " rel='noopener noreferrer'")
        if attrs.get("title"):
            parts.append(
                f" title='{_markdown_esc(attrs['title'])}'")
    elif name in ("blockquote", "q"):
        cite = re.sub(r"[\x00-\x20\x7f]", "",
                      attrs.get("cite") or "")
        url = _markdown_link_url(cite)
        if url:
            parts.append(f" cite='{_markdown_esc(url)}'")
    elif name in ("abbr", "dfn"):
        if attrs.get("title"):
            parts.append(
                f" title='{_markdown_esc(attrs['title'])}'")
    elif name == "data":
        if attrs.get("value"):
            parts.append(
                f" value='{_markdown_esc(attrs['value'])}'")
    elif name == "time":
        datetime = (attrs.get("datetime") or "").strip()
        if re.fullmatch(r"[\w:+\-. ]+", datetime):
            parts.append(f" datetime='{esc(datetime)}'")
    elif name == "details":
        if "open" in attrs:
            parts.append(" open")
    elif name in ("td", "th"):
        parts.append(_markdown_attr_int(attrs, "colspan", 1, 100))
        parts.append(_markdown_attr_int(attrs, "rowspan", 1, 100))
        align = (attrs.get("align") or "").strip().lower()
        if align in ("left", "right", "center", "justify"):
            parts.append(f" align='{align}'")
    elif name in ("col", "colgroup"):
        parts.append(_markdown_attr_int(attrs, "span", 1, 100))
    elif name == "ol":
        parts.append(_markdown_attr_int(
            attrs, "start", -100000, 100000))
        if (attrs.get("type") or "").strip() in (
                "1", "a", "A", "i", "I"):
            parts.append(
                f" type='{attrs['type'].strip()}'")
        if "reversed" in attrs:
            parts.append(" reversed")
    elif name == "li":
        parts.append(_markdown_attr_int(
            attrs, "value", -100000, 100000))
    elif name == "code":
        klass = (attrs.get("class") or "").strip()
        if re.fullmatch(r"language-[\w+-]+", klass):
            parts.append(f" class='{esc(klass)}'")
    return f"<{name}{''.join(parts)}>"


def _markdown_block_tag(line: str):
    """The block tag a line starts with, as (name, closing),
    or None.  Used to keep HTML blocks out of paragraphs."""
    match = _MARKDOWN_TAG_RE.match(line.strip())
    if not match:
        return None
    name = match.group(2).lower()
    if name not in _MARKDOWN_BLOCK_TAGS:
        return None
    return name, bool(match.group(1))


def _markdown_inline(text: str, allow_links: bool = True) -> str:
    """Inline Markdown to HTML, escaping everything else."""
    parts = []
    pos = 0
    length = len(text)
    while pos < length:
        ch = text[pos]
        # Allowlisted HTML tags pass, rebuilt without unsafe
        # attributes; any other tag stays visible text.
        if ch == "<":
            autolink = _MARKDOWN_AUTOLINK_TAG_RE.match(text, pos) \
                if allow_links else None
            if autolink:
                url = autolink.group(1)
                parts.append(
                    f"<a href='{_markdown_esc(url)}' "
                    f"rel='noopener noreferrer'>"
                    f"{_markdown_esc(url)}</a>")
                pos = autolink.end()
                continue
            tag = _MARKDOWN_TAG_RE.match(text, pos)
            if tag:
                rendered = _markdown_tag_html(tag)
                if rendered is not None:
                    parts.append(rendered)
                else:
                    # The whole tag is text, so a URL inside
                    # it does not become a link either.
                    parts.append(_markdown_esc(tag.group(0)))
                pos = tag.end()
                continue
        # Inline code: content is literal.
        if ch == "`":
            end = text.find("`", pos + 1)
            if end > pos:
                parts.append(
                    "<code>" + _markdown_esc(text[pos + 1:end]) + "</code>")
                pos = end + 1
                continue
        # Image syntax is not supported; keep the alt text
        # visible instead of loading anything external.
        if allow_links and text.startswith("![", pos):
            match = _MARKDOWN_LINK_RE.match(text, pos + 1)
            if match:
                parts.append(_markdown_esc(match.group(1)))
                pos = match.end()
                continue
        if allow_links and ch == "[":
            match = _MARKDOWN_LINK_RE.match(text, pos)
            if match:
                url = _markdown_link_url(match.group(2))
                label = _markdown_inline(
                    match.group(1), allow_links=False)
                if url:
                    parts.append(
                        f"<a href='{_markdown_esc(url)}' "
                        f"rel='noopener noreferrer'>{label}</a>")
                else:
                    parts.append(label)
                pos = match.end()
                continue
        if allow_links and text.startswith(("http://", "https://"),
                                          pos):
            match = _MARKDOWN_AUTOLINK_RE.match(text, pos)
            if match:
                url = match.group(0).rstrip(".,;:!?。、")
                trailing = match.group(0)[len(url):]
                parts.append(
                    f"<a href='{_markdown_esc(url)}' "
                    f"rel='noopener noreferrer'>{_markdown_esc(url)}</a>"
                    + _markdown_esc(trailing))
                pos = match.end()
                continue
        matched = False
        for marker, tag in (("**", "strong"), ("__", "strong"),
                            ("~~", "del")):
            if text.startswith(marker, pos):
                end = text.find(marker, pos + len(marker))
                if end > pos + len(marker):
                    inner = _markdown_inline(
                        text[pos + len(marker):end],
                        allow_links=allow_links)
                    parts.append(f"<{tag}>{inner}</{tag}>")
                    pos = end + len(marker)
                    matched = True
                    break
        if matched:
            continue
        if ch in "*_":
            end = text.find(ch, pos + 1)
            if end > pos + 1:
                inner = _markdown_inline(
                    text[pos + 1:end], allow_links=allow_links)
                parts.append(f"<em>{inner}</em>")
                pos = end + 1
                continue
        parts.append(_markdown_esc(ch))
        pos += 1
    return "".join(parts)


def _markdown_list_html(items, start: int, indent: int):
    """Render list items from index start at one indent level.

    items: list of (indent, ordered, checked, text) where
    checked is None, False, or True for task items.  Returns
    (html, next_index).  Deeper-indented items nest inside
    the preceding item."""
    ordered = items[start][1]
    tag = "ol" if ordered else "ul"
    parts = [f"<{tag}>"]
    index = start
    while index < len(items):
        item_indent, item_ordered, checked, text = items[index]
        if item_indent < indent or item_ordered != ordered:
            break
        if item_indent > indent:
            # Deeper items belong to the previous item; the
            # caller handles them, so this is only a guard.
            break
        index += 1
        body = _markdown_inline(text)
        if checked is not None:
            box = ("<input type='checkbox' disabled"
                   + (" checked" if checked else "") + "> ")
            body = box + body
        nested = ""
        while index < len(items) \
                and items[index][0] > indent:
            sub_html, index = _markdown_list_html(
                items, index, items[index][0])
            nested += sub_html
        parts.append(f"<li>{body}{nested}</li>")
    parts.append(f"</{tag}>")
    return "".join(parts), index


def render_markdown(text: str) -> str:
    """Render the supported Markdown subset to safe HTML."""
    lines = clean_text(text).replace("\r\n", "\n") \
        .replace("\r", "\n").split("\n")
    blocks = []
    index = 0
    total = len(lines)
    list_re = re.compile(
        r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")
    heading_re = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
    rule_re = re.compile(r"^\s*([-*_])(\s*\1){2,}\s*$")
    task_re = re.compile(r"^\[([ xX])\]\s+(.*)$")

    def is_table_separator(line: str) -> bool:
        cells = [c.strip() for c in line.strip()
                 .strip("|").split("|")]
        return bool(cells) and all(
            re.fullmatch(r":?-{1,}:?", c) for c in cells)

    def table_cells(line: str) -> list:
        return [c.strip() for c in line.strip()
                .strip("|").split("|")]

    while index < total:
        line = lines[index]
        if not line.strip():
            index += 1
            continue
        # Fenced code block: literal, escaped.
        if line.strip().startswith("```"):
            index += 1
            code = []
            while index < total \
                    and not lines[index].strip().startswith("```"):
                code.append(lines[index])
                index += 1
            if index < total:
                index += 1
            blocks.append(
                "<pre><code>" + _markdown_esc("\n".join(code))
                + "</code></pre>")
            continue
        # HTML block: a line starting with an allowlisted
        # block tag (details, dl, table, and the like).
        # Lines are taken until the tags balance or a blank
        # line ends the block, so Markdown after a blank
        # line inside details still renders as Markdown and
        # the closing tag is its own block.  Each line goes
        # through the inline renderer, which rebuilds the
        # tags safely and renders Markdown between them.
        block_tag = _markdown_block_tag(line)
        if block_tag:
            name, closing = block_tag
            if name == "pre" and not closing:
                # Preformatted text is literal, like a fenced
                # code block, until the closing tag.
                first = _MARKDOWN_TAG_RE.match(line.strip())
                rest = line.strip()[first.end():]
                pre_lines = []
                closed = False
                if "</pre" in rest.lower():
                    pre_lines.append(
                        rest[:rest.lower().index("</pre")])
                    closed = True
                else:
                    if rest:
                        pre_lines.append(rest)
                    index += 1
                    while index < total:
                        current = lines[index]
                        if "</pre" in current.lower():
                            pre_lines.append(current[
                                :current.lower().index("</pre")])
                            closed = True
                            break
                        pre_lines.append(current)
                        index += 1
                blocks.append(
                    "<pre>" + _markdown_esc(
                        "\n".join(pre_lines)) + "</pre>")
                if closed:
                    index += 1
                continue
            html_lines = []
            depth = 0
            while index < total and lines[index].strip():
                current = lines[index].strip()
                html_lines.append(current)
                for tag_match in _MARKDOWN_TAG_RE.finditer(
                        current):
                    tag_name = tag_match.group(2).lower()
                    if tag_name in _MARKDOWN_BLOCK_TAGS \
                            and tag_name not in \
                            _MARKDOWN_VOID_TAGS \
                            and not tag_match.group(4):
                        depth += -1 if tag_match.group(1) else 1
                index += 1
                if depth <= 0:
                    break
            blocks.append("\n".join(
                _markdown_inline(part) for part in html_lines))
            continue
        heading = heading_re.match(line)
        if heading:
            level = len(heading.group(1))
            blocks.append(
                f"<h{level}>"
                + _markdown_inline(heading.group(2))
                + f"</h{level}>")
            index += 1
            continue
        if rule_re.match(line):
            blocks.append("<hr>")
            index += 1
            continue
        # Table: a pipe row followed by a separator row.
        if "|" in line and index + 1 < total \
                and is_table_separator(lines[index + 1]):
            header = table_cells(line)
            aligns = []
            for cell in table_cells(lines[index + 1]):
                if cell.startswith(":") and cell.endswith(":"):
                    aligns.append("center")
                elif cell.endswith(":"):
                    aligns.append("right")
                elif cell.startswith(":"):
                    aligns.append("left")
                else:
                    aligns.append("")
            index += 2
            rows = []
            while index < total and lines[index].strip() \
                    and "|" in lines[index]:
                rows.append(table_cells(lines[index]))
                index += 1

            def cell_html(cell_tag, value, align):
                style = (f" style='text-align:{align}'"
                         if align else "")
                return (f"<{cell_tag}{style}>"
                        + _markdown_inline(value)
                        + f"</{cell_tag}>")

            head = "".join(
                cell_html("th", value,
                          aligns[i] if i < len(aligns) else "")
                for i, value in enumerate(header))
            body_rows = ""
            for row in rows:
                cells = "".join(
                    cell_html(
                        "td",
                        row[i] if i < len(row) else "",
                        aligns[i] if i < len(aligns) else "")
                    for i in range(len(header)))
                body_rows += f"<tr>{cells}</tr>"
            blocks.append(
                "<div class='table-wrap'><table>"
                f"<tr>{head}</tr>{body_rows}</table></div>")
            continue
        # Block quote: consecutive > lines, rendered inside.
        if line.lstrip().startswith(">"):
            quoted = []
            while index < total \
                    and lines[index].lstrip().startswith(">"):
                stripped = lines[index].lstrip()[1:]
                if stripped.startswith(" "):
                    stripped = stripped[1:]
                quoted.append(stripped)
                index += 1
            blocks.append(
                "<blockquote>"
                + render_markdown("\n".join(quoted))
                + "</blockquote>")
            continue
        if list_re.match(line):
            items = []
            while index < total:
                match = list_re.match(lines[index])
                if not match:
                    break
                indent = len(match.group(1).expandtabs(2))
                ordered = match.group(2)[0].isdigit()
                text = match.group(3)
                checked = None
                task = task_re.match(text)
                if task and not ordered:
                    checked = task.group(1).lower() == "x"
                    text = task.group(2)
                items.append((indent, ordered, checked, text))
                index += 1
            rendered = ""
            pos = 0
            while pos < len(items):
                chunk, pos = _markdown_list_html(
                    items, pos, items[pos][0])
                rendered += chunk
            blocks.append(rendered)
            continue
        # Paragraph: until a blank line or another block.
        para = [line.strip()]
        index += 1
        while index < total and lines[index].strip() \
                and not heading_re.match(lines[index]) \
                and not rule_re.match(lines[index]) \
                and not list_re.match(lines[index]) \
                and not _markdown_block_tag(lines[index]) \
                and not lines[index].lstrip().startswith(">") \
                and not lines[index].strip().startswith("```"):
            para.append(lines[index].strip())
            index += 1
        blocks.append(
            "<p>" + "<br>".join(
                _markdown_inline(part) for part in para)
            + "</p>")
    return "".join(blocks)


def memo_html(memo: str, markdown: bool) -> str:
    """A memo as shown: rendered Markdown when enabled,
    otherwise plain text with line breaks.  Empty memos
    render as nothing."""
    text = clean_text(memo)
    if not text.strip():
        return ""
    if markdown:
        return ("<div class='memo-rendered'>"
                + render_markdown(text) + "</div>")
    return ("<div class='memo-rendered memo-plain'>"
            + _markdown_esc(text) + "</div>")


def memo_toggle_html(markdown: bool = False,
                     toggle_name: str = "") -> str:
    """The per-memo display switch.

    Checking it shows this memo as Markdown, unchecking
    returns to the plain text (the editing form, where
    there is one).  The state is remembered per memo: the
    page script posts it to /memo/markdown-state for memos
    with an identity, so the memo opens the same way next
    time.  It normally has no name, so it never submits
    with a form and never counts as an unsaved edit; the
    new-tag memo form, whose tag is not known yet, gives
    it a name so the state rides along with the save."""
    name_attr = (f" name='{esc(toggle_name)}' value='1'"
                 if toggle_name else "")
    return ("<label class='memo-markdown-label'>"
            "<input type='checkbox' "
            "class='memo-markdown-toggle'"
            + name_attr
            + (" checked" if markdown else "")
            + "> マークダウンで表示</label>")


def memo_edit_html(memo: str, csrf: str, name: str = "memo",
                   rows: int = 4, cols: int = 80,
                   aria_label: str = "",
                   markdown: bool = False,
                   kind: str = "", key="",
                   toggle_name: str = "") -> str:
    """An editable memo: plain-text editing, Markdown view
    on the switch.

    The textarea is the normal display and the only thing
    submitted.  Checking the switch asks the server to
    render the current textarea content (unsaved edits
    included) and shows that instead; unchecking brings
    the textarea back with its content untouched.  The
    switch state is remembered per memo, so a memo left
    in Markdown display opens that way; uncheck to edit."""
    label_attr = (f" aria-label='{esc(aria_label)}'"
                  if aria_label else "")
    return ("<span class='memo-view memo-edit' "
            f"data-csrf='{esc(csrf)}'"
            + (f" data-memo-kind='{esc(kind)}'"
               f" data-memo-key='{esc(str(key))}'"
               if kind else "")
            + ">"
            + memo_toggle_html(markdown, toggle_name)
            + "<span class='memo-plain-view'"
            + (" hidden" if markdown else "") + ">"
            + f"<textarea name='{esc(name)}' rows='{rows}' "
              f"cols='{cols}'{label_attr}>"
            + esc(memo) + "</textarea></span>"
            + "<span class='memo-markdown-view'"
            + ("" if markdown else " hidden") + ">"
            + (memo_html(memo, True)
               or "<div class='memo-rendered memo-plain'>"
                  "メモは空です</div>")
            + "</span></span>")


def memo_frame_html(label_html: str, editor_html: str,
                    memo: str, card: bool = False) -> str:
    """One tag or group memo frame in a row of frames.

    A memo with text shows in full, as before.  An empty
    memo collapses to its menu line only, so several empty
    memos sit side by side instead of stacking tall empty
    editors; clicking the menu opens it across the full
    width of the row (the .memo-cards CSS), where it can
    be written and saved in place like any other."""
    if clean_text(memo).strip():
        return (f"<div class='{'card ' if card else ''}"
                f"memo-card'>{label_html}{editor_html}</div>")
    return ("<details class='card memo-card memo-empty-card'>"
            f"<summary>{label_html} "
            "<span class='small'>メモを書く</span></summary>"
            f"{editor_html}</details>")


def memo_cards_html(frames: str) -> str:
    """A row of memo frames: empty ones side by side as
    menus, open or filled ones across the full width."""
    if not frames:
        return ""
    return f"<div class='memo-cards'>{frames}</div>"


def tag_memo_editor_html(tag: str, memo: str,
                         markdown: bool, csrf: str) -> str:
    """One tag memo, editable where it is shown.

    The editor is not a form of its own: memo cards sit
    inside other forms (the case edit form, the bulk
    operation form), where a nested form would break.
    The save button posts through the page script to
    /tags/memo and stays on the page, so unsaved edits
    elsewhere on the page are not lost.  The textarea
    name differs from the case memo field for the same
    reason.  An empty memo still gets its frame, so a
    memo can be written from wherever the tag shows."""
    return ("<div class='tag-memo-editor' "
            f"data-tag=\"{esc(tag)}\" "
            f"data-csrf='{esc(csrf)}'>"
            + memo_edit_html(
                memo, csrf, name="tag_memo_text", rows=4,
                cols=80, aria_label=f"{tag}のメモ",
                markdown=markdown, kind="tag", key=tag)
            + "<button type='button' class='sub "
              "tag-memo-save'>メモを保存</button> "
              "<span class='small'>空欄で保存すると"
              "メモは消えます。</span> "
              "<span class='small tag-memo-saved' "
              "aria-live='polite'></span></div>")


def tag_group_memo_editor_html(group_id: int, label: str,
                               memo: str, markdown: bool,
                               csrf: str) -> str:
    """One tag group memo, editable where it is shown.

    Like the tag memo editor, this is not a form of its
    own: the save button posts through the page script to
    /tags/groups/memo and stays on the page.  An empty
    memo still gets its frame."""
    return ("<div class='tag-group-memo-editor' "
            f"data-group-id='{int(group_id)}' "
            f"data-csrf='{esc(csrf)}'>"
            + memo_edit_html(
                memo, csrf, name="tag_group_memo_text", rows=4,
                cols=80, aria_label=f"{label}のメモ",
                markdown=markdown, kind="tag_group",
                key=int(group_id))
            + "<button type='button' class='sub "
              "tag-group-memo-save'>メモを保存</button> "
              "<span class='small'>空欄で保存すると"
              "メモは消えます。</span> "
              "<span class='small tag-group-memo-saved' "
              "aria-live='polite'></span></div>")


def _tag_group_ancestor_ids(groups, group_id: int) -> list[int]:
    """Group ids from the root down to group_id itself."""
    by_id = {g["id"]: g for g in groups or []}
    result = []
    current = group_id
    while current and current in by_id and len(result) <= 100:
        result.append(current)
        current = by_id[current]["parent_id"] or 0
    return list(reversed(result))


def _tag_group_descendant_ids(groups, group_id: int) -> list[int]:
    """Group ids in the subtree, group_id first, then
    descendants level by level in name order."""
    groups = list(groups or [])
    by_id = {g["id"]: g for g in groups}
    if group_id not in by_id:
        return []
    children: dict = {}
    for group in groups:
        children.setdefault(group["parent_id"] or 0,
                            []).append(group)
    for siblings in children.values():
        siblings.sort(key=lambda g: (g["name"], g["id"]))
    result = []
    queue = [group_id]
    while queue:
        current = queue.pop(0)
        if current in result:
            continue
        result.append(current)
        queue.extend(g["id"]
                     for g in children.get(current, []))
    return result


def tag_group_ids_for_tags(groups, members, tags) -> list[int]:
    """Every group whose memo applies to these tags: each
    tag's group and all of its ancestors, root first,
    each group once."""
    result = []
    for tag in tags:
        group_id = (members or {}).get(tag, 0)
        if group_id:
            for gid in _tag_group_ancestor_ids(groups, group_id):
                if gid not in result:
                    result.append(gid)
    return result


def tag_memo_cards_html(store, selections,
                        csrf: str = "") -> str:
    """Memo cards for the tags and groups a filter selects.

    A plain tag selection shows the memos of every group
    above the tag, then the tag's own memo.  A group
    selection shows the memos of the group, its ancestors
    and its descendant groups, then the memos of the tags
    in the group and its subgroups, so a group memo is
    visible from every tag filed under it.  Empty memos
    collapse to side-by-side menu lines that open across
    the full width, and each memo appears once however
    many selections cover it.  Every card is editable in
    place."""
    groups = store.list_tag_groups()
    members = store.tag_group_members()
    group_ids = []
    tags = []
    for selection in selections:
        group_id = parse_tag_group_value(selection)
        if group_id:
            covered_groups = (
                _tag_group_ancestor_ids(groups, group_id)
                + _tag_group_descendant_ids(groups, group_id))
            covered_tags = store.tags_in_tag_group(group_id)
        else:
            covered_groups = tag_group_ids_for_tags(
                groups, members, [selection])
            covered_tags = [selection]
        for gid in covered_groups:
            if gid not in group_ids:
                group_ids.append(gid)
        for tag in covered_tags:
            if tag not in tags:
                tags.append(tag)
    memos = store.tag_memos()
    flags = store.tag_memo_markdown()
    group_memos = store.tag_group_memos()
    group_flags = store.tag_group_memo_markdown()
    cards = ""
    for gid in group_ids:
        label = tag_group_path_text(groups, gid)
        memo = group_memos.get(gid, "")
        cards += memo_frame_html(
            f"<strong>グループ「{esc(label)}」のメモ</strong>",
            tag_group_memo_editor_html(
                gid, f"グループ「{label}」", memo,
                group_flags.get(gid, False), csrf),
            memo, card=True)
    for tag in tags:
        memo = memos.get(tag, "")
        cards += memo_frame_html(
            f"<strong>タグ「{esc(tag)}」のメモ</strong>",
            tag_memo_editor_html(
                tag, memo, flags.get(tag, False), csrf),
            memo, card=True)
    return memo_cards_html(cards)


def tag_label(tag: str, count: int) -> str:
    """Picker label: the tag plus how many cases carry it."""
    return f"{tag} ({fmt_num(count)}件)"


def _tag_group_maps(groups, members):
    groups = list(groups or [])
    members = dict(members or {})
    by_id = {g["id"]: g for g in groups}
    children: dict = {}
    for group in groups:
        children.setdefault(group["parent_id"] or 0,
                            []).append(group)
    return groups, members, by_id, children


def _tag_group_ancestors(by_id, group_id):
    result = []
    current = group_id
    while current and current in by_id and len(result) <= 100:
        result.append(current)
        current = by_id[current]["parent_id"] or 0
    return result


def tag_group_path_text(groups, group_id) -> str:
    _groups, _members, by_id, _children = _tag_group_maps(
        groups, {})
    return " / ".join(by_id[gid]["name"] for gid in reversed(
        _tag_group_ancestors(by_id, group_id)))


def _tag_tree_html(tags, groups, members, mode: str,
                   name: str = "", selected: str = "",
                   checked=(), allow_group: bool = False,
                   urls=None, root_group_id: int = 0) -> str:
    """Grouped tag tree: root groups, then ungrouped tags.

    Like a browser bookmark menu, hovering a group opens it
    in place and moving the pointer away closes it again;
    focusing or tapping toggles it for keyboard and phone
    use (the page script binds .tag-group-toggle).  Inside a
    group,
    subgroups come first and tags keep most-used order with
    case counts.  Groups are ordered by the total case count
    of the tags under them.  Filtering matches tag names and
    group names; checked and selected tags always stay
    visible, with their groups opened.

    Group nodes are spans styled as blocks, never divs: the
    pickers sit inside paragraphs on several pages, and a div
    start tag makes the HTML parser close the paragraph and
    pop every open ancestor -- including the hidden dropdown
    panel -- so the whole candidate list landed outside the
    panel, always visible, on the top page."""
    tags = list(tags)
    checked = list(checked)
    known = {tag for tag, _count in tags}
    tags = tags + [(tag, 0) for tag in checked
                   if tag not in known
                   and not parse_tag_group_value(tag)]
    if selected and not parse_tag_group_value(selected) \
            and selected not in known:
        tags.append((selected, 0))
    groups, members, by_id, children = _tag_group_maps(
        groups, members)
    count_by_tag = dict(tags)
    tags_in_group: dict = {}
    ungrouped = []
    for tag, count in tags:
        gid = members.get(tag)
        if gid in by_id:
            tags_in_group.setdefault(gid, []).append((tag, count))
        else:
            ungrouped.append((tag, count))

    def descendant_ids(group_id):
        result = []
        stack = [group_id]
        while stack:
            current = stack.pop()
            if current in result:
                continue
            result.append(current)
            stack.extend(g["id"]
                         for g in children.get(current, []))
        return result

    def group_tag_count(group_id):
        return sum(len(tags_in_group.get(gid, []))
                   for gid in descendant_ids(group_id))

    def group_use(group_id):
        return sum(count for gid in descendant_ids(group_id)
                   for _tag, count in tags_in_group.get(gid, []))

    def sorted_groups(group_list):
        return sorted(group_list,
                      key=lambda g: (-group_use(g["id"]),
                                     g["name"], g["id"]))

    open_groups = set()
    for tag in checked:
        checked_group = parse_tag_group_value(tag)
        open_groups.update(_tag_group_ancestors(
            by_id, checked_group or members.get(tag, 0)))
    selected_group = parse_tag_group_value(selected)
    if selected_group:
        open_groups.update(_tag_group_ancestors(
            by_id, selected_group))
    elif selected:
        open_groups.update(_tag_group_ancestors(
            by_id, members.get(selected, 0)))

    def leaf_html(tag, count, ancestor_names):
        label = tag_label(tag, count)
        search = " ".join(ancestor_names + [tag]).lower()
        if mode == "checks":
            return (
                f"<label class='tag-leaf' data-tag='{esc(tag)}' "
                f"data-label='{esc(tag)}' "
                f"data-search='{esc(search)}'>"
                f"<input type='checkbox' name='{esc(name)}' "
                f"value='{esc(tag)}'"
                f"{' checked' if tag in checked else ''}> "
                f"{esc(label)}</label>")
        if mode == "links":
            url = (urls or {}).get(tag, "")
            return (
                f"<a class='tag-leaf"
                f"{' selected' if tag == selected else ''}' "
                f"href='{esc(url)}' data-tag='{esc(tag)}' "
                f"data-search='{esc(search)}'>{esc(label)}</a>")
        url = (urls or {}).get(tag)
        url_attr = f" data-url='{esc(url)}'" if url else ""
        return (
            f"<button type='button' class='tag-leaf"
            f"{' selected' if tag == selected else ''}' "
            f"data-value='{esc(tag)}' data-tag='{esc(tag)}' "
            f"data-label='{esc(label)}' "
            f"data-search='{esc(search)}'{url_attr}>"
            f"{esc(label)}</button>")

    def group_leaf_html(group, ancestor_names):
        value = f"{TAG_GROUP_VALUE_PREFIX}{group['id']}"
        label = f"このグループ全体 ({group['name']})"
        search = " ".join(ancestor_names
                          + [group["name"]]).lower()
        if mode == "checks":
            return (
                f"<label class='tag-leaf' "
                f"data-tag='{esc(group['name'])}' "
                f"data-label='{esc(group['name'])}' "
                f"data-search='{esc(search)}'>"
                f"<input type='checkbox' name='{esc(name)}' "
                f"value='{esc(value)}'"
                f"{' checked' if value in checked else ''}> "
                f"{esc(label)}</label>")
        if mode == "links":
            url = (urls or {}).get(value, "")
            return (
                f"<a class='tag-leaf"
                f"{' selected' if value == selected else ''}' "
                f"href='{esc(url)}' data-tag='{esc(group['name'])}' "
                f"data-search='{esc(search)}'>{esc(label)}</a>")
        url = (urls or {}).get(value)
        url_attr = f" data-url='{esc(url)}'" if url else ""
        return (
            f"<button type='button' class='tag-leaf"
            f"{' selected' if value == selected else ''}' "
            f"data-value='{esc(value)}' "
            f"data-tag='{esc(group['name'])}' "
            f"data-label='{esc(group['name'])}' "
            f"data-search='{esc(search)}'{url_attr}>"
            f"{esc(label)}</button>")

    def group_html(group, ancestor_names):
        gid = group["id"]
        names = ancestor_names + [group["name"]]
        checked_here = sum(
            1 for tag in checked
            if (parse_tag_group_value(tag)
                or members.get(tag)) in descendant_ids(gid))
        checked_note = (f" <span class='badge'>選択中 "
                        f"{checked_here}</span>"
                        if checked_here else "")
        # A group holding the single selected tag or subgroup
        # says so on its toggle: hover-opened groups close
        # again when the pointer leaves, and the selection
        # must not vanish silently inside a closed group.
        if mode != "checks" and selected and not checked_note:
            selected_group = parse_tag_group_value(selected)
            inside = descendant_ids(gid)
            if selected_group in inside or (
                    not selected_group
                    and members.get(selected) in inside):
                checked_note = (" <span class='badge'>"
                                "選択中</span>")
        is_open = gid in open_groups
        parts = []
        if allow_group:
            parts.append(group_leaf_html(group, ancestor_names))
        for child in sorted_groups(children.get(gid, [])):
            parts.append(group_html(child, names))
        for tag, count in tags_in_group.get(gid, []):
            parts.append(leaf_html(tag, count, names))
        if not parts:
            parts.append(
                "<span class='small'>タグはまだありません</span>")
        return (
            f"<span class='tag-group-node"
            f"{' open' if is_open else ''}' "
            f"data-group-id='{gid}'>"
            f"<button type='button' class='tag-group-toggle' "
            f"aria-expanded='{'true' if is_open else 'false'}'>"
            f"{'▼' if is_open else '▶'} {esc(group['name'])} "
            f"<span class='small'>({group_tag_count(gid)}タグ)</span>"
            f"{checked_note}</button>"
            f"<span class='tag-group-children'"
            f"{'' if is_open else ' hidden'}>"
            + "".join(parts) + "</span></span>")

    if root_group_id and root_group_id in by_id:
        # The pinned-group menu on the top page: the group
        # name beside the caret already filters by the whole
        # root group, so no whole-group leaf for the root
        # itself.  Subgroups keep theirs, because their names
        # here only expand and collapse.
        root = by_id[root_group_id]
        names = [root["name"]]
        parts = []
        for child in sorted_groups(children.get(root_group_id, [])):
            parts.append(group_html(child, names))
        for tag, count in tags_in_group.get(root_group_id, []):
            parts.append(leaf_html(tag, count, names))
        if not parts:
            parts.append(
                "<span class='small'>タグはまだありません</span>")
        return "".join(parts)
    parts = [group_html(group, [])
             for group in sorted_groups(children.get(0, []))]
    parts.extend(leaf_html(tag, count, [])
                 for tag, count in ungrouped)
    return "".join(parts)


def tag_select_html(tags, groups, members, name: str = "",
                    selected: str = "", placeholder: str = "",
                    allow_group: bool = False, urls=None,
                    button_label: str = "",
                    aria_label: str = "タグを選ぶ") -> str:
    """Single-choice tag dropdown with grouped candidates.

    The chosen value rides in a hidden input named `name`
    (a plain tag, or "group:<id>" when allow_group), so forms
    submit exactly what the old <select> submitted.  With
    urls, choosing an entry navigates instead, for the quick
    picker beside the pinned tags."""
    label = button_label
    if not label:
        selected_group = parse_tag_group_value(selected)
        if selected_group:
            label = tag_group_path_text(groups, selected_group) \
                or placeholder
        elif selected:
            counts = dict(tags)
            label = tag_label(selected, counts.get(selected, 0)) \
                if selected in counts else selected
        else:
            label = placeholder
    placeholder_leaf = ""
    if placeholder:
        url = (urls or {}).get("")
        url_attr = f" data-url='{esc(url)}'" if url else ""
        placeholder_leaf = (
            f"<button type='button' class='tag-leaf"
            f"{' selected' if not selected else ''}' "
            f"data-value='' data-tag='' "
            f"data-label='{esc(placeholder)}' data-search=''"
            f"{url_attr}>{esc(placeholder)}</button>")
    hidden = (f"<input type='hidden' name='{esc(name)}' "
              f"value='{esc(selected)}'>" if name else "")
    return (
        "<span class='tag-picker tag-tree-picker'>"
        + hidden
        + f"<button type='button' class='tag-tree-button' "
          f"aria-haspopup='true' aria-expanded='false' "
          f"aria-label='{esc(aria_label)}' "
          f"data-placeholder='{esc(placeholder)}'>"
          f"<span class='tag-tree-button-label'>{esc(label)}</span>"
          f" ▼</button>"
          "<span class='tag-tree-panel' hidden>"
          "<input type='search' class='tag-filter' "
          "placeholder='タグを絞り込み' "
          "aria-label='タグ候補を絞り込み' autocomplete='off'>"
          "<span class='tag-tree'>"
        + placeholder_leaf
        + _tag_tree_html(tags, groups, members, "select",
                         selected=selected,
                         allow_group=allow_group, urls=urls)
        + "</span></span></span>")


def tag_checks_html(tags, checked, name: str, groups=None,
                    members=None,
                    allow_group: bool = False) -> str:
    """Tag checkboxes as a grouped tree with a filter box.

    Root groups and ungrouped tags show first; like a
    bookmark menu, a group opens on hover and closes when
    the pointer leaves, while focus or a tap toggles it.
    Groups holding checked tags start open, show their
    checked count once closed, and stay visible while
    filtering, so a checked tag cannot be forgotten inside
    a closed group."""
    checked = list(checked)
    if not tags and not checked and not groups:
        return "<span class='small'>既存タグはまだありません</span>"
    return ("<span class='tag-picker tag-tree-picker'>"
            "<input type='search' class='tag-filter' "
            "placeholder='タグを絞り込み' "
            "aria-label='タグ候補を絞り込み' autocomplete='off'>"
            "<span class='tag-tree tag-tree-checks'>"
            + _tag_tree_html(tags, groups, members, "checks",
                             name=name, checked=checked,
                             allow_group=allow_group)
            + "</span></span>")


def tag_selection_label(selection: str, groups) -> str:
    """Display name of one tag search selection."""
    group_id = parse_tag_group_value(selection)
    if group_id:
        return (tag_group_path_text(groups, group_id)
                or selection)
    return selection


def tag_multi_select_html(tags, groups, members, name: str,
                          selected=(),
                          placeholder: str = "タグ問わず",
                          aria_label: str = "タグを選ぶ") -> str:
    """Multiple-choice tag dropdown for AND/OR search.

    Checkboxes named `name` carry plain tags and
    "group:<id>" whole-group selections; a GET form
    therefore submits repeated fields, which the handler
    joins back into the comma form.  The button shows the
    chosen names (the page script keeps it current), and
    the panel stays open while checking several."""
    selected = list(selected)
    if not selected:
        label = placeholder
    else:
        names = [tag_selection_label(value, groups)
                 for value in selected]
        label = "、".join(names[:2])
        if len(names) > 2:
            label += f" 他{len(names) - 2}件"
    return (
        "<span class='tag-picker tag-tree-picker "
        "tag-multi-picker'>"
        f"<button type='button' class='tag-tree-button' "
        f"aria-haspopup='true' aria-expanded='false' "
        f"aria-label='{esc(aria_label)}' "
        f"data-placeholder='{esc(placeholder)}'>"
        f"<span class='tag-tree-button-label'>{esc(label)}</span>"
        " ▼</button>"
        "<span class='tag-tree-panel' hidden>"
        "<input type='search' class='tag-filter' "
        "placeholder='タグを絞り込み' "
        "aria-label='タグ候補を絞り込み' autocomplete='off'>"
        "<span class='tag-tree tag-tree-checks'>"
        + _tag_tree_html(tags, groups, members, "checks",
                         name=name, checked=selected,
                         allow_group=True)
        + "</span></span></span>")


def case_tags_html(tags, current, groups=None, members=None,
                   tags_new: str = "") -> str:
    """Case page tags: only the attached tags show.

    Adding and removing happens in the dropdown panel,
    which holds the same grouped, filterable, most-used
    checkbox tree as the other pickers plus the new-tag
    input.  The checkboxes and the input stay inside the
    case edit form, so as before nothing is stored until
    the case is saved; the page script mirrors the pending
    selection into the visible chips.  Chips include tags
    typed as new but not saved yet, so a re-render after a
    conflict or a validation error shows the edit as left.
    """
    current = list(current)
    chips = current + [tag for tag in parse_tags(tags_new)
                       if tag not in current]
    if chips:
        chip_html = "".join(
            f"<span class='badge case-tag-chip' "
            f"data-tag='{esc(tag)}'>{esc(tag)}</span>"
            for tag in chips)
    else:
        chip_html = "<span class='small'>なし</span>"
    if tags or current or groups:
        tree = ("<span class='tag-tree tag-tree-checks'>"
                + _tag_tree_html(tags, groups, members,
                                 "checks", name="tag_check",
                                 checked=current)
                + "</span>")
    else:
        tree = "<span class='small'>既存タグはまだありません</span>"
    return ("<span class='case-tags tag-picker tag-tree-picker'>"
            f"<span class='case-tag-list'>{chip_html}</span>"
            "<button type='button' class='tag-tree-button' "
            "aria-haspopup='true' aria-expanded='false' "
            "aria-label='タグを追加・削除'>"
            "<span class='tag-tree-button-label'>"
            "タグを追加・削除</span> ▼</button>"
            "<span class='tag-tree-panel' hidden>"
            "<input type='search' class='tag-filter' "
            "placeholder='タグを絞り込み' "
            "aria-label='タグ候補を絞り込み' autocomplete='off'>"
            + tree
            + "<label class='case-tags-new'>新しいタグ "
              "<input name='tags_new' "
              "placeholder='カンマ区切りで複数可' "
              f"value='{esc(tags_new)}'></label>"
              "</span></span>")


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
    r"(original\s+message|forwarded\s+message|"
    r"begin\s+forwarded\s+message|"
    r"オリジナル\s*・?\s*メッセージ|元のメッセージ|元のメール|"
    r"転送されたメッセージ|転送されたメール|"
    r"転送メッセージ|転送メール)"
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
                           "started_at": None, "updated_at": None,
                           "finished_at": None, "ok": None,
                           "automatic": False}
        self.scan_lock = threading.Lock()
        self.maint_state = {"running": False, "message": "",
                            "status": "idle", "started_at": None,
                            "elapsed": 0, "elapsed_text": "0秒"}
        # Bulk operations still run in the submitting request
        # (their completion message and redirect are the
        # result), but they report progress here chunk by
        # chunk, so another tab can watch /api/bulk-status
        # instead of the operation being invisible until it
        # ends.  The store lock is released between chunks,
        # so other pages stay usable meanwhile.
        self.bulk_state = {"running": False, "message": "",
                           "label": "", "done": 0, "total": 0,
                           "started_at": None, "updated_at": None,
                           "finished_at": None, "ok": None}
        self._shutdown_requested = False
        # Set by serve(): whether the socket actually listens
        # beyond loopback, which decides whether a newly
        # allowed IP works at once or only after a restart.
        self.listening_external = False
        self.listening_ipv6 = False
        self.bind_warning = ""
        self._backup_thread = None
        self._auto_scan_last = time.monotonic()
        self._auto_scan_thread = None
        self._auto_scan_error = ""
        self._auto_scan_error_at = 0.0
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

    def begin_bulk(self, label: str) -> None:
        now = time.time()
        with self.scan_lock:
            self.bulk_state = {
                "running": True, "label": label,
                "message": f"{label}を実行中...",
                "done": 0, "total": 0, "started_at": now,
                "updated_at": now, "finished_at": None, "ok": None}

    def note_bulk_progress(self, done: int, total: int,
                           label: str = "") -> None:
        with self.scan_lock:
            if not self.bulk_state["running"]:
                return
            self.bulk_state.update(
                done=int(done), total=int(total),
                updated_at=time.time(),
                message=(f"{label or self.bulk_state['label']}: "
                         f"{fmt_num(done)}"
                         + (f" / {fmt_num(total)}" if total else "")
                         + " 件処理済み"))

    def end_bulk(self, message: str, ok: bool = True) -> None:
        now = time.time()
        with self.scan_lock:
            started = self.bulk_state.get("started_at") or now
            self.bulk_state.update(
                running=False, message=message, ok=ok,
                updated_at=now, finished_at=now,
                elapsed=int(now - started),
                elapsed_text=format_elapsed(int(now - started)))

    def take_finished_message(self, state_name: str) -> str:
        """Finished scan/bulk/maintenance message, once.

        The completion note used to stay in the state
        forever, so every later page showed the same
        "finished" card again.  Rendering a page takes the
        message out; a running operation keeps its progress
        message, and the finished_at stamp stays so the
        polling scripts can still tell a new finish from
        the one already shown.
        """
        with self.scan_lock:
            state = getattr(self, state_name)
            message = state.get("message", "")
            if message and not state.get("running"):
                state["message"] = ""
            return message

    def bulk_progress_callback(self):
        return self.note_bulk_progress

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
        if self.start_scan(quick=True, automatic=True):
            self._auto_scan_last = now
            return True
        return False

    def note_auto_scan_error(self, exc: BaseException) -> None:
        """Surface a periodic scan that could not even start.

        The tick loop used to swallow these, so a failing
        periodic quick scan was invisible until the sources
        page was opened.  The same error is not re-announced
        (or re-ballooned) more than once in ten minutes, since
        the loop retries every 15 seconds."""
        text = str(exc)
        now = time.time()
        if text == self._auto_scan_error \
                and now - self._auto_scan_error_at < 600:
            return
        self._auto_scan_error = text
        self._auto_scan_error_at = now
        log_error("定期クイックスキャン開始", exc)
        stamp = datetime.now().strftime("%Y/%m/%d %H:%M")
        message = (f"定期クイックスキャンを開始できませんでした "
                   f"({stamp}): {text}")
        with self.scan_lock:
            if not self.scan_state["running"]:
                self.scan_state = {
                    "running": False, "message": message,
                    "source": "", "found": 0, "total": None,
                    "percent": None, "elapsed": 0,
                    "elapsed_text": "0秒", "current": "",
                    "started_at": None, "updated_at": now,
                    "finished_at": now, "ok": False,
                    "automatic": False}
        tray_balloon(APP_NAME, message)

    def start_auto_scan_thread(self) -> None:
        if self._auto_scan_thread is not None:
            return
        def loop():
            while True:
                time.sleep(15)
                try:
                    self.auto_scan_tick()
                except Exception as exc:
                    # Next tick retries, but the failure is
                    # shown on the list/sources pages and in a
                    # tray balloon instead of staying silent.
                    self.note_auto_scan_error(exc)
        self._auto_scan_thread = threading.Thread(target=loop, daemon=True)
        self._auto_scan_thread.start()

    def start_scan(self, source_id: int = 0, quick: bool = False,
                   automatic: bool = False) -> bool:
        if self.store.exclusive_running():
            return False
        with self.scan_lock:
            if self.scan_state["running"] or self.maint_state["running"]:
                return False
            # Claim the store session synchronously, before the
            # scan thread exists: a destructive operation that
            # arrives in the gap must see the scan (and, for an
            # automatic scan, be able to stop it) instead of
            # slipping past and colliding with the thread.
            try:
                session = self.store.begin_scan_session(automatic)
            except BusyOperationError:
                return False
            self.scan_state = {"running": True, "message": "スキャン中...",
                               "source": "", "found": 0, "total": None, "percent": None,
                               "elapsed": 0, "elapsed_text": "0秒",
                               "current": "", "started_at": time.time(),
                               "updated_at": time.time(),
                               "finished_at": None, "ok": None,
                               "automatic": automatic}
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
            cancelled = False
            try:
                if source_id:
                    source = self.store.get_source(source_id)
                    results = ([self.store.scan_source(
                        source, progress=progress, quick=quick,
                        _session=session)]
                               if source else [])
                else:
                    results = self.store.scan_all(
                        progress=progress, quick=quick,
                        _session=session)
                cancelled = any(r.get("cancelled") for r in results)
                def summarize(r):
                    if r.get("cancelled"):
                        return f"{r['source']}: 中止"
                    text = (f"{r['source']}: 検出{fmt_num(r['found'])} "
                            f"新規{fmt_num(r['new'])} "
                            f"見つからなくなった場所"
                            f"{fmt_num(r.get('missing_locations', 0))}件")
                    if r.get("errors"):
                        text += (f" エラー{len(r['errors'])}件"
                                 " (原本なし判定は行っていません。"
                                 "詳細はメールソース画面のスキャン記録を"
                                 "確認してください)")
                    if r.get("warnings"):
                        text += f" 警告{len(r['warnings'])}件"
                    return text
                summary = " / ".join(summarize(r) for r in results)
                has_errors = any(r.get("errors") for r in results)
                # The completion time rides in the message: an
                # old result left on the page used to look
                # exactly like a fresh one.
                stamp = datetime.now().strftime("%Y/%m/%d %H:%M")
                kind = "クイックスキャン" if quick else "スキャン"
                if not summary:
                    message = f"{kind}対象がありません ({stamp})"
                    ok = True
                elif cancelled and not has_errors:
                    # Stopped so a destructive operation could
                    # proceed: not a failure, and no tray balloon.
                    # The next periodic scan is a full interval
                    # after this stop (timer reset below); if the
                    # operation is still running then, the tick
                    # retries and starts it after the operation.
                    message = (f"定期クイックスキャンを中止しました "
                               f"{stamp}: {summary} "
                               "(操作を優先しました。"
                               "次回は間隔後に実行します)")
                    ok = True
                elif has_errors:
                    message = (f"{kind}完了 (エラーあり) {stamp}: "
                               f"{summary}")
                    ok = False
                else:
                    message = f"{kind}完了 {stamp}: {summary}"
                    ok = True
            except Exception as exc:  # surfaced in the UI, not swallowed
                log_error("スキャン", exc)
                stamp = datetime.now().strftime("%Y/%m/%d %H:%M")
                message = f"スキャン失敗 {stamp}: {exc}"
                ok = False
            finished = time.time()
            if automatic and cancelled:
                self._auto_scan_last = time.monotonic()
            with self.scan_lock:
                self.scan_state = {"running": False, "message": message,
                                   "source": "", "found": 0, "percent": 100,
                                   "current": "", "started_at": None,
                                   "updated_at": finished,
                                   "finished_at": finished, "ok": ok,
                                   "automatic": False,
                                   "elapsed": int(finished - started),
                                   "elapsed_text": format_elapsed(
                                       int(finished - started))}
            # Release the session only after the state above is
            # visible, so an operation waiting for this scan to
            # stop does not proceed while the page still shows
            # it running.
            self.store.end_scan_session(session)
            if automatic and not ok:
                # A periodic scan nobody is watching must not
                # fail only on a page nobody opens.
                tray_balloon(APP_NAME, message)

        try:
            threading.Thread(target=run, daemon=True).start()
        except BaseException:
            self.store.end_scan_session(session)
            with self.scan_lock:
                self.scan_state["running"] = False
                self.scan_state["automatic"] = False
            raise
        return True

    def start_backup_thread(self, initial_delay: float = 30.0) -> None:
        """Automatic backups while the app runs.

        Checked shortly after startup (not at once: the first
        page load gets the disk first) and then hourly; due
        daily, judged by the newest backup file, so short
        sessions still catch up on a later start.  Failures
        are recorded and shown on the sources page instead
        of passing silently."""
        if self._backup_thread is not None:
            return

        def loop():
            time.sleep(initial_delay)
            while True:
                for label, work in (
                        ("注釈バックアップ",
                         self.store.backup_annotations),):
                    try:
                        work()
                    except Exception as exc:
                        self.store.backup_status["message"] = (
                            f"{label}に失敗しました: {exc}")
                        log_error(label, exc)
                time.sleep(3600)

        self._backup_thread = threading.Thread(
            target=loop, daemon=True)
        self._backup_thread.start()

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
        if self.store.exclusive_running():
            return False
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
        def send_response(self, code, message=None):
            self._response_started = True
            super().send_response(code, message)

        def send_error_page(self, status: int, title: str,
                            message: str):
            """An error page with the reason, even when page()
            itself is what failed."""
            content = (f"<div class='card'><h2>{esc(title)}</h2>"
                       f"<p>{esc(message)}</p>"
                       "<p><a href='/'>案件一覧へ戻る</a></p></div>")
            try:
                body = self.page(title, content)
            except Exception:
                body = ("<!DOCTYPE html><html lang='ja'>"
                        "<head><meta charset='utf-8'>"
                        "<meta name='viewport' "
                        "content='width=device-width, "
                        "initial-scale=1'>"
                        f"<title>{esc(title)}</title></head>"
                        f"<body>{content}</body></html>")
            self.send_html(body, status)

        def handle_unexpected(self, exc: BaseException):
            """Last-resort handler: log and answer, never drop
            the connection silently.  A ValueError here is a
            bad input value (a non-numeric id, a broken
            Content-Length), so it is a 400 with the reason;
            anything else is a 500.  When part of a response
            already went out, only closing is left."""
            log_error(f"{self.command} {self.path}", exc)
            self.close_connection = True
            if getattr(self, "_response_started", False):
                return
            try:
                if isinstance(exc, ValueError):
                    self.send_error_page(
                        400, "入力が不正です",
                        f"リクエストの値を受け付けられませんでした: {exc}")
                else:
                    self.send_error_page(
                        500, "エラーが発生しました",
                        "処理中にエラーが発生しました: "
                        f"{type(exc).__name__}: {exc}。"
                        "詳細は data/app.log に記録しました。")
            except Exception:
                pass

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
            warnings = "".join(
                f"<div class='card warn-note'>{esc(text)}</div>"
                for text in (store.startup_warning,
                             app.bind_warning) if text)
            status_colors = status_colors_from_setting(
                store.get_setting("status_colors", ""))
            status_vars = "".join(
                f"--status-{index}-bg:{status_colors[status]};"
                f"--status-{index}-fg:"
                f"{status_text_color(status_colors[status])};"
                for index, status in enumerate(STATUSES))
            return f"""<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)} - {APP_NAME}</title><link rel="prefetch" href="/search"><style>:root{{--accent:{valid_accent(store.get_setting('accent_color', DEFAULT_ACCENT))};{status_vars}}}{CSS}</style></head><body>
<header><a href="/">{APP_NAME}</a><nav>
<a href="/">案件一覧</a> &nbsp; <a href="/tags">タグ</a> &nbsp; <a href="/sources">メールソース</a>{access_link}</nav>
<span class="small" style="color:#cdd8ea">未完了 {fmt_num(stats['open_cases'])} 件 /
新着あり {fmt_num(stats['new_cases'])} 件 / 期限超過 {fmt_num(stats['overdue'])} 件 /
メール {fmt_num(stats['messages'])} 通</span>{shutdown_form}</header>
<main>{warnings}{content}</main><script>
// A completion message rides in the URL once; drop it from
// the address bar so reloads and later navigation from
// this page do not show it again.
if (location.search.includes('msg=')) {{
  const url = new URL(location.href);
  url.searchParams.delete('msg');
  history.replaceState(null, '', url);
}}
// Tag pickers: root groups and ungrouped tags show first.
// Groups behave like a browser bookmark menu: hovering one
// opens it, moving the pointer away closes it, and moving
// to a sibling group opens that one instead.  A tap or the
// keyboard toggles a group and keeps it open until it is
// tapped again or a sibling opens, so it also works on a
// phone where there is no hover.  While the filter box has
// text, matching groups stay open regardless of the
// pointer.  Typing in the filter box narrows to tags (or
// group names) containing the text; checked and selected
// tags always stay visible, with their groups opened.
function setTagGroupOpen(node, open){{
  node.classList.toggle('open', open);
  const toggle = node.querySelector(':scope > .tag-group-toggle');
  const children = node.querySelector(
    ':scope > .tag-group-children');
  if (toggle) {{
    toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
    const text = toggle.firstChild;
    if (text) text.textContent = (open ? '▼' : '▶')
      + text.textContent.slice(1);
  }}
  if (children) children.hidden = !open;
}}
function tagGroupFilterActive(node){{
  const picker = node.closest('.tag-picker');
  const input = picker
    ? picker.querySelector('.tag-filter') : null;
  return !!(input && input.value.trim());
}}
function cancelTagGroupTimers(node){{
  clearTimeout(node._tagGroupOpenTimer);
  clearTimeout(node._tagGroupCloseTimer);
}}
function closeTagGroup(node){{
  cancelTagGroupTimers(node);
  node.dataset.pinned = '';
  setTagGroupOpen(node, false);
  node.querySelectorAll('.tag-group-node.open').forEach(
    function(descendant){{
      cancelTagGroupTimers(descendant);
      descendant.dataset.pinned = '';
      setTagGroupOpen(descendant, false);
    }});
}}
function openTagGroup(node){{
  cancelTagGroupTimers(node);
  // Only one sibling stays open, like a bookmark menu;
  // a sibling holding the keyboard focus is left alone
  // until focus leaves it.  While filtering, every group
  // with a matching tag stays open instead.
  const parent = node.parentElement;
  if (parent && !tagGroupFilterActive(node)) {{
    parent.querySelectorAll(
      ':scope > .tag-group-node.open').forEach(
      function(sibling){{
        if (sibling !== node
            && !sibling.contains(document.activeElement)) {{
          closeTagGroup(sibling);
        }}
      }});
  }}
  setTagGroupOpen(node, true);
}}
document.querySelectorAll('.tag-group-toggle').forEach(
  function(toggle){{
    const node = toggle.closest('.tag-group-node');
    if (!node) return;
    toggle.addEventListener('pointerdown', function(event){{
      toggle.dataset.pointerType = event.pointerType || '';
    }});
    toggle.addEventListener('click', function(event){{
      const pointerType = toggle.dataset.pointerType || '';
      toggle.dataset.pointerType = '';
      cancelTagGroupTimers(node);
      if (event.detail === 0
          || pointerType === 'touch'
          || pointerType === 'pen') {{
        // Keyboard, tap, or pen: toggle it, pinning the
        // opened state so leaving with the pointer does
        // not undo it.
        if (node.classList.contains('open')) {{
          closeTagGroup(node);
        }} else {{
          openTagGroup(node);
          node.dataset.pinned = '1';
        }}
      }} else {{
        // Mouse click: the hover already opened the group;
        // clicking neither closes nor pins it, so moving
        // the pointer away still closes it.
        openTagGroup(node);
      }}
    }});
    node.addEventListener('pointerenter', function(event){{
      if (event.pointerType !== 'mouse') return;
      clearTimeout(node._tagGroupCloseTimer);
      if (!node.classList.contains('open')) {{
        // A short delay keeps a pointer merely passing
        // over a group on its way elsewhere from opening
        // it and pushing the target down.
        node._tagGroupOpenTimer = setTimeout(function(){{
          openTagGroup(node);
        }}, 500);
      }}
    }});
    node.addEventListener('pointerleave', function(event){{
      if (event.pointerType !== 'mouse') return;
      clearTimeout(node._tagGroupOpenTimer);
      if (node.dataset.pinned
          || tagGroupFilterActive(node)) return;
      node._tagGroupCloseTimer = setTimeout(function(){{
        if (!node.dataset.pinned
            && !node.contains(document.activeElement)
            && !tagGroupFilterActive(node)) {{
          closeTagGroup(node);
        }}
      }}, 500);
    }});
    toggle.addEventListener('focus', function(){{
      openTagGroup(node);
    }});
    node.addEventListener('focusout', function(event){{
      if (node.contains(event.relatedTarget)
          || node.dataset.pinned
          || node.matches(':hover')
          || tagGroupFilterActive(node)) return;
      closeTagGroup(node);
    }});
  }});
document.querySelectorAll('.tag-filter').forEach(function(input){{
  input.addEventListener('input', function(){{
    const picker = input.closest('.tag-picker');
    if (!picker) return;
    const q = input.value.trim().toLowerCase();
    picker.querySelectorAll('.tag-leaf').forEach(function(leaf){{
      const box = leaf.querySelector('input[type=checkbox]');
      const keep = (box && box.checked)
        || leaf.classList.contains('selected')
        || !leaf.dataset.tag;
      const search = leaf.dataset.search
        || (leaf.dataset.tag || '').toLowerCase();
      leaf.hidden = !!q && !keep && !search.includes(q);
    }});
    // Deepest groups first, so a parent can tell whether any
    // descendant leaf survived the filter.
    const nodes = Array.from(
      picker.querySelectorAll('.tag-group-node')).reverse();
    nodes.forEach(function(node){{
      const visible = Array.from(
        node.querySelectorAll('.tag-leaf')).some(
          function(leaf){{ return !leaf.hidden; }});
      node.hidden = !!q && !visible;
      const children = node.querySelector(
        ':scope > .tag-group-children');
      const shown = q ? visible
        : node.classList.contains('open');
      if (children) children.hidden = !shown;
      const toggle = node.querySelector(
        ':scope > .tag-group-toggle');
      if (toggle) {{
        toggle.setAttribute('aria-expanded',
          shown ? 'true' : 'false');
        const text = toggle.firstChild;
        if (text) text.textContent = (shown ? '▼' : '▶')
          + text.textContent.slice(1);
      }}
    }});
  }});
  input.addEventListener('keydown', function(event){{
    if (event.key === 'Enter') event.preventDefault();
  }});
}});
// Single-choice dropdowns and the pinned-group menus: the
// button opens the panel, choosing a leaf stores the value
// (or navigates, for the quick picker) and closes it.
function closeTagPanels(except){{
  document.querySelectorAll('.tag-tree-panel').forEach(
    function(panel){{
      if (panel !== except) panel.hidden = true;
    }});
  document.querySelectorAll(
    '.tag-tree-button, .top-group-toggle').forEach(
    function(button){{
      const holder = button.closest(
        '.tag-tree-picker, .top-group');
      const panel = holder
        ? holder.querySelector('.tag-tree-panel') : null;
      button.setAttribute('aria-expanded',
        panel && !panel.hidden ? 'true' : 'false');
    }});
}}
document.querySelectorAll(
  '.tag-tree-button, .top-group-toggle').forEach(
  function(button){{
    button.addEventListener('click', function(event){{
      event.stopPropagation();
      const holder = button.closest(
        '.tag-tree-picker, .top-group');
      const panel = holder
        ? holder.querySelector('.tag-tree-panel') : null;
      if (!panel) return;
      const opening = panel.hidden;
      closeTagPanels(opening ? panel : null);
      panel.hidden = !opening;
      button.setAttribute('aria-expanded',
        opening ? 'true' : 'false');
      if (opening) {{
        panel.style.left = '0px';
        const rect = panel.getBoundingClientRect();
        const overflow = rect.right
          - document.documentElement.clientWidth + 8;
        if (overflow > 0) {{
          panel.style.left = (-overflow) + 'px';
        }}
        const filter = panel.querySelector('.tag-filter');
        if (filter) filter.focus();
      }}
    }});
  }});
document.querySelectorAll(
  '.tag-tree-picker button.tag-leaf').forEach(function(leaf){{
    leaf.addEventListener('click', function(){{
      if (leaf.dataset.url) {{
        location.href = leaf.dataset.url;
        return;
      }}
      const picker = leaf.closest('.tag-tree-picker');
      const hidden = picker.querySelector(
        'input[type=hidden]');
      const button = picker.querySelector('.tag-tree-button');
      if (hidden) {{
        hidden.value = leaf.dataset.value || '';
        hidden.dispatchEvent(new Event('change',
          {{bubbles: true}}));
      }}
      if (button) {{
        const label = button.querySelector(
          '.tag-tree-button-label');
        if (label) label.textContent = leaf.dataset.label
          || button.dataset.placeholder || '';
      }}
      picker.querySelectorAll('button.tag-leaf').forEach(
        function(other){{
          other.classList.toggle('selected', other === leaf);
        }});
      closeTagPanels(null);
    }});
  }});
document.addEventListener('click', function(event){{
  if (!event.target.closest(
      '.tag-tree-picker, .top-group')) {{
    closeTagPanels(null);
  }}
}});
document.addEventListener('keydown', function(event){{
  if (event.key === 'Escape') closeTagPanels(null);
}});
// Multiple-choice tag dropdowns (AND/OR search): the
// button names the checked tags and groups, and the panel
// stays open while several are checked.
document.querySelectorAll('.tag-multi-picker').forEach(
  function(picker){{
    const button = picker.querySelector('.tag-tree-button');
    const label = button
      ? button.querySelector('.tag-tree-button-label') : null;
    if (!button || !label) return;
    picker.addEventListener('change', function(event){{
      if (!event.target.matches('input[type=checkbox]')) {{
        return;
      }}
      const names = Array.from(picker.querySelectorAll(
        'input[type=checkbox]:checked')).map(function(box){{
          const leaf = box.closest('.tag-leaf');
          return leaf ? (leaf.dataset.label || box.value)
                      : box.value;
        }});
      if (!names.length) {{
        label.textContent = button.dataset.placeholder || '';
      }} else {{
        label.textContent = names.slice(0, 2).join('、')
          + (names.length > 2
             ? ' 他' + (names.length - 2) + '件' : '');
      }}
    }});
  }});
// Memo display switch: plain text (the editing form)
// while unchecked, Markdown while checked.  Each memo
// switches on its own, in place, and the switch state is
// remembered per memo on the server, so the memo opens
// the same way next time.  An editable memo asks the
// server to render the current textarea content, so
// unsaved edits show too; the textarea itself is only
// hidden, never rewritten.  A memo without an identity
// yet (the new-tag memo form) carries its switch with
// the save instead.
document.querySelectorAll('.memo-markdown-toggle').forEach(
  function(toggle){{
    toggle.addEventListener('change', async function(){{
      const view = toggle.closest('.memo-view');
      if (!view) return;
      const plain = view.querySelector('.memo-plain-view');
      const rendered = view.querySelector(
        '.memo-markdown-view');
      if (!plain || !rendered) return;
      const checked = toggle.checked;
      const apply = function(target, state){{
        const targetPlain = target.querySelector(
          '.memo-plain-view');
        const targetRendered = target.querySelector(
          '.memo-markdown-view');
        const targetToggle = target.querySelector(
          '.memo-markdown-toggle');
        if (targetToggle) targetToggle.checked = state;
        if (targetPlain) targetPlain.hidden = state;
        if (targetRendered) targetRendered.hidden = !state;
      }};
      toggle.disabled = true;
      try {{
        if (checked) {{
          const textarea = plain.querySelector('textarea');
          if (textarea) {{
            const body = new URLSearchParams();
            body.set('csrf', view.dataset.csrf || '');
            body.set('memo', textarea.value);
            const response = await fetch(
              '/memo/markdown-preview',
              {{method: 'POST', body: body}});
            if (!response.ok) {{
              throw new Error(await response.text());
            }}
            rendered.innerHTML = await response.text();
          }}
        }}
        if (view.dataset.memoKind) {{
          const body = new URLSearchParams();
          body.set('csrf', view.dataset.csrf || '');
          body.set('kind', view.dataset.memoKind);
          body.set('key', view.dataset.memoKey || '');
          body.set('checked', checked ? '1' : '0');
          const response = await fetch(
            '/memo/markdown-state',
            {{method: 'POST', body: body}});
          if (!response.ok) {{
            throw new Error(await response.text());
          }}
        }}
      }} catch (e) {{
        apply(view, !checked);
        toggle.disabled = false;
        alert('マークダウン表示を切り替えられませんでした: '
          + e.message);
        return;
      }}
      toggle.disabled = false;
      apply(view, checked);
      // The same memo can appear twice on one page; keep
      // every copy in the remembered state.
      if (view.dataset.memoKind) {{
        document.querySelectorAll('.memo-view').forEach(
          function(other){{
            if (other !== view
                && other.dataset.memoKind
                   === view.dataset.memoKind
                && other.dataset.memoKey
                   === view.dataset.memoKey) {{
              apply(other, checked);
            }}
          }});
      }}
    }});
  }});
// Tag and tag group memo editors save in place wherever
// the memo is shown (list filter, detailed search, case
// page, tags page), so editing one never navigates away
// or drops unsaved edits around it.  The Markdown switch
// state is stored separately by the switch handler above
// and is left alone here.  Unsaved memo text warns
// before the page goes away, like the case memo does.
document.querySelectorAll(
  '.tag-memo-editor, .tag-group-memo-editor').forEach(
  function(editor){{
    const isGroup = editor.classList.contains(
      'tag-group-memo-editor');
    const textarea = editor.querySelector('textarea');
    const button = editor.querySelector(
      '.tag-memo-save, .tag-group-memo-save');
    const note = editor.querySelector(
      '.tag-memo-saved, .tag-group-memo-saved');
    if (!textarea || !button) return;
    textarea.dataset.savedValue = textarea.value;
    textarea.addEventListener('input', function(){{
      if (note) note.textContent = '';
    }});
    button.addEventListener('click', async function(){{
      button.disabled = true;
      try {{
        const body = new URLSearchParams();
        body.set('csrf', editor.dataset.csrf || '');
        if (isGroup) {{
          body.set('group_id', editor.dataset.groupId || '');
        }} else {{
          body.set('tag', editor.dataset.tag || '');
        }}
        body.set('memo', textarea.value);
        body.set('ajax', '1');
        const response = await fetch(
          isGroup ? '/tags/groups/memo' : '/tags/memo',
          {{method: 'POST', body: body}});
        const text = await response.text();
        if (!response.ok || response.redirected) {{
          throw new Error(text);
        }}
        textarea.dataset.savedValue = textarea.value;
        if (note) note.textContent = text;
        // The same memo can appear several times on one
        // page; keep every copy at the saved text.
        document.querySelectorAll(
          isGroup ? '.tag-group-memo-editor'
                  : '.tag-memo-editor').forEach(
          function(other){{
            const same = isGroup
              ? other.dataset.groupId
                  === editor.dataset.groupId
              : other.dataset.tag === editor.dataset.tag;
            if (other !== editor && same) {{
              const otherText =
                other.querySelector('textarea');
              if (otherText) {{
                otherText.value = textarea.value;
                otherText.dataset.savedValue =
                  textarea.value;
              }}
            }}
          }});
      }} catch (e) {{
        alert('メモを保存できませんでした: '
          + e.message);
      }}
      button.disabled = false;
    }});
  }});
window.addEventListener('beforeunload', function(event){{
  const unsaved = Array.from(
    document.querySelectorAll(
      '.tag-memo-editor textarea, '
      + '.tag-group-memo-editor textarea')).some(
    function(textarea){{
      return textarea.value
        !== textarea.dataset.savedValue;
    }});
  if (unsaved) {{
    event.preventDefault();
    event.returnValue = '';
  }}
}});
</script></body></html>"""

        def _content_length(self) -> int:
            raw = self.headers.get("Content-Length")
            if raw is None:
                return 0
            try:
                length = int(raw)
            except ValueError:
                raise ValueError(
                    f"Content-Length が不正です: {raw}")
            if length < 0 or length > 64 * 1024 * 1024:
                raise ValueError(
                    f"Content-Length が不正です: {raw}")
            return length

        def read_form_multi(self) -> dict[str, list[str]]:
            raw = self.rfile.read(
                self._content_length()).decode("utf-8", "replace")
            return urllib.parse.parse_qs(raw, keep_blank_values=True)

        def check_csrf(self, form: dict) -> bool:
            return secrets.compare_digest(form.get("csrf", ""), app.csrf)

        def client_ip(self) -> str:
            raw = self.client_address[0] if self.client_address else ""
            # A dual-stack socket reports IPv4 clients as
            # ::ffff:192.168.1.10; the allow-list holds the
            # plain IPv4 form the user registered.
            if raw.lower().startswith("::ffff:"):
                mapped = raw[7:]
                try:
                    if ipaddress.ip_address(mapped).version == 4:
                        return mapped
                except ValueError:
                    pass
            return raw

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
                if not (host_port.isascii() and host_port.isdigit()) or int(host_port) != port:
                    return False
            elif port != 80:
                return False
            if name == "localhost":
                return True
            try:
                address = ipaddress.ip_address(name)
            except ValueError:
                return False
            # An IP-literal Host cannot be a DNS-rebinding
            # name: the browser connected to that address.
            # Requiring the PC's own LAN address to also be
            # in the allow-list made registering one phone
            # IP useless (the URL host is the PC, not the
            # phone) and pushed users to widen the CIDR.
            # The client-IP check still decides who may open
            # the page; a public Host literal must be listed.
            return (address.is_loopback or address.is_private
                    or address.is_link_local
                    or store.is_ip_allowed(name))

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
            self._response_started = False
            try:
                self._do_get_inner()
            except (BrokenPipeError, ConnectionResetError):
                self.close_connection = True
            except Exception as exc:
                self.handle_unexpected(exc)

        def _do_get_inner(self):
            if not self.guard_access():
                return
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            raw_params = urllib.parse.parse_qs(
                parsed.query, keep_blank_values=True)
            params = {k: v[0] for k, v in raw_params.items()}
            # Tag search checkboxes submit repeated tag
            # fields; join them into the comma form every
            # link and the pager already carry.
            if len(raw_params.get("tag", [])) > 1:
                params["tag"] = ",".join(
                    value for value in raw_params["tag"]
                    if value)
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
            elif path == "/export/annotations":
                self.download_annotations()
            elif path in ("/api/scan-status", "/api/maintenance-status",
                          "/api/background-status", "/api/bulk-status"):
                if path == "/api/background-status":
                    state = store.background_status()
                elif path == "/api/bulk-status":
                    state = dict(app.bulk_state)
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
                "has_attachment": params.get("has_attachment") == "1",
                "only_new": params.get("only_new") == "1",
                "only_missing": params.get("only_missing") == "1",
                "joiner": params.get("joiner", "AND"),
                "regex": params.get("regex") == "1",
                "case_sensitive": params.get("case_sensitive") == "1",
            })
            # Several tags and whole groups may be checked;
            # they ride in the tag field as a comma list
            # (group:<id> for a group) and combine all/any,
            # optionally negated.
            (cond["tag_mode"], cond["tag_joiner"],
             tag_mode_select) = parse_tag_search_mode(
                 params.get("tag_mode"),
                 params.get("tag_joiner"))
            tag_selections = parse_tag_selections(cond["tag"])
            try:
                legacy_group = int(params.get("tag_group") or 0)
            except ValueError:
                legacy_group = 0
            if legacy_group:
                cond["tag_group"] = legacy_group
                value = f"{TAG_GROUP_VALUE_PREFIX}{legacy_group}"
                if value not in tag_selections:
                    tag_selections.append(value)
            searched = params.get("run") == "1"
            results_html = ""
            if searched:
                search_meta: dict = {}
                try:
                    rows = store.search_cases(cond, meta=search_meta)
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
                        f"{esc(case_title(r, title_mode)[0])}</a>"
                        + (f"<br><span class='case-label'>"
                           f"{esc(r['label'])}</span>"
                           if (r["label"] or "").strip() else "")
                        + "</td>"
                        f"<td>{esc(status_label(r['status'], store.status_labels()))}</td>"
                        f"<td>{fmt_num(r['match_count'])} 通一致 / "
                        f"全 {fmt_num(r['message_count'])} 通</td>"
                        f"<td class='date'>{break_date(format_date(r['last_message_at'] or ''))}</td></tr>"
                        for r in rows)
                    results_html += (
                        f"<p>{fmt_num(len(rows))} 件の案件が一致しました"
                        + ("(表示上限500件に達したため、新しい順に"
                           "500件だけを表示しています。実際はこれより"
                           "多く一致しています)"
                           if search_meta.get("truncated") else "")
                        + "</p>"
                        "<div class='table-wrap'><table>"
                        "<tr><th>案件</th><th>ステータス</th>"
                        "<th>一致</th><th>最新日時</th></tr>"
                        + trs + "</table></div>")
                elif not results_html:
                    results_html = "<p>一致する案件はありませんでした。</p>"
                reasons = search_meta.get("full_scan_reasons") or []
                if reasons and not search_meta.get("fts_narrowed"):
                    results_html += (
                        "<p class='small'>この検索は索引で絞り込めず、"
                        "メール全体を走査しました (理由: "
                        + esc("、".join(reasons))
                        + ")。3文字以上の語をANDで組み合わせると"
                        "索引で絞り込めます。</p>")

            def text_input(key, label):
                return (f"<label>{label} <input name='{key}' size='40' "
                        f"value=\"{esc(params.get(key, ''))}\"></label> "
                        + cond_match_select_html(params, key) + " "
                        + cond_terms_joiner_select_html(params, key))

            def check(key, label):
                mark = " checked" if params.get(key) == "1" else ""
                return (f"<label><input type='checkbox' name='{key}' "
                        f"value='1'{mark}> {label}</label>")

            tag_select = tag_multi_select_html(
                store.tags_by_use(), store.list_tag_groups(),
                store.tag_group_members(), name="tag",
                selected=tag_selections,
                placeholder="タグ問わず")
            tag_mode_options = tag_search_mode_options_html(
                tag_mode_select)
            # Filtering by tags shows their memos, as on the
            # top page; an absence filter shows none.
            tag_memo_html = (
                tag_memo_cards_html(store, tag_selections,
                                    app.csrf)
                if cond["tag_mode"] == "has" else "")
            status_options = status_options_html(
                store.status_labels(), cond["status"],
                blank_label="すべてのステータス")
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
<div style="margin:1em 0"><label>日付 <input type="date" name="date_from" value="{esc(cond['date_from'])}">
 〜 <input type="date" name="date_to" value="{esc(cond['date_to'])}"></label>
 <label>ステータス <select name="status">{status_options}</select></label>
 <span>タグ {tag_select}</span>
 <select name="tag_mode" title="タグの有無">{tag_mode_options}</select></div>
<p>{check('has_attachment', '添付ありのみ')} {check('only_new', '新着ありのみ')}
 {check('only_missing', '原本なしのみ')}</p>
<p><label>条件の組み合わせ <select name="joiner">{joiner_options}</select></label>
 {check('regex', '正規表現を使う')} {check('case_sensitive', '大文字小文字を区別')}</p>
<p><button type="submit">検索</button>
 <a href="/search">条件をクリア</a> <a href="/">案件一覧へ戻る</a></p>
</form>
<p class="small">正規表現は Python 形式です。例: 件名に「請求|見積」、差出人に「@example\\.com$」。
日付・ステータス・タグ・チェック項目は、組み合わせ設定にかかわらず常に AND です。
タグは複数選んで「全て付いている」「どれか付いている」で検索でき、
グループ全体も一つの選択として組み合わせられます。
「どれも付いていない」は選んだタグやグループのタグが一つも付いていない案件、
「全ては付いていない」は全ては付いていない案件だけを検索できます。
各条件ごとに部分一致か完全一致かを選べます。各項目にスペース区切りで
複数語を指定でき、項目ごとに全て一致かどれか一致かを選べます。
スペースを含む語は二重引用符で囲んでください。正規表現を使う場合は、
全体が一つのパターンになり、完全一致・部分一致や複数語の指定より
正規表現が優先されます。各項目では「含まれない」も選べます。
判定は1通のメールの中で行います。たとえば件名に請求を含み、
本文に見積を含まないメール、という指定ができます。
日付はこのPCの暦日で判定します。添付ファイル名はファイル名だけが対象で、
種類や大きさには一致しません。フォルダ名は現在原本がある保存場所が対象で、
移動して原本がなくなった場所には一致しません。</p>
{tag_memo_html}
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
                    validate_regex_pattern(query)
                except ValueError as exc:
                    search_error = str(exc)
            status = params.get("status", "")
            try:
                source_id = int(params.get("source") or 0)
            except ValueError:
                source_id = 0
            folder = params.get("folder", "")
            only_new = params.get("new") == "1"
            only_missing = params.get("missing") == "1"
            # Several tags and whole groups may be checked;
            # they ride in the tag field as a comma list
            # (group:<id> for a group).  A pinned group chip
            # still names its group directly as tag_group.
            tag_selections = parse_tag_selections(
                params.get("tag", ""))
            try:
                legacy_group = int(params.get("tag_group") or 0)
            except ValueError:
                legacy_group = 0
            if legacy_group:
                value = f"{TAG_GROUP_VALUE_PREFIX}{legacy_group}"
                if value not in tag_selections:
                    tag_selections.append(value)
            tag_filter = ",".join(tag_selections)
            (tag_mode, tag_joiner,
             tag_mode_select) = parse_tag_search_mode(
                 params.get("tag_mode"),
                 params.get("tag_joiner"))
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
            search_truncated = False
            try:
                if search_error:
                    total = 0
                else:
                    count_info = store.count_cases_info(
                        query, status, source_id, folder, only_new,
                        only_missing, query_field, query_regex,
                        date_from, date_to, tag_filter, tag_mode,
                        0, tag_joiner)
                    total = count_info["count"]
                    search_truncated = count_info["truncated"]
            except ValueError as exc:
                # A regex that hit its time limit mid-count: show
                # the reason instead of dropping the request.
                search_error = str(exc)
                total = 0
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
            try:
                if search_error:
                    cases = []
                else:
                    list_info = store.list_cases_info(
                        query, status, source_id, folder, only_new,
                        only_missing, limit=page_size,
                        offset=(page_no - 1) * page_size,
                        sort=sort, query_field=query_field,
                        query_regex=query_regex, date_from=date_from,
                        date_to=date_to, tag=tag_filter,
                        tag_mode=tag_mode, tag_joiner=tag_joiner)
                    cases = list_info["rows"]
                    search_truncated = (search_truncated
                                        or list_info["truncated"])
            except ValueError as exc:
                search_error = str(exc)
                cases = []
            list_seconds = time.monotonic() - list_started
            html_started = time.monotonic()
            sources = store.list_sources()
            status_labels = store.status_labels()
            today = datetime.now().strftime("%Y-%m-%d")

            def cell(case, key):
                if key == "status":
                    status_index = (STATUSES.index(case["status"])
                                    if case["status"] in STATUSES else 0)
                    options = status_options_html(
                        status_labels, case["status"])
                    select = (
                        f"<select name='row_status_{case['id']}' "
                        f"aria-label='ステータス' "
                        f"autocomplete='off' data-status='{esc(case['status'])}' "
                        f"data-prev='{esc(case['status'])}' "
                        f"class='row-status status-{status_index}' "
                        f"onfocus=\"this.dataset.prev=this.value\" "
                        f"onchange=\"updateRowStatus(this, {case['id']})\""
                        f">{options}</select>")
                    # The badge slot is always rendered, hidden
                    # when there is no new flag: removing the
                    # last badge used to shrink the status
                    # column and shift the whole table.
                    if case["new_flag"]:
                        select += (
                            f" <button type='button' class='badge new' "
                            f"title='クリックで新着表示を消す' "
                            f"onclick=\"clearNewBadge(this, {case['id']})\""
                            f">新着</button>")
                    else:
                        select += (
                            " <span class='badge new new-slot' "
                            "aria-hidden='true'>新着</span>")
                    return select
                if key == "priority":
                    shown_priority = display_priority(case["priority"])
                    options = "".join(
                        f"<option value='{esc(pr)}'"
                        f"{' selected' if pr == shown_priority else ''}>"
                        f"{esc(pr)}</option>" for pr in PRIORITIES)
                    return (
                        f"<select name='row_priority_{case['id']}' "
                        f"aria-label='優先度' "
                        f"autocomplete='off' data-value='{esc(shown_priority)}' "
                        f"data-prev='{esc(shown_priority)}' "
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
                        f"<button type='button' class='due-view{overdue}' "
                        f"aria-label='期限を変更' "
                        f"title='クリックで期限を変更' "
                        f"onclick=\"editDue(this)\">{text or '&nbsp;'}</button>"
                        f"<span class='due-edit' hidden>"
                        f"<input type='date' name='row_due_{case['id']}' "
                        f"aria-label='期限' "
                        f"autocomplete='off' data-value='{esc(due)}' "
                        f"data-prev='{esc(due)}' "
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
                    return (f"<span class='snippet' tabindex='0'{tip}>"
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
                # The whole row carries the status color, the
                # way a completed row was gray across; the
                # select keeps the same color.
                row_status_index = (
                    STATUSES.index(case["status"])
                    if case["status"] in STATUSES else 0)
                row_class = (
                    f" class='status-row-{row_status_index}"
                    + (" done" if case["status"] == "完了"
                       else "") + "'")
                shown_title, title_tip = case_title(case, title_mode)
                case_tags = parse_tags(case["tags"])
                tag_badges = " ".join(
                    f"<a class='badge' href='/?tag={urllib.parse.quote(t)}'>"
                    f"{esc(t)}</a>" for t in case_tags)
                tags_json = esc(json.dumps(case_tags, ensure_ascii=False))
                case_label = (case["label"] or "").strip() \
                    if "label" in case.keys() else ""
                label_html = (
                    f"<br><span class='case-label'>"
                    f"{esc(case_label)}</span>"
                    if case_label else "")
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
                    + "</span>" + label_html
                    + "<button type='button' class='sub tag-edit-btn' "
                      "aria-label='タグを編集'>タグ編集</button>"
                    + f"</td>{tds}</tr>")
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
                q.pop("msg", None)
                href = "/?" + urllib.parse.urlencode(q)
                return (f"<th class='date col-last_date'><a href='{href}' "
                        f"title='クリックで並び替え'>"
                        f"{LIST_COLUMNS[key]}{arrow}</a></th>")

            header_cells = "".join(header_cell(key) for key in columns)
            colspan = 2 + len(columns)
            status_options = status_options_html(
                status_labels, status, blank_label="ステータス問わず")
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
            bulk_status_options = status_options_html(status_labels)
            tags_started = time.monotonic()
            tags_by_use = store.tags_by_use()
            all_tags = [t for t, _count in tags_by_use]
            tag_groups = store.list_tag_groups()
            tag_group_members = store.tag_group_members()
            tags_seconds = time.monotonic() - tags_started
            # The quick picker beside the pinned tags is
            # single-choice; it only shows a selection when
            # the filter is exactly one tag or group.
            selected_tag_value = (
                tag_selections[0]
                if len(tag_selections) == 1 else "")
            tag_filter_select = tag_multi_select_html(
                tags_by_use, tag_groups, tag_group_members,
                name="tag", selected=tag_selections,
                placeholder="タグ問わず")
            tag_mode_options = tag_search_mode_options_html(
                tag_mode_select)
            bulk_tag_select = tag_select_html(
                tags_by_use, tag_groups, tag_group_members,
                name="bulk_tag", selected="",
                placeholder="既存タグから選択")
            # One shared tag menu for every row; the known tags
            # (with case counts, most used first) ride along once
            # instead of as checkboxes in each row.
            all_tags_json = json.dumps(
                [{"name": t, "count": count,
                  "group": tag_group_members.get(t, 0)}
                 for t, count in tags_by_use],
                ensure_ascii=False).replace("</", "<\\/")
            tag_groups_json = json.dumps(
                tag_groups, ensure_ascii=False).replace(
                    "</", "<\\/")
            search_defaults_json = json.dumps(
                {"date_from": default_from,
                 "date_to": today_date.isoformat()},
                ensure_ascii=False)
            current_status_options = (
                "<option value=''>現在のステータス問わず</option>"
                + "".join(
                    f"<option value='{esc(s)}'>現在「"
                    f"{esc(status_label(s, status_labels))}」のみ</option>"
                    for s in STATUSES))

            def page_url(n):
                q = {k: v for k, v in params.items()
                     if k not in ("page", "msg")}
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
                for k, v in params.items()
                if k not in ("page", "msg"))
            pager_parts.append(
                f"<form method='get' action='/' class='inline'>{hidden}"
                f"<input name='page' type='number' min='1' max='{pages}' "
                f"size='5' placeholder='ページ'> "
                f"<button type='submit' class='sub'>移動</button></form>")
            pager = " &nbsp; ".join(pager_parts)
            scan_message = app.take_finished_message("scan_state")
            scan_note = (
                f"<div class='card' id='scan-note'"
                f"{'' if scan_message else ' style=display:none'}>"
                f"<span id='scan-note-text'>{esc(scan_message)}</span>"
                f"<div id='scan-bar-wrap' style='display:none;"
                f"background:#e8edf5;border-radius:6px;height:12px;"
                f"margin-top:8px'><div id='scan-bar' style='height:12px;"
                f"border-radius:6px;background:var(--accent);width:0%'>"
                f"</div></div></div>")
            truncated_note = ""
            if search_truncated:
                truncated_note = (
                    "<div class='card'>検索語に一致するメールが"
                    f"{fmt_num(TOP_SEARCH_LIMIT)}通を超えたため、"
                    "絞り込み後の新しい順に"
                    f"{fmt_num(TOP_SEARCH_LIMIT)}通分だけを対象に"
                    "件数と一覧を表示しています。古い一致は含まれて"
                    "いません。検索語を増やすか、日付・ステータス"
                    "などで絞り込んでください。</div>")
            field_options = "".join(
                f"<option value='{k}'{' selected' if k == query_field else ''}>"
                f"{label}</option>" for k, label in SEARCH_FIELDS.items())
            accent = valid_accent(store.get_setting("accent_color", DEFAULT_ACCENT))
            accent_options = "".join(
                f"<option value='{v}'{' selected' if v == accent else ''}>"
                f"{label} {v}</option>" for v, label in ACCENT_PRESETS.items())
            status_colors = status_colors_from_setting(
                store.get_setting("status_colors", ""))
            status_color_inputs = "<br>".join(
                f"<label>{esc(status_label(status, status_labels))} "
                f"<input type='color' name='status_color_{index}' "
                f"value='{esc(status_colors[status])}'></label> "
                f"<input name='status_color_text_{index}' size='18' "
                f"placeholder='色名や #rrggbb で直接指定' "
                f"aria-label='{esc(status_label(status, status_labels))}の背景色を直接指定'>"
                for index, status in enumerate(STATUSES))
            status_label_inputs = " ".join(
                f"<label>{esc(status)} "
                f"<input name='status_label_{index}' size='12' "
                f"maxlength='{STATUS_LABEL_MAX_LENGTH}' "
                f"value=\"{esc(status_labels[status])}\" "
                f"placeholder='{esc(status)}'></label>"
                for index, status in enumerate(STATUSES))
            msg = search_error or params.get("msg", "")
            msg_note = f"<div class='card'>{esc(msg)}</div>" if msg else ""
            top_tags = parse_tags(store.get_setting("top_tags", ""))
            # Quick tag picker beside the pinned tags: choosing a
            # tag (or a whole group) filters the list at once,
            # keeping the other conditions.  The search form's
            # tag picker and its has / has-not mode stay the
            # detailed control; this picker only ever sets the
            # has mode, and a has-not filter shows as its own
            # label so picking the same tag switches back to has.
            def tag_pick_url(value):
                q = {k: v for k, v in params.items()
                     if k not in ("page", "tag", "tag_group",
                                  "tag_mode", "tag_joiner",
                                  "msg")}
                group_id = parse_tag_group_value(value)
                if group_id:
                    q["tag_group"] = str(group_id)
                elif value:
                    q["tag"] = value
                return "/?" + urllib.parse.urlencode(q) if q else "/"

            pick_urls = {"": tag_pick_url("")}
            for t, _count in tags_by_use:
                pick_urls[t] = tag_pick_url(t)
            for group in tag_groups:
                value = f"{TAG_GROUP_VALUE_PREFIX}{group['id']}"
                pick_urls[value] = tag_pick_url(value)
            for selection in tag_selections:
                if selection not in pick_urls:
                    pick_urls[selection] = tag_pick_url(selection)
            # Tag name only; counting cases per top tag on every
            # list page was one more aggregate scan to keep fresh.
            top_tag_chips = "".join(
                f"<a class='badge top-tag"
                f"{' active' if tag_selections == [tag] and tag_mode == 'has' else ''}' "
                f"href='/?tag={urllib.parse.quote(tag)}'>"
                f"{esc(tag)}</a> "
                for tag in top_tags)
            # Pinned groups: the name filters by every tag in
            # the group and below it; the small caret beside
            # it opens the group's tags to pick just one tag
            # or a subgroup.  The menu therefore needs no
            # whole-root-group entry of its own.
            pinned_group_ids = []
            for part in store.get_setting(
                    "top_tag_groups", "").split(","):
                part = part.strip()
                if part.isascii() and part.isdigit() \
                        and int(part) not in pinned_group_ids:
                    pinned_group_ids.append(int(part))
            groups_by_id = {g["id"]: g for g in tag_groups}
            top_group_chips = ""
            for group_id in pinned_group_ids:
                group = groups_by_id.get(group_id)
                if group is None:
                    continue
                value = f"{TAG_GROUP_VALUE_PREFIX}{group_id}"
                active = (tag_selections == [value]
                          and tag_mode == "has")
                tree = _tag_tree_html(
                    tags_by_use, tag_groups, tag_group_members,
                    "links", selected=selected_tag_value,
                    allow_group=True, urls=pick_urls,
                    root_group_id=group_id)
                top_group_chips += (
                    f"<span class='top-group tag-picker"
                    f"{' active' if active else ''}'>"
                    f"<a class='badge top-tag"
                    f"{' active' if active else ''}' "
                    f"href='{esc(tag_pick_url(value))}' "
                    f"title='このグループのタグが付いている案件を"
                    f"すべて表示'>{esc(group['name'])}</a>"
                    f"<button type='button' "
                    f"class='top-group-toggle"
                    f"{' active' if active else ''}' "
                    f"aria-haspopup='true' aria-expanded='false' "
                    f"title='{esc(group['name'])}グループ内の"
                    f"タグから選ぶ' "
                    f"aria-label='{esc(group['name'])}グループ内の"
                    f"タグから選ぶ'>"
                    f"<span class='top-group-caret' "
                    f"aria-hidden='true'>▾</span></button>"
                    f"<span class='tag-tree-panel' hidden>"
                    f"<input type='search' class='tag-filter' "
                    f"placeholder='タグを絞り込み' "
                    f"aria-label='タグ候補を絞り込み' "
                    f"autocomplete='off'>"
                    f"<span class='tag-tree'>{tree}</span>"
                    f"</span></span> ")
            pick_button_label = ""
            if tag_selections and tag_mode == "not":
                shown_names = "、".join(
                    tag_selection_label(value, tag_groups)
                    for value in tag_selections)
                pick_button_label = (
                    f"「{shown_names}」"
                    + ("が付いていない"
                       if len(tag_selections) == 1
                       else "がどれも付いていない"
                       if tag_joiner == "OR"
                       else "が全ては付いていない"))
            elif len(tag_selections) > 1:
                pick_button_label = (
                    "複数タグで絞り込み中 ("
                    + ("全て" if tag_joiner == "AND" else "どれか")
                    + ")")
            tag_pick_html = ""
            if tags_by_use or tag_groups:
                tag_pick_html = (
                    "<span class='small'>タグで表示 "
                    + tag_select_html(
                        tags_by_use, tag_groups,
                        tag_group_members, name="",
                        selected=(selected_tag_value
                                  if tag_mode == "has" else ""),
                        placeholder="タグを選んで表示",
                        allow_group=True, urls=pick_urls,
                        button_label=pick_button_label,
                        aria_label="タグを選んで表示")
                    + "</span>")
            tag_filter_note = ""
            if tag_selections:
                # Each selection is one condition (a group
                # holds when any of its tags is attached);
                # the combination phrase then says how the
                # conditions combine, so a group under AND
                # never reads as "all tags in the group".
                predicates = "、".join(
                    "グループ「"
                    + tag_selection_label(value, tag_groups)
                    + "」のタグのどれかが付いている"
                    if parse_tag_group_value(value)
                    else "「" + value + "」が付いている"
                    for value in tag_selections)
                combination = {
                    "has_and": "その全てに当てはまる",
                    "has_or": "そのどれかに当てはまる",
                    "not_or": "そのどれにも当てはまらない",
                    "not_and": "その全てには当てはまらない",
                }[tag_mode_select]
                if len(tag_selections) == 1:
                    value = tag_selections[0]
                    if parse_tag_group_value(value):
                        single = (
                            "グループ「"
                            + tag_selection_label(
                                value, tag_groups)
                            + "」のタグ"
                            + ("のどれかが付いている"
                               if tag_mode == "has"
                               else "がどれも付いていない"))
                    else:
                        single = (
                            "「" + value + "」が"
                            + ("付いている"
                               if tag_mode == "has"
                               else "付いていない"))
                    note_text = single + "案件を表示中"
                else:
                    note_text = (
                        predicates + " — " + combination
                        + "案件を表示中")
                tag_filter_note = (
                    f" <span class='small'>タグ絞り込み: "
                    f"{esc(note_text)} "
                    f"<a href='{esc(tag_pick_url(''))}'>"
                    f"タグ絞り込みを解除</a></span>")
            top_tags_html = (
                f"<div style='margin:8px 0'>{top_tag_chips}"
                f"{top_group_chips}"
                f"{tag_pick_html}{tag_filter_note}</div>"
                if top_tag_chips or top_group_chips
                or tag_pick_html else "")
            # Filtering by tags shows their memos above the
            # list, where they are most useful.  An absence
            # filter shows none.
            if tag_selections and tag_mode == "has":
                top_tags_html += tag_memo_cards_html(
                    store, tag_selections, app.csrf)
            content = f"""
{msg_note}{scan_note}{self.bulk_note_html()}{truncated_note}
<div class="fold-cards">
<details class="card fold-card"{' open' if search_always or query or status or tag_selections or source_id or folder or only_new or only_missing else ''}><summary>検索</summary>
<form class="filters" method="get" action="/" id="search-form">
 <select name="qfield">{field_options}</select>
 <input name="q" value="{esc(query)}" placeholder="検索語 (-語で除外)" size="32">
 <label><input type="checkbox" name="qregex" value="1"{' checked' if query_regex else ''}> 正規表現</label>
 <label>日付 <input type="date" name="date_from" value="{esc(date_from)}"> 以降 〜 <input type="date" name="date_to" value="{esc(date_to)}"> 以前</label>
 <span class="small">日付は片方だけの指定でも構いません。両方空欄なら日付で絞り込みません</span>
 <select name="status">{status_options}</select>
 {tag_filter_select}
 <select name="tag_mode" title="タグの有無">{tag_mode_options}</select>
 <select name="source">{source_options}</select>
 <input name="folder" value="{esc(folder)}" placeholder="フォルダ名" size="16">
 <label><input type="checkbox" name="new" value="1"{' checked' if only_new else ''}> 新着あり</label>
 <label><input type="checkbox" name="missing" value="1"{' checked' if only_missing else ''}> 原本なし</label>
 <input type="hidden" name="sort" value="{esc(sort)}">
 <button type="submit">検索</button>
 <button type="button" class="sub" onclick="clearSearchConditions(this.form)">条件をクリア</button>
 <span class="small" id="search-cleared-note" hidden>条件を初期値に戻しました。検索ボタンで検索します。</span>
 <a href="/search">詳細検索</a>
 <label style="margin-left:auto">表示件数 <select name="page_size">{size_options}</select></label>
</form></details>
<details class="card fold-card"><summary>表示設定</summary>
<div class="settings-section">
<h4>表示する列</h4>
<form method="post" action="/settings/columns">
 <input type="hidden" name="csrf" value="{app.csrf}">
 {column_checks}
 <button type="submit" class="sub">列を保存</button>
</form>
</div>
<hr class="settings-sep">
<div class="settings-section">
<h4>案件名と検索</h4>
<form method="post" action="/settings/display">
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
</div>
<hr class="settings-sep">
<div class="settings-section">
<h4>アクセントカラー</h4>
<form method="post" action="/settings/accent">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>色 <select name="preset" onchange="this.form.picker.value=this.value">{accent_options}</select></label>
 <input type="color" name="picker" value="{esc(accent if accent.startswith('#') else DEFAULT_ACCENT)}">
 <input name="custom" placeholder="色名や #rrggbb で直接指定" size="26">
 <button type="submit" class="sub">色を保存</button>
 <span class="small">直接指定が空なら、色ピッカーか一覧の選択を使います。色名は red、teal などの英語名です。</span>
</form>
</div>
<hr class="settings-sep">
<div class="settings-section">
<h4>ステータスの背景色</h4>
<form method="post" action="/settings/status-colors">
 <input type="hidden" name="csrf" value="{app.csrf}">
 {status_color_inputs}
 <button type="submit" class="sub">背景色を保存</button>
 <label><input type="checkbox" name="reset_status_colors" value="1"> 既定に戻す</label>
 <span class="small">一覧では行全体の背景色になります。直接指定が空なら色ピッカーの色を使います。直接指定は red、teal などの英語の色名、#rrggbb、#rgb、rgb(255, 0, 0) の形が使えます。既定は対応中が薄い水色、別対応中が薄い緑色、保留が薄い黄色です。文字色は背景に合わせて自動で選ばれます。</span>
</form>
</div>
<hr class="settings-sep">
<div class="settings-section">
<h4>ステータスの表示名</h4>
<form method="post" action="/settings/status-labels">
 <input type="hidden" name="csrf" value="{app.csrf}">
 {status_label_inputs}
 <button type="submit" class="sub">表示名を保存</button>
 <label><input type="checkbox" name="reset_status_labels" value="1"> 既定に戻す</label>
 <span class="small">左が既定の名前、入力欄が画面に出る名前です。空欄にすると既定の名前に戻ります。同じ名前は二つ使えません。並び順や背景色は変わりません。</span>
</form>
</div>
</details>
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
<div class="card" id="list-stale-note" hidden>
 <span>表示を更新しました。並び順・件数・絞り込み結果は再読み込みで最新になります。</span>
 <button type="button" class="sub" onclick="reloadKeepingScroll()">再読み込み</button>
</div>
<p style="margin:6px 0">{pager}</p>
<form method="post" action="/cases/bulk-status">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <details class="card checked-ops">
  <summary>チェックした案件への操作</summary>
  <div class="filters" style="margin-top:8px">
   <span>ステータス:</span>
   <select name="status">{bulk_status_options}</select>
   <button type="submit" class="sub"
    onclick="return confirm('チェックした案件のステータスを変更しますか?')">変更する</button>
   <span style="margin-left:16px">統合:</span>
   <button type="submit" class="sub" formaction="/cases/merge"
    onclick="return confirm('チェックした案件を1つにまとめます。いちばん古いメールのある案件が残り、タグは合算、メモは連結され、ラベルは重ならないものが並びます。後から案件画面で分けることはできますが、統合の取り消しにはなりません。分けた先にもメモ全体と新着マークがコピーされ、統合前のメモの分かれ方やステータス・期限の元の値は戻りません。よろしいですか?')">1つにまとめる</button>
  </div>
  <div class="filters">
   <span>タグ:</span>
   {bulk_tag_select}
   <input name="bulk_tags_new" placeholder="新しいタグ (カンマ区切りで複数可)" size="30">
   <button type="submit" class="sub" formaction="/cases/bulk-tags"
    name="tag_action" value="add">付ける</button>
   <button type="submit" class="sub" formaction="/cases/bulk-tags"
    name="tag_action" value="remove"
    onclick="return confirm('チェックした案件から指定したタグを外しますか?')">外す</button>
   <span class="small">自動タグ付けの条件は<a href="/tags">タグ画面</a>で設定できます。</span>
  </div>
 </details>
{top_tags_html}
<div class="table-wrap"><table class="cases"><tr><th><input type="checkbox" aria-label="このページの案件をすべて選択" onclick="document.querySelectorAll('input[name=case_id]').forEach(c=>c.checked=this.checked)"></th><th class="col-title">案件</th>{header_cells}</tr>
{''.join(rows) if rows else f'<tr><td colspan="{colspan}">案件がありません。メールソースを追加してスキャンしてください。</td></tr>'}
</table></div>
</form>
<div id="tag-menu" class="tag-menu" hidden>
 <div class="small" style="margin-bottom:6px">タグを付ける (チェックで保存、グループは開いて選択)</div>
 <input type="search" class="tag-menu-filter" placeholder="タグを絞り込み" aria-label="タグ候補を絞り込み" autocomplete="off">
 <div class="tag-menu-list"></div>
 <div class="tag-menu-new">
  <input type="text" class="tag-menu-input" placeholder="新しいタグ" autocomplete="off">
  <button type="button" class="sub tag-menu-add">追加</button>
 </div>
</div>
<p>{pager}</p>
<div class="card"><h3 style="margin-top:0">期間で一括操作: ステータス変更 / 新着マーク削除</h3>
<p class="small">期間内の案件に対して、次の二つのどちらかを実行できます。まず対象件数を確認します。</p>
<form method="post" action="/cases/bulk-by-period/preview">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>最新メール日 <input type="date" name="date_from"> 以降</label>
 <label><input type="date" name="date_to"> 以前</label>
 <select name="current_status">{current_status_options}</select>
 <div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:10px">
  <div class="card" style="flex:1 1 300px;margin-bottom:0">
   <strong>ステータスを一括変更</strong>
   <p class="small">対象のステータスを
   <select name="status">{bulk_status_options}</select>
   に変えます。新着マークも消えます。</p>
  </div>
  <div class="card" style="flex:1 1 300px;margin-bottom:0">
   <strong>新着マークを一括削除</strong>
   <p class="small">ステータスは変わらず、新着マークだけが消えます。</p>
  </div>
 </div>
 <p style="margin:10px 0 0"><button type="submit" class="sub">対象件数を確認</button></p>
 <p class="small">最新メール日が期間内の案件が対象です。期間内にメールがあっても、最新メールが期間外の案件は対象になりません。日付は片方だけの指定でも構いません。両方空欄ならすべての案件が対象です。</p>
</form></div>
<script>
// In-place edits update only the row and show a note that
// the header counts, sort order, and filter result catch up
// on reload; reloading after every edit made the list feel
// stuck.  The scroll position rides along on that reload so
// the row being edited stays in view.
const savedScroll = sessionStorage.getItem('mcm-scroll');
if (savedScroll !== null) {{
  sessionStorage.removeItem('mcm-scroll');
  window.scrollTo(0, parseInt(savedScroll, 10) || 0);
}}
function reloadKeepingScroll(){{
  sessionStorage.setItem('mcm-scroll', String(window.scrollY));
  location.reload();
}}
function markListStale(){{
  const note = document.getElementById('list-stale-note');
  if (note) note.hidden = false;
}}
// Clear returns the search form to its initial values only;
// nothing is searched until the search button is pressed.
// The page size is a saved display setting and stays.
const searchDefaults = {search_defaults_json};
function clearSearchConditions(form){{
  form.elements.qfield.value = 'all';
  form.elements.q.value = '';
  form.elements.qregex.checked = false;
  form.elements.date_from.value = searchDefaults.date_from;
  form.elements.date_to.value = searchDefaults.date_to;
  form.elements.status.value = '';
  form.querySelectorAll(
    'input[type=checkbox][name=tag]').forEach(
    function(box){{ box.checked = false; }});
  form.elements.tag_mode.value = 'has_and';
  form.elements.source.value = '0';
  form.elements.folder.value = '';
  form.elements.new.checked = false;
  form.elements.missing.checked = false;
  form.elements.sort.value = '';
  form.querySelectorAll('.tag-filter').forEach(function(input){{
    input.value = '';
    input.dispatchEvent(new Event('input'));
  }});
  form.querySelectorAll('.tag-tree-button').forEach(
    function(button){{
      const label = button.querySelector(
        '.tag-tree-button-label');
      if (label) label.textContent =
        button.dataset.placeholder || '';
    }});
  form.querySelectorAll('button.tag-leaf').forEach(
    function(leaf){{
      leaf.classList.toggle('selected', !leaf.dataset.value);
    }});
  const note = document.getElementById('search-cleared-note');
  if (note) note.hidden = false;
}}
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
// The body-excerpt popup is 480px wide from the snippet's
// left edge, so near the right or bottom edge of the screen
// it was cut off.  Flip it to grow leftward / upward when
// it would not fit; the size estimate matches the CSS.
// Showing and hiding both wait half a second, so passing
// the pointer over a row does not flash the popup and a
// brief slip off the snippet does not drop it either.
document.querySelectorAll('.snippet[data-tip]').forEach(
  function(snippet){{
    let showTimer = null;
    let hideTimer = null;
    function place(){{
      const rect = snippet.getBoundingClientRect();
      const width = Math.min(
        480, document.documentElement.clientWidth - 24);
      snippet.classList.toggle('tip-flip-x',
        rect.left + width > window.innerWidth - 8
        && rect.right - width >= 8);
      snippet.classList.toggle('tip-flip-y',
        rect.bottom + 320 > window.innerHeight
        && rect.top > 320);
    }}
    function scheduleShow(){{
      if (hideTimer !== null) {{
        clearTimeout(hideTimer);
        hideTimer = null;
      }}
      if (snippet.classList.contains('tip-visible')
          || showTimer !== null) return;
      showTimer = setTimeout(function(){{
        showTimer = null;
        place();
        snippet.classList.add('tip-visible');
      }}, 500);
    }}
    function scheduleHide(){{
      if (showTimer !== null) {{
        clearTimeout(showTimer);
        showTimer = null;
      }}
      if (!snippet.classList.contains('tip-visible')
          || hideTimer !== null) return;
      hideTimer = setTimeout(function(){{
        hideTimer = null;
        snippet.classList.remove('tip-visible');
      }}, 500);
    }}
    snippet.addEventListener('mouseenter', scheduleShow);
    snippet.addEventListener('mouseleave', scheduleHide);
    snippet.addEventListener('focus', scheduleShow);
    snippet.addEventListener('blur', scheduleHide);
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
  body.set('expected', previous);
  field.disabled = true;
  try {{
    const response = await fetch('/cases/' + caseId + '/' + kind,
      {{method: 'POST', body: body}});
    if (response.status === 409) {{
      alert(await response.text());
      reloadKeepingScroll();
      return;
    }}
    if (!response.ok) throw new Error(await response.text());
    field.dataset.value = field.value;
    field.dataset.prev = field.value;
    field.disabled = false;
    if (kind === 'due') renderDue(field);
    markListStale();
  }} catch (e) {{
    field.value = previous;
    field.disabled = false;
    if (kind === 'due') renderDue(field);
    alert('変更に失敗しました: ' + e.message);
  }}
}}
async function updateRowStatus(select, caseId){{
  const previous = select.dataset.prev || select.value;
  const body = new URLSearchParams();
  body.set('csrf', select.form.querySelector('input[name=csrf]').value);
  body.set('value', select.value);
  body.set('expected', previous);
  select.disabled = true;
  try {{
    const response = await fetch('/cases/' + caseId + '/status',
      {{method: 'POST', body: body}});
    if (response.status === 409) {{
      alert(await response.text());
      reloadKeepingScroll();
      return;
    }}
    if (!response.ok) throw new Error(await response.text());
    select.dataset.status = select.value;
    select.dataset.prev = select.value;
    select.className = 'row-status status-' + select.selectedIndex;
    select.disabled = false;
    const row = select.closest('tr');
    if (row) {{
      row.className = 'status-row-' + select.selectedIndex +
        (select.value === '完了' ? ' done' : '');
      // A status change also clears the new-arrival flag.
      // Keep the hidden slot so the column does not shrink.
      const badge = row.querySelector('button.badge.new');
      if (badge) hideNewBadge(badge);
      const dueInput = row.querySelector('input.row-due');
      if (dueInput) {{
        dueInput.dataset.done =
          select.value === '完了' ? '1' : '';
        renderDue(dueInput);
      }}
    }}
    markListStale();
  }} catch (e) {{
    select.value = previous;
    select.disabled = false;
    alert('ステータスの変更に失敗しました: ' + e.message);
  }}
}}
function hideNewBadge(button){{
  const slot = document.createElement('span');
  slot.className = 'badge new new-slot';
  slot.setAttribute('aria-hidden', 'true');
  slot.textContent = '新着';
  button.replaceWith(slot);
}}
async function clearNewBadge(button, caseId){{
  const body = new URLSearchParams();
  body.set('csrf', button.form.querySelector('input[name=csrf]').value);
  button.disabled = true;
  try {{
    const response = await fetch('/cases/' + caseId + '/clear-new',
      {{method: 'POST', body: body}});
    if (!response.ok) throw new Error(await response.text());
    hideNewBadge(button);
    markListStale();
  }} catch (e) {{
    button.disabled = false;
    alert('新着表示を消せませんでした: ' + e.message);
  }}
}}
// Clicking the blank part of a title cell opens a tag dropdown for
// that case, like clicking the due date edits it.  The subject and
// tag links inside the cell keep navigating as before.
const knownTags = {all_tags_json};
const knownTagGroups = {tag_groups_json};
let tagMenuOpenGroups = new Set();
let tagMenuPinnedGroups = new Set();
const tagMenu = document.getElementById('tag-menu');
let tagMenuCell = null;
let tagMenuSaving = false;
let tagMenuDirty = false;
let tagMenuReturnFocus = null;
function closeTagMenu(){{
  const wasDirty = tagMenuDirty;
  tagMenu.hidden = true;
  tagMenuCell = null;
  tagMenuDirty = false;
  if (tagMenuReturnFocus) tagMenuReturnFocus.focus();
  tagMenuReturnFocus = null;
  // Counts, order, and any tag filter may have changed;
  // the stale note says a reload brings them current.
  if (wasDirty) markListStale();
}}
function knownTagNames(){{
  return knownTags.map(function(entry){{ return entry.name; }});
}}
function rememberTags(tags){{
  tags.forEach(function(tag){{
    if (!knownTagNames().includes(tag)) {{
      knownTags.push({{name: tag, count: 0, group: 0}});
    }}
  }});
}}
function renderTagMenuList(){{
  const current = JSON.parse(tagMenuCell.dataset.tags || '[]');
  const entries = knownTags.slice();
  current.forEach(function(tag){{
    if (!knownTagNames().includes(tag)) {{
      entries.push({{name: tag, count: 0, group: 0}});
    }}
  }});
  // Root groups first, then ungrouped tags; inside a group,
  // subgroups first and tags most used first.  Like a
  // bookmark menu, a group opens on hover and closes when
  // the pointer leaves; a tap or the keyboard toggles and
  // pins it.  The filter box narrows by tag or group name
  // and never hides a checked tag.
  const byId = {{}};
  knownTagGroups.forEach(function(group){{
    byId[group.id] = group;
  }});
  const children = {{}};
  knownTagGroups.forEach(function(group){{
    const parent = group.parent_id || 0;
    (children[parent] = children[parent] || []).push(group);
  }});
  const inGroup = {{}};
  const ungrouped = [];
  entries.forEach(function(entry){{
    if (entry.group && byId[entry.group]) {{
      (inGroup[entry.group] = inGroup[entry.group] || [])
        .push(entry);
    }} else {{
      ungrouped.push(entry);
    }}
  }});
  const byUse = function(a, b){{
    return b.count - a.count || a.name.localeCompare(b.name);
  }};
  Object.values(inGroup).forEach(function(list){{ list.sort(byUse); }});
  ungrouped.sort(byUse);
  function descendantIds(groupId){{
    const result = [];
    const stack = [groupId];
    while (stack.length) {{
      const id = stack.pop();
      if (result.includes(id)) continue;
      result.push(id);
      (children[id] || []).forEach(function(child){{
        stack.push(child.id);
      }});
    }}
    return result;
  }}
  function groupUse(groupId){{
    return descendantIds(groupId).reduce(function(sum, id){{
      return sum + (inGroup[id] || []).reduce(
        function(inner, entry){{ return inner + entry.count; }}, 0);
    }}, 0);
  }}
  function groupTagCount(groupId){{
    return descendantIds(groupId).reduce(function(sum, id){{
      return sum + (inGroup[id] || []).length;
    }}, 0);
  }}
  const sortedGroups = function(list){{
    return (list || []).slice().sort(function(a, b){{
      return groupUse(b.id) - groupUse(a.id)
        || a.name.localeCompare(b.name);
    }});
  }};
  const filter = tagMenu.querySelector('.tag-menu-filter');
  const q = filter ? filter.value.trim().toLowerCase() : '';
  const list = tagMenu.querySelector('.tag-menu-list');
  const scroll = list.scrollTop;
  list.textContent = '';
  if (!entries.length && !knownTagGroups.length) {{
    const note = document.createElement('div');
    note.className = 'small';
    note.textContent = '既存のタグはまだありません';
    list.appendChild(note);
  }}
  let shown = 0;
  function leaf(entry, ancestorNames){{
    const tag = entry.name;
    const checked = current.includes(tag);
    const search = ancestorNames.concat([tag]).join(' ')
      .toLowerCase();
    if (q && !checked && !search.includes(q)) return null;
    shown += 1;
    const label = document.createElement('label');
    label.className = 'tag-leaf';
    label.dataset.tag = tag;
    const box = document.createElement('input');
    box.type = 'checkbox';
    box.value = tag;
    box.checked = checked;
    box.addEventListener('change', function(){{ saveTagMenu(box); }});
    label.appendChild(box);
    label.appendChild(document.createTextNode(
      ' ' + tag + ' (' + entry.count + '件)'));
    return label;
  }}
  function setMenuGroupOpen(holder, next){{
    const id = Number(holder.dataset.groupId);
    if (next) tagMenuOpenGroups.add(id);
    else {{
      tagMenuOpenGroups.delete(id);
      tagMenuPinnedGroups.delete(id);
    }}
    holder.classList.toggle('open', next);
    const toggle = holder.querySelector(
      ':scope > .tag-group-toggle');
    const box = holder.querySelector(
      ':scope > .tag-group-children');
    if (box) box.hidden = !next;
    if (toggle) {{
      toggle.setAttribute('aria-expanded',
        next ? 'true' : 'false');
      toggle.textContent = (next ? '▼ ' : '▶ ')
        + toggle.textContent.slice(2);
    }}
  }}
  function closeMenuGroup(holder){{
    clearTimeout(holder._tagGroupOpenTimer);
    clearTimeout(holder._tagGroupCloseTimer);
    setMenuGroupOpen(holder, false);
    holder.querySelectorAll('.tag-group-node.open').forEach(
      function(descendant){{
        clearTimeout(descendant._tagGroupOpenTimer);
        clearTimeout(descendant._tagGroupCloseTimer);
        setMenuGroupOpen(descendant, false);
      }});
  }}
  function openMenuGroup(holder){{
    clearTimeout(holder._tagGroupOpenTimer);
    clearTimeout(holder._tagGroupCloseTimer);
    if (!q && holder.parentElement) {{
      holder.parentElement.querySelectorAll(
        ':scope > .tag-group-node.open').forEach(
        function(sibling){{
          if (sibling !== holder
              && !sibling.contains(
                document.activeElement)) {{
            closeMenuGroup(sibling);
          }}
        }});
    }}
    setMenuGroupOpen(holder, true);
  }}
  function groupNode(group, ancestorNames){{
    const names = ancestorNames.concat([group.name]);
    const holder = document.createElement('div');
    holder.dataset.groupId = group.id;
    const parts = [];
    sortedGroups(children[group.id]).forEach(function(child){{
      const node = groupNode(child, names);
      if (node) parts.push(node);
    }});
    (inGroup[group.id] || []).forEach(function(entry){{
      const node = leaf(entry, names);
      if (node) parts.push(node);
    }});
    if (q && !parts.length) return null;
    const checkedHere = current.filter(function(tag){{
      const entry = entries.find(function(e){{
        return e.name === tag;
      }});
      return entry && descendantIds(group.id).includes(entry.group);
    }}).length;
    const open = !!q || tagMenuOpenGroups.has(group.id);
    holder.className = 'tag-group-node' + (open ? ' open' : '');
    const toggle = document.createElement('button');
    toggle.type = 'button';
    toggle.className = 'tag-group-toggle';
    toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
    toggle.textContent = (open ? '▼ ' : '▶ ') + group.name
      + ' (' + groupTagCount(group.id) + 'タグ)'
      + (checkedHere ? ' 選択中 ' + checkedHere : '');
    const box = document.createElement('div');
    box.className = 'tag-group-children';
    box.hidden = !open;
    if (!parts.length) {{
      const note = document.createElement('span');
      note.className = 'small';
      note.textContent = 'タグはまだありません';
      parts.push(note);
    }}
    parts.forEach(function(part){{ box.appendChild(part); }});
    toggle.addEventListener('pointerdown', function(event){{
      toggle.dataset.pointerType = event.pointerType || '';
    }});
    toggle.addEventListener('click', function(event){{
      const pointerType = toggle.dataset.pointerType || '';
      toggle.dataset.pointerType = '';
      clearTimeout(holder._tagGroupOpenTimer);
      clearTimeout(holder._tagGroupCloseTimer);
      if (event.detail === 0
          || pointerType === 'touch'
          || pointerType === 'pen') {{
        if (holder.classList.contains('open')) {{
          closeMenuGroup(holder);
        }} else {{
          openMenuGroup(holder);
          tagMenuPinnedGroups.add(group.id);
        }}
      }} else {{
        // Mouse click: hover already opened it; clicking
        // neither closes nor pins it.
        openMenuGroup(holder);
      }}
    }});
    holder.addEventListener('pointerenter', function(event){{
      if (event.pointerType !== 'mouse') return;
      clearTimeout(holder._tagGroupCloseTimer);
      if (!holder.classList.contains('open')) {{
        holder._tagGroupOpenTimer = setTimeout(function(){{
          if (holder.isConnected) openMenuGroup(holder);
        }}, 500);
      }}
    }});
    holder.addEventListener('pointerleave', function(event){{
      if (event.pointerType !== 'mouse') return;
      clearTimeout(holder._tagGroupOpenTimer);
      if (q || tagMenuPinnedGroups.has(group.id)) return;
      holder._tagGroupCloseTimer = setTimeout(function(){{
        if (holder.isConnected
            && !tagMenuPinnedGroups.has(group.id)
            && !holder.contains(document.activeElement)) {{
          closeMenuGroup(holder);
        }}
      }}, 500);
    }});
    toggle.addEventListener('focus', function(){{
      openMenuGroup(holder);
    }});
    holder.addEventListener('focusout', function(event){{
      if (q || holder.contains(event.relatedTarget)
          || tagMenuPinnedGroups.has(group.id)
          || holder.matches(':hover')) return;
      closeMenuGroup(holder);
    }});
    holder.appendChild(toggle);
    holder.appendChild(box);
    return holder;
  }}
  sortedGroups(children[0]).forEach(function(group){{
    const node = groupNode(group, []);
    if (node) list.appendChild(node);
  }});
  ungrouped.forEach(function(entry){{
    const node = leaf(entry, []);
    if (node) list.appendChild(node);
  }});
  if (entries.length && !shown) {{
    const note = document.createElement('div');
    note.className = 'small';
    note.textContent = '絞り込みに合うタグはありません';
    list.appendChild(note);
  }}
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
  body.set('expected', cell.dataset.tags || '[]');
  tagMenuSaving = true;
  tagMenu.querySelectorAll('input, button').forEach(function(el){{
    el.disabled = true;
  }});
  try {{
    const response = await fetch(
      '/cases/' + cell.dataset.caseId + '/tags',
      {{method: 'POST', body: body}});
    if (response.status === 409) {{
      alert(await response.text());
      reloadKeepingScroll();
      return;
    }}
    if (!response.ok) throw new Error(await response.text());
    tagMenuDirty = true;
    const saved = (await response.json()).tags || [];
    rememberTags(saved);
    renderTagBadges(cell, saved);
    if (tagMenuCell === cell) renderTagMenuList();
  }} catch (e) {{
    if (changedBox) changedBox.checked = !changedBox.checked;
    if (tagMenuCell === cell) renderTagMenuList();
    alert('タグの変更に失敗しました: ' + e.message);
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
  }});
  rememberTags(added);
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
function openTagMenu(cell, opener){{
  if (tagMenuCell === cell && !tagMenu.hidden) {{
    closeTagMenu();
    return;
  }}
  if (!tagMenu.hidden) closeTagMenu();
  tagMenuCell = cell;
  tagMenuReturnFocus = opener || null;
  tagMenuOpenGroups = new Set();
  tagMenuPinnedGroups = new Set();
  const currentTags = JSON.parse(cell.dataset.tags || '[]');
  const groupById = {{}};
  knownTagGroups.forEach(function(group){{
    groupById[group.id] = group;
  }});
  knownTags.forEach(function(entry){{
    if (!currentTags.includes(entry.name)) return;
    let gid = entry.group;
    while (gid && groupById[gid]) {{
      tagMenuOpenGroups.add(gid);
      gid = groupById[gid].parent_id || 0;
    }}
  }});
  tagMenu.querySelector('.tag-menu-input').value = '';
  tagMenu.querySelector('.tag-menu-filter').value = '';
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
  const first = tagMenu.querySelector('.tag-menu-filter');
  if (first) first.focus();
}}
document.querySelectorAll('td.col-title').forEach(function(cell){{
  cell.addEventListener('click', function(event){{
    if (event.target.closest(
        'a, button, input, select, textarea, label')) return;
    openTagMenu(cell);
  }});
  const button = cell.querySelector('.tag-edit-btn');
  if (button) button.addEventListener('click', function(event){{
    event.stopPropagation();
    openTagMenu(cell, button);
  }});
}});
tagMenu.querySelector('.tag-menu-add').addEventListener(
  'click', addTagFromMenu);
tagMenu.querySelector('.tag-menu-filter').addEventListener(
  'input', function(){{
    if (tagMenuCell) renderTagMenuList();
  }});
tagMenu.querySelector('.tag-menu-filter').addEventListener(
  'keydown', function(event){{
    if (event.key === 'Enter') event.preventDefault();
  }});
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
// Poll even when no scan is running at load: a periodic quick
// scan that starts (and fails) while this page sits open must
// show up here, not only on the sources page.  A failed poll
// is shown and retried instead of stopping silently.
let scanWasRunning = {'true' if app.scan_state['running'] else 'false'};
let scanFinishedAt = {json.dumps(app.scan_state.get('finished_at'))};
let scanPollFailures = 0;
function showScanNote(text){{
  const note = document.getElementById('scan-note');
  const label = document.getElementById('scan-note-text');
  if (note && label) {{ note.style.display = ''; label.textContent = text; }}
}}
async function pollScan(){{
  try {{
    const r = await fetch('/api/scan-status');
    if (!r.ok) throw new Error(r.status);
    const s = await r.json();
    scanPollFailures = 0;
    if (s.running) {{
      scanWasRunning = true;
      showScanNote(s.message + '(経過 ' + (s.elapsed_text || s.elapsed + '秒') + ')');
      const wrap = document.getElementById('scan-bar-wrap');
      const bar = document.getElementById('scan-bar');
      if (s.percent !== null && wrap && bar) {{
        wrap.style.display = 'block'; bar.style.width = s.percent + '%';
      }}
      setTimeout(pollScan, 1000);
    }} else if (scanWasRunning ||
               (s.finished_at &&
                s.finished_at !== scanFinishedAt)) {{
      location.reload();
    }} else {{
      if (s.message) showScanNote(s.message);
      setTimeout(pollScan, 5000);
    }}
  }} catch (e) {{
    scanPollFailures += 1;
    showScanNote('スキャン状態を確認できませんでした。'
      + '再試行します (' + scanPollFailures + '回目の失敗)。'
      + 'アプリが終了していないか確認してください。');
    setTimeout(pollScan, Math.min(30000, 2000 * scanPollFailures));
  }}
}}
pollScan();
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
            body = self.page(
                "案件一覧", content + self.bulk_poll_script())
            html_seconds += time.monotonic() - page_started
            with app._list_views_lock:
                app._list_views += 1
                view_no = app._list_views
            total_seconds = time.monotonic() - view_started
            # Whatever the named stages do not cover (lock
            # waits on settings/source reads, for example) is
            # shown as その他 instead of vanishing, and a scan
            # running meanwhile is named: both were suspects
            # in the intermittent ten-second top page that
            # the old breakdown could not separate.
            other_seconds = max(0.0, total_seconds - (
                count_seconds + stats_seconds + list_seconds
                + tags_seconds + html_seconds))
            detail = (
                f"件数取得 {count_seconds:.3f}秒 / "
                f"統計 {stats_seconds:.3f}秒 / "
                f"一覧取得 {list_seconds:.3f}秒 / "
                f"タグ集計 {tags_seconds:.3f}秒 / "
                f"HTML生成 {html_seconds:.3f}秒 / "
                f"その他 {other_seconds:.3f}秒"
                + (" / スキャン中" if app.scan_state["running"]
                   else ""))
            # Breakdown on every view, not only the first: a
            # slow reload otherwise leaves no clue which part
            # (count, list query, tags, HTML) took the time.
            log_timing(
                "一覧初回表示" if view_no == 1
                else f"一覧表示 {view_no}回目",
                total_seconds, detail)
            self.send_html(body)

        def view_case(self, case_id: int, params: dict | None = None,
                      override: dict | None = None,
                      conflict_current: dict | None = None,
                      status: int = 200):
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
            # Filter and stage on the id/date index first; full
            # rows, locations, original verification, and HTML
            # are only for the messages actually shown.  A long
            # thread used to load, re-parse, and embed every
            # message on each open.
            all_index = store.case_message_index(case_id)
            date_from = params.get("date_from", "")
            date_to = params.get("date_to", "")
            show_all = params.get("show_all") == "1"
            range_note = ""
            index = all_index
            if (date_from or date_to) and not show_all:
                def in_range(message):
                    try:
                        local = datetime.fromisoformat(
                            message["date_iso"]).astimezone().date().isoformat()
                    except ValueError:
                        return False
                    return ((not date_from or local >= date_from)
                            and (not date_to or local <= date_to))
                index = [m for m in all_index if in_range(m)]
                expand_q = urllib.parse.urlencode(
                    {k: v for k, v in (("date_from", date_from),
                                       ("date_to", date_to)) if v}
                    | {"show_all": "1"})
                range_note = (
                    f"<div class='card'>日付範囲 {esc(date_from or '指定なし')}"
                    f" 〜 {esc(date_to or '指定なし')} のメールのみ表示中"
                    f" (全 {fmt_num(len(all_index))} 通中 "
                    f"{fmt_num(len(index))} 通) "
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
            # Stage display: the newest CASE_MESSAGE_PAGE of the
            # filtered set by default (msgs=0 shows all).
            try:
                show_count = int(params.get("msgs") or CASE_MESSAGE_PAGE)
            except ValueError:
                show_count = CASE_MESSAGE_PAGE
            if show_count < 0:
                show_count = CASE_MESSAGE_PAGE
            total_filtered = len(index)
            if show_count and total_filtered > show_count:
                index = index[-show_count:]
                base_q = {k: v for k, v in
                          (("date_from", date_from),
                           ("date_to", date_to)) if v}
                if show_all:
                    base_q["show_all"] = "1"
                more_q = urllib.parse.urlencode(
                    base_q | {"msgs": show_count + CASE_MESSAGE_PAGE})
                all_q = urllib.parse.urlencode(base_q | {"msgs": 0})
                range_note += (
                    f"<div class='card'>新しい順に直近 "
                    f"{fmt_num(len(index))} 通を表示中 "
                    f"(対象 {fmt_num(total_filtered)} 通) "
                    f"<a href='/case/{case_id}?{more_q}'>"
                    f"さらに表示</a> "
                    f"<a href='/case/{case_id}?{all_q}'>"
                    f"すべて表示</a></div>")
            shown_ids = [int(m["id"]) for m in index]
            messages = store.messages_by_ids(shown_ids)
            locations_by_id = store.locations_for_messages(shown_ids)
            if date_order == "desc":
                messages = list(reversed(messages))

            save_fallback = params.get("save_fallback", "")

            def attachment_save_html(action, button_label,
                                     fallback_key):
                # The button asks the server to open the OS
                # folder dialog on this PC and save into the
                # chosen folder.  No explanation or manual
                # form is shown normally; only when the dialog
                # could not be opened does the redirect come
                # back with save_fallback naming this button,
                # and then the typed-directory form appears
                # under it as the way through.
                fallback_html = ""
                if save_fallback == fallback_key:
                    fallback_html = f"""
 <div class="small" style="margin-top:4px">ダイアログが開けなかったため、保存先を直接入力してください。同名ファイルは上書きせず、名前の後ろに (1)、(2) を付けます。このPCから開いているときだけ使えます。</div>
 <form method="post" action="{action}" style="margin-top:4px">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <label>保存先ディレクトリ <input name="directory" size="50" placeholder="例: C:\\Users\\名前\\Downloads\\案件添付"></label>
  <button type="submit" class="sub">入力した保存先へ保存</button>
 </form>"""
                return f"""
 <form method="post" action="{action}" class="save-attachments-form" style="margin-top:8px">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <button type="submit" class="sub">{esc(button_label)}</button>
 </form>{fallback_html}"""

            blocks = []
            for message in messages:
                locations = locations_by_id.get(int(message["id"]), [])
                present = [loc for loc in locations if loc["present"]]
                location_text = "<br>".join(
                    f"{esc(loc['source_name'])} / {esc(loc['folder_path'])}"
                    + ("" if loc["present"] else " <span class='badge missing'>原本なし</span>")
                    for loc in locations) or "場所不明"
                body = message["body_text"]
                body_note = ""
                parsed_raw = None
                # Verify the original is still this mail before
                # showing its body: an offset shift or a reused
                # file number can point the locator at a
                # different mail, whose body must not appear
                # under this case's headers.  Other locations
                # are tried for one that still matches.
                original = store.original_status(
                    int(message["id"]), message=message,
                    locations=locations)
                if original["status"] == "matched":
                    parsed_raw = original["parsed"]
                    if original["raw"]:
                        body = parsed_raw.body_text or body
                elif original["status"] == "mismatch":
                    body_note = ("(原本参照が別のメールを指している"
                                 "可能性があります。別のメールの"
                                 "本文・添付は表示せず、保存済み本文を"
                                 "表示しています。通常スキャンで"
                                 "場所を更新してください)")
                elif original.get("broken"):
                    body_note = ("(" + original["broken"] + "。"
                                 "保存済み本文を表示しています。"
                                 "記録は上書きしていません。"
                                 "通常スキャンで場所を更新して"
                                 "ください)")
                elif present:
                    body_note = "(原本を開けなかったため、保存済み本文を表示しています)"
                else:
                    body_note = "(原本が見つからないため、保存済み本文を表示しています。添付は開けません)"
                attachment_note = ""
                try:
                    attachments = json.loads(
                        message["attachments_json"] or "[]")
                    if not isinstance(attachments, list):
                        raise ValueError("形式が不正です")
                except (ValueError, TypeError) as exc:
                    attachments = []
                    attachment_note = (
                        f"<div class='small'>添付情報の記録が"
                        f"壊れているため表示できません: "
                        f"{esc(str(exc))}。記録は上書きして"
                        "いません。通常スキャンで原本から"
                        "読み直してください。</div>")
                attachment_links = attachment_note
                if attachments:
                    items = []
                    for i, att in enumerate(attachments):
                        if not isinstance(att, dict):
                            att = {"name": str(att), "size": 0}
                        label = (f"{esc(att.get('name', ''))} "
                                 f"({fmt_bytes(att.get('size', 0))})")
                        if present and original["status"] != "mismatch":
                            items.append(
                                f"<a href='/message/{message['id']}/attachment/{i}'>{label}</a>")
                        else:
                            items.append(label)
                    attachment_links += "<div>添付: " + " / ".join(items) + "</div>"
                    attachment_links += attachment_save_html(
                        f"/message/{message['id']}/save-attachments",
                        "このメールの添付ファイルを保存",
                        f"message-{message['id']}")
                raw_link = (f" <a href='/message/{message['id']}/raw'>.emlで保存</a>"
                            if original["status"] == "matched"
                            and original["raw"] else "")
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
                stored_headers_broken = headers_broken(
                    message["headers_json"])
                header_pairs = decode_headers(message["headers_json"])
                if not header_pairs and parsed_raw is not None:
                    header_pairs = parsed_raw.headers
                broken_note = (
                    "<p class='small'>保存済みヘッダの記録が"
                    "壊れています。上書きせず保持しています。"
                    "通常スキャンで原本から読み直すと直る"
                    "場合があります。</p>"
                    if stored_headers_broken else "")
                if header_pairs:
                    header_text = "\n".join(
                        f"{name}: {value}" for name, value in header_pairs)
                    all_headers = (
                        "<details><summary>すべてのヘッダを表示</summary>"
                        + broken_note
                        + f"<div class='body'>{esc(header_text)}</div></details>")
                else:
                    all_headers = (
                        "<details><summary>すべてのヘッダを表示</summary>"
                        + (broken_note or
                           "<p class='small'>ヘッダ情報が保存されていません。"
                           "通常スキャンを一度行うと取得されます。</p>")
                        + "</details>")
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
            override = override or {}
            shown_status = override.get("status", case["status"])
            shown_status_index = (
                STATUSES.index(shown_status)
                if shown_status in STATUSES else 0)
            shown_priority = override.get(
                "priority", display_priority(case["priority"]))
            shown_due = override.get(
                "due_date", case["due_date"] or "")
            shown_memo = override.get("memo", case["memo"])
            shown_label = override.get("label", case["label"])
            shown_tags_new = override.get("tags_new", "")
            status_options = status_options_html(
                store.status_labels(), shown_status)
            priority_options = "".join(
                f"<option{' selected' if p == shown_priority else ''}>{p}</option>"
                for p in PRIORITIES)
            current_tags = parse_tags(
                override.get("tags", case["tags"]))
            tag_checks = case_tags_html(
                store.tags_by_use(), current_tags,
                store.list_tag_groups(),
                store.tag_group_members(), shown_tags_new)
            header_checks = " ".join(
                f"<label><input type='checkbox' name='header' value='{key}'"
                f"{' checked' if key in headers else ''}> {label}</label>"
                for key, label in CASE_HEADERS.items())
            # Tag memos for the tags on this case and the
            # group memos of every group above those tags,
            # empty ones included as collapsed side-by-side
            # menus, each editable in place with its own
            # Markdown switch.  Saving one does not submit
            # the case form around it.
            case_tag_groups = store.list_tag_groups()
            case_group_ids = tag_group_ids_for_tags(
                case_tag_groups, store.tag_group_members(),
                current_tags)
            all_group_memos = store.tag_group_memos()
            group_memo_flags = store.tag_group_memo_markdown()
            group_memo_blocks = "".join(
                memo_frame_html(
                    "<span class='badge'>グループ「"
                    + esc(tag_group_path_text(
                        case_tag_groups, gid)) + "」</span>",
                    tag_group_memo_editor_html(
                        gid,
                        "グループ「" + tag_group_path_text(
                            case_tag_groups, gid) + "」",
                        all_group_memos.get(gid, ""),
                        group_memo_flags.get(gid, False),
                        app.csrf),
                    all_group_memos.get(gid, ""))
                for gid in case_group_ids)
            all_tag_memos = store.tag_memos()
            tag_memo_flags = store.tag_memo_markdown()
            tag_memo_blocks = "".join(
                memo_frame_html(
                    f"<span class='badge'>{esc(tag)}</span>",
                    tag_memo_editor_html(
                        tag, all_tag_memos.get(tag, ""),
                        tag_memo_flags.get(tag, False),
                        app.csrf),
                    all_tag_memos.get(tag, ""))
                for tag in current_tags)
            case_memo_html = memo_edit_html(
                shown_memo, app.csrf, rows=4, cols=80,
                markdown=bool(case["memo_markdown"]),
                kind="case", key=case_id)
            tag_memo_html = (
                "<div style='margin-top:8px'>"
                "タグごとのメモとグループごとのメモ"
                + memo_cards_html(
                    group_memo_blocks + tag_memo_blocks)
                + "</div>"
                if group_memo_blocks or tag_memo_blocks else "")
            msg = params.get("msg", "")
            notice = ""
            if msg:
                notice += f"<div class='card'>{esc(msg)}</div>"
            if conflict_current is not None:
                cur = conflict_current
                notice += (
                    "<div class='card warn-note'>"
                    "<strong>保存しませんでした。</strong>"
                    "この案件は画面を開いた後に別のタブや"
                    "端末で変更されています。下の入力は"
                    "あなたの編集内容のままです。現在の"
                    "保存内容は次のとおりです。"
                    "<ul>"
                    f"<li>ステータス: {esc(status_label(cur.get('status', ''), store.status_labels()))}</li>"
                    f"<li>優先度: {esc(display_priority(cur.get('priority', '')))}</li>"
                    f"<li>期限: {esc(cur.get('due_date') or 'なし')}</li>"
                    f"<li>タグ: {esc(cur.get('tags') or 'なし')}</li>"
                    f"<li>ラベル: {esc(cur.get('label') or 'なし')}</li>"
                    f"<li>メモ: {esc(cur.get('memo') or 'なし')}</li>"
                    "</ul>"
                    "このまま保存すると現在の保存内容を"
                    "上書きします。不要ならページを"
                    "再読み込みしてください。</div>")
            case_attachment_save_html = attachment_save_html(
                f"/case/{case_id}/save-attachments",
                "すべての添付ファイルを保存", "case")
            content = f"""
{notice}
<div class="card">
 <h2 style="margin-top:0" title="{esc(title_tip)}">{esc(shown_title)}</h2>
 <form method="post" action="/case/{case_id}/update" id="case-edit-form">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <input type="hidden" name="edit_token" value="{case_edit_token(case)}">
  <label>ステータス <select name="status" class="status-{shown_status_index}" onchange="this.className='status-' + this.selectedIndex">{status_options}</select></label>
  <label>優先度 <select name="priority">{priority_options}</select></label>
  <label>期限 <input type="date" name="due_date" value="{esc(shown_due)}"></label>
  <div style="margin-top:8px">タグ: {tag_checks}</div>
  {tag_memo_html}
  <div style='margin:8px 0'><label>ラベル <input name="label" size="40" maxlength="100" value="{esc(shown_label)}" placeholder="一覧で案件名とタグの後ろに枠付きで表示"></label></div>
  <div style='margin:8px 0'>メモ<br>{case_memo_html}</div>
  <button type="submit">保存</button>
  <span class="small" id="case-dirty-note" hidden>未保存の変更があります</span>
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
 {case_attachment_save_html}
 <form method="post" action="/case/{case_id}/split" style="margin-top:8px"
  onsubmit="return confirm('In-Reply-ToやReferencesで辿れないメールを別の案件に分けます。分けた先にもステータス・優先度・期限・タグ・ラベル・メモ・新着マークがコピーされます。統合の取り消しにはならず、連結されたメモは両方に残ります。よろしいですか?')">
  <input type="hidden" name="csrf" value="{app.csrf}">
  <button type="submit" class="sub">辿れないメールを分ける</button>
 </form>
</div>
{range_note}
{''.join(blocks)}
<script>
// Unsaved edits used to vanish silently: toggling quote
// folding (or saving the view settings) reloads the page,
// and navigating away dropped a half-written memo.  Warn
// before either happens.
(function(){{
  const form = document.getElementById('case-edit-form');
  if (!form) return;
  // The case page shows only the attached tags; the
  // dropdown edits them.  Mirror the pending selection
  // (checked boxes plus tags typed as new) into the
  // visible chips, keeping the order tags were attached
  // in and appending newly checked ones.  Storage still
  // happens on save, as before.
  const tagBox = form.querySelector('.case-tags');
  if (tagBox) {{
    const list = tagBox.querySelector('.case-tag-list');
    let order = Array.from(
      list.querySelectorAll('.case-tag-chip')).map(
      function(chip){{ return chip.dataset.tag; }});
    const syncTags = function(){{
      const checked = Array.from(tagBox.querySelectorAll(
        'input[name=tag_check]:checked')).map(
        function(box){{ return box.value; }});
      order = order.filter(function(tag){{
        return checked.includes(tag); }});
      checked.forEach(function(tag){{
        if (!order.includes(tag)) order.push(tag); }});
      const freshInput = tagBox.querySelector(
        'input[name=tags_new]');
      const fresh = (freshInput ? freshInput.value : '')
        .split(/[,、;]/).map(function(tag){{
          return tag.trim(); }}).filter(Boolean);
      const shown = order.concat(fresh.filter(function(tag){{
        return !order.includes(tag); }}));
      list.textContent = '';
      if (!shown.length) {{
        const none = document.createElement('span');
        none.className = 'small';
        none.textContent = 'なし';
        list.appendChild(none);
      }}
      shown.forEach(function(tag){{
        const chip = document.createElement('span');
        chip.className = 'badge case-tag-chip';
        chip.dataset.tag = tag;
        chip.textContent = tag;
        list.appendChild(chip);
      }});
    }};
    tagBox.addEventListener('change', syncTags);
    tagBox.addEventListener('input', syncTags);
  }}
  const snapshot = function(){{
    const data = new FormData(form);
    // Tag and group memo editors inside this form save
    // on their own; their text is not an unsaved case
    // edit.
    data.delete('tag_memo_text');
    data.delete('tag_group_memo_text');
    return new URLSearchParams(data).toString();
  }};
  let initial = snapshot();
  let submitting = false;
  const note = document.getElementById('case-dirty-note');
  const dirty = function(){{ return snapshot() !== initial; }};
  form.addEventListener('input', function(){{
    if (note) note.hidden = !dirty();
  }});
  form.addEventListener('change', function(){{
    if (note) note.hidden = !dirty();
  }});
  form.addEventListener('submit', function(){{ submitting = true; }});
  window.addEventListener('beforeunload', function(event){{
    if (!submitting && dirty()) {{
      event.preventDefault();
      event.returnValue = '';
    }}
  }});
  document.querySelectorAll('form').forEach(function(other){{
    if (other === form) return;
    other.addEventListener('submit', function(event){{
      if (dirty() && !confirm(
          '未保存の変更があります。このまま実行すると'
          + '編集内容は消えます。よろしいですか?')) {{
        event.preventDefault();
        other.querySelectorAll(
          'input[type=checkbox][name=fold_quotes]'
        ).forEach(function(box){{
          box.checked = !box.checked;
        }});
      }} else if (dirty()) {{
        submitting = true;
      }}
    }});
  }});
}})();
</script>
<script>
// The save button opens the folder dialog on this PC and
// the request waits for the choice, so say that on the
// button instead of leaving the page looking stuck, and
// stop a second click from queueing another dialog.
// Registered after the unsaved-edits guard above, so a
// cancelled confirmation leaves the button usable.
document.querySelectorAll(
    'form.save-attachments-form').forEach(function(saveForm){{
  saveForm.addEventListener('submit', function(event){{
    if (event.defaultPrevented) return;
    const button = saveForm.querySelector('button[type=submit]');
    if (button) {{
      button.disabled = true;
      button.textContent = '保存先を選んでください...';
    }}
  }});
}});
</script>"""
            self.send_html(self.page(shown_title, content), status)

        def view_tags(self, params: dict, preserved: dict | None = None):
            msg = params.get("msg", "")
            msg_note = f"<div class='card'>{esc(msg)}</div>" if msg else ""
            # A validation error re-renders this page with the
            # submitted condition form intact, instead of
            # redirecting and losing everything typed.
            preserved = preserved or {}
            kept_kind = preserved.get("kind", "")
            kept = preserved.get("values", {})

            def kept_cond(kind):
                return kept if kept_kind == kind else None

            def kept_value(kind, key):
                return kept.get(key, "") if kept_kind == kind else ""

            tags_by_use = store.tags_by_use()
            tag_groups = store.list_tag_groups()
            tag_group_members = store.tag_group_members()
            groups_by_id = {g["id"]: g for g in tag_groups}

            def group_path(group_id):
                return tag_group_path_text(tag_groups, group_id)

            def parent_options(selected=0, exclude=()):
                parts = [
                    "<option value='0'"
                    + (" selected" if not selected else "")
                    + ">最上位</option>"]
                for group in sorted(
                        tag_groups,
                        key=lambda g: group_path(g["id"])):
                    if group["id"] in exclude:
                        continue
                    parts.append(
                        f"<option value='{group['id']}'"
                        f"{' selected' if group['id'] == selected else ''}>"
                        f"{esc(group_path(group['id']))}</option>")
                return "".join(parts)

            def subtree_ids(group_id):
                result = []
                stack = [group_id]
                while stack:
                    current = stack.pop()
                    if current in result:
                        continue
                    result.append(current)
                    stack.extend(
                        g["id"] for g in tag_groups
                        if (g["parent_id"] or 0) == current)
                return result

            group_memos = store.tag_group_memos()
            group_memo_flags = store.tag_group_memo_markdown()
            group_rows = ""
            for group in sorted(
                    tag_groups,
                    key=lambda g: group_path(g["id"])):
                depth = group_path(group["id"]).count(" / ")
                direct = sum(
                    1 for gid in tag_group_members.values()
                    if gid == group["id"])
                group_rows += (
                    f"<tr><td style='padding-left:"
                    f"{8 + depth * 18}px'>{esc(group['name'])} "
                    f"<span class='small'>直接 {direct}タグ</span></td>"
                    f"<td><form method='post' "
                    f"action='/tags/groups/{group['id']}/update' "
                    f"class='inline'>"
                    f"<input type='hidden' name='csrf' "
                    f"value='{app.csrf}'>"
                    f"<label>名前 <input name='name' "
                    f"value=\"{esc(group['name'])}\" size='16'></label> "
                    f"<label>親 <select name='parent_id'>"
                    + parent_options(group["parent_id"] or 0,
                                     exclude=subtree_ids(
                                         group["id"]))
                    + "</select></label> "
                    f"<button type='submit' class='sub'>保存</button>"
                    f"</form> "
                    f"<form method='post' "
                    f"action='/tags/groups/{group['id']}/delete' "
                    f"class='inline' onsubmit=\"return confirm("
                    f"'このグループを削除しますか? タグ自体は"
                    f"消えず、グループに入っていない状態に戻ります。"
                    f"下位グループは一つ上へ移ります。"
                    f"このグループのメモは消えます。')\">"
                    f"<input type='hidden' name='csrf' "
                    f"value='{app.csrf}'>"
                    f"<button type='submit' class='sub'>削除</button>"
                    f"</form></td>"
                    + "<td><details><summary>"
                    + ("メモあり"
                       if group_memos.get(group["id"], "").strip()
                       else "メモを書く")
                    + "</summary>"
                    + tag_group_memo_editor_html(
                        group["id"],
                        "グループ「" + group_path(group["id"])
                        + "」",
                        group_memos.get(group["id"], ""),
                        group_memo_flags.get(group["id"], False),
                        app.csrf)
                    + "</details></td></tr>")
            assign_checks = tag_checks_html(
                tags_by_use, [], "group_tag", tag_groups,
                tag_group_members)
            group_card = f"""
<div class="card"><h3 style="margin-top:0">タググループ</h3>
<p class="small">ブックマークのフォルダのように、タグをグループに入れて整理できます。
グループは{TAG_GROUP_MAX_DEPTH}階層まで入れ子にでき、タグは一つのグループにだけ入ります。
グループで絞り込むと、下位グループのタグも含めて表示します。
グループを削除してもタグ自体は消えず、直接入っていたタグはグループなしに戻り、
下位グループは一つ上へ移ります。削除したグループのメモは消えますが、
下位グループのメモは残ります。
グループごとにメモも残せます。グループのメモは、そのグループと
下位グループに入っている全てのタグで表示されます。名前や親を
変えてもメモはそのまま残り、タグを別のグループへ移すと、移した先の
グループのメモが表示されるようになります。空のメモは折りたたんで
横並びのメニューだけが表示され、クリックすると横いっぱいに開きます。
表示されるどの場所からでもその場で編集できます。</p>
<form method="post" action="/tags/groups/add">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>新しいグループ <input name="name" size="20" placeholder="例: 仕事"></label>
 <label>親グループ <select name="parent_id">{parent_options()}</select></label>
 <button type="submit" class="sub">グループを作る</button>
</form>
<div class="table-wrap"><table style="margin-top:12px">
<tr><th>グループ</th><th>名前・親の変更と削除</th><th>グループごとのメモ</th></tr>
{group_rows or '<tr><td colspan="3">グループはまだありません。</td></tr>'}
</table></div>
<form method="post" action="/tags/groups/assign" style="margin-top:12px">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p><label>移動先 <select name="group_id">
 <option value="0">グループから外す</option>
 {''.join(f"<option value='{g['id']}'>{esc(group_path(g['id']))}</option>" for g in sorted(tag_groups, key=lambda g: group_path(g['id'])))}
 </select></label></p>
 <div style="margin:1em 0">タグを選ぶ {assign_checks}</div>
 <button type="submit" class="sub">選んだタグを移動</button>
 <span class="small">すでに別のグループに入っているタグは、そちらから移ります。</span>
</form></div>"""
            pinned_group_ids = []
            for part in store.get_setting(
                    "top_tag_groups", "").split(","):
                part = part.strip()
                if part.isascii() and part.isdigit():
                    pinned_group_ids.append(int(part))
            top_group_checks = " ".join(
                f"<label><input type='checkbox' name='top_group' "
                f"value='{g['id']}'"
                f"{' checked' if g['id'] in pinned_group_ids else ''}> "
                f"{esc(group_path(g['id']))}</label>"
                for g in sorted(
                    tag_groups,
                    key=lambda g: group_path(g["id"])))
            if not top_group_checks:
                top_group_checks = (
                    "<span class='small'>グループはまだありません"
                    "</span>")
            # Every known tag is listed, including rule-only
            # and group-only tags with no cases yet, so each
            # one can be renamed from here.
            listed_tags = list(tags_by_use)
            known_listed = {tag for tag, _count in listed_tags}
            for tag in sorted(
                    set(tag_group_members)
                    | set(parse_tags(store.get_setting(
                        "top_tags", "")))):
                if tag not in known_listed:
                    listed_tags.append((tag, 0))
            tag_memos = store.tag_memos()
            tag_memo_flags = store.tag_memo_markdown()
            new_tag_memo_html = memo_edit_html(
                "", app.csrf, rows=4, cols=44,
                aria_label="新しいタグのメモ",
                toggle_name="memo_markdown")

            def tag_row(tag, count):
                memo = tag_memos.get(tag, "")
                memo_summary = "メモあり" if memo.strip() \
                    else "メモを書く"
                # The memos of every group above this tag
                # show with the tag memo, empty ones as
                # collapsed side-by-side menus, editable in
                # place.
                group_memo_blocks = memo_cards_html("".join(
                    memo_frame_html(
                        "<span class='badge'>グループ「"
                        + esc(group_path(gid)) + "」</span>",
                        tag_group_memo_editor_html(
                            gid,
                            "グループ「" + group_path(gid) + "」",
                            group_memos.get(gid, ""),
                            group_memo_flags.get(gid, False),
                            app.csrf),
                        group_memos.get(gid, ""))
                    for gid in tag_group_ids_for_tags(
                        tag_groups, tag_group_members, [tag])))
                memo_cell = (
                    f"<details><summary>{memo_summary}</summary>"
                    + f"<form method='post' action='/tags/memo' "
                      f"class='tag-memo-form'>"
                      f"<input type='hidden' name='csrf' "
                      f"value='{app.csrf}'>"
                      f"<input type='hidden' name='tag' "
                      f"value=\"{esc(tag)}\">"
                    + memo_edit_html(
                        memo, app.csrf, rows=4, cols=44,
                        aria_label=f"{tag}のメモ",
                        markdown=tag_memo_flags.get(tag, False),
                        kind="tag", key=tag)
                    + "<br>"
                      f"<button type='submit' class='sub'>"
                      f"メモを保存</button> "
                      f"<span class='small'>空欄で保存すると"
                      f"メモは消えます。</span>"
                      f"</form>"
                    + group_memo_blocks + "</details>")
                return (
                    f"<tr><td>{esc(tag)}</td>"
                    f"<td>{esc(group_path(tag_group_members[tag])) if tag in tag_group_members else ''}</td>"
                    f"<td>{fmt_num(count)} 件</td>"
                    f"<td><a href='/?tag={urllib.parse.quote(tag)}'>"
                    f"このタグの案件を見る</a></td>"
                    f"<td>{memo_cell}</td>"
                    f"<td><form method='post' action='/tags/rename' "
                    f"class='inline' onsubmit=\"return confirm("
                    f"'タグ名を変更します。案件・グループ・トップ表示・"
                    f"自動タグ付け条件・タグごとのメモのすべてに"
                    f"反映されます。"
                    f"同名のタグがすでにある場合は統合され、"
                    f"メモは連結されます。"
                    f"よろしいですか?')\">"
                    f"<input type='hidden' name='csrf' "
                    f"value='{app.csrf}'>"
                    f"<input type='hidden' name='old_tag' "
                    f"value=\"{esc(tag)}\">"
                    f"<input name='new_tag' size='16' "
                    f"placeholder='新しいタグ名' "
                    f"aria-label='{esc(tag)}の新しいタグ名'> "
                    f"<button type='submit' class='sub'>"
                    f"名前を変更</button></form></td></tr>")

            tag_rows = "".join(
                tag_row(tag, count)
                for tag, count in listed_tags)
            rules = store.list_tag_rules()
            rule_rows = "".join(
                f"<tr><td>{esc(r['tag'])}"
                f"{'' if r['enabled'] else ' <span class=badge>無効</span>'}</td>"
                f"<td>{esc(cond_summary(store.rule_cond(r)))}"
                f"{' / ステータスを「' + esc(status_label(r['set_status'], store.status_labels())) + '」に' if r['set_status'] else ''}</td>"
                f"<td><form method='post' action='/tags/rules/{r['id']}/delete' "
                f"class='inline' onsubmit=\"return confirm('この条件を削除しますか?')\">"
                f"<input type='hidden' name='csrf' value='{app.csrf}'>"
                f"<button type='submit' class='sub'>削除</button></form></td></tr>"
                for r in rules)
            # Datalist candidates filter as the user types in
            # the browser; most used first, with counts.
            tag_options = "".join(
                f"<option value='{esc(t)}' "
                f"label='{esc((group_path(tag_group_members[t]) + ' / ' if t in tag_group_members else '') + tag_label(t, count))}'>"
                for t, count in tags_by_use)
            kept_apply = (preserved.get("multi", {}).get(
                "apply_tag") if kept_kind == "apply" else None)
            rule_tags = list(dict.fromkeys(
                tag for r in rules for tag in parse_tags(r["tag"])))
            count_by_tag = dict(tags_by_use)
            apply_tags = sorted(
                ((t, count_by_tag.get(t, 0)) for t in rule_tags),
                key=lambda item: (-item[1], item[0]))
            apply_checked = (rule_tags if kept_apply is None
                             else kept_apply)
            apply_tag_checks = (
                tag_checks_html(apply_tags, apply_checked,
                                "apply_tag", tag_groups,
                                tag_group_members)
                if rule_tags else
                "<span class='small'>条件がまだありません</span>")
            top_tags = parse_tags(store.get_setting("top_tags", ""))
            top_tag_select = tag_select_html(
                tags_by_use, tag_groups, tag_group_members,
                name="top_tag_select", selected="",
                placeholder="選択しない")
            top_tag_checks = tag_checks_html(
                tags_by_use, top_tags, "top_tag", tag_groups,
                tag_group_members)
            def status_options_for(kind):
                selected = kept_value(kind, "status")
                return status_options_html(
                    store.status_labels(), selected,
                    blank_label="すべてのステータス")

            status_options = status_options_for("")
            rule_set_status = kept_value("rule", "set_status")
            rule_status_options = status_options_html(
                store.status_labels(), rule_set_status)
            content = f"""
{msg_note}{self.bulk_note_html()}
<div class="card"><h3 style="margin-top:0">トップページに表示するタグとグループ</h3>
<p class="small">選んだタグとグループを案件一覧の上部に表示します。
グループ名をクリックするとそのグループと下位グループのタグが付いている案件をすべて表示し、
名前の横の小さな▾からはグループ内のタグや下位グループを選んで絞り込めます。</p>
<form method="post" action="/tags/top">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <div style="margin:1em 0">タグ {top_tag_checks}</div>
 <span>ドロップダウンから追加 {top_tag_select}</span>
 <label>追加 <input name="top_tags_new" placeholder="カンマ区切りで複数可" size="24"></label>
 <p>グループ {top_group_checks}</p>
 <button type="submit" class="sub">保存</button>
</form></div>
{group_card}
<div class="card"><h3 style="margin-top:0">タグ一覧とタグごとのメモ</h3>
<p class="small">案件ごとのメモとは別に、タグごとにメモを残せます。
メモのあるタグは、案件や条件から外れても一覧に残ります。
タグ名を変更するとメモも新しい名前に移り、同名タグと統合する場合は
両方のメモが連結されます。案件からタグを外してもメモは消えません。
メモを空欄で保存すると消えます。
グループごとのメモも同じように残せます。グループのメモは、
そのグループと下位グループの全てのタグで、タグごとのメモと
一緒に表示されます。
編集は通常表示で行い、メモごとの「マークダウンで表示」に
チェックすると、そのメモだけマークダウン表示に切り替わります。
チェックの状態はメモごとに記憶され、次に開いたときも同じ表示に
なります。案件画面やタグ・グループで絞り込んだ一覧・詳細検索でも、
空のメモを含めて枠が表示され、その場で編集できます。</p>
<div class="table-wrap"><table><tr><th>タグ</th><th>グループ</th><th>案件数</th><th></th><th>タグごとのメモ</th><th>名前の変更</th></tr>
{tag_rows or '<tr><td colspan="6">タグはまだありません。案件画面や案件一覧の一括タグ付けで付けられます。</td></tr>'}
</table></div>
<form method="post" action="/tags/memo" class="tag-memo-form" style="margin-top:12px">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <input type="hidden" name="memo_markdown_present" value="1">
 <p><label>新しいタグのメモ: タグ名 <input name="tag" list="known-tags" size="20" placeholder="例: 請求"></label></p>
 <div style='margin:8px 0'>{new_tag_memo_html}</div>
 <button type="submit" class="sub">メモを保存</button>
 <span class="small">まだ案件に付いていないタグでも、メモと一緒に一覧へ残ります。</span>
</form></div>
<div class="card"><h3 style="margin-top:0">スキャン時の自動タグ付け</h3>
<p class="small">条件に合う新しいメールを取り込んだとき、その案件へ自動でタグを付けます。
条件は詳細検索と同じように指定できます。
すでに取り込んだメールへは、下の「既存メールにも適用」でまとめて付けられます。
条件を複数登録すれば、1つの案件に複数のタグが付きます。</p>
<form method="post" action="/tags/rules/add">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p><label>付けるタグ <input name="tag" list="known-tags" placeholder="例: 請求" size="20" value="{esc(kept_value('rule', 'tag'))}"></label></p>
 <datalist id="known-tags">{tag_options}</datalist>
 <p>{cond_inputs_html(kept_cond('rule'))}</p>
 <p><label>ステータスも変更 <select name="set_status">
 <option value="">変更しない</option>
 {rule_status_options}</select></label>
 <span class="small">最初から完了にしたいメールなどに使えます</span></p>
 <button type="submit">条件を追加</button>
</form>
<div class="table-wrap"><table style="margin-top:12px"><tr><th>タグ</th><th>条件</th><th></th></tr>
{rule_rows or '<tr><td colspan="3">条件はまだありません。</td></tr>'}
</table></div>
<form method="post" action="/tags/rules/apply" style="margin-top:12px"
 onsubmit="return confirm('登録した条件を既存メールへ適用しますか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <div style="margin:1em 0">適用するタグ {apply_tag_checks}</div>
 <label>メール日付 <input type="date" name="date_from" value="{esc(kept_value('apply', 'date_from'))}"> 〜
 <input type="date" name="date_to" value="{esc(kept_value('apply', 'date_to'))}"></label>
 <label>ステータス <select name="status">{status_options_for('apply')}</select></label>
 <label>フォルダ名 <input name="folder" size="16" value="{esc(kept_value('apply', 'folder'))}"></label>
 <button type="submit" class="sub">既存メールにも適用</button>
 <span class="small">日付・ステータス・フォルダは空欄なら制限なしです。
 フォルダを指定した場合は条件側のフォルダより優先します。
 すでにタグもステータスも条件どおりの案件は変更せず、新着マークも
 消しません。条件に合う案件が{fmt_num(CONDITION_BULK_LIMIT)}件を
 超える場合は新しい順に上限件数分だけが対象になり、その旨を表示します。</span>
</form></div>
<div class="card"><h3 style="margin-top:0">条件に合う案件のタグを一括削除</h3>
<p class="small">条件に合う案件からタグを外します。削除するタグを指定すれば
そのタグだけを、空欄ならすべてのタグを外します。元に戻せません。</p>
<form method="post" action="/tags/remove-by-condition"
 onsubmit="return confirm('条件に合う案件のタグを削除します。元に戻せません。よろしいですか?')">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p>{cond_inputs_html(kept_cond('remove'))}</p>
 <p><label>メール日付 <input type="date" name="date_from" value="{esc(kept_value('remove', 'date_from'))}"> 〜
 <input type="date" name="date_to" value="{esc(kept_value('remove', 'date_to'))}"></label>
 <label>ステータス <select name="status">{status_options_for('remove')}</select></label></p>
 <p><label>削除するタグ <input name="remove_tags" list="known-tags"
 placeholder="空欄ならすべてのタグ" size="28" value="{esc(kept_value('remove', 'remove_tags'))}"></label>
 <button type="submit" class="sub">タグを一括削除</button></p>
</form></div>
<div class="card"><h3 style="margin-top:0">条件に合う案件の新着マークを一括削除</h3>
<p class="small">条件に合う案件の新着マークをまとめて消します。
まず対象件数を確認してから実行できます。元に戻せません。
メール日付は、条件に合うメールがその期間にある案件が対象です。
条件なしで期間だけの場合は、トップページの「期間で一括操作」を使ってください。</p>
<form method="post" action="/cases/clear-new-by-condition/preview">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <p>{cond_inputs_html(kept_cond('clear'))}</p>
 <p><label>メール日付 <input type="date" name="date_from" value="{esc(kept_value('clear', 'date_from'))}"> 〜
 <input type="date" name="date_to" value="{esc(kept_value('clear', 'date_to'))}"></label>
 <label>ステータス <select name="status">{status_options_for('clear')}</select></label></p>
 <p><button type="submit" class="sub">対象件数を確認</button></p>
</form></div>"""
            self.send_html(self.page(
                "タグ", content + self.bulk_poll_script()))

        def view_sources(self, params: dict,
                         preserved: dict | None = None):
            preserved = preserved or {}
            sources = store.list_sources()
            rows = []
            kept_edit = preserved or {}
            for source in sources:
                edit_name = (kept_edit.get("edit_name", source.name)
                             if kept_edit.get("edit_id") == source.id
                             else source.name)
                edit_path = (kept_edit.get("edit_path", source.path)
                             if kept_edit.get("edit_id") == source.id
                             else source.path)
                edit_exclude = (
                    kept_edit.get("edit_exclude", source.exclude_dirs)
                    if kept_edit.get("edit_id") == source.id
                    else source.exclude_dirs)
                rows.append(f"""
<tr><td>{esc(source.name)}{'' if source.enabled else ' <span class=badge>無効 (スキャン対象外)</span>'}</td><td>{esc(SOURCE_TYPES.get(source.type, source.type))}</td>
<td>
<form method="post" action="/sources/{source.id}/edit">
<input type="hidden" name="csrf" value="{app.csrf}">
<input type="hidden" name="expected_name" value="{esc(source.name)}">
<input type="hidden" name="expected_path" value="{esc(source.path)}">
<label class="small">名前 <input name="name" value="{esc(edit_name)}" size="18"></label><br>
<label class="small">パス <input name="path" value="{esc(edit_path)}" size="42"></label>
<button type="submit" class="sub">保存</button>
<div class="small">メールボックスを移動したときはパスを書き換えて保存してください。保存済みの原本参照も新しいパスへ付け替えます。</div>
</form>
<form method="post" action="/sources/{source.id}/exclude" style="margin-top:6px">
<input type="hidden" name="csrf" value="{app.csrf}">
<input type="hidden" name="expected_exclude" value="{esc(source.exclude_dirs)}">
<label class="small">除外するサブディレクトリ (1行に1つ)<br>
<textarea name="exclude_dirs" rows="2" cols="28">{esc(edit_exclude)}</textarea></label>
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
                f"<option value='{key}'"
                f"{' selected' if preserved.get('type') == key else ''}>"
                f"{label}</option>"
                for key, label in SOURCE_TYPES.items())
            scan_message = app.take_finished_message("scan_state")
            scan_note = (
                f"<div class='card' id='scan-note'"
                f"{'' if scan_message else ' style=display:none'}>"
                f"{esc(scan_message)}</div>")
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
                "<div class='table-wrap'><table "
                "style='margin-top:10px'><tr><th>ソース</th>"
                "<th>ディレクトリ</th><th>原本なし</th><th></th></tr>"
                + missing_rows + "</table></div>") if missing_rows else ""
            # The breakdown walks every database page, so it
            # is computed only on request and then cached;
            # opening this page no longer pays for it.
            info = store.db_info(
                breakdown=params.get("breakdown") == "1")
            if info["breakdown"]:
                when = ""
                if info["breakdown_at"]:
                    when = " (" + datetime.fromtimestamp(
                        info["breakdown_at"]).strftime(
                            "%Y/%m/%d %H:%M") + " 時点)"
                breakdown_html = (
                    f"<br>内訳の大きい順{esc(when)}: " + " / ".join(
                        f"{esc(name)} {fmt_bytes(size)}"
                        for name, size in info["breakdown"])
                    + " <a href='/sources?breakdown=1'>"
                      "内訳を更新</a>")
                diag = info.get("diagnostics") or {}
                if diag.get("total_bytes"):
                    def share(size):
                        return (f"{size * 100 / diag['total_bytes']:.1f}%")
                    breakdown_html += (
                        f"<br>索引合計 {fmt_bytes(diag['index_bytes'])}"
                        f" (DBの{share(diag['index_bytes'])}) / "
                        f"全文索引 {fmt_bytes(diag['fts_bytes'])}"
                        f" (DBの{share(diag['fts_bytes'])}) / "
                        f"件名・差出人索引 "
                        f"{fmt_bytes(diag['cover_bytes'])} / "
                        f"メール表 {fmt_bytes(diag['messages_bytes'])}"
                        f"<br>案件 {fmt_num(diag.get('cases', 0))} 件 / "
                        f"メール {fmt_num(diag.get('messages', 0))} 通 / "
                        f"件名の種類 "
                        f"{fmt_num(diag.get('distinct_subjects', 0))} / "
                        f"差出人の種類 "
                        f"{fmt_num(diag.get('distinct_senders', 0))}")
            else:
                breakdown_html = (
                    "<br><a href='/sources?breakdown=1'>"
                    "テーブルごとの内訳を表示</a>"
                    " (データベース全体を走査するため、"
                    "容量が大きいと時間がかかります)")
            bg_status = store.background_status()
            bg_note = (f"<div class='card' id='bg-note'>背景処理: "
                       f"{esc(bg_status['message'])}</div>")
            maint_message = app.take_finished_message("maint_state")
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
            backup = store.backup_info()
            ann = backup["annotations"]
            backup_message = (
                f"<p class='small'>{esc(backup['message'])}</p>"
                if backup["message"] else "")
            if self.is_loopback_client():
                backup_actions = f"""
<form method="post" action="/backup/annotations" class="inline">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <button type="submit" class="sub">注釈バックアップを今すぐ作る</button>
</form>
<a href="/export/annotations">注釈をJSONでダウンロード</a>"""
            else:
                backup_actions = (
                    "<p class='small'>バックアップ操作と"
                    "エクスポートはこのPCからだけできます。</p>")
            backup_html = f"""
<p class="small">メモ・タグ・ステータス・期限はこのデータベースにしかありません。
注釈バックアップ (メモ等だけ、gzip圧縮) は1日1回まで自動で作り、
{ANNOTATION_BACKUP_KEEP}世代を残します。メール本文や検索インデックスは
含まないので、ファイルは小さく済みます。保存先は data/backups
フォルダです。注釈エクスポートは復旧時の記録用で、
ワンクリックでは戻りません。データベース全体のバックアップは
自動では作りません。全体が必要な場合は、アプリを終了してから
data フォルダを自分でコピーしてください。</p>
<p class="small">注釈: {fmt_num(ann['count'])} 世代
{f"(最新 {esc(ann['latest'])}、{fmt_bytes(ann['bytes'])})" if ann['count'] else '(まだありません)'}</p>
{backup_message}
{backup_actions}"""
            content = f"""
{msg_note}{scan_note}{self.bulk_note_html()}{bg_note}{maint_note}{maint_card}
<div class="card"><h3 style="margin-top:0">バックアップと注釈エクスポート</h3>
{backup_html}
</div>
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
 <label>名前 <input name="name" placeholder="例: 仕事用 Sylpheed" value="{esc(preserved.get('name', ''))}"></label>
 <p><label>パス <input name="path" size="70" placeholder="メールデータのフォルダ (Outlookは .pst/.ost ファイルも可)" value="{esc(preserved.get('path', ''))}"></label></p>
 <p><label>除外するサブディレクトリ (1行に1つ、スキャン先からの相対パス)<br>
 <textarea name="exclude_dirs" rows="3" cols="50" placeholder="例: trash&#10;inbox/old">{esc(preserved.get('exclude_dirs', ''))}</textarea></label></p>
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
<div class="table-wrap"><table class="sources"><colgroup><col style="width:14%"><col style="width:11%"><col style="width:33%"><col style="width:28%"><col style="width:14%"></colgroup><tr><th>名前</th><th>種別</th><th>パス</th><th>最後のスキャン</th><th>操作</th></tr>
{''.join(rows) if rows else '<tr><td colspan="5">ソースがありません。</td></tr>'}
</table></div>
<script>
let prevScan = {'true' if app.scan_state['running'] else 'false'};
let prevMaint = {'true' if app.maint_state['running'] else 'false'};
let prevBg = {'true' if bg_status['running'] else 'false'};
let scanFinishedAt = {json.dumps(app.scan_state.get('finished_at'))};
let pollFailures = 0;
async function pollStatus(){{
  try {{
    const scanResponse = await fetch('/api/scan-status');
    if (!scanResponse.ok) throw new Error(scanResponse.status);
    const scan = await scanResponse.json();
    const maintResponse = await fetch('/api/maintenance-status');
    if (!maintResponse.ok) throw new Error(maintResponse.status);
    const maint = await maintResponse.json();
    pollFailures = 0;
    const bg = maint.background || {{}};
    const scanNote = document.getElementById('scan-note');
    if (scanNote && scan.message) {{
      scanNote.style.display = '';
      scanNote.textContent = scan.running
        ? scan.message + '(経過 ' + (scan.elapsed_text || scan.elapsed + '秒') + ')'
        : scan.message;
    }}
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
      (prevMaint && !maint.running) || (prevBg && !bg.running) ||
      (scan.finished_at && scan.finished_at !== scanFinishedAt);
    prevScan = scan.running; prevMaint = maint.running; prevBg = bg.running;
    if (finished) {{ location.reload(); return; }}
  }} catch (e) {{
    // A failed poll used to stop the updates silently; show
    // it and keep retrying.
    pollFailures += 1;
    const scanNote = document.getElementById('scan-note');
    if (scanNote) {{
      scanNote.style.display = '';
      scanNote.textContent = '状態を確認できませんでした。再試行します ('
        + pollFailures + '回目の失敗)。'
        + 'アプリが終了していないか確認してください。';
    }}
  }}
  setTimeout(pollStatus, 2000);
}}
pollStatus();
</script>"""
            self.send_html(self.page(
                "メールソース", content + self.bulk_poll_script()))

        def view_access(self, params: dict,
                        preserved: dict | None = None):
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
            error = params.get("error", "") or params.get("msg", "")
            error_note = (f"<div class='card'>{esc(error)}</div>" if error else "")
            preserved = preserved or {}
            if app.listening_external:
                timing_note = (
                    "現在すでに外部待ち受け中のため、追加は"
                    "即時有効です。削除も即時有効です "
                    "(待ち受け自体は再起動まで続きますが、"
                    "削除したIPは403になります)。")
            else:
                timing_note = (
                    "現在はこのPCだけの待ち受けのため、"
                    "外部IPの追加はアプリの再起動後に"
                    "有効になります。削除は即時有効です。")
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
端末1台分だけの登録で十分です (開くときのURLはこのPCのIPアドレスで、
許可判定は接続元の端末IPで行います。範囲を広げる必要はありません)。
CIDR表記(例: 192.168.1.0/24)も使えます。IPv6アドレスも登録でき、
その場合は http://[このPCのIPv6アドレス]:{DEFAULT_PORT}/ の形で開きます。
{esc(timing_note)}
許可したIPからは認証なしで開けるようになるため、信頼できる端末だけを登録してください。</p>
<form method="post" action="/access/add">
 <input type="hidden" name="csrf" value="{app.csrf}">
 <label>IPアドレス <input name="network" placeholder="例: 192.168.1.10" size="24" required value="{esc(preserved.get('network', ''))}"></label>
 <label>メモ <input name="note" placeholder="例: ノートPC" size="24" value="{esc(preserved.get('note', ''))}"></label>
 <button type="submit">追加</button>
</form></div>
<div class="table-wrap"><table><tr><th>許可IP / ネットワーク</th><th>メモ</th><th>追加日</th><th>操作</th></tr>
{''.join(rows) if rows else '<tr><td colspan="4">許可IPはありません(このPCからのみ開けます)。</td></tr>'}
</table></div>"""
            self.send_html(self.page("アクセス許可IP", content))

        def download_annotations(self):
            if not self.is_loopback_client():
                self.send_html(self.page(
                    "エラー",
                    "<div class='card'>この操作はこのPCからだけ"
                    "できます。</div>"), 403)
                return
            data = json.dumps(
                store.annotation_payload(), ensure_ascii=False,
                indent=1).encode("utf-8")
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
            self.send_response(200)
            self.send_header(
                "Content-Type", "application/json; charset=utf-8")
            self.send_header(
                "Content-Disposition",
                f"attachment; filename=annotations-{stamp}.json")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def download_attachment(self, message_id: int, index: int):
            locations = [loc for loc in store.message_locations(message_id) if loc["present"]]
            message = store.get_message(message_id)
            stored = dict(message) if message is not None else None
            result = None
            broken_locator = ""
            for loc in locations:
                locator, locator_error = parse_locator(
                    loc["locator_json"])
                if locator_error:
                    broken_locator = locator_error
                    continue
                try:
                    result = read_original_attachment(
                        locator, index, stored=stored)
                except SourceError:
                    result = None
                if result:
                    break
            if not result:
                if store.original_status(message_id)["status"] \
                        == "mismatch":
                    note = ("原本参照が別のメールを指している"
                            "可能性があるため、添付を取り出し"
                            "ませんでした。通常スキャンで場所を"
                            "更新してください。")
                elif broken_locator:
                    note = (broken_locator + "。記録は上書き"
                            "していません。通常スキャンで場所を"
                            "更新してください。")
                else:
                    note = ("原本から添付を取り出せませんでした。"
                            "再スキャンして場所を更新してください。")
                self.send_html(self.page(
                    "添付なし", f"<div class='card'>{note}</div>"), 404)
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
            original = store.original_status(message_id)
            raw = original["raw"] \
                if original["status"] == "matched" else None
            if not raw:
                if original["status"] == "mismatch":
                    note = ("原本参照が別のメールを指している"
                            "可能性があるため、保存しませんでした。"
                            "通常スキャンで場所を更新してください。")
                else:
                    note = "原本が見つかりません。"
                self.send_html(self.page(
                    "原本なし", f"<div class='card'>{note}</div>"), 404)
                return
            self.send_response(200)
            self.send_header("Content-Type", "message/rfc822")
            self.send_header("Content-Disposition",
                             f"attachment; filename=message-{message_id}.eml")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

        # -- POST -----------------------------------------------------------
        # Destructive and bulk operations refused while a manual
        # scan or optimization is running; the store enforces
        # the same rule, this layer turns the refusal into a
        # message on the right page.  An automatic (periodic)
        # quick scan does not refuse them: the store stops it
        # and waits, then the operation proceeds.
        _EXCLUSIVE_POST = re.compile(
            r"/sources/add|/sources/\d+/(edit|exclude|delete)"
            r"|/messages/delete-missing(-folder)?"
            r"|/message/\d+/delete-missing"
            r"|/case/\d+/split|/cases/merge"
            r"|/tags/rules/apply|/tags/remove-by-condition"
            r"|/tags/rename"
            r"|/cases/clear-new-by-condition"
            r"|/cases/bulk-status-by-date"
            r"|/cases/clear-new-by-period")

        def bulk_note_html(self) -> str:
            message = app.take_finished_message("bulk_state")
            return (f"<div class='card' id='bulk-note'"
                    f"{'' if message else ' style=display:none'}>"
                    f"{esc(message)}</div>")

        def bulk_poll_script(self) -> str:
            return f"""
<script>
let prevBulk = {'true' if app.bulk_state['running'] else 'false'};
async function pollBulk(){{
  try {{
    const r = await fetch('/api/bulk-status');
    if (!r.ok) throw new Error(r.status);
    const bulk = await r.json();
    const note = document.getElementById('bulk-note');
    if (note && bulk.message) {{
      note.style.display = '';
      note.textContent = bulk.running
        ? bulk.message + '(経過 ' + (bulk.elapsed_text || '') + ')'
        : bulk.message;
    }}
    if (prevBulk && !bulk.running) {{ location.reload(); return; }}
    prevBulk = bulk.running;
  }} catch (e) {{}}
  setTimeout(pollBulk, 2000);
}}
pollBulk();
</script>"""

        def run_bulk(self, label: str, work):
            """Run one bulk operation with visible progress.

            work(progress) returns the completion message.  The
            operation still finishes in this request, but its
            chunk progress is visible from other tabs through
            /api/bulk-status and the note on the tags/sources
            pages, instead of nothing being visible until the
            redirect."""
            app.begin_bulk(label)
            try:
                message = work(app.bulk_progress_callback())
            except BaseException as exc:
                app.end_bulk(f"{label}に失敗しました: {exc}",
                             ok=False)
                raise
            app.end_bulk(message)
            return message

        def save_attachments_redirect(self, case_id, form,
                                      save, empty_message,
                                      fallback_key="case"):
            """Choose a folder, save attachments, report.

            save(directory, progress) does the saving for a
            whole case or for one mail.  A typed directory
            (the fallback form shown after a dialog failure)
            is used as given;
            otherwise the OS folder dialog opens on this PC
            and this request waits for the choice.  The
            dialog and the file writing both happen on the
            PC running the app, so an allowed device may
            not start this: only a browser on this PC can.
            """
            def back(message, fallback=False):
                target = (f"/case/{case_id}?msg="
                          + urllib.parse.quote(message))
                if fallback:
                    # The dialog could not be opened: come
                    # back with the typed-directory form
                    # shown under the button that was pressed.
                    target += ("&save_fallback="
                               + urllib.parse.quote(fallback_key))
                self.redirect(target)

            if not self.is_loopback_client():
                back("添付ファイルの保存は、このPCから"
                     "開いているときだけできます")
                return
            directory = form.get("directory", "").strip()
            if not directory:
                try:
                    directory = choose_directory_dialog(
                        store.get_setting(
                            "attachment_save_dir", ""))
                except ValueError as exc:
                    back(f"保存できませんでした: {exc}",
                         fallback=True)
                    return
                if directory is None:
                    back("添付ファイルの保存を"
                         "キャンセルしました")
                    return
            result = {}

            def work(progress):
                result.update(save(directory, progress))
                return "添付ファイルの保存が終わりました"

            try:
                self.run_bulk("添付ファイルの保存", work)
            except ValueError as exc:
                back(f"保存できませんでした: {exc}")
                return
            store.set_setting(
                "attachment_save_dir", result["directory"])
            message = (
                f"添付ファイルを {fmt_num(len(result['saved']))} 件"
                f"保存しました: {result['directory']}")
            if result["skipped"]:
                names = "、".join(result["skipped"][:10])
                if len(result["skipped"]) > 10:
                    names += " ほか"
                message += (
                    f"。原本が見つからないなどして "
                    f"{fmt_num(len(result['skipped']))} 件を"
                    f"飛ばしました: {names}")
            if not result["total"]:
                message = empty_message
            back(message)

        def _busy_redirect(self, path: str, message: str):
            if path.startswith(("/sources", "/messages")):
                target = "/sources"
            elif path.startswith("/tags") or \
                    path == "/cases/clear-new-by-condition":
                target = "/tags"
            else:
                target = "/"
            self.redirect(target + "?msg="
                          + urllib.parse.quote(message))

        def do_POST(self):
            self._response_started = False
            path = urllib.parse.urlparse(self.path).path
            try:
                self._do_post_inner()
            except BusyOperationError as exc:
                if getattr(self, "_response_started", False):
                    self.close_connection = True
                else:
                    self._busy_redirect(path, str(exc))
            except (BrokenPipeError, ConnectionResetError):
                self.close_connection = True
            except Exception as exc:
                self.handle_unexpected(exc)

        def _do_post_inner(self):
            if not self.guard_access():
                return
            multi = self.read_form_multi()
            form = {k: v[0] for k, v in multi.items()}
            if not self.check_csrf(form):
                # The usual cause is a tab opened before the app
                # restarted: its form still carries the old
                # token.  Reloading the page fixes it; say so
                # instead of a bare refusal.
                self.send_error_page(
                    403, "送信できませんでした",
                    "画面の有効期限が切れています。アプリを再起動した"
                    "後に、再起動前のタブから送信した場合に起きます。"
                    "この操作は実行されていません。ページを再読み込み"
                    "してから、もう一度操作してください。")
                return
            path = urllib.parse.urlparse(self.path).path
            if self._EXCLUSIVE_POST.fullmatch(path):
                # The store refuses these too; checking the app
                # state here also covers the moment after a scan
                # or optimization was started but before the
                # store claim lands.  An automatic scan is let
                # through to the store, which stops it first.
                if app.scan_state["running"] and not \
                        app.scan_state.get("automatic"):
                    self._busy_redirect(
                        path,
                        "スキャン中はこの操作を実行できません。"
                        "スキャンが終わってから実行してください。")
                    return
                if app.maint_state["running"]:
                    self._busy_redirect(
                        path,
                        "最適化中はこの操作を実行できません。"
                        "最適化が終わってから実行してください。")
                    return
            if path == "/scan":
                try:
                    scan_source_id = int(form.get("source_id") or 0)
                except ValueError:
                    scan_source_id = -1
                if scan_source_id < 0:
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        "スキャン対象の指定が不正です"))
                elif scan_source_id and store.get_source(
                        scan_source_id) is None:
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        "スキャン対象のメールソースが見つかりません。"
                        "すでに削除されている可能性があります"))
                elif not app.start_scan(scan_source_id,
                                      quick=form.get("quick") == "1"):
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        "スキャン、最適化、または一括操作の実行中です。"
                        "終わってから実行してください"))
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
                except ValueError as exc:
                    self.view_sources(
                        {"msg": f"追加できませんでした: {exc}"},
                        preserved={
                            "type": form.get("type", ""),
                            "name": form.get("name", ""),
                            "path": form.get("path", ""),
                            "exclude_dirs":
                                form.get("exclude_dirs", "")})
                    return
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    "メールソースを追加しました。"
                    "スキャンを押すと取り込まれます"))
            elif re.fullmatch(r"/sources/\d+/edit", path):
                current_source = store.get_source(
                    int(path.split("/")[2]))
                if current_source is not None and (
                        form.get("expected_name") is not None
                        and (current_source.name
                             != form["expected_name"]
                             or current_source.path
                             != form.get("expected_path", ""))
                        and (current_source.name
                             != form.get("name", "").strip()
                             or current_source.path
                             != form.get("path", "").strip())):
                    self.view_sources(
                        {"msg": "保存しませんでした。このソースは"
                                "別のタブや端末で変更されています "
                                f"(現在の名前: {current_source.name}、"
                                f"パス: {current_source.path})。"
                                "入力内容はそのまま残しています。"
                                "もう一度保存すると上書きします"},
                        preserved={
                            "edit_id": current_source.id,
                            "edit_name": form.get("name", ""),
                            "edit_path": form.get("path", "")})
                    return
                try:
                    result = {}
                    def work(progress):
                        result["rewritten"] = store.update_source(
                            int(path.split("/")[2]),
                            form.get("name", ""), form.get("path", ""),
                            progress=progress)
                        return "原本参照の付け替えが終わりました"
                    self.run_bulk("原本参照の付け替え", work)
                    rewritten = result["rewritten"]
                    message = (
                        f"ソースを保存しました。原本参照 "
                        f"{fmt_num(rewritten)} 件を"
                        "新しいパスへ付け替えました")
                    warnings = getattr(
                        store, "last_update_warnings", [])
                    if warnings:
                        message += "。" + "。".join(warnings)
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        message))
                except ValueError as exc:
                    self.view_sources(
                        {"msg": f"保存できませんでした: {exc}"},
                        preserved={
                            "edit_id": int(path.split("/")[2]),
                            "edit_name": form.get("name", ""),
                            "edit_path": form.get("path", "")})
            elif re.fullmatch(r"/sources/\d+/exclude", path):
                current_source = store.get_source(
                    int(path.split("/")[2]))
                if current_source is not None and \
                        form.get("expected_exclude") is not None \
                        and current_source.exclude_dirs \
                        != form["expected_exclude"] \
                        and current_source.exclude_dirs != "\n".join(
                            parse_exclude_dirs(
                                form.get("exclude_dirs", ""))):
                    self.view_sources(
                        {"msg": "保存しませんでした。除外設定は"
                                "別のタブや端末で変更されています。"
                                "入力内容はそのまま残しています。"
                                "もう一度保存すると上書きします"},
                        preserved={
                            "edit_id": current_source.id,
                            "edit_exclude":
                                form.get("exclude_dirs", "")})
                    return
                try:
                    store.set_source_exclude_dirs(
                        int(path.split("/")[2]),
                        form.get("exclude_dirs", ""))
                except ValueError as exc:
                    self.view_sources(
                        {"msg": f"保存できませんでした: {exc}"},
                        preserved={
                            "edit_id": int(path.split("/")[2]),
                            "edit_exclude":
                                form.get("exclude_dirs", "")})
                    return
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    "除外するサブディレクトリを保存しました。"
                    "次回の通常スキャンから有効です"))
            elif re.fullmatch(r"/sources/\d+/delete", path):
                try:
                    self.run_bulk(
                        "ソース削除",
                        lambda progress: (
                            store.delete_source(
                                int(path.split("/")[2]),
                                progress=progress),
                            "ソースを削除しました")[1])
                except ValueError as exc:
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        f"削除できませんでした: {exc}"))
                    return
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    "ソースを削除しました。案件データは残っています"))
            elif re.fullmatch(r"/case/\d+/update", path):
                case_id = int(path.split("/")[2])
                tags_value = format_tags(
                    multi.get("tag_check", []) + [form.get("tags_new", ""),
                                                  form.get("tags", "")])
                override = {
                    "status": form.get("status", ""),
                    "priority": form.get("priority", ""),
                    "due_date": form.get("due_date", ""),
                    "memo": form.get("memo", ""),
                    "label": form.get("label", ""),
                    "tags": multi.get("tag_check", []),
                    "tags_new": form.get("tags_new", ""),
                }
                try:
                    store.update_case(
                        case_id, form.get("status", ""),
                        form.get("priority", ""),
                        form.get("due_date", ""),
                        form.get("memo", ""), tags_value,
                        expected_token=form.get("edit_token")
                        or None, label=form.get("label", ""))
                except ConflictError as exc:
                    self.view_case(
                        case_id, {}, override=override,
                        conflict_current=exc.current, status=409)
                    return
                except ValueError as exc:
                    self.view_case(
                        case_id, {"msg": f"保存できませんでした: {exc}"},
                        override=override, status=400)
                    return
                self.redirect(f"/case/{case_id}?msg="
                              + urllib.parse.quote("保存しました"))
            elif re.fullmatch(r"/case/\d+/save-attachments", path):
                case_id = int(path.split("/")[2])
                if store.get_case(case_id) is None:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "対象の案件が見つかりません"))
                    return
                self.save_attachments_redirect(
                    case_id, form,
                    lambda directory, progress:
                        store.save_case_attachments(
                            case_id, directory,
                            progress=progress),
                    "この案件に添付ファイルはありません")
            elif re.fullmatch(
                    r"/message/\d+/save-attachments", path):
                message_id = int(path.split("/")[2])
                message = store.get_message(message_id)
                if message is None:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "対象のメールが見つかりません。"
                        "すでに削除されている可能性があります"))
                    return
                self.save_attachments_redirect(
                    int(message["case_id"]), form,
                    lambda directory, progress:
                        store.save_message_attachments(
                            message_id, directory,
                            progress=progress),
                    "このメールに添付ファイルはありません",
                    fallback_key=f"message-{message_id}")
            elif path == "/settings/auto-quick-scan":
                try:
                    minutes = int(form.get("minutes") or "")
                except ValueError:
                    minutes = 0
                if not 1 <= minutes <= 1440:
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        "定期クイックスキャンの間隔は1〜1440分で"
                        "指定してください。保存していません"))
                    return
                store.set_setting("auto_quick_scan",
                                  "1" if form.get("enabled") else "0")
                store.set_setting("auto_quick_scan_minutes", str(minutes))
                app.reset_auto_scan_timer()
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    f"定期クイックスキャンを"
                    f"{'有効' if form.get('enabled') else '無効'}にしました"
                    f" (間隔 {minutes} 分)"))
            elif path == "/messages/delete-missing":
                result = {}
                def work(progress):
                    result["counts"] = store.delete_missing_messages(
                        progress=progress)
                    return "原本なしメールの削除が終わりました"
                self.run_bulk("原本なしメール削除", work)
                deleted, cases_deleted = result["counts"]
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    f"原本のなくなったメール {fmt_num(deleted)} 通と、"
                    f"空になった案件 {fmt_num(cases_deleted)} 件を削除しました"))
            elif path == "/messages/delete-missing-folder":
                try:
                    source_id = int(form.get("source_id") or 0)
                except ValueError:
                    source_id = 0
                folder_path = form.get("folder_path", "")
                if store.get_source(source_id) is None:
                    self.redirect("/sources?msg=" + urllib.parse.quote(
                        "対象のメールソースが見つかりません。"
                        "すでに削除されている可能性があります"))
                    return
                result = {}
                def work(progress):
                    result["counts"] = \
                        store.delete_missing_in_folder(
                            source_id, folder_path,
                            progress=progress)
                    return "原本なしメールの削除が終わりました"
                self.run_bulk("原本なしメール削除", work)
                deleted, cases_deleted = result["counts"]
                self.redirect("/sources?msg=" + urllib.parse.quote(
                    f"{folder_path} の原本なしメール {fmt_num(deleted)} 通と、"
                    f"空になった案件 {fmt_num(cases_deleted)} 件を削除しました"))
            elif re.fullmatch(r"/message/\d+/delete-missing", path):
                message_id = int(path.split("/")[2])
                if store.get_message(message_id) is None:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "対象のメールが見つかりません。"
                        "すでに削除されている可能性があります"))
                    return
                deleted, case_id = store.delete_missing_message(
                    message_id)
                if deleted and case_id is not None:
                    self.redirect(f"/case/{case_id}?msg="
                                  + urllib.parse.quote(
                                      "メールの記録を削除しました"))
                elif deleted:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "メールと、空になった案件を削除しました"))
                else:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "原本があるため削除しませんでした"))
            elif re.fullmatch(r"/cases/\d+/(priority|due)", path):
                case_id = int(path.split("/")[2])
                if store.get_case(case_id) is None:
                    self.send_html("対象の案件が見つかりません",
                                   status=404)
                    return
                try:
                    if path.endswith("/priority"):
                        ok = store.update_case_priority(
                            case_id, form.get("value", ""),
                            expected=form.get("expected"))
                    else:
                        ok = store.update_case_due(
                            case_id, form.get("value", ""),
                            expected=form.get("expected"))
                except ConflictError as exc:
                    self.send_html(str(exc), status=409)
                    return
                if ok:
                    self.send_html("ok")
                else:
                    self.send_html(
                        "値が不正です。優先度は高・中・低、"
                        "期限は日付で指定してください",
                        status=400)
            elif re.fullmatch(r"/cases/\d+/clear-new", path):
                case_id = int(path.split("/")[2])
                if store.get_case(case_id) is None:
                    self.send_html("対象の案件が見つかりません",
                                   status=404)
                    return
                store.clear_new_flag(case_id)
                self.send_html("ok")
            elif re.fullmatch(r"/cases/\d+/tags", path):
                case_id = int(path.split("/")[2])
                expected_tags = None
                if form.get("expected") is not None:
                    try:
                        expected_tags = json.loads(form["expected"])
                    except ValueError:
                        expected_tags = None
                try:
                    saved = store.update_case_tags(
                        case_id,
                        multi.get("tag", [])
                        + [form.get("new_tags", "")],
                        expected=expected_tags)
                except ConflictError as exc:
                    self.send_html(str(exc), status=409)
                    return
                except ValueError as exc:
                    self.send_html(str(exc), status=404)
                    return
                if saved is None:
                    self.send_html("対象の案件が見つかりません",
                                   status=404)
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
                ajax = "value" in form
                new_status = form.get(
                    "value", form.get(f"row_status_{case_id}", ""))
                if store.get_case(case_id) is None:
                    if ajax:
                        self.send_html("対象の案件が見つかりません",
                                       status=404)
                    else:
                        self.redirect("/?msg=" + urllib.parse.quote(
                            "対象の案件が見つかりません"))
                    return
                try:
                    if ajax:
                        store._check_expected(
                            case_id, "status",
                            form.get("expected"), new_status)
                    store.bulk_update_status([case_id], new_status)
                except ConflictError as exc:
                    self.send_html(str(exc), status=409)
                    return
                except ValueError as exc:
                    if ajax:
                        self.send_html(str(exc), status=400)
                    else:
                        self.redirect("/?msg=" + urllib.parse.quote(
                            str(exc)))
                    return
                if ajax:
                    self.send_html("ok")
                    return
                referer = self.headers.get("Referer", "")
                parsed_ref = urllib.parse.urlparse(referer)
                back = (parsed_ref.path
                        + (f"?{parsed_ref.query}" if parsed_ref.query else "")
                        if parsed_ref.path == "/" else "/")
                self.redirect(back)
            elif path == "/cases/bulk-status":
                case_ids = [int(v) for v in multi.get("case_id", [])
                            if v.isascii() and v.isdigit()]
                if not case_ids:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "案件にチェックを入れてください"))
                    return
                if form.get("status", "") not in STATUSES:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        f"ステータスが不正です: "
                        f"{form.get('status', '')}"))
                    return
                result = {}
                def work(progress):
                    result["changed"] = store.bulk_update_status(
                        case_ids, form.get("status", ""),
                        progress=progress)
                    return "ステータス一括変更が終わりました"
                self.run_bulk("ステータス一括変更", work)
                changed = result["changed"]
                self.redirect("/?msg=" + urllib.parse.quote(
                    f"{fmt_num(changed)} 件のステータスを「{status_label(form.get('status', ''), store.status_labels())}」に変更しました"))
            elif path == "/cases/bulk-tags":
                case_ids = [int(v) for v in multi.get("case_id", [])
                            if v.isascii() and v.isdigit()]
                tags_value = parse_tags([form.get("bulk_tag", ""),
                                         form.get("bulk_tags_new", "")])
                if not case_ids or not tags_value:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "案件にチェックを入れて、タグを選ぶか入力してください"))
                    return
                remove = form.get("tag_action") == "remove"
                result = {}
                def work(progress):
                    result["changed"] = store.bulk_update_tags(
                        case_ids, tags_value, remove=remove,
                        progress=progress)
                    return "タグ一括変更が終わりました"
                self.run_bulk("タグ一括変更", work)
                changed = result["changed"]
                verb = "外しました" if remove else "付けました"
                self.redirect("/?msg=" + urllib.parse.quote(
                    f"{fmt_num(changed)} 件の案件でタグ"
                    f"「{format_tags(tags_value)}」を{verb}"))
            elif re.fullmatch(r"/case/\d+/split", path):
                case_id = int(path.split("/")[2])
                if store.get_case(case_id) is None:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "対象の案件が見つかりません"))
                    return
                result = {}
                def work(progress):
                    result["created"] = store.split_case(
                        case_id, progress=progress)
                    return "案件分割が終わりました"
                try:
                    self.run_bulk("案件分割", work)
                except ValueError as exc:
                    self.redirect(
                        f"/case/{case_id}?msg="
                        + urllib.parse.quote(str(exc)))
                    return
                created = result["created"]
                if created:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        f"{fmt_num(created)} 件の案件に分けました"))
                else:
                    self.redirect(
                        f"/case/{case_id}?msg="
                        + urllib.parse.quote(
                            "分ける対象がありませんでした。"
                            "すべてのメールがIn-Reply-Toや"
                            "Referencesで辿れるため、"
                            "分割していません"))
            elif path == "/cases/merge":
                case_ids = [int(v) for v in multi.get("case_id", [])
                            if v.isascii() and v.isdigit()]
                result = {}
                def work(progress):
                    result["merged"] = store.merge_cases(
                        case_ids, progress=progress)
                    return "案件統合が終わりました"
                self.run_bulk("案件統合", work)
                merged_id = result["merged"]
                if merged_id is None:
                    existing = [i for i in case_ids
                                if store.get_case(i) is not None]
                    if len(case_ids) >= 2 and len(existing) < 2:
                        message = (
                            "チェックした案件の一部が見つかり"
                            "ません。すでに削除または統合されて"
                            "いる可能性があります")
                    else:
                        message = ("まとめる案件を2件以上"
                                   "チェックしてください")
                    self.redirect("/?msg=" + urllib.parse.quote(
                        message))
                else:
                    self.redirect(f"/case/{merged_id}")
            elif path == "/tags/top":
                chosen = (multi.get("top_tag", [])
                          + parse_tags(form.get("top_tag_select", ""))
                          + parse_tags(form.get("top_tags_new", "")))
                store.set_setting("top_tags", format_tags(
                    list(dict.fromkeys(chosen))))
                known_groups = {g["id"]
                                for g in store.list_tag_groups()}
                chosen_groups = []
                for value in multi.get("top_group", []):
                    if value.isascii() and value.isdigit() \
                            and int(value) in known_groups \
                            and int(value) not in chosen_groups:
                        chosen_groups.append(int(value))
                store.set_setting(
                    "top_tag_groups",
                    ",".join(str(gid) for gid in chosen_groups))
                self.redirect("/tags?msg=" + urllib.parse.quote(
                    "トップページに表示するタグとグループを"
                    "保存しました"))
            elif path == "/tags/rename":
                old_tag = form.get("old_tag", "")
                new_tag = form.get("new_tag", "").strip()
                try:
                    result = store.rename_tag(old_tag, new_tag)
                    message = (
                        f"タグ「{old_tag}」を「{new_tag}」に"
                        f"変更しました"
                        f"({fmt_num(result['cases'])} 件の案件"
                        + (f"、自動タグ付け条件 "
                           f"{fmt_num(result['rules'])} 件"
                           if result["rules"] else "")
                        + "に反映"
                        + ("、同名タグと統合" if result["merged"]
                           else "")
                        + ")")
                except BusyOperationError:
                    raise
                except ValueError as exc:
                    message = f"変更できませんでした: {exc}"
                self.redirect("/tags?msg="
                              + urllib.parse.quote(message))
            elif path == "/tags/memo":
                # The tags page form redirects back there;
                # the in-place editors elsewhere post with
                # ajax=1 and stay on their page, so unsaved
                # edits around them survive the save.
                tag = form.get("tag", "").strip()
                ajax = form.get("ajax") == "1"
                try:
                    saved = store.set_tag_memo(
                        tag, form.get("memo", ""),
                        markdown=(
                            bool(form.get("memo_markdown"))
                            if form.get(
                                "memo_markdown_present")
                            else None))
                    message = (
                        f"タグ「{tag}」のメモを保存しました"
                        if saved else
                        f"タグ「{tag}」のメモを消しました")
                except ValueError as exc:
                    if ajax:
                        self.send_html(
                            f"保存できませんでした: {exc}",
                            status=400)
                        return
                    message = f"保存できませんでした: {exc}"
                if ajax:
                    self.send_html(message)
                    return
                self.redirect("/tags?msg="
                              + urllib.parse.quote(message))
            elif path == "/tags/groups/memo":
                # Same shape as the tag memo save: the
                # in-place editors post with ajax=1 and stay
                # on their page.
                ajax = form.get("ajax") == "1"
                try:
                    group_id = int(form.get("group_id") or 0)
                except (TypeError, ValueError):
                    group_id = 0
                label = store.tag_group_path(group_id)
                try:
                    saved = store.set_tag_group_memo(
                        group_id, form.get("memo", ""))
                    message = (
                        f"グループ「{label}」のメモを"
                        "保存しました" if saved else
                        f"グループ「{label}」のメモを"
                        "消しました")
                except ValueError as exc:
                    if ajax:
                        self.send_html(
                            f"保存できませんでした: {exc}",
                            status=400)
                        return
                    message = f"保存できませんでした: {exc}"
                if ajax:
                    self.send_html(message)
                    return
                self.redirect("/tags?msg="
                              + urllib.parse.quote(message))
            elif path == "/tags/groups/add":
                try:
                    store.create_tag_group(
                        form.get("name", ""),
                        int(form.get("parent_id") or 0))
                    message = "タググループを作りました"
                except (ValueError, TypeError) as exc:
                    message = f"作れませんでした: {exc}"
                self.redirect("/tags?msg="
                              + urllib.parse.quote(message))
            elif re.fullmatch(r"/tags/groups/\d+/update", path):
                try:
                    store.update_tag_group(
                        int(path.split("/")[3]),
                        form.get("name", ""),
                        int(form.get("parent_id") or 0))
                    message = "タググループを保存しました"
                except (ValueError, TypeError) as exc:
                    message = f"保存できませんでした: {exc}"
                self.redirect("/tags?msg="
                              + urllib.parse.quote(message))
            elif re.fullmatch(r"/tags/groups/\d+/delete", path):
                if store.delete_tag_group(
                        int(path.split("/")[3])):
                    message = (
                        "タググループを削除しました。タグ自体は"
                        "残っています。"
                        "このグループのメモは消えました")
                else:
                    message = (
                        "グループが見つかりません。すでに削除"
                        "されている可能性があります")
                self.redirect("/tags?msg="
                              + urllib.parse.quote(message))
            elif path == "/tags/groups/assign":
                try:
                    moved = store.assign_tags_to_group(
                        multi.get("group_tag", []),
                        int(form.get("group_id") or 0))
                    message = f"{moved}個のタグを移動しました"
                except (ValueError, TypeError) as exc:
                    message = f"移動できませんでした: {exc}"
                self.redirect("/tags?msg="
                              + urllib.parse.quote(message))
            elif path == "/tags/rules/add":
                try:
                    store.add_tag_rule_cond(
                        form.get("tag", ""), cond_from_form(form),
                        set_status=form.get("set_status", ""))
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        "自動タグ付けの条件を追加しました。"
                        "次回スキャンで新しいメールに適用されます"))
                except ValueError as exc:
                    self.view_tags(
                        {"msg": f"追加できませんでした: {exc}。"
                                "入力内容はそのまま残しています"},
                        preserved={"kind": "rule", "values": form})
            elif re.fullmatch(r"/tags/rules/\d+/delete", path):
                if store.delete_tag_rule(int(path.split("/")[3])):
                    message = "自動タグ付けの条件を削除しました"
                else:
                    message = ("対象の条件が見つかりません。"
                               "すでに削除されている可能性があります")
                self.redirect("/tags?msg=" + urllib.parse.quote(
                    message))
            elif path == "/tags/rules/apply":
                if not multi.get("apply_tag"):
                    self.view_tags(
                        {"msg": "適用するタグを選んでください。"
                                "入力内容はそのまま残しています"},
                        preserved={"kind": "apply", "values": form,
                                   "multi": multi})
                    return
                bulk_meta: dict = {}
                result = {}
                def work(progress):
                    result["changed"] = \
                        store.apply_tag_rules_to_existing(
                            date_from=form.get("date_from", ""),
                            date_to=form.get("date_to", ""),
                            status=form.get("status", ""),
                            folder=form.get("folder", ""),
                            tags=multi.get("apply_tag", []),
                            meta=bulk_meta, progress=progress)
                    return "自動タグ付けの適用が終わりました"
                try:
                    self.run_bulk("自動タグ付け適用", work)
                except ValueError as exc:
                    self.view_tags(
                        {"msg": f"適用できませんでした: {exc}。"
                                "入力内容はそのまま残しています"},
                        preserved={"kind": "apply", "values": form,
                                   "multi": multi})
                    return
                changed = result["changed"]
                cap_note = (""
                    if not bulk_meta.get("truncated") else
                    f" 条件に合う案件が上限"
                    f"{fmt_num(CONDITION_BULK_LIMIT)}件を超えたため、"
                    "新しい順に上限件数分だけが対象です。"
                    "条件を絞って残りにも実行してください。")
                self.redirect("/tags?msg=" + urllib.parse.quote(
                    f"既存メールへ適用し、{fmt_num(changed)} 件の案件に"
                    f"タグを付けました。{cap_note}"))
            elif path == "/tags/remove-by-condition":
                bulk_meta = {}
                try:
                    result = {}
                    def work(progress):
                        result["changed"] = \
                            store.remove_tags_by_condition(
                                cond_from_form(form),
                                tags=form.get("remove_tags", ""),
                                date_from=form.get("date_from", ""),
                                date_to=form.get("date_to", ""),
                                status=form.get("status", ""),
                                meta=bulk_meta, progress=progress)
                        return "タグ一括削除が終わりました"
                    self.run_bulk("タグ一括削除", work)
                    changed = result["changed"]
                    cap_note = (""
                        if not bulk_meta.get("truncated") else
                        f" 条件に合う案件が上限"
                        f"{fmt_num(CONDITION_BULK_LIMIT)}件を超えたため、"
                        "新しい順に上限件数分だけが対象です。"
                        "条件を絞って残りにも実行してください。")
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        f"{fmt_num(changed)} 件の案件からタグを"
                        f"削除しました。{cap_note}"))
                except ValueError as exc:
                    self.view_tags(
                        {"msg": f"削除できませんでした: {exc}。"
                                "入力内容はそのまま残しています"},
                        preserved={"kind": "remove",
                                   "values": form})
            elif path == "/cases/clear-new-by-condition/preview":
                cond = cond_from_form(form)
                try:
                    counts = store.count_new_flag_by_condition(
                        cond, date_from=form.get("date_from", ""),
                        date_to=form.get("date_to", ""),
                        status=form.get("status", ""))
                except ValueError as exc:
                    self.view_tags(
                        {"msg": f"確認できませんでした: {exc}。"
                                "入力内容はそのまま残しています"},
                        preserved={"kind": "clear",
                                   "values": form})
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
                        f" / ステータス {status_label(form['status'], store.status_labels())}")
                content = f"""
<div class="card"><h3 style="margin-top:0">新着マークの一括削除の確認</h3>
<p>条件: {summary}</p>
<p>条件に合う案件は {fmt_num(counts['matched'])} 件で、
そのうち新着マークが付いているのは {fmt_num(counts['new_cases'])} 件です。
{'条件に合う案件が上限' + fmt_num(CONDITION_BULK_LIMIT) + '件を超えたため、新しい順に上限件数分だけが対象です。実際はこれより多く一致しています。条件を絞って残りにも実行してください。' if counts.get('truncated') else ''}</p>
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
                bulk_meta = {}
                try:
                    result = {}
                    def work(progress):
                        result["changed"] = \
                            store.clear_new_flag_by_condition(
                                cond_from_form(form),
                                date_from=form.get("date_from", ""),
                                date_to=form.get("date_to", ""),
                                status=form.get("status", ""),
                                meta=bulk_meta, progress=progress)
                        return "新着マーク一括削除が終わりました"
                    self.run_bulk("新着マーク一括削除", work)
                    changed = result["changed"]
                    cap_note = (""
                        if not bulk_meta.get("truncated") else
                        f" 条件に合う案件が上限"
                        f"{fmt_num(CONDITION_BULK_LIMIT)}件を超えたため、"
                        "新しい順に上限件数分だけが対象です。"
                        "条件を絞って残りにも実行してください。")
                    self.redirect("/tags?msg=" + urllib.parse.quote(
                        f"{fmt_num(changed)} 件の案件の"
                        f"新着マークを削除しました。{cap_note}"))
                except ValueError as exc:
                    self.view_tags(
                        {"msg": f"削除できませんでした: {exc}。"
                                "入力内容はそのまま残しています"},
                        preserved={"kind": "clear",
                                   "values": form})
            elif path == "/cases/bulk-by-period/preview":
                try:
                    counts = store.count_cases_by_period(
                        form.get("date_from", ""),
                        form.get("date_to", ""),
                        form.get("current_status", ""),
                        form.get("status", ""))
                except ValueError as exc:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        f"対象を確認できませんでした: {exc}"))
                    return
                hidden = "".join(
                    f"<input type='hidden' name='{esc(name)}' "
                    f"value=\"{esc(value)}\">"
                    for name, value in form.items()
                    if name != "csrf")
                period = "すべての案件"
                if form.get("date_from") or form.get("date_to"):
                    period = (f"最新メール日 {form.get('date_from', '')}"
                              f" 〜 {form.get('date_to', '')} の案件")
                if form.get("current_status"):
                    period += (f" / 現在のステータス "
                               f"{status_label(form['current_status'], store.status_labels())}")
                content = f"""
<div class="card"><h3 style="margin-top:0">期間で一括操作の確認: ステータス変更 / 新着マーク削除</h3>
<p>対象: {esc(period)}</p>
<p>対象の案件は {fmt_num(counts['matched'])} 件です。
次の二つのどちらかを実行できます。どちらも元に戻せません。</p>
<div style="display:flex;gap:8px;flex-wrap:wrap">
 <div class="card" style="flex:1 1 300px;margin-bottom:0">
  <strong>ステータスを一括変更</strong>
  <p>{fmt_num(counts['status_cases'])} 件のステータスが
  「{esc(status_label(form.get('status', ''), store.status_labels()))}」に変わり、新着マークも消えます。
  タグ・メモ・期限は変わりません。</p>
  <form method="post" action="/cases/bulk-status-by-date"
   onsubmit="return confirm('対象の案件のステータスを変更し、新着マークも消します。元に戻せません。よろしいですか?')">
   <input type="hidden" name="csrf" value="{app.csrf}">
   {hidden}
   <button type="submit" class="sub">ステータスを「{esc(status_label(form.get('status', ''), store.status_labels()))}」に一括変更</button>
  </form>
 </div>
 <div class="card" style="flex:1 1 300px;margin-bottom:0">
  <strong>新着マークを一括削除</strong>
  <p>新着マークが付いている {fmt_num(counts['new_cases'])} 件から
  新着マークだけが消えます。ステータス・タグ・メモ・期限は
  変わりません。</p>
  <form method="post" action="/cases/clear-new-by-period"
   onsubmit="return confirm('対象の案件の新着マークだけを削除します。ステータスは変わりません。元に戻せません。よろしいですか?')">
   <input type="hidden" name="csrf" value="{app.csrf}">
   {hidden}
   <button type="submit" class="sub">新着マークを一括削除</button>
  </form>
 </div>
</div>
<p style="margin-bottom:0"><a href="/">やめる</a></p>
</div>"""
                self.send_html(self.page("期間で一括操作", content))
            elif path == "/cases/bulk-status-by-date":
                if form.get("status", "") not in STATUSES:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        f"ステータスが不正です: "
                        f"{form.get('status', '')}"))
                    return
                result = {}
                def work(progress):
                    result["changed"] = \
                        store.bulk_update_status_by_date(
                            form.get("status", ""),
                            form.get("date_from", ""),
                            form.get("date_to", ""),
                            form.get("current_status", ""),
                            progress=progress)
                    return "期間でステータス一括変更が終わりました"
                self.run_bulk("期間でステータス一括変更", work)
                changed = result["changed"]
                self.redirect("/?msg=" + urllib.parse.quote(
                    f"期間条件で {fmt_num(changed)} 件のステータスを"
                    f"「{status_label(form.get('status', ''), store.status_labels())}」に変更しました"))
            elif path == "/cases/clear-new-by-period":
                result = {}
                def work(progress):
                    result["changed"] = \
                        store.clear_new_flag_by_period(
                            form.get("date_from", ""),
                            form.get("date_to", ""),
                            form.get("current_status", ""),
                            progress=progress)
                    return "新着マーク一括削除が終わりました"
                self.run_bulk("新着マーク一括削除", work)
                changed = result["changed"]
                self.redirect("/?msg=" + urllib.parse.quote(
                    f"期間条件で {fmt_num(changed)} 件の案件の"
                    "新着マークを削除しました"))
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
            elif path == "/memo/markdown-state":
                # Remember one memo's Markdown switch state,
                # so it opens the same way next time.  Only
                # the switch is stored; memo text is saved
                # through its own form as before.
                kind = form.get("kind", "")
                key = form.get("key", "")
                checked = form.get("checked") == "1"
                try:
                    if kind == "case":
                        ok = store.set_case_memo_markdown(
                            int(key), checked)
                    elif kind == "tag":
                        ok = store.set_tag_memo_markdown(
                            key, checked)
                    elif kind == "tag_group":
                        ok = store.set_tag_group_memo_markdown(
                            int(key), checked)
                    else:
                        ok = False
                except (TypeError, ValueError) as exc:
                    self.send_html(
                        self.page("エラー",
                                  f"<div class='card'>{esc(str(exc))}</div>"),
                        400)
                    return
                if not ok:
                    self.send_html(
                        self.page(
                            "エラー",
                            "<div class='card'>対象のメモが"
                            "見つかりませんでした。</div>"),
                        404)
                    return
                self.send_html("ok")
            elif path == "/memo/markdown-preview":
                # Render the memo being edited, unsaved edits
                # included, for its Markdown display switch.
                # The text itself is not stored here.
                rendered = memo_html(form.get("memo", ""), True)
                self.send_html(
                    rendered
                    or "<div class='memo-rendered memo-plain'>"
                       "メモは空です</div>")
            elif path == "/settings/columns":
                chosen = [c for c in multi.get("column", []) if c in LIST_COLUMNS]
                store.set_setting("columns", ",".join(chosen))
                self.redirect("/")
            elif path == "/settings/display":
                custom_check = form.get(
                    "default_date_from", "").strip()
                if custom_check and not form.get(
                        "clear_default_date"):
                    try:
                        date.fromisoformat(custom_check)
                    except ValueError:
                        self.redirect("/?msg=" + urllib.parse.quote(
                            "検索開始日の既定の日付が不正です: "
                            f"{custom_check}。保存していません"))
                        return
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
                error = accent_error(custom)
                if error:
                    self.redirect("/?msg=" + urllib.parse.quote(
                        error + "。保存していません"))
                    return
                value = custom or form.get("picker", "") or form.get("preset", "")
                store.set_setting("accent_color", valid_accent(value))
                self.redirect("/?msg=" + urllib.parse.quote(
                    "アクセントカラーを保存しました"))
            elif path == "/settings/status-colors":
                if form.get("reset_status_colors"):
                    store.set_setting("status_colors", "")
                else:
                    colors = {}
                    for index, status in enumerate(STATUSES):
                        direct = form.get(
                            f"status_color_text_{index}", "").strip()
                        color = valid_status_color(
                            direct or form.get(
                                f"status_color_{index}", ""))
                        if color is None:
                            self.redirect(
                                "/?msg=" + urllib.parse.quote(
                                    f"{status}の背景色が不正です。"
                                    "色名か #rrggbb などで指定して"
                                    "ください。保存していません"))
                            return
                        colors[status] = color
                    store.set_setting(
                        "status_colors",
                        json.dumps(colors, ensure_ascii=False))
                self.redirect("/?msg=" + urllib.parse.quote(
                    "ステータスの背景色を保存しました"))
            elif path == "/settings/status-labels":
                if form.get("reset_status_labels"):
                    store.set_setting("status_labels", "")
                    self.redirect("/?msg=" + urllib.parse.quote(
                        "ステータスの表示名を既定に戻しました"))
                else:
                    labels = {}
                    error = ""
                    for index, status in enumerate(STATUSES):
                        raw = form.get(
                            f"status_label_{index}", "").strip()
                        if not raw:
                            # Blank means the default name.
                            labels[status] = status
                            continue
                        label = valid_status_label(raw)
                        if label is None:
                            error = (
                                f"{status}の表示名は"
                                f"{STATUS_LABEL_MAX_LENGTH}文字以内で、"
                                "制御文字なしで指定してください。"
                                "保存していません")
                            break
                        labels[status] = label
                    if not error and len(set(labels.values())) \
                            != len(labels):
                        error = ("同じ表示名は二つ使えません。"
                                 "保存していません")
                    if error:
                        self.redirect("/?msg="
                                      + urllib.parse.quote(error))
                    else:
                        stored = {
                            status: label
                            for status, label in labels.items()
                            if label != status}
                        store.set_setting(
                            "status_labels",
                            json.dumps(stored,
                                       ensure_ascii=False)
                            if stored else "")
                        self.redirect("/?msg="
                                      + urllib.parse.quote(
                                          "ステータスの表示名を"
                                          "保存しました"))
            elif path == "/settings/case-view":
                chosen = [c for c in multi.get("header", []) if c in CASE_HEADERS]
                store.set_setting("case_headers", ",".join(chosen))
                order = form.get("date_order", "asc")
                store.set_setting("case_date_order",
                                  order if order in ("asc", "desc") else "asc")
                nxt = form.get("next", "/")
                self.redirect(nxt if re.fullmatch(r"/case/\d+", nxt) else "/")
            elif path == "/backup/annotations":
                if not self.is_loopback_client():
                    self.send_html(self.page("エラー", "<div class='card'>この操作はこのPCからだけできます。</div>"), 403)
                    return
                try:
                    result = store.backup_annotations(force=True)
                    message = result["message"]
                except Exception as exc:
                    message = f"バックアップに失敗しました: {exc}"
                self.redirect("/sources?msg="
                              + urllib.parse.quote(message))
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
                except ValueError as exc:
                    self.view_access(
                        {"error": f"追加できませんでした: {exc}。"
                                  "入力内容はそのまま残しています"},
                        preserved={
                            "network": form.get("network", ""),
                            "note": form.get("note", "")})
                    return
                if app.listening_external:
                    timing = "即時有効です"
                else:
                    timing = ("アプリの再起動後に有効になります。"
                              "再起動するまではこのPCからだけ"
                              "開けます")
                self.redirect("/access?msg=" + urllib.parse.quote(
                    f"許可IPを追加しました。{timing}"))
            elif re.fullmatch(r"/access/\d+/delete", path):
                if not self.is_loopback_client():
                    self.send_html(self.page("エラー", "<div class='card'>この操作はこのPCからだけできます。</div>"), 403)
                    return
                if store.delete_allowed_ip(int(path.split("/")[2])):
                    message = ("許可IPを削除しました。"
                               "即時有効です")
                else:
                    message = ("対象の許可IPが見つかりません。"
                               "すでに削除されている可能性があります")
                self.redirect("/access?msg="
                              + urllib.parse.quote(message))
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


class DataDirLock:
    """One process per data folder.

    A second launch on a different port, or a CLI command
    beside the running app, used to open the same database
    with its own caches and exclusivity flags, so the two
    could overwrite each other's view of the data.  The lock
    is held for the process lifetime; the OS releases it on
    exit, crash included."""

    def __init__(self, data_dir: Path):
        self.path = data_dir / ".lock"
        self._fh = None

    def acquire(self) -> bool:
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
                fcntl.flock(fh.fileno(),
                            fcntl.LOCK_EX | fcntl.LOCK_NB)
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

    def release(self) -> None:
        if self._fh is not None:
            try:
                self._fh.close()
            except OSError:
                pass
            self._fh = None


def serve(store: Store, port: int, open_browser: bool = False,
          use_tray: bool = True, tray_started: bool = False,
          on_ready=None) -> None:
    serve_started = time.monotonic()
    set_timing_log_path(store.data_dir / "app.log")
    app = App(store)
    _exit_guard["try_begin"] = app.try_begin_shutdown
    # Default-deny: listen on loopback only unless an external IP is
    # allow-listed; even then, non-listed IPs get 403 on every request.
    external = store.has_external_allowed_ip()
    bind_host = "0.0.0.0" if external else "127.0.0.1"
    class QuietHTTPServer(ThreadingHTTPServer):
        daemon_threads = True

        def handle_error(self, request, client_address):
            # A browser navigating away mid-response is not an app error.
            exc = sys.exc_info()[1]
            if isinstance(exc, (ConnectionAbortedError, ConnectionResetError,
                                BrokenPipeError)):
                return
            super().handle_error(request, client_address)

    class DualStackHTTPServer(QuietHTTPServer):
        # IPv6 allow-list entries used to be registerable but
        # unreachable: the socket listened on IPv4 only.
        address_family = socket.AF_INET6

        def server_bind(self):
            try:
                self.socket.setsockopt(
                    socket.IPPROTO_IPV6, socket.IPV6_V6ONLY, 0)
            except (AttributeError, OSError):
                pass
            super().server_bind()

    server = None
    if external:
        try:
            server = DualStackHTTPServer(
                ("::", port), make_handler(app))
            app.listening_ipv6 = True
            bind_host = "::"
        except OSError:
            # No IPv6 on this machine: IPv4 still works, but
            # say that IPv6 entries cannot connect instead of
            # leaving it to be discovered as a timeout.
            server = None
            if any(ipaddress.ip_network(e["network"]).version == 6
                   for e in store.list_allowed_ips()):
                app.bind_warning = (
                    "このPCではIPv6で待ち受けできなかったため、"
                    "許可したIPv6アドレスからは接続できません。"
                    "IPv4アドレスを登録してください。")
    if server is None:
        server = QuietHTTPServer((bind_host, port), make_handler(app))
    app.listening_external = external
    app.server = server
    app.start_auto_scan_thread()
    app.start_backup_thread()
    # Warm the first list page's aggregates while the user is
    # still reaching for the browser; see Store.start_prewarm.
    store.start_prewarm()
    url = f"http://127.0.0.1:{port}/"
    print(f"{APP_NAME} {VERSION}: {url} (Ctrl+C で終了)")
    if external:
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
    export_parser = sub.add_parser(
        "export-annotations",
        help="メモ・タグ・ステータス等をJSONで書き出す")
    export_parser.add_argument(
        "--output", default="",
        help="書き出し先ファイル (省略時は標準出力)")
    sub.add_parser("backup",
                   help="注釈とデータベースのバックアップを今すぐ作る")
    args = parser.parse_args(argv)

    if args.data_dir:
        data_dir = Path(args.data_dir).expanduser()
        startup_warning = ""
    else:
        data_dir, startup_warning = default_data_dir_info()
    command = args.command or "serve"
    # One process per data folder, whatever the port or
    # command: a second process would run with its own
    # caches and exclusivity flags over the same database.
    data_lock = DataDirLock(data_dir)
    if not data_lock.acquire():
        message = (
            f"{APP_NAME} はすでに起動しています "
            f"(データフォルダ: {data_dir})。"
            "二重起動と、起動中のコマンドライン併用は"
            "できません。画面から操作するか、アプリを"
            "終了してから実行してください。")
        print(message, file=sys.stderr, flush=True)
        if command == "serve":
            tray_balloon(APP_NAME, message)
            time.sleep(1.5)
        return 2
    try:
        return _main_locked(args, data_dir, startup_warning,
                            command)
    finally:
        data_lock.release()


def _main_locked(args, data_dir: Path, startup_warning: str,
                 command: str) -> int:
    if command == "serve":
        set_timing_log_path(data_dir / "app.log")
        log_timing("プロセス開始", detail=f"version {VERSION}")
    if command == "serve" and (sys.stdout is None or sys.stderr is None):
        # pythonw.exe (no console): send output to a log file instead.
        # This must happen before Store() so that a startup failure
        # (index rebuild, locked database, ...) lands in the log
        # instead of vanishing with the process.
        data_dir.mkdir(parents=True, exist_ok=True)
        rotate_log_file(data_dir / "app.log")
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
    if startup_warning:
        print(startup_warning, file=sys.stderr, flush=True)
    store_started = time.monotonic()
    try:
        store = Store(data_dir, startup_warning=startup_warning)
    except SchemaTooNewError as exc:
        print(str(exc), file=sys.stderr, flush=True)
        tray_balloon(APP_NAME, str(exc))
        return 1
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
            for warning in result.get("warnings", []):
                print(f"  警告: {warning}", file=sys.stderr)
    elif command == "add-source":
        try:
            source_id = store.add_source(
                args.name, args.type, args.path)
        except ValueError as exc:
            print(str(exc), file=sys.stderr)
            return 1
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
        print(f"許可しました: {args.network}。"
              "次回起動時から有効です。起動中のアプリが"
              "すでに外部待ち受け中なら、画面からの追加は"
              "即時有効です")
    elif command == "list-allowed-ips":
        entries = store.list_allowed_ips()
        if not entries:
            print("許可IPはありません(このPCからのみアクセス可)")
        for entry in entries:
            print(f"{entry['id']}: {entry['network']} {entry['note']}".rstrip())
    elif command == "remove-allowed-ip":
        if not store.delete_allowed_ip(args.id):
            print(f"許可IPが見つかりません (id={args.id})",
                  file=sys.stderr)
            return 1
        print(f"削除しました (id={args.id})")
    elif command == "export-annotations":
        text = json.dumps(store.annotation_payload(),
                          ensure_ascii=False, indent=1)
        if args.output:
            Path(args.output).expanduser().write_text(
                text + "\n", encoding="utf-8")
            print(f"書き出しました: {args.output}")
        else:
            print(text)
    elif command == "backup":
        try:
            print(store.backup_annotations(force=True)["message"])
        except (ValueError, OSError) as exc:
            print(str(exc), file=sys.stderr)
            return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
