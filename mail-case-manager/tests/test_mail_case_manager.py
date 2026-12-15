#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Synthetic-mailbox tests for mail_case_manager.

Run:  python -m unittest discover -s tests -v
"""

import base64
import http.client
import json
import re
import sqlite3
import sys
import tempfile
import threading
import time
import types
import unittest
import urllib.parse
from http.server import ThreadingHTTPServer
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import mail_case_manager as mcm  # noqa: E402


def make_mail(message_id, subject, body, references=None, date="Mon, 7 Dec 2026 10:00:00 +0900",
              to="me@example.jp", cc=None, extra_headers=None):
    headers = [
        "From: Sender <sender@example.jp>",
        f"To: {to}",
        f"Subject: {subject}",
        f"Date: {date}",
        f"Message-ID: <{message_id}>",
    ]
    if cc:
        headers.append(f"Cc: {cc}")
    if extra_headers:
        headers.extend(extra_headers)
    if references:
        headers.append("References: " + " ".join(f"<{r}>" for r in references))
        headers.append(f"In-Reply-To: <{references[-1]}>")
    headers += ["Content-Type: text/plain; charset=utf-8", ""]
    return ("\r\n".join(headers) + "\r\n" + body + "\r\n").encode("utf-8")


class MailCaseManagerTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")

    def tearDown(self):
        self.store.conn.close()
        self.tmp.cleanup()

    def add(self, type_, path, name=""):
        source_id = self.store.add_source(name or type_, type_, str(path))
        return self.store.get_source(source_id)

    def test_sylpheed_move_to_subfolder_is_followed(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail("a1@example.jp", "依頼A", "本文Aです"))
        (inbox / "2").write_bytes(make_mail(
            "a2@example.jp", "Re: 依頼A", "返信です", references=["a1@example.jp"],
            date="Mon, 7 Dec 2026 11:00:00 +0900"))
        source = self.add("sylpheed", mailbox)
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 2)
        self.assertEqual(result["new"], 2)
        cases = self.store.list_cases()
        self.assertEqual(len(cases), 1)  # one thread = one case
        case_id = int(cases[0]["id"])
        self.store.update_case(case_id, "対応中", "高", "2026-12-20", "メモ", "仕事")

        # Move the original mail to a subfolder, as in the mail client.
        sub = inbox / "案件"
        sub.mkdir()
        (inbox / "1").rename(sub / "1")
        result = self.store.scan_source(source)
        self.assertEqual(result["new"], 0)
        case = self.store.get_case(case_id)
        self.assertEqual(case["status"], "対応中")  # case data preserved
        self.assertEqual(case["memo"], "メモ")
        messages = self.store.case_messages(case_id)
        first = [m for m in messages if m["message_id"] == "a1@example.jp"][0]
        locations = self.store.message_locations(int(first["id"]))
        present = [loc for loc in locations if loc["present"]]
        self.assertEqual(len(present), 1)
        self.assertEqual(present[0]["folder_path"], "inbox/案件")
        raw = mcm.read_original_raw(json.loads(present[0]["locator_json"]))
        self.assertIn("本文Aです", mcm.parse_raw_mail(raw).body_text)

    def test_thunderbird_mbox_and_dedupe_with_sylpheed(self):
        profile = self.root / "thunderbird"
        local = profile / "Mail" / "Local Folders"
        local.mkdir(parents=True)
        mail_a = make_mail("a1@example.jp", "依頼A", "本文Aです")
        mail_b = make_mail("b1@example.jp", "依頼B", "本文Bです")
        deleted = make_mail("c1@example.jp", "削除済み", "消えたメール")
        deleted = deleted.replace(
            b"Content-Type:", b"X-Mozilla-Status: 0009\r\nContent-Type:")
        mbox = (b"From - Mon Dec  7 10:00:00 2026\n" + mail_a + b"\n"
                b"From - Mon Dec  7 10:05:00 2026\n" + mail_b + b"\n"
                b"From - Mon Dec  7 10:06:00 2026\n" + deleted + b"\n")
        (local / "Inbox").write_bytes(mbox)
        (local / "Inbox.msf").write_bytes(b"junk")
        tb_source = self.add("thunderbird", profile)
        result = self.store.scan_source(tb_source)
        self.assertEqual(result["found"], 2)  # expunged message skipped

        mailbox = self.root / "sylpheed"
        (mailbox / "inbox").mkdir(parents=True)
        (mailbox / "inbox" / "1").write_bytes(mail_a)
        sy_source = self.add("sylpheed", mailbox)
        result = self.store.scan_source(sy_source)
        self.assertEqual(result["new"], 0)  # same Message-ID merged
        stats = self.store.stats()
        self.assertEqual(stats["messages"], 2)
        cases = self.store.list_cases(query="依頼A")
        self.assertEqual(len(cases), 1)

    def test_becky_bmf_with_include_attachment(self):
        data = self.root / "becky"
        inbox = data / "work.mb" / "!!!!Inbox"
        attach_dir = inbox / "#Attach"
        attach_dir.mkdir(parents=True)
        payload = base64.b64encode("添付の中身".encode("utf-8")).decode()
        (attach_dir / "file1.txt").write_text(payload + "\r\n", encoding="ascii")
        boundary = "BOUNDARY"
        message = "\r\n".join([
            "From: Sender <sender@example.jp>",
            "To: me@example.jp",
            "Subject: Becky依頼",
            "Date: Mon, 7 Dec 2026 10:00:00 +0900",
            "Message-ID: <becky1@example.jp>",
            "X-Becky-Status: 00000001, 00000000",
            f'Content-Type: multipart/mixed; boundary="{boundary}"',
            "",
            f"--{boundary}",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "Becky本文です",
            "..ドットで始まる行",
            f"--{boundary}",
            'Content-Type: text/plain; name="file1.txt"',
            "Content-Transfer-Encoding: base64",
            'Content-Disposition: attachment; filename="file1.txt"',
            "",
            "X-Becky-Include: file1.txt",
            f"--{boundary}--",
            ".",
            "From: Sender <sender@example.jp>",
            "To: me@example.jp",
            "Subject: Becky2通目",
            "Date: Mon, 7 Dec 2026 12:00:00 +0900",
            "Message-ID: <becky2@example.jp>",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "2通目の本文",
            ".",
            "",
        ])
        (inbox / "abc123.bmf").write_bytes(message.encode("utf-8"))
        source = self.add("becky", data)
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 2)
        cases = self.store.list_cases(query="Becky依頼")
        self.assertEqual(len(cases), 1)
        messages = self.store.case_messages(int(cases[0]["id"]))
        self.assertIn(".ドットで始まる行", messages[0]["body_text"])
        attachments = json.loads(messages[0]["attachments_json"])
        self.assertEqual(len(attachments), 1)
        locations = self.store.message_locations(int(messages[0]["id"]))
        present = [loc for loc in locations if loc["present"]][0]
        self.assertEqual(present["folder_path"], "work/Inbox")
        got = mcm.read_original_attachment(json.loads(present["locator_json"]), 0)
        self.assertIsNotNone(got)
        self.assertEqual(got[2].decode("utf-8"), "添付の中身")

    def test_outlook_eml_folder_and_missing_original(self):
        folder = self.root / "outlook" / "受信トレイ"
        folder.mkdir(parents=True)
        (folder / "mail1.eml").write_bytes(
            make_mail("o1@example.jp", "Outlook依頼", "Outlook本文"))
        source = self.add("outlook", self.root / "outlook")
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 1)
        (folder / "mail1.eml").unlink()
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 0)
        self.assertEqual(self.store.count_cases(only_missing=True), 1)
        # Stored body text remains searchable even though the original is gone.
        self.assertEqual(len(self.store.list_cases(query="Outlook本文")), 1)

    def test_outlook_pst_via_fake_pypff(self):
        class FakeAttachment:
            name = "report.pdf"
            size = 4

            def seek_offset(self, _offset):
                pass

            def read_buffer(self, _size):
                return b"PDF!"

        class FakeMessage:
            subject = "PST依頼"
            sender_name = "Sender"
            sender_email_address = "sender@example.jp"
            delivery_time = datetime(2026, 12, 7, 1, 0, tzinfo=timezone.utc)
            plain_text_body = "PST本文です"
            html_body = None
            transport_headers = (
                "Message-ID: <pst1@example.jp>\r\n"
                "Subject: PST依頼\r\n"
                "From: Sender <sender@example.jp>\r\n")
            identifier = 42
            number_of_attachments = 1
            attachments = [FakeAttachment()]

        class FakeFolder:
            def __init__(self, name, messages=(), sub_folders=()):
                self.name = name
                self.sub_messages = list(messages)
                self.sub_folders = list(sub_folders)

        class FakeFile:
            def open(self, _path):
                pass

            def close(self):
                pass

            def get_root_folder(self):
                inbox = FakeFolder("受信トレイ", [FakeMessage()])
                return FakeFolder("", sub_folders=[inbox])

        fake = types.ModuleType("pypff")
        fake.file = FakeFile
        sys.modules["pypff"] = fake
        try:
            pst_path = self.root / "mail.pst"
            pst_path.write_bytes(b"!BDN fake")
            source = self.add("outlook", pst_path)
            result = self.store.scan_source(source)
            self.assertEqual(result["found"], 1)
            cases = self.store.list_cases(query="PST本文")
            self.assertEqual(len(cases), 1)
            messages = self.store.case_messages(int(cases[0]["id"]))
            locations = self.store.message_locations(int(messages[0]["id"]))
            present = [loc for loc in locations if loc["present"]][0]
            self.assertEqual(present["folder_path"], "受信トレイ")
            got = mcm.read_original_attachment(
                json.loads(present["locator_json"]), 0)
            self.assertEqual(got[2], b"PDF!")
        finally:
            del sys.modules["pypff"]

    def test_modified_utf7(self):
        # Thunderbird encodes Japanese folder names in modified UTF-7.
        self.assertEqual(mcm.decode_modified_utf7("Inbox"), "Inbox")
        self.assertEqual(mcm.decode_modified_utf7("&ZeVnLIqe-"), "日本語")

    def test_broken_iso2022jp_does_not_abort_scan(self):
        # Truncated ISO-2022-JP sequences (header and body) must decode
        # with replacement instead of failing the whole scan.
        mailbox = self.root / "Mail" / "inbox"
        mailbox.mkdir(parents=True)
        broken = (
            b"From: =?ISO-2022-JP?B?GyRCJDMkcyRLJEEkTyU=?= <a@example.jp>\r\n"
            b"Subject: =?ISO-2022-JP?B?GyRCJDMkcyRLJEEkTyU=?=\r\n"
            b"Message-ID: <broken@example.jp>\r\n"
            b"Content-Type: text/plain; charset=iso-2022-jp\r\n"
            b"\r\n"
            b"\x1b$B$3$s$K$A$O%\r\n"
        )
        (mailbox / "1").write_bytes(broken)
        (mailbox / "2").write_bytes(make_mail(
            "ok@example.jp", "通常メール", "本文です"))
        source_id = self.store.add_source("Sylpheed", "sylpheed",
                                          str(self.root / "Mail"))
        result = self.store.scan_source(self.store.get_source(source_id))
        self.assertEqual(result["found"], 2)
        self.assertEqual(result["errors"], [])

    def test_ip_allowlist_default_deny(self):
        # Loopback is always allowed; everyone else is denied by default.
        self.assertTrue(self.store.is_ip_allowed("127.0.0.1"))
        self.assertTrue(self.store.is_ip_allowed("::1"))
        self.assertFalse(self.store.is_ip_allowed("192.168.1.10"))
        self.assertFalse(self.store.has_external_allowed_ip())

        self.store.add_allowed_ip("192.168.1.10", "ノートPC")
        self.store.add_allowed_ip("10.0.0.0/24")
        self.assertTrue(self.store.is_ip_allowed("192.168.1.10"))
        self.assertTrue(self.store.is_ip_allowed("10.0.0.55"))
        self.assertFalse(self.store.is_ip_allowed("192.168.1.11"))
        self.assertFalse(self.store.is_ip_allowed("10.0.1.55"))
        self.assertTrue(self.store.has_external_allowed_ip())

        # Whole-internet and garbage entries are rejected.
        with self.assertRaises(ValueError):
            self.store.add_allowed_ip("0.0.0.0/0")
        with self.assertRaises(ValueError):
            self.store.add_allowed_ip("not-an-ip")

        entry = self.store.list_allowed_ips()[0]
        self.store.delete_allowed_ip(int(entry["id"]))
        self.assertFalse(self.store.is_ip_allowed("192.168.1.10"))

    def test_pagination_bulk_and_settings(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        for i in range(25):
            day = 1 + (i % 25)
            (inbox / str(i + 1)).write_bytes(make_mail(
                f"m{i}@example.jp", f"案件{i}", "本文",
                date=f"Mon, {day} Nov 2026 10:00:00 +0900"))
        source = self.add("sylpheed", mailbox)
        progress_calls = []
        result = self.store.scan_source(
            source, progress=lambda name, found, total=None: progress_calls.append((found, total)))
        self.assertEqual(result["found"], 25)
        self.assertTrue(progress_calls)  # progress reported during scan
        # Counting is reported first, then the total is known.
        self.assertEqual(progress_calls[0], (0, None))
        self.assertIn((0, 25), progress_calls)
        self.assertEqual(self.store.count_cases(), 25)
        page1 = self.store.list_cases(limit=10, offset=0)
        page3 = self.store.list_cases(limit=10, offset=20)
        self.assertEqual(len(page1), 10)
        self.assertEqual(len(page3), 5)
        self.assertFalse({int(c["id"]) for c in page1}
                         & {int(c["id"]) for c in page3})
        # Bulk update selected cases.
        ids = [int(c["id"]) for c in page1[:3]]
        self.assertEqual(self.store.bulk_update_status(ids, "完了"), 3)
        for case_id in ids:
            self.assertEqual(self.store.get_case(case_id)["status"], "完了")
        # Bulk update by date range (latest message date), current-status filter.
        changed = self.store.bulk_update_status_by_date(
            "保留", date_from="2026-11-20", current_status="未対応")
        self.assertGreater(changed, 0)
        remaining = self.store.count_cases(status="未対応")
        self.assertEqual(remaining, 25 - 3 - changed)
        # No date given -> no-op.
        self.assertEqual(self.store.bulk_update_status_by_date("完了"), 0)
        # Settings persist.
        self.store.set_setting("page_size", "50")
        self.assertEqual(self.store.get_setting("page_size"), "50")
        self.assertEqual(self.store.get_setting("missing", "x"), "x")

    def test_fold_quoted_lines(self):
        body = "reply\n" + "\n".join(f"> quoted {i}" for i in range(6))
        folded = mcm.render_body_html(body, True)
        self.assertIn("<details", folded)
        self.assertIn("引用 6 行", folded)
        middle = body + "\nend"
        self.assertNotIn("<details", mcm.render_body_html(middle, True))
        self.assertNotIn("<details", mcm.render_body_html(body, False))
        short = "a\n> x\n> y\nb"
        self.assertNotIn("<details", mcm.render_body_html(short, True))
        # A signature after the quote still folds, signature visible.
        signed = body + "\n-- \n山田太郎\n山田株式会社\ntaro@example.jp"
        folded = mcm.render_body_html(signed, True)
        self.assertIn("<details", folded)
        self.assertIn("引用 6 行", folded)
        self.assertLess(folded.index("</details>"),
                        folded.index("山田太郎"))
        # Separator variants and a marker-only signature also fold.
        ruled = body + "\n----------\n山田太郎"
        self.assertIn("<details", mcm.render_body_html(ruled, True))
        marker = body + "\n山田太郎\nTEL 075-000-0000"
        self.assertIn("<details", mcm.render_body_html(marker, True))
        # Reply text after the quote keeps it unfolded.
        replied = body + "\nありがとうございます。\n確認しました。"
        self.assertNotIn("<details", mcm.render_body_html(replied, True))

    def test_attachment_disposition_inline_pdf(self):
        self.assertEqual(
            mcm.attachment_disposition("a.pdf", "application/pdf"),
            ("application/pdf", "inline"))
        # A PDF sent with a generic type is corrected from the name.
        self.assertEqual(
            mcm.attachment_disposition("a.pdf", "application/octet-stream"),
            ("application/pdf", "inline"))
        self.assertEqual(
            mcm.attachment_disposition("a.png", "image/png"),
            ("image/png", "inline"))
        # HTML/SVG and office documents still download.
        self.assertEqual(
            mcm.attachment_disposition("a.html", "text/html")[1],
            "attachment")
        self.assertEqual(
            mcm.attachment_disposition("a.svg", "image/svg+xml")[1],
            "attachment")
        self.assertEqual(
            mcm.attachment_disposition("a.xlsx", "")[1], "attachment")

    def test_number_date_elapsed_formats(self):
        self.assertEqual(mcm.fmt_num(1234567), "1,234,567")
        self.assertEqual(mcm.format_elapsed(9), "9秒")
        self.assertEqual(mcm.format_elapsed(125), "2分5秒")
        self.assertEqual(mcm.format_elapsed(3725), "1時間2分5秒")
        self.assertRegex(mcm.format_date("2026-12-08T04:40:00+00:00"),
                         r"^2026年12月8日\([月火水木金土日]\) \d+時40分$")

    def test_advanced_search_with_regex(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "s1@example.jp", "見積の確認", "本文です、確認ください"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        rows = self.store.search_cases({"subject": "見積|請求", "regex": True})
        self.assertTrue(rows)
        rows = self.store.search_cases(
            {"sender": "sender@", "body": "確認", "joiner": "AND"})
        self.assertTrue(rows)
        rows = self.store.search_cases({"subject": "存在しない件名xyz"})
        self.assertEqual(rows, [])
        with self.assertRaises(ValueError):
            self.store.search_cases({"subject": "(", "regex": True})

    def test_top_search_field_and_regex(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "t1@example.jp", "請求書の送付", "本文です"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.assertTrue(self.store.list_cases(
            "請求|見積", query_field="subject", query_regex=True))
        self.assertEqual(self.store.list_cases(
            "請求", query_field="body"), [])
        self.assertTrue(self.store.list_cases("請求", query_field="all"))
        self.assertEqual(mcm.valid_accent("#A1B2C3"), "#a1b2c3")
        self.assertEqual(mcm.valid_accent("teal"), "teal")
        self.assertEqual(mcm.valid_accent("red;evil"), mcm.DEFAULT_ACCENT)

    def test_indexed_search_recipients_short_and_literal(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "f1@example.jp", "割引100%のお知らせ", "特別な検索対象の本文です"))
        (inbox / "2").write_bytes(make_mail(
            "f2@example.jp", "別の案件", "通常の本文です"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        # 3+ characters: trigram index path, including recipients.
        self.assertEqual(len(self.store.list_cases(
            "特別な検索対象", query_field="body")), 1)
        self.assertEqual(len(self.store.list_cases(
            "me@example", query_field="recipients")), 2)
        self.assertEqual(self.store.list_cases(
            "me@example", query_field="body"), [])
        # 2 characters: fallback path still finds it.
        self.assertEqual(len(self.store.list_cases(
            "特別", query_field="body")), 1)
        # % is a literal, not a wildcard.
        self.assertEqual(len(self.store.list_cases(
            "100%", query_field="subject")), 1)
        self.assertEqual(self.store.list_cases(
            "100_", query_field="subject"), [])
        # Advanced search through the index, AND and OR.
        self.assertEqual(len(self.store.search_cases(
            {"body": "特別な検索対象", "joiner": "AND"})), 1)
        self.assertEqual(len(self.store.search_cases(
            {"body": "特別な検索対象", "subject": "別の案件",
             "joiner": "OR"})), 2)
        # Cached ids must not hide a mail scanned afterwards.
        self.assertEqual(self.store.list_cases(
            "追加された本文", query_field="body"), [])
        (inbox / "3").write_bytes(make_mail(
            "f3@example.jp", "追加案件", "追加された本文です"))
        self.store.scan_source(self.store.get_source(source.id))
        self.assertEqual(len(self.store.list_cases(
            "追加された本文", query_field="body")), 1)

    def test_old_fts_table_is_rebuilt_with_recipients(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "m1@example.jp", "移行テスト", "本文です"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        # Simulate the pre-v0.4.5 index without a recipients column.
        with self.store.lock:
            self.store.conn.execute("DROP TABLE messages_fts")
            self.store.conn.execute(
                "CREATE VIRTUAL TABLE messages_fts USING fts5("
                "subject, sender, body_text, tokenize='trigram')")
            self.store.conn.commit()
        self.store.conn.close()
        self.store = mcm.Store(self.root / "data")
        # The refill runs in the background so startup is not blocked.
        self.assertTrue(self.store.wait_fts_rebuild(timeout=10))
        self.assertTrue(self.store.fts_trigram)
        self.assertEqual(len(self.store.list_cases(
            "me@example", query_field="recipients")), 1)

    def test_date_range_and_completed_new_order(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "d1@example.jp", "古い案件", "本文",
            date="Mon, 7 Dec 2020 10:00:00 +0900"))
        (inbox / "2").write_bytes(make_mail(
            "d2@example.jp", "新しい案件", "本文"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        rows = self.store.list_cases(date_from="2025-12-09",
                                     date_to="2026-12-09")
        self.assertEqual([r["title"] for r in rows], ["新しい案件"])
        # A completed case with a new mail stays ahead of non-new cases.
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE cases SET status = '完了', new_flag = 1 "
                "WHERE title = '古い案件'")
            self.store.conn.execute(
                "UPDATE cases SET status = '未対応', new_flag = 0 "
                "WHERE title = '新しい案件'")
            self.store.conn.commit()
        rows = self.store.list_cases()
        self.assertEqual(rows[0]["title"], "古い案件")

    def test_tag_not_filter_and_date_only_advanced_search(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "g1@example.jp", "古い請求", "本文",
            date="Mon, 3 Mar 2025 10:00:00 +0900"))
        (inbox / "2").write_bytes(make_mail(
            "g2@example.jp", "古い相談", "本文",
            date="Tue, 4 Mar 2025 10:00:00 +0900"))
        (inbox / "3").write_bytes(make_mail(
            "g3@example.jp", "新しい請求", "本文",
            date="Mon, 7 Apr 2025 10:00:00 +0900"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        by_title = {c["title"]: c for c in self.store.list_cases()}
        self.store.update_case(by_title["古い請求"]["id"], "未対応",
                               "中", "", "", "請求")
        # A longer tag containing the name is not the tag itself.
        self.store.update_case(by_title["新しい請求"]["id"], "完了",
                               "中", "", "", "請求書")
        # Advanced search: tag has / has-not.
        rows = self.store.search_cases({"tag": "請求"})
        self.assertEqual([r["title"] for r in rows], ["古い請求"])
        rows = self.store.search_cases(
            {"tag": "請求", "tag_mode": "not"})
        self.assertEqual({r["title"] for r in rows},
                         {"古い相談", "新しい請求"})
        # Tag has-not combined with a text condition.
        rows = self.store.search_cases(
            {"subject": "請求", "tag": "請求", "tag_mode": "not"})
        self.assertEqual([r["title"] for r in rows], ["新しい請求"])
        # Top page: tag has-not in count and list.
        self.assertEqual(
            self.store.count_cases(tag="請求", tag_mode="not"), 2)
        self.assertEqual(
            {c["title"] for c in self.store.list_cases(
                tag="請求", tag_mode="not")},
            {"古い相談", "新しい請求"})
        self.assertEqual(self.store.count_cases(tag="請求"), 1)
        # Date-only advanced search agrees with the top page and
        # counts only the mails inside the range.
        rows = self.store.search_cases({"date_to": "2025-03-31"})
        self.assertEqual([r["title"] for r in rows],
                         ["古い相談", "古い請求"])
        self.assertEqual([r["match_count"] for r in rows], [1, 1])
        top = self.store.list_cases(
            date_from="", date_to="2025-03-31", sort="last_desc")
        self.assertEqual({c["title"] for c in top},
                         {r["title"] for r in rows})
        # No condition and status-only take the same path.
        self.assertEqual(len(self.store.search_cases({})), 3)
        rows = self.store.search_cases({"status": "完了"})
        self.assertEqual([r["title"] for r in rows], ["新しい請求"])
        self.assertEqual(rows[0]["match_count"], 1)

    def test_quick_scan_only_new_files(self):
        import os, time
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        old = inbox / "1"
        old.write_bytes(make_mail("q1@example.jp", "古い", "本文"))
        past = time.time() - 86400
        os.utime(old, (past, past))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        source = self.store.get_source(source.id)
        (inbox / "2").write_bytes(make_mail("q2@example.jp", "新しい", "本文"))
        result = self.store.scan_source(source, quick=True)
        self.assertEqual(result["found"], 1)
        self.assertEqual(result["new"], 1)
        self.assertEqual(result["missing_locations"], 0)

    def test_failed_scan_does_not_advance_quick_scan_basis(self):
        source = self.add("sylpheed", self.root / "missing-mailbox")
        result = self.store.scan_source(source)
        self.assertTrue(result["errors"])
        self.assertIsNone(self.store.get_source(source.id).last_scan_at)

    def test_full_and_quick_scan_records_are_separate(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("s1@example.jp", "件名", "本文")])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        source = self.store.get_source(source.id)
        self.assertIsNotNone(source.last_full_scan_at)
        self.assertIsNotNone(source.last_full_scan_seconds)
        self.assertGreaterEqual(source.last_full_scan_seconds, 0)
        self.assertIn("検出 1 通", source.last_full_scan_result)
        self.assertIsNone(source.last_quick_scan_at)
        self.store.scan_source(source, quick=True)
        source = self.store.get_source(source.id)
        self.assertIsNotNone(source.last_quick_scan_at)
        self.assertIsNotNone(source.last_quick_scan_seconds)
        self.assertTrue(source.last_quick_scan_result.startswith(
            "クイックスキャン:"))
        # The full record survives the quick scan untouched.
        self.assertIn("検出 1 通", source.last_full_scan_result)
        self.assertEqual(mcm.format_scan_duration(None), "所要時間不明")
        self.assertEqual(mcm.format_scan_duration(0.2), "1秒未満")
        self.assertEqual(mcm.format_scan_duration(3725), "1時間2分5秒")
        html = mcm.scan_record_html(
            "クイックスキャン", None, None, None)
        self.assertIn("未実施", html)

    def test_errored_scan_record_shows_error(self):
        source = self.add("sylpheed", self.root / "missing-mailbox")
        result = self.store.scan_source(source, quick=True)
        self.assertTrue(result["errors"])
        source = self.store.get_source(source.id)
        # Ended with errors: recorded, but marked as errored and
        # the quick-scan basis does not advance.
        self.assertIsNotNone(source.last_quick_scan_at)
        self.assertIsNotNone(source.last_quick_scan_seconds)
        self.assertIn("エラー", source.last_quick_scan_result)
        self.assertIsNone(source.last_scan_at)
        html = mcm.scan_record_html(
            "クイックスキャン", source.last_quick_scan_at,
            source.last_quick_scan_seconds,
            source.last_quick_scan_result)
        self.assertIn("エラーあり", html)

    def test_legacy_scan_record_is_carried_over(self):
        data = self.root / "legacy-data"
        data.mkdir()
        conn = sqlite3.connect(str(data / "mail_cases.sqlite3"))
        conn.execute(
            "CREATE TABLE sources (id INTEGER PRIMARY KEY, "
            "name TEXT NOT NULL, type TEXT NOT NULL, path TEXT NOT NULL, "
            "enabled INTEGER NOT NULL DEFAULT 1, "
            "exclude_dirs TEXT NOT NULL DEFAULT '', "
            "last_scan_at TEXT, last_scan_result TEXT)")
        conn.execute(
            "INSERT INTO sources(name, type, path, last_scan_at, "
            "last_scan_result) VALUES (?, ?, ?, ?, ?)",
            ("旧通常", "sylpheed", "/tmp/a",
             "2026-12-01T00:00:00+00:00", "検出 3 通"))
        conn.execute(
            "INSERT INTO sources(name, type, path, last_scan_at, "
            "last_scan_result) VALUES (?, ?, ?, ?, ?)",
            ("旧クイック", "sylpheed", "/tmp/b",
             "2026-12-02T00:00:00+00:00", "クイックスキャン: 検出 1 通"))
        conn.commit()
        conn.close()
        store = mcm.Store(data)
        try:
            full, quick = store.list_sources()
            self.assertEqual(full.last_full_scan_at,
                             "2026-12-01T00:00:00+00:00")
            self.assertEqual(full.last_full_scan_result, "検出 3 通")
            self.assertIsNone(full.last_full_scan_seconds)
            self.assertIsNone(full.last_quick_scan_at)
            self.assertEqual(quick.last_quick_scan_at,
                             "2026-12-02T00:00:00+00:00")
            self.assertIsNone(quick.last_full_scan_at)
        finally:
            store.conn.close()

    def _mailbox_with(self, mails):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        for i, data in enumerate(mails, 1):
            (inbox / str(i)).write_bytes(data)
        return mailbox, inbox

    def test_manual_merge_keeps_thread_alias(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("a1@example.jp", "依頼A", "本文A",
                      date="Mon, 7 Dec 2026 10:00:00 +0900"),
            # No In-Reply-To to the first mail: a separate case.
            make_mail("b1@example.jp", "Re: 依頼A", "本文B",
                      references=["missing@example.jp"],
                      date="Tue, 8 Dec 2026 10:00:00 +0900"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        cases = self.store.list_cases()
        self.assertEqual(len(cases), 2)
        first, second = sorted(cases, key=lambda c: c["id"])
        self.store.update_case(first["id"], "対応中", "高",
                               "2026-12-20", "メモA", "重要, 請求")
        self.store.update_case(second["id"], "未対応", "中",
                               "2026-12-15", "メモB", "請求, 経理")
        merged_id = self.store.merge_cases([c["id"] for c in cases])
        self.assertEqual(merged_id, first["id"])
        merged = self.store.get_case(merged_id)
        self.assertEqual(merged["status"], "未対応")
        self.assertEqual(merged["priority"], "高")
        self.assertEqual(merged["due_date"], "2026-12-15")
        self.assertIn("メモA", merged["memo"])
        self.assertIn("メモB", merged["memo"])
        self.assertEqual(mcm.parse_tags(merged["tags"]),
                         ["重要", "請求", "経理"])
        self.assertEqual(len(self.store.case_messages(merged_id)), 2)
        # Later mail in the merged-away thread joins the merged case.
        (inbox / "3").write_bytes(make_mail(
            "b2@example.jp", "Re: 依頼A", "続き",
            references=["missing@example.jp"],
            date="Wed, 9 Dec 2026 10:00:00 +0900"))
        self.store.scan_source(self.store.get_source(source.id))
        self.assertEqual(len(self.store.list_cases()), 1)
        self.assertEqual(len(self.store.case_messages(merged_id)), 3)
        self.assertIsNone(self.store.merge_cases([merged_id]))

    def test_tags_normalize_bulk_and_filter(self):
        mailbox, _ = self._mailbox_with([
            make_mail("t1@example.jp", "案件1", "本文"),
            make_mail("t2@example.jp", "案件2", "本文"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        cases = self.store.list_cases()
        self.store.update_case(cases[0]["id"], "未対応", "中", "", "",
                               "請求、請求, 経理; 重要")
        self.assertEqual(mcm.parse_tags(
            self.store.get_case(cases[0]["id"])["tags"]),
            ["請求", "経理", "重要"])
        changed = self.store.bulk_update_tags(
            [c["id"] for c in cases], ["請求", "月末"])
        self.assertEqual(changed, 2)
        self.assertEqual(self.store.all_tags(),
                         ["月末", "経理", "請求", "重要"])
        self.assertEqual(self.store.count_cases(tag="月末"), 2)
        self.assertEqual(self.store.count_cases(tag="経理"), 1)
        self.assertEqual(len(self.store.list_cases(tag="請求")), 2)
        changed = self.store.bulk_update_tags(
            [cases[0]["id"]], ["請求"], remove=True)
        self.assertEqual(changed, 1)
        self.assertEqual(self.store.count_cases(tag="請求"), 1)

    def test_auto_tag_rules_on_scan_and_existing(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("r1@example.jp", "12月の請求書", "添付します"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.store.add_tag_rule("請求", "subject", "請求書")
        self.store.add_tag_rule("経理", "all", r"請求|invoice", regex=True)
        with self.assertRaises(ValueError):
            self.store.add_tag_rule("x", "all", "[bad", regex=True)
        # Existing mail is tagged only when applied explicitly.
        case = self.store.list_cases()[0]
        self.assertEqual(case["tags"], "")
        self.assertEqual(self.store.apply_tag_rules_to_existing(), 1)
        self.assertEqual(mcm.parse_tags(
            self.store.get_case(case["id"])["tags"]), ["請求", "経理"])
        # New mail matching a rule is tagged during the scan.
        (inbox / "2").write_bytes(make_mail(
            "r2@example.jp", "1月の請求書", "添付します"))
        self.store.scan_source(self.store.get_source(source.id))
        titles = {c["title"]: c["tags"] for c in self.store.list_cases()}
        self.assertEqual(mcm.parse_tags(titles["1月の請求書"]),
                         ["請求", "経理"])
        # Deleting a rule stops it applying to later mail.
        for rule in self.store.list_tag_rules():
            self.store.delete_tag_rule(rule["id"])
        (inbox / "3").write_bytes(make_mail(
            "r3@example.jp", "2月の請求書", "添付します"))
        self.store.scan_source(self.store.get_source(source.id))
        titles = {c["title"]: c["tags"] for c in self.store.list_cases()}
        self.assertEqual(titles["2月の請求書"], "")


    def test_excluded_subdirectories(self):
        mailbox = self.root / "sylpheed"
        for folder, mid in (("inbox", "e1@example.jp"),
                            ("trash", "e2@example.jp"),
                            ("inbox/old", "e3@example.jp"),
                            ("other/old", "e4@example.jp")):
            directory = mailbox / folder
            directory.mkdir(parents=True)
            (directory / "1").write_bytes(make_mail(mid, folder, "本文"))
        source_id = self.store.add_source(
            "t", "sylpheed", str(mailbox), exclude_dirs="trash\ninbox/old")
        source = self.store.get_source(source_id)
        self.assertEqual(mcm.count_source_messages(source), 2)
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 2)
        titles = sorted(c["title"] for c in self.store.list_cases())
        self.assertEqual(titles, ["inbox", "other/old"])
        # Changing the exclusion and rescanning picks the rest up.
        self.store.set_source_exclude_dirs(source_id, "")
        result = self.store.scan_source(self.store.get_source(source_id))
        self.assertEqual(result["found"], 4)
        self.assertEqual(len(self.store.list_cases()), 4)

    def test_to_cc_and_arbitrary_header_search(self):
        mailbox, _ = self._mailbox_with([
            make_mail("h1@example.jp", "案件1", "本文",
                      to="alice@example.jp", cc="bob@example.jp",
                      extra_headers=["X-Mailer: TestMailer 1.0",
                                     "List-Id: news.example.jp"]),
            make_mail("h2@example.jp", "案件2", "本文",
                      to="bob@example.jp",
                      extra_headers=["X-Mailer: Other 2.0"]),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        def titles(cond):
            return sorted(r["title"] for r in self.store.search_cases(cond))
        self.assertEqual(titles({"to": "alice"}), ["案件1"])
        self.assertEqual(titles({"to": "bob"}), ["案件2"])
        self.assertEqual(titles({"cc": "bob"}), ["案件1"])
        self.assertEqual(titles({"recipients": "bob"}), ["案件1", "案件2"])
        self.assertEqual(titles({"header_name": "X-Mailer",
                                 "header_value": "TestMailer"}), ["案件1"])
        self.assertEqual(titles({"header_name": "list-id",
                                 "header_value": "news"}), ["案件1"])
        self.assertEqual(titles({"header_name": "X-Mailer",
                                 "header_value": r"Other \d",
                                 "regex": True}), ["案件2"])
        with self.assertRaises(ValueError):
            self.store.search_cases({"header_name": "bad name",
                                     "header_value": "x"})
        message = self.store.case_messages(
            self.store.list_cases()[0]["id"])[0]
        pairs = dict(mcm.decode_headers(message["headers_json"]))
        self.assertIn("X-Mailer", pairs)


    def test_delete_missing_messages(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("d1@example.jp", "残る案件", "本文",
                      references=["root@example.jp"]),
            make_mail("d2@example.jp", "Re: 残る案件", "本文",
                      references=["root@example.jp"]),
            make_mail("d3@example.jp", "消える案件", "本文"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        (inbox / "2").unlink()
        (inbox / "3").unlink()
        self.store.scan_source(self.store.get_source(source.id))
        self.assertEqual(self.store.count_missing_messages(), 2)
        deleted, cases_deleted = self.store.delete_missing_messages()
        self.assertEqual((deleted, cases_deleted), (2, 1))
        cases = self.store.list_cases()
        self.assertEqual([c["title"] for c in cases], ["残る案件"])
        self.assertEqual(len(self.store.case_messages(cases[0]["id"])), 1)
        self.assertEqual(self.store.delete_missing_messages(), (0, 0))

    def test_auto_quick_scan_tick(self):
        mailbox, _ = self._mailbox_with([
            make_mail("q1@example.jp", "案件", "本文")])
        self.add("sylpheed", mailbox)
        app = mcm.App(self.store)
        self.assertFalse(app.auto_scan_tick(now=10 ** 9))  # disabled
        self.store.set_setting("auto_quick_scan", "1")
        self.store.set_setting("auto_quick_scan_minutes", "10")
        app._auto_scan_last = 1000.0
        self.assertFalse(app.auto_scan_tick(now=1000.0 + 599))
        self.assertTrue(app.auto_scan_tick(now=1000.0 + 600))
        # Wait for the background scan to finish.
        import time
        for _ in range(100):
            if not app.scan_state["running"]:
                break
            time.sleep(0.05)
        self.assertFalse(app.scan_state["running"])
        self.assertEqual(len(self.store.list_cases()), 1)


    def test_delete_missing_individually_and_by_folder(self):
        mailbox = self.root / "sylpheed"
        for folder, mid in (("inbox", "f1@example.jp"),
                            ("inbox", "f2@example.jp"),
                            ("old", "f3@example.jp"),
                            ("keep", "f4@example.jp")):
            directory = mailbox / folder
            directory.mkdir(parents=True, exist_ok=True)
            name = "1" if not (directory / "1").exists() else "2"
            refs = ["root@example.jp"] if folder == "inbox" else None
            (directory / name).write_bytes(
                make_mail(mid, folder, "本文", references=refs))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        for folder in ("inbox", "old"):
            for path in (mailbox / folder).iterdir():
                path.unlink()
        self.store.scan_source(self.store.get_source(source.id))
        rows = {(r["folder_path"], r["count"])
                for r in self.store.missing_by_folder()}
        self.assertEqual(rows, {("inbox", 2), ("old", 1)})
        # Individual deletion from the case page path.
        inbox_case = [c for c in self.store.list_cases()
                      if c["title"] == "inbox"][0]
        message = self.store.case_messages(inbox_case["id"])[0]
        deleted, case_id = self.store.delete_missing_message(message["id"])
        self.assertTrue(deleted)
        self.assertEqual(case_id, inbox_case["id"])
        # A message whose original exists is not deleted this way.
        keep_case = [c for c in self.store.list_cases()
                     if c["title"] == "keep"][0]
        keep_message = self.store.case_messages(keep_case["id"])[0]
        self.assertEqual(
            self.store.delete_missing_message(keep_message["id"]),
            (False, None))
        # Folder-unit deletion.
        deleted, cases_deleted = self.store.delete_missing_in_folder(
            source.id, "old")
        self.assertEqual((deleted, cases_deleted), (1, 1))
        self.assertEqual(self.store.count_missing_messages(), 1)


    def test_update_source_path_after_mailbox_move(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("m1@example.jp", "依頼", "本文")])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        moved = self.root / "moved-mail"
        mailbox.rename(moved)
        rewritten = self.store.update_source(source.id, "移動後", str(moved))
        self.assertEqual(rewritten, 1)
        updated = self.store.get_source(source.id)
        self.assertEqual(updated.name, "移動後")
        self.assertEqual(updated.path, str(moved))
        message = self.store.case_messages(
            self.store.list_cases()[0]["id"])[0]
        location = self.store.message_locations(message["id"])[0]
        locator = json.loads(location["locator_json"])
        self.assertTrue(locator["path"].startswith(str(moved)))
        self.assertIsNotNone(mcm.read_original_raw(locator))
        result = self.store.scan_source(updated)
        self.assertEqual(result["found"], 1)
        self.assertEqual(result["missing_locations"], 0)
        self.assertEqual(len(self.store.list_cases()), 1)
        with self.assertRaises(ValueError):
            self.store.update_source(source.id, "x", "  ")


    def test_top_search_trusts_complete_fts_index(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("s1@example.jp", "依頼", "本文")])
        # Sender with a colon inside the address, as reported.
        raw = (inbox / "1").read_bytes().replace(
            b"Sender <sender@example.jp>", b"xab:cd@example.jp")
        (inbox / "1").write_bytes(raw)
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.assertEqual(
            len(self.store.list_cases(query="xab", query_field="sender")), 1)
        self.assertEqual(
            len(self.store.list_cases(query="ab", query_field="sender")), 1)
        # A full address, punctuation included, hits through the
        # index, and a no-hit address returns at once.
        self.assertEqual(
            len(self.store.list_cases(
                query="xab:cd@example.jp")), 1)
        self.assertEqual(
            len(self.store.list_cases(
                query="nobody@nowhere.example.org")), 0)
        # A short term mixed with a long one still verifies the
        # short term against the index candidates.
        self.assertEqual(
            len(self.store.list_cases(query="xab 本文")), 1)
        self.assertEqual(
            len(self.store.list_cases(query="xab 存在しない")), 0)
        # Both searches trust a complete index: an empty
        # candidate set is a true no-hit, and re-scanning every
        # body with LIKE in that case took minutes on a large
        # mailbox for a search with no results.  Simulate the
        # index missing this mail entirely to pin that down.
        with self.store.lock:
            self.store.conn.execute("DELETE FROM messages_fts")
            self.store.conn.commit()
            self.store._clear_search_cache()
        self.assertEqual(
            len(self.store.list_cases(query="xab", query_field="sender")), 0)
        self.assertEqual(
            len(self.store.list_cases(query="xab")), 0)
        self.assertEqual(
            len(self.store.search_cases({"sender": "xab"})), 0)
        # A 2-character term cannot use the index and still falls
        # back to the exact scan.
        self.assertEqual(
            len(self.store.list_cases(query="ab", query_field="sender")), 1)


    def test_cc_quote_not_escaped(self):
        raw = make_mail("q1@example.jp", "件名", "本文",
                        cc='"A \\"B\\" C" <cc@example.jp>')
        parsed = mcm.parse_raw_mail(raw)
        self.assertEqual(parsed.cc, 'A "B" C <cc@example.jp>')
        self.assertNotIn("\\", parsed.cc)

    def test_tag_rule_condition_and_apply_range(self):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "r1@example.jp", "請求書 1月分", "本文",
            date="Mon, 5 Jan 2026 10:00:00 +0900",
            cc="billing@example.jp"))
        (inbox / "2").write_bytes(make_mail(
            "r2@example.jp", "請求書 2月分", "本文",
            date="Mon, 2 Feb 2026 10:00:00 +0900",
            cc="other@example.jp"))
        source = self.add("sylpheed", mailbox)
        cond = mcm.cond_from_form(
            {"subject": "請求書", "cc": "billing@example.jp"})
        self.store.add_tag_rule_cond("請求", cond)
        self.store.scan_source(source)
        cases = {c["title"]: c for c in self.store.list_cases()}
        self.assertIn("請求", mcm.parse_tags(cases["請求書 1月分"]["tags"]))
        self.assertNotIn("請求", mcm.parse_tags(cases["請求書 2月分"]["tags"]))
        # Apply-to-existing limited by date range and condition.
        self.store.add_tag_rule_cond(
            "全請求", mcm.cond_from_form({"subject": "請求書"}))
        changed = self.store.apply_tag_rules_to_existing(
            date_from="2026-02-01", date_to="2026-02-28")
        self.assertEqual(changed, 1)
        cases = {c["title"]: c for c in self.store.list_cases()}
        self.assertNotIn("全請求", mcm.parse_tags(cases["請求書 1月分"]["tags"]))
        self.assertIn("全請求", mcm.parse_tags(cases["請求書 2月分"]["tags"]))
        # Bulk-remove only the named tag from matching cases.
        changed = self.store.remove_tags_by_condition(
            mcm.cond_from_form({"subject": "請求書"}), tags="全請求")
        self.assertEqual(changed, 1)
        cases = {c["title"]: c for c in self.store.list_cases()}
        self.assertIn("請求", mcm.parse_tags(cases["請求書 1月分"]["tags"]))
        # Bulk-remove every tag from matching cases.
        changed = self.store.remove_tags_by_condition(
            mcm.cond_from_form({"subject": "請求書"}))
        self.assertEqual(changed, 1)
        self.assertEqual(self.store.tag_counts(), [])
        with self.assertRaises(ValueError):
            self.store.add_tag_rule_cond("x", mcm.cond_from_form({}))

    def test_list_aggregates_refresh_after_writes(self):
        # count/stats/tag tallies are cached between writes for a
        # fast return to the list; every write must refresh them.
        mailbox, _inbox = self._mailbox_with([
            make_mail("a1@example.jp", "依頼A", "本文A",
                      date="Mon, 7 Dec 2026 10:00:00 +0900"),
            make_mail("b1@example.jp", "依頼B", "本文B",
                      date="Tue, 8 Dec 2026 10:00:00 +0900"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.assertEqual(self.store.count_cases(status="未対応"), 2)
        self.assertEqual(self.store.stats()["open_cases"], 2)
        self.assertEqual(self.store.all_tags(), [])
        self.assertEqual(
            self.store.tag_status_counts(["重要"])["重要"], [0, 0])
        ids = [c["id"] for c in self.store.list_cases()]
        self.store.bulk_update_tags(ids, ["重要"])
        self.store.bulk_update_status([ids[0]], "完了")
        self.assertEqual(self.store.count_cases(status="未対応"), 1)
        self.assertEqual(self.store.stats()["open_cases"], 1)
        self.assertEqual(self.store.all_tags(), ["重要"])
        self.assertEqual(
            self.store.tag_status_counts(["重要"])["重要"], [1, 2])
        self.assertEqual(self.store.count_cases(tag="重要"), 2)
        self.store.bulk_update_tags(ids, ["重要"], remove=True)
        self.assertEqual(self.store.count_cases(tag="重要"), 0)
        self.assertEqual(self.store.all_tags(), [])

    def test_clear_new_flag_by_condition(self):
        mailbox, _inbox = self._mailbox_with([
            make_mail("a1@example.jp", "請求書 1月分", "本文A"),
            make_mail("b1@example.jp", "請求書 2月分", "本文B"),
            make_mail("c1@example.jp", "見積書", "本文C"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        cases = {c["title"]: c for c in self.store.list_cases()}
        with self.store.lock:
            for title in ("請求書 1月分", "見積書"):
                self.store.conn.execute(
                    "UPDATE cases SET new_flag = 1 WHERE id = ?",
                    (cases[title]["id"],))
            self.store.conn.commit()
        cond = mcm.cond_from_form({"subject": "請求書"})
        # Preview counts: both invoices match, one of them is new.
        self.assertEqual(
            self.store.count_new_flag_by_condition(cond),
            {"matched": 2, "new_cases": 1})
        # Warm the aggregates so the cache refresh is exercised.
        self.assertEqual(self.store.stats()["new_cases"], 2)
        self.assertEqual(self.store.count_cases(only_new=True), 2)
        changed = self.store.clear_new_flag_by_condition(cond)
        self.assertEqual(changed, 1)
        cases = {c["title"]: c for c in self.store.list_cases()}
        self.assertEqual(cases["請求書 1月分"]["new_flag"], 0)
        # A case outside the condition keeps its flag.
        self.assertEqual(cases["見積書"]["new_flag"], 1)
        self.assertEqual(self.store.stats()["new_cases"], 1)
        self.assertEqual(self.store.count_cases(only_new=True), 1)
        # Clearing again changes nothing.
        self.assertEqual(
            self.store.clear_new_flag_by_condition(cond), 0)
        # Same limits as tag removal: no condition, and an
        # exclude-only condition, are both refused.
        with self.assertRaises(ValueError):
            self.store.count_new_flag_by_condition(
                mcm.cond_from_form({}))
        with self.assertRaises(ValueError):
            self.store.clear_new_flag_by_condition(
                mcm.cond_from_form(
                    {"subject": "請求書",
                     "subject_match": "exclude"}))

    def test_date_range_boundaries_and_settings_cache(self):
        mailbox, _inbox = self._mailbox_with([
            # 2026-12-07 01:00 UTC.
            make_mail("a1@example.jp", "依頼A", "本文A",
                      date="Mon, 7 Dec 2026 10:00:00 +0900"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        # A day of slack on both ends, as before.
        self.assertEqual(self.store.count_cases(
            date_from="2026-12-08", date_to="2026-12-08"), 1)
        self.assertEqual(self.store.count_cases(
            date_from="2026-12-09"), 0)
        self.assertEqual(self.store.count_cases(
            date_to="2026-12-05"), 0)
        self.assertEqual(self.store.count_cases(
            date_to="2026-12-06"), 1)
        self.assertEqual(len(self.store.list_cases(
            date_from="2026-12-08", date_to="2026-12-08")), 1)
        # Unparseable bounds match nothing, as before.
        self.assertEqual(self.store.count_cases(date_from="x"), 0)
        self.assertEqual(self.store.list_cases(date_from="x"), [])
        self.store.set_setting("page_size", "50")
        self.assertEqual(self.store.get_setting("page_size"), "50")
        self.store.set_setting("page_size", "20")
        self.assertEqual(self.store.get_setting("page_size"), "20")

    def test_tag_status_counts(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("t1@example.jp", "依頼1", "本文"),
            make_mail("t2@example.jp", "依頼2", "本文")])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        ids = [c["id"] for c in self.store.list_cases()]
        self.store.bulk_update_tags(ids, ["重要"])
        self.store.bulk_update_status([ids[0]], "完了")
        counts = self.store.tag_status_counts(["重要", "なし"])
        self.assertEqual(counts["重要"], [1, 2])
        self.assertEqual(counts["なし"], [0, 0])




    def test_failed_scan_keeps_locations_present(self):
        mailbox, _inbox = self._mailbox_with([
            make_mail("a1@example.jp", "依頼A", "本文A"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        # Mailbox unreachable (drive not connected, path wrong, ...):
        # the scan errors, and the mail must not turn "missing".
        mailbox.rename(self.root / "gone")
        result = self.store.scan_source(source)
        self.assertTrue(result["errors"])
        self.assertEqual(result["missing_locations"], 0)
        self.assertEqual(self.store.count_cases(only_missing=True), 0)
        self.assertEqual(self.store.count_missing_messages(), 0)

    def test_merge_with_blank_priority(self):
        mailbox, _inbox = self._mailbox_with([
            make_mail("a1@example.jp", "依頼A", "本文A",
                      date="Mon, 7 Dec 2026 10:00:00 +0900"),
            make_mail("b1@example.jp", "依頼B", "本文B",
                      date="Tue, 8 Dec 2026 10:00:00 +0900"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        cases = sorted(self.store.list_cases(), key=lambda c: c["id"])
        # Blank priority can no longer be set; a legacy blank row
        # (written directly here) still merges without crashing.
        self.assertFalse(
            self.store.update_case_priority(cases[0]["id"], ""))
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE cases SET priority = '' WHERE id = ?",
                (cases[0]["id"],))
            self.store.conn.commit()
        self.assertTrue(
            self.store.update_case_priority(cases[1]["id"], "低"))
        merged_id = self.store.merge_cases([c["id"] for c in cases])
        self.assertEqual(self.store.get_case(merged_id)["priority"], "低")
        self.assertEqual(len(self.store.case_messages(merged_id)), 2)

    def test_list_page_cached_until_write(self):
        mailbox, _inbox = self._mailbox_with([
            make_mail("c1@example.jp", "依頼C", "本文C"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        first = self.store.list_cases()
        self.assertEqual(len(first), 1)
        self.assertTrue(any(k[0] == "list"
                            for k in self.store._agg_cache))
        # A small row update drops the cached page, so the next
        # list shows the new priority instead of the stale row.
        self.assertTrue(
            self.store.update_case_priority(first[0]["id"], "高"))
        self.assertEqual(self.store.list_cases()[0]["priority"], "高")

    def test_merge_failure_rolls_back(self):
        mailbox, _inbox = self._mailbox_with([
            make_mail("a1@example.jp", "依頼A", "本文A",
                      date="Mon, 7 Dec 2026 10:00:00 +0900"),
            make_mail("b1@example.jp", "依頼B", "本文B",
                      date="Tue, 8 Dec 2026 10:00:00 +0900"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        cases = sorted(self.store.list_cases(), key=lambda c: c["id"])
        # Force a failure part-way through the merge.
        self.store.conn.execute(
            "CREATE TRIGGER fail_merge BEFORE DELETE ON cases "
            "BEGIN SELECT RAISE(ABORT, 'boom'); END")
        self.store.conn.commit()
        with self.assertRaises(Exception):
            self.store.merge_cases([c["id"] for c in cases])
        self.store.conn.execute("DROP TRIGGER fail_merge")
        # An unrelated later commit must not finalize a partial merge.
        self.store.set_setting("probe", "1")
        self.assertEqual(len(self.store.list_cases()), 2)
        for case in cases:
            self.assertEqual(
                len(self.store.case_messages(case["id"])), 1)

    def test_same_message_id_different_body_keeps_both(self):
        mailbox, inbox = self._mailbox_with([
            make_mail("dup@example.jp", "同じ件名", "本文その1"),
            make_mail("dup@example.jp", "同じ件名", "本文その2"),
        ])
        source = self.add("sylpheed", mailbox)
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 2)
        self.assertEqual(self.store.stats()["messages"], 2)
        bodies = sorted(
            m["body_text"]
            for case in self.store.list_cases()
            for m in self.store.case_messages(case["id"]))
        self.assertEqual(bodies, ["本文その1", "本文その2"])
        # Rescan is stable: no further duplicates.
        self.store.scan_source(source)
        self.assertEqual(self.store.stats()["messages"], 2)
        # Editing the same file in place updates that mail.
        (inbox / "1").write_bytes(
            make_mail("dup@example.jp", "同じ件名", "本文その1改"))
        self.store.scan_source(source)
        self.assertEqual(self.store.stats()["messages"], 2)
        bodies = sorted(
            m["body_text"]
            for case in self.store.list_cases()
            for m in self.store.case_messages(case["id"]))
        self.assertEqual(bodies, ["本文その1改", "本文その2"])

    def test_becky_include_cannot_escape_attach_dir(self):
        folder = self.root / "becky" / "work.mb" / "!!!!Inbox"
        (folder / "#Attach").mkdir(parents=True)
        secret = self.root / "secret.txt"
        secret.write_text("秘密の中身", encoding="utf-8")
        segment = ("\r\n".join([
            "From: Sender <sender@example.jp>",
            "Subject: Becky依頼",
            "Message-ID: <becky9@example.jp>",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "本文",
            "X-Becky-Include: ../../../secret.txt",
            ".",
        ])).encode("utf-8")
        raw = mcm.becky_segment_to_raw(segment, folder)
        self.assertNotIn("秘密の中身".encode("utf-8"), raw)
        absolute = ("\r\n".join([
            "From: Sender <sender@example.jp>",
            "Subject: Becky依頼",
            "Message-ID: <becky9@example.jp>",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "本文",
            f"X-Becky-Include: {secret}",
            ".",
        ])).encode("utf-8")
        raw = mcm.becky_segment_to_raw(absolute, folder)
        self.assertNotIn("秘密の中身".encode("utf-8"), raw)

    def test_http_smoke(self):
        pdf = base64.b64encode(b"%PDF-1.4 fake").decode()
        mail = ("\r\n".join([
            "From: Sender <sender@example.jp>",
            "To: me@example.jp",
            "Subject: HTTP依頼",
            "Date: Mon, 7 Dec 2026 10:00:00 +0900",
            "Message-ID: <http1@example.jp>",
            'Content-Type: multipart/mixed; boundary="B"',
            "",
            "--B",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "本文です",
            "--B",
            'Content-Type: application/pdf; name="a.pdf"',
            "Content-Transfer-Encoding: base64",
            'Content-Disposition: attachment; filename="a.pdf"',
            "",
            pdf,
            "--B--",
            "",
        ])).encode("utf-8")
        mailbox, _inbox = self._mailbox_with([mail])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        case = self.store.list_cases()[0]
        message = self.store.case_messages(case["id"])[0]

        app = mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever,
                                  daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)

        def request(method, path, body=None, headers=None):
            conn = http.client.HTTPConnection("127.0.0.1", port,
                                              timeout=10)
            try:
                conn.request(method, path, body=body, headers=headers or {})
                response = conn.getresponse()
                return response.status, dict(response.getheaders()), \
                    response.read().decode("utf-8", "replace")
            finally:
                conn.close()

        mcm.set_timing_log_path(self.store.data_dir / "app.log")
        self.addCleanup(mcm.set_timing_log_path, None)
        status, _headers, body = request("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn("HTTP依頼", body)
        # First list view logs its breakdown; later views log only
        # the total.
        status, _headers, _body = request("GET", "/")
        self.assertEqual(status, 200)
        timing = (self.store.data_dir / "app.log").read_text(
            encoding="utf-8")
        self.assertIn("一覧初回表示", timing)
        self.assertIn("件数取得", timing)
        self.assertIn("統計", timing)
        self.assertIn("一覧取得", timing)
        self.assertIn("HTML生成", timing)
        self.assertIn("一覧表示 2回目", timing)
        # Layout stretches with the window; the sender column is
        # widened modestly and the snippet keeps the remaining width.
        self.assertIn("width:min(96vw,1800px)", body)
        self.assertIn("table.cases th.col-title,table.cases td.col-title"
                      "{width:24%", body)
        self.assertIn("table.cases th.col-sender,table.cases td.col-sender"
                      "{width:15%;min-width:min(200px,24vw)}", body)
        self.assertIn("table.cases th.col-snippet,table.cases td.col-snippet"
                      "{min-width:min(260px,32vw)}", body)
        self.assertIn("class='col-sender'", body)
        self.assertIn('class="cases"', body)
        csrf = re.search(r'name="csrf" value="([0-9a-f]+)"', body).group(1)
        # Tag has / has-not selection on the top page and in
        # advanced search; a date-only advanced search runs.
        self.assertIn('name="tag_mode"', body)
        self.assertIn("付いていない", body)
        status, _h, body = request(
            "GET", "/search?run=1&date_to=2027-03-31"
                   "&tag=%E8%AB%8B%E6%B1%82&tag_mode=not")
        self.assertEqual(status, 200)
        self.assertIn('name="tag_mode"', body)
        self.assertIn("HTTP依頼", body)

        # DNS rebinding: foreign Host, or right host on a wrong port.
        status, _h, _b = request(
            "GET", "/", headers={"Host": f"evil.example:{port}"})
        self.assertEqual(status, 403)
        status, _h, _b = request(
            "GET", "/", headers={"Host": "127.0.0.1:1"})
        self.assertEqual(status, 403)
        status, _h, _b = request(
            "GET", "/", headers={"Host": f"localhost:{port}"})
        self.assertEqual(status, 200)

        # POST without the CSRF token is refused; with it, the row
        # status change applies.
        form = urllib.parse.urlencode(
            {f"row_status_{case['id']}": "対応中"})
        status, _h, _b = request(
            "POST", f"/cases/{case['id']}/status", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 403)
        self.assertEqual(self.store.get_case(case["id"])["status"],
                         "未対応")
        form = urllib.parse.urlencode(
            {"csrf": csrf, f"row_status_{case['id']}": "対応中"})
        status, _h, _b = request(
            "POST", f"/cases/{case['id']}/status", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 303)
        self.assertEqual(self.store.get_case(case["id"])["status"],
                         "対応中")

        # Title-cell tag dropdown: markup carries the case id and
        # current tags, the shared menu and known-tag list are on
        # the page, and the endpoint saves the whole tag set.
        self.store.bulk_update_tags([case["id"]], ["重要", "後で"])
        status, _h, body = request("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn('id="tag-menu"', body)
        self.assertIn("class=\"tag-menu-list\"", body)
        self.assertIn("class=\"tag-menu-input\"", body)
        self.assertIn(f"data-case-id='{case['id']}'", body)
        self.assertIn("data-tags='[&quot;重要&quot;, &quot;後で&quot;]'", body)
        self.assertIn('const knownTags = ["後で", "重要"];', body)
        self.assertIn("openTagMenu", body)
        self.assertIn("空白部分のクリックでタグを編集", body)
        # Without the CSRF token the tag change is refused.
        form = urllib.parse.urlencode([("tag", "重要")])
        status, _h, _b = request(
            "POST", f"/cases/{case['id']}/tags", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 403)
        self.assertEqual(
            mcm.parse_tags(self.store.get_case(case["id"])["tags"]),
            ["重要", "後で"])
        # Checking and adding a new tag saves immediately and the
        # saved set comes back as JSON.
        form = urllib.parse.urlencode(
            [("csrf", csrf), ("tag", "重要"), ("new_tags", "新規")])
        status, headers, payload = request(
            "POST", f"/cases/{case['id']}/tags", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 200)
        self.assertIn("application/json", headers.get("Content-Type", ""))
        self.assertEqual(json.loads(payload)["tags"], ["重要", "新規"])
        self.assertEqual(
            mcm.parse_tags(self.store.get_case(case["id"])["tags"]),
            ["重要", "新規"])
        self.assertIn("新規", self.store.all_tags())
        # Unchecking everything clears the tags; an unknown case 404s.
        form = urllib.parse.urlencode({"csrf": csrf})
        status, _h, payload = request(
            "POST", f"/cases/{case['id']}/tags", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(payload)["tags"], [])
        self.assertEqual(self.store.get_case(case["id"])["tags"], "")
        status, _h, _b = request(
            "POST", "/cases/999999/tags", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 404)

        # Priority has no blank option; a legacy blank priority is
        # shown as 中.  The whole due cell is clickable, the date
        # note is plain, and top tags show the tag name only.
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE cases SET priority = '' WHERE id = ?",
                (case["id"],))
            self.store.conn.commit()
        self.store.set_setting("top_tags", "重要")
        status, _h, body = request("GET", "/")
        self.assertEqual(status, 200)
        self.assertNotIn(
            "row-priority row-field' onfocus=\"this.dataset.prev="
            "this.value\" onchange=\"updateRowField(this, "
            f"{case['id']}, 'priority')\"><option value=''>", body)
        self.assertIn("data-value='中'", body)
        self.assertIn("<option value='中' selected>中</option>", body)
        self.assertIn("td.col-due{cursor:pointer}", body)
        self.assertIn("querySelectorAll('td.col-due')", body)
        self.assertIn("日付は片方だけの指定でも構いません。"
                      "両方空欄なら日付で絞り込みません", body)
        self.assertNotIn("どちらか一方だけでも", body)
        self.assertIn("class='badge top-tag'", body)
        self.assertNotIn("未対応 1 件", body)
        self.assertIn("placeholder=\"検索語 (-語で除外)\"", body)
        # Tags page offers a dropdown for top tags as well as the
        # checkboxes and the new-tag input, and saving through the
        # dropdown adds the tag.
        status, _h, body = request("GET", "/tags")
        self.assertEqual(status, 200)
        self.assertIn('name="top_tag_select"', body)
        self.assertIn("ドロップダウンから追加", body)
        self.assertIn("タグ名だけ表示します", body)
        form = urllib.parse.urlencode(
            {"csrf": csrf, "top_tag_select": "新規"})
        status, _h, _b = request(
            "POST", "/tags/top", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 303)
        self.assertEqual(self.store.get_setting("top_tags"), "新規")

        # New-flag bulk clearing sits next to tag bulk removal:
        # preview shows matched and new counts without clearing,
        # then the execute step clears and reports the count.
        self.assertIn("条件に合う案件の新着マークを一括削除", body)
        self.assertIn("/cases/clear-new-by-condition/preview", body)
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE cases SET new_flag = 1 WHERE id = ?",
                (case["id"],))
            self.store.conn.commit()
        form = urllib.parse.urlencode(
            {"csrf": csrf, "subject": "HTTP依頼"})
        status, _h, body = request(
            "POST", "/cases/clear-new-by-condition/preview", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 200)
        self.assertIn("条件に合う案件は 1 件", body)
        self.assertIn("新着マークが付いているのは 1 件", body)
        self.assertEqual(
            self.store.get_case(case["id"])["new_flag"], 1)
        status, headers, _b = request(
            "POST", "/cases/clear-new-by-condition", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 303)
        self.assertIn(
            urllib.parse.quote("1 件の案件の新着マークを削除しました"),
            headers.get("Location", ""))
        self.assertEqual(
            self.store.get_case(case["id"])["new_flag"], 0)
        # An exclude-only condition is refused like tag removal.
        form = urllib.parse.urlencode(
            {"csrf": csrf, "subject": "HTTP依頼",
             "subject_match": "exclude"})
        status, headers, _b = request(
            "POST", "/cases/clear-new-by-condition/preview", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 303)
        self.assertIn(urllib.parse.quote("含まれない"),
                      headers.get("Location", ""))

        # PDF attachment is served inline with nosniff.
        status, headers, _b = request(
            "GET", f"/message/{message['id']}/attachment/0")
        self.assertEqual(status, 200)
        self.assertEqual(headers.get("Content-Type"), "application/pdf")
        self.assertTrue(
            headers.get("Content-Disposition", "").startswith("inline"))
        self.assertEqual(headers.get("X-Content-Type-Options"), "nosniff")

        # Sources page: optimize help icon and clearer capacity labels.
        status, _headers, body = request("GET", "/sources")
        self.assertEqual(status, 200)
        self.assertIn("ⓘ", body)
        self.assertIn("押す目安", body)
        self.assertIn("削除済みデータの残り領域", body)
        self.assertIn("ディスクの空き容量", body)
        self.assertNotIn("空き領域", body)

    def test_case_title_follows_repaired_subject(self):
        # First import under a garbled subject, as happened with raw
        # Shift_JIS headers before the parser fix.
        mailbox, inbox = self._mailbox_with([
            make_mail("t1@example.jp", "garbled-title", "本文です"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        case = self.store.list_cases()[0]
        self.assertEqual(case["title"], "garbled-title")

        # Rescan after the subject parses correctly: the stored
        # title follows the repaired oldest subject.
        (inbox / "1").write_bytes(
            make_mail("t1@example.jp", "会議のお知らせ", "本文です"))
        self.store.scan_source(source)
        self.assertEqual(
            self.store.get_case(case["id"])["title"], "会議のお知らせ")

        # Even when the message itself is unchanged (the subject was
        # already repaired by an earlier rescan), a stale stored
        # title is corrected on the next scan.
        self.store.conn.execute(
            "UPDATE cases SET title = 'garbled-title' WHERE id = ?",
            (case["id"],))
        self.store.conn.commit()
        self.store.scan_source(source)
        self.assertEqual(
            self.store.get_case(case["id"])["title"], "会議のお知らせ")

        # The detail page heading and page title come from the
        # message subject, not from a stale stored title.
        self.store.conn.execute(
            "UPDATE cases SET title = 'garbled-title' WHERE id = ?",
            (case["id"],))
        self.store.conn.commit()
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever,
                                  daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
        try:
            conn.request("GET", f"/case/{case['id']}")
            response = conn.getresponse()
            body = response.read().decode("utf-8", "replace")
            self.assertEqual(response.status, 200)
        finally:
            conn.close()
        self.assertIn("会議のお知らせ", body)
        self.assertNotIn("garbled-title", body)


class StatusAndDateTest(unittest.TestCase):
    def test_tag_rule_can_set_status(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox = root / "mail"
            mailbox.mkdir()
            (mailbox / "1").write_bytes(make_mail(
                "r1@example.jp", "Report", "monthly report"))
            store = mcm.Store(root / "db.sqlite3")
            store.add_tag_rule_cond("報告", {"subject": "Report"},
                                    set_status="完了")
            source = store.get_source(
                store.add_source("mail", "sylpheed", str(mailbox)))
            store.scan_source(source)
            case = store.list_cases("", "", 0, "", False, False)[0]
            self.assertEqual(case["status"], "完了")
            self.assertEqual(case["tags"], "報告")
            # Existing-mail application sets status too.
            store.bulk_update_status([case["id"]], "未対応")
            changed = store.apply_tag_rules_to_existing()
            self.assertEqual(changed, 1)
            case = store.list_cases("", "", 0, "", False, False)[0]
            self.assertEqual(case["status"], "完了")


class OriginalMessageFoldTest(unittest.TestCase):
    def test_separator_without_quote_marks_folds(self):
        body = ("了解しました。\n\n-----Original Message-----\n"
                "From: a@example.jp\nSent: Monday\nTo: b@example.jp\n"
                "Subject: 件名\n\n元の本文です。")
        html = mcm.render_body_html(body)
        self.assertIn("<details", html)
        self.assertIn("了解しました", html.split("<details")[0])

    def test_wrote_line_folds(self):
        body = ("ありがとうございます。\n"
                "2026年12月11日 田中さんは書きました:\n"
                "一行目\n二行目\n三行目\n四行目")
        self.assertIn("<details", mcm.render_body_html(body))

    def test_plain_body_not_folded(self):
        body = "一行目\n二行目\n三行目\n四行目\n五行目"
        self.assertNotIn("<details", mcm.render_body_html(body))


class SplitCaseTest(unittest.TestCase):
    def test_unreachable_mail_splits_off(self):
        with tempfile.TemporaryDirectory() as tmp:
            store = mcm.Store(Path(tmp) / "data")
            with store.lock, store.conn:
                cur = store.conn.execute(
                    "INSERT INTO cases(thread_key, title, tags, "
                    "created_at, updated_at) VALUES "
                    "('mid:a@x', '案件', 'tag1', '2026-12-01', '2026-12-01')")
                cid = cur.lastrowid
                rows = [
                    ("m1", "a@x", "件名A", "2026-12-01T00:00:00+09:00", "[]"),
                    ("m2", "b@x", "Re: 件名A", "2026-12-02T00:00:00+09:00",
                     '[["In-Reply-To", "<a@x>"]]'),
                    ("m3", "c@x", "件名C", "2026-12-03T00:00:00+09:00", "[]"),
                ]
                for key, mid, subject, date, headers in rows:
                    store.conn.execute(
                        "INSERT INTO messages(identity_key, message_id, "
                        "case_id, subject, date_iso, headers_json, "
                        "first_seen_at, last_seen_at) VALUES "
                        "(?, ?, ?, ?, ?, ?, '2026-12-01', '2026-12-01')",
                        (key, mid, cid, subject, date, headers))
            self.assertEqual(store.split_case(cid), 1)
            counts = sorted(r[0] for r in store.conn.execute(
                "SELECT COUNT(*) FROM messages GROUP BY case_id"))
            self.assertEqual(counts, [1, 2])
            titles = sorted(r[0] for r in store.conn.execute(
                "SELECT title FROM cases"))
            # Stored titles follow each case's oldest subject.
            self.assertEqual(titles, ["件名A", "件名C"])
            # Nothing left to split.
            self.assertEqual(store.split_case(cid), 0)


class FmtBytesTest(unittest.TestCase):
    def test_units(self):
        self.assertEqual(mcm.fmt_bytes(512), "512 bytes")
        self.assertEqual(mcm.fmt_bytes(2048), "2.0 KB")
        self.assertEqual(mcm.fmt_bytes(5 * 1024 * 1024), "5.0 MB")


class FiscalDefaultTest(unittest.TestCase):
    def test_previous_fiscal_year_start(self):
        from datetime import date
        self.assertEqual(
            mcm.previous_fiscal_year_start(date(2026, 12, 11)),
            "2025-04-01")
        self.assertEqual(
            mcm.previous_fiscal_year_start(date(2027, 2, 1)),
            "2025-04-01")
        self.assertEqual(
            mcm.previous_fiscal_year_start(date(2027, 4, 1)),
            "2026-04-01")


class EncodedWordTest(unittest.TestCase):
    def test_mid_subject_encoded_word_decoded(self):
        text = "前半 =?ISO-2022-JP?B?GyRCJUYlOSVIGyhC?= 後半"
        self.assertEqual(mcm.decode_encoded_words(text), "前半 テスト 後半")
        self.assertEqual(mcm.normalize_subject("Re: " + text),
                         "前半 テスト 後半")


    def test_jis_escape_stripped_subject_repaired(self):
        self.assertEqual(
            mcm.decode_encoded_words("件名 $B3X(B です"), "件名 学 です")
        self.assertEqual(
            mcm.decode_encoded_words("前$B%F%9%H(B後"), "前テスト後")
        self.assertEqual(
            mcm.decode_encoded_words("価格 $B100"), "価格 $B100")


    def test_soft_break_between_encoded_words(self):
        # ==?== then newline then space =?ISO... shape: excess
        # padding plus a stray soft-break "=" between encoded-words.
        text = ("=?ISO-2022-JP?B?GyRCN29MPiRHJDkbKEI==?==\n"
                " =?ISO-2022-JP?B?GyRCN29MPiRHJDkbKEI=?=")
        self.assertEqual(mcm.decode_encoded_words(text),
                         "件名です件名です")


    def test_normal_fold_between_encoded_words(self):
        text = ("=?ISO-2022-JP?B?GyRCJCIkJCQmJCgkKhsoQg==?=\n"
                " =?ISO-2022-JP?B?GyRCJCIkJCQmJCgkKhsoQg==?=")
        self.assertEqual(mcm.decode_encoded_words(text),
                         "あいうえおあいうえお")

    def test_undecodable_left_alone(self):
        text = "前半 =?ISO-2022-JP?B?!!!?= 後半"
        self.assertIn("=?ISO-2022-JP?B?", mcm.decode_encoded_words(text))
class CharsetDetectionTest(unittest.TestCase):
    def test_wrong_declared_charset(self):
        text = "これはテストです。日本語の本文です。"
        for declared, actual in [("iso-2022-jp", "cp932"),
                                 ("utf-8", "cp932"),
                                 ("cp932", "utf-8"),
                                 ("euc-jp", "cp932")]:
            self.assertEqual(
                mcm.decode_bytes(text.encode(actual), declared), text)

    def test_broken_jis_subject_not_mojibake(self):
        subject = ("Re: =?ISO-2022-JP?B?"
                   "GyRCIVolRiU5JUgkRyQ5JEghWyVGJTklSCRHJDkkSCVGJTklSBsoQg==?=\n"
                   " =?ISO-2022-JP?B?"
                   "GyRCJEckOSRIJUYlOSVIJEckOSRIJTslXyVKIT0tNUpzOXAycRsoQg==?=\n"
                   " =?ISO-2022-JP?B?GyRCJE4kNDBGRmIbKEI=?=")
        decoded = mcm.decode_encoded_words(subject)
        self.assertIn("セミナ―Ⅰ報告会のご案内", decoded)
        self.assertNotIn("GyRC", decoded)
        self.assertNotIn("$B", decoded)

    def test_raw_8bit_headers(self):
        for enc in ("cp932", "euc_jp", "utf-8", "iso2022_jp"):
            raw = ("From: 山田 <y@example.jp>\n"
                   "Subject: 会議のお知らせ\n"
                   f"Content-Type: text/plain; charset={enc}\n\n"
                   "本文です。\n").encode(enc)
            parsed = mcm.parse_raw_mail(raw)
            self.assertEqual(parsed.subject, "会議のお知らせ", enc)
            self.assertEqual(parsed.sender, "山田 <y@example.jp>", enc)
            self.assertEqual(parsed.body_text, "本文です。", enc)


class StorageReductionTest(unittest.TestCase):
    def _mailbox(self, root):
        mailbox = root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "s1@example.jp", "請求書の件", "請求金額は一万円です。\n二行目です。",
            extra_headers=["X-Mailer: TestMailer 1.0"]))
        (inbox / "2").write_bytes(make_mail(
            "s2@example.jp", "別の件", "関係ない本文です。"))
        return mailbox, inbox

    def test_external_fts_migration_update_and_delete(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox, inbox = self._mailbox(root)
            store = mcm.Store(root / "data")
            source = store.get_source(
                store.add_source("sylpheed", "sylpheed", str(mailbox)))
            store.scan_source(source)
            self.assertTrue(store._fts_external)
            # Simulate a pre-v0.8.7 index that stores its own copy
            # of every indexed column.
            with store.lock:
                store.conn.execute("DROP TABLE messages_fts")
                store.conn.execute(
                    "CREATE VIRTUAL TABLE messages_fts USING fts5("
                    "subject, sender, recipients, body_text, "
                    "tokenize='trigram')")
                store.conn.execute(
                    "INSERT INTO messages_fts(rowid, subject, sender, "
                    "recipients, body_text) SELECT id, subject, sender, "
                    "recipients, body_text FROM messages")
                store.conn.commit()
            store.conn.close()
            store = mcm.Store(root / "data")
            self.assertTrue(store.wait_fts_rebuild(timeout=10))
            self.assertTrue(store._fts_external)
            self.assertTrue(store.fts_trigram)
            names = {r[0] for r in store.conn.execute(
                "SELECT name FROM sqlite_master")}
            self.assertNotIn("messages_fts_content", names)
            self.assertEqual(len(store.list_cases(
                "請求金額", query_field="body")), 1)
            self.assertEqual(len(store.list_cases(
                "me@example", query_field="recipients")), 2)
            # Body change on rescan: new terms hit, old terms miss.
            (inbox / "1").write_bytes(make_mail(
                "s1@example.jp", "請求書の件", "領収書を送ります。",
                extra_headers=["X-Mailer: TestMailer 1.0"]))
            store.scan_source(store.get_source(source.id))
            self.assertEqual(len(store.list_cases(
                "領収書", query_field="body")), 1)
            self.assertEqual(len(store.list_cases(
                "請求金額", query_field="body")), 0)
            # Deletion removes the document from the index too.
            (inbox / "1").unlink()
            store.scan_source(store.get_source(source.id))
            self.assertEqual(store.delete_missing_messages(), (1, 1))
            self.assertEqual(len(store.list_cases(
                "領収書", query_field="body")), 0)
            store.conn.close()

    def test_headers_compressed_and_snippet_not_stored(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox, inbox = self._mailbox(root)
            store = mcm.Store(root / "data")
            source = store.get_source(
                store.add_source("sylpheed", "sylpheed", str(mailbox)))
            store.scan_source(source)
            row = store.conn.execute(
                "SELECT headers_json, snippet FROM messages "
                "WHERE message_id = 's1@example.jp'").fetchone()
            self.assertEqual(row["snippet"], "")
            self.assertIsInstance(row["headers_json"], bytes)
            pairs = dict(mcm.decode_headers(row["headers_json"]))
            self.assertEqual(pairs["X-Mailer"], "TestMailer 1.0")
            self.assertEqual(len(store.search_cases(
                {"header_name": "X-Mailer",
                 "header_value": "TestMailer"})), 1)
            # Legacy plain-JSON headers and a stored snippet are
            # migrated in the background on the next startup.
            # Clearing the completion flag simulates a database
            # from before the migration existed.
            with store.lock:
                store.conn.execute(
                    "UPDATE messages SET headers_json = ?, "
                    "snippet = '古い冒頭' WHERE message_id = 's1@example.jp'",
                    (json.dumps([["X-Mailer", "TestMailer 1.0"]],
                                ensure_ascii=False),))
                store.conn.execute(
                    "DELETE FROM settings WHERE key LIKE "
                    "'storage_migration_%'")
                store.conn.commit()
            store.conn.close()
            store = mcm.Store(root / "data")
            self.assertTrue(store.wait_storage_migration(timeout=10))
            row = store.conn.execute(
                "SELECT headers_json, snippet FROM messages "
                "WHERE message_id = 's1@example.jp'").fetchone()
            self.assertEqual(row["snippet"], "")
            self.assertIsInstance(row["headers_json"], bytes)
            self.assertEqual(len(store.search_cases(
                {"header_name": "X-Mailer",
                 "header_value": "TestMailer"})), 1)
            # The list preview is derived from the body instead.
            case = store.list_cases("請求書")[0]
            self.assertEqual(
                mcm.snippet_from_body(case["last_body"]),
                "請求金額は一万円です。 二行目です。")
            store.conn.close()

    def test_optimize_db_reclaims_and_keeps_search(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox, inbox = self._mailbox(root)
            store = mcm.Store(root / "data")
            source = store.get_source(
                store.add_source("sylpheed", "sylpheed", str(mailbox)))
            store.scan_source(source)
            self.assertTrue(store.wait_storage_migration(timeout=10))
            info = store.db_info()
            self.assertGreater(info["db_bytes"], 0)
            self.assertIn("freelist_bytes", info)
            stages = []
            beats = []
            result = store.optimize_db(
                on_stage=stages.append,
                on_heartbeat=lambda: beats.append(1))
            self.assertEqual(
                stages,
                ["検索インデックスを整理中",
                 "データベースファイルを書き直し中"])
            self.assertEqual(result["after"]["freelist_pages"], 0)
            self.assertEqual(len(store.list_cases(
                "請求金額", query_field="body")), 1)
            store.conn.close()

    def test_storage_migration_done_flag_skips_rescan(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox, inbox = self._mailbox(root)
            store = mcm.Store(root / "data")
            source = store.get_source(
                store.add_source("sylpheed", "sylpheed", str(mailbox)))
            store.scan_source(source)
            self.assertTrue(store.wait_storage_migration(timeout=10))
            self.assertEqual(
                store.get_setting("storage_migration_done"), "1")
            # A legacy row appearing after completion (only possible
            # by editing the database directly) is not rescanned:
            # startup must not walk the whole table every time.
            with store.lock:
                store.conn.execute(
                    "UPDATE messages SET snippet = '古い冒頭' "
                    "WHERE message_id = 's1@example.jp'")
                store.conn.commit()
            store.conn.close()
            store = mcm.Store(root / "data")
            self.assertIsNone(store._storage_thread)
            self.assertFalse(store._storage_migrating)
            row = store.conn.execute(
                "SELECT snippet FROM messages "
                "WHERE message_id = 's1@example.jp'").fetchone()
            self.assertEqual(row["snippet"], "古い冒頭")
            store.conn.close()

    def test_storage_migration_resumes_from_cursor(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox, inbox = self._mailbox(root)
            store = mcm.Store(root / "data")
            source = store.get_source(
                store.add_source("sylpheed", "sylpheed", str(mailbox)))
            store.scan_source(source)
            self.assertTrue(store.wait_storage_migration(timeout=10))
            ids = [r[0] for r in store.conn.execute(
                "SELECT id FROM messages ORDER BY id")]
            # Simulate an interrupted migration: every row legacy,
            # cursor already past the first row, no completion flag.
            with store.lock:
                store.conn.execute(
                    "UPDATE messages SET snippet = '古い冒頭', "
                    "headers_json = '[]'")
                store.conn.execute(
                    "DELETE FROM settings WHERE key = "
                    "'storage_migration_done'")
                store.conn.execute(
                    "INSERT INTO settings(key, value) VALUES "
                    "('storage_migration_cursor', ?) "
                    "ON CONFLICT(key) DO UPDATE SET "
                    "value = excluded.value", (str(ids[0]),))
                store.conn.commit()
            store.conn.close()
            store = mcm.Store(root / "data")
            self.assertTrue(store.wait_storage_migration(timeout=10))
            rows = store.conn.execute(
                "SELECT id, snippet, headers_json FROM messages "
                "ORDER BY id").fetchall()
            # Rows after the cursor are migrated; the row before it
            # was already done in the interrupted run.
            self.assertEqual(rows[0]["snippet"], "古い冒頭")
            self.assertEqual(rows[1]["snippet"], "")
            self.assertIsInstance(rows[1]["headers_json"], bytes)
            self.assertEqual(
                store.get_setting("storage_migration_done"), "1")
            store.conn.close()

    def test_fts_refill_resumes_and_ready_flag_skips_check(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox, inbox = self._mailbox(root)
            store = mcm.Store(root / "data")
            source = store.get_source(
                store.add_source("sylpheed", "sylpheed", str(mailbox)))
            store.scan_source(source)
            self.assertTrue(store.wait_storage_migration(timeout=10))
            # Simulate an interrupted refill: one document missing
            # from the index and no completion flag.
            with store.lock:
                store.conn.execute(
                    "DELETE FROM messages_fts WHERE rowid = "
                    "(SELECT id FROM messages "
                    "WHERE message_id = 's1@example.jp')")
                store.conn.execute(
                    "DELETE FROM settings WHERE key = 'fts_index_ready'")
                store.conn.commit()
            store.conn.close()
            store = mcm.Store(root / "data")
            self.assertTrue(store.wait_fts_rebuild(timeout=10))
            self.assertTrue(store.fts_trigram)
            self.assertEqual(store.conn.execute(
                "SELECT COUNT(*) FROM messages_fts_docsize"
            ).fetchone()[0], 2)
            self.assertEqual(len(store.list_cases(
                "請求金額", query_field="body")), 1)
            self.assertEqual(
                store.get_setting("fts_index_ready"), "1")
            store.conn.close()
            # With the flag set, startup trusts the index and does
            # not start a refill.
            store = mcm.Store(root / "data")
            self.assertIsNone(store._fts_rebuild_thread)
            self.assertTrue(store.fts_trigram)
            self.assertEqual(len(store.list_cases(
                "請求金額", query_field="body")), 1)
            store.conn.close()


class ForegroundPriorityTest(unittest.TestCase):
    def _store_with_new_case(self, root):
        mailbox = root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "n1@example.jp", "依頼N", "本文Nです",
            date="Mon, 7 Dec 2026 10:00:00 +0900"))
        (inbox / "2").write_bytes(make_mail(
            "n2@example.jp", "Re: 依頼N", "返信です",
            references=["n1@example.jp"],
            date="Tue, 8 Dec 2026 10:00:00 +0900"))
        store = mcm.Store(root / "data", background_delay=0)
        source = store.get_source(store.add_source(
            "sylpheed", "sylpheed", str(mailbox)))
        store.scan_source(source)
        store.scan_source(source)
        case_id = int(store.list_cases()[0]["id"])
        with store.lock:
            store.conn.execute(
                "UPDATE cases SET new_flag = 1 WHERE id = ?",
                (case_id,))
            store.conn.commit()
        return store, case_id

    def test_clear_new_keeps_aggregate_cache(self):
        # A badge click must not drop every cached aggregate:
        # the next list page would recompute them all.
        with tempfile.TemporaryDirectory() as tmp:
            store, case_id = self._store_with_new_case(Path(tmp))
            self.assertEqual(store.stats()["new_cases"], 1)
            self.assertEqual(store.count_cases(), 1)
            keys_before = set(store._agg_cache)
            store.clear_new_flag(case_id)
            self.assertTrue(keys_before <= set(store._agg_cache))
            self.assertEqual(store.stats()["new_cases"], 0)
            self.assertEqual(store.count_cases(), 1)
            self.assertEqual(store.count_cases(only_new=True), 0)
            store.conn.close()

    def test_foreground_write_waits_out_background_lock(self):
        # While a background batch holds the SQLite write lock,
        # reads still answer and a badge click retries until it
        # lands instead of failing after the busy timeout.
        with tempfile.TemporaryDirectory() as tmp:
            store, case_id = self._store_with_new_case(Path(tmp))
            self.assertEqual(store.stats()["new_cases"], 1)
            holder = sqlite3.connect(str(store.db_path),
                                     check_same_thread=False)
            holder.isolation_level = None
            holder.execute("BEGIN IMMEDIATE")
            holder.execute(
                "UPDATE settings SET value = value "
                "WHERE key = 'storage_migration_done'")

            def release():
                time.sleep(1.5)
                holder.execute("COMMIT")
                holder.close()

            threading.Thread(target=release).start()
            started = time.monotonic()
            self.assertEqual(store.stats()["new_cases"], 1)
            self.assertLess(time.monotonic() - started, 1.0)
            store.clear_new_flag(case_id)
            self.assertLess(time.monotonic() - started, 10)
            self.assertEqual(store.stats()["new_cases"], 0)
            store.conn.close()

    def test_background_batch_adapts_to_elapsed(self):
        self.assertEqual(mcm.Store._adapt_batch(1000, 2.0), 500)
        self.assertEqual(mcm.Store._adapt_batch(20, 2.0), 10)
        self.assertEqual(mcm.Store._adapt_batch(100, 0.01), 200)
        self.assertEqual(mcm.Store._adapt_batch(100, 0.3), 100)


class PrewarmTest(unittest.TestCase):
    def test_prewarm_fills_aggregate_cache_and_writes_invalidate(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mailbox = root / "sylpheed"
            inbox = mailbox / "inbox"
            inbox.mkdir(parents=True)
            (inbox / "1").write_bytes(make_mail(
                "p1@example.jp", "依頼P", "本文Pです",
                date="Mon, 7 Dec 2026 10:00:00 +0900"))
            store = mcm.Store(root / "data", background_delay=0)
            source = store.get_source(store.add_source(
                "sylpheed", "sylpheed", str(mailbox)))
            store.scan_source(source)
            store.set_setting("top_tags", "仕事")
            case_id = int(store.list_cases()[0]["id"])
            store.update_case(case_id, "未対応", "中", "", "", "仕事")
            # Simulate a fresh launch: empty aggregate cache.
            store._agg_cache.clear()
            store._agg_cache_changes = -1
            store.start_prewarm()
            self.assertTrue(store.wait_prewarm(timeout=10))
            today = datetime.now().date()
            date_from = mcm.previous_fiscal_year_start(today)
            keys = {("stats", today.isoformat()),
                    ("count", "", "", 0, "", False, False, "all",
                     False, date_from, today.isoformat(), "", "has"),
                    ("all_tags",)}
            self.assertTrue(keys <= set(store._agg_cache))
            self.assertEqual(store.stats()["messages"], 1)
            self.assertEqual(store.count_cases(
                date_from=date_from, date_to=today.isoformat()), 1)
            self.assertEqual(store.all_tags(), ["仕事"])
            self.assertEqual(store.tag_status_counts(["仕事"]),
                             {"仕事": [1, 1]})
            # A write after prewarming must not serve stale values.
            store.update_case(case_id, "完了", "中", "", "", "仕事")
            self.assertEqual(store.stats()["open_cases"], 0)
            self.assertEqual(store.tag_status_counts(["仕事"]),
                             {"仕事": [0, 1]})
            store.conn.close()

    def test_background_delay_is_skipped_by_wait(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store = mcm.Store(root / "data", background_delay=60)
            # Legacy rows appear only via an old database; force a
            # migration thread to exist on the next launch.
            with store.lock:
                store.conn.execute(
                    "INSERT INTO settings(key, value) VALUES "
                    "('storage_migration_done', '0') ON CONFLICT(key) "
                    "DO UPDATE SET value = '0'")
                store.conn.commit()
            store.conn.close()
            store = mcm.Store(root / "data", background_delay=60)
            self.assertIsNotNone(store._storage_thread)
            # wait_* wakes the delayed thread instead of sleeping
            # out the whole delay.
            self.assertTrue(store.wait_storage_migration(timeout=10))
            self.assertEqual(
                store.get_setting("storage_migration_done"), "1")
            store.conn.close()


class AggregateSnapshotTest(unittest.TestCase):
    def _store_with_case(self, root):
        mailbox = root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "s1@example.jp", "依頼S", "本文Sです",
            date="Mon, 7 Dec 2026 10:00:00 +0900"))
        (inbox / "2").write_bytes(make_mail(
            "s2@example.jp", "Re: 依頼S", "返信です",
            references=["s1@example.jp"],
            date="Tue, 8 Dec 2026 10:00:00 +0900"))
        store = mcm.Store(root / "data", background_delay=0)
        source = store.get_source(store.add_source(
            "sylpheed", "sylpheed", str(mailbox)))
        store.scan_source(source)
        store.set_setting("top_tags", "仕事")
        case_id = int(store.list_cases()[0]["id"])
        store.update_case(case_id, "未対応", "中", "", "", "仕事")
        return store, case_id

    def test_snapshot_restored_on_next_launch(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store, _case_id = self._store_with_case(root)
            store.start_prewarm()
            self.assertTrue(store.wait_prewarm(timeout=10))
            self.assertTrue(store.get_setting("agg_snapshot"))
            store.conn.close()
            # Next launch: aggregates come from the snapshot, with
            # the same values, before any recomputation.
            store = mcm.Store(root / "data", background_delay=0)
            self.assertTrue(store._agg_cache)
            self.assertEqual(store.stats()["messages"], 2)
            today = datetime.now().date()
            self.assertEqual(store.count_cases(
                date_from=mcm.previous_fiscal_year_start(today),
                date_to=today.isoformat()), 1)
            self.assertEqual(store.all_tags(), ["仕事"])
            self.assertEqual(store.tag_status_counts(["仕事"]),
                             {"仕事": [1, 1]})
            store.conn.close()

    def test_snapshot_discarded_after_aggregate_write(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store, case_id = self._store_with_case(root)
            store.start_prewarm()
            self.assertTrue(store.wait_prewarm(timeout=10))
            # A status change after the snapshot was saved bumps
            # the epoch through the trigger, so the next launch
            # must not serve the stale snapshot.
            with store.lock:
                store.conn.execute(
                    "UPDATE cases SET status = '完了' WHERE id = ?",
                    (case_id,))
                store.conn.commit()
            store.conn.close()
            store = mcm.Store(root / "data", background_delay=0)
            self.assertEqual(store._agg_cache, {})
            self.assertEqual(store.stats()["open_cases"], 0)
            store.conn.close()

    def test_badge_click_snapshot_stays_fresh(self):
        # Clearing a new flag adjusts the cached stats; the
        # debounced snapshot save must persist the adjusted value
        # under the new epoch.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store, case_id = self._store_with_case(root)
            with store.lock:
                store.conn.execute(
                    "UPDATE cases SET new_flag = 1 WHERE id = ?",
                    (case_id,))
                store.conn.commit()
            store.start_prewarm()
            self.assertTrue(store.wait_prewarm(timeout=10))
            self.assertEqual(store.stats()["new_cases"], 1)
            store.clear_new_flag(case_id)
            self.assertEqual(store.stats()["new_cases"], 0)
            store._save_agg_snapshot()
            store.conn.close()
            store = mcm.Store(root / "data", background_delay=0)
            self.assertEqual(store.stats()["new_cases"], 0)
            store.conn.close()

    def test_timing_log_written(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            log_path = root / "data" / "app.log"
            mcm.set_timing_log_path(log_path)
            try:
                mcm.log_timing("プロセス開始", detail="version test")
                mcm.log_timing("一覧初回表示", 1.25,
                               "件数取得 0.500秒 / 統計 0.250秒")
            finally:
                mcm.set_timing_log_path(None)
            text = log_path.read_text(encoding="utf-8")
            self.assertIn("[timing]", text)
            self.assertIn("プロセス開始", text)
            self.assertIn("一覧初回表示 1.250秒", text)
            self.assertIn("件数取得 0.500秒", text)

    def test_bat_fast_path_and_crlf(self):
        bat = (Path(__file__).resolve().parent.parent
               / "MailCaseManager.bat").read_bytes()
        # CRLF everywhere, no lone LF.
        self.assertNotIn(b"\n", bat.replace(b"\r\n", b""))
        text = bat.decode("ascii")
        # Fast path checks the stamp age with the bundled Python
        # and jumps straight to launch, skipping PowerShell.
        self.assertIn(".python-update-check", text)
        self.assertIn("goto launch", text)
        self.assertLess(text.index("goto launch"),
                        text.index("powershell"))


class AdvancedSearchExactTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "e1@example.jp", "請求書", "本文です",
            date="Mon, 7 Dec 2026 10:00:00 +0900",
            extra_headers=["X-Mailer: TestMailer 1.0"]))
        (inbox / "2").write_bytes(make_mail(
            "e2@example.jp", "請求書 1月分", "本文です。確認ください",
            date="Tue, 8 Dec 2026 10:00:00 +0900",
            extra_headers=["X-Mailer: TestMailer 10.0"]))
        self.store = mcm.Store(self.root / "data", background_delay=0)
        source = self.store.get_source(self.store.add_source(
            "sylpheed", "sylpheed", str(mailbox)))
        self.store.scan_source(source)
        # Attachment names for the exact-attachment check.
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE messages SET attachments_json = ? "
                "WHERE subject = '請求書'",
                ('[{"name": "請求書.pdf", "size": 10}]',))
            self.store.conn.execute(
                "UPDATE messages SET attachments_json = ? "
                "WHERE subject = '請求書 1月分'",
                ('[{"name": "請求書.pdf.bak", "size": 10}]',))
            self.store.conn.commit()

    def tearDown(self):
        self.store.conn.close()
        self.tmp.cleanup()

    def titles(self, cond):
        return sorted(r["title"] for r in self.store.search_cases(cond))

    def test_partial_is_default(self):
        self.assertEqual(self.titles({"subject": "請求書"}),
                         ["請求書", "請求書 1月分"])

    def test_exact_subject(self):
        self.assertEqual(
            self.titles({"subject": "請求書", "subject_match": "exact"}),
            ["請求書"])

    def test_exact_per_field_independent(self):
        # Subject exact, body partial: only the first mail.
        self.assertEqual(
            self.titles({"subject": "請求書", "subject_match": "exact",
                         "body": "本文"}),
            ["請求書"])
        # Subject partial, body exact.
        self.assertEqual(
            self.titles({"subject": "請求書", "body": "本文です",
                         "body_match": "exact"}),
            ["請求書"])

    def test_exact_sender_and_case(self):
        sender = "Sender <sender@example.jp>"
        self.assertEqual(
            len(self.titles({"sender": sender,
                             "sender_match": "exact"})), 2)
        self.assertEqual(
            len(self.titles({"sender": sender.upper(),
                             "sender_match": "exact"})), 2)
        self.assertEqual(
            len(self.titles({"sender": sender.upper(),
                             "sender_match": "exact",
                             "case_sensitive": True})), 0)
        self.assertEqual(
            len(self.titles({"sender": "sender@example.jp",
                             "sender_match": "exact"})), 0)

    def test_exact_keyword_header_attachment_folder(self):
        self.assertEqual(
            self.titles({"keyword": "請求書",
                         "keyword_match": "exact"}), ["請求書"])
        self.assertEqual(
            self.titles({"header_name": "X-Mailer",
                         "header_value": "TestMailer 1.0",
                         "header_value_match": "exact"}), ["請求書"])
        self.assertEqual(
            self.titles({"attachment": "請求書.pdf",
                         "attachment_match": "exact"}), ["請求書"])
        folder = self.store.conn.execute(
            "SELECT folder_path FROM locations LIMIT 1").fetchone()[0]
        self.assertEqual(
            len(self.titles({"folder": folder,
                             "folder_match": "exact"})), 2)
        self.assertEqual(
            len(self.titles({"folder": folder[:-1],
                             "folder_match": "exact"})), 0)

    def test_regex_takes_precedence_over_exact(self):
        self.assertEqual(
            self.titles({"subject": "請求書.*", "subject_match": "exact",
                         "regex": True}),
            ["請求書", "請求書 1月分"])

    def test_exact_short_term_and_timing_log(self):
        log = self.root / "data" / "app.log"
        mcm.set_timing_log_path(log)
        try:
            self.assertEqual(
                self.titles({"subject": "請求", "subject_match": "exact"}),
                [])
        finally:
            mcm.set_timing_log_path(None)
        text = log.read_text(encoding="utf-8")
        self.assertIn("[timing]", text)
        self.assertIn("詳細検索", text)
        self.assertIn("結果 0 件", text)

    def test_sender_and_body_intersect(self):
        self.assertEqual(
            self.titles({"sender": "exa", "body": "確認ください"}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"sender": "com", "body": "本文です"}), [])

    def test_multi_terms_and_or_per_field(self):
        # Default inside a field is all terms.
        self.assertEqual(
            self.titles({"subject": "1月分 請求書",
                         "multi_terms": True}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"subject": "請求書 見積書",
                         "multi_terms": True}),
            [])
        # Any term, chosen per field.
        self.assertEqual(
            self.titles({"subject": "請求書 見積書",
                         "multi_terms": True,
                         "subject_terms_joiner": "OR"}),
            ["請求書", "請求書 1月分"])
        # Field joiners are independent of the field-to-field
        # joiner: sender any-of, and body must also match.
        self.assertEqual(
            self.titles({"sender": "nobody@example.jp sender@example.jp",
                         "sender_terms_joiner": "OR",
                         "body": "確認ください",
                         "multi_terms": True}),
            ["請求書 1月分"])
        # Keyword terms may match in different columns.
        self.assertEqual(
            self.titles({"keyword": "請求書 確認ください",
                         "multi_terms": True}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"keyword": "請求書 確認ください",
                         "multi_terms": True,
                         "keyword_terms_joiner": "OR"}),
            ["請求書", "請求書 1月分"])

    def test_multi_terms_quoted_phrase_and_legacy(self):
        self.assertEqual(
            mcm.split_cond_terms('"請求書 1月分" 確認'),
            ["請求書 1月分", "確認"])
        self.assertEqual(
            mcm.split_cond_terms(
                '"a ' + chr(92) + '"b' + chr(92) + '" c"'),
            ['a "b" c'])
        self.assertEqual(
            self.titles({"subject": '"請求書 1月分"',
                         "multi_terms": True}),
            ["請求書 1月分"])
        # A condition saved before multi-term support keeps its
        # spaces as one phrase, in order.
        self.assertEqual(
            self.titles({"subject": "請求書 1月分"}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"subject": "1月分 請求書"}), [])

    def test_multi_terms_exact_header_attachment_folder(self):
        self.assertEqual(
            self.titles({"subject": "請求書 見積書",
                         "subject_match": "exact",
                         "subject_terms_joiner": "OR",
                         "multi_terms": True}),
            ["請求書"])
        self.assertEqual(
            self.titles({"subject": "請求書 見積書",
                         "subject_match": "exact",
                         "multi_terms": True}),
            [])
        self.assertEqual(
            self.titles({"header_name": "X-Mailer",
                         "header_value": "TestMailer 10.0",
                         "multi_terms": True}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"header_name": "X-Mailer",
                         "header_value": "Other TestMailer",
                         "header_value_terms_joiner": "OR",
                         "multi_terms": True}),
            ["請求書", "請求書 1月分"])
        self.assertEqual(
            self.titles({"attachment": "請求書.pdf 見積書.pdf",
                         "attachment_match": "exact",
                         "attachment_terms_joiner": "OR",
                         "multi_terms": True}),
            ["請求書"])
        folder = self.store.conn.execute(
            "SELECT folder_path FROM locations LIMIT 1").fetchone()[0]
        self.assertEqual(
            len(self.titles({"folder": f"{folder} old",
                             "folder_match": "exact",
                             "folder_terms_joiner": "OR",
                             "multi_terms": True})), 2)
        self.assertEqual(
            len(self.titles({"folder": f"{folder} old",
                             "folder_match": "exact",
                             "multi_terms": True})), 0)

    def test_multi_terms_regex_and_case_and_fts(self):
        # A regex stays one whole pattern, spaces included, and
        # the terms joiner does not split it.
        self.assertEqual(
            self.titles({"subject": "請求書 1月分|見積書",
                         "subject_terms_joiner": "OR",
                         "multi_terms": True, "regex": True}),
            ["請求書 1月分"])
        self.assertEqual(
            len(self.titles({"sender": "SENDER@EXAMPLE.JP other",
                             "sender_terms_joiner": "OR",
                             "multi_terms": True,
                             "case_sensitive": True})), 0)
        # FTS narrowing with any-of terms, and with a short term
        # mixed in on both joiners, stays correct.
        self.assertEqual(
            self.titles({"sender": "exa",
                         "body": "確認ください 存在しない語",
                         "body_terms_joiner": "OR",
                         "multi_terms": True}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"body": "確認ください 確認",
                         "multi_terms": True}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"body": "存在しない語 確認",
                         "body_terms_joiner": "OR",
                         "multi_terms": True}),
            ["請求書 1月分"])
        self.assertEqual(
            self.titles({"body": "存在しない語 もう一つ",
                         "body_terms_joiner": "OR",
                         "multi_terms": True}),
            [])

    def test_multi_terms_form_summary_and_tag_rule(self):
        cond = mcm.cond_from_form({
            "sender": "a@example.jp b@example.jp",
            "sender_terms_joiner": "OR",
            "subject": "請求書", "subject_match": "exact"})
        self.assertTrue(cond["multi_terms"])
        self.assertEqual(cond["sender_terms_joiner"], "OR")
        self.assertEqual(cond["subject_terms_joiner"], "AND")
        self.assertEqual(cond["subject_match"], "exact")
        summary = mcm.cond_summary(cond)
        self.assertIn("[a@example.jp / b@example.jp]", summary)
        self.assertIn("完全一致", summary)
        html = mcm.cond_inputs_html(cond)
        self.assertIn("name='sender_terms_joiner'", html)
        self.assertIn("name='header_value_terms_joiner'", html)
        self.assertIn("どれか一致", html)
        # Saved and read back, the rule keeps its meaning at
        # scan time as well as in search.
        self.store.add_tag_rule_cond("複数語", cond)
        rule = self.store.list_tag_rules()[-1]
        saved = self.store.rule_cond(rule)
        values = {"subject": "請求書", "sender": "b@example.jp",
                  "recipients": "", "body": "", "to": "", "cc": "",
                  "attachment": "", "folder": ""}
        self.assertTrue(self.store._cond_matches(saved, values, []))
        values["subject"] = "請求書 1月分"
        self.assertFalse(self.store._cond_matches(saved, values, []))
        # A legacy saved condition without the marker still
        # matches its spaced value as one phrase.
        legacy = {"subject": "請求書 1月分", "joiner": "AND",
                  "regex": False, "case_sensitive": False}
        values["subject"] = "請求書 1月分"
        self.assertTrue(self.store._cond_matches(legacy, values, []))
        values["subject"] = "1月分 請求書"
        self.assertFalse(self.store._cond_matches(legacy, values, []))


class ExcludeSearchTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "x1@example.jp", "請求書の送付", "請求金額は100円です",
            date="Mon, 7 Dec 2026 10:00:00 +0900"))
        (inbox / "2").write_bytes(make_mail(
            "x2@example.jp", "請求書と見積書", "見積金額は200円です",
            date="Tue, 8 Dec 2026 10:00:00 +0900"))
        (inbox / "3").write_bytes(make_mail(
            "x3@example.jp", "会議の案内", "来週の会議です",
            date="Wed, 9 Dec 2026 10:00:00 +0900"))
        self.store = mcm.Store(self.root / "data", background_delay=0)
        source = self.store.get_source(self.store.add_source(
            "sylpheed", "sylpheed", str(mailbox)))
        self.store.scan_source(source)

    def tearDown(self):
        self.store.conn.close()
        self.tmp.cleanup()

    def titles(self, cond):
        return sorted(r["title"] for r in self.store.search_cases(cond))

    def test_advanced_exclude_field(self):
        # Subject contains 請求書, body does not contain 見積.
        self.assertEqual(
            self.titles({"subject": "請求書",
                         "body": "見積", "body_match": "exclude"}),
            ["請求書の送付"])
        # Exclude alone is allowed in advanced search.
        self.assertEqual(
            self.titles({"subject": "請求書",
                         "subject_match": "exclude"}),
            ["会議の案内"])

    def test_advanced_exclude_multi_term(self):
        # どれか一致 + 含まれない: neither term may be present.
        self.assertEqual(
            self.titles({"keyword": "請求書",
                         "body": "見積 会議",
                         "body_match": "exclude",
                         "body_terms_joiner": "OR",
                         "multi_terms": True}),
            ["請求書の送付"])

    def test_exclude_only_rule_is_refused(self):
        with self.assertRaises(ValueError):
            mcm.validate_cond({"body": "見積",
                               "body_match": "exclude"})
        # With a positive condition it is accepted, and the rule
        # matcher mirrors the search semantics.
        cond = {"subject": "請求書", "body": "見積",
                "body_match": "exclude", "joiner": "AND"}
        mcm.validate_cond(cond)
        values = {"subject": "請求書の送付", "sender": "",
                  "recipients": "", "body": "請求金額は100円です"}
        self.assertTrue(
            mcm.Store._cond_matches(cond, values, []))
        values["body"] = "見積金額は200円です"
        self.assertFalse(
            mcm.Store._cond_matches(cond, values, []))
        self.assertIn("含まれない", mcm.cond_summary(cond))

    def test_top_search_minus_term(self):
        rows = self.store.list_cases(query="請求書 -見積書")
        self.assertEqual([r["title"] for r in rows], ["請求書の送付"])
        self.assertEqual(
            self.store.count_cases(query="請求書 -見積書"), 1)
        # Short excluded term is verified exactly.
        rows = self.store.list_cases(query="請求 -見積")
        self.assertEqual([r["title"] for r in rows], ["請求書の送付"])
        # Exclusion only: newest mail without the term.
        rows = self.store.list_cases(query="-請求書")
        self.assertEqual([r["title"] for r in rows], ["会議の案内"])


class ShutdownGuardTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.store = mcm.Store(Path(self.tmp.name) / "data")
        self.app = mcm.App(self.store)
        self.started = threading.Event()
        self.release = threading.Event()

        def slow_optimize(**_kwargs):
            self.started.set()
            self.release.wait(timeout=10)
            return {"before": {"db_bytes": 100},
                    "after": {"db_bytes": 90}}

        self.store.optimize_db = slow_optimize
        self.store.wait_storage_migration(timeout=10)
        self.store.wait_fts_rebuild(timeout=10)

    def tearDown(self):
        self.release.set()
        mcm._exit_guard["try_begin"] = None
        self.store.conn.close()
        self.tmp.cleanup()

    def wait_maintenance_done(self):
        for _ in range(100):
            if not self.app.maintenance_running():
                return
            time.sleep(0.05)
        self.fail("maintenance did not finish")

    def test_shutdown_refused_while_optimizing(self):
        self.assertTrue(self.app.start_maintenance())
        self.assertTrue(self.started.wait(timeout=5))
        # App-level claim (tray and web exit both go through it).
        self.assertFalse(self.app.try_begin_shutdown())
        # The module-level guard used by the early tray exit agrees.
        mcm._exit_guard["try_begin"] = self.app.try_begin_shutdown
        self.assertFalse(mcm.try_begin_shutdown())
        self.release.set()
        self.wait_maintenance_done()
        # Once optimization finishes, exit proceeds normally.
        self.assertTrue(mcm.try_begin_shutdown())
        # And optimization cannot start once shutdown is claimed.
        self.assertFalse(self.app.start_maintenance())

    def test_web_shutdown_refused_while_optimizing(self):
        shutdown_calls = []
        self.app.server = types.SimpleNamespace(
            shutdown=lambda: shutdown_calls.append(True))
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(self.app))
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever,
                                  daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)

        def post_shutdown():
            conn = http.client.HTTPConnection("127.0.0.1", port,
                                              timeout=10)
            try:
                body = urllib.parse.urlencode({"csrf": self.app.csrf})
                conn.request(
                    "POST", "/shutdown", body=body,
                    headers={"Content-Type":
                             "application/x-www-form-urlencoded"})
                response = conn.getresponse()
                return response.status, response.read().decode(
                    "utf-8", "replace")
            finally:
                conn.close()

        self.assertTrue(self.app.start_maintenance())
        self.assertTrue(self.started.wait(timeout=5))
        status, body = post_shutdown()
        self.assertEqual(status, 200)
        self.assertIn("最適化の実行中は終了できません", body)
        self.assertEqual(shutdown_calls, [])

        self.release.set()
        self.wait_maintenance_done()
        status, body = post_shutdown()
        self.assertEqual(status, 200)
        self.assertIn("終了しました", body)
        for _ in range(100):
            if shutdown_calls:
                break
            time.sleep(0.05)
        self.assertEqual(shutdown_calls, [True])

    def test_scan_button_message_while_busy(self):
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(self.app))
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever,
                                  daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)

        def post_scan(quick=False):
            conn = http.client.HTTPConnection("127.0.0.1", port,
                                              timeout=10)
            try:
                fields = {"csrf": self.app.csrf}
                if quick:
                    fields["quick"] = "1"
                body = urllib.parse.urlencode(fields)
                conn.request(
                    "POST", "/scan", body=body,
                    headers={"Content-Type":
                             "application/x-www-form-urlencoded"})
                response = conn.getresponse()
                response.read()
                return response.status, response.getheader("Location")
            finally:
                conn.close()

        busy_msg = urllib.parse.quote(
            "スキャンまたは最適化の実行中です。終わってから実行してください")
        # While a scan is running, both buttons report busy instead of
        # silently returning.
        self.app.scan_state["running"] = True
        try:
            for quick in (False, True):
                status, location = post_scan(quick=quick)
                self.assertEqual(status, 303)
                self.assertEqual(location, "/sources?msg=" + busy_msg)
        finally:
            self.app.scan_state["running"] = False
        # Same while optimization is running.
        self.assertTrue(self.app.start_maintenance())
        self.assertTrue(self.started.wait(timeout=5))
        status, location = post_scan(quick=True)
        self.assertEqual(status, 303)
        self.assertEqual(location, "/sources?msg=" + busy_msg)
        self.release.set()
        self.wait_maintenance_done()



class BackgroundStatusTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.store = mcm.Store(Path(self.tmp.name) / "data")
        self.store.wait_storage_migration(timeout=10)
        self.store.wait_fts_rebuild(timeout=10)
        self.app = mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(self.app))
        self.port = server.server_address[1]
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        self.addCleanup(self.store.conn.close)
        self.addCleanup(self.tmp.cleanup)

    def request(self, method, path, fields=None):
        conn = http.client.HTTPConnection("127.0.0.1", self.port,
                                          timeout=10)
        try:
            body = (urllib.parse.urlencode(fields)
                    if fields is not None else None)
            headers = ({"Content-Type":
                        "application/x-www-form-urlencoded"}
                       if fields is not None else {})
            conn.request(method, path, body=body, headers=headers)
            response = conn.getresponse()
            return (response.status, response.getheader("Location"),
                    response.read().decode("utf-8", "replace"))
        finally:
            conn.close()

    def test_background_progress_and_completion_visible(self):
        self.store._bg_set("fts", state="running", done=50, total=200)
        status = self.store.background_status()
        self.assertTrue(status["running"])
        self.assertEqual(status["items"]["fts"]["percent"], 25)
        self.assertIn("インデックス再構築は実行中です (25%", status["message"])
        self.assertIn("失敗ではありません", status["message"])
        code, _loc, body = self.request("GET", "/sources")
        self.assertEqual(code, 200)
        self.assertIn("背景処理:", body)
        self.assertIn("インデックス再構築は実行中です", body)
        self.assertIn("disabled>データベースを最適化", body)
        code, _loc, body = self.request("GET", "/api/background-status")
        self.assertEqual(code, 200)
        self.assertTrue(json.loads(body)["running"])
        self.store._bg_set("fts", state="done", done=200)
        status = self.store.background_status()
        self.assertFalse(status["running"])
        self.assertIn("インデックス再構築は完了しています",
                      status["message"])
        self.assertIn("データ移行は完了しています", status["message"])

    def test_background_at_100_percent_says_finishing(self):
        # All rows processed but catch-up/completion still pending:
        # the display must not read as plain running at 100%.
        self.store._bg_set("fts", state="running",
                           done=220186, total=220186)
        status = self.store.background_status()
        self.assertTrue(status["running"])
        self.assertIn("インデックス再構築は全件処理済みで仕上げ中です",
                      status["message"])
        self.assertNotIn("実行中です (100%", status["message"])
        self.assertIn("失敗ではありません", status["message"])
        code, _loc, body = self.request("GET", "/sources")
        self.assertEqual(code, 200)
        self.assertIn("全件処理済みで仕上げ中です", body)
        self.assertIn("disabled>データベースを最適化", body)
        # The explicit finishing state reads the same even before
        # the counters reach the total.
        self.store._bg_set("fts", state="done", done=220186)
        self.store._bg_set("storage", state="finishing",
                           done=10, total=200)
        status = self.store.background_status()
        self.assertTrue(status["running"])
        self.assertIn("データ移行は全件処理済みで仕上げ中です",
                      status["message"])
        self.store._bg_set("storage", state="done", done=200)
        status = self.store.background_status()
        self.assertFalse(status["running"])
        self.assertIn("インデックス再構築は完了しています",
                      status["message"])
        self.assertIn("データ移行は完了しています", status["message"])

    def test_optimize_refusal_is_waiting_not_failure(self):
        self.store._bg_set("storage", state="running", done=1, total=10)
        self.assertFalse(self.app.start_maintenance())
        self.assertEqual(self.app.maint_state["status"], "waiting")
        self.assertIn("まだ実行できません",
                      self.app.maint_state["message"])
        self.assertNotIn("失敗", self.app.maint_state["message"])
        code, location, _body = self.request(
            "POST", "/maintenance/optimize", {"csrf": self.app.csrf})
        self.assertEqual(code, 303)
        note = urllib.parse.unquote(location)
        self.assertIn("最適化はまだ実行できません", note)
        self.assertNotIn("失敗", note)
        # The store-level refusal is the same wait state.
        self.store._storage_migrating = True
        try:
            with self.assertRaises(mcm.BackgroundWorkRunning):
                self.store.optimize_db()
        finally:
            self.store._storage_migrating = False

    def test_maintenance_status_tracks_elapsed_and_done(self):
        started = threading.Event()
        release = threading.Event()

        def slow_optimize(**_kwargs):
            started.set()
            release.wait(timeout=10)
            return {"before": {"db_bytes": 100},
                    "after": {"db_bytes": 90}}

        self.store.optimize_db = slow_optimize
        self.assertTrue(self.app.start_maintenance())
        self.assertTrue(started.wait(timeout=5))
        code, _loc, body = self.request(
            "GET", "/api/maintenance-status")
        self.assertEqual(code, 200)
        state = json.loads(body)
        self.assertTrue(state["running"])
        self.assertEqual(state["status"], "running")
        self.assertIn("background", state)
        release.set()
        for _ in range(100):
            if not self.app.maintenance_running():
                break
            time.sleep(0.05)
        self.assertEqual(self.app.maint_state["status"], "done")
        self.assertIn("最適化が終わりました",
                      self.app.maint_state["message"])


class TrayStateTest(unittest.TestCase):
    def tearDown(self):
        mcm._tray_state["set_ready"] = None
        mcm._tray_state["ready"] = False
        mcm._tray_balloon["show"] = None
        mcm._tray_balloon["pending"] = []
        mcm._tray_balloon["shown_at"] = 0.0

    def test_tray_set_ready_without_tray_is_noop(self):
        mcm.tray_set_ready()  # no tray registered: must not raise
        self.assertTrue(mcm._tray_state["ready"])

    def test_tray_set_ready_calls_registered_switch(self):
        calls = []
        mcm._tray_state["set_ready"] = lambda: calls.append(True)
        mcm.tray_set_ready()
        self.assertEqual(calls, [True])

    def test_tray_set_ready_swallows_switch_errors(self):
        def boom():
            raise RuntimeError("tray gone")
        mcm._tray_state["set_ready"] = boom
        mcm.tray_set_ready()  # must not raise

    def test_tray_balloon_before_registration_is_queued(self):
        mcm.tray_balloon("Mail Case Manager", "起動しました")
        shown = []
        pending = mcm._register_tray_balloon(
            lambda title, text: shown.append((title, text)))
        self.assertEqual(pending,
                         [("Mail Case Manager", "起動しました")])
        self.assertEqual(mcm._tray_balloon["pending"], [])

    def test_ready_balloon_waits_for_gap_after_starting(self):
        shown = []
        mcm._register_tray_balloon(
            lambda title, text: shown.append(text))
        mcm.tray_balloon("Mail Case Manager", "起動中です")
        old_gap = mcm.TRAY_BALLOON_GAP_SECONDS
        mcm.TRAY_BALLOON_GAP_SECONDS = 0.2
        try:
            mcm.tray_balloon("Mail Case Manager", "起動しました",
                             wait_for_gap=True)
            self.assertEqual(shown, ["起動中です"])
            for _ in range(100):
                if len(shown) == 2:
                    break
                time.sleep(0.05)
        finally:
            mcm.TRAY_BALLOON_GAP_SECONDS = old_gap
        self.assertEqual(shown, ["起動中です", "起動しました"])


class ScanStallTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")

    def tearDown(self):
        self.store.conn.close()
        self.tmp.cleanup()

    def test_pages_and_progress_during_locked_scan(self):
        mailbox = self.root / "sylpheed" / "inbox"
        mailbox.mkdir(parents=True)
        for i in range(30):
            (mailbox / str(i + 1)).write_bytes(make_mail(
                f"s{i}@example.jp", f"件名{i}", "本文です"))
        source_id = self.store.add_source("sy", "sylpheed",
                                          str(self.root / "sylpheed"))
        source = self.store.get_source(source_id)
        self.store.get_setting("accent")  # warm the settings cache
        self.store.stats()  # warm aggregates
        # Another writer holds the database write lock, as a
        # background migration batch used to while the scan waited
        # out its busy_timeout holding the store lock.
        blocker = sqlite3.connect(str(self.store.db_path))
        blocker.isolation_level = None
        blocker.execute("BEGIN IMMEDIATE")
        blocker.execute(
            "UPDATE settings SET value = value WHERE key = 'accent'")
        progress_calls = []
        result = {}
        thread = threading.Thread(
            target=lambda: result.update(self.store.scan_source(
                source,
                progress=lambda n, f, t=None, current="":
                    progress_calls.append((f, t, current)))),
            daemon=True)
        thread.start()
        try:
            time.sleep(1.0)
            started = time.monotonic()
            self.store.get_setting("accent")
            self.store.stats()
            self.store.list_cases()
            self.assertLess(time.monotonic() - started, 2.0)
            # Progress named the mail being processed.
            self.assertTrue(any(c[2] for c in progress_calls))
        finally:
            blocker.execute("ROLLBACK")
            blocker.close()
        thread.join(timeout=30)
        self.assertFalse(thread.is_alive())
        self.assertEqual(result.get("found"), 30)

    def test_background_write_pauses_during_scan(self):
        self.store._scan_active = 1
        conn = sqlite3.connect(str(self.store.db_path))
        conn.isolation_level = None
        done = []
        thread = threading.Thread(
            target=lambda: done.append(self.store._run_background_write(
                conn, lambda: conn.execute(
                    "UPDATE settings SET value = value "
                    "WHERE key = 'accent'"))),
            daemon=True)
        thread.start()
        time.sleep(0.7)
        self.assertEqual(done, [])
        self.store._scan_active = 0
        thread.join(timeout=10)
        self.assertFalse(thread.is_alive())
        conn.close()

    def test_scan_status_elapsed_keeps_moving(self):
        app = mcm.App(self.store)
        app.scan_state.update(running=True, message="スキャン中",
                              started_at=time.time() - 65,
                              updated_at=time.time() - 60,
                              current="/mail/inbox/4401")
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever,
                                  daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
        try:
            conn.request("GET", "/api/scan-status")
            response = conn.getresponse()
            state = json.loads(response.read().decode("utf-8"))
        finally:
            conn.close()
        self.assertGreaterEqual(state["elapsed"], 65)
        self.assertGreaterEqual(state["stale_seconds"], 60)
        self.assertEqual(state["current"], "/mail/inbox/4401")

    def test_large_iso2022_body_decodes_fast(self):
        body = ("あ" * 200000).encode("iso2022_jp")
        started = time.monotonic()
        text = mcm._decode_iso2022_lenient(body)
        self.assertEqual(len(text), 200000)
        self.assertLess(time.monotonic() - started, 2.0)



if __name__ == "__main__":
    unittest.main()
