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
        # No date given -> every case (the screen shows the
        # target count before executing).
        self.assertEqual(
            self.store.bulk_update_status_by_date("完了"), 25)
        self.assertEqual(self.store.count_cases(status="未対応"), 0)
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
        # Registered while present, then disconnected: adding
        # a nonexistent path is refused up front now.
        (self.root / "missing-mailbox").mkdir()
        source = self.add("sylpheed", self.root / "missing-mailbox")
        (self.root / "missing-mailbox").rmdir()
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
        for label in ("通常スキャン", "クイックスキャン"):
            html = mcm.scan_record_html(
                label, "2026-12-17T00:42:00+00:00", 60, "検出 1 通")
            self.assertIn("分終了", html)

    def test_errored_scan_record_shows_error(self):
        (self.root / "missing-mailbox").mkdir()
        source = self.add("sylpheed", self.root / "missing-mailbox")
        (self.root / "missing-mailbox").rmdir()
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
        # Pickers list tags most used first, with counts; a
        # rule-only tag counts as zero and sinks to the end.
        self.store.add_tag_rule("未使用", "subject", "存在しない語")
        self.assertEqual(
            self.store.tags_by_use(),
            [("月末", 2), ("請求", 2), ("経理", 1),
             ("重要", 1), ("未使用", 0)])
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
            {"matched": 2, "new_cases": 1, "truncated": False})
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

    def test_to_cc_condition_and_period_bulk(self):
        mailbox, _inbox = self._mailbox_with([
            # Latest mail in 2025-03, To is the target.
            make_mail("p1@example.jp", "旧案件", "本文",
                      date="Mon, 10 Mar 2025 10:00:00 +0900",
                      to="target@example.jp",
                      cc="other@example.jp"),
            # Target only in Cc.
            make_mail("p2@example.jp", "Cc案件", "本文",
                      date="Tue, 11 Mar 2025 10:00:00 +0900",
                      to="other@example.jp",
                      cc="target@example.jp"),
            # Mail in the period but a newer latest mail after
            # it: period operations must not include this case.
            make_mail("p3@example.jp", "継続案件", "本文",
                      date="Wed, 12 Mar 2025 10:00:00 +0900",
                      to="target@example.jp"),
            make_mail("p4@example.jp", "Re: 継続案件", "本文",
                      references=["p3@example.jp"],
                      date="Mon, 7 Apr 2025 10:00:00 +0900",
                      to="target@example.jp"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        # A To condition matches To only, not Cc, even though
        # FTS narrowing goes through the combined recipients
        # column; the date limit applies to the matching mail.
        cond = mcm.cond_from_form({"to": "target@example.jp"})
        self.assertEqual(
            self.store.count_new_flag_by_condition(
                cond, date_to="2025-03-31"),
            {"matched": 2, "new_cases": 1, "truncated": False})
        cond = mcm.cond_from_form({"cc": "target@example.jp"})
        self.assertEqual(
            self.store.count_new_flag_by_condition(
                cond, date_to="2025-03-31")["matched"], 1)
        # Period counts use the latest message date: the
        # continuing case is outside, both dates empty is all.
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE cases SET new_flag = 1")
            self.store.conn.commit()
        self.assertEqual(
            self.store.count_cases_by_period(
                "", "2025-03-31", "", "完了"),
            {"matched": 2, "new_cases": 2, "status_cases": 2})
        self.assertEqual(
            self.store.count_cases_by_period("", "", "", "完了"),
            {"matched": 3, "new_cases": 3, "status_cases": 3})
        # Clearing new flags by period touches only the period.
        self.assertEqual(
            self.store.clear_new_flag_by_period("", "2025-03-31"), 2)
        self.assertEqual(self.store.stats()["new_cases"], 1)
        # Completing by period likewise, and also clears new.
        self.assertEqual(
            self.store.bulk_update_status_by_date(
                "完了", date_to="2025-03-31"), 2)
        self.assertEqual(
            self.store.count_cases(status="完了"), 2)
        self.assertEqual(
            self.store.count_cases(status="未対応"), 1)

    def test_date_range_boundaries_and_settings_cache(self):
        mailbox, _inbox = self._mailbox_with([
            # 2026-12-07 01:00 UTC.
            make_mail("a1@example.jp", "依頼A", "本文A",
                      date="Mon, 7 Dec 2026 10:00:00 +0900"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        # Local calendar date, no slack: the mail's local day
        # matches, the days around it do not, in count, list,
        # advanced search, and period bulk alike.
        from datetime import timedelta
        message = self.store.case_messages(
            self.store.list_cases()[0]["id"])[0]
        local_day = datetime.fromisoformat(
            message["date_iso"]).astimezone().date()
        day = local_day.isoformat()
        before = (local_day - timedelta(days=1)).isoformat()
        after = (local_day + timedelta(days=1)).isoformat()
        self.assertEqual(self.store.count_cases(
            date_from=day, date_to=day), 1)
        self.assertEqual(self.store.count_cases(
            date_from=after), 0)
        self.assertEqual(self.store.count_cases(
            date_to=before), 0)
        self.assertEqual(len(self.store.list_cases(
            date_from=day, date_to=day)), 1)
        self.assertEqual(len(self.store.search_cases(
            {"date_from": day, "date_to": day})), 1)
        self.assertEqual(self.store.search_cases(
            {"date_from": after}), [])
        self.assertEqual(
            self.store.count_cases_by_period(day, day)["matched"], 1)
        self.assertEqual(
            self.store.count_cases_by_period(after, "")["matched"], 0)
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
        self.assertIn(
            'const knownTags = [{"name": "後で", "count": 1, '
            '"group": 0}, {"name": "重要", "count": 1, '
            '"group": 0}];', body)
        self.assertIn('class="tag-menu-filter"', body)
        self.assertIn("class='tag-filter'", body)
        self.assertIn("タグを絞り込み", body)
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
        # Quick tag picker beside the pinned tags: choosing a tag
        # filters at once and keeps the other conditions, the
        # current filter and a clear link are shown, and a
        # has-not filter can switch back to has.
        self.store.bulk_update_tags([case["id"]], ["重要", "後で"])
        status_q = urllib.parse.quote("対応中")
        status, _h, body = request(
            "GET", f"/?status={status_q}")
        self.assertEqual(status, 200)
        self.assertIn("aria-label='タグを選んで表示'", body)
        self.assertIn("タグを選んで表示", body)
        self.assertIn(
            f"data-url='/?status={status_q}&amp;"
            f"tag={urllib.parse.quote('後で')}'", body)
        status, _h, body = request(
            "GET", "/?tag=" + urllib.parse.quote("後で"))
        self.assertEqual(status, 200)
        self.assertIn("HTTP依頼", body)
        self.assertIn("「後で」が付いている案件を表示中", body)
        self.assertIn("タグ絞り込みを解除", body)
        self.assertIn(
            "class='tag-leaf selected' data-value='後で' "
            "data-tag='後で'", body)
        status, _h, body = request(
            "GET", "/?tag=" + urllib.parse.quote("後で")
            + "&tag_mode=not")
        self.assertEqual(status, 200)
        self.assertNotIn("HTTP依頼", body)
        self.assertIn("「後で」が付いていない案件を表示中", body)
        self.assertIn(
            "「後で」が付いていない</span> ▼</button>", body)
        self.assertIn(
            f"data-url='/?tag={urllib.parse.quote('後で')}'",
            body)
        self.store.bulk_update_tags(
            [case["id"]], ["重要", "後で"], remove=True)
        # Tags page offers a dropdown for top tags as well as the
        # checkboxes and the new-tag input, and saving through the
        # dropdown adds the tag.
        status, _h, body = request("GET", "/tags")
        self.assertEqual(status, 200)
        self.assertIn("name='top_tag_select'", body)
        self.assertIn("ドロップダウンから追加", body)
        self.assertIn("トップページに表示するタグとグループ", body)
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
        status, headers, body = request(
            "POST", "/cases/clear-new-by-condition/preview", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        # The error re-renders the tags page with the typed
        # condition intact instead of redirecting it away.
        self.assertEqual(status, 200)
        self.assertIn("含まれない", body)
        self.assertIn('value="HTTP依頼"', body)

        # Period bulk operations: the top page card leads to a
        # count preview, and both executing forms are offered
        # there.  Both dates empty means every case.
        status, _h, body = request("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn(
            "期間で一括操作: ステータス変更 / 新着マーク削除", body)
        self.assertIn("ステータスを一括変更", body)
        self.assertIn("新着マークを一括削除", body)
        self.assertIn(
            "ステータスは変わらず、新着マークだけが消えます", body)
        self.assertIn("/cases/bulk-by-period/preview", body)
        self.assertIn("最新メール日が期間内の案件が対象です", body)
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE cases SET new_flag = 1 WHERE id = ?",
                (case["id"],))
            self.store.conn.commit()
        form = urllib.parse.urlencode(
            {"csrf": csrf, "status": "完了"})
        status, _h, body = request(
            "POST", "/cases/bulk-by-period/preview", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 200)
        self.assertIn("対象の案件は 1 件です", body)
        self.assertIn("ステータスを一括変更", body)
        self.assertIn("新着マークも消えます", body)
        self.assertIn("新着マークを一括削除", body)
        self.assertIn("新着マークだけが消えます", body)
        self.assertIn(
            "ステータス・タグ・メモ・期限は\n  変わりません", body)
        self.assertIn("/cases/bulk-status-by-date", body)
        self.assertIn("/cases/clear-new-by-period", body)
        self.assertEqual(
            self.store.get_case(case["id"])["new_flag"], 1)
        status, headers, _b = request(
            "POST", "/cases/clear-new-by-period", body=form,
            headers={"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 303)
        self.assertEqual(
            self.store.get_case(case["id"])["new_flag"], 0)
        # Clearing the new flag by period leaves the status alone.
        self.assertEqual(
            self.store.get_case(case["id"])["status"], "対応中")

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


class TagGroupTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True)
        for i, subject in enumerate(
                ["請求の件", "見積の件", "私用の件"], 1):
            (inbox / str(i)).write_bytes(make_mail(
                f"g{i}@example.jp", subject, f"本文{i}です"))
        source = self.store.get_source(self.store.add_source(
            "sylpheed", "sylpheed", str(mailbox)))
        self.store.scan_source(source)
        self.cases = {c["title"]: int(c["id"])
                      for c in self.store.list_cases()}
        self.store.bulk_update_tags(
            [self.cases["請求の件"]], ["請求"])
        self.store.bulk_update_tags(
            [self.cases["見積の件"]], ["見積"])
        self.store.bulk_update_tags(
            [self.cases["私用の件"]], ["私用"])
        self.work = self.store.create_tag_group("仕事")
        self.billing = self.store.create_tag_group(
            "請求関係", self.work)
        self.store.assign_tags_to_group(["請求"], self.billing)
        self.store.assign_tags_to_group(["見積"], self.work)

    def tearDown(self):
        self.store.conn.close()
        self.tmp.cleanup()

    def test_nested_group_filter_includes_descendants(self):
        self.assertEqual(
            self.store.tag_group_path(self.billing),
            "仕事 / 請求関係")
        self.assertEqual(
            sorted(self.store.tags_in_tag_group(self.work)),
            ["見積", "請求"])
        self.assertEqual(
            self.store.count_cases(tag_group=self.work), 2)
        titles = {c["title"] for c in self.store.list_cases(
            tag_group=self.work)}
        self.assertEqual(titles, {"請求の件", "見積の件"})
        self.assertEqual(
            self.store.count_cases(tag_group=self.billing), 1)
        self.assertEqual(
            self.store.count_cases(tag_group=self.work,
                                   tag_mode="not"), 1)
        rows = self.store.search_cases(
            {"tag_group": self.work, "tag_mode": "has"})
        self.assertEqual(
            {r["title"] for r in rows}, {"請求の件", "見積の件"})
        rows = self.store.search_cases(
            {"tag_group": self.work, "tag_mode": "not"})
        self.assertEqual({r["title"] for r in rows}, {"私用の件"})
        empty = self.store.create_tag_group("空")
        self.assertEqual(
            self.store.count_cases(tag_group=empty), 0)
        self.assertEqual(
            self.store.count_cases(tag_group=empty,
                                   tag_mode="not"), 3)

    def test_tag_and_or_search_with_groups(self):
        # 請求の件: 請求+見積 / 見積の件: 見積+私用 / 私用の件: 私用
        self.store.bulk_update_tags(
            [self.cases["請求の件"]], ["見積"])
        self.store.bulk_update_tags(
            [self.cases["見積の件"]], ["私用"])

        def titles(rows):
            return {r["title"] for r in rows}

        # AND: all of the checked tags.
        self.assertEqual(
            titles(self.store.list_cases(tag="請求,見積")),
            {"請求の件"})
        self.assertEqual(
            self.store.count_cases(tag="請求,見積"), 1)
        # OR: any of them.
        self.assertEqual(
            titles(self.store.list_cases(
                tag="請求,見積", tag_joiner="OR")),
            {"請求の件", "見積の件"})
        # Negations: none of them, and not all of them.
        self.assertEqual(
            titles(self.store.list_cases(
                tag="請求,見積", tag_mode="not",
                tag_joiner="OR")),
            {"私用の件"})
        self.assertEqual(
            titles(self.store.list_cases(
                tag="請求,見積", tag_mode="not",
                tag_joiner="AND")),
            {"見積の件", "私用の件"})
        # A group is one selection: any tag in it, combined
        # with the other selections.  仕事 holds 請求 and
        # 見積 (and the 請求関係 subgroup), so group AND 私用
        # is the 見積+私用 case, not "all tags in the group".
        self.assertEqual(
            titles(self.store.list_cases(
                tag=f"group:{self.work},私用")),
            {"見積の件"})
        self.assertEqual(
            titles(self.store.list_cases(
                tag=f"group:{self.billing},私用")),
            set())
        self.assertEqual(
            titles(self.store.list_cases(
                tag=f"group:{self.work},私用",
                tag_joiner="OR")),
            {"請求の件", "見積の件", "私用の件"})
        # An empty group never holds: AND with it matches
        # nothing, OR ignores it, none-of-them still works.
        empty = self.store.create_tag_group("空")
        self.assertEqual(
            self.store.count_cases(tag=f"group:{empty},請求"), 0)
        self.assertEqual(
            titles(self.store.list_cases(
                tag=f"group:{empty},請求", tag_joiner="OR")),
            {"請求の件"})
        self.assertEqual(
            titles(self.store.list_cases(
                tag=f"group:{empty},請求", tag_mode="not",
                tag_joiner="OR")),
            {"見積の件", "私用の件"})
        # Advanced search combines the same way.
        self.assertEqual(
            titles(self.store.search_cases(
                {"tag": "請求,見積"})),
            {"請求の件"})
        self.assertEqual(
            titles(self.store.search_cases(
                {"tag": f"group:{self.work},私用"})),
            {"見積の件"})
        self.assertEqual(
            titles(self.store.search_cases(
                {"tag": "請求,見積", "tag_mode": "not",
                 "tag_joiner": "OR"})),
            {"私用の件"})
        # Mode parsing: combined values and legacy ones.
        self.assertEqual(
            mcm.parse_tag_search_mode("has_or"),
            ("has", "OR", "has_or"))
        self.assertEqual(
            mcm.parse_tag_search_mode("not"),
            ("not", "OR", "not_or"))
        self.assertEqual(
            mcm.parse_tag_search_mode("has"),
            ("has", "AND", "has_and"))
        self.assertEqual(
            mcm.parse_tag_search_mode("not", "AND"),
            ("not", "AND", "not_and"))
        # The multiple-choice picker checks tags and whole
        # groups and names them on its button.
        html = mcm.tag_multi_select_html(
            self.store.tags_by_use(),
            self.store.list_tag_groups(),
            self.store.tag_group_members(), name="tag",
            selected=["請求", f"group:{self.work}"])
        self.assertIn("tag-multi-picker", html)
        self.assertIn("value='請求' checked", html)
        self.assertIn(f"value='group:{self.work}' checked", html)
        self.assertIn("このグループ全体 (仕事)", html)
        self.assertIn("請求、仕事", html)

    def test_tag_sits_in_one_group_and_can_move_out(self):
        self.store.assign_tags_to_group(["請求"], self.work)
        self.assertEqual(
            self.store.tag_group_members()["請求"], self.work)
        self.assertEqual(
            self.store.tags_in_tag_group(self.billing), [])
        self.store.assign_tags_to_group(["請求"], 0)
        self.assertNotIn("請求", self.store.tag_group_members())
        with self.assertRaises(ValueError):
            self.store.assign_tags_to_group([], self.work)
        with self.assertRaises(ValueError):
            self.store.assign_tags_to_group(["請求"], 999999)

    def test_group_validation_depth_cycle_and_siblings(self):
        with self.assertRaises(ValueError):
            self.store.create_tag_group("仕事")
        with self.assertRaises(ValueError):
            self.store.create_tag_group("")
        with self.assertRaises(ValueError):
            self.store.update_tag_group(
                self.work, "仕事", self.billing)
        parent = self.billing
        for depth in range(3, mcm.TAG_GROUP_MAX_DEPTH + 1):
            parent = self.store.create_tag_group(
                f"階層{depth}", parent)
        with self.assertRaises(ValueError):
            self.store.create_tag_group("深すぎる", parent)
        self.store.update_tag_group(self.billing, "請求まわり", 0)
        self.assertEqual(
            self.store.tag_group_path(self.billing), "請求まわり")

    def test_delete_group_keeps_tags_and_lifts_children(self):
        self.store.set_setting(
            "top_tag_groups", f"{self.work},{self.billing}")
        self.assertTrue(self.store.delete_tag_group(self.work))
        self.assertNotIn("見積", self.store.tag_group_members())
        groups = {g["id"]: g
                  for g in self.store.list_tag_groups()}
        self.assertIsNone(groups[self.billing]["parent_id"])
        self.assertEqual(
            self.store.tag_group_members()["請求"], self.billing)
        self.assertEqual(
            self.store.get_setting("top_tag_groups"),
            str(self.billing))
        self.assertFalse(self.store.delete_tag_group(self.work))

    def test_tree_html_groups_first_then_ungrouped(self):
        html = mcm.tag_select_html(
            self.store.tags_by_use(),
            self.store.list_tag_groups(),
            self.store.tag_group_members(), name="tag",
            selected="", placeholder="タグ問わず",
            allow_group=True)
        self.assertLess(html.index("仕事"), html.index("私用"))
        self.assertLess(html.index("請求関係"), html.index("請求 ("))
        self.assertIn(
            f"data-value='group:{self.work}'", html)
        self.assertIn("このグループ全体 (仕事)", html)
        self.assertIn("請求 (1件)", html)
        self.assertIn("class='tag-filter'", html)
        self.assertIn("tag-group-toggle", html)
        checks = mcm.tag_checks_html(
            self.store.tags_by_use(), ["請求"], "tag_check",
            self.store.list_tag_groups(),
            self.store.tag_group_members())
        self.assertIn("選択中 1", checks)
        self.assertIn("value='請求' checked", checks)
        # Checked tag groups start open.
        self.assertIn("tag-group-node open", checks)
        # Group nodes must not be divs: pickers sit inside
        # paragraphs, and a div would make the browser close
        # the paragraph and pop the hidden panel open, leaving
        # every candidate visible outside the dropdown.
        self.assertNotIn("<div", html)
        self.assertNotIn("<div", checks)
        self.assertIn("<span class='tag-group-node", html)
        self.assertIn("[hidden]{display:none !important}",
                      mcm.CSS)

    def test_case_tags_show_only_attached_until_dropdown(self):
        html = mcm.case_tags_html(
            self.store.tags_by_use(), ["請求"],
            self.store.list_tag_groups(),
            self.store.tag_group_members())
        # Only the attached tag shows as a chip; the rest
        # of the candidates sit in the hidden panel.
        chip = "<span class='badge case-tag-chip' data-tag='請求'>請求</span>"
        self.assertIn(chip, html)
        self.assertNotIn("data-tag='見積'>見積</span>", html)
        panel = html.index("tag-tree-panel' hidden")
        self.assertLess(html.index(chip), panel)
        self.assertLess(panel, html.index("見積 (1件)"))
        self.assertLess(panel, html.index("name='tags_new'"))
        self.assertIn("タグを追加・削除", html)
        self.assertIn("class='tag-filter'", html)
        self.assertIn("tag-group-toggle", html)
        self.assertIn("value='請求' checked", html)
        self.assertIn("選択中 1", html)
        self.assertNotIn("<div", html)
        # No attached tag reads as none, and a tag typed as
        # new but not saved yet still shows as a chip, so a
        # conflict re-render keeps the edit visible.
        empty = mcm.case_tags_html(
            self.store.tags_by_use(), [],
            self.store.list_tag_groups(),
            self.store.tag_group_members(), "新規, 請求")
        self.assertIn("data-tag='新規'>新規</span>", empty)
        self.assertIn("data-tag='請求'>請求</span>", empty)
        none = mcm.case_tags_html([], [], [], {})
        self.assertIn(">なし</span>", none)
        self.assertIn("既存タグはまだありません", none)
        self.assertIn("name='tags_new'", none)

    def test_pinned_group_menu_has_no_whole_root_leaf(self):
        # The pinned group name itself filters by the whole
        # group, so its caret menu drops the whole-root
        # entry; subgroups keep theirs, because their names
        # in the menu only expand and collapse.
        urls = {
            f"group:{self.work}": f"/?tag_group={self.work}",
            f"group:{self.billing}":
                f"/?tag_group={self.billing}",
            "請求": "/?tag=請求",
            "見積": "/?tag=見積",
        }
        menu = mcm._tag_tree_html(
            self.store.tags_by_use(),
            self.store.list_tag_groups(),
            self.store.tag_group_members(), "links",
            selected="請求", allow_group=True, urls=urls,
            root_group_id=self.work)
        self.assertNotIn("このグループ全体 (仕事)", menu)
        self.assertNotIn(
            f"href='/?tag_group={self.work}'", menu)
        self.assertIn("このグループ全体 (請求関係)", menu)
        self.assertIn(
            f"href='/?tag_group={self.billing}'", menu)
        self.assertIn("見積 (1件)", menu)
        # The selected tag's group says so on its toggle, so
        # closing on pointer-leave cannot hide the selection
        # without a trace.
        self.assertIn("選択中</span>", menu)
        # Search-style pickers keep the whole-group entry:
        # there the group name only expands and collapses.
        picker = mcm.tag_select_html(
            self.store.tags_by_use(),
            self.store.list_tag_groups(),
            self.store.tag_group_members(), name="tag",
            selected=f"group:{self.work}",
            placeholder="タグ問わず", allow_group=True)
        self.assertIn("このグループ全体 (仕事)", picker)
        self.assertIn("選択中</span>", picker)

    def test_rename_tag_follows_every_reference(self):
        self.store.add_tag_rule_cond(
            "請求", {"subject": "請求"})
        self.store.set_setting("top_tags", "請求, 私用")
        result = self.store.rename_tag("請求", "請求書")
        self.assertEqual(result["cases"], 1)
        self.assertEqual(result["rules"], 1)
        self.assertFalse(result["merged"])
        case = self.store.get_case(self.cases["請求の件"])
        self.assertEqual(case["tags"], "請求書")
        self.assertEqual(
            self.store.tag_group_members()["請求書"],
            self.billing)
        self.assertNotIn("請求", self.store.tag_group_members())
        self.assertEqual(
            [r["tag"] for r in self.store.list_tag_rules()],
            ["請求書"])
        self.assertEqual(
            self.store.get_setting("top_tags"), "請求書, 私用")
        self.assertIn("請求書", self.store.all_tags())
        self.assertNotIn("請求", self.store.all_tags())

    def test_rename_tag_onto_existing_merges(self):
        # Both tags on one case, both pinned, destination
        # ungrouped: the merged tag keeps the old group.
        self.store.bulk_update_tags(
            [self.cases["見積の件"]], ["私用"])
        self.store.set_setting("top_tags", "見積, 私用")
        result = self.store.rename_tag("見積", "私用")
        self.assertTrue(result["merged"])
        case = self.store.get_case(self.cases["見積の件"])
        self.assertEqual(case["tags"], "私用")
        self.assertEqual(
            self.store.tag_group_members()["私用"], self.work)
        self.assertEqual(
            self.store.get_setting("top_tags"), "私用")
        # Destination group wins when it has one.
        result = self.store.rename_tag("私用", "請求")
        self.assertTrue(result["merged"])
        self.assertEqual(
            self.store.tag_group_members()["請求"],
            self.billing)
        self.assertNotIn("私用", self.store.tag_group_members())

    def test_rename_tag_validation(self):
        for old, new in (("請求", "請求"), ("請求", ""),
                         ("請求", "a,b"), ("請求", "group:1"),
                         ("無いタグ", "新しい")):
            with self.assertRaises(ValueError):
                self.store.rename_tag(old, new)

    def test_http_pinned_group_and_group_management(self):
        self.store.set_setting("top_tag_groups", str(self.work))
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever,
                                  daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)

        def request(method, path, body=None):
            conn = http.client.HTTPConnection(
                "127.0.0.1", port, timeout=10)
            try:
                headers = {}
                if body is not None:
                    headers["Content-Type"] = \
                        "application/x-www-form-urlencoded"
                conn.request(method, path, body=body,
                             headers=headers)
                response = conn.getresponse()
                return response.status, response.read().decode(
                    "utf-8")
            finally:
                conn.close()

        status, body = request("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn("top-group-toggle", body)
        self.assertIn(f"href='/?tag_group={self.work}'", body)
        self.assertIn("仕事グループ内のタグから選ぶ", body)
        # The caret beside the pinned group name is a small
        # glyph, not the full-size triangle it used to be.
        self.assertIn(
            "<span class='top-group-caret' "
            "aria-hidden='true'>▾</span>", body)
        self.assertIn("font-size:11px", mcm.CSS)
        # Bookmark-menu group behaviour in both the static
        # trees and the per-row tag menu: hover opens,
        # leaving closes, tap and keyboard pin.
        self.assertIn("pointerenter", body)
        self.assertIn("pointerleave", body)
        self.assertIn("closeTagGroup", body)
        self.assertIn("closeMenuGroup", body)
        self.assertIn("tagMenuPinnedGroups", body)
        # Group hover uses pointer events; the only
        # mouseenter left is the excerpt popup placement.
        self.assertIn("snippet.addEventListener('mouseenter'",
                      body)
        self.assertIn("tip-flip-x", body)
        # Candidates stay inside the hidden panels: no div
        # group nodes to break out of the paragraph, and the
        # quick picker panel is present and hidden.
        self.assertNotIn("<div class='tag-group", body)
        self.assertIn("タグを選んで表示", body)
        self.assertIn("<span class='tag-tree-panel' hidden>",
                      body)
        status, body = request(
            "GET", f"/?tag_group={self.work}")
        self.assertEqual(status, 200)
        self.assertIn("請求の件", body)
        self.assertIn("見積の件", body)
        self.assertNotIn("私用の件", body)
        self.assertIn(
            "グループ「仕事」のタグのどれかが付いている",
            body)
        status, body = request("GET", "/tags")
        self.assertEqual(status, 200)
        self.assertIn("タググループ", body)
        self.assertIn("グループを作る", body)
        self.assertIn("選んだタグを移動", body)
        self.assertIn("name='top_group'", body)
        self.assertIn("action='/tags/rename'", body)
        self.assertIn("名前を変更", body)
        csrf = app.csrf
        form = urllib.parse.urlencode(
            {"csrf": csrf, "old_tag": "私用",
             "new_tag": "家庭用"})
        status, _body = request("POST", "/tags/rename", form)
        self.assertEqual(status, 303)
        case = self.store.get_case(self.cases["私用の件"])
        self.assertEqual(case["tags"], "家庭用")
        form = urllib.parse.urlencode(
            {"csrf": csrf, "name": "家庭", "parent_id": "0"})
        status, _body = request("POST", "/tags/groups/add", form)
        self.assertEqual(status, 303)
        home = [g for g in self.store.list_tag_groups()
                if g["name"] == "家庭"][0]
        form = urllib.parse.urlencode(
            [("csrf", csrf), ("group_id", str(home["id"])),
             ("group_tag", "家庭用")])
        status, _body = request(
            "POST", "/tags/groups/assign", form)
        self.assertEqual(status, 303)
        self.assertEqual(
            self.store.tag_group_members()["家庭用"], home["id"])
        form = urllib.parse.urlencode(
            [("csrf", csrf), ("top_group", str(home["id"]))])
        status, _body = request("POST", "/tags/top", form)
        self.assertEqual(status, 303)
        self.assertEqual(
            self.store.get_setting("top_tag_groups"),
            str(home["id"]))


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

    def test_japanese_original_message_separator_folds(self):
        for separator in (
                "-------- オリジナルメッセージ --------",
                "--オリジナル・メッセージ--",
                "  ---  オリジナル メッセージ  ---  ",
                "-------- 転送されたメッセージ --------",
                "-----元のメール-----"):
            body = ("了解しました。\n\n" + separator + "\n"
                    "差出人: a@example.jp\n件名: 件名\n\n"
                    "元の本文です。\n二行目です。")
            html = mcm.render_body_html(body)
            self.assertIn("<details", html, separator)
            self.assertIn("了解しました", html.split("<details")[0])
            self.assertIn(separator.strip(), html.split("<details")[1])

    def test_original_message_words_in_sentence_not_folded(self):
        body = ("オリジナルメッセージを確認しました。\n"
                "一行目\n二行目\n三行目\n四行目\n五行目")
        self.assertNotIn("<details", mcm.render_body_html(body))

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

    def test_gb2312_declared_gbk_body(self):
        # Senders declaring gb2312 often write GBK in reality;
        # Japanese kanji that GB2312 lacks must not break.
        texts = [
            "お世話になっております。請求書を確認しました。"
            "納品書と見積書を送ります。三万円です。",
            "請求金額確認願います。納期回答願います。"
            "仕様変更影響調査結果報告致します。",
            "請求書の件",
            "会議の日程",
            "收款方为镕记贸易有限公司，负责人玥明，请确认金额。",
        ]
        for text in texts:
            for declared in ("gb2312", "GB2312", "gb_2312", "gb-2312"):
                self.assertEqual(
                    mcm.decode_bytes(text.encode("gbk"), declared),
                    text, (text, declared))

    def test_gbk_declared_gb18030_and_euro(self):
        text = "あ・い〜う、請求書を確認してください。"
        self.assertEqual(
            mcm.decode_bytes(text.encode("gb18030"), "gbk"), text)
        # A lone 0x80 byte is the euro sign in Windows GBK.
        data = ("金額は100".encode("gbk") + b"\x80"
                + "です。請求書を確認してください。".encode("gbk"))
        for declared in ("gb2312", "gbk", "gb18030"):
            self.assertEqual(
                mcm.decode_bytes(data, declared),
                "金額は100€です。請求書を確認してください。", declared)

    def test_gb2312_label_wrong_body_still_rescued(self):
        # GB18030 must not steal mail whose gb2312 label is
        # simply wrong and whose body is really cp932 or utf-8.
        texts = [
            "お世話になっております。請求書を確認しました。"
            "納品書と見積書を送ります。三万円です。",
            "ｶｲｷﾞのｱﾝﾅｲです。よろしくお願いします。会議は明日です。",
        ]
        for text in texts:
            for actual in ("cp932", "utf-8"):
                self.assertEqual(
                    mcm.decode_bytes(text.encode(actual), "gb2312"),
                    text, (text, actual))

    def test_pure_gb2312_keeps_middle_dot(self):
        text = "あ・い、ありがとうございます。よろしくおねがいいたします。"
        self.assertEqual(
            mcm.decode_bytes(text.encode("gb2312"), "gb2312"), text)

    def test_gb2312_base64_mail(self):
        subject = "請求書の件"
        body = "お世話になっております。請求書を確認しました。"
        raw = (
            "From: sender@example.jp\r\n"
            "To: me@example.jp\r\n"
            "Subject: =?gb2312?B?"
            + base64.b64encode(subject.encode("gbk")).decode()
            + "?=\r\n"
            "Message-ID: <gb1@example.jp>\r\n"
            "Content-Type: text/plain; charset=gb2312\r\n"
            "Content-Transfer-Encoding: base64\r\n\r\n"
            + base64.encodebytes(body.encode("gbk")).decode()
        ).encode("ascii")
        parsed = mcm.parse_raw_mail(raw)
        self.assertEqual(parsed.subject, subject)
        self.assertEqual(parsed.body_text, body)
        # RFC 2231 attachment filename with a gb2312 label and
        # GBK bytes.
        name = "請求書.pdf"
        quoted = "".join(f"%{byte:02X}" for byte in name.encode("gbk"))
        raw = (
            "From: sender@example.jp\r\n"
            "Subject: x\r\n"
            "Message-ID: <gb2@example.jp>\r\n"
            "Content-Type: multipart/mixed; boundary=BB\r\n\r\n"
            "--BB\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n"
            "body\r\n--BB\r\n"
            "Content-Type: application/pdf\r\n"
            f"Content-Disposition: attachment; filename*=gb2312''{quoted}\r\n"
            "Content-Transfer-Encoding: base64\r\n\r\nAAAA\r\n--BB--\r\n"
        ).encode("ascii")
        parsed = mcm.parse_raw_mail(raw)
        self.assertEqual(parsed.attachments[0]["name"], name)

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
                     False, date_from, today.isoformat(), "", "has", 0,
                     "AND"),
                    ("tags_by_use",)}
            self.assertTrue(keys <= set(store._agg_cache))
            self.assertEqual(store.stats()["messages"], 1)
            self.assertEqual(store.count_cases(
                date_from=date_from, date_to=today.isoformat()), 1)
            self.assertEqual(store.all_tags(), ["仕事"])
            self.assertEqual(store.tags_by_use(), [("仕事", 1)])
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
            "スキャン、最適化、または一括操作の実行中です。"
            "終わってから実行してください")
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
        done = []
        errors = []

        def run():
            # The connection must be created in the thread
            # that uses it.  Creating it in the main thread
            # made this test pass while the worker died with
            # a ProgrammingError that nobody asserted on.
            conn = sqlite3.connect(str(self.store.db_path))
            conn.isolation_level = None
            try:
                done.append(self.store._run_background_write(
                    conn, lambda: conn.execute(
                        "UPDATE settings SET value = value "
                        "WHERE key = 'accent'")))
            except Exception as exc:
                errors.append(exc)
            finally:
                conn.close()

        thread = threading.Thread(target=run, daemon=True)
        thread.start()
        time.sleep(0.7)
        self.assertEqual(done, [])
        self.assertEqual(errors, [])
        self.store._scan_active = 0
        thread.join(timeout=10)
        self.assertFalse(thread.is_alive())
        self.assertEqual(errors, [])
        self.assertEqual(len(done), 1)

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



class PriorityOneFixTest(unittest.TestCase):
    """Source/folder filter shape, unreadable-scan safety,
    scan/optimization exclusivity, original verification, and
    regex safety."""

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

    def mailbox_with(self, name, mails):
        inbox = self.root / name / "inbox"
        inbox.mkdir(parents=True)
        for i, (mid, subject, body) in enumerate(mails, 1):
            (inbox / str(i)).write_bytes(make_mail(mid, subject, body))
        return self.root / name

    def test_source_and_folder_filter_nested_exists(self):
        box_a = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        box_b = self.mailbox_with("b", [("b1@example.jp", "案件B", "本文B")])
        source_a = self.add("sylpheed", box_a, "A")
        source_b = self.add("sylpheed", box_b, "B")
        self.store.scan_source(source_a)
        self.store.scan_source(source_b)
        self.assertEqual(self.store.count_cases(source_id=source_a.id), 1)
        self.assertEqual(
            [c["title"] for c in self.store.list_cases(
                source_id=source_b.id)], ["案件B"])
        self.assertEqual(self.store.count_cases(folder="inbox"), 2)
        self.assertEqual(self.store.count_cases(folder="ない"), 0)
        # The join form was quadratic in cases x source locations;
        # both filters stay pinned to the nested EXISTS form.
        for kwargs in ({"source_id": source_a.id}, {"folder": "inbox"}):
            where, _params, _trunc = self.store._case_where(
                "", "", kwargs.get("source_id", 0),
                kwargs.get("folder", ""), False, False)
            self.assertIn("EXISTS (SELECT 1 FROM messages m "
                          "WHERE m.case_id = c.id AND EXISTS", where)
            self.assertNotIn("JOIN locations", where)
        # A location judged missing no longer counts for its source.
        (box_a / "inbox" / "1").unlink()
        self.store.scan_source(source_a)
        self.assertEqual(self.store.count_cases(source_id=source_a.id), 0)
        self.assertEqual(self.store.count_cases(only_missing=True), 1)

    def test_unreadable_subfolder_stops_missing_judgement(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        real_scandir = mcm.os.scandir

        def broken_scandir(path):
            # A subdirectory that cannot be listed: the walk
            # records the error and skips its contents.
            if str(path).endswith("inbox"):
                raise PermissionError(
                    13, "Permission denied", str(path))
            return real_scandir(path)

        mcm.os.scandir = broken_scandir
        try:
            result = self.store.scan_source(source)
        finally:
            mcm.os.scandir = real_scandir
        self.assertTrue(result["errors"])
        self.assertEqual(result["missing_locations"], 0)
        self.assertEqual(self.store.count_cases(only_missing=True), 0)
        recorded = self.store.get_source(source.id)
        self.assertIn("エラー", recorded.last_full_scan_result)
        self.assertIn("欠落判定は行っていません",
                      recorded.last_full_scan_result)

    def test_empty_message_file_is_an_error_not_missing(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        (box / "inbox" / "1").unlink()
        (box / "inbox" / "2").write_bytes(b"")
        result = self.store.scan_source(source)
        self.assertTrue(any("空のファイル" in e
                            for e in result["errors"]))
        self.assertEqual(result["missing_locations"], 0)
        self.assertEqual(self.store.count_cases(only_missing=True), 0)

    def test_becky_missing_attachment_is_an_error(self):
        inbox = self.root / "becky" / "work.mb" / "!!!!Inbox"
        inbox.mkdir(parents=True)
        message = "\r\n".join([
            "From: Sender <sender@example.jp>",
            "To: me@example.jp",
            "Subject: Becky依頼",
            "Date: Mon, 7 Dec 2026 10:00:00 +0900",
            "Message-ID: <becky1@example.jp>",
            'Content-Type: multipart/mixed; boundary="B"',
            "",
            "--B",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "本文です",
            "--B",
            'Content-Type: text/plain; name="file1.txt"',
            "Content-Transfer-Encoding: base64",
            "",
            "X-Becky-Include: file1.txt",
            "--B--",
            ".",
            "",
        ])
        (inbox / "abc.bmf").write_bytes(message.encode("utf-8"))
        source = self.add("becky", self.root / "becky")
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 1)
        self.assertTrue(any("添付ファイルを読めません" in e
                            for e in result["errors"]))

    def test_becky_truncated_segment_is_an_error(self):
        inbox = self.root / "becky" / "work.mb" / "!!!!Inbox"
        inbox.mkdir(parents=True)
        (inbox / "abc.bmf").write_bytes(
            b"From: Sender <sender@example.jp>\r\n"
            b"Subject: truncated\r\n"
            b"Message-ID: <t1@example.jp>\r\n"
            b"\r\n"
            b"body without terminator\r\n")
        source = self.add("becky", self.root / "becky")
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 0)
        self.assertTrue(any("終端のないメール" in e
                            for e in result["errors"]))

    def test_thunderbird_non_mail_file_is_a_warning(self):
        local = self.root / "tb" / "Mail" / "Local Folders"
        local.mkdir(parents=True)
        (local / "Inbox").write_bytes(
            b"From - Mon Dec  7 10:00:00 2026\n"
            + make_mail("tb1@example.jp", "案件", "本文"))
        source = self.add("thunderbird", self.root / "tb")
        self.store.scan_source(source)
        # The mail goes away and a non-mail profile/cache file
        # appears: the file is a warning in the scan result,
        # and the missing judgement still runs.
        (local / "Inbox").unlink()
        (local / "cacheentry").write_bytes(b"junkjunkjunk")
        result = self.store.scan_source(source)
        self.assertEqual(result["errors"], [])
        self.assertTrue(any("メールではないファイル" in w
                            for w in result["warnings"]))
        self.assertEqual(result["missing_locations"], 1)
        self.assertEqual(self.store.count_cases(only_missing=True), 1)
        recorded = self.store.get_source(source.id)
        self.assertIn("警告", recorded.last_full_scan_result)
        self.assertIn("メールではないファイル",
                      recorded.last_full_scan_result)
        self.assertNotIn("欠落判定は行っていません",
                         recorded.last_full_scan_result)

    def test_non_mail_file_in_maildir_is_a_warning(self):
        cur = self.root / "tb" / "Mail" / "Local Folders" / "cur"
        cur.mkdir(parents=True)
        (cur / "cacheentry").write_bytes(b"\x00\x01binary")
        source = self.add("thunderbird", self.root / "tb")
        result = self.store.scan_source(source)
        self.assertEqual(result["errors"], [])
        self.assertTrue(any("メールではないファイル" in w
                            for w in result["warnings"]))

    def test_destructive_ops_refused_while_scanning(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A"),
                                      ("a2@example.jp", "案件B", "本文B")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        case_ids = [int(c["id"]) for c in self.store.list_cases()]
        cond = {"body": "本文", "multi_terms": True}
        for busy in ("scan", "optimize"):
            if busy == "scan":
                self.store._scan_active = 1
            else:
                self.store._optimizing = True
            try:
                for call in (
                        lambda: self.store.delete_missing_messages(),
                        lambda: self.store.merge_cases(case_ids),
                        lambda: self.store.split_case(case_ids[0]),
                        lambda: self.store.delete_source(source.id),
                        lambda: self.store.update_source(
                            source.id, "x", str(box)),
                        lambda: self.store.set_source_exclude_dirs(
                            source.id, "trash"),
                        lambda: self.store.remove_tags_by_condition(cond),
                        lambda: self.store.clear_new_flag_by_condition(cond),
                        lambda: self.store.apply_tag_rules_to_existing(),
                        lambda: self.store.bulk_update_status_by_date(
                            "完了"),
                        lambda: self.store.clear_new_flag_by_period()):
                    with self.assertRaises(mcm.BusyOperationError):
                        call()
            finally:
                self.store._scan_active = 0
                self.store._optimizing = False
        # Nothing was deleted or merged by the refused calls.
        self.assertEqual(self.store.count_cases(), 2)
        self.assertIsNotNone(self.store.get_source(source.id))

    def test_destructive_op_stops_automatic_scan(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        basis = self.store.get_source(source.id).last_scan_at
        (box / "inbox" / "2").write_bytes(
            make_mail("a2@example.jp", "案件B", "本文B"))
        app = mcm.App(self.store)
        app._auto_scan_last = 0.0
        entered = threading.Event()
        release = threading.Event()
        real_scanner = mcm.SCANNERS["sylpheed"]

        def blocking_scanner(src, errors, since=None,
                             warnings=None):
            # A quick scan with a basis no longer pre-counts,
            # so block in the scanner itself.
            entered.set()
            release.wait(10)
            yield from real_scanner(
                src, errors, since=since, warnings=warnings)

        mcm.SCANNERS["sylpheed"] = blocking_scanner
        try:
            self.assertTrue(app.start_scan(quick=True, automatic=True))
            self.assertTrue(entered.wait(10))
            outcome = {}

            def operate():
                try:
                    outcome["result"] = \
                        self.store.delete_missing_messages()
                except BaseException as exc:  # reported below
                    outcome["error"] = exc

            worker = threading.Thread(target=operate)
            worker.start()
            # The operation reserves its claim and asks the
            # automatic scan to stop, then waits for it.
            deadline = time.time() + 10
            while not self.store.exclusive_running():
                self.assertLess(time.time(), deadline)
                time.sleep(0.01)
            self.assertTrue(worker.is_alive())
            release.set()
            worker.join(10)
        finally:
            release.set()
            mcm.SCANNERS["sylpheed"] = real_scanner
        self.assertFalse(worker.is_alive())
        self.assertNotIn("error", outcome)
        self.assertEqual(outcome["result"], (0, 0))
        # The stopped scan imported nothing new, did not advance
        # the quick-scan basis, and is reported as stopped, not
        # as a failure.  The next periodic scan is a full
        # interval after the stop.
        self.assertEqual(self.store.count_cases(), 1)
        recorded = self.store.get_source(source.id)
        self.assertEqual(recorded.last_scan_at, basis)
        self.assertIn("中止しました", recorded.last_quick_scan_result)
        deadline = time.time() + 10
        while app.scan_state["running"]:
            self.assertLess(time.time(), deadline)
            time.sleep(0.01)
        self.assertTrue(app.scan_state["ok"])
        self.assertIn("中止しました", app.scan_state["message"])
        self.assertGreater(app._auto_scan_last, 0.0)

    def test_destructive_op_refused_during_manual_scan_session(self):
        session = self.store.begin_scan_session(automatic=False)
        try:
            with self.assertRaises(mcm.BusyOperationError):
                self.store.delete_missing_messages()
            self.assertFalse(session["cancel"].is_set())
        finally:
            self.store.end_scan_session(session)

    def test_scan_and_optimize_refused_during_bulk_op(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        source = self.add("sylpheed", box)
        with self.store._exclusive_operation():
            with self.assertRaises(mcm.BusyOperationError):
                self.store.scan_source(source)
            with self.assertRaises(mcm.BackgroundWorkRunning):
                self.store.optimize_db()

    def test_busy_refusal_message_over_http(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        app = mcm.App(self.store)
        app.scan_state["running"] = True
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
        try:
            body = urllib.parse.urlencode({"csrf": app.csrf})
            conn.request(
                "POST", "/messages/delete-missing", body=body,
                headers={"Content-Type":
                         "application/x-www-form-urlencoded"})
            response = conn.getresponse()
            response.read()
            location = response.getheader("Location") or ""
        finally:
            conn.close()
        self.assertEqual(response.status, 303)
        self.assertIn(urllib.parse.quote("スキャン中はこの操作を"
                                         "実行できません"), location)
        self.assertEqual(self.store.count_cases(), 1)

    def test_busy_refusal_not_applied_to_automatic_scan_over_http(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        app = mcm.App(self.store)
        # An automatic scan is running at the app layer; the
        # operation is let through to the store, which stops
        # the scan first (no store session here, so it simply
        # proceeds).
        app.scan_state["running"] = True
        app.scan_state["automatic"] = True
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
        try:
            body = urllib.parse.urlencode({"csrf": app.csrf})
            conn.request(
                "POST", "/messages/delete-missing", body=body,
                headers={"Content-Type":
                         "application/x-www-form-urlencoded"})
            response = conn.getresponse()
            response.read()
            location = response.getheader("Location") or ""
        finally:
            conn.close()
        self.assertEqual(response.status, 303)
        self.assertNotIn(urllib.parse.quote("スキャン中はこの操作を"
                                            "実行できません"), location)
        self.assertEqual(self.store.count_cases(), 1)

    def attachment_mail(self, mid, subject, body, payload):
        boundary = "BOUNDARY"
        return "\r\n".join([
            "From: Sender <sender@example.jp>",
            "To: me@example.jp",
            f"Subject: {subject}",
            "Date: Mon, 7 Dec 2026 10:00:00 +0900",
            f"Message-ID: <{mid}>",
            f'Content-Type: multipart/mixed; boundary="{boundary}"',
            "",
            f"--{boundary}",
            "Content-Type: text/plain; charset=utf-8",
            "",
            body,
            f"--{boundary}",
            'Content-Type: text/plain; name="file.txt"',
            "Content-Transfer-Encoding: base64",
            'Content-Disposition: attachment; filename="file.txt"',
            "",
            base64.b64encode(payload).decode(),
            f"--{boundary}--",
            "",
        ]).encode("utf-8")

    def test_shifted_original_is_not_shown(self):
        inbox = self.root / "a" / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(self.attachment_mail(
            "a1@example.jp", "案件A", "本来の本文", "本来の添付".encode()))
        source = self.add("sylpheed", self.root / "a")
        self.store.scan_source(source)
        case = self.store.list_cases()[0]
        message = self.store.case_messages(int(case["id"]))[0]
        message_id = int(message["id"])
        self.assertEqual(
            self.store.original_status(message_id)["status"], "matched")
        # The file number is reused by a different mail.
        (inbox / "1").write_bytes(self.attachment_mail(
            "zz@example.jp", "別の案件", "別メールの本文",
            "別メールの添付".encode()))
        self.assertEqual(
            self.store.original_status(message_id)["status"], "mismatch")
        stored = dict(self.store.get_message(message_id))
        locations = self.store.message_locations(message_id)
        locator = json.loads(locations[0]["locator_json"])
        self.assertIsNone(mcm.read_original_attachment(
            locator, 0, stored=stored))
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)

        def get(path):
            conn = http.client.HTTPConnection("127.0.0.1", port,
                                              timeout=10)
            try:
                conn.request("GET", path)
                response = conn.getresponse()
                return response.status, response.read().decode(
                    "utf-8", "replace")
            finally:
                conn.close()

        status, page = get(f"/case/{case['id']}")
        self.assertEqual(status, 200)
        self.assertIn("別のメールを指している", page)
        self.assertIn("本来の本文", page)
        self.assertNotIn("別メールの本文", page)
        self.assertNotIn(f"/message/{message_id}/attachment/0", page)
        status, _page = get(f"/message/{message_id}/attachment/0")
        self.assertEqual(status, 404)
        status, _page = get(f"/message/{message_id}/raw")
        self.assertEqual(status, 404)

    def test_other_location_that_matches_is_used(self):
        inbox = self.root / "a" / "inbox"
        inbox.mkdir(parents=True)
        mail = self.attachment_mail(
            "a1@example.jp", "案件A", "本来の本文", "本来の添付".encode())
        (inbox / "1").write_bytes(mail)
        source_a = self.add("sylpheed", self.root / "a", "A")
        self.store.scan_source(source_a)
        local = self.root / "tb" / "Mail" / "Local Folders"
        local.mkdir(parents=True)
        (local / "Inbox").write_bytes(
            b"From - Mon Dec  7 10:00:00 2026\n" + mail + b"\n")
        source_b = self.add("thunderbird", self.root / "tb", "B")
        self.store.scan_source(source_b)
        case = self.store.list_cases()[0]
        message = self.store.case_messages(int(case["id"]))[0]
        message_id = int(message["id"])
        self.assertEqual(len(self.store.message_locations(message_id)), 2)
        (inbox / "1").write_bytes(self.attachment_mail(
            "zz@example.jp", "別の案件", "別メールの本文",
            "別メールの添付".encode()))
        original = self.store.original_status(message_id)
        self.assertEqual(original["status"], "matched")
        self.assertIn("本来の本文", original["parsed"].body_text)
        stored = dict(self.store.get_message(message_id))
        results = [mcm.read_original_attachment(
            json.loads(loc["locator_json"]), 0, stored=stored)
            for loc in self.store.message_locations(message_id)]
        got = [r for r in results if r]
        self.assertEqual(len(got), 1)
        self.assertEqual(got[0][2].decode("utf-8"), "本来の添付")

    def test_dangerous_regex_refused_everywhere(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文A")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        for pattern in (r"(a+)+$", r"(\w+\s?)*$", r"(a|aa)+",
                        r".*.*x", r"a*a*", r"\w+\w+"):
            with self.assertRaises(ValueError):
                self.store.search_cases(
                    {"body": pattern, "regex": True})
            with self.assertRaises(ValueError):
                self.store.list_cases(query=pattern, query_regex=True)
            with self.assertRaises(ValueError):
                self.store.add_tag_rule("x", "all", pattern, regex=True)
            with self.assertRaises(ValueError):
                mcm.validate_cond({"body": pattern, "regex": True})
        for pattern in (r"請求|見積", r"@example\.com$",
                        r"(請求|見積)+", r"(\d{4}-?)+", r"(foo|bar|baz)+"):
            mcm.validate_regex_pattern(pattern)  # must not raise

    def test_regex_required_literal_and_narrowing(self):
        self.assertEqual(
            mcm.regex_required_literal(r"invoice-\d+"), "invoice-")
        self.assertEqual(
            mcm.regex_required_literal(r"請求書(発行|再送)"), "請求書")
        self.assertEqual(
            mcm.regex_required_literal(r"@example\.com$"),
            "@example.com")
        self.assertEqual(mcm.regex_required_literal(r"\d{4}"), "")
        box = self.mailbox_with("a", [
            ("a1@example.jp", "請求", "請求書-123 を送ります"),
            ("a2@example.jp", "見積", "見積書-456 を送ります")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        rows = self.store.search_cases(
            {"body": r"請求書-\d+", "regex": True})
        self.assertEqual([r["title"] for r in rows], ["請求"])
        cases = self.store.list_cases(
            query=r"見積書-\d+", query_field="body", query_regex=True)
        self.assertEqual([c["title"] for c in cases], ["見積"])

    def test_regex_deadline_aborts_query(self):
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "本文1234")])
        source = self.add("sylpheed", box)
        self.store.scan_source(source)
        self.store.regex_timeout = 0.0
        with self.assertRaises(mcm.RegexTimeoutError):
            self.store.search_cases({"body": r"\d+", "regex": True})
        with self.assertRaises(mcm.RegexTimeoutError):
            self.store.list_cases(query=r"\d+", query_field="body",
                                  query_regex=True)

    def test_legacy_dangerous_tag_rule_skipped_with_warning(self):
        cond = {"body": r"(a+)+$", "regex": True, "multi_terms": True}
        with self.store.lock:
            self.store.conn.execute(
                "INSERT INTO tag_rules(tag, field, keyword, regex, "
                "cond_json, created_at) VALUES (?, 'all', ?, 1, ?, ?)",
                ("危険", r"(a+)+$",
                 json.dumps(cond, ensure_ascii=False), mcm.now_iso()))
            self.store.conn.commit()
        self.store._tag_rules_cache = None
        box = self.mailbox_with("a", [("a1@example.jp", "案件A", "aaaa!")])
        source = self.add("sylpheed", box)
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 1)
        self.assertTrue(result["warnings"])
        self.assertEqual(result["errors"], [])
        case = self.store.list_cases()[0]
        self.assertNotIn("危険", mcm.parse_tags(case["tags"]))
        with self.assertRaises(ValueError):
            self.store.apply_tag_rules_to_existing()


def make_mail_no_id(subject, body, to="me@example.jp",
                    date="Mon, 7 Dec 2026 10:00:00 +0900",
                    attachment=None):
    headers = [
        "From: Sender <sender@example.jp>",
        f"To: {to}",
        f"Subject: {subject}",
        f"Date: {date}",
    ]
    if attachment:
        name, payload = attachment
        headers += [
            'Content-Type: multipart/mixed; boundary="B"',
            "",
            "--B",
            "Content-Type: text/plain; charset=utf-8",
            "",
            body,
            "--B",
            f'Content-Type: application/pdf; name="{name}"',
            "Content-Transfer-Encoding: base64",
            f'Content-Disposition: attachment; filename="{name}"',
            "",
            base64.b64encode(payload).decode("ascii"),
            "--B--",
            "",
        ]
        return ("\r\n".join(headers) + "\r\n").encode("utf-8")
    headers += ["Content-Type: text/plain; charset=utf-8", ""]
    return ("\r\n".join(headers) + "\r\n" + body + "\r\n").encode("utf-8")


class PriorityTwoFixTest(unittest.TestCase):
    """Identity collisions, search caps and ordering, auto-tag
    new-flag handling, scan visibility, HTTP error pages,
    condition meaning, and merge/split."""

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

    def mailbox(self, name="box"):
        inbox = self.root / name / "inbox"
        inbox.mkdir(parents=True)
        return self.root / name, inbox

    def insert_case(self, title, date_iso, subject=None, status="未対応",
                    tags="", new_flag=0, body="本文"):
        with self.store.lock:
            cur = self.store.conn.execute(
                "INSERT INTO cases(thread_key, title, status, tags, "
                "new_flag, created_at, updated_at, last_message_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (f"test:{title}", title, status, tags, new_flag,
                 mcm.now_iso(), mcm.now_iso(), date_iso))
            case_id = int(cur.lastrowid)
            cur = self.store.conn.execute(
                "INSERT INTO messages(identity_key, message_id, "
                "content_hash, case_id, subject, sender, recipients, "
                "to_text, cc_text, headers_json, date_iso, body_text, "
                "snippet, attachments_json, first_seen_at, last_seen_at) "
                "VALUES (?, '', '', ?, ?, ?, ?, ?, '', '[]', ?, ?, '', "
                "'[]', ?, ?)",
                (f"test:{title}", case_id, subject or title,
                 "Sender <sender@example.jp>", "me@example.jp",
                 "me@example.jp", date_iso, body,
                 mcm.now_iso(), mcm.now_iso()))
            message_id = int(cur.lastrowid)
            if self.store.fts:
                self.store.conn.execute(
                    "INSERT INTO messages_fts(rowid, subject, sender, "
                    "recipients, body_text) VALUES (?, ?, ?, ?, ?)",
                    (message_id, subject or title,
                     "Sender <sender@example.jp>", "me@example.jp",
                     body))
            self.store.conn.commit()
        return case_id, message_id

    # -- item 6 --------------------------------------------------
    def test_no_message_id_collision_variants(self):
        mailbox, inbox = self.mailbox()
        long_body = "あ" * 4500
        mails = [
            # Same subject/body/date, different recipient.
            make_mail_no_id("宛先違い", "同じ本文", to="a@example.jp"),
            make_mail_no_id("宛先違い", "同じ本文", to="b@example.jp"),
            # Same everything but the attachment.
            make_mail_no_id("添付違い", "同じ本文",
                            attachment=("one.pdf", b"12345")),
            make_mail_no_id("添付違い", "同じ本文",
                            attachment=("two.pdf", b"12345")),
            make_mail_no_id("添付違い", "同じ本文",
                            attachment=("one.pdf", b"123456789")),
            # Difference only past character 4000.
            make_mail_no_id("本文末尾違い", long_body + "甲"),
            make_mail_no_id("本文末尾違い", long_body + "乙"),
        ]
        for i, data in enumerate(mails, 1):
            (inbox / str(i)).write_bytes(data)
        # An identical copy elsewhere still dedupes.
        sub = inbox / "copy"
        sub.mkdir()
        (sub / "1").write_bytes(mails[0])
        source = self.add("sylpheed", mailbox)
        result = self.store.scan_source(source)
        self.assertEqual(result["errors"], [])
        self.assertEqual(self.store.stats()["messages"], 7)
        copied = [m for m in self.store.conn.execute(
            "SELECT id FROM messages WHERE subject = '宛先違い'")]
        locations = [loc for m in copied
                     for loc in self.store.message_locations(m[0])
                     if loc["present"]]
        self.assertEqual(len(locations), 3)

    def test_legacy_identity_migrates_and_collapsed_pair_splits(self):
        mailbox, inbox = self.mailbox()
        mail_a = make_mail_no_id("旧形式", "同じ本文", to="a@example.jp")
        (inbox / "1").write_bytes(mail_a)
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        case = self.store.list_cases()[0]
        self.store.update_case(case["id"], "対応中", "高", "",
                               "大事なメモ", "重要")
        parsed = mcm.parse_raw_mail(mail_a)
        legacy = f"hash:{mcm.legacy_content_hash(parsed)}"
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE messages SET identity_key = ?, content_hash = ?",
                (legacy, mcm.legacy_content_hash(parsed)))
            self.store.conn.execute(
                "UPDATE cases SET thread_key = ?", (legacy,))
            self.store.conn.commit()
        # Rescan migrates the record in place, case data intact.
        result = self.store.scan_source(source)
        self.assertEqual(result["new"], 0)
        self.assertEqual(self.store.stats()["messages"], 1)
        kept = self.store.get_case(case["id"])
        self.assertEqual(kept["memo"], "大事なメモ")
        self.assertEqual(kept["status"], "対応中")
        identity = self.store.conn.execute(
            "SELECT identity_key FROM messages").fetchone()[0]
        self.assertNotEqual(identity, legacy)
        # A collapsed pair: put the record back under the legacy
        # key and add the colliding mail ahead of it in scan
        # order.  Both survive, the old case keeps its memo.
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE messages SET identity_key = ?, content_hash = ?",
                (legacy, mcm.legacy_content_hash(parsed)))
            self.store.conn.execute(
                "UPDATE cases SET thread_key = ?", (legacy,))
            self.store.conn.commit()
        (inbox / "1").rename(inbox / "2")
        (inbox / "1").write_bytes(make_mail_no_id(
            "旧形式", "同じ本文", to="b@example.jp"))
        self.store.scan_source(source)
        self.assertEqual(self.store.stats()["messages"], 2)
        self.assertEqual(self.store.get_case(case["id"])["memo"],
                         "大事なメモ")
        self.assertEqual(len(self.store.list_cases()), 2)

    # -- item 7 --------------------------------------------------
    def test_top_search_cap_newest_first_filters_before_cap(self):
        # Ingest order is the reverse of date order, so an
        # oldest-first cap would keep exactly the wrong set.
        for day in range(8, 0, -1):
            self.insert_case(
                f"案件{day}", f"2026-12-{day:02d}T00:00:00+00:00",
                subject="共通検索語の案件",
                status="完了" if day >= 4 else "未対応")
        import unittest.mock as mock
        with mock.patch.object(mcm, "TOP_SEARCH_LIMIT", 5):
            info = self.store.count_cases_info(query="共通検索語")
            self.assertEqual(info, {"count": 5, "truncated": True})
            titles = [c["title"] for c in self.store.list_cases(
                query="共通検索語", sort="last_desc")]
            self.assertEqual(titles,
                             ["案件8", "案件7", "案件6", "案件5", "案件4"])
            # Status filter applies before the cap: the three
            # older open cases are not pushed out by newer done
            # ones.
            info = self.store.count_cases_info(
                query="共通検索語", status="未対応")
            self.assertEqual(info, {"count": 3, "truncated": False})
            # Short term (exact scan) and regex agree on order.
            titles = [c["title"] for c in self.store.list_cases(
                query="共通", sort="last_desc")]
            self.assertEqual(titles[0], "案件8")
            self.assertEqual(len(titles), 5)
            titles = [c["title"] for c in self.store.list_cases(
                query="共通検索.", query_regex=True, sort="last_desc")]
            self.assertEqual(titles[0], "案件8")
            self.assertEqual(len(titles), 5)

    def test_top_search_narrow_date_range_keeps_meaning(self):
        # A narrow date range drives the search from the
        # filtered cases instead of joining every index match
        # back to its message row.  The meaning is unchanged:
        # the date range judges the case (a mail in the
        # range), so a subject match outside the range still
        # counts when the case has mail inside it.
        for i in range(30):
            self.insert_case(
                f"範囲外{i}", "2020-03-10T00:00:00+00:00",
                subject="共通件名の連絡")
        case_id, _mid = self.insert_case(
            "範囲内メールあり", "2020-03-10T00:00:00+00:00",
            subject="共通件名の連絡")
        with self.store.lock:
            cur = self.store.conn.execute(
                "INSERT INTO messages(identity_key, message_id, "
                "content_hash, case_id, subject, sender, "
                "recipients, to_text, cc_text, headers_json, "
                "date_iso, body_text, snippet, attachments_json, "
                "first_seen_at, last_seen_at) VALUES "
                "('test:範囲内メールあり2', '', '', ?, "
                "'別の件名', 'Sender <sender@example.jp>', "
                "'me@example.jp', 'me@example.jp', '', '[]', "
                "'2025-03-15T00:00:00+00:00', '本文', '', '[]', "
                "?, ?)",
                (case_id, mcm.now_iso(), mcm.now_iso()))
            if self.store.fts:
                self.store.conn.execute(
                    "INSERT INTO messages_fts(rowid, subject, "
                    "sender, recipients, body_text) "
                    "VALUES (?, '別の件名', "
                    "'Sender <sender@example.jp>', "
                    "'me@example.jp', '本文')",
                    (int(cur.lastrowid),))
            self.store.conn.commit()
        self.insert_case(
            "範囲内一致", "2025-03-20T00:00:00+00:00",
            subject="共通件名の連絡")
        import unittest.mock as mock
        logged = []
        with mock.patch.object(
                mcm, "log_timing",
                lambda label, seconds=None, detail="":
                logged.append((label, detail))):
            info = self.store.count_cases_info(
                query="共通件名", query_field="subject",
                date_from="2025-03-01", date_to="2025-03-31")
        self.assertEqual(info, {"count": 2, "truncated": False})
        titles = sorted(
            c["title"] for c in self.store.list_cases(
                query="共通件名", query_field="subject",
                date_from="2025-03-01", date_to="2025-03-31"))
        self.assertEqual(set(titles),
                         {"範囲内一致", "範囲内メールあり"})
        # The timing log carries the path and selectivity,
        # so an intermittent slow search can be told apart.
        top = [d for label, d in logged if label == "トップ検索"]
        self.assertTrue(top)
        self.assertIn("経路", top[-1])
        self.assertIn("絞り込み案件", top[-1])
        # Short term, mixed term, exclusion and regex agree.
        for query, regex in [("共通", False), ("共通件名 通", False),
                             ("共通件名 -範囲外", False),
                             ("共通件.", True)]:
            self.assertEqual(
                self.store.count_cases(
                    query=query, query_field="subject",
                    query_regex=regex,
                    date_from="2025-03-01",
                    date_to="2025-03-31"), 2, query)
        # Exclusion is judged per mail: the in-range mail
        # with another subject qualifies its case.
        self.assertEqual(
            self.store.count_cases(
                query="-共通件名", query_field="subject",
                date_from="2025-03-01", date_to="2025-03-31"), 1)

    def test_condition_bulk_cap_is_reported(self):
        for day in range(1, 5):
            self.insert_case(f"一括{day}",
                             f"2026-12-{day:02d}T00:00:00+00:00",
                             subject="条件一括対象", tags="消す",
                             new_flag=1)
        import unittest.mock as mock
        with mock.patch.object(mcm, "CONDITION_BULK_LIMIT", 3):
            counts = self.store.count_new_flag_by_condition(
                {"subject": "条件一括対象"})
            self.assertEqual(counts["matched"], 3)
            self.assertTrue(counts["truncated"])
            meta = {}
            self.store.remove_tags_by_condition(
                {"subject": "条件一括対象"}, tags="消す", meta=meta)
            self.assertTrue(meta["truncated"])
            self.store.add_tag_rule_cond(
                "付け", {"subject": "条件一括対象"})
            meta = {}
            self.store.apply_tag_rules_to_existing(meta=meta)
            self.assertTrue(meta["truncated"])
            meta = {}
            rows = self.store.search_cases(
                {"subject": "条件一括対象"}, limit=2, meta=meta)
            self.assertEqual(len(rows), 2)
            self.assertTrue(meta["truncated"])
            meta = {}
            rows = self.store.search_cases(
                {"subject": "条件一括対象"}, limit=10, meta=meta)
            self.assertEqual(len(rows), 4)
            self.assertFalse(meta["truncated"])

    # -- item 8 --------------------------------------------------
    def test_apply_tag_rules_keeps_new_flag_when_unchanged(self):
        mailbox, inbox = self.mailbox()
        for i in range(1, 4):
            (inbox / str(i)).write_bytes(make_mail(
                f"r{i}@example.jp", f"請求書{i}", "本文"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        cases = {c["title"]: c for c in self.store.list_cases()}
        # Already tagged and already the rule status.
        self.store.update_case(cases["請求書1"]["id"], "完了", "中",
                               "", "", "請求")
        # Status already right, tag missing.
        self.store.update_case(cases["請求書2"]["id"], "完了", "中",
                               "", "", "")
        # Tag present, status will change.
        self.store.update_case(cases["請求書3"]["id"], "未対応", "中",
                               "", "", "請求")
        with self.store.lock:
            self.store.conn.execute("UPDATE cases SET new_flag = 1")
            self.store.conn.commit()
        self.store.add_tag_rule_cond(
            "請求", {"subject": "請求書"}, set_status="完了")
        changed = self.store.apply_tag_rules_to_existing()
        self.assertEqual(changed, 2)
        after = {c["title"]: c for c in self.store.list_cases()}
        self.assertEqual(after["請求書1"]["new_flag"], 1)
        self.assertEqual(after["請求書2"]["new_flag"], 1)
        self.assertIn("請求", mcm.parse_tags(after["請求書2"]["tags"]))
        self.assertEqual(after["請求書3"]["status"], "完了")
        self.assertEqual(after["請求書3"]["new_flag"], 0)

    # -- item 11 -------------------------------------------------
    def test_attachment_and_folder_condition_meaning(self):
        mailbox, inbox = self.mailbox()
        (inbox / "1").write_bytes(make_mail_no_id(
            "添付あり", "本文", attachment=("report.pdf", b"12345")))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        # File name only: content type and size do not match.
        self.assertEqual(len(self.store.search_cases(
            {"attachment": "report"})), 1)
        self.assertEqual(self.store.search_cases(
            {"attachment": "application"}), [])
        self.assertEqual(self.store.search_cases(
            {"attachment": "12345"}), [])
        self.assertEqual(len(self.store.search_cases(
            {"attachment": "rep.*pdf", "regex": True})), 1)
        self.assertEqual(len(self.store.search_cases(
            {"attachment": "application",
             "attachment_match": "exclude"})), 1)
        # Scan-time judgement agrees.
        self.assertFalse(mcm.Store._cond_matches(
            {"attachment": "application"},
            {"attachment_names": ["report.pdf"]}, []))
        self.assertTrue(mcm.Store._cond_matches(
            {"attachment": "report"},
            {"attachment_names": ["report.pdf"]}, []))
        # Folder exact match follows the present location only.
        self.assertEqual(len(self.store.search_cases(
            {"folder": "inbox", "folder_match": "exact"})), 1)
        sub = inbox / "sub"
        sub.mkdir()
        (inbox / "1").rename(sub / "1")
        self.store.scan_source(source)
        self.assertEqual(self.store.search_cases(
            {"folder": "inbox", "folder_match": "exact"}), [])
        self.assertEqual(len(self.store.search_cases(
            {"folder": "inbox/sub", "folder_match": "exact"})), 1)
        # Once the original is gone, no folder matches.
        (sub / "1").unlink()
        self.store.scan_source(source)
        self.assertEqual(self.store.search_cases(
            {"folder": "inbox/sub", "folder_match": "exact"}), [])

    def test_local_calendar_date_everywhere(self):
        from datetime import datetime as dt
        local = dt(2027, 1, 1, 0, 30).astimezone()
        date_iso = local.astimezone(timezone.utc).isoformat(
            timespec="seconds")
        self.insert_case("元日未明", date_iso)
        self.assertEqual(self.store.count_cases(
            date_from="2027-01-01", date_to="2027-01-01"), 1)
        self.assertEqual(self.store.count_cases(
            date_to="2026-12-31"), 0)
        self.assertEqual(len(self.store.search_cases(
            {"date_from": "2027-01-01", "date_to": "2027-01-01"})), 1)
        self.assertEqual(self.store.search_cases(
            {"date_to": "2026-12-31"}), [])
        self.assertEqual(self.store.count_cases_by_period(
            "2027-01-01", "2027-01-01")["matched"], 1)
        self.assertEqual(self.store.count_cases_by_period(
            "", "2026-12-31")["matched"], 0)

    # -- item 12 -------------------------------------------------
    def test_split_copies_memo_new_and_moves_alias(self):
        mailbox, inbox = self.mailbox()
        (inbox / "1").write_bytes(make_mail(
            "a1@example.jp", "依頼A", "本文A",
            date="Mon, 7 Dec 2026 10:00:00 +0900"))
        (inbox / "2").write_bytes(make_mail(
            "b1@example.jp", "Re: 依頼A", "本文B",
            references=["missing@example.jp"],
            date="Tue, 8 Dec 2026 10:00:00 +0900"))
        (inbox / "3").write_bytes(make_mail(
            "b2@example.jp", "Re: 依頼A", "続き",
            references=["missing@example.jp", "b1@example.jp"],
            date="Wed, 9 Dec 2026 10:00:00 +0900"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        cases = sorted(self.store.list_cases(), key=lambda c: c["id"])
        self.assertEqual(len(cases), 2)
        self.store.update_case(cases[0]["id"], "対応中", "高", "",
                               "メモA", "重要")
        self.store.update_case(cases[1]["id"], "未対応", "中", "",
                               "メモB", "経理")
        merged_id = self.store.merge_cases([c["id"] for c in cases])
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE cases SET new_flag = 1 WHERE id = ?",
                (merged_id,))
            self.store.conn.commit()
        merged_memo = self.store.get_case(merged_id)["memo"]
        self.assertEqual(self.store.split_case(merged_id), 1)
        after = self.store.list_cases()
        self.assertEqual(len(after), 2)
        split = [c for c in after if c["id"] != merged_id][0]
        self.assertEqual(split["memo"], merged_memo)
        self.assertEqual(split["new_flag"], 1)
        self.assertEqual(
            len(self.store.case_messages(split["id"])), 2)
        # The next reply in the merged thread joins the split
        # case, not the original.
        (inbox / "4").write_bytes(make_mail(
            "b3@example.jp", "Re: 依頼A", "さらに続き",
            references=["missing@example.jp", "b1@example.jp"],
            date="Thu, 10 Dec 2026 10:00:00 +0900"))
        self.store.scan_source(source)
        self.assertEqual(
            len(self.store.case_messages(split["id"])), 3)
        self.assertEqual(
            len(self.store.case_messages(merged_id)), 1)

    # -- items 9 and 10 ------------------------------------------
    def start_server(self, app):
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        thread = threading.Thread(target=server.serve_forever,
                                  daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        return server.server_address[1]

    def request(self, port, method, path, body=None, headers=None):
        conn = http.client.HTTPConnection("127.0.0.1", port,
                                          timeout=10)
        try:
            conn.request(method, path, body=body,
                         headers=headers or {})
            response = conn.getresponse()
            return (response.status, dict(response.getheaders()),
                    response.read().decode("utf-8", "replace"))
        finally:
            conn.close()

    def test_scan_completion_message_and_polling(self):
        mcm.set_timing_log_path(self.store.data_dir / "app.log")
        self.addCleanup(mcm.set_timing_log_path, None)
        missing = self.root / "gone"
        missing.mkdir()
        source = self.add("sylpheed", missing)
        missing.rmdir()
        app = mcm.App(self.store)
        self.assertTrue(app.start_scan(source_id=source.id))
        deadline = time.time() + 20
        while app.scan_state["running"] and time.time() < deadline:
            time.sleep(0.05)
        self.assertFalse(app.scan_state["running"])
        message = app.scan_state["message"]
        self.assertIn("エラーあり", message)
        self.assertIn("見つからなくなった場所", message)
        self.assertRegex(message, r"\d{4}/\d{2}/\d{2} \d{2}:\d{2}")
        self.assertFalse(app.scan_state["ok"])
        self.assertIsNotNone(app.scan_state["finished_at"])
        # A periodic scan that cannot start is visible too, and
        # the same error is not re-announced at once.
        app.note_auto_scan_error(RuntimeError("開始失敗"))
        self.assertIn("開始できませんでした",
                      app.scan_state["message"])
        finished_at = app.scan_state["finished_at"]
        app.note_auto_scan_error(RuntimeError("開始失敗"))
        self.assertEqual(app.scan_state["finished_at"], finished_at)
        # The list page polls even when idle and shows poll
        # failures instead of stopping silently.
        port = self.start_server(app)
        status, _headers, body = self.request(port, "GET", "/")
        self.assertEqual(status, 200)
        self.assertIn("pollScan();", body)
        self.assertIn("scan-note-text", body)
        self.assertIn("再試行します", body)
        self.assertIn("開始できませんでした", body)

    def test_http_error_pages_and_csrf_hint(self):
        app = mcm.App(self.store)
        port = self.start_server(app)
        mcm.set_timing_log_path(self.store.data_dir / "app.log")
        self.addCleanup(mcm.set_timing_log_path, None)
        # Bad numeric input is answered, not dropped.
        status, _h, _b = self.request(port, "GET", "/?source=abc")
        self.assertEqual(status, 200)
        # CSRF mismatch explains the reload fix.
        body = urllib.parse.urlencode({"csrf": "old-token"})
        status, _h, text = self.request(
            port, "POST", "/scan", body=body,
            headers={"Content-Type":
                     "application/x-www-form-urlencoded"})
        self.assertEqual(status, 403)
        self.assertIn("再読み込み", text)
        self.assertIn("実行されていません", text)
        # Non-numeric scan target redirects with a reason.
        body = urllib.parse.urlencode(
            {"csrf": app.csrf, "source_id": "abc"})
        status, headers, _t = self.request(
            port, "POST", "/scan", body=body,
            headers={"Content-Type":
                     "application/x-www-form-urlencoded"})
        self.assertEqual(status, 303)
        self.assertIn(urllib.parse.quote("指定が不正です"),
                      headers["Location"])
        # Broken Content-Length gets a 400 page.
        import socket
        with socket.create_connection(("127.0.0.1", port),
                                      timeout=10) as sock:
            sock.sendall(
                f"POST /scan HTTP/1.1\r\nHost: 127.0.0.1:{port}\r\n"
                "Content-Length: abc\r\n\r\n".encode("ascii"))
            response = sock.recv(65536).decode("utf-8", "replace")
        self.assertIn("400", response.splitlines()[0])
        self.assertIn("Content-Length", response)
        # An unexpected exception becomes a 500 page with the
        # reason, and the traceback lands in app.log.
        original_stats = self.store.stats
        def broken_stats():
            raise RuntimeError("統計が壊れた")
        self.store.stats = broken_stats
        try:
            status, _h, text = self.request(port, "GET", "/")
        finally:
            self.store.stats = original_stats
        self.assertEqual(status, 500)
        self.assertIn("エラーが発生しました", text)
        self.assertIn("統計が壊れた", text)
        log = (self.store.data_dir / "app.log").read_text(
            encoding="utf-8")
        self.assertIn("RuntimeError", log)
        self.assertIn("統計が壊れた", log)


class Stage3PerformanceTest(unittest.TestCase):
    """Priority-3 audit items: sources page, case page, rescan,
    unindexed search conditions, and bulk operations."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data",
                               background_delay=0)

    def tearDown(self):
        self.store.conn.close()
        self.tmp.cleanup()

    def add(self, type_, path, name=""):
        source_id = self.store.add_source(name or type_, type_,
                                          str(path))
        return self.store.get_source(source_id)

    def mailbox(self, mails):
        mailbox = self.root / "sylpheed"
        inbox = mailbox / "inbox"
        inbox.mkdir(parents=True, exist_ok=True)
        for i, raw in enumerate(mails, 1):
            (inbox / str(i)).write_bytes(raw)
        return mailbox, inbox

    def test_decode_score_matches_old_loop(self):
        def old(text):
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
        samples = ["abcd会議テスト", "ｱｲｳ半角", "記号！？～", "\x01\x02制御",
                   "私用\ue000領域", "置換\ufffd文字", "plain ascii 123"]
        for sample in samples:
            self.assertEqual(mcm._decode_score(sample), old(sample))

    def test_decode_bytes_ascii_and_wrong_charset(self):
        self.assertEqual(mcm.decode_bytes(b"hello world", "cp932"),
                         "hello world")
        jp = "会議の日程を確認してください。よろしくお願いします。"
        self.assertEqual(mcm.decode_bytes(jp.encode("cp932"), "utf-8"),
                         jp)
        self.assertEqual(mcm.decode_bytes(jp.encode("euc-jp"), "cp932"),
                         jp)
        # A long ASCII head must not hide the Japanese behind it
        # from the sampling windows.
        data = b"a" * 30000 + jp.encode("cp932") * 50
        decoded = mcm.decode_bytes(data, "utf-8")
        self.assertIn("会議の日程", decoded)

    def test_attachment_size_without_decoding(self):
        import quopri as quopri_module
        for size in (0, 1, 2, 3, 100, 101, 102, 5000):
            data = bytes((i * 37) % 256 for i in range(size))
            for cte, payload in (
                    ("base64", base64.encodebytes(data)),
                    ("quoted-printable",
                     quopri_module.encodestring(data))):
                raw = (
                    b"From: a@example.jp\r\nSubject: x\r\n"
                    b"Message-ID: <x@example.jp>\r\n"
                    b"Content-Type: multipart/mixed; boundary=BB\r\n\r\n"
                    b"--BB\r\nContent-Type: text/plain\r\n\r\nbody\r\n"
                    b"--BB\r\nContent-Type: application/octet-stream\r\n"
                    b"Content-Disposition: attachment; filename=a.bin\r\n"
                    b"Content-Transfer-Encoding: " + cte.encode()
                    + b"\r\n\r\n" + payload + b"\r\n--BB--\r\n")
                parsed = mcm.parse_raw_mail(raw)
                self.assertEqual(parsed.attachments[0]["size"], size,
                                 (cte, size))
        # Malformed base64 falls back to the decoder's size.
        raw = (
            b"From: a@example.jp\r\nSubject: x\r\n"
            b"Message-ID: <x@example.jp>\r\n"
            b"Content-Type: multipart/mixed; boundary=BB\r\n\r\n"
            b"--BB\r\nContent-Type: text/plain\r\n\r\nbody\r\n"
            b"--BB\r\nContent-Type: application/octet-stream\r\n"
            b"Content-Disposition: attachment; filename=a.bin\r\n"
            b"Content-Transfer-Encoding: base64\r\n\r\n"
            b"QUJD!!REVG\r\n--BB--\r\n")
        self.assertEqual(
            mcm.parse_raw_mail(raw).attachments[0]["size"], 6)

    def test_rescan_unchanged_skips_parse(self):
        mails = [make_mail(f"m{i}@example.jp", f"件名{i}", f"本文{i}")
                 for i in range(5)]
        mailbox, inbox = self.mailbox(mails)
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        seen_at = self.store.conn.execute(
            "SELECT last_seen_at FROM locations ORDER BY id"
        ).fetchall()
        original_parse = mcm.parse_raw_mail
        calls = []

        def counting_parse(raw):
            calls.append(1)
            return original_parse(raw)

        mcm.parse_raw_mail = counting_parse
        try:
            result = self.store.scan_source(source)
            self.assertEqual(result["found"], 5)
            self.assertEqual(result["new"], 0)
            # Byte-identical mail is not re-parsed, and its
            # location row is not rewritten either.
            self.assertEqual(calls, [])
            self.assertEqual(
                self.store.conn.execute(
                    "SELECT last_seen_at FROM locations ORDER BY id"
                ).fetchall(), seen_at)
            # A changed mail re-parses and updates.
            (inbox / "1").write_bytes(
                make_mail("m0@example.jp", "件名0", "変わった本文"))
            self.store.scan_source(source)
            self.assertEqual(len(calls), 1)
        finally:
            mcm.parse_raw_mail = original_parse
        bodies = [r[0] for r in self.store.conn.execute(
            "SELECT body_text FROM messages ORDER BY id")]
        self.assertIn("変わった本文", bodies[0])

    def test_rescan_same_message_id_different_body(self):
        mailbox, inbox = self.mailbox([
            make_mail("dup@example.jp", "同じID", "本文A"),
        ])
        sub = inbox / "sub"
        sub.mkdir()
        (sub / "1").write_bytes(
            make_mail("dup@example.jp", "同じID", "本文B"))
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.assertEqual(self.store.stats()["messages"], 2)
        original_parse = mcm.parse_raw_mail
        calls = []
        mcm.parse_raw_mail = lambda raw: (
            calls.append(1), original_parse(raw))[1]
        try:
            self.store.scan_source(source)
        finally:
            mcm.parse_raw_mail = original_parse
        # Both derived-identity records are found by raw hash.
        self.assertEqual(calls, [])
        self.assertEqual(self.store.stats()["messages"], 2)

    def scan_timing_lines(self):
        text = (self.store.data_dir / "app.log").read_text(
            encoding="utf-8")
        return [line for line in text.splitlines()
                if "スキャン内訳" in line]

    def test_scan_timing_breakdown_counts(self):
        mails = [make_mail(f"m{i}@example.jp", f"件名{i}",
                           f"本文{i}") for i in range(3)]
        no_id = make_mail("nomid@example.jp", "IDなし", "本文")
        mails.append(no_id.replace(
            b"Message-ID: <nomid@example.jp>\r\n", b""))
        mailbox, inbox = self.mailbox(mails)
        source = self.add("sylpheed", mailbox)
        mcm.set_timing_log_path(self.store.data_dir / "app.log")
        self.addCleanup(mcm.set_timing_log_path, None)
        # First scan parses everything; the mail without a
        # Message-ID is counted as never skippable.
        self.store.scan_source(source)
        # Unchanged rescan skips the three with a Message-ID.
        self.store.scan_source(source)
        # One changed mail re-parses although it was eligible.
        (inbox / "1").write_bytes(
            make_mail("m0@example.jp", "件名0", "変わった本文"))
        self.store.scan_source(source)
        lines = self.scan_timing_lines()
        self.assertEqual(len(lines), 3)
        expected = [
            "省略 0通 再解析 4通 (うち省略対象外 1通)",
            "省略 3通 再解析 1通 (うち省略対象外 1通)",
            "省略 2通 再解析 2通 (うち省略対象外 1通)",
        ]
        for line, counts in zip(lines, expected):
            self.assertIn("[timing]", line)
            self.assertIn("通常スキャン内訳", line)
            self.assertIn("完了 検出 4通 エラー 0件", line)
            self.assertIn(counts, line)
            # Every stage is present, and the stages plus
            # その他 add up to the total (within rounding).
            total = float(re.search(
                r"通常スキャン内訳 ([\d.]+)秒", line).group(1))
            stage_sum = 0.0
            for label in ("件数確認", "読み出し", "未変更判定",
                          "再解析", "DB書き込み", "欠落判定",
                          "終了処理", "その他"):
                match = re.search(
                    label + r" ([\d.]+)秒", line)
                self.assertIsNotNone(match, (label, line))
                stage_sum += float(match.group(1))
            self.assertAlmostEqual(stage_sum, total, delta=0.01)

    def test_scan_timing_breakdown_on_error(self):
        missing = self.root / "gone"
        missing.mkdir()
        source = self.add("sylpheed", missing)
        missing.rmdir()
        mcm.set_timing_log_path(self.store.data_dir / "app.log")
        self.addCleanup(mcm.set_timing_log_path, None)
        result = self.store.scan_source(source)
        self.assertTrue(result["errors"])
        lines = self.scan_timing_lines()
        self.assertEqual(len(lines), 1)
        self.assertIn("エラーあり 検出 0通", lines[0])
        self.assertIn("欠落判定 未実行", lines[0])

    def test_scan_timing_breakdown_on_cancel(self):
        mailbox, _inbox = self.mailbox([
            make_mail("a1@example.jp", "件名", "本文")])
        source = self.add("sylpheed", mailbox)
        mcm.set_timing_log_path(self.store.data_dir / "app.log")
        self.addCleanup(mcm.set_timing_log_path, None)
        session = self.store.begin_scan_session(automatic=True)
        try:
            session["cancel"].set()
            result = self.store.scan_source(
                source, quick=True, _session=session)
        finally:
            self.store.end_scan_session(session)
        self.assertTrue(result["cancelled"])
        lines = self.scan_timing_lines()
        self.assertEqual(len(lines), 1)
        self.assertIn("クイックスキャン内訳", lines[0])
        self.assertIn("中止 検出 0通", lines[0])
        self.assertIn("件数確認 未実行", lines[0])
        self.assertIn("欠落判定 未実行", lines[0])

    def test_count_prescan_skips_large_containers(self):
        profile = self.root / "tb"
        profile.mkdir()
        mbox = profile / "Inbox"
        mbox.write_bytes(
            b"From - Mon Dec  7 10:00:00 2026\n"
            + make_mail("a@example.jp", "件名", "本文") + b"\n"
            b"From - Mon Dec  7 10:01:00 2026\n"
            + make_mail("b@example.jp", "件名", "本文") + b"\n")
        source = mcm.Source(id=1, name="tb", type="thunderbird",
                            path=str(mbox))
        self.assertEqual(mcm.count_source_messages(source), 2)
        old_limit = mcm.COUNT_PRESCAN_LIMIT
        mcm.COUNT_PRESCAN_LIMIT = 10
        try:
            self.assertIsNone(mcm.count_source_messages(source))
        finally:
            mcm.COUNT_PRESCAN_LIMIT = old_limit

    def test_db_info_breakdown_on_demand_and_cached(self):
        mailbox, _inbox = self.mailbox([
            make_mail("a@example.jp", "件名", "本文")])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        info = self.store.db_info()
        self.assertEqual(info["breakdown"], [])
        self.assertIsNone(info["breakdown_at"])
        info = self.store.db_info(breakdown=True)
        self.assertTrue(info["breakdown"])
        self.assertIsNotNone(info["breakdown_at"])
        # Cached for later plain calls.
        self.assertEqual(self.store.db_info()["breakdown"],
                         info["breakdown"])

    def test_missing_aggregates_cached_and_invalidated(self):
        mailbox, inbox = self.mailbox([
            make_mail("a@example.jp", "件名A", "本文A"),
            make_mail("b@example.jp", "件名B", "本文B"),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.assertEqual(self.store.count_missing_messages(), 0)
        self.assertEqual(self.store.missing_by_folder(), [])
        (inbox / "1").unlink()
        self.store.scan_source(source)
        self.assertEqual(self.store.count_missing_messages(), 1)
        rows = self.store.missing_by_folder()
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["count"], 1)
        self.assertEqual(rows[0]["folder_path"], "inbox")

    def test_case_page_stages_long_thread(self):
        mails = [make_mail("root@example.jp", "最初の件名", "本文0")]
        for i in range(1, 60):
            mails.append(make_mail(
                f"m{i}@example.jp", f"返信{i}", f"本文{i}",
                references=["root@example.jp"],
                date=f"Mon, 7 Dec 2026 10:{i:02d}:00 +0900"))
        mailbox, _inbox = self.mailbox(mails)
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        case = self.store.list_cases()[0]
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)

        def get(path):
            conn = http.client.HTTPConnection(
                "127.0.0.1", port, timeout=10)
            conn.request("GET", path)
            response = conn.getresponse()
            body = response.read().decode("utf-8", "replace")
            conn.close()
            return response.status, body

        status, body = get(f"/case/{case['id']}")
        self.assertEqual(status, 200)
        self.assertIn("返信59", body)
        self.assertIn("さらに表示", body)
        self.assertNotIn("本文0", body)
        status, body = get(f"/case/{case['id']}?msgs=0")
        self.assertIn("本文0", body)
        # Bulk location fetch agrees with the per-message form.
        ids = [int(r["id"]) for r in
               self.store.case_message_index(int(case["id"]))[:3]]
        bulk = self.store.locations_for_messages(ids)
        for message_id in ids:
            self.assertEqual(
                len(bulk[message_id]),
                len(self.store.message_locations(message_id)))

    def test_search_full_scan_reasons_and_partial_index(self):
        mailbox, _inbox = self.mailbox([
            make_mail("a@example.jp", "会議の件名", "会議の本文です",
                      extra_headers=["X-Custom: value1"]),
        ])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.assertTrue(self.store.wait_index_build(timeout=10))
        indexes = {r[0] for r in self.store.conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'index'")}
        self.assertIn("idx_messages_attachments", indexes)
        self.assertIn("idx_locations_missing", indexes)
        meta = {}
        self.store.search_cases(
            {"header_name": "X-Custom", "header_value": "value1"},
            meta=meta)
        self.assertIn("任意ヘッダの条件", meta["full_scan_reasons"])
        self.assertFalse(meta["fts_narrowed"])
        meta = {}
        self.store.search_cases({"body": "会議"}, meta=meta)
        self.assertTrue(any("2文字以下" in reason
                            for reason in meta["full_scan_reasons"]))
        meta = {}
        rows = self.store.search_cases(
            {"body": "会議の本文", "header_name": "X-Custom",
             "header_value": "value1"}, meta=meta)
        self.assertEqual(len(rows), 1)
        self.assertTrue(meta["fts_narrowed"])

    def test_bulk_operations_chunked_with_progress(self):
        mails = [make_mail(f"m{i}@example.jp", f"件名{i}", f"本文{i}")
                 for i in range(7)]
        mailbox, inbox = self.mailbox(mails)
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        ids = [int(r[0]) for r in self.store.conn.execute(
            "SELECT id FROM cases ORDER BY id")]
        old_chunk = mcm.BULK_CHUNK
        mcm.BULK_CHUNK = 2
        progress = []
        try:
            changed = self.store.bulk_update_status(
                ids, "完了",
                progress=lambda d, t, label: progress.append((d, t)))
            self.assertEqual(changed, 7)
            self.assertEqual(progress[-1], (7, 7))
            self.assertGreater(len(progress), 1)
            changed = self.store.bulk_update_tags(ids, ["一括"])
            self.assertEqual(changed, 7)
            changed = self.store.bulk_update_tags(ids, None)
            self.assertEqual(changed, 7)
            changed = self.store.bulk_update_status_by_date("未対応")
            self.assertEqual(changed, 7)
            with self.store.lock:
                self.store.conn.execute(
                    "UPDATE cases SET new_flag = 1")
                self.store.conn.commit()
            changed = self.store.clear_new_flag_by_period()
            self.assertEqual(changed, 7)
            # Path rewrite and source deletion in chunks.
            moved = self.root / "moved"
            mailbox.rename(moved)
            rewritten = self.store.update_source(
                source.id, "sylpheed", str(moved))
            self.assertEqual(rewritten, 7)
            self.store.delete_source(source.id)
            self.assertEqual(self.store.count_missing_messages(), 7)
            deleted, cases_deleted = \
                self.store.delete_missing_messages(
                    progress=lambda d, t, label:
                    progress.append((d, t)))
            self.assertEqual((deleted, cases_deleted), (7, 7))
        finally:
            mcm.BULK_CHUNK = old_chunk

    def test_bulk_cache_drops_only_affected(self):
        mailbox, _inbox = self.mailbox([
            make_mail("a@example.jp", "件名", "本文")])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.store.stats()
        self.store.all_tags()
        self.store.missing_by_folder()
        case_id = int(self.store.list_cases()[0]["id"])
        self.store.bulk_update_tags([case_id], ["新規"])
        keys = {key[0] for key in self.store._agg_cache}
        self.assertIn("stats", keys)
        self.assertIn("missing_by_folder", keys)
        self.assertNotIn("all_tags", keys)
        # Renaming a source drops only the missing-by-folder
        # names, not the statistics.
        self.store.all_tags()
        self.store.missing_by_folder()
        self.store.update_source(source.id, "改名", str(mailbox))
        keys = {key[0] for key in self.store._agg_cache}
        self.assertIn("stats", keys)
        self.assertNotIn("missing_by_folder", keys)

    def test_apply_rules_over_http_reports_count(self):
        mailbox, _inbox = self.mailbox([
            make_mail("a@example.jp", "請求書", "本文")])
        source = self.add("sylpheed", mailbox)
        self.store.scan_source(source)
        self.store.add_tag_rule_cond(
            "請求", {"subject": "請求", "multi_terms": True})
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        port = server.server_address[1]
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        form = urllib.parse.urlencode(
            {"csrf": app.csrf, "apply_tag": "請求"})
        conn = http.client.HTTPConnection("127.0.0.1", port,
                                          timeout=10)
        conn.request(
            "POST", "/tags/rules/apply", body=form,
            headers={"Content-Type":
                     "application/x-www-form-urlencoded"})
        response = conn.getresponse()
        response.read()
        location = response.getheader("Location") or ""
        conn.close()
        self.assertEqual(response.status, 303)
        self.assertIn(urllib.parse.quote("1 件の案件に"),
                      location)
        # Progress state is visible after the bulk run.
        conn = http.client.HTTPConnection("127.0.0.1", port,
                                          timeout=10)
        conn.request("GET", "/api/bulk-status")
        response = conn.getresponse()
        state = json.loads(response.read().decode("utf-8"))
        conn.close()
        self.assertFalse(state["running"])
        self.assertIn("終わりました", state["message"])


class PriorityFourFixTest(unittest.TestCase):
    """Unsaved/conflict handling, fake successes, backup,
    allowed-IP and multi-instance traps, Outlook failures,
    broken JSON, accessibility, and schema versioning."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")
        inbox = self.root / "mail" / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "p4@example.jp", "優先度4の案件", "本文です"))
        source = self.store.get_source(self.store.add_source(
            "mail", "sylpheed", str(self.root / "mail")))
        self.store.scan_source(source)
        self.case = self.store.list_cases()[0]

    def tearDown(self):
        self.store.conn.close()
        self.tmp.cleanup()

    def start_server(self, app=None):
        app = app or mcm.App(self.store)
        server = ThreadingHTTPServer(("127.0.0.1", 0),
                                     mcm.make_handler(app))
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        return app, server.server_address[1]

    def request(self, port, method, path, form=None, headers=None):
        body = (urllib.parse.urlencode(form)
                if isinstance(form, (dict, list)) else form)
        all_headers = dict(headers or {})
        if body is not None:
            all_headers.setdefault(
                "Content-Type",
                "application/x-www-form-urlencoded")
        conn = http.client.HTTPConnection("127.0.0.1", port,
                                          timeout=10)
        try:
            conn.request(method, path, body=body,
                         headers=all_headers)
            response = conn.getresponse()
            return (response.status, dict(response.getheaders()),
                    response.read().decode("utf-8", "replace"))
        finally:
            conn.close()

    # -- 18: unsaved edits and conflicts -------------------------
    def test_case_update_conflict_detected_and_shown(self):
        case_id = self.case["id"]
        token = mcm.case_edit_token(self.store.get_case(case_id))
        # Another tab saves first.
        self.store.update_case(case_id, "対応中", "高", "",
                               "別のタブのメモ", "仕事")
        with self.assertRaises(mcm.ConflictError) as caught:
            self.store.update_case(
                case_id, "完了", "低", "", "古い画面のメモ", "",
                expected_token=token)
        self.assertEqual(caught.exception.current["memo"],
                         "別のタブのメモ")
        self.assertEqual(
            self.store.get_case(case_id)["memo"], "別のタブのメモ")
        # Over HTTP the stale save is a 409 that keeps the
        # typed input and shows the stored values.
        app, port = self.start_server()
        status, _h, body = self.request(
            port, "POST", f"/case/{case_id}/update", form={
                "csrf": app.csrf, "edit_token": token,
                "status": "完了", "priority": "低",
                "due_date": "", "memo": "古い画面のメモ"})
        self.assertEqual(status, 409)
        self.assertIn("古い画面のメモ", body)
        self.assertIn("別のタブのメモ", body)
        self.assertIn("保存しませんでした", body)
        # The case page carries the unsaved-changes guard.
        status, _h, body = self.request(
            port, "GET", f"/case/{case_id}")
        self.assertEqual(status, 200)
        self.assertIn("beforeunload", body)
        self.assertIn("未保存の変更があります", body)
        self.assertIn('name="edit_token"', body)

    def test_inline_edit_conflict_and_reload(self):
        case_id = self.case["id"]
        app, port = self.start_server()
        status, _h, body = self.request(
            port, "POST", f"/cases/{case_id}/priority", form={
                "csrf": app.csrf, "value": "低",
                "expected": "高"})
        self.assertEqual(status, 409)
        self.assertIn("別のタブや端末で変更", body)
        status, _h, _b = self.request(
            port, "POST", f"/cases/{case_id}/priority", form={
                "csrf": app.csrf, "value": "低",
                "expected": "中"})
        self.assertEqual(status, 200)
        self.assertEqual(
            self.store.get_case(case_id)["priority"], "低")
        # Tag menu conflict: expected set no longer matches.
        self.store.update_case_tags(case_id, ["既存"])
        status, _h, body = self.request(
            port, "POST", f"/cases/{case_id}/tags", form=[
                ("csrf", app.csrf), ("tag", "新規"),
                ("expected", "[]")])
        self.assertEqual(status, 409)
        # In-place edits update the row without reloading and
        # show a note that counts, order, and filters catch up
        # on reload.  Clearing search conditions only resets
        # the form to its initial values; it does not search.
        status, _h, body = self.request(port, "GET", "/")
        self.assertIn("reloadKeepingScroll", body)
        self.assertIn('id="list-stale-note"', body)
        self.assertIn("並び順・件数・絞り込み結果は再読み込みで"
                      "最新になります", body)
        self.assertIn("markListStale();", body)
        # Clearing the badge keeps its hidden slot, so the
        # status column does not shrink and shift the table.
        self.assertIn("hideNewBadge(button);", body)
        self.assertIn("badge new new-slot", body)
        self.assertNotIn("button.remove();", body)
        self.assertIn("clearSearchConditions(this.form)", body)
        self.assertIn("条件を初期値に戻しました。"
                      "検索ボタンで検索します", body)
        self.assertIn("const searchDefaults = ", body)
        self.assertNotIn(
            "onclick=\"location.href='/'\">条件をクリア", body)

    def test_condition_form_input_kept_on_error(self):
        app, port = self.start_server()
        status, _h, body = self.request(
            port, "POST", "/tags/rules/add", form={
                "csrf": app.csrf, "tag": "請求",
                "subject": "見積", "subject_match": "exclude"})
        self.assertEqual(status, 200)
        self.assertIn("含まれない", body)
        self.assertIn('value="請求"', body)
        self.assertIn('value="見積"', body)
        self.assertIn("入力内容はそのまま残しています", body)
        # Source add and allowed-IP add keep their input too.
        status, _h, body = self.request(
            port, "POST", "/sources/add", form={
                "csrf": app.csrf, "type": "sylpheed",
                "name": "仕事用", "path": str(self.root / "ない")})
        self.assertEqual(status, 200)
        self.assertIn("パスが見つかりません", body)
        self.assertIn('value="仕事用"', body)
        self.store.add_allowed_ip("192.168.1.10", "ノートPC")
        status, _h, body = self.request(
            port, "POST", "/access/add", form={
                "csrf": app.csrf, "network": "192.168.1.10",
                "note": "重複メモ"})
        self.assertEqual(status, 200)
        self.assertIn("すでに許可されています", body)
        self.assertIn('value="重複メモ"', body)

    # -- 19: fake successes --------------------------------------
    def test_source_and_ip_validation(self):
        with self.assertRaises(ValueError):
            self.store.add_source("x", "sylpheed", "  ")
        with self.assertRaises(ValueError):
            self.store.add_source(
                "x", "sylpheed", str(self.root / "ない"))
        with self.assertRaises(ValueError):
            self.store.add_source(
                "x", "sylpheed", str(self.root / "mail"))
        with self.assertRaises(ValueError):
            self.store.add_source(
                "x", "outlook", str(self.root / "mail" / "inbox" / "1"))
        with self.assertRaises(ValueError):
            self.store.update_source(9999, "x", str(self.root))
        with self.assertRaises(ValueError):
            self.store.delete_source(9999)
        with self.assertRaises(ValueError):
            self.store.set_source_exclude_dirs(9999, "trash")
        self.store.add_allowed_ip("192.168.1.0/24")
        with self.assertRaises(ValueError):
            self.store.add_allowed_ip("192.168.1.10")
        with self.assertRaises(ValueError):
            self.store.add_allowed_ip("127.0.0.1")
        self.assertFalse(self.store.delete_allowed_ip(9999))
        self.assertFalse(self.store.delete_tag_rule(9999))
        self.assertEqual(mcm.accent_error("banana") != "", True)
        self.assertEqual(mcm.accent_error("teal"), "")
        self.assertEqual(mcm.valid_accent("banana"),
                         mcm.DEFAULT_ACCENT)

    def test_split_without_target_and_bad_accent_over_http(self):
        app, port = self.start_server()
        status, headers, _b = self.request(
            port, "POST", f"/case/{self.case['id']}/split",
            form={"csrf": app.csrf})
        self.assertEqual(status, 303)
        self.assertIn(urllib.parse.quote("分ける対象がありません"),
                      headers.get("Location", ""))
        status, headers, _b = self.request(
            port, "POST", "/settings/accent", form={
                "csrf": app.csrf, "custom": "banana",
                "picker": "#23406b", "preset": "#23406b"})
        self.assertEqual(status, 303)
        self.assertIn(urllib.parse.quote("保存していません"),
                      headers.get("Location", ""))
        self.assertNotEqual(
            self.store.get_setting("accent_color", ""), "banana")
        status, headers, _b = self.request(
            port, "POST", "/tags/rules/9999/delete",
            form={"csrf": app.csrf})
        self.assertIn(urllib.parse.quote("見つかりません"),
                      headers.get("Location", ""))

    # -- 20: backup and export -----------------------------------
    def test_annotation_backup_rotation(self):
        self.store.update_case(self.case["id"], "対応中", "高",
                               "2026-12-20", "大事なメモ", "仕事")
        payload = self.store.annotation_payload()
        self.assertEqual(payload["cases"][0]["memo"], "大事なメモ")
        result = self.store.backup_annotations(force=True)
        self.assertTrue(Path(result["path"]).exists())
        skipped = self.store.backup_annotations()
        self.assertTrue(skipped["skipped"])
        # Rotation keeps only the newest generations.
        old_keep = mcm.ANNOTATION_BACKUP_KEEP
        mcm.ANNOTATION_BACKUP_KEEP = 2
        try:
            for _ in range(3):
                self.store.backup_annotations(force=True)
        finally:
            mcm.ANNOTATION_BACKUP_KEEP = old_keep
        self.assertEqual(
            self.store.backup_info()["annotations"]["count"], 2)
        # Export endpoint and manual backup over HTTP.
        app, port = self.start_server()
        status, headers, body = self.request(
            port, "GET", "/export/annotations")
        self.assertEqual(status, 200)
        self.assertIn("大事なメモ", body)
        self.assertIn("attachment", headers.get(
            "Content-Disposition", ""))
        status, _h, body = self.request(port, "GET", "/sources")
        self.assertIn("バックアップと注釈エクスポート", body)
        self.assertIn("世代", body)
        self.assertNotIn("/backup/db", body)
        self.assertNotIn("db", self.store.backup_info())

    def test_data_dir_switch_warning(self):
        script_dir = self.root / "app"
        base = self.root / "local"
        (script_dir / "data").mkdir(parents=True)
        (base / "MailCaseManager").mkdir(parents=True)
        (base / "MailCaseManager" / "mail_cases.sqlite3").write_bytes(b"x")
        path, warning = mcm.default_data_dir_info(script_dir, base)
        self.assertEqual(path, script_dir / "data")
        self.assertIn("以前のデータ", warning)
        (script_dir / "data" / "mail_cases.sqlite3").write_bytes(b"x")
        _path, warning = mcm.default_data_dir_info(script_dir, base)
        self.assertIn("両方にあります", warning)

    # -- 21: allowed IP and multi-instance -----------------------
    def test_single_ip_registration_host_check(self):
        self.store.add_allowed_ip("192.168.1.10", "スマホ")
        app, port = self.start_server()
        # The URL host is the PC's own LAN address, which is
        # not itself in the allow-list; that used to 403.
        status, _h, _b = self.request(
            port, "GET", "/",
            headers={"Host": f"192.168.1.5:{port}"})
        self.assertEqual(status, 200)
        status, _h, _b = self.request(
            port, "GET", "/",
            headers={"Host": f"evil.example:{port}"})
        self.assertEqual(status, 403)
        # IPv6 entries register and match.
        self.store.add_allowed_ip("fd00::10")
        self.assertTrue(self.store.is_ip_allowed("fd00::10"))
        self.assertTrue(self.store.has_external_allowed_ip())
        # Access page explains timing for the current bind.
        status, _h, body = self.request(port, "GET", "/access")
        self.assertIn("再起動後に有効", body)
        app.listening_external = True
        status, _h, body = self.request(port, "GET", "/access")
        self.assertIn("即時有効", body)

    def test_data_dir_lock_blocks_second_process(self):
        first = mcm.DataDirLock(self.root / "locked")
        second = mcm.DataDirLock(self.root / "locked")
        self.assertTrue(first.acquire())
        try:
            self.assertFalse(second.acquire())
        finally:
            first.release()
        self.assertTrue(second.acquire())
        second.release()

    # -- 22: Outlook failures ------------------------------------
    def test_msg_failure_creates_no_placeholder(self):
        outlook = self.root / "outlook"
        outlook.mkdir()
        (outlook / "broken.msg").write_bytes(b"not a msg file")
        # OLE compound-file magic but unreadable inside: that
        # one is mail-shaped, so it stays an error.
        (outlook / "ole.msg").write_bytes(
            b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"junk" * 64)
        source = self.store.get_source(self.store.add_source(
            "ol", "outlook", str(outlook)))
        result = self.store.scan_source(source)
        self.assertEqual(result["found"], 0)
        self.assertTrue(result["errors"])
        self.assertTrue(any("broken.msg" in w
                            and "メールではないファイル" in w
                            for w in result["warnings"]))
        titles = [c["title"] for c in self.store.list_cases()]
        self.assertNotIn("(未解析: broken.msg)", titles)
        self.assertEqual(len(titles), 1)

    def test_pst_one_bad_message_does_not_stop_scan(self):
        pst_path = self.root / "mail.pst"
        pst_path.write_bytes(b"fake")

        class Good:
            subject = "良いメール"
            sender_name = "Sender"
            sender_email_address = "s@example.jp"
            transport_headers = None
            plain_text_body = "本文"
            html_body = None
            number_of_attachments = 0
            attachments = []
            identifier = 1
            delivery_time = None
            client_submit_time = None
            creation_time = None

        class Bad:
            identifier = 2

            @property
            def transport_headers(self):
                raise RuntimeError("壊れたメッセージ")

        class Folder:
            name = "受信トレイ"
            sub_messages = [Bad(), Good()]
            sub_folders = []

        class FakePst:
            def open(self, _path):
                pass

            def get_root_folder(self):
                return Folder()

            def close(self):
                pass

        fake = types.ModuleType("pypff")
        fake.file = FakePst
        old = sys.modules.get("pypff")
        sys.modules["pypff"] = fake
        try:
            source = self.store.get_source(self.store.add_source(
                "pst", "outlook", str(pst_path)))
            result = self.store.scan_source(source)
        finally:
            if old is None:
                sys.modules.pop("pypff", None)
            else:
                sys.modules["pypff"] = old
        self.assertEqual(result["found"], 1)
        self.assertTrue(any("解析できません" in e
                            for e in result["errors"]))
        titles = [c["title"] for c in self.store.list_cases()]
        self.assertIn("良いメール", titles)

    # -- 23: broken JSON -----------------------------------------
    def test_broken_headers_preserved_and_split_refused(self):
        case_id = self.case["id"]
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE messages SET headers_json = 'not json', "
                "snippet = '冒頭' WHERE case_id = ?", (case_id,))
            self.store.conn.execute(
                "DELETE FROM settings WHERE key LIKE "
                "'storage_migration_%'")
            self.store.conn.commit()
        self.store.conn.close()
        self.store = mcm.Store(self.root / "data",
                               background_delay=0)
        self.assertTrue(self.store.wait_storage_migration(10))
        row = self.store.conn.execute(
            "SELECT headers_json, snippet FROM messages").fetchone()
        self.assertEqual(row["headers_json"], "not json")
        self.assertEqual(row["snippet"], "")
        self.assertIn("壊れているメール",
                      self.store.background_status()["message"])
        # A second mail makes split possible in principle;
        # the broken headers must still stop it.
        with self.store.lock:
            self.store.conn.execute(
                "INSERT INTO messages(identity_key, message_id, "
                "case_id, subject, date_iso, headers_json, "
                "first_seen_at, last_seen_at) VALUES "
                "('extra', 'extra@example.jp', ?, '別件', "
                "'2026-12-02T00:00:00+09:00', '[]', "
                "'2026-12-01', '2026-12-01')", (case_id,))
            self.store.conn.commit()
        with self.assertRaises(ValueError):
            self.store.split_case(case_id)
        # The case page opens and explains, instead of 500.
        app, port = self.start_server()
        status, _h, body = self.request(
            port, "GET", f"/case/{case_id}")
        self.assertEqual(status, 200)
        self.assertIn("保存済みヘッダの記録が壊れています", body)

    def test_broken_locator_and_attachments_open_case_page(self):
        case_id = self.case["id"]
        message = self.store.case_messages(case_id)[0]
        with self.store.lock:
            self.store.conn.execute(
                "UPDATE locations SET locator_json = '{broken' "
                "WHERE message_id = ?", (message["id"],))
            self.store.conn.execute(
                "UPDATE messages SET attachments_json = '[broken' "
                "WHERE id = ?", (message["id"],))
            self.store.conn.commit()
        app, port = self.start_server()
        status, _h, body = self.request(
            port, "GET", f"/case/{case_id}")
        self.assertEqual(status, 200)
        self.assertIn("原本参照の記録が壊れています", body)
        self.assertIn("添付情報の記録が壊れている", body)
        status, _h, body = self.request(
            port, "GET", f"/message/{message['id']}/attachment/0")
        self.assertEqual(status, 404)
        self.assertIn("壊れています", body)
        # A broken tag-rule condition is reported, not applied
        # through the summary keyword.
        with self.store.lock:
            self.store.conn.execute(
                "INSERT INTO tag_rules(tag, field, keyword, regex, "
                "cond_json, created_at) VALUES "
                "('壊', 'all', '優先度4', 0, '{broken', '2026-01-01')")
            self.store.conn.commit()
        self.store._tag_rules_cache = None
        errors = self.store.dangerous_tag_rule_errors()
        self.assertTrue(any("記録が壊れている" in e for e in errors))

    # -- 24: accessibility and narrow screens --------------------
    def test_viewport_keyboard_and_table_scroll(self):
        app, port = self.start_server()
        status, _h, body = self.request(port, "GET", "/")
        self.assertEqual(status, 200)
        self.assertIn('name="viewport"', body)
        self.assertIn("table-wrap", body)
        self.assertIn("tag-edit-btn", body)
        # The tag-edit button is hidden until keyboard focus, and an
        # unset due date shows as a blank cell, not a label.
        self.assertIn(".tag-edit-btn:focus-visible", body)
        self.assertNotIn("期限なし", body)
        self.assertIn(":focus-visible", body)
        self.assertIn("tabindex='0'", body)
        self.assertIn("aria-label='期限を変更'", body)

    # -- 25 + schema version -------------------------------------
    def test_schema_version_recorded_and_newer_refused(self):
        version = self.store.conn.execute(
            "PRAGMA user_version").fetchone()[0]
        self.assertEqual(version, mcm.SCHEMA_VERSION)
        with self.store.lock:
            self.store.conn.execute("PRAGMA user_version = 999")
            self.store.conn.commit()
        self.store.conn.close()
        with self.assertRaises(mcm.SchemaTooNewError):
            mcm.Store(self.root / "data")
        # The refused open did not rewrite the version.
        conn = sqlite3.connect(
            str(self.root / "data" / "mail_cases.sqlite3"))
        try:
            self.assertEqual(conn.execute(
                "PRAGMA user_version").fetchone()[0], 999)
            conn.execute(
                f"PRAGMA user_version = {mcm.SCHEMA_VERSION}")
            conn.commit()
        finally:
            conn.close()
        self.store = mcm.Store(self.root / "data")

    def test_log_rotation(self):
        log = self.root / "app.log"
        log.write_text("x" * 100, encoding="utf-8")
        old_max = mcm.LOG_MAX_BYTES
        mcm.LOG_MAX_BYTES = 10
        try:
            mcm.rotate_log_file(log)
        finally:
            mcm.LOG_MAX_BYTES = old_max
        self.assertFalse(log.exists())
        self.assertTrue((self.root / "app.log.1").exists())




class V0927Test(unittest.TestCase):
    """別対応中 status and colors, quick-scan and top-page
    speed work, badge slot, and excerpt popup placement."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")
        inbox = self.root / "mail" / "inbox"
        inbox.mkdir(parents=True)
        self.inbox = inbox
        (inbox / "1").write_bytes(make_mail(
            "v27@example.jp", "案件です", "本文です"))
        self.source = self.store.get_source(
            self.store.add_source(
                "mail", "sylpheed", str(self.root / "mail")))
        self.store.scan_source(self.source)
        self.case = self.store.list_cases()[0]

    def tearDown(self):
        self.store.close()
        self.tmp.cleanup()

    def start_server(self):
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(
            ("127.0.0.1", 0), mcm.make_handler(app))
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        return app, server.server_address[1]

    def request(self, port, method, path, form=None):
        body = (urllib.parse.urlencode(form)
                if isinstance(form, (dict, list)) else form)
        headers = {}
        if body is not None:
            headers["Content-Type"] = \
                "application/x-www-form-urlencoded"
        conn = http.client.HTTPConnection(
            "127.0.0.1", port, timeout=10)
        try:
            conn.request(method, path, body=body,
                         headers=headers)
            response = conn.getresponse()
            return (response.status,
                    response.read().decode("utf-8", "replace"))
        finally:
            conn.close()

    def test_betsu_taiou_status_everywhere(self):
        self.assertEqual(
            mcm.STATUSES,
            ["未対応", "対応中", "別対応中", "保留", "完了"])
        case_id = int(self.case["id"])
        self.store.update_case(
            case_id, "別対応中", "中", "", "", "")
        self.assertEqual(
            self.store.get_case(case_id)["status"], "別対応中")
        self.assertEqual(
            self.store.count_cases(status="別対応中"), 1)
        self.assertEqual(
            self.store.search_cases(
                {"status": "別対応中"})[0]["id"], case_id)
        self.store.bulk_update_status([case_id], "保留")
        self.store.bulk_update_status([case_id], "別対応中")
        self.assertEqual(
            self.store.get_case(case_id)["status"], "別対応中")
        # List order: 対応中, then 別対応中, then 保留.
        (self.inbox / "2").write_bytes(make_mail(
            "v27b@example.jp", "別の案件", "本文です"))
        (self.inbox / "3").write_bytes(make_mail(
            "v27c@example.jp", "三つ目の案件", "本文です"))
        self.store.scan_source(
            self.store.get_source(self.source.id))
        cases = {c["title"]: c for c in self.store.list_cases()}
        self.store.update_case(
            int(cases["別の案件"]["id"]), "保留", "中", "", "", "")
        self.store.update_case(
            int(cases["三つ目の案件"]["id"]), "対応中", "中",
            "", "", "")
        order = [c["status"] for c in self.store.list_cases()]
        self.assertEqual(order, ["対応中", "別対応中", "保留"])
        # The list-order index carries the new status.
        sql = self.store.conn.execute(
            "SELECT sql FROM sqlite_master WHERE type = 'index' "
            "AND name = 'idx_cases_list_order'").fetchone()[0]
        self.assertIn("別対応中", sql)

    def test_status_colors_default_and_setting(self):
        colors = mcm.status_colors_from_setting("")
        self.assertEqual(colors["対応中"], "#d3e5ff")
        self.assertEqual(colors["保留"], "#ffe9b8")
        self.assertEqual(colors["別対応中"], "#d6f0d8")
        self.assertEqual(
            mcm.status_colors_from_setting("not json"), colors)
        self.assertEqual(
            mcm.status_text_color("#000000"), "#ffffff")
        app, port = self.start_server()
        status, body = self.request(port, "GET", "/")
        self.assertEqual(status, 200)
        self.assertIn("--status-2-bg:#d6f0d8", body)
        self.assertIn("ステータスの背景色", body)
        self.assertIn("name='status_color_2'", body)
        form = {"csrf": app.csrf}
        for index in range(len(mcm.STATUSES)):
            form[f"status_color_{index}"] = "#aabbcc"
        status, _body = self.request(
            port, "POST", "/settings/status-colors", form=form)
        self.assertEqual(status, 303)
        status, body = self.request(port, "GET", "/")
        self.assertIn("--status-1-bg:#aabbcc", body)
        # A bad color is refused with nothing saved.
        form["status_color_1"] = "red;evil"
        self.request(
            port, "POST", "/settings/status-colors", form=form)
        status, body = self.request(port, "GET", "/")
        self.assertIn("--status-1-bg:#aabbcc", body)
        # Reset returns to the defaults.
        self.request(
            port, "POST", "/settings/status-colors",
            form={"csrf": app.csrf,
                  "reset_status_colors": "1"})
        status, body = self.request(port, "GET", "/")
        self.assertIn("--status-1-bg:#d3e5ff", body)

    def test_status_labels_rename_display_only(self):
        labels = mcm.status_labels_from_setting(
            '{"対応中": "作業中", "保留": "保留", "完了": ""}')
        self.assertEqual(labels["対応中"], "作業中")
        self.assertEqual(labels["完了"], "完了")
        self.assertEqual(
            mcm.status_labels_from_setting("not json")["対応中"],
            "対応中")
        # A duplicated name falls back to the default.
        dup = mcm.status_labels_from_setting(
            '{"未対応": "同じ", "対応中": "同じ"}')
        self.assertEqual(dup["未対応"], "同じ")
        self.assertEqual(dup["対応中"], "対応中")
        app, port = self.start_server()
        form = {"csrf": app.csrf}
        for index, status in enumerate(mcm.STATUSES):
            form[f"status_label_{index}"] = status
        form["status_label_1"] = "作業中"
        form["status_label_4"] = "済み"
        status, _body = self.request(
            port, "POST", "/settings/status-labels", form=form)
        self.assertEqual(status, 303)
        # List, case, search, and tags pages show the new
        # names while option values stay internal.
        case_id = int(self.case["id"])
        self.store.update_case(
            case_id, "対応中", "中", "", "", "")
        for path in ("/", f"/case/{case_id}", "/search", "/tags"):
            status, body = self.request(port, "GET", path)
            self.assertEqual(status, 200, path)
            self.assertIn(
                "<option value='対応中' selected>作業中</option>"
                if path in ("/", f"/case/{case_id}")
                else "作業中", body, path)
        status, body = self.request(port, "GET", "/")
        self.assertIn("value='完了'>済み</option>", body)
        self.assertIn("name='status_label_1'", body)
        # Internal value, order, and colors are untouched.
        self.assertEqual(
            self.store.get_case(case_id)["status"], "対応中")
        self.assertEqual(self.store.count_cases(status="対応中"), 1)
        self.assertIn("--status-1-bg:#d3e5ff", body)
        # Saving a renamed status from the list row works
        # because the posted value is the internal one.
        status, _body = self.request(
            port, "POST", f"/cases/{case_id}/status",
            form={"csrf": app.csrf, "value": "完了",
                  "expected": "対応中"})
        self.assertEqual(
            self.store.get_case(case_id)["status"], "完了")
        # Duplicate names are refused with nothing saved.
        form["status_label_2"] = "作業中"
        self.request(
            port, "POST", "/settings/status-labels", form=form)
        self.assertEqual(
            self.store.status_labels()["別対応中"], "別対応中")
        self.assertEqual(
            self.store.status_labels()["対応中"], "作業中")
        # Blank returns that one to the default; reset all.
        form["status_label_2"] = "別対応中"
        form["status_label_1"] = ""
        self.request(
            port, "POST", "/settings/status-labels", form=form)
        self.assertEqual(
            self.store.status_labels()["対応中"], "対応中")
        self.assertEqual(self.store.status_labels()["完了"], "済み")
        self.request(
            port, "POST", "/settings/status-labels",
            form={"csrf": app.csrf,
                  "reset_status_labels": "1"})
        self.assertEqual(self.store.status_labels()["完了"], "完了")

    def test_quick_scan_skips_precount_and_keeps_cache(self):
        # Warm the aggregates, then a quick scan that finds
        # nothing new must neither pre-count nor drop them.
        # The basis reaches two minutes back, so age the file
        # past it first.
        old = time.time() - 3600
        mcm.os.utime(self.inbox / "1", (old, old))
        self.store.stats()
        self.store.count_cases()
        self.store.list_cases()
        cached_keys = set(self.store._agg_cache)
        self.assertTrue(cached_keys)
        real_count = mcm.count_source_messages
        calls = []

        def counting(src, since=None):
            calls.append(since)
            return real_count(src, since=since)

        mcm.count_source_messages = counting
        try:
            result = self.store.scan_source(
                self.store.get_source(self.source.id),
                quick=True)
        finally:
            mcm.count_source_messages = real_count
        self.assertEqual(result["found"], 0)
        self.assertEqual(calls, [])
        self.assertTrue(
            cached_keys.issubset(set(self.store._agg_cache)))
        # A normal scan still pre-counts.
        mcm.count_source_messages = counting
        try:
            self.store.scan_source(
                self.store.get_source(self.source.id))
        finally:
            mcm.count_source_messages = real_count
        self.assertEqual(len(calls), 1)
        self.assertTrue(
            cached_keys.issubset(set(self.store._agg_cache)))

    def test_badge_slot_and_popup_flip_in_page(self):
        app, port = self.start_server()
        status, body = self.request(port, "GET", "/")
        self.assertEqual(status, 200)
        # No new flag on the only case: the hidden slot keeps
        # the status column width.
        self.assertIn("badge new new-slot", body)
        self.assertIn("tip-flip-x", body)
        self.assertIn("tip-flip-y", body)
        self.assertIn("max-width:calc(100vw - 24px)", body)


class V0928Test(unittest.TestCase):
    """Display-settings sections, popup delay, whole-row
    status colors, tag memos, and memo Markdown."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")
        inbox = self.root / "mail" / "inbox"
        inbox.mkdir(parents=True)
        (inbox / "1").write_bytes(make_mail(
            "v28@example.jp", "案件です", "本文です"))
        self.source = self.store.get_source(
            self.store.add_source(
                "mail", "sylpheed", str(self.root / "mail")))
        self.store.scan_source(self.source)
        self.case = self.store.list_cases()[0]
        self.case_id = int(self.case["id"])

    def tearDown(self):
        self.store.close()
        self.tmp.cleanup()

    def start_server(self):
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(
            ("127.0.0.1", 0), mcm.make_handler(app))
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        return app, server.server_address[1]

    def request(self, port, method, path, form=None):
        body = (urllib.parse.urlencode(form)
                if isinstance(form, (dict, list)) else form)
        headers = {}
        if body is not None:
            headers["Content-Type"] = \
                "application/x-www-form-urlencoded"
        conn = http.client.HTTPConnection(
            "127.0.0.1", port, timeout=10)
        try:
            conn.request(method, path, body=body,
                         headers=headers)
            response = conn.getresponse()
            return (response.status,
                    response.read().decode("utf-8", "replace"))
        finally:
            conn.close()

    def test_markdown_subset_and_safety(self):
        html = mcm.render_markdown(
            "# 見出し\n\n"
            "**太字** と *斜体* と ~~打ち消し~~ と `code`\n\n"
            "- 一つ目\n  - 入れ子\n- [x] 済み\n- [ ] 未済\n\n"
            "1. 番号\n2. 番号\n\n"
            "> 引用 **太字**\n\n"
            "```\n<script>alert(1)</script>\n```\n\n"
            "[リンク](https://example.jp) と "
            "https://example.jp/path。\n\n"
            "| 列A | 列B |\n|---|---:|\n| 1 | 2 |\n\n"
            "---\n\n"
            "<script>alert(2)</script> "
            "[危険](javascript:alert(3)) "
            "![代替](https://example.jp/x.png)")
        self.assertIn("<h1>見出し</h1>", html)
        self.assertIn("<strong>太字</strong> と", html)
        self.assertIn("<em>斜体</em>", html)
        self.assertIn("<del>打ち消し</del>", html)
        self.assertIn("<code>code</code>", html)
        self.assertIn("<li>一つ目<ul><li>入れ子</li></ul></li>",
                      html)
        self.assertIn("type='checkbox' disabled checked", html)
        self.assertIn("<ol><li>番号</li>", html)
        self.assertIn("<blockquote>", html)
        self.assertIn(
            "&lt;script&gt;alert(1)&lt;/script&gt;", html)
        self.assertNotIn("<script>", html)
        self.assertIn(
            "<a href='https://example.jp' "
            "rel='noopener noreferrer'>リンク</a>", html)
        self.assertIn(
            "href='https://example.jp/path'", html)
        self.assertIn("<th>列A</th>", html)
        self.assertIn("text-align:right", html)
        self.assertIn("<hr>", html)
        self.assertNotIn("javascript:", html)
        self.assertNotIn("<img", html)
        self.assertIn("代替", html)
        # Plain mode escapes and keeps line breaks as text.
        plain = mcm.memo_html("**太字**\n<script>", False)
        self.assertIn("memo-plain", plain)
        self.assertIn("**太字**", plain)
        self.assertNotIn("<strong>", plain)
        self.assertEqual(mcm.memo_html("  ", True), "")

    def test_markdown_common_html_tags_sanitized(self):
        html = mcm.render_markdown(
            "一行目<br />二行目 "
            "<kbd>Ctrl</kbd>+<kbd onclick='x()'>C</kbd>\n\n"
            "<details>\n<summary>開く</summary>\n\n"
            "**中身**\n\n</details>\n\n"
            "<details open><summary>題</summary>本文</details>\n\n"
            "<dl>\n<dt>用語</dt>\n<dd>説明 **太字**</dd>\n"
            "<dt>次</dt><dd>説明2</dd>\n</dl>\n\n"
            "<span style='color:red' onmouseover='x'>赤</span> "
            "<a href='javascript:alert(1)'>危険</a> "
            "<a href='&#106;avascript:alert(1)'>偽装</a> "
            "<a href='https://example.jp' target='_blank'>"
            "安全</a>\n\n"
            "<pre>\n<b>そのまま</b>\n</pre>\n\n"
            "<table><tr><th colspan='2' onclick='x'>見出し"
            "</th></tr><tr><td>1</td><td>2</td></tr></table>\n\n"
            "`<br>` と <input type='checkbox' checked> と "
            "<input type='text' value='x'>\n\n"
            "<img src='https://example.jp/x.png' onerror='x'> "
            "<iframe src='https://example.jp'></iframe>")
        self.assertIn("一行目<br>二行目", html)
        self.assertIn("<kbd>Ctrl</kbd>+<kbd>C</kbd>", html)
        self.assertIn("<details>\n<summary>開く</summary>", html)
        self.assertIn("<p><strong>中身</strong></p></details>",
                      html)
        self.assertIn(
            "<details open><summary>題</summary>本文</details>",
            html)
        self.assertIn("<dl>\n<dt>用語</dt>", html)
        self.assertIn("<dd>説明 <strong>太字</strong></dd>", html)
        self.assertIn("<dt>次</dt><dd>説明2</dd>", html)
        # Attributes other than the safe few never pass.
        self.assertIn("<span>赤</span>", html)
        self.assertNotIn("style=", html)
        self.assertNotIn("onclick", html)
        self.assertNotIn("onmouseover", html)
        self.assertNotIn("onerror='", html)
        self.assertNotIn("javascript:", html)
        self.assertIn("<a>危険</a>", html)
        self.assertIn("<a>偽装</a>", html)
        self.assertIn(
            "<a href='https://example.jp' "
            "rel='noopener noreferrer'>安全</a>", html)
        self.assertNotIn("target=", html)
        # Preformatted text and inline code stay literal.
        self.assertIn("<pre>&lt;b&gt;そのまま&lt;/b&gt;", html)
        self.assertIn("<code>&lt;br&gt;</code>", html)
        self.assertIn("<th colspan='2'>見出し</th>", html)
        self.assertIn(
            "<input type='checkbox' disabled checked>", html)
        # Tags outside the allowlist stay visible text, and
        # a URL inside one does not become a link.
        self.assertIn("&lt;input type=", html)
        self.assertIn("&lt;img src=", html)
        self.assertNotIn("<img", html)
        self.assertNotIn("<iframe", html)
        self.assertNotIn("href='https://example.jp/x.png'", html)

    def test_empty_memo_frames_collapse_side_by_side(self):
        work = self.store.create_tag_group("仕事")
        self.store.assign_tags_to_group(["請求"], work)
        self.store.set_tag_memo("見積", "見積のメモ")
        cards = mcm.tag_memo_cards_html(
            self.store, ["請求", "見積"], "csrf")
        # Empty group and tag memos are collapsed menus in
        # one row; the filled memo shows in full.
        self.assertIn("<div class='memo-cards'>", cards)
        self.assertEqual(
            cards.count(
                "<details class='card memo-card "
                "memo-empty-card'>"), 2)
        self.assertIn(
            "<summary><strong>グループ「仕事」のメモ</strong> ",
            cards)
        self.assertIn(
            "<summary><strong>タグ「請求」のメモ</strong> ",
            cards)
        self.assertIn(
            "<div class='card memo-card'>"
            "<strong>タグ「見積」のメモ</strong>", cards)
        self.assertIn("見積のメモ", cards)
        # Opening a collapsed menu widens it to the row.
        self.assertIn(
            ".memo-cards>details.memo-empty-card{flex:0 1 auto",
            mcm.CSS)
        self.assertIn(
            ".memo-cards>details.memo-empty-card[open]"
            "{flex:1 1 100%}", mcm.CSS)
        # The case page uses the same collapsed menus.
        self.store.update_case(
            self.case_id, "対応中", "中", "",
            "案件メモ", "請求, 見積")
        app, port = self.start_server()
        status, body = self.request(
            port, "GET", f"/case/{self.case_id}")
        self.assertEqual(status, 200)
        self.assertIn("<div class='memo-cards'>", body)
        self.assertEqual(
            body.count(
                "<details class='card memo-card "
                "memo-empty-card'>"), 2)
        self.assertIn(
            "<summary><span class='badge'>請求</span> ", body)
        self.assertIn("見積のメモ", body)

    def test_tag_memo_lifecycle_and_rename_merge(self):
        self.store.update_case(
            self.case_id, "対応中", "中", "", "案件メモ", "請求")
        self.assertTrue(self.store.set_tag_memo(
            "請求", "請求タグのメモ"))
        self.assertEqual(
            self.store.get_tag_memo("請求"), "請求タグのメモ")
        self.assertEqual(
            self.store.tag_memos(), {"請求": "請求タグのメモ"})
        # A memo-only tag stays known and listed.
        self.store.set_tag_memo("将来用", "あとで使う")
        self.assertIn("将来用", self.store.all_tags())
        self.assertIn(
            ("将来用", 0), self.store.tags_by_use())
        # Removing the tag from cases keeps the memo.
        self.store.bulk_update_tags(
            [self.case_id], ["請求"], remove=True)
        self.assertEqual(
            self.store.get_tag_memo("請求"), "請求タグのメモ")
        self.assertIn("請求", self.store.all_tags())
        # Annotation backup carries tag memos.
        payload = self.store.annotation_payload()
        self.assertEqual(
            {row["tag"]: row["memo"]
             for row in payload["tag_memos"]},
            {"請求": "請求タグのメモ",
             "将来用": "あとで使う"})
        # Rename moves the memo; merging concatenates both.
        self.store.set_tag_memo("経理", "経理のメモ")
        result = self.store.rename_tag("請求", "経理")
        self.assertTrue(result["merged"])
        self.assertTrue(result["memo"])
        self.assertEqual(
            self.store.get_tag_memo("経理"),
            "経理のメモ\n\n請求タグのメモ")
        self.assertEqual(self.store.get_tag_memo("請求"), "")
        result = self.store.rename_tag("将来用", "予約")
        self.assertFalse(result["merged"])
        self.assertEqual(
            self.store.get_tag_memo("予約"), "あとで使う")
        # Blank clears; the memo-only tag then disappears.
        self.assertFalse(self.store.set_tag_memo("予約", "  "))
        self.assertNotIn("予約", self.store.all_tags())
        for bad in ("", "a,b", "group:1"):
            with self.assertRaises(ValueError):
                self.store.set_tag_memo(bad, "メモ")

    def test_http_settings_popup_row_color_and_memos(self):
        self.store.update_case(
            self.case_id, "対応中", "中", "",
            "# 案件メモ\n\n**太字**", "請求, 見積")
        self.store.set_tag_memo(
            "請求", "## タグメモ\n\n- 項目")
        self.store.set_tag_memo("見積", "見積のメモ")
        work = self.store.create_tag_group("仕事")
        self.store.assign_tags_to_group(["請求"], work)
        app, port = self.start_server()
        status, body = self.request(port, "GET", "/")
        self.assertEqual(status, 200)
        # Display settings are split into headed sections
        # with horizontal rules between them.  There is no
        # memo display setting any more: each memo carries
        # its own Markdown switch.
        self.assertIn("settings-section", body)
        self.assertIn("hr class=\"settings-sep\"", body)
        self.assertIn("<h4>ステータスの背景色</h4>", body)
        self.assertNotIn("<h4>メモの表示</h4>", body)
        self.assertNotIn("/settings/memo-markdown", body)
        self.assertNotIn('name="memo_markdown"', body)
        # Whole row carries the status color class, and the
        # in-place status change rewrites it.
        self.assertIn("class='status-row-1'", body)
        self.assertIn("tr.status-row-1 td", mcm.CSS)
        self.assertIn(
            "row.className = 'status-row-'", body)
        # Popup shows and hides after half a second each.
        self.assertIn("tip-visible", body)
        self.assertIn("}, 500);", body)
        self.assertIn("scheduleShow", body)
        self.assertIn("scheduleHide", body)
        self.assertNotIn(
            ".snippet[data-tip]:hover::after", mcm.CSS)
        # The search form checks several tags and combines
        # them all/any, optionally negated.
        self.assertIn("tag-multi-picker", body)
        self.assertIn("全て付いている", body)
        self.assertIn("どれか付いている", body)
        self.assertIn("どれも付いていない", body)
        self.assertIn("全ては付いていない", body)
        # Filtering by several tags shows each tag memo
        # above the list, plain first with the Markdown
        # form hidden behind its switch.
        query = urllib.parse.urlencode(
            [("tag", "請求"), ("tag", "見積"),
             ("tag_mode", "has_and")])
        status, body = self.request(port, "GET", "/?" + query)
        self.assertEqual(status, 200)
        self.assertIn("タグ「請求」のメモ", body)
        self.assertIn("タグ「見積」のメモ", body)
        self.assertIn("## タグメモ", body)
        self.assertIn("<h2>タグメモ</h2>", body)
        self.assertIn("memo-markdown-toggle", body)
        self.assertIn(
            "<span class='memo-markdown-view' hidden>", body)
        self.assertIn("その全てに当てはまる案件を表示中", body)
        # Filtering by a group shows the memos of its tags.
        status, body = self.request(
            port, "GET", f"/?tag_group={work}")
        self.assertEqual(status, 200)
        self.assertIn("タグ「請求」のメモ", body)
        self.assertNotIn("タグ「見積」のメモ", body)
        # An absence filter shows no tag memo.
        query = urllib.parse.urlencode(
            [("tag", "請求"), ("tag_mode", "not_or")])
        status, body = self.request(port, "GET", "/?" + query)
        self.assertEqual(status, 200)
        self.assertNotIn("タグ「請求」のメモ", body)
        # Detailed search: OR combination and tag memos.
        query = urllib.parse.urlencode(
            [("run", "1"), ("tag", "請求"), ("tag", "見積"),
             ("tag_mode", "has_or")])
        status, body = self.request(
            port, "GET", "/search?" + query)
        self.assertEqual(status, 200)
        self.assertIn("タグ「請求」のメモ", body)
        self.assertIn("タグ「見積」のメモ", body)
        self.assertIn("tag-multi-picker", body)
        # Case page: editing is the plain textarea, the
        # Markdown form waits hidden behind the switch, and
        # the attached tags' memos show the same way.
        status, body = self.request(
            port, "GET", f"/case/{self.case_id}")
        self.assertEqual(status, 200)
        self.assertIn("タグごとのメモ", body)
        self.assertIn("## タグメモ", body)
        self.assertIn("見積のメモ", body)
        self.assertIn(
            "<textarea name='memo' rows='4' cols='80'>"
            "# 案件メモ", body)
        self.assertIn("<h1>案件メモ</h1>", body)
        self.assertIn(
            "<span class='memo-markdown-view' hidden>", body)
        self.assertIn("マークダウンで表示", body)
        self.assertNotIn("/settings/memo-markdown", body)
        # The switch renders the current, unsaved text
        # through the preview endpoint and stores nothing.
        status, body = self.request(
            port, "POST", "/memo/markdown-preview",
            form={"csrf": app.csrf,
                  "memo": "# 未保存\n\n**編集中**"})
        self.assertEqual(status, 200)
        self.assertIn("<h1>未保存</h1>", body)
        self.assertIn("<strong>編集中</strong>", body)
        self.assertIn(
            "# 案件メモ", self.store.get_case(
                self.case_id)["memo"])
        status, body = self.request(
            port, "POST", "/memo/markdown-preview",
            form={"csrf": app.csrf, "memo": "  "})
        self.assertEqual(status, 200)
        self.assertIn("メモは空です", body)
        status, _body = self.request(
            port, "POST", "/memo/markdown-preview",
            form={"csrf": "wrong", "memo": "# x"})
        self.assertEqual(status, 403)
        # Tags page edits tag memos in plain text with the
        # same switch, including the new-tag memo form.
        status, body = self.request(port, "GET", "/tags")
        self.assertEqual(status, 200)
        self.assertIn("タグ一覧とタグごとのメモ", body)
        self.assertIn("action='/tags/memo'", body)
        self.assertIn("## タグメモ", body)
        self.assertIn("<h2>タグメモ</h2>", body)
        self.assertIn("memo-markdown-toggle", body)
        self.assertNotIn("/settings/memo-markdown", body)
        status, _body = self.request(
            port, "POST", "/tags/memo",
            form={"csrf": app.csrf, "tag": "新規タグ",
                  "memo": "**新しい**メモ"})
        self.assertEqual(status, 303)
        self.assertEqual(
            self.store.get_tag_memo("新規タグ"), "**新しい**メモ")
        status, body = self.request(port, "GET", "/tags")
        self.assertIn("新規タグ", body)
        self.assertIn("**新しい**メモ", body)
        self.assertIn("<strong>新しい</strong>メモ", body)


    def test_memo_markdown_switch_is_remembered_per_memo(self):
        self.store.update_case(
            self.case_id, "対応中", "中", "",
            "# 案件メモ", "請求, 見積")
        self.store.set_tag_memo("請求", "## 請求メモ")
        self.store.set_tag_memo("見積", "見積メモ")
        # Defaults are plain; checking one memo does not
        # affect the others.
        self.assertEqual(
            int(self.store.get_case(
                self.case_id)["memo_markdown"]), 0)
        self.assertTrue(self.store.set_case_memo_markdown(
            self.case_id, True))
        self.assertTrue(self.store.set_tag_memo_markdown(
            "請求", True))
        self.assertEqual(
            self.store.tag_memo_markdown(),
            {"請求": True, "見積": False})
        # Saving memo text keeps the remembered state, and
        # clearing the text keeps a checked switch without
        # keeping the tag known by itself.
        self.store.set_tag_memo("請求", "## 書き換え")
        self.assertTrue(
            self.store.tag_memo_markdown()["請求"])
        self.assertFalse(self.store.set_tag_memo("請求", ""))
        self.assertTrue(
            self.store.tag_memo_markdown()["請求"])
        self.assertNotIn("請求", self.store.tag_memos())
        self.store.set_tag_memo("請求", "## 請求メモ")
        # Rename carries the state; merging keeps it when
        # either side was checked.
        self.store.rename_tag("請求", "経理")
        self.assertTrue(
            self.store.tag_memo_markdown()["経理"])
        self.store.set_tag_memo("見積", "見積メモ")
        self.store.rename_tag("見積", "経理")
        self.assertTrue(
            self.store.tag_memo_markdown()["経理"])
        self.assertIn("見積メモ",
                      self.store.get_tag_memo("経理"))
        # The annotation backup carries both states.
        payload = self.store.annotation_payload()
        case_row = [c for c in payload["cases"]
                    if c["memo"] == "# 案件メモ"][0]
        self.assertEqual(case_row["memo_markdown"], 1)
        tag_row = [t for t in payload["tag_memos"]
                   if t["tag"] == "経理"][0]
        self.assertEqual(tag_row["markdown"], 1)
        # Over HTTP: the state endpoint stores the switch,
        # and pages reopen in the remembered display.
        app, port = self.start_server()
        status, _body = self.request(
            port, "POST", "/memo/markdown-state",
            form={"csrf": app.csrf, "kind": "tag",
                  "key": "経理", "checked": "0"})
        self.assertEqual(status, 200)
        self.assertFalse(
            self.store.tag_memo_markdown()["経理"])
        status, _body = self.request(
            port, "POST", "/memo/markdown-state",
            form={"csrf": "wrong", "kind": "case",
                  "key": str(self.case_id), "checked": "0"})
        self.assertEqual(status, 403)
        status, _body = self.request(
            port, "POST", "/memo/markdown-state",
            form={"csrf": app.csrf, "kind": "case",
                  "key": "999999", "checked": "1"})
        self.assertEqual(status, 404)
        status, body = self.request(
            port, "GET", f"/case/{self.case_id}")
        self.assertEqual(status, 200)
        # Case memo opens as Markdown: switch checked,
        # plain editing form hidden, rendered form shown.
        self.assertIn(
            "class='memo-markdown-toggle' checked>", body)
        self.assertIn(
            "<span class='memo-plain-view' hidden>", body)
        self.assertIn(
            "<span class='memo-markdown-view'>"
            "<div class='memo-rendered'>"
            "<h1>案件メモ</h1>", body)
        self.assertIn("data-memo-kind='case'", body)
        self.assertIn("data-memo-kind='tag'", body)
        # The new-tag memo form carries its switch with
        # the save, since the tag is not known beforehand.
        status, _body = self.request(
            port, "POST", "/tags/memo",
            form={"csrf": app.csrf, "tag": "新規",
                  "memo": "**新規**メモ",
                  "memo_markdown_present": "1",
                  "memo_markdown": "1"})
        self.assertEqual(status, 303)
        self.assertTrue(
            self.store.tag_memo_markdown()["新規"])
        status, body = self.request(port, "GET", "/tags")
        self.assertEqual(status, 200)
        self.assertIn(
            "class='memo-markdown-toggle' checked>", body)
        self.assertIn("name='memo_markdown'", body)

    def test_empty_tag_memo_shows_and_edits_everywhere(self):
        # Both tags start with no memo text; one remembers
        # a checked Markdown switch on its empty memo.
        self.store.update_case(
            self.case_id, "対応中", "中", "",
            "案件メモ", "請求, 見積")
        self.store.set_tag_memo_markdown("請求", True)
        work = self.store.create_tag_group("仕事")
        self.store.assign_tags_to_group(["見積"], work)
        app, port = self.start_server()
        # Top filter: the empty memo still gets its editor,
        # opening in the remembered Markdown display.
        query = urllib.parse.urlencode(
            [("tag", "請求"), ("tag_mode", "has_and")])
        status, body = self.request(port, "GET", "/?" + query)
        self.assertEqual(status, 200)
        self.assertIn("タグ「請求」のメモ", body)
        self.assertIn(
            "class='tag-memo-editor' data-tag=\"請求\"", body)
        self.assertIn("name='tag_memo_text'", body)
        self.assertIn("tag-memo-save", body)
        self.assertIn("メモは空です", body)
        self.assertIn(
            "class='memo-markdown-toggle' checked>", body)
        self.assertNotIn("編集は<a href='/tags'>", body)
        self.assertIn("'/tags/memo'", body)
        # Group filter and detailed search show the empty
        # editor too; an absence filter still shows none.
        status, body = self.request(
            port, "GET", f"/?tag_group={work}")
        self.assertEqual(status, 200)
        self.assertIn("タグ「見積」のメモ", body)
        self.assertIn(
            "class='tag-memo-editor' data-tag=\"見積\"", body)
        query = urllib.parse.urlencode(
            [("run", "1"), ("tag", "見積"),
             ("tag_mode", "has_or")])
        status, body = self.request(
            port, "GET", "/search?" + query)
        self.assertEqual(status, 200)
        self.assertIn("タグ「見積」のメモ", body)
        self.assertIn("name='tag_memo_text'", body)
        query = urllib.parse.urlencode(
            [("tag", "見積"), ("tag_mode", "not_or")])
        status, body = self.request(port, "GET", "/?" + query)
        self.assertNotIn("タグ「見積」のメモ", body)
        # Case page: every attached tag gets an editor,
        # empty or not, beside the case memo field.
        status, body = self.request(
            port, "GET", f"/case/{self.case_id}")
        self.assertEqual(status, 200)
        self.assertIn("タグごとのメモ", body)
        self.assertEqual(body.count("class='tag-memo-editor'"), 2)
        self.assertIn(
            "<textarea name='memo' rows='4' cols='80'>"
            "案件メモ</textarea>", body)
        self.assertNotIn("編集は<a href='/tags'>", body)
        # In-place save answers without a redirect, stores
        # the text, and keeps the remembered switch.
        status, body = self.request(
            port, "POST", "/tags/memo",
            form={"csrf": app.csrf, "tag": "請求",
                  "memo": "## 請求の注意", "ajax": "1"})
        self.assertEqual(status, 200)
        self.assertIn("メモを保存しました", body)
        self.assertEqual(
            self.store.get_tag_memo("請求"), "## 請求の注意")
        self.assertTrue(
            self.store.tag_memo_markdown()["請求"])
        query = urllib.parse.urlencode(
            [("tag", "請求"), ("tag_mode", "has_and")])
        status, body = self.request(port, "GET", "/?" + query)
        self.assertIn("## 請求の注意", body)
        self.assertIn("<h2>請求の注意</h2>", body)
        # Clearing in place keeps the switch; bad input and
        # a wrong token are refused without storing.
        status, body = self.request(
            port, "POST", "/tags/memo",
            form={"csrf": app.csrf, "tag": "請求",
                  "memo": "", "ajax": "1"})
        self.assertEqual(status, 200)
        self.assertIn("メモを消しました", body)
        self.assertEqual(self.store.get_tag_memo("請求"), "")
        self.assertTrue(
            self.store.tag_memo_markdown()["請求"])
        status, _body = self.request(
            port, "POST", "/tags/memo",
            form={"csrf": app.csrf, "tag": "a,b",
                  "memo": "x", "ajax": "1"})
        self.assertEqual(status, 400)
        status, _body = self.request(
            port, "POST", "/tags/memo",
            form={"csrf": "wrong", "tag": "見積",
                  "memo": "x", "ajax": "1"})
        self.assertEqual(status, 403)
        self.assertEqual(self.store.get_tag_memo("見積"), "")

    def test_tag_group_memo_shows_for_descendant_tags(self):
        parent = self.store.create_tag_group("仕事")
        child = self.store.create_tag_group("経理", parent)
        other = self.store.create_tag_group("私用")
        self.store.assign_tags_to_group(["請求"], child)
        self.store.assign_tags_to_group(["会議"], parent)
        self.store.assign_tags_to_group(["旅行"], other)
        self.store.update_case(
            self.case_id, "対応中", "中", "", "案件メモ", "請求")
        # Empty group memos still save a remembered switch,
        # and saving text keeps it.
        self.assertTrue(self.store.set_tag_group_memo_markdown(
            child, True))
        self.assertEqual(self.store.tag_group_memos(), {})
        self.assertTrue(self.store.set_tag_group_memo(
            parent, "## 仕事の注意"))
        self.assertTrue(self.store.set_tag_group_memo(
            child, "経理の注意"))
        self.assertTrue(
            self.store.tag_group_memo_markdown()[child])
        self.assertEqual(
            self.store.get_tag_group_memo(parent), "## 仕事の注意")
        with self.assertRaises(ValueError):
            self.store.set_tag_group_memo(999999, "メモ")
        self.assertFalse(
            self.store.set_tag_group_memo_markdown(999999, True))
        # Annotation backup carries group memos and switches.
        payload = self.store.annotation_payload()
        self.assertEqual(
            {row["group_id"]: row["memo"]
             for row in payload["tag_group_memos"]},
            {parent: "## 仕事の注意", child: "経理の注意"})
        self.assertEqual(
            {row["group_id"]: row["markdown"]
             for row in payload["tag_group_memos"]}[child], 1)
        # Renaming and reparenting keep the memo with the
        # group; moving a tag changes which group memos
        # apply to it without copying any memo.
        self.store.update_tag_group(child, "会計", parent)
        self.assertEqual(
            self.store.get_tag_group_memo(child), "経理の注意")
        cards = mcm.tag_memo_cards_html(
            self.store, ["請求"], "csrf")
        self.assertIn("グループ「仕事」のメモ", cards)
        self.assertIn("グループ「仕事 / 会計」のメモ", cards)
        self.assertIn("タグ「請求」のメモ", cards)
        self.assertIn("## 仕事の注意", cards)
        self.assertIn("経理の注意", cards)
        self.assertIn("data-memo-kind='tag_group'", cards)
        self.store.assign_tags_to_group(["請求"], other)
        cards = mcm.tag_memo_cards_html(
            self.store, ["請求"], "csrf")
        self.assertIn("グループ「私用」のメモ", cards)
        self.assertNotIn("グループ「仕事」のメモ", cards)
        self.assertEqual(
            self.store.get_tag_group_memo(child), "経理の注意")
        self.store.assign_tags_to_group(["請求"], child)
        app, port = self.start_server()
        # Filtering by a descendant tag shows every ancestor
        # group memo above the list, empty tag memo too.
        query = urllib.parse.urlencode(
            [("tag", "請求"), ("tag_mode", "has_and")])
        status, body = self.request(port, "GET", "/?" + query)
        self.assertEqual(status, 200)
        self.assertIn("グループ「仕事」のメモ", body)
        self.assertIn("グループ「仕事 / 会計」のメモ", body)
        self.assertIn("タグ「請求」のメモ", body)
        self.assertIn("tag-group-memo-editor", body)
        self.assertIn("name='tag_group_memo_text'", body)
        self.assertIn("'/tags/groups/memo'", body)
        # Group filter shows the group, its descendants and
        # their tags; an empty descendant group memo still
        # gets its editor.  Absence filters show none.
        status, body = self.request(
            port, "GET", f"/?tag_group={parent}")
        self.assertEqual(status, 200)
        self.assertIn("グループ「仕事」のメモ", body)
        self.assertIn("グループ「仕事 / 会計」のメモ", body)
        self.assertIn("タグ「請求」のメモ", body)
        self.assertIn("タグ「会議」のメモ", body)
        self.assertNotIn("グループ「私用」のメモ", body)
        query = urllib.parse.urlencode(
            [("tag", "請求"), ("tag_mode", "not_or")])
        status, body = self.request(port, "GET", "/?" + query)
        self.assertNotIn("グループ「仕事」のメモ", body)
        # Detailed search by a descendant tag, and the case
        # page for a case carrying it, show the same memos.
        query = urllib.parse.urlencode(
            [("run", "1"), ("tag", "請求"),
             ("tag_mode", "has_or")])
        status, body = self.request(
            port, "GET", "/search?" + query)
        self.assertEqual(status, 200)
        self.assertIn("グループ「仕事 / 会計」のメモ", body)
        status, body = self.request(
            port, "GET", f"/case/{self.case_id}")
        self.assertEqual(status, 200)
        self.assertIn("グループごとのメモ", body)
        self.assertEqual(
            body.count("class='tag-group-memo-editor'"), 2)
        self.assertIn("## 仕事の注意", body)
        # Tags page: the group list and the tag row both
        # carry the group memo editor, empty ones included.
        status, body = self.request(port, "GET", "/tags")
        self.assertEqual(status, 200)
        self.assertIn("グループごとのメモ", body)
        self.assertIn("## 仕事の注意", body)
        self.assertIn("経理の注意", body)
        self.assertIn("メモを書く", body)
        # In-place save and the remembered switch work over
        # HTTP; bad group and wrong token are refused.
        status, body = self.request(
            port, "POST", "/tags/groups/memo",
            form={"csrf": app.csrf, "group_id": str(other),
                  "memo": "**私用**メモ", "ajax": "1"})
        self.assertEqual(status, 200)
        self.assertIn("メモを保存しました", body)
        self.assertEqual(
            self.store.get_tag_group_memo(other), "**私用**メモ")
        status, _body = self.request(
            port, "POST", "/memo/markdown-state",
            form={"csrf": app.csrf, "kind": "tag_group",
                  "key": str(other), "checked": "1"})
        self.assertEqual(status, 200)
        self.assertTrue(
            self.store.tag_group_memo_markdown()[other])
        status, _body = self.request(
            port, "POST", "/tags/groups/memo",
            form={"csrf": app.csrf, "group_id": "999999",
                  "memo": "x", "ajax": "1"})
        self.assertEqual(status, 400)
        status, _body = self.request(
            port, "POST", "/tags/groups/memo",
            form={"csrf": "wrong", "group_id": str(other),
                  "memo": "x", "ajax": "1"})
        self.assertEqual(status, 403)
        self.assertEqual(
            self.store.get_tag_group_memo(other), "**私用**メモ")
        # Clearing keeps a checked switch; deleting a group
        # deletes only its own memo, descendant memos and
        # tags stay.
        self.assertFalse(
            self.store.set_tag_group_memo(other, ""))
        self.assertTrue(
            self.store.tag_group_memo_markdown()[other])
        self.assertTrue(self.store.delete_tag_group(parent))
        self.assertEqual(self.store.get_tag_group_memo(parent), "")
        self.assertEqual(
            self.store.get_tag_group_memo(child), "経理の注意")
        self.assertIn("請求", self.store.all_tags())
        self.assertEqual(
            self.store.tag_group_members().get("請求"), child)
        self.assertNotIn("会議", self.store.tag_group_members())


    def test_tag_group_memo_table_added_to_older_database(self):
        # A database from before group memos gains the
        # table on open and records the raised schema
        # version, so older releases refuse it afterwards.
        self.store.conn.execute("DROP TABLE tag_group_memos")
        self.store.conn.execute("PRAGMA user_version = 4")
        self.store.conn.commit()
        self.store.close()
        self.store = mcm.Store(self.root / "data")
        tables = {row[0] for row in self.store.conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'table'")}
        self.assertIn("tag_group_memos", tables)
        version = self.store.conn.execute(
            "PRAGMA user_version").fetchone()[0]
        self.assertEqual(version, mcm.SCHEMA_VERSION)
        group = self.store.create_tag_group("仕事")
        self.assertTrue(
            self.store.set_tag_group_memo(group, "メモ"))
        self.assertEqual(
            self.store.get_tag_group_memo(group), "メモ")


class V0932Test(unittest.TestCase):
    """Case labels, filtered-first search, folding cards,
    direct status colors, hover delay, scrollbars,
    one-time completion notes, save-all-attachments."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")
        inbox = self.root / "mail" / "inbox"
        inbox.mkdir(parents=True)
        self.inbox = inbox
        (inbox / "1").write_bytes(make_mail(
            "v32a@example.jp", "請求書の件", "共通の本文です",
            date="Wed, 10 Dec 2025 10:00:00 +0900"))
        (inbox / "2").write_bytes(make_mail(
            "v32b@example.jp", "別の請求書", "共通の本文です",
            date="Thu, 11 Dec 2025 10:00:00 +0900"))
        self.source = self.store.get_source(
            self.store.add_source(
                "mail", "sylpheed", str(self.root / "mail")))
        self.store.scan_source(self.source)
        self.cases = {c["title"]: c
                      for c in self.store.list_cases()}

    def tearDown(self):
        self.store.close()
        self.tmp.cleanup()

    def start_server(self):
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(
            ("127.0.0.1", 0), mcm.make_handler(app))
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        return app, server.server_address[1]

    def request(self, port, method, path, form=None):
        body = (urllib.parse.urlencode(form)
                if isinstance(form, (dict, list)) else form)
        headers = {}
        if body is not None:
            headers["Content-Type"] = \
                "application/x-www-form-urlencoded"
        conn = http.client.HTTPConnection(
            "127.0.0.1", port, timeout=10)
        try:
            conn.request(method, path, body=body,
                         headers=headers)
            response = conn.getresponse()
            return (response.status,
                    response.read().decode("utf-8", "replace"))
        finally:
            conn.close()

    def test_case_label_lifecycle(self):
        case_id = int(self.cases["請求書の件"]["id"])
        other_id = int(self.cases["別の請求書"]["id"])
        self.store.update_case(
            case_id, "対応中", "中", "", "メモ", "仕事",
            label="  要確認\n至急  ")
        # One line, whitespace folded.
        self.assertEqual(
            self.store.get_case(case_id)["label"],
            "要確認 至急")
        # List rows carry it; the memo stays separate.
        row = [c for c in self.store.list_cases()
               if int(c["id"]) == case_id][0]
        self.assertEqual(row["label"], "要確認 至急")
        self.assertEqual(row["memo"], "メモ")
        # Annotation backup includes it.
        payload = self.store.annotation_payload()
        labels = {c["title"]: c.get("label")
                  for c in payload["cases"]}
        self.assertEqual(labels["請求書の件"], "要確認 至急")
        # A save without a label keeps the stored one.
        self.store.update_case(
            case_id, "保留", "中", "", "メモ", "仕事")
        self.assertEqual(
            self.store.get_case(case_id)["label"],
            "要確認 至急")
        # Too long is refused with nothing saved.
        with self.assertRaises(ValueError):
            self.store.update_case(
                case_id, "保留", "中", "", "メモ", "仕事",
                label="あ" * 101)
        self.assertEqual(
            self.store.get_case(case_id)["label"],
            "要確認 至急")
        # Merge lines distinct labels up; split copies it.
        self.store.update_case(
            other_id, "未対応", "中", "", "", "",
            label="先方待ち")
        merged = self.store.merge_cases([case_id, other_id])
        self.assertEqual(
            self.store.get_case(merged)["label"],
            "要確認 至急 / 先方待ち")

    def test_case_label_split_copies_and_migration(self):
        # Two unthreaded mails in one case via merge, then
        # split copies the label to the new case.
        case_id = int(self.cases["請求書の件"]["id"])
        other_id = int(self.cases["別の請求書"]["id"])
        self.store.update_case(
            case_id, "対応中", "中", "", "", "", label="重要")
        merged = self.store.merge_cases([case_id, other_id])
        self.store.split_case(merged)
        labels = sorted(
            c["label"] for c in self.store.list_cases())
        self.assertEqual(labels, ["重要", "重要"])
        # An older database gains the column on open.
        self.store.conn.execute(
            "ALTER TABLE cases DROP COLUMN label")
        self.store.conn.execute("PRAGMA user_version = 5")
        self.store.conn.commit()
        self.store.close()
        self.store = mcm.Store(self.root / "data")
        self.assertEqual(
            self.store.conn.execute(
                "PRAGMA user_version").fetchone()[0],
            mcm.SCHEMA_VERSION)
        self.assertEqual(
            self.store.list_cases()[0]["label"], "")

    def test_label_shown_framed_and_edited_on_case_page(self):
        case_id = int(self.cases["請求書の件"]["id"])
        self.store.update_case(
            case_id, "対応中", "中", "", "", "仕事",
            label="要確認")
        app, port = self.start_server()
        _status, body = self.request(port, "GET", "/")
        self.assertIn(
            "<span class='case-label'>要確認</span>", body)
        self.assertIn(".case-label", body)
        _status, body = self.request(
            port, "GET", f"/case/{case_id}")
        self.assertIn("name=\"label\"", body)
        self.assertIn("value=\"要確認\"", body)
        self.assertIn("すべての添付ファイルを保存", body)
        # Saving from the case page stores the label.
        _status, body = self.request(
            port, "GET", f"/case/{case_id}")
        token = re.search(
            r'name="expected_token" value="([^"]*)"', body)
        form = {"csrf": app.csrf, "status": "対応中",
                "priority": "中", "due_date": "", "memo": "",
                "label": "差し替え", "tags_new": ""}
        if token:
            form["expected_token"] = token.group(1)
        status, _body = self.request(
            port, "POST", f"/case/{case_id}/update", form=form)
        self.assertEqual(status, 303)
        self.assertEqual(
            self.store.get_case(case_id)["label"], "差し替え")
        # Advanced search results show it framed too.
        rows = self.store.search_cases({"subject": "請求書"})
        self.assertTrue(any(
            r.get("label") == "差し替え" for r in rows))

    def test_filtered_first_search_same_results(self):
        case_id = int(self.cases["請求書の件"]["id"])
        other_id = int(self.cases["別の請求書"]["id"])
        self.store.update_case(
            case_id, "保留", "中", "", "", "希少")
        self.store.update_case(
            other_id, "完了", "中", "", "", "")
        # Top search: common term, narrow status/tag.
        self.assertEqual(
            [int(c["id"]) for c in self.store.list_cases(
                query="請求書", status="保留")], [case_id])
        self.assertEqual(
            [int(c["id"]) for c in self.store.list_cases(
                query="請求書", tag="希少")], [case_id])
        self.assertEqual(
            self.store.list_cases(
                query="請求書", status="対応中"), [])
        # Advanced: folder, exclude, OR, 2-char, date,
        # tag, status combinations keep their meaning.
        meta = {}
        rows = self.store.search_cases(
            {"folder": "inbox", "status": "保留"}, meta=meta)
        self.assertEqual([r["id"] for r in rows], [case_id])
        self.assertTrue(meta.get("direct_filtered"))
        rows = self.store.search_cases(
            {"subject": "請求書", "subject_match": "exclude",
             "status": "保留"})
        self.assertEqual(rows, [])
        rows = self.store.search_cases(
            {"subject": "請求", "tag": "希少"})
        self.assertEqual([r["id"] for r in rows], [case_id])
        rows = self.store.search_cases(
            {"subject": "請求書", "body": "共通",
             "joiner": "OR", "status": "完了"})
        self.assertEqual([r["id"] for r in rows], [other_id])
        rows = self.store.search_cases(
            {"date_from": "2025-12-10",
             "date_to": "2025-12-10"})
        self.assertEqual([r["id"] for r in rows], [case_id])
        rows = self.store.search_cases(
            {"subject": "請求書",
             "date_from": "2025-12-11",
             "date_to": "2025-12-11"})
        self.assertEqual([r["id"] for r in rows], [other_id])
        # Light form, as condition bulk operations use.
        rows = self.store.search_cases(
            {"folder": "inbox", "status": "保留"}, light=True)
        self.assertEqual([r["id"] for r in rows], [case_id])
        # Folder that matches nothing, and negated folder.
        self.assertEqual(self.store.search_cases(
            {"folder": "存在しない", "status": "保留"}), [])
        rows = self.store.search_cases(
            {"folder": "存在しない",
             "folder_match": "exclude", "status": "保留"})
        self.assertEqual([r["id"] for r in rows], [case_id])

    def test_folding_cards_and_checked_ops(self):
        _app, port = self.start_server()
        _status, body = self.request(port, "GET", "/")
        self.assertIn('class="fold-cards"', body)
        self.assertIn('class="card fold-card"', body)
        self.assertIn('class="card checked-ops"', body)
        self.assertIn("チェックした案件への操作", body)
        self.assertIn(".fold-cards>details.fold-card[open]",
                      body)
        # Horizontal scrollbar is always offered on the
        # table wrapper, and the cases table keeps a
        # minimum width so a narrow window scrolls.
        self.assertIn("overflow-x:scroll", body)
        self.assertIn("table.cases{min-width:960px}", body)
        # Tag hover open/close wait half a second.
        self.assertIn("}, 500);", body)
        self.assertNotIn("}, 180);", body)
        self.assertNotIn("}, 250);", body)

    def test_status_color_direct_input(self):
        self.assertEqual(mcm.valid_status_color("teal"),
                         "#008080")
        self.assertEqual(mcm.valid_status_color("#abc"),
                         "#aabbcc")
        self.assertEqual(
            mcm.valid_status_color("rgb(1, 2, 3)"), "#010203")
        self.assertIsNone(mcm.valid_status_color("rgb(999,0,0)"))
        self.assertIsNone(mcm.valid_status_color("red;evil"))
        app, port = self.start_server()
        _status, body = self.request(port, "GET", "/")
        self.assertIn("name='status_color_text_1'", body)
        form = {"csrf": app.csrf}
        for index in range(len(mcm.STATUSES)):
            form[f"status_color_{index}"] = "#aabbcc"
            form[f"status_color_text_{index}"] = ""
        form["status_color_text_1"] = "teal"
        form["status_color_text_3"] = "#123"
        status, _body = self.request(
            port, "POST", "/settings/status-colors", form=form)
        self.assertEqual(status, 303)
        _status, body = self.request(port, "GET", "/")
        self.assertIn("--status-1-bg:#008080", body)
        self.assertIn("--status-3-bg:#112233", body)
        # A bad direct value is refused, nothing saved.
        form["status_color_text_1"] = "not-a-color"
        self.request(
            port, "POST", "/settings/status-colors", form=form)
        _status, body = self.request(port, "GET", "/")
        self.assertIn("--status-1-bg:#008080", body)

    def test_completion_notes_shown_once(self):
        app, port = self.start_server()
        app.bulk_state["message"] = "タグ一括変更が終わりました"
        app.scan_state["message"] = "スキャン完了"
        _status, body = self.request(port, "GET", "/")
        self.assertIn("タグ一括変更が終わりました", body)
        self.assertIn("スキャン完了", body)
        _status, body = self.request(port, "GET", "/")
        self.assertNotIn("タグ一括変更が終わりました", body)
        self.assertNotIn("スキャン完了", body)
        _status, body = self.request(port, "GET", "/sources")
        self.assertNotIn("スキャン完了", body)
        # A running operation keeps its progress note.
        app.scan_state["running"] = True
        app.scan_state["message"] = "スキャン中"
        _status, body = self.request(port, "GET", "/")
        self.assertIn("スキャン中", body)
        _status, body = self.request(port, "GET", "/")
        self.assertIn("スキャン中", body)
        app.scan_state["running"] = False
        # The msg parameter is stripped from the address
        # bar and does not ride along on pager links.
        _status, body = self.request(
            port, "GET", "/?msg=" + urllib.parse.quote("済み"))
        self.assertIn("url.searchParams.delete('msg')", body)

    def _attachment_mail(self, message_id, subject, files,
                         references=None):
        boundary = "B32"
        lines = [
            "From: Sender <sender@example.jp>",
            "To: me@example.jp",
            f"Subject: {subject}",
            "Date: Wed, 10 Dec 2025 10:00:00 +0900",
            f"Message-ID: <{message_id}>",
        ]
        if references:
            lines.append(
                "References: "
                + " ".join(f"<{r}>" for r in references))
            lines.append(f"In-Reply-To: <{references[-1]}>")
        lines += [
            f'Content-Type: multipart/mixed; boundary="{boundary}"',
            "",
            f"--{boundary}",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "本文です",
        ]
        for name, data in files:
            encoded = urllib.parse.quote(name)
            lines += [
                f"--{boundary}",
                "Content-Type: application/octet-stream; "
                f"name*=UTF-8''{encoded}",
                "Content-Transfer-Encoding: base64",
                "Content-Disposition: attachment; "
                f"filename*=UTF-8''{encoded}",
                "",
                base64.b64encode(data).decode(),
            ]
        lines += [f"--{boundary}--", ""]
        return ("\r\n".join(lines)).encode("utf-8")

    def test_save_all_attachments(self):
        (self.inbox / "3").write_bytes(self._attachment_mail(
            "v32c@example.jp", "添付の件",
            [("資料.txt", "一つ目".encode()),
             ("../evil.txt", b"evil")]))
        (self.inbox / "4").write_bytes(self._attachment_mail(
            "v32d@example.jp", "Re: 添付の件",
            [("資料.txt", "二つ目".encode())],
            references=["v32c@example.jp"]))
        self.store.scan_source(
            self.store.get_source(self.source.id))
        case = [c for c in self.store.list_cases()
                if c["title"] == "添付の件"][0]
        case_id = int(case["id"])
        self.assertEqual(
            self.store.case_attachment_count(case_id), 3)
        dest = self.root / "saved" / "sub"
        dest.mkdir(parents=True)
        (dest / "資料.txt").write_text(
            "既存", encoding="utf-8")
        result = self.store.save_case_attachments(
            case_id, str(dest))
        self.assertEqual(result["total"], 3)
        self.assertEqual(result["skipped"], [])
        # Existing file untouched, same names numbered,
        # a path in the name cannot escape the directory.
        self.assertEqual(
            (dest / "資料.txt").read_text(encoding="utf-8"),
            "既存")
        self.assertTrue((dest / "資料 (1).txt").exists())
        self.assertTrue((dest / "資料 (2).txt").exists())
        self.assertTrue((dest / "evil.txt").exists())
        self.assertFalse((self.root / "saved" / "evil.txt")
                         .exists())
        bodies = {
            (dest / name).read_bytes()
            for name in ("資料 (1).txt", "資料 (2).txt")}
        self.assertEqual(
            bodies, {"一つ目".encode(), "二つ目".encode()})
        # A missing directory is created; a file as the
        # destination and an empty destination are refused.
        fresh = self.root / "fresh" / "deep"
        result = self.store.save_case_attachments(
            case_id, str(fresh))
        self.assertEqual(len(result["saved"]), 3)
        with self.assertRaises(ValueError):
            self.store.save_case_attachments(
                case_id, str(dest / "資料.txt"))
        with self.assertRaises(ValueError):
            self.store.save_case_attachments(case_id, "  ")
        # Original gone: skipped and reported, rest saved.
        (self.inbox / "3").unlink()
        self.store.scan_source(
            self.store.get_source(self.source.id))
        dest2 = self.root / "saved2"
        result = self.store.save_case_attachments(
            case_id, str(dest2))
        self.assertEqual(len(result["saved"]), 1)
        self.assertEqual(len(result["skipped"]), 2)
        # Through the case page form, and the directory is
        # remembered for the next time.
        app, port = self.start_server()
        dest3 = self.root / "saved3"
        status, _body = self.request(
            port, "POST", f"/case/{case_id}/save-attachments",
            form={"csrf": app.csrf, "directory": str(dest3)})
        self.assertEqual(status, 303)
        self.assertTrue((dest3 / "資料.txt").exists())
        # The remembered directory is where the dialog
        # opens next time; it is not shown on the page.
        self.assertEqual(
            self.store.get_setting("attachment_save_dir", ""),
            str(dest3))
        _status, body = self.request(
            port, "GET", f"/case/{case_id}")
        self.assertNotIn(str(dest3), body)

    def test_sanitize_attachment_filename(self):
        self.assertEqual(
            mcm.sanitize_attachment_filename(
                "..\\..\\evil.txt", "attachment-1"), "evil.txt")
        self.assertEqual(
            mcm.sanitize_attachment_filename(
                "CON.txt", "attachment-1"), "_CON.txt")
        self.assertEqual(
            mcm.sanitize_attachment_filename(
                "bad:name?.txt", "attachment-1"),
            "bad_name_.txt")
        self.assertEqual(
            mcm.sanitize_attachment_filename(
                "...", "attachment-1"), "attachment-1")


class V0933Test(unittest.TestCase):
    """Folder dialog for attachment saving, per-mail button.

    The dialog itself is the OS one on the PC running the
    app, so the tests stand in for it by replacing
    choose_directory_dialog; what is checked here is the
    flow around it: choice saves, cancel saves nothing,
    a dialog that cannot open is reported, and the
    per-mail button saves only that mail's attachments.
    """

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")
        inbox = self.root / "mail" / "inbox"
        inbox.mkdir(parents=True)
        self.inbox = inbox
        (inbox / "1").write_bytes(self._attachment_mail(
            "v33a@example.jp", "添付の件",
            [("一通目.txt", "一つ目".encode())]))
        (inbox / "2").write_bytes(self._attachment_mail(
            "v33b@example.jp", "Re: 添付の件",
            [("二通目.txt", "二つ目".encode()),
             ("二通目の二つ目.txt", "三つ目".encode())],
            references=["v33a@example.jp"]))
        source = self.store.get_source(
            self.store.add_source(
                "mail", "sylpheed", str(self.root / "mail")))
        self.store.scan_source(source)
        case = [c for c in self.store.list_cases()
                if c["title"] == "添付の件"][0]
        self.case_id = int(case["id"])
        self.messages = self.store.case_messages(self.case_id)
        self.assertEqual(len(self.messages), 2)
        self.dialog_calls = []
        self.original_dialog = mcm.choose_directory_dialog
        self.addCleanup(
            setattr, mcm, "choose_directory_dialog",
            self.original_dialog)

    def tearDown(self):
        self.store.close()
        self.tmp.cleanup()

    def _attachment_mail(self, message_id, subject, files,
                         references=None):
        boundary = "B33"
        lines = [
            "From: Sender <sender@example.jp>",
            "To: me@example.jp",
            f"Subject: {subject}",
            "Date: Wed, 10 Dec 2025 10:00:00 +0900",
            f"Message-ID: <{message_id}>",
        ]
        if references:
            lines.append(
                "References: "
                + " ".join(f"<{r}>" for r in references))
            lines.append(f"In-Reply-To: <{references[-1]}>")
        lines += [
            f'Content-Type: multipart/mixed; boundary="{boundary}"',
            "",
            f"--{boundary}",
            "Content-Type: text/plain; charset=utf-8",
            "",
            "本文です",
        ]
        for name, data in files:
            encoded = urllib.parse.quote(name)
            lines += [
                f"--{boundary}",
                "Content-Type: application/octet-stream; "
                f"name*=UTF-8''{encoded}",
                "Content-Transfer-Encoding: base64",
                "Content-Disposition: attachment; "
                f"filename*=UTF-8''{encoded}",
                "",
                base64.b64encode(data).decode(),
            ]
        lines += [f"--{boundary}--", ""]
        return ("\r\n".join(lines)).encode("utf-8")

    def start_server(self):
        app = mcm.App(self.store)
        server = ThreadingHTTPServer(
            ("127.0.0.1", 0), mcm.make_handler(app))
        threading.Thread(target=server.serve_forever,
                         daemon=True).start()
        self.addCleanup(server.shutdown)
        self.addCleanup(server.server_close)
        return app, server.server_address[1]

    def request(self, port, method, path, form=None):
        body = (urllib.parse.urlencode(form)
                if isinstance(form, (dict, list)) else form)
        headers = {}
        if body is not None:
            headers["Content-Type"] = \
                "application/x-www-form-urlencoded"
        conn = http.client.HTTPConnection(
            "127.0.0.1", port, timeout=10)
        try:
            conn.request(method, path, body=body,
                         headers=headers)
            response = conn.getresponse()
            return (response.status,
                    response.read().decode("utf-8", "replace"),
                    response.getheader("Location") or "")
        finally:
            conn.close()

    def fake_dialog(self, answer):
        def choose(initial_dir=""):
            self.dialog_calls.append(initial_dir)
            if isinstance(answer, Exception):
                raise answer
            return answer
        mcm.choose_directory_dialog = choose

    def test_dialog_choice_saves_case_attachments(self):
        previous = self.root / "previous"
        previous.mkdir()
        self.store.set_setting(
            "attachment_save_dir", str(previous))
        dest = self.root / "chosen"
        self.fake_dialog(str(dest))
        app, port = self.start_server()
        # The case page offers the dialog button for the
        # whole case and one per mail.  No explanation and
        # no manual fallback are shown normally; those
        # appear only after a dialog failure.
        _status, body, _loc = self.request(
            port, "GET", f"/case/{self.case_id}")
        self.assertIn("すべての添付ファイルを保存", body)
        self.assertEqual(
            body.count("このメールの添付ファイルを保存"), 2)
        self.assertNotIn("保存先を直接入力", body)
        self.assertNotIn("ダイアログが開きます", body)
        self.assertNotIn(str(previous), body)
        status, _body, location = self.request(
            port, "POST",
            f"/case/{self.case_id}/save-attachments",
            form={"csrf": app.csrf})
        self.assertEqual(status, 303)
        # The dialog opened at the previous directory, all
        # three attachments landed in the chosen one, and
        # the choice is remembered for next time.
        self.assertEqual(self.dialog_calls, [str(previous)])
        self.assertEqual(
            sorted(p.name for p in dest.iterdir()),
            ["一通目.txt", "二通目.txt", "二通目の二つ目.txt"])
        self.assertEqual(
            self.store.get_setting("attachment_save_dir", ""),
            str(dest))
        self.assertIn(
            urllib.parse.quote("添付ファイルを 3 件保存しました"),
            location)

    def test_dialog_cancel_and_failure_save_nothing(self):
        self.store.set_setting(
            "attachment_save_dir", str(self.root / "keep"))
        app, port = self.start_server()
        self.fake_dialog(None)
        status, _body, location = self.request(
            port, "POST",
            f"/case/{self.case_id}/save-attachments",
            form={"csrf": app.csrf})
        self.assertEqual(status, 303)
        self.assertIn(
            urllib.parse.quote(
                "添付ファイルの保存をキャンセルしました"),
            location)
        self.assertEqual(
            self.store.get_setting("attachment_save_dir", ""),
            str(self.root / "keep"))
        # A dialog that cannot open is reported, not
        # silently ignored, and still saves nothing.
        self.fake_dialog(ValueError(
            "この環境ではフォルダ選択ダイアログを開けません。"
            "保存先を直接入力してください"))
        status, _body, location = self.request(
            port, "POST",
            f"/case/{self.case_id}/save-attachments",
            form={"csrf": app.csrf})
        self.assertEqual(status, 303)
        self.assertIn(
            urllib.parse.quote("保存できませんでした"), location)
        self.assertIn(
            urllib.parse.quote("直接入力してください"), location)
        self.assertEqual(
            self.store.get_setting("attachment_save_dir", ""),
            str(self.root / "keep"))
        # The failure redirect comes back with the typed
        # directory form shown under the pressed button.
        self.assertIn("save_fallback=case", location)
        _status, body, _loc = self.request(port, "GET", location)
        self.assertIn("保存先を直接入力してください", body)
        self.assertEqual(body.count('name="directory"'), 1)
        # A per-mail dialog failure shows the form only
        # under that mail's button.
        first_id = int(self.messages[0]["id"])
        status, _body, location = self.request(
            port, "POST",
            f"/message/{first_id}/save-attachments",
            form={"csrf": app.csrf})
        self.assertEqual(status, 303)
        self.assertIn(
            f"save_fallback=message-{first_id}", location)
        _status, body, _loc = self.request(port, "GET", location)
        self.assertEqual(body.count('name="directory"'), 1)

    def test_per_message_button_saves_only_that_mail(self):
        second_id = int(self.messages[1]["id"])
        dest = self.root / "one-mail"
        self.fake_dialog(str(dest))
        app, port = self.start_server()
        status, _body, location = self.request(
            port, "POST",
            f"/message/{second_id}/save-attachments",
            form={"csrf": app.csrf})
        self.assertEqual(status, 303)
        self.assertEqual(
            sorted(p.name for p in dest.iterdir()),
            ["二通目.txt", "二通目の二つ目.txt"])
        self.assertIn(
            urllib.parse.quote("添付ファイルを 2 件保存しました"),
            location)
        # The typed-directory fallback works per mail too,
        # without opening the dialog.
        self.dialog_calls.clear()
        manual = self.root / "manual"
        first_id = int(self.messages[0]["id"])
        status, _body, _loc = self.request(
            port, "POST",
            f"/message/{first_id}/save-attachments",
            form={"csrf": app.csrf, "directory": str(manual)})
        self.assertEqual(status, 303)
        self.assertEqual(self.dialog_calls, [])
        self.assertEqual(
            [p.name for p in manual.iterdir()], ["一通目.txt"])
        # An unknown mail is refused with a message.
        status, _body, location = self.request(
            port, "POST", "/message/999999/save-attachments",
            form={"csrf": app.csrf})
        self.assertEqual(status, 303)
        self.assertIn(
            urllib.parse.quote("対象のメールが見つかりません"),
            location)
        # Store level: one mail only, unknown mail refused.
        direct = self.root / "direct"
        result = self.store.save_message_attachments(
            second_id, str(direct))
        self.assertEqual(result["total"], 2)
        self.assertEqual(len(result["saved"]), 2)
        with self.assertRaises(ValueError):
            self.store.save_message_attachments(
                999999, str(direct))

    def test_dialog_unavailable_off_windows(self):
        if sys.platform == "win32":
            self.skipTest("Windowsでは実際のダイアログが開く")
        with self.assertRaises(ValueError) as caught:
            self.original_dialog(str(self.root))
        self.assertIn("直接入力", str(caught.exception))



class V0934Test(unittest.TestCase):
    """Cover index routes, read pool, search diagnostics.

    Enough matching mail is inserted directly (over the
    5,000 candidate estimate cap) so the common-term routes
    are the ones exercised, with rare, 2-character, exact,
    exclude, OR, and non-ASCII-case terms beside them to
    pin the meaning of each route.
    """

    COMMON = 6200

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.store = mcm.Store(self.root / "data")
        conn = self.store.conn
        statuses = ["未対応", "対応中", "保留"]
        cases = []
        messages = []
        for i in range(1, self.COMMON + 1):
            date = (f"2025-{(i % 12) + 1:02d}-{(i % 28) + 1:02d}"
                    f"T{i % 24:02d}:{i % 60:02d}:00+00:00")
            cases.append((
                i, f"thread-{i}", f"請求書の件{i}",
                statuses[i % 3], "中", date, date, date))
            messages.append((
                i, f"identity-{i}", f"m{i}@example.jp", i,
                f"請求書の件{i}",
                "田中太郎 <tanaka@example.co.jp>",
                "me@example.jp", date, "共通の本文です",
                date, date))
        # Special cases after the common ones.
        specials = [
            (self.COMMON + 1, "ゼブラの件", "佐藤花子 <sato@example.jp>",
             "2026-01-01T00:00:00+00:00"),
            (self.COMMON + 2, "ＡＢＣの件", "田中太郎 <tanaka@example.co.jp>",
             "2026-01-02T00:00:00+00:00"),
        ]
        for case_id, subject, sender, date in specials:
            cases.append((case_id, f"thread-{case_id}", subject,
                          "保留", "中", date, date, date))
            messages.append((
                case_id, f"identity-{case_id}",
                f"m{case_id}@example.jp", case_id, subject,
                sender, "me@example.jp", date, "特別な本文です",
                date, date))
        conn.executemany(
            "INSERT INTO cases(id, thread_key, title, status, "
            "priority, created_at, updated_at, last_message_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?)", cases)
        conn.executemany(
            "INSERT INTO messages(id, identity_key, message_id, "
            "case_id, subject, sender, recipients, date_iso, "
            "body_text, first_seen_at, last_seen_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", messages)
        conn.execute(
            "INSERT INTO messages_fts(rowid, subject, sender, "
            "recipients, body_text) SELECT id, subject, sender, "
            "recipients, body_text FROM messages")
        conn.commit()
        self.timing = []
        self.original_log_timing = mcm.log_timing
        mcm.log_timing = lambda label, seconds=None, detail="": \
            self.timing.append((label, detail))
        self.addCleanup(
            setattr, mcm, "log_timing", self.original_log_timing)

    def tearDown(self):
        self.store.close()
        self.tmp.cleanup()

    def last_detail(self, label):
        rows = [detail for name, detail in self.timing
                if name == label]
        self.assertTrue(rows, label)
        return rows[-1]

    def test_cover_index_exists_and_background_build(self):
        names = {r[0] for r in self.store.conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'index'")}
        self.assertIn("idx_messages_cover", names)
        # Without the index the old path still answers, and
        # reopening builds it in the background.
        self.store.conn.execute("DROP INDEX idx_messages_cover")
        self.store.conn.commit()
        rows = self.store.search_cases({"subject": "ゼブラ"})
        self.assertEqual(len(rows), 1)
        self.store.close()
        self.store = mcm.Store(self.root / "data",
                               background_delay=0)
        self.assertTrue(self.store.wait_index_build(timeout=30))
        names = {r[0] for r in self.store.conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'index'")}
        self.assertIn("idx_messages_cover", names)

    def test_top_search_cover_and_rare_routes(self):
        ids, case_ids, truncated = self.store._search_message_ids(
            "請求書", "subject")
        self.assertEqual(len(ids), 5000)
        self.assertTrue(truncated)
        detail = self.last_detail("トップ検索")
        self.assertIn("カバー索引走査", detail)
        self.assertIn("新着標本一致", detail)
        self.assertIn("結合・並べ替え・その他", detail)
        # 2-character term: no trigram candidates, cover walk.
        self.store._clear_search_cache()
        ids, _cases, truncated = self.store._search_message_ids(
            "請求", "subject")
        self.assertEqual(len(ids), 5000)
        self.assertTrue(truncated)
        self.assertIn("カバー索引走査",
                      self.last_detail("トップ検索"))
        # Rare term keeps the candidate path.
        ids, _cases, truncated = self.store._search_message_ids(
            "ゼブラ", "subject")
        self.assertEqual(ids, [self.COMMON + 1])
        self.assertFalse(truncated)
        self.assertIn("候補から", self.last_detail("トップ検索"))
        # Sender domain, exclusion only, and a term whose
        # case folding is not ASCII-only.
        ids, _cases, _trunc = self.store._search_message_ids(
            "example.co.jp", "sender")
        self.assertEqual(len(ids), 5000)
        ids, _cases, _trunc = self.store._search_message_ids(
            "-請求書", "subject")
        self.assertEqual(
            sorted(ids), [self.COMMON + 1, self.COMMON + 2])
        ids, _cases, _trunc = self.store._search_message_ids(
            "ａｂｃ", "subject")
        self.assertEqual(ids, [self.COMMON + 2])

    def test_advanced_and_bulk_cover_routes(self):
        meta = {}
        rows = self.store.search_cases(
            {"subject": "請求書"}, meta=meta)
        self.assertEqual(len(rows), 500)
        self.assertEqual(meta["path"], "案件走査")
        self.assertIsNone(meta["candidates_estimate"])
        self.assertTrue(all(r["match_count"] == 1 for r in rows))
        detail = self.last_detail("詳細検索")
        self.assertIn("案件走査", detail)
        self.assertIn("候補作成", detail)
        self.assertIn("結合・並べ替え・判定", detail)
        self.assertIn("詳細取得", detail)
        # 2-character, exact, exclude, and OR keep meaning.
        meta = {}
        rows = self.store.search_cases(
            {"subject": "請求"}, meta=meta)
        self.assertEqual(len(rows), 500)
        self.assertEqual(meta["path"], "案件走査")
        rows = self.store.search_cases(
            {"subject": f"請求書の件{self.COMMON}",
             "subject_match": "exact"})
        self.assertEqual([r["id"] for r in rows], [self.COMMON])
        rows = self.store.search_cases(
            {"subject": "請求書", "subject_match": "exclude"})
        self.assertEqual(
            sorted(r["id"] for r in rows),
            [self.COMMON + 1, self.COMMON + 2])
        rows = self.store.search_cases(
            {"subject": "ゼブラ", "sender": "佐藤",
             "joiner": "OR"})
        self.assertEqual([r["id"] for r in rows],
                         [self.COMMON + 1])
        # Rare term keeps the candidate path.
        meta = {}
        rows = self.store.search_cases(
            {"subject": "ゼブラ"}, meta=meta)
        self.assertEqual(len(rows), 1)
        self.assertEqual(meta["path"], "候補から")
        # Narrow status filter still judges filtered mail
        # directly, ahead of the cover routes.
        meta = {}
        rows = self.store.search_cases(
            {"subject": "ゼブラ", "status": "保留"}, meta=meta)
        self.assertEqual(len(rows), 1)
        self.assertTrue(meta["direct_filtered"])
        # Condition bulk form: every case, cover grouping.
        meta = {}
        rows = self.store.search_cases(
            {"subject": "請求書"}, limit=100000, light=True,
            meta=meta)
        self.assertEqual(len(rows), self.COMMON)
        self.assertEqual(meta["path"], "カバー索引集計")
        self.assertIn("カバー索引集計",
                      self.last_detail("条件一括検索"))
        rows = self.store.search_cases(
            {"sender": "田中"}, limit=100000, light=True)
        self.assertEqual(len(rows), self.COMMON + 1)

    def test_read_pool_reuse_and_reset(self):
        first = self.store._read_connection()
        underlying = first._conn
        first.execute(
            "CREATE TEMP TABLE cand (mid INTEGER PRIMARY KEY)")
        first.execute("INSERT INTO cand VALUES (1)")
        first.set_progress_handler(lambda: 1, 1)
        first.close()
        second = self.store._read_connection()
        try:
            # Same connection, temp table and progress
            # handler gone, and data written since is seen.
            self.assertIs(second._conn, underlying)
            self.assertEqual(second.execute(
                "SELECT COUNT(*) FROM sqlite_temp_master "
                "WHERE name = 'cand'").fetchone()[0], 0)
            self.store.conn.execute(
                "UPDATE cases SET memo = '新しいメモ' WHERE id = 1")
            self.store.conn.commit()
            self.assertEqual(second.execute(
                "SELECT memo FROM cases WHERE id = 1"
            ).fetchone()[0], "新しいメモ")
            # A concurrent borrower gets its own connection.
            third = self.store._read_connection()
            try:
                self.assertIsNot(third._conn, underlying)
            finally:
                third.close()
        finally:
            second.close()

    def test_db_diagnostics(self):
        info = self.store.db_info(breakdown=True)
        diag = info["diagnostics"]
        self.assertEqual(diag["messages"], self.COMMON + 2)
        self.assertEqual(diag["cases"], self.COMMON + 2)
        self.assertEqual(diag["distinct_senders"], 2)
        self.assertEqual(
            diag["distinct_subjects"], self.COMMON + 2)
        self.assertGreater(diag["cover_bytes"], 0)
        self.assertGreaterEqual(
            diag["index_bytes"], diag["cover_bytes"])
        self.assertGreater(diag["fts_bytes"], 0)
        self.assertIn("索引合計", self.last_detail("容量診断"))
        self.assertIn("差出人の種類 2",
                      self.last_detail("容量診断"))


if __name__ == "__main__":
    unittest.main()
