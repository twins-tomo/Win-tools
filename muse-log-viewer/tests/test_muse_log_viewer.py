import io
import json
import sqlite3
import sys
import tempfile
import threading
import unittest
import urllib.request
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import muse_log_viewer as mlv


def turn(tid, role, content, created, resources=None):
    return {"turn_id": tid, "role": role, "content": content,
            "created_at": created, "channels": ["main"],
            "resources": resources or []}


MANIFEST = {
    "exported_at": "2026-12-30T00:00:00+00:00",
    "file_name": "test.zip",
    "turns": [
        turn("u1", "user", "honto のセールを教えて", "2026-12-01T01:00:00+00:00"),
        turn("a1", "assistant", "honto セールは今ありません [[hatch_widget:widget-x]]",
             "2026-12-01T01:01:00+00:00",
             [{"kind": "citation", "uri": "https://example.com/",
               "label": "例", "mime_type": None, "bundled_file_path": None}]),
        turn("u2", "user", "ガチャも引いて", "2026-12-01T02:00:00+00:00"),
        turn("a2", "assistant", "画像です", "2026-12-01T02:01:00+00:00",
             [{"kind": "image", "uri": "sandbox://x.webp", "label": "x.webp",
               "mime_type": "image/webp",
               "bundled_file_path": "files/assistant-msg-a2/01_x.webp"}]),
        {"turn_id": "", "role": "user", "content": "壊れた行",
         "created_at": "2026-12-01T03:00:00+00:00"},
    ],
}

MAPPING = {
    "chats": [
        {"chat_id": "main-uuid", "title": "メインチャット", "kind": "main"},
        {"chat_id": "side-1", "title": "監視: セール", "kind": "side"},
    ],
    "assignments": {"u1": "side-1", "a1": "side-1", "u2": "main-uuid"},
}


class StoreTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = Path(self.tmp.name)
        self.store = mlv.Store(root / "data", app_dir=root)

    def tearDown(self):
        self.store.close()
        self.tmp.cleanup()

    def make_zip(self):
        path = Path(self.tmp.name) / "export.zip"
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("manifest.json", json.dumps(MANIFEST, ensure_ascii=False))
            zf.writestr("Conversation.txt", "本文")
            zf.writestr("workspace/your_files/big.apk", b"x" * 100)
            zf.writestr("files/assistant-msg-a2/01_x.webp", b"webp-bytes")
        return path

    def chat_of(self, turn_id):
        row = self.store.conn.execute(
            "SELECT chat_id FROM messages WHERE turn_id=?", (turn_id,)).fetchone()
        return row["chat_id"]

    def test_zip_import_and_dedup(self):
        path = self.make_zip()
        result = self.store.import_zip_path(path)
        self.assertEqual(result["new"], 4)
        self.assertEqual(result["unreadable"], 1)
        self.assertEqual(result["ignored_files"], 2)
        self.assertEqual(result["attachments"], 1)
        again = self.store.import_zip_path(path)
        self.assertEqual(again["new"], 0)
        self.assertEqual(again["duplicate"], 4)
        self.assertEqual(self.store.stats()["messages"], 4)

    def test_manifest_import(self):
        path = Path(self.tmp.name) / "manifest.json"
        path.write_text(json.dumps(MANIFEST, ensure_ascii=False), encoding="utf-8")
        result = self.store.import_file_path(path)
        self.assertEqual(result["new"], 4)
        self.assertEqual(self.chat_of("u1"), mlv.MAIN_CHAT_ID)

    def test_mapping_apply_and_manual_protection(self):
        self.store.import_manifest_data(MANIFEST)
        result = self.store.import_mapping_data(MAPPING)
        self.assertEqual(result["applied"], 2)
        self.assertEqual(self.chat_of("u1"), "side-1")
        self.assertEqual(self.chat_of("u2"), mlv.MAIN_CHAT_ID)
        # 手でメインへ移したあと、対応表を再適用しても戻らない
        self.store.move_messages(["u1"], mlv.MAIN_CHAT_ID)
        result2 = self.store.import_mapping_data(MAPPING)
        self.assertEqual(result2["skipped_manual"], 1)
        self.assertEqual(self.chat_of("u1"), mlv.MAIN_CHAT_ID)

    def test_mapping_before_import(self):
        self.store.import_mapping_data(MAPPING)
        self.store.import_manifest_data(MANIFEST)
        self.assertEqual(self.chat_of("a1"), "side-1")
        self.assertEqual(self.chat_of("a2"), mlv.MAIN_CHAT_ID)

    def test_move_merge_undo_restore(self):
        self.store.import_manifest_data(MANIFEST)
        self.store.import_mapping_data(MAPPING)
        new_chat = self.store.create_chat("新しい話題")
        moved = self.store.move_messages(["u2", "a2"], new_chat["id"])
        self.assertEqual(moved["moved"], 2)
        self.assertEqual(self.chat_of("u2"), new_chat["id"])
        # 既存チャットへマージ
        self.store.move_messages(["u2"], "side-1")
        self.assertEqual(self.chat_of("u2"), "side-1")
        # 直前の移動を取り消す
        undone = self.store.undo_last_move()
        self.assertEqual(undone["undone"], 1)
        self.assertEqual(self.chat_of("u2"), new_chat["id"])
        # 元のチャットへ戻す
        self.store.restore_original(["u2", "a2"])
        self.assertEqual(self.chat_of("u2"), mlv.MAIN_CHAT_ID)
        self.assertEqual(self.chat_of("a2"), mlv.MAIN_CHAT_ID)

    def test_search_and_exclude(self):
        self.store.import_manifest_data(MANIFEST)
        rows, total, terms = self.store.search_messages("honto セール")
        self.assertEqual(total, 2)
        rows, total, terms = self.store.search_messages("honto -ガチャ")
        self.assertEqual(total, 2)
        rows, total, terms = self.store.search_messages("セール -honto")
        self.assertEqual(total, 0)
        rows, total, terms = self.store.search_messages("", role="user")
        self.assertEqual(total, 2)

    def test_render_safety_and_widget(self):
        body = mlv.render_message_body("<script>alert(1)</script> **太字** [[hatch_widget:widget-x]]")
        self.assertNotIn("<script>", body)
        self.assertIn("<strong>太字</strong>", body)
        self.assertIn("選択肢カード", body)
        self.assertNotIn("hatch_widget", body)

    def test_group_defaults_and_bulk_visibility(self):
        self.store.import_mapping_data({
            "chats": [
                {"chat_id": "dev-1", "title": "開発: 何か", "kind": "side"},
                {"chat_id": "watch-1", "title": "監視: セール", "kind": "side"},
                {"chat_id": "misc-1", "title": "年賀状", "kind": "side"},
            ],
            "assignments": {},
        })
        groups = {c["id"]: c["group_name"] for c in self.store.list_chats()}
        self.assertEqual(groups["dev-1"], "開発")
        self.assertEqual(groups["watch-1"], "監視")
        self.assertEqual(groups["misc-1"], "その他")
        self.assertEqual(groups[mlv.MAIN_CHAT_ID], "")
        # グループ一括オフ・オン
        self.store.set_group_visibility("開発", False)
        visible = {c["id"]: c["visible"] for c in self.store.list_chats()}
        self.assertEqual(visible["dev-1"], 0)
        self.assertEqual(visible["watch-1"], 1)
        self.store.set_group_visibility("開発", True)
        visible = {c["id"]: c["visible"] for c in self.store.list_chats()}
        self.assertEqual(visible["dev-1"], 1)
        # グループ名の変更と折りたたみ状態の保存
        self.store.update_chat("misc-1", "年賀状", "#123456", group_name="行事")
        groups = {c["id"]: c["group_name"] for c in self.store.list_chats()}
        self.assertEqual(groups["misc-1"], "行事")
        self.store.set_group_collapsed("開発", True)
        self.assertIn("開発", self.store.collapsed_groups())
        self.store.set_group_collapsed("開発", False)
        self.assertNotIn("開発", self.store.collapsed_groups())

    def test_old_db_migration_adds_group(self):
        root = Path(self.tmp.name) / "old"
        data_dir = root / "data"
        data_dir.mkdir(parents=True)
        conn = sqlite3.connect(str(data_dir / "muse-log-viewer.sqlite3"))
        conn.executescript(
            """
            CREATE TABLE chats (id TEXT PRIMARY KEY, name TEXT NOT NULL,
                kind TEXT NOT NULL DEFAULT 'side',
                color TEXT NOT NULL DEFAULT '#2563eb',
                visible INTEGER NOT NULL DEFAULT 1,
                sort_order INTEGER NOT NULL DEFAULT 0);
            INSERT INTO chats VALUES ('main','メインチャット','main','#2563eb',1,0);
            INSERT INTO chats VALUES ('s1','毎朝: honto','side','#dc2626',0,1);
            INSERT INTO chats VALUES ('s2','転院先選び','side','#059669',1,2);
            """)
        conn.commit()
        conn.close()
        store = mlv.Store(data_dir, app_dir=root)
        try:
            chats = {c["id"]: c for c in store.list_chats()}
            self.assertEqual(chats["s1"]["group_name"], "毎朝")
            self.assertEqual(chats["s1"]["visible"], 0)
            self.assertEqual(chats["s2"]["group_name"], "その他")
            self.assertEqual(chats["main"]["group_name"], "")
        finally:
            store.close()

    def test_calendar_day_counts_and_date_filter(self):
        self.store.import_manifest_data(MANIFEST)
        counts = self.store.day_counts([mlv.MAIN_CHAT_ID], 2026, 12)
        # UTC 12/1 01:00-02:01 は日本時間 12/1 10:00-11:01
        self.assertEqual(counts.get(1), 4)
        page = mlv.render_page(self.store, {"cal": ["2026-12"]})
        self.assertIn("カレンダー", page)
        self.assertIn("2026年12月", page)
        self.assertIn("/?date=2026-12-01", page)
        self.assertIn("4件", page)
        page = mlv.render_page(self.store, {"date": ["2026-12-01"],
                                            "order": ["asc"]})
        self.assertIn("2026-12-01 の時系列 (4件)", page)
        self.assertIn("日付の絞り込みを解除する", page)

    def test_search_panel_on_top_and_table_render(self):
        self.store.import_manifest_data(MANIFEST)
        page = mlv.render_page(self.store, {})
        self.assertLess(page.index("search-panel"), page.index("時系列 ("))
        self.assertIn("グループ見出しのチェック", page)
        body = mlv.render_message_body(
            "| 名前 | 値 |\n|---|---|\n| 長い名前の項目 | "
            "https://example.com/" + "a" * 120 + " |")
        self.assertIn("table-wrap", body)
        self.assertIn("<th>名前</th>", body)
        self.assertIn("<td>", body)

    def test_data_dir_lock(self):
        lock1 = mlv.DataDirLock(Path(self.tmp.name) / "lockdata")
        lock2 = mlv.DataDirLock(Path(self.tmp.name) / "lockdata")
        self.assertTrue(lock1.acquire())
        try:
            self.assertFalse(lock2.acquire())
        finally:
            lock1.release()
        self.assertTrue(lock2.acquire())
        lock2.release()

    def test_server_smoke(self):
        self.store.import_manifest_data(MANIFEST)
        server = mlv.make_server(self.store, port=0)
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            with urllib.request.urlopen("http://127.0.0.1:%d/" % port, timeout=5) as r:
                page = r.read().decode("utf-8")
            self.assertIn("表示するチャット", page)
            self.assertIn("honto セール -ガチャ", page)
            self.assertIn("選択したメッセージを移動する", page)
            with urllib.request.urlopen(
                    "http://127.0.0.1:%d/?search=1&q=honto" % port, timeout=5) as r:
                page = r.read().decode("utf-8")
            self.assertIn("<mark>honto</mark>", page)
            with urllib.request.urlopen(
                    "http://127.0.0.1:%d/?cal=2026-12" % port, timeout=5) as r:
                page = r.read().decode("utf-8")
            self.assertIn("カレンダー", page)
            self.assertIn("2026年12月", page)
            with urllib.request.urlopen(
                    "http://127.0.0.1:%d/health" % port, timeout=5) as r:
                self.assertIn("v0.2.0", r.read().decode("utf-8"))
        finally:
            server.shutdown()
            server.server_close()


if __name__ == "__main__":
    unittest.main()
