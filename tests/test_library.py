"""Offline tests for the song library and its shared passwords.

Run with: python -m unittest discover tests
Set TEST_DATABASE_URL to run them on an empty Postgres database instead of SQLite.
"""
from __future__ import annotations

import os
import sys
import tempfile
import unittest
from datetime import datetime
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("ANTHROPIC_API_KEY", "test-key")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from fastapi.testclient import TestClient
from openpyxl import Workbook

from app import access, library, main
from app.song_history import title_key

VIDEO = "https://www.youtube.com/watch?v=abcdefghijk"


def workbook(song_rows, sermon_rows=()) -> bytes:
    book = Workbook()
    sheet = book.active
    sheet.append(["Date", "Songs", "Link"])
    for row in song_rows:
        sheet.append(row)
    sheet = book.create_sheet()
    sheet.append(["Date", "Sermon Title", "Scripture", "Sermon main message"])
    for row in sermon_rows:
        sheet.append(row)
    out = BytesIO()
    book.save(out)
    return out.getvalue()


HISTORY = workbook(
    [
        (datetime(2026, 1, 4), "主祢真偉大 (讚美之泉) 4:35", VIDEO),
        (None, "奇異恩典", "https://www.youtube.com/results?search_query=x"),
        (None, "奇異恩典", None),
        (datetime(2026, 1, 11), "主你真伟大", None),
        (datetime(2026, 1, 11), "主袮真的偉大", None),
        (datetime(2026, 1, 18), None, None),
    ],
    [
        (datetime(2026, 1, 4), "活出愛", "約翰一書 4:7-21", "彼此相愛"),
        (datetime(2026, 1, 17), "盼望", "詩篇 84", None),
    ],
)


class TitleKeyTest(unittest.TestCase):
    def test_spellings_of_one_song_share_a_key(self):
        for title in ("祢真偉大", "你真伟大", "祢真偉大 (讚美之泉) 4:35", "祢真偉大 How Great", "袮 真偉大！"):
            self.assertEqual(title_key(title), "你真伟大", title)

    def test_titles_without_chinese(self):
        self.assertEqual(title_key("In Christ Alone"), title_key("in christ alone "))
        self.assertTrue(title_key("(Noel)"))
        self.assertNotEqual(title_key("Psalm 23"), title_key("Psalm 24"))


class LibraryTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        url = os.environ.get("TEST_DATABASE_URL") or f"sqlite:///{folder.name}/library.db"
        env = patch.dict(os.environ, {"DATABASE_URL": url, "ADMIN_PASSWORD": "shepherd"})
        env.start()
        self.addCleanup(env.stop)
        os.environ.pop("LIBRARY_PASSWORD", None)
        library._engine_for.cache_clear()
        engine = library.get_engine()
        self.addCleanup(engine.dispose)
        self.addCleanup(library.metadata.drop_all, engine)
        access._failures.clear()
        self.client = TestClient(main.app)

    def sign_in(self, password="shepherd"):
        return self.client.post("/api/access", json={"password": password})

    def do_import(self, content=HISTORY):
        return self.client.post("/api/admin/import", files={"file": ("history.xlsx", content)})

    def songs(self, q=""):
        return self.client.get("/api/library/songs", params={"q": q}).json()["songs"]

    def most_sung(self, **dates):
        found = self.client.get("/api/admin/most-sung", params=dates).json()
        return found["services"], {s["title"]: s["times"] for s in found["songs"]}

    def test_import_counts_each_song_once_per_service(self):
        self.sign_in()
        result = self.do_import().json()
        self.assertEqual((result["songs"], result["services"], result["sermons"]), (3, 2, 2))
        self.assertEqual(result["warnings"], [
            {"date": "2026-01-17", "reason": "not_sunday"},
            {"date": "2026-01-17", "reason": "no_songs"},
        ])
        title = "主祢真偉大 (讚美之泉)"
        self.assertEqual(self.most_sung(), (2, {title: 2, "主袮真的偉大": 1, "奇異恩典": 1}))
        self.assertEqual(self.most_sung(start="2026-01-05"), (1, {title: 1, "主袮真的偉大": 1}))
        links = {s["title"]: s["link"] for s in self.songs()}
        self.assertEqual((links[title], links["奇異恩典"]), (VIDEO, ""))

    def test_search_covers_titles_and_sermons_in_either_script(self):
        self.sign_in()
        self.do_import()
        self.assertEqual([s["title"] for s in self.songs("奇异")], ["奇異恩典"])
        by_sermon = self.songs("约翰一书 4")
        self.assertEqual(len(by_sermon), 2)
        self.assertEqual(by_sermon[0]["sermon"]["sermon_title"], "活出愛")
        history = self.client.get(f"/api/library/songs/{by_sermon[0]['id']}").json()
        self.assertEqual(history["services"][-1]["day"], "2026-01-04")
        self.assertEqual(self.songs("没有这首"), [])

    def test_admin_changes_survive_the_next_import(self):
        self.sign_in()
        self.do_import()
        first, second = self.client.get("/api/admin/similar-songs").json()["pairs"][0]
        if first["title"] == "主袮真的偉大":
            first, second = second, first
        merged = self.client.post(f"/api/admin/songs/{second['id']}/merge", json={"into": first["id"]})
        self.assertEqual(merged.status_code, 200)
        edit = {"title": "主祢真偉大", "style": "classical"}
        self.client.put(f"/api/admin/songs/{first['id']}", json=edit)
        for _ in range(2):
            self.assertEqual(self.most_sung(), (2, {"主祢真偉大": 2, "奇異恩典": 1}))
            self.assertEqual(self.songs("主你真的")[0]["style"], "classical")
            self.do_import()

    def test_bad_workbook_changes_nothing(self):
        self.sign_in()
        self.do_import()
        for content in (b"not a workbook", workbook([])):
            self.assertEqual(self.do_import(content).status_code, 400)
        self.assertEqual(len(self.songs()), 3)

    def test_only_the_admin_password_opens_admin_pages(self):
        for call in (self.do_import, lambda: self.client.get("/api/admin/most-sung")):
            self.assertEqual(call().status_code, 401)
        self.assertEqual(self.sign_in("wrong").status_code, 401)
        self.assertEqual(self.client.get("/api/library/songs").status_code, 200)

        self.assertEqual(self.sign_in().json(), {"role": "admin"})
        self.assertEqual(self.client.get("/api/admin/most-sung").status_code, 200)
        with patch.dict(os.environ, {"ADMIN_PASSWORD": "changed"}):
            self.assertEqual(self.client.get("/api/admin/most-sung").status_code, 401)
        with patch.dict(os.environ, {"ADMIN_PASSWORD": ""}):
            self.assertEqual(self.client.get("/api/admin/most-sung").status_code, 503)
            self.assertEqual(self.sign_in("").status_code, 401)

    def test_library_password_is_optional(self):
        with patch.dict(os.environ, {"LIBRARY_PASSWORD": "choir"}):
            self.assertEqual(self.client.get("/api/library/songs").status_code, 401)
            self.assertEqual(self.sign_in("choir").json(), {"role": "reader"})
            self.assertEqual(self.client.get("/api/library/songs").status_code, 200)
            self.assertEqual(self.client.get("/api/admin/most-sung").status_code, 401)
            cookie = self.client.cookies["library_session"].replace("reader", "admin", 1)
            self.client.cookies.set("library_session", cookie)
            self.assertEqual(self.client.get("/api/admin/most-sung").status_code, 401)

    def test_repeated_wrong_passwords_are_slowed(self):
        for _ in range(access._MAX_FAILURES):
            self.sign_in("wrong")
        self.assertEqual(self.sign_in().status_code, 429)

    def test_app_works_without_a_database(self):
        with patch.dict(os.environ, {"DATABASE_URL": ""}):
            self.assertEqual(self.client.get("/").status_code, 200)
            self.assertEqual(self.client.get("/admin").status_code, 200)
            self.assertEqual(self.client.get("/api/library/songs").status_code, 503)


if __name__ == "__main__":
    unittest.main()
