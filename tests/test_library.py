"""Offline tests for the song library and its shared passwords.

Run with: python -m unittest discover tests
Set TEST_DATABASE_URL to run them on an empty Postgres database instead of SQLite.
"""
from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest
from datetime import datetime
from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

os.environ.setdefault("ANTHROPIC_API_KEY", "test-key")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import fitz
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


def pdf(text="sheet") -> bytes:
    with fitz.open() as doc:
        doc.new_page().insert_text((72, 72), text)
        return doc.tobytes()


def pack(entries, **files) -> bytes:
    out = BytesIO()
    with ZipFile(out, "w") as archive:
        archive.writestr("sheets.json", json.dumps(entries))
        for name, content in files.items():
            archive.writestr(f"{name}.pdf", content)
    return out.getvalue()


class TitleKeyTest(unittest.TestCase):
    def test_spellings_of_one_song_share_a_key(self):
        for title in ("祢真偉大", "你真伟大", "祢真偉大 (讚美之泉) 4:35", "祢真偉大 How Great", "袮 真偉大！"):
            self.assertEqual(title_key(title), "你真伟大", title)

    def test_psalms_are_told_apart_by_number(self):
        self.assertEqual(title_key("诗篇23（因祢与我同在）"), title_key("詩篇 23 4:35"))
        self.assertNotEqual(title_key("诗篇23"), title_key("詩篇139"))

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

    def recommend(self, answer, **request):
        with patch.object(main, "_ask_claude", return_value=answer) as ask:
            resp = self.client.post("/api/recommend-songs", json={"message": "約翰一書 4", **request})
        return resp, ask.call_args.args[0] if ask.called else ""

    def test_recommendations_come_from_the_library(self):
        self.sign_in()
        self.do_import()
        answer = '{"recommendations": [{"number": 2, "reason": "a"}, {"number": 2}, {"number": 99}]}'
        resp, prompt = self.recommend(answer)
        self.assertIn("奇異恩典 |  |", prompt)
        self.assertIn("約翰一書 4:7-21 活出愛 彼此相愛", prompt)
        found = resp.json()["recommendations"]
        self.assertEqual([(s["title"], s["reason"]) for s in found], [("奇異恩典", "a")])
        self.assertEqual(found[0]["last_sung"], "2026-01-04")
        self.assertEqual(self.recommend("sorry")[0].status_code, 502)

    def test_style_labels_fill_gaps_and_filter_recommendations(self):
        self.sign_in()
        self.do_import()
        self.assertEqual(self.recommend("{}", style="classical")[0].status_code, 404)
        first = library.song_catalog()[0]
        self.client.put(f"/api/admin/songs/{first['id']}", json={"title": "我的", "style": "modern"})
        # The song an admin labelled is not offered to Claude again.
        with patch.object(main, "_ask_claude", return_value='{"classical": [1, 9], "modern": []}') as ask:
            result = self.client.post("/api/admin/suggest-styles").json()
        self.assertNotIn("我的", ask.call_args.args[0])
        self.assertEqual(result, {"labelled": 1})
        prompt = self.recommend('{"recommendations": []}', style="classical")[1]
        self.assertIn("1. 奇異恩典 | classical", prompt)
        self.assertNotIn("我的", prompt)

    def test_old_song_list_is_used_until_the_first_import(self):
        resp, prompt = self.recommend('{"recommendations": [{"number": 1, "reason": "r"}]}')
        self.assertEqual(len(resp.json()["recommendations"]), 1)
        self.assertIn("\n193. ", prompt)
        self.assertNotIn("nan", [value for song in main._load_songs() for value in song.values()])

    def upload(self, name, content):
        return self.client.post("/api/admin/sheets", files={"file": (name, content)})

    def sheet(self, title):
        song = next(s for s in self.songs() if s["title"].startswith(title))
        return song["sheet"], self.client.get(f"/api/library/songs/{song['id']}/sheet")

    def test_song_sheets_open_from_the_song(self):
        self.sign_in()
        self.do_import()
        grace, great = pdf("grace"), pdf("great")
        entries = [
            {"file": "a.pdf", "title": "奇异恩典"},
            {"file": "b.pdf", "title": "主你真偉大", "admin_only": True, "note": "member copy"},
            {"file": "b.pdf", "title": "別的歌"},
        ]
        resp = self.upload("pack.zip", pack(entries, a=grace, b=great))
        self.assertEqual(resp.json(), {"saved": 2, "unmatched": ["別的歌"]})
        listed = {s["title"]: s["sheet"] for s in self.client.get("/api/admin/most-sung").json()["songs"]}
        self.assertEqual(listed["奇異恩典"], {"admin_only": False, "note": ""})
        self.assertIsNone(listed["主袮真的偉大"])
        self.assertEqual(self.sheet("主祢真偉大")[1].content, great)
        self.do_import()  # keeps the sheets

        self.client.delete("/api/access")
        shown, resp = self.sheet("奇異恩典")
        self.assertTrue(shown)
        self.assertEqual((resp.content, resp.headers["content-type"]), (grace, "application/pdf"))
        shown, resp = self.sheet("主祢真偉大")
        self.assertEqual((shown, resp.status_code), (False, 404))
        found = self.recommend('{"recommendations": [{"number": 1}, {"number": 2}]}')[0].json()
        self.assertEqual([s["sheet"] for s in found["recommendations"]], [False, True])

    def test_admin_decides_who_opens_a_sheet(self):
        self.sign_in()
        self.do_import()
        path = f"/api/admin/songs/{self.songs('奇異恩典')[0]['id']}/sheet"
        self.assertEqual(self.client.put(path, json={"admin_only": True}).status_code, 404)
        restricted = pack([{"file": "a.pdf", "title": "奇異恩典", "admin_only": True}], a=pdf())
        for expected in (False, True):  # the same sheet again keeps the admin's choice
            self.assertEqual(self.upload("pack.zip", restricted).json()["saved"], 1)
            self.client.delete("/api/access")
            self.assertEqual(self.sheet("奇異恩典")[0], expected)
            self.sign_in()
            self.client.put(path, json={"admin_only": False})
        replacement = pdf("new")
        self.assertEqual(self.upload("奇異恩典.pdf", replacement).json()["saved"], 1)
        self.assertEqual(self.sheet("奇異恩典")[1].content, replacement)
        self.client.delete(path)
        self.assertEqual(self.sheet("奇異恩典")[0], False)

    def test_merged_songs_keep_one_sheet(self):
        self.sign_in()
        self.do_import()
        ids = {s["title"]: s["id"] for s in self.songs()}
        moved, kept = pdf("moved"), pdf("kept")
        self.upload("奇異恩典.pdf", moved)
        for title in ("奇異恩典", "主袮真的偉大"):
            into = next(i for t, i in ids.items() if t.startswith("主祢真偉大"))
            self.client.post(f"/api/admin/songs/{ids[title]}/merge", json={"into": into})
            self.assertEqual(self.sheet("主祢真偉大")[1].content, moved)
            self.upload("主袮真的偉大.pdf", kept)

    def test_bad_sheet_uploads_change_nothing(self):
        self.sign_in()
        self.do_import()
        entry = {"file": "a.pdf", "title": "奇異恩典"}
        for name, content in {
            "a.zip": b"nope",
            "missing.zip": pack([entry]),
            "shape.zip": pack([{"file": "a.pdf"}], a=pdf()),
            "broken.zip": pack([entry], a=b"%PDF-broken"),
            "奇異恩典.pdf": b"%PDF-broken",
        }.items():
            self.assertEqual(self.upload(name, content).status_code, 400, name)
        self.assertEqual(self.sheet("奇異恩典")[0], False)

    def test_bad_workbook_changes_nothing(self):
        self.sign_in()
        self.do_import()
        for content in (b"not a workbook", workbook([])):
            self.assertEqual(self.do_import(content).status_code, 400)
        self.assertEqual(len(self.songs()), 3)

    def test_only_the_admin_password_opens_admin_pages(self):
        for call in (self.do_import, lambda: self.client.get("/api/admin/most-sung"),
                     lambda: self.client.post("/api/admin/suggest-styles"),
                     lambda: self.upload("奇異恩典.pdf", pdf()),
                     lambda: self.client.delete("/api/admin/songs/1/sheet")):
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
