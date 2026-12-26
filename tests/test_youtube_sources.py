"""Offline tests for how YouTube descriptions and captions are combined.

Run with: python -m unittest discover tests
"""
from __future__ import annotations

import os
import sys
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("ANTHROPIC_API_KEY", "test-key")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from fastapi.testclient import TestClient
from pptx import Presentation

from app import main

URL = "https://youtu.be/abcdefghijk"
TITLE = "齐来崇拜 O Come All Ye Faithful // HTBB 敬拜 // 2021 圣诞"
DESCRIPTION = """\
取自2021年12月5日线上崇拜

若您想收看我们的线上崇拜，可点击：
https://youtu.be/xxxxxxxxxxx

_

齐来崇拜 | O Come All Ye Faithful

Verse 1:
齐来宗主信徒，快乐又欢欣
齐来 一齐来，大家上伯利恒
来朝见圣婴，天使王已降生

Chorus:
齐来虔诚同崇拜
齐来虔诚同崇拜
齐来虔诚同崇拜，主基督

Verse 2:
由上主的上主，光明的光明
虚心并不嫌童贞女胎中生
真主的真主，是生成，非造成

Chorus:
齐来虔诚同崇拜
齐来虔诚同崇拜
齐来虔诚同崇拜，主基督

_

Follow us on Instagram: htbbchurch
#圣诞诗歌 #圣诞颂歌 #HTBB敬拜
"""
DETAILS = {"title": TITLE, "description": DESCRIPTION}
SONG = {"title": "Song", "language": "en", "sections": [{"type": "Verse", "number": 1, "lines": ["a line"]}]}


class YouTubeSourceTests(unittest.TestCase):
    def convert(self, *, captions=None, details=None, song=SONG, **form):
        """Call the endpoint with YouTube and Claude replaced. An exception instance is raised."""
        def result(value):
            return {"side_effect": value} if isinstance(value, Exception) else {"return_value": value}

        with patch.object(main, "_get_youtube_transcript", **result(captions)), \
                patch.object(main, "_get_youtube_details", **result(details)) as self.details, \
                patch.object(main, "_structure_transcript_with_claude", **result(song)) as self.claude:
            return TestClient(main.app).post("/api/convert-youtube", data={"urls": URL, **form})

    def test_default_sends_description_and_captions(self):
        resp = self.convert(captions="misheard words", details=DETAILS)
        self.assertEqual(resp.status_code, 200)
        sent = self.claude.call_args.args[0]
        for expected in (TITLE, "齐来宗主信徒", "misheard words"):
            self.assertIn(expected, sent)
        self.assertNotIn("X-YouTube-Description-Unavailable", resp.headers)

    def test_auto_works_without_captions(self):
        resp = self.convert(captions=ValueError("none"), details=DETAILS)
        self.assertEqual(resp.status_code, 200)
        self.assertNotIn("<captions>", self.claude.call_args.args[0])

    def test_auto_reports_unreadable_description(self):
        resp = self.convert(captions="some words", details=ValueError("blocked"))
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.headers["X-YouTube-Description-Unavailable"], "true")

    def test_transcript_mode_reads_description_only_as_fallback(self):
        self.convert(captions="some words", source="transcript")
        self.details.assert_not_called()
        resp = self.convert(captions=ValueError("none"), details=DETAILS, source="transcript")
        self.assertEqual(resp.status_code, 200)
        self.assertIn("齐来宗主信徒", self.claude.call_args.args[0])

    def test_nothing_readable_gives_both_reasons(self):
        resp = self.convert(captions=ValueError("no captions"), details=ValueError("blocked"))
        self.assertEqual(resp.status_code, 422)
        self.assertIn("no captions", resp.json()["detail"])
        self.assertIn("blocked", resp.json()["detail"])

    def test_no_lyrics_is_an_error_not_an_empty_deck(self):
        resp = self.convert(
            captions=ValueError("none"),
            details={"title": "Sunday service", "description": "Join us at 9am"},
            song={"title": None, "language": "en", "sections": []},
        )
        self.assertEqual(resp.status_code, 422)
        self.assertIn("No lyrics were found", resp.json()["detail"])

    def test_labeled_description_is_read_locally_when_model_is_blocked(self):
        resp = self.convert(
            captions=ValueError("none"),
            details=DETAILS,
            song=RuntimeError("Output blocked by content filtering policy"),
        )
        self.assertEqual(resp.status_code, 200)
        slides = Presentation(BytesIO(resp.content)).slides
        text = "\n".join(shape.text_frame.text for slide in slides for shape in slide.shapes if shape.has_text_frame)
        self.assertEqual(len(slides), 3)
        self.assertIn("齐来宗主信徒，快乐又欢欣", text)
        for noise in ("http", "Instagram", "#", "取自2021年"):
            self.assertNotIn(noise, text)

    def test_other_model_errors_are_not_hidden(self):
        resp = self.convert(captions=ValueError("none"), details=DETAILS, song=RuntimeError("overloaded"))
        self.assertEqual(resp.status_code, 422)

    def test_label_styles(self):
        sections = main._parse_labeled_sections("[Verse 1]\na\n\nb\n副歌：\nc\nPre-Chorus\nd\n桥段\ne\n曲: Someone\nf")
        self.assertEqual(
            [(s["type"], s["number"], s["lines"]) for s in sections],
            [("Verse", 1, ["a", "b"]), ("Chorus", None, ["c"]), ("Pre-Chorus", None, ["d"]), ("Bridge", None, ["e"])],
        )


if __name__ == "__main__":
    unittest.main()
