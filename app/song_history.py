"""Read the church's song history workbook: services, songs sung, and sermons."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from functools import lru_cache
from io import BytesIO
from zipfile import BadZipFile

from opencc import OpenCC
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

_TO_SIMPLIFIED = OpenCC("t2s")
_VARIANTS = str.maketrans({"祢": "你", "袮": "你", "妳": "你", "祂": "他", "著": "着"})
_BRACKETED = re.compile(r"[（(【\[].*?[)）】\]]")
_RUNNING_TIME = re.compile(r"\s\d{1,2}[:：]\d\d.*$")
# Numbers are dropped from Chinese titles, but 诗篇23 and 诗篇139 are different songs.
_CHINESE = re.compile(r"诗篇\d+|[\u3400-\u9fff]")
_VIDEO_LINK = re.compile(r"^https?://(?:[\w-]+\.)*(?:youtube\.com/(?:watch|shorts|live)|youtu\.be/)\S+$")


@lru_cache(maxsize=8192)
def normalize(text: str) -> str:
    """Fold Traditional/Simplified, 祢/你, case, spacing and punctuation."""
    text = unicodedata.normalize("NFKC", text).lower()
    text = _TO_SIMPLIFIED.convert(text).translate(_VARIANTS)
    return re.sub(r"[\W_]", "", text)


def title_key(title: str) -> str:
    """Return the same key for different spellings of one song title."""
    bare = _RUNNING_TIME.sub("", _BRACKETED.sub(" ", title))
    # A title that is only a bracketed note still needs a key.
    text = normalize(bare) or normalize(title)
    chinese = "".join(_CHINESE.findall(text))
    # "十架 The Cross" and "十架" are one song, so English is ignored beside Chinese.
    return chinese if len(chinese) >= 2 else text


@dataclass
class SongHistory:
    # (service date, title as typed, video link), once per song and date, in service order
    plays: list[tuple[date, str, str]] = field(default_factory=list)
    # service date -> title, scripture, message
    sermons: dict[date, tuple[str, str, str]] = field(default_factory=dict)
    # dates worth a second look, each with the reason
    warnings: list[dict[str, str]] = field(default_factory=list)


def _as_date(value: object) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    return value if isinstance(value, date) else None


def _text(row: tuple, index: int) -> str:
    value = row[index] if index < len(row) else None
    return "" if value is None else re.sub(r"[\s\u200b]+", " ", str(value)).strip()


def parse_workbook(content: bytes) -> SongHistory:
    """Read the song tab and the sermon tab, found by their column headings."""
    try:
        workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    except (BadZipFile, InvalidFileException, KeyError, OSError, ValueError) as exc:
        raise ValueError("This file is not a readable .xlsx workbook.") from exc

    history = SongHistory()
    has_songs = False
    for sheet in workbook.worksheets:
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, ())
        names = [_text(header, i).lower() for i in range(len(header))]
        if "date" not in names:
            continue
        if "songs" in names:
            has_songs = True
            _read_songs(rows, names, history)
        elif "sermon title" in names:
            _read_sermons(rows, names, history)
    if not has_songs:
        raise ValueError('No tab with the columns "Date" and "Songs" was found.')

    song_dates = {day for day, _, _ in history.plays}
    for day in sorted(song_dates | set(history.sermons)):
        if day.weekday() != 6:
            history.warnings.append({"date": day.isoformat(), "reason": "not_sunday"})
        if day not in song_dates:
            history.warnings.append({"date": day.isoformat(), "reason": "no_songs"})
    return history


def _read_songs(rows, names: list[str], history: SongHistory) -> None:
    date_col, song_col = names.index("date"), names.index("songs")
    link_col = names.index("link") if "link" in names else len(names)
    seen: set[tuple[date, str]] = set()
    day = None
    for row in rows:
        # A blank date continues the service above it.
        day = _as_date(row[date_col] if date_col < len(row) else None) or day
        title = _RUNNING_TIME.sub("", _text(row, song_col))
        key = title_key(title)
        if day is None or not key or (day, key) in seen:
            continue
        seen.add((day, key))
        link = _text(row, link_col)
        history.plays.append((day, title, link if _VIDEO_LINK.match(link) else ""))


def _read_sermons(rows, names: list[str], history: SongHistory) -> None:
    date_col, title_col = names.index("date"), names.index("sermon title")
    scripture_col = names.index("scripture") if "scripture" in names else len(names)
    message_col = next((i for i, n in enumerate(names) if "message" in n), len(names))
    for row in rows:
        day = _as_date(row[date_col] if date_col < len(row) else None)
        sermon = (_text(row, title_col), _text(row, scripture_col), _text(row, message_col))
        if day and any(sermon):
            history.sermons[day] = sermon
