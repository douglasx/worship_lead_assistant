"""The church song library: stored songs, service dates and sermons."""
from __future__ import annotations

import os
from collections import defaultdict
from datetime import date
from difflib import SequenceMatcher
from functools import lru_cache
from itertools import combinations
from threading import Lock
from typing import Literal

from fastapi import APIRouter, Depends, File, HTTPException, Request, UploadFile
from pydantic import BaseModel, Field
from sqlalchemy import (
    Boolean, Column, Connection, Date, Engine, ForeignKey, Integer, LargeBinary, MetaData, String,
    Table, Text, create_engine, delete, event, func, insert, select, update,
)

from app.access import current_role, require_admin, require_reader
from app.song_history import normalize, parse_workbook, title_key

_MAX_WORKBOOK_BYTES = 10 * 1024 * 1024
_SIMILAR = 0.8
_SERMONS_PER_SONG = 3

metadata = MetaData()

songs = Table(
    "songs", metadata,
    Column("id", Integer, primary_key=True),
    Column("title", String(300), nullable=False),
    Column("link", Text, nullable=False, default=""),
    Column("style", String(20)),  # classical, modern, or not decided yet
)
# Every spelling points at one song, so merged duplicates stay merged after an import.
song_keys = Table(
    "song_keys", metadata,
    Column("key", String(300), primary_key=True),
    Column("song_id", ForeignKey("songs.id", ondelete="CASCADE"), nullable=False, index=True),
)
services = Table(
    "services", metadata,
    Column("day", Date, primary_key=True),
    Column("sermon_title", Text, nullable=False, default=""),
    Column("scripture", Text, nullable=False, default=""),
    Column("message", Text, nullable=False, default=""),
)
service_songs = Table(
    "service_songs", metadata,
    Column("day", ForeignKey("services.day", ondelete="CASCADE"), primary_key=True),
    Column("song_id", ForeignKey("songs.id", ondelete="CASCADE"), primary_key=True, index=True),
    Column("position", Integer, nullable=False),
)
# The PDFs are large, so queries that list songs must not select the pdf column.
song_sheets = Table(
    "song_sheets", metadata,
    Column("song_id", ForeignKey("songs.id", ondelete="CASCADE"), primary_key=True),
    Column("pdf", LargeBinary, nullable=False),
    Column("admin_only", Boolean, nullable=False, default=False),
    Column("note", Text, nullable=False, default=""),  # why its licence needs a look, if it does
)


_engine_lock = Lock()


@lru_cache(maxsize=1)
def _engine_for(url: str) -> Engine:
    # Railway hands out postgres:// or postgresql://; name the installed driver.
    for prefix in ("postgresql://", "postgres://"):
        if url.startswith(prefix):
            url = "postgresql+psycopg://" + url.removeprefix(prefix)
    engine = create_engine(url, pool_pre_ping=True)
    if engine.dialect.name == "sqlite":
        event.listen(engine, "connect", lambda conn, _: conn.execute("PRAGMA foreign_keys=ON"))
    metadata.create_all(engine)
    return engine


def get_engine() -> Engine:
    url = os.environ.get("DATABASE_URL", "")
    if not url:
        raise HTTPException(status_code=503, detail="The song library has no database yet.")
    with _engine_lock:  # so that two first requests don't both create the tables
        return _engine_for(url)


router = APIRouter()


# ── For everyone ─────────────────────────────────────────────────────────────

@router.get("/api/library/songs", dependencies=[Depends(require_reader)])
def list_songs(request: Request, q: str = "", engine: Engine = Depends(get_engine)) -> dict:
    """List songs whose title, or a sermon they were sung with, contains the query."""
    with engine.connect() as conn:
        rows = conn.execute(
            select(songs, func.max(service_songs.c.day).label("last_sung"))
            .outerjoin(service_songs, service_songs.c.song_id == songs.c.id)
            .group_by(songs.c.id)
        ).mappings().all()
        keys = conn.execute(select(song_keys)).all()
        sermons = conn.execute(
            select(service_songs.c.song_id, services)
            .join(services, services.c.day == service_songs.c.day)
            .order_by(services.c.day)
        ).mappings().all()
        sheets = _sheet_song_ids(conn, request)

    query = normalize(q)
    names: dict[int, list[str]] = defaultdict(list)
    for key, song_id in keys:
        names[song_id].append(key)
    matched_sermons = {}
    if query:
        for row in sermons:
            text = (row["sermon_title"], row["scripture"], row["message"])
            if any(query in normalize(part) for part in text):
                matched_sermons[row["song_id"]] = _service_json(row)

    found = []
    for row in rows:
        in_title = any(query in name for name in [normalize(row["title"]), *names[row["id"]]])
        if in_title or row["id"] in matched_sermons:
            found.append({
                "id": row["id"], "title": row["title"], "link": row["link"],
                "style": row["style"], "last_sung": row["last_sung"],
                "sheet": row["id"] in sheets,
                "sermon": None if in_title else matched_sermons[row["id"]],
            })
    # Title matches come first, then the most recently sung.
    found.sort(key=lambda s: (s["sermon"] is None, s["last_sung"] or date.min), reverse=True)
    return {"songs": found}


@router.get("/api/library/songs/{song_id}", dependencies=[Depends(require_reader)])
def song_history(song_id: int, engine: Engine = Depends(get_engine)) -> dict:
    with engine.connect() as conn:
        song = conn.execute(select(songs).where(songs.c.id == song_id)).mappings().first()
        if not song:
            raise HTTPException(status_code=404, detail="Song not found.")
        rows = conn.execute(
            select(services)
            .join(service_songs, service_songs.c.day == services.c.day)
            .where(service_songs.c.song_id == song_id)
            .order_by(services.c.day.desc())
        ).mappings().all()
    return {**song, "services": [_service_json(row) for row in rows]}


def song_catalog(style: str | None = None) -> list[dict]:
    """List every song with its latest sermons, or nothing while there is no library."""
    if not os.environ.get("DATABASE_URL"):
        return []
    query = (
        select(songs, services)
        .outerjoin(service_songs, service_songs.c.song_id == songs.c.id)
        .outerjoin(services, services.c.day == service_songs.c.day)
        .order_by(songs.c.id, services.c.day.desc())
    )
    if style:
        query = query.where(songs.c.style == style)
    catalog: dict[int, dict] = {}
    with get_engine().connect() as conn:
        for row in conn.execute(query).mappings():
            song = catalog.setdefault(row["id"], {
                "id": row["id"], "title": row["title"], "link": row["link"],
                "style": row["style"], "last_sung": row["day"], "sermons": [],
            })
            sermon = [row["scripture"], row["sermon_title"], row["message"]]
            if any(sermon) and len(song["sermons"]) < _SERMONS_PER_SONG:
                song["sermons"].append(" ".join(filter(None, sermon)))
    return list(catalog.values())


def _sheet_song_ids(conn: Connection, request: Request) -> set[int]:
    query = select(song_sheets.c.song_id)
    if current_role(request) != "admin":
        query = query.where(song_sheets.c.admin_only.is_(False))
    return set(conn.scalars(query))


def sheet_song_ids(request: Request) -> set[int]:
    """Return the songs whose sheet this visitor may open."""
    if not os.environ.get("DATABASE_URL"):
        return set()
    with get_engine().connect() as conn:
        return _sheet_song_ids(conn, request)


def save_styles(styles: dict[int, str]) -> int:
    """Label songs that have no style yet, and return how many were labelled."""
    with get_engine().begin() as conn:
        return sum(
            conn.execute(
                update(songs).where(songs.c.id == song_id, songs.c.style.is_(None))
                .values(style=style)
            ).rowcount
            for song_id, style in styles.items()
        )


def _service_json(row) -> dict:
    return {
        "day": row["day"], "sermon_title": row["sermon_title"],
        "scripture": row["scripture"], "message": row["message"],
    }


# ── For admins ───────────────────────────────────────────────────────────────

admin = APIRouter(prefix="/api/admin", dependencies=[Depends(require_admin)])


@admin.get("/most-sung")
def most_sung(
    start: date | None = None, end: date | None = None, engine: Engine = Depends(get_engine),
) -> dict:
    """Count the service dates each song was sung on, within an optional date range."""
    times = func.count().label("times")
    in_range = []
    if start:
        in_range.append(service_songs.c.day >= start)
    if end:
        in_range.append(service_songs.c.day <= end)
    with engine.connect() as conn:
        rows = conn.execute(
            select(songs, times, func.max(service_songs.c.day).label("last_sung"))
            .join(service_songs, service_songs.c.song_id == songs.c.id)
            .where(*in_range)
            .group_by(songs.c.id)
            .order_by(times.desc(), func.max(service_songs.c.day).desc(), songs.c.id)
        ).mappings().all()
        service_count = conn.scalar(
            select(func.count(service_songs.c.day.distinct())).where(*in_range)
        )
        sheets = {
            row["song_id"]: {"admin_only": row["admin_only"], "note": row["note"]}
            for row in conn.execute(
                select(song_sheets.c.song_id, song_sheets.c.admin_only, song_sheets.c.note)
            ).mappings()
        }
    return {
        "services": service_count,
        "songs": [{**row, "sheet": sheets.get(row["id"])} for row in rows],
    }


@admin.get("/similar-songs")
def similar_songs(engine: Engine = Depends(get_engine)) -> dict:
    """Suggest pairs whose titles differ by about one character, for an admin to judge."""
    with engine.connect() as conn:
        rows = conn.execute(select(songs.c.id, songs.c.title).order_by(songs.c.title)).all()
    named = [(song_id, title, title_key(title)) for song_id, title in rows]
    pairs = []
    for (id_a, title_a, key_a), (id_b, title_b, key_b) in combinations(named, 2):
        if min(len(key_a), len(key_b)) < 4:
            continue
        matcher = SequenceMatcher(None, key_a, key_b)
        if matcher.real_quick_ratio() >= _SIMILAR and matcher.quick_ratio() >= _SIMILAR \
                and matcher.ratio() >= _SIMILAR:
            pairs.append([{"id": id_a, "title": title_a}, {"id": id_b, "title": title_b}])
    return {"pairs": pairs}


@admin.post("/import")
def import_history(file: UploadFile = File(...), engine: Engine = Depends(get_engine)) -> dict:
    """Replace the service history with the workbook's, keeping admins' song edits."""
    content = file.file.read(_MAX_WORKBOOK_BYTES + 1)
    if len(content) > _MAX_WORKBOOK_BYTES:
        raise HTTPException(status_code=413, detail="The workbook is larger than 10 MB.")
    try:
        history = parse_workbook(content)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    if not history.plays:
        raise HTTPException(status_code=400, detail="The workbook lists no songs.")

    with engine.begin() as conn:
        song_ids = {key: song_id for key, song_id in conn.execute(select(song_keys))}
        links: dict[int, str] = {}
        plays: dict[tuple[date, int], int] = {}
        for position, (day, title, link) in enumerate(sorted(history.plays, key=lambda p: p[0])):
            key = title_key(title)[:300]
            if key not in song_ids:
                song_ids[key] = conn.execute(
                    insert(songs).values(title=title[:300])
                ).inserted_primary_key[0]
                conn.execute(insert(song_keys).values(key=key, song_id=song_ids[key]))
            song_id = song_ids[key]
            plays.setdefault((day, song_id), position)
            if link:
                links[song_id] = link  # the most recent service wins

        conn.execute(delete(service_songs))
        conn.execute(delete(services))
        days = sorted({day for day, _ in plays} | set(history.sermons))
        conn.execute(insert(services), [
            dict(zip(("day", "sermon_title", "scripture", "message"),
                     (day, *history.sermons.get(day, ("", "", "")))))
            for day in days
        ])
        conn.execute(insert(service_songs), [
            {"day": day, "song_id": song_id, "position": position}
            for (day, song_id), position in plays.items()
        ])
        for song_id, link in links.items():
            conn.execute(update(songs).where(songs.c.id == song_id).values(link=link))
        # A title corrected in the workbook leaves its old spelling behind.
        conn.execute(delete(songs).where(songs.c.id.not_in(select(service_songs.c.song_id))))
        song_count = conn.scalar(select(func.count()).select_from(songs))

    return {
        "services": len({day for day, _ in plays}), "songs": song_count,
        "sermons": len(history.sermons), "first_day": days[0], "last_day": days[-1],
        "warnings": history.warnings,
    }


class SongEdit(BaseModel):
    title: str = Field(min_length=1, max_length=300)
    style: Literal["classical", "modern"] | None = None


@admin.put("/songs/{song_id}")
def edit_song(song_id: int, edit: SongEdit, engine: Engine = Depends(get_engine)) -> dict:
    title = edit.title.strip()
    if not title:
        raise HTTPException(status_code=400, detail="The title is empty.")
    with engine.begin() as conn:
        changed = conn.execute(
            update(songs).where(songs.c.id == song_id).values(title=title, style=edit.style)
        ).rowcount
    if not changed:
        raise HTTPException(status_code=404, detail="Song not found.")
    return {"ok": True}


class SongMerge(BaseModel):
    into: int


@admin.post("/songs/{song_id}/merge")
def merge_song(song_id: int, merge: SongMerge, engine: Engine = Depends(get_engine)) -> dict:
    """Move a duplicate's spellings, service dates and sheet to another song, then remove it."""
    if song_id == merge.into:
        raise HTTPException(status_code=400, detail="Choose a different song to merge into.")
    with engine.begin() as conn:
        found = conn.scalar(
            select(func.count()).select_from(songs).where(songs.c.id.in_([song_id, merge.into]))
        )
        if found != 2:
            raise HTTPException(status_code=404, detail="Song not found.")
        shared_days = select(service_songs.c.day).where(service_songs.c.song_id == merge.into)
        conn.execute(delete(service_songs).where(
            service_songs.c.song_id == song_id, service_songs.c.day.in_(shared_days)
        ))
        moved = [service_songs, song_keys]
        if not conn.scalar(
            select(song_sheets.c.song_id).where(song_sheets.c.song_id == merge.into)
        ):
            moved.append(song_sheets)
        for table in moved:
            conn.execute(
                update(table).where(table.c.song_id == song_id).values(song_id=merge.into)
            )
        conn.execute(delete(songs).where(songs.c.id == song_id))
    return {"ok": True}


router.include_router(admin)
