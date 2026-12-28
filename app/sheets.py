"""Song sheets: one PDF per song, uploaded by admins and opened from the song's button."""
from __future__ import annotations

import json
import unicodedata
from io import BytesIO
from pathlib import PurePath
from urllib.parse import quote
from zipfile import BadZipFile, ZipFile

import fitz
from fastapi import APIRouter, Depends, File, HTTPException, Request, UploadFile
from fastapi.responses import Response
from pydantic import BaseModel, Field, TypeAdapter, ValidationError
from sqlalchemy import Engine, delete, insert, select, update

from app.access import current_role, require_admin, require_reader
from app.library import get_engine, song_keys, song_sheets, songs
from app.song_history import title_key

MANIFEST = "sheets.json"
_MAX_UPLOAD_BYTES = 50 * 1024 * 1024
_MAX_PDF_BYTES = 20 * 1024 * 1024

router = APIRouter()
admin = APIRouter(prefix="/api/admin", dependencies=[Depends(require_admin)])


class PackEntry(BaseModel):
    """One line of a pack's sheets.json. Several entries may share a file."""
    file: str
    title: str
    admin_only: bool = False
    note: str = Field(default="", max_length=300)


@router.get("/api/library/songs/{song_id}/sheet", dependencies=[Depends(require_reader)])
def open_sheet(song_id: int, request: Request, engine: Engine = Depends(get_engine)) -> Response:
    query = (
        select(songs.c.title, song_sheets.c.pdf)
        .join(song_sheets, song_sheets.c.song_id == songs.c.id)
        .where(songs.c.id == song_id)
    )
    if current_role(request) != "admin":
        query = query.where(song_sheets.c.admin_only.is_(False))
    with engine.connect() as conn:
        sheet = conn.execute(query).first()
    if not sheet:
        raise HTTPException(status_code=404, detail="This song has no song sheet yet.")
    return Response(sheet.pdf, media_type="application/pdf", headers={
        "Content-Disposition": f"inline; filename*=UTF-8''{quote(sheet.title, safe='')}.pdf",
        "Cache-Control": "private, no-cache",  # an admin may restrict or replace it
        "X-Content-Type-Options": "nosniff",
    })


@admin.post("/sheets")
def upload_sheets(file: UploadFile = File(...), engine: Engine = Depends(get_engine)) -> dict:
    """Save a pack (.zip with a sheets.json), or a single .pdf named after its song."""
    content = file.file.read(_MAX_UPLOAD_BYTES + 1)
    if len(content) > _MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail="The file is larger than 50 MB.")
    if content.startswith(b"%PDF"):
        # macOS sends file names with accents split off; compose them like typed titles.
        title = unicodedata.normalize("NFC", PurePath(file.filename or "").stem)
        entries, pdfs = [PackEntry(file="", title=title)], {"": content}
    else:
        entries, pdfs = _read_pack(content)
    for name, pdf in pdfs.items():
        _check_pdf(name or file.filename, pdf)

    saved, unmatched = set(), []
    with engine.begin() as conn:
        song_ids = {key: song_id for key, song_id in conn.execute(select(song_keys))}
        for entry in entries:
            song_id = song_ids.get(title_key(entry.title)[:300])
            if song_id is None:
                unmatched.append(entry.title)
                continue
            pdf = pdfs[entry.file]
            is_song = song_sheets.c.song_id == song_id
            saved.add(song_id)
            if conn.scalar(select(song_sheets.c.pdf).where(is_song)) == pdf:
                continue  # the same sheet again: keep who the admin lets open it
            conn.execute(delete(song_sheets).where(is_song))
            conn.execute(insert(song_sheets).values(
                song_id=song_id, pdf=pdf, admin_only=entry.admin_only, note=entry.note,
            ))
    return {"saved": len(saved), "unmatched": unmatched}


def _read_pack(content: bytes) -> tuple[list[PackEntry], dict[str, bytes]]:
    try:
        with ZipFile(BytesIO(content)) as pack:
            entries = TypeAdapter(list[PackEntry]).validate_python(json.loads(pack.read(MANIFEST)))
            names = {entry.file for entry in entries}
            for name in names:
                if pack.getinfo(name).file_size > _MAX_PDF_BYTES:
                    raise HTTPException(status_code=413, detail=f"{name} is larger than 20 MB.")
            return entries, {name: pack.read(name) for name in names}
    except (BadZipFile, KeyError, UnicodeDecodeError, json.JSONDecodeError, ValidationError) as exc:
        raise HTTPException(
            status_code=400, detail="This is not a PDF or a complete song sheet pack.",
        ) from exc


def _check_pdf(name: str | None, pdf: bytes) -> None:
    try:
        with fitz.open(stream=pdf, filetype="pdf") as doc:
            readable = doc.page_count > 0 and not doc.needs_pass
    except (RuntimeError, ValueError):
        readable = False
    if not readable:
        raise HTTPException(status_code=400, detail=f"{name} is not a readable PDF.")


class SheetEdit(BaseModel):
    admin_only: bool


@admin.put("/songs/{song_id}/sheet")
def edit_sheet(song_id: int, edit: SheetEdit, engine: Engine = Depends(get_engine)) -> dict:
    with engine.begin() as conn:
        changed = conn.execute(
            update(song_sheets).where(song_sheets.c.song_id == song_id)
            .values(admin_only=edit.admin_only)
        ).rowcount
    if not changed:
        raise HTTPException(status_code=404, detail="This song has no song sheet yet.")
    return {"ok": True}


@admin.delete("/songs/{song_id}/sheet")
def remove_sheet(song_id: int, engine: Engine = Depends(get_engine)) -> dict:
    with engine.begin() as conn:
        conn.execute(delete(song_sheets).where(song_sheets.c.song_id == song_id))
    return {"ok": True}


router.include_router(admin)
