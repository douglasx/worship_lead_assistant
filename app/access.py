"""Shared-password access.

ADMIN_PASSWORD opens the admin pages. The song library is open to anyone with the
link unless LIBRARY_PASSWORD is set; then coworkers need that password too.
"""
from __future__ import annotations

import hashlib
import hmac
import os
import time
from collections import deque
from functools import lru_cache

from fastapi import APIRouter, HTTPException, Request, Response
from pydantic import BaseModel

_COOKIE = "library_session"
_SESSION_SECONDS = 30 * 24 * 3600
_MAX_FAILURES = 20
_FAILURE_WINDOW_SECONDS = 300

_PASSWORD_ENV = {"admin": "ADMIN_PASSWORD", "reader": "LIBRARY_PASSWORD"}
_failures: deque[float] = deque()

router = APIRouter(prefix="/api/access")


def _password(role: str) -> str:
    return os.environ.get(_PASSWORD_ENV[role], "")


@lru_cache(maxsize=4)
def _signing_key(role: str, password: str) -> bytes:
    # Derived from the role's own password, so changing it signs everyone out.
    # scrypt keeps a leaked cookie from being used to guess the password quickly.
    return hashlib.scrypt(password.encode(), salt=f"library:{role}".encode(), n=2**14, r=8, p=1)


def _sign(role: str, expires: str) -> str:
    key = _signing_key(role, _password(role))
    return hmac.new(key, f"{role}.{expires}".encode(), hashlib.sha256).hexdigest()


def current_role(request: Request) -> str | None:
    """Return "admin", "reader" or None for the request's session cookie."""
    role, _, rest = request.cookies.get(_COOKIE, "").partition(".")
    expires, _, signature = rest.partition(".")
    if role not in _PASSWORD_ENV or not _password(role) or not expires.isdecimal():
        return None
    if not hmac.compare_digest(signature.encode(), _sign(role, expires).encode()):
        return None
    return role if int(expires) > time.time() else None


def require_admin(request: Request) -> None:
    if not _password("admin"):
        raise HTTPException(status_code=503, detail="No admin password has been set yet.")
    if current_role(request) != "admin":
        raise HTTPException(status_code=401, detail="Please enter the admin password.")


def require_reader(request: Request) -> None:
    if _password("reader") and current_role(request) is None:
        raise HTTPException(status_code=401, detail="Please enter the library password.")


class SignIn(BaseModel):
    password: str


@router.get("")
def access_status(request: Request) -> dict:
    return {"role": current_role(request), "admin_ready": bool(_password("admin"))}


@router.post("")
def sign_in(body: SignIn, request: Request, response: Response) -> dict:
    now = time.time()
    while _failures and _failures[0] < now - _FAILURE_WINDOW_SECONDS:
        _failures.popleft()
    if len(_failures) >= _MAX_FAILURES:
        raise HTTPException(status_code=429, detail="Too many tries. Please wait five minutes.")

    for role in _PASSWORD_ENV:
        expected = _password(role)
        if expected and hmac.compare_digest(body.password.encode(), expected.encode()):
            expires = str(int(now) + _SESSION_SECONDS)
            response.set_cookie(
                _COOKIE, f"{role}.{expires}.{_sign(role, expires)}",
                max_age=_SESSION_SECONDS, httponly=True, samesite="strict",
                secure=request.headers.get("x-forwarded-proto", request.url.scheme) == "https",
            )
            return {"role": role}
    _failures.append(now)
    raise HTTPException(status_code=401, detail="That password is not right.")


@router.delete("")
def sign_out(response: Response) -> dict:
    response.delete_cookie(_COOKIE)
    return {"role": None}
