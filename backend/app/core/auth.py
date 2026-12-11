"""
Password Authentication & HMAC Session Security
===============================================
Protects all API & file-download endpoints with password `Mohanorkor@108`
(overridable via APP_PASSWORD env var) using constant-time verification and
HMAC-SHA256 signed session tokens (works seamlessly via HttpOnly cookie OR
X-Auth-Token header across PC & Mobile browsers).
"""

from __future__ import annotations

import hashlib
import hmac
import time
from typing import Optional

from fastapi import HTTPException, Request

from ..config import settings

SESSION_COOKIE_NAME = "khmer_ai_session"
SESSION_TTL_SECONDS = 60 * 60 * 24 * 30  # 30 days convenience for personal PC & Phone


def verify_password(plain_password: str) -> bool:
    return hmac.compare_digest((plain_password or "").strip(), settings.APP_PASSWORD)


def create_session_token() -> str:
    ts = str(int(time.time()))
    sig = hmac.new(
        settings.AUTH_SECRET.encode("utf-8"),
        f"authorized:{ts}:{settings.APP_PASSWORD}".encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()
    return f"{ts}.{sig}"


def validate_session_token(token: Optional[str]) -> bool:
    if not token or "." not in token:
        return False
    parts = token.split(".", 1)
    if len(parts) != 2:
        return False
    ts_str, provided_sig = parts
    try:
        ts = int(ts_str)
    except ValueError:
        return False
    if (time.time() - ts) > SESSION_TTL_SECONDS or ts > time.time() + 300:
        return False
    expected_sig = hmac.new(
        settings.AUTH_SECRET.encode("utf-8"),
        f"authorized:{ts_str}:{settings.APP_PASSWORD}".encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()
    return hmac.compare_digest(provided_sig, expected_sig)


def extract_token_from_request(request: Request) -> Optional[str]:
    """Return the first cryptographically valid token across cookie, headers, or query param."""
    candidates: list[Optional[str]] = [
        request.cookies.get(SESSION_COOKIE_NAME),
        request.headers.get("X-Auth-Token"),
    ]
    auth_hdr = request.headers.get("Authorization", "")
    if auth_hdr.lower().startswith("bearer "):
        candidates.append(auth_hdr[7:].strip())
    candidates.append(request.query_params.get("token"))

    first_non_empty: Optional[str] = None
    for tok in candidates:
        if tok:
            if first_non_empty is None:
                first_non_empty = tok
            if validate_session_token(tok):
                return tok
    return first_non_empty


def require_auth(request: Request) -> None:
    """FastAPI dependency enforcing valid authenticated session."""
    tok = extract_token_from_request(request)
    if not validate_session_token(tok):
        raise HTTPException(
            status_code=401,
            detail="សូមបញ្ចូលពាក្យសម្ងាត់ជាមុនសិន ដើម្បីប្រើប្រាស់កម្មវិធីនេះ!",
        )
