"""Application Configuration v3.0 PRO — Unlimited Pages + Password Protection."""

from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent  # backend/
PROJECT_ROOT = BASE_DIR.parent                     # khmer-ai-suite/
FRONTEND_DIR = PROJECT_ROOT / "frontend"
FONTS_DIR = BASE_DIR / "fonts"
TEMPLATES_DIR = BASE_DIR / "templates"
OUTPUTS_DIR = BASE_DIR / "outputs"
UPLOADS_DIR = BASE_DIR / "uploads"

for _d in (FONTS_DIR, TEMPLATES_DIR, OUTPUTS_DIR, UPLOADS_DIR):
    _d.mkdir(parents=True, exist_ok=True)


class Settings:
    """Runtime settings — unlimited pages/documents, password protected."""

    APP_PASSWORD: str = os.getenv("APP_PASSWORD", "Mohanorkor@108")
    AUTH_SECRET: str = os.getenv("AUTH_SECRET", "khmer-ai-studio-mohanorkor-secret-v3")

    GEMINI_API_KEY: str = os.getenv("GEMINI_API_KEY", "")
    GEMINI_MODEL: str = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
    OPENAI_API_KEY: str = os.getenv("OPENAI_API_KEY", "")
    OPENAI_BASE_URL: str = os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1")
    OPENAI_MODEL: str = os.getenv("OPENAI_MODEL", "gpt-4o-mini")
    OPENROUTER_API_KEY: str = os.getenv("OPENROUTER_API_KEY", "")
    OPENROUTER_MODEL: str = os.getenv("OPENROUTER_MODEL", "google/gemini-2.0-flash-exp:free")
    OLLAMA_BASE_URL: str = os.getenv("OLLAMA_BASE_URL", "http://localhost:11434")
    OLLAMA_MODEL: str = os.getenv("OLLAMA_MODEL", "qwen2.5:7b")

    # Practically unlimited upload size (500 MB) for textbooks & large PDFs
    MAX_UPLOAD_MB: int = int(os.getenv("MAX_UPLOAD_MB", "500"))


settings = Settings()
