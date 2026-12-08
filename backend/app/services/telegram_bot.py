"""
Khmer AI Studio — Full 8-Module Telegram Bot Controller (v10.0 PRO MAX)
======================================================================
100% Free Forever • Works over Wi-Fi & 4G/5G anywhere in the world!
Zero extra dependencies (uses httpx async long-polling against official Telegram Bot API).

Supported Direct Telegram Workflows (PC & Mobile):
  1. 📊 បង្កើតស្លាយខ្មែរ (.pptx)       — Send topic or upload Word/PDF -> receive animated .pptx
  2. 📄 PDF ខ្មែរ → Word (.docx)      — Upload Khmer PDF -> 300 DPI OCR -> receive .docx
  3. 🌐 PDF អង់គ្លេស → Word ខ្មែរ     — Upload English PDF -> 3-Pass Translation -> receive .docx
  4. 🎞️ PDF អង់គ្លេស → PPTX ខ្មែរ     — Upload English PDF -> receive Khmer .pptx
  5. ✍️ កែអក្ខរាវិរុទ្ធ (ខ្មែរ/EN)     — Send text or file -> Chuon Nath proofread + .docx
  6. 📋 សង្ខេបរបាយការណ៍              — Send text or file -> 4-part executive summary + .docx
  7. 📝 ចេញវិញ្ញាសា ៣ ផ្នែក          — Send lesson / upload file (+ caption as Custom Prompt!) -> 3-Part Exam .docx
  8. ✉️ បកប្រែ & ឆ្លើយ E-mail         — Paste incoming email -> Khmer translation + Diplomatic Reply
  9. 🔧 ជួសជុលអក្សរលោតជើង           — Paste broken Khmer -> Instant Unicode repair

Security: Password-protected via `/login Mohanorkor@108` (saved persistently per authorized chat_id).
"""

from __future__ import annotations

import asyncio
import json
import os
from pathlib import Path
from typing import Any, Optional

import httpx

from ..config import BASE_DIR, OUTPUTS_DIR
from ..core.auth import verify_password
from ..models.schemas import AIProviderConfig, SlideGenerationRequest
from .email_architect import translate_and_reply_email
from .khmer_editor_summarizer import run_khmer_editor_or_summarizer
from .pdf_en_to_docx_km import convert_english_pdf_to_khmer_docx
from .pdf_to_docx import convert_khmer_pdf_to_docx
from .pdf_to_khmer_pptx import convert_english_pdf_to_khmer_pptx
from .slide_generator import generate_khmer_slides

BOT_CONFIG_PATH = BASE_DIR / "telegram_bot_config.json"

MENU_BUTTONS: list[list[str]] = [
    ["📊 បង្កើតស្លាយខ្មែរ", "📝 ចេញវិញ្ញាសា ៣ ផ្នែក"],
    ["📄 PDF ខ្មែរ → Word", "🌐 PDF EN → Word ខ្មែរ"],
    ["🎞️ PDF EN → PPTX ខ្មែរ", "✍️ កែអក្ខរាវិរុទ្ធ (ខ្មែរ/EN)"],
    ["📋 សង្ខេបរបាយការណ៍", "✉️ បកប្រែ & ឆ្លើយ E-mail"],
    ["🔧 ជួសជុលអក្សរលោតជើង", "ℹ️ ស្ថានភាព & ជំនួយ"],
]

MODE_BY_BUTTON: dict[str, str] = {
    "📊 បង្កើតស្លាយខ្មែរ": "slides",
    "📝 ចេញវិញ្ញាសា ៣ ផ្នែក": "exam",
    "📄 PDF ខ្មែរ → Word": "pdf2docx",
    "🌐 PDF EN → Word ខ្មែរ": "pdfen2docx",
    "🎞️ PDF EN → PPTX ខ្មែរ": "pdf2pptx",
    "✍️ កែអក្ខរាវិរុទ្ធ (ខ្មែរ/EN)": "proofread",
    "📋 សង្ខេបរបាយការណ៍": "summarize",
    "✉️ បកប្រែ & ឆ្លើយ E-mail": "email",
    "🔧 ជួសជុលអក្សរលោតជើង": "fix_khmer",
}

MODE_PROMPTS_KM: dict[str, str] = {
    "slides": "📊 របៀប៖ បង្កើតស្លាយភាសាខ្មែរ (.pptx)\nសូមផ្ញើ ប្រធានបទ ឬ Upload ឯកសារ Word/PDF មកទីនេះ — Bot នឹងបង្កើតស្លាយ .pptx ផ្ញើជូនវិញភ្លាម!",
    "exam": "📝 របៀប៖ ចេញវិញ្ញាសាប្រឡង ៣ ផ្នែក (ពហុចម្លើយមធ្យម-លំបាកខ្លាំង + អនុវត្ត ៤ ប្រភេទ + ករណីសិក្សា ៥ ជំហាន)\nសូមផ្ញើអត្ថបទមេរៀន ឬ Upload ឯកសារមេរៀន (Word/PDF) — បងអាចសរសេរបញ្ជាបន្ថែម (Custom Prompt) ក្នុង Caption ពេលផ្ញើឯកសារបាន!",
    "pdf2docx": "📄 របៀប៖ បំលែង PDF ខ្មែរ → Word (.docx)\nសូម Upload ឯកសារ PDF ភាសាខ្មែរមកទីនេះ (បើក 300 DPI Khmer OCR ស្វ័យប្រវត្តិ)!",
    "pdfen2docx": "🌐 របៀប៖ បកប្រែ PDF អង់គ្លេស → Word ខ្មែរ (.docx)\nសូម Upload ឯកសារ PDF ភាសាអង់គ្លេសមកទីនេះ (បកប្រែ ៣ ដំណាក់កាល មិនប្រឌិតបន្ថែម)!",
    "pdf2pptx": "🎞️ របៀប៖ បកប្រែ PDF អង់គ្លេស → PowerPoint ខ្មែរ (.pptx)\nសូម Upload ឯកសារ PDF ភាសាអង់គ្លេសមកទីនេះ!",
    "proofread": "✍️ របៀប៖ កែអក្ខរាវិរុទ្ធ & ខ្លឹមសារ (ខ្មែរ/អង់គ្លេស — យោងវចនានុក្រមជួនណាត មិនកែពីត្រូវមកខុស)\nសូមផ្ញើអត្ថបទ ឬ Upload ឯកសារ Word/PDF មកទីនេះ!",
    "summarize": "📋 របៀប៖ សង្ខេបរបាយការណ៍ & ឯកសារវែងៗ (គ្មានដែនកំណត់ទំព័រ)\nសូមផ្ញើអត្ថបទ ឬ Upload ឯកសារ Word/PDF មកទីនេះ!",
    "email": "✉️ របៀប៖ បកប្រែ E-mail ចូល & ព្រាង E-mail ឆ្លើយតបស្តង់ដារការទូត\nសូមបិទភ្ជាប់ E-mail ភាសាអង់គ្លេសដែលបងទទួលបានមកទីនេះ!",
    "fix_khmer": "🔧 របៀប៖ ជួសជុលអក្សរខ្មែរលោតដៃ-លោតជើងភ្លាមៗ\nសូមផ្ញើអត្ថបទខ្មែរដែលខូចជើងមកទីនេះ!",
}


class TelegramBotManager:
    """Manages persistent config, token validation, and async long-polling loop."""

    def __init__(self) -> None:
        self._task: Optional[asyncio.Task] = None
        self._stop_event = asyncio.Event()
        self._running = False
        self._bot_username = ""
        self._last_error = ""
        self._user_modes: dict[int, str] = {}
        self._offset = 0
        self._config: dict[str, Any] = self._load_config()

    def _load_config(self) -> dict[str, Any]:
        default_cfg: dict[str, Any] = {
            "bot_token": os.getenv("TELEGRAM_BOT_TOKEN", "").strip(),
            "enabled": bool(os.getenv("TELEGRAM_BOT_TOKEN", "").strip()),
            "allowed_chat_ids": [],
            "bot_username": "",
            "ai_config": {"provider": "free_auto"},
        }
        if BOT_CONFIG_PATH.exists():
            try:
                data = json.loads(BOT_CONFIG_PATH.read_text(encoding="utf-8"))
                default_cfg.update(data)
            except Exception:
                pass
        env_tok = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        if env_tok and not default_cfg.get("bot_token"):
            default_cfg["bot_token"] = env_tok
            default_cfg["enabled"] = True
        return default_cfg

    def _save_config(self) -> None:
        try:
            BOT_CONFIG_PATH.write_text(json.dumps(self._config, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def get_status(self) -> dict[str, Any]:
        tok = self._config.get("bot_token") or ""
        masked = f"{tok[:8]}...{tok[-4:]}" if len(tok) > 14 else ("***" if tok else "")
        return {
            "configured": bool(tok),
            "enabled": bool(self._config.get("enabled")),
            "running": self._running,
            "bot_username": self._bot_username or self._config.get("bot_username") or "",
            "token_masked": masked,
            "allowed_users_count": len(self._config.get("allowed_chat_ids") or []),
            "last_error": self._last_error,
        }

    async def validate_token(self, token: str) -> tuple[bool, str, str]:
        """Verify bot token directly with Telegram getMe API."""
        tok = (token or "").strip()
        if not tok or ":" not in tok:
            return False, "", "ទម្រង់ Bot Token មិនត្រឹមត្រូវទេ (ត្រូវមានសញ្ញា ':' ពី @BotFather)។"
        try:
            async with httpx.AsyncClient(timeout=12.0) as client:
                r = await client.get(f"https://api.telegram.org/bot{tok}/getMe")
                if r.status_code == 200:
                    data = r.json()
                    if data.get("ok"):
                        uname = data.get("result", {}).get("username", "")
                        return True, uname, ""
                return False, "", f"Telegram បដិសេធ Token (HTTP {r.status_code}) — សូមពិនិត្យ Token ពី @BotFather ឡើងវិញ។"
        except Exception as exc:
            return False, "", f"មិនអាចភ្ជាប់ទៅ Telegram API បានទេ៖ {exc}"

    async def configure(
        self,
        bot_token: Optional[str] = None,
        enabled: bool = True,
        ai_config: Optional[dict[str, Any]] = None,
    ) -> dict[str, Any]:
        tok = (bot_token if bot_token is not None else self._config.get("bot_token") or "").strip()
        if ai_config is not None:
            self._config["ai_config"] = ai_config

        if enabled and tok:
            ok, uname, err = await self.validate_token(tok)
            if not ok:
                self._last_error = err
                return {**self.get_status(), "ok": False, "message_km": err}
            self._config["bot_token"] = tok
            self._config["enabled"] = True
            self._config["bot_username"] = uname
            self._bot_username = uname
            self._last_error = ""
            self._save_config()
            await self.restart()
            return {
                **self.get_status(),
                "ok": True,
                "message_km": f"បានភ្ជាប់ Telegram Bot @{uname} ដោយជោគជ័យ! សូមបើក Telegram ផ្ញើ /login Mohanorkor@108 ទៅកាន់ @{uname} ដើម្បីចាប់ផ្តើមប្រើប្រាស់លើទូរសព្ទ (Wi-Fi & 4G/5G)!",
            }

        self._config["enabled"] = False
        if bot_token is not None:
            self._config["bot_token"] = tok
        self._save_config()
        await self.stop()
        return {**self.get_status(), "ok": True, "message_km": "បានបិទដំណើរការ Telegram Bot រួចរាល់។"}

    async def start_if_enabled(self) -> None:
        if self._config.get("enabled") and self._config.get("bot_token"):
            ok, uname, err = await self.validate_token(self._config["bot_token"])
            if ok:
                self._bot_username = uname
                self._config["bot_username"] = uname
                self._last_error = ""
                self._save_config()
                await self.start()
            else:
                self._last_error = err

    async def start(self) -> None:
        if self._running:
            return
        if not self._config.get("bot_token"):
            return
        self._stop_event.clear()
        self._running = True
        self._task = asyncio.create_task(self._poll_loop())

    async def stop(self) -> None:
        self._stop_event.set()
        self._running = False
        if self._task and not self._task.done():
            self._task.cancel()
            try:
                await self._task
            except Exception:
                pass
        self._task = None

    async def restart(self) -> None:
        await self.stop()
        await self.start()

    def _api_url(self, method: str) -> str:
        return f"https://api.telegram.org/bot{self._config['bot_token']}/{method}"

    async def _send_text(
        self,
        client: httpx.AsyncClient,
        chat_id: int,
        text: str,
        with_menu: bool = True,
    ) -> None:
        chunks = [text[i : i + 3900] for i in range(0, len(text), 3900)] or [""]
        for idx, ch in enumerate(chunks):
            payload: dict[str, Any] = {"chat_id": chat_id, "text": ch}
            if with_menu and idx == len(chunks) - 1:
                payload["reply_markup"] = {
                    "keyboard": [[{"text": b} for b in row] for row in MENU_BUTTONS],
                    "resize_keyboard": True,
                }
            try:
                await client.post(self._api_url("sendMessage"), json=payload)
            except Exception:
                pass

    async def _send_document(
        self,
        client: httpx.AsyncClient,
        chat_id: int,
        file_path: Path,
        caption: str = "",
    ) -> None:
        if not file_path.exists():
            return
        try:
            with file_path.open("rb") as f:
                await client.post(
                    self._api_url("sendDocument"),
                    data={"chat_id": str(chat_id), "caption": caption[:950]},
                    files={"document": (file_path.name, f.read())},
                    timeout=90.0,
                )
        except Exception:
            pass

    async def _download_telegram_file(
        self,
        client: httpx.AsyncClient,
        file_id: str,
    ) -> tuple[Optional[bytes], str]:
        try:
            r = await client.get(self._api_url("getFile"), params={"file_id": file_id}, timeout=20.0)
            if r.status_code != 200 or not r.json().get("ok"):
                return None, ""
            fpath = r.json()["result"]["file_path"]
            fname = Path(fpath).name
            dl_url = f"https://api.telegram.org/file/bot{self._config['bot_token']}/{fpath}"
            fr = await client.get(dl_url, timeout=90.0)
            if fr.status_code == 200:
                return fr.content, fname
        except Exception:
            pass
        return None, ""

    async def _poll_loop(self) -> None:
        async with httpx.AsyncClient(timeout=40.0) as client:
            while not self._stop_event.is_set():
                try:
                    resp = await client.get(
                        self._api_url("getUpdates"),
                        params={"offset": self._offset, "timeout": 25},
                        timeout=35.0,
                    )
                    if resp.status_code == 200:
                        data = resp.json()
                        if data.get("ok"):
                            self._last_error = ""
                            for upd in data.get("result", []):
                                self._offset = max(self._offset, int(upd["update_id"]) + 1)
                                asyncio.create_task(self._handle_update(client, upd))
                    elif resp.status_code == 401:
                        self._last_error = "Bot Token មិនត្រឹមត្រូវ (401 Unauthorized)"
                        self._running = False
                        return
                    else:
                        await asyncio.sleep(3.0)
                except asyncio.CancelledError:
                    return
                except Exception as exc:
                    self._last_error = str(exc)[:180]
                    await asyncio.sleep(4.0)

    def _get_ai_cfg(self) -> AIProviderConfig:
        try:
            return AIProviderConfig.model_validate(self._config.get("ai_config") or {"provider": "free_auto"})
        except Exception:
            return AIProviderConfig(provider="free_auto")

    async def _handle_update(self, client: httpx.AsyncClient, upd: dict[str, Any]) -> None:
        msg = upd.get("message")
        if not isinstance(msg, dict):
            return
        chat_id = int(msg["chat"]["id"])
        text = (msg.get("text") or "").strip()
        caption = (msg.get("caption") or "").strip()
        doc_obj = msg.get("document")

        allowed: list[int] = list(self._config.get("allowed_chat_ids") or [])

        # Handle /login <password>
        if text.lower().startswith("/login"):
            parts = text.split(None, 1)
            pw = parts[1].strip() if len(parts) > 1 else ""
            if verify_password(pw):
                if chat_id not in allowed:
                    allowed.append(chat_id)
                    self._config["allowed_chat_ids"] = allowed
                    self._save_config()
                self._user_modes[chat_id] = "slides"
                await self._send_text(
                    client,
                    chat_id,
                    "✅ ចូលប្រើប្រាស់ Khmer AI Studio Telegram Bot បានជោគជ័យ!\n"
                    "បងអាចប្រើគ្រប់មុខងារទាំងអស់លើទូរសព្ទ (Wi-Fi & 4G/5G) ដោយជ្រើសរើសប៊ូតុងម៉ឺនុយខាងក្រោម៖",
                )
            else:
                await self._send_text(client, chat_id, "❌ ពាក្យសម្ងាត់មិនត្រឹមត្រូវទេ! សូមវាយ៖ /login Mohanorkor@108", with_menu=False)
            return

        if chat_id not in allowed:
            await self._send_text(
                client,
                chat_id,
                "🔒 Khmer AI Studio Bot (ប្រើប្រាស់ផ្ទាល់ខ្លួន)\n"
                "សូមផ្ទៀងផ្ទាត់ពាក្យសម្ងាត់ជាមុនដោយវាយ៖\n/login Mohanorkor@108",
                with_menu=False,
            )
            return

        if text in ("/start", "/menu", "ℹ️ ស្ថានភាព & ជំនួយ"):
            cur = self._user_modes.get(chat_id, "slides")
            await self._send_text(
                client,
                chat_id,
                f"👋 សូមស្វាគមន៍មកកាន់ Khmer AI Studio v10.0 PRO MAX!\n"
                f"• មុខងារបច្ចុប្បន្ន៖ {cur}\n"
                "• របៀបប្រើ៖ ចុចជ្រើសរើសប៊ូតុងមុខងារខាងក្រោម រួចផ្ញើអត្ថបទ ឬ Upload ឯកសារ Word/PDF មកភ្លាម!\n"
                "• ពិសេសសម្រាប់វិញ្ញាសាប្រឡង៖ ពេល Upload ឯកសារមេរៀន បងអាចវាយបញ្ជាបន្ថែម (Custom Prompt) ក្នុង Caption បាន!",
            )
            return

        if text in MODE_BY_BUTTON:
            mode = MODE_BY_BUTTON[text]
            self._user_modes[chat_id] = mode
            await self._send_text(client, chat_id, MODE_PROMPTS_KM[mode])
            return

        mode = self._user_modes.get(chat_id, "slides")
        file_bytes: Optional[bytes] = None
        filename = ""
        if isinstance(doc_obj, dict) and doc_obj.get("file_id"):
            file_bytes, dl_name = await self._download_telegram_file(client, doc_obj["file_id"])
            filename = doc_obj.get("file_name") or dl_name or "uploaded_file"

        if not text and not caption and not file_bytes:
            return

        await self._send_text(client, chat_id, "⏳ កំពុងដំណើរការជូនបង... សូមរង់ចាំបន្តិច!")
        ai_cfg = self._get_ai_cfg()

        try:
            if mode == "slides":
                req = SlideGenerationRequest(
                    topic=caption or text[:120] or Path(filename).stem,
                    source_text=text if not file_bytes else "",
                    mode="teaching",
                    slide_count=0,
                    theme_id="mohanorkor_modern",
                    domain="general",
                    include_diagrams=True,
                    include_images=True,
                    include_animations=True,
                    include_mascot=True,
                    include_animated_visuals=True,
                    ai_config=ai_cfg,
                )
                rep = await generate_khmer_slides(req, uploaded_bytes=file_bytes, uploaded_filename=filename)
                out_p = OUTPUTS_DIR / rep.filename
                await self._send_document(client, chat_id, out_p, caption=rep.summary_km)

            elif mode == "pdf2docx":
                if not file_bytes or not filename.lower().endswith(".pdf"):
                    await self._send_text(client, chat_id, "⚠️ សូម Upload ឯកសារ .pdf ភាសាខ្មែរ!")
                    return
                rep = await convert_khmer_pdf_to_docx(file_bytes, filename, force_ocr=False, ai_config=ai_cfg)
                await self._send_document(client, chat_id, OUTPUTS_DIR / rep.filename, caption=rep.summary_km)

            elif mode == "pdfen2docx":
                if not file_bytes or not filename.lower().endswith(".pdf"):
                    await self._send_text(client, chat_id, "⚠️ សូម Upload ឯកសារ .pdf ភាសាអង់គ្លេស!")
                    return
                rep = await convert_english_pdf_to_khmer_docx(file_bytes, filename, ai_config=ai_cfg)
                await self._send_document(client, chat_id, OUTPUTS_DIR / rep.filename, caption=rep.summary_km)

            elif mode == "pdf2pptx":
                if not file_bytes or not filename.lower().endswith(".pdf"):
                    await self._send_text(client, chat_id, "⚠️ សូម Upload ឯកសារ .pdf ភាសាអង់គ្លេស!")
                    return
                rep = await convert_english_pdf_to_khmer_pptx(file_bytes, filename, ai_config=ai_cfg)
                await self._send_document(client, chat_id, OUTPUTS_DIR / rep.filename, caption=rep.summary_km)

            elif mode in ("proofread", "summarize", "exam", "fix_khmer"):
                act_map = {
                    "proofread": "proofread_polish",
                    "summarize": "summarize_doc",
                    "exam": "exam_from_lesson",
                    "fix_khmer": "fix_broken_khmer",
                }
                res = await run_khmer_editor_or_summarizer(
                    action=act_map[mode],
                    input_text=text if not file_bytes else "",
                    custom_prompt=caption if file_bytes else "",
                    exam_difficulty="medium_very_hard",
                    applied_types="lesson,compare,analyze,explain",
                    uploaded_bytes=file_bytes,
                    uploaded_filename=filename,
                    ai_config=ai_cfg,
                )
                preview = res.get("result_text", "")[:2200]
                if res.get("corrections"):
                    corr_lines = [
                        f"• {c['original']} → {c['corrected']} ({c['evidence']})"
                        for c in res["corrections"][:10]
                    ]
                    preview += "\n\n📋 តារាងភស្តុតាងកំណែ៖\n" + "\n".join(corr_lines)
                await self._send_text(client, chat_id, f"✅ {res.get('summary_km', '')}\n\n{preview}")
                if res.get("filename"):
                    await self._send_document(client, chat_id, OUTPUTS_DIR / res["filename"], caption=res.get("title", ""))

            elif mode == "email":
                res = await translate_and_reply_email(
                    incoming_email_text=text or caption,
                    reply_intent="ថ្លែងអំណរគុណ និងឆ្លើយតបយ៉ាងគួរសមតាមស្តង់ដារការទូត",
                    tone="diplomatic",
                    ai_config=ai_cfg,
                )
                msg_out = (
                    f"📥 បកប្រែ E-mail ចូលជាភាសាខ្មែរ៖\n{res.get('translated_km', '')}\n\n"
                    f"🇬🇧 ព្រាង E-mail ឆ្លើយតប (English):\nSubject: {res.get('subject_en', '')}\n\n{res.get('body_en', '')}\n\n"
                    f"🇰🇭 ព្រាង E-mail ឆ្លើយតប (ខ្មែរ):\nកម្មវត្ថុ៖ {res.get('subject_km', '')}\n\n{res.get('body_km', '')}"
                )
                await self._send_text(client, chat_id, msg_out)
                if res.get("filename"):
                    await self._send_document(client, chat_id, OUTPUTS_DIR / res["filename"], caption="ឯកសារ E-mail Word (.docx)")
        except Exception as exc:
            await self._send_text(client, chat_id, f"❌ មានបញ្ហាបច្ចេកទេសក្នុងការដំណើរការ៖ {exc}")


telegram_bot_manager = TelegramBotManager()
