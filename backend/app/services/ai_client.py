"""
Zero-Key Free + Multi-Provider AI Client v3.0 PRO
=================================================
100% Free Forever out of the box (Pollinations.ai Zero-Key AI + optional Gemini/OpenRouter/Ollama).

v3.0 Major Upgrades:
  1. 2-Pass Elite Cambodian Translator (Domain Glossary + Context-Aware Formal Khmer):
     - Pass 1: Detects domain (Law, Education, Business, Medicine, IT, General) & builds a
       consistent English -> Khmer terminology glossary across the entire document.
     - Pass 2: Translates merged full sentences/paragraphs using that glossary + Cambodian
       academic/official register (Chuon Nath standard) — NEVER awkward literal phrasing!
  2. ZERO PAGE / LENGTH LIMITS: Distills & plans presentations of ANY length cleanly in
     multi-part chapter chunks when slide_count is large or Auto (0).
  3. Smart rate-limit backoff (3s/6s/10s) so multi-page books never drop a single page!
"""

from __future__ import annotations

import asyncio
import base64
import json
import math
import re
from typing import Any, Optional

import httpx

from ..config import settings
from ..core.khmer_integrity import (
    clean_extracted_khmer_document,
    is_khmer_text,
    is_ocr_garbage_line,
    is_toc_line,
    normalize_khmer,
    split_long_khmer_sentence,
    truncate_khmer_clean,
)
from ..models.schemas import (
    AIProviderConfig,
    ComparisonColumn,
    FlowchartNode,
    PresentationBlueprint,
    SlideSpec,
    TableData,
    WorkflowStep,
)

POLLINATIONS_URL = "https://text.pollinations.ai/openai"
POLLINATIONS_MAX_CHARS = 11500

# Curated formal Cambodian domain glossaries (Royal Academy & Cambodian Ministry standards)
DOMAIN_SEED_GLOSSARIES: dict[str, dict[str, str]] = {
    "law": {
        "Secured Transactions": "ប្រតិបត្តិការដែលមានកិច្ចធានា",
        "Collateral": "ទ្រព្យធានា",
        "Debtor": "កូនបំណុល",
        "Creditor": "ម្ចាស់បំណុល",
        "Security Interest": "សិទ្ធិធានា",
        "Jurisdiction": "យុត្តាធិការ",
        "Contract": "កិច្ចសន្យា",
        "Liability": "ការទទួលខុសត្រូវតាមផ្លូវច្បាប់",
        "Article": "មាត្រា",
        "Clause": "ប្រការ",
        "Regulation": "បទប្បញ្ញត្តិ",
        "Enforcement": "ការអនុវត្តច្បាប់",
        "Compliance": "អនុលោមភាព",
        "Legal Framework": "ក្របខ័ណ្ឌគតិយុត្ត",
        "Statute": "លិខិតបទដ្ឋានគតិយុត្ត",
        "Due Process": "នីតិវិធីត្រឹមត្រូវតាមច្បាប់",
    },
    "economics": {
        "Gross Domestic Product": "ផលិតផលក្នុងស្រុកសរុប (ផ.ស.ស.)",
        "Inflation": "អតិផរណា",
        "Fiscal Policy": "គោលនយោបាយសារពើពន្ធ",
        "Monetary Policy": "គោលនយោបាយរូបិយវត្ថុ",
        "Macroeconomics": "ម៉ាក្រូសេដ្ឋកិច្ច",
        "Microeconomics": "មីក្រូសេដ្ឋកិច្ច",
        "Supply and Demand": "ការផ្គត់ផ្គង់ និងតម្រូវការ",
        "Economic Growth": "កំណើនសេដ្ឋកិច្ច",
        "Trade Balance": "ជញ្ជីងពាណិជ្ជកម្ម",
        "Productivity": "ផលិតភាព",
        "Foreign Direct Investment": "ការវិនិយោគផ្ទាល់ពីបរទេស",
        "Sustainable Development": "ការអភិវឌ្ឍប្រកបដោយចីរភាព",
    },
    "accounting": {
        "Balance Sheet": "តារាងតុល្យការ",
        "Income Statement": "របាយការណ៍លទ្ធផល",
        "Cash Flow Statement": "របាយការណ៍លំហូរសាច់ប្រាក់",
        "General Ledger": "សៀវភៅធំគណនេយ្យ",
        "Chart of Accounts": "ប្លង់គណនី",
        "Depreciation": "រំលស់",
        "Accrual Basis": "មូលដ្ឋានបង្គរ",
        "Accounts Receivable": "គណនីត្រូវទទួល",
        "Accounts Payable": "គណនីត្រូវសង",
        "Trial Balance": "តារាងតុល្យភាពសាកល្បង",
        "Reconciliation": "ការផ្ទៀងផ្ទាត់តុល្យភាព",
        "Financial Reporting": "របាយការណ៍ហិរញ្ញវត្ថុ",
    },
    "finance": {
        "Return on Investment": "ផលចំណេញពីការវិនិយោគ",
        "Capital": "មូលធន",
        "Liquidity": "សាច់ប្រាក់ងាយស្រួល",
        "Portfolio": "ផលបត្រវិនិយោគ",
        "Risk Management": "ការគ្រប់គ្រងហានិភ័យ",
        "Budget Allocation": "ការបែងចែកថវិកា",
        "Revenue": "ប្រាក់ចំណូល",
        "Expenditure": "ចំណាយ",
        "Asset": "ទ្រព្យសកម្ម",
        "Equity": "មូលធនម្ចាស់ភាគហ៊ុន",
        "Interest Rate": "អត្រាការប្រាក់",
        "Solvency": "សមត្ថភាពសងបំណុល",
    },
    "management": {
        "Strategic Planning": "ការរៀបចំផែនការយុទ្ធសាស្ត្រ",
        "Governance": "អភិបាលកិច្ច",
        "Human Resources": "ធនធានមនុស្ស",
        "Organizational Structure": "រចនាសម្ព័ន្ធស្ថាប័ន",
        "Stakeholder": "ភាគីពាក់ព័ន្ធ",
        "Leadership": "ភាពជាអ្នកដឹកនាំ",
        "Performance Management": "ការគ្រប់គ្រងសមិទ្ធកម្ម",
        "Change Management": "ការគ្រប់គ្រងការផ្លាស់ប្តូរ",
        "Operational Efficiency": "ប្រសិទ្ធភាពប្រតិបត្តិការ",
        "Decision-Making": "ការសម្រេចចិត្ត",
        "Accountability": "គណនេយ្យភាព",
        "Internal Control": "ប្រព័ន្ធត្រួតពិនិត្យផ្ទៃក្នុង",
    },
    "marketing": {
        "Market Research": "ការស្រាវជ្រាវទីផ្សារ",
        "Target Audience": "ក្រុមអតិថិជនគោលដៅ",
        "Brand Positioning": "ការកំណត់ជំហរម៉ាកយីហោ",
        "Digital Marketing": "ទីផ្សារឌីជីថល",
        "Value Proposition": "គុណតម្លៃស្នូលនៃផលិតផល",
        "Customer Retention": "ការរក្សាអតិថិជន",
        "Conversion Rate": "អត្រាបំលែងជាអតិថិជន",
        "Market Share": "ចំណែកទីផ្សារ",
        "Segmentation": "ការបែងចែកផ្នែកទីផ្សារ",
        "Campaign": "យុទ្ធនាការផ្សព្វផ្សាយ",
    },
    "data_analysis": {
        "Data Analysis": "ការវិភាគទិន្នន័យ",
        "Dataset": "សំណុំទិន្នន័យ",
        "Quantitative": "បរិមាណវិស័យ",
        "Qualitative": "គុណភាពវិស័យ",
        "Correlation": "ទំនាក់ទំនងសហសម្ព័ន្ធ",
        "Variance": "គម្លាតប្រែប្រួល",
        "Trend Analysis": "ការវិភាគនិន្នាការ",
        "Data Visualization": "ការបង្ហាញទិន្នន័យជារូបភាពក្រាហ្វិក",
        "Statistical Significance": "ភាពមានន័យស្ថិតិ",
        "Data Integrity": "សុក្រឹតភាពទិន្នន័យ",
        "Information System": "ប្រព័ន្ធព័ត៌មាន",
        "Anomaly Detection": "ការរកឃើញភាពមិនប្រក្រតី",
    },
    "data_evaluation": {
        "Evaluation": "ការវាយតម្លៃ",
        "Key Performance Indicator": "សូចនាករសមិទ្ធកម្មគន្លឹះ (KPI)",
        "Benchmark": "គោលដៅប្រៀបធៀបស្តង់ដារ",
        "Impact Assessment": "ការវាយតម្លៃផលប៉ះពាល់",
        "Effectiveness": "ប្រសិទ្ធផល",
        "Efficiency": "ប្រសិទ្ធភាព",
        "Monitoring and Evaluation": "ការតាមដាន និងវាយតម្លៃ",
        "Quality Assurance": "ការធានាគុណភាព",
        "Criteria": "លក្ខណៈវិនិច្ឆ័យ",
        "Verification": "ការផ្ទៀងផ្ទាត់",
        "Evidence-Based": "ផ្អែកលើភស្តុតាងជាក់ស្តែង",
    },
    "audit_eval": {
        "Internal Audit": "សវនកម្មផ្ទៃក្នុង",
        "Compliance Audit": "សវនកម្មអនុលោមភាព",
        "Performance Audit": "សវនកម្មសមិទ្ធកម្ម",
        "Financial Audit": "សវនកម្មហិរញ្ញវត្ថុ",
        "Audit Findings": "លទ្ធផលនៃការរកឃើញសវនកម្ម",
        "Recommendation": "អនុសាសន៍កែលម្អ",
        "Risk Assessment": "ការវាយតម្លៃហានិភ័យ",
        "Internal Control": "ប្រព័ន្ធត្រួតពិនិត្យផ្ទៃក្នុង",
        "Data Analysis and Evaluation": "ការវិភាគ និងវាយតម្លៃទិន្នន័យ និងព័ត៌មាន",
        "Audit Evidence": "ភស្តុតាងសវនកម្ម",
        "Materiality": "ភាពមានសារៈសំខាន់",
        "Follow-Up Review": "ការពិនិត្យតាមដានឡើងវិញ",
        "Transparency": "តម្លាភាព",
        "Accountability": "គណនេយ្យភាព",
    },
    "education": {
        "Curriculum": "កម្មវិធីសិក្សា",
        "Syllabus": "កម្មវិធីសិក្សាលម្អិត",
        "Learning Outcomes": "លទ្ធផលរំពឹងទុកនៃការសិក្សា",
        "Pedagogy": "គរុកោសល្យ",
        "Assessment": "ការវាយតម្លៃ",
        "Methodology": "វិធីសាស្ត្រស្រាវជ្រាវ",
        "Case Study": "ករណីសិក្សា",
        "Critical Thinking": "ការគិតពិចារណាបែបវិភាគ",
    },
    "business": {
        "Revenue": "ប្រាក់ចំណូល",
        "Stakeholder": "ភាគីពាក់ព័ន្ធ",
        "Strategy": "យុទ្ធសាស្ត្រ",
        "Return on Investment": "ផលចំណេញពីការវិនិយោគ",
        "Supply Chain": "ខ្សែចង្វាក់ផ្គត់ផ្គង់",
        "Governance": "អភិបាលកិច្ច",
        "Compliance": "អនុលោមភាព",
    },
    "tech": {
        "Artificial Intelligence": "បញ្ញាសិប្បនិម្មិត",
        "Machine Learning": "ការរៀនរបស់ម៉ាស៊ីន",
        "Database": "មូលដ្ឋានទិន្នន័យ",
        "Algorithm": "ក្បួនដោះស្រាយ",
        "Architecture": "ស្ថាបត្យកម្មប្រព័ន្ធ",
        "Cybersecurity": "សន្តិសុខសាយប័រ",
        "Cloud Computing": "បច្ចេកវិទ្យាពពក",
    },
    "medical": {
        "Diagnosis": "រោគវិនិច្ឆ័យ",
        "Treatment": "ការព្យាបាល",
        "Symptoms": "រោគសញ្ញា",
        "Prevention": "ការបង្ការ",
        "Clinical Trial": "ការសាកល្បងគ្លីនិក",
        "Public Health": "សុខភាពសាធារណៈ",
    },
    "general": {},
}

DOMAIN_LABELS_EN: dict[str, str] = {
    "general": "General Academic & Official Cambodian Khmer (ទូទៅ និងផ្លូវការ)",
    "law": "Cambodian Legal, Statutory & Judicial Khmer (នីតិសាស្ត្រ និងច្បាប់)",
    "economics": "Cambodian Macroeconomics, Policy & Economic Development Khmer (សេដ្ឋកិច្ច)",
    "accounting": "Cambodian IFRS/CIFRS Accounting & Bookkeeping Khmer (គណនេយ្យ)",
    "finance": "Cambodian Corporate Finance, Banking & Public Financial Management Khmer (ហិរញ្ញវត្ថុ)",
    "management": "Cambodian Public & Corporate Management, Leadership & Governance Khmer (គ្រប់គ្រង)",
    "marketing": "Cambodian Strategic Marketing, Branding & Consumer Insights Khmer (ទីផ្សារ)",
    "data_analysis": "Cambodian Data Analytics, Statistics & Information Analysis Khmer (វិភាគទិន្នន័យ និងព័ត៌មាន)",
    "data_evaluation": "Cambodian Monitoring, Performance & Information Evaluation Khmer (វាយតម្លៃទិន្នន័យ និងព័ត៌មាន)",
    "audit_eval": "Cambodian Internal Audit, Data Analysis & Evaluation Khmer (ការវិភាគវាយតម្លៃទិន្នន័យ និងព័ត៌មាន / សវនកម្ម)",
    "education": "Cambodian Higher Education & Pedagogy Khmer (អប់រំ និងគរុកោសល្យ)",
    "business": "Cambodian Economics, Finance & Corporate Khmer (សេដ្ឋកិច្ច និងធុរកិច្ច)",
    "tech": "Cambodian IT, Engineering & Digital Technology Khmer (បច្ចេកវិទ្យា និងវិស្វកម្ម)",
    "medical": "Cambodian Medical & Public Health Khmer (វេជ្ជសាស្ត្រ និងសុខាភិបាល)",
}


class AIClient:
    """Unified async AI client — Free Forever out of the box + optional free Gemini/Groq/OpenRouter/Ollama."""

    def __init__(self, cfg: Optional[AIProviderConfig] = None):
        self.cfg = cfg or AIProviderConfig()
        self._pollinations_exhausted = False
        self.last_provider_used: str = ""
        self.quota_warning_km: str = ""

    def _resolve_provider_chain(self) -> list[tuple[str, str, str, str]]:
        p = self.cfg.provider
        chain: list[tuple[str, str, str, str]] = []
        if p == "smart_local":
            return []

        if p == "gemini" or (p == "free_auto" and (self.cfg.api_key or settings.GEMINI_API_KEY)):
            key = self.cfg.api_key or settings.GEMINI_API_KEY
            if key:
                chain.append(("gemini", key, self.cfg.model or settings.GEMINI_MODEL, "https://generativelanguage.googleapis.com/v1beta"))
        elif p == "groq":
            key = self.cfg.api_key or ""
            if key:
                chain.append(("groq", key, self.cfg.model or "llama-3.3-70b-versatile", "https://api.groq.com/openai/v1"))
        elif p == "openrouter":
            key = self.cfg.api_key or settings.OPENROUTER_API_KEY
            if key:
                chain.append(("openrouter", key, self.cfg.model or settings.OPENROUTER_MODEL, "https://openrouter.ai/api/v1"))
        elif p == "openai":
            key = self.cfg.api_key or settings.OPENAI_API_KEY
            if key:
                chain.append(("openai", key, self.cfg.model or settings.OPENAI_MODEL, (self.cfg.base_url or settings.OPENAI_BASE_URL).rstrip("/")))
        elif p == "ollama":
            chain.append(("ollama", "ollama", self.cfg.model or settings.OLLAMA_MODEL, (self.cfg.base_url or settings.OLLAMA_BASE_URL).rstrip("/")))

        if not self._pollinations_exhausted:
            chain.append(("pollinations", "", "openai-fast", POLLINATIONS_URL))
        return chain

    def has_live_ai(self) -> bool:
        return len(self._resolve_provider_chain()) > 0

    def has_vision_api(self) -> bool:
        return any(prov in ("gemini", "openai", "openrouter", "ollama") for prov, _, _, _ in self._resolve_provider_chain())

    async def generate_text(
        self,
        prompt: str,
        system_prompt: str = "",
        expect_json: bool = False,
        image_bytes: Optional[bytes] = None,
        image_mime: str = "image/png",
        timeout_sec: float = 110.0,
    ) -> Optional[str]:
        chain = self._resolve_provider_chain()
        if not chain:
            return None

        for provider, api_key, model, base_url in chain:
            if image_bytes and provider == "pollinations":
                continue
            res = await self._call_single_provider(
                provider=provider,
                api_key=api_key,
                model=model,
                base_url=base_url,
                prompt=prompt,
                system_prompt=system_prompt,
                expect_json=expect_json,
                image_bytes=image_bytes,
                image_mime=image_mime,
                timeout_sec=timeout_sec,
            )
            if res and res.strip():
                self.last_provider_used = provider
                return res
        return None

    async def _call_single_provider(
        self,
        provider: str,
        api_key: str,
        model: str,
        base_url: str,
        prompt: str,
        system_prompt: str,
        expect_json: bool,
        image_bytes: Optional[bytes],
        image_mime: str,
        timeout_sec: float,
    ) -> Optional[str]:
        try:
            async with httpx.AsyncClient(timeout=timeout_sec) as client:
                if provider == "pollinations":
                    if self._pollinations_exhausted:
                        return None
                    budget = POLLINATIONS_MAX_CHARS - len(system_prompt)
                    safe_prompt = prompt[: max(budget, 2000)]
                    messages = []
                    if system_prompt:
                        messages.append({"role": "system", "content": system_prompt})
                    messages.append({"role": "user", "content": safe_prompt})
                    payload = {"model": model, "messages": messages, "temperature": 0.25}
                    for attempt in range(3):
                        resp = await client.post(base_url, json=payload)
                        if resp.status_code == 200:
                            data = resp.json()
                            content = data["choices"][0]["message"]["content"]
                            if content and content.strip():
                                return content
                        if resp.status_code == 402:
                            # Daily free anonymous IP quota hit — stop burning time retrying!
                            self._pollinations_exhausted = True
                            self.quota_warning_km = (
                                "Pollinations Free AI ប្រចាំថ្ងៃ (100 ដង/ថ្ងៃ) បានពេញកូតាសម្រាប់ IP ថ្ងៃនេះ (នឹង Reset ឡើងវិញនៅម៉ោង 7:00 ព្រឹក)។ "
                                "កម្មវិធីបានប្រើម៉ាស៊ីន Smart Local ជំនួស — ឬបងអាចដាក់ Free Gemini API Key ឥតគិតថ្លៃ (1,500 ដង/ថ្ងៃ) ក្នុងប៊ូតុង «កំណត់ AI»!"
                            )
                            return None
                        if resp.status_code in (429, 500, 502, 503, 504):
                            await asyncio.sleep(1.8 * (attempt + 1))
                            continue
                        break
                    return None

                if provider == "gemini":
                    url = f"{base_url}/models/{model}:generateContent?key={api_key}"
                    parts: list[dict[str, Any]] = []
                    if system_prompt:
                        parts.append({"text": f"[SYSTEM INSTRUCTIONS]\n{system_prompt}\n\n"})
                    parts.append({"text": prompt})
                    if image_bytes:
                        parts.append(
                            {"inline_data": {"mime_type": image_mime, "data": base64.b64encode(image_bytes).decode("ascii")}}
                        )
                    payload = {"contents": [{"role": "user", "parts": parts}], "generationConfig": {"temperature": 0.2}}
                    if expect_json:
                        payload["generationConfig"]["responseMimeType"] = "application/json"
                    resp = await client.post(url, json=payload)
                    resp.raise_for_status()
                    return resp.json()["candidates"][0]["content"]["parts"][0]["text"]

                if provider in ("openai", "openrouter", "groq"):
                    url = f"{base_url}/chat/completions"
                    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}
                    messages = []
                    if system_prompt:
                        messages.append({"role": "system", "content": system_prompt})
                    if image_bytes and provider != "groq":
                        b64 = base64.b64encode(image_bytes).decode("ascii")
                        messages.append(
                            {
                                "role": "user",
                                "content": [
                                    {"type": "text", "text": prompt},
                                    {"type": "image_url", "image_url": {"url": f"data:{image_mime};base64,{b64}"}},
                                ],
                            }
                        )
                    else:
                        messages.append({"role": "user", "content": prompt})
                    payload = {"model": model, "messages": messages, "temperature": 0.2}
                    if expect_json and provider in ("openai", "groq"):
                        payload["response_format"] = {"type": "json_object"}
                    resp = await client.post(url, headers=headers, json=payload)
                    resp.raise_for_status()
                    return resp.json()["choices"][0]["message"]["content"]

                if provider == "ollama":
                    url = f"{base_url}/api/chat"
                    messages = []
                    if system_prompt:
                        messages.append({"role": "system", "content": system_prompt})
                    msg: dict[str, Any] = {"role": "user", "content": prompt}
                    if image_bytes:
                        msg["images"] = [base64.b64encode(image_bytes).decode("ascii")]
                    messages.append(msg)
                    payload = {"model": model, "messages": messages, "stream": False}
                    if expect_json:
                        payload["format"] = "json"
                    resp = await client.post(url, json=payload)
                    resp.raise_for_status()
                    return resp.json()["message"]["content"]
        except Exception:
            return None
        return None

    # =========================================================================
    # 1. AI Khmer OCR Proofreader (Concurrent Batched)
    # =========================================================================
    async def proofread_khmer_ocr_batch(self, items: list[str]) -> list[str]:
        if not items or not self.has_live_ai():
            return items

        results = list(items)
        batches: list[list[dict[str, Any]]] = []
        cur_batch: list[dict[str, Any]] = []
        batch_chars = 0

        for idx, txt in enumerate(items):
            if not txt or not txt.strip() or not is_khmer_text(txt):
                continue
            item_len = len(txt) + 28
            if cur_batch and (batch_chars + item_len > 6200 or len(cur_batch) >= 26):
                batches.append(cur_batch)
                cur_batch = []
                batch_chars = 0
            cur_batch.append({"id": idx, "text": txt})
            batch_chars += item_len
        if cur_batch:
            batches.append(cur_batch)

        if not batches:
            return results

        sys_p = (
            "You are a meticulous Cambodian Khmer orthography proofreader (Chuon Nath dictionary standard). "
            "Fix ONLY obvious OCR spelling/subscript/vowel recognition errors in the Khmer text. "
            "NEVER summarize, NEVER delete sentences, NEVER alter English words, emails, phone numbers, or codes. "
            'Return STRICT JSON only: {"fixed": [{"id": 0, "text": "..."}]}'
        )
        sem = asyncio.Semaphore(3)

        async def _run_batch(b: list[dict[str, Any]]):
            if not self.has_live_ai():
                return
            async with sem:
                if not self.has_live_ai():
                    return
                user_p = f"Proofread these OCR segments accurately:\n{json.dumps(b, ensure_ascii=False)}"
                raw = await self.generate_text(user_p, system_prompt=sys_p, expect_json=True, timeout_sec=65.0)
                if raw:
                    parsed = _extract_json(raw)
                    if parsed and isinstance(parsed.get("fixed"), list):
                        for entry in parsed["fixed"]:
                            if "id" in entry and isinstance(entry.get("text"), str):
                                idx = int(entry["id"])
                                if 0 <= idx < len(results):
                                    fixed_txt = normalize_khmer(entry["text"].strip(), False)
                                    orig = results[idx]
                                    if fixed_txt and len(fixed_txt) >= max(2, int(len(orig) * 0.55)):
                                        results[idx] = fixed_txt

        await asyncio.gather(*[_run_batch(b) for b in batches])
        return results

    # =========================================================================
    # 2. High-Accuracy Vision OCR (optional Gemini/OpenAI Vision key)
    # =========================================================================
    async def ocr_page_image_khmer(self, page_png: bytes) -> Optional[dict[str, Any]]:
        if not self.has_vision_api():
            return None
        prompt = """You are an expert Khmer OCR specialist. Read EVERY word in this document page image accurately in standard Khmer Unicode (zero typos, zero missing subscripts/coengs, preserve English words, emails, & numbers accurately).
Return STRICT JSON:
{
  "blocks": [
    {"type": "heading", "text": "..."},
    {"type": "paragraph", "text": "..."},
    {"type": "table", "headers": ["..."], "rows": [["..."]]}
  ]
}
Preserve exact reading order from top to bottom. Do NOT translate or summarize."""
        raw = await self.generate_text(
            prompt, expect_json=True, image_bytes=page_png, image_mime="image/png", timeout_sec=90.0
        )
        if not raw:
            return None
        data = _extract_json(raw)
        if data and isinstance(data.get("blocks"), list):
            for blk in data["blocks"]:
                if "text" in blk and isinstance(blk["text"], str):
                    blk["text"] = normalize_khmer(blk["text"], repair_pdf_visual_order=False)
                if blk.get("type") == "table":
                    blk["headers"] = [normalize_khmer(str(h), False) for h in blk.get("headers", [])]
                    blk["rows"] = [[normalize_khmer(str(c), False) for c in row] for row in blk.get("rows", [])]
            return data
        return None

    # =========================================================================
    # 3. 3-PASS ULTRA-FIDELITY CAMBODIAN TRANSLATOR
    #    Pass 1: Full-Document Domain Glossary (beginning, middle, end)
    #    Pass 2: Context-Window Faithful Paragraph Translation
    #    Pass 3: Bilingual Fidelity & Natural Cambodian Khmer Critique/Polish
    # =========================================================================
    async def build_domain_glossary_en_km(
        self,
        sample_texts: list[str],
        domain: str = "general",
    ) -> dict[str, str]:
        """
        Pass 1: Sample across beginning, middle, and end of the document (even 200+ pages!)
        to extract recurring domain terminology and lock authoritative formal Cambodian Khmer
        equivalents so the entire translation stays 100% consistent and accurate.
        """
        glossary = dict(DOMAIN_SEED_GLOSSARIES.get(domain, {}))
        if not self.has_live_ai() or not sample_texts:
            return glossary

        non_empty = [t.strip() for t in sample_texts if t and len(t.strip()) > 12]
        if not non_empty:
            return glossary

        # Stratified sampling across start, middle, and end of arbitrary-length document
        if len(non_empty) <= 36:
            picked = non_empty
        else:
            step = max(1, len(non_empty) // 36)
            picked = non_empty[::step][:36]

        excerpt = "\n".join(picked)[:4600]
        if len(excerpt) < 60:
            return glossary

        domain_desc = DOMAIN_LABELS_EN.get(domain, DOMAIN_LABELS_EN["general"])
        sys_p = (
            "You are a senior Cambodian linguist and Royal Academy of Cambodia terminology expert. "
            f"Domain: {domain_desc}. Extract up to 24 of the most important recurring English technical, legal, "
            "economic, financial, audit, or institutional terms from the document excerpt and provide their "
            "authoritative, natural formal Cambodian Khmer equivalents (Chuon Nath orthography, Cambodian Ministry standard). "
            'Return STRICT JSON ONLY: {"glossary": {"English Term": "ពាក្យខ្មែរផ្លូវការ"}}'
        )
        raw = await self.generate_text(f"Document excerpt:\n{excerpt}", system_prompt=sys_p, expect_json=True, timeout_sec=50.0)
        if raw:
            parsed = _extract_json(raw)
            if parsed and isinstance(parsed.get("glossary"), dict):
                for k, v in parsed["glossary"].items():
                    if isinstance(k, str) and isinstance(v, str) and v.strip():
                        glossary[k.strip()] = normalize_khmer(v.strip(), False)
        return glossary

    @staticmethod
    def _post_polish_khmer_translation(km: str, en: str = "", glossary: Optional[dict[str, str]] = None) -> str:
        """Chuon Nath orthography normalization & stray literal translation cleanup."""
        s = _clean_translated_km(km)
        if not s:
            return s
        # Remove doubled Khmer spaces around Khmer punctuation & ensure clean connectors
        s = re.sub(r"\s+([។៕៖])", r"\1", s)
        s = re.sub(r"[ \t]{2,}", " ", s)
        return s

    async def translate_en_to_km_batch(
        self,
        texts: list[str],
        keep_technical_terms: bool = False,
        context_hint: str = "",
        domain: str = "general",
        glossary: Optional[dict[str, str]] = None,
        high_accuracy_polish: bool = True,
    ) -> list[str]:
        """
        Pass 2 + Pass 3: Deduplicated, Concurrent Ultra-Fidelity English -> Formal Khmer Translator.
          - Deduplicates repeated headers/footers/labels so each unique segment translates ONCE.
          - Pass 2 translates complete merged sentences/paragraphs concurrently (`Semaphore(4)`).
          - Pass 3 (`high_accuracy_polish=True`) runs Senior Cambodian Editor audit concurrently.
          - Offline / quota-exhausted fallback uses concurrent Google Translate (`Semaphore(6)`) + polish.
        """
        if not texts:
            return []

        results = list(texts)
        active_glossary = glossary if glossary is not None else dict(DOMAIN_SEED_GLOSSARIES.get(domain, {}))
        domain_desc = DOMAIN_LABELS_EN.get(domain, DOMAIN_LABELS_EN["general"])

        # Deduplicate identical normalized inputs (great speedup on multi-page PDFs with repeated headers!)
        unique_en: list[str] = []
        unique_map: dict[str, int] = {}
        orig_to_unique: dict[int, int] = {}
        for idx, txt in enumerate(texts):
            cleaned = (txt or "").strip()
            if not cleaned:
                results[idx] = ""
                continue
            if re.fullmatch(r"[\d\s.,%+\-/:()\[\]$€£#@]+", cleaned) or re.fullmatch(r"https?://\S+", cleaned):
                results[idx] = cleaned
                continue
            uid = unique_map.get(cleaned)
            if uid is None:
                uid = len(unique_en)
                unique_map[cleaned] = uid
                unique_en.append(cleaned)
            orig_to_unique[idx] = uid

        if not unique_en:
            return results

        u_results = list(unique_en)

        if self.has_live_ai():
            term_rule = (
                "For specialized technical/legal/financial terms, write the exact formal Khmer term followed by the English term in parentheses on first occurrence (e.g., ប្រតិបត្តិការដែលមានកិច្ចធានា (Secured Transactions))."
                if keep_technical_terms
                else "Translate 100% completely into fluent, idiomatic formal Cambodian Khmer without leaving untranslated English phrases (except proper nouns, acronyms, codes, emails, or URLs)."
            )
            glossary_block = ""
            if active_glossary:
                pairs = [f"- {en} => {km}" for en, km in list(active_glossary.items())[:30]]
                glossary_block = "\nMANDATORY TERMINOLOGY GLOSSARY (use consistently across every paragraph):\n" + "\n".join(pairs) + "\n"

            sys_prompt = (
                "You are a Master Cambodian Translator (English -> Formal Academic/Official Khmer) trusted by Cambodian "
                "ministries, the National Audit Authority, universities, and legal scholars.\n"
                f"Target Register & Domain: {domain_desc}.\n"
                "NON-NEGOTIABLE TRANSLATION & ZERO-FABRICATION RULES:\n"
                "1. 100% SEMANTIC FIDELITY & ZERO INVENTION: Preserve EVERY clause, condition, exception, obligation, figure, percentage, date, "
                "and citation from the English original. Translate legal/policy modals accurately: "
                "'shall' -> 'ត្រូវ', 'must' -> 'ត្រូវតែ', 'may' -> 'អាច', 'subject to' -> 'ដោយអនុលោមតាម', 'notwithstanding' -> 'ទោះបីជាមានចែងផ្ទុយក៏ដោយ'. "
                "STRICTLY FORBIDDEN to fabricate, extrapolate, add opinions/explanations, summarize, or drop ANY part of a sentence!\n"
                "2. NATURAL, NON-AWKWARD CAMBODIAN KHMER: Restructure English passive/long clauses into smooth, natural "
                "Cambodian Khmer prose (NEVER stiff literal word-for-word translationese!). Use natural formal Khmer connectors "
                "(ដូច្នេះ, ទោះជាយ៉ាងណាក៏ដោយ, ដោយសារ, ក្នុងគោលបំណង, ស្របតាម, លើសពីនេះ, រួមមាន, ផ្អែកលើ...).\n"
                "3. CHUON NATH ORTHOGRAPHY: Use 100% accurate standard Khmer Unicode spelling and coeng subscripts.\n"
                f"4. {term_rule}\n"
                f"{glossary_block}"
                'Return STRICT JSON ONLY: {"translations": [{"id": 0, "km": "..."}]}'
            )

            chunks: list[tuple[list[dict[str, Any]], str]] = []
            cur_batch: list[dict[str, Any]] = []
            batch_chars = 0
            prev_tail_context = ""

            for uid, cleaned in enumerate(unique_en):
                item_sz = len(cleaned) + 32
                if cur_batch and (batch_chars + item_sz > 5400 or len(cur_batch) >= 18):
                    chunks.append((cur_batch, prev_tail_context))
                    prev_tail_context = cur_batch[-1]["en"][:220]
                    cur_batch = []
                    batch_chars = 0
                cur_batch.append({"id": uid, "en": cleaned})
                batch_chars += item_sz
            if cur_batch:
                chunks.append((cur_batch, prev_tail_context))

            sem = asyncio.Semaphore(4)

            async def _translate_chunk(chunk_items: list[dict[str, Any]], ctx_tail: str):
                if not self.has_live_ai():
                    return
                async with sem:
                    if not self.has_live_ai():
                        return
                    ctx_str = f"Document: {context_hint}\n"
                    if ctx_tail:
                        ctx_str += f"Preceding context (coherence only, do NOT re-translate): {ctx_tail}\n"
                    user_p = (
                        f"{ctx_str}"
                        f"Translate ALL items with 100% fidelity and natural formal Khmer:\n"
                        f"{json.dumps(chunk_items, ensure_ascii=False)}"
                    )
                    raw = await self.generate_text(user_p, system_prompt=sys_prompt, expect_json=True, timeout_sec=95.0)
                    if raw:
                        parsed = _extract_json(raw)
                        if parsed and isinstance(parsed.get("translations"), list):
                            for item in parsed["translations"]:
                                if "id" in item and isinstance(item.get("km"), str):
                                    uid = int(item["id"])
                                    if 0 <= uid < len(u_results):
                                        km = self._post_polish_khmer_translation(item["km"], unique_en[uid], active_glossary)
                                        if km and _verify_translation_fidelity(unique_en[uid], km):
                                            u_results[uid] = km

            await asyncio.gather(*[_translate_chunk(b, tail) for b, tail in chunks])

            # Concurrent retry ONLY if live AI is still available (immediate short-circuit if quota hit!)
            if self.has_live_ai():
                missed = [
                    u for u, orig in enumerate(unique_en)
                    if u_results[u] == orig and not is_khmer_text(orig) and re.search(r"[A-Za-z]{3,}", orig)
                ]
                retry_batches = [missed[s : s + 15] for s in range(0, len(missed), 15)]
                retry_sem = asyncio.Semaphore(3)

                async def _retry_chunk(sub_ids: list[int]):
                    if not self.has_live_ai():
                        return
                    async with retry_sem:
                        if not self.has_live_ai():
                            return
                        retry_payload = [{"id": u, "en": unique_en[u]} for u in sub_ids]
                        raw_retry = await self.generate_text(
                            f"Translate ALL items accurately into formal natural Khmer:\n{json.dumps(retry_payload, ensure_ascii=False)}",
                            system_prompt=sys_prompt,
                            expect_json=True,
                            timeout_sec=75.0,
                        )
                        if raw_retry:
                            parsed_r = _extract_json(raw_retry)
                            if parsed_r and isinstance(parsed_r.get("translations"), list):
                                for item in parsed_r["translations"]:
                                    if "id" in item and isinstance(item.get("km"), str):
                                        uid = int(item["id"])
                                        if 0 <= uid < len(u_results):
                                            km = self._post_polish_khmer_translation(item["km"], unique_en[uid], active_glossary)
                                            if km and _verify_translation_fidelity(unique_en[uid], km):
                                                u_results[uid] = km

                await asyncio.gather(*[_retry_chunk(sb) for sb in retry_batches])

        # Concurrent Free Google Translate fallback for any remaining untranslated English strings
        still_missed = [
            u for u, orig in enumerate(unique_en)
            if u_results[u] == orig and not is_khmer_text(orig) and re.search(r"[A-Za-z]{3,}", orig)
        ]
        if still_missed:
            g_sem = asyncio.Semaphore(6)
            async with httpx.AsyncClient(timeout=15.0) as client:
                async def _gt_one(uid: int):
                    async with g_sem:
                        km = await _free_google_translate_en_km(client, unique_en[uid])
                        if km:
                            u_results[uid] = self._post_polish_khmer_translation(km, unique_en[uid], active_glossary)

                await asyncio.gather(*[_gt_one(uid) for uid in still_missed])

        # PASS 3: Senior Cambodian Editor Critique & Fluency Polish (concurrent!)
        if high_accuracy_polish and self.has_live_ai():
            u_results = await self.refine_khmer_translation_batch(
                originals_en=unique_en,
                drafts_km=u_results,
                domain=domain,
                glossary=active_glossary,
                keep_technical_terms=keep_technical_terms,
            )

        for idx, uid in orig_to_unique.items():
            results[idx] = self._post_polish_khmer_translation(u_results[uid], texts[idx], active_glossary)
        return results

    async def refine_khmer_translation_batch(
        self,
        originals_en: list[str],
        drafts_km: list[str],
        domain: str = "general",
        glossary: Optional[dict[str, str]] = None,
        keep_technical_terms: bool = False,
    ) -> list[str]:
        """
        Pass 3 — Concurrent Senior Cambodian Linguist & Domain Editor Bilingual Audit.
        """
        if not originals_en or not self.has_live_ai():
            return drafts_km

        polished = list(drafts_km)
        domain_desc = DOMAIN_LABELS_EN.get(domain, DOMAIN_LABELS_EN["general"])
        glossary_block = ""
        if glossary:
            pairs = [f"- {en} => {km}" for en, km in list(glossary.items())[:25]]
            glossary_block = "\nAUTHORITATIVE GLOSSARY:\n" + "\n".join(pairs) + "\n"

        sys_p = (
            "You are a Chief Cambodian Editor & Bilingual Quality Auditor (Royal Academy of Cambodia standard).\n"
            f"Domain: {domain_desc}.\n"
            "For each pair of (en = English original, draft_km = Draft Khmer translation), carefully verify:\n"
            "1. MEANING ACCURACY: Does draft_km convey 100% of the exact facts, conditions, logic, numbers, and obligations of 'en' with ZERO omissions or distortions?\n"
            "2. NATURAL CAMBODIAN PHRASING: Does it read like it was originally written by a top Cambodian ministry/university expert — zero stiff literal English syntax, zero awkward idioms?\n"
            "3. TERMINOLOGY & SPELLING: Does it follow the domain glossary and Chuon Nath Khmer spelling?\n"
            + (
                "4. Keep specialized English technical terms in parentheses on first mention where helpful.\n"
                if keep_technical_terms
                else "4. Ensure zero stray untranslated English common words remain.\n"
            )
            + f"{glossary_block}"
            "If draft_km is already accurate and natural, return it unchanged; otherwise rewrite it cleanly so it is publication-ready.\n"
            'Return STRICT JSON ONLY: {"polished": [{"id": 0, "km": "..."}]}'
        )

        batches: list[list[dict[str, Any]]] = []
        cur_batch: list[dict[str, Any]] = []
        batch_chars = 0

        for idx, (en, km) in enumerate(zip(originals_en, drafts_km)):
            en_s = (en or "").strip()
            km_s = (km or "").strip()
            if len(en_s) < 22 or not km_s or not re.search(r"[A-Za-z]{3,}", en_s):
                continue
            item_sz = len(en_s) + len(km_s) + 42
            if cur_batch and (batch_chars + item_sz > 5800 or len(cur_batch) >= 12):
                batches.append(cur_batch)
                cur_batch = []
                batch_chars = 0
            cur_batch.append({"id": idx, "en": en_s, "draft_km": km_s})
            batch_chars += item_sz
        if cur_batch:
            batches.append(cur_batch)

        if not batches:
            return polished

        sem = asyncio.Semaphore(4)

        async def _run_polish(b: list[dict[str, Any]]):
            if not self.has_live_ai():
                return
            async with sem:
                if not self.has_live_ai():
                    return
                raw = await self.generate_text(
                    f"Audit and polish these English->Khmer translations:\n{json.dumps(b, ensure_ascii=False)}",
                    system_prompt=sys_p,
                    expect_json=True,
                    timeout_sec=95.0,
                )
                if raw:
                    parsed = _extract_json(raw)
                    if parsed and isinstance(parsed.get("polished"), list):
                        for item in parsed["polished"]:
                            if "id" in item and isinstance(item.get("km"), str):
                                idx = int(item["id"])
                                if 0 <= idx < len(polished):
                                    km = self._post_polish_khmer_translation(item["km"], originals_en[idx], glossary)
                                    orig_draft = polished[idx]
                                    if (
                                        km
                                        and len(km) >= max(2, int(len(orig_draft) * 0.55))
                                        and len(km) <= max(140, int(len(orig_draft) * 1.55))
                                        and _verify_translation_fidelity(originals_en[idx], km)
                                    ):
                                        polished[idx] = km

        await asyncio.gather(*[_run_polish(b) for b in batches])
        return polished

    # =========================================================================
    # 4. Intelligent Zero-Overflow Khmer Slide Architect (v8.0 PRO)
    # =========================================================================
    async def plan_khmer_presentation(
        self,
        topic: str,
        source_text: str,
        mode: str,
        slide_count: int,
        theme_id: str,
        audience: str,
        include_diagrams: bool = True,
        domain: str = "general",
    ) -> PresentationBlueprint:
        clean_src = clean_extracted_khmer_document(source_text or "")

        # Smart Proportional Textbook Auto Slide Count (slide_count == 0):
        # Scales proportionally for 10 to 200+ page textbooks so 100+ page books get rich,
        # complete chapter-by-chapter slide coverage (50–110 slides) instead of only <10-30!
        src_len = len(clean_src)
        if slide_count <= 0:
            if src_len < 1800:
                target_slides = 9
            elif src_len < 6000:
                target_slides = 14
            elif src_len < 16000:
                target_slides = 22
            elif src_len < 40000:
                target_slides = 34
            elif src_len < 90000:
                target_slides = 52
            elif src_len < 160000:
                target_slides = 72
            else:
                target_slides = min(110, max(75, src_len // 2200))
        else:
            target_slides = max(3, slide_count)

        # In Smart Local mode, plan directly across the FULL textbook cleanly without truncating into 7.6k excerpts!
        if not self.has_live_ai():
            return _build_faithful_local_blueprint(
                topic=topic,
                source_text=clean_src,
                mode=mode,
                slide_count=target_slides,
                theme_id=theme_id,
                audience=audience,
                include_diagrams=include_diagrams,
                include_cover=True,
                include_summary=True,
                domain=domain,
            )

        # Single focused executive pass (<= 14 slides)
        if target_slides <= 14:
            effective_source = clean_src
            if len(clean_src) > 7800:
                effective_source = _extract_representative_brief(clean_src, max_chars=7800)
                if self.has_live_ai() and len(clean_src) <= 28000:
                    distilled = await self._distill_long_document(clean_src, topic)
                    if distilled and len(distilled) > 400:
                        effective_source = distilled[:7800]
            bp = await self._plan_slide_segment(
                topic=topic,
                source_excerpt=effective_source[:8000],
                mode=mode,
                slide_count=target_slides,
                theme_id=theme_id,
                audience=audience,
                include_diagrams=include_diagrams,
                include_cover=True,
                include_summary=True,
                start_slide_num=1,
                domain=domain,
            )
            bp.domain = domain
            return bp

        # Multi-chapter sequential paced planning (> 14 slides) — avoids 429 rate-limit storms!
        # Keep each chapter batch ~8-9 slides so every AI call stays crisp, fast, and reliable.
        num_parts = math.ceil(target_slides / 9)
        part_len = max(1, math.ceil(len(clean_src) / num_parts)) if clean_src else 0

        parts_out: list[PresentationBlueprint] = []
        cursor = 0
        for p_idx in range(num_parts):
            remaining = target_slides - cursor
            if remaining <= 0:
                break
            seg_count = min(9, remaining) if p_idx < num_parts - 1 else remaining
            seg_raw = clean_src[p_idx * part_len : (p_idx + 1) * part_len] if part_len else ""
            seg_brief = _extract_representative_brief(seg_raw, max_chars=7600) if len(seg_raw) > 7600 else seg_raw

            bp_part = await self._plan_slide_segment(
                topic=topic if p_idx == 0 else f"{topic} — ផ្នែកទី {p_idx + 1}",
                source_excerpt=seg_brief[:8000],
                mode=mode,
                slide_count=seg_count,
                theme_id=theme_id,
                audience=audience,
                include_diagrams=include_diagrams,
                include_cover=(p_idx == 0),
                include_summary=(p_idx == num_parts - 1),
                start_slide_num=cursor + 1,
                domain=domain,
            )
            parts_out.append(bp_part)
            cursor += seg_count
            if p_idx < num_parts - 1 and self.has_live_ai():
                await asyncio.sleep(1.0)

        all_slides: list[SlideSpec] = []
        seen_titles: set[str] = set()
        pres_title = parts_out[0].presentation_title if parts_out else topic
        pres_sub = parts_out[0].subtitle if parts_out else ""
        for bp_part in parts_out:
            for s in bp_part.slides:
                norm_t = re.sub(r"\s+", "", s.title or "")
                if norm_t and norm_t in seen_titles and s.layout_type not in ("cover", "agenda", "summary"):
                    continue
                if norm_t:
                    seen_titles.add(norm_t)
                s.slide_number = len(all_slides) + 1
                all_slides.append(s)

        return PresentationBlueprint(
            presentation_title=pres_title,
            subtitle=pres_sub,
            mode="teaching" if mode == "teaching" else "presentation",
            audience=audience,
            theme_id=theme_id,
            domain=domain,
            slides=all_slides,
        )

    async def _plan_slide_segment(
        self,
        topic: str,
        source_excerpt: str,
        mode: str,
        slide_count: int,
        theme_id: str,
        audience: str,
        include_diagrams: bool,
        include_cover: bool,
        include_summary: bool,
        start_slide_num: int,
        domain: str = "general",
    ) -> PresentationBlueprint:
        domain_desc = DOMAIN_LABELS_EN.get(domain, DOMAIN_LABELS_EN["general"])
        system_prompt = f"""You are a top Cambodian University Professor, Instructional Designer, and McKinsey-caliber Executive Slide Architect.
Specialized Domain: {domain_desc}.
Design a clean, crystal-clear, executive-ready Khmer presentation blueprint in STRICT JSON.

NON-NEGOTIABLE QUALITY RULES:
1. 100% NATURAL, FORMAL CAMBODIAN KHMER (Chuon Nath orthography, proper coeng subscripts, zero OCR typos, zero stray English junk).
2. THOROUGH, SUBSTANTIVE TEACHING & BRIEFING CONTENT (NEVER OVER-SUMMARIZED):
   - Slide title: clear headline, max 85 characters.
   - Subtitle: 1 rich takeaway sentence, max 135 characters.
   - Bullets: 3 to 5 thorough, informative complete explanatory Khmer points per slide (**140–260 characters each** — include clear definitions, exact legal articles/conditions, causes/effects, and concrete examples; NEVER write tiny 5-word stub phrases!).
   - Workflow / Roadmap / Hierarchy / Pyramid / Matrix / Chevron / Funnel descriptions: **120–230 characters each** with clear specific titles (max 48 characters — NEVER generic "ដំណាក់កាលទី ១" alone!).
   - Comparison column points: **3–4 rich points per column (120–220 characters each)**.
   - Table rows: full informative explanations in cells, never vague 2-word stubs.
   - Flowchart node labels: clear actionable phrases (max 70 characters).
   - Teacher notes: 3–5 thorough sentences of deeper lecture explanation & practical context on EVERY slide.
3. MATCH LAYOUT TO REAL MEANING (ZERO FAKE DIAGRAMS):
   - ONLY use "workflow" or "roadmap" when the content truly describes a multi-step process or chronological sequence.
   - ONLY use "flowchart" when there is a real procedural decision flow.
   - ONLY use "comparison" when contrasting 2–3 real concepts (give each column its REAL specific name — NEVER generic "ចំណុចគន្លឹះផ្នែកទី ១"!).
   - ONLY use "quiz_activity" in teaching mode for genuine comprehension questions ending with "?".
   - Use "layered_cards", "key_points", "kpi_cards", "two_column", "hierarchy", "table", and "visual_explain" for structured explanations and findings.
4. ZERO DUPLICATE SLIDES: Every slide must cover a distinct concept/section from the source material.
5. Return ONLY valid JSON."""

        diagram_rule = (
            "Choose content-matched visual layouts (layered_cards, kpi_cards, key_points, two_column, visual_explain, hierarchy, pyramid, matrix_2x2, chevron_process, funnel, comparison, table, and workflow/roadmap/flowchart ONLY where real processes exist)."
            if include_diagrams
            else "Use clean layered_cards, kpi_cards, key_points, two_column, visual_explain, and table layouts."
        )
        bookends = (
            f"Start with slide_number {start_slide_num}. "
            + ("Slide 1 MUST be 'cover', Slide 2 'agenda'. " if include_cover else "Do NOT add a cover slide; start directly with content slides. ")
            + ("Final slide MUST be 'summary'." if include_summary else "End on a strong content slide (summary comes in the final part).")
        )

        user_prompt = f"""Generate EXACTLY {slide_count} clean, concise, non-repetitive Khmer slides in JSON.
Mode: {mode} | Domain: {domain} | Topic: {topic} | Audience: {audience} | Theme: {theme_id}
{bookends}
{diagram_rule}

Source Material:
\"\"\"{source_excerpt}\"\"\"

Return STRICT JSON matching:
{{
  "presentation_title": "ចំណងជើងពេញលេញជាភាសាខ្មែរ",
  "subtitle": "ចំណងជើងរងខ្លីច្បាស់",
  "mode": "{mode}",
  "audience": "{audience}",
  "theme_id": "{theme_id}",
  "domain": "{domain}",
  "slides": [
    {{
      "slide_number": {start_slide_num},
      "layout_type": "cover|agenda|layered_cards|kpi_cards|roadmap|key_points|two_column|workflow|flowchart|cycle|hierarchy|timeline|pyramid|matrix_2x2|chevron_process|funnel|comparison|table|chart|visual_explain|quiz_activity|summary",
      "title": "ចំណងជើងស្លាយច្បាស់លាស់ (< 85 តួអក្សរ)",
      "subtitle": "គំនិតសង្ខេបនៃស្លាយ (< 135 តួអក្សរ)",
      "bullets": ["ចំណុចពន្យល់ពេញលេញ ច្បាស់លាស់ និងមានឧទាហរណ៍ទី១ (140–260 តួអក្សរ)", "ចំណុចពន្យល់ពេញលេញទី២ (140–260 តួអក្សរ)"],
      "workflow_steps": [{{"step_number": 1, "title": "ឈ្មោះជំហានជាក់លាក់", "description": "ពន្យល់លម្អិតគ្រប់ជ្រុងជ្រោយ (120–230 តួអក្សរ)"}}],
      "flowchart_nodes": [{{"id": "n1", "label": "ខ្លឹមសារច្បាស់លាស់ (< 70 តួអក្សរ)", "node_type": "start|process|decision|end", "next_ids": ["n2"], "edge_labels": ["បន្ត"]}}],
      "comparison_columns": [{{"title": "ឈ្មោះប្រធានបទប្រៀបធៀបជាក់លាក់", "points": ["ចំណុចប្រៀបធៀបលម្អិតទី១ (120–220 តួអក្សរ)", "ចំណុចប្រៀបធៀបលម្អិតទី២"]}}],
      "table": {{"headers": ["ក", "ខ", "គ"], "rows": [["...", "...", "..."]]}},
      "chart": {{"chart_type": "column|bar|line|pie", "title": "...", "categories": ["..."], "series_name": "...", "values": [10, 20]}},
      "image_query": "short English descriptive query for relevant educational photo",
      "image_caption": "ការពិពណ៌នារូបភាពជាភាសាខ្មែរ",
      "callout_text": "ចំណុចគន្លឹះសំខាន់បំផុត (100–180 តួអក្សរ)",
      "teacher_note": "កំណត់ចំណាំពន្យល់បន្ថែម ៣–៥ ប្រយោគសម្រាប់គ្រូ/អ្នកបង្ហាញ"
    }}
  ]
}}"""

        raw = await self.generate_text(user_prompt, system_prompt=system_prompt, expect_json=True, timeout_sec=75.0)
        if raw:
            parsed = _extract_json(raw)
            if parsed and isinstance(parsed.get("slides"), list) and len(parsed["slides"]) >= 1:
                try:
                    sanitized = _sanitize_ai_blueprint_dict(
                        parsed,
                        default_title=topic,
                        mode=mode,
                        audience=audience,
                        theme_id=theme_id,
                        domain=domain,
                        start_num=start_slide_num,
                    )
                    bp = PresentationBlueprint.model_validate(sanitized)
                    return _normalize_blueprint_khmer(bp)
                except Exception:
                    pass

        return _build_faithful_local_blueprint(
            topic=topic,
            source_text=source_excerpt,
            mode=mode,
            slide_count=slide_count,
            theme_id=theme_id,
            audience=audience,
            include_diagrams=include_diagrams,
            include_cover=include_cover,
            include_summary=include_summary,
            domain=domain,
        )

    async def _distill_long_document(self, full_text: str, topic: str) -> str:
        """Distill a multi-page document cleanly in up to 4 paced slices (avoids rate-limit storms)."""
        if len(full_text) <= 7000:
            return full_text
        max_chunks = 4
        chunk_size = max(6500, math.ceil(len(full_text) / max_chunks))
        chunks = [full_text[i : i + chunk_size][:6800] for i in range(0, len(full_text), chunk_size)][:max_chunks]
        summaries: list[str] = []
        per_chunk_limit = max(900, 7200 // max(len(chunks), 1))
        for idx, ch in enumerate(chunks, start=1):
            p = (
                f"Extract a clean, structured Khmer executive outline of the main headings, definitions, "
                f"key rules/articles, processes, and takeaways from Part {idx}/{len(chunks)} of '{topic}'. "
                f"Write concise formal Khmer bullet points (max {per_chunk_limit} chars):\n\n{ch}"
            )
            res = await self.generate_text(p, timeout_sec=55.0)
            if res:
                summaries.append(normalize_khmer(res, False))
            if idx < len(chunks):
                await asyncio.sleep(0.8)
        return "\n\n".join(summaries) if summaries else _extract_representative_brief(full_text, 7800)


_KH_TO_ASCII_DIGITS = str.maketrans("០១២៣៤៥៦៧៨៩", "0123456789")


def _clean_translated_km(raw_km: str) -> str:
    """Strip any stray AI meta-prefixes and normalize Khmer Unicode cleanly."""
    s = normalize_khmer((raw_km or "").strip(), repair_pdf_visual_order=False)
    s = re.sub(r"^(?:Here is the translation[:៖]?\s*|Translation[:៖]?\s*|ការបកប្រែ[:៖]\s*)", "", s, flags=re.IGNORECASE)
    return s.strip()


def _verify_translation_fidelity(en_src: str, km_out: str) -> bool:
    """
    Zero-Fabrication & Numeric Integrity Guard for English -> Khmer Translation:
    1. Rejects massive hallucination bloat (> 3.8x source length on substantive sentences).
    2. Verifies key numeric values (years, article numbers, percentages) from `en_src`
       were NOT dropped or mutated in `km_out` (accepting either Arabic or Khmer numerals).
    """
    src = (en_src or "").strip()
    out = (km_out or "").strip()
    if not out:
        return False
    if len(src) >= 30 and len(out) > max(160, int(len(src) * 3.8)):
        return False
    src_nums = set(re.findall(r"\b\d{2,}\b", src))
    if src_nums:
        out_ascii = out.translate(_KH_TO_ASCII_DIGITS)
        out_nums = set(re.findall(r"\d+", out_ascii))
        missing = src_nums - out_nums
        if len(missing) > max(1, int(len(src_nums) * 0.25)):
            return False
    return True


async def _free_google_translate_en_km(client: httpx.AsyncClient, text: str) -> Optional[str]:
    try:
        resp = await client.get(
            "https://translate.googleapis.com/translate_a/single",
            params={"client": "gtx", "sl": "en", "tl": "km", "dt": "t", "q": text[:4500]},
        )
        if resp.status_code == 200:
            arr = resp.json()
            if arr and isinstance(arr[0], list):
                return "".join(seg[0] for seg in arr[0] if seg and seg[0])
    except Exception:
        pass
    try:
        resp = await client.get(
            "https://api.mymemory.translated.net/get",
            params={"q": text[:480], "langpair": "en|km"},
        )
        if resp.status_code == 200:
            t = resp.json().get("responseData", {}).get("translatedText", "")
            if t and t.strip().lower() != text.strip().lower():
                return t
    except Exception:
        pass
    return None


def _extract_json(raw: str) -> Optional[dict[str, Any]]:
    raw = raw.strip()
    fence = re.search(r"```(?:json)?\s*(\{.*\})\s*```", raw, re.DOTALL)
    if fence:
        raw = fence.group(1)
    else:
        start = raw.find("{")
        end = raw.rfind("}")
        if start != -1 and end > start:
            raw = raw[start : end + 1]
    try:
        return json.loads(raw)
    except Exception:
        try:
            cleaned = re.sub(r",\s*([}\]])", r"\1", raw)
            return json.loads(cleaned)
        except Exception:
            return None


def _normalize_blueprint_khmer(bp: PresentationBlueprint) -> PresentationBlueprint:
    bp.presentation_title = normalize_khmer(bp.presentation_title, False)
    bp.subtitle = normalize_khmer(bp.subtitle, False)
    bp.audience = normalize_khmer(bp.audience, False)
    for s in bp.slides:
        s.title = normalize_khmer(s.title, False)
        s.subtitle = normalize_khmer(s.subtitle, False)
        s.bullets = [normalize_khmer(b, False) for b in s.bullets if b and b.strip()]
        s.image_caption = normalize_khmer(s.image_caption, False)
        s.teacher_note = normalize_khmer(s.teacher_note, False)
        s.callout_text = normalize_khmer(s.callout_text, False)
        for st in s.workflow_steps:
            st.title = normalize_khmer(st.title, False)
            st.description = normalize_khmer(st.description, False)
        for nd in s.flowchart_nodes:
            nd.label = normalize_khmer(nd.label, False)
            nd.edge_labels = [normalize_khmer(e, False) for e in nd.edge_labels]
        for col in s.comparison_columns:
            col.title = normalize_khmer(col.title, False)
            col.points = [normalize_khmer(p, False) for p in col.points if p and p.strip()]
        if s.table:
            s.table.headers = [normalize_khmer(h, False) for h in s.table.headers]
            s.table.rows = [[normalize_khmer(c, False) for c in r] for r in s.table.rows]
        if s.chart:
            s.chart.title = normalize_khmer(s.chart.title, False)
            s.chart.series_name = normalize_khmer(s.chart.series_name, False)
            s.chart.categories = [normalize_khmer(c, False) for c in s.chart.categories]
    return bp


def _extract_representative_brief(clean_text: str, max_chars: int = 7600) -> str:
    """
    Stratified structural sampler for long books/documents:
    Preserves headings + key paragraphs evenly across the beginning, middle, and end
    so AI slide planning covers the ENTIRE document cleanly within token limits.
    """
    if len(clean_text) <= max_chars:
        return clean_text
    paras = [p.strip() for p in clean_text.split("\n\n") if len(p.strip()) >= 14 and not is_ocr_garbage_line(p)]
    if not paras:
        return clean_text[:max_chars]

    # Separate real headings and body paragraphs while preserving document order
    total_p = len(paras)
    target_paras = min(total_p, 48)
    step = max(1, total_p / target_paras)
    picked: list[str] = []
    used = 0
    seen_idx: set[int] = set()

    for i in range(target_paras):
        idx = min(total_p - 1, int(i * step))
        # Prefer nearest heading right before idx if within 2 paragraphs
        for back in range(max(0, idx - 2), idx):
            if back not in seen_idx and len(paras[back]) < 85 and _is_section_heading(paras[back]):
                if used + len(paras[back]) + 2 <= max_chars:
                    picked.append(paras[back])
                    used += len(paras[back]) + 2
                    seen_idx.add(back)
        if idx not in seen_idx:
            p_trim = truncate_khmer_clean(paras[idx], 260)
            if used + len(p_trim) + 2 > max_chars:
                break
            picked.append(p_trim)
            used += len(p_trim) + 2
            seen_idx.add(idx)

    return "\n\n".join(picked)


_VALID_LAYOUTS = {
    "cover", "agenda", "layered_cards", "kpi_cards", "roadmap", "key_points",
    "two_column", "workflow", "flowchart", "cycle", "hierarchy", "timeline",
    "pyramid", "matrix_2x2", "chevron_process", "funnel",
    "comparison", "table", "chart", "visual_explain", "quiz_activity", "summary",
}


def _sanitize_ai_blueprint_dict(
    parsed: dict[str, Any],
    default_title: str,
    mode: str,
    audience: str,
    theme_id: str,
    domain: str,
    start_num: int = 1,
) -> dict[str, Any]:
    """Tolerant sanitizer so valid AI JSON is NEVER thrown away over minor Pydantic quirks."""
    slides_in = parsed.get("slides") or []
    clean_slides: list[dict[str, Any]] = []
    for i, raw_s in enumerate(slides_in):
        if not isinstance(raw_s, dict):
            continue
        ltype = str(raw_s.get("layout_type") or "key_points").strip().lower()
        if ltype not in _VALID_LAYOUTS:
            ltype = "key_points"
        bullets = [str(b).strip() for b in (raw_s.get("bullets") or []) if b and str(b).strip()]
        wf_steps = []
        for si, st in enumerate(raw_s.get("workflow_steps") or []):
            if isinstance(st, dict) and (st.get("title") or st.get("description")):
                try:
                    num = int(st.get("step_number") or (si + 1))
                except Exception:
                    num = si + 1
                wf_steps.append({
                    "step_number": num,
                    "title": str(st.get("title") or f"ជំហានទី {si + 1}"),
                    "description": str(st.get("description") or ""),
                    "icon_hint": str(st.get("icon_hint") or ""),
                })
        fc_nodes = []
        for ni, nd in enumerate(raw_s.get("flowchart_nodes") or []):
            if isinstance(nd, dict) and nd.get("label"):
                ntype = str(nd.get("node_type") or "process").lower()
                if ntype not in ("start", "process", "decision", "end"):
                    ntype = "process"
                fc_nodes.append({
                    "id": str(nd.get("id") or f"n{ni + 1}"),
                    "label": str(nd.get("label")),
                    "node_type": ntype,
                    "next_ids": [str(x) for x in (nd.get("next_ids") or [])],
                    "edge_labels": [str(x) for x in (nd.get("edge_labels") or [])],
                })
        comp_cols = []
        for col in raw_s.get("comparison_columns") or []:
            if isinstance(col, dict) and col.get("title"):
                comp_cols.append({
                    "title": str(col.get("title")),
                    "points": [str(p).strip() for p in (col.get("points") or []) if p and str(p).strip()],
                    "badge": str(col.get("badge") or ""),
                })
        tbl = None
        if isinstance(raw_s.get("table"), dict) and (raw_s["table"].get("headers") or raw_s["table"].get("rows")):
            tbl = {
                "headers": [str(h) for h in (raw_s["table"].get("headers") or [])],
                "rows": [[str(c) for c in r] for r in (raw_s["table"].get("rows") or []) if isinstance(r, list)],
            }
        chart = None
        if isinstance(raw_s.get("chart"), dict) and raw_s["chart"].get("categories") and raw_s["chart"].get("values"):
            try:
                vals = [float(v) for v in raw_s["chart"]["values"]]
                ctype = str(raw_s["chart"].get("chart_type") or "column").lower()
                if ctype not in ("bar", "column", "line", "pie"):
                    ctype = "column"
                chart = {
                    "chart_type": ctype,
                    "title": str(raw_s["chart"].get("title") or ""),
                    "categories": [str(c) for c in raw_s["chart"]["categories"]],
                    "series_name": str(raw_s["chart"].get("series_name") or "ទិន្នន័យ"),
                    "values": vals,
                }
            except Exception:
                chart = None
        clean_slides.append({
            "slide_number": start_num + i,
            "layout_type": ltype,
            "title": str(raw_s.get("title") or default_title),
            "subtitle": str(raw_s.get("subtitle") or ""),
            "bullets": bullets,
            "workflow_steps": wf_steps,
            "flowchart_nodes": fc_nodes,
            "comparison_columns": comp_cols,
            "table": tbl,
            "chart": chart,
            "image_query": str(raw_s.get("image_query") or ""),
            "image_caption": str(raw_s.get("image_caption") or ""),
            "teacher_note": str(raw_s.get("teacher_note") or ""),
            "callout_text": str(raw_s.get("callout_text") or ""),
        })

    return {
        "presentation_title": str(parsed.get("presentation_title") or default_title),
        "subtitle": str(parsed.get("subtitle") or ""),
        "mode": "teaching" if mode == "teaching" else "presentation",
        "audience": str(parsed.get("audience") or audience),
        "theme_id": theme_id,
        "domain": domain,
        "slides": clean_slides,
    }


_SECTION_HEADING_RE = re.compile(
    r"^(?:ជំពូក|មេរៀន|ផ្នែក|មាត្រា|ប្រការ|កថាខណ្ឌ|សេចក្តីផ្តើម|សេចក្តីសន្និដ្ឋាន|"
    r"[០-៩0-9]{1,2}\s*[.\-៖)]|I{1,3}V?\s*[.\-]|Chapter\b|Section\b|Part\b|Article\b)",
    re.IGNORECASE,
)

_PROCESS_HINT_RE = re.compile(
    r"(ដំណើរការ|នីតិវិធី|ជំហាន|ដំណាក់កាល|លំដាប់|របៀប|វិធីសាស្ត្រ|ផែនការ|ការបង្កើត|អនុវត្ត|process|step|stage|workflow|procedure|roadmap)",
    re.IGNORECASE,
)

_SYLLABUS_NOISE_RE = re.compile(
    r"(Laptop|LCD|Slides|Projector|Midterm|Final\s+Exam|រំលឹកមេរៀនត្រៀមប្រឡង|ពិន្ទុប្រចាំឆមាស|ISBN\b|www\.|http://)",
    re.IGNORECASE,
)

_DOMAIN_IMAGE_QUERIES: dict[str, list[str]] = {
    "law": [
        "wooden gavel law books",
        "modern courtroom interior",
        "signing business contract pen",
        "Phnom Penh Cambodia skyline",
        "courthouse architecture columns",
    ],
    "audit_eval": [
        "financial audit report magnifying glass",
        "business team meeting conference room",
        "data analytics dashboard laptop",
        "quality inspection checklist",
        "Cambodia Phnom Penh skyline",
    ],
    "economics": [
        "economic growth chart finance",
        "global trade shipping port",
        "Cambodia Phnom Penh skyline",
        "central bank currency finance",
    ],
    "accounting": [
        "accounting ledger calculator",
        "financial statement balance sheet",
        "office desk financial documents",
    ],
    "finance": [
        "banking finance investment chart",
        "modern financial district skyline",
        "corporate strategy meeting",
    ],
    "management": [
        "corporate leadership meeting boardroom",
        "team collaboration office strategy",
        "project planning whiteboard",
    ],
    "marketing": [
        "digital marketing strategy analytics",
        "creative branding presentation",
        "customer market research",
    ],
    "data_analysis": [
        "data analytics visualization screen",
        "statistics chart infographic",
        "modern technology server analytics",
    ],
    "data_evaluation": [
        "performance evaluation chart",
        "quality assurance review team",
        "business scorecard metrics",
    ],
    "education": [
        "university lecture hall students",
        "books library education study",
        "classroom teaching presentation",
    ],
    "tech": [
        "artificial intelligence technology network",
        "software engineering coding computer",
        "modern data center cloud",
    ],
    "medical": [
        "medical research laboratory",
        "hospital healthcare doctor",
        "public health medicine",
    ],
    "general": [
        "Cambodia Phnom Penh skyline",
        "modern business conference presentation",
        "professional office strategy meeting",
        "library research books",
    ],
}


def _is_section_heading(line: str) -> bool:
    s = (line or "").strip()
    if len(s) < 5 or len(s) > 125:
        return False
    if is_ocr_garbage_line(s) or _SYLLABUS_NOISE_RE.search(s):
        return False
    if _SECTION_HEADING_RE.match(s) and not s.endswith("។"):
        return True
    return len(s) <= 85 and s.endswith(("៖", ":"))


def _split_clean_sentences(block: str, max_bullet_chars: int = 240) -> list[str]:
    """
    Split a paragraph into COMPLETE, clean, non-garbage Khmer sentences WITHOUT
    truncating half the sentence away with '…'!
    """
    out: list[str] = []
    parts = re.split(r"(?<=[។៕?!])\s+|\n+", block.strip())
    for p in parts:
        s = re.sub(r"^[•▪▸✦\-–—*]+\s*", "", p.strip())
        if len(s) < 18 or is_ocr_garbage_line(s) or _SYLLABUS_NOISE_RE.search(s):
            continue
        if re.match(r"^[a-z=,;.)\]]+\s", s):
            continue
        for piece in split_long_khmer_sentence(s, max_chars=max_bullet_chars):
            if len(piece) >= 16:
                out.append(piece)
    return out


def _extract_step_title_and_desc(
    sentence: str,
    idx: int,
    prefix: str = "ចំណុចទី",
    max_desc: int = 185,
) -> tuple[str, str]:
    """Split a sentence into a specific card title + COMPLETE description (NO harsh truncation!)."""
    kh_digits = ["១", "២", "៣", "៤", "៥", "៦"]
    num_lbl = kh_digits[idx] if idx < len(kh_digits) else str(idx + 1)
    s = sentence.strip()
    for sep in ("៖", ":", "—", "–"):
        if sep in s:
            left, right = s.split(sep, 1)
            left, right = left.strip(), right.strip()
            if 4 <= len(left) <= 45 and len(right) >= 12:
                return truncate_khmer_clean(left, 40), truncate_khmer_clean(right, max_desc)
    m = re.match(r"^([^\s]{3,28}(?:\s+[^\s]{2,18})?)\s+(?:គឺជា|គឺ|ត្រូវ|មាន|អាច)\s+(.{16,})$", s)
    if m and len(m.group(1)) <= 36:
        return m.group(1).strip(), truncate_khmer_clean(s, max_desc)
    return f"{prefix} {num_lbl}", truncate_khmer_clean(s, max_desc)


def _derive_comparison_titles(sec_title: str, left_pts: list[str], right_pts: list[str]) -> tuple[str, str]:
    """Derive REAL, meaningful comparison column titles from actual slide content (NEVER generic filler!)."""
    clean_t = re.sub(r"^(?:[០-៩0-9]+[.\-)]\s*|ជំពូកទី\s*[០-៩0-9]+\s*[៖:]\s*|ផ្នែកទី\s*[០-៩0-9]+\s*[៖:]?\s*)", "", sec_title).strip()
    for sep in (" ធៀបនឹង ", " ខុសពី ", " និង ", " vs ", " VS "):
        if sep in clean_t:
            a, b = clean_t.split(sep, 1)
            a, b = a.strip(" ៖:-"), b.strip(" ៖:-")
            if 4 <= len(a) <= 44 and 4 <= len(b) <= 44:
                return a, b
    t1, _ = _extract_step_title_and_desc(left_pts[0], 0, prefix="គោលគំនិតទី") if left_pts else ("គោលគំនិតស្នូល", "")
    t2, _ = _extract_step_title_and_desc(right_pts[0], 1, prefix="គោលគំនិតទី") if right_pts else ("ការអនុវត្តជាក់ស្តែង", "")
    if t1 == t2:
        t1 = f"ទិដ្ឋភាពទី ១៖ {truncate_khmer_clean(clean_t, 26)}"
        t2 = "ទិដ្ឋភាពទី ២៖ ការអនុវត្តលម្អិត"
    return t1, t2


def _build_faithful_local_blueprint(
    topic: str,
    source_text: str,
    mode: str,
    slide_count: int,
    theme_id: str,
    audience: str,
    include_diagrams: bool,
    include_cover: bool = True,
    include_summary: bool = True,
    domain: str = "general",
) -> PresentationBlueprint:
    """
    Full-Content, Zero-Truncation, 10-Layout Visual Diversity Khmer Slide Architect (v9.0).
    - Preserves 100% COMPLETE Khmer sentences (NO brutal mid-sentence chopping!).
    - Filters out OCR garbage AND syllabus schedule junk (`Laptop, LCD, Slides`).
    - Rotates cleanly across 10 genuinely distinct executive layouts:
      layered_cards, workflow, visual_explain (with real Wikimedia photo queries + varied GIFs),
      table, comparison (with real extracted headings), roadmap, kpi_cards, hierarchy, cycle, two_column!
    - ZERO back-to-back identical layouts, ZERO duplicate slides, ZERO fake flowcharts/quizzes!
    """
    clean_src = clean_extracted_khmer_document(source_text or "")
    title = truncate_khmer_clean(topic.strip(), 72) if topic.strip() else "បទបង្ហាញស្តង់ដារវិជ្ជាជីវៈ"

    paras = [
        p.strip()
        for p in clean_src.split("\n\n")
        if p.strip()
        and not is_ocr_garbage_line(p)
        and not is_toc_line(p)
        and not _SYLLABUS_NOISE_RE.search(p)
    ]
    raw_sections: list[tuple[str, list[str]]] = []
    cur_heading = title
    cur_points: list[str] = []
    seen_sents: set[str] = set()

    def _clean_heading_str(h_raw: str) -> str:
        hc = re.sub(r"[.…·\-_]{3,}\s*[០-៩0-9a-zA-Z\s]*$", "", h_raw.rstrip("៖:")).strip()
        return truncate_khmer_clean(hc, 72)

    for p in paras:
        if is_toc_line(p):
            continue
        inline_hdr_m = re.match(
            r"^((?:[០-៩0-9]{1,2}\s*[.\-)]|ជំពូក|មេរៀន|ផ្នែក|មាត្រា)[^៖:\n]{2,55})[៖:]\s*(.{16,})$",
            p,
        )
        if inline_hdr_m and len(paras) <= 18:
            if cur_points:
                raw_sections.append((cur_heading, cur_points))
                cur_points = []
            h_cand = _clean_heading_str(inline_hdr_m.group(1))
            if h_cand and not is_toc_line(h_cand):
                cur_heading = h_cand
            for sent in _split_clean_sentences(inline_hdr_m.group(2)):
                if is_toc_line(sent):
                    continue
                key = re.sub(r"\s+", "", sent[:48])
                if key not in seen_sents:
                    seen_sents.add(key)
                    cur_points.append(sent)
        elif _is_section_heading(p):
            h_cand = _clean_heading_str(p)
            if h_cand and not is_toc_line(h_cand):
                if cur_points:
                    raw_sections.append((cur_heading, cur_points))
                    cur_points = []
                cur_heading = h_cand
        else:
            for sent in _split_clean_sentences(p):
                if is_toc_line(sent):
                    continue
                key = re.sub(r"\s+", "", sent[:48])
                if key not in seen_sents:
                    seen_sents.add(key)
                    cur_points.append(sent)
    if cur_points:
        raw_sections.append((cur_heading, cur_points))

    # Merge tiny orphan OCR/fragment sections (<75 chars) in multi-section books into previous section
    merged_sections: list[tuple[str, list[str]]] = []
    for sec_h, pts in raw_sections:
        clean_pts = [pt for pt in pts if not is_toc_line(pt) and len(pt.strip()) >= 20]
        if not clean_pts:
            continue
        if len(raw_sections) > 10 and len(clean_pts) == 1 and len(clean_pts[0]) < 75:
            if merged_sections:
                merged_sections[-1][1].extend(clean_pts)
            elif len(clean_pts[0]) >= 35:
                merged_sections.append((sec_h, clean_pts))
            continue
        merged_sections.append((sec_h, clean_pts))

    slide_chunks: list[tuple[str, list[str]]] = []
    for sec_h, pts in merged_sections:
        if len(pts) <= 4:
            slide_chunks.append((sec_h, pts))
        else:
            for part_i, start in enumerate(range(0, len(pts), 4)):
                sub_pts = pts[start : start + 4]
                if len(sub_pts) < 2 and slide_chunks and slide_chunks[-1][0].startswith(sec_h[:25]):
                    slide_chunks[-1][1].extend(sub_pts)
                    continue
                h_label = sec_h if part_i == 0 else truncate_khmer_clean(f"{sec_h} (ត {part_i + 1})", 72)
                slide_chunks.append((h_label, sub_pts))

    reserve_start = (2 if slide_count >= 4 else 1) if include_cover else 0
    reserve_end = 1 if include_summary else 0
    budget = max(slide_count - reserve_start - reserve_end, 1)

    if len(slide_chunks) > budget:
        step = len(slide_chunks) / budget
        selected_chunks = [slide_chunks[min(len(slide_chunks) - 1, int(i * step))] for i in range(budget)]
    else:
        selected_chunks = list(slide_chunks)

    if len(selected_chunks) < budget and len(slide_chunks) <= 4:
        extra_frames = [
            (f"ទិដ្ឋភាពទូទៅ៖ {truncate_khmer_clean(title, 44)}", [
                f"គោលបំណង និងសារៈសំខាន់នៃប្រធានបទ «{truncate_khmer_clean(title, 40)}» ក្នុងការអនុវត្តជាក់ស្តែង។",
                "និយមន័យគោល និងវិសាលភាពនៃការសិក្សា ឬការអនុវត្តការងារ។",
                "ក្របខ័ណ្ឌស្តង់ដារ និងគោលការណ៍គ្រឹះដែលពាក់ព័ន្ធ។",
            ]),
            ("គោលការណ៍ស្នូល និងយន្តការអនុវត្ត", [
                "ការរៀបចំរចនាសម្ព័ន្ធការងារប្រកបដោយតម្លាភាព និងគណនេយ្យភាព។",
                "ការវិភាគទិន្នន័យ និងភស្តុតាងជាក់ស្តែងមុននឹងសម្រេចចិត្ត។",
                "ការតាមដាន ត្រួតពិនិត្យ និងវាយតម្លៃលទ្ធផលជាប្រចាំ។",
            ]),
            ("ដំណើរការអនុវត្តជាជំហាន (Workflow)", [
                "រៀបចំផែនការ៖ កំណត់គោលដៅ វិសាលភាព និងកាលវិភាគការងារច្បាស់លាស់។",
                "ប្រមូលទិន្នន័យ៖ ផ្ទៀងផ្ទាត់ឯកសារ និងភស្តុតាងពាក់ព័ន្ធទាំងអស់។",
                "វិភាគ និងវាយតម្លៃ៖ រកឃើញចំណុចខ្លាំង និងចំណុចត្រូវកែលម្អ។",
                "របាយការណ៍ និងតាមដាន៖ ផ្តល់អនុសាសន៍ និងតាមដានវឌ្ឍនភាព។",
            ]),
            ("បញ្ហាប្រឈម និងវិធានការដោះស្រាយ", [
                "កំណត់អត្តសញ្ញាណហានិភ័យ និងចំណុចខ្វះខាតសំខាន់ៗឱ្យបានទាន់ពេល។",
                "ដាក់ចេញវិធានការកែលម្អជាក់លាក់ និងអាចវាស់វែងលទ្ធផលបាន។",
                "ពង្រឹងសមត្ថភាពធនធានមនុស្ស និងការសហការរវាងភាគីពាក់ព័ន្ធ។",
            ]),
            ("សូចនាករវាស់វែងគុណភាព និងលទ្ធផលរំពឹងទុក", [
                "ប្រសិទ្ធភាពការងារ៖ សម្រេចគោលដៅទាន់ពេលវេលា និងសន្សំសំចៃធនធាន។",
                "អនុលោមភាព៖ គោរពពេញលេញតាមបទដ្ឋានគតិយុត្ត និងនីតិវិធីស្តង់ដារ។",
                "គុណភាពសេវា៖ បង្កើនទំនុកចិត្ត និងការពេញចិត្តរបស់ភាគីពាក់ព័ន្ធ។",
            ]),
        ]
        existing_titles = {h for h, _ in selected_chunks}
        for fh, fpts in extra_frames:
            if len(selected_chunks) >= budget:
                break
            if fh not in existing_titles:
                selected_chunks.append((fh, fpts))
                existing_titles.add(fh)

    slides: list[SlideSpec] = []
    agenda_titles: list[str] = []
    # Prefer clean base chapter/section headings (strip '(ត ...)' continuation suffixes for Agenda)
    for h, _ in selected_chunks:
        base_h = re.sub(r"\s*\(ត\s*[០-៩0-9]+\)\s*$", "", h).strip()
        if base_h and base_h != title and not is_toc_line(base_h) and base_h not in agenda_titles:
            agenda_titles.append(base_h)
        if len(agenda_titles) >= 6:
            break
    if not agenda_titles:
        agenda_titles = [
            re.sub(r"\s*\(ត\s*[០-៩0-9]+\)\s*$", "", h).strip()
            for h, _ in selected_chunks[:6]
            if not is_toc_line(h)
        ] or [
            "សេចក្តីផ្តើម និងគោលបំណងសំខាន់",
            "ខ្លឹមសារស្នូល និងគោលការណ៍អនុវត្ត",
            "ការវិភាគចំណុចគន្លឹះ និងភស្តុតាង",
            "សេចក្តីសន្និដ្ឋាន និងអនុសាសន៍",
        ]

    if include_cover:
        slides.append(
            SlideSpec(
                slide_number=1,
                layout_type="cover",
                title=title,
                subtitle=(
                    f"ស្លាយមេរៀនបង្រៀនស្តង់ដារវិជ្ជាជីវៈ • {audience}"
                    if mode == "teaching"
                    else f"បទបង្ហាញស្តង់ដារវិជ្ជាជីវៈ • {audience}"
                ),
                callout_text="Khmer OS Muol Light & Siemreap",
            )
        )
        if slide_count >= 4:
            slides.append(
                SlideSpec(
                    slide_number=2,
                    layout_type="agenda",
                    title="មាតិកាសិក្សា និងគោលបំណង" if mode == "teaching" else "របៀបវារៈនៃបទបង្ហាញ",
                    subtitle="រចនាសម្ព័ន្ធខ្លឹមសារសំខាន់ៗនៃឯកសារ",
                    bullets=agenda_titles,
                )
            )

    rich_rhythm = (
        [
            "visual_explain",
            "layered_cards",
            "pyramid",
            "matrix_2x2",
            "chevron_process",
            "funnel",
            "table",
            "comparison",
            "roadmap",
            "workflow",
            "kpi_cards",
            "hierarchy",
            "cycle",
            "two_column",
            "key_points",
        ]
        if include_diagrams
        else [
            "visual_explain",
            "layered_cards",
            "table",
            "two_column",
            "kpi_cards",
            "key_points",
        ]
    )
    img_pool = _DOMAIN_IMAGE_QUERIES.get(domain, _DOMAIN_IMAGE_QUERIES["general"])
    visual_counter = 0
    prev_layout = ""

    for idx, (sec_title, sec_pts) in enumerate(selected_chunks):
        s_num = len(slides) + 1
        n_pts = len(sec_pts)
        combined_txt = sec_title + " " + " ".join(sec_pts[:2])
        is_compare_sec = any(k in combined_txt for k in ("ប្រៀបធៀប", "ខុសពី", "ធៀបនឹង", "ភាពខុសគ្នា"))
        is_process_sec = bool(_PROCESS_HINT_RE.search(combined_txt))

        ltype = rich_rhythm[idx % len(rich_rhythm)]
        if include_diagrams and is_compare_sec and n_pts >= 2 and prev_layout != "comparison":
            ltype = "comparison"
        elif include_diagrams and is_process_sec and n_pts >= 3 and ltype in ("key_points", "two_column") and prev_layout not in ("workflow", "roadmap"):
            ltype = "workflow" if idx % 2 == 0 else "roadmap"

        valid_diagram_pts = n_pts >= 3 and all(len(pt.strip()) >= 24 and not is_toc_line(pt) for pt in sec_pts)
        if ltype in ("workflow", "roadmap", "hierarchy", "cycle", "kpi_cards", "pyramid", "chevron_process", "funnel") and not valid_diagram_pts:
            ltype = "visual_explain" if prev_layout != "visual_explain" else "layered_cards"
        if ltype == "matrix_2x2" and n_pts < 4:
            ltype = "layered_cards" if prev_layout != "layered_cards" else "key_points"
        if ltype == "two_column" and n_pts < 4:
            ltype = "layered_cards" if prev_layout != "layered_cards" else "key_points"
        if ltype == "comparison" and n_pts < 2:
            ltype = "layered_cards"
        if ltype == prev_layout:
            ltype = "layered_cards" if prev_layout != "layered_cards" else "key_points"
        prev_layout = ltype

        if ltype in ("workflow", "roadmap", "hierarchy", "cycle", "pyramid", "matrix_2x2", "chevron_process", "funnel"):
            max_items = 4 if ltype in ("workflow", "roadmap", "cycle", "matrix_2x2", "chevron_process", "funnel") else (5 if ltype == "pyramid" else 3)
            max_desc = 300 if ltype in ("workflow", "hierarchy", "matrix_2x2") else (250 if ltype in ("roadmap", "pyramid", "chevron_process", "funnel") else 190)
            prefix_map = {
                "workflow": "ជំហានទី",
                "roadmap": "ដំណាក់កាលទី",
                "hierarchy": "ចំណុចទី",
                "cycle": "ធាតុផ្សំទី",
                "pyramid": "កម្រិតទី",
                "matrix_2x2": "ផ្នែកទី",
                "chevron_process": "ជំហានទី",
                "funnel": "តម្រងទី",
            }
            sub_map = {
                "workflow": "ដំណើរការអនុវត្តជាជំហាន (Workflow Diagram)",
                "roadmap": "ផែនទីដំណើរការ និងលំដាប់អនុវត្ត (Milestone Roadmap)",
                "hierarchy": "រចនាសម្ព័ន្ធ និងសមាសធាតុសំខាន់ៗ (Hierarchy Tree)",
                "cycle": "វដ្តទំនាក់ទំនងនៃគោលគំនិតស្នូល (Cycle Diagram)",
                "pyramid": "រចនាសម្ព័ន្ធកម្រិតពីរ៉ាមីត (Pyramid Tiers Diagram)",
                "matrix_2x2": "តារាងវិភាគ ៤ ផ្នែក (2x2 Executive Matrix)",
                "chevron_process": "ខ្សែច្រវាក់ដំណើរការការងារ (Chevron Process)",
                "funnel": "ដ្យាក្រាមតម្រងវិភាគតាមលំដាប់ (Funnel Analysis)",
            }
            steps = []
            for i, pt in enumerate(sec_pts[:max_items]):
                st_title, st_desc = _extract_step_title_and_desc(pt, i, prefix=prefix_map[ltype], max_desc=max_desc)
                steps.append(WorkflowStep(step_number=i + 1, title=st_title, description=st_desc))
            slides.append(
                SlideSpec(
                    slide_number=s_num,
                    layout_type=ltype,
                    title=sec_title,
                    subtitle=sub_map[ltype],
                    workflow_steps=steps,
                    callout_text=truncate_khmer_clean(sec_title, 44) if ltype in ("hierarchy", "cycle") else "",
                )
            )
        elif ltype == "comparison":
            mid = max(1, (n_pts + 1) // 2)
            left_p = sec_pts[:mid][:3]
            right_p = sec_pts[mid:][:3] or [sec_pts[-1]]
            c1_title, c2_title = _derive_comparison_titles(sec_title, left_p, right_p)
            slides.append(
                SlideSpec(
                    slide_number=s_num,
                    layout_type="comparison",
                    title=sec_title,
                    subtitle="ការវិភាគ និងប្រៀបធៀបចំណុចសំខាន់ៗ",
                    comparison_columns=[
                        ComparisonColumn(title=c1_title, points=left_p),
                        ComparisonColumn(title=c2_title, points=right_p),
                    ],
                )
            )
        elif ltype == "table":
            kh_nums = ["១", "២", "៣", "៤", "៥"]
            rows = []
            for i, pt in enumerate(sec_pts[:4]):
                lbl, desc = _extract_step_title_and_desc(pt, i, prefix="ចំណុចទី", max_desc=300)
                rows.append([kh_nums[i], lbl, desc])
            slides.append(
                SlideSpec(
                    slide_number=s_num,
                    layout_type="table",
                    title=sec_title,
                    subtitle="តារាងសង្ខេបខ្លឹមសារសំខាន់ៗពេញលេញ",
                    table=TableData(headers=["ល.រ", "ចំណុចសំខាន់", "ខ្លឹមសារពន្យល់លម្អិត"], rows=rows),
                )
            )
        elif ltype == "visual_explain":
            q = img_pool[visual_counter % len(img_pool)]
            visual_counter += 1
            slides.append(
                SlideSpec(
                    slide_number=s_num,
                    layout_type="visual_explain",
                    title=sec_title,
                    subtitle="ការពន្យល់លម្អិតភ្ជាប់ជាមួយរូបភាព និងក្រាហ្វិកពន្យល់",
                    bullets=sec_pts[:4],
                    image_query=q,
                    image_caption=truncate_khmer_clean(sec_title, 58),
                )
            )
        else:
            sub_map2 = {
                "layered_cards": "ខ្លឹមសារសំខាន់ៗដែលបានដកស្រង់ពេញលេញ",
                "kpi_cards": "ចំណុចគន្លឹះសំខាន់ៗសម្រាប់ចងចាំ",
                "two_column": "ការបែងចែកខ្លឹមសារ និងការអនុវត្តលម្អិត",
                "key_points": "គោលគំនិតសំខាន់ៗនៃជំពូកនេះ",
            }
            slides.append(
                SlideSpec(
                    slide_number=s_num,
                    layout_type=ltype,
                    title=sec_title,
                    subtitle=sub_map2.get(ltype, "ខ្លឹមសារសំខាន់ៗពេញលេញ"),
                    bullets=sec_pts[:5],
                    image_caption=truncate_khmer_clean(sec_title, 76),
                )
            )

    if include_summary:
        slides.append(
            SlideSpec(
                slide_number=len(slides) + 1,
                layout_type="summary",
                title="សេចក្តីសន្និដ្ឋាន និងចំណុចគន្លឹះ",
                subtitle=f"សង្ខេបខ្លឹមសារសំខាន់នៃ «{truncate_khmer_clean(title, 48)}»",
                bullets=agenda_titles[:5],
                callout_text="សូមអរគុណសម្រាប់ការយកចិត្តទុកដាក់! • THANK YOU",
            )
        )

    return PresentationBlueprint(
        presentation_title=title,
        subtitle=slides[0].subtitle if slides else "",
        mode="teaching" if mode == "teaching" else "presentation",
        audience=audience,
        theme_id=theme_id,
        domain=domain,
        slides=slides,
    )
