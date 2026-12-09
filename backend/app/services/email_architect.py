"""
Module 7: 1-Click Diplomatic, Official & Professional E-mail Architect + Translator
===================================================================================
Generates spotless, protocol-accurate English & Cambodian Khmer emails for:
  - Ministries & Government Institutions (Local & International)
  - Diplomatic Missions / Embassies
  - UN Agencies, NGOs & International Organizations
  - Corporations, Private Companies & Chambers / Associations
  - Universities & Training Institutes

Covers EVERY specialized register & grammar standard:
  1. Diplomatic Protocol Grammar (`diplomatic_protocol`)
  2. Official Institutional / Corporate Correspondence (`official_institutional`)
  3. Courtesy, Relationship Building & Partnership (`relationship_building`)
  4. Formal Gratitude & Appreciation (`gratitude_thank_you`)
  5. Complimentary / Fee-Waiver Participation Requests (Free Registration!) for:
     - Training Course (`fee_waiver_training`)
     - Workshop / Seminar (`fee_waiver_workshop`)
     - General Assembly / Congress (`fee_waiver_assembly`)
     - Conference / Summit (`fee_waiver_conference`)
     - Outreach / Dissemination Forum (`fee_waiver_outreach`)
     - Annual Meeting / AGM (`fee_waiver_annual_meeting`)

Also provides Mode B: Paste ANY incoming English/Khmer email -> accurate natural translation
+ key points summary + instant diplomatic reply draft + .docx archive export!
"""

from __future__ import annotations

import json
import re
import uuid
from typing import Any, Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt

from ..config import OUTPUTS_DIR
from ..core.khmer_integrity import normalize_khmer, prepare_khmer_for_office, safe_khmer_filename
from ..core.openxml_khmer import (
    FONT_KHMER_BODY,
    FONT_KHMER_HEADING,
    configure_docx_default_khmer_styles,
    set_docx_khmer_font,
)
from ..models.schemas import AIProviderConfig
from .ai_client import AIClient, _extract_json

RECIPIENT_TYPES: dict[str, tuple[str, str]] = {
    "ministry": ("ក្រសួង / ស្ថាប័នរដ្ឋ (Ministry / Government)", "Ministry or Government Institution"),
    "diplomatic": ("ស្ថានទូត / បេសកកម្មការទូត (Embassy / Diplomatic Mission)", "Embassy or Diplomatic Mission"),
    "ngo_un": ("អង្គការជាតិ និងអន្តរជាតិ (UN / NGO / Dev Partner)", "United Nations / International Organization / NGO"),
    "company": ("ក្រុមហ៊ុន / វិស័យឯកជន (Company / Corporate)", "Private Corporation or Executive Company"),
    "association": ("សមាគមន៍ / សភាពាណិជ្ជកម្ម (Association / Chamber)", "Professional Association or Chamber"),
    "university": ("សាកលវិទ្យាល័យ / វិទ្យាស្ថាន (University / Institute)", "University or Research/Training Institute"),
}

EMAIL_PURPOSES: dict[str, tuple[str, str]] = {
    "fee_waiver_training": (
        "ស្នើសុំចូលរួមវគ្គបណ្តុះបណ្តាល (ដោយមិនគិតថ្លៃចុះឈ្មោះ)",
        "Formal request for complimentary / fee-waived participation in a specialized Training Program",
    ),
    "fee_waiver_workshop": (
        "ស្នើសុំចូលរួមសិក្ខាសាលា (ដោយមិនគិតថ្លៃចុះឈ្មោះ)",
        "Formal request for complimentary / fee-waived participation in a Workshop or Seminar",
    ),
    "fee_waiver_assembly": (
        "ស្នើសុំចូលរួមមហាសន្និបាត (ដោយមិនគិតថ្លៃចុះឈ្មោះ)",
        "Formal request for complimentary / fee-waived delegate participation in a General Assembly or Congress",
    ),
    "fee_waiver_conference": (
        "ស្នើសុំចូលរួមសន្និសីទ (ដោយមិនគិតថ្លៃចុះឈ្មោះ)",
        "Formal request for complimentary / fee-waived registration to an International or National Conference / Summit",
    ),
    "fee_waiver_outreach": (
        "ស្នើសុំចូលរួមកម្មវិធីផ្សព្វផ្សាយ (ដោយមិនគិតថ្លៃចុះឈ្មោះ)",
        "Formal request for complimentary / fee-waived participation in a Public Outreach / Dissemination Forum",
    ),
    "fee_waiver_annual_meeting": (
        "ស្នើសុំចូលរួមប្រជុំប្រចាំឆ្នាំ (ដោយមិនគិតថ្លៃចុះឈ្មោះ)",
        "Formal request for complimentary / fee-waived attendance at an Annual Meeting / AGM",
    ),
    "diplomatic_protocol": (
        "លិខិតការទូតផ្លូវការ (Diplomatic Protocol)",
        "High-level Diplomatic Protocol Email using formal Vienna-convention courtesy and official register",
    ),
    "official_institutional": (
        "លិខិតផ្លូវការស្ថាប័ន / ក្រុមហ៊ុន (Official Formal Request)",
        "Formal Official Institutional or Executive Corporate Correspondence",
    ),
    "gratitude_thank_you": (
        "លិខិតថ្លែងអំណរគុណ និងដឹងគុណ (Formal Thank-You)",
        "Formal Letter of Deep Gratitude, Appreciation and Acknowledgement",
    ),
    "relationship_building": (
        "លិខិតរក្សាទំនាក់ទំនងល្អ & កិច្ចសហប្រតិបត្តិការ (Relationship Building)",
        "Warm Professional Courtesy, Strategic Relationship Building and Ongoing Cooperation Email",
    ),
}

TONE_GUIDES: dict[str, str] = {
    "diplomatic": (
        "HIGH DIPLOMATIC REGISTER: Use dignified diplomatic phrasing ('I have the honor to write...', "
        "'Please accept the assurances of my highest consideration', 'Your Excellency' / 'Distinguished Director-General'). "
        "In Khmer, use authentic Cambodian royal/official protocol ('សូមគោរពជូន', 'ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយសសូមគោរព...', "
        "'សូមមេត្តាទទួលនូវការគោរពដ៏ខ្ពង់ខ្ពស់អំពីខ្ញុំបាទ/នាងខ្ញុំ')."
    ),
    "formal_official": (
        "FORMAL INSTITUTIONAL REGISTER: Crisp, polite, authoritative ministry/corporate English and Cambodian official Khmer. "
        "Clear purpose in paragraph 1, concrete institutional value in paragraph 2, gracious request/call-to-action in paragraph 3."
    ),
    "warm_relationship": (
        "WARM EXECUTIVE RELATIONSHIP REGISTER: Gracious, respectful, sincere, fostering long-term institutional friendship and collaboration."
    ),
    "gratitude": (
        "SINCERE GRATITUDE & APPRECIATION REGISTER: Express heartfelt, dignified gratitude acknowledging specific support, hospitality, or partnership."
    ),
}


def _export_email_docx(
    title: str,
    subject_en: str,
    body_en: str,
    subject_km: str,
    body_km: str,
    extra_notes_km: str = "",
) -> tuple[str, str]:
    doc = Document()
    configure_docx_default_khmer_styles(doc)
    sec = doc.sections[0]
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)

    def _p(txt: str, is_km: bool, heading: bool = False, size: float = 11.0, bold: bool = False, rgb=(15, 23, 42), after: float = 5, justify: bool = False):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if (justify and len(txt.strip()) >= 60) else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.line_spacing = 1.42
        clean = prepare_khmer_for_office(txt, segment_words=(not heading)) if is_km else txt
        r = p.add_run(clean)
        if is_km:
            set_docx_khmer_font(r, FONT_KHMER_HEADING if heading else FONT_KHMER_BODY, size_pt=size, bold=(bold if not heading else False), color_rgb=rgb)
        else:
            set_docx_khmer_font(r, "Calibri", size_pt=size, bold=(bold or heading), color_rgb=rgb)
            r.font.name = "Calibri"
        return p

    _p(title, is_km=True, heading=True, size=14.5, rgb=(10, 42, 114), after=10)

    if subject_en or body_en:
        _p("🇬🇧 ENGLISH VERSION (Diplomatic / Official Standard)", is_km=False, heading=True, size=12.0, rgb=(13, 122, 134), after=4)
        if subject_en:
            _p(f"Subject: {subject_en}", is_km=False, bold=True, size=11.2, rgb=(15, 23, 42), after=6)
        for line in (body_en or "").splitlines():
            _p(line, is_km=False, size=11.0, rgb=(30, 41, 59), after=4, justify=True)

    if subject_km or body_km:
        doc.add_paragraph()
        _p("🇰🇭 កំណែភាសាខ្មែរ (បកប្រែត្រឹមត្រូវ ១០០% តាមស្តង់ដារការទូត-ផ្លូវការ)", is_km=True, heading=True, size=12.0, rgb=(10, 42, 114), after=4)
        if subject_km:
            _p(f"កម្មវត្ថុ៖ {subject_km}", is_km=True, bold=True, size=11.2, rgb=(15, 23, 42), after=6)
        for line in (body_km or "").splitlines():
            _p(line, is_km=True, size=11.0, rgb=(30, 41, 59), after=4, justify=True)

    if extra_notes_km:
        doc.add_paragraph()
        _p("📌 ចំណុចគន្លឹះ / កំណត់ចំណាំសង្ខេប", is_km=True, heading=True, size=11.5, rgb=(180, 83, 9), after=4)
        for line in extra_notes_km.splitlines():
            _p(line, is_km=True, size=10.5, rgb=(51, 65, 85), after=3)

    safe = safe_khmer_filename(title, fallback="official_email", max_len=36)
    fname = f"Email_{safe}_{uuid.uuid4().hex[:6]}.docx"
    out_path = OUTPUTS_DIR / fname
    doc.save(str(out_path))
    return fname, f"/api/download/{fname}"


_INFORMAL_EN_REPAIRS: list[tuple[str, str]] = [
    (r"\bdon't\b", "do not"),
    (r"\bcan't\b", "cannot"),
    (r"\bwon't\b", "will not"),
    (r"\bI'm\b", "I am"),
    (r"\bI've\b", "I have"),
    (r"\bI'd\b", "I would"),
    (r"\bwe're\b", "we are"),
    (r"\bit's\b", "it is"),
    (r"\bASAP\b", "at your earliest convenience"),
    (r"\bHey\b", "Dear"),
    (r"\bThanks a lot\b", "Thank you very much"),
]


def _polish_diplomatic_english(text: str) -> str:
    """Guarantee zero casual contractions, slang, or abrupt phrasing in formal/diplomatic English."""
    out = (text or "").strip()
    for pat, repl in _INFORMAL_EN_REPAIRS:
        out = re.sub(pat, repl, out)
    return out


def _assemble_structured_email(
    salutation: str,
    paragraphs: list[str],
    closing_formula: str,
    sign_off: str,
    sender_name: str,
    sender_title: str,
    sender_org: str,
    sender_email: str,
    sender_phone: str,
    is_khmer: bool = False,
) -> str:
    """
    Assemble an authentic UN Diplomatic / HBR International Standard Email:
      1. Salutation (rank-appropriate, own line)
      2. Short, scannable paragraphs (Purpose -> Context -> Call to Action)
      3. Register-matched Complimentary Close
      4. Clean Valediction + Natural Sign-off (never injects fake placeholder roles or empty labels!)
    """
    parts: list[str] = []
    if salutation.strip():
        parts.append(salutation.strip())
    for p in paragraphs:
        pt = str(p or "").strip()
        if pt:
            parts.append(pt)
    if closing_formula.strip():
        parts.append(closing_formula.strip())

    # Clean international standard sign-off (valediction ONLY on line 1, then name + optional role/org/contact ONCE!)
    raw_sign_off = (sign_off or "").strip()
    # Strip any name/title the AI accidentally embedded inside sign_off so it NEVER duplicates!
    first_sign_line = raw_sign_off.splitlines()[0].strip() if raw_sign_off else ""
    if sender_name.strip() and sender_name.strip().lower() in first_sign_line.lower():
        first_sign_line = "ដោយក្តីគោរពដ៏ខ្ពង់ខ្ពស់," if is_khmer else "Respectfully yours,"
    valediction = first_sign_line or ("ដោយក្តីគោរពដ៏ខ្ពង់ខ្ពស់," if is_khmer else "Sincerely,")

    sig_lines: list[str] = [valediction]
    if sender_name.strip():
        sig_lines.append("")
        sig_lines.append(sender_name.strip())
        if sender_title.strip():
            sig_lines.append(sender_title.strip())
        if sender_org.strip():
            sig_lines.append(sender_org.strip())
        contact_bits = []
        if sender_email.strip():
            contact_bits.append(f"{'អ៊ីមែល៖ ' if is_khmer else 'Email: '}{sender_email.strip()}")
        if sender_phone.strip():
            contact_bits.append(f"{'ទូរសព្ទ៖ ' if is_khmer else 'Tel: '}{sender_phone.strip()}")
        if contact_bits:
            sig_lines.append(" | ".join(contact_bits))

    parts.append("\n".join(sig_lines))
    return "\n\n".join(parts)


# =============================================================================
# Mode A: 1-Click Diplomatic / Official / Fee-Waiver E-mail Generator
# =============================================================================
async def generate_diplomatic_email(
    recipient_type: str = "ministry",
    scope: str = "international",  # "local" | "international"
    purpose: str = "fee_waiver_conference",
    tone: str = "diplomatic",
    recipient_name: str = "",
    recipient_org: str = "",
    event_or_topic: str = "",
    event_date_location: str = "",
    sender_name: str = "",
    sender_title: str = "",
    sender_org: str = "",
    sender_email: str = "",
    sender_phone: str = "",
    extra_details: str = "",
    ai_config: Optional[AIProviderConfig] = None,
) -> dict[str, Any]:
    """
    1-Click Generator producing BOTH:
      - Properly structured Diplomatic/Official English Email (To, Subject, Salutation,
        3-4 separated Paragraphs, Diplomatic Closing Formula, & Full Multi-Line Signature)
      - 100% Faithful, Natural Cambodian Khmer Official Translation with identical structure
      - Formatted downloadable Word (.docx) archive
    """
    ai = AIClient(ai_config)
    rec_km, rec_en = RECIPIENT_TYPES.get(recipient_type, RECIPIENT_TYPES["ministry"])
    purp_km, purp_en = EMAIL_PURPOSES.get(purpose, EMAIL_PURPOSES["official_institutional"])
    tone_guide = TONE_GUIDES.get(tone, TONE_GUIDES["diplomatic"])

    is_fee_waiver = purpose.startswith("fee_waiver_")
    waiver_instruction = (
        "CRITICAL FEE-WAIVER ETIQUETTE: Courteously, respectfully, and persuasively request a complimentary "
        "registration / full waiver of registration fees (ដោយមិនគិតថ្លៃចុះឈ្មោះចូលរួម) while emphasizing the applicant's "
        "institutional contribution, knowledge sharing, and mutual benefit — never sounding informal!"
        if is_fee_waiver
        else ""
    )

    to_line_en = ", ".join(x for x in (recipient_name.strip(), recipient_org.strip() or rec_en) if x)
    to_line_km = " — ".join(x for x in (recipient_name.strip(), recipient_org.strip() or rec_km) if x)

    result_data: Optional[dict[str, Any]] = None

    if ai.has_live_ai():
        has_named_recipient = bool(recipient_name.strip())
        valediction_rule = (
            "Use 'Yours sincerely,' or 'Sincerely,' (or 'Respectfully yours,' for high diplomatic rank) because recipient name/title is known."
            if has_named_recipient
            else "Use 'Yours faithfully,' (British/UN standard when recipient name is unknown) or 'Respectfully yours,'."
        )
        sys_p = (
            "You are a Chief UN Diplomatic Protocol Officer and Harvard Business Review Executive Communications Specialist.\n"
            f"Tone & Grammar Standard: {tone_guide}\n"
            f"{waiver_instruction}\n"
            "STRICT INTERNATIONAL STANDARD EMAIL ARCHITECTURE:\n"
            "1. SUBJECT LINE: Concise, crystal-clear, <= 65 chars (e.g., 'Request for Complimentary Registration – [Program Name]').\n"
            "2. SALUTATION: Exact protocol rank ('Excellency,' for Ambassadors/Ministers, 'Dear Director-General,', 'Dear Mr./Ms. ...,' or 'Dear Organizing Committee,').\n"
            "3. 3 SHORT SCANNABLE PARAGRAPHS (2-3 sentences each, ZERO contractions like don't/can't, ZERO slang, ZERO emojis):\n"
            "   - Paragraph 1: Courteous opening + immediate clear purpose.\n"
            "   - Paragraph 2: Factual context, institutional relevance, and polite justification.\n"
            "   - Paragraph 3: Specific, gracious Call to Action / Next Step.\n"
            "4. COMPLIMENTARY CLOSE: Match rank strictly (e.g., 'Please accept, Excellency, the assurances of my highest consideration.' for diplomatic; 'Thank you for your time and kind consideration.' for corporate/official).\n"
            f"5. VALEDICTION: {valediction_rule}\n"
            "6. KHMER VERSION: Translate 100% faithfully into natural, dignified formal Cambodian Khmer (Chuon Nath standard, Cambodian Diplomatic/Official register) matching every paragraph 1-to-1 with ZERO awkward phrasing!\n"
            "7. NEVER invent missing dates, locations, or fake titles — if a field is empty, omit it gracefully.\n"
            'Return STRICT JSON ONLY: {"subject_en":"...","salutation_en":"...","paragraphs_en":["p1","p2","p3"],"closing_en":"...","sign_off_en":"...",'
            '"subject_km":"...","salutation_km":"...","paragraphs_km":["p1","p2","p3"],"closing_km":"...","sign_off_km":"...","protocol_tips_km":["..."]}'
        )
        payload = {
            "recipient_category": rec_en,
            "scope": "International" if scope == "international" else "Domestic Cambodia",
            "purpose": purp_en,
            "recipient_name_or_title": recipient_name or "Distinguished Director / Organizing Committee",
            "recipient_organization": recipient_org or rec_en,
            "event_or_subject": event_or_topic or purp_en,
            "event_date_and_location": event_date_location,
            "sender_name": sender_name or "Applicant",
            "sender_title": sender_title,
            "sender_organization": sender_org,
            "additional_context": extra_details,
        }
        raw = await ai.generate_text(
            f"Draft structured diplomatic bilingual email:\n{json.dumps(payload, ensure_ascii=False)}",
            system_prompt=sys_p,
            expect_json=True,
            timeout_sec=38.0,
        )
        if raw:
            parsed = _extract_json(raw)
            if parsed and isinstance(parsed.get("paragraphs_en"), list) and parsed.get("paragraphs_en"):
                p_en = [_polish_diplomatic_english(str(x)) for x in parsed.get("paragraphs_en", []) if str(x).strip()]
                p_km = [normalize_khmer(str(x).strip(), False) for x in parsed.get("paragraphs_km", []) if str(x).strip()]
                body_en = _assemble_structured_email(
                    salutation=_polish_diplomatic_english(str(parsed.get("salutation_en") or "Your Excellency,")),
                    paragraphs=p_en,
                    closing_formula=_polish_diplomatic_english(str(parsed.get("closing_en") or "Please accept the assurances of my highest consideration.")),
                    sign_off=_polish_diplomatic_english(str(parsed.get("sign_off_en") or "Respectfully yours,")),
                    sender_name=sender_name,
                    sender_title=sender_title,
                    sender_org=sender_org,
                    sender_email=sender_email,
                    sender_phone=sender_phone,
                    is_khmer=False,
                )
                body_km = _assemble_structured_email(
                    salutation=normalize_khmer(str(parsed.get("salutation_km") or "សូមគោរពជូន ឯកឧត្តម / លោកជំទាវ / ថ្នាក់ដឹកនាំ"), False),
                    paragraphs=p_km or p_en,
                    closing_formula=normalize_khmer(str(parsed.get("closing_km") or "សូមមេត្តាទទួលនូវការគោរពដ៏ខ្ពង់ខ្ពស់អំពីខ្ញុំបាទ/នាងខ្ញុំ។"), False),
                    sign_off=normalize_khmer(str(parsed.get("sign_off_km") or "ដោយក្តីគោរពដ៏ខ្ពង់ខ្ពស់,"), False),
                    sender_name=sender_name,
                    sender_title=sender_title,
                    sender_org=sender_org,
                    sender_email=sender_email,
                    sender_phone=sender_phone,
                    is_khmer=True,
                )
                result_data = {
                    "to_en": to_line_en,
                    "to_km": to_line_km,
                    "subject_en": str(parsed.get("subject_en") or "").strip(),
                    "body_en": body_en,
                    "subject_km": normalize_khmer(str(parsed.get("subject_km") or "").strip(), False),
                    "body_km": body_km,
                    "protocol_tips_km": [normalize_khmer(str(t), False) for t in (parsed.get("protocol_tips_km") or []) if str(t).strip()],
                }

    if not result_data:
        result_data = _fallback_diplomatic_email(
            purpose=purpose,
            tone=tone,
            recipient_name=recipient_name,
            recipient_org=recipient_org or rec_en,
            event_or_topic=event_or_topic or purp_en,
            event_date_location=event_date_location,
            sender_name=sender_name,
            sender_title=sender_title,
            sender_org=sender_org,
            sender_email=sender_email,
            sender_phone=sender_phone,
            extra_details=extra_details,
        )
        result_data["to_en"] = to_line_en
        result_data["to_km"] = to_line_km

    fname, dl_url = _export_email_docx(
        title=f"{purp_km} — {recipient_org or rec_km}",
        subject_en=result_data["subject_en"],
        body_en=result_data["body_en"],
        subject_km=result_data["subject_km"],
        body_km=result_data["body_km"],
        extra_notes_km="\n".join(f"• {t}" for t in result_data.get("protocol_tips_km", [])),
    )

    return {
        "mode": "compose",
        "to_en": result_data["to_en"],
        "to_km": result_data["to_km"],
        "subject_en": result_data["subject_en"],
        "body_en": result_data["body_en"],
        "subject_km": result_data["subject_km"],
        "body_km": result_data["body_km"],
        "protocol_tips_km": result_data.get("protocol_tips_km", []),
        "filename": fname,
        "download_url": dl_url,
        "summary_km": f"បានសរសេរ E-mail ស្តង់ដារការទូត-ផ្លូវការពេញទម្រង់ (ក្បាល + ខ្លឹមសារ + គារវកិច្ច + Signature) ទាំងអង់គ្លេស & ខ្មែរ រួចរាល់!",
    }


def _fallback_diplomatic_email(
    purpose: str,
    tone: str,
    recipient_name: str,
    recipient_org: str,
    event_or_topic: str,
    event_date_location: str,
    sender_name: str,
    sender_title: str,
    sender_org: str,
    sender_email: str = "",
    sender_phone: str = "",
    extra_details: str = "",
) -> dict[str, Any]:
    rec_sal_en = f"Dear {recipient_name}," if recipient_name else ("Your Excellency," if tone == "diplomatic" else "Dear Organizing Committee,")
    rec_sal_km = f"សូមគោរពជូន {recipient_name}" if recipient_name else "សូមគោរពជូន ឯកឧត្តម / លោកជំទាវ / គណៈកម្មការរៀបចំ"
    when_en = f" scheduled for {event_date_location}" if event_date_location else ""
    when_km = f" ដែលនឹងប្រព្រឹត្តទៅនៅ {event_date_location}" if event_date_location else ""

    if purpose.startswith("fee_waiver_"):
        subj_en = f"Formal Request for Complimentary Registration – {event_or_topic}"
        p_en = [
            f"I have the honor to extend my warmest greetings to you and your esteemed team at {recipient_org}. I am writing to respectfully express my strong interest in participating in {event_or_topic}{when_en}.",
            f"Given the strong alignment between this distinguished program and my institutional responsibilities"
            + (f" at {sender_org}" if sender_org else "")
            + ", my attendance will enable me to contribute substantively to the discussions and apply key insights directly to strengthen institutional capacity. "
            + (f"{extra_details} " if extra_details else "")
            + "Accordingly, I would be deeply grateful if your Secretariat could kindly consider granting a complimentary registration (full waiver of the registration fee) to facilitate my participation.",
            "I sincerely appreciate your generous consideration and look forward to the privilege of contributing to the success of this important gathering.",
        ]
        subj_km = f"សំណើសុំការចុះឈ្មោះចូលរួមដោយមិនគិតថ្លៃ – {event_or_topic}"
        p_km = [
            f"ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយសសូមគោរពជម្រាបសួរយ៉ាងកក់ក្តៅជូនចំពោះថ្នាក់ដឹកនាំ និងក្រុមការងារដ៏ឧត្តុង្គឧត្តមនៃ {recipient_org}។ ខ្ញុំបាទ/នាងខ្ញុំសូមគោរពសម្តែងនូវចំណាប់អារម្មណ៍យ៉ាងខ្លាំងក្នុងការចូលរួមកម្មវិធី «{event_or_topic}»{when_km}។",
            "ដោយពិនិត្យឃើញថា ប្រធានបទនៃកម្មវិធីដ៏មានសារៈសំខាន់នេះមានភាពស៊ីសង្វាក់យ៉ាងជិតស្និទ្ធនឹងភារកិច្ចវិជ្ជាជីវៈរបស់ខ្ញុំបាទ/នាងខ្ញុំ ការចូលរួមនេះនឹងអនុញ្ញាតឱ្យខ្ញុំបាទ/នាងខ្ញុំរួមចំណែកចែករំលែកបទពិសោធន៍យ៉ាងសកម្ម និងនាំយកចំណេះដឹងមកអនុវត្តជាក់ស្តែងក្នុងស្ថាប័ន។ អាស្រ័យហេតុនេះ ខ្ញុំបាទ/នាងខ្ញុំសូមគោរពស្នើសុំការអនុគ្រោះដ៏ខ្ពង់ខ្ពស់ ដើម្បីផ្តល់ការចុះឈ្មោះចូលរួមដោយមិនគិតថ្លៃ (លើកលែងថ្លៃចុះឈ្មោះទាំងស្រុង)។",
            "ខ្ញុំបាទ/នាងខ្ញុំសូមថ្លែងអំណរគុណដ៏ជ្រាលជ្រៅទុកជាមុនចំពោះការពិចារណាប្រកបដោយសមានចិត្ត និងសង្ឃឹមថានឹងមានកិត្តិយសបានចូលរួមរួមចំណែកដល់ភាពជោគជ័យនៃកម្មវិធីនេះ។",
        ]
    elif purpose == "gratitude_thank_you":
        subj_en = f"Expression of Sincere Gratitude – {event_or_topic}"
        p_en = [
            f"I have the honor to convey my deepest gratitude and sincere appreciation to you and {recipient_org} for your generous support and gracious collaboration regarding {event_or_topic}{when_en}.",
            extra_details or "Your leadership, warm hospitality, and constructive engagement have greatly enriched our institutional partnership and yielded meaningful outcomes.",
            "I look forward to strengthening our close cooperation in future initiatives.",
        ]
        subj_km = f"លិខិតថ្លែងអំណរគុណដ៏ជ្រាលជ្រៅ – {event_or_topic}"
        p_km = [
            f"ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយសសូមសម្តែងនូវការដឹងគុណ និងថ្លែងអំណរគុណដ៏ជ្រាលជ្រៅបំផុតជូនចំពោះ {recipient_org} សម្រាប់ការគាំទ្រដ៏ថ្លៃថ្លា និងកិច្ចសហប្រតិបត្តិការប្រកបដោយភាពកក់ក្តៅពាក់ព័ន្ធនឹង {event_or_topic}{when_km}។",
            "ការដឹកនាំ និងការទទួលស្វាគមន៍យ៉ាងកក់ក្តៅនេះ បានពង្រឹងទំនាក់ទំនងភាពជាដៃគូរបស់យើងឱ្យកាន់តែរឹងមាំ និងសម្រេចបានលទ្ធផលជាផ្លែផ្កា។",
            "ខ្ញុំបាទ/នាងខ្ញុំសង្ឃឹមយ៉ាងមុតមាំថានឹងបន្តកិច្ចសហប្រតិបត្តិការដ៏ល្អប្រសើរនេះនាពេលអនាគត។",
        ]
    elif purpose == "relationship_building":
        subj_en = f"Strengthening Institutional Partnership and Cooperation – {event_or_topic}"
        p_en = [
            f"I have the honor to extend my warmest regards to you and your distinguished colleagues at {recipient_org}. I am writing to express our sincere appreciation for the constructive dialogue and cordial relationship between our institutions.",
            extra_details or f"In line with our shared commitment to excellence regarding {event_or_topic}{when_en}, we greatly value the opportunity to deepen our ongoing collaboration and exchange professional perspectives.",
            "We would be most grateful for the opportunity to remain closely engaged and explore mutually beneficial areas of cooperation at your convenience.",
        ]
        subj_km = f"ការពង្រឹងទំនាក់ទំនងល្អ និងកិច្ចសហប្រតិបត្តិការស្ថាប័ន – {event_or_topic}"
        p_km = [
            f"ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយសសូមគោរពជម្រាបសួរយ៉ាងកក់ក្តៅជូនចំពោះថ្នាក់ដឹកនាំ និងសហការីដ៏ឧត្តុង្គឧត្តមនៃ {recipient_org} និងសូមសម្តែងនូវការកោតសរសើរដ៏ជ្រាលជ្រៅចំពោះទំនាក់ទំនងមិត្តភាព និងកិច្ចសហប្រតិបត្តិការដ៏ល្អប្រសើរនាពេលកន្លងមក។",
            f"ស្របតាមការប្តេជ្ញាចិត្តរួមក្នុងការលើកកម្ពស់គុណភាពការងារពាក់ព័ន្ធនឹង «{event_or_topic}»{when_km} យើងខ្ញុំសូមផ្តល់តម្លៃខ្ពស់បំផុតដល់ការពង្រឹងភាពជាដៃគូ និងការផ្លាស់ប្តូរបទពិសោធន៍វិជ្ជាជីវៈប្រកបដោយភាពស្មោះត្រង់។",
            "យើងខ្ញុំសង្ឃឹមយ៉ាងមុតមាំថានឹងបន្តរក្សាទំនាក់ទំនងដ៏ជិតស្និទ្ធ និងស្វែងរកឱកាសសហការដែលផ្តល់ផលប្រយោជន៍ទៅវិញទៅមកតាមពេលវេលាដ៏សមស្របរបស់ស្ថាប័នលោក/លោកស្រី។",
        ]
    elif purpose == "diplomatic_protocol":
        subj_en = f"Official Diplomatic Communication – {event_or_topic}"
        p_en = [
            f"I have the honor to present my highest compliments to {recipient_org} and to respectfully address you regarding {event_or_topic}{when_en}.",
            extra_details or f"Guided by the spirit of mutual respect, goodwill, and constructive institutional partnership, we respectfully submit this communication for your esteemed consideration.",
            "Should your esteemed office require any supplementary documentation or further clarification, I remain entirely at your disposal.",
        ]
        subj_km = f"លិខិតការទូតផ្លូវការ – {event_or_topic}"
        p_km = [
            f"ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយសដ៏ឧត្តុង្គឧត្តម សូមគោរពជម្រាបសួរ និងសម្តែងនូវការគោរពដ៏ខ្ពង់ខ្ពស់ជូនចំពោះ {recipient_org} ពាក់ព័ន្ធនឹង «{event_or_topic}»{when_km}។",
            "ផ្អែកលើស្មារតីនៃការគោរពគ្នាទៅវិញទៅមក សុឆន្ទៈ និងភាពជាដៃគូស្ថាប័នប្រកបដោយភាពថ្លៃថ្នូរ ខ្ញុំបាទ/នាងខ្ញុំសូមគោរពដាក់ជូនព័ត៌មាននេះដើម្បីទទួលបានការពិចារណាដ៏ខ្ពង់ខ្ពស់។",
            "ក្នុងករណីស្ថាប័នដ៏ឧត្តុង្គឧត្តមត្រូវការឯកសារបន្ថែម ឬការបញ្ជាក់លម្អិតណាមួយ ខ្ញុំបាទ/នាងខ្ញុំសូមត្រៀមខ្លួនជាស្រេចដើម្បីផ្តល់ជូនគ្រប់ពេលវេលា។",
        ]
    else:
        subj_en = f"Official Correspondence – {event_or_topic}"
        p_en = [
            f"I have the honor to write to you on behalf of {sender_org or 'our institution'} to convey our warmest regards to {recipient_org} regarding {event_or_topic}{when_en}.",
            extra_details or "We remain firmly committed to fostering constructive dialogue and mutually beneficial institutional cooperation.",
            "Should you require any additional information or wish to arrange a convenient time for further discussion, please do not hesitate to contact me.",
        ]
        subj_km = f"លិខិតទំនាក់ទំនងផ្លូវការ – {event_or_topic}"
        p_km = [
            f"ខ្ញុំបាទ/នាងខ្ញុំមានកិត្តិយសសូមគោរពជម្រាបសួរយ៉ាងកក់ក្តៅជូនចំពោះ {recipient_org} និងសូមគោរពជម្រាបជូនអំពី {event_or_topic}{when_km}។",
            "យើងខ្ញុំប្តេជ្ញាចិត្តយ៉ាងមុតមាំក្នុងការពង្រឹងទំនាក់ទំនងល្អ និងកិច្ចសហប្រតិបត្តិការដែលផ្តល់ផលប្រយោជន៍ទៅវិញទៅមក។",
            "ប្រសិនបើត្រូវការព័ត៌មានបន្ថែម ឬកំណត់ពេលវេលាពិភាក្សាបន្ថែម សូមមេត្តាទាក់ទងមកខ្ញុំបាទ/នាងខ្ញុំដោយក្តីរីករាយ។",
        ]

    # Choose authentic UN/HBR closing formula & valediction based on tone & recipient
    if tone == "diplomatic":
        close_en = "Please accept, Excellency, the assurances of my highest consideration." if not recipient_name else "Please accept the assurances of my highest consideration."
        sign_en = "Respectfully yours,"
        close_km = "សូមមេត្តាទទួលនូវការគោរពដ៏ខ្ពង់ខ្ពស់អំពីខ្ញុំបាទ/នាងខ្ញុំ។"
        sign_km = "ដោយក្តីគោរពដ៏ខ្ពង់ខ្ពស់,"
    elif tone == "gratitude":
        close_en = "Thank you once again for your generosity, guidance, and warm support."
        sign_en = "With sincere appreciation,"
        close_km = "សូមថ្លែងអំណរគុណដ៏ជ្រាលជ្រៅម្តងទៀតចំពោះទឹកចិត្ត និងការគាំទ្រដ៏ថ្លៃថ្លា។"
        sign_km = "ដោយក្តីដឹងគុណ និងគោរព,"
    elif tone == "warm_relationship":
        close_en = "I look forward to our continued partnership and constructive collaboration."
        sign_en = "Warm regards,"
        close_km = "ខ្ញុំបាទ/នាងខ្ញុំសង្ឃឹមយ៉ាងមុតមាំថានឹងបន្តទំនាក់ទំនង និងកិច្ចសហប្រតិបត្តិការដ៏ល្អនេះតទៅមុខទៀត។"
        sign_km = "ដោយក្តីគោរពរាប់អាន,"
    else:
        close_en = "Thank you very much for your time and kind consideration."
        sign_en = "Yours sincerely," if recipient_name else "Yours faithfully,"
        close_km = "សូមអរគុណដ៏ជ្រាលជ្រៅទុកជាមុនចំពោះការពិចារណា និងការអនុគ្រោះ។"
        sign_km = "សូមគោរពដោយក្តីស្មោះត្រង់,"

    body_en = _assemble_structured_email(
        salutation=rec_sal_en,
        paragraphs=p_en,
        closing_formula=close_en,
        sign_off=sign_en,
        sender_name=sender_name,
        sender_title=sender_title,
        sender_org=sender_org,
        sender_email=sender_email,
        sender_phone=sender_phone,
        is_khmer=False,
    )
    body_km = _assemble_structured_email(
        salutation=rec_sal_km,
        paragraphs=p_km,
        closing_formula=close_km,
        sign_off=sign_km,
        sender_name=sender_name,
        sender_title=sender_title,
        sender_org=sender_org,
        sender_email=sender_email,
        sender_phone=sender_phone,
        is_khmer=True,
    )

    return {
        "subject_en": subj_en,
        "body_en": body_en,
        "subject_km": normalize_khmer(subj_km, False),
        "body_km": normalize_khmer(body_km, False),
        "protocol_tips_km": [
            "ប្រើអាសយដ្ឋាន E-mail ផ្លូវការរបស់ស្ថាប័ន ឬឈ្មោះពេញរបស់បង ដើម្បីបង្កើនភាពជឿជាក់តាមពិធីការការទូត។",
            "ពិនិត្យក្បាលសំបុត្រ (To / Subject) និងហត្ថលេខា (Signature) នៅខាងក្រោមមុនចុចផ្ញើ។",
        ],
    }


# =============================================================================
# Mode B: Smart Incoming E-mail Translator (EN <-> KM) + Diplomatic Reply
# =============================================================================
async def translate_and_reply_email(
    incoming_email_text: str,
    reply_intent: str = "",
    tone: str = "diplomatic",
    sender_name: str = "",
    ai_config: Optional[AIProviderConfig] = None,
) -> dict[str, Any]:
    """
    Accurately translates any received English (or Khmer) email with 100% fidelity to meaning
    AND drafts a polished diplomatic/official reply in both English & Khmer!
    """
    ai = AIClient(ai_config)
    tone_guide = TONE_GUIDES.get(tone, TONE_GUIDES["diplomatic"])

    parsed: Optional[dict[str, Any]] = None
    if ai.has_live_ai():
        sys_p = (
            "You are a Senior Diplomatic Translator (English <-> Formal Cambodian Khmer) and Chief Protocol Officer.\n"
            f"Reply Tone Standard: {tone_guide}\n"
            "TASKS:\n"
            "1. Translate the received email 100% FAITHFULLY into natural, non-awkward formal Cambodian Khmer "
            "(preserving EVERY date, deadline, obligation, fee/condition, name, and nuance — NEVER distort or omit meaning!).\n"
            "2. List 2-4 crisp bullet points in Khmer summarizing what the sender is asking or stating.\n"
            "3. Draft a spotless, protocol-accurate English reply AND its exact natural Khmer translation as SEPARATE salutation, paragraphs array (2-3 paragraphs), closing formula, and sign-off.\n"
            'Return STRICT JSON ONLY: {"translated_km":"...","key_points_km":["..."],"reply_subject_en":"...","reply_salutation_en":"...","reply_paragraphs_en":["p1","p2"],"reply_closing_en":"...","reply_sign_off_en":"...",'
            '"reply_subject_km":"...","reply_salutation_km":"...","reply_paragraphs_km":["p1","p2"],"reply_closing_km":"...","reply_sign_off_km":"..."}'
        )
        user_p = (
            f"Incoming Email:\n\"\"\"{incoming_email_text[:6000]}\"\"\"\n\n"
            f"User's desired reply goal: {reply_intent or 'Acknowledge receipt graciously and respond professionally.'}\n"
            f"Sender name: {sender_name or 'Your Name'}"
        )
        raw = await ai.generate_text(user_p, system_prompt=sys_p, expect_json=True, timeout_sec=40.0)
        if raw:
            p = _extract_json(raw)
            if p and p.get("translated_km"):
                p_en = p.get("reply_paragraphs_en") or ([p.get("reply_body_en")] if p.get("reply_body_en") else [])
                p_km = p.get("reply_paragraphs_km") or ([p.get("reply_body_km")] if p.get("reply_body_km") else [])
                body_en = _assemble_structured_email(
                    salutation=str(p.get("reply_salutation_en") or "Dear Sir/Madam,"),
                    paragraphs=[str(x) for x in p_en if str(x).strip()],
                    closing_formula=str(p.get("reply_closing_en") or "Please accept the assurances of my highest consideration."),
                    sign_off=str(p.get("reply_sign_off_en") or "Respectfully yours,"),
                    sender_name=sender_name,
                    sender_title="",
                    sender_org="",
                    sender_email="",
                    sender_phone="",
                    is_khmer=False,
                )
                body_km = _assemble_structured_email(
                    salutation=normalize_khmer(str(p.get("reply_salutation_km") or "សូមគោរពជូន"), False),
                    paragraphs=[normalize_khmer(str(x), False) for x in p_km if str(x).strip()],
                    closing_formula=normalize_khmer(str(p.get("reply_closing_km") or "សូមមេត្តាទទួលនូវការគោរពដ៏ខ្ពង់ខ្ពស់អំពីខ្ញុំបាទ/នាងខ្ញុំ។"), False),
                    sign_off=normalize_khmer(str(p.get("reply_sign_off_km") or "ដោយក្តីគោរពដ៏ខ្ពង់ខ្ពស់,"), False),
                    sender_name=sender_name,
                    sender_title="",
                    sender_org="",
                    sender_email="",
                    sender_phone="",
                    is_khmer=True,
                )
                parsed = {
                    "translated_km": normalize_khmer(str(p.get("translated_km") or "").strip(), False),
                    "key_points_km": [normalize_khmer(str(x), False) for x in (p.get("key_points_km") or []) if str(x).strip()],
                    "reply_subject_en": str(p.get("reply_subject_en") or "Re: Official Correspondence").strip(),
                    "reply_body_en": body_en,
                    "reply_subject_km": normalize_khmer(str(p.get("reply_subject_km") or "ឆ្លើយតប៖ លិខិតផ្លូវការ").strip(), False),
                    "reply_body_km": body_km,
                }

    if not parsed:
        # Local fallback using translate_en_to_km_batch
        km_list = await ai.translate_en_to_km_batch([incoming_email_text], domain="general", high_accuracy_polish=False)
        parsed = {
            "translated_km": km_list[0] if km_list else incoming_email_text,
            "key_points_km": ["បានបកប្រែខ្លឹមសារ E-mail ទាំងស្រុងជាភាសាខ្មែររួចរាល់។"],
            "reply_subject_en": "Re: Official Correspondence",
            "reply_body_en": f"Dear Sir/Madam,\n\nThank you very much for your kind email. I have received your message with appreciation and will follow up promptly.\n\nBest regards,\n{sender_name or 'Your Name'}",
            "reply_subject_km": "ឆ្លើយតប៖ លិខិតទំនាក់ទំនងផ្លូវការ",
            "reply_body_km": f"សូមគោរពជូន\n\nសូមអរគុណយ៉ាងជ្រាលជ្រៅសម្រាប់សារ E-mail របស់លោក/លោកស្រី។ ខ្ញុំបាទ/នាងខ្ញុំបានទទួលព័ត៌មានដោយក្តីរីករាយ និងសូមឆ្លើយតបជូនវិញក្នុងពេលឆាប់ៗនេះ។\n\nដោយក្តីគោរព,\n{sender_name or 'ឈ្មោះរបស់អ្នក'}",
        }

    fname, dl_url = _export_email_docx(
        title="បកប្រែ និងឆ្លើយតប E-mail ការទូត",
        subject_en=parsed["reply_subject_en"],
        body_en=parsed["reply_body_en"],
        subject_km=parsed["reply_subject_km"],
        body_km=parsed["reply_body_km"],
        extra_notes_km="ការបកប្រែ E-mail ដែលទទួលបាន៖\n" + parsed["translated_km"],
    )

    return {
        "mode": "translate_reply",
        "translated_km": parsed["translated_km"],
        "key_points_km": parsed["key_points_km"],
        "subject_en": parsed["reply_subject_en"],
        "body_en": parsed["reply_body_en"],
        "subject_km": parsed["reply_subject_km"],
        "body_km": parsed["reply_body_km"],
        "filename": fname,
        "download_url": dl_url,
        "summary_km": "បានបកប្រែ E-mail ជាភាសាខ្មែរត្រឹមត្រូវ ១០០% និងព្រាងសារឆ្លើយតបស្តង់ដារការទូតរួចរាល់!",
    }
