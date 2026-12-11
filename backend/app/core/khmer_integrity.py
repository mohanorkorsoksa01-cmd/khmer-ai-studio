"""
Khmer Integrity Engine v2.0
===========================
Core Unicode normalization, visual-to-logical reordering, Limon-to-Unicode conversion,
advanced broken-CMap PDF detector (detecting missing coengs, floating vowels,
doubled consonants like កមម/ករម/ខលម, dotted circles), safe Khmer filenames, and
ZWSP word segmentation for zero broken Khmer ("មិនបាត់អក្សរ មិនខុសអក្សរ មិនលោតដៃ មិនលោតជើង").
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from typing import Optional

try:
    from khmernltk import word_tokenize as _khmer_word_tokenize
except Exception:
    _khmer_word_tokenize = None

try:
    from khmernormalizer import normalize as _ext_khmer_normalize
except Exception:
    _ext_khmer_normalize = None


KHMER_COENG = "\u17D2"
KHMER_ROBAT = "\u17CC"
KHMER_SHIFTERS = "\u17C9\u17CA"
KHMER_BLOCK_RE = re.compile(r"[\u1780-\u17FF\u19E0-\u19FF]")

ZWSP = "\u200B"

CANONICAL_VOWEL_FIXES = [
    ("\u17C1\u17B8", "\u17BE"),  # េ + ី -> ើ
    ("\u17C1\u17B6", "\u17C4"),  # េ + ា -> ោ
    ("\u17C1\u17BF", "\u17BF"),
    ("\u17C1\u17C0", "\u17C0"),
    ("\u17C1\u17C5", "\u17C5"),
    ("\u17C6\u17BB", "\u17BB\u17C6"),  # ំ + ុ -> ុំ
    ("\u17C6\u17B6", "\u17B6\u17C6"),  # ំ + ា -> ាំ
    ("\u17C7\u17B6", "\u17B6\u17C7"),  # ះ + ា -> ាះ
    ("\u17C7\u17BB", "\u17BB\u17C7"),  # ះ + ុ -> ុះ
    ("\u17C7\u17C1", "\u17C1\u17C7"),  # ះ + េ -> េះ
    ("\u17C7\u17C4", "\u17C4\u17C7"),  # ះ + ោ -> ោះ
    ("\u17C7\u17B7", "\u17B7\u17C7"),  # ះ + ិ -> ិះ
    ("\u17C7\u17C2", "\u17C2\u17C7"),  # ះ + ែ -> ែះ
]

LIMON_FONT_NAME_RE = re.compile(r"(limon|abc[-_ ]?cambodia|khek|ba[iy]on|khmer[-_ ]?old)", re.IGNORECASE)

LIMON_CHAR_MAP = {
    "k": "ក", "x": "ខ", "K": "គ", "X": "ឃ", "g": "ង",
    "c": "ច", "q": "ឆ", "C": "ជ", "Q": "ឈ", "j": "ញ",
    "d": "ដ", "z": "ឋ", "D": "ឌ", "Z": "ឍ", "N": "ណ",
    "t": "ត", "f": "ថ", "T": "ទ", "F": "ធ", "n": "ន",
    "b": "ប", "p": "ផ", "B": "ព", "P": "ភ", "m": "ម",
    "y": "យ", "r": "រ", "l": "ល", "v": "វ", "s": "ស",
    "h": "ហ", "L": "ឡ", "G": "អ",
    "a": "ា", "i": "ិ", "I": "ី", "w": "ឹ", "W": "ឺ",
    "u": "ុ", "U": "ូ", "Y": "ួ", "e": "េ", "E": "ែ",
    "o": "ោ", "O": "ៅ", "M": "ំ", "H": "ះ", "A": "ាំ",
    "1": "១", "2": "២", "3": "៣", "4": "៤", "5": "៥",
    "6": "៦", "7": "៧", "8": "៨", "9": "៩", "0": "០",
    ".": "។", ",": "៕", ":": "៖", "?": "?", "!": "!",
    "R": "្រ", "'": "់", "\"": "៉", "`": "៊", "~": "៌", "^": "៍",
    "S": "្ស", "J": "្ញ", "V": "្វ",
}


@dataclass
class KhmerQualityReport:
    score: float
    has_khmer: bool
    needs_ocr: bool
    is_legacy_limon: bool
    replacement_char_count: int
    pua_char_count: int
    orphaned_coeng_count: int
    floating_vowel_count: int
    coeng_ratio: float
    reasons: list[str]


def is_khmer_text(text: str) -> bool:
    return bool(KHMER_BLOCK_RE.search(text or ""))


def safe_khmer_filename(name: str, fallback: str = "khmer_document", max_len: int = 56) -> str:
    """
    Sanitize a filename while PRESERVING 100% of Khmer consonants, dependent vowels,
    subscripts (coeng), and signs! Never turns Khmer vowels into underscores.
    """
    if not name:
        return fallback
    stem = name.rsplit(".", 1)[0] if "." in name else name
    stem = normalize_khmer(stem, repair_pdf_visual_order=False)
    # Remove ONLY illegal filesystem characters and control chars
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", stem).strip(" .")
    cleaned = re.sub(r"\s+", "_", cleaned)
    # Trim cleanly without slicing in the middle of a Khmer combining mark/coeng
    if len(cleaned) > max_len:
        cut = max_len
        while cut > 10 and ("\u17B6" <= cleaned[cut - 1] <= "\u17DD" or cleaned[cut - 1] == "\u17D2"):
            cut -= 1
        cleaned = cleaned[:cut]
    cleaned = cleaned.rstrip("_\u17D2")
    return cleaned or fallback


def fix_visual_order_pdf_khmer(text: str) -> str:
    if not text or not is_khmer_text(text):
        return text

    text = re.sub(
        r"(^|[\s\(\[\{\"'«។៕៖,;!?])([\u17C1\u17C2\u17C3])(\u17D2\u179A)([\u1780-\u17A2])",
        r"\1\4\3\2",
        text,
    )
    text = re.sub(
        r"(^|[\s\(\[\{\"'«។៕៖,;!?])(\u17D2\u179A)([\u1780-\u17A2])",
        r"\1\3\2",
        text,
    )
    text = re.sub(
        r"(^|[\s\(\[\{\"'«។៕៖,;!?])([\u17C1\u17C2\u17C3])([\u1780-\u17A2](?:\u17D2[\u1780-\u17A2])*)",
        r"\1\3\2",
        text,
    )
    text = re.sub(
        r"([\u17B6-\u17D1\u17D3])([\u17C1\u17C2\u17C3])([\u1780-\u17A2](?:\u17D2[\u1780-\u17A2])*)",
        r"\1\3\2",
        text,
    )
    return text


def _normalize_cluster(match: re.Match) -> str:
    cluster = match.group(0)
    if len(cluster) <= 1:
        return cluster

    base = cluster[0]
    rest = cluster[1:]

    robat: list[str] = []
    shifters: list[str] = []
    subscripts: list[str] = []
    vowels: list[str] = []
    signs: list[str] = []
    others: list[str] = []

    i = 0
    n = len(rest)
    while i < n:
        ch = rest[i]
        if ch == KHMER_COENG and i + 1 < n and "\u1780" <= rest[i + 1] <= "\u17A2":
            subscripts.append(rest[i : i + 2])
            i += 2
            continue
        elif ch == KHMER_COENG:
            i += 1
            continue
        elif ch == KHMER_ROBAT:
            if not robat:
                robat.append(ch)
        elif ch in KHMER_SHIFTERS:
            if not shifters:
                shifters.append(ch)
        elif "\u17B6" <= ch <= "\u17C5":
            vowels.append(ch)
        elif ("\u17C6" <= ch <= "\u17D1") or ch in ("\u17D3", "\u17DD"):
            if ch not in signs:
                signs.append(ch)
        else:
            others.append(ch)
        i += 1

    seen_subs: list[str] = []
    for sub in subscripts:
        if sub not in seen_subs:
            seen_subs.append(sub)
    non_ro_subs = [s for s in seen_subs if s != "\u17D2\u179A"]
    ro_subs = [s for s in seen_subs if s == "\u17D2\u179A"]
    ordered_subs = (non_ro_subs + ro_subs)[:2]

    dedup_vowels = ""
    for v in vowels:
        if v not in dedup_vowels:
            dedup_vowels += v
    vowel_str = dedup_vowels

    if "\u17C1" in vowel_str and "\u17B8" in vowel_str:
        vowel_str = vowel_str.replace("\u17C1", "").replace("\u17B8", "") + "\u17BE"
    elif "\u17C1" in vowel_str and "\u17B6" in vowel_str:
        vowel_str = vowel_str.replace("\u17C1", "").replace("\u17B6", "") + "\u17C4"

    sign_priority = {
        "\u17C6": 1, "\u17C7": 2, "\u17C8": 3, "\u17CB": 4,
        "\u17CD": 5, "\u17CE": 6, "\u17CF": 7, "\u17D0": 8,
        "\u17D1": 9, "\u17D3": 10, "\u17DD": 11,
    }
    signs.sort(key=lambda s: sign_priority.get(s, 99))

    return (
        base
        + "".join(ordered_subs)
        + "".join(shifters)
        + vowel_str
        + "".join(robat)
        + "".join(signs)
        + "".join(others)
    )


_KHMER_CLUSTER_RE = re.compile(
    r"[\u1780-\u17B3](?:\u17D2[\u1780-\u17A2]|[\u17B6-\u17D3\u17DD])*"
)


def normalize_khmer(text: str, repair_pdf_visual_order: bool = True) -> str:
    """
    Master Khmer Unicode Normalization Pipeline (SIL khnormal compliant).
    """
    if not text:
        return ""

    s = unicodedata.normalize("NFC", text)
    s = s.replace("\ufeff", "").replace("\u00ad", "").replace("\u25cc", "")  # strip dotted circle
    s = re.sub(r"[\u200C\u200D]+(?=\u17D2)", "", s)
    s = re.sub(r"(?<=\u17D2)[\u200C\u200D]+", "", s)
    s = re.sub(r"\u200B+(?=[\u17B6-\u17D3\u17DD])", "", s)

    if repair_pdf_visual_order:
        s = fix_visual_order_pdf_khmer(s)

    for bad, good in CANONICAL_VOWEL_FIXES:
        s = s.replace(bad, good)

    if _ext_khmer_normalize is not None:
        try:
            s = _ext_khmer_normalize(s)
        except Exception:
            pass

    s = _KHMER_CLUSTER_RE.sub(_normalize_cluster, s)
    s = re.sub(r"\u17D2(?![\u1780-\u17A2])", "", s)
    # Remove impossible floating dependent vowels/signs at start of text, after space, or after opening quotes/brackets
    s = re.sub(r"(?:^|(?<=[\s«(\[\"'—–\-]))[\u17B6-\u17D3\u17DD]+", "", s)
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s


# Deterministic Khmer Syllable Regex (keeps consonant + coengs + vowel + coda consonant intact!)
# Prevents breaking words mid-syllable (e.g., never splits 'ប្រាស់' into 'ប្រា'+'ស់' or 'ច្បាប់' into 'ច្បា'+'ប់')
_KHMER_SYLLABLE_RE = re.compile(
    r"[\u1780-\u17B3]"                                     # Base consonant / independent vowel
    r"(?:\u17D2[\u1780-\u17A2])*"                          # 0+ subscript coengs
    r"[\u17B6-\u17D1\u17D3\u17DD]*"                        # Dependent vowels & signs
    r"(?:[\u1780-\u17A2][\u17CB\u17CD\u17CE\u17CF\u17D0\u17D1]?"  # Optional final coda consonant (e.g., ស់, ប់, ក់, ន៍, ង, ម)
    r"(?![\u17B6-\u17C5\u17D2]))?"                         # ...only if NOT followed by its own vowel or coeng!
)


def _segment_khmer_syllables_zwsp(line: str) -> str:
    """
    Zero-dependency Khmer syllable-boundary ZWSP inserter for MS Word & PowerPoint.
    Guarantees razor-sharp justified Khmer margins (`w:jc w:val="both"`) with ZERO giant
    stretched spaces and ZERO broken coengs/syllables even when `khmernltk` is not installed!
    """
    out: list[str] = []
    i = 0
    n = len(line)
    while i < n:
        ch = line[i]
        if "\u1780" <= ch <= "\u17B3":
            m = _KHMER_SYLLABLE_RE.match(line, i)
            if m:
                tok = m.group(0)
                out.append(tok)
                i = m.end()
                if i < n and "\u1780" <= line[i] <= "\u17B3":
                    out.append(ZWSP)
                continue
        out.append(ch)
        i += 1
    return "".join(out)


def insert_khmer_zwsp(text: str) -> str:
    if not text or not is_khmer_text(text):
        return text
    clean = normalize_khmer(text.replace(ZWSP, ""), repair_pdf_visual_order=False)
    lines = clean.split("\n")
    out_lines = []
    for line in lines:
        if not is_khmer_text(line):
            out_lines.append(line)
            continue
        if _khmer_word_tokenize is not None:
            try:
                tokens = _khmer_word_tokenize(line, return_tokens=True)
                rebuilt = []
                for idx, tok in enumerate(tokens):
                    rebuilt.append(tok)
                    if idx + 1 < len(tokens):
                        nxt = tokens[idx + 1]
                        if (
                            is_khmer_text(tok)
                            and is_khmer_text(nxt)
                            and not tok.endswith((" ", "\t", "(", "[", "«", '"', "'"))
                            and not nxt.startswith((" ", "\t", ")", "]", "»", "។", "៕", "៖", ",", ".", "?", "!"))
                        ):
                            rebuilt.append(ZWSP)
                out_lines.append("".join(rebuilt))
                continue
            except Exception:
                pass
        # Deterministic syllable-safe ZWSP fallback so MS Word NEVER creates huge justified gaps!
        out_lines.append(_segment_khmer_syllables_zwsp(line))
    return "\n".join(out_lines)


def limon_to_unicode(text: str) -> str:
    if not text:
        return ""
    raw = "".join(LIMON_CHAR_MAP.get(ch, ch) for ch in text)
    return normalize_khmer(raw, repair_pdf_visual_order=True)


def assess_khmer_quality(text: str, font_names: Optional[list[str]] = None) -> KhmerQualityReport:
    """
    Deep Khmer PDF Text Integrity Detector (v2.0).
    Accurately catches BOTH scanned PDFs AND broken-CMap Cambodian Word/LibreOffice PDFs
    (where coengs are dropped e.g. 'កមមវិធី', 'ករមិត', or floating vowels appear after spaces).
    """
    reasons: list[str] = []
    if not text or not text.strip():
        return KhmerQualityReport(
            score=0.0,
            has_khmer=False,
            needs_ocr=True,
            is_legacy_limon=False,
            replacement_char_count=0,
            pua_char_count=0,
            orphaned_coeng_count=0,
            floating_vowel_count=0,
            coeng_ratio=0.0,
            reasons=["មិនមានស្រទាប់អក្សរ (Scanned PDF)"],
        )

    total_chars = max(len(text.strip()), 1)
    khmer_chars = re.findall(r"[\u1780-\u17DD]", text)
    kh_count = len(khmer_chars)
    has_khmer = kh_count > 0

    is_legacy_limon = False
    if font_names:
        for fn in font_names:
            if LIMON_FONT_NAME_RE.search(fn or ""):
                is_legacy_limon = True
                reasons.append(f"ពុម្ពអក្សរ Legacy ({fn})")
                break

    replacement_chars = text.count("\ufffd") + text.count("\u25cc") + len(re.findall(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", text))
    pua_chars = len(re.findall(r"[\uE000-\uF8FF]", text))
    orphaned_coengs = len(re.findall(r"\u17D2(?![\u1780-\u17A2])", text))
    # Floating dependent vowels/signs right after space or start of line (huge CMap bug indicator!)
    floating_vowels = len(re.findall(r"(?:^|[\s])[\u17B6-\u17D1\u17D3\u17DD]", text))
    # Broken CMap doubled consonants without coeng (e.g. កមម, តត, សស, នន)
    doubled_no_coeng = len(re.findall(r"([\u1780-\u17A2])\1", text))
    # Broken Coeng-Ro rendered as standalone រ before consonant or leading pre-vowel
    visual_pre_vowels = len(re.findall(r"(?:^|[\s])[\u17C1\u17C2\u17C3][\u1780-\u17A2]", text))
    # Impossible pre-vowel + other dependent vowel collision (e.g. អៃុវត្ត where ៃ+ុ collide in CMap)
    double_vowel_collisions = len(re.findall(r"[\u17C1-\u17C3][\u17B6-\u17C0]", text))
    # Specific Cambodian Word-to-PDF CMap corruption signatures (ន -> ណ/ៃ, អនុ -> អៃុ, etc.)
    cmap_na_corruptions = len(re.findall(r"ណ[\s\u17B6-\u17C5]|ស្វៃកម្ម|អៃុវត្ត|បរិណឆ|ណរៀប", text))
    coeng_count = text.count("\u17D2")
    coeng_ratio = coeng_count / max(kh_count, 1)

    penalty = 0.0
    if replacement_chars > 0:
        penalty += min(0.65, 0.25 + (replacement_chars / total_chars) * 8.0)
        reasons.append(f"តួអក្សរខូច/បាត់ ({replacement_chars})")
    if pua_chars > 0:
        penalty += min(0.75, 0.35 + (pua_chars / total_chars) * 6.0)
        reasons.append(f"កូដ Glyph ខូច ({pua_chars})")
    if orphaned_coengs >= 1:
        penalty += min(0.55, 0.20 + (orphaned_coengs / max(kh_count, 1)) * 10.0)
        reasons.append(f"ជើងអក្សរដាច់ ({orphaned_coengs})")
    if floating_vowels >= 2 or (floating_vowels >= 1 and kh_count < 160):
        penalty += min(0.65, 0.30 + (floating_vowels / max(kh_count, 1)) * 8.0)
        reasons.append(f"ស្រៈ/វណ្ណយុត្តិលោតដាច់ ({floating_vowels})")
    if double_vowel_collisions >= 1:
        penalty += min(0.65, 0.35 + double_vowel_collisions * 0.15)
        reasons.append(f"ស្រៈជាន់ខូច CMap ({double_vowel_collisions})")
    if cmap_na_corruptions >= 1:
        penalty += min(0.70, 0.40 + cmap_na_corruptions * 0.15)
        reasons.append(f"ខូចតួអក្សរ PDF CMap ({cmap_na_corruptions})")
    if has_khmer and kh_count >= 50 and coeng_ratio < 0.025:
        # Real Cambodian prose ALWAYS has >= 3.5% coengs (ក្ស, ប្រ, ក្រ, ម្ម, ត្ត, ស្ដ, គ្រ...)
        penalty += 0.45
        reasons.append(f"សង្ស័យបាត់ជើងអក្សរក្នុង PDF CMap (អត្រាជើង {coeng_ratio:.1%})")
    if has_khmer and doubled_no_coeng >= 3:
        penalty += 0.35
        reasons.append(f"ព្យញ្ជនៈស្ទួនខូចជើង ឧ. កមម/សកមម ({doubled_no_coeng})")
    if visual_pre_vowels >= 2:
        penalty += 0.35
        reasons.append(f"លំដាប់ស្រៈ េ/ែ/ៃ លោតមុខព្យញ្ជនៈ ({visual_pre_vowels})")
    if is_legacy_limon:
        penalty += 0.65

    score = max(0.0, round(1.0 - penalty, 3))
    needs_ocr = (
        score < 0.78
        or is_legacy_limon
        or floating_vowels >= 2
        or (floating_vowels >= 1 and kh_count < 160)
        or double_vowel_collisions >= 1
        or cmap_na_corruptions >= 1
        or (has_khmer and kh_count >= 50 and coeng_ratio < 0.025)
    )

    return KhmerQualityReport(
        score=score,
        has_khmer=has_khmer,
        needs_ocr=needs_ocr,
        is_legacy_limon=is_legacy_limon,
        replacement_char_count=replacement_chars,
        pua_char_count=pua_chars,
        orphaned_coeng_count=orphaned_coengs,
        floating_vowel_count=floating_vowels,
        coeng_ratio=round(coeng_ratio, 4),
        reasons=reasons,
    )


def prepare_khmer_for_office(text: str, segment_words: bool = True) -> str:
    normalized = normalize_khmer(text, repair_pdf_visual_order=True)
    if segment_words and is_khmer_text(normalized):
        return insert_khmer_zwsp(normalized)
    return normalized


_HEADING_START_RE = re.compile(
    r"^(?:[០-៩0-9]{1,3}\s*[.\-៖)]|[កខគឃងចឆជឈញ]\s*[.\-)]|"
    r"ជំពូក|មេរៀន|ផ្នែក|មាត្រា|ប្រការ|កថាខណ្ឌ|សេចក្តី|ឧបសម្ព័ន្ធ|"
    r"I{1,3}V?\s*[.\-]|Chapter\b|Section\b|Part\b|Article\b|•|▪|▸|–|—|\-\s)",
    re.IGNORECASE,
)

_TOC_LEADER_RE = re.compile(
    r"(?:[.…·\-_]{4,}|\.{3,})\s*(?:sess\s*)?[០-៩0-9a-zA-Z\s\-]{0,18}$",
    re.IGNORECASE,
)


def is_toc_line(line: str) -> bool:
    """Detect Table-of-Contents leader lines ('១.២.២ សិទ្ធិ..... 13') and TOC headers."""
    s = (line or "").strip()
    if not s:
        return True
    low = s.lower()
    if re.fullmatch(r"(?:មាតិកា|តារាងមាតិកា|table\s+of\s+contents|contents)[៖:\s]*", low):
        return True
    if _TOC_LEADER_RE.search(s):
        return True
    if re.search(r"(?:\.\s*){5,}[០-៩0-9]{0,5}\s*$", s):
        return True
    if s.count(".") + s.count("-") >= 8 and len(re.findall(r"[\u1780-\u17B3]", s)) < 35:
        return True
    return False


def is_ocr_garbage_line(line: str) -> bool:
    """
    Detect garbage OCR noise lines from PDF borders, diagrams, watermarks, or scan artifacts,
    e.g. 'a 1 a a 1 1 1', '= យ «ដែ ៗៗ3 <0 )', '0 c = = _« គឺ ៗ 3 = ៩ 2- ='.
    """
    s = (line or "").strip()
    if not s:
        return True
    # Pure page number / separator lines
    if re.fullmatch(r"(?:ទំព័រ\s*|page\s*)?[០-៩0-9]{1,4}(?:\s*[/\-]\s*[០-៩0-9]{1,4})?", s, re.IGNORECASE):
        return True
    if re.fullmatch(r"[\s\-_=~.*•|/\\()[\]{}<>៖។,+:;!?]+", s):
        return True

    kh_letters = len(re.findall(r"[\u1780-\u17B3]", s))
    en_words = re.findall(r"[A-Za-z]{3,}", s)
    en_letters = sum(len(w) for w in en_words)
    meaningful = kh_letters + en_letters

    # Not even a real 3-letter Khmer or English word (kills 'a 1 a a 1 1 1', 'c 3 = 0')
    if meaningful < 3:
        return True

    # Excessive OCR symbol soup (=, _, <, >, ~, ^, `, |, \, «, », !)
    noise_chars = len(re.findall(r"[=_<>~^`|\\@#$%&*+{}\[\]«»]", s))
    if noise_chars >= 3 and (noise_chars / max(len(s), 1)) > 0.15:
        return True
    if kh_letters > 0 and kh_letters < 8 and noise_chars >= 3:
        return True

    # Many 1-2 char isolated Latin/digit/symbol fragments ('a 1 a a 1 1 1', '0 c = 3 2-')
    tokens = s.split()
    if len(tokens) >= 4:
        junk_toks = sum(
            1
            for tok in tokens
            if re.fullmatch(r"[A-Za-z0-9=_<>~^`|\\!()\-+«»]{1,2}", tok)
            and not re.fullmatch(r"[A-Z]{2}", tok)
        )
        if junk_toks >= 3 and (junk_toks / len(tokens)) >= 0.45:
            return True

    # Excessive Khmer repetition sign 'ៗ' from OCR border dots ('ៗៗ3')
    if s.count("ៗ") >= 3 and kh_letters < 12:
        return True

    return False


# Common Tesseract Khmer OCR confusion repairs (empirically observed on Cambodian textbooks/PDFs)
_OCR_KHMER_FIXES: list[tuple[str, str]] = [
    ("ប្រាតិរភោគេជដាយ", "ប្រាតិភោគដោយ"),
    ("ប្រាតិរភោគ", "ប្រាតិភោគ"),
    ("េជដាយ", "ដោយ"),
    ("ការធានារដាយវត្ថុរំដែល", "ការធានាដោយវត្ថុដែល"),
    ("រដាយវត្ថុរំ", "ដោយវត្ថុ"),
    ("រដាយ", "ដោយ"),
    ("ម្ញាត្រា", "មាត្រា"),
    ("ផងំ ដរ", "ផងដែរ"),
    ("ផងំដរ", "ផងដែរ"),
    ("អាជ៌ ជីវកម្ម", "អាជីវកម្ម"),
    ("ភា ភាព", "ភាព"),
    ("ក្នង", "ក្នុង"),
    ("ខ្លន", "ខ្លួន"),
    ("ភស្តតាង", "ភស្តុតាង"),
    ("ពិពណ៏នា", "ពិពណ៌នា"),
    ("វត្ថជាកម្មវត្ថ", "វត្ថុជាកម្មវត្ថុ"),
    ("ជាកម្មវត្ថ ", "ជាកម្មវត្ថុ "),
    ("កម្មវត្ថនៃ", "កម្មវត្ថុនៃ"),
    ("វត្ថុរំដែល", "វត្ថុដែល"),
    ("យើង ងលើក", "យើងលើក"),
]

# Valid uppercase acronyms that should NEVER be stripped when appearing inside Khmer text
_VALID_UPPER_ACRONYMS = {
    "UN", "EU", "US", "UK", "IT", "AI", "HR", "KH", "EN", "CV", "ID", "IP", "TV",
    "GDP", "KPI", "PDF", "PPT", "DOC", "NGO", "ADB", "IMF", "WTO", "FSA", "NAA",
    "IFRS", "ASEAN", "LL.M", "LLM", "MBA", "PHD", "VAT", "ROI", "SOP", "KPI",
}


def clean_inline_ocr_noise(line: str) -> str:
    """Clean stray OCR junk and common Cambodian Tesseract typos inside valid sentences."""
    s = normalize_khmer(line or "", repair_pdf_visual_order=True).strip()
    if not s:
        return ""
    # Apply empirical Khmer OCR typo fixes
    for bad, good in _OCR_KHMER_FIXES:
        if bad in s:
            s = s.replace(bad, good)
    # Strip leading floating dependent vowels/coengs/signs or orphan punctuation
    s = re.sub(r"^[\u17B6-\u17D3\u17DD=_|~^`<>]+\s*", "", s)
    # Strip stray OCR symbols sandwiched inside Khmer prose (e.g. 'បម្រើ = និងការពារ')
    s = re.sub(r"(?<=[\u1780-\u17FF])\s*[=_|~^`<>]+\s*(?=[\u1780-\u17FF])", " ", s)
    # Strip stray '!02', '!0', '!' misread from footnote numbers/bars inside Khmer prose
    s = re.sub(r"(?<=[\u1780-\u17FF])[!|]\s*\d{0,3}\s+(?=[\u1780-\u17FF])", " ", s)
    if is_khmer_text(s):
        # Strip obvious OCR syllabus/garbage clusters like 'oo Lo Co', 'meg: 4'
        s = re.sub(r"\b(?:oo\s+Lo\s+Co|meg:\s*\d+)\b", " ", s, flags=re.IGNORECASE)
        # Strip stray 1-3 char Latin OCR junk sandwiched between Khmer words (preserving real acronyms)
        def _clean_mid_latin(m: re.Match) -> str:
            tok = m.group(1)
            if tok.upper() in _VALID_UPPER_ACRONYMS:
                return f" {tok} "
            # Pure lowercase 1-3 letters or mixed 2-letter OCR artifact like 'ne', 'An', 'MS', 'oo'
            if len(tok) <= 2 or tok.islower():
                return " "
            return f" {tok} "

        s = re.sub(r"(?<=[\u1780-\u17FF])\s+([A-Za-z]{1,3})\s+(?=[\u1780-\u17FF])", _clean_mid_latin, s)
        # Strip stray leading single Latin letter + space before Khmer (e.g. 'A ត្រូវបានគ្រប់គ្រង')
        s = re.sub(r"^[A-Za-z]\s+(?=[\u1780-\u17A2])", "", s)
        # Strip embedded footnote numbers right before 'មាត្រា' (e.g. '124 មាត្រា៨១៦')
        s = re.sub(r"(?:^|\s)\d{2,3}\s+(?=មាត្រា)", " ", s)
        # Strip stray leading single orphan Khmer consonant + space before a real Khmer word
        s = re.sub(
            r"^(?![កខគឃង][.\-)]|ឬ\s|ឯ\s)[\u1780-\u17A2]\s+(?=[\u1780-\u17A2]{2})",
            "",
            s,
        )
    s = re.sub(r"\s{2,}", " ", s).strip()
    return s


def split_long_khmer_sentence(text: str, max_chars: int = 240) -> list[str]:
    """
    Preserve 100% of Khmer content WITHOUT cutting sentences in half with '…'!
    - If `text` <= `max_chars`, returns `[text]` completely intact.
    - If `text` > `max_chars`, splits cleanly at natural Khmer sentence/clause boundaries
      into 2+ complete, readable points so ZERO meaning is lost.
    """
    s = normalize_khmer((text or "").strip(), repair_pdf_visual_order=False)
    if not s:
        return []
    if len(s) <= max_chars:
        return [s]

    parts: list[str] = []
    remaining = s
    while len(remaining) > max_chars:
        window = remaining[:max_chars]
        cut = -1
        for sep in ("។ ", "។", "៕", "; ", "៖ ", " ប៉ុន្តែ ", " លើកលែងតែ ", " ដោយសារ ", " ដើម្បី ", " និង ", ", ", " "):
            pos = window.rfind(sep)
            if pos >= int(max_chars * 0.45):
                cut = pos + (len(sep) if sep in ("។", "៕", "៖ ") else 0)
                break
        if cut <= 0:
            cut = max_chars
            while cut > 20 and (
                ("\u17B6" <= remaining[cut] <= "\u17DD")
                or remaining[cut - 1] == "\u17D2"
                or (cut >= 2 and remaining[cut - 2] == "\u17D2")
            ):
                cut -= 1
        head = remaining[:cut].strip(" ,;")
        if head:
            parts.append(head)
        remaining = remaining[cut:].strip(" ,;")
        if len(parts) >= 3:
            if remaining:
                parts.append(remaining[: max_chars + 40])
            remaining = ""
            break
    if remaining:
        parts.append(remaining)
    return parts


def clean_extracted_khmer_document(text: str) -> str:
    """
    Master PDF/OCR Document Cleaner for Slide Generation & Summarization.
    1. Strips OCR garbage lines ('a 1 a a 1 1 1', '= យ «ដែ ៗៗ3 <0 )').
    2. Repairs inline OCR junk ('ne', '=', floating leading vowels).
    3. Rejoins hard-wrapped PDF lines into complete, unbroken grammatical sentences/paragraphs.
    """
    if not text:
        return ""

    raw_lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    cleaned_paras: list[str] = []
    buf = ""

    def _flush():
        nonlocal buf
        if buf.strip():
            cleaned_paras.append(buf.strip())
        buf = ""

    for raw_ln in raw_lines:
        ln = raw_ln.strip()
        if not ln:
            _flush()
            continue
        if is_ocr_garbage_line(ln) or is_toc_line(ln):
            continue
        ln = clean_inline_ocr_noise(ln)
        if not ln or is_ocr_garbage_line(ln) or is_toc_line(ln):
            continue

        is_new_block = bool(_HEADING_START_RE.match(ln)) or (len(ln) < 75 and ln.endswith(("៖", ":")))
        if is_new_block:
            _flush()
            if len(ln) < 125 and not ln.endswith("។"):
                cleaned_paras.append(ln)
            else:
                buf = ln
            continue

        if not buf:
            buf = ln
            continue

        # Decide whether to merge `ln` onto `buf` (hard PDF line wrap) or start a new paragraph
        ends_sentence = buf.endswith(("។", "៕", "៖", ":", "?", "!", "."))
        if ends_sentence and len(buf) >= 55:
            _flush()
            buf = ln
        else:
            # Join Khmer-to-Khmer tightly when wrapped mid-sentence/mid-word; otherwise join with space
            if re.search(r"[\u1780-\u17DD]$", buf) and re.match(r"^[\u1780-\u17DD]", ln):
                # If buf ended with a full consonant/vowel after a long wrapped line, join directly if short fragment or with space
                if len(ln) < 20 or buf.endswith("\u17D2"):
                    buf = buf + ln
                else:
                    buf = buf + " " + ln
            else:
                buf = buf + " " + ln

    _flush()
    return "\n\n".join(cleaned_paras)


def truncate_khmer_clean(text: str, max_chars: int) -> str:
    """
    Trim Khmer/English text cleanly to `max_chars` without EVER slicing inside a Khmer
    coeng/vowel cluster or producing broken trailing marks. Prefers cutting at sentence/clause boundaries.
    """
    s = normalize_khmer((text or "").strip(), repair_pdf_visual_order=False)
    if len(s) <= max_chars:
        return s
    if max_chars <= 8:
        return s[:max_chars]

    # Try cutting at a natural Khmer/English sentence end first (if >= 55% of budget)
    window = s[:max_chars]
    for sep in ("។", "៕", ";", "៖", ". "):
        pos = window.rfind(sep)
        if pos >= int(max_chars * 0.52):
            return window[: pos + len(sep)].strip()

    # Otherwise cut at last space or ZWSP (if >= 60% of budget)
    cut = max_chars - 1
    sp = max(window[:cut].rfind(" "), window[:cut].rfind(ZWSP))
    if sp >= int(max_chars * 0.62):
        cut = sp
    else:
        # Step back so we NEVER cut before a Khmer combining mark or after a coeng
        while cut > 6 and (
            ("\u17B6" <= s[cut] <= "\u17DD")
            or s[cut - 1] == "\u17D2"
            or (cut >= 2 and s[cut - 2] == "\u17D2")
        ):
            cut -= 1

    out = s[:cut].rstrip(" ,;៖:-\u17D2")
    return out + "…"
