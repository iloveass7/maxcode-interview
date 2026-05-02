"""
Phase 4 - Parse Bangla text into Oddhay / Section / Hadith
Run: python phase4_parse_hierarchy.py

FIXES applied:
  1. NFC normalisation before startswith() — this was the root cause of
     'মায়ের সাথে সদাচরণ' never being detected (OCR stores য় as U+09DF,
     Python string literals may use য + ় i.e. two codepoints).
  2. SECTION_KEYWORDS now maps OCR text → clean display name so Section sheet
     contains full, readable names instead of truncated OCR fragments.
  3. clean_hadith() strips Bengali-digit-only tokens and bare consonant clusters
     left over from Arabic OCR noise (e.g. '৬ ৮ ঢগ' that slip through phase 3).
"""

import re
import json
import unicodedata

CLEAN_TEXT_IN = "clean_bangla.txt"

def nfc(s):
    return unicodedata.normalize("NFC", s)


# ---------------------------------------------------------------------------
# Section keyword map: OCR text (after phase-3 cleaning) → display name
# Phase 3 strips hyphens, so keys must not contain them.
# Values are the clean, human-readable names that go into the Excel sheet.
# ---------------------------------------------------------------------------
SECTION_KEYWORDS = {
    nfc("মায়ের সাথে সদাচরণ"):                                              "মায়ের সাথে সদাচরণ",
    nfc("বাবার সাথে সদাচরণ"):                                               "বাবার সাথে সদাচরণ",
    nfc("বীবার সাথে সদীচরণ"):                                               "বাবার সাথে সদাচরণ",          # OCR variant
    nfc("পিতামাতী অত্যাচার করলেও তাদের সাথে সদচরণ করা"):                  "পিতা-মাতা অত্যাচার করলেও তাদের সাথে সদাচরণ করা",
    nfc("পিতামাতা অত্যাচার করলেও"):                                         "পিতা-মাতা অত্যাচার করলেও তাদের সাথে সদাচরণ করা",
    nfc("মাতাপিতার সাথে নরম সুরে কথা বলা"):                                "মাতা-পিতার সাথে নরম সুরে কথা বলা",
    nfc("মাতাপিতার সাথে নরম সুরে"):                                         "মাতা-পিতার সাথে নরম সুরে কথা বলা",
    nfc("পিতামাতার অবাধ্য হওয়ার পরিণতি"):                                  "পিতা-মাতার অবাধ্য হওয়ার পরিণতি",
    nfc("যে পিতামাতাকে অভিশপ্ত করে আল্লাহ তাআলাও তাকে অভিশপ্ত করে"):    "যে পিতা-মাতাকে অভিশাপ করে আল্লাহও তাকে অভিশপ্ত করেন",
    nfc("যে পিতামাতাকে অভিশপ্ত"):                                           "যে পিতা-মাতাকে অভিশাপ করে আল্লাহও তাকে অভিশপ্ত করেন",
    nfc("পাপ ব্যতীত পিতামাতার সব বিষয়ে আনুগত্য করতে হবে"):               "পাপ ব্যতীত পিতা-মাতার সব বিষয়ে আনুগত্য করতে হবে",
    nfc("পাপ ব্যতীত পিতামাতার"):                                            "পাপ ব্যতীত পিতা-মাতার সব বিষয়ে আনুগত্য করতে হবে",
    nfc("যে ব্যক্তি পিতামাতাকে পেল কিন্তু জীন্নত অর্জন করতে পীরেনি"):   "যে ব্যক্তি পিতা-মাতাকে পেল কিন্তু জান্নাত অর্জন করতে পারেনি",
    nfc("যে ব্যক্তি পিতামাতাকে পেল"):                                       "যে ব্যক্তি পিতা-মাতাকে পেল কিন্তু জান্নাত অর্জন করতে পারেনি",
    nfc("যে তার পিতামাতার সাথে ভালো আচরণ করবে আল্লাহ তার আয়ু বৃদ্ধি করেন"): "যে পিতা-মাতার সাথে ভালো আচরণ করবে আল্লাহ তার আয়ু বৃদ্ধি করেন",
    nfc("যে তার পিতামাতার সাথে ভালো"):                                      "যে পিতা-মাতার সাথে ভালো আচরণ করবে আল্লাহ তার আয়ু বৃদ্ধি করেন",
    nfc("অমুসলিম পিতার জন্য কেউ যেন ক্ষমা প্রার্থনা না করে"):             "অমুসলিম পিতার জন্য ক্ষমা প্রার্থনা না করা",
    nfc("অমুসলিম পিতার জন্য কেউ যেন"):                                      "অমুসলিম পিতার জন্য ক্ষমা প্রার্থনা না করা",
    nfc("অমুসলিম পিতার সাথেও সদাচরণ করা আবশ্যক"):                         "অমুসলিম পিতার সাথেও সদাচরণ করা আবশ্যক",
    nfc("পিতামাতাকে গালি না দেয়া"):                                         "পিতা-মাতাকে গালি না দেওয়া",
    nfc("পিতামাতাকে গালি না"):                                               "পিতা-মাতাকে গালি না দেওয়া",
    nfc("পিতামাতার অবাধ্য ইওয়ার শাস্তি"):                                  "পিতা-মাতার অবাধ্য হওয়ার শাস্তি",   # OCR variant
    nfc("পিতামাতার অবাধ্য হওয়ার শাস্তি"):                                  "পিতা-মাতার অবাধ্য হওয়ার শাস্তি",
    nfc("পিতামাতার ক্রন্দন"):                                                "পিতা-মাতার ক্রন্দন",
    nfc("মাতাপিতার দুআ"):                                                    "মাতা-পিতার দুআ",
    nfc("খ্রিষ্টান মাকে ইসলামের দাওয়াত দেয়া"):                            "অমুসলিম মা-কে ইসলামের দাওয়াত দেওয়া",
    nfc("খ্রিষ্টান মাকে ইসলামের"):                                           "অমুসলিম মা-কে ইসলামের দাওয়াত দেওয়া",
}

# Sort by key length descending so longer (more specific) keys match first
SORTED_KEYS = sorted(SECTION_KEYWORDS.keys(), key=len, reverse=True)


SKIP_PATTERNS = [
    r"আদাবুল মুফরাদ",
    r"^\s*[\d।\-\s]+$",
    r"সহিহ|সুনানু|হাদিসের মান|হাদসের মান",
    r"মুসনাদে|তাবারানি|বায়হাকি|শুআবুল|মুসান্নাফ|মুজামুল",
]

def is_noise(line):
    return any(re.search(p, line) for p in SKIP_PATTERNS)


def extract_section(line):
    """
    NFC-normalise both sides before comparing.
    Returns (display_name, remainder) or (None, line).
    """
    nline = nfc(line)
    for key in SORTED_KEYS:
        if nline.startswith(key):
            display_name = SECTION_KEYWORDS[key]
            remainder    = nline[len(key):].strip()
            return display_name, remainder
    return None, line


# ---------------------------------------------------------------------------
# Hadith noise cleaner
# Phase 3 strips ASCII but leaves Bengali-digit-only tokens and bare consonant
# clusters that come from Arabic text OCR-ed as Bengali.
# Rule: keep a token only if it contains at least one Bengali vowel mark
# (া ি ী ু ূ ে ৈ ো ৌ …) OR starts with an independent Bengali vowel (অ আ ই …).
# Tokens that are pure Bengali digits or bare consonant clusters are noise.
# ---------------------------------------------------------------------------
_BN_VOWELMARK = re.compile(r"[\u09BE-\u09CC]")   # matra / vowel sign
_BN_INDEVOWEL = re.compile(r"[\u0985-\u0994]")   # independent vowel letter
_BN_DIGIT     = re.compile(r"[০-৯]")             # Bengali digit

def clean_hadith(text):
    """Strip Arabic-OCR noise tokens from hadith text."""
    tokens = text.split()
    kept   = []
    for tok in tokens:
        # Discard tokens that are pure Bengali digits (noise from Arabic rows)
        if _BN_DIGIT.search(tok) and not _BN_VOWELMARK.search(tok) and not _BN_INDEVOWEL.search(tok):
            continue
        # Keep only tokens that have a vowel mark or independent vowel
        # (bare consonant clusters like 'ঢগ', 'ঢট' are Arabic OCR artefacts)
        if _BN_VOWELMARK.search(tok) or _BN_INDEVOWEL.search(tok):
            kept.append(tok)
    result = " ".join(kept)
    # Drop a trailing lone footnote number  (e.g. "৫" or "১৫")
    result = re.sub(r"\s+[০-৯]{1,3}$", "", result)
    return re.sub(r"\s+", " ", result).strip()


# ---------------------------------------------------------------------------
# Main parse loop
# ---------------------------------------------------------------------------
with open(CLEAN_TEXT_IN, "r", encoding="utf-8") as f:
    lines = [nfc(l.strip()) for l in f if l.strip()]

oddhay_rows, section_rows, hadith_rows = [], [], []
hadith_buffer = []

def flush_hadith():
    if hadith_buffer:
        raw    = " ".join(hadith_buffer)
        cleaned = clean_hadith(raw)
        if cleaned:
            hadith_rows.append({"ID": len(hadith_rows) + 1,
                                "Hadith_Text": cleaned})
        hadith_buffer.clear()

for line in lines:
    if is_noise(line):
        continue

    if "অধ্যায" in line:
        flush_hadith()
        oddhay_rows.append({"ID": len(oddhay_rows) + 1, "Oddhay_Name": line})
        continue

    display_name, remainder = extract_section(line)
    if display_name:
        flush_hadith()
        section_rows.append({"ID": len(section_rows) + 1,
                              "Section_Name": display_name})
        if remainder:
            hadith_buffer.append(remainder)
    else:
        hadith_buffer.append(line)

flush_hadith()

for data, filename in [(oddhay_rows,  "oddhay_rows.json"),
                       (section_rows, "section_rows.json"),
                       (hadith_rows,  "hadith_rows.json")]:
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"Saved {len(data)} rows → '{filename}'")