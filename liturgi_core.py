import os
import pandas as pd
from datetime import datetime, timedelta
from docx import Document
from docx.shared import Pt, Inches, Cm
from pptx.util import Emu

# Slide geometry constants (moved to top for bilingual function access)
SLIDE_WIDTH = Emu(12192000)   # 13.333 in (16:9)
SLIDE_HEIGHT = Emu(6858000)   # 7.5 in
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_BREAK
import json
import math
from PIL import Image

import zipfile
from io import BytesIO
import xml.etree.ElementTree as ET

import textwrap, re

# -------------------------------
# CONFIG
# -------------------------------

EXCEL_NAME = "Main Liturgy file.xlsx"
SHEET_NAME = "Data"
LOGO_FILE = "logo.png"
REGIO = "AM"
PREEK_NAME = "Preek.docx"
HMH = "Haleluja"

bible_books_nl = {
    # Oude Testament
    "Genesis": "GEN",
    "Exodus": "EXO",
    "Leviticus": "LEV",
    "Numeri": "NUM",
    "Deuteronomium": "DEU",
    "Jozua": "JOS",
    "Richteren": "JDG",
    "Ruth": "RUT",
    "1 Samuël": "1SA",
    "2 Samuël": "2SA",
    "1 Koningen": "1KI",
    "2 Koningen": "2KI",
    "1 Kronieken": "1CH",
    "2 Kronieken": "2CH",
    "Ezra": "EZR",
    "Nehemia": "NEH",
    "Ester": "EST",
    "Job": "JOB",
    "Psalmen": "PSA",
    "Spreuken": "PRO",
    "Prediker": "ECC",
    "Hooglied": "SNG",
    "Jesaja": "ISA",
    "Jeremia": "JER",
    "Klaagliederen": "LAM",
    "Ezechiël": "EZK",
    "Daniël": "DAN",
    "Hosea": "HOS",
    "Joël": "JOL",
    "Amos": "AMO",
    "Obadja": "OBA",
    "Jona": "JON",
    "Micha": "MIC",
    "Nahum": "NAM",
    "Habakuk": "HAB",
    "Sefanja": "ZEP",
    "Haggai": "HAG",
    "Zacharia": "ZEC",
    "Maleachi": "MAL",

    # Nieuwe Testament
    "Mattheüs": "MAT",
    "Marcus": "MRK",
    "Lucas": "LUK",
    "Johannes": "JHN",
    "Handelingen": "ACT",
    "Romeinen": "ROM",
    "1 Korintiërs": "1CO",
    "2 Korintiërs": "2CO",
    "Galaten": "GAL",
    "Efeziërs": "EPH",
    "Filippenzen": "PHP",
    "Kolossenzen": "COL",
    "1 Thessalonicenzen": "1TH",
    "2 Thessalonicenzen": "2TH",
    "1 Timoteüs": "1TI",
    "2 Timoteüs": "2TI",
    "Titus": "TIT",
    "Filemon": "PHM",
    "Hebreeën": "HEB",
    "Jakobus": "JAS",   
    "1 Petrus": "1PE",
    "2 Petrus": "2PE",
    "1 Johannes": "1JN",
    "2 Johannes": "2JN",
    "3 Johannes": "3JN",
    "Judas": "JUD",
    "Openbaring": "REV"
}

# Mapping Dutch Bible book names to Indonesian names
dutch_to_indonesian_bible = {
    # Oude Testament
    "Genesis": "Kejadian",
    "Exodus": "Keluaran",
    "Leviticus": "Imamat",
    "Numeri": "Bilangan",
    "Deuteronomium": "Ulangan",
    "Jozua": "Yosua",
    "Richteren": "Hakim-hakim",
    "Ruth": "Rut",
    "1 Samuël": "1 Samuel",
    "2 Samuël": "2 Samuel",
    "1 Koningen": "1 Raja-raja",
    "2 Koningen": "2 Raja-raja",
    "1 Kronieken": "1 Tawarikh",
    "2 Kronieken": "2 Tawarikh",
    "Ezra": "Ezra",
    "Nehemia": "Nehemia",
    "Ester": "Ester",
    "Job": "Ayub",
    "Psalmen": "Mazmur",
    "Spreuken": "Amsal",
    "Prediker": "Pengkhotbah",
    "Hooglied": "Kidung Agung",
    "Jesaja": "Yesaya",
    "Jeremia": "Yeremia",
    "Klaagliederen": "Ratapan",
    "Ezechiël": "Yehezkiel",
    "Daniël": "Daniel",
    "Hosea": "Hosea",
    "Joël": "Yoel",
    "Amos": "Amos",
    "Obadja": "Obaja",
    "Jona": "Yunus",
    "Micha": "Mikha",
    "Nahum": "Nahum",
    "Habakuk": "Habakuk",
    "Sefanja": "Zefanya",
    "Haggaï": "Hagai",
    "Zacharia": "Zakharia",
    "Maleachi": "Maleakhi",

    # Nieuwe Testament
    "Mattheüs": "Matius",
    "Marcus": "Markus",
    "Lucas": "Lukas",
    "Johannes": "Yohanes",
    "Handelingen": "Kisah Para Rasul",
    "Romeinen": "Roma",
    "1 Korintiërs": "1 Korintus",
    "2 Korintiërs": "2 Korintus",
    "Galaten": "Galatia",
    "Efeziërs": "Efesus",
    "Filippenzen": "Filipi",
    "Kolossenzen": "Kolose",
    "1 Thessalonicenzen": "1 Tesalonika",
    "2 Thessalonicenzen": "2 Tesalonika",
    "1 Timoteüs": "1 Timotius",
    "2 Timoteüs": "2 Timotius",
    "Titus": "Titus",
    "Filemon": "Filemon",
    "Hebreeën": "Ibrani",
    "Jakobus": "Yakobus",
    "1 Petrus": "1 Petrus",
    "2 Petrus": "2 Petrus",
    "1 Johannes": "1 Yohanes",
    "2 Johannes": "2 Yohanes",
    "3 Johannes": "3 Yohanes",
    "Judas": "Yudas",
    "Openbaring": "Wahyu"
}

FIELD_MAP = {
    "Datum": "date",
    "Voorganger": "voorganger",
    "OvD": "ouderling",
    "1e Ontvangst": "eersteO",
    "Muzikanten": "muzikanten",
    "Voorzangers": "voorzangers",
    "Beamer": "beamer",
    "Geluid": "geluid",
    "KND": "knd",
    "Tieners": "tieners",
    "Tikkie link": "qr_link",
    "Titel Prediking": "titelP",
    "Dienst detail": "dienst_detail",
    "Detail dienst": "dienst_detail",
    "Bijzonderheid": "dienst_detail"
}

IBAN = "NL40.ABNA.0549.3085.12"

NL_MONTHS = [
    "januari","februari","maart","april","mei","juni",
    "juli","augustus","september","oktober","november","december"
]
ID_MONTHS = [
    "Januari","Februari","Maret","April","Mei","Juni",
    "Juli","Agustus","September","Oktober","November","Desember"
]

def normalize_spaces(txt: str) -> str:
    # Quote characters we treat as starting/ending quoted sections
    OPEN_QUOTES = {'“', '‘'}
    CLOSE_QUOTES = {'”', '’'}
    TOGGLE_QUOTES = {'"'}  # straight double quote toggles in/out

    PUNCT = {',', '.', '!', '?', ';', ':'}

    out = []
    in_quote = False

    def last_is_space():
        return len(out) > 0 and out[-1] == ' '

    i = 0
    n = len(txt)

    while i < n:
        ch = txt[i]

        # Track quote state
        if ch in OPEN_QUOTES:
            in_quote = True
            out.append(ch)
            i += 1
            continue
        if ch in CLOSE_QUOTES:
            in_quote = False
            out.append(ch)
            i += 1
            continue
        if ch in TOGGLE_QUOTES:
            in_quote = not in_quote
            out.append(ch)
            i += 1
            continue

        # If we're inside quotes, don't normalize spacing rules—just copy
        if in_quote:
            out.append(ch)
            i += 1
            continue

        # Outside quotes: normalize whitespace to single spaces
        if ch.isspace():
            if not last_is_space() and out:
                out.append(' ')
            i += 1
            continue

        # Outside quotes: punctuation rules
        if ch in PUNCT:
            # Remove space before punctuation
            if last_is_space():
                out.pop()

            out.append(ch)

            # Add a space after punctuation if next char exists and needs it
            j = i + 1
            if j < n:
                nxt = txt[j]
                if (not nxt.isspace()) and (nxt not in TOGGLE_QUOTES) and (nxt not in OPEN_QUOTES) and (nxt not in CLOSE_QUOTES):
                    out.append(' ')
            i += 1
            continue

        # Normal character
        out.append(ch)
        i += 1

    # Final cleanup: strip leading/trailing space
    return ''.join(out).strip()

def strip_final_amen(text: str):
    """
    Removes a final 'Amen' or 'Amin' (any capitalization, with or without punctuation)
    ONLY if it is the last word in the text.
    Preserves all original line breaks (only the last line is touched).
    Returns: (clean_text, removed_word)
    """
    if not text:
        return text, None

    text = text.rstrip()
    lines = text.split("\n")

    # Find the last non-empty line, since a trailing blank line shouldn't count
    idx = len(lines) - 1
    while idx >= 0 and lines[idx].strip() == "":
        idx -= 1
    if idx < 0:
        return text, None

    last_line_words = lines[idx].split()
    if not last_line_words:
        return text, None

    last = last_line_words[-1].rstrip(".!?,;:").lower()
    if last in ("amen", "amin"):
        removed = last_line_words[-1]
        lines[idx] = " ".join(last_line_words[:-1]).rstrip()
        clean = "\n".join(lines).rstrip()
        return clean, removed

    return text, None

def is_empty(value):
    # First check for pandas-style NaN / None
    if pd.isna(value):
        return True
    
    # If it's a string, check empty or "nan"
    if isinstance(value, str):
        return value.strip().lower() in ("", "nan")
    
    # If it's a number, check for NaN
    if isinstance(value, (int, float)):
        return math.isnan(value) if isinstance(value, float) else False
    
    return False

def _ref_text_pair(boek, boek_id, hs, vfrom, vto, boek2, boek_id2, hs2, vfrom2, vto2):
    """Reference line for slide headers. When both readings are from the same
    book, the book name appears once: 'Lucas / Lukas 1: 21-25 en 1: 57-64'."""
    def _full(b, bid, h, vf, vt):
        if vt and str(vt).strip():
            return f"{b} / {bid} {h}: {vf}-{vt}"
        return f"{b} / {bid} {h}: {vf}"
    def _range(h, vf, vt):
        if vt and str(vt).strip():
            return f"{h}: {vf}-{vt}"
        return f"{h}: {vf}"
    first = _full(boek, boek_id, hs, vfrom, vto)
    if is_empty(boek2):
        return first
    if str(boek).strip().lower() == str(boek2).strip().lower():
        return first + " en " + _range(hs2, vfrom2, vto2)
    return first + "\nen " + _full(boek2, boek_id2, hs2, vfrom2, vto2)

def format_date_long_nl(dt: datetime) -> str:
    return f"{dt.day} {NL_MONTHS[dt.month - 1]} {dt.year}"

def format_date_long_id(dt: datetime) -> str:
    return f"{dt.day} {ID_MONTHS[dt.month - 1]} {dt.year}"

def format_date_short_nl(dt: datetime) -> str:
    return f"{dt.day}-{dt.month}-{dt.year}"

def set_cell_borders(cell, **borders):
    """
    Set specific cell borders. Use 'nil' with size 0 to remove a border.
    Example: set_cell_borders(cell, bottom=("double", 12))
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement('w:tcBorders')
        tcPr.append(tcBorders)

    for edge in ("top","left","bottom","right","insideH","insideV"):
        if edge in borders and borders[edge] is not None:
            val, sz = borders[edge]
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), val)      # 'single','double','nil',...
            el.set(qn("w:sz"), str(sz))   # eighths of a point
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
            existing = tcBorders.find(qn(f"w:{edge}"))
            if existing is not None:
                tcBorders.remove(existing)
            tcBorders.append(el)

def clear_cell_borders(cell):
    set_cell_borders(cell, top=("nil",0), bottom=("nil",0), left=("nil",0), right=("nil",0))

def set_cell_width(cell, width_in_inches: float):
    cell.width = Inches(width_in_inches)

dir_path = os.path.dirname(os.path.realpath(__file__))

NS = {
    "s":   "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r":   "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a":   "http://schemas.openxmlformats.org/drawingml/2006/main",
}




# -------------------------------
# READ EXCEL (Table 1 as vertical list)
# -------------------------------


excelF = pd.read_excel(os.path.join(dir_path + '/file mingguan/', EXCEL_NAME), sheet_name=SHEET_NAME)

table1 = excelF.iloc[1:20, 0:2].copy()  # labels | values (wide slice tolerates inserted rows)
table1 = table1.map(lambda x: x.strip() if isinstance(x, str) else x)

if table1.shape[1] < 2:
    raise ValueError("Table 1 should be two columns (label | value).")

labels = table1.iloc[:, 0].astype(str)
values = table1.iloc[:, 1]

data_map = {}
for lbl, val in zip(labels, values):
    lbl_clean = (lbl or "").strip()
    if lbl_clean in FIELD_MAP:
        data_map[FIELD_MAP[lbl_clean]] = val

required = ["date", "voorganger", "ouderling"]
missing = [k for k in required if k not in data_map]
if missing:
    raise ValueError(f"Missing required fields in Table 1: {missing}")

date_val = data_map["date"]
if isinstance(date_val, datetime):
    dienst_date = date_val
else:
    dienst_date = pd.to_datetime(str(date_val), dayfirst=True).to_pydatetime()

# Advent: on the 4 Sundays before Christmas the congregation sings
# "Maranatha" instead of "Haleluja" after the Schriftlezing.
if 1 <= (datetime(dienst_date.year, 12, 25) - dienst_date).days <= 28:
    HMH = "Maranatha"

voorganger = str(data_map["voorganger"]).strip()
ouderling = str(data_map["ouderling"]).strip()
eersteO = str(data_map["eersteO"]).strip()
muzikanten = str(data_map["muzikanten"]).strip()
voorzangers = str(data_map["voorzangers"]).strip()
geluid = str(data_map["geluid"]).strip()
beamer = str(data_map["beamer"]).strip()
knd = str(data_map["knd"]).strip()
tieners = str(data_map["tieners"]).strip()
qr_link = str(data_map.get("qr_link", "")).strip()

next_week = dienst_date + timedelta(days=7)
long_date  = format_date_long_nl(dienst_date)
long_datenw  = format_date_long_nl(next_week)
short_date = format_date_short_nl(dienst_date)
titelPred = str(data_map.get("titelP", "")).strip()
dienst_detail_excel = str(data_map.get("dienst_detail", "") or "").strip()
if dienst_detail_excel.lower() == "nan":
    dienst_detail_excel = ""

def _flatten_text(node):
    if node is None:
        return ""
    if isinstance(node, str):
        return node
    if isinstance(node, list):
        return "".join(_flatten_text(x) for x in node)
    if isinstance(node, dict):
        return _flatten_text(node.get("content"))
    return ""

def _collect_verses_from_chapter(chapter_content, v_from, v_to):
    verses = {v: "" for v in range(v_from, v_to + 1)}
    for paragraph in chapter_content:
        for item in paragraph.get("content", []):
            if item.get("type") == "verse-text":
                verse_id = item.get("verseId")  # e.g., "GEN.1.18"
                try:
                    verse_num = int(verse_id.split(".")[-1])
                except Exception:
                    continue
                if v_from <= verse_num <= v_to:
                    verses[verse_num] += _flatten_text(item.get("content"))
    for v in list(verses.keys()):
        verses[v] = " ".join(verses[v].split())
    return verses

def _to_int_or_raise(x, name):
    try:
        return int(x)
    except Exception:
        raise ValueError(f"{name} moet een geheel getal zijn (gekregen: {x!r})")

def add_verses_to_doc(doc, dutch_book_name, chapter_number, verse_from, verse_to=None, font_name="Calibri", font_size_pt=10):
    """
    - Maps Dutch book name -> abbreviation
    - Opens JSON file named '{ABBR}.{chapter}'
    - Gets verses in inclusive range [verse_from, verse_to]
      * If verse_to is None/""/0 -> uses single verse (verse_to = verse_from)
    - Appends ONE paragraph to 'doc' with superscript verse numbers and normal text (Calibri 10)
    """
    # Skip if essential fields are missing
    if not chapter_number or not str(chapter_number).strip() or not verse_from or not str(verse_from).strip():
        return
    # Normalize inputs (accept strings like "1" or "")
    chapter_number = _to_int_or_raise(chapter_number, "hoofdstuk")
    verse_from = _to_int_or_raise(verse_from, "vers_van")
    if verse_to in (None, "", 0, "0"):
        verse_to = verse_from
    else:
        verse_to = _to_int_or_raise(verse_to, "vers_tot")

    if verse_to < verse_from:
        # If user passed reversed range, swap to be forgiving
        verse_from, verse_to = verse_to, verse_from

    # 1 Map
    try:
        abbr = bible_books_nl[dutch_book_name]
    except KeyError:
        raise ValueError(f"Onbekende boeknaam: {dutch_book_name!r}")

    # 2 Open JSON
    json_path = os.path.join(dir_path, "bible", f"{abbr}.{chapter_number}")
    print(json_path)

    if not os.path.exists(json_path):
        # Try downloading from Dropbox on demand (web deployment)
        _fetch = globals().get('_ensure_bible_file')
        if _fetch:
            try:
                _fetch(f"{abbr}.{chapter_number}")
            except Exception:
                pass
    if not os.path.exists(json_path):
        raise FileNotFoundError(f"Bestand niet gevonden: {json_path}")

    with open(json_path, "r", encoding="utf-8") as f:
        payload = json.load(f)

    try:
        chapter = payload["data"]["chapter"]
        chapter_content = chapter["content"]
    except Exception as e:
        raise ValueError(f"Onverwachte JSON-structuur in {json_path}: {e}")

    # 3 Collect
    verses = _collect_verses_from_chapter(chapter_content, verse_from, verse_to)

    # 4 Write paragraph
    p = doc.add_paragraph()
    for v in range(verse_from, verse_to + 1):
        text = verses.get(v, "")
        if not text:
            continue
        r_num = p.add_run(str(v))
        r_num.font.superscript = True
        r_num.font.name = font_name
        r_num.font.size = Pt(font_size_pt)

        r_txt = p.add_run(" " + text + " ")
        r_txt.font.superscript = False
        r_txt.font.name = font_name
        r_txt.font.size = Pt(font_size_pt)

    return p

# -------------------------------
# CREATE WORD DOC
# -------------------------------

doc = Document()

# --- Set margins FIRST so header table can use full width ---
section = doc.sections[0]
section.top_margin = Cm(0.5)
section.bottom_margin = Cm(1.2)
section.left_margin = Cm(1.5)
section.right_margin = Cm(1.5)

# Set a clean Normal style baseline
doc.styles["Normal"].font.name = "Times New Roman"
doc.styles["Normal"].font.size = Pt(11)

def add_para(text, bold=False, size=11, align=None, keep_next=False, space_before=0, space_after=3, line_spacing=1.0):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    run.bold = bool(bold)
    run.font.size = Pt(size)
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    if keep_next:
        pf.keep_with_next = True
    return p

# === HEADER TABLE (3 columns, 2 rows) ===
header = doc.add_table(rows=2, cols=3)
header.autofit = False  # ensure widths stick

# Remove ALL borders first
for row in header.rows:
    for cell in row.cells:
        clear_cell_borders(cell)

# Stretch to full usable page width so long title fits on one line
usable_width = section.page_width - section.left_margin - section.right_margin
usable_w_in = usable_width / Inches(1)   # float inches

logo_w_in = 1.35
gap_w_in  = 0.08
text_w_in = max(4.5, usable_w_in - logo_w_in - gap_w_in)  # guard minimum

# Set column widths (both rows)
for r in (0, 1):
    set_cell_width(header.cell(r, 0), logo_w_in)
    set_cell_width(header.cell(r, 1), gap_w_in)
    set_cell_width(header.cell(r, 2), text_w_in)

# Merge first column rows and place logo
logo_cell = header.cell(0, 0).merge(header.cell(1, 0))
logo_par = logo_cell.paragraphs[0]
logo_par.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
logo_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
logo_run = logo_par.add_run()
logo_path = os.path.join(dir_path, LOGO_FILE)
if os.path.exists(logo_path):
    logo_run.add_picture(logo_path, width=Inches(min(1.2, logo_w_in - 0.1)))
else:
    logo_par.add_run("[LOGO ontbreekt: logo.png]").bold = True

# Column 2 (gap) stays empty and borderless
header.cell(0, 1).text = ""
header.cell(1, 1).text = ""

# Column 3, Row 1: titles, tight spacing; ONLY bottom double border
title_cell_top = header.cell(0, 2); title_cell_top.text = ""

p1 = title_cell_top.paragraphs[0]
p1.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
p1.paragraph_format.space_after = Pt(0)
p1.paragraph_format.line_spacing = 1.0
r1 = p1.add_run("GEREJA KRISTEN INDONESIA NEDERLAND")
r1.bold = True; r1.font.size = Pt(16); r1.font.name = "Bookman Old Style"

p2 = title_cell_top.add_paragraph()
p2.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
p2.paragraph_format.space_after = Pt(2)
p2.paragraph_format.line_spacing = 1.0
r2 = p2.add_run("Indonesisch Nederlands Christelijke Kerk")
r2.bold = True; r2.italic = True; r2.font.size = Pt(11); r2.font.name = "Times New Roman"

# ONLY border on this cell
set_cell_borders(title_cell_top, bottom=("double",12))

# Column 3, Row 2: remove default blank paragraph, then nested 3-col table (borderless)
title_cell_bot = header.cell(1, 2)

# Remove auto empty paragraph so there's NO blank line
while title_cell_bot.paragraphs:
    p = title_cell_bot.paragraphs[0]._element
    p.getparent().remove(p)

nested = title_cell_bot.add_table(rows=3, cols=3)
nested.autofit = False
for r in nested.rows:
    for c in r.cells:
        clear_cell_borders(c)

# widths inside nested: label 2.25", ":" 0.25", value = remainder
label_w, colon_w = 2.25, 0.25
value_w = max(1.0, text_w_in - label_w - colon_w)
for i in range(3):
    set_cell_width(nested.cell(i,0), label_w)
    set_cell_width(nested.cell(i,1), colon_w)
    set_cell_width(nested.cell(i,2), value_w)

labels = ["Eredienst van zondag", "Voorganger", "Ouderling van Dienst"]
values = [long_date, voorganger, ouderling]

for i in range(3):
    lp = nested.cell(i,0).paragraphs[0]
    lp.paragraph_format.space_after = Pt(0)
    lp.paragraph_format.line_spacing = 1.0
    lrun = lp.add_run(labels[i])
    lrun.font.size = Pt(12); lrun.font.name = "Times New Roman"; lrun.bold = True

    cp = nested.cell(i,1).paragraphs[0]
    cp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    cp.paragraph_format.space_after = Pt(0)
    cp.paragraph_format.line_spacing = 1.0
    crun = cp.add_run(":")
    crun.font.size = Pt(12); crun.font.name = "Times New Roman"; crun.bold = True

    vp = nested.cell(i,2).paragraphs[0]
    vp.paragraph_format.space_after = Pt(0)
    vp.paragraph_format.line_spacing = 1.0
    vrun = vp.add_run(values[i])
    vrun.font.size = Pt(12); vrun.font.name = "Times New Roman"; vrun.bold = True

# -------------------------------
# COLLECTION BLOCK (ADJUSTED ONLY)
# -------------------------------

# ~ small space before the block (tight)
sp = doc.add_paragraph()
sp.paragraph_format.space_before = Pt(6)
sp.paragraph_format.space_after = Pt(0)
sp.paragraph_format.line_spacing = 1.0

# Two-column table: left=text, right=QR; only top/bottom borders
coll_tbl = doc.add_table(rows=1, cols=2)
coll_tbl.autofit = False

# Full usable width (match header width)
left_w_in = max(1.0, usable_w_in - 2.0)  # right column fixed ~2.0" for QR
right_w_in = 2.0
set_cell_width(coll_tbl.cell(0,0), left_w_in)
set_cell_width(coll_tbl.cell(0,1), right_w_in)

# Clear borders first
for cell in coll_tbl.rows[0].cells:
    clear_cell_borders(cell)
# Apply only top & bottom borders to both cells (continuous line across the row)
for cell in coll_tbl.rows[0].cells:
    set_cell_borders(cell, top=("single",12), bottom=("single",12))

# LEFT CELL: Calibri 9 (title + intro + 3 numbered lines)
left_cell = coll_tbl.cell(0,0)
while left_cell.paragraphs:
    pe = left_cell.paragraphs[0]._element
    pe.getparent().remove(pe)

def add_calibri9_par(cell, text, bold=False):
    p = cell.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(9)
    run.bold = bold
    return p

add_calibri9_par(left_cell, f"Regionale collecte zondag {short_date} ({REGIO})", bold=True)
add_calibri9_par(left_cell, "Tevens heeft u de gelegenheid om uw dankoffer tijdens deze fysieke eredienst te geven op drie manieren:")

items = [
    "Deponeren in de collectezak;",
    f"Overmaken naar rekeningnummer van GKIN Amstelveen,\n    IBAN: {IBAN}, o.v.v. “Collecte {short_date}”",
    f"Gebruik te maken van de QR-code, of betaalverzoek link: {qr_link}",
]
for idx, txt in enumerate(items, start=1):
    add_calibri9_par(left_cell, f"{idx}. {txt}")

# RIGHT CELL: Tikkie QR image if available, otherwise placeholder
right_cell = coll_tbl.cell(0,1)
while right_cell.paragraphs:
    pe = right_cell.paragraphs[0]._element
    pe.getparent().remove(pe)
right_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

p_qr = right_cell.add_paragraph()
p_qr.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# Look for a Tikkie QR image file in the working folder or via QR_IMAGE_PATH.
# We deliberately only accept files whose names start with dankoffer/tikkie,
# so we never fall back to an OLE QR or other unrelated QR.
_qr_path = None
if 'QR_IMAGE_PATH' in globals() and QR_IMAGE_PATH and os.path.exists(QR_IMAGE_PATH):
    _qr_basename = os.path.basename(QR_IMAGE_PATH).lower()
    if _qr_basename.startswith(('dankoffer', 'tikkie')):
        _qr_path = QR_IMAGE_PATH
if not _qr_path:
    for _qr_name in ['dankoffer_qr.png', 'dankoffer_qr.jpg', 'tikkie_qr.png', 'tikkie_qr.jpg']:
        _candidate = os.path.join(dir_path, 'file mingguan', _qr_name)
        if os.path.exists(_candidate):
            _qr_path = _candidate
            break

if _qr_path:
    rq = p_qr.add_run()
    # 1.1" square, smaller than the cell so it does not touch separator lines
    rq.add_picture(_qr_path, width=Inches(1.1), height=Inches(1.1))
else:
    rq = p_qr.add_run("\n\n\nQR CODE\nPLACEHOLDER\n")
    rq.font.name = "Calibri"
    rq.font.size = Pt(9)
    rq.bold = True

# Set row height to 1.4" so the QR image sits with equal margin below/above separator lines
_tr = coll_tbl.rows[0]._tr
_trPr = _tr.get_or_add_trPr()
_trHeight = OxmlElement('w:trHeight')
_trHeight.set(qn('w:val'), '2016')  # 1.4" in twips
_trHeight.set(qn('w:hRule'), 'atLeast')
_trPr.append(_trHeight)

# -------------------------------
# TABLE 2 & 3 parsing (once)
# -------------------------------

def _find_header_row(df, required, col_lo, col_hi):
    """Locate the row whose cells (cols col_lo..col_hi) contain all required
    header names (case-insensitive). Tolerates template rows inserted above."""
    req = {r.lower() for r in required}
    for i in range(df.shape[0]):
        vals = {str(v).strip().lower() for v in df.iloc[i, col_lo:col_hi].tolist() if not pd.isna(v)}
        if req <= vals:
            return i
    return None

_t2h = _find_header_row(excelF, ["boek", "vers van"], 1, 9)
raw_table2 = excelF.iloc[_t2h:_t2h + 8, 1:9] if _t2h is not None else excelF.iloc[14:22, 1:9]
table2 = raw_table2[1:].copy()
table2.columns = raw_table2.iloc[0]
table2 = table2.reset_index(drop=True)

_t3h = _find_header_row(excelF, ["nummer", "versen", "titel"], 1, 17)
raw_table3 = excelF.iloc[_t3h:_t3h + 8, 1:17] if _t3h is not None else excelF.iloc[21:29, 1:17]
table3 = raw_table3[1:].copy()
table3.columns = raw_table3.iloc[0]
table3 = table3.reset_index(drop=True)

# ---------- Parse Table 3 into songs with ordered lyric cells ----------
import re
from math import ceil

def _norm(name): return str(name).strip().lower()
cols = list(table3.columns)

# Required columns (case-insensitive)
col_map = { _norm(c): c for c in cols }
for needed in ["boek","nummer","versen","titel"]:
    if needed not in col_map:
        raise ValueError(f'Missing column: "{needed}" in table 3')
boek_col   = col_map["boek"]
nummer_col = col_map["nummer"]
versen_col = col_map["versen"]
titel_col  = col_map["titel"]

# YouTube column = the column immediately after "Titel"
titel_idx   = cols.index(titel_col)
youtube_col = cols[titel_idx + 1] if titel_idx + 1 < len(cols) else None

# Lyric columns: only those named like "Cell 1..10" (avoid pulling YouTube)
cell_pat = re.compile(r'^\s*cell\s*(\d+)\s*$', re.I)
def _cell_index(name):
    m = cell_pat.match(str(name).strip())
    return int(m.group(1)) if m else 9999

lyric_cols = [c for c in cols if cell_pat.match(str(c).strip())]
lyric_cols = sorted(lyric_cols, key=_cell_index)

songs = []
for _, row in table3.iterrows():
    yt = ""
    if youtube_col is not None:
        v = row.get(youtube_col, "")
        yt = ("" if pd.isna(v) else str(v)).strip()

    cells = []
    for c in lyric_cols:
        v = row.get(c, None)
        if isinstance(v, str) and v.strip():
            cells.append(v.strip())

    # Track original Boek state before any normalization
    original_boek = str(row.get(boek_col, "")).strip()
    songs.append({
        "Boek":    original_boek,
        "Nummer":  str(row.get(nummer_col, "")).strip(),
        "Versen":  str(row.get(versen_col, "")).strip(),
        "Titel":   str(row.get(titel_col, "")).strip(),
        "youtube": yt,
        "cells":   cells,
        "original_boek_was_kosong": original_boek == "Kosong",
    })

# ---------- Helpers ----------
def add_calibri_paragraph(container, text, size_pt=10, bold=False, keep_next=False):
    """Add a Calibri paragraph with 0/0 spacing; keep_next is opt-in."""
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after  = Pt(0)
    pf.line_spacing = 1.0
    pf.keep_with_next = bool(keep_next)
    pf.keep_together  = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size_pt)
    r.bold = bold
    return p

_num_re = re.compile(r'(?m)^\s*\d+([.)]|\s)\s*|(?<!\w)\d{1,3}(?!\w)')

def _cell_has_number(text: str) -> bool:
    """True if any line in the cell starts with a number OR a standalone number appears."""
    return bool(_num_re.search(text or ""))

def _clear_cell(cell):
    while cell.paragraphs:
        pe = cell.paragraphs[0]._element
        pe.getparent().remove(pe)

def _set_row_cant_split(row):
    """Prevent a row from breaking across pages."""
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    cant = OxmlElement('w:cantSplit')
    trPr.append(cant)

def _write_cell(cell, text: str, with_arrow: bool = False):
    """Write text into a table cell (Calibri 10), no extra blank lines added.
    If with_arrow is True, add a tab and bold arrow (→) at the end of the text."""
    _clear_cell(cell)
    if with_arrow:
        # Add arrow at the end with tab space, make it bold
        text_with_arrow = text.rstrip()
        add_calibri_paragraph(cell, text_with_arrow, size_pt=10, bold=False, keep_next=False)
        # Add tab and bold arrow with Calibri size 11
        if cell.paragraphs:
            p = cell.paragraphs[0]
            r = p.add_run("\t→")
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(11)
    else:
        add_calibri_paragraph(cell, text, size_pt=10, bold=False, keep_next=False)

# ---------- Main callable ----------
def add_song_to_doc(song_no: int, intro_text=""):
    """Render the specified song (1–7) into the document at the current position."""
    if not (1 <= song_no <= len(songs)):
        raise ValueError(f"Song number out of range: {song_no} (have {len(songs)} songs)")
    song = songs[song_no - 1]

    if song["Boek"] == "OPW":
        song["Boek"] = "Opwekking"

    # Title: [optional intro] Boek Nummer: Versen "Titel" — bold Calibri 10
    prefix = (intro_text.strip() + " ") if intro_text.strip() else ""
    # Store original state before normalization for song title display logic
    original_boek_was_kosong = song["Boek"] == "Kosong"
    
    # Normalize OPW and Kosong
    if song["Boek"] == "OPW":
        song["Boek"] = "Opwekking"
    if song["Boek"] == "Kosong":
        _m = re.search(r"\((.*?)\)", song["Titel"])
        if _m:
            song["Boek"] = _m.group(1)
            song["Titel"] = re.sub(r"\(.*?\)", "", song["Titel"]).strip()
        else:
            song["Boek"] = ""
    
    # When original Boek was "Kosong" AND Nummer is blank, format as singer "song title" on one line
    if original_boek_was_kosong and is_empty(song["Nummer"]):
        # Split title by dash and take first part (song title only)
        title_parts = song["Titel"].split("-")
        song_title = title_parts[0].strip() if title_parts else song["Titel"].strip()
        title_text = f'{prefix}{song["Boek"]} "{song_title}"'
    elif song["Boek"] == "Kosong":
        title_text = f'{prefix} "{song["Titel"]}"'
    else:
        if is_empty(song["Nummer"]):
            title_text = f'{prefix}{song["Boek"]} "{song["Titel"]}"'
        else:
            if is_empty(song["Versen"]):
                title_text = f'{prefix}{song["Boek"]} {song["Nummer"]} "{song["Titel"]}"'
            else:
                title_text = f'{prefix}{song["Boek"]} {song["Nummer"]}: {song["Versen"]} "{song["Titel"]}"'
    add_calibri_paragraph(doc, title_text, size_pt=10, bold=True, keep_next=True)  # keep title with its table

    n = len(song["cells"])
    if n == 0:
        return

    # Helper to safely append a single line break if not already there
    def _append_final_linebreak(text: str) -> str:
        if text is None:
            return ""
        text = str(text)
        return text if text.endswith("\n") else text + "\n"

    if n <= 2:
        tbl = doc.add_table(rows=1, cols=n)
        tbl.autofit = True
        for row in tbl.rows:
            _set_row_cant_split(row)
            for cell in row.cells:
                clear_cell_borders(cell)
        for j, text in enumerate(song["cells"]):
            # For 2-column songs, add arrow to first column
            with_arrow = (j == 0 and n == 2)
            _write_cell(tbl.cell(0, j), _append_final_linebreak(text), with_arrow=with_arrow)
    else:
        left_len = ceil(n / 2)
        right_len = n - left_len
        rows_needed = left_len

        tbl = doc.add_table(rows=rows_needed, cols=2)
        tbl.autofit = True
        for r_idx, row in enumerate(tbl.rows):
            _set_row_cant_split(row)
            for cell in row.cells:
                clear_cell_borders(cell)

        for i in range(left_len):
            # Add arrow to end of left column (first column)
            with_arrow = (i == left_len - 1)  # Only on the last row of left column
            _write_cell(tbl.cell(i, 0), _append_final_linebreak(song["cells"][i]), with_arrow=with_arrow)
        for i in range(right_len):
            _write_cell(tbl.cell(i, 1), _append_final_linebreak(song["cells"][left_len + i]))

    add_calibri_paragraph(doc, "", size_pt=10, bold=False, keep_next=False)

# ------- Content after collection block -------
add_calibri_paragraph(doc, "", size_pt=10, bold=False, keep_next=False)
add_calibri_paragraph(doc, "", size_pt=10, bold=False, keep_next=False)

# Intochtslied (song 1) with label on same line
add_song_to_doc(1, "Intochtslied:")

# 1. Stil gebed (de gemeente staat) — inline bold + italic, Calibri 10
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(6); pf.space_after = Pt(6); pf.line_spacing = 1.0
r1 = p.add_run("1. Stil gebed ")
r1.font.name = "Calibri"; r1.font.size = Pt(10); r1.bold = True
r2 = p.add_run("( de gemeente staat )")
r2.font.name = "Calibri"; r2.font.size = Pt(10); r2.bold = False; r2.italic = True

from docx.shared import Cm, Pt

# --- Element 2: Votum en groet (staande) ---

# Title line: bold + bracket note italic, Calibri 10, 0/0 spacing
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
run = p.add_run("2. Votum en groet ")
run.font.name = "Calibri"; run.font.size = Pt(10); run.bold = True
run = p.add_run("(staande)")
run.font.name = "Calibri"; run.font.size = Pt(10); run.bold = False; run.italic = True
pf.keep_with_next = True  # keep title with the following lines

# Common tab stop so texts after labels align in a clean column
tab_pos = Cm(1.5)  # adjust if you want more/less indent

# Helper to add a role line (Voorganger/Gemeente) with aligned tab
# (still inline code — just repeat these few lines per row you need)
# --- Voorganger line 1 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Onze hulp is in de Naam van de HEER,")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Gemeente line 1 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\t\tGemeente: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("die hemel en aarde gemaakt heeft.")
r.font.name = "Calibri"; r.font.size = Pt(10)

# (Add more lines as needed, reusing the same pattern)
# --- Voorganger line 2 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("die trouw houdt tot in eeuwigheid")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Gemeente line 2 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\t\tGemeente: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("en niet laat varen het werk van Zijn handen.")
r.font.name = "Calibri"; r.font.size = Pt(10)

# (Add more lines as needed, reusing the same pattern)
# --- Voorganger line 3 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Genade zij u en vrede van God, onze Vader, en van de Heer Jezus Christus, in de gemeenschap van de Heilige Geest.")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Gemeente line 3 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0
pf.keep_with_next = False
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\t\tGemeente:")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Amen.")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Element 3: Aanvangstekst (zittende) from table2 row 1 ---
def _get(table, row_idx, names):
    for name in names:
        if name in table.columns:
            val = table.loc[row_idx, name]
            return ("" if pd.isna(val) else str(val)).strip()
    return ""

boek = _get(table2, 0, ["Boek", "boek"])
hs   = _get(table2, 0, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 0, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 0, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 0, ["Boek 2", "boek 2"])
hs2   = _get(table2, 0, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 0, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 0, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])

if is_empty(vfrom):
    elem3_text = f"3. Aanvangstekst (zittende)   {boek} {hs}"
elif is_empty(vto):
    elem3_text = f"3. Aanvangstekst (zittende)   {boek} {hs}:{vfrom}"
else:
    elem3_text = f"3. Aanvangstekst (zittende)   {boek} {hs}:{vfrom}-{vto}"

if is_empty(boek2) == False:
    if vfrom2 and str(vfrom2).strip():
        if vto2 and str(vto2).strip():
            elem3_text = elem3_text + f" en {boek2} {hs2}:{vfrom2}-{vto2}."
        else:
            elem3_text = elem3_text + f" en {boek2} {hs2}:{vfrom2}."
    else:
        elem3_text = elem3_text + f" en {boek2}."
else:
    # Add dot at the end if there's only one bible text
    if not is_empty(vto):
        elem3_text = elem3_text + "."

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0
run = p.add_run(elem3_text); run.font.name = "Calibri"; run.font.size = Pt(10); run.bold = True

# --- Element 4: 2e lied ---
add_song_to_doc(2, "4.")

# --- Element 5: De kinderen ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.space_before = Pt(6)
if is_empty(tieners):
    r = p.add_run("5. De kinderen gaan naar de kindernevendienst. Er is geen tienerdienst.")
else:
    r = p.add_run("5. De kinderen gaan naar de kindernevendienst. Tieners gaan naar de tienerdienst.")
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# --- Element 6: Gebed van toenadering ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0
r = p.add_run("6. Gebed van toenadering.")
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# --- Element 7: 3e lied ---
add_song_to_doc(3, "7.")

# --- Element 8: Genadeverkondiging from table2 row 2 ---
boek = _get(table2, 1, ["Boek", "boek"])
hs   = _get(table2, 1, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 1, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 1, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 1, ["Boek 2", "boek 2"])
hs2   = _get(table2, 1, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 1, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 1, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])

if is_empty(vfrom):
    elem8_text = f"8. Genadeverkondiging   {boek} {hs}"
elif is_empty(vto):    
    elem8_text = f"8. Genadeverkondiging   {boek} {hs}:{vfrom}"
else:
    elem8_text = f"8. Genadeverkondiging   {boek} {hs}:{vfrom}-{vto}."

if is_empty(boek2) == False:
    if vfrom2 and str(vfrom2).strip():
        if vto2 and str(vto2).strip():
            elem8_text = elem8_text + f" en {boek2} {hs2}:{vfrom2}-{vto2}"
        else:
            elem8_text = elem8_text + f" en {boek2} {hs2}:{vfrom2}"
    else:
        elem8_text = elem8_text + f" en {boek2}"

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
run = p.add_run(elem8_text); run.font.name = "Calibri"; run.font.size = Pt(10); run.bold = True

# --- Element 9: Gods Woord voor levensvernieuwing from table2 row 3 ---
boek = _get(table2, 2, ["Boek", "boek"])
hs   = _get(table2, 2, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 2, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 2, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 2, ["Boek 2", "boek 2"])
hs2   = _get(table2, 2, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 2, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 2, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])

if is_empty(vfrom):
    elem9_text = f"9. Gods Woord voor levensvernieuwing   {boek} {hs}"
elif is_empty(vto):    
    elem9_text = f"9. Gods Woord voor levensvernieuwing   {boek} {hs}:{vfrom}"
else:
    elem9_text = f"9. Gods Woord voor levensvernieuwing   {boek} {hs}:{vfrom}-{vto}"

if is_empty(boek2) == False:
    if vfrom2 and str(vfrom2).strip():
        if vto2 and str(vto2).strip():
            elem9_text = elem9_text + f" en {boek2} {hs2}:{vfrom2}-{vto2}"
        else:
            elem9_text = elem9_text + f" en {boek2} {hs2}:{vfrom2}"
    else:
        elem9_text = elem9_text + f" en {boek2}"


p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
run = p.add_run(elem9_text); run.font.name = "Calibri"; run.font.size = Pt(10); run.bold = True

# --- Element 10: 4e lied ---
add_song_to_doc(4, "10. ")

# --- Element 11: Gebed om verlichting met de Heilige Geest ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.space_before = Pt(6); pf.keep_with_next=False
r = p.add_run("11. Gebed om verlichting met de Heilige Geest")
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# --- Element 12: Schriftlezing ---
boek = _get(table2, 3, ["Boek", "boek"])
hs   = _get(table2, 3, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 3, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 3, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 3, ["Boek 2", "boek 2"])
hs2   = _get(table2, 3, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 3, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 3, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])

if vfrom and str(vfrom).strip():
    if vto and str(vto).strip():
        elem12_text = f"12. Schriftlezing   {boek} {hs}:{vfrom}-{vto}"
    else:
        elem12_text = f"12. Schriftlezing   {boek} {hs}:{vfrom}"
else:
    elem12_text = f"12. Schriftlezing   {boek}"

if is_empty(boek2) == False:
    if vfrom2 and str(vfrom2).strip():
        if vto2 and str(vto2).strip():
            elem12_text = elem12_text + f" en {boek2} {hs2}:{vfrom2}-{vto2}"
        else:
            elem12_text = elem12_text + f" en {boek2} {hs2}:{vfrom2}"
    else:
        elem12_text = elem12_text + f" en {boek2}"

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(6); pf.space_after = Pt(0); pf.line_spacing = 1.0; pf.keep_with_next=True
run = p.add_run(elem12_text); run.font.name = "Calibri"; run.font.size = Pt(10); run.bold = True
run2 = p.add_run(" ( gelezen door 2 gemeenteleden )"); run2.font.name = "Calibri"; run2.font.size = Pt(10); run2.bold = False; r2.italic = True

# --- Voorganger line 1 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Gelukkig zij die luisteren naar het Woord van God en ernaar leven.")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Gemeente line 1 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0
pf.keep_with_next = False
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\t\tGemeente zingt: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run(f"‘{HMH} (3x)’ uit KJ 473b")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Element 13: Prediking ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
r = p.add_run(f'13. Prediking   "{titelPred}".')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# --- Element 14: Meditatief Moment ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
r = p.add_run('14. Meditatief moment / Voordracht.')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# --- Element 15: APOSTOLISCHE GELOOFSBELIJDENIS  ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
r = p.add_run('15. APOSTOLISCHE GELOOFSBELIJDENIS uit te spreken door een ouderling. ')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True
r2 = p.add_run(' (de gemeente gaat staan)')
r2.font.name = "Calibri"; r2.font.size = Pt(10); r2.bold=False; r2.italic=True

# --- Element 16: 5e lied  ---
add_song_to_doc(5, "16. ")

# --- Element 17: Voorbede ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
r = p.add_run('17. Voorbede ( eindigend met het Onze Vader )')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# --- Element 18: Dankoffer ---
boek = _get(table2, 4, ["Boek", "boek"])
hs   = _get(table2, 4, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 4, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 4, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
verse_text = _get(table2, 4, ["Tekst", "tekst", "Text", "text"])  # Verse text from Tekst column, row 21

# Check if B21 contains a full verse reference (e.g., "Deuteronomium 16:16b-17")
# Auto-fill stores the full reference in Boek and the Excel verse text in H.s. when Tekst is absent
if boek and ':' in str(boek):
    # Parse full reference like "Deuteronomium 16:16b-17"
    import re
    match = re.match(r'^(.+?)\s+(\d+):(\d+[a-z]?)(?:-(\d+))?$', str(boek).strip())
    if match:
        parsed_hs = match.group(2)
        # If H.s. holds the Excel verse text (not a chapter number) and there is no Tekst column, use it
        if not verse_text and hs and not str(hs).isdigit():
            verse_text = hs
        boek = match.group(1).strip()
        hs = parsed_hs
        vfrom = match.group(3).rstrip('abcdefghijklmnopqrstuvwxyz')
        vto = match.group(4) if match.group(4) else ''

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=True
r = p.add_run('18. Dankoffer')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tOuderling: Gemeente, wij krijgen nu de gelegenheid ons dankoffer aan God te brengen.  ")
r.font.name = "Calibri"; r.font.size = Pt(10)

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)

if vfrom and str(vfrom).strip():
    if vto and str(vto).strip():
        elem13_text = f"En we gedenken daarbij de woorden uit {boek} {hs}:{vfrom}-{vto}."
    else:
        elem13_text = f"En we gedenken daarbij de woorden uit {boek} {hs}:{vfrom}."
else:
    elem13_text = f"En we gedenken daarbij de woorden uit {boek}."

if verse_text and str(verse_text).strip():
    # Use verse text from Excel (C21) instead of fetching from Bible JSON
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
    pf.keep_with_next = True
    pf.tab_stops.add_tab_stop(tab_pos)
    r = p.add_run(f"\t\t{verse_text}")
    r.font.name = "Calibri"; r.font.size = Pt(10)
elif hs and str(hs).strip() and vfrom and str(vfrom).strip():
    # Fallback: fetch from Bible JSON if verse_text not provided
    vfrom_clean = str(vfrom).rstrip('abcdefghijklmnopqrstuvwxyz')
    vto_clean = str(vto).rstrip('abcdefghijklmnopqrstuvwxyz') if vto else ''
    add_verses_to_doc(doc, boek, hs, vfrom_clean, vto_clean if vto_clean else None)

r = p.add_run(f"\t\t{elem13_text}")
r.font.name = "Calibri"; r.font.size = Pt(10)

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run(f"\t\tHet dankoffer kunt u geven d.m.v. één van de drie genoemde manieren.")
r.font.name = "Calibri"; r.font.size = Pt(10)

p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("")
r.font.name = "Calibri"; r.font.size = Pt(10)

add_song_to_doc(6,"Tijdens het dankoffer zingen wij samen uit ")

# --- Element 19: 7e lied  ---
add_song_to_doc(7, "19. ")

# --- Element 20: Zending en Zegen  ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0; pf.keep_with_next=True
r = p.add_run('20. Zending en Zegen ')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True
r2 = p.add_run(' (de gemeente blijft staan)')
r2.font.name = "Calibri"; r2.font.size = Pt(10); r2.bold=False; r2.italic=True

# --- Voorganger line 1 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Verheft uw harten tot de Heer.")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Gemeente line 1 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\t\tGemeente: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Wij zijn met ons hart bij de Heer")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Voorganger line 2 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Wees getuigen van Christus")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Gemeente line 2 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\t\tGemeente: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Lof aan God")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Voorganger line 3 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Geloofd zij de Heer")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Gemeente line 3 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
pf.keep_with_next = True
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\t\tGemeente: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Nu en voor altijd")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Voorganger line 4 ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0
pf.keep_with_next = False
pf.tab_stops.add_tab_stop(tab_pos)
r = p.add_run("\tVoorganger: ")
r.font.name = "Calibri"; r.font.size = Pt(10)
r = p.add_run("Ontvang nu de zegen van de Heer:……")
r.font.name = "Calibri"; r.font.size = Pt(10)

# --- Element 21: Amen ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
r = p.add_run('21. Gemeente zingt : “Amen, amen, amen”.')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# --- Element 22: Stil gebed ---
p = doc.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.keep_with_next=False
r = p.add_run('22. Stil gebed.')
r.font.name = "Calibri"; r.font.size = Pt(10); r.bold=True

# -------------------------------
# Save
# -------------------------------
def _set_open_zoom(document, percent=110):
    st = document.settings.element
    for z in st.findall(qn('w:zoom')):
        st.remove(z)
    z = OxmlElement('w:zoom')
    z.set(qn('w:percent'), str(percent))
    st.insert(0, z)

out_name = f"LiturgieA {short_date}_{REGIO}.docx"
out_path = os.path.join(dir_path + '/file mingguan/', out_name)
_set_open_zoom(doc)
doc.save(out_path)
print(f"Word document generated: {out_path}")

# -------------------------------
# CREATE WORD DOC2 for Music Team
# -------------------------------

from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table
from typing import List, Tuple, Dict

excel_path = os.path.join(dir_path, EXCEL_NAME)

from docx.shared import Inches

doc2 = Document()

def find_sheet_case_insensitive(wb, target: str):
    for name in wb.sheetnames:
        if name.strip().lower() == target.strip().lower():
            return wb[name]
    # fallback: closest match by containment
    for name in wb.sheetnames:
        if target.strip().lower() in name.strip().lower():
            return wb[name]
    return None

def table_bounds(ws, table: Table) -> Tuple[int, int, int, int]:
    """returns (min_row, min_col, max_row, max_col) 1-based indices"""
    ref = table.ref  # e.g., "B3:E15"
    from openpyxl.utils import range_boundaries
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    return (min_row, min_col, max_row, max_col)

def read_table_to_df(ws, table: Table) -> pd.DataFrame:
    (min_row, min_col, max_row, max_col) = table_bounds(ws, table)
    data = []
    for r in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col, values_only=True):
        data.append(list(r))
    if not data:
        return pd.DataFrame()
    header = data[0]
    rows = data[1:]
    df = pd.DataFrame(rows, columns=header)
    # drop completely empty rows
    df = df.dropna(how='all')
    return df

def detect_blocks(ws, min_non_empty_per_row:int=1) -> List[Tuple[int,int,int,int]]:
    """
    Heuristically detect rectangular data blocks ("tables") separated by blank rows.
    Returns a list of (min_row, min_col, max_row, max_col), 1-based.
    """
    max_row = ws.max_row
    max_col = ws.max_column

    def row_non_empty_count(r):
        cnt = 0
        for c in range(1, max_col+1):
            v = ws.cell(r, c).value
            if v is not None and str(v).strip() != "":
                cnt += 1
        return cnt

    blocks = []
    r = 1
    while r <= max_row:
        while r <= max_row and row_non_empty_count(r) < min_non_empty_per_row:
            r += 1
        if r > max_row:
            break
        start_row = r
        while r <= max_row and row_non_empty_count(r) >= min_non_empty_per_row:
            r += 1
        end_row = r - 1

        min_c = None
        max_c = 0
        for rr in range(start_row, end_row+1):
            for cc in range(1, max_col+1):
                v = ws.cell(rr, cc).value
                if v is not None and str(v).strip() != "":
                    if min_c is None or cc < min_c:
                        min_c = cc
                    if cc > max_c:
                        max_c = cc
        if min_c is None:
            continue
        blocks.append((start_row, min_c, end_row, max_c))

    return blocks

def block_to_df(ws, block: Tuple[int,int,int,int]) -> pd.DataFrame:
    (min_row, min_col, max_row, max_col) = block
    data = []
    for r in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col, values_only=True):
        data.append(list(r))
    if not data:
        return pd.DataFrame()
    header = data[0]
    rows = data[1:]
    df = pd.DataFrame(rows, columns=header)
    df = df.dropna(how='all')
    return df

def get_images_with_positions(ws):
    """
    Return sorted list of (img, r1, c1, r2, c2) using 1-based rows/cols.
    Works for TwoCellAnchor and oneCell anchors.
    """
    out = []
    for img in getattr(ws, "_images", []):
        r1 = c1 = r2 = c2 = None
        a = getattr(img, "anchor", None)
        if a is not None:
            # Preferred: _from / _to
            if hasattr(a, "_from") and a._from:
                r1 = a._from.row + 1
                c1 = a._from.col + 1
            if hasattr(a, "_to") and a._to:
                r2 = a._to.row + 1
                c2 = a._to.col + 1
            # Fallback for attributes named 'to'
            if r2 is None and hasattr(a, "to") and a.to:
                r2 = a.to.row + 1
                c2 = a.to.col + 1
        # Fallbacks if nothing found:
        if r1 is None: r1 = 10**9
        if c1 is None: c1 = 10**9
        if r2 is None: r2 = r1
        if c2 is None: c2 = c1
        out.append((img, r1, c1, r2, c2))
    out.sort(key=lambda x: (x[1], x[2]))
    return out

def image_bytes(img) -> bytes:
    # openpyxl Image usually exposes a private _data() method that returns bytes
    for attr in ("_data",):
        if hasattr(img, attr):
            obj = getattr(img, attr)
            if callable(obj):
                try:
                    return obj()
                except Exception:
                    pass
    # As a last resort, see if there's a "path" (rare)
    if hasattr(img, "path") and img.path and os.path.exists(img.path):
        with open(img.path, "rb") as f:
            return f.read()
    raise RuntimeError("Unable to access image bytes from openpyxl image object.")

def scale_image_to_page(doc, image_stream: BytesIO, max_width_inches: float = 6.0):
    doc.add_picture(image_stream, width=Inches(max_width_inches))

def prepare_songs_and_images(excel_path: str, sheet_name: str = "Data"):
    wb = load_workbook(excel_path, data_only=True)
    ws = find_sheet_case_insensitive(wb, sheet_name)
    if ws is None:
        raise RuntimeError(f"Could not find a worksheet named '{sheet_name}'.")

    # Detect blocks and find the one that contains the song (Liederen) table.
    # We select the block whose header row contains a song-title column instead of
    # assuming a fixed block index, because adding a 'Tekst' column to table2 can
    # merge the earlier blocks together.
    blocks = detect_blocks(ws, min_non_empty_per_row=1)
    target_block = None
    for block in blocks:
        df_test = block_to_df(ws, block)
        if df_test.empty:
            continue
        for col in df_test.columns:
            if isinstance(col, str) and any(k in col.lower() for k in ["titel", "song", "title", "lagu", "lied", "liederen"]):
                target_block = block
                break
        if target_block:
            break
    if target_block is None and len(blocks) >= 4:
        # Fallback to the original 4th block heuristic
        target_block = blocks[3]
    if target_block is None:
        raise RuntimeError("Could not locate the songs table on the 'Data' sheet.")
    (t_min_row, t_min_col, t_max_row, t_max_col) = target_block
    df = block_to_df(ws, target_block)

    # Find song title column
    song_col = None
    for col in df.columns:
        if isinstance(col, str) and any(k in col.lower() for k in ["titel", "song", "title", "lagu"]):
            song_col = col
            break
    if song_col is None:
        song_col = df.columns[0]

    # Build songs list
    songs = []
    for order_idx, val in enumerate(df[song_col].tolist()):
        if pd.isna(val):
            continue
        title = str(val).strip()
        if title:
            songs.append((order_idx, title))
    if not songs:
        raise RuntimeError("No song titles found in the fourth table/block.")

    # Song rows
    song_rows = [t_min_row + 1 + idx for idx, _ in songs]

    # Intervals
    intervals = [(song_rows[i], song_rows[i+1]) for i in range(len(song_rows)-1)]
    intervals.append((song_rows[-1], t_max_row + 1))

    # Get images
    all_imgs = get_images_with_positions(ws)
    imgs_in_block = [
        t for t in all_imgs
        if (t_min_row <= t[1] <= t_max_row) and (t_min_col <= t[2] <= t_max_col)
    ]

    from collections import defaultdict
    song_to_imgs = defaultdict(list)

    def relative_pos(r_abs, c_abs):
        return (r_abs - t_min_row, c_abs - t_min_col + 1)

    for (img, r1, c1, r2, c2) in imgs_in_block:
        idx = None
        for i, (start, end) in enumerate(intervals):
            if start <= r1 < end:
                idx = i
                break
        if idx is None:
            diffs = [abs(r1 - sr) for sr in song_rows]
            idx = diffs.index(min(diffs))
        title = songs[idx][1]
        r_rel, c_rel = relative_pos(r1, c1)
        song_to_imgs[title].append({
            "img": img,
            "abs_row": r1, "abs_col": c1,
            "rel_row": r_rel, "rel_col": c_rel,
        })

    return songs, song_rows, song_to_imgs

def _images_for_title(song_to_imgs: Dict[str, list], title: str):
    if title in song_to_imgs:
        return sorted(song_to_imgs[title], key=lambda d: (d["abs_col"], d["abs_row"]))
    # case-insensitive match as fallback
    tnorm = title.strip().casefold()
    for k in song_to_imgs.keys():
        if str(k).strip().casefold() == tnorm:
            return sorted(song_to_imgs[k], key=lambda d: (d["abs_col"], d["abs_row"]))
    return []

def add_song_sheet_entry(song_no: int, *, song_to_imgs: Dict[str, list], max_image_width_in: float = 6.0):
    if not (1 <= song_no <= len(songs)):
        raise ValueError(f"Song number {song_no} out of range (have {len(songs)}).")
    s = songs[song_no - 1]

    if s["Boek"] == "OPW":
        s["Boek"] = "Opwekking"

    if s["Boek"] == "Kosong":
        _m = re.search(r"\((.*?)\)", s["Titel"])
        if _m:
            s["Boek"] = _m.group(1)
            s["Titel"] = re.sub(r"\(.*?\)", "", s["Titel"]).strip()
        else:
            s["Boek"] = ""

    # --- Heading (Roboto 11, bold, red) ---
    p = doc2.add_paragraph()
    pf = p.paragraph_format; pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
    
    if is_empty(s["Nummer"]):
        r = p.add_run(f'{song_no}e lied: {s["Boek"]} "{s["Titel"]}"')
    else:
        if is_empty(s["Versen"]):
            r = p.add_run(f'{song_no}e lied: {s["Boek"]} {s["Nummer"]} "{s["Titel"]}"')
        else:
            r = p.add_run(f'{song_no}e lied: {s["Boek"]} {s["Nummer"]}: {s["Versen"]}  "{s["Titel"]}"')
        
    r.font.name = "Roboto"; r._element.rPr.rFonts.set(qn('w:eastAsia'), "Roboto"); r.font.size = Pt(11); r.bold = True
    from docx.shared import RGBColor; r.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)

    # --- YouTube line (Roboto 11, bold, red) ---
    p = doc2.add_paragraph()
    pf = p.paragraph_format; pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
    r = p.add_run(f'YouTube Reference: {s["youtube"]}')
    r.font.name = "Roboto"; r._element.rPr.rFonts.set(qn('w:eastAsia'), "Roboto"); r.font.size = Pt(11); r.bold = True
    r.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)

    # --- one empty line (always) ---
    p = doc2.add_paragraph()
    pf = p.paragraph_format; pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
    p.add_run("")

    # --- Images (if any) AFTER YouTube, then one empty line after the image(s) ---
    imgs_for_song = _images_for_title(song_to_imgs, str(s["Titel"]).strip())
    if imgs_for_song:
        for d in imgs_for_song:
            try:
                data = image_bytes(d["img"])
                bio = BytesIO(data)
                scale_image_to_page(doc2, bio, max_width_inches=max_image_width_in)
            except Exception as e:
                err_p = doc2.add_paragraph()
                err_pf = err_p.paragraph_format; err_pf.space_before = Pt(0); err_pf.space_after = Pt(0); err_pf.line_spacing = 1.0
                err_p.add_run(f"[Image could not be extracted: {e}]")
        # exactly one empty line after the (last) image
        p = doc2.add_paragraph()
        pf = p.paragraph_format; pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0
        p.add_run("")

    # --- Lyrics paragraphs (Roboto 11, black) ---
    for text in s["cells"]:
        p = doc2.add_paragraph()
        pf = p.paragraph_format; pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0
        r = p.add_run(text)
        r.font.name = "Roboto"; r._element.rPr.rFonts.set(qn('w:eastAsia'), "Roboto"); r.font.size = Pt(11); r.bold = False

    # --- page break at end of entry ---
    p = doc2.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)




# --- Set margins FIRST so header table can use full width ---
section = doc2.sections[0]
section.top_margin = Cm(0.5)
section.bottom_margin = Cm(1.2)
section.left_margin = Cm(1.5)
section.right_margin = Cm(1.5)

# Set a clean Normal style baseline
doc2.styles["Normal"].font.name = "Times New Roman"
doc2.styles["Normal"].font.size = Pt(11)

def add_para(text, bold=False, size=11, align=None, keep_next=False, space_before=0, space_after=3, line_spacing=1.0):
    p = doc2.add_paragraph()
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    run.bold = bool(bold)
    run.font.size = Pt(size)
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    if keep_next:
        pf.keep_with_next = True
    return p

# === HEADER TABLE (3 columns, 2 rows) ===
header = doc2.add_table(rows=2, cols=3)
header.autofit = False  # ensure widths stick

# Remove ALL borders first
for row in header.rows:
    for cell in row.cells:
        clear_cell_borders(cell)

# Stretch to full usable page width so long title fits on one line
usable_width = section.page_width - section.left_margin - section.right_margin
usable_w_in = usable_width / Inches(1)   # float inches

logo_w_in = 1.35
gap_w_in  = 0.08
text_w_in = max(4.5, usable_w_in - logo_w_in - gap_w_in)  # guard minimum

# Set column widths (both rows)
for r in (0, 1):
    set_cell_width(header.cell(r, 0), logo_w_in)
    set_cell_width(header.cell(r, 1), gap_w_in)
    set_cell_width(header.cell(r, 2), text_w_in)

# Merge first column rows and place logo
logo_cell = header.cell(0, 0).merge(header.cell(1, 0))
logo_par = logo_cell.paragraphs[0]
logo_par.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
logo_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
logo_run = logo_par.add_run()
logo_path = os.path.join(dir_path, LOGO_FILE)
if os.path.exists(logo_path):
    logo_run.add_picture(logo_path, width=Inches(min(1.2, logo_w_in - 0.1)))
else:
    logo_par.add_run("[LOGO ontbreekt: logo.png]").bold = True

# Column 2 (gap) stays empty and borderless
header.cell(0, 1).text = ""
header.cell(1, 1).text = ""

# Column 3, Row 1: titles, tight spacing; ONLY bottom double border
title_cell_top = header.cell(0, 2); title_cell_top.text = ""

p1 = title_cell_top.paragraphs[0]
p1.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
p1.paragraph_format.space_after = Pt(0)
p1.paragraph_format.line_spacing = 1.0
r1 = p1.add_run("GEREJA KRISTEN INDONESIA NEDERLAND")
r1.bold = True; r1.font.size = Pt(16); r1.font.name = "Bookman Old Style"

p2 = title_cell_top.add_paragraph()
p2.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
p2.paragraph_format.space_after = Pt(2)
p2.paragraph_format.line_spacing = 1.0
r2 = p2.add_run("Indonesisch Nederlands Christelijke Kerk")
r2.bold = True; r2.italic = True; r2.font.size = Pt(11); r2.font.name = "Times New Roman"

# ONLY border on this cell
set_cell_borders(title_cell_top, bottom=("double",12))

# Column 3, Row 2: remove default blank paragraph, then nested 3-col table (borderless)
title_cell_bot = header.cell(1, 2)

# Remove auto empty paragraph so there's NO blank line
while title_cell_bot.paragraphs:
    p = title_cell_bot.paragraphs[0]._element
    p.getparent().remove(p)

nested = title_cell_bot.add_table(rows=3, cols=3)
nested.autofit = False
for r in nested.rows:
    for c in r.cells:
        clear_cell_borders(c)

# widths inside nested: label 2.25", ":" 0.25", value = remainder
label_w, colon_w = 2.25, 0.25
value_w = max(1.0, text_w_in - label_w - colon_w)
for i in range(3):
    set_cell_width(nested.cell(i,0), label_w)
    set_cell_width(nested.cell(i,1), colon_w)
    set_cell_width(nested.cell(i,2), value_w)

labels = ["Eredienst van zondag", "Voorganger", "Ouderling van Dienst"]
values = [long_date, voorganger, ouderling]

for i in range(3):
    lp = nested.cell(i,0).paragraphs[0]
    lp.paragraph_format.space_after = Pt(0)
    lp.paragraph_format.line_spacing = 1.0
    lrun = lp.add_run(labels[i])
    lrun.font.size = Pt(12); lrun.font.name = "Times New Roman"; lrun.bold = True

    cp = nested.cell(i,1).paragraphs[0]
    cp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    cp.paragraph_format.space_after = Pt(0)
    cp.paragraph_format.line_spacing = 1.0
    crun = cp.add_run(":")
    crun.font.size = Pt(12); crun.font.name = "Times New Roman"; crun.bold = True

    vp = nested.cell(i,2).paragraphs[0]
    vp.paragraph_format.space_after = Pt(0)
    vp.paragraph_format.line_spacing = 1.0
    vrun = vp.add_run(values[i])
    vrun.font.size = Pt(12); vrun.font.name = "Times New Roman"; vrun.bold = True

p = doc2.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.space_before = Pt(6)
r = p.add_run("")
r.font.name = "Roboto"; r.font.size = Pt(11)

# --- List all songs, one per line ---
counter = 0
for s in songs:
    if s["Boek"] == "Kosong":
        buku = ""
    else:
        buku = s["Boek"]
    
    counter = counter + 1
    p = doc2.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after  = Pt(0)
    pf.line_spacing = 1.0

    if is_empty(s["Nummer"]):
        run = p.add_run(f'{counter}e lied: {buku} "{s["Titel"]}"')
    elif is_empty(s["Versen"]):
        run = p.add_run(f'{counter}e lied: {buku} {s["Nummer"]} "{s["Titel"]}"')
    else:
        run = p.add_run(f'{counter}e lied: {buku} {s["Nummer"]}: {s["Versen"]}  "{s["Titel"]}"')
    run.font.name = "Roboto"
    run.font.size = Pt(12)
    run.bold = True

p = doc2.add_paragraph()
pf = p.paragraph_format
pf.space_before = Pt(0); pf.space_after = Pt(6); pf.line_spacing = 1.0; pf.space_before = Pt(6)
r = p.add_run("")
r.font.name = "Roboto"; r.font.size = Pt(11)
_, _, song_to_imgs = prepare_songs_and_images(os.path.join(dir_path + '/file mingguan/', EXCEL_NAME))
                                        
add_song_sheet_entry(1, song_to_imgs=song_to_imgs, max_image_width_in=6.0)
add_song_sheet_entry(2, song_to_imgs=song_to_imgs, max_image_width_in=6.0)
add_song_sheet_entry(3, song_to_imgs=song_to_imgs, max_image_width_in=6.0)
add_song_sheet_entry(4, song_to_imgs=song_to_imgs, max_image_width_in=6.0)
add_song_sheet_entry(5, song_to_imgs=song_to_imgs, max_image_width_in=6.0)
add_song_sheet_entry(6, song_to_imgs=song_to_imgs, max_image_width_in=6.0)
add_song_sheet_entry(7, song_to_imgs=song_to_imgs, max_image_width_in=6.0)





# -------------------------------
# Save
# -------------------------------
out_name = f"LiturgieB {short_date}_{REGIO}.docx"
out_path = os.path.join(dir_path + '/file mingguan/', out_name)
_set_open_zoom(doc2)
doc2.save(out_path)
print(f"Word document generated: {out_path}")




# -------------------------------
# PPT
# -------------------------------

from pptx import Presentation
from pptx.util import Inches, Pt, Cm
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
import textwrap
from lxml import etree as ET

# === Slide geometry (from your template) ===
# SLIDE_WIDTH and SLIDE_HEIGHT moved to top of file for bilingual function access
BOX_TOP = Cm(0.0)
# --- Broadcast-safe geometry ---
# The livestream switcher captures only the CENTER HALF of this slide (matching the
# yellow box in the church's template) and places it into either the left or right
# half of the 1920x1080 YouTube output (mirrored depending on the operator's setup).
# So text must stay within that center-half crop, not the full slide width, or it
# gets replaced by the camera feed on stream (this was cutting off song lyrics).
# Center-half crop is 8.467-25.4 cm (16.933 cm wide). BOX_WIDTH below is a round
# number comfortably inside that crop; BOX_LEFT is DERIVED (not hardcoded) so the
# box is always mathematically exactly centered, even if BOX_WIDTH changes later.
BOX_WIDTH = Cm(16.5)                             # round number, margin ~0.217 cm/side (min 0.1 cm required)
BOX_LEFT = Emu((SLIDE_WIDTH - BOX_WIDTH) // 2)   # exact center of the slide (= exact center of the crop)
yellow = RGBColor(255,173,3)
white = RGBColor(255, 255, 255)


# --- Config you can tweak ---
BG_HEX = "1E1947"                 # slide background
BOX_W = BOX_WIDTH                 # match broadcast-safe width (was Cm(17))
BOX_H = Cm(17)                    # 17 cm high
FONT_NAME = "Calibri"
FONT_SIZE_PT = 32
VERSE_NUM_COLOR = RGBColor(255, 173, 3)  # (255,173,3)
TEXT_COLOR = RGBColor(255, 255, 255)

# Heuristic for pagination (no font metrics in python-pptx).
# With Calibri 32pt in a 17×17 cm box, ~13 lines fits comfortably at line_spacing≈1.0.
MAX_LINES_PER_SLIDE = 10
# Rough characters per wrapped line (tune if needed; affects how many verses fit per slide):
CHARS_PER_LINE = 30

def set_background(slide, hex_rgb="1E1947"):
    """Set slide background to solid color."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(hex_rgb)

def add_textbox(slide, left, top, width, height, text, font_name, font_size=36, italics=True, bold=True, alignment="CENTER", color = RGBColor(255,255,255)):
    """Add a text box with specific formatting."""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True                  # wrap long lines
    tf.auto_size = MSO_AUTO_SIZE.NONE    # keep the box size fixed (don’t auto-resize)
    tf.vertical_anchor = MSO_ANCHOR.TOP  # start from top of the box
    p = tf.paragraphs[0]
    p.alignment = getattr(PP_ALIGN, alignment)
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italics
    run.font.color.rgb = color
    return box

def add_qr_image_to_slide(slide, qr_path=None, width=Cm(7), height=Cm(7), bottom_margin=Cm(1)):
    """Add the Tikkie QR image centered near the bottom of a slide if available."""
    if qr_path is None:
        qr_path = globals().get('_qr_path') or globals().get('QR_IMAGE_PATH')
    # Only accept a Tikkie/dankoffer QR image, never an OLE/other QR.
    if qr_path and os.path.exists(qr_path):
        _qr_basename = os.path.basename(qr_path).lower()
        if not _qr_basename.startswith(('dankoffer', 'tikkie')):
            qr_path = None
    if qr_path and os.path.exists(qr_path):
        left = (SLIDE_WIDTH - width) / 2
        top = SLIDE_HEIGHT - height - bottom_margin
        slide.shapes.add_picture(qr_path, left, top, width, height)

def set_tabs(paragraph, stops_cm):
    pPr = paragraph._p.get_or_add_pPr()
    tabLst = OxmlElement('a:tabLst')
    for stop in stops_cm:
        t = OxmlElement('a:tab')
        t.set('pos', str(Cm(stop).emu))  # tab position
        t.set('algn', 'l')               # left-aligned tab
        tabLst.append(t)
    pPr.append(tabLst)


def _to_int_or_raise(x, field):
    try:
        return int(str(x).strip())
    except Exception:
        raise ValueError(f"'{field}' moet een geheel getal zijn, gekregen: {x!r}")

def _flatten_text(node):
    """Flatten the mixed JSON 'content' into plain text."""
    if node is None:
        return ""
    if isinstance(node, str):
        return node
    if isinstance(node, list):
        return "".join(_flatten_text(x) for x in node)
    if isinstance(node, dict):
        if "text" in node and isinstance(node["text"], str):
            return node["text"]
        t = node.get("type")
        if t in ("line-break", "softbreak", "hardbreak"):
            return " "  # or "\n" if you prefer hard line breaks
        if "content" in node and isinstance(node["content"], list):
            return "".join(_flatten_text(x) for x in node["content"])
    return ""

def _collect_verses_from_chapter(chapter_content, v_from, v_to):
    """
    chapter_content: list of paragraphs, each with 'content' items.
    Collect items where type=='verse-text' and parse verseId like 'GEN.1.18'.
    Returns {verse_num: text} for the inclusive range.
    """
    verses = {v: "" for v in range(v_from, v_to + 1)}
    for paragraph in chapter_content:
        for item in paragraph.get("content", []):
            if item.get("type") == "verse-text":
                verse_id = item.get("verseId")  # e.g. 'GEN.1.18'
                try:
                    verse_num = int(str(verse_id).split(".")[-1])
                except Exception:
                    continue
                if v_from <= verse_num <= v_to:
                    verses[verse_num] += _flatten_text(item.get("content"))

    # normalize whitespace
    for v in list(verses.keys()):
        verses[v] = " ".join(verses[v].split())
    return verses

def _estimate_wrapped_lines(text: str, chars_per_line: int = CHARS_PER_LINE) -> int:
    """Heuristic: wrap by character count to estimate how many lines the verse will occupy."""
    # Replace multiple spaces/newlines with single spaces for a stable estimate
    norm = re.sub(r"\s+", " ", text.strip())
    wrapped = textwrap.wrap(norm, width=chars_per_line, break_long_words=False, break_on_hyphens=True)
    return max(1, len(wrapped))

def _new_slide_with_box(prs):
    """Create a blank slide with background and a 17×16.55 cm text box at top 2.5cm."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    # background
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(BG_HEX)
    left = (prs.slide_width - BOX_W) / 2
    top = Cm(2.0)
    height = Cm(17.05)
    box = slide.shapes.add_textbox(left, top, BOX_W, height)
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE   # vertically centered
    # margins small but breathable
    tf.margin_left = Cm(0.3)
    tf.margin_right = Cm(0.3)
    tf.margin_top = Cm(0.2)
    tf.margin_bottom = Cm(0.2)
    return slide, tf


def _set_verse_notes(slide, verse_nums, other_verses, header):
    """Put the other-language text of this slide's verses into its notes."""
    if not verse_nums or not other_verses:
        return
    lines = [header]
    for vn in verse_nums:
        txt = normalize_spaces(other_verses.get(vn, "") or "")
        if txt:
            lines.append(f"{vn} {txt}")
    if len(lines) == 1:
        return
    try:
        ntf = slide.notes_slide.notes_text_frame
        ntf.clear()
        ntf.paragraphs[0].text = "\n".join(lines)
    except Exception:
        pass


def _load_indonesian_verses(dutch_book_name, chapter_number, verse_from, verse_to):
    """Indonesian (TB/TB2) verses for a Dutch book name; {} when unavailable."""
    indo_book = dutch_to_indonesian_bible.get(dutch_book_name)
    if not indo_book:
        return {}, ""
    label = "TB2" if _norm(indo_book) in {_norm(x) for x in NT_ID_BOOKS} else "TB"
    xml_file = "Alkitab_PB_TB2.xml" if label == "TB2" else "Alkitab_TB.xml"
    xml_path = os.path.join(dir_path, "bible", xml_file)
    if not os.path.exists(xml_path):
        _fetch = globals().get('_ensure_bible_file')
        if _fetch:
            try:
                _fetch(xml_file)
            except Exception:
                pass
    try:
        verses = _get_chapter_verses_from_xml(
            xml_path, indo_book, chapter_number, verse_from, verse_to)
    except Exception:
        return {}, ""
    return verses, f"{indo_book} {chapter_number} ({label})"


def _load_dutch_verses(indo_book_name, chapter_number, verse_from, verse_to):
    """Dutch (NBV21) verses for an Indonesian book name; {} when unavailable."""
    reverse = {v: k for k, v in dutch_to_indonesian_bible.items()}
    dutch_book = reverse.get(indo_book_name)
    if not dutch_book or dutch_book not in bible_books_nl:
        return {}, ""
    abbr = bible_books_nl[dutch_book]
    json_path = os.path.join(dir_path, "bible", f"{abbr}.{chapter_number}")
    if not os.path.exists(json_path):
        _fetch = globals().get('_ensure_bible_file')
        if _fetch:
            try:
                _fetch(f"{abbr}.{chapter_number}")
            except Exception:
                pass
    if not os.path.exists(json_path) and os.path.exists(json_path + ".json"):
        json_path = json_path + ".json"
    try:
        with open(json_path, "r", encoding="utf-8") as f:
            payload = json.load(f)
        verses = _collect_verses_from_chapter(
            payload["data"]["chapter"]["content"], verse_from, verse_to)
    except Exception:
        return {}, ""
    return verses, f"{dutch_book} {chapter_number} (NBV 21)"


def add_verses_to_ppt(prs: Presentation, dutch_book_name: str, chapter_number, verse_from, verse_to=None,
                      font_name: str = FONT_NAME, font_size_pt: int = FONT_SIZE_PT):
    """
    - Maps Dutch book name -> abbreviation
    - Opens JSON file named '{ABBR}.{chapter}'
    - Gets verses in inclusive range [verse_from, verse_to]
      * If verse_to is None/""/0 -> uses single verse (verse_to = verse_from)
    - Adds one or more slides to 'prs'.
      * Each slide has a 17×17 cm box, Calibri 32, white text, left-aligned, vertically centered.
      * Pagination: we never split a verse across slides. If the next verse doesn't fit heuristically,
        we start a new slide.
      * Each verse begins with its number as superscript, size 32, bold, color (255,173,3).
      * ▶ NEW: Adds a top-right label "<Book> <Chapter> (NBV)" in yellow on every slide.
    """
    # Skip if essential fields are missing
    if not chapter_number or not str(chapter_number).strip() or not verse_from or not str(verse_from).strip():
        return
    # Normalize inputs
    chapter_number = _to_int_or_raise(chapter_number, "hoofdstuk")
    verse_from = _to_int_or_raise(verse_from, "vers_van")
    if verse_to in (None, "", 0, "0"):
        verse_to = verse_from
    else:
        verse_to = _to_int_or_raise(verse_to, "vers_tot")
    if verse_to < verse_from:
        verse_from, verse_to = verse_to, verse_from

    # Map book to abbreviation
    try:
        abbr = bible_books_nl[dutch_book_name]
    except KeyError:
        raise ValueError(f"Onbekende boeknaam: {dutch_book_name!r}")

    # Load JSON chapter
    json_path = os.path.join(dir_path, "bible", f"{abbr}.{chapter_number}")
    if not os.path.exists(json_path):
        # Try downloading from Dropbox on demand (web deployment)
        _fetch = globals().get('_ensure_bible_file')
        if _fetch:
            try:
                _fetch(f"{abbr}.{chapter_number}")
            except Exception:
                pass
    if not os.path.exists(json_path):
        # fall back to .json if your files use that extension
        if os.path.exists(json_path + ".json"):
            json_path = json_path + ".json"
        else:
            raise FileNotFoundError(f"Bestand niet gevonden: {json_path}")

    with open(json_path, "r", encoding="utf-8") as f:
        payload = json.load(f)

    try:
        chapter = payload["data"]["chapter"]
        chapter_content = chapter["content"]
    except Exception as e:
        raise ValueError(f"Onverwachte JSON-structuur in {json_path}: {e}")

    verses = _collect_verses_from_chapter(chapter_content, verse_from, verse_to)
    if not any(verses.values()):
        return prs  # nothing to add

    # Indonesian translation for the slide notes
    notes_verses, notes_header = _load_indonesian_verses(
        dutch_book_name, chapter_number, verse_from, verse_to)

    # Helper: add the yellow top-right label on a given slide
    def _add_top_right_label(slide):
        label_text = f"{dutch_book_name} {chapter_number} (NBV 21)"
        label_w = BOX_WIDTH
        label_h = Cm(2.0)
        label_left = BOX_LEFT
        label_top = Cm(0)
        box = slide.shapes.add_textbox(label_left, label_top, label_w, label_h)
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = label_text
        r.font.name = font_name
        r.font.size = Pt(24)                # small header size
        r.font.bold = True                  # matches your style
        r.font.color.rgb = VERSE_NUM_COLOR  # yellow (255,173,3)

    # Build slides with pagination by verse
    lines_used = 0
    slide, tf = _new_slide_with_box(prs)
    _add_top_right_label(slide)
    slide_verse_nums = []

    for v in range(verse_from, verse_to + 1):
        txt = verses.get(v, "")
        txt = normalize_spaces(txt)
        
        if not txt:
            continue

        # Estimate how many lines this verse will take (roughly)
        est_lines = _estimate_wrapped_lines(txt, CHARS_PER_LINE)

        # If it won't fit on current slide, start a new one
        if lines_used > 0 and (lines_used + est_lines) > MAX_LINES_PER_SLIDE:
            _set_verse_notes(slide, slide_verse_nums, notes_verses, notes_header)
            slide_verse_nums = []
            lines_used = 0
            slide, tf = _new_slide_with_box(prs)
            _add_top_right_label(slide)

        slide_verse_nums.append(v)
        # Add the verse as a paragraph (number as superscript, then text)
        p = tf.paragraphs[0] if lines_used == 0 and len(tf.paragraphs) == 1 and tf.paragraphs[0].text == "" else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT

        # verse number (superscript, bold, yellow)
        r_num = p.add_run()
        r_num.text = str(v)
        r_num.font.name = font_name
        r_num.font.size = Pt(font_size_pt)
        r_num.font.bold = True
        r_num.font.color.rgb = VERSE_NUM_COLOR
        r_num.font.superscript = True
        r_num._r.get_or_add_rPr().set("baseline", "30000") # enforce superscript

        # space and verse text (white)
        r_txt = p.add_run()
        r_txt.text = " " + txt
        r_txt.font.name = font_name
        r_txt.font.size = Pt(font_size_pt)
        r_txt.font.bold = False
        r_txt.font.color.rgb = TEXT_COLOR
        r_txt.font.superscript = False

        # Update our estimate of used lines
        lines_used += est_lines

    p = tf.add_paragraph()
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "\n-"
    r.font.name = font_name
    r.font.size = Pt(font_size_pt)
    r.font.bold = False
    r.font.color.rgb = TEXT_COLOR

    _set_verse_notes(slide, slide_verse_nums, notes_verses, notes_header)
    return prs

# --- Indonesian Bible to PPT (TB / TB2, Zefania XML, tolerant parser) ---
# Re-use your existing constants/helpers already in your file:
# BG_HEX, BOX_W, BOX_H, FONT_NAME, FONT_SIZE_PT, VERSE_NUM_COLOR, TEXT_COLOR,
# MAX_LINES_PER_SLIDE, CHARS_PER_LINE, _to_int_or_raise, _estimate_wrapped_lines, _new_slide_with_box

# 1) Book sets to choose TB (OT) vs TB2 (NT)
OT_ID_BOOKS = {
    "Kejadian","Keluaran","Imamat","Bilangan","Ulangan","Yosua","Hakim-hakim","Rut",
    "1 Samuel","2 Samuel","1 Raja-raja","2 Raja-raja","1 Tawarikh","2 Tawarikh","Ezra",
    "Nehemia","Ester","Ayub","Mazmur","Amsal","Pengkhotbah","Kidung Agung","Yesaya",
    "Yeremia","Ratapan","Yehezkiel","Daniel","Hosea","Yoel","Amos","Obaja","Yunus",
    "Mikha","Nahum","Habakuk","Zefanya","Hagai","Zakharia","Maleakhi"
}
NT_ID_BOOKS = {
    "Matius","Markus","Lukas","Yohanes","Kisah Para Rasul","Roma","1 Korintus","2 Korintus",
    "Galatia","Efesus","Filipi","Kolose","1 Tesalonika","2 Tesalonika","1 Timotius","2 Timotius",
    "Titus","Filemon","Ibrani","Yakobus","1 Petrus","2 Petrus","1 Yohanes","2 Yohanes",
    "3 Yohanes","Yudas","Wahyu"
}



# Aliases so inputs like "Act", "KPR", "Kisah" map to the exact bname used in the XML
BOOK_ALIASES_ID = {
    "kisah para rasul": "Kisah Para Rasul",
    "act": "Kisah Para Rasul",
    "acts": "Kisah Para Rasul",
    "kpr": "Kisah Para Rasul",
    # add other handy aliases if you need
}

def _norm(s: str) -> str:
    return " ".join(
        (s or "")
        .strip()
        .lower()
        .replace("’", "'").replace("‐", "-").replace("–", "-")
        .split()
    )

def _resolve_indonesian_book_name(raw_name: str, root: ET._Element) -> str:
    """
    Resolve user input to an exact @bname present in the XML.
    - Try alias map
    - Try exact (normalized) equality over all BIBLEBOOK/@bname
    Raise if not found.
    """
    want_norm = _norm(raw_name)
    # alias first
    if want_norm in BOOK_ALIASES_ID:
        target = BOOK_ALIASES_ID[want_norm]
        return target

    # exact normalized match across available bnames
    candidates = {}
    for bb in root.findall(".//BIBLEBOOK"):
        bname = bb.get("bname") or ""
        candidates[_norm(bname)] = bname

    if want_norm in candidates:
        return candidates[want_norm]

    # last resort: fail clearly (avoid substring matches that can mislead)
    raise ValueError(f"Buku tidak ditemukan di XML: {raw_name!r}. Tersedia: {sorted(set(candidates.values()))[:10]} ...")

def _get_chapter_verses_from_xml(xml_path: str, indo_book_name: str, chapter_number: int,
                                 v_from: int, v_to: int) -> dict[int, str]:
    """
    Parse Zefania XML and return {verse_num -> text} for the requested range.
    Structure:
      <XMLBIBLE>
        <BIBLEBOOK bname="Kisah Para Rasul">
          <CHAPTER cnumber="2">
            <VERS vnumber="17"> ... </VERS>
          </CHAPTER>
        </BIBLEBOOK>
      </XMLBIBLE>
    """
    if not os.path.exists(xml_path):
        raise FileNotFoundError(f"Tidak ditemukan: {xml_path}")

    parser = ET.XMLParser(recover=True)
    tree = ET.parse(xml_path, parser=parser)
    root = tree.getroot()

    # normalize
    want_book = _norm(indo_book_name)

    # Find exact book element
    book_el = None
    for bb in root.findall(".//BIBLEBOOK"):
        bname = _norm(bb.get("bname"))
        if bname == want_book:
            book_el = bb
            break
    if book_el is None:
        raise ValueError(f"Buku {indo_book_name!r} tidak ditemukan di {xml_path}")

    # Find exact chapter element (integer equality, no substrings!)
    chap_el = None
    for ch in book_el.findall("./CHAPTER"):
        try:
            if int(ch.get("cnumber")) == int(chapter_number):
                chap_el = ch
                break
        except Exception:
            continue
    if chap_el is None: 
        raise ValueError(f"Pasal {chapter_number} tidak ditemukan untuk {indo_book_name!r}")

    # Collect verses
    out = {}
    for vs in chap_el.findall("./VERS"):
        try:
            vn = int(vs.get("vnumber"))
        except Exception:
            continue
        if v_from <= vn <= v_to:
            txt = "".join(vs.itertext())
            out[vn] = " ".join((txt or "").split())

    return out

def add_verses_to_ppt_indo(
    prs,
    indo_book_name: str,
    chapter_number,
    verse_from,
    verse_to=None,
    dir_path=dir_path,
    font_name="Calibri",
    font_size_pt: int = 32,
):
    """
    Indonesian TB/TB2 (Zefania XML):
    - Picks TB for OT, TB2 for NT, from <dir_path>/bible/.
    - Adds one or more slides with centered 17×17 cm text box (LEFT align, vertical MIDDLE).
    - Calibri 32, white; verse numbers are superscript, bold, yellow (255,173,3).
    - Top-right yellow header: "<Book> <Chapter:From–To> (TB|TB2)" on every slide.
    Returns number of slides added.
    """
    # Skip if essential fields are missing
    if not chapter_number or not str(chapter_number).strip() or not verse_from or not str(verse_from).strip():
        return
    # normalize range
    chapter_number = int(chapter_number)
    verse_from = int(verse_from)
    verse_to = verse_from if verse_to in (None, "", 0, "0") else int(verse_to)
    if verse_to < verse_from:
        verse_from, verse_to = verse_to, verse_from

    # pick file & label
    bible_dir = os.path.join(dir_path, "bible")
    if not os.path.isdir(bible_dir):
        raise FileNotFoundError(f"Folder Alkitab tidak ditemukan: {bible_dir}")
    # decide OT vs NT by resolved exact bname
    # (we need the XML open to resolve; open TB first just to get bnames)
    # Simpler: use your existing sets
    label = "TB2" if _norm(indo_book_name) in {_norm(x) for x in NT_ID_BOOKS} else "TB"
    xml_file = "Alkitab_PB_TB2.xml" if label == "TB2" else "Alkitab_TB.xml"
    xml_path = os.path.join(bible_dir, xml_file)
    if not os.path.exists(xml_path):
        # Try downloading from Dropbox on demand (web deployment)
        _fetch = globals().get('_ensure_bible_file')
        if _fetch:
            try:
                _fetch(xml_file)
            except Exception:
                pass

    # read verses strictly from the requested chapter
    verses = _get_chapter_verses_from_xml(xml_path, indo_book_name, chapter_number, verse_from, verse_to)
    # Dutch translation for the slide notes
    notes_verses, notes_header = _load_dutch_verses(
        indo_book_name, chapter_number, verse_from, verse_to)
    if not verses:
        raise ValueError(f"Tidak ada ayat ditemukan untuk {indo_book_name} {chapter_number}:{verse_from}-{verse_to} di {label}")

    # Build the header "<Book> <Chapter:From–To> (TB|TB2)"
    header_text = f"{indo_book_name} {chapter_number} ({label})"

    # helper to add header on a slide (top-right)
    def _add_top_right_label(slide):
        w, h = BOX_WIDTH, Cm(2.0)
        left = BOX_LEFT
        top = Cm(0)
        box = slide.shapes.add_textbox(left, top, w, h)
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = header_text
        r.font.name = font_name
        r.font.size = Pt(24)
        r.font.bold = True
        r.font.color.rgb = RGBColor(255, 173, 3)

    # build slides (reuse your _new_slide_with_box / _estimate_wrapped_lines constants)
    slides_added = 0
    lines_used = 0
    slide, tf = _new_slide_with_box(prs)
    _add_top_right_label(slide)
    slides_added += 1
    slide_verse_nums = []

    for vn in range(verse_from, verse_to + 1):
        txt = verses.get(vn, "")
        txt = normalize_spaces(txt)
        if not txt:
            continue

        est_lines = _estimate_wrapped_lines(txt, CHARS_PER_LINE)
        if lines_used > 0 and (lines_used + est_lines) > MAX_LINES_PER_SLIDE:
            _set_verse_notes(slide, slide_verse_nums, notes_verses, notes_header)
            slide_verse_nums = []
            lines_used = 0
            slide, tf = _new_slide_with_box(prs)
            _add_top_right_label(slide)
            slides_added += 1
        slide_verse_nums.append(vn)

        # paragraph
        p = tf.paragraphs[0] if (lines_used == 0 and len(tf.paragraphs) == 1 and tf.paragraphs[0].text == "") else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT

        # superscript "chapter:verse" to remove any ambiguity like 17:18
        r_num = p.add_run()
        r_num.text = f"{vn}"
        r_num.font.name = font_name
        r_num.font.size = Pt(font_size_pt)
        r_num.font.bold = True
        r_num.font.color.rgb = RGBColor(255, 173, 3)
        r_num.font.superscript = True
        r_num._r.get_or_add_rPr().set("baseline", "30000")

        r_txt = p.add_run()
        r_txt.text = " " + txt
        r_txt.font.name = font_name
        r_txt.font.size = Pt(font_size_pt)
        r_txt.font.bold = False
        r_txt.font.color.rgb = RGBColor(255, 255, 255)
        lines_used += est_lines

    
    p = tf.add_paragraph()
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "\n-"
    r.font.name = font_name
    r.font.size = Pt(font_size_pt)
    r.font.bold = False
    r.font.color.rgb = RGBColor(255, 255, 255)

    _set_verse_notes(slide, slide_verse_nums, notes_verses, notes_header)
    return slides_added

NBSP = "\u00a0"

# A name is a courtesy title followed by 1-4 name tokens (words or initials),
# e.g. "zr. Wenny Kavadjaja", "ds. J. Linandi", "br. V.K. Wenno".
_NAME_TITLE = r"(?:(?i:ds|dr|drs|br|zr|mw|mr|ir|prof|pdt|sdr|sdri|bpk|ibu|dhr|hr))\."
_NAME_TOKEN = r"(?:[A-Z][a-z\u00e0-\u00f6\u00f8-\u00ff'\u2019\-]+|[A-Z]\.(?:[A-Z]\.)*)"
NAME_PATTERN = re.compile(
    r"\b" + _NAME_TITLE + r"[ \u00a0]*" + _NAME_TOKEN + r"(?:[ \u00a0]+" + _NAME_TOKEN + r"){0,3}"
)


def _collapse_spaces(text):
    """Collapse whitespace to single spaces while preserving non-breaking spaces."""
    return re.sub(r"[^\S\u00a0]+", " ", (text or "")).strip()


def protect_names(text):
    """Join names with non-breaking spaces so they never wrap across two lines."""
    return NAME_PATTERN.sub(lambda m: re.sub(r"[ \u00a0]+", NBSP, m.group(0)), text or "")


def split_name_segments(text):
    """Split text into [(segment, is_name), ...] so names can be rendered bold."""
    text = text or ""
    segments, pos = [], 0
    for m in NAME_PATTERN.finditer(text):
        if m.start() > pos:
            segments.append((text[pos:m.start()], False))
        segments.append((m.group(0), True))
        pos = m.end()
    if pos < len(text):
        segments.append((text[pos:], False))
    return segments or [(text, False)]


def add_sermon_doc_to_ppt(
    prs,
    sermon_text,   # now receives text, not a file path
    font_name="Calibri",
    font_size_pt=32,
    box_width=Cm(17),
    box_height=Cm(17),
    box_left=Cm(2),
    box_top=Cm(0),
    bg_hex="1E1947",
    max_lines_per_slide=None,
    chars_per_line=None,
    notes_text=None,
    header_text=None,
    header_notes_text=None,
    header_font_size_pt=32,
    header_height=None,
    content_top=None,
    content_height=None,
    content_anchor=MSO_ANCHOR.MIDDLE,
    content_alignment=PP_ALIGN.LEFT,
    blocks=None,  # Optional: list of blocks with type 'text' or 'image'
    notes_blocks=None,  # Optional: list of notes blocks with type 'text' or 'image' for 1:1 correspondence
):
    """
    - Preserve Word paragraphing (no auto-merging).
    - Add ONE blank line between paragraphs when multiple fit on the same slide.
    - Prefer one paragraph per slide; if it doesn't fit with current content but fits alone,
      start a NEW slide and place it intact (no splitting).
    - ONLY when a paragraph itself is too long for a slide, split it into CHUNKS of sentences
      that fit. Each chunk is rendered as ONE PPT paragraph (wrapping handled by PowerPoint).
    - Optional header_text is shown at the top of every generated slide.
    - 17×17 cm textbox (defaults), left-aligned, vertical middle, Calibri 32, white.
    """

    # Heuristics (fallbacks if not provided elsewhere)
    try:
        ML = max_lines_per_slide or MAX_LINES_PER_SLIDE
    except NameError:
        ML = max_lines_per_slide or 13

    try:
        CPL = chars_per_line or CHARS_PER_LINE
    except NameError:
        CPL = chars_per_line or 30

    # --- Geometry-derived caps so text can never overflow the textbox ---
    PT_PER_CM = 28.3465
    EMU_PER_CM = 360000.0

    box_w_cm = float(box_width) / EMU_PER_CM
    box_h_cm = float(box_height) / EMU_PER_CM
    usable_w_cm = max(1.0, box_w_cm - 0.6)          # minus left/right text margins

    body_line_cm = (font_size_pt * 1.20) / PT_PER_CM
    body_char_cm = (font_size_pt * 0.50) / PT_PER_CM
    CPL = min(CPL, max(10, int(usable_w_cm / body_char_cm)))

    if header_text:
        if header_height is not None:
            header_height = header_height
        else:
            head_line_cm = (header_font_size_pt * 1.20) / PT_PER_CM
            head_char_cm = (header_font_size_pt * 0.52) / PT_PER_CM
            head_cpl = max(8, int(usable_w_cm / head_char_cm))
            head_lines = max(1, len(textwrap.wrap(" ".join(header_text.split()), width=head_cpl)))
            header_height = Cm(min(box_h_cm * 0.45, head_lines * head_line_cm + 0.6))
    else:
        header_height = Cm(0)

    content_top = content_top if content_top is not None else box_top + header_height
    content_height = content_height if content_height is not None else box_height - header_height
    content_h_cm = float(content_height) / EMU_PER_CM
    ML = min(ML, max(1, int((content_h_cm - 0.4) / body_line_cm)))

    def _flush_notes(target_slide, notes_list):
        if not (notes_text or header_notes_text) or not (notes_list or header_notes_text):
            return
        try:
            ntf = target_slide.notes_slide.notes_text_frame
            ntf.clear()
            all_notes = ([header_notes_text] if header_notes_text else []) + list(notes_list)
            for i, note in enumerate(all_notes):
                if i < len(ntf.paragraphs):
                    p = ntf.paragraphs[i]
                else:
                    p = ntf.add_paragraph()
                p.text = note
        except Exception:
            pass
    
    def _add_note_to_slide(target_slide, note, is_first_slide=False):
        """Add a single note to a slide immediately."""
        if not note:
            return
        try:
            ntf = target_slide.notes_slide.notes_text_frame
            # Only add header on first slide
            if header_notes_text and is_first_slide:
                if ntf.paragraphs[0].text == "":
                    ntf.paragraphs[0].text = header_notes_text
                elif header_notes_text not in ntf.paragraphs[0].text:
                    # Insert header at the beginning
                    for i in range(len(ntf.paragraphs)-1, -1, -1):
                        if i + 1 < len(ntf.paragraphs):
                            ntf.paragraphs[i+1].text = ntf.paragraphs[i].text
                    ntf.paragraphs[0].text = header_notes_text
            # Find first empty paragraph or add new one
            p = None
            for para in ntf.paragraphs:
                if para.text == "":
                    p = para
                    break
            if p is None:
                p = ntf.add_paragraph()
            p.text = note
        except Exception:
            pass

    def _new_slide_and_textframe(add_header=False):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string(bg_hex)

        if header_text and add_header:
            hbox = slide.shapes.add_textbox(box_left, box_top, box_width, header_height)
            htf = hbox.text_frame
            htf.clear()
            htf.word_wrap = True
            htf.auto_size = MSO_AUTO_SIZE.NONE
            htf.vertical_anchor = MSO_ANCHOR.MIDDLE
            hp = htf.paragraphs[0]
            hp.alignment = PP_ALIGN.CENTER
            hr = hp.add_run()
            hr.text = header_text
            hr.font.name = font_name
            hr.font.size = Pt(header_font_size_pt)
            hr.font.bold = True
            hr.font.color.rgb = RGBColor(255, 255, 255)

        box = slide.shapes.add_textbox(box_left, content_top, box_width, content_height)
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = content_anchor
        tf.margin_left = tf.margin_right = Cm(0.3)
        tf.margin_top = tf.margin_bottom = Cm(0.2)
        return slide, tf

    def _wrap_lines(s: str) -> list[str]:
        norm = _collapse_spaces(s)
        # NBSP-joined names must be measured as one unbreakable word, like PowerPoint does
        lines = textwrap.wrap(norm.replace(NBSP, "~"), width=CPL,
                              break_long_words=False, break_on_hyphens=True)
        return lines or [""]

    def _estimate_lines(s: str) -> int:
        return max(1, len(_wrap_lines(s)))

    ABBREVIATIONS = {
        "ds", "br", "zr", "dr", "ir", "mr", "mw", "prof", "bijv", "enz", "ca",
        "incl", "excl", "evt", "blz", "nr", "no", "vs", "jl", "bv", "resp",
        "bpk", "ibu", "sdr", "sdri", "dll", "dsb", "pkl", "rp", "hal", "yth",
    }

    def _ends_with_abbreviation(part: str) -> bool:
        if not part.endswith('.'):
            return False
        last = part.split()[-1] if part.split() else ""
        if re.fullmatch(r'(?:[A-Z]\.)+', last):      # initials, e.g. V.K.
            return True
        return last.rstrip('.').lower() in ABBREVIATIONS

    def _sentences(s: str) -> list[str]:
        """
        Split into sentences; keep punctuation. Handles ., ?, ! (optionally followed by closing
        quote/bracket). Abbreviations and initials (ds., br., zr., V.K.) do not end a sentence.
        """
        text = _collapse_spaces(s)
        if not text:
            return []
        parts = [p.strip() for p in re.findall(r'.+?(?:[.?!][\'")\]]?(?=\s|$)|$)', text) if p.strip()]
        merged: list[str] = []
        for part in parts:
            if merged and _ends_with_abbreviation(merged[-1]):
                merged[-1] = merged[-1] + " " + part
            else:
                merged.append(part)
        return merged

    def _add_blank_line(tf):
        p = tf.add_paragraph()
        p.alignment = content_alignment
        r = p.add_run(); r.text = ""
        r.font.name = font_name
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = RGBColor(255, 255, 255)

    def _add_one_paragraph(tf, text):
        """Render a paragraph/chunk as ONE PPT paragraph; let word_wrap handle visual lines."""
        if len(tf.paragraphs) == 1 and tf.paragraphs[0].text == "":
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = content_alignment
        for segment, is_name in split_name_segments(_collapse_spaces(text)):
            if not segment:
                continue
            r = p.add_run()
            r.text = segment
            r.font.name = font_name
            r.font.size = Pt(font_size_pt)
            r.font.bold = True if is_name else None
            r.font.color.rgb = RGBColor(255, 255, 255)

    # --- Convert sermon_text into paragraphs; preserve as-is ---
    # If blocks are provided (with images), use them instead of simple text
    if blocks:
        # Use blocks for processing (includes images)
        pass
    else:
        paragraphs = [protect_names(p.strip()) for p in sermon_text.split("\n") if p.strip()]
        if not paragraphs:
            return 0

    # Build notes from notes_blocks if provided, otherwise use notes_text
    if notes_blocks:
        notes_paragraphs = []
        for b in notes_blocks:
            # Handle both dictionary blocks and string lists
            if isinstance(b, dict):
                if b['type'] == 'image':
                    notes_paragraphs.append('[IMAGE]')
                else:
                    notes_paragraphs.append(b['text'].strip())
            else:
                # It's a string, use it directly
                notes_paragraphs.append(str(b).strip())
    else:
        # Fallback to text splitting for non-block content
        notes_paragraphs = [p.strip() for p in (notes_text or "").split("\n") if p.strip()]

    # STEP 1: Normalize blocks by removing empty/meaningless text blocks before processing
    # This handles extra empty rows/spacing and dots that cause count mismatches
    def is_meaningful_text(text):
        """Check if text contains meaningful content (not just spaces/dots)."""
        if not text or not text.strip():
            return False
        # Remove common spacing characters
        cleaned = text.strip().replace('.', '').replace('-', '').replace('_', '').replace('…', '').replace(' ', '')
        return len(cleaned) > 0
    
    if blocks and notes_blocks:
        try:
            # Filter out meaningless text blocks (both sides)
            slide_text_blocks = [b for b in blocks if isinstance(b, dict) and b.get('type') == 'text' and is_meaningful_text(b.get('text', ''))]
            notes_text_blocks = [b for b in notes_blocks if isinstance(b, dict) and b.get('type') == 'text' and is_meaningful_text(b.get('text', ''))]
            
            slide_text_count = len(slide_text_blocks)
            notes_text_count = len(notes_text_blocks)
            
            print(f"DEBUG: Meaningful paragraph counts - Translation: {slide_text_count}, Original: {notes_text_count}")
            
            if slide_text_count != notes_text_count:
                # Paragraph count mismatch even after removing meaningless blocks
                print(f"DEBUG: Paragraph count mismatch persists after filtering.")
                # Continue with block-based notes (will pad/truncate as needed)
            else:
                print(f"DEBUG: Paragraph counts match after normalizing spacing/dots.")
        except Exception as e:
            print(f"ERROR in paragraph count check: {e}")
    
    # Ensure notes_paragraphs has the same length as blocks (only if using block-based notes)
    if notes_blocks and len(notes_paragraphs) != len(blocks):
        if len(notes_paragraphs) < len(blocks):
            notes_paragraphs.extend([''] * (len(blocks) - len(notes_paragraphs)))
        else:
            notes_paragraphs = notes_paragraphs[:len(blocks)]

    slides_added = 0
    slide, tf = _new_slide_and_textframe(add_header=True)
    slides_added += 1
    used_lines = 0
    current_notes = []
    block_idx = 0
    note_idx = 0

    # Process blocks if provided, otherwise process paragraphs
    items_to_process = blocks if blocks else [{'type': 'text', 'text': p} for p in paragraphs]

    for item_idx, item in enumerate(items_to_process):
        # Handle both dictionary blocks and string items
        if isinstance(item, str):
            # It's a plain string, treat as text
            para = item.strip()
            if not para:
                note_idx += 1  # keep notes aligned with slide blocks
                continue
            
            # Get corresponding note from notes_paragraphs based on note index
            notes_para = notes_paragraphs[note_idx] if note_idx < len(notes_paragraphs) else ""
            note_idx += 1
            
            para_lines = _estimate_lines(para)
            spacer_cost = 1 if used_lines > 0 else 0  # blank line between paragraphs on same slide
            
            if used_lines + spacer_cost + para_lines <= ML:
                # 1) Fits on current slide → pack it
                if spacer_cost:
                    _add_blank_line(tf)
                    used_lines += 1
                _add_one_paragraph(tf, para)
                current_notes.append(notes_para)
                used_lines += para_lines
                continue
            
            if para_lines <= ML:
                # 2) Doesn't fit with current content, but fits alone → new slide, no splitting
                _flush_notes(slide, current_notes)
                current_notes = []
                slide, tf = _new_slide_and_textframe()
                slides_added += 1
                used_lines = 0
                _add_one_paragraph(tf, para)
                current_notes.append(notes_para)
                used_lines += para_lines
                continue
            continue
        
        if item['type'] == 'image':
            # Always put images on their own slides
            # Get corresponding note (should be [IMAGE] marker)
            note_for_image = notes_paragraphs[note_idx] if note_idx < len(notes_paragraphs) else "[IMAGE]"
            note_idx += 1
            
            # Flush any existing content to current slide first
            if used_lines > 0:
                _flush_notes(slide, current_notes)
                current_notes = []
            
            # Create new slide for image with proper structure
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            fill = slide.background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor.from_string(bg_hex)
            slides_added += 1
            used_lines = 0
            
            # Ensure the slide has proper structure by accessing notes
            try:
                _ = slide.notes_slide
            except Exception:
                pass
            
            # Add image with 16.5cm width, height adjusted automatically
            for img_bytes in item.get('images', []):
                try:
                    import tempfile, uuid
                    import io
                    # Determine image extension
                    if img_bytes[:2] == b'\xff\xd8':
                        ext = 'jpg'
                    elif img_bytes[:4] == b'\x89PNG':
                        ext = 'png'
                    else:
                        ext = 'png'
                    tmp_path = f"/tmp/ppt_img_{uuid.uuid4().hex}.{ext}"
                    with open(tmp_path, 'wb') as f:
                        f.write(img_bytes)
                    
                    # Calculate dimensions for centering
                    from PIL import Image as PILImage
                    img_width = Cm(16.5)
                    # Get image dimensions to calculate height
                    with PILImage.open(tmp_path) as pil_img:
                        w_px, h_px = pil_img.size
                        if h_px == 0:
                            h_px = 1
                        aspect_ratio = w_px / h_px
                        img_height = img_width / aspect_ratio
                    
                    # Calculate centered position using the same approach as existing code
                    # Use img_width and img_height directly (they're Cm objects)
                    # Center horizontally: (SLIDE_WIDTH - img_width) / 2
                    centered_left = (SLIDE_WIDTH - img_width) / 2
                    # Center vertically: (SLIDE_HEIGHT - img_height) / 2
                    centered_top = (SLIDE_HEIGHT - img_height) / 2
                    
                    # Ensure centered position is non-negative
                    centered_left = max(0, centered_left)
                    centered_top = max(0, centered_top)
                    
                    # Add image centered on slide using Cm objects directly
                    pic = slide.shapes.add_picture(tmp_path, left=centered_left, top=centered_top, width=img_width)
                    # Clean up temp file
                    import os
                    try:
                        os.remove(tmp_path)
                    except:
                        pass
                    break  # Only add first image per block
                except Exception as e:
                    print(f"Error adding image: {e}")
            
            # Add the image note to the image slide notes
            try:
                ntf = slide.notes_slide.notes_text_frame
                ntf.clear()
                ntf.paragraphs[0].text = note_for_image
            except Exception:
                pass
            
            # Reset for next slide with textframe
            slide, tf = _new_slide_and_textframe()
            used_lines = 0
            continue

        # Handle text blocks
        para = item.get('text', '').strip()
        if not para:
            note_idx += 1  # keep notes aligned with slide blocks
            continue

        # Get corresponding note from notes_paragraphs based on note index
        notes_para = notes_paragraphs[note_idx] if note_idx < len(notes_paragraphs) else ""
        note_idx += 1

        para_lines = _estimate_lines(para)
        spacer_cost = 1 if used_lines > 0 else 0  # blank line between paragraphs on same slide

        if used_lines + spacer_cost + para_lines <= ML:
            # 1) Fits on current slide → pack it
            if spacer_cost:
                _add_blank_line(tf)
                used_lines += 1
            _add_one_paragraph(tf, para)
            current_notes.append(notes_para)
            used_lines += para_lines
            continue

        if para_lines <= ML:
            # 2) Doesn't fit with current content, but fits alone → new slide, no splitting
            _flush_notes(slide, current_notes)
            current_notes = []
            slide, tf = _new_slide_and_textframe()
            slides_added += 1
            used_lines = 0
            _add_one_paragraph(tf, para)
            current_notes.append(notes_para)
            used_lines += para_lines
            continue

        # 3) Paragraph itself is longer than a slide → split into sentence CHUNKS that fit
        sents = _sentences(para)
        original_sents = _sentences(notes_para)
        orig_idx = 0
        orig_total = max(len(original_sents), 1)
        idx = 0
        while idx < len(sents):
            # if there is already content, move to a fresh slide
            if used_lines > 0:
                _flush_notes(slide, current_notes)
                current_notes = []
                slide, tf = _new_slide_and_textframe()
                slides_added += 1
                used_lines = 0

            # Build a chunk by adding sentences until adding the next would exceed ML
            chunk_text = ""
            chunk_lines = 0
            made_progress = False

            while idx < len(sents):
                candidate = (chunk_text + " " + sents[idx]).strip() if chunk_text else sents[idx]
                cand_lines = _estimate_lines(candidate)

                # If chunk already has content and adding this sentence would overflow, stop chunk here
                if chunk_text and cand_lines > ML:
                    break

                # If one single sentence itself exceeds ML: place it alone on this slide (no splitting)
                if not chunk_text and _estimate_lines(sents[idx]) > ML:
                    chunk_text = sents[idx]
                    chunk_lines = _estimate_lines(chunk_text)
                    idx += 1
                    made_progress = True
                    break

                # Otherwise accept this sentence into the chunk
                chunk_text = candidate
                chunk_lines = cand_lines
                idx += 1
                made_progress = True

            # Determine which part of the original paragraph corresponds to this translated chunk.
            if original_sents:
                orig_end = int((idx / len(sents)) * orig_total)
                if orig_end == orig_idx and orig_end < orig_total:
                    orig_end = min(orig_idx + 1, orig_total)
                orig_chunk = " ".join(original_sents[orig_idx:orig_end])
                orig_idx = min(orig_end, orig_total)
            else:
                orig_chunk = ""

            # Render this chunk as ONE PPT paragraph
            _add_one_paragraph(tf, chunk_text)
            current_notes.append(orig_chunk)
            used_lines = chunk_lines

            # If more sentences remain, go to a fresh slide
            if idx < len(sents):
                _flush_notes(slide, current_notes)
                current_notes = []
                slide, tf = _new_slide_and_textframe()
                slides_added += 1
                used_lines = 0

            # Safety: if we didn't consume anything (shouldn't happen), break to avoid loops
            if not made_progress:
                break

    _flush_notes(slide, current_notes)
    return slides_added


def add_mededelingen_divider_slide(prs, nl_title, id_title=None):
    """Full-screen centered section divider: Dutch (bold) + blank + Indonesian (italic), 40 pt."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string("1E1947")

    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, SLIDE_HEIGHT)
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Dutch (first row)
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = (nl_title or "").upper()
    r1.font.name = "Calibri"
    r1.font.size = Pt(40)
    r1.font.color.rgb = RGBColor(255, 255, 255)
    r1.font.bold = True

    # spacing row
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ""
    r2.font.name = "Calibri"
    r2.font.size = Pt(40)

    # Indonesian (third row, italic)
    if id_title:
        p3 = tf.add_paragraph()
        p3.alignment = PP_ALIGN.CENTER
        r3 = p3.add_run()
        r3.text = (id_title or "").upper()
        r3.font.name = "Calibri"
        r3.font.size = Pt(40)
        r3.font.bold = True
        r3.font.italic = True
        r3.font.color.rgb = RGBColor(255, 255, 255)

    # notes: keep the selected translation visible
    if id_title:
        try:
            ntf = slide.notes_slide.notes_text_frame
            ntf.clear()
            ntf.paragraphs[0].text = (id_title or "").upper()
        except Exception:
            pass
    return slide


def get_mededelingen_language(json_path, default='id'):
    """Return the presentation language ('nl' or 'id') chosen for the mededelingen."""
    if not os.path.exists(json_path):
        return default
    try:
        with open(json_path, 'r', encoding='utf-8') as f:
            language = json.load(f).get('language', default)
    except Exception:
        return default
    return language if language in ('nl', 'id') else default


def add_mededelingen_section(prs, json_path, section_type=None):
    """
    Read mededelingen.json and add one or all bilingual mededelingen sections.
    Non-welkom sections get an uppercase centered divider slide, then one or more
    content slides per announcement. The first line of each announcement becomes
    the bold title at the top of its slide(s).
    Slide body uses the selected language; notes contain the other language.
    """
    if not os.path.exists(json_path):
        return 0
    try:
        with open(json_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except Exception:
        return 0

    language = data.get('language', 'nl')
    if language not in ('nl', 'id'):
        language = 'nl'
    other = 'id' if language == 'nl' else 'nl'

    sections = data.get('sections', [])
    if not sections:
        return 0

    def _split_title_body(text):
        lines = [ln.strip() for ln in (text or "").split("\n")]
        lines = [ln for ln in lines if ln]
        if not lines:
            return "", ""
        return lines[0], "\n".join(lines[1:])

    slides_added = 0
    for section in sections:
        if section_type and section.get('type') != section_type:
            continue
        title = section.get('title', {})
        section_title = title.get(language, '')
        section_title_other = title.get(other, '')
        if not section_title:
            continue

        items = [it for it in section.get('items', []) if it.get(language, '').strip()]
        if not items:
            continue

        is_welkom = section.get('type') == 'welkom'
        if not is_welkom:
            nl_title = title.get('nl', '') or section_title
            id_title = title.get('id', '') or section_title_other
            add_mededelingen_divider_slide(prs, nl_title, id_title)
            slides_added += 1

        for item in items:
            slide_text = item.get(language, '')
            notes_text = item.get(other, '')
            if is_welkom:
                header_text = section_title
                header_notes_text = section_title_other
                body_text = slide_text
                body_notes = notes_text
            else:
                header_text, body_text = _split_title_body(slide_text)
                header_notes_text, body_notes = _split_title_body(notes_text)
                if not body_text:
                    body_text, header_text = header_text, None
                    body_notes, header_notes_text = header_notes_text, None
            if not body_text:
                continue
            added = add_sermon_doc_to_ppt(
                prs, body_text,
                font_name="Calibri", font_size_pt=30,
                box_width=BOX_WIDTH, box_height=Cm(19),
                box_left=BOX_LEFT, box_top=Cm(0),
                bg_hex="1E1947", max_lines_per_slide=16,
                notes_text=body_notes,
                header_text=header_text,
                header_notes_text=header_notes_text,
                header_font_size_pt=32,
                header_height=Cm(3),
                content_top=Cm(3.02),
                content_height=Cm(16),
                content_anchor=MSO_ANCHOR.TOP,
                content_alignment=PP_ALIGN.CENTER,
            )
            slides_added += added

            img_paths = item.get('images') or ([item.get('image')] if item.get('image') else [])
            if img_paths:
                small_y = Cm(14)
                for img_path in img_paths:
                    if not img_path or not os.path.exists(img_path):
                        continue
                    try:
                        with Image.open(img_path) as im:
                            w_px, h_px = im.size
                        h_px = h_px or 1
                        ratio = w_px / h_px
                        if ratio > 1.5:
                            # Wide image / banner -> own slide
                            banner = prs.slides.add_slide(prs.slide_layouts[6])
                            set_background(banner)
                            max_w = SLIDE_WIDTH - Cm(2)
                            max_h = SLIDE_HEIGHT - Cm(2)
                            if ratio > (max_w / max_h):
                                bwidth = int(max_w)
                                bheight = int(max_w / ratio)
                            else:
                                bheight = int(max_h)
                                bwidth = int(max_h * ratio)
                            bleft = int((SLIDE_WIDTH - bwidth) / 2)
                            btop = int((SLIDE_HEIGHT - bheight) / 2)
                            banner.shapes.add_picture(img_path, bleft, btop, bwidth, bheight)
                            slides_added += 1
                        else:
                            # Small image below text on the last slide
                            last_slide = prs.slides[len(prs.slides) - 1]
                            pic_width = Cm(4)
                            pic_height = int(pic_width / ratio)
                            pleft = int((SLIDE_WIDTH - pic_width) / 2)
                            ptop = small_y
                            last_slide.shapes.add_picture(img_path, pleft, ptop, pic_width, pic_height)
                            small_y += pic_height + Cm(0.3)
                    except Exception as e:
                        print(f'[Liturgi] Could not add image {img_path}: {e}')

    return slides_added


# === MAIN ===
prs = Presentation()
prs.slide_width = SLIDE_WIDTH
prs.slide_height = SLIDE_HEIGHT


# --- INTRO ---


# --- Slide 1 ---
slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide1)

# Full-bleed intro image (phone-off notice, bilingual); animated GIF preferred
intro_path = ''
for _cand in ('AVG_animated.gif', 'intro_slide.png'):
    _p = os.path.join(dir_path, _cand)
    if os.path.exists(_p):
        intro_path = _p
        break
if intro_path:
    slide1.shapes.add_picture(intro_path, 0, 0, width=SLIDE_WIDTH, height=SLIDE_HEIGHT)
else:
    add_textbox(
        slide1,
        BOX_LEFT, BOX_TOP, BOX_WIDTH, Cm(8),
        "Gaarne uw mobiele telefoon gedurende de eredienst uitzetten of op “stil” zetten. Dank u.",
        "Calibri", 36, italics=False
    )
    phone_path = os.path.join(dir_path,"telephone.gif")
    if os.path.exists(logo_path):
        slide1.shapes.add_picture(phone_path, Cm(15), Cm(7.5), width=Cm(4.5), height=Cm(4.5))
    add_textbox(
        slide1,
        BOX_LEFT, Cm(12), BOX_WIDTH, Cm(4.5),
        "Mohon hand-phone anda dimatikan selama kebaktian berlangsung. Terima kasih.",
        "Garamond", italics=True
    )

# --- Service info (used for slide 2) ---
dienst_json = os.path.join(dir_path, 'dienst.json')
is_ole_week = False
dienst_opmerking = ''
if os.path.exists(dienst_json):
    try:
        with open(dienst_json, 'r', encoding='utf-8') as f:
            _dienst = json.load(f) or {}
            is_ole_week = _dienst.get('is_ole', False)
            dienst_opmerking = str(_dienst.get('opmerking', '') or '').strip()
    except Exception:
        pass

# Service detail for slide 2, e.g. "Eerstelingen zondag": Excel field
# wins, otherwise the takenrooster opmerking dienst type (the part
# before "OLE", as used in the welkomstwoord).
dienst_detail = dienst_detail_excel
if not dienst_detail and dienst_opmerking:
    dienst_detail = dienst_opmerking.split('OLE')[0].strip().rstrip(',').strip()

# --- Slide 2 ---
slide2 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide2)
# OLE weeks: the title itself becomes "GKIN Online Eredienst"
# (smaller font so it stays on one line); OLE is not repeated
# in the subtitle.
if is_ole_week:
    add_textbox(
        slide2,
        BOX_LEFT, BOX_TOP, BOX_WIDTH, Cm(2), "GKIN Online Eredienst", "Calibri", 40, False
    )
else:
    add_textbox(
        slide2,
        BOX_LEFT, BOX_TOP, BOX_WIDTH, Cm(2), "GKIN Eredienst", "Calibri", 54, False
    )

subtitle_lines = []
if dienst_detail:
    subtitle_lines.append(dienst_detail)
subtitle_lines.append(long_date)

subtitle_top = 1.8
for _line in subtitle_lines:
    add_textbox(
        slide2,
        BOX_LEFT, Cm(subtitle_top), BOX_WIDTH, Cm(1.2),
        _line, "Calibri", 32, False
    )
    subtitle_top += 1.2

# add pictures
line_path = os.path.join(dir_path,"garis.png")
if os.path.exists(line_path):
    slide2.shapes.add_picture(line_path, BOX_LEFT, Cm(4.5), BOX_WIDTH, Cm(0.5))

logo2_path = os.path.join(dir_path,"logo2.png")
if os.path.exists(logo2_path):
    slide2.shapes.add_picture(logo2_path, Cm(23), Cm(16), Cm(2.47), Cm(2.47))

# add table — fit box exactly to the slide bottom, then scale font if needed
people_top = Cm(5.1)
people_height = SLIDE_HEIGHT - people_top
box = slide2.shapes.add_textbox(BOX_LEFT, people_top, BOX_WIDTH, people_height)
tf = box.text_frame
tf.word_wrap = True
tf.clear()
tf.vertical_anchor = MSO_ANCHOR.TOP

lines = [
    f"Voorganger\t:\t{voorganger}",
    f"Ouderling v. dienst\t:\t{ouderling}",
    f"Eerste Ontvangst\t:\t{eersteO} ",
]

leden = re.split(r'[;,]\s*', muzikanten)
for i, lid in enumerate(leden):
    if i == 0:
        lines.append(f"Muzikanten\t:\t{lid}")
    else:
        lines.append(f"\t\t{lid.strip()}")    

leden = re.split(r'[;,]\s*', voorzangers)
for i, lid in enumerate(leden):
    if i == 0:
        lines.append(f"Voorzangers\t:\t{lid}")
    else:
        lines.append(f"\t\t{lid.strip()}")

leden = re.split(r'[;,]\s*', beamer)
for i, lid in enumerate(leden):
    if i == 0:
        lines.append(f"Beamer\t:\t{lid}")
    else:
        lines.append(f"\t\t{lid.strip()}")

leden = re.split(r'[;,]\s*', geluid)
for i, lid in enumerate(leden):
    if i == 0:
        lines.append(f"Geluid\t:\t{lid}")
    else:
        lines.append(f"\t\t{lid.strip()}")

leden = re.split(r'[;,]\s*', knd)
for i, lid in enumerate(leden):
    if i == 0:
        lines.append(f"KND\t:\t{lid}")
    else:
        lines.append(f"\t\t{lid.strip()}")

leden = re.split(r'[;,]\s*', tieners)
if is_empty(leden[0]) == False:
    for i, lid in enumerate(leden):
        if i == 0:
            lines.append(f"Tieners\t:\t{lid}")
        else:
            lines.append(f"\t\t{lid.strip()}")

counter = 0

# Auto-shrink font so all names fit in the slide without overflowing.
# 1 pt ≈ 1/72 in; reserve ~15 % for line spacing/wrapping.
people_height_pt = (people_height / 914400.0) * 72
lines_count = max(1, len(lines))
font_pt = min(18, max(11, int(people_height_pt * 0.85 / lines_count)))

for line in lines:
    if counter == 0:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    counter = counter + 1
    set_tabs(p, [6.5, 7.0])
    p.text = line
    p.font.size = Pt(font_pt)
    p.font.name = "Calibri"
    p.font.color.rgb = white


# --- MEDEDELINGEN ---
mededelingen_json = os.path.join(dir_path, 'mededelingen.json')
mededelingen_present = os.path.exists(mededelingen_json)
meded_lang = get_mededelingen_language(mededelingen_json, default='id')
meded_lang_other = 'id' if meded_lang == 'nl' else 'nl'

COLLECTE_TEXTS = {
    'nl': {
        'opbrengst_titel': "Collecte Opbrengst\nGKIN Amstelveen",
        'zondag': "Zondag {d}",
        'rows': [
            "1. Contant",
            "2. Collectebonnen",
            "3. Overboeking via de bank",
            "4. TIKKIE",
        ],
        'totaal': "Totaal collecte",
        'aanwezig': "Aantal aanwezigen {tot} personen: {vw} volwassenen, {ki} kinderen.",
        'bijbelstudie': "Opbrengst Gemeente Bijbelstudie ...",
        'ole': "Opbrengst OLE {d}",
        'collecte_titel': "Collecte",
        'uitleg': (
            "U kunt uw gave voor het werk van de kerk in deze dienst op 3 manieren geven:\n"
            "1.  In de collectezak die in de kerk rondgaat.\n"
            "2.\tDoor een overboeking naar de rekening van GKIN Amstelveen,\n"
            "IBAN: {iban}, \n"
            "met de vermelding \u201cCollecte {datum}\u201d\n"
        ),
        'qr': "3.\tMet de QR-code of de betaallink:",
    },
    'id': {
        'opbrengst_titel': "Persembahan\nGKIN Amstelveen",
        'zondag': "Minggu {d}",
        'rows': [
            "1. Uang kontan",
            "2. Bon persembahan",
            "3. Transfer melalui bank",
            "4. TIKKIE",
        ],
        'totaal': "Total Persembahan",
        'aanwezig': "Jumlah jemaat yang hadir {tot} orang: {vw} dewasa, {ki} anak-anak.",
        'bijbelstudie': "Penerimaan Gemeente Bijbelstudie ...",
        'ole': "Penerimaan OLE {d}",
        'collecte_titel': "Persembahan",
        'uitleg': (
            "Persembahan untuk pelayanan gereja dapat anda berikan dalam ibadah ini lewat 3 cara:\n"
            "1.  Memasukkan dalam kantong persembahan yang ada di gereja.\n"
            "2.\tMelakukan transfer ke rekening GKIN Amstelveen,\n"
            "IBAN: {iban}, \n"
            "Dengan mencantumkan tulisan \u201cCollecte {datum}\u201d\n"
        ),
        'qr': "3.\tMenggunakan QR-code atau tautan pembayaran:",
    },
}
CT = COLLECTE_TEXTS[meded_lang]
CT_OTHER = COLLECTE_TEXTS[meded_lang_other]

# Use Indonesian or Dutch long dates in slides based on the chosen mededelingen language
if meded_lang == 'id':
    long_date = format_date_long_id(dienst_date)
    long_datenw = format_date_long_id(next_week)
else:
    long_date = format_date_long_nl(dienst_date)
    long_datenw = format_date_long_nl(next_week)

# --- Collecte opbrengst amounts (from the Outlook opbrengst e-mails, via app.py) ---
opbrengst_json = os.path.join(dir_path, 'opbrengst.json')
OPBRENGST = {}
if os.path.exists(opbrengst_json):
    try:
        with open(opbrengst_json, 'r', encoding='utf-8') as f:
            OPBRENGST = json.load(f) or {}
    except Exception as _e:
        print(f'[Liturgi] Could not read opbrengst.json: {_e}')

PLACEHOLDER = "..."


def parse_nl_amount(raw):
    """Parse '1.234,56' / '181,35' / '120' into a float, or None when unusable."""
    s = str(raw or '').strip().rstrip('-').rstrip(',')
    if not s:
        return None
    if re.search(r',\d{1,2}$', s):
        s = s.replace('.', '')
    s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


def format_nl_amount(value):
    return f'{value:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def opbrengst_amount(key):
    value = parse_nl_amount(OPBRENGST.get(key, ''))
    return format_nl_amount(value) if value is not None else PLACEHOLDER


def opbrengst_total():
    values = [parse_nl_amount(OPBRENGST.get(k, '')) for k in
              ('collecte_contant', 'collecte_bonnen', 'collecte_bank', 'collecte_tikkie')]
    values = [v for v in values if v is not None]
    return format_nl_amount(sum(values)) if values else PLACEHOLDER


def opbrengst_extra_amount(pattern):
    """Amount of an extra collecte line (e.g. bijbelstudie) matching the pattern."""
    for item in OPBRENGST.get('extra_items') or []:
        if re.search(pattern, item.get('desc', ''), re.IGNORECASE):
            value = parse_nl_amount(item.get('amount', ''))
            if value is not None:
                return format_nl_amount(value)
    return PLACEHOLDER


def opbrengst_bezoekers(template):
    vw = str(OPBRENGST.get('bezoekers_volwassenen', '') or '').strip()
    ki = str(OPBRENGST.get('bezoekers_kinderen', '') or '').strip()
    try:
        tot = str(int(vw) + int(ki))
    except ValueError:
        tot = PLACEHOLDER
    return template.format(tot=tot, vw=vw or PLACEHOLDER, ki=ki or PLACEHOLDER)


def set_slide_notes(target_slide, text):
    """Put the other-language version of a slide in its speaker notes."""
    if not text:
        return
    try:
        ntf = target_slide.notes_slide.notes_text_frame
        ntf.clear()
        for i, line in enumerate(str(text).split("\n")):
            para = ntf.paragraphs[i] if i < len(ntf.paragraphs) else ntf.add_paragraph()
            para.text = line
    except Exception:
        pass


if mededelingen_present:
    add_mededelingen_section(prs, mededelingen_json, 'welkom')
else:
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "MEDEDELINGEN\n"
    r.font.name = "Calibri"
    r.font.size = Pt(48)
    r.font.color.rgb = white
    r.font.bold = True

    p = tf.add_paragraph()
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "PEMBERITAHUAN"
    r.font.name = "Calibri"
    r.font.size = Pt(48)
    r.font.color.rgb = white
    r.font.italic = True
    r.font.bold = True

    # --- woord van welkom ---

    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Selamat pagi saudara-saudari, Atas nama dewan Majelis regio Amstelveen, saya mengucapkan selamat datang kepada saudara-saudari sekalian dalam kebaktian ini, khususnya bagi mereka yang baru pertama kali hadir."
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white

    p = tf.add_paragraph()
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"Hari ini, Minggu {long_date}, ibadah akan dipimpin oleh {voorganger}."
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white

    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Majelis yang bertugas dalam ibadah adalah "
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r = p.add_run()
    r.text = f"{ouderling}."
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r.font.italic = True
    r = p.add_run()
    r.text = " Jika anda memiliki pertanyaan, dapat menghubungi beliau."
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white

    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"Hari Minggu, yang akan datang, {long_datenw}, ibadah akan dipimpin oleh ... Kebaktian akan dimulai pada pukul 10.30.\n"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white

    p = tf.add_paragraph()
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"Pada hari minggu {long_datenw} yang akan datang, Online Landelijke Eredienst (OLE) akan dipimpin oleh …. dan dimulai pukul …"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white


# --- dankoffer vorige week ---

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# All mededelingen-style headers: top 0, height 3cm; content starts at 3.02
HEADER_TOP = Cm(0)
HEADER_HEIGHT = Cm(3)
CONTENT_TOP = Cm(3.02)
CONTENT_HEIGHT = Cm(16)

box = slide.shapes.add_textbox(BOX_LEFT, HEADER_TOP, BOX_WIDTH, HEADER_HEIGHT)
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = CT['opbrengst_titel']
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.bold = True

set_slide_notes(slide, CT_OTHER['opbrengst_titel'])

dark_blue = RGBColor(22, 25, 90)

lastweek = dienst_date + timedelta(days = -7)
long_datepw = format_date_long_id(lastweek) if meded_lang == 'id' else format_date_long_nl(lastweek)

bijbelstudie_amount = opbrengst_extra_amount(r'bijbelstudie')

content = [
    {'text': CT['zondag'].format(d=long_datepw), 'merge': True, 'bold': True},
    {'text': CT['rows'][0], 'amount': opbrengst_amount('collecte_contant')},
    {'text': CT['rows'][1], 'amount': opbrengst_amount('collecte_bonnen')},
    {'text': CT['rows'][2], 'amount': opbrengst_amount('collecte_bank')},
    {'text': CT['rows'][3], 'amount': opbrengst_amount('collecte_tikkie')},
    {'text': CT['totaal'], 'amount': opbrengst_total(), 'bold': True},
    {'text': opbrengst_bezoekers(CT['aanwezig']), 'merge': True, 'size': 16},
]
# Only show the bijbelstudie line when an amount was reported
if bijbelstudie_amount != PLACEHOLDER:
    content.append({'text': CT['bijbelstudie'], 'amount': bijbelstudie_amount})
content.append({'text': CT['ole'].format(d=long_datepw),
                'amount': opbrengst_amount('collecte_ole')})

table = slide.shapes.add_table(len(content), 3, BOX_LEFT, HEADER_TOP + HEADER_HEIGHT, BOX_WIDTH, Cm(10)).table
table.columns[0].width = Inches(4.6)
table.columns[1].width = Inches(0.7)
table.columns[2].width = Inches(1.0)

for i, row_data in enumerate(content):
    font_size = Pt(row_data.get('size', 20))
    if row_data.get('merge'):
        # Full-width row (service date, bezoekers)
        cell = table.cell(i, 0)
        cell.merge(table.cell(i, 2))
        cell.text = row_data['text']
        p = cell.text_frame.paragraphs[0]
        p.font.name = "Calibri"
        p.font.bold = row_data.get('bold', False)
        p.font.size = font_size
        p.font.color.rgb = white
        cell.fill.background()
        continue
    for j, text in enumerate([row_data['text'], "€", row_data['amount']]):
        cell = table.cell(i, j)
        cell.text = text
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = white
        p.font.name = "Calibri"
        p.font.bold = row_data.get('bold', False)
        p.font.size = font_size
        cell.fill.background()
        p.alignment = PP_ALIGN.RIGHT if j in (1, 2) else PP_ALIGN.LEFT


# --- dankoffer deze week ---

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, HEADER_TOP, BOX_WIDTH, HEADER_HEIGHT)
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = CT['collecte_titel']
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.bold = True

box = slide.shapes.add_textbox(BOX_LEFT, CONTENT_TOP, BOX_WIDTH, CONTENT_HEIGHT)
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = CT['uitleg'].format(iban=IBAN, datum=short_date)
r.font.name = "Calibri"
r.font.size = Pt(30)
r.font.color.rgb = white

set_slide_notes(
    slide,
    CT_OTHER['collecte_titel'] + "\n\n" + CT_OTHER['uitleg'].format(iban=IBAN, datum=short_date),
)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, CONTENT_TOP, BOX_WIDTH, CONTENT_HEIGHT)
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.TOP

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = CT['qr']
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white

set_slide_notes(slide, CT_OTHER['qr'])

add_qr_image_to_slide(slide)


if mededelingen_present:
    add_mededelingen_section(prs, mededelingen_json, 'regionale')
    add_mededelingen_section(prs, mededelingen_json, 'landelijke')

if not mededelingen_present:
    # --- Regional ---
    
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "PEMBERITAHUAN\nREGIONAL"
    r.font.name = "Calibri"
    r.font.size = Pt(48)
    r.font.color.rgb = white
    r.font.bold = True
    
    # --- Overleden ---
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(2))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Berita Duka"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r.font.bold = True
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(3), BOX_WIDTH, Cm(16))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = """Telah meninggal dunia pada usia ... tahun, pada hari ..., ...: ..., dari regio Amstelveen, [isi hubungan keluarga disini].\n
    Majelis dan Jemaat GKIN mengucapkan turut berduka cita yang sedalam-dalamnya. Kiranya Tuhan senantiasa menguatkan dan menghibur keluarga yang ditinggalkan.
    """
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    
    # --- Geboorte ---
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(2))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Berita Kelahiran"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r.font.bold = True
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(3), BOX_WIDTH, Cm(16))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = """Pada hari ..., ... telah lahir di ..., ..., putra dari ... dan ..., cucu dari..., dari GKIN regio Amstelveen.\n
    Jemaat dan majelis gereja mengucapkan selamat kepada keluarga ..., kiranya Tuhan memberkati.
    """
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    
    # --- Overige ---
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(2))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Titel"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r.font.bold = True
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(3), BOX_WIDTH, Cm(16))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = """[Content... Lorem ipsum...]
    """
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    
    # --- Landelijk ---
    
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "PEMBERITAHUAN\nLANDELIJK"
    r.font.name = "Calibri"
    r.font.size = Pt(48)
    r.font.color.rgb = white
    r.font.bold = True
    
    
    # --- Overleden ---
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(2))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Berita Duka"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r.font.bold = True
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(3), BOX_WIDTH, Cm(16))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = """Telah meninggal dunia pada usia ... tahun, pada hari ..., ...: ..., dari regio ..., [isi hubungan keluarga disini].\n
    Majelis dan Jemaat GKIN mengucapkan turut berduka cita yang sedalam-dalamnya. Kiranya Tuhan senantiasa menguatkan dan menghibur keluarga yang ditinggalkan.
    """
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    
    # --- Geboorte ---
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(2))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Berita Kelahiran"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r.font.bold = True
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(3), BOX_WIDTH, Cm(16))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = """Pada hari ..., ... telah lahir di ..., ..., putra dari ... dan ..., cucu dari..., dari GKIN regio ....\n
    Jemaat dan majelis gereja mengucapkan selamat kepada keluarga ..., kiranya Tuhan memberkati.
    """
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    
    # --- Overige ---
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(2))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Titel"
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    r.font.bold = True
    
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(3), BOX_WIDTH, Cm(16))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = """[Content... Lorem ipsum...]
    """
    r.font.name = "Calibri"
    r.font.size = Pt(32)
    r.font.color.rgb = white
    
# --- DIENST ---

def addBox(slide, text = "Text", left=Cm(0), top=Cm(0), width=Cm(0), height=Cm(0), color = RGBColor(255,255,255), Size = Pt(24), alignment = "CENTER", italic = False, bold = False, underline=False):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.clear()
    tf.word_wrap =True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Size
    p.font.color.rgb = color
    p.font.italic = italic
    p.font.bold = bold
    p.font.underline = underline
    p.alignment = getattr(PP_ALIGN, alignment)
    p.font.name = "Calibri"

VERSE_OR_REFRRAIN_PREFIX = re.compile(
    r"""^\s*(                     # start, optional spaces
         (?:\d+\.)               # 1. 2. 3. ...
        |(?:[Rr]eff(?:rain)?[:.])# Reff:, Reff., reff:, reff., Reffrain:, reffrain.
       )\s*(.*)$                 # optional spaces then the rest of the line
    """,
    re.VERBOSE,
)

def split_prefix_to_own_line(line: str) -> str:
    """
    If a line starts with 'N.' or a refrain marker (Reff:, Reff., reff:, reff., Reffrain:, reffrain.),
    return 'prefix\\nrest'. Otherwise return the original line.
    """
    m = VERSE_OR_REFRRAIN_PREFIX.match(line)
    if not m:
        return line
    prefix, rest = m.group(1), m.group(2)
    # Even if rest is empty, keep the newline to put lyrics (if any) on the next line.
    return f"{prefix}\n{rest}" if rest is not None else f"{prefix}\n"


def add_song_slides(songNumber = 1, presentation = prs, staan = False):
    if not (1 <= songNumber <= len(songs)):
        raise ValueError(f"Song number {songNumber} out of range (have {len(songs)}).")
    s = songs[songNumber - 1]

    #Add slide for title
    slideT = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slideT)

    # Use the stored original state from when songs were loaded
    original_boek_was_kosong = s.get("original_boek_was_kosong", False)

    if s["Boek"] == "OPW":
        s["Boek"] = "Opwekking"

    if s["Boek"] == "Kosong":
        _m = re.search(r"\((.*?)\)", s["Titel"])
        if _m:
            s["Boek"] = _m.group(1)
            s["Titel"] = re.sub(r"\(.*?\)", "", s["Titel"]).strip()
        else:
            s["Boek"] = ""

        
    # Title positioning: dankoffer song (6) title moved up to leave room for 7cm QR at bottom
    title_top = Cm(2) if songNumber == 6 else Cm(4)
    info_top = Cm(3.7) if songNumber == 6 else Cm(7)

    if (staan):
        addBox(slideT, "(gemeente gaat staan)", BOX_LEFT, Cm(3), BOX_WIDTH, Cm(2), RGBColor(255,173,3), italic=True, Size=Pt(24))

    if songNumber == 1:
        addBox(slideT, "INTOCHTSLIED", BOX_LEFT, title_top, BOX_WIDTH, Cm(2), bold=True, underline=True, Size=Pt(40))
    elif songNumber == 7:
        addBox(slideT, "SLOTLIED", BOX_LEFT, title_top, BOX_WIDTH, Cm(2), bold=True, underline=True, Size=Pt(40))
    else:
        addBox(slideT, "SAMENZANG", BOX_LEFT, title_top, BOX_WIDTH, Cm(2), bold=True, Size=Pt(40))

    # When original Boek was "Kosong" AND Nummer is blank, extract song title (before dash) instead of singer name
    if original_boek_was_kosong and is_empty(s["Nummer"]):
        # Split title by dash and take first part (song title only)
        title_parts = s["Titel"].split("-")
        song_title = title_parts[0].strip() if title_parts else s["Titel"].strip()
        # Show singer name on one line, blank line, then song title with quotes
        addBox(slideT, f'{s["Boek"]}\n\n "{song_title}"', BOX_LEFT, info_top, BOX_WIDTH, Cm(5), Size = Pt(40))
    else:
        if is_empty(s["Nummer"]):
            addBox(slideT, f'{s["Boek"]}\n\n "{s["Titel"]}"', BOX_LEFT, info_top, BOX_WIDTH, Cm(5), Size = Pt(40))
        else:
            if is_empty(s["Versen"]):
                addBox(slideT, f'{s["Boek"]} {s["Nummer"]}\n\n "{s["Titel"]}"', BOX_LEFT, info_top, BOX_WIDTH, Cm(5), Size = Pt(40))
            else:
                addBox(slideT, f'{s["Boek"]} {s["Nummer"]}: {s["Versen"]}\n\n  "{s["Titel"]}"', BOX_LEFT, info_top, BOX_WIDTH, Cm(5), Size = Pt(40))

    # Show Tikkie QR on the title slide of the dankoffer song (song 6)
    if songNumber == 6:
        add_qr_image_to_slide(slideT)

    # Max estimated wrapped lines that comfortably fit the song lyric box
    # (Cm(13.5) tall, Pt(32) font) — reuses the same tuning as the Bible-verse box.
    # Dankoffer song gets a shorter box because of the QR image, so chunk into fewer lines.
    MAX_LINES_SONG = 7 if songNumber == 6 else MAX_LINES_PER_SLIDE  # 10

    for si, song_text in enumerate(s["cells"]):
        blocks = [b.strip() for b in re.split(r"\r?\n\s*\r?\n", song_text.strip()) if b.strip()]

        for bi, block in enumerate(blocks):
            lines = block.splitlines()

            # --- NEW: split this block's lines into chunks that each fit the slide ---
            # (Previously the whole block always went on ONE slide, so a long verse
            #  would overflow past the bottom of the slide.)
            chunks = []
            current_chunk = []
            current_est = 0
            for line in lines:
                est = _estimate_wrapped_lines(line, CHARS_PER_LINE) if line.strip() else 1
                if current_chunk and (current_est + est) > MAX_LINES_SONG:
                    chunks.append(current_chunk)
                    current_chunk = []
                    current_est = 0
                current_chunk.append(line)
                current_est += est
            if current_chunk:
                chunks.append(current_chunk)
            if not chunks:
                chunks = [[]]

            for ci, chunk_lines in enumerate(chunks):
                slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
                set_background(slide)

                # When original Boek was "Kosong" AND Nummer is blank, extract song title (before dash) instead of singer name
                if original_boek_was_kosong and is_empty(s["Nummer"]):
                    # Split title by dash and take first part (song title only)
                    title_parts = s["Titel"].split("-")
                    song_title = title_parts[0].strip() if title_parts else s["Titel"].strip()
                    tt1 = song_title
                else:
                    if is_empty(s["Nummer"]):
                        tt1 = f'{s["Boek"]}'
                    else:
                        tt1 = f'{s["Boek"]} {s["Nummer"]}'

                # Orange song number label
                label_box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(2))
                ltf = label_box.text_frame
                ltf.clear()
                ltf.word_wrap = True
                ltf.auto_size = MSO_AUTO_SIZE.NONE
                ltf.vertical_anchor = MSO_ANCHOR.MIDDLE
                lp = ltf.paragraphs[0]
                lp.alignment = PP_ALIGN.RIGHT
                lr = lp.add_run()
                lr.text = tt1
                lr.font.name = "Calibri"
                lr.font.size = Pt(24)
                lr.font.bold = True
                lr.font.color.rgb = RGBColor(255, 173, 3)

                # Reduce lyric box height for dankoffer song to make room for 7cm QR at bottom
                if songNumber == 6:
                    lyric_box_top = Cm(2)
                    lyric_box_height = Cm(8.5)
                else:
                    lyric_box_top = Cm(2)
                    lyric_box_height = Cm(17.05)
                box = slide.shapes.add_textbox(BOX_LEFT, lyric_box_top, BOX_WIDTH, lyric_box_height)
                tf = box.text_frame
                tf.clear()
                tf.word_wrap = True
                tf.auto_size = MSO_AUTO_SIZE.NONE
                tf.vertical_anchor = MSO_ANCHOR.TOP

                is_last_chunk_of_block = (ci == len(chunks) - 1)
                for li, line in enumerate(chunk_lines):
                    # NEW: normalize line so verse/refrain prefixes go on their own line
                    line_out = split_prefix_to_own_line(line)

                    p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                    p.alignment = PP_ALIGN.CENTER
                    r = p.add_run()

                    # keep your asterisk rule on the very last line of the last chunk of the last block
                    if (bi == len(blocks) - 1 and is_last_chunk_of_block
                            and li == len(chunk_lines) - 1 and si == len(s["cells"]) - 1):
                        r.text = line_out + "\n\n*"
                    else:
                        r.text = line_out

                    r.font.name = "Calibri"
                    r.font.size = Pt(32)
                    r.font.color.rgb = white

                if songNumber == 6:
                    add_qr_image_to_slide(slide)


# --- Intochtslied ---
add_song_slides(1, prs, True)

slide2 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide2)

# --- Votum ---
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(1), BOX_WIDTH, Cm(2))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "(staande)"
r.font.name = "Calibri"
r.font.size = Pt(27)
r.font.color.rgb = yellow
r.font.italic = True

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "STIL GEBED\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True

p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "DOA HENING"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

slide2 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide2)

box = add_textbox(slide2, BOX_LEFT, Cm(2), BOX_WIDTH, Cm(1), "(staande)", "Calibri", 27, bold=False, alignment="CENTER", color=yellow)

box = slide2.shapes.add_textbox(BOX_LEFT, Cm(5), BOX_WIDTH, Cm(7))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "VOTUM EN GROET\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True

p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "VOTUM DAN SALAM"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "("
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.italic = True

r = p.add_run()
r.text = "V: Voorganger"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r.font.italic = True

r = p.add_run()
r.text = ", G: Gemeente)"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.italic = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "V: Onze hulp is in de Naam van de Heer,\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r = p.add_run()
r.text = "(Pertolongan kita adalah dalam nama Tuhan)\n\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r.font.italic = True
r = p.add_run()
r.text = "G: die hemel en aarde gemaakt heeft,\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "(yang menjadikan langit dan bumi)"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "V: die trouw houdt tot in eeuwigheid,\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r = p.add_run()
r.text = "(yang setia dan tetap setia sampai kekal selamanya)\n\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r.font.italic = True
r = p.add_run()
r.text = "G: en niet laat varen het werk van Zijn handen,\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "(dan yang tidak meninggalkan perbuatan tanganNya)"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "V: Genade zij u en vrede van God, onze Vader, en van de Heer Jezus Christus, in de gemeenschap van de Heilige Geest.\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r = p.add_run()
r.text = "(Kasih karunia dan damai sejahtera dari Allah Bapa kita dan dari Tuhan kita Yesus Kristus, dalam persekutuan Roh Kudus menyertai saudara sekalian)\n\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r.font.italic = True
r = p.add_run()
r.text = "G: Amen"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.bold = True

# --- Aanvangstekst ---
boek = _get(table2, 0, ["Boek", "boek"])
hs   = _get(table2, 0, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 0, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 0, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 0, ["Boek 2", "boek 2"])
hs2   = _get(table2, 0, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 0, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 0, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])
boek_id = dutch_to_indonesian_bible.get(boek, boek)
boek_id2 = dutch_to_indonesian_bible.get(boek2, boek2)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.TOP
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "(zittende)\n"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r.font.italic = True

p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "\nAANVANGSTEKST\n\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "AYAT PEMBUKA\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

text = _ref_text_pair(boek, boek_id, hs, vfrom, vto, boek2, boek_id2, hs2, vfrom2, vto2)

p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = f"\n{text}"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white


add_verses_to_ppt(prs, boek, hs, vfrom, vto)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

if is_empty(boek2) == False:
    add_verses_to_ppt(prs, boek2, hs2, vfrom2, vto2)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)

add_verses_to_ppt_indo(prs, boek_id, hs, vfrom, vto)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

if is_empty(boek2) == False:
    add_verses_to_ppt_indo(prs, boek_id2, hs2, vfrom2, vto2)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)


# --- 2e lied ---
add_song_slides(2, prs, False)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)


# --- Gebed van Toenadering ---

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()

if is_empty(tieners):
    r.text = "De kinderen gaan naar de kindernevendienst\n\n Er is geen tienerdienst"
else:
    r.text = "De kinderen gaan naar de kindernevendienst\n\n Tieners gaan naar de tienerdienst"

r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "GEBED VAN TOENADERING"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "\n\nDOA MENGHADAP TUHAN"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- 3e lied ---

add_song_slides(3, prs, False)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- GENADEVERKONDIGING ---
boek = _get(table2, 1, ["Boek", "boek"])
hs   = _get(table2, 1, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 1, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 1, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 1, ["Boek 2", "boek 2"])
hs2   = _get(table2, 1, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 1, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 1, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])
boek_id = dutch_to_indonesian_bible.get(boek, boek)
boek_id2 = dutch_to_indonesian_bible.get(boek2, boek2)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "GENADEVERKONDIGING\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "\nBERITA ANUGERAH\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

text = _ref_text_pair(boek, boek_id, hs, vfrom, vto, boek2, boek_id2, hs2, vfrom2, vto2)

p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = f"\n{text}"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white

add_verses_to_ppt(prs, boek, hs, vfrom, vto)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

if is_empty(boek2) == False:
    add_verses_to_ppt(prs, boek2, hs2, vfrom2, vto2)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)

add_verses_to_ppt_indo(prs, boek_id, hs, vfrom, vto)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

if is_empty(boek2) == False:
    add_verses_to_ppt_indo(prs, boek_id2, hs2, vfrom2, vto2)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)

# --- Levensvernieuwing ---
boek = _get(table2, 2, ["Boek", "boek"])
hs   = _get(table2, 2, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 2, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 2, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 2, ["Boek 2", "boek 2"])
hs2   = _get(table2, 2, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 2, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 2, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])
boek_id = dutch_to_indonesian_bible.get(boek, boek)
boek_id2 = dutch_to_indonesian_bible.get(boek2, boek2)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "GODS WOORD VOOR LEVENSVERNIEUWING\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True

r = p.add_run()
r.text = "\nPETUNJUK HIDUP BARU\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

text = _ref_text_pair(boek, boek_id, hs, vfrom, vto, boek2, boek_id2, hs2, vfrom2, vto2)

p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = f"\n{text}"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white

add_verses_to_ppt(prs, boek, hs, vfrom, vto)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

if is_empty(boek2) == False:
    add_verses_to_ppt(prs, boek2, hs2, vfrom2, vto2)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)

add_verses_to_ppt_indo(prs, boek_id, hs, vfrom, vto)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

if is_empty(boek2) == False:
    add_verses_to_ppt_indo(prs, boek_id2, hs2, vfrom2, vto2)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)

# --- 4e Lied ---
add_song_slides(4, prs, False)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- Schriftlezing ---
boek = _get(table2, 3, ["Boek", "boek"])
hs   = _get(table2, 3, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 3, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 3, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
boek2 = _get(table2, 3, ["Boek 2", "boek 2"])
hs2   = _get(table2, 3, ["H.s. 2", "H.s 2", "HS 2", "H.S. 2", "H.S 2"])
vfrom2 = _get(table2, 3, ["Vers van 2", "Vers Van 2", "vers van 2", "Van 2"])
vto2   = _get(table2, 3, ["Vers tot 2", "Vers Tot 2", "vers tot 2", "Tot 2"])
boek_id = dutch_to_indonesian_bible.get(boek, boek)
boek_id2 = dutch_to_indonesian_bible.get(boek2, boek2)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "GEBED OM VERLICHTING MET DE HEILIGE GEEST\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "\nDOA MOHON BIMBINGAN ROH KUDUS"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.italic = True
r.font.bold = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "SCHRIFTLEZING\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "\nPEMBACAAN ALKITAB\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.italic = True
r.font.bold = True

textP = _ref_text_pair(boek, boek_id, hs, vfrom, vto, boek2, boek_id2, hs2, vfrom2, vto2)

r = p.add_run()
r.text = textP
r.font.name = "Calibri"
r.font.size = Pt(36)
r.font.color.rgb = white

add_verses_to_ppt(prs, boek, hs, vfrom, vto)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

if is_empty(boek2) == False:
    add_verses_to_ppt(prs, boek2, hs2, vfrom2, vto2)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)

add_verses_to_ppt_indo(prs, boek_id, hs, vfrom, vto)

if is_empty(boek2) == False:
    add_verses_to_ppt_indo(prs, boek_id2, hs2, vfrom2, vto2)
    
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "V: Gelukkig zij die luisteren naar het Woord van God en ernaar leven.\n"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = yellow
r = p.add_run()
r.text = f"G. zingt: '{HMH} (3x)' uit KJ 473b"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.italic = True


def _preek_paragraph_language(text):
    """'I' Indonesian, 'N' Dutch, '?' undecided (stopword heuristic)."""
    import re as _re
    words = _re.findall(r'\w+', (text or '').lower())
    nl_hints = {'de','het','een','en','van','voor','dat','die','in','te','met','op',
                'zijn','als','door','over','naar','maar','om','uit','nog','dan','zal',
                'kan','tot','wij','u','je','dit','deze','zullen','hebben','heeft','was',
                'waren','ben','jij'}
    id_hints = {'yang','dan','untuk','dengan','dari','pada','ini','itu','di','ke','akan',
                'atau','juga','oleh','kita','kami','anda','saya','mereka','telah','sudah',
                'sedang','dapat','bisa','adalah','sebagai','dalam','bagi','ada','tidak',
                'bahwa','menjadi','saja','hanya','karena','sudahlah'}
    nl = sum(1 for w in words if w in nl_hints)
    idd = sum(1 for w in words if w in id_hints)
    if idd > nl:
        return 'I'
    if nl > idd:
        return 'N'
    return '?'


def _alternating_preek_pairs(preek_doc):
    """Detect a bilingual preek without columns: paragraphs alternate
    original / translation. Returns [(original, translation), ...]
    or None when the document does not look like that format, so a
    plain single-language preek keeps the old logic."""
    paras = [p.text.strip() for p in preek_doc.paragraphs if p.text.strip()]
    if len(paras) < 6:
        return None
    pairs = [(paras[i], paras[i + 1]) for i in range(0, len(paras) - 1, 2)]
    if len(paras) % 2:
        pairs.append((paras[-1], ''))
    decisive = 0
    alternating = 0
    directions = {}
    for left, right in pairs:
        ll, lr = _preek_paragraph_language(left), _preek_paragraph_language(right)
        if ll != '?' and lr != '?':
            decisive += 1
            if ll != lr:
                alternating += 1
                directions[(ll, lr)] = directions.get((ll, lr), 0) + 1
    if decisive < 3 or alternating < 0.8 * decisive:
        return None
    if directions and max(directions.values()) < 0.8 * alternating:
        return None
    return pairs


# --- Preek ---

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(1), BOX_WIDTH, Cm(3))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "PREEK / KOTBAH"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = yellow

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "Thema / Tema:\n\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = f'{titelPred}\n\n{textP}'
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
r.font.italic = True



path_sermon = os.path.join(dir_path + '/file mingguan/', PREEK_NAME)

if os.path.exists(path_sermon):
    preek_doc = Document(path_sermon)

    # Decide where the sermon text lives.
    # - Bilingual Preek (2-column table): use the right column (translation).
    # - Single-column table or plain body text: use the existing paragraph logic.
    first_table = preek_doc.tables[0] if preek_doc.tables else None
    is_bilingual_table = first_table is not None and len(first_table.columns) >= 2

    if is_bilingual_table:
        # Extract blocks (text and images) from both columns using enhanced row-based approach for alignment
        from app import _extract_preek_blocks, _extract_images_from_run
        from docx.oxml.ns import qn
        import io
        
        # Process row by row to ensure 1:1 correspondence between original and translation
        # Process both columns together for each row to maintain alignment
        slide_blocks = []
        notes_blocks = []
        
        def extract_cell_blocks(cell):
            """Extract text and image blocks from a single cell."""
            blocks = []
            for p in cell.paragraphs:
                current_text = ''
                current_bold = any(r.bold for r in p.runs) if p.runs else False
                current_italic = any(r.italic for r in p.runs) if p.runs else False
                any_images = False
                for run in p.runs:
                    images = _extract_images_from_run(run, preek_doc)
                    if images:
                        if current_text:
                            blocks.append({'type': 'text', 'text': current_text, 'bold': current_bold, 'italic': current_italic})
                            current_text = ''
                        blocks.append({'type': 'image', 'images': images})
                        any_images = True
                    else:
                        if run.text:
                            current_text += run.text
                if current_text.strip():
                    blocks.append({'type': 'text', 'text': current_text, 'bold': current_bold, 'italic': current_italic})
            return blocks
        
        def align_block_lists(left_blocks, right_blocks):
            """Align two block lists whose paragraph counts differ.

            Some dominees supply one big table row per language instead
            of one row per paragraph, and a paragraph on one side may
            be merged into its neighbour on the other side, shifting
            every later note. Numbered headings ("1. ...", "2. ...")
            present on both sides anchor the alignment; within each
            section the longer side merges its shortest adjacent pair
            until counts match. Equal counts return unchanged.
            """
            import re as _re
            if len(left_blocks) == len(right_blocks):
                return left_blocks, right_blocks

            def heading_key(b):
                if b.get('type') != 'text':
                    return None
                m = _re.match(r'^\s*(\d+)[.)]\s', b.get('text', ''))
                return m.group(1) if m else None

            def segments(blocks):
                segs, current = [], []
                for b in blocks:
                    if heading_key(b) is not None and current:
                        segs.append(current)
                        current = []
                    current.append(b)
                if current:
                    segs.append(current)
                return segs

            def merge_shortest(blocks):
                best_i, best_len = 0, None
                for i in range(len(blocks) - 1):
                    total = len(blocks[i].get('text', '')) + len(blocks[i + 1].get('text', ''))
                    if best_len is None or total < best_len:
                        best_i, best_len = i, total
                a, b = blocks[best_i], blocks[best_i + 1]
                merged = {
                    'type': 'text',
                    'text': (a.get('text', '').rstrip() + ' ' + b.get('text', '').lstrip()).strip(),
                    'bold': a.get('bold', False),
                    'italic': a.get('italic', False),
                }
                return blocks[:best_i] + [merged] + blocks[best_i + 2:]

            def equalize(a, b):
                a, b = list(a), list(b)
                while len(a) > len(b) and len(a) > 1:
                    a = merge_shortest(a)
                while len(b) > len(a) and len(b) > 1:
                    b = merge_shortest(b)
                while len(a) < len(b):
                    a.append({'type': 'text', 'text': '', 'bold': False, 'italic': False})
                while len(b) < len(a):
                    b.append({'type': 'text', 'text': '', 'bold': False, 'italic': False})
                return a, b

            left_segs, right_segs = segments(left_blocks), segments(right_blocks)
            left_keys = [heading_key(s[0]) for s in left_segs]
            right_keys = [heading_key(s[0]) for s in right_segs]
            if len(left_segs) == len(right_segs) and left_keys == right_keys and any(left_keys):
                out_left, out_right = [], []
                for ls, rs in zip(left_segs, right_segs):
                    ls, rs = equalize(ls, rs)
                    out_left.extend(ls)
                    out_right.extend(rs)
                return out_left, out_right
            return equalize(left_blocks, right_blocks)

        # First, collect all row data to analyze structure
        row_data = []
        for row in first_table.rows:
            right_blocks = extract_cell_blocks(row.cells[1])  # Translation for slides
            left_blocks = extract_cell_blocks(row.cells[0])    # Original for notes
            if len(first_table.rows) == 1:
                # Dominee-supplied version: one row, whole sermon per
                # cell, paragraph counts may differ (merged paragraphs).
                left_blocks, right_blocks = align_block_lists(left_blocks, right_blocks)
            # Keep the two columns 1:1 per row. A whitespace-only or
            # missing paragraph on one side must not shift every later
            # note onto the wrong slide (hit 3 Jan 2027 preek).
            while len(right_blocks) < len(left_blocks):
                right_blocks.append({'type': 'text', 'text': '', 'bold': False, 'italic': False})
            while len(left_blocks) < len(right_blocks):
                left_blocks.append({'type': 'text', 'text': '', 'bold': False, 'italic': False})
            row_data.append({'right': right_blocks, 'left': left_blocks})
        
        # Process rows with intelligent block alignment
        for row_idx, row in enumerate(row_data):
            right_blocks = row['right']
            left_blocks = row['left']
            
            # Simply concatenate blocks from each column
            # The semantic correspondence is at the text level, not block level
            slide_blocks.extend(right_blocks)
            notes_blocks.extend(left_blocks)
        
        # Convert slide blocks to text for the main processing
        slide_text_blocks = [b['text'] for b in slide_blocks if b['type'] == 'text']
        notes_text_blocks = [b['text'] for b in notes_blocks if b['type'] == 'text']
        
        full_text = "\n".join(slide_text_blocks)
        original_text = "\n".join(notes_text_blocks)
        
        # Use slide blocks for PowerPoint generation (includes images)
        blocks = slide_blocks
        
        # Build notes blocks with [IMAGE] markers for proper correspondence
        # This preserves the original working logic for auto-translated documents
        notes_blocks_for_ppt = []
        for b in notes_blocks:
            if b['type'] == 'image':
                notes_blocks_for_ppt.append('[IMAGE]')
            else:
                notes_blocks_for_ppt.append(b['text'])
        
        # Use block-based notes for 1:1 correspondence
        original_text_with_images = "\n".join(notes_blocks_for_ppt)
        
        # Remove final AMEN/AMIN from text
        clean_text, removed_amen = strip_final_amen(full_text)
        clean_text = clean_text.rstrip()
        
        original_clean, _ = strip_final_amen(original_text) if original_text else (None, None)
        if original_clean is not None:
            original_clean = original_clean.rstrip()
        
        # Use the working method for bilingual documents
        preek_slides = add_sermon_doc_to_ppt(
            prs,
            clean_text,
            box_width=BOX_WIDTH,
            box_left=BOX_LEFT,
            box_top=Cm(0),
            box_height=SLIDE_HEIGHT,
            font_size_pt=28,
            max_lines_per_slide=16,
            notes_text=original_text_with_images,
            blocks=blocks,
            notes_blocks=notes_blocks_for_ppt,
            header_text=None,  # Disable header for all slides
            header_notes_text=None,
            header_font_size_pt=40,
        )
        
        preek_loaded = bool(clean_text.strip())
        preek_translation = bool(original_clean and original_clean.strip())
    elif _alternating_preek_pairs(preek_doc):
        # Dominee-supplied version without columns: paragraphs
        # alternate original / translation. First of each pair goes
        # to the notes (left column), second to the slides (right).
        pairs = _alternating_preek_pairs(preek_doc)
        slide_blocks = [{'type': 'text', 'text': right, 'bold': False, 'italic': False}
                        for _left, right in pairs]
        notes_blocks = [{'type': 'text', 'text': left, 'bold': False, 'italic': False}
                        for left, _right in pairs]
        full_text = "\n".join(b['text'] for b in slide_blocks)
        original_text = "\n".join(b['text'] for b in notes_blocks)
        blocks = slide_blocks
        notes_blocks_for_ppt = [b['text'] for b in notes_blocks]
        original_text_with_images = "\n".join(notes_blocks_for_ppt)
        clean_text, removed_amen = strip_final_amen(full_text)
        clean_text = clean_text.rstrip()
        original_clean, _ = strip_final_amen(original_text) if original_text else (None, None)
        if original_clean is not None:
            original_clean = original_clean.rstrip()
        preek_slides = add_sermon_doc_to_ppt(
            prs,
            clean_text,
            box_width=BOX_WIDTH,
            box_left=BOX_LEFT,
            box_top=Cm(0),
            box_height=SLIDE_HEIGHT,
            font_size_pt=28,
            max_lines_per_slide=16,
            notes_text=original_text_with_images,
            blocks=blocks,
            notes_blocks=notes_blocks_for_ppt,
            header_text=None,
            header_notes_text=None,
            header_font_size_pt=40,
        )
        preek_loaded = bool(clean_text.strip())
        preek_translation = bool(original_clean and original_clean.strip())
    else:
        # Non-bilingual document - use old method
        full_text = "\n".join(p.text for p in preek_doc.paragraphs)
        # Fallback: document has only a single-column table and no body paragraphs.
        if not full_text.strip() and first_table is not None:
            cell_texts = []
            for cell in first_table.columns[0].cells:
                for p in cell.paragraphs:
                    if p.text.strip():
                        cell_texts.append(p.text)
            full_text = "\n".join(cell_texts)
        original_text = None
        blocks = None

        # Remove final AMEN/AMIN
        clean_text, removed_amen = strip_final_amen(full_text)
        clean_text = clean_text.rstrip()

        original_clean, _ = strip_final_amen(original_text) if original_text else (None, None)
        if original_clean is not None:
            original_clean = original_clean.rstrip()

        # Use the old method for non-bilingual documents
        preek_slides = add_sermon_doc_to_ppt(
            prs,
            clean_text,
            box_width=BOX_WIDTH,
            box_left=BOX_LEFT,
            box_top=Cm(0),
            box_height=SLIDE_HEIGHT,
            font_size_pt=28,
            max_lines_per_slide=16,
            notes_text=original_clean,
            blocks=blocks,
            header_text=None,  # Disable header for all slides
            header_notes_text=None,
            header_font_size_pt=40,
        )
    
        preek_loaded = bool(clean_text.strip())
        preek_translation = bool(original_clean and original_clean.strip())

    # --- Add final AMEN slide if needed ---
    if removed_amen:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_background(slide)

        box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER

        r = p.add_run()
        r.text = removed_amen.rstrip(".!?,;:").capitalize()  # "Amen" / "Amin", no punctuation
        r.font.name = "Calibri"
        r.font.size = Pt(48)
        r.font.bold = True
        r.font.color.rgb = white
else:
    preek_slides = 0
    preek_loaded = False
    preek_translation = False
    print(f"WAARSCHUWING: Preek.docx niet gevonden op {path_sermon} — "
          f"preek-slides overgeslagen.")
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "(Preek.docx niet gevonden — voeg het bestand toe en genereer opnieuw)"
    r.font.name = "Calibri"
    r.font.size = Pt(24)
    r.font.italic = True
    r.font.color.rgb = white

    # Still add a closing Amen/Amin slide even without the sermon text.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)

    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER

    r = p.add_run()
    r.text = "Amen / Amin"
    r.font.name = "Calibri"
    r.font.size = Pt(48)
    r.font.bold = True
    r.font.color.rgb = white


# --- Meditatief moment ---
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "MEDITATIEF MOMENT\n / Voordracht"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- Apostolische Geloofsbelijdenis
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
addBox(slide, "(staande)", BOX_LEFT, Cm(3), BOX_WIDTH, Cm(2), RGBColor(255,173,3), italic=True, Size=Pt(32))
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "APOSTOLISCHE\nGELOOFSBELIJDENIS\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "\nPENGAKUAN IMAN RASULI"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.italic = True
r.font.bold = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "Ik geloof  in God de Vader, de Almachtige, Schepper van de hemel en aarde.\nEn in Jezus Christus, zijn eniggeboren Zoon, onze Here; die ontvangen is van de Heilige Geest, geboren uit de maagd Maria;\ndie geleden heeft onder Pontius Pilatus,\nis gekruisigd, gestorven en begraven, nedergedaald naar het dodenrijk;"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "Op de derde dag opgestaan uit de doden;\nOpgevaren naar de hemel en zit aan de rechterhand van God, de almachtige Vader;\nVandaar zal Hij komen om te oordelen de levenden en de doden."
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "Ik geloof  in de Heilige Geest;\n één heilige, algemene, christelijke kerk,\n de gemeenschap der heiligen; vergeving van de zonden;\nopstanding van het vlees; en een eeuwig leven.\n Amen"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- 5e lied ---
add_song_slides(5, prs, False)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- Voorbeden ---
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "VOORBEDEN\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "\nDOA SYAFAAT\n\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True
r = p.add_run()
r.text = "(eindigend met het Onze Vader)\n"
r.font.name = "Calibri"
r.font.size = Pt(34)
r.font.color.rgb = white
r = p.add_run()
r.text = "(dan diakhiri doa Bapa Kami)"
r.font.name = "Calibri"
r.font.size = Pt(34)
r.font.color.rgb = white
r.font.italic = True


# --- Dankoffer ---

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "DANKOFFER\n\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "\nPERSEMBAHAN\n\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

boek = _get(table2, 4, ["Boek", "boek"])
hs   = _get(table2, 4, ["H.s.", "H.s", "HS", "H.S.", "H.S"])
vfrom = _get(table2, 4, ["Vers van", "Vers Van", "vers van", "Van"])
vto   = _get(table2, 4, ["Vers tot", "Vers Tot", "vers tot", "Tot"])
verse_text = _get(table2, 4, ["Tekst", "tekst", "Text", "text"])  # Verse text from Tekst column, row 21

# Check if B21 contains a full verse reference (e.g., "Deuteronomium 16:16b-17")
# Auto-fill stores the full reference in Boek and the Excel verse text in H.s. when Tekst is absent
if boek and ':' in str(boek):
    import re
    match = re.match(r'^(.+?)\s+(\d+):(\d+[a-z]?)(?:-(\d+))?$', str(boek).strip())
    if match:
        parsed_hs = match.group(2)
        # If H.s. holds the Excel verse text (not a chapter number) and there is no Tekst column, use it
        if not verse_text and hs and not str(hs).isdigit():
            verse_text = hs
        boek = match.group(1).strip()
        hs = parsed_hs
        vfrom = match.group(3).rstrip('abcdefghijklmnopqrstuvwxyz')
        vto = match.group(4) if match.group(4) else ''

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()

text=""

if vto and str(vto).strip():
    text = f"{boek} {hs}: {vfrom}-{vto}"
else:
    text = f"{boek} {hs}: {vfrom}"

r.text = f"Ouderling: Gemeente, wij krijgen nu de gelegenheid ons dankoffer aan God te brengen. En we gedenken daarbij de woorden uit {text}."
r.font.name = "Calibri"
r.font.size = Pt(32)

# Add verse text on next slide if available
if verse_text and str(verse_text).strip():
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_background(slide)
    box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = verse_text
    r.font.name = "Calibri"
    r.font.size = Pt(32)
r.font.color.rgb = white

add_verses_to_ppt(prs, boek, hs, vfrom, vto)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.TOP
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = f"Het dankoffer kunt u overmaken naar de rekeningnummer van Gereja Kristen Indonesia Nederland.\n IBAN: {IBAN}\no.v.v. Collecte {short_date}"
r.font.name = "Calibri"
r.font.size = Pt(32)
r.font.color.rgb = white

add_qr_image_to_slide(slide)

add_song_slides(6, prs, False)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "DANKGEBED\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True

r = p.add_run()
r.text = "\nDOA PERSEMBAHAN\n\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

add_qr_image_to_slide(slide)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- 7e / Slot-lied ---
add_song_slides(7, prs, True)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

# --- Zending en Zegen ---
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(5))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.TOP
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "ZENDING & ZEGEN\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "PENGUTUSAN & BERKAT"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

box = slide.shapes.add_textbox(BOX_LEFT, Cm(2), BOX_WIDTH, Cm(16))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "V: Verheft uw harten tot de Heer"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r=p.add_run()
r.text = "\n(Arahkan hatimu kepada Tuhan!)\n\n"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r.font.italic = True
r = p.add_run()
r.text = "G: Wij zijn met ons hart bij de Heer"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = white
r.font.bold = True
r=p.add_run()
r.text = "\n(Kami mengarahkan hati kami kepada Tuhan)"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(5))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.TOP
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "ZENDING & ZEGEN\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "PENGUTUSAN & BERKAT"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

box = slide.shapes.add_textbox(BOX_LEFT, Cm(2), BOX_WIDTH, Cm(16))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "V: Wees getuigen van Christus"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r=p.add_run()
r.text = "\n(Jadilah saksi Kristus)\n\n"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r.font.italic = True
r = p.add_run()
r.text = "G: Lof aan God"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = white
r.font.bold = True
r=p.add_run()
r.text = "\n(Syukur kepada Allah)\n\n"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True
r = p.add_run()
r.text = "V: Geloofd zij de Heer"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r=p.add_run()
r.text = "\n(Terpujilah Tuhan)\n\n"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r.font.italic = True
r = p.add_run()
r.text = "G: Nu en voor altijd"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = white
r.font.bold = True
r=p.add_run()
r.text = "\n(Kini dan selamanya)"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True
    
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)
box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(5))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.TOP
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "ZENDING & ZEGEN\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = "PENGUTUSAN & BERKAT"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

box = slide.shapes.add_textbox(BOX_LEFT, Cm(2), BOX_WIDTH, Cm(16))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "V: Ontvang nu de zegen van de Heer:"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r=p.add_run()
r.text = "\n(Terimalah berkat Tuhan):"
r.font.name = "Calibri"
r.font.size = Pt(28)
r.font.color.rgb = yellow
r.font.italic = True


slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "GEMEENTE ZINGT:\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r = p.add_run()
r.text = '"AMEN, AMEN, AMEN"'
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r.font.italic = True

slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_background(slide)

box = slide.shapes.add_textbox(BOX_LEFT, Cm(0), BOX_WIDTH, Cm(19.05))
tf = box.text_frame
tf.clear()
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "STIL GEBED\n"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True
r=p.add_run()
r.text = "\nDOA HENING"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.italic = True
r.font.bold = True
r=p.add_run()
r.text = "\n(GEMEENTE BLIJFT STAAN EN HOUDT EEN MOMENT VAN STILTE)"
r.font.name = "Calibri"
r.font.size = Pt(40)
r.font.color.rgb = white
r.font.bold = True

# --- Closing Slide (Dutch + Indonesian) with Image ---
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank slide
set_background(slide)

# Dutch text at the top (full width)
box_top = slide.shapes.add_textbox(
    Cm(0),  # left = 0cm
    Cm(0),  # top = 0cm
    Cm(33.87),  # width = 33.87cm
    Cm(3.5)  # height = 3.5cm
)
tf_top = box_top.text_frame
tf_top.clear()
tf_top.word_wrap = True
tf_top.auto_size = MSO_AUTO_SIZE.NONE
p_top = tf_top.paragraphs[0]
p_top.alignment = PP_ALIGN.CENTER
r_top = p_top.add_run()
r_top.text = "Gezegende zondag\nGraag de kerk schoon houden na de dienst !"
r_top.font.name = "Calibri"
r_top.font.size = Pt(32)
r_top.font.bold = True
r_top.font.color.rgb = white

# Add the image centered in the middle
img_path = os.path.join(os.path.dirname(__file__), 'static', 'eindslide_image.png')
if os.path.exists(img_path):
    # Use exact dimensions provided
    img_left = Cm(8.86)
    img_top = Cm(3.5)
    img_width = Cm(16.5)
    img_height = Cm(11)
    slide.shapes.add_picture(img_path, img_left, img_top, width=img_width, height=img_height)
else:
    print('[Liturgi] Warning: eindslide_image.png not found, using text-only closing slide')

# Indonesian text at the bottom (full width)
box_bottom = slide.shapes.add_textbox(
    Cm(0),  # left = 0cm
    Cm(14.57),  # top = 14.57cm
    Cm(33.87),  # width = 33.87cm
    Cm(4.5)  # height = 4.5cm
)
tf_bottom = box_bottom.text_frame
tf_bottom.clear()
tf_bottom.word_wrap = True
tf_bottom.auto_size = MSO_AUTO_SIZE.NONE
p_bottom = tf_bottom.paragraphs[0]
p_bottom.alignment = PP_ALIGN.CENTER
r_bottom = p_bottom.add_run()
r_bottom.text = "Selamat Hari Minggu\nMohon jaga kebersihan gereja setelah ibadah!\nTuhan Yesus Memberkati"
r_bottom.font.name = "Calibri"
r_bottom.font.size = Pt(32)
r_bottom.font.bold = True
r_bottom.font.italic = True
r_bottom.font.color.rgb = white


# Save after you’ve added all slides
prs_name = f"LiturgieP {short_date}_{REGIO}.pptx"
out_path = os.path.join(dir_path + '/file mingguan/', prs_name)
prs.save(out_path)
print(f"Powerpoint presentation generated: {out_path}")


# --- Overview of what ended up in the presentation (read back by app.py) ---
def _build_liturgi_summary():
    sections = {}
    if mededelingen_present:
        try:
            with open(mededelingen_json, 'r', encoding='utf-8') as f:
                for section in (json.load(f) or {}).get('sections', []):
                    items = [i for i in section.get('items', [])
                             if (i.get(meded_lang) or '').strip()]
                    sections[section.get('type', '')] = len(items)
        except Exception as exc:
            print(f'[Liturgi] Could not summarise mededelingen: {exc}')

    collecte_fields = {
        'contant': opbrengst_amount('collecte_contant'),
        'bonnen': opbrengst_amount('collecte_bonnen'),
        'bank': opbrengst_amount('collecte_bank'),
        'tikkie': opbrengst_amount('collecte_tikkie'),
        'ole': opbrengst_amount('collecte_ole'),
        'bijbelstudie': bijbelstudie_amount,
    }
    filled = {k: v for k, v in collecte_fields.items() if v != PLACEHOLDER}
    return {
        'mededelingen': mededelingen_present,
        'mededelingen_language': meded_lang if mededelingen_present else '',
        'welkomstwoord': sections.get('welkom', 0) > 0,
        'regionale': sections.get('regionale', 0),
        'landelijke': sections.get('landelijke', 0),
        'collecte_filled': len(filled),
        'collecte_fields': sorted(filled),
        'collecte_total': opbrengst_total(),
        'collecte_bezoekers': opbrengst_bezoekers('{tot}|{vw}|{ki}').split('|')[0] != PLACEHOLDER,
        'preek': preek_loaded,
        'preek_slides': preek_slides,
        'preek_translation': preek_translation,
    }


LITURGI_SUMMARY = _build_liturgi_summary()
print(f"Summary: {LITURGI_SUMMARY}")
