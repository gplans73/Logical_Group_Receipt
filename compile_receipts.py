import os
import re
import json
import email
import hashlib
import html as html_lib
import subprocess
import sys
import zipfile
import shutil
from email import policy
from datetime import datetime
from pathlib import Path
from copy import copy
import unicodedata

# Windows console safety: receipt filenames can contain narrow no-break spaces,
# accents, and other Unicode characters. Force UTF-8 output so print() does not
# crash with UnicodeEncodeError on cp1252 consoles.
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from PIL import Image, ImageDraw, ImageFont
from bs4 import BeautifulSoup


# ============================================================
# User settings
# ============================================================

INPUT_DIR = os.environ.get(
    "RECEIPT_INPUT_DIR",
    "/Users/gstrench/Documents/Logical Group/Expenses/Origonal Recepts",
)
OUTPUT_DIR = os.environ.get(
    "RECEIPT_OUTPUT_DIR",
    "/Users/gstrench/Documents/Logical Group/Expenses",
)

OUTPUT_DOC = os.path.join(OUTPUT_DIR, "Organized_Receipts.docx")
TEMP_IMG_DIR = os.path.join(OUTPUT_DIR, "temp_extracted_images")

RECEIPT_SKILL_DIR = os.path.join(OUTPUT_DIR, "receipt-renamer")
RECEIPT_SKILL_ZIP = os.path.join(OUTPUT_DIR, "receipt-renamer.zip")

WORKBOOK_TEMPLATE = os.path.join(
    RECEIPT_SKILL_DIR,
    "assets",
    "Expense and Mileage May 2026.xlsx",
)

WORKBOOK_UPDATE_SCRIPT = os.path.join(
    RECEIPT_SKILL_DIR,
    "scripts",
    "update_expense_workbook.py",
)

EXPENSE_MANIFEST = os.path.join(OUTPUT_DIR, "receipt_expense_manifest.json")
OUTPUT_XLSX = "Expense_and_Mileage_Updated.xlsx"
OUTPUT_IMAGE_ZIP = os.path.join(OUTPUT_DIR, "Renamed_Cleaned_Receipts.zip")
MANUAL_OVERRIDES_JSON = os.environ.get("RECEIPT_MANUAL_OVERRIDES", "")
MILEAGE_JSON_PATH = os.environ.get("RECEIPT_MILEAGE_JSON", "")
REPORT_DATE_ENV = os.environ.get("RECEIPT_REPORT_DATE", "")
SUBMITTED_BY_ENV = os.environ.get("RECEIPT_SUBMITTED_BY", "")

# This is the workbook format/template to preserve.
# Put the attached workbook in OUTPUT_DIR with this name, or any .xlsx name
# containing "EXPENSE". The script will search for it automatically.
EXPENSE_TEMPLATE_XLSX = os.path.join(OUTPUT_DIR, "EXPENSE Templete.xlsx")
BUNDLED_EXPENSE_TEMPLATE_XLSX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "EXPENSE Templete.xlsx")

os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(TEMP_IMG_DIR, exist_ok=True)

# Higher values give clearer PDF-to-image output, but make larger files.
PDF_RENDER_DPI = 300

# Word page settings.
PAGE_TOP_MARGIN = 0.15
PAGE_BOTTOM_MARGIN = 0.15
PAGE_LEFT_MARGIN = 0.15
PAGE_RIGHT_MARGIN = 0.15

# Usable portrait page area in inches after margins.
PAGE_W = 8.5 - PAGE_LEFT_MARGIN - PAGE_RIGHT_MARGIN
PAGE_H = 11.0 - PAGE_TOP_MARGIN - PAGE_BOTTOM_MARGIN

# Full-page PDFs use almost the whole page.
FULL_PAGE_MAX_W = 8.05
FULL_PAGE_MAX_H = 10.25

# Two-receipt page layout.
PAIR_CELL_W = 4.05
PAIR_CELL_H = 10.55
PAIR_IMG_MAX_W = 3.85
PAIR_IMG_MAX_H = 10.20

# Very tall receipts are not paired because they become unreadable.
VERY_TALL_ASPECT = 5.50


# ============================================================
# Optional packages
# ============================================================

try:
    import fitz  # PyMuPDF
    USE_PYMUPDF = True
except ImportError:
    USE_PYMUPDF = False

try:
    from pdf2image import convert_from_path
    USE_PDF2IMAGE = True
except ImportError:
    USE_PDF2IMAGE = False

try:
    import pdfplumber
    USE_PDF_PLUMBER = True
except ImportError:
    USE_PDF_PLUMBER = False

try:
    import pytesseract
    USE_OCR = True
except ImportError:
    USE_OCR = False

try:
    from playwright.sync_api import sync_playwright
    USE_PLAYWRIGHT = True
except ImportError:
    USE_PLAYWRIGHT = False


# ============================================================
# Basic helpers
# ============================================================

def clean_filename(name):
    name = re.sub(r"[^\w\-. #()]+", "_", name)
    name = name.replace(" ", "_")
    return name[:160]




def normalize_filename_for_match(value):
    """Normalize filenames so macOS Unicode variants (for example narrow no-break
    spaces in AM/PM) still resolve to the real file on disk."""
    text = safe_text(value)
    text = text.replace("\u202f", " ").replace("\u00a0", " ")
    text = unicodedata.normalize("NFC", text)
    text = re.sub(r"\s+", " ", text).strip().lower()
    return text


def resolve_input_file(filename):
    """Return the actual file path in INPUT_DIR, even when the displayed filename
    and the filesystem filename differ by Unicode normalization or special spaces."""
    direct = os.path.join(INPUT_DIR, filename)
    if os.path.exists(direct):
        return direct

    wanted = normalize_filename_for_match(filename)
    try:
        for actual in os.listdir(INPUT_DIR):
            actual_path = os.path.join(INPUT_DIR, actual)
            if normalize_filename_for_match(actual) == wanted and os.path.exists(actual_path):
                return actual_path
    except Exception:
        pass

    # Last-resort: compare stem and extension separately, ignoring repeated copy suffix noise.
    wanted_stem, wanted_ext = os.path.splitext(wanted)
    try:
        for actual in os.listdir(INPUT_DIR):
            actual_stem, actual_ext = os.path.splitext(normalize_filename_for_match(actual))
            if actual_ext == wanted_ext and actual_stem == wanted_stem and os.path.exists(os.path.join(INPUT_DIR, actual)):
                return os.path.join(INPUT_DIR, actual)
    except Exception:
        pass

    return direct

def file_hash(path):
    return hashlib.md5(path.encode("utf-8")).hexdigest()[:12]


def safe_text(value):
    if value is None:
        return ""
    return str(value)


def normalize_space(value):
    return re.sub(r"\s+", " ", safe_text(value)).strip()


def is_manual_cleaned_receipt_image(filename):
    """
    Manually cropped PNG/JPG receipt images should be used as-is.
    They are not visually cropped again. OCR is still used for spreadsheet data.

    This is aimed at manually cleaned Uber/Lyft/Taxi receipt images that you
    place in the receipt input folder.
    """
    lower = filename.lower()

    if not lower.endswith((".png", ".jpg", ".jpeg")):
        return False

    rideshare_words = [
        "uber",
        "lyft",
        "ride",
        "trip",
        "taxi",
    ]

    return any(word in lower for word in rideshare_words)


def build_manual_image_lookup():
    """
    Finds manually cleaned PNG/JPG receipt images.
    Used to avoid also processing older messy PDF/EML versions of the same
    Uber/Lyft receipt.
    """
    cleaned_keywords = set()

    if not os.path.isdir(INPUT_DIR):
        return cleaned_keywords

    for f in os.listdir(INPUT_DIR):
        if not is_manual_cleaned_receipt_image(f):
            continue

        lower = f.lower()

        for word in re.findall(r"[a-z0-9]+", lower):
            if len(word) >= 4:
                cleaned_keywords.add(word)

    return cleaned_keywords


def should_skip_old_rideshare_source(filename, manual_keywords):
    """
    If a cleaned Uber/Lyft/Taxi PNG/JPG exists, skip older Uber/Lyft PDF/EML
    sources that likely represent the same receipt.
    """
    lower = filename.lower()

    if lower.endswith((".png", ".jpg", ".jpeg")):
        return False

    if not lower.endswith((".pdf", ".eml")):
        return False

    if not any(word in lower for word in ["uber", "lyft", "ride", "trip", "taxi"]):
        return False

    words = set(re.findall(r"[a-z0-9]+", lower))
    overlap = words.intersection(manual_keywords)

    return len(overlap) >= 2


def perform_ocr_on_image(img_path):
    if not USE_OCR:
        return ""

    try:
        return pytesseract.image_to_string(Image.open(img_path))
    except Exception:
        return ""


def image_size(img_path):
    with Image.open(img_path) as img:
        return img.size


def image_aspect_h_over_w(img_path):
    try:
        w, h = image_size(img_path)
        return h / w if w else 1.0
    except Exception:
        return 1.0


def is_blank_or_nearly_blank(img_path, threshold=248, min_content_ratio=0.0007):
    try:
        img = Image.open(img_path).convert("RGB")
        w, h = img.size

        if w == 0 or h == 0:
            return True

        new_w = 260
        new_h = max(1, int(h * (new_w / w)))
        small = img.resize((new_w, new_h))
        pixels = small.load()

        non_white = 0
        total = small.width * small.height

        for y in range(small.height):
            for x in range(small.width):
                r, g, b = pixels[x, y]

                if r < threshold or g < threshold or b < threshold:
                    non_white += 1

        return (non_white / total) < min_content_ratio

    except Exception:
        return False


def get_font(size, bold=False):
    if bold:
        paths = [
            "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
            "/System/Library/Fonts/Supplemental/Helvetica Bold.ttf",
            "/System/Library/Fonts/Helvetica.ttc",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        ]
    else:
        paths = [
            "/System/Library/Fonts/Supplemental/Arial.ttf",
            "/System/Library/Fonts/Supplemental/Helvetica.ttf",
            "/System/Library/Fonts/Helvetica.ttc",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        ]

    for path in paths:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                pass

    return ImageFont.load_default()


# ============================================================
# PDF text extraction
# ============================================================

def extract_pdf_text_by_page(pdf_path):
    if not USE_PDF_PLUMBER:
        return []

    try:
        with pdfplumber.open(pdf_path) as pdf:
            return [page.extract_text() or "" for page in pdf.pages]
    except Exception:
        return []


def extract_pdf_all_text(pdf_path):
    return "\n".join(extract_pdf_text_by_page(pdf_path))


# ============================================================
# EML extraction
# ============================================================

def extract_text_from_eml(eml_path):
    text_parts = []
    html_parts = []

    try:
        with open(eml_path, "rb") as f:
            msg = email.message_from_binary_file(f, policy=policy.default)

        for part in msg.walk():
            content_type = part.get_content_type()

            if content_type == "text/plain":
                try:
                    content = part.get_content()
                    if content:
                        text_parts.append(content)
                except Exception:
                    payload = part.get_payload(decode=True)
                    if payload:
                        text_parts.append(payload.decode("utf-8", errors="ignore"))

            elif content_type == "text/html":
                try:
                    content = part.get_content()
                    if content:
                        html_parts.append(content)
                except Exception:
                    payload = part.get_payload(decode=True)
                    if payload:
                        html_parts.append(payload.decode("utf-8", errors="ignore"))

    except Exception as e:
        print(f"Could not read EML text: {eml_path}")
        print(f"Reason: {e}")
        return ""

    if text_parts:
        return "\n".join(text_parts)

    if html_parts:
        soup = BeautifulSoup("\n".join(html_parts), "html.parser")

        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()

        return soup.get_text("\n")

    return ""


def extract_html_from_eml(eml_path):
    html_parts = []

    try:
        with open(eml_path, "rb") as f:
            msg = email.message_from_binary_file(f, policy=policy.default)

        for part in msg.walk():
            if part.get_content_type() == "text/html":
                try:
                    content = part.get_content()
                    if content:
                        html_parts.append(content)
                except Exception:
                    payload = part.get_payload(decode=True)
                    if payload:
                        html_parts.append(payload.decode("utf-8", errors="ignore"))

    except Exception as e:
        print(f"Could not read EML HTML: {eml_path}")
        print(f"Reason: {e}")

    return "\n".join(html_parts)


def get_forwarded_html_only(html):
    if not html.strip():
        return ""

    soup = BeautifulSoup(html, "html.parser")

    for tag in soup(["script", "noscript"]):
        tag.decompose()

    blockquotes = soup.find_all("blockquote")

    if blockquotes:
        return str(blockquotes[-1])

    body = soup.find("body")
    return str(body) if body else str(soup)


# ============================================================
# Metadata and classification
# ============================================================

def detect_vendor(filename, text):
    pool = f"{filename} {text}".lower()

    if "air canada" in pool:
        return "air_canada"

    if (
        "cg motors" in pool
        or "cg moters" in pool
        or "cgmotorsports" in pool
        or "cg motorsports" in pool
        or "invoice for ro #33015" in pool
        or "ro #33015" in pool
    ):
        return "cg_motors"

    if "uber" in pool:
        return "uber"

    if "lyft" in pool:
        return "lyft"

    if "aliexpress" in pool:
        return "aliexpress"

    if "amazon" in pool or "invoice / facture" in pool:
        return "amazon_invoice"

    if "dhl" in pool:
        return "dhl"

    if "bc ferries" in pool or "bcferries" in pool or "tsawwassen" in pool or "nanaimo" in pool or "horseshoe bay" in pool:
        return "bc_ferries"

    if "esso" in pool or "town pantry" in pool or "fuel sales" in pool or "pump" in pool:
        return "esso"

    if "comox taxi" in pool or "taxi" in pool:
        return "taxi"

    if "city of victoria" in pool or "parking" in pool or "parking space" in pool:
        return "parking"

    if "save-on-foods" in pool or "save on foods" in pool or "save-on-toods" in pool or "save-on-toods" in pool or "save-on- foods" in pool:
        return "save_on_foods"

    if "avast" in pool:
        return "avast"

    if "tim hortons" in pool or "tim horton's" in pool:
        return "tim_hortons"

    if "invoice" in pool or "facture" in pool:
        return "invoice"

    return "unknown"


def vendor_display_name(vendor_key, filename="", text=""):
    names = {
        "air_canada": "Air Canada",
        "cg_motors": "CG Motorsports",
        "uber": "Uber",
        "lyft": "Lyft",
        "aliexpress": "AliExpress",
        "amazon_invoice": "Amazon",
        "dhl": "DHL",
        "bc_ferries": "BC Ferries",
        "esso": "Esso",
        "taxi": "Taxi",
        "parking": "Parking",
        "save_on_foods": "Save-On-Foods",
        "avast": "Avast",
        "tim_hortons": "Tim Hortons",
        "invoice": "Invoice",
        "unknown": "Needs Review",
    }

    return names.get(vendor_key, "Needs Review")


def categorize_receipt(filename, text):
    pool = f"{filename} {text}".lower()

    if any(k in pool for k in [
        "air canada", "uber", "lyft", "ferry", "bc ferries", "bcferries", "tsawwassen", "horseshoe bay",
        "taxi", "parking", "airport", "yvr", "gas", "esso", "pantry",
        "dhl", "parcel", "duty",
    ]):
        return "Travel"

    if any(k in pool for k in [
        "food", "cafe", "restaurant", "coffee", "milk", "save-on-foods",
        "save on foods", "tim hortons", "lunch", "dinner", "breakfast",
        "kitchen", "diner", "baking",
    ]):
        return "Food"

    return "Other"


def analyze_date(filename, text):
    pool = f"{filename} {text}"

    month_map = {
        "january": 1, "jan": 1,
        "february": 2, "feb": 2,
        "march": 3, "mar": 3,
        "april": 4, "apr": 4,
        "may": 5,
        "june": 6, "jun": 6,
        "july": 7, "jul": 7,
        "august": 8, "aug": 8,
        "september": 9, "sept": 9, "sep": 9,
        "october": 10, "oct": 10,
        "november": 11, "nov": 11,
        "december": 12, "dec": 12,
    }

    patterns = [
        r"\b(20\d{2})[-/](\d{1,2})[-/](\d{1,2})\b",
        r"\b(\d{1,2})[-/](\d{1,2})[-/](20\d{2})\b",
        r"\b(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)\s+(\d{1,2}),?\s+(20\d{2})\b",
        r"\b(\d{1,2})\s+(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec),?\s+(20\d{2})\b",
    ]

    for pattern in patterns:
        match = re.search(pattern, pool, re.IGNORECASE)

        if not match:
            continue

        try:
            if pattern.startswith(r"\b(20"):
                year = int(match.group(1))
                month = int(match.group(2))
                day = int(match.group(3))
            elif pattern.startswith(r"\b(\d{1,2})[-/]"):
                month = int(match.group(1))
                day = int(match.group(2))
                year = int(match.group(3))
            elif pattern.startswith(r"\b(January"):
                month = month_map[match.group(1).lower()]
                day = int(match.group(2))
                year = int(match.group(3))
            else:
                day = int(match.group(1))
                month = month_map[match.group(2).lower()]
                year = int(match.group(3))

            return datetime(year, month, day)
        except Exception:
            pass

    year = 2025

    for y in ["2024", "2025", "2026"]:
        if y in pool:
            year = int(y)
            break

    month = 1
    pool_lower = pool.lower()

    for name, value in month_map.items():
        if name in pool_lower:
            month = value
            break

    day = 1
    day_match = re.search(r"\b(\d{1,2})\b", filename)

    if day_match:
        possible_day = int(day_match.group(1))
        if 1 <= possible_day <= 31:
            day = possible_day

    try:
        return datetime(year, month, day)
    except Exception:
        return datetime(year, month, 1)


def classify_pdf_page(filename, all_pdf_text, page_text, page_img_path):
    vendor = detect_vendor(filename, f"{all_pdf_text}\n{page_text}")

    if vendor in [
        "air_canada",
        "cg_motors",
        "amazon_invoice",
        "avast",
        "invoice",
    ]:
        return "full_page"

    lower = f"{filename} {all_pdf_text} {page_text}".lower()

    if any(k in lower for k in [
        "invoice / facture", "invoice details", "invoice #", "total payable",
        "billing address", "delivery address", "purchase summary",
        "booking confirmation", "official itinerary/receipt", "cg motorsports",
        "cg moters", "invoice for ro", "ro #33015",
    ]):
        return "full_page"

    aspect = image_aspect_h_over_w(page_img_path)

    if aspect >= 1.20:
        return "narrow_receipt"

    return "wide_receipt"


def classify_eml(filename, text, html):
    vendor = detect_vendor(filename, f"{text}\n{html}")

    if vendor in ["uber", "lyft"]:
        return "rideshare_email"

    return "visual_email"


# ============================================================
# Expense extraction
# ============================================================

def parse_money_value(value):
    if value is None:
        return None

    text = str(value)
    text = text.replace(",", "")
    text = text.replace("CAN$", "$")
    text = text.replace("CA$", "$")
    text = text.replace("CAD", "$")
    text = re.sub(r"[^0-9.\-]", "", text)

    if text in ("", ".", "-", "-."):
        return None

    try:
        return round(float(text), 2)
    except Exception:
        return None


def find_money_values(text):
    values = []

    pattern = re.compile(
        r"(?:CAN\$|CA\$|CAD|\$)?\s*-?\d{1,5}(?:,\d{3})*(?:\.\d{2})",
        re.IGNORECASE,
    )

    for match in pattern.finditer(text or ""):
        val = parse_money_value(match.group(0))
        if val is not None:
            values.append(val)

    return values


def find_label_amount(text, labels):
    lines = [normalize_space(line) for line in (text or "").splitlines()]
    labels_lower = [label.lower() for label in labels]

    for index, line in enumerate(lines):
        low = line.lower()

        matched_label = None
        for label in labels_lower:
            label_re = re.escape(label).replace(r"\ ", r"\s+")
            if re.search(rf"(?<![a-z0-9]){label_re}(?![a-z0-9])", low, re.I):
                matched_label = label
                break

        if matched_label:
            # A generic Total lookup must not use Sub Total / before-tax rows.
            if matched_label in {"total", "paid"} and re.search(r"sub\s*total|subtotal|before\s+tax|taxable", low, re.I):
                continue

            vals = find_money_values(line)

            if vals:
                return vals[-1]

            # Windows/PDF extraction can wrap labels and amounts onto adjacent lines.
            for next_line in lines[index + 1:index + 3]:
                # Avoid jumping into another section if no amount appears immediately.
                if re.search(r"subtotal|total|balance|shipping|item\(s\)", next_line, re.I):
                    break
                vals = find_money_values(next_line)
                if vals:
                    return vals[-1]

    return None


def split_combined_canadian_tax(subtotal, tax_amount):
    """Split generic Canadian Tax lines when the math clearly identifies GST/PST."""
    if subtotal in (None, 0) or tax_amount in (None, 0):
        return None

    try:
        subtotal = round(float(subtotal), 2)
        tax_amount = round(float(tax_amount), 2)
    except Exception:
        return None

    if subtotal <= 0 or tax_amount <= 0:
        return None

    rate = tax_amount / subtotal
    for expected_rate, kind, gst_rate, pst_rate in [
        (0.12, "combined_gst_pst", 0.05, 0.07),
        (0.05, "gst", 0.05, 0.0),
        (0.07, "pst", 0.0, 0.07),
    ]:
        expected_tax = round(subtotal * expected_rate, 2)
        if abs(tax_amount - expected_tax) <= 0.03 or abs(rate - expected_rate) <= 0.0015:
            gst = round(subtotal * gst_rate, 2) if gst_rate else 0.0
            pst = round(tax_amount - gst, 2) if kind == "combined_gst_pst" else round(subtotal * pst_rate, 2)
            return {
                "kind": kind,
                "rate": round(rate * 100, 2),
                "gst": gst or 0.0,
                "pst": pst or 0.0,
            }

    return None


def extract_expense_amounts(text):
    text = text or ""

    gst = find_label_amount(text, [
        "gst", "gst/hst", "hst", "estimated gst", "goods and services tax",
        "harmonized sales tax"
    ])
    pst = find_label_amount(text, [
        "pst", "pst/rst/qst", "rst", "qst", "estimated pst", "liquor tax", "alcohol tax",
        "provincial sales tax", "retail sales tax", "quebec sales tax"
    ])

    if gst is None:
        gst = 0.0

    total = find_label_amount(text, [
        "grand total", "balance due", "total after tax", "total paid",
        "amount paid", "total", "paid",
    ])

    subtotal = find_label_amount(text, [
        "total before tax", "sub total", "subtotal", "before tax", "taxable value",
        "base fare", "trip fare", "standard fare", "green fare", "price",
    ])

    generic_tax = None
    if pst is None:
        # Generic "Tax" fallback for invoices that do not say GST/PST.
        # If the amount works out to a known Canadian rate, split it.
        for line in (text or "").splitlines():
            low = line.lower()
            if re.search(r"gst|hst|pst|rst|qst|before\s+tax|taxable|tax[- ]?code|tax[- ]?value", low, re.I):
                continue
            if re.search(r"\btax\b|sales\s+tax|liquor\s+tax|alcohol\s+tax", low, re.I):
                vals = find_money_values(line)
                if vals:
                    generic_tax = vals[-1]
                    break
        if generic_tax is not None:
            subtotal_for_split = subtotal
            if subtotal_for_split is None and total is not None:
                subtotal_for_split = round(total - generic_tax, 2)
            split = split_combined_canadian_tax(subtotal_for_split, generic_tax)
            if split:
                gst = split.get("gst") or 0.0
                pst = split.get("pst") or 0.0
                if subtotal is None:
                    subtotal = subtotal_for_split
            else:
                pst = generic_tax

    if pst is None:
        pst = 0.0

    if total is None:
        money_values = find_money_values(text)
        if money_values:
            positive_values = [v for v in money_values if v >= 0]
            total = max(positive_values) if positive_values else money_values[-1]

    if subtotal is None and total is not None:
        subtotal = round(total - (pst or 0.0) - (gst or 0.0), 2)

    if total is None and subtotal is not None:
        total = round(subtotal + (pst or 0.0) + (gst or 0.0), 2)

    if subtotal is None:
        subtotal = 0.0

    if total is None:
        total = 0.0

    return {
        "before_tax": round(subtotal, 2),
        "pst": round(pst or 0.0, 2),
        "gst": round(gst or 0.0, 2),
        "total_after_tax": round(total, 2),
    }


def make_expense_manifest_item(
    filename,
    source_path,
    image_path,
    text,
    date_val,
    category,
    needs_review_extra=False,
):
    vendor_key = detect_vendor(filename, text)
    vendor = vendor_display_name(vendor_key, filename, text)
    amounts = extract_expense_amounts(text)

    needs_review = False
    notes = []

    if vendor == "Needs Review":
        needs_review = True
        notes.append("Vendor could not be confidently detected.")

    if amounts["total_after_tax"] == 0:
        needs_review = True
        notes.append("Total could not be confidently extracted.")

    if not text or len(text.strip()) < 20:
        needs_review = True
        notes.append("Little or no OCR/text was available.")

    if needs_review_extra:
        needs_review = True

    return {
        "source": source_path,
        "image_path": image_path,
        "vendor": vendor,
        "date": date_val.strftime("%Y-%m-%d"),
        "description": category,
        "before_tax": amounts["before_tax"],
        "pst": amounts["pst"],
        "gst": amounts["gst"],
        "total_after_tax": amounts["total_after_tax"],
        "needs_review": needs_review,
        "notes": " ".join(notes).strip(),
    }


def make_expense_manifest_item_from_entry(entry):
    """
    Last-resort manifest builder.

    This prevents the Excel file from being blank if a receipt image was
    successfully added to the Word document but the normal manifest item was
    not created for that source.
    """
    image_path = entry.get("image_path", "")
    filename = entry.get("file", os.path.basename(image_path) or "Receipt")

    text = ""

    if image_path and os.path.exists(image_path):
        text = perform_ocr_on_image(image_path)

    date_val = entry.get("date")

    if not isinstance(date_val, datetime):
        date_val = analyze_date(filename, text)

    category = entry.get("category") or categorize_receipt(filename, text)

    return make_expense_manifest_item(
        filename=filename,
        source_path=entry.get("source", image_path),
        image_path=image_path,
        text=text,
        date_val=date_val,
        category=category,
        needs_review_extra=True,
    )


def add_missing_manifest_items_from_entries(manifest_items, all_entries):
    """
    Adds fallback spreadsheet rows for any Word-document receipt entries that
    did not already create a manifest row.
    """
    existing_keys = set()

    for item in manifest_items:
        key = (
            os.path.abspath(item.get("source", "")),
            os.path.abspath(item.get("image_path", "")),
        )
        existing_keys.add(key)

    added = 0

    for entry in all_entries:
        image_path = entry.get("image_path", "")
        source = entry.get("source", image_path)
        key = (os.path.abspath(source), os.path.abspath(image_path))

        if key in existing_keys:
            continue

        fallback_item = make_expense_manifest_item_from_entry(entry)
        manifest_items.append(fallback_item)
        existing_keys.add(key)
        added += 1

    if added:
        print(f"Added {added} fallback expense rows from Word receipt images.")

    return manifest_items


# ============================================================
# PDF rendering
# ============================================================

def render_pdf_pages_pymupdf(pdf_path, safe_name):
    rendered = []

    if not USE_PYMUPDF:
        return rendered

    try:
        doc = fitz.open(pdf_path)

        for page_index in range(len(doc)):
            page = doc[page_index]
            page_num = page_index + 1

            zoom = PDF_RENDER_DPI / 72
            matrix = fitz.Matrix(zoom, zoom)

            pix = page.get_pixmap(matrix=matrix, alpha=False)

            output_path = os.path.join(
                TEMP_IMG_DIR,
                f"pymupdf_{safe_name}_page_{page_num:03d}.png"
            )

            pix.save(output_path)
            rendered.append((output_path, page_num))

        doc.close()
    except Exception as e:
        print(f"Could not render PDF with PyMuPDF: {pdf_path}")
        print(f"Reason: {e}")

    return rendered


def render_pdf_pages_pdf2image(pdf_path, safe_name):
    rendered = []

    if not USE_PDF2IMAGE:
        return rendered

    try:
        pages = convert_from_path(pdf_path, dpi=PDF_RENDER_DPI)

        for idx, page_img in enumerate(pages, start=1):
            output_path = os.path.join(
                TEMP_IMG_DIR,
                f"pdf2image_{safe_name}_page_{idx:03d}.png"
            )
            page_img.save(output_path, "PNG")
            rendered.append((output_path, idx))
    except Exception as e:
        print(f"Could not render PDF with pdf2image: {pdf_path}")
        print(f"Reason: {e}")

    return rendered


def score_rendered_page(img_path):
    """
    Fast score used to choose between PyMuPDF and pdf2image renders.
    Samples pixels instead of scanning every pixel, so it does not hang on large PDFs.
    """
    try:
        img = Image.open(img_path).convert("RGB")
        w, h = img.size

        if w == 0 or h == 0:
            return 0

        step_x = max(1, w // 350)
        step_y = max(1, h // 350)

        pixels = img.load()
        score = 0

        for y in range(0, h, step_y):
            for x in range(0, w, step_x):
                r, g, b = pixels[x, y]

                if r < 250 or g < 250 or b < 250:
                    score += 1

                if r < 180 or g < 180 or b < 180:
                    score += 4

        return score
    except Exception:
        return 0


def choose_best_pdf_render(pdf_path, safe_name):
    pymupdf_pages = render_pdf_pages_pymupdf(pdf_path, safe_name)
    pdf2image_pages = render_pdf_pages_pdf2image(pdf_path, safe_name)

    by_page = {}

    for img_path, page_num in pymupdf_pages + pdf2image_pages:
        by_page.setdefault(page_num, []).append(img_path)

    chosen = []

    for page_num in sorted(by_page.keys()):
        candidates = by_page[page_num]
        best = max(candidates, key=score_rendered_page)
        chosen.append((best, page_num))

    return chosen


# ============================================================
# Cropping helpers
# ============================================================

def remove_strong_edge_lines(img):
    img = img.convert("RGB")
    w, h = img.size
    pix = img.load()

    edge_x = max(6, int(w * 0.025))
    edge_y = max(6, int(h * 0.025))

    def dark(x, y):
        r, g, b = pix[x, y]
        return r < 130 and g < 130 and b < 130

    for x in list(range(edge_x)) + list(range(max(0, w - edge_x), w)):
        dark_count = sum(1 for y in range(h) if dark(x, y))

        if dark_count > h * 0.35:
            for xx in range(max(0, x - 3), min(w, x + 4)):
                for y in range(h):
                    pix[xx, y] = (255, 255, 255)

    for y in list(range(edge_y)) + list(range(max(0, h - edge_y), h)):
        dark_count = sum(1 for x in range(w) if dark(x, y))

        if dark_count > w * 0.35:
            for yy in range(max(0, y - 3), min(h, y + 4)):
                for x in range(w):
                    pix[x, yy] = (255, 255, 255)

    return img


def content_box_by_threshold(img, threshold=248, padding=30):
    img = img.convert("RGB")
    w, h = img.size
    pix = img.load()

    min_x, min_y = w, h
    max_x, max_y = -1, -1

    for y in range(h):
        for x in range(w):
            r, g, b = pix[x, y]

            if r < threshold or g < threshold or b < threshold:
                min_x = min(min_x, x)
                min_y = min(min_y, y)
                max_x = max(max_x, x)
                max_y = max(max_y, y)

    if max_x <= min_x or max_y <= min_y:
        return None

    return (
        max(0, min_x - padding),
        max(0, min_y - padding),
        min(w, max_x + padding),
        min(h, max_y + padding),
    )


def dense_column_box_for_receipt(img, threshold=245, padding=35):
    img = img.convert("RGB")
    w, h = img.size
    pix = img.load()

    col_counts = [0] * w
    row_counts = [0] * h

    for y in range(h):
        for x in range(w):
            r, g, b = pix[x, y]

            if r < threshold or g < threshold or b < threshold:
                col_counts[x] += 1
                row_counts[y] += 1

    max_col = max(col_counts) if col_counts else 0
    max_row = max(row_counts) if row_counts else 0

    if max_col == 0 or max_row == 0:
        return None

    col_threshold = max(2, int(max_col * 0.035))
    row_threshold = max(2, int(max_row * 0.025))

    useful_cols = [i for i, v in enumerate(col_counts) if v >= col_threshold]
    useful_rows = [i for i, v in enumerate(row_counts) if v >= row_threshold]

    if not useful_cols or not useful_rows:
        return None

    groups = []
    start = useful_cols[0]
    prev = useful_cols[0]

    gap_allowed = max(20, int(w * 0.025))

    for x in useful_cols[1:]:
        if x - prev > gap_allowed:
            groups.append((start, prev))
            start = x
        prev = x

    groups.append((start, prev))

    best = None
    best_score = -1

    for x1, x2 in groups:
        group_w = x2 - x1 + 1
        score = sum(col_counts[x1:x2 + 1])

        if group_w < w * 0.05:
            continue

        if score > best_score:
            best_score = score
            best = (x1, x2)

    if not best:
        return None

    x1, x2 = best
    y1, y2 = min(useful_rows), max(useful_rows)

    return (
        max(0, x1 - padding),
        max(0, y1 - padding),
        min(w, x2 + padding + int(w * 0.025)),
        min(h, y2 + padding),
    )


def crop_narrow_receipt(source_path, output_path):
    img = Image.open(source_path).convert("RGB")
    img = remove_strong_edge_lines(img)

    general_box = content_box_by_threshold(
        img,
        threshold=250,
        padding=35,
    )

    column_box = dense_column_box_for_receipt(
        img,
        threshold=246,
        padding=40,
    )

    chosen = general_box

    if general_box and column_box:
        gx1, gy1, gx2, gy2 = general_box
        cx1, cy1, cx2, cy2 = column_box

        general_w = gx2 - gx1
        column_w = cx2 - cx1
        column_h = cy2 - cy1

        column_aspect = column_h / column_w if column_w else 1.0

        if general_w > column_w * 1.35 and column_aspect > 1.45:
            chosen = column_box
    elif column_box:
        chosen = column_box

    if chosen:
        cropped = img.crop(chosen)
    else:
        cropped = img

    cropped.save(output_path)
    return output_path


def crop_outer_whitespace_only(source_path, output_path):
    img = Image.open(source_path).convert("RGB")
    box = content_box_by_threshold(img, threshold=250, padding=25)

    if box:
        img = img.crop(box)

    img.save(output_path)
    return output_path


def crop_grey_side_margins(source_path, output_path):
    img = Image.open(source_path).convert("RGB")
    w, h = img.size
    pix = img.load()

    sample_step_y = max(1, h // 900)

    grey_ratio_by_col = []
    dark_ratio_by_col = []

    for x in range(w):
        grey = 0
        dark = 0
        total = 0

        for y in range(0, h, sample_step_y):
            r, g, b = pix[x, y]
            total += 1

            is_grey = (
                abs(r - g) < 8
                and abs(g - b) < 8
                and 165 <= r <= 235
            )

            is_dark = r < 120 and g < 120 and b < 120

            if is_grey:
                grey += 1

            if is_dark:
                dark += 1

        grey_ratio_by_col.append(grey / total if total else 0)
        dark_ratio_by_col.append(dark / total if total else 0)

    content_cols = []

    for x in range(w):
        if dark_ratio_by_col[x] > 0.01:
            content_cols.append(x)

    if not content_cols:
        crop_outer_whitespace_only(source_path, output_path)
        return output_path

    content_left = min(content_cols)
    content_right = max(content_cols)

    left_crop = content_left
    right_crop = content_right

    for x in range(content_left):
        if grey_ratio_by_col[x] > 0.55:
            left_crop = max(left_crop, x + 1)

    for x in range(w - 1, content_right, -1):
        if grey_ratio_by_col[x] > 0.55:
            right_crop = min(right_crop, x - 1)

    pad_x = max(30, int(w * 0.025))
    pad_y = 25

    x1 = max(0, min(content_left, left_crop) - pad_x)
    x2 = min(w, max(content_right, right_crop) + pad_x)

    content_rows = []

    for y in range(h):
        dark_count = 0
        non_white_count = 0

        for x in range(x1, x2, max(1, (x2 - x1) // 700)):
            r, g, b = pix[x, y]

            if r < 140 or g < 140 or b < 140:
                dark_count += 1

            if r < 248 or g < 248 or b < 248:
                non_white_count += 1

        if dark_count > 0 or non_white_count > 4:
            content_rows.append(y)

    if content_rows:
        y1 = max(0, min(content_rows) - pad_y)
        y2 = min(h, max(content_rows) + pad_y)
    else:
        y1, y2 = 0, h

    cropped = img.crop((x1, y1, x2, y2))
    cropped.save(output_path)

    crop_outer_whitespace_only(output_path, output_path)
    return output_path


def crop_rideshare_bottom_by_visual(source_path, output_path, vendor):
    vendor_low = vendor.lower()

    temp = output_path + ".nogrey.png"
    crop_grey_side_margins(source_path, temp)

    img = Image.open(temp).convert("RGB")
    w, h = img.size
    pix = img.load()

    row_dark = []

    for y in range(h):
        dark_count = 0

        for x in range(0, w, max(1, w // 700)):
            r, g, b = pix[x, y]

            if r < 150 or g < 150 or b < 150:
                dark_count += 1

        row_dark.append(dark_count)

    useful_rows = [i for i, v in enumerate(row_dark) if v >= 2]

    if not useful_rows:
        crop_outer_whitespace_only(temp, output_path)
        try:
            os.remove(temp)
        except Exception:
            pass
        return output_path

    top = max(0, min(useful_rows) - 30)

    if "lyft" in vendor_low:
        bottom_limit = int(h * 0.62)
    else:
        bottom_limit = int(h * 0.72)

    scan_start = int(h * 0.38)
    possible_gap_start = None

    for y in range(scan_start, h):
        window = row_dark[y:y + 90]

        if len(window) < 90:
            break

        if sum(window) < 30:
            possible_gap_start = y
            break

    if possible_gap_start:
        bottom = min(bottom_limit, possible_gap_start + 40)
    else:
        bottom = bottom_limit

    if "lyft" in vendor_low:
        bottom = max(bottom, int(h * 0.52))
    else:
        bottom = max(bottom, int(h * 0.50))

    bottom = min(h, bottom + 35)

    cropped = img.crop((0, top, w, bottom))
    cropped.save(output_path)

    crop_grey_side_margins(output_path, output_path)

    try:
        os.remove(temp)
    except Exception:
        pass

    return output_path


# ============================================================
# EML visual rendering
# ============================================================

def wrap_email_html(html):
    return f"""
    <!doctype html>
    <html>
    <head>
        <meta charset="utf-8">
        <style>
            html, body {{
                margin: 0;
                padding: 0;
                background: white;
                font-family: Arial, Helvetica, sans-serif;
                width: 1200px;
            }}
            body {{
                overflow-x: hidden;
            }}
            img {{
                max-width: 100%;
            }}
            table {{
                border-collapse: collapse;
            }}
            a {{
                color: inherit;
            }}
        </style>
    </head>
    <body>
        {html}
    </body>
    </html>
    """



def is_neutral_grey_pixel(r, g, b):
    return abs(r - g) <= 10 and abs(g - b) <= 10 and 145 <= r <= 235


def is_white_pixel(r, g, b):
    return r >= 246 and g >= 246 and b >= 246


def is_receipt_content_pixel(r, g, b):
    """
    Counts real receipt content but ignores white background and the grey side gutters
    that Uber/Lyft emails often add around the receipt body.
    """
    if is_white_pixel(r, g, b):
        return False

    if is_neutral_grey_pixel(r, g, b):
        return False

    return True


def content_box_excluding_grey_and_white(img, padding=28, row_range=None):
    img = img.convert("RGB")
    w, h = img.size
    pix = img.load()

    if row_range:
        y_start, y_end = row_range
        y_start = max(0, int(y_start))
        y_end = min(h, int(y_end))
    else:
        y_start, y_end = 0, h

    min_x, min_y = w, h
    max_x, max_y = -1, -1

    step = 1

    for y in range(y_start, y_end, step):
        for x in range(0, w, step):
            r, g, b = pix[x, y]

            if is_receipt_content_pixel(r, g, b):
                min_x = min(min_x, x)
                min_y = min(min_y, y)
                max_x = max(max_x, x)
                max_y = max(max_y, y)

    if max_x <= min_x or max_y <= min_y:
        return None

    return (
        max(0, min_x - padding),
        max(0, min_y - padding),
        min(w, max_x + padding),
        min(h, max_y + padding),
    )


def dark_pixel_ratio(img_path):
    try:
        img = Image.open(img_path).convert("RGB")
        w, h = img.size
        if not w or not h:
            return 0.0
        step_x = max(1, w // 450)
        step_y = max(1, h // 450)
        pix = img.load()
        total = 0
        dark = 0
        for y in range(0, h, step_y):
            for x in range(0, w, step_x):
                total += 1
                r, g, b = pix[x, y]
                if r < 185 or g < 185 or b < 185:
                    if not is_neutral_grey_pixel(r, g, b):
                        dark += 1
        return dark / total if total else 0.0
    except Exception:
        return 0.0


def render_text_page_image(text, output_path, title="Extracted receipt text"):
    """
    Some PDFs render as pale boxes in Word/PyMuPDF even though pdfplumber can read
    the text. This fallback makes a clean PNG from the extracted text so the tax
    records are visible instead of inserting a blank-looking page.
    """
    lines = []
    for raw in (text or "").splitlines():
        line = normalize_space(raw)
        if line:
            lines.append(line)

    if not lines:
        return None

    width = 1650
    margin = 75
    title_font = get_font(36, True)
    body_font = get_font(25, False)
    body_bold = get_font(25, True)
    line_h = 36
    max_chars = 98

    wrapped = []
    for line in lines:
        while len(line) > max_chars:
            cut = line.rfind(" ", 0, max_chars)
            if cut < 30:
                cut = max_chars
            wrapped.append(line[:cut].strip())
            line = line[cut:].strip()
        wrapped.append(line)

    height = max(950, margin * 2 + 70 + len(wrapped) * line_h)
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)

    draw.text((margin, margin), title[:120], fill="black", font=title_font)
    y = margin + 72

    for line in wrapped[:260]:
        font = body_bold if any(k in line.lower() for k in ["total", "balance due", "gst", "pst", "tax", "paid", "$", "cad"]) else body_font
        draw.text((margin, y), line, fill="black", font=font)
        y += line_h

    img = img.crop((0, 0, width, min(height, y + margin)))
    img.save(output_path)
    return output_path


def crop_rideshare_receipt_visual(source_path, output_path, vendor):
    """
    Crop Uber/Lyft emails to the tax-relevant receipt block only.
    This ignores neutral grey gutters and stops before the trip/map/help section.
    """
    img = Image.open(source_path).convert("RGB")
    w, h = img.size
    pix = img.load()

    step_x = max(1, w // 950)
    row_counts = []
    row_xmins = []
    row_xmaxs = []

    for y in range(h):
        count = 0
        xmin = w
        xmax = -1
        for x in range(0, w, step_x):
            r, g, b = pix[x, y]
            if is_receipt_content_pixel(r, g, b):
                count += 1
                xmin = min(xmin, x)
                xmax = max(xmax, x)
        row_counts.append(count)
        row_xmins.append(xmin if xmax >= 0 else None)
        row_xmaxs.append(xmax if xmax >= 0 else None)

    threshold = max(3, int((w / step_x) * 0.006))
    active_rows = [y for y, c in enumerate(row_counts) if c >= threshold]

    if not active_rows:
        box = content_box_excluding_grey_and_white(img, padding=30)
        if box:
            img.crop(box).save(output_path)
        else:
            crop_outer_whitespace_only(source_path, output_path)
        return output_path

    # Group rows into visual bands. The forwarded header is usually a short band;
    # the real receipt block is the first tall/wide band with payment amounts.
    groups = []
    start = active_rows[0]
    prev = active_rows[0]
    gap_allowed = 80

    for y in active_rows[1:]:
        if y - prev > gap_allowed:
            groups.append((start, prev))
            start = y
        prev = y
    groups.append((start, prev))

    candidates = []
    for y1, y2 in groups:
        xs = [row_xmins[y] for y in range(y1, y2 + 1) if row_xmins[y] is not None]
        xe = [row_xmaxs[y] for y in range(y1, y2 + 1) if row_xmaxs[y] is not None]
        if not xs or not xe:
            continue
        x1, x2 = min(xs), max(xe)
        band_w = x2 - x1
        band_h = y2 - y1
        score = sum(row_counts[y1:y2 + 1])
        candidates.append((score, band_w, band_h, y1, y2, x1, x2))

    # Prefer actual receipt blocks: wide enough and tall enough. Skip small forwarded headers.
    good = [c for c in candidates if c[1] > w * 0.22 and c[2] > 180]
    if not good:
        good = candidates

    good.sort(key=lambda c: (c[3], -c[0]))

    chosen = None
    for c in good:
        _, band_w, band_h, y1, y2, x1, x2 = c
        # Avoid the email header at the very top when there is a later receipt block.
        if y1 < h * 0.05 and band_h < 500 and len(good) > 1:
            continue
        chosen = c
        break

    if chosen is None:
        chosen = max(candidates, key=lambda c: c[0])

    _, band_w, band_h, y1, y2, x1, x2 = chosen

    # Extend a little lower to keep GST/PST/promotions but not maps/help sections.
    vendor_low = vendor.lower()
    if "lyft" in vendor_low:
        max_extra = 180
    else:
        max_extra = 240

    # If there is another active group immediately below, include it only when it is
    # close enough to be payment/tax text, not a large map/help section.
    for c in candidates:
        _, bw, bh, cy1, cy2, cx1, cx2 = c
        if cy1 > y2 and cy1 - y2 < 110 and bh < 350:
            y2 = max(y2, cy2)

    y2 = min(h, y2 + max_extra)

    box = content_box_excluding_grey_and_white(img, padding=40, row_range=(y1, y2))
    if not box:
        box = (max(0, x1 - 45), max(0, y1 - 45), min(w, x2 + 45), min(h, y2 + 45))

    cropped = img.crop(box)

    # One final crop, still ignoring grey side bars.
    final_box = content_box_excluding_grey_and_white(cropped, padding=25)
    if final_box:
        cropped = cropped.crop(final_box)

    cropped.save(output_path)
    return output_path

def render_html_to_png(html, output_path):
    if not USE_PLAYWRIGHT:
        return None

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)

        page = browser.new_page(
            viewport={"width": 1200, "height": 3500},
            device_scale_factor=2,
        )

        page.set_content(wrap_email_html(html), wait_until="domcontentloaded")
        page.wait_for_timeout(3500)

        page.screenshot(path=output_path, full_page=True)
        browser.close()

    return output_path


def crop_rideshare_with_dom(html, output_path, vendor):
    if not USE_PLAYWRIGHT:
        return None

    vendor = vendor.lower()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)

        page = browser.new_page(
            viewport={"width": 1200, "height": 3500},
            device_scale_factor=2,
        )

        page.set_content(wrap_email_html(html), wait_until="domcontentloaded")
        page.wait_for_timeout(3500)

        crop = page.evaluate(
            """
            (vendor) => {
                const clean = s => (s || '').replace(/\\s+/g, ' ').trim();

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    const st = window.getComputedStyle(el);
                    return (
                        r.width > 4 &&
                        r.height > 4 &&
                        st.display !== 'none' &&
                        st.visibility !== 'hidden' &&
                        Number(st.opacity || 1) !== 0
                    );
                }

                function text(el) {
                    return clean(el.innerText || el.textContent || '');
                }

                function rect(el) {
                    const r = el.getBoundingClientRect();
                    return {
                        x: r.x + window.scrollX,
                        y: r.y + window.scrollY,
                        width: r.width,
                        height: r.height
                    };
                }

                const els = Array.from(document.querySelectorAll('body *')).filter(visible);

                function findFirstY(phrases) {
                    let ys = [];

                    for (const el of els) {
                        const t = text(el).toLowerCase();

                        if (!t) continue;

                        for (const phrase of phrases) {
                            if (t.includes(phrase.toLowerCase())) {
                                ys.push(rect(el).y);
                                break;
                            }
                        }
                    }

                    ys.sort((a, b) => a - b);
                    return ys.length ? ys[0] : null;
                }

                function union(rects) {
                    rects = rects.filter(Boolean);

                    if (!rects.length) return null;

                    const left = Math.min(...rects.map(r => r.x));
                    const top = Math.min(...rects.map(r => r.y));
                    const right = Math.max(...rects.map(r => r.x + r.width));
                    const bottom = Math.max(...rects.map(r => r.y + r.height));

                    return {
                        x: left,
                        y: top,
                        width: right - left,
                        height: bottom - top
                    };
                }

                let startY = findFirstY([
                    'thanks for riding',
                    'this is your charge summary',
                    'your ride to',
                    'receipt',
                    'uber',
                    'lyft'
                ]);

                if (startY === null) {
                    startY = 0;
                }

                let stopPhrases = [];

                if (vendor.includes('lyft')) {
                    stopPhrases = [
                        'your trip',
                        'pickup',
                        'drop-off',
                        'dropoff',
                        'how lyft prioritizes',
                        'get help and more',
                        'tip driver',
                        'find lost item',
                        'report incident',
                        'help center',
                        'help centre',
                        'openstreetmap'
                    ];
                } else {
                    stopPhrases = [
                        'your trip',
                        'you rode with',
                        'visit the trip page',
                        'switch payment method',
                        'download pdf',
                        'need help',
                        'forgot something',
                        'contact support',
                        'report lost item',
                        'my account',
                        'privacy policy',
                        'terms and conditions'
                    ];
                }

                let stopY = findFirstY(stopPhrases);

                if (stopY === null || stopY <= startY + 250) {
                    if (vendor.includes('lyft')) {
                        stopY = startY + 1050;
                    } else {
                        stopY = startY + 1250;
                    }
                }

                if (vendor.includes('lyft')) {
                    stopY = Math.max(stopY, startY + 850);
                    stopY = Math.min(stopY, startY + 1250);
                } else {
                    stopY = Math.max(stopY, startY + 850);
                    stopY = Math.min(stopY, startY + 1350);
                }

                let rects = [];

                for (const el of els) {
                    const r = rect(el);
                    const midY = r.y + r.height / 2;

                    if (midY < startY || midY > stopY) continue;
                    if (r.width < 8 || r.height < 6) continue;
                    if (r.width > 1150) continue;

                    rects.push(r);
                }

                let u = union(rects);

                if (!u) return null;

                const docW = Math.max(document.documentElement.scrollWidth, document.body.scrollWidth);
                const docH = Math.max(document.documentElement.scrollHeight, document.body.scrollHeight);

                const padX = 45;
                const padY = 35;

                let x = Math.max(0, u.x - padX);
                let y = Math.max(0, u.y - padY);
                let right = Math.min(docW, u.x + u.width + padX);
                let bottom = Math.min(docH, stopY + padY);

                return {
                    x,
                    y,
                    width: Math.max(1, right - x),
                    height: Math.max(1, bottom - y)
                };
            }
            """,
            vendor,
        )

        full_path = output_path + ".full.png"
        page.screenshot(path=full_path, full_page=True)
        browser.close()

    if not crop:
        return None

    img = Image.open(full_path).convert("RGB")
    scale = 2

    x = max(0, int(crop["x"] * scale))
    y = max(0, int(crop["y"] * scale))
    right = min(img.width, x + int(crop["width"] * scale))
    bottom = min(img.height, y + int(crop["height"] * scale))

    cropped = img.crop((x, y, right, bottom))
    cropped.save(output_path)

    crop_grey_side_margins(output_path, output_path)

    try:
        os.remove(full_path)
    except Exception:
        pass

    return output_path


def make_text_fallback_image(raw_text, output_path, title):
    lines = []

    for line in raw_text.splitlines():
        line = html_lib.unescape(line)
        line = line.replace("\xa0", " ").replace("\u202f", " ")
        line = re.sub(r"^>\s*", "", line)
        line = re.sub(r"https?://\S+", "", line)
        line = normalize_space(line)

        if line:
            lines.append(line)

    kept = []

    stop_phrases = [
        "unsubscribe",
        "privacy",
        "terms of use",
        "help center",
        "help centre",
    ]

    for line in lines:
        low = line.lower()

        if any(p in low for p in stop_phrases):
            break

        if len(line) > 150:
            line = line[:147] + "..."

        kept.append(line)

        if len(kept) >= 42:
            break

    width = 1000
    margin = 45
    line_h = 30
    height = max(500, 110 + len(kept) * line_h + 50)

    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)

    title_font = get_font(28, True)
    body_font = get_font(20, False)

    draw.rectangle([10, 10, width - 10, height - 10], outline=(210, 210, 210), width=2)
    draw.text((margin, 35), title[:100], fill="black", font=title_font)

    y = 90

    for line in kept:
        draw.text((margin, y), line, fill="black", font=body_font)
        y += line_h

    img.save(output_path)
    return output_path




# ============================================================
# Rideshare tax summary creation
# ============================================================

def normalize_receipt_text_lines(raw_text):
    lines = []
    for raw in (raw_text or '').splitlines():
        line = html_lib.unescape(raw)
        line = line.replace('\xa0', ' ').replace('\u202f', ' ')
        line = re.sub(r'^>\s*', '', line)
        line = re.sub(r'<https?://[^>]+>', '', line)
        line = re.sub(r'https?://\S+', '', line)
        line = normalize_space(line)
        if line:
            lines.append(line)
    return lines


def money_from_line(line):
    vals = re.findall(r'(?:CA\$|CAD|\$)\s*-?\d{1,5}(?:,\d{3})*(?:\.\d{2})', line or '', flags=re.I)
    if vals:
        return vals[-1].replace(' ', '').replace('CAD', 'CA$')
    vals = re.findall(r'(?<!\d)-?\d{1,5}(?:,\d{3})*\.\d{2}(?!\d)', line or '')
    if vals:
        return '$' + vals[-1]
    return ''


def find_next_money(lines, start_index, max_ahead=3):
    for j in range(start_index, min(len(lines), start_index + max_ahead + 1)):
        money = money_from_line(lines[j])
        if money:
            return money
    return ''


def parse_rideshare_tax_data(raw_text, filename=''):
    lines = normalize_receipt_text_lines(raw_text)
    joined = ' '.join(lines).lower()

    vendor = 'Lyft' if 'lyft' in joined or 'lyft' in filename.lower() else 'Uber'

    data = {
        'vendor': vendor,
        'date': '',
        'title': 'Receipt summary',
        'subtitle': 'Tax receipt details extracted from email',
        'total': '',
        'payment': '',
        'rows': [],
        'notes': [],
    }

    if vendor == 'Uber':
        data['title'] = 'Trip charge summary'
    else:
        data['title'] = 'Ride receipt summary'

    # Date.
    for line in lines:
        m = re.search(r'\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},\s+20\d{2}\b', line, re.I)
        if m:
            data['date'] = m.group(0)
            break
        m = re.search(r'\b20\d{2}[/-]\d{1,2}[/-]\d{1,2}\b', line)
        if m:
            data['date'] = m.group(0)
            break

    row_keywords = [
        'trip fare', 'standard fare', 'green fare', 'subtotal', 'gst', 'pst',
        'tax', 'bc licence recovery surcharge', 'bc license recovery surcharge',
        'municipal licence recovery surcharge', 'municipal license recovery surcharge',
        'est. insurance', 'insurance and payments', 'yvr airport surcharge',
        'promotion', 'discount', 'tip', 'booking fee', 'wait time', 'service fee',
    ]

    # Payment method and total.
    for i, line in enumerate(lines):
        low = line.lower()
        if any(card in low for card in ['visa', 'mastercard', 'apple pay', 'amex']) and not data['payment']:
            data['payment'] = line
            if vendor == 'Lyft' and not data['total']:
                # Lyft emails often show the total immediately after the card line.
                total_guess = find_next_money(lines, i + 1, 3)
                if total_guess:
                    data['total'] = total_guess

        # Uber often has 'Total CA$xx.xx' or just 'Total' followed by amount.
        if 'total' in low and not data['total']:
            money = money_from_line(line)
            if not money:
                money = find_next_money(lines, i + 1, 2)
            if money:
                data['total'] = money

    # Detailed rows.
    seen_rows = set()
    for i, line in enumerate(lines):
        low = line.lower()
        if any(k in low for k in row_keywords):
            amount = money_from_line(line)
            label = line

            if not amount:
                amount = find_next_money(lines, i + 1, 2)

            if amount:
                # Remove amount from label when it is on the same line.
                label = re.sub(r'(?:CA\$|CAD|\$)?\s*-?\d{1,5}(?:,\d{3})*(?:\.\d{2})', '', label, flags=re.I)
                label = normalize_space(label).strip(' -:')
                if not label:
                    label = line

                key = (label.lower(), amount)
                if key not in seen_rows and len(label) < 95:
                    data['rows'].append((label, amount))
                    seen_rows.add(key)

    # Fallback total: first reasonable money value that is not obviously a fee row.
    if not data['total']:
        money_values = []
        for line in lines:
            low = line.lower()
            if any(bad in low for bad in ['gst', 'pst', 'tax', 'surcharge', 'fee', 'promotion']):
                continue
            money = money_from_line(line)
            if money:
                money_values.append(money)
        if money_values:
            data['total'] = money_values[0]

    # Last fallback: any money in the email.
    if not data['total']:
        for line in lines:
            money = money_from_line(line)
            if money:
                data['total'] = money
                break

    if not data['rows']:
        # Try to keep a few money-containing lines if labels were not paired correctly.
        for line in lines:
            money = money_from_line(line)
            if money and line != data['total']:
                clean = normalize_space(line)
                if clean and len(clean) < 95:
                    data['rows'].append((clean, money))
            if len(data['rows']) >= 6:
                break

    return data


def draw_text_wrapped(draw, text, xy, font, fill, max_width, line_height):
    x, y = xy
    words = (text or '').split()
    current = ''
    for word in words:
        trial = (current + ' ' + word).strip()
        bbox = draw.textbbox((x, y), trial, font=font)
        if bbox[2] - bbox[0] <= max_width:
            current = trial
        else:
            if current:
                draw.text((x, y), current, fill=fill, font=font)
                y += line_height
            current = word
    if current:
        draw.text((x, y), current, fill=fill, font=font)
        y += line_height
    return y


def make_rideshare_tax_summary_image(raw_text, output_path, filename=''):
    data = parse_rideshare_tax_data(raw_text, filename)

    if not data.get('total') and not data.get('rows'):
        return None

    width = 1200
    margin = 70
    header_h = 170
    row_h = 42
    rows = data['rows'][:12]
    height = max(620, header_h + 210 + len(rows) * row_h + 150)

    img = Image.new('RGB', (width, height), 'white')
    draw = ImageDraw.Draw(img)

    brand_font = get_font(40, True)
    title_font = get_font(36, True)
    small_font = get_font(22, False)
    section_font = get_font(28, True)
    row_font = get_font(24, False)
    row_bold = get_font(24, True)
    total_font = get_font(40, True)

    if data['vendor'].lower() == 'uber':
        header_fill = (0, 0, 0)
        brand_fill = 'white'
    else:
        header_fill = (255, 255, 255)
        brand_fill = (235, 0, 150)
        draw.rectangle([0, 0, width, header_h], fill=(255, 255, 255))

    if data['vendor'].lower() == 'uber':
        draw.rectangle([0, 0, width, header_h], fill=header_fill)

    draw.text((margin, 35), data['vendor'], fill=brand_fill, font=brand_font)

    if data.get('date'):
        date_font = get_font(20, False)
        date_bbox = draw.textbbox((0, 0), data['date'], font=date_font)
        draw.text((width - margin - (date_bbox[2] - date_bbox[0]), 42), data['date'], fill=brand_fill, font=date_font)

    title_fill = 'white' if data['vendor'].lower() == 'uber' else (20, 20, 20)
    draw.text((margin, 92), data['title'], fill=title_fill, font=title_font)

    y = header_h + 45

    draw.text((margin, y), 'Total', fill=(25, 25, 25), font=total_font)
    if data.get('total'):
        total_bbox = draw.textbbox((0, 0), data['total'], font=total_font)
        draw.text((width - margin - (total_bbox[2] - total_bbox[0]), y), data['total'], fill=(25, 25, 25), font=total_font)

    y += 70
    draw.line((margin, y, width - margin, y), fill=(220, 220, 220), width=3)
    y += 35

    if data.get('payment'):
        y = draw_text_wrapped(draw, data['payment'], (margin, y), row_font, (35, 35, 35), width - 2 * margin, 32)
        y += 20

    if rows:
        draw.text((margin, y), 'Tax / fare details', fill=(25, 25, 25), font=section_font)
        y += 48

        for label, amount in rows:
            label = normalize_space(label)
            label = re.sub(r'^[•\-*]+\s*', '', label)
            if len(label) > 62:
                label = label[:59] + '...'
            draw.text((margin, y), label, fill=(35, 35, 35), font=row_font)
            amount_bbox = draw.textbbox((0, 0), amount, font=row_bold)
            draw.text((width - margin - (amount_bbox[2] - amount_bbox[0]), y), amount, fill=(35, 35, 35), font=row_bold)
            y += row_h

    y += 15
    draw.line((margin, y, width - margin, y), fill=(230, 230, 230), width=2)
    y += 28
    note = 'Only tax-relevant receipt information is shown. Trip map, route, help links, and marketing text were excluded.'
    y = draw_text_wrapped(draw, note, (margin, y), small_font, (80, 80, 80), width - 2 * margin, 30)

    bottom = min(height, y + 40)
    img = img.crop((0, 0, width, bottom))
    img.save(output_path)
    return output_path


def process_eml_to_image(eml_path, filename):
    text = extract_text_from_eml(eml_path)
    html = extract_html_from_eml(eml_path)
    email_class = classify_eml(filename, text, html)
    vendor = detect_vendor(filename, f"{text}\n{html}")

    safe = clean_filename(filename)
    h = file_hash(eml_path)

    output_path = os.path.join(TEMP_IMG_DIR, f"eml_{h}_{safe}.png")

    # Rideshare receipts are the ones most often damaged by visual cropping because
    # the email also contains maps, pickup/dropoff sections, grey gutters, and help links.
    # For tax records, pre-scan the email text and create a clean receipt summary image
    # containing the vendor, date, total, GST/tax, fare, surcharges, promotions, and payment method.
    if email_class == "rideshare_email":
        summary_path = os.path.join(TEMP_IMG_DIR, f"rideshare_tax_summary_{h}_{safe}.png")
        summary = make_rideshare_tax_summary_image(text, summary_path, filename)

        if summary and os.path.exists(summary) and not is_blank_or_nearly_blank(summary):
            return summary, text, "rideshare_email"

    # Non-rideshare emails are usually best preserved visually.
    if html.strip() and USE_PLAYWRIGHT:
        forwarded_html = get_forwarded_html_only(html)
        full_img = os.path.join(TEMP_IMG_DIR, f"eml_full_{h}_{safe}.png")

        try:
            rendered = render_html_to_png(forwarded_html, full_img)

            if rendered and os.path.exists(rendered) and not is_blank_or_nearly_blank(rendered):
                if email_class == "rideshare_email":
                    crop_rideshare_receipt_visual(rendered, output_path, vendor)
                    return output_path, text, "rideshare_email"

                crop_outer_whitespace_only(rendered, output_path)
                return output_path, text, "visual_email"

        except Exception as e:
            print(f"  Could not visually render EML: {filename}")
            print(f"  Reason: {e}")

    fallback = os.path.join(TEMP_IMG_DIR, f"eml_text_fallback_{h}_{safe}.png")
    make_text_fallback_image(text, fallback, filename)

    return fallback, text, "visual_email"


# ============================================================
# Word helpers
# ============================================================

def clear_paragraph_spacing(paragraph):
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1


def set_cell_margins(cell, top=20, start=20, bottom=20, end=20):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in("w:tcMar")

    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)

    for name, value in {
        "top": top,
        "start": start,
        "bottom": bottom,
        "end": end,
    }.items():
        node = tcMar.find(qn(f"w:{name}"))

        if node is None:
            node = OxmlElement(f"w:{name}")
            tcMar.append(node)

        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def fit_image_to_box(img_path, max_w_inches, max_h_inches):
    with Image.open(img_path) as img:
        w, h = img.size

    if w <= 0 or h <= 0:
        return max_w_inches, max_h_inches

    img_aspect = w / h
    box_aspect = max_w_inches / max_h_inches

    if img_aspect > box_aspect:
        final_w = max_w_inches
        final_h = final_w / img_aspect
    else:
        final_h = max_h_inches
        final_w = final_h * img_aspect

    return final_w, final_h


def add_picture_paragraph(container, img_path, max_w, max_h, label_text=None, label_size=5.0):
    if label_text:
        p_label = container.add_paragraph()
        clear_paragraph_spacing(p_label)
        run = p_label.add_run(label_text)
        run.bold = True
        run.font.size = Pt(label_size)

    p = container.add_paragraph()
    clear_paragraph_spacing(p)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    final_w, final_h = fit_image_to_box(img_path, max_w, max_h)

    r = p.add_run()
    r.add_picture(img_path, width=Inches(final_w), height=Inches(final_h))


def add_item_to_cell(cell, item, max_w, max_h):
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    set_cell_margins(cell, top=10, start=10, bottom=10, end=10)

    p = cell.paragraphs[0]
    clear_paragraph_spacing(p)

    label = item["label"]

    if len(label) > 105:
        label = label[:102] + "..."

    run = p.add_run(label)
    run.bold = True
    run.font.size = Pt(5.0)

    p_img = cell.add_paragraph()
    clear_paragraph_spacing(p_img)
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER

    final_w, final_h = fit_image_to_box(item["image_path"], max_w, max_h)

    r = p_img.add_run()
    r.add_picture(item["image_path"], width=Inches(final_w), height=Inches(final_h))


def add_full_page_item(doc, item):
    label = item["label"]

    if len(label) > 135:
        label = label[:132] + "..."

    max_h = 10.25 if item["layout_class"] == "full_page" else 10.45

    add_picture_paragraph(
        doc,
        item["image_path"],
        FULL_PAGE_MAX_W,
        max_h,
        label_text=label,
        label_size=5.0,
    )


def add_pair_page(doc, items):
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    for col in table.columns:
        col.width = Inches(PAIR_CELL_W)

    for idx in range(2):
        cell = table.cell(0, idx)
        cell.width = Inches(PAIR_CELL_W)

        if idx < len(items):
            add_item_to_cell(
                cell,
                items[idx],
                PAIR_IMG_MAX_W,
                PAIR_IMG_MAX_H,
            )
        else:
            cell.text = ""


def add_three_page(doc, items):
    table = doc.add_table(rows=3, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    for row in range(3):
        cell = table.cell(row, 0)
        cell.width = Inches(PAGE_W)

        if row < len(items):
            add_item_to_cell(
                cell,
                items[row],
                7.85,
                3.25,
            )
        else:
            cell.text = ""


# ============================================================
# Entry creation
# ============================================================

def create_pdf_entries(filename, source_index):
    path = resolve_input_file(filename)
    if not os.path.exists(path):
        return [], [(filename, f"Source file was not found in staging: {path}")], None
    safe = clean_filename(filename)

    all_text = extract_pdf_all_text(path)
    page_texts = extract_pdf_text_by_page(path)

    rendered_pages = choose_best_pdf_render(path, safe)

    entries = []
    skipped = []

    if not rendered_pages:
        # Last-resort text-only entries for PDFs that cannot be rendered but do contain text.
        if page_texts:
            rendered_pages = []
            for idx, page_text in enumerate(page_texts, start=1):
                fallback = os.path.join(TEMP_IMG_DIR, f"pdf_text_only_{safe}_page_{idx:03d}.png")
                if render_text_page_image(page_text, fallback, f"{filename} page {idx}"):
                    rendered_pages.append((fallback, idx))
        if not rendered_pages:
            skipped.append((filename, "No PDF renderer available or PDF render failed"))
            return entries, skipped, None

    base_date = analyze_date(filename, all_text)
    category = categorize_receipt(filename, all_text)

    first_final_path = None
    ocr_text_parts = []

    for img_path, page_num in rendered_pages:
        page_text = page_texts[page_num - 1] if page_num - 1 < len(page_texts) else ""

        if not page_text.strip():
            page_text = perform_ocr_on_image(img_path)

        ocr_text_parts.append(page_text)

        # If a PDF page has usable extracted text but the rendered page is visually blank/faint,
        # build a readable text PNG. This fixes invoices that show boxes but no readable text.
        if page_text.strip() and (is_blank_or_nearly_blank(img_path) or dark_pixel_ratio(img_path) < 0.0018):
            text_img = os.path.join(TEMP_IMG_DIR, f"pdf_text_fallback_{safe}_page_{page_num:03d}.png")
            maybe_text_img = render_text_page_image(page_text, text_img, f"{filename} page {page_num}")
            if maybe_text_img and os.path.exists(maybe_text_img):
                img_path = maybe_text_img

        if is_blank_or_nearly_blank(img_path) and not page_text.strip():
            skipped.append((f"{filename} page {page_num}", "Rendered page appears blank and no text was extracted"))
            continue

        page_class = classify_pdf_page(filename, all_text, page_text, img_path)

        final_path = img_path

        if page_class == "narrow_receipt":
            cropped_path = os.path.join(
                TEMP_IMG_DIR,
                f"cropped_narrow_pdf_{safe}_page_{page_num:03d}.png"
            )
            crop_narrow_receipt(img_path, cropped_path)

            if os.path.exists(cropped_path) and not is_blank_or_nearly_blank(cropped_path):
                final_path = cropped_path

        elif page_class == "wide_receipt":
            cropped_path = os.path.join(
                TEMP_IMG_DIR,
                f"cropped_wide_pdf_{safe}_page_{page_num:03d}.png"
            )
            crop_outer_whitespace_only(img_path, cropped_path)

            if os.path.exists(cropped_path) and not is_blank_or_nearly_blank(cropped_path):
                final_path = cropped_path

        else:
            # Full-page documents such as Air Canada and CG Motorsports are kept as full pages.
            # This prevents page 1/page 2 from being cropped or combined incorrectly.
            final_path = img_path

        if first_final_path is None:
            first_final_path = final_path

        entries.append({
            "file": filename,
            "label": f"{category} | {base_date.strftime('%Y-%m-%d')} | {filename} | page {page_num}",
            "date": base_date,
            "category": category,
            "source_index": source_index,
            "page_num": page_num,
            "type": "pdf",
            "layout_class": page_class,
            "image_path": final_path,
        })

    combined_text = all_text + "\n" + "\n".join(ocr_text_parts)

    manifest_item = None

    if first_final_path:
        manifest_item = make_expense_manifest_item(
            filename=filename,
            source_path=path,
            image_path=first_final_path,
            text=combined_text,
            date_val=base_date,
            category=category,
        )

    return entries, skipped, manifest_item


def create_image_entry(filename, source_index):
    path = resolve_input_file(filename)
    if not os.path.exists(path):
        return [], [(filename, f"Source image was not found in staging: {path}")], None
    safe = clean_filename(filename)

    text = perform_ocr_on_image(path)
    date_val = analyze_date(filename, text)
    category = categorize_receipt(filename, text)

    # IMPORTANT:
    # If you manually cropped an Uber/Lyft/Taxi receipt and saved it as PNG/JPG,
    # do not crop it again. Use it exactly as-is in the Word document.
    # OCR is still used to extract spreadsheet data.
    if is_manual_cleaned_receipt_image(filename):
        final = path
        layout_class = "rideshare_manual_image"

    else:
        cropped = os.path.join(TEMP_IMG_DIR, f"cropped_image_{safe}.png")

        try:
            crop_narrow_receipt(path, cropped)

            if os.path.exists(cropped) and not is_blank_or_nearly_blank(cropped):
                final = cropped
            else:
                final = path

        except Exception:
            final = path

        aspect = image_aspect_h_over_w(final)
        layout_class = "narrow_receipt" if aspect >= 1.20 else "wide_receipt"

    entry = {
        "file": filename,
        "label": f"{category} | {date_val.strftime('%Y-%m-%d')} | {filename}",
        "date": date_val,
        "category": category,
        "source_index": source_index,
        "page_num": 1,
        "type": "image",
        "layout_class": layout_class,
        "image_path": final,
    }

    manifest_item = make_expense_manifest_item(
        filename=filename,
        source_path=path,
        image_path=final,
        text=text,
        date_val=date_val,
        category=category,
    )

    return [entry], [], manifest_item

def create_eml_entry(filename, source_index):
    path = resolve_input_file(filename)
    if not os.path.exists(path):
        return [], [(filename, f"Source EML was not found in staging: {path}")], None

    image_path, text, eml_class = process_eml_to_image(path, filename)

    if not image_path or not os.path.exists(image_path):
        return [], [(filename, "Could not render EML as image")], None

    date_val = analyze_date(filename, text)
    category = categorize_receipt(filename, text)

    vendor = detect_vendor(filename, text)

    layout_class = "rideshare_email" if eml_class == "rideshare_email" else "visual_email"

    entry = {
        "file": filename,
        "label": f"{category} | {date_val.strftime('%Y-%m-%d')} | {filename}",
        "date": date_val,
        "category": category,
        "source_index": source_index,
        "page_num": 1,
        "type": "eml",
        "vendor": vendor,
        "layout_class": layout_class,
        "image_path": image_path,
    }

    manifest_item = make_expense_manifest_item(
        filename=filename,
        source_path=path,
        image_path=image_path,
        text=text,
        date_val=date_val,
        category=category,
    )

    return [entry], [], manifest_item


def create_entries_for_file(filename, source_index):
    lower = filename.lower()

    if lower.endswith(".pdf"):
        return create_pdf_entries(filename, source_index)

    if lower.endswith((".png", ".jpg", ".jpeg")):
        return create_image_entry(filename, source_index)

    if lower.endswith(".eml"):
        return create_eml_entry(filename, source_index)

    return [], [(filename, "Unsupported file type")], None


# ============================================================
# Layout decision
# ============================================================

def is_full_page_item(item):
    return item["layout_class"] == "full_page"


def is_pairable_item(item):
    if is_full_page_item(item):
        return False

    aspect = image_aspect_h_over_w(item["image_path"])

    if aspect >= VERY_TALL_ASPECT:
        return False

    return item["layout_class"] in [
        "narrow_receipt",
        "wide_receipt",
        "rideshare_email",
        "visual_email",
        "rideshare_manual_image",
    ]


def is_three_stack_item(item):
    if is_full_page_item(item):
        return False

    if item["layout_class"] in ["rideshare_email", "visual_email", "rideshare_manual_image"]:
        return False

    aspect = image_aspect_h_over_w(item["image_path"])

    return 0.55 <= aspect <= 1.25


def can_three_stack(items):
    if len(items) < 3:
        return False

    return all(is_three_stack_item(item) for item in items[:3])


def can_pair(a, b):
    if a is None or b is None:
        return False

    return is_pairable_item(a) and is_pairable_item(b)


# ============================================================
# Build Word document
# ============================================================

def build_word_document(items):
    # Word must use the same logical receipt dedupe as Excel/ZIP.
    before_dedupe = len(items)
    items = dedupe_manifest_items(items)
    if len(items) != before_dedupe:
        print(f"Removed {before_dedupe - len(items)} duplicate receipt image(s) before Word export.")

    valid_items = []
    for item in items:
        img = item.get("image_path")
        if img and os.path.exists(img):
            valid_items.append(item)
        else:
            print(f"Skipping Word image because file is missing: {img}")
    items = valid_items

    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(PAGE_TOP_MARGIN)
        section.bottom_margin = Inches(PAGE_BOTTOM_MARGIN)
        section.left_margin = Inches(PAGE_LEFT_MARGIN)
        section.right_margin = Inches(PAGE_RIGHT_MARGIN)

    i = 0

    while i < len(items):
        current = items[i]
        nxt = items[i + 1] if i + 1 < len(items) else None
        third = items[i + 2] if i + 2 < len(items) else None

        if is_full_page_item(current):
            add_full_page_item(doc, current)
            i += 1

        elif can_three_stack([x for x in [current, nxt, third] if x is not None]):
            add_three_page(doc, [current, nxt, third])
            i += 3

        elif can_pair(current, nxt):
            add_pair_page(doc, [current, nxt])
            i += 2

        else:
            add_full_page_item(doc, current)
            i += 1

        if i < len(items):
            p = doc.add_paragraph()
            clear_paragraph_spacing(p)
            run = p.add_run()
            run.add_break(WD_BREAK.PAGE)

    doc.save(OUTPUT_DOC)


# ============================================================
# Spreadsheet skill integration
# ============================================================

def ensure_receipt_skill_available():
    skill_dir = Path(RECEIPT_SKILL_DIR)

    if skill_dir.exists():
        return True

    zip_path = Path(RECEIPT_SKILL_ZIP)

    if zip_path.exists():
        print("Unzipping receipt-renamer skill...")
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(".")
        return skill_dir.exists()

    return False



# ============================================================
# Manual corrections from web review screen
# ============================================================

def load_manual_overrides_for_expenses():
    """
    The web app writes a JSON file containing user-corrected values from the
    View/Edit screen. These values override OCR guesses before Excel export.
    """
    if not MANUAL_OVERRIDES_JSON:
        return {}

    if not os.path.exists(MANUAL_OVERRIDES_JSON):
        return {}

    try:
        with open(MANUAL_OVERRIDES_JSON, "r", encoding="utf-8") as f:
            data = json.load(f)

        return data.get("by_filename", {}) or {}

    except Exception as e:
        print(f"WARNING: could not load manual overrides: {e}")
        return {}


def apply_manual_overrides_to_manifest(manifest_items):
    overrides = load_manual_overrides_for_expenses()

    if not overrides:
        return manifest_items

    updated = []

    for item in manifest_items:
        source_name = os.path.basename(item.get("source", ""))
        image_name = os.path.basename(item.get("image_path", ""))
        override = overrides.get(source_name) or overrides.get(image_name)

        if not override:
            updated.append(item)
            continue

        if override.get("vendor"):
            item["vendor"] = override.get("vendor")

        if override.get("date"):
            item["date"] = override.get("date")

        if override.get("description"):
            item["description"] = override.get("description")

        if override.get("before_tax") not in (None, ""):
            item["before_tax"] = round(float(override.get("before_tax")), 2)

        if override.get("pst") not in (None, ""):
            item["pst"] = round(float(override.get("pst")), 2)

        if override.get("gst") not in (None, ""):
            item["gst"] = round(float(override.get("gst")), 2)

        if override.get("total_after_tax") not in (None, ""):
            item["total_after_tax"] = round(float(override.get("total_after_tax")), 2)

        existing_notes = item.get("notes", "")

        if override.get("notes"):
            item["notes"] = (existing_notes + " Manual correction: " + str(override.get("notes"))).strip()
        else:
            item["notes"] = (existing_notes + " Manual correction applied.").strip()

        item["needs_review"] = False
        updated.append(item)

    return updated



def load_manual_override_payload():
    if not MANUAL_OVERRIDES_JSON or not os.path.exists(MANUAL_OVERRIDES_JSON):
        return {"items": [], "by_filename": {}, "by_file_hash": {}}

    try:
        with open(MANUAL_OVERRIDES_JSON, "r", encoding="utf-8") as f:
            data = json.load(f)
        return {
            "items": data.get("items", []) or [],
            "by_filename": data.get("by_filename", {}) or {},
            "by_file_hash": data.get("by_file_hash", {}) or {},
        }
    except Exception as e:
        print(f"WARNING: could not load manual override payload: {e}")
        return {"items": [], "by_filename": {}, "by_file_hash": {}}


def manifest_match_score(item, override):
    score = 0
    source_name = os.path.basename(str(item.get("source", "") or "")).lower()
    image_name = os.path.basename(str(item.get("image_path", "") or "")).lower()

    staged = str(override.get("staged_filename") or "").lower()
    original = str(override.get("original_filename") or "").lower()

    if staged and source_name == staged:
        score += 100
    if original and source_name == original:
        score += 80
    if staged and image_name == staged:
        score += 70
    if original and image_name == original:
        score += 60

    if override.get("date") and str(item.get("date", "")) == str(override.get("date")):
        score += 4
    if override.get("vendor") and str(item.get("vendor", "")).lower() == str(override.get("vendor", "")).lower():
        score += 4
    try:
        if float(item.get("total_after_tax") or 0) and float(override.get("total_after_tax") or 0):
            if abs(float(item.get("total_after_tax") or 0) - float(override.get("total_after_tax") or 0)) < 0.01:
                score += 4
    except Exception:
        pass

    return score


def collapse_manifest_to_selected_receipts(manifest_items):
    """
    When the web app sends selected receipts, export exactly one Excel row and
    one ZIP file per selected receipt. The selected list is authoritative.
    """
    payload = load_manual_override_payload()
    selected = payload.get("items", []) or []

    if not selected:
        return dedupe_manifest_items(manifest_items)

    collapsed = []

    for override in selected:
        best = None
        best_score = -1

        for item in manifest_items:
            score = manifest_match_score(item, override)
            if score > best_score:
                best = item
                best_score = score

        merged = dict(best or {})

        staged_filename = override.get("staged_filename") or override.get("original_filename") or ""
        original_filename = override.get("original_filename") or staged_filename

        source_path = os.path.join(INPUT_DIR, staged_filename) if staged_filename else merged.get("source", "")
        if not os.path.exists(source_path):
            source_path = merged.get("source", "") or source_path

        merged["source"] = source_path
        merged["original_filename"] = original_filename
        merged["selected_receipt_id"] = override.get("file_hash") or override.get("receipt_hash") or staged_filename or original_filename

        if override.get("vendor"):
            merged["vendor"] = override.get("vendor")
        if override.get("date"):
            merged["date"] = override.get("date")
        if override.get("description"):
            merged["description"] = override.get("description")
        if override.get("code"):
            merged["code"] = override.get("code")
        if override.get("before_tax") not in (None, ""):
            merged["before_tax"] = round(float(override.get("before_tax")), 2)
        if override.get("pst") not in (None, ""):
            merged["pst"] = round(float(override.get("pst")), 2)
        if override.get("gst") not in (None, ""):
            merged["gst"] = round(float(override.get("gst")), 2)
        if override.get("total_after_tax") not in (None, ""):
            merged["total_after_tax"] = round(float(override.get("total_after_tax")), 2)
        if override.get("invoice_number"):
            merged["invoice_number"] = override.get("invoice_number")
        if override.get("renamed_file"):
            merged["renamed_file"] = override.get("renamed_file")

        merged["needs_review"] = False if override.get("manually_reviewed") else bool(merged.get("needs_review", False))
        merged["notes"] = (merged.get("notes", "") + " Selected receipt export.").strip()

        collapsed.append(merged)

    collapsed = dedupe_manifest_items(collapsed)
    print(f"Selected receipt lock: {len(selected)} selected receipts; exporting exactly {len(collapsed)} unique rows/files.")
    return collapsed




def read_mileage_items():
    if not MILEAGE_JSON_PATH or not os.path.exists(MILEAGE_JSON_PATH):
        return []
    try:
        with open(MILEAGE_JSON_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data.get("items", []) or []
    except Exception as e:
        print(f"WARNING: could not read mileage JSON: {e}")
        return []


def mileage_reimbursement_total(mileage_items):
    total_km = 0.0
    for m in mileage_items:
        try:
            total_km += float(m.get("distance") or 0)
        except Exception:
            pass
    # The template shown uses 0.70/km, e.g. 320 km = $224.00.
    return round(total_km * 0.70, 2), round(total_km, 1)


def mileage_tab_bounds(mileage_items):
    """Return the first/last row used by the Mileage sheet entries."""
    start_row = 8
    count = len(mileage_items or [])
    if count <= 0:
        return start_row, start_row
    return start_row, start_row + count - 1


def mileage_reimbursement_formula(mileage_items):
    """
    The Expenses tab must pull the reimbursement from the Mileage tab,
    not duplicate the calculation independently. The Mileage tab uses
    the template formula =Drow*0.7 for each trip.
    """
    start_row, end_row = mileage_tab_bounds(mileage_items)
    if not mileage_items:
        return None
    return f"=SUM('Mileage'!E{start_row}:E{end_row})"


def append_mileage_summary_to_expense_rows(rows):
    mileage_items = read_mileage_items()
    amount, total_km = mileage_reimbursement_total(mileage_items)
    if not mileage_items or amount <= 0:
        return rows

    report_date = REPORT_DATE_ENV or datetime.today().strftime("%Y-%m-%d")
    try:
        date_value = datetime.strptime(report_date, "%Y-%m-%d")
    except Exception:
        date_value = datetime.today()

    rows.append({
        "date": date_value,
        "job": "",
        "code": "6480",
        "company": "Mileage",
        "description": f"Mileage Reimbursement ({total_km:g} km)",
        "pst": None,
        "gst": None,
        # Preview value only; the workbook writer replaces this with
        # =SUM('Mileage'!E8:Ex) so the Expenses tab is linked to the Mileage tab.
        "total": amount,
        "total_formula": mileage_reimbursement_formula(mileage_items),
        "before_tax_preview": amount,
        "group": "zz_mileage",
        "sort_order": 9999,
        "source": "Mileage tab",
        "needs_review": False,
    })
    print(f"Expenses tab mileage summary added: {total_km:g} km = ${amount:.2f}")
    return rows

def manifest_items_from_selected_overrides():
    payload = load_manual_override_payload()
    selected = payload.get("items", []) or []
    items = []

    for override in selected:
        staged_filename = override.get("staged_filename") or override.get("original_filename") or ""
        source_path = os.path.join(INPUT_DIR, staged_filename) if staged_filename else ""

        item = {
            "source": source_path,
            "image_path": source_path,
            "original_filename": override.get("original_filename") or staged_filename,
            "selected_receipt_id": override.get("file_hash") or override.get("receipt_hash") or staged_filename,
            "renamed_file": override.get("renamed_file"),
            "vendor": override.get("vendor") or "Unknown",
            "date": override.get("date") or "",
            "description": override.get("description") or "Other",
            "code": override.get("code") or "",
            "before_tax": round(float(override.get("before_tax") or 0), 2),
            "pst": round(float(override.get("pst") or 0), 2),
            "gst": round(float(override.get("gst") or 0), 2),
            "total_after_tax": round(float(override.get("total_after_tax") or 0), 2),
            "invoice_number": override.get("invoice_number") or "",
            "needs_review": False if override.get("manually_reviewed") else False,
            "notes": (override.get("notes") or "") + " Selected receipt export.",
        }
        items.append(item)

    if items:
        print(f"Selected receipt override manifest: exporting exactly {len(items)} receipt rows/files.")
    return items


def update_mileage_tab(workbook_path):
    mileage_items = read_mileage_items()
    if not mileage_items:
        print("Mileage tab not updated: no mileage entries received from web app.")
        return

    try:
        wb = load_workbook(workbook_path)
        if "Mileage" in wb.sheetnames:
            ws = wb["Mileage"]
        else:
            ws = wb.create_sheet("Mileage")

        # Header fields from the template screenshot.
        try:
            ws["C1"] = SUBMITTED_BY_ENV or ""
        except Exception:
            pass
        try:
            if REPORT_DATE_ENV:
                ws["E1"] = datetime.strptime(REPORT_DATE_ENV, "%Y-%m-%d")
            else:
                ws["E1"] = datetime.today()
            ws["E1"].number_format = "yyyy-mm-dd"
        except Exception:
            pass

        start_row = 8

        # Clear old mileage rows from prior template/output so only current web entries remain.
        for row in range(start_row, max(ws.max_row, start_row + len(mileage_items) + 60) + 1):
            for col in range(1, 7):
                ws.cell(row, col).value = None

        for offset, m in enumerate(mileage_items):
            row = start_row + offset
            date_value = m.get("date") or ""
            try:
                if date_value:
                    date_value = datetime.strptime(str(date_value), "%Y-%m-%d")
            except Exception:
                pass

            distance = float(m.get("distance") or 0)

            ws.cell(row, 1).value = date_value
            ws.cell(row, 2).value = m.get("from") or ""
            ws.cell(row, 3).value = m.get("to") or ""
            ws.cell(row, 4).value = distance

            # Per Logical Group mileage instructions:
            # Reimbursement is 70 cents per kilometre.
            # Keep this as a formula in the Mileage tab so Excel owns the calculation.
            ws.cell(row, 5).value = f"=D{row}*0.7"

            ws.cell(row, 1).number_format = "dd/mm/yyyy"
            ws.cell(row, 4).number_format = '0"Km"'
            ws.cell(row, 5).number_format = '$#,##0.00'
            try:
                from openpyxl.styles import Protection
                ws.cell(row, 5).protection = Protection(locked=True)
            except Exception:
                pass

        # Put the visible total in the bottom total area of the template
        # instead of directly under the entered mileage rows.
        if mileage_items:
            end_row = start_row + len(mileage_items) - 1
            preferred_total_row = 46
            total_row = max(preferred_total_row, end_row + 1)

            for row in range(start_row, max(ws.max_row, preferred_total_row) + 1):
                d_text = str(ws.cell(row, 4).value or "").strip().upper()
                e_text = str(ws.cell(row, 5).value or "").strip().upper()
                if d_text == "TOTAL" or e_text.startswith("=SUM(E"):
                    ws.cell(row, 4).value = None
                    ws.cell(row, 5).value = None

            ws.cell(total_row, 4).value = "TOTAL"
            ws.cell(total_row, 5).value = f"=SUM(E{start_row}:E{end_row})"
            ws.cell(total_row, 5).number_format = '$#,##0.00'
            try:
                from openpyxl.styles import Protection
                ws.cell(total_row, 5).protection = Protection(locked=True)
            except Exception:
                pass

            for col_letter, width in {"A": 12, "B": 22, "C": 22, "D": 13, "E": 15}.items():
                try:
                    ws.column_dimensions[col_letter].width = max(ws.column_dimensions[col_letter].width or 0, width)
                except Exception:
                    pass

        wb.save(workbook_path)
        amount, total_km = mileage_reimbursement_total(mileage_items)
        print(f"Mileage tab updated: {len(mileage_items)} trips, {total_km:g} km, ${amount:.2f}.")
    except Exception as e:
        print(f"WARNING: could not update mileage tab: {e}")



def write_expense_manifest(manifest_items):
    data = {
        "items": manifest_items,
    }

    with open(EXPENSE_MANIFEST, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)

    return EXPENSE_MANIFEST


def find_expense_template_workbook():
    """
    Finds the attached Logical Group expense workbook template.

    Preferred:
    /Users/gstrench/Documents/Logical Group/Expenses/EXPENSE Templete.xlsx

    Fallback:
    Any .xlsx in OUTPUT_DIR or the current working directory with EXPENSE in
    the filename, excluding generated outputs and temporary Excel lock files.
    """
    candidates = []

    if os.path.exists(EXPENSE_TEMPLATE_XLSX):
        candidates.append(EXPENSE_TEMPLATE_XLSX)

    if os.path.exists(BUNDLED_EXPENSE_TEMPLATE_XLSX):
        candidates.append(BUNDLED_EXPENSE_TEMPLATE_XLSX)

    search_dirs = [
        OUTPUT_DIR,
        os.path.dirname(os.path.abspath(OUTPUT_DIR)),
        os.getcwd(),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets"),
        INPUT_DIR,
    ]

    for search_dir in search_dirs:
        if not os.path.isdir(search_dir):
            continue

        for name in os.listdir(search_dir):
            lower = name.lower()

            if name.startswith("~$"):
                continue

            if not lower.endswith(".xlsx"):
                continue

            if lower == OUTPUT_XLSX.lower():
                continue

            if "expense_and_mileage_updated" in lower:
                continue

            if "receipt_data_debug" in lower:
                continue

            if "updated" in lower:
                continue

            if "expense" not in lower:
                continue

            full_path = os.path.join(search_dir, name)

            if "templete" in lower or "template" in lower:
                if full_path not in candidates:
                    candidates.insert(0, full_path)
            elif full_path not in candidates:
                candidates.append(full_path)

    return candidates[0] if candidates else None


def normalize_company_name(vendor, source="", notes=""):
    """
    Standardizes receipt issuer names for the template's
    Company (who issued receipt) column.
    """
    pool = f"{vendor} {source} {notes}".lower()

    if "bc ferr" in pool or "bcferr" in pool or "tsawwassen" in pool or "nanaimo" in pool:
        return "BC Ferry"

    if "uber" in pool:
        return "Uber"

    if "lyft" in pool:
        return "lyft"

    if "taxi" in pool:
        return "Taxi"

    if "save-on" in pool or "save on" in pool or "save-on-foods" in pool:
        return "Save-on-foods"

    if "tim hort" in pool:
        return "Tim Hortons"

    if "esso" in pool:
        return "Esso"

    if "town pantry" in pool or "pantry" in pool:
        return "Town Pantry"

    if "avast" in pool:
        return "Avast"

    if "air canada" in pool:
        return "Air Canada"

    if "dhl" in pool:
        return "DHL"

    if "canada post" in pool:
        return "Canada Post"

    if "amazon" in pool:
        return "Amazon"

    if "aliexpress" in pool:
        return "AliExpress"

    if "cg motor" in pool or "cg moter" in pool:
        return "CG Motorsports"

    if "parking" in pool:
        return "Parking"

    if vendor and vendor != "Needs Review":
        return vendor

    filename = os.path.basename(source or "")
    filename = re.sub(r"\.[^.]+$", "", filename)
    filename = re.sub(r"[_-]+", " ", filename).strip()

    return filename[:40] if filename else "Needs Review"


def classify_template_expense_row(item):
    """
    Determines Code, Company, Description, and grouping.

    The grouping controls the Disburse column subtotal. For example,
    all BC Ferry Travel rows are kept together and the group subtotal is
    put in column F on the last row of that group, matching the attached
    workbook.
    """
    vendor = item.get("vendor", "")
    source = item.get("source", "")
    notes = item.get("notes", "")
    category = item.get("description", "")

    company = normalize_company_name(vendor, source, notes)
    pool = f"{company} {vendor} {source} {notes} {category}".lower()

    if company == "BC Ferry":
        return {
            "code": 6480,
            "company": "BC Ferry",
            "description": "Travel",
            "group": "01_BC Ferry Travel",
            "sort_order": 10,
        }

    if company in ["Uber", "lyft", "Taxi"] or any(k in pool for k in ["uber", "lyft", "taxi", "ride", "trip"]):
        return {
            "code": 6480,
            "company": company,
            "description": "Travel",
            "group": "02_Ride Share Travel",
            "sort_order": 20,
        }

    if "parking" in pool:
        return {
            "code": 6485,
            "company": "Parking",
            "description": "Parking",
            "group": "06_Parking",
            "sort_order": 60,
        }

    if any(k in pool for k in ["save-on", "save on", "milk", "foods", "grocery"]):
        return {
            "code": 6340,
            "company": "Save-on-foods" if "save" in pool else company,
            "description": "Milk and More",
            "group": "03_Milk and More",
            "sort_order": 30,
        }

    if any(k in pool for k in ["cafe", "tim hort", "restaurant", "lunch", "dinner", "breakfast", "food"]):
        return {
            "code": 6485,
            "company": company,
            "description": "Meals",
            "group": "04_Meals",
            "sort_order": 40,
        }

    if any(k in pool for k in ["gas", "esso", "pantry", "fuel"]):
        return {
            "code": 6062,
            "company": company,
            "description": "Gas Bevs Car",
            "group": "07_Gas Bevs Car",
            "sort_order": 70,
        }

    if any(k in pool for k in ["avast", "vpn", "internet security", "software"]):
        return {
            "code": 6405,
            "company": "Avast" if "avast" in pool else company,
            "description": "Internet security",
            "group": "08_Internet security",
            "sort_order": 80,
        }

    if any(k in pool for k in ["air canada", "flight", "airport", "yvr"]):
        return {
            "code": 6480,
            "company": "Air Canada",
            "description": "Travel",
            "group": "09_Air Canada Travel",
            "sort_order": 90,
        }

    if any(k in pool for k in ["dhl", "canada post", "parcel", "postage", "shipping"]):
        return {
            "code": 6400,
            "company": company,
            "description": "Shipping/Postage",
            "group": "10_Shipping/Postage",
            "sort_order": 100,
        }

    if any(k in pool for k in ["printer", "ink", "brochure", "office", "amazon", "aliexpress"]):
        return {
            "code": 6340,
            "company": company,
            "description": "Office supplies",
            "group": "11_Office supplies",
            "sort_order": 110,
        }

    return {
        "code": "",
        "company": company,
        "description": item.get("description", "Other") or "Other",
        "group": f"99_{company}",
        "sort_order": 990,
    }




def receipt_unique_key(item):
    """
    One logical receipt should appear once in Excel, Word, and ZIP.

    Prefer semantic receipt identity (date + normalized vendor + amount), because
    copy files and re-rendered PDFs often have different paths/hashes but are the
    same receipt. Fall back to hashes/paths only when the receipt fields are missing.
    """
    vendor = normalize_company_name(item.get("vendor", ""), item.get("source", ""), item.get("notes", ""))
    date = str(item.get("date", "") or "")
    try:
        amount = str(round(float(item.get("total_after_tax") or item.get("total") or 0), 2))
    except Exception:
        amount = str(item.get("total_after_tax") or item.get("total") or "")
    invoice = str(item.get("invoice_number", "") or item.get("receipt_number", "") or "")

    if date and vendor and amount not in ("", "0", "0.0", "0.00"):
        return ("fields", date, vendor.lower(), amount, invoice)

    selected_id = str(item.get("selected_receipt_id") or "").strip()
    if selected_id:
        return ("selected", selected_id)

    source = os.path.abspath(str(item.get("source", "") or ""))
    if source:
        return ("source", source)

    return ("fallback", str(item.get("original_filename") or item.get("image_path") or ""))


def dedupe_manifest_items(manifest_items):
    seen = {}
    order = []

    def score(item):
        points = 0
        if item.get("date"): points += 4
        if item.get("vendor") and str(item.get("vendor")).lower() != "unknown": points += 4
        if float(item.get("total_after_tax") or item.get("total") or 0): points += 4
        if item.get("gst"): points += 1
        if item.get("pst"): points += 1
        if item.get("renamed_file"): points += 1
        if item.get("needs_review"): points -= 1
        return points

    for item in manifest_items:
        key = receipt_unique_key(item)
        if key not in seen:
            seen[key] = item
            order.append(key)
        elif score(item) > score(seen[key]):
            seen[key] = item

    deduped = [seen[key] for key in order]
    removed = len(manifest_items) - len(deduped)
    if removed:
        print(f"Removed {removed} duplicate receipt rows before Excel/ZIP export.")
    return deduped


def safe_renamed_receipt_name(item, fallback_ext=".png"):
    already = item.get("renamed_file")
    if already:
        base = os.path.basename(str(already))
        base = re.sub(r'[\\\\/:*?"<>|]+', "-", base)
        return base

    date = str(item.get("date") or "unknown-date")
    vendor = normalize_company_name(item.get("vendor", ""), item.get("source", ""), item.get("notes", "")) or "Unknown"
    total = item.get("total_after_tax") or item.get("total") or 0

    try:
        total_txt = f"${float(total):.2f}"
    except Exception:
        total_txt = "$0.00"

    source = str(item.get("source") or item.get("image_path") or "")
    ext = os.path.splitext(source)[1].lower()
    if ext not in [".pdf", ".png", ".jpg", ".jpeg", ".eml"]:
        ext = fallback_ext

    base = f"{date} - {vendor} - {total_txt}{ext}"
    base = re.sub(r'[\\\\/:*?"<>|]+', "-", base)
    base = re.sub(r"\\s+", " ", base).strip()
    return base


def prepare_template_expense_rows(manifest_items):
    """
    Converts manifest items into rows for the attached expense workbook format.

    Output columns:
    A Date
    B Job #
    C Code
    D Company
    E Description
    F Disburse
    G Subtotal / before tax
    H PST
    I GST
    J Total
    """
    manifest_items = dedupe_manifest_items(manifest_items)
    rows = []

    for item in manifest_items:
        meta = classify_template_expense_row(item)

        try:
            date_value = datetime.strptime(item.get("date", ""), "%Y-%m-%d")
        except Exception:
            date_value = item.get("date", "")

        total = round(float(item.get("total_after_tax") or 0), 2)
        pst = round(float(item.get("pst") or 0), 2)
        gst = round(float(item.get("gst") or 0), 2)
        before_tax = round(total - pst - gst, 2)

        # Do not trust a bad OCR subtotal if it disagrees with total-tax.
        # The workbook formula will also calculate this in column G.
        rows.append({
            "date": date_value,
            "job": "",
            "code": meta["code"],
            "company": meta["company"],
            "description": meta["description"],
            "pst": pst if pst else None,
            "gst": gst if gst else None,
            "total": total,
            "before_tax_preview": before_tax,
            "group": meta["group"],
            "sort_order": meta["sort_order"],
            "source": item.get("source", ""),
            "needs_review": item.get("needs_review", False),
        })

    rows = append_mileage_summary_to_expense_rows(rows)

    rows.sort(
        key=lambda row: (
            row["sort_order"],
            row["group"],
            row["company"],
            row["date"] if isinstance(row["date"], datetime) else datetime(1900, 1, 1),
            row["source"],
        )
    )

    return rows


def copy_row_style(ws, source_row, target_row, min_col=1, max_col=10):
    """
    Copies formatting, number formats, borders, fills, and row height.
    """
    for col in range(min_col, max_col + 1):
        src = ws.cell(source_row, col)
        dst = ws.cell(target_row, col)

        if src.has_style:
            dst._style = copy(src._style)

        if src.number_format:
            dst.number_format = src.number_format

        if src.alignment:
            dst.alignment = copy(src.alignment)

        if src.protection:
            dst.protection = copy(src.protection)

    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def find_expense_table_locations(ws):
    """
    Finds header, data start, totals row, and the bottom summary row in the
    attached workbook format.
    """
    header_row = None

    for row in range(1, ws.max_row + 1):
        a = str(ws.cell(row, 1).value or "").strip().lower()
        d = str(ws.cell(row, 4).value or "").strip().lower()
        j = str(ws.cell(row, 10).value or "").strip().lower()

        if a == "date" and "company" in d and j == "total":
            header_row = row
            break

    if header_row is None:
        raise ValueError("Could not find the Expenses table header row.")

    totals_row = None

    for row in range(header_row + 1, ws.max_row + 1):
        e = str(ws.cell(row, 5).value or "").strip().upper()

        if e == "TOTALS":
            totals_row = row
            break

    if totals_row is None:
        # Fallback: assume original template has 28 data rows.
        totals_row = header_row + 29

    final_total_row = totals_row + 1

    return {
        "header_row": header_row,
        "data_start": header_row + 1,
        "totals_row": totals_row,
        "final_total_row": final_total_row,
    }


def set_expense_header_fields(ws, rows):
    """
    Preserves headers/footers/logos but updates the report date and submitted by fields.
    """
    if REPORT_DATE_ENV:
        try:
            latest = datetime.strptime(REPORT_DATE_ENV, "%Y-%m-%d")
        except Exception:
            latest = datetime.today()
    else:
        dates = [row["date"] for row in rows if isinstance(row.get("date"), datetime)]
        latest = max(dates) if dates else datetime.today()

    try:
        ws["C7"] = latest
        ws["C7"].number_format = "dd-mmm-yy"
    except Exception:
        pass

    try:
        ws["H7"] = SUBMITTED_BY_ENV or ""
    except Exception:
        pass


def write_rows_to_expense_template(ws, expense_rows):
    """
    Clears the existing expense rows and writes the new receipt data.

    Column G uses formulas for before-tax:
      =Jrow-Hrow-Irow

    Column F puts a group total on the last row of each group:
      =SUM(Gstart:Gend)

    The TOTALS row keeps formulas to add all rows.
    """
    loc = find_expense_table_locations(ws)
    header_row = loc["header_row"]
    data_start = loc["data_start"]
    totals_row = loc["totals_row"]
    final_total_row = loc["final_total_row"]

    required_rows = max(1, len(expense_rows))
    existing_capacity = totals_row - data_start

    if required_rows > existing_capacity:
        rows_to_insert = required_rows - existing_capacity
        ws.insert_rows(totals_row, rows_to_insert)

        # After insertion, totals row moves down.
        for row in range(totals_row, totals_row + rows_to_insert):
            copy_row_style(ws, data_start, row, 1, 10)

        totals_row += rows_to_insert
        final_total_row += rows_to_insert

    data_end = totals_row - 1

    # Clear old data/formulas in A:J while preserving formats.
    for row in range(data_start, data_end + 1):
        for col in range(1, 11):
            ws.cell(row, col).value = None
        copy_row_style(ws, data_start, row, 1, 10)

    # Write rows.
    current_row = data_start
    group_ranges = []

    idx = 0
    while idx < len(expense_rows):
        group_name = expense_rows[idx]["group"]
        group_start_row = current_row

        while idx < len(expense_rows) and expense_rows[idx]["group"] == group_name:
            item = expense_rows[idx]

            ws.cell(current_row, 1).value = item["date"]
            ws.cell(current_row, 2).value = item["job"]
            ws.cell(current_row, 3).value = item["code"]
            ws.cell(current_row, 4).value = item["company"]
            ws.cell(current_row, 5).value = item["description"]
            ws.cell(current_row, 6).value = None
            ws.cell(current_row, 7).value = f"=J{current_row}-H{current_row}-I{current_row}"
            ws.cell(current_row, 8).value = item["pst"]
            ws.cell(current_row, 9).value = item["gst"]

            # Mileage is calculated on the Mileage tab using =Drow*0.7.
            # The Expenses tab should link to that result instead of
            # independently calculating or hardcoding it.
            if item.get("total_formula"):
                ws.cell(current_row, 10).value = item["total_formula"]
            else:
                ws.cell(current_row, 10).value = item["total"]

            current_row += 1
            idx += 1

        group_end_row = current_row - 1

        if group_end_row >= group_start_row:
            ws.cell(group_end_row, 6).value = f"=SUM(G{group_start_row}:G{group_end_row})"
            group_ranges.append((group_start_row, group_end_row))

    # Remove unused rows in data area.
    for row in range(current_row, data_end + 1):
        for col in range(1, 11):
            ws.cell(row, col).value = None

    # Number formats, formula protection, and column widths.
    try:
        from openpyxl.styles import Protection
    except Exception:
        Protection = None

    for row in range(data_start, totals_row):
        ws.cell(row, 1).number_format = "yy-m-d"
        ws.cell(row, 6).number_format = '$#,##0.00'
        ws.cell(row, 7).number_format = '$#,##0.00'
        ws.cell(row, 8).number_format = '$#,##0.00'
        ws.cell(row, 9).number_format = '$#,##0.00'
        ws.cell(row, 10).number_format = '$#,##0.00'

        # Excel's green triangle often says "Unprotected Formula".
        # Lock formula cells so Excel does not flag them as unprotected.
        if Protection:
            for col in [6, 7, 10]:
                if isinstance(ws.cell(row, col).value, str) and ws.cell(row, col).value.startswith("="):
                    ws.cell(row, col).protection = Protection(locked=True)

    # Make money columns wide enough to show currency instead of #####.
    for col_letter, width in {"F": 13, "G": 14, "H": 12, "I": 12, "J": 14}.items():
        try:
            ws.column_dimensions[col_letter].width = max(ws.column_dimensions[col_letter].width or 0, width)
        except Exception:
            pass

    # TOTALS row formulas.
    ws.cell(totals_row, 5).value = "TOTALS"
    ws.cell(totals_row, 6).value = f"=SUM(F{data_start}:F{totals_row - 1})"
    ws.cell(totals_row, 7).value = f"=SUM(G{data_start}:G{totals_row - 1})"
    ws.cell(totals_row, 8).value = f"=SUM(H{data_start}:H{totals_row - 1})"
    ws.cell(totals_row, 9).value = f"=SUM(I{data_start}:I{totals_row - 1})"
    ws.cell(totals_row, 10).value = f"=SUM(J{data_start}:J{totals_row - 1})"

    for col in range(6, 11):
        ws.cell(totals_row, col).number_format = '$#,##0.00'
        if Protection and isinstance(ws.cell(totals_row, col).value, str) and ws.cell(totals_row, col).value.startswith("="):
            ws.cell(totals_row, col).protection = Protection(locked=True)

    # Bottom check total, if present in the template.
    if final_total_row <= ws.max_row:
        ws.cell(final_total_row, 7).value = f"=SUM(G{totals_row}:I{totals_row})"
        ws.cell(final_total_row, 7).number_format = '$#,##0.00'

    set_expense_header_fields(ws, expense_rows)

    return {
        "data_start": data_start,
        "last_data_row": current_row - 1,
        "totals_row": totals_row,
        "final_total_row": final_total_row,
    }


def write_receipt_data_debug_sheet(wb, expense_rows):
    """
    Adds/updates a small debug sheet so you can confirm the extracted receipt
    rows even if Excel is showing formulas oddly.
    """
    sheet_name = "Receipt_Data_Debug"

    if sheet_name in wb.sheetnames:
        ws_debug = wb[sheet_name]
        ws_debug.delete_rows(1, ws_debug.max_row)
    else:
        ws_debug = wb.create_sheet(sheet_name)

    headers = [
        "Date",
        "Code",
        "Company",
        "Description",
        "Before Tax Preview",
        "PST",
        "GST",
        "Total",
        "Group",
        "Source",
        "Needs Review",
    ]

    ws_debug.append(headers)

    for row in expense_rows:
        ws_debug.append([
            row.get("date"),
            row.get("code"),
            row.get("company"),
            row.get("description"),
            row.get("before_tax_preview"),
            row.get("pst"),
            row.get("gst"),
            row.get("total_formula") or row.get("total"),
            row.get("group"),
            row.get("source"),
            "YES" if row.get("needs_review") else "",
        ])

    for column_letter, width in {
        "A": 12,
        "B": 10,
        "C": 24,
        "D": 22,
        "E": 16,
        "F": 10,
        "G": 10,
        "H": 12,
        "I": 24,
        "J": 80,
        "K": 14,
    }.items():
        ws_debug.column_dimensions[column_letter].width = width

    for row in range(2, ws_debug.max_row + 1):
        ws_debug.cell(row, 1).number_format = "yy-m-d"

        for col in [5, 6, 7, 8]:
            ws_debug.cell(row, col).number_format = '$#,##0.00'


def create_expense_workbook_from_attached_template(manifest_items):
    """
    Uses the attached Logical Group workbook format.

    It preserves the workbook headers, footers, formatting, formulas, and
    Mileage sheet, then updates only the receipt data cells in the Expenses
    table.
    """
    template_path = find_expense_template_workbook()

    if not template_path:
        print("")
        print("WARNING: Could not find the attached expense template workbook.")
        print("Creating a basic fallback Excel workbook instead.")
        return create_basic_expense_workbook(manifest_items)

    try:
        from openpyxl import load_workbook
    except Exception as e:
        print("")
        print("WARNING: openpyxl is not available, so the attached expense template could not be updated.")
        print(f"Reason: {e}")
        return create_basic_expense_workbook(manifest_items)

    output_path = os.path.join(OUTPUT_DIR, OUTPUT_XLSX)

    try:
        wb = load_workbook(template_path)
    except Exception as e:
        print("")
        print(f"WARNING: Could not open template workbook: {template_path}")
        print(f"Reason: {e}")
        return create_basic_expense_workbook(manifest_items)

    if "Expenses" not in wb.sheetnames:
        print("")
        print("WARNING: Template workbook does not contain an Expenses sheet.")
        return create_basic_expense_workbook(manifest_items)

    ws = wb["Expenses"]
    rows = prepare_template_expense_rows(manifest_items)

    print(f"Expense rows available for workbook: {len(rows)}")
    print(f"Expense template workbook: {template_path}")

    if not rows:
        print("")
        print("WARNING: No receipt rows were available for the Excel workbook.")
        print("Creating a basic fallback workbook with a warning row instead of saving a blank template.")
        return create_basic_expense_workbook(manifest_items)

    try:
        write_rows_to_expense_template(ws, rows)
        write_receipt_data_debug_sheet(wb, rows)

        # Verification before save: if company cells are empty, something went wrong.
        loc = find_expense_table_locations(ws)
        company_count = 0
        for row_num in range(loc["data_start"], loc["totals_row"]):
            if ws.cell(row_num, 4).value:
                company_count += 1

        print(f"Expense rows written into template: {company_count}")

        if company_count == 0:
            raise ValueError("Template write verification failed: company column is empty after writing rows.")

    except Exception as e:
        print("")
        print("WARNING: Could not write to the attached template format.")
        print(f"Reason: {e}")
        return create_basic_expense_workbook(manifest_items)

    # Keep formulas for Excel to calculate when opened.
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass

    try:
        wb.save(output_path)
        return os.path.exists(output_path)
    except Exception as e:
        print("")
        print("WARNING: Could not save updated expense workbook.")
        print(f"Reason: {e}")
        return False


def create_basic_expense_workbook(manifest_items):
    """
    Guaranteed fallback spreadsheet writer.

    The attached workbook template is preferred. If that workbook is missing,
    this function still creates an Excel file in OUTPUT_DIR so you always get
    a spreadsheet.
    """
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
        from openpyxl.utils import get_column_letter
    except Exception as e:
        print("")
        print("WARNING: openpyxl is not available, so fallback Excel could not be created.")
        print(f"Reason: {e}")
        return False

    output_path = os.path.join(OUTPUT_DIR, OUTPUT_XLSX)

    wb = Workbook()
    ws = wb.active
    ws.title = "Expenses"

    headers = [
        "Date",
        "Job #",
        "Code",
        "Company (who issued receipt)",
        "Description",
        "Disburse",
        "Subtotal",
        "PST",
        "GST",
        "Total",
        "Needs Review",
        "Notes",
        "Source",
        "Image Path",
    ]

    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="000000")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="000000")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)

    rows = prepare_template_expense_rows(manifest_items)

    row_num = 2
    idx = 0

    while idx < len(rows):
        group = rows[idx]["group"]
        group_start = row_num

        while idx < len(rows) and rows[idx]["group"] == group:
            item = rows[idx]
            ws.append([
                item["date"],
                item["job"],
                item["code"],
                item["company"],
                item["description"],
                None,
                f"=J{row_num}-H{row_num}-I{row_num}",
                item["pst"],
                item["gst"],
                item["total"],
                "YES" if item["needs_review"] else "",
                "",
                item["source"],
                "",
            ])
            row_num += 1
            idx += 1

        ws.cell(row_num - 1, 6).value = f"=SUM(G{group_start}:G{row_num - 1})"

    total_row = ws.max_row + 1
    ws.cell(total_row, 5).value = "TOTALS"

    for col_idx in [6, 7, 8, 9, 10]:
        col_letter = get_column_letter(col_idx)
        ws.cell(total_row, col_idx).value = f"=SUM({col_letter}2:{col_letter}{total_row - 1})"
        ws.cell(total_row, col_idx).font = Font(bold=True)

    for row in ws.iter_rows(min_row=2):
        for col_idx in [6, 7, 8, 9, 10]:
            row[col_idx - 1].number_format = '$#,##0.00'
        row[0].number_format = "yy-m-d"

        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)

    widths = {
        1: 12,
        2: 10,
        3: 10,
        4: 28,
        5: 28,
        6: 13,
        7: 13,
        8: 10,
        9: 10,
        10: 13,
        11: 13,
        12: 40,
        13: 60,
        14: 60,
    }

    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    try:
        wb.save(output_path)
        return os.path.exists(output_path)
    except Exception as e:
        print("")
        print("WARNING: fallback Excel creation failed.")
        print(f"Reason: {e}")
        return False

def create_cleaned_images_zip(manifest_items=None):
    """
    Creates one ZIP containing one renamed copy of each logical receipt.
    The manifest passed here has already been locked to selected receipts.
    """
    if manifest_items is None:
        manifest_items = []

    manifest_items = dedupe_manifest_items(manifest_items)

    if not manifest_items:
        print("")
        print("WARNING: no receipt rows were available to zip.")
        return False

    try:
        if os.path.exists(OUTPUT_IMAGE_ZIP):
            os.remove(OUTPUT_IMAGE_ZIP)

        used_names = set()
        added = 0

        with zipfile.ZipFile(OUTPUT_IMAGE_ZIP, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for item in manifest_items:
                candidates = [
                    item.get("source", ""),
                    item.get("image_path", ""),
                ]

                chosen = ""
                for candidate in candidates:
                    if candidate and os.path.exists(candidate) and os.path.isfile(candidate):
                        chosen = candidate
                        break

                if not chosen:
                    continue

                arcname = safe_renamed_receipt_name(item, os.path.splitext(chosen)[1] or ".png")
                stem, ext = os.path.splitext(arcname)
                counter = 2
                while arcname.lower() in used_names:
                    arcname = f"{stem} ({counter}){ext}"
                    counter += 1

                used_names.add(arcname.lower())
                zf.write(chosen, arcname)
                added += 1

        print(f"Renamed receipt ZIP entries created: {added}")
        return os.path.exists(OUTPUT_IMAGE_ZIP) and added > 0

    except Exception as e:
        print("")
        print("WARNING: could not create renamed receipt zip.")
        print(f"Reason: {e}")
        return False



def update_expense_workbook_from_manifest(manifest_path):
    """
    Creates the Excel output using the attached Logical Group workbook format.

    The workbook template is preserved, and only the cells in the Expenses
    table are updated. If the template is not found, the script creates a
    basic fallback workbook.
    """
    try:
        with open(manifest_path, "r", encoding="utf-8") as f:
            manifest_data = json.load(f)

        manifest_items = manifest_data.get("items", [])
    except Exception as e:
        print("")
        print(f"WARNING: could not read manifest for Excel creation: {e}")
        return False

    print("")
    print("Updating expense spreadsheet using attached Logical Group format...")

    updated = create_expense_workbook_from_attached_template(manifest_items)

    if not updated:
        print("WARNING: Expense workbook was not created.")
        return False

    workbook_path = os.path.join(OUTPUT_DIR, OUTPUT_XLSX)
    update_mileage_tab(workbook_path)

    return os.path.exists(workbook_path)



def cleanup_internal_output_artifacts():
    """
    Remove internal working files from the final output folder.
    These files/folders are useful during processing but should not be part of
    the deliverable export folder.
    """
    for file_name in ["receipt_expense_manifest.json"]:
        try:
            path = os.path.join(OUTPUT_DIR, file_name)
            if os.path.exists(path):
                os.remove(path)
                print(f"Removed internal file from final output: {file_name}")
        except Exception as e:
            print(f"WARNING: could not remove internal file {file_name}: {e}")

    for folder_name in ["temp_extracted_images", "zip_png_temp"]:
        try:
            path = os.path.join(OUTPUT_DIR, folder_name)
            if os.path.isdir(path):
                shutil.rmtree(path, ignore_errors=True)
                print(f"Removed internal temporary folder from final output: {folder_name}")
        except Exception as e:
            print(f"WARNING: could not remove internal folder {folder_name}: {e}")



# ============================================================
# Main
# ============================================================

def main():
    print("Running receipt scanner with Word layout and spreadsheet export...")
    print("Windows note: PyMuPDF is preferred for PDFs. If you see Poppler/pdf2image warnings, install pymupdf or ignore if PyMuPDF succeeds.")

    if not USE_PYMUPDF and not USE_PDF2IMAGE:
        print("WARNING: No PDF renderer installed.")
        print("Install at least one:")
        print("  python3 -m pip install pymupdf")
        print("or")
        print("  python3 -m pip install pdf2image")
        print("For pdf2image, Poppler may also be required.")

    if not USE_PLAYWRIGHT:
        print("WARNING: Playwright is not installed. EML visual rendering will fall back to text.")
        print("Install with:")
        print("  python3 -m pip install playwright beautifulsoup4")
        print("  python3 -m playwright install chromium")

    found_files = []

    for f in os.listdir(INPUT_DIR):
        if f.startswith("."):
            continue

        full_path = os.path.join(INPUT_DIR, f)

        if os.path.isdir(full_path):
            print(f"Skipping folder: {f}")
            continue

        if f.lower().endswith(".zip"):
            print(f"Skipping zip file: {f}")
            continue

        if not f.lower().endswith((".pdf", ".png", ".jpg", ".jpeg", ".eml")):
            print(f"Skipping unsupported file: {f}")
            continue

        found_files.append(f)

    found_files.sort(key=lambda x: x.lower())

    all_entries = []
    manifest_items = []
    skipped = []

    manual_image_keywords = build_manual_image_lookup()

    for index, filename in enumerate(found_files):
        print(f"Processing: {filename}")

        if should_skip_old_rideshare_source(filename, manual_image_keywords):
            print(f"Skipping older rideshare source because cleaned PNG/JPG exists: {filename}")
            continue

        try:
            entries, file_skips, manifest_item = create_entries_for_file(filename, index)
            all_entries.extend(entries)
            skipped.extend(file_skips)

            if manifest_item:
                manifest_items.append(manifest_item)

        except Exception as e:
            skipped.append((filename, f"Unexpected error: {e}"))

    category_order = {
        "Travel": 0,
        "Food": 1,
        "Other": 2,
    }

    all_entries.sort(
        key=lambda x: (
            category_order.get(x["category"], 99),
            x["date"],
            x["source_index"],
            x["page_num"] or 0,
        )
    )

    # For web-app selected exports, the selected receipt list is authoritative.
    # This prevents duplicate Excel rows/ZIP files from multi-page or temporary image renders.
    selected_override_items = manifest_items_from_selected_overrides()
    if selected_override_items:
        manifest_items = selected_override_items
    else:
        manifest_items = add_missing_manifest_items_from_entries(manifest_items, all_entries)
        manifest_items = apply_manual_overrides_to_manifest(manifest_items)
        manifest_items = collapse_manifest_to_selected_receipts(manifest_items)

    manifest_items.sort(
        key=lambda x: (
            category_order.get(x.get("description", "Other"), 99),
            x.get("date", ""),
            x.get("vendor", ""),
        )
    )

    print("")
    print("Receipt type summary:")

    summary = {}

    for item in all_entries:
        summary[item["layout_class"]] = summary.get(item["layout_class"], 0) + 1

    for layout_class, count in sorted(summary.items()):
        print(f"- {layout_class}: {count}")

    print("")
    print("Building Word document...")
    build_word_document(all_entries)

    manifest_path = write_expense_manifest(manifest_items)
    workbook_updated = update_expense_workbook_from_manifest(manifest_path)
    images_zip_created = create_cleaned_images_zip(manifest_items)

    print("")
    print(f"Success: {OUTPUT_DOC}")
    print(f"Expense manifest: {manifest_path}")

    if workbook_updated:
        print(f"Expense workbook: {os.path.join(OUTPUT_DIR, OUTPUT_XLSX)}")
        print("Note: the skill's separate receipt-image DOCX is deleted on purpose. Use Organized_Receipts.docx for receipt images.")
    else:
        print("Expense workbook: not created. See warnings above.")

    if images_zip_created:
        print(f"Renamed cleaned receipts zip: {OUTPUT_IMAGE_ZIP}")
    else:
        print("Renamed cleaned receipts zip: not created. See warnings above.")

    print(f"Receipts/images added to Word: {len(all_entries)}")
    print(f"Expense rows added to manifest: {len(manifest_items)}")

    review_count = sum(1 for item in manifest_items if item.get("needs_review"))

    if review_count:
        print(f"Needs review rows in spreadsheet: {review_count}")

    if skipped:
        print("")
        print("Skipped files/pages:")
        for name, reason in skipped:
            print(f"- {name}: {reason}")
    else:
        print("")
        print("No skipped files.")


if __name__ == "__main__":
    main()
    cleanup_internal_output_artifacts()
