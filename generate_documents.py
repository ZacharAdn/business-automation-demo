#!/usr/bin/env python3
"""
Generate bulk legal documents from Excel debtor data.

Usage:
    python generate_documents.py --input data/debtors_sample.xlsx --type all
    python generate_documents.py --input data/debtors_sample.xlsx --type demand_pre
    python generate_documents.py --input data/debtors_sample.xlsx --type execution
"""

import argparse
import os
import re
import time
from datetime import datetime

import openpyxl
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, RGBColor

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUTPUT = os.path.join(SCRIPT_DIR, "output")

HEBREW_MONTHS = {
    1: "ינואר", 2: "פברואר", 3: "מרץ", 4: "אפריל",
    5: "מאי", 6: "יוני", 7: "יולי", 8: "אוגוסט",
    9: "ספטמבר", 10: "אוקטובר", 11: "נובמבר", 12: "דצמבר",
}

# Column name mapping (Hebrew → internal key)
COLUMN_MAP = {
    "שם לקוח": "client_name",
    "שם חייב": "debtor_name",
    "ת.ז. חייב": "debtor_id",
    "כתובת חייב": "debtor_address",
    "סכום קרן": "principal",
    "מספר צ'ק / פסק דין": "reference",
    "הוצאות": "expenses",
    "סוג תיק": "case_type",
    "תאריך חוב": "debt_date",
    "טלפון חייב": "debtor_phone",
}


# ─── RTL Helpers ─────────────────────────────────────────────

def set_rtl(paragraph):
    """Set paragraph direction to RTL."""
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set(qn("w:bidi"), "1")
    # Also set jc (justification) to right for RTL
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = pPr.makeelement(qn("w:jc"), {})
        pPr.append(jc)
    jc.set(qn("w:val"), "right")


def set_document_rtl(doc):
    """Set document-level RTL defaults at all levels."""
    from lxml import etree

    # 1. Set Normal style defaults
    style = doc.styles["Normal"]
    style.font.name = "David"
    style.font.size = Pt(12)
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    # Set bidi on Normal style paragraph properties
    style_pPr = style.element.get_or_add_pPr()
    style_pPr.set(qn("w:bidi"), "1")

    # Set language and CS font on Normal style run properties
    rPr = style.element.get_or_add_rPr()
    # Language
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = rPr.makeelement(qn("w:lang"), {})
        rPr.append(lang)
    lang.set(qn("w:bidi"), "he-IL")
    lang.set(qn("w:val"), "he-IL")
    # CS font
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), "David")
    rFonts.set(qn("w:ascii"), "David")
    rFonts.set(qn("w:hAnsi"), "David")
    # CS size
    szCs = rPr.find(qn("w:szCs"))
    if szCs is None:
        szCs = rPr.makeelement(qn("w:szCs"), {})
        rPr.append(szCs)
    szCs.set(qn("w:val"), "24")  # 12pt * 2

    # 2. Set section-level RTL (page direction)
    for section in doc.sections:
        sectPr = section._sectPr
        # Set bidi on section
        bidi = sectPr.find(qn("w:bidi"))
        if bidi is None:
            bidi = sectPr.makeelement(qn("w:bidi"), {})
            sectPr.append(bidi)
        bidi.set(qn("w:val"), "1")

    # 3. Set document body direction
    body = doc.element.body
    # Add w:textDirection to body if possible
    sectPr = body.find(qn("w:sectPr"))
    if sectPr is not None:
        bidi = sectPr.find(qn("w:bidi"))
        if bidi is None:
            bidi = sectPr.makeelement(qn("w:bidi"), {})
            sectPr.append(bidi)
        bidi.set(qn("w:val"), "1")


def add_rtl_paragraph(doc, text="", bold=False, size=12, alignment=WD_ALIGN_PARAGRAPH.RIGHT, color=None, space_after=None):
    """Add an RTL paragraph with formatting."""
    p = doc.add_paragraph()
    p.alignment = alignment
    set_rtl(p)
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)

    if not text:
        return p

    run = p.add_run(text)
    run.font.name = "David"
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)

    # Set complex script properties (for Hebrew font rendering)
    rPr = run._r.get_or_add_rPr()
    # CS font
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), "David")
    # CS size (half-points)
    szCs = rPr.find(qn("w:szCs"))
    if szCs is None:
        szCs = rPr.makeelement(qn("w:szCs"), {})
        rPr.append(szCs)
    szCs.set(qn("w:val"), str(size * 2))
    # NOTE: Do NOT set w:rtl on run level — paragraph bidi handles direction.
    # Setting run-level RTL breaks embedded LTR text (emails, URLs, numbers).
    # CS bold
    if bold:
        bCs = rPr.find(qn("w:bCs"))
        if bCs is None:
            bCs = rPr.makeelement(qn("w:bCs"), {})
            rPr.append(bCs)

    return p


def add_separator(doc):
    """Add a horizontal line separator."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pPr = p._p.get_or_add_pPr()
    pBdr = pPr.makeelement(qn("w:pBdr"), {})
    bottom = pBdr.makeelement(qn("w:bottom"), {})
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "999999")
    pBdr.append(bottom)
    pPr.append(pBdr)


# ─── Formatting Helpers ─────────────────────────────────────

def format_amount(amount):
    """Format number as Israeli currency."""
    return f"{amount:,.0f} ₪"


def format_date_hebrew(date_val):
    """Format date in Hebrew."""
    if isinstance(date_val, datetime):
        d = date_val
    elif isinstance(date_val, str):
        try:
            d = datetime.strptime(date_val, "%Y-%m-%d")
        except ValueError:
            return date_val
    else:
        return str(date_val)
    return f"{d.day} ב{HEBREW_MONTHS[d.month]} {d.year}"


def today_hebrew():
    """Get today's date in Hebrew format."""
    return format_date_hebrew(datetime.now())


def sanitize_filename(name):
    """Create a safe filename from Hebrew text."""
    safe = re.sub(r'[\\/*?:"<>|]', "", name)
    safe = safe.replace(" ", "_")
    return safe


def case_type_label(case_type):
    """Get label for case type in legal context."""
    mapping = {
        "צ'ק": "ביצוע צ'ק",
        "פסק דין": "ביצוע פסק דין",
        "שטר": "ביצוע שטר",
    }
    return mapping.get(case_type, f"ביצוע {case_type}")


# ─── Document Builders ──────────────────────────────────────

def add_letterhead(doc):
    """Add law office letterhead."""
    add_rtl_paragraph(doc, "משרד עורכי דין מיטל עזרא חן", bold=True, size=16, color=(0, 51, 102))
    add_rtl_paragraph(doc, "עו\"ד | משפט מסחרי | גבייה | הסכמים", size=10, color=(100, 100, 100), space_after=2)
    add_rtl_paragraph(doc, "טל: 050-699-6911 | דוא\"ל: Meytalezra111@gmail.com", size=10, color=(100, 100, 100), space_after=2)
    add_rtl_paragraph(doc, "www.ezra-legal.co.il", size=10, color=(100, 100, 100), space_after=0)
    add_separator(doc)


def add_signature(doc):
    """Add signature block."""
    add_rtl_paragraph(doc, "")
    add_rtl_paragraph(doc, "בכבוד רב,", size=12)
    add_rtl_paragraph(doc, "")
    add_rtl_paragraph(doc, "עו\"ד מיטל עזרא חן", bold=True, size=12)
    add_rtl_paragraph(doc, "משרד עורכי דין מיטל עזרא חן", size=11, color=(100, 100, 100))


def build_demand_letter_pre(data):
    """Build demand letter BEFORE personal delivery."""
    doc = Document()
    set_document_rtl(doc)

    # Set margins
    for section in doc.sections:
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)

    add_letterhead(doc)

    total = data["principal"] + data["expenses"]

    # Date
    add_rtl_paragraph(doc, today_hebrew(), size=11, space_after=4)

    # Addressee
    add_rtl_paragraph(doc, f"לכבוד: {data['debtor_name']}", bold=True, size=12)
    add_rtl_paragraph(doc, f"ת.ז.: {data['debtor_id']}", size=11)
    add_rtl_paragraph(doc, f"כתובת: {data['debtor_address']}", size=11, space_after=6)

    # Subject
    add_rtl_paragraph(doc, f"הנדון: דרישה לתשלום חוב", bold=True, size=13)
    add_separator(doc)

    # Body
    add_rtl_paragraph(doc, f"א.נ.,", size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        f"הריני לפנות אליך בשם מרשי, {data['client_name']}, בעניין חוב כספי שטרם שולם.",
        size=12)
    add_rtl_paragraph(doc, "")

    ref_text = f"על פי {data['case_type']} מס' {data['reference']}"
    if data.get("debt_date"):
        ref_text += f" מיום {format_date_hebrew(data['debt_date'])}"
    ref_text += f", הנך חב/ה למרשי סך של {format_amount(data['principal'])} (קרן)"
    if data["expenses"] > 0:
        ref_text += f", בתוספת הוצאות בסך {format_amount(data['expenses'])}"
    ref_text += f", ובסה\"כ {format_amount(total)}."
    add_rtl_paragraph(doc, ref_text, size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "הנך נדרש/ת לשלם את מלוא סכום החוב בתוך 30 יום ממועד קבלת מכתב זה.",
        bold=True, size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "אם לא ישולם החוב במועד האמור, אפעל בכל האמצעים העומדים לרשותי על פי דין, "
        "לרבות פתיחת הליכי הוצאה לפועל, וזאת ללא התראה נוספת. "
        "במקרה כזה יתווספו לחוב הוצאות משפטיות, שכר טרחת עורך דין, ריבית והצמדה.",
        size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "מכתב זה מהווה התראה בטרם נקיטת הליכים משפטיים.",
        bold=True, size=12)

    add_signature(doc)
    return doc


def build_demand_letter_post(data):
    """Build demand letter AFTER personal delivery (stronger language, 14-day deadline)."""
    doc = Document()
    set_document_rtl(doc)

    for section in doc.sections:
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)

    add_letterhead(doc)

    total = data["principal"] + data["expenses"]

    # Date
    add_rtl_paragraph(doc, today_hebrew(), size=11, space_after=4)

    # Addressee
    add_rtl_paragraph(doc, f"לכבוד: {data['debtor_name']}", bold=True, size=12)
    add_rtl_paragraph(doc, f"ת.ז.: {data['debtor_id']}", size=11)
    add_rtl_paragraph(doc, f"כתובת: {data['debtor_address']}", size=11, space_after=6)

    # Subject
    add_rtl_paragraph(doc, "הנדון: דרישה אחרונה לתשלום חוב בטרם נקיטת הליכים", bold=True, size=13)
    add_separator(doc)

    add_rtl_paragraph(doc, f"א.נ.,", size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        f"ביום ________ נמסר לך מכתב דרישה מטעם מרשי, {data['client_name']}, "
        f"בעניין חובך בסך {format_amount(total)} "
        f"(קרן: {format_amount(data['principal'])}, הוצאות: {format_amount(data['expenses'])}).",
        size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "למרות שהמכתב נמסר לך במסירה אישית, טרם התקבל כל תשלום או מענה מצדך.",
        bold=True, size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "הריני להודיעך כי אם לא ישולם מלוא החוב בתוך 14 יום ממועד קבלת מכתב זה, "
        "אגיש בקשה לפתיחת תיק בהוצאה לפועל כנגדך, ללא כל התראה נוספת.",
        size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "במקרה של פתיחת הליכים, יתווספו לחובך שכר טרחת עורך דין, אגרות, הוצאות גבייה, "
        "ריבית והצמדה כדין. כמו כן, ייתכן ויוטלו עליך הגבלות שונות בהתאם לחוק ההוצאה לפועל.",
        size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "מכתב זה מהווה התראה אחרונה בטרם נקיטת הליכים.",
        bold=True, size=12, color=(180, 0, 0))

    add_signature(doc)
    return doc


def build_execution_request(data):
    """Build request to open proceedings at the Execution Office."""
    doc = Document()
    set_document_rtl(doc)

    for section in doc.sections:
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)

    total = data["principal"] + data["expenses"]

    # Title
    add_rtl_paragraph(doc, "בקשה לביצוע בהוצאה לפועל", bold=True, size=16,
                      alignment=WD_ALIGN_PARAGRAPH.CENTER, color=(0, 51, 102))
    add_rtl_paragraph(doc, case_type_label(data["case_type"]), bold=True, size=13,
                      alignment=WD_ALIGN_PARAGRAPH.CENTER, color=(0, 51, 102), space_after=4)
    add_separator(doc)

    # Creditor
    add_rtl_paragraph(doc, "פרטי הזוכה (מרשי)", bold=True, size=13, color=(0, 51, 102))
    add_rtl_paragraph(doc, f"שם: {data['client_name']}", size=12)
    add_rtl_paragraph(doc, f"ב\"כ: עו\"ד מיטל עזרא חן", size=12)
    add_rtl_paragraph(doc, f"טלפון ב\"כ: 050-699-6911", size=12, space_after=6)

    # Debtor
    add_rtl_paragraph(doc, "פרטי החייב", bold=True, size=13, color=(0, 51, 102))
    add_rtl_paragraph(doc, f"שם: {data['debtor_name']}", size=12)
    add_rtl_paragraph(doc, f"ת.ז.: {data['debtor_id']}", size=12)
    add_rtl_paragraph(doc, f"כתובת: {data['debtor_address']}", size=12)
    add_rtl_paragraph(doc, f"טלפון: {data.get('debtor_phone', '')}", size=12, space_after=6)

    # Debt details
    add_rtl_paragraph(doc, "פרטי החוב", bold=True, size=13, color=(0, 51, 102))
    add_rtl_paragraph(doc, f"סוג: {data['case_type']}", size=12)
    add_rtl_paragraph(doc, f"מספר: {data['reference']}", size=12)
    if data.get("debt_date"):
        add_rtl_paragraph(doc, f"תאריך: {format_date_hebrew(data['debt_date'])}", size=12)
    add_rtl_paragraph(doc, f"סכום קרן: {format_amount(data['principal'])}", size=12)
    add_rtl_paragraph(doc, f"הוצאות: {format_amount(data['expenses'])}", size=12)
    add_rtl_paragraph(doc, f"סה\"כ לגבייה: {format_amount(total)}", bold=True, size=13, space_after=6)

    add_separator(doc)

    # Declaration
    add_rtl_paragraph(doc, "הצהרה", bold=True, size=13, color=(0, 51, 102))
    add_rtl_paragraph(doc,
        f"אני, עו\"ד מיטל עזרא חן, ב\"כ הזוכה {data['client_name']}, מצהירה בזאת כי "
        f"החוב המפורט לעיל לא שולם, לא בחלקו ולא במלואו, וכי לא הוגשה בגינו בקשה קודמת "
        f"להוצאה לפועל.",
        size=12)
    add_rtl_paragraph(doc, "")

    add_rtl_paragraph(doc,
        "אבקש לפתוח תיק הוצאה לפועל כנגד החייב הנ\"ל ולנקוט בכל האמצעים העומדים "
        "לרשות לשכת ההוצאה לפועל לגביית החוב.",
        size=12)

    # Signature
    add_rtl_paragraph(doc, "")
    add_rtl_paragraph(doc, "")
    add_rtl_paragraph(doc, f"תאריך: {today_hebrew()}", size=12)
    add_rtl_paragraph(doc, "")
    add_rtl_paragraph(doc, "חתימה: _______________", size=12)
    add_rtl_paragraph(doc, "עו\"ד מיטל עזרא חן", bold=True, size=12)

    return doc


# ─── Excel Reader ────────────────────────────────────────────

def read_excel(path):
    """Read debtor data from Excel file."""
    wb = openpyxl.load_workbook(path)
    ws = wb.active

    # Read headers from first row
    headers = []
    for cell in ws[1]:
        headers.append(cell.value)

    # Map Hebrew headers to internal keys
    col_indices = {}
    for idx, header in enumerate(headers):
        if header and header.strip() in COLUMN_MAP:
            col_indices[COLUMN_MAP[header.strip()]] = idx

    # Read data rows
    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:  # Skip empty rows
            continue
        record = {}
        for key, idx in col_indices.items():
            val = row[idx] if idx < len(row) else None
            record[key] = val if val is not None else ""
        # Ensure numeric fields
        record["principal"] = float(record.get("principal", 0) or 0)
        record["expenses"] = float(record.get("expenses", 0) or 0)
        records.append(record)

    return records


# ─── Main ────────────────────────────────────────────────────

DOC_TYPES = {
    "demand_pre": ("מכתב_דרישה", build_demand_letter_pre),
    "demand_post": ("מכתב_דרישה_אחרי_מסירה", build_demand_letter_post),
    "execution": ("בקשה_להוצלפ", build_execution_request),
}


def main():
    parser = argparse.ArgumentParser(description="Generate legal documents from Excel debtor data")
    parser.add_argument("--input", "-i", required=True, help="Path to Excel file with debtor data")
    parser.add_argument("--type", "-t", default="all", choices=["demand_pre", "demand_post", "execution", "all"],
                        help="Document type to generate (default: all)")
    parser.add_argument("--output-dir", "-o", default=DEFAULT_OUTPUT, help="Output directory")
    args = parser.parse_args()

    # Determine which types to generate
    if args.type == "all":
        types_to_generate = list(DOC_TYPES.keys())
    else:
        types_to_generate = [args.type]

    # Read data
    print(f"\n📋 קורא נתונים מ-{os.path.basename(args.input)}...")
    records = read_excel(args.input)
    print(f"   נמצאו {len(records)} רשומות")

    # Create output directory
    os.makedirs(args.output_dir, exist_ok=True)

    # Generate documents
    print(f"\n📝 מייצר מסמכים...")
    start = time.time()
    total_docs = 0
    type_counts = {t: 0 for t in types_to_generate}
    date_str = datetime.now().strftime("%Y-%m-%d")

    for idx, record in enumerate(records, 1):
        debtor = record.get("debtor_name", "unknown")
        status_parts = []

        for doc_type in types_to_generate:
            prefix, builder = DOC_TYPES[doc_type]
            doc = builder(record)
            filename = f"{prefix}_{sanitize_filename(debtor)}_{date_str}.docx"
            filepath = os.path.join(args.output_dir, filename)
            doc.save(filepath)
            total_docs += 1
            type_counts[doc_type] += 1
            status_parts.append("✓")

        types_str = " ".join(status_parts)
        print(f"   [{idx}/{len(records)}] {debtor} — {types_str}")

    elapsed = time.time() - start

    # Summary
    type_labels = {
        "demand_pre": "מכתב דרישה (לפני מסירה)",
        "demand_post": "מכתב דרישה (אחרי מסירה)",
        "execution": "בקשה להוצאה לפועל",
    }

    print(f"\n✅ הושלם! {total_docs} מסמכים נוצרו תוך {elapsed:.1f} שניות")
    print(f"   📁 תיקיית פלט: {args.output_dir}/")
    print()
    for t in types_to_generate:
        print(f"   - {type_counts[t]} × {type_labels[t]}")
    print()


if __name__ == "__main__":
    main()
