#!/usr/bin/env python3
"""
Demo: Collections Document Generator for Law Office
Upload Excel → Preview documents → Download / Send
"""

import io
import os
import zipfile
from datetime import datetime

import openpyxl
import streamlit as st

# ─── Config ──────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

HEBREW_MONTHS = {
    1: "ינואר", 2: "פברואר", 3: "מרץ", 4: "אפריל",
    5: "מאי", 6: "יוני", 7: "יולי", 8: "אוגוסט",
    9: "ספטמבר", 10: "אוקטובר", 11: "נובמבר", 12: "דצמבר",
}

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
    "סטטוס": "status",
}

# Workflow stages with colors and icons
STATUS_PIPELINE = [
    ("חדש", "🆕", "#6c757d"),
    ("מכתב דרישה נשלח", "📨", "#0d6efd"),
    ("מסירה אישית", "🚶", "#fd7e14"),
    ("הוצאה לפועל", "⚖️", "#dc3545"),
    ("שולם", "✅", "#198754"),
]

STATUS_COLORS = {s[0]: s[2] for s in STATUS_PIPELINE}
STATUS_ICONS = {s[0]: s[1] for s in STATUS_PIPELINE}

DOC_TYPES = {
    "demand_pre": "מכתב דרישה (לפני מסירה אישית)",
    "demand_post": "מכתב דרישה (אחרי מסירה אישית)",
    "execution": "בקשה לפתיחת תיק בהוצאה לפועל",
}


# ─── Helpers ─────────────────────────────────────────────────

def format_amount(amount):
    return f"{amount:,.0f} ₪"


def format_date_hebrew(date_val):
    if isinstance(date_val, datetime):
        d = date_val
    elif isinstance(date_val, str):
        try:
            d = datetime.strptime(date_val, "%Y-%m-%d")
        except ValueError:
            return str(date_val)
    else:
        return str(date_val)
    return f"{d.day} ב{HEBREW_MONTHS[d.month]} {d.year}"


def today_hebrew():
    return format_date_hebrew(datetime.now())


def case_type_label(case_type):
    mapping = {"צ'ק": "ביצוע צ'ק", "פסק דין": "ביצוע פסק דין", "שטר": "ביצוע שטר"}
    return mapping.get(case_type, f"ביצוע {case_type}")


# ─── Excel Reader ────────────────────────────────────────────

def read_excel(file_obj):
    """Read debtor data from an Excel file object or path."""
    wb = openpyxl.load_workbook(file_obj)
    ws = wb.active

    headers = [cell.value for cell in ws[1]]
    col_indices = {}
    for idx, header in enumerate(headers):
        if header and header.strip() in COLUMN_MAP:
            col_indices[COLUMN_MAP[header.strip()]] = idx

    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        record = {}
        for key, idx in col_indices.items():
            val = row[idx] if idx < len(row) else None
            record[key] = val if val is not None else ""
        record["principal"] = float(record.get("principal", 0) or 0)
        record["expenses"] = float(record.get("expenses", 0) or 0)
        records.append(record)
    return records


# ─── HTML Document Renderers ────────────────────────────────

DOCUMENT_CSS = """
<style>
.doc-preview {
    background: white;
    border: 1px solid #ddd;
    border-radius: 8px;
    padding: 40px;
    margin: 10px 0;
    font-family: 'David', 'Arial', serif;
    direction: rtl;
    text-align: right;
    max-width: 700px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
}
.doc-preview .letterhead {
    border-bottom: 2px solid #003366;
    padding-bottom: 12px;
    margin-bottom: 20px;
}
.doc-preview .letterhead h2 {
    color: #003366;
    margin: 0;
    font-size: 20px;
}
.doc-preview .letterhead .subtitle {
    color: #666;
    font-size: 13px;
    margin: 4px 0;
}
.doc-preview .letterhead .contact {
    color: #666;
    font-size: 12px;
    direction: ltr;
    text-align: right;
    unicode-bidi: plaintext;
}
.doc-preview .date {
    color: #444;
    font-size: 14px;
    margin: 15px 0;
}
.doc-preview .addressee {
    margin: 10px 0 20px 0;
}
.doc-preview .addressee strong {
    font-size: 15px;
}
.doc-preview .subject {
    font-size: 16px;
    font-weight: bold;
    color: #003366;
    border-bottom: 1px solid #ccc;
    padding-bottom: 8px;
    margin: 20px 0 15px 0;
}
.doc-preview .body p {
    font-size: 14px;
    line-height: 1.8;
    margin: 10px 0;
}
.doc-preview .body .highlight {
    font-weight: bold;
}
.doc-preview .body .warning {
    font-weight: bold;
    color: #b40000;
}
.doc-preview .signature {
    margin-top: 30px;
    font-size: 14px;
}
.doc-preview .signature .name {
    font-weight: bold;
    font-size: 15px;
}
/* Execution request specific */
.doc-preview .form-title {
    text-align: center;
    color: #003366;
    font-size: 20px;
    font-weight: bold;
    margin: 0;
}
.doc-preview .form-subtitle {
    text-align: center;
    color: #003366;
    font-size: 15px;
    font-weight: bold;
    margin: 5px 0 20px 0;
}
.doc-preview .form-section {
    background: #f8f9fa;
    border: 1px solid #e0e0e0;
    border-radius: 6px;
    padding: 15px;
    margin: 12px 0;
}
.doc-preview .form-section h3 {
    color: #003366;
    font-size: 15px;
    margin: 0 0 10px 0;
    border-bottom: 1px solid #ddd;
    padding-bottom: 5px;
}
.doc-preview .form-section .field {
    font-size: 14px;
    margin: 6px 0;
}
.doc-preview .form-section .total {
    font-size: 16px;
    font-weight: bold;
    margin-top: 10px;
}
</style>
"""


def render_demand_pre_html(data):
    total = data["principal"] + data["expenses"]
    debt_date = format_date_hebrew(data["debt_date"]) if data.get("debt_date") else ""
    return f"""
    <div class="doc-preview">
        <div class="letterhead">
            <h2>משרד עורכי דין מיטל עזרא חן</h2>
            <div class="subtitle">עו"ד | משפט מסחרי | גבייה | הסכמים</div>
            <div class="contact">050-699-6911 | Meytalezra111@gmail.com | www.ezra-legal.co.il</div>
        </div>
        <div class="date">{today_hebrew()}</div>
        <div class="addressee">
            <strong>לכבוד: {data['debtor_name']}</strong><br>
            ת.ז.: {data['debtor_id']}<br>
            כתובת: {data['debtor_address']}
        </div>
        <div class="subject">הנדון: דרישה לתשלום חוב</div>
        <div class="body">
            <p>א.נ.,</p>
            <p>הריני לפנות אליך בשם מרשי, <strong>{data['client_name']}</strong>, בעניין חוב כספי שטרם שולם.</p>
            <p>על פי {data['case_type']} מס' {data['reference']} מיום {debt_date},
            הנך חב/ה למרשי סך של <strong>{format_amount(data['principal'])}</strong> (קרן),
            בתוספת הוצאות בסך {format_amount(data['expenses'])},
            ובסה"כ <strong>{format_amount(total)}</strong>.</p>
            <p class="highlight">הנך נדרש/ת לשלם את מלוא סכום החוב בתוך 30 יום ממועד קבלת מכתב זה.</p>
            <p>אם לא ישולם החוב במועד האמור, אפעל בכל האמצעים העומדים לרשותי על פי דין,
            לרבות פתיחת הליכי הוצאה לפועל, וזאת ללא התראה נוספת.
            במקרה כזה יתווספו לחוב הוצאות משפטיות, שכר טרחת עורך דין, ריבית והצמדה.</p>
            <p class="highlight">מכתב זה מהווה התראה בטרם נקיטת הליכים משפטיים.</p>
        </div>
        <div class="signature">
            בכבוד רב,<br><br>
            <span class="name">עו"ד מיטל עזרא חן</span><br>
            <span style="color:#666">משרד עורכי דין מיטל עזרא חן</span>
        </div>
    </div>
    """


def render_demand_post_html(data):
    total = data["principal"] + data["expenses"]
    return f"""
    <div class="doc-preview">
        <div class="letterhead">
            <h2>משרד עורכי דין מיטל עזרא חן</h2>
            <div class="subtitle">עו"ד | משפט מסחרי | גבייה | הסכמים</div>
            <div class="contact">050-699-6911 | Meytalezra111@gmail.com | www.ezra-legal.co.il</div>
        </div>
        <div class="date">{today_hebrew()}</div>
        <div class="addressee">
            <strong>לכבוד: {data['debtor_name']}</strong><br>
            ת.ז.: {data['debtor_id']}<br>
            כתובת: {data['debtor_address']}
        </div>
        <div class="subject">הנדון: דרישה אחרונה לתשלום חוב בטרם נקיטת הליכים</div>
        <div class="body">
            <p>א.נ.,</p>
            <p>ביום ________ נמסר לך מכתב דרישה מטעם מרשי, <strong>{data['client_name']}</strong>,
            בעניין חובך בסך <strong>{format_amount(total)}</strong>
            (קרן: {format_amount(data['principal'])}, הוצאות: {format_amount(data['expenses'])}).</p>
            <p class="highlight">למרות שהמכתב נמסר לך במסירה אישית, טרם התקבל כל תשלום או מענה מצדך.</p>
            <p>הריני להודיעך כי אם לא ישולם מלוא החוב <strong>בתוך 14 יום</strong> ממועד קבלת מכתב זה,
            אגיש בקשה לפתיחת תיק בהוצאה לפועל כנגדך, ללא כל התראה נוספת.</p>
            <p>במקרה של פתיחת הליכים, יתווספו לחובך שכר טרחת עורך דין, אגרות, הוצאות גבייה,
            ריבית והצמדה כדין. כמו כן, ייתכן ויוטלו עליך הגבלות שונות בהתאם לחוק ההוצאה לפועל.</p>
            <p class="warning">מכתב זה מהווה התראה אחרונה בטרם נקיטת הליכים.</p>
        </div>
        <div class="signature">
            בכבוד רב,<br><br>
            <span class="name">עו"ד מיטל עזרא חן</span><br>
            <span style="color:#666">משרד עורכי דין מיטל עזרא חן</span>
        </div>
    </div>
    """


def render_execution_html(data):
    total = data["principal"] + data["expenses"]
    debt_date = format_date_hebrew(data["debt_date"]) if data.get("debt_date") else ""
    return f"""
    <div class="doc-preview">
        <div class="form-title">בקשה לביצוע בהוצאה לפועל</div>
        <div class="form-subtitle">{case_type_label(data['case_type'])}</div>
        <div class="form-section">
            <h3>פרטי הזוכה (מרשי)</h3>
            <div class="field">שם: {data['client_name']}</div>
            <div class="field">ב"כ: עו"ד מיטל עזרא חן</div>
            <div class="field">טלפון ב"כ: 050-699-6911</div>
        </div>
        <div class="form-section">
            <h3>פרטי החייב</h3>
            <div class="field">שם: {data['debtor_name']}</div>
            <div class="field">ת.ז.: {data['debtor_id']}</div>
            <div class="field">כתובת: {data['debtor_address']}</div>
            <div class="field">טלפון: {data.get('debtor_phone', '')}</div>
        </div>
        <div class="form-section">
            <h3>פרטי החוב</h3>
            <div class="field">סוג: {data['case_type']}</div>
            <div class="field">מספר: {data['reference']}</div>
            <div class="field">תאריך: {debt_date}</div>
            <div class="field">סכום קרן: {format_amount(data['principal'])}</div>
            <div class="field">הוצאות: {format_amount(data['expenses'])}</div>
            <div class="total">סה"כ לגבייה: {format_amount(total)}</div>
        </div>
        <div class="form-section">
            <h3>הצהרה</h3>
            <p style="font-size:14px; line-height:1.7; margin:5px 0;">
            אני, עו"ד מיטל עזרא חן, ב"כ הזוכה {data['client_name']}, מצהירה בזאת כי
            החוב המפורט לעיל לא שולם, לא בחלקו ולא במלואו, וכי לא הוגשה בגינו בקשה קודמת
            להוצאה לפועל.</p>
            <p style="font-size:14px; line-height:1.7; margin:5px 0;">
            אבקש לפתוח תיק הוצאה לפועל כנגד החייב הנ"ל ולנקוט בכל האמצעים העומדים
            לרשות לשכת ההוצאה לפועל לגביית החוב.</p>
        </div>
        <div style="margin-top:25px; font-size:14px;">
            תאריך: {today_hebrew()}<br><br>
            חתימה: _______________<br>
            <strong>עו"ד מיטל עזרא חן</strong>
        </div>
    </div>
    """


RENDERERS = {
    "demand_pre": render_demand_pre_html,
    "demand_post": render_demand_post_html,
    "execution": render_execution_html,
}


# ─── Streamlit App ───────────────────────────────────────────

st.set_page_config(
    page_title="מערכת הפקת מסמכים | משרד עזרא חן",
    page_icon="⚖️",
    layout="wide",
)

# Custom CSS
st.markdown("""
<style>
    .stApp { direction: rtl; }
    .main .block-container { max-width: 1100px; }
    h1, h2, h3 { text-align: right; }
    .stDataFrame { direction: ltr; }
    div[data-testid="stMetric"] { direction: rtl; text-align: right; }
    /* Action buttons row */
    .action-btn {
        display: inline-block;
        padding: 10px 24px;
        border-radius: 8px;
        font-size: 15px;
        font-weight: bold;
        margin: 5px;
        cursor: pointer;
        border: none;
        color: white;
    }
    .btn-whatsapp { background: #25D366; }
    .btn-email { background: #4285F4; }
    .btn-disabled { background: #ccc; color: #888; cursor: not-allowed; }
</style>
""", unsafe_allow_html=True)
st.markdown(DOCUMENT_CSS, unsafe_allow_html=True)

# Header
st.title("⚖️ מערכת הפקת מסמכים אוטומטית")
st.markdown("##### משרד עורכי דין מיטל עזרא חן")
st.markdown("---")

# Sidebar: Upload
with st.sidebar:
    st.header("📁 טעינת נתונים")
    uploaded_file = st.file_uploader("העלאת קובץ אקסל", type=["xlsx", "xls"])

    demo_path = os.path.join(SCRIPT_DIR, "data", "debtors_sample.xlsx")
    use_demo = False
    if os.path.exists(demo_path):
        use_demo = st.checkbox("השתמש בנתוני דמו", value=True)

    st.markdown("---")
    st.header("📄 סוג מסמך")
    selected_types = []
    for key, label in DOC_TYPES.items():
        if st.checkbox(label, value=True, key=f"type_{key}"):
            selected_types.append(key)

    st.markdown("---")
    st.header("📤 שליחה")
    st.button("📱 שלח בוואטסאפ", disabled=True, help="יתווסף בקרוב", use_container_width=True)
    st.button("📧 שלח במייל", disabled=True, help="יתווסף בקרוב", use_container_width=True)
    st.button("🖨️ הדפסה", disabled=True, help="יתווסף בקרוב", use_container_width=True)

# Load data
records = None
if uploaded_file:
    records = read_excel(uploaded_file)
elif use_demo and os.path.exists(demo_path):
    records = read_excel(demo_path)

if not records:
    st.info("📋 העלה קובץ אקסל עם נתוני חייבים, או סמן 'השתמש בנתוני דמו'")
    st.stop()

# Pipeline view
st.subheader("📊 סטטוס תיקים")

# Count records per status
status_counts = {}
for r in records:
    s = r.get("status", "חדש")
    status_counts[s] = status_counts.get(s, 0) + 1

# Render pipeline as HTML
pipeline_html = '<div style="display:flex; direction:rtl; gap:8px; margin:10px 0 20px 0; flex-wrap:wrap;">'
for stage_name, icon, color in STATUS_PIPELINE:
    count = status_counts.get(stage_name, 0)
    opacity = "1" if count > 0 else "0.35"
    pipeline_html += f'''
    <div style="flex:1; min-width:140px; background:{color}; color:white; border-radius:10px;
                padding:14px; text-align:center; opacity:{opacity}; position:relative;">
        <div style="font-size:28px;">{icon}</div>
        <div style="font-size:14px; font-weight:bold; margin:4px 0;">{stage_name}</div>
        <div style="font-size:24px; font-weight:bold;">{count}</div>
    </div>'''
pipeline_html += '</div>'
st.markdown(pipeline_html, unsafe_allow_html=True)

# Stats row
col1, col2, col3, col4 = st.columns(4)
total_principal = sum(r["principal"] for r in records)
total_expenses = sum(r["expenses"] for r in records)
active_count = sum(1 for r in records if r.get("status", "חדש") != "שולם")
with col1:
    st.metric("סה\"כ תיקים", len(records))
with col2:
    st.metric("תיקים פעילים", active_count)
with col3:
    st.metric("סה\"כ קרן", format_amount(total_principal))
with col4:
    st.metric("סה\"כ לגבייה", format_amount(total_principal + total_expenses))

st.markdown("---")

# Data table
st.subheader(f"📋 נתוני חייבים")

import pandas as pd
df = pd.DataFrame(records)

# Add status icon
def status_display(row):
    s = row.get("status", "חדש")
    icon = STATUS_ICONS.get(s, "")
    return f"{icon} {s}"

df["status_display"] = df.apply(status_display, axis=1)

display_cols = {
    "status_display": "סטטוס",
    "client_name": "שם לקוח",
    "debtor_name": "שם חייב",
    "principal": "סכום קרן",
    "expenses": "הוצאות",
    "case_type": "סוג תיק",
}
df_display = df[[c for c in display_cols if c in df.columns]].rename(columns=display_cols)
st.dataframe(df_display, use_container_width=True, hide_index=True)

st.markdown("---")

# Generate
if not selected_types:
    st.warning("בחר לפחות סוג מסמך אחד בתפריט הצד")
    st.stop()

generate = st.button("🚀 הפק מסמכים", type="primary", use_container_width=True)

if generate:
    total_docs = len(records) * len(selected_types)
    progress = st.progress(0, text="מייצר מסמכים...")
    generated = 0

    for idx, record in enumerate(records):
        for doc_type in selected_types:
            generated += 1
            progress.progress(generated / total_docs, text=f"מייצר: {record['debtor_name']} — {DOC_TYPES[doc_type]}")

        # Small delay for visual effect
        import time
        time.sleep(0.1)

    progress.progress(1.0, text=f"✅ הושלם! {total_docs} מסמכים נוצרו")
    st.success(f"**{total_docs} מסמכים נוצרו בהצלחה!**")
    st.session_state["generated"] = True

# Show previews
if st.session_state.get("generated"):
    st.markdown("---")
    st.subheader("👁️ תצוגה מקדימה")

    # Debtor selector
    debtor_names = [r["debtor_name"] for r in records]
    selected_debtor = st.selectbox("בחר חייב לתצוגה מקדימה:", debtor_names)
    selected_record = next(r for r in records if r["debtor_name"] == selected_debtor)

    # Show tabs for each document type
    if selected_types:
        tabs = st.tabs([DOC_TYPES[t] for t in selected_types])
        for tab, doc_type in zip(tabs, selected_types):
            with tab:
                html = RENDERERS[doc_type](selected_record)
                st.markdown(html, unsafe_allow_html=True)

    # Download all as ZIP
    st.markdown("---")
    st.subheader("📥 הורדת מסמכים")

    # Import the docx generator
    from generate_documents import DOC_TYPES as DOCX_BUILDERS

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for record in records:
            debtor = record.get("debtor_name", "unknown")
            safe_name = debtor.replace(" ", "_")
            date_str = datetime.now().strftime("%Y-%m-%d")
            for doc_type in selected_types:
                prefix, builder = DOCX_BUILDERS[doc_type]
                doc = builder(record)
                doc_buffer = io.BytesIO()
                doc.save(doc_buffer)
                filename = f"{prefix}_{safe_name}_{date_str}.docx"
                zf.writestr(filename, doc_buffer.getvalue())

    st.download_button(
        label=f"📦 הורד את כל המסמכים ({len(records) * len(selected_types)} קבצים)",
        data=zip_buffer.getvalue(),
        file_name=f"documents_{datetime.now().strftime('%Y-%m-%d')}.zip",
        mime="application/zip",
        use_container_width=True,
    )
