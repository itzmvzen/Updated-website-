# إعداد Google Sheets المطلوب داخل Streamlit Secrets:
# GOOGLE_SHEET_ID = "your_sheet_id"
#
# [gcp_service_account]
# type = "service_account"
# project_id = "..."
# private_key_id = "..."
# private_key = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n"
# client_email = "..."
# client_id = "..."
# auth_uri = "https://accounts.google.com/o/oauth2/auth"
# token_uri = "https://oauth2.googleapis.com/token"
# auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
# client_x509_cert_url = "..."

import io
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm


DATA_FILE = Path("registrations.csv")  # fallback/local backup only
ADMIN_PASSWORD = st.secrets.get("ADMIN_PASSWORD", "1234")

COLUMNS = ["timestamp", "course_code", "course_name", "name", "governorate", "phone"]


@st.cache_resource
def get_google_worksheet():
    """Connect to Google Sheet. Returns None if secrets are not configured."""
    try:
        import gspread
        from google.oauth2.service_account import Credentials

        sheet_id = st.secrets.get("GOOGLE_SHEET_ID", "")
        service_account_info = st.secrets.get("gcp_service_account", None)

        if not sheet_id or service_account_info is None:
            return None

        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        credentials = Credentials.from_service_account_info(
            dict(service_account_info), scopes=scopes
        )
        gc = gspread.authorize(credentials)
        spreadsheet = gc.open_by_key(sheet_id)

        try:
            worksheet = spreadsheet.worksheet("registrations")
        except Exception:
            worksheet = spreadsheet.add_worksheet(
                title="registrations", rows=1000, cols=len(COLUMNS)
            )
            worksheet.append_row(COLUMNS)

        existing_header = worksheet.row_values(1)
        if existing_header != COLUMNS:
            worksheet.update("A1:F1", [COLUMNS])

        return worksheet
    except Exception as e:
        st.error(f"تعذر الاتصال بـ Google Sheets: {e}")
        return None


def get_query_param(name, default=""):
    try:
        value = st.query_params.get(name, default)
    except Exception:
        value = default
    return value or default


def clean_text(value):
    return str(value).strip()


def normalize_name(name):
    name = clean_text(name)
    name = re.sub(r"\s+", " ", name)
    return name


def load_data_local():
    if DATA_FILE.exists():
        return pd.read_csv(DATA_FILE, dtype=str).fillna("")
    return pd.DataFrame(columns=COLUMNS)


def save_local_backup(df):
    df.to_csv(DATA_FILE, index=False, encoding="utf-8-sig")


def load_data():
    worksheet = get_google_worksheet()
    if worksheet is not None:
        records = worksheet.get_all_records()
        df = pd.DataFrame(records, dtype=str)
        for col in COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[COLUMNS].fillna("")

    return load_data_local()


def save_registration(row):
    df = load_data()

    same = df[
        (df["course_code"].astype(str) == str(row["course_code"]))
        & (df["name"].astype(str) == str(row["name"]))
        & (df["governorate"].astype(str) == str(row["governorate"]))
    ]

    if not same.empty:
        return False, "الاسم مسجل قبل كده في نفس الدورة."

    worksheet = get_google_worksheet()
    if worksheet is not None:
        worksheet.append_row([row.get(col, "") for col in COLUMNS], value_input_option="USER_ENTERED")
        return True, "تم التسجيل بنجاح ✅"

    df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    save_local_backup(df)
    return True, "تم التسجيل بنجاح ✅ — تنبيه: Google Sheets غير مفعّل، البيانات محفوظة محليًا فقط."

def set_cell_text(cell, text, bold=False, size=14, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align

    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Traditional Arabic"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Traditional Arabic")
    run._element.rPr.rFonts.set(qn("w:cs"), "Traditional Arabic")

    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_cell_shading(cell, fill="D9E0D6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_borders(cell):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()

    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)

    for edge in ("top", "left", "bottom", "right"):
        tag = "w:" + edge
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)

        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "8")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")


def set_table_rtl(table):
    tbl_pr = table._tbl.tblPr
    bidi_visual = OxmlElement("w:bidiVisual")
    bidi_visual.set(qn("w:val"), "1")
    tbl_pr.append(bidi_visual)


def create_word_file(df, course_name=""):
    doc = Document()

    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.2)
    section.bottom_margin = Cm(1.2)
    section.left_margin = Cm(1.2)
    section.right_margin = Cm(1.2)

    if course_name:
        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = title.add_run(course_name)
        run.bold = True
        run.font.size = Pt(16)
        run.font.name = "Traditional Arabic"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Traditional Arabic")
        run._element.rPr.rFonts.set(qn("w:cs"), "Traditional Arabic")

    # Same order as your sample image: المحافظة | الاسم | م
    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_rtl(table)

    headers = ["المحافظة", "الاسم", "م"]
    widths = [Cm(4.5), Cm(7.5), Cm(2.3)]

    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_text(cell, header, bold=True, size=16)
        set_cell_shading(cell)
        set_cell_borders(cell)
        cell.width = widths[i]

    for index, (_, row) in enumerate(df.iterrows(), start=1):
        cells = table.add_row().cells

        values = [
            row.get("governorate", ""),
            row.get("name", ""),
            f"{index}.",
        ]

        for i, value in enumerate(values):
            size = 16 if i == 1 else 14
            bold = True if i in [1, 2] else False
            set_cell_text(cells[i], value, bold=bold, size=size)
            set_cell_borders(cells[i])
            cells[i].width = widths[i]

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def safe_filename(text):
    text = clean_text(text) or "registrations"
    text = re.sub(r'[\\/:*?"<>|]', "_", text)
    text = re.sub(r"\s+", "_", text)
    return text[:80]


st.set_page_config(page_title="تسجيل الدورات", layout="centered")

st.markdown(
    """
    <style>
    body { direction: rtl; }
    .stTextInput label, .stSelectbox label { direction: rtl; text-align: right; }
    </style>
    """,
    unsafe_allow_html=True,
)

admin_mode = get_query_param("admin", "") == "1"

if not admin_mode:
    st.title("تسجيل بيانات الدورة 📝")

    course_code = get_query_param("course", "224")
    default_course_name = get_query_param("name", "دورة أساسيات الكمبيوتر وبرنامج Word")

    st.info("اكتب اسمك كما تريد ظهوره في الشهادة.")

    with st.form("register_form"):
        course_name = st.text_input("اسم الدورة", value=default_course_name)
        name = st.text_input("الاسم رباعي")
        governorate = st.text_input("المحافظة")
        phone = st.text_input("رقم الهاتف اختياري")
        submitted = st.form_submit_button("تسجيل")

    if submitted:
        name = normalize_name(name)
        governorate = clean_text(governorate)
        phone = clean_text(phone)
        course_name = clean_text(course_name)

        if len(name.split()) < 3:
            st.error("اكتب الاسم ثلاثي أو رباعي على الأقل.")
        elif not governorate:
            st.error("اكتب المحافظة.")
        else:
            row = {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "course_code": course_code,
                "course_name": course_name,
                "name": name,
                "governorate": governorate,
                "phone": phone,
            }

            ok, msg = save_registration(row)
            if ok:
                st.success(msg)
                st.balloons()
            else:
                st.warning(msg)

    st.markdown("---")
    st.caption("لو كتبت الاسم غلط، تواصل مع مسؤول الدورة لتعديله.")

else:
    st.title("صفحة الأدمن 🔐")

    password = st.text_input("كلمة السر", type="password")

    if password != ADMIN_PASSWORD:
        st.warning("اكتب كلمة السر لعرض البيانات.")
        st.stop()

    df = load_data()

    if df.empty:
        st.info("لسه مفيش تسجيلات.")
        st.stop()

    courses = ["كل الدورات"] + sorted(df["course_code"].astype(str).unique().tolist())
    selected_course = st.selectbox("اختار الدورة", courses)

    if selected_course != "كل الدورات":
        view_df = df[df["course_code"].astype(str) == str(selected_course)].copy()
    else:
        view_df = df.copy()

    st.success(f"عدد المسجلين: {len(view_df)}")

    st.dataframe(
        view_df[["course_code", "course_name", "name", "governorate", "phone", "timestamp"]],
        use_container_width=True,
        hide_index=True,
    )

    course_name_for_file = ""
    if len(view_df) > 0:
        course_name_for_file = view_df.iloc[0].get("course_name", "")

    word_bytes = create_word_file(view_df.reset_index(drop=True), course_name_for_file)

    st.download_button(
        "تحميل ملف Word للأسماء",
        data=word_bytes,
        file_name=f"{safe_filename(course_name_for_file or selected_course)}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )

    csv_bytes = view_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")

    st.download_button(
        "تحميل نسخة CSV احتياطي",
        data=csv_bytes,
        file_name=f"{safe_filename(course_name_for_file or selected_course)}.csv",
        mime="text/csv",
    )

    if get_google_worksheet() is not None:
        st.success("البيانات محفوظة في Google Sheets، ولن تضيع عند Restart ✅")
    else:
        st.warning(
            "تنبيه: Google Sheets غير مفعّل حاليًا. البيانات محفوظة داخل ملف على Streamlit Cloud فقط، "
            "وقد تضيع لو التطبيق اتعمله Restart. أضف Secrets الخاصة بـ Google Sheets لتفعيل الحفظ الدائم."
        )
