import io
import re
from datetime import datetime
from pathlib import Path
from urllib.parse import urlencode

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm


DATA_FILE = Path("registrations.csv")
COURSES_FILE = Path("courses.csv")
ADMIN_PASSWORD = st.secrets.get("ADMIN_PASSWORD", "1234")
REG_COLUMNS = ["timestamp", "course_code", "course_name", "name", "governorate", "phone"]
COURSE_COLUMNS = ["course_code", "course_name", "created_at", "status"]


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


@st.cache_resource
def get_google_spreadsheet():
    try:
        import gspread
        from google.oauth2.service_account import Credentials

        sheet_id = st.secrets.get("GOOGLE_SHEET_ID", "")
        service_account_info = st.secrets.get("gcp_service_account", None)
        if not sheet_id or service_account_info is None:
            return None

        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        credentials = Credentials.from_service_account_info(dict(service_account_info), scopes=scopes)
        gc = gspread.authorize(credentials)
        return gc.open_by_key(sheet_id)
    except Exception as e:
        st.error(f"تعذر الاتصال بـ Google Sheets: {e}")
        return None


def get_or_create_worksheet(title, columns):
    spreadsheet = get_google_spreadsheet()
    if spreadsheet is None:
        return None
    try:
        worksheet = spreadsheet.worksheet(title)
    except Exception:
        worksheet = spreadsheet.add_worksheet(title=title, rows=1000, cols=len(columns))
        worksheet.append_row(columns)

    if worksheet.row_values(1) != columns:
        end_col = chr(ord("A") + len(columns) - 1)
        worksheet.update(f"A1:{end_col}1", [columns])
    return worksheet


def load_local_csv(path, columns):
    if path.exists():
        df = pd.read_csv(path, dtype=str).fillna("")
        for col in columns:
            if col not in df.columns:
                df[col] = ""
        return df[columns]
    return pd.DataFrame(columns=columns)


def save_local_csv(df, path):
    df.to_csv(path, index=False, encoding="utf-8-sig")


def load_registrations():
    worksheet = get_or_create_worksheet("registrations", REG_COLUMNS)
    if worksheet is not None:
        df = pd.DataFrame(worksheet.get_all_records(), dtype=str)
        for col in REG_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[REG_COLUMNS].fillna("")
    return load_local_csv(DATA_FILE, REG_COLUMNS)


def load_courses():
    worksheet = get_or_create_worksheet("courses", COURSE_COLUMNS)
    if worksheet is not None:
        df = pd.DataFrame(worksheet.get_all_records(), dtype=str)
        for col in COURSE_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[COURSE_COLUMNS].fillna("")
    return load_local_csv(COURSES_FILE, COURSE_COLUMNS)


def save_course(course_code, course_name):
    course_code = clean_text(course_code)
    course_name = clean_text(course_name)
    if not course_code or not course_name:
        return False, "اكتب كود الدورة واسم الدورة."

    courses_df = load_courses()
    same = courses_df[courses_df["course_code"].astype(str) == str(course_code)]
    row = {
        "course_code": course_code,
        "course_name": course_name,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "status": "open",
    }

    worksheet = get_or_create_worksheet("courses", COURSE_COLUMNS)
    if not same.empty:
        if worksheet is not None:
            sheet_row = int(same.index[0]) + 2
            worksheet.update(f"A{sheet_row}:C{sheet_row}", [[row[c] for c in COURSE_COLUMNS]])
        else:
            courses_df.loc[same.index[0], COURSE_COLUMNS] = [row[c] for c in COURSE_COLUMNS]
            save_local_csv(courses_df, COURSES_FILE)
        return True, "تم تحديث بيانات الدورة ✅"

    if worksheet is not None:
        worksheet.append_row([row[c] for c in COURSE_COLUMNS], value_input_option="USER_ENTERED")
        return True, "تمت إضافة الدورة ✅"

    courses_df = pd.concat([courses_df, pd.DataFrame([row])], ignore_index=True)
    save_local_csv(courses_df, COURSES_FILE)
    return True, "تمت إضافة الدورة ✅"


def get_course_name_by_code(course_code):
    courses_df = load_courses()
    if courses_df.empty:
        return ""
    match = courses_df[courses_df["course_code"].astype(str) == str(course_code)]
    if not match.empty:
        return match.iloc[0].get("course_name", "")
    return ""


def get_course_status_by_code(course_code):
    courses_df = load_courses()
    if courses_df.empty:
        return "closed"
    match = courses_df[courses_df["course_code"].astype(str) == str(course_code)]
    if not match.empty:
        return match.iloc[0].get("status", "open") or "open"
    return "closed"


def set_course_status(course_code, status):
    courses_df = load_courses()
    if courses_df.empty:
        return False, "لا توجد دورات."

    match = courses_df[courses_df["course_code"].astype(str) == str(course_code)]
    if match.empty:
        return False, "كود الدورة غير موجود."

    worksheet = get_or_create_worksheet("courses", COURSE_COLUMNS)
    if worksheet is not None:
        sheet_row = int(match.index[0]) + 2
        values = match.iloc[0].to_dict()
        values["status"] = status
        worksheet.update(f"A{sheet_row}:D{sheet_row}", [[values.get(c, "") for c in COURSE_COLUMNS]])
    else:
        courses_df.loc[match.index[0], "status"] = status
        save_local_csv(courses_df, COURSES_FILE)

    if status == "open":
        return True, "تم فتح التسجيل لهذه الدورة ✅"
    return True, "تم غلق التسجيل لهذه الدورة 🔒"



def save_registration(row):
    df = load_registrations()
    same = df[
        (df["course_code"].astype(str) == str(row["course_code"]))
        & (df["name"].astype(str) == str(row["name"]))
        & (df["governorate"].astype(str) == str(row["governorate"]))
    ]
    if not same.empty:
        return False, "الاسم مسجل قبل كده في نفس الدورة."

    worksheet = get_or_create_worksheet("registrations", REG_COLUMNS)
    if worksheet is not None:
        worksheet.append_row([row.get(col, "") for col in REG_COLUMNS], value_input_option="USER_ENTERED")
        return True, "تم التسجيل بنجاح ✅"

    df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    save_local_csv(df, DATA_FILE)
    return True, "تم التسجيل بنجاح ✅"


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
    tc_pr = cell._tc.get_or_add_tcPr()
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
        values = [row.get("governorate", ""), row.get("name", ""), f"{index}."]
        for i, value in enumerate(values):
            set_cell_text(cells[i], value, bold=(i in [1, 2]), size=(16 if i == 1 else 14))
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


def make_course_link(course_code, course_name):
    base_url = st.secrets.get("APP_BASE_URL", "")
    if not base_url:
        try:
            base_url = st.context.url.split("?")[0]
        except Exception:
            base_url = ""
    query = urlencode({"course": str(course_code), "name": str(course_name)})
    return f"{base_url}?{query}" if base_url else f"?{query}"


st.set_page_config(page_title="تسجيل الدورات", layout="centered")
st.markdown("""
<style>
body { direction: rtl; }
.stTextInput label, .stSelectbox label { direction: rtl; text-align: right; }
</style>
""", unsafe_allow_html=True)

admin_mode = get_query_param("admin", "") == "1"

if not admin_mode:
    st.title("تسجيل بيانات الدورة 📝")
    course_code = clean_text(get_query_param("course", ""))
    course_name = clean_text(get_query_param("name", ""))

    if course_code and not course_name:
        course_name = get_course_name_by_code(course_code)

    if not course_code or not course_name:
        st.error("رابط التسجيل غير صحيح. اطلب رابط الدورة من مسؤول الدورة.")
        st.stop()

    course_status = get_course_status_by_code(course_code)
    if course_status != "open":
        st.error("🔒 التسجيل مغلق لهذه الدورة.")
        st.stop()

    st.info("اكتب اسمك كما تريد ظهوره في الشهادة.")
    st.markdown(f"**اسم الدورة:** {course_name}")
    st.markdown(f"**كود الدورة:** {course_code}")

    with st.form("register_form"):
        name = st.text_input("الاسم رباعي")
        governorate = st.text_input("المحافظة")
        phone = st.text_input("رقم الهاتف اختياري")
        submitted = st.form_submit_button("تسجيل")

    if submitted:
        name = normalize_name(name)
        governorate = clean_text(governorate)
        phone = clean_text(phone)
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
            st.success(msg) if ok else st.warning(msg)
            if ok:
                st.balloons()

    st.markdown("---")
    st.caption("لو كتبت الاسم غلط، تواصل مع مسؤول الدورة لتعديله.")

else:
    st.title("صفحة الأدمن 🔐")
    password = st.text_input("كلمة السر", type="password")
    if password != ADMIN_PASSWORD:
        st.warning("اكتب كلمة السر لعرض البيانات.")
        st.stop()

    st.success("Google Sheets متصل بنجاح ✅") if get_google_spreadsheet() is not None else st.warning("Google Sheets غير مفعّل.")

    st.header("إضافة / تعديل دورة")
    with st.form("course_form"):
        new_course_code = st.text_input("كود الدورة")
        new_course_name = st.text_input("اسم الدورة")
        add_course = st.form_submit_button("حفظ الدورة")

    if add_course:
        ok, msg = save_course(new_course_code, new_course_name)
        st.success(msg) if ok else st.error(msg)

    courses_df = load_courses()
    if not courses_df.empty:
        st.subheader("الدورات المتاحة")
        st.dataframe(courses_df, use_container_width=True, hide_index=True)

        st.subheader("فتح / غلق التسجيل")
        status_course_code = st.selectbox(
            "اختار دورة لتغيير حالة التسجيل",
            courses_df["course_code"].astype(str).tolist(),
            key="status_course_select",
        )
        current_status_row = courses_df[courses_df["course_code"].astype(str) == str(status_course_code)].iloc[0]
        current_status = current_status_row.get("status", "open") or "open"
        st.write(f"الحالة الحالية: {'مفتوح ✅' if current_status == 'open' else 'مغلق 🔒'}")

        col_open, col_close = st.columns(2)
        with col_open:
            if st.button("فتح التسجيل ✅"):
                ok, msg = set_course_status(status_course_code, "open")
                st.success(msg) if ok else st.error(msg)
                st.rerun()
        with col_close:
            if st.button("غلق التسجيل 🔒"):
                ok, msg = set_course_status(status_course_code, "closed")
                st.success(msg) if ok else st.error(msg)
                st.rerun()

        selected_course_code_for_link = st.selectbox(
            "اختار دورة للحصول على رابط التسجيل",
            courses_df["course_code"].astype(str).tolist(),
        )
        selected_course_row = courses_df[courses_df["course_code"].astype(str) == str(selected_course_code_for_link)].iloc[0]
        selected_course_name_for_link = selected_course_row.get("course_name", "")
        course_link = make_course_link(selected_course_code_for_link, selected_course_name_for_link)
        st.text_input("رابط التسجيل لهذه الدورة", value=course_link)
        st.caption("انسخ الرابط وابعته للطلاب. الطالب سيكتب بياناته فقط.")

    st.markdown("---")
    st.header("التسجيلات")
    df = load_registrations()

    if df.empty:
        st.info("لسه مفيش تسجيلات.")
        st.stop()

    courses = ["كل الدورات"] + sorted(df["course_code"].astype(str).unique().tolist())
    selected_course = st.selectbox("اختار الدورة لعرض التسجيلات", courses)

    view_df = df[df["course_code"].astype(str) == str(selected_course)].copy() if selected_course != "كل الدورات" else df.copy()
    st.success(f"عدد المسجلين: {len(view_df)}")
    st.dataframe(view_df[["course_code", "course_name", "name", "governorate", "phone", "timestamp"]], use_container_width=True, hide_index=True)

    course_name_for_file = view_df.iloc[0].get("course_name", "") if len(view_df) > 0 else ""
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
