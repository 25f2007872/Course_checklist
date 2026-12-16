import io
import os
import streamlit as st
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="Udemy to Excel Checklist", page_icon="✅", layout="centered")

def parse_udemy_html(html_content, fallback_title):
    soup = BeautifulSoup(html_content, "html.parser")

    course_title_el = soup.find("h1")
    course_title = course_title_el.get_text(strip=True) if course_title_el else fallback_title

    items = []
    sections = soup.select('[data-purpose="section-panel"]')

    for s_idx, section in enumerate(sections, start=1):
        sec_title_el = section.select_one('[data-purpose="section-title"]')
        sec_title = sec_title_el.get_text(strip=True) if sec_title_el else f"Section {s_idx}"

        lectures = section.select('[data-purpose="curriculum-item-container"]')
        for lec in lectures:
            lec_title_el = lec.select_one('[data-purpose="item-title"]')
            dur_el = lec.select_one('[data-purpose="item-duration"]')

            lec_title = lec_title_el.get_text(strip=True) if lec_title_el else ""
            duration = dur_el.get_text(strip=True) if dur_el else ""

            if lec_title:
                items.append((sec_title, lec_title, duration))

    return course_title, items

def build_excel_bytes(course_title, items):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Course Checklist"

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    title_font = Font(size=14, bold=True, color="0F172A")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    ws["A1"] = course_title
    ws["A1"].font = title_font

    ws["A2"] = "Completion Progress:"
    ws["A2"].font = Font(bold=True)
    
    total_rows = len(items)
    end_row = total_rows + 4
    ws["B2"] = f'=IFERROR(COUNTIF(D5:D{end_row}, "Done")/COUNTA(B5:B{end_row}), 0)'
    ws["B2"].number_format = "0.0%"
    ws["B2"].font = Font(bold=True, color="16A34A", size=12)

    headers = ["Section", "Lecture Title", "Duration", "Status", "Notes"]
    ws.append([])
    ws.append(headers)

    for col_num in range(1, 6):
        cell = ws.cell(row=4, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")

    for idx, (sec, lec, dur) in enumerate(items, start=5):
        ws.cell(row=idx, column=1, value=sec)
        ws.cell(row=idx, column=2, value=lec)
        ws.cell(row=idx, column=3, value=dur)
        ws.cell(row=idx, column=4, value="Pending")
        ws.cell(row=idx, column=5, value="")

        for col_num in range(1, 6):
            c = ws.cell(row=idx, column=col_num)
            c.border = thin_border
            c.alignment = Alignment(vertical="center", wrap_text=(col_num in [1, 2, 5]))

    dv = DataValidation(type="list", formula1='"Pending,Done"', allow_blank=False)
    ws.add_data_validation(dv)
    if total_rows > 0:
        dv.add(f"D5:D{end_row}")

    column_widths = {"A": 32, "B": 55, "C": 14, "D": 15, "E": 30}
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "A5"

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# --- Web App UI ---
st.title("✅ Udemy to Excel Checklist")
st.write("Turn any Udemy course syllabus into a trackable Excel study sheet.")

with st.expander("📖 How to get your Udemy HTML file (15 seconds)"):
    st.markdown("""
    1. Open your Udemy course page in your browser.
    2. Scroll to **Course content** and click **Expand all sections**.
    3. Press **Ctrl + S** (or **Cmd + S** on Mac) and save as **Webpage, HTML Only**.
    4. Upload that `.html` file below!
    """)

uploaded_file = st.file_uploader("Upload your saved Udemy HTML file", type=["html", "htm"])

if uploaded_file is not None:
    html_text = uploaded_file.getvalue().decode("utf-8", errors="ignore")
    fallback_name = os.path.splitext(uploaded_file.name)[0]
    
    course_title, items = parse_udemy_html(html_text, fallback_name)
    
    if not items:
        st.error("No lectures found! Make sure you clicked **'Expand all sections'** on Udemy before saving the webpage.")
    else:
        st.success(f"Found **{len(items)} lectures** in *{course_title}*!")
        excel_data = build_excel_bytes(course_title, items)
        
        st.download_button(
            label="📥 Download Excel Checklist (.xlsx)",
            data=excel_data,
            file_name=f"{fallback_name}_Checklist.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
