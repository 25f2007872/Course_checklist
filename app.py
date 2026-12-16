import io
import re
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="CourseCheck - Udemy to Excel", page_icon="✅", layout="centered")

def parse_pasted_syllabus(raw_text):
    lines = [line.strip() for line in raw_text.splitlines() if line.strip()]
    items = []
    current_section = "Course Content"
    
    # Regex patterns to identify Udemy's copied text structure
    section_pattern = re.compile(r"^(Section\s+\d+[:\s-].*)", re.IGNORECASE)
    duration_pattern = re.compile(r"^(\d{1,2}:\d{2}(?::\d{2})?|\d+\s*(?:min|hr|questions?|pages?))$", re.IGNORECASE)
    meta_pattern = re.compile(r"^(\d+\s+lectures?\s*•.*|\d+\s*/\s*\d+\s*\|.*|Expand all sections|Collapse all sections|Course content|Preview|Start|Resources)$", re.IGNORECASE)

    i = 0
    while i < len(lines):
        line = lines[i]

        # Detect Section Headers (e.g., "Section 1: Introduction")
        if section_pattern.match(line):
            current_section = line
            i += 1
            continue

        # Skip Udemy UI noise (e.g., "5 lectures • 24min", "Preview")
        if meta_pattern.match(line) or duration_pattern.match(line):
            i += 1
            continue

        # Check if the next line is a duration (indicates current line is a lecture title)
        next_line = lines[i + 1] if i + 1 < len(lines) else ""
        next_next_line = lines[i + 2] if i + 2 < len(lines) else ""

        if duration_pattern.match(next_line):
            items.append((current_section, line, next_line))
            i += 2
        elif next_line.lower() in ["preview", "start"] and duration_pattern.match(next_next_line):
            items.append((current_section, line, next_next_line))
            i += 3
        else:
            # Fallback for numbered lectures without clear duration lines (e.g., "1. Welcome")
            if re.match(r"^\d+\.\s+.+", line):
                items.append((current_section, line, ""))
            i += 1

    return items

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

def sanitize_filename(name):
    return re.sub(r'[\\/*?:"<>|]', "", name)[:60].strip() or "Udemy_Course"

# --- Web App UI ---
st.title("✅ CourseCheck")
st.write("Turn any Udemy course syllabus into a trackable Excel checklist in 10 seconds.")

st.markdown("""
**How to use:**
1. Open your Udemy course page and click **Expand all sections** under *Course content*.
2. Highlight the syllabus with your mouse (or press **Ctrl + A** to select the whole page) and press **Ctrl + C** (or **Cmd + C** on Mac).
3. Paste it into the box below!
""")

course_title = st.text_input("Course Name (Optional)", placeholder="e.g., 100 Days of Code: Python Bootcamp")
pasted_text = st.text_area("Paste Copied Udemy Syllabus Here", height=250, placeholder="Section 1: Introduction\n1. Welcome to the Course\n03:45...")

if st.button("Generate Excel Checklist", type="primary"):
    if not pasted_text.strip():
        st.warning("Please paste the copied text from your Udemy course page first.")
    else:
        items = parse_pasted_syllabus(pasted_text)
        if not items:
            st.error("Couldn't detect any lectures. Make sure you clicked **'Expand all sections'** before copying the page.")
        else:
            final_title = course_title.strip() or "Udemy Course Checklist"
            st.success(f"Extracted **{len(items)} lectures** across your sections!")
            
            excel_data = build_excel_bytes(final_title, items)
            clean_name = sanitize_filename(final_title)
            
            st.download_button(
                label="📥 Download Excel Checklist (.xlsx)",
                data=excel_data,
                file_name=f"{clean_name}_Checklist.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
