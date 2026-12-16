import io
import re
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

st.set_page_config(page_title="CourseCheck - Study Group Tracker", page_icon="✅", layout="centered")

def parse_pasted_syllabus(raw_text):
    lines = [line.strip() for line in raw_text.splitlines() if line.strip()]
    items = []
    current_sec_num = "1"
    
    section_pattern = re.compile(r"^Section\s+(\d+)[:\s-]*(.*)", re.IGNORECASE)
    duration_pattern = re.compile(r"^(\d{1,2}:\d{2}(?::\d{2})?|\d+\s*hr\s*\d+\s*min|\d+\s*(?:min|hr|questions?|pages?))$", re.IGNORECASE)
    meta_pattern = re.compile(r"^(\d+\s+lectures?\s*•.*|\d+\s*/\s*\d+\s*\|.*|Expand all sections|Collapse all sections|Course content|Preview|Start|Resources)$", re.IGNORECASE)

    i = 0
    while i < len(lines):
        line = lines[i]

        sec_match = section_pattern.match(line)
        if sec_match:
            current_sec_num = sec_match.group(1)
            i += 1
            continue

        if meta_pattern.match(line) or duration_pattern.match(line):
            i += 1
            continue

        next_line = lines[i + 1] if i + 1 < len(lines) else ""
        next_next_line = lines[i + 2] if i + 2 < len(lines) else ""

        if duration_pattern.match(next_line):
            items.append((int(current_sec_num), line, next_line))
            i += 2
        elif next_line.lower() in ["preview", "start"] and duration_pattern.match(next_next_line):
            items.append((int(current_sec_num), line, next_next_line))
            i += 3
        else:
            if re.match(r"^\d+\.\s+.+", line):
                items.append((int(current_sec_num), line, ""))
            i += 1

    return items

def build_group_excel(items, students):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Study Tracker"

    header_font = Font(name="Arial", size=11, bold=True, color="000000")
    header_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    body_font = Font(name="Arial", size=10, color="000000")
    
    thin_side = Side(style="thin", color="E2E8F0")
    header_bottom = Side(style="medium", color="CBD5E1")
    
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=header_bottom)

    # Row 1: Headers (Section, Title, Time, Week, + Student Names)
    headers = ["Section", "Title", "Time", "Week"] + students
    ws.append(headers)
    ws.row_dimensions[1].height = 24

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = header_border
        cell.alignment = Alignment(
            horizontal="center" if col_idx in [1, 4] or col_idx >= 5 else "left",
            vertical="center"
        )

    # Populate Rows starting at Row 2
    for row_idx, (sec_num, title, duration) in enumerate(items, start=2):
        ws.row_dimensions[row_idx].height = 20

        c_sec = ws.cell(row=row_idx, column=1, value=sec_num)
        c_sec.font = body_font
        c_sec.alignment = Alignment(horizontal="right", vertical="center")
        c_sec.border = cell_border

        c_title = ws.cell(row=row_idx, column=2, value=title)
        c_title.font = body_font
        c_title.alignment = Alignment(horizontal="left", vertical="center")
        c_title.border = cell_border

        c_time = ws.cell(row=row_idx, column=3, value=duration)
        c_time.font = body_font
        c_time.alignment = Alignment(horizontal="left", vertical="center")
        c_time.border = cell_border

        c_week = ws.cell(row=row_idx, column=4, value="")
        c_week.font = body_font
        c_week.alignment = Alignment(horizontal="center", vertical="center")
        c_week.border = cell_border

        # Student Checkbox Columns (Boolean FALSE converts cleanly to Checkboxes)
        for s_offset in range(len(students)):
            col_idx = 5 + s_offset
            c_chk = ws.cell(row=row_idx, column=col_idx, value=False)
            c_chk.font = body_font
            c_chk.alignment = Alignment(horizontal="center", vertical="center")
            c_chk.border = cell_border

    # Highlight checked (TRUE) cells in soft green automatically
    if len(items) > 0 and len(students) > 0:
        start_col = get_column_letter(5)
        end_col = get_column_letter(4 + len(students))
        end_row = len(items) + 1
        green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        green_font = Font(name="Arial", size=10, bold=True, color="166534")
        ws.conditional_formatting.add(
            f"{start_col}2:{end_col}{end_row}",
            CellIsRule(operator="equal", formula=["TRUE"], stopIfTrue=True, fill=green_fill, font=green_font)
        )

    # Set Column Widths
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 68
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 10
    for s_offset in range(len(students)):
        col_letter = get_column_letter(5 + s_offset)
        ws.column_dimensions[col_letter].width = 14

    ws.freeze_panes = "A2"

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

def sanitize_filename(name):
    return re.sub(r'[\\/*?:"<>|]', "", name)[:60].strip() or "Udemy_Study_Tracker"

# --- Web App UI ---
st.title("✅ CourseCheck Group Tracker")
st.write("Generate a multi-student checklist from any Udemy course.")

st.markdown("""
**How to use:**
1. Open your Udemy course page and click **Expand all sections** under *Course content*.
2. Press **Ctrl + A** (or **Cmd + A** on Mac) and **Ctrl + C** (or **Cmd + C**).
3. Enter your study group names and paste the syllabus below!
""")

col1, col2 = st.columns(2)
with col1:
    course_title = st.text_input("Course Name (for filename)", placeholder="e.g., Full Stack Bootcamp")
with col2:
    students_input = st.text_input("Student Names (comma-separated)", value="Preethy, Mazen")

pasted_text = st.text_area("Paste Copied Udemy Syllabus Here", height=240, placeholder="Section 1: Introduction\n1. Welcome to the Course\n03:45...")

if st.button("Generate Excel Checklist", type="primary"):
    if not pasted_text.strip():
        st.warning("Please paste the copied text from your Udemy course page first.")
    else:
        students = [s.strip() for s in students_input.split(",") if s.strip()]
        if not students:
            students = ["Student 1"]

        items = parse_pasted_syllabus(pasted_text)
        if not items:
            st.error("Couldn't detect any lectures. Make sure you clicked **'Expand all sections'** before copying.")
        else:
            st.success(f"Extracted **{len(items)} items** with tracking columns for: **{', '.join(students)}**!")
            excel_data = build_group_excel(items, students)
            clean_name = sanitize_filename(course_title)
            
            st.download_button(
                label="📥 Download Checklist (.xlsx)",
                data=excel_data,
                file_name=f"{clean_name}_Tracker.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
            st.caption("💡 **Tip for clickable checkboxes:** Highlight the student columns and click **Insert → Checkbox** in Excel 365 or Google Sheets.")
