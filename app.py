import io
import re
import zipfile
import xml.etree.ElementTree as ET
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
import gspread
from google.oauth2.credentials import Credentials

st.set_page_config(page_title="Udemy2XL - Study Group Tracker", page_icon="✅", layout="centered")

if "courses" not in st.session_state:
    st.session_state.courses = []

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

def sanitize_sheet_name(name, existing_names):
    clean = re.sub(r'[\\/*?:\[\]]', "", name).strip() or "Course"
    clean = clean[:28]
    candidate = clean
    counter = 2
    while candidate.lower() in [n.lower() for n in existing_names]:
        candidate = f"{clean[:25]} ({counter})"
        counter += 1
    return candidate

def sanitize_filename(name):
    return re.sub(r'[\\/*?:"<>|]', "", name)[:60].strip() or "Udemy2XL_Tracker"

def inject_native_checkboxes_multisheet(xlsx_buffer, sheet_specs):
    in_mem_zip = io.BytesIO()
    proto = "http" + "://"
    MAIN_NS = (proto + "schemas.open xmlformats.org/spreadsheetml/2006/main").replace(" ", "")
    XFPB_NS = (proto + "schemas.micro soft.com").replace(" ", "")
    REL_TYPE = (proto + "schemas.micro soft.com").replace(" ", "")




    feature_bag_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<FeaturePropertyBags xmlns="{XFPB_NS}">
  <bag type="Checkbox"/>
  <bag type="XFControls">
    <bagId k="CellControl">0</bagId>
  </bag>
  <bag type="XFComplement">
    <bagId k="XFControls">1</bagId>
  </bag>
  <bag type="XFComplements" extRef="XFComplementsMapper">
    <a k="MappedFeaturePropertyBags">
      <bagId>2</bagId>
    </a>
  </bag>
</FeaturePropertyBags>'''

    with zipfile.ZipFile(xlsx_buffer, 'r') as zin:
        with zipfile.ZipFile(in_mem_zip, 'w', zipfile.ZIP_DEFLATED) as zout:
            ct_xml = zin.read('[Content_Types].xml').decode('utf-8')
            if 'featurePropertyBag' not in ct_xml:
                override = '<Override PartName="/xl/featurePropertyBags/featurePropertyBag.xml" ContentType="application/vnd.ms-excel.featurepropertybag+xml"/></Types>'
                ct_xml = ct_xml.replace('</Types>', override)
            zout.writestr('[Content_Types].xml', ct_xml.encode('utf-8'))

            rels_xml = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8')
            if 'featurePropertyBag' not in rels_xml:
                rel = f'<Relationship Id="rId999" Type="{REL_TYPE}" Target="featurePropertyBags/featurePropertyBag.xml"/></Relationships>'
                rels_xml = rels_xml.replace('</Relationships>', rel)
            zout.writestr('xl/_rels/workbook.xml.rels', rels_xml.encode('utf-8'))

            zout.writestr('xl/featurePropertyBags/featurePropertyBag.xml', feature_bag_xml.encode('utf-8'))

            styles_xml = zin.read('xl/styles.xml').decode('utf-8')
            ET.register_namespace('', MAIN_NS)
            ET.register_namespace('xfpb', XFPB_NS)
            root = ET.fromstring(styles_xml)
            
            cellXfs = root.find(f'{{{MAIN_NS}}}cellXfs')
            if cellXfs is None:
                for elem in root.iter():
                    if elem.tag.endswith('cellXfs'):
                        cellXfs = elem
                        break

            existing_xfs = list(cellXfs)
            checkbox_xf_idx = len(existing_xfs)
            
            new_xf = ET.Element(f'{{{MAIN_NS}}}xf', {
                'numFmtId': '0', 'fontId': '0', 'fillId': '0', 'borderId': '1', 'xfId': '0', 'applyAlignment': '1'
            })
            ET.SubElement(new_xf, f'{{{MAIN_NS}}}alignment', {
                'horizontal': 'center', 'vertical': 'center'
            })
            extLst = ET.SubElement(new_xf, f'{{{MAIN_NS}}}extLst')
            ext = ET.SubElement(extLst, f'{{{MAIN_NS}}}ext', {
                'uri': '{C7286773-470A-42A8-94C5-96B5CB345126}'
            })
            ET.SubElement(ext, f'{{{XFPB_NS}}}xfComplement', {'i': '0'})
            
            cellXfs.append(new_xf)
            cellXfs.attrib['count'] = str(checkbox_xf_idx + 1)
            zout.writestr('xl/styles.xml', ET.tostring(root, encoding='utf-8', xml_declaration=True))

            for sheet_path, (start_col_idx, end_col_idx, start_row, end_row) in sheet_specs.items():
                if sheet_path in zin.namelist():
                    sheet_xml = zin.read(sheet_path).decode('utf-8')
                    s_root = ET.fromstring(sheet_xml)
                    target_cols = {get_column_letter(c) for c in range(start_col_idx, end_col_idx + 1)}
                    
                    for c_el in s_root.iter():
                        if c_el.tag.endswith('}c') or c_el.tag == 'c':
                            coord = c_el.attrib.get('r', '')
                            col_part = ''.join(filter(str.isalpha, coord))
                            row_digits = ''.join(filter(str.isdigit, coord))
                            if row_digits:
                                row_part = int(row_digits)
                                if col_part in target_cols and start_row <= row_part <= end_row:
                                    c_el.attrib['s'] = str(checkbox_xf_idx)

                    zout.writestr(sheet_path, ET.tostring(s_root, encoding='utf-8', xml_declaration=True))

            handled = {
                '[Content_Types].xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml'
            }.union(set(sheet_specs.keys()))
            
            for item in zin.infolist():
                if item.filename not in handled:
                    zout.writestr(item, zin.read(item.filename))

    in_mem_zip.seek(0)
    return in_mem_zip

def build_multicourse_workbook(courses, students):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(name="Arial", size=11, bold=True, color="000000")
    header_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    progress_label_font = Font(name="Arial", size=10, bold=True, color="334155")
    progress_pct_font = Font(name="Arial", size=11, bold=True, color="16A34A")
    progress_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    body_font = Font(name="Arial", size=10, color="000000")
    
    thin_side = Side(style="thin", color="E2E8F0")
    header_bottom = Side(style="medium", color="CBD5E1")
    
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=header_bottom)

    sheet_specs = {}
    used_names = []

    for idx, course in enumerate(courses, start=1):
        sheet_title = sanitize_sheet_name(course["title"], used_names)
        used_names.append(sheet_title)
        ws = wb.create_sheet(title=sheet_title)

        items = course["items"]
        total_items = len(items)
        start_row = 3
        end_row = total_items + 2

        ws.row_dimensions[1].height = 24
        for c_i in range(1, 5 + len(students)):
            cell = ws.cell(row=1, column=c_i)
            cell.fill = progress_fill
            cell.border = cell_border

        ws.cell(row=1, column=2, value="Total Completion:").font = progress_label_font
        ws.cell(row=1, column=2).alignment = Alignment(horizontal="right", vertical="center")

        for s_offset in range(len(students)):
            col_idx = 5 + s_offset
            col_letter = get_column_letter(col_idx)
            pct_cell = ws.cell(
                row=1,
                column=col_idx,
                value=f"=IFERROR(COUNTIF({col_letter}{start_row}:{col_letter}{end_row}, TRUE)/COUNTA(B{start_row}:B{end_row}), 0)"
            )
            pct_cell.number_format = "0.0%"
            pct_cell.font = progress_pct_font
            pct_cell.alignment = Alignment(horizontal="center", vertical="center")

        headers = ["Section", "Title", "Time", "Week"] + students
        ws.row_dimensions[2].height = 24

        for col_idx, text in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col_idx, value=text)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = Alignment(
                horizontal="center" if col_idx in [1, 4] or col_idx >= 5 else "left",
                vertical="center"
            )

        for row_idx, (sec_num, title, duration) in enumerate(items, start=start_row):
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

            for s_offset in range(len(students)):
                col_idx = 5 + s_offset
                c_chk = ws.cell(row=row_idx, column=col_idx, value=False)
                c_chk.font = body_font
                c_chk.alignment = Alignment(horizontal="center", vertical="center")
                c_chk.border = cell_border

        if total_items > 0 and len(students) > 0:
            s_col = get_column_letter(5)
            e_col = get_column_letter(4 + len(students))
            green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
            ws.conditional_formatting.add(
                f"{s_col}{start_row}:{e_col}{end_row}",
                CellIsRule(operator="equal", formula=["TRUE"], stopIfTrue=True, fill=green_fill)
            )
            sheet_specs[f"xl/worksheets/sheet{idx}.xml"] = (5, 4 + len(students), start_row, end_row)

        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 68
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 10
        for s_offset in range(len(students)):
            col_letter = get_column_letter(5 + s_offset)
            ws.column_dimensions[col_letter].width = 14

        ws.freeze_panes = "A3"

    raw_output = io.BytesIO()
    wb.save(raw_output)
    raw_output.seek(0)

    if sheet_specs:
        return inject_native_checkboxes_multisheet(raw_output, sheet_specs)
    return raw_output

def create_google_sheet(workbook_title, courses, students, access_token):
    creds = Credentials(token=access_token)
    gc = gspread.authorize(creds)
    sh = gc.create(workbook_title)

    used_names = []
    requests = []

    for idx, course in enumerate(courses):
        sheet_title = sanitize_sheet_name(course["title"], used_names)
        used_names.append(sheet_title)
        items = course["items"]
        total_items = len(items)
        start_row = 3
        end_row = total_items + 2

        if idx == 0:
            ws = sh.sheet1
            ws.update_title(sheet_title)
        else:
            ws = sh.add_worksheet(title=sheet_title, rows=max(end_row + 5, 20), cols=4 + len(students))

        # Build rows in memory for batch update
        row1 = ["", "Total Completion:", "", ""]
        for s_offset in range(len(students)):
            col_letter = get_column_letter(5 + s_offset)
            row1.append(f"=IFERROR(COUNTIF({col_letter}{start_row}:{col_letter}{end_row}, TRUE)/COUNTA(B{start_row}:B{end_row}), 0)")

        row2 = ["Section", "Title", "Time", "Week"] + students
        rows_data = [row1, row2]

        for sec_num, title, duration in items:
            rows_data.append([sec_num, title, duration, ""] + [False] * len(students))

        ws.update(range_name=f"A1:{get_column_letter(4 + len(students))}{end_row}", values=rows_data, value_input_option="USER_ENTERED")

        sheet_id = ws.id
        total_cols = 4 + len(students)

        # Native Checkboxes + Percentage Format + Freeze Header Rows
        requests.extend([
            {
                "setDataValidation": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 2,
                        "endRowIndex": end_row,
                        "startColumnIndex": 4,
                        "endColumnIndex": total_cols
                    },
                    "rule": {"condition": {"type": "BOOLEAN"}, "showCustomUi": True}
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 0,
                        "endRowIndex": 1,
                        "startColumnIndex": 4,
                        "endColumnIndex": total_cols
                    },
                    "cell": {"userEnteredFormat": {"numberFormat": {"type": "PERCENT", "pattern": "0.0%"}, "textFormat": {"bold": True}}},
                    "fields": "userEnteredFormat(numberFormat,textFormat)"
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": 2,
                        "startColumnIndex": 0,
                        "endColumnIndex": total_cols
                    },
                    "cell": {"userEnteredFormat": {"backgroundColor": {"red": 0.95, "green": 0.96, "blue": 0.98}, "textFormat": {"bold": True}}},
                    "fields": "userEnteredFormat(backgroundColor,textFormat)"
                }
            },
            {
                "updateSheetProperties": {
                    "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 2}},
                    "fields": "gridProperties.frozenRowCount"
                }
            }
        ])

    if requests:
        sh.batch_update({"requests": requests})

    return sh.url

# ================= WEB APP UI =================
st.title("✅ Udemy2XL")
st.write("Build a multi-tab study checklist with live completion percentages and clickable checkboxes.")

platform = st.radio(
    "Choose your destination:",
    [
        "📊 Microsoft Excel (.xlsx)",
        "📄 Apple Pages (.xlsx)",
        "🟢 Google Sheets (Direct OAuth)"
    ],
    horizontal=True
)

col1, col2 = st.columns(2)
with col1:
    workbook_name = st.text_input("Workbook Filename", value="Udemy2XL_Study_Plan")
with col2:
    students_input = st.text_input("Student Names (comma-separated)", value="Preethy, Mazen")

st.divider()

st.subheader("1. Add Courses as Tabs")
st.caption("On Udemy, click **Expand all sections**, press **Ctrl+A** then **Ctrl+C**, and paste below.")

with st.form("add_course_form", clear_on_submit=True):
    tab_title = st.text_input("Course Tab Name", placeholder="e.g., React Bootcamp (max 28 chars)")
    pasted_text = st.text_area("Paste Copied Udemy Syllabus", height=180, placeholder="Section 1: Introduction\n1. Welcome to the Course\n03:45...")
    submitted = st.form_submit_button("➕ Add Course Tab", type="secondary")

    if submitted:
        if not pasted_text.strip():
            st.warning("Please paste the copied Udemy syllabus before adding.")
        else:
            items = parse_pasted_syllabus(pasted_text)
            if not items:
                st.error("No lectures detected! Make sure you clicked **'Expand all sections'** on Udemy before copying.")
            else:
                default_name = f"Course {len(st.session_state.courses) + 1}"
                final_tab_name = tab_title.strip() or default_name
                st.session_state.courses.append({"title": final_tab_name, "items": items})
                st.success(f"Added tab **{final_tab_name}** ({len(items)} lectures)!")

if st.session_state.courses:
    st.subheader(f"2. Ready to Export ({len(st.session_state.courses)} Course Tab{'s' if len(st.session_state.courses) > 1 else ''})")
    
    for i, c in enumerate(st.session_state.courses):
        c_col1, c_col2 = st.columns([4, 1])
        with c_col1:
            st.markdown(f"📑 **{c['title']}** — *{len(c['items'])} items*")
        with c_col2:
            if st.button("Remove", key=f"del_{i}"):
                st.session_state.courses.pop(i)
                st.rerun()

    students = [s.strip() for s in students_input.split(",") if s.strip()] or ["Student 1"]
    clean_filename = sanitize_filename(workbook_name)

    if "Google Sheets" in platform:
        if not getattr(st.user, "is_logged_in", False):
            st.info("Sign in with Google to create this multi-tab checklist directly inside your Google Drive.")
            if st.button("🔐 Sign in with Google", type="primary"):
                st.login("google")
        else:
            st.success(f"Signed in as **{st.user.email}**")
            if st.button("🚀 Create Live Google Sheet", type="primary"):
                with st.spinner("Creating multi-tab Google Sheet with checkboxes..."):
                    try:
                        token = st.user.tokens.get("access") if hasattr(st.user, "tokens") else None
                        if not token:
                            st.error("Access token unavailable. Check your Streamlit OAuth secrets configuration.")
                        else:
                            sheet_url = create_google_sheet(clean_filename, st.session_state.courses, students, token)
                            st.success("Google Sheet created successfully!")
                            st.link_button("🟢 Open Your New Google Sheet", sheet_url, type="primary")
                    except Exception as e:
                        st.error(f"Failed to create Google Sheet: {e}")

            if st.button("Log out of Google"):
                st.logout()
    else:
        file_data = build_multicourse_workbook(st.session_state.courses, students)
        is_pages = "Pages" in platform
        btn_label = "📥 Download Multi-Tab File for Apple Pages (.xlsx)" if is_pages else "📥 Download Multi-Tab Excel File (.xlsx)"
        suffix = "Pages" if is_pages else "Excel"

        st.download_button(
            label=btn_label,
            data=file_data,
            file_name=f"{clean_filename}_{suffix}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

    if st.button("🗑️ Clear All Courses"):
        st.session_state.courses = []
        st.rerun()
