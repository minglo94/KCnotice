"""
fill_docs.py — Generate all activity documents from a single data dict.
Returns a ZIP archive (bytes) containing:
  - 通告.docx
  - 導師簽到.docx
  - 出席紀錄.xlsx
  - FAD8.xlsx
"""

import io
import os
import zipfile
from copy import deepcopy
from datetime import datetime

from docx import Document
import openpyxl

TEMPLATE_DIR = os.path.join(os.path.dirname(__file__), 'template_base')

CHINESE_DIGITS = {
    '0': '零', '1': '一', '2': '二', '3': '三', '4': '四',
    '5': '五', '6': '六', '7': '七', '8': '八', '9': '九',
}
MONTH_NAMES = ['一','二','三','四','五','六','七','八','九','十','十一','十二']
DAY_NAMES = ['星期一','星期二','星期三','星期四','星期五','星期六','星期日']
_CN = ['','一','二','三','四','五','六','七','八','九','十']

def _day_to_chinese(d):
    """Convert day integer 1-31 to Chinese."""
    if d <= 10:
        return _CN[d]
    tens, ones = d // 10, d % 10
    return ('' if tens == 1 else _CN[tens]) + '十' + (_CN[ones] if ones else '')

def num_to_chinese_date(date_str):
    """'2026-05-03' → '二零二六年五月三日'"""
    try:
        dt = datetime.strptime(date_str.strip(), '%Y-%m-%d')
        year_ch = ''.join(CHINESE_DIGITS[c] for c in str(dt.year))
        month_ch = MONTH_NAMES[dt.month - 1]
        day_ch = _day_to_chinese(dt.day)
        return f'{year_ch}年{month_ch}月{day_ch}日'
    except Exception:
        return date_str

def format_recurring_dates(sessions):
    """Format multi-date sessions as DD/MM/YYYY list.
    Appends （星期X） suffix only if all dates share the same weekday."""
    parts = []
    weekdays = set()
    for s in sessions:
        date_str = s.get('date', '')
        if not date_str:
            continue
        try:
            dt = datetime.strptime(date_str.strip(), '%Y-%m-%d')
            parts.append(f'{dt.day:02d}/{dt.month:02d}/{dt.year}')
            weekdays.add(dt.weekday())
        except Exception:
            parts.append(date_str)
    result = ', '.join(parts)
    if len(weekdays) == 1 and parts:
        result += f'（{DAY_NAMES[weekdays.pop()]}）'
    return result

def date_with_weekday(date_str):
    """'2026-05-03' → '2026年5月3日（星期日）'"""
    try:
        dt = datetime.strptime(date_str.strip(), '%Y-%m-%d')
        weekday = DAY_NAMES[dt.weekday()]
        return f'{dt.year}年{dt.month}月{dt.day}日（{weekday}）'
    except Exception:
        return date_str

def _open_template(filename):
    path = os.path.join(TEMPLATE_DIR, filename)
    return Document(path)

def _open_xlsx_template(filename):
    path = os.path.join(TEMPLATE_DIR, filename)
    return openpyxl.load_workbook(path)

def set_para_text(para, text):
    """Replace paragraph text, preserving the first run's formatting."""
    if para.runs:
        para.runs[0].text = text
        for r in para.runs[1:]:
            r.text = ''
    else:
        para.add_run(text)

def set_cell_text(cell, text):
    """Replace cell text, preserving first run's font."""
    font_name, font_size, bold = None, None, None
    if cell.paragraphs and cell.paragraphs[0].runs:
        r0 = cell.paragraphs[0].runs[0]
        font_name = r0.font.name
        font_size = r0.font.size
        bold = r0.bold
    for para in cell.paragraphs:
        for run in para.runs:
            run.text = ''
    if cell.paragraphs[0].runs:
        run = cell.paragraphs[0].runs[0]
    else:
        run = cell.paragraphs[0].add_run()
    run.text = text
    if font_name:
        run.font.name = font_name
    if font_size:
        run.font.size = font_size
    if bold is not None:
        run.bold = bold

def _doc_to_bytes(doc):
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()

def _wb_to_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ---------------------------------------------------------------------------
# Notice generation
# ---------------------------------------------------------------------------

def fill_notice(data):
    """Fill the correct 通告 template and return bytes."""
    sessions = data.get('sessions', [])
    notice_type = data.get('notice_type', 'auto')

    # Select template based on notice_type and number of sessions
    if notice_type == '2':
        tpl = '通告範本2.docx'
    else:
        # notice_type '1' (or legacy): single column
        # 1 date → 通告範本1 (Chinese date), 2+ dates → 通告範本4 (DD/MM/YYYY list)
        if len(sessions) <= 1:
            tpl = '通告範本1.docx'
        else:
            tpl = '通告範本4.docx'

    doc = _open_template(tpl)
    paras = doc.paragraphs
    teacher = data.get('teacher', '')
    activity = data.get('activity_name', '')
    notice_num = data.get('notice_num', '')
    issue_date = data.get('issue_date', '')
    body_text = data.get('body_text', '')
    contact_tel = data.get('contact_tel', '2342-2954')

    # Para[0]: header — update notice number.
    # Run structure: ['\t', '中華基督教會基智中學', '\t', '家長通告', '/202', '5']
    # We find the run containing '家長通告' and rewrite subsequent runs with the new number.
    p0 = paras[0]
    if p0.runs and notice_num:
        for i, r in enumerate(p0.runs):
            if '家長通告' in r.text:
                # Clear '通告' suffix from this run if it has one beyond '家長通告'
                r.text = '家長通告'
                # Overwrite next run with the notice number, clear the rest
                if i + 1 < len(p0.runs):
                    p0.runs[i + 1].text = notice_num
                    for j in range(i + 2, len(p0.runs)):
                        p0.runs[j].text = ''
                else:
                    r.text = f'家長通告{notice_num}'
                break

    # Para[1]: title
    set_para_text(paras[1], f'【{activity}】')

    # Para[5]: body
    if body_text:
        set_para_text(paras[5], body_text)

    # Para[8]: contact
    set_para_text(paras[8], f'如有查詢，歡迎致電{contact_tel} 與{teacher}老師聯絡。')

    # Para[17]: issue date
    if issue_date:
        set_para_text(paras[17], num_to_chinese_date(issue_date))

    # Table
    table = doc.tables[0]

    if tpl in ('通告範本1.docx', '通告範本4.docx'):
        s = sessions[0] if sessions else {}
        set_cell_text(table.rows[0].cells[1], activity)
        if tpl == '通告範本4.docx':
            # Multi-date recurring: list all dates, shared time/location
            set_cell_text(table.rows[1].cells[1], format_recurring_dates(sessions))
        else:
            set_cell_text(table.rows[1].cells[1], date_with_weekday(s.get('date', '')))
        set_cell_text(table.rows[2].cells[1], s.get('time', ''))
        set_cell_text(table.rows[3].cells[1], s.get('location', ''))
        set_cell_text(table.rows[4].cells[1], f'{teacher}老師')
        # row 5 (remarks) — keep default

    else:
        # Two-column templates (範本2 / 範本3)
        # Row 0: activity name in both cols
        set_cell_text(table.rows[0].cells[1], activity)
        if len(table.rows[0].cells) > 2:
            s2_activity = sessions[1].get('activity_name', activity) if len(sessions) > 1 else activity
            set_cell_text(table.rows[0].cells[2], s2_activity)

        s1 = sessions[0] if len(sessions) > 0 else {}
        s2 = sessions[1] if len(sessions) > 1 else {}

        set_cell_text(table.rows[1].cells[1], date_with_weekday(s1.get('date', '')))
        set_cell_text(table.rows[2].cells[1], s1.get('time', ''))
        set_cell_text(table.rows[3].cells[1], s1.get('location', ''))

        if len(table.rows[1].cells) > 2:
            set_cell_text(table.rows[1].cells[2], date_with_weekday(s2.get('date', '')))
        if len(table.rows[2].cells) > 2:
            set_cell_text(table.rows[2].cells[2], s2.get('time', ''))
        if len(table.rows[3].cells) > 2:
            set_cell_text(table.rows[3].cells[2], s2.get('location', ''))

        # Teacher row
        teacher_row_idx = 4
        for ri, row in enumerate(table.rows):
            if row.cells[0].text.strip().startswith('負責老師'):
                teacher_row_idx = ri
                break
        set_cell_text(table.rows[teacher_row_idx].cells[1], f'{teacher}老師')
        if len(table.rows[teacher_row_idx].cells) > 2:
            set_cell_text(table.rows[teacher_row_idx].cells[2], f'{teacher}老師')

    return _doc_to_bytes(doc)


# ---------------------------------------------------------------------------
# Tutor sign-in sheet
# ---------------------------------------------------------------------------

def fill_tutor_signin(data):
    doc = _open_template('導師簽到.docx')
    paras = doc.paragraphs
    activity = data.get('activity_name', '')
    org_name = data.get('org_name', '').strip()
    tutor = org_name if org_name else data.get('tutor_name', data.get('teacher', ''))
    sessions = data.get('sessions', [])

    # Para[3]: tutor name
    set_para_text(paras[3], f'導師姓名/ 機構名稱：{tutor}')
    # Para[4]: activity name
    set_para_text(paras[4], f'          活動名稱：{activity}')

    # Fill session rows in table (rows 1 onwards)
    table = doc.tables[0]
    for i, session in enumerate(sessions):
        row_idx = i + 1  # row 0 is header
        if row_idx >= len(table.rows):
            break
        row = table.rows[row_idx]
        cells = row.cells
        date_display = session.get('date', '')
        try:
            dt = datetime.strptime(date_display.strip(), '%Y-%m-%d')
            date_display = f'{dt.month}/{dt.day}'
        except Exception:
            pass
        if len(cells) > 0:
            set_cell_text(cells[0], date_display)
        if len(cells) > 1:
            set_cell_text(cells[1], session.get('arrive_time', session.get('time', '')))
        if len(cells) > 3:
            set_cell_text(cells[3], session.get('leave_time', ''))

    return _doc_to_bytes(doc)


# ---------------------------------------------------------------------------
# Attendance record
# ---------------------------------------------------------------------------

def fill_attendance(data):
    wb = _open_xlsx_template('出席紀錄.xlsx')
    ws = wb.active
    activity = data.get('activity_name', '')
    teacher = data.get('teacher', '')
    sessions = data.get('sessions', [])
    students = data.get('students', [])

    # A1 and A2
    ws['A1'] = f'課外活動名稱：{activity}'
    ws['A2'] = f'負責老師：{teacher}'

    # Session dates as column headers starting at col E (index 5)
    date_cols = []
    for i, session in enumerate(sessions):
        col = 5 + i  # E=5, F=6 ...
        date_str = session.get('date', '')
        try:
            dt = datetime.strptime(date_str.strip(), '%Y-%m-%d')
            ws.cell(row=3, column=col, value=dt.date())
        except Exception:
            ws.cell(row=3, column=col, value=date_str)
        date_cols.append(col)

    # Student rows starting at row 4
    for i, student in enumerate(students):
        row = 4 + i
        ws.cell(row=row, column=1, value=i + 1)        # 編號
        ws.cell(row=row, column=2, value=student.get('class_name', ''))  # 班級
        ws.cell(row=row, column=3, value=student.get('student_id', ''))  # 學號
        ws.cell(row=row, column=4, value=student.get('name', ''))        # 姓名

    return _wb_to_bytes(wb)


# ---------------------------------------------------------------------------
# FAD8 student learning record
# ---------------------------------------------------------------------------

# FAD8 column 6 = 奬項／表現說明 → the activity CATEGORY (what type of activity)
# FAD8 column 7 = 範疇             → the ACHIEVEMENT description (how the student performed)
CATEGORY_MAP = {
    '1': '校外獎項及重要參與',
    '2': '德育及公民教育',
    '3': '校內及社會服務',
    '4': '體育發展',
    '5': '藝術發展',
    '6': '與工作有關的經驗',
}

def fill_fad8(data):
    wb = _open_xlsx_template('FAD8(25-26).xlsx')
    ws = wb.active
    activity = data.get('activity_name', '')
    teacher = data.get('teacher', '')
    dept = data.get('dept', '電腦科')
    issue_date = data.get('issue_date', '')
    category_num = data.get('fad8_category', '1')
    category_text = CATEGORY_MAP.get(category_num, category_num)  # 奬項/表現說明
    achievement = data.get('fad8_achievement', '積極參與/表現投入')   # 範疇
    students = data.get('students', [])

    # Fill student rows starting at row 6 (rows 1-5 are headers)
    for i, student in enumerate(students):
        row = 6 + i
        ws.cell(row=row, column=1, value=i + 1)
        ws.cell(row=row, column=2, value=student.get('class_name', ''))
        ws.cell(row=row, column=3, value=student.get('student_id', ''))
        ws.cell(row=row, column=4, value=student.get('name', ''))
        ws.cell(row=row, column=5, value=activity)
        ws.cell(row=row, column=6, value=category_text)   # 奬項／表現說明 = category
        ws.cell(row=row, column=7, value=achievement)      # 範疇 = achievement type

    # Footer fields — find them by searching for the label cells
    # Template has: 負責科組 in col F, 負責老師姓名 in col F+offset, 日期 in col F
    # Based on analysis: rows ~30-33 (after student data ends at row 25)
    # We write to specific known positions from template analysis
    # Row 27: "請將此電子版交課外活動委員會..."
    # Row 28: "#老師可運用..." | "請選擇..." | "負責科組："
    # Row 29: row with 負責老師姓名:
    # Row 30: row with 日期:
    # Find footer rows dynamically
    for row in ws.iter_rows(min_row=20):
        for cell in row:
            if cell.value and '負責科組' in str(cell.value):
                # Write dept in next column
                ws.cell(row=cell.row, column=cell.column + 1, value=dept)
            if cell.value and '負責老師姓名' in str(cell.value):
                ws.cell(row=cell.row, column=cell.column + 1, value=teacher)
            if cell.value and str(cell.value).strip() == '日期：':
                ws.cell(row=cell.row, column=cell.column + 1, value=issue_date)

    return _wb_to_bytes(wb)


# ---------------------------------------------------------------------------
# Master function
# ---------------------------------------------------------------------------

def generate_all_docs(data):
    """
    Generate documents and return ZIP bytes.
    data keys:
      activity_name, notice_num, issue_date, teacher,
      tutor_type ('school'|'external'), org_name,
      body_text, contact_tel, notice_type ('auto'|'1'|'2'|'3'),
      sessions: [{'date','time','location','arrive_time','leave_time'},...],
      students: [{'class_name','student_id','name'},...],
      fad8_category: '1'-'6', fad8_achievement, dept
    """
    tutor_type = data.get('tutor_type', 'school')

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('通告.docx', fill_notice(data))
        if tutor_type == 'external':
            zf.writestr('導師簽到.docx', fill_tutor_signin(data))
        zf.writestr('出席紀錄.xlsx', fill_attendance(data))
        zf.writestr('FAD8.xlsx', fill_fad8(data))

    zip_buf.seek(0)
    return zip_buf.read()
