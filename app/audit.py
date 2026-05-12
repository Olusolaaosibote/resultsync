"""
audit.py
Generates the audit report Excel file after a successful transfer.
Documents every action taken — serves as a verifiable paper trail.
"""
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from config import APP_NAME, VERSION


# ── Style Constants ─────────────────────────────────────────────────────────
HEADER_FILL   = PatternFill('solid', fgColor='1A5276')
HEADER_FONT   = Font(bold=True, color='FFFFFF', name='Calibri', size=11)
SECTION_FILL  = PatternFill('solid', fgColor='D6EAF8')
SECTION_FONT  = Font(bold=True, color='1A5276', name='Calibri', size=11)
SUCCESS_FILL  = PatternFill('solid', fgColor='D5F5E3')
WARNING_FILL  = PatternFill('solid', fgColor='FEF9E7')
INFO_FILL     = PatternFill('solid', fgColor='EBF5FB')
NORMAL_FONT   = Font(name='Calibri', size=10)
BOLD_FONT     = Font(bold=True, name='Calibri', size=10)
CENTER        = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT          = Alignment(horizontal='left', vertical='center', wrap_text=True)
THIN_BORDER   = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)


def _cell(ws, row, col, value, font=None, fill=None, align=None, border=None):
    c = ws.cell(row=row, column=col, value=value)
    if font:   c.font      = font
    if fill:   c.fill      = fill
    if align:  c.alignment = align
    if border: c.border    = border
    return c


def _header_row(ws, row, headers, fills=None):
    for col, h in enumerate(headers, start=1):
        fill = fills[col - 1] if fills else HEADER_FILL
        _cell(ws, row, col, h, HEADER_FONT, fill, CENTER, THIN_BORDER)


def _set_col_widths(ws, widths):
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = w


def generate_audit_report(transfer_report: dict,
                           course_meta: dict,
                           raw_filename: str,
                           portal_filename: str,
                           output_path: str) -> None:
    """
    Write the audit report Excel file to output_path.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # remove default sheet

    _build_summary_sheet(wb, transfer_report, course_meta, raw_filename, portal_filename)
    _build_transferred_sheet(wb, transfer_report)
    _build_partial_sheet(wb, transfer_report)
    _build_no_score_sheet(wb, transfer_report)
    _build_not_on_portal_sheet(wb, transfer_report)

    wb.save(output_path)


# ── Sheet Builders ──────────────────────────────────────────────────────────

def _build_summary_sheet(wb, tr, meta, raw_fn, portal_fn):
    ws = wb.create_sheet('Summary')
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells('A1:D1')
    _cell(ws, 1, 1, f'{APP_NAME} — Transfer Audit Report',
          Font(bold=True, size=16, name='Calibri', color='1A5276'), None, CENTER)
    ws.row_dimensions[1].height = 36

    ws.merge_cells('A2:D2')
    _cell(ws, 2, 1, f'Generated: {datetime.now().strftime("%d %B %Y at %H:%M:%S")}',
          Font(size=10, name='Calibri', color='7F8C8D'), None, CENTER)

    # ── Course Info ──
    row = 4
    _cell(ws, row, 1, 'COURSE INFORMATION', BOLD_FONT, SECTION_FILL, LEFT)
    ws.merge_cells(f'A{row}:D{row}')
    row += 1

    course_info = [
        ('Course Code',        meta.get('course_code', 'N/A')),
        ('Course Title',       meta.get('course_title', 'N/A')),
        ('Session',            meta.get('session', 'N/A')),
        ('Raw Sheet File',     raw_fn),
        ('Portal Template',    portal_fn),
        ('Processing Date',    datetime.now().strftime('%d/%m/%Y')),
        ('Processing Time',    datetime.now().strftime('%H:%M:%S')),
        (f'{APP_NAME} Version', VERSION),
    ]
    for label, value in course_info:
        _cell(ws, row, 1, label, BOLD_FONT, None, LEFT, THIN_BORDER)
        ws.merge_cells(f'B{row}:D{row}')
        _cell(ws, row, 2, value, NORMAL_FONT, None, LEFT, THIN_BORDER)
        row += 1

    # ── Transfer Summary ──
    row += 1
    _cell(ws, row, 1, 'TRANSFER SUMMARY', BOLD_FONT, SECTION_FILL, LEFT)
    ws.merge_cells(f'A{row}:D{row}')
    row += 1

    full      = len(tr.get('transferred_full', []))
    ca_only   = len(tr.get('transferred_ca_only', []))
    exam_only = len(tr.get('transferred_exam_only', []))
    no_score  = len(tr.get('no_score_found', []))
    not_on    = len(tr.get('not_on_portal', []))
    total_p   = tr.get('total_portal', 0)
    total_r   = tr.get('total_raw', 0)

    summary_rows = [
        ('Total students on portal template',        total_p,           INFO_FILL),
        ('Total students in raw result sheet',       total_r,           INFO_FILL),
        ('✔ Full transfers (CA + Exam)',              full,              SUCCESS_FILL),
        ('⚠ Partial transfers — CA only',            ca_only,           WARNING_FILL),
        ('⚠ Partial transfers — Exam only',          exam_only,         WARNING_FILL),
        ('✘ Portal students with no score in raw',   no_score,          WARNING_FILL),
        ('ℹ Raw students not registered on portal',  not_on,            INFO_FILL),
    ]

    for label, value, fill in summary_rows:
        _cell(ws, row, 1, label, NORMAL_FONT, fill, LEFT,   THIN_BORDER)
        ws.merge_cells(f'A{row}:C{row}')
        _cell(ws, row, 4, value, BOLD_FONT,   fill, CENTER, THIN_BORDER)
        row += 1

    # ── Disclaimer ──
    row += 2
    ws.merge_cells(f'A{row}:D{row}')
    _cell(ws, row, 1,
          'This report was generated automatically by ResultSync. Scores reflect values '
          'found in the uploaded raw result sheet. The original portal template was not modified.',
          Font(italic=True, size=9, name='Calibri', color='7F8C8D'), None,
          Alignment(horizontal='left', wrap_text=True))
    ws.row_dimensions[row].height = 30

    _set_col_widths(ws, [40, 20, 20, 20])


def _build_transferred_sheet(wb, tr):
    ws = wb.create_sheet('Transferred')
    ws.sheet_view.showGridLines = False

    ws.merge_cells('A1:D1')
    _cell(ws, 1, 1, 'Successfully Transferred Students',
          Font(bold=True, size=13, name='Calibri', color='1A5276'), None, CENTER)
    ws.row_dimensions[1].height = 30

    headers = ['Matric Number', 'CA Score Written', 'Exam Score Written', 'Status']
    _header_row(ws, 2, headers)
    ws.row_dimensions[2].height = 20

    row = 3
    all_transferred = (
        [(r, 'Full Transfer') for r in tr.get('transferred_full', [])] +
        [(r, 'CA Only')       for r in tr.get('transferred_ca_only', [])] +
        [(r, 'Exam Only')     for r in tr.get('transferred_exam_only', [])]
    )

    for record, status in all_transferred:
        fill = SUCCESS_FILL if status == 'Full Transfer' else WARNING_FILL
        _cell(ws, row, 1, record['matric'], NORMAL_FONT, fill, LEFT,   THIN_BORDER)
        _cell(ws, row, 2, record.get('ca',   '—'), NORMAL_FONT, fill, CENTER, THIN_BORDER)
        _cell(ws, row, 3, record.get('exam', '—'), NORMAL_FONT, fill, CENTER, THIN_BORDER)
        _cell(ws, row, 4, status,                  NORMAL_FONT, fill, CENTER, THIN_BORDER)
        row += 1

    if row == 3:
        ws.merge_cells('A3:D3')
        _cell(ws, 3, 1, 'No transfers were made.', NORMAL_FONT, None, CENTER)

    _set_col_widths(ws, [22, 18, 20, 20])


def _build_partial_sheet(wb, tr):
    ws = wb.create_sheet('Partial Transfers')
    ws.sheet_view.showGridLines = False

    ws.merge_cells('A1:D1')
    _cell(ws, 1, 1, 'Partial Transfers (One Score Missing in Raw Sheet)',
          Font(bold=True, size=13, name='Calibri', color='1A5276'), None, CENTER)
    ws.row_dimensions[1].height = 30

    headers = ['Matric Number', 'CA', 'Exam', 'Reason']
    _header_row(ws, 2, headers)

    row = 3
    for record in tr.get('transferred_ca_only', []) + tr.get('transferred_exam_only', []):
        _cell(ws, row, 1, record['matric'],           NORMAL_FONT, WARNING_FILL, LEFT,   THIN_BORDER)
        _cell(ws, row, 2, record.get('ca', '—'),     NORMAL_FONT, WARNING_FILL, CENTER, THIN_BORDER)
        _cell(ws, row, 3, record.get('exam', '—'),   NORMAL_FONT, WARNING_FILL, CENTER, THIN_BORDER)
        _cell(ws, row, 4, record.get('reason', ''),  NORMAL_FONT, WARNING_FILL, LEFT,   THIN_BORDER)
        row += 1

    if row == 3:
        ws.merge_cells('A3:D3')
        _cell(ws, 3, 1, 'No partial transfers.', NORMAL_FONT, None, CENTER)

    _set_col_widths(ws, [22, 10, 10, 45])


def _build_no_score_sheet(wb, tr):
    ws = wb.create_sheet('No Score Found')
    ws.sheet_view.showGridLines = False

    ws.merge_cells('A1:C1')
    _cell(ws, 1, 1, 'Portal Students with No Score in Raw Sheet',
          Font(bold=True, size=13, name='Calibri', color='1A5276'), None, CENTER)
    ws.row_dimensions[1].height = 30

    _header_row(ws, 2, ['Matric Number', 'Row in Portal', 'Note'])

    row = 3
    for record in tr.get('no_score_found', []):
        _cell(ws, row, 1, record['matric'],                    NORMAL_FONT, WARNING_FILL, LEFT,   THIN_BORDER)
        _cell(ws, row, 2, record.get('row', ''),               NORMAL_FONT, WARNING_FILL, CENTER, THIN_BORDER)
        _cell(ws, row, 3, 'Registered on portal but no score found in raw sheet.',
              NORMAL_FONT, WARNING_FILL, LEFT, THIN_BORDER)
        row += 1

    if row == 3:
        ws.merge_cells('A3:C3')
        _cell(ws, 3, 1, 'All portal students had scores in the raw sheet.', NORMAL_FONT, None, CENTER)

    _set_col_widths(ws, [22, 18, 50])


def _build_not_on_portal_sheet(wb, tr):
    ws = wb.create_sheet('Not On Portal')
    ws.sheet_view.showGridLines = False

    ws.merge_cells('A1:D1')
    _cell(ws, 1, 1, 'Raw Sheet Students Not Registered on Portal',
          Font(bold=True, size=13, name='Calibri', color='1A5276'), None, CENTER)
    ws.row_dimensions[1].height = 30

    _header_row(ws, 2, ['Matric Number', 'CA Score', 'Exam Score', 'Note'])

    row = 3
    for record in tr.get('not_on_portal', []):
        _cell(ws, row, 1, record['matric'],           NORMAL_FONT, INFO_FILL, LEFT,   THIN_BORDER)
        _cell(ws, row, 2, record.get('ca',   '—'),   NORMAL_FONT, INFO_FILL, CENTER, THIN_BORDER)
        _cell(ws, row, 3, record.get('exam', '—'),   NORMAL_FONT, INFO_FILL, CENTER, THIN_BORDER)
        _cell(ws, row, 4, 'Wrote exam but not registered on the portal.',
              NORMAL_FONT, INFO_FILL, LEFT, THIN_BORDER)
        row += 1

    if row == 3:
        ws.merge_cells('A3:D3')
        _cell(ws, 3, 1, 'All raw sheet students were found on the portal.', NORMAL_FONT, None, CENTER)

    _set_col_widths(ws, [22, 12, 14, 45])
