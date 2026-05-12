"""
parser.py
Reads Excel, Word (.docx), and PDF files.
All formats are converted to a uniform list-of-rows structure,
then the same fuzzy column detection and data extraction logic runs.
"""
import re
import openpyxl
from rapidfuzz import fuzz
from config import (
    MATRIC_PATTERNS, CA_PATTERNS, EXAM_PATTERNS,
    FUZZY_THRESHOLD, FUZZY_SUGGEST_THRESHOLD, HEADER_SEARCH_LIMIT
)


# ── Text Normalisation ──────────────────────────────────────────────────────

def normalise(text) -> str:
    if text is None:
        return ''
    text = str(text).strip().lower()
    text = re.sub(r'[^a-z0-9\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text


def matric_to_str(value) -> str:
    if value is None:
        return ''
    s = str(value).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return s


# ── Fuzzy Column Matching ───────────────────────────────────────────────────

def match_against_patterns(header: str, patterns: list) -> int:
    h = normalise(header)
    if not h:
        return 0
    if len(h) > 50:
        return 0
    best = 0
    for pattern in patterns:
        p = normalise(pattern)
        if len(p) <= 3 or len(h) <= 3:
            score = 100 if h == p else fuzz.ratio(h, p)
        else:
            score = max(
                fuzz.ratio(h, p),
                fuzz.partial_ratio(h, p),
                fuzz.token_sort_ratio(h, p)
            )
        if score > best:
            best = score
    return best


def identify_columns(row_values: list) -> dict:
    results = {}
    for col_idx, cell in enumerate(row_values):
        if not cell or str(cell).strip() in ('None', ''):
            continue
        cell_str = str(cell)
        for target, patterns in [('matric', MATRIC_PATTERNS),
                                   ('ca',     CA_PATTERNS),
                                   ('exam',   EXAM_PATTERNS)]:
            score = match_against_patterns(cell_str, patterns)
            if score >= FUZZY_SUGGEST_THRESHOLD:
                if target not in results or score > results[target]['score']:
                    results[target] = {
                        'col': col_idx,
                        'score': score,
                        'header': cell_str.strip()
                    }
    return results


# ── Unified Row-Based Parser ────────────────────────────────────────────────

def find_header_in_rows(rows: list) -> tuple:
    """
    Given a list of rows (each row is a list of cell values),
    find the header row and column positions.
    Returns (header_row_idx_0based, confident_cols, suggestion_cols)
    """
    for row_idx, row in enumerate(rows[:HEADER_SEARCH_LIMIT]):
        non_empty = [c for c in row if c is not None and str(c).strip() not in ('', 'None')]
        if len(non_empty) < 2:
            continue

        col_info = identify_columns(list(row))

        confident   = {k: v for k, v in col_info.items() if v['score'] >= FUZZY_THRESHOLD}
        suggestions = {k: v for k, v in col_info.items() if v['score'] < FUZZY_THRESHOLD}

        has_matric = 'matric' in confident
        has_scores = 'ca' in confident or 'exam' in confident
        if not has_matric or not has_scores:
            continue

        # Ensure no column collision
        used_cols = set()
        collision = False
        for key in ['matric', 'ca', 'exam']:
            if key in confident:
                col = confident[key]['col']
                if col in used_cols:
                    collision = True
                    break
                used_cols.add(col)
        if collision:
            continue

        return row_idx, confident, suggestions

    return None, {}, {}


def extract_data_from_rows(rows: list, header_idx: int, col_info: dict) -> list:
    """
    Extract student records from rows below the header.
    Returns list of dicts: {matric, ca, exam, row}
    Row numbers here are 1-based to match Excel convention.
    """
    records = []
    matric_col = col_info.get('matric', {}).get('col')
    ca_col     = col_info.get('ca',     {}).get('col')
    exam_col   = col_info.get('exam',   {}).get('col')

    if matric_col is None:
        return records

    for i, row in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        if all(c is None or str(c).strip() in ('', 'None') for c in row):
            continue

        matric = matric_to_str(row[matric_col]) if matric_col < len(row) else ''
        if not matric or matric in ('None', 'nan'):
            continue

        # Skip summary/label rows
        if sum(c.isdigit() for c in matric) == 0 or len(matric) > 20:
            continue

        ca   = row[ca_col]   if (ca_col   is not None and ca_col   < len(row)) else None
        exam = row[exam_col] if (exam_col is not None and exam_col < len(row)) else None

        if isinstance(ca,   str) and ca.strip()   in ('', 'None', 'nan'): ca   = None
        if isinstance(exam, str) and exam.strip() in ('', 'None', 'nan'): exam = None

        records.append({'matric': matric, 'ca': ca, 'exam': exam, 'row': i})

    return records


def _extract_meta_from_rows(rows: list, header_idx: int) -> dict:
    meta = {'course_code': '', 'course_title': '', 'session': ''}
    patterns = {
        'session':      re.compile(r'session\s*[:\-]\s*[\-]?\s*(.+)', re.I),
        'course_code':  re.compile(r'course\s*code\s*[:\-]\s*(\w+\s*\w+)', re.I),
        'course_title': re.compile(r'course\s*title\s*[:\-]\s*(.+)', re.I),
    }
    try:
        for row in rows[:header_idx]:
            for cell in row:
                if not cell:
                    continue
                cell_str = str(cell).strip()
                for key, pattern in patterns.items():
                    if not meta[key]:
                        m = pattern.search(cell_str)
                        if m:
                            meta[key] = m.group(1).strip()
    except Exception:
        pass
    return meta


def _parse_result(rows, sheet_count=1):
    """Common result builder after rows have been extracted from any file format."""
    header_idx, col_info, suggestions = find_header_in_rows(rows)
    if header_idx is None:
        return {
            'success': False,
            'error': (
                'Could not locate the header row. Ensure the file has a row '
                'containing column labels for Matric Number, CA Score, and Exam Score.'
            ),
            'sheet_count': sheet_count,
            'header_row': None,
            'col_info': {}, 'suggestions': {}, 'data': [], 'course_meta': {}
        }

    data        = extract_data_from_rows(rows, header_idx, col_info)
    course_meta = _extract_meta_from_rows(rows, header_idx)

    return {
        'success':     True,
        'error':       None,
        'sheet_count': sheet_count,
        'header_row':  header_idx + 1,   # convert to 1-based for display
        'col_info':    col_info,
        'suggestions': suggestions,
        'data':        data,
        'course_meta': course_meta
    }


# ── Format-Specific Readers ─────────────────────────────────────────────────

def _rows_from_xlsx(filepath: str) -> tuple:
    """Read xlsx into list of rows. Returns (rows, sheet_count) or raises."""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    rows = [list(row) for row in ws.iter_rows(values_only=True)]
    return rows, len(wb.sheetnames)


def _rows_from_docx(filepath: str) -> list:
    """
    Extract rows from a Word document.
    Tries all tables in the document and returns rows from the one
    that contains recognisable result columns.
    Also tries to extract data from plain paragraphs as a fallback.
    """
    from docx import Document
    doc = Document(filepath)

    best_rows   = []
    best_score  = 0

    for table in doc.tables:
        rows = []
        for row in table.rows:
            row_vals = [cell.text.strip() or None for cell in row.cells]
            # Deduplicate merged cells (docx repeats merged cell text)
            deduped = []
            prev = object()
            for v in row_vals:
                if v != prev:
                    deduped.append(v)
                prev = v
            rows.append(deduped)

        if not rows:
            continue

        # Score this table by how well its first ~10 rows match known patterns
        score = 0
        for row in rows[:10]:
            col_info = identify_columns(row)
            if 'matric' in col_info:
                score += col_info['matric']['score']
            if 'ca' in col_info:
                score += col_info['ca']['score']
            if 'exam' in col_info:
                score += col_info['exam']['score']

        if score > best_score:
            best_score = score
            best_rows  = rows

    if not best_rows:
        # Fallback: try to parse paragraph text (tab/space separated)
        for para in doc.paragraphs:
            text = para.text.strip()
            if text:
                parts = re.split(r'\t|  +', text)
                if len(parts) >= 2:
                    best_rows.append([p.strip() or None for p in parts])

    return best_rows


def _rows_from_pdf(filepath: str) -> list:
    """
    Extract rows from a text-based PDF.
    Uses pdfplumber to find tables across all pages.
    """
    import pdfplumber

    all_rows   = []
    best_table = []
    best_score = 0

    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            # Try structured table extraction first
            tables = page.extract_tables()
            for table in (tables or []):
                if not table:
                    continue
                cleaned = []
                for row in table:
                    cleaned.append([
                        str(c).strip() if c and str(c).strip() else None
                        for c in row
                    ])

                # Score this table
                score = 0
                for row in cleaned[:10]:
                    col_info = identify_columns(row)
                    for key in ['matric', 'ca', 'exam']:
                        if key in col_info:
                            score += col_info[key]['score']

                if score > best_score:
                    best_score = score
                    best_table = cleaned

            # Also collect all text as a fallback pool
            text = page.extract_text() or ''
            for line in text.split('\n'):
                line = line.strip()
                if line:
                    parts = re.split(r'\s{2,}|\t', line)
                    if len(parts) >= 2:
                        all_rows.append([p.strip() or None for p in parts])

    if best_score >= FUZZY_SUGGEST_THRESHOLD:
        return best_table

    # Fallback: use raw text rows
    return all_rows


def _is_scanned_pdf(filepath: str) -> bool:
    """
    Heuristic: if a PDF has no extractable text on its first 3 pages,
    it is likely a scanned image.
    """
    try:
        import pdfplumber
        with pdfplumber.open(filepath) as pdf:
            for page in pdf.pages[:3]:
                text = page.extract_text() or ''
                if len(text.strip()) > 50:
                    return False
        return True
    except Exception:
        return False


# ── Public API ──────────────────────────────────────────────────────────────

def parse_file(filepath: str) -> dict:
    """
    Main entry point. Accepts .xlsx, .docx, and .pdf files.
    Returns a unified result dict regardless of source format.
    """
    ext = filepath.lower().rsplit('.', 1)[-1]

    try:
        if ext == 'xlsx':
            rows, sheet_count = _rows_from_xlsx(filepath)
            return _parse_result(rows, sheet_count)

        elif ext == 'docx':
            rows = _rows_from_docx(filepath)
            if not rows:
                return _fail('The Word document appears to contain no tables or readable text.')
            return _parse_result(rows)

        elif ext == 'pdf':
            if _is_scanned_pdf(filepath):
                return _fail(
                    'This PDF appears to be a scanned image. '
                    'ResultSync cannot read image-based PDFs. '
                    'Ask the lecturer to share the original Word or Excel file instead.'
                )
            rows = _rows_from_pdf(filepath)
            if not rows:
                return _fail('No readable table data was found in this PDF.')
            return _parse_result(rows)

        else:
            return _fail(f'Unsupported file type: .{ext}')

    except Exception as e:
        return _fail(f'Could not open file: {e}')


def _fail(msg: str) -> dict:
    return {
        'success': False, 'error': msg,
        'sheet_count': 0, 'header_row': None,
        'col_info': {}, 'suggestions': {}, 'data': [], 'course_meta': {}
    }
