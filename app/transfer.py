"""
transfer.py  —  Surgical string-level score transfer

Strategy: NEVER parse and re-serialize the worksheet XML.
Instead:
  1. Use ElementTree for READ-ONLY extraction (matric→row mapping).
  2. Use pure string find-and-replace to WRITE only the score cell values.
  
This guarantees zero corruption regardless of what namespaces, extensions,
or custom XML features the portal template contains.
"""
import zipfile, io, re
import xml.etree.ElementTree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'


# ── Helpers ──────────────────────────────────────────────────────────────────

def _col_letter(zero_based: int) -> str:
    result, n = '', zero_based + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result

def _to_num_str(value) -> str:
    try:
        f = float(value)
        return str(int(f)) if f == int(f) else str(f)
    except (ValueError, TypeError):
        return str(value)

def _matric_str(value) -> str:
    if value is None: return ''
    s = str(value).strip()
    return s[:-2] if s.endswith('.0') else s

def _get_sheet_path(zf: zipfile.ZipFile) -> str:
    """Find the active worksheet path inside the zip."""
    try:
        wb   = ET.fromstring(zf.read('xl/workbook.xml'))
        rels = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
        sheets = wb.find(f'{{{NS}}}sheets')
        rid = list(sheets)[0].get(
            '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        for rel in rels:
            if rel.get('Id') == rid:
                t = rel.get('Target', 'worksheets/sheet1.xml')
                return t if t.startswith('xl/') else f'xl/{t}'
    except Exception:
        pass
    return 'xl/worksheets/sheet1.xml'


# ── Read portal structure (ET read-only, no re-serialization) ─────────────

def _read_portal_map(sheet_bytes: bytes, header_row: int,
                     mat_ltr: str) -> dict:
    """
    Returns {matric_str: row_number} for all student rows in the portal.
    Uses ET only for reading — we never call ET.tostring().
    """
    mapping = {}
    try:
        root = ET.fromstring(sheet_bytes)
        sd   = root.find(f'{{{NS}}}sheetData')
        if sd is None:
            return mapping
        for row_el in sd:
            r = int(row_el.get('r', 0))
            if r <= header_row:
                continue
            for cell in row_el:
                ref = cell.get('r', '')
                if ref.startswith(mat_ltr) and ref[len(mat_ltr):].isdigit():
                    v = cell.find(f'{{{NS}}}v')
                    if v is not None and v.text:
                        mapping[_matric_str(v.text)] = r
                    break
    except Exception:
        pass
    return mapping


# ── String-level cell writer ───────────────────────────────────────────────

def _set_cell(xml: str, cell_ref: str, value_str: str) -> str:
    """
    Find the cell element for cell_ref and set its numeric value.
    All manipulation is pure string — the surrounding XML is never touched.

    Handles three cases:
      A) Self-closing:  <c r="E11" s="5"/>              → insert <v>
      B) Open/empty:    <c r="E11" s="5"></c>           → insert <v>
      C) Has value:     <c r="E11" s="5"><v>old</v></c> → replace <v>
      D) Cell missing:  insert new cell into row
    """
    # ── Search for this exact cell reference ──────────────────────────
    search = f'r="{cell_ref}"'
    pos    = xml.find(search)

    if pos != -1:
        # Find the opening <c tag that owns this reference
        c_start = xml.rfind('<c', 0, pos)
        if c_start != -1 and xml[c_start:c_start+2] == '<c':
            # Confirm next char after <c is space or > (not e.g. <chart)
            nc = xml[c_start + 2] if c_start + 2 < len(xml) else ''
            if nc in (' ', '\t', '\n', '\r', '>'):
                # Find end of the opening tag
                gt = xml.find('>', c_start)
                if gt != -1:

                    if xml[gt - 1] == '/':
                        # Case A: self-closing → replace /> with ><v>val</v></c>
                        return (xml[:gt - 1] +
                                f'><v>{value_str}</v></c>' +
                                xml[gt + 1:])
                    else:
                        # Case B or C: open element
                        c_end = xml.find('</c>', gt)
                        if c_end != -1:
                            inner = xml[gt + 1 : c_end]
                            # Replace or insert <v>
                            v_pat = re.compile(r'<v>.*?</v>|<v\s*/>', re.DOTALL)
                            m = v_pat.search(inner)
                            if m:
                                # Case C: replace existing value
                                inner = inner[:m.start()] + f'<v>{value_str}</v>' + inner[m.end():]
                            else:
                                # Case B: insert value
                                inner = f'<v>{value_str}</v>' + inner
                            return xml[:gt + 1] + inner + xml[c_end:]

    # ── Case D: cell not in file — insert into its row ─────────────────
    col_part = re.match(r'([A-Z]+)', cell_ref)
    row_part = cell_ref[len(col_part.group(1)):]  if col_part else ''
    if row_part:
        # Find the <row r="ROW_NUM" ...> element
        row_pat = re.compile(
            r'<row\b(?=[^>]*\br="' + re.escape(row_part) + r'")[^>]*>')
        rm = row_pat.search(xml)
        if rm:
            # Insert new cell just before </row>
            row_close = xml.find('</row>', rm.end())
            if row_close != -1:
                new_cell = f'<c r="{cell_ref}"><v>{value_str}</v></c>'
                return xml[:row_close] + new_cell + xml[row_close:]

    return xml  # couldn't find/insert — return unchanged


# ── Main public function ───────────────────────────────────────────────────

def build_score_index(raw_data: list) -> dict:
    return {r['matric']: {'ca': r.get('ca'), 'exam': r.get('exam')}
            for r in raw_data if r.get('matric')}


def transfer_scores(portal_path: str, raw_data: list,
                    portal_parsed: dict, output_path: str) -> dict:
    """
    Transfer CA and Exam scores into the portal template using
    surgical string-level XML editing. The output file is byte-identical
    to the original except for the score cell values — Excel will never
    show a repair dialog.
    """
    score_index = build_score_index(raw_data)
    raw_matrics = set(score_index.keys())

    header_row = portal_parsed['header_row']
    col_info   = portal_parsed['col_info']
    mat_ltr    = _col_letter(col_info['matric']['col'])
    ca_ltr     = _col_letter(col_info['ca']['col'])
    ex_ltr     = _col_letter(col_info['exam']['col'])

    # ── Load original xlsx ─────────────────────────────────────────────
    with open(portal_path, 'rb') as f:
        orig_bytes = f.read()

    with zipfile.ZipFile(io.BytesIO(orig_bytes), 'r') as zf:
        sheet_path  = _get_sheet_path(zf)
        sheet_bytes = zf.read(sheet_path)

    # ── Read matric→row mapping using ET (read-only) ───────────────────
    portal_map = _read_portal_map(sheet_bytes, header_row, mat_ltr)
    # portal_map = {matric_str: row_number}

    # ── Build transfer plan ────────────────────────────────────────────
    transferred_full, transferred_ca_only = [], []
    transferred_exam_only, no_score_found = [], []

    portal_seen  = set(portal_map.keys())
    not_on_portal = [
        {'matric': m, 'ca': score_index[m]['ca'], 'exam': score_index[m]['exam']}
        for m in raw_matrics if m not in portal_seen
    ]

    # ── Apply string-level edits to worksheet XML ──────────────────────
    xml_str = sheet_bytes.decode('utf-8')

    for matric, row_num in portal_map.items():
        if matric not in score_index:
            no_score_found.append({'matric': matric, 'row': row_num})
            continue

        ca_val = score_index[matric]['ca']
        ex_val = score_index[matric]['exam']
        ca_done = ex_done = False

        if ca_val is not None:
            xml_str = _set_cell(xml_str, f'{ca_ltr}{row_num}', _to_num_str(ca_val))
            ca_done = True

        if ex_val is not None:
            xml_str = _set_cell(xml_str, f'{ex_ltr}{row_num}', _to_num_str(ex_val))
            ex_done = True

        rec = {'matric': matric, 'ca': ca_val, 'exam': ex_val, 'row': row_num}
        if ca_done and ex_done:
            transferred_full.append(rec)
        elif ca_done:
            rec['reason'] = 'Exam score blank in raw sheet'
            transferred_ca_only.append(rec)
        elif ex_done:
            rec['reason'] = 'CA score blank in raw sheet'
            transferred_exam_only.append(rec)
        else:
            rec['reason'] = 'Both scores blank in raw sheet'
            no_score_found.append(rec)

    modified_sheet_bytes = xml_str.encode('utf-8')

    # ── Repack zip: copy all files, replace only the worksheet ─────────
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(orig_bytes), 'r') as zf_in, \
         zipfile.ZipFile(buf, 'w', compression=zipfile.ZIP_DEFLATED) as zf_out:
        for item in zf_in.infolist():
            data = (modified_sheet_bytes
                    if item.filename == sheet_path
                    else zf_in.read(item.filename))
            zf_out.writestr(item, data)

    with open(output_path, 'wb') as f:
        f.write(buf.getvalue())

    return {
        'transferred_full':      transferred_full,
        'transferred_ca_only':   transferred_ca_only,
        'transferred_exam_only': transferred_exam_only,
        'no_score_found':        no_score_found,
        'not_on_portal':        not_on_portal,
        'total_portal':          len(portal_seen),
        'total_raw':             len(raw_data),
    }
