"""
validator.py
Runs ALL validation checks on both parsed files before any transfer occurs.
Every error and warning is collected into one report — nothing is hidden.
"""
import re
from config import (
    CA_MIN, CA_MAX, EXAM_MIN, EXAM_MAX,
    MATRIC_LENGTH, MATRIC_YEAR_MIN, MATRIC_YEAR_MAX
)


# ── Matric Number Validation ────────────────────────────────────────────────

def validate_matric_format(matric: str) -> tuple[bool, str]:
    """
    Validate a single matric number against the standard format.
    Format: YYYYFFDDNNN (11 digits, all numeric)
      YYYY = admission year (MATRIC_YEAR_MIN – MATRIC_YEAR_MAX)
      FF   = faculty/college code (01-99)
      DD   = department code (01-99)
      NNN  = student serial (001-999)

    Returns (is_valid, reason_if_invalid)
    """
    if not matric:
        return False, "Matric number is empty"

    if not matric.isdigit():
        return False, f"Contains non-numeric characters: '{matric}'"

    if len(matric) != MATRIC_LENGTH:
        if len(matric) == MATRIC_LENGTH - 1:
            return False, (
                f"Only {len(matric)} digits — likely stored as a number in Excel, "
                f"causing a leading zero to be lost. Expected {MATRIC_LENGTH} digits."
            )
        return False, f"Expected {MATRIC_LENGTH} digits, found {len(matric)}: '{matric}'"

    year = int(matric[:4])
    if not (MATRIC_YEAR_MIN <= year <= MATRIC_YEAR_MAX):
        return False, f"Admission year '{year}' is outside the expected range ({MATRIC_YEAR_MIN}–{MATRIC_YEAR_MAX})"

    return True, ""


# ── Score Validation ────────────────────────────────────────────────────────

def validate_score(value, score_type: str) -> tuple[bool, str]:
    """
    Validate a CA or Exam score value.
    None / blank is valid (means the score was not recorded).
    Returns (is_valid, reason_if_invalid).
    """
    if value is None:
        return True, ""   # blank = not recorded, allowed

    try:
        numeric = float(value)
    except (ValueError, TypeError):
        return False, f"'{value}' is not a number"

    if score_type == 'ca':
        if not (CA_MIN <= numeric <= CA_MAX):
            return False, f"{numeric} is outside the allowed range ({CA_MIN}–{CA_MAX})"
    elif score_type == 'exam':
        if not (EXAM_MIN <= numeric <= EXAM_MAX):
            return False, f"{numeric} is outside the allowed range ({EXAM_MIN}–{EXAM_MAX})"

    return True, ""


# ── Main Validation Function ────────────────────────────────────────────────

def validate(raw_parsed: dict, portal_parsed: dict,
             raw_filename: str, portal_filename: str) -> dict:
    """
    Run ALL validation checks on both parsed files.
    Returns a structured report:
    {
      'passed':   bool,          # True only if no blocking errors exist
      'errors':   [...],         # Blocking — transfer cannot proceed
      'warnings': [...],         # Non-blocking — user must acknowledge
      'info':     [...],         # Informational only
    }

    Each item in errors/warnings/info:
    {
      'code':    str,   # machine-readable identifier
      'file':    str,   # filename where the issue was found
      'message': str,   # plain English description
      'detail':  str,   # specifics (row numbers, values)
      'action':  str,   # what the user needs to do
    }
    """
    errors   = []
    warnings = []
    info     = []

    def err(code, file, message, detail='', action=''):
        errors.append({'code': code, 'file': file,
                       'message': message, 'detail': detail, 'action': action})

    def warn(code, file, message, detail='', action=''):
        warnings.append({'code': code, 'file': file,
                         'message': message, 'detail': detail, 'action': action})

    def note(code, file, message, detail=''):
        info.append({'code': code, 'file': file,
                     'message': message, 'detail': detail, 'action': ''})

    # ── V-01 / V-02: Column detection in both files ──────────────────────
    for label, parsed, fname in [
        ('Raw Result Sheet', raw_parsed, raw_filename),
        ('Portal Template',  portal_parsed, portal_filename)
    ]:
        if not parsed.get('success'):
            err('COL_PARSE_FAIL', fname,
                f"Could not parse {label}.",
                parsed.get('error', 'Unknown error'),
                "Check that the file is a valid, uncorrupted .xlsx file and re-upload.")
            continue

        col_info = parsed.get('col_info', {})
        missing  = [c for c in ['matric', 'ca', 'exam'] if c not in col_info]

        # Also flag suggestions (low-confidence matches) as warnings
        suggestions = parsed.get('suggestions', {})
        for col, sug in suggestions.items():
            warn('COL_LOW_CONFIDENCE', fname,
                 f"Low-confidence column match in {label}.",
                 f"Header '{sug['header']}' was matched to the {col.upper()} column "
                 f"with {sug['score']}% confidence.",
                 "Confirm this is correct before proceeding, or rename the column header "
                 "to a clearer label (e.g. 'CA Score', 'Exam Score', 'Matric No').")

        if 'matric' in missing:
            err('COL_MATRIC_MISSING', fname,
                f"Could not find the Matric Number column in {label}.",
                f"Searched all rows up to row 40. Recognised headers include: "
                f"'Matric No', 'Matric Number', 'Reg No', 'Student ID'.",
                "Add or rename the matric column header to a recognised label and re-upload.")

        if 'ca' in missing:
            err('COL_CA_MISSING', fname,
                f"Could not find the CA Score column in {label}.",
                "Recognised headers include: 'CA', 'CA Score', 'CA (30)', "
                "'Continuous Assessment'.",
                "Add or rename the CA column header and re-upload.")

        if 'exam' in missing:
            err('COL_EXAM_MISSING', fname,
                f"Could not find the Exam Score column in {label}.",
                "Recognised headers include: 'Exam', 'Exam Score', 'Exam (70)', "
                "'Examination'.",
                "Add or rename the Exam column header and re-upload.")

    # If we cannot parse either file, stop here — remaining checks need data
    if not raw_parsed.get('success') or not portal_parsed.get('success'):
        return {'passed': False, 'errors': errors, 'warnings': warnings, 'info': info}

    # ── V-07: Raw file sheet count ────────────────────────────────────────
    sheet_count = raw_parsed.get('sheet_count', 1)
    if sheet_count > 1:
        warn('MULTI_SHEET', raw_filename,
             f"The raw result sheet contains {sheet_count} worksheets.",
             "Only the first (active) sheet will be used.",
             "To avoid accidental mismatches, use one sheet per course file. "
             "Confirm this sheet contains the correct course data before proceeding.")

    raw_data    = raw_parsed.get('data', [])
    portal_data = portal_parsed.get('data', [])

    # ── V-03 / V-04: Matric number format in both files ──────────────────
    for label, data, fname in [
        ('Raw Result Sheet', raw_data,    raw_filename),
        ('Portal Template',  portal_data, portal_filename)
    ]:
        for record in data:
            matric = record['matric']
            valid, reason = validate_matric_format(matric)
            if not valid:
                err('MATRIC_INVALID', fname,
                    f"Invalid matric number in {label}.",
                    f"Row {record['row']}: '{matric}' — {reason}",
                    "Correct this matric number in the file and re-upload.")

    # ── V-05: CA scores in raw sheet (0–30) ──────────────────────────────
    for record in raw_data:
        valid, reason = validate_score(record.get('ca'), 'ca')
        if not valid:
            err('CA_OUT_OF_RANGE', raw_filename,
                "CA Score is out of the allowed range (0–30).",
                f"Row {record['row']}, Matric {record['matric']}: CA = {record['ca']} — {reason}",
                "Correct this score in your raw result sheet and re-upload.")

    # ── V-06: Exam scores in raw sheet (0–70) ────────────────────────────
    for record in raw_data:
        valid, reason = validate_score(record.get('exam'), 'exam')
        if not valid:
            err('EXAM_OUT_OF_RANGE', raw_filename,
                "Exam Score is out of the allowed range (0–70).",
                f"Row {record['row']}, Matric {record['matric']}: Exam = {record['exam']} — {reason}",
                "Correct this score in your raw result sheet and re-upload.")

    # ── V-07: Duplicate matric numbers in raw sheet ───────────────────────
    seen_raw = {}
    for record in raw_data:
        m = record['matric']
        if m in seen_raw:
            err('DUPLICATE_MATRIC_RAW', raw_filename,
                "Duplicate matric number found in the Raw Result Sheet.",
                f"'{m}' appears at rows {seen_raw[m]} and {record['row']}.",
                "Remove the duplicate entry and re-upload.")
        else:
            seen_raw[m] = record['row']

    # ── V-08: Duplicate matric numbers in portal template ─────────────────
    seen_portal = {}
    for record in portal_data:
        m = record['matric']
        if m in seen_portal:
            err('DUPLICATE_MATRIC_PORTAL', portal_filename,
                "Duplicate matric number found in the Portal Template.",
                f"'{m}' appears at rows {seen_portal[m]} and {record['row']}.",
                "This is unusual — the portal template should not have duplicates. "
                "Download a fresh copy from the portal and re-upload.")
        else:
            seen_portal[m] = record['row']

    # ── Info: Cross-file matching summary ────────────────────────────────
    raw_matrics    = set(r['matric'] for r in raw_data)
    portal_matrics = set(r['matric'] for r in portal_data)

    matched          = raw_matrics & portal_matrics
    only_in_raw      = raw_matrics - portal_matrics
    only_in_portal   = portal_matrics - raw_matrics

    if only_in_portal:
        note('NO_SCORE_FOUND', portal_filename,
             f"{len(only_in_portal)} student(s) on the portal have no score in the raw sheet.",
             f"Their CA and Exam cells will be left blank. "
             f"Matric numbers: {', '.join(sorted(only_in_portal)[:10])}"
             + (" (and more...)" if len(only_in_portal) > 10 else ""))

    if only_in_raw:
        note('NOT_ON_PORTAL', raw_filename,
             f"{len(only_in_raw)} student(s) in the raw sheet are not registered on the portal.",
             f"Their scores will not be transferred. "
             f"Matric numbers: {', '.join(sorted(only_in_raw)[:10])}"
             + (" (and more...)" if len(only_in_raw) > 10 else ""))

    if matched:
        note('MATCH_COUNT', '',
             f"{len(matched)} student(s) matched between both files — scores will be transferred.",
             "")

    passed = len(errors) == 0
    return {
        'passed':   passed,
        'errors':   errors,
        'warnings': warnings,
        'info':     info,
        'stats': {
            'raw_total':     len(raw_data),
            'portal_total':  len(portal_data),
            'matched':       len(matched),
            'only_in_raw':   len(only_in_raw),
            'only_in_portal': len(only_in_portal),
        }
    }
