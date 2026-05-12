"""
server.py
ResultSync — Flask web application.
Runs on localhost only via Waitress (production-grade WSGI server).
"""
import os
import uuid
import secrets
import shutil
import logging
from datetime import datetime, timedelta
from pathlib import Path

from flask import (Flask, render_template, request, redirect,
                   url_for, session, send_file, jsonify, abort)
from waitress import serve

from config import (APP_NAME, VERSION, UPLOAD_FOLDER, OUTPUT_FOLDER,
                    LOG_FOLDER, MAX_FILE_SIZE_MB, OUTPUT_MAX_AGE_HOURS)
from app.security import (is_valid_xlsx, is_password_protected, sanitise_xlsx,
                           is_valid_docx, is_valid_pdf, sanitise_docx)
from app.parser   import parse_file
from app.validator import validate
from app.transfer  import transfer_scores
from app.audit     import generate_audit_report

# ── Application Setup ───────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = secrets.token_hex(32)
app.config['MAX_CONTENT_LENGTH'] = MAX_FILE_SIZE_MB * 1024 * 1024

BASE_DIR    = Path(__file__).parent
UPLOAD_DIR  = BASE_DIR / UPLOAD_FOLDER
OUTPUT_DIR  = BASE_DIR / OUTPUT_FOLDER
LOG_DIR     = BASE_DIR / LOG_FOLDER

for d in [UPLOAD_DIR, OUTPUT_DIR, LOG_DIR]:
    d.mkdir(exist_ok=True)

# ── Logging ─────────────────────────────────────────────────────────────────
logging.basicConfig(
    filename=LOG_DIR / 'resultsync.log',
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
log = logging.getLogger(__name__)


# ── Helpers ──────────────────────────────────────────────────────────────────
def purge_old_outputs():
    """Delete output files older than OUTPUT_MAX_AGE_HOURS on startup."""
    cutoff = datetime.now() - timedelta(hours=OUTPUT_MAX_AGE_HOURS)
    for f in OUTPUT_DIR.iterdir():
        if f.is_file() and datetime.fromtimestamp(f.stat().st_mtime) < cutoff:
            f.unlink(missing_ok=True)


def save_upload(file_storage) -> tuple[Path, str]:
    """Save an uploaded file with a UUID name. Returns (path, original_name)."""
    original_name = file_storage.filename
    ext  = Path(original_name).suffix.lower()
    name = f"{uuid.uuid4().hex}{ext}"
    path = UPLOAD_DIR / name
    file_storage.save(str(path))
    return path, original_name


def cleanup_uploads(*paths):
    """Delete temp upload files."""
    for p in paths:
        try:
            if p and Path(p).exists():
                Path(p).unlink()
        except Exception:
            pass


def validate_uploaded_file(file_storage, label: str) -> tuple[bool, str]:
    """Run pre-parse security checks on an uploaded file. Returns (ok, error_msg)."""
    if not file_storage or file_storage.filename == '':
        return False, f"No file selected for {label}."

    fname = file_storage.filename.lower()
    if label == 'Portal Template':
        if not fname.endswith('.xlsx'):
            return False, f"{label}: The portal template must be an .xlsx file (downloaded from the university portal)."
    else:
        if not (fname.endswith('.xlsx') or fname.endswith('.docx') or fname.endswith('.pdf')):
            return False, (f"{label}: Accepted formats are Excel (.xlsx), "
                           f"Word (.docx), and PDF (.pdf).")
    return True, ""


# ── Routes ───────────────────────────────────────────────────────────────────

@app.route('/', methods=['GET'])
def upload():
    """Screen 1 — File upload."""
    session.clear()
    return render_template('upload.html', app_name=APP_NAME, version=VERSION)


@app.route('/process', methods=['POST'])
def process():
    """Receive uploads, run security checks, parse files, validate, return results."""
    raw_file    = request.files.get('raw_file')
    portal_file = request.files.get('portal_file')

    # ── Basic file checks ────────────────────────────────────────────────
    for file_obj, label in [(raw_file, 'Raw Result Sheet'),
                             (portal_file, 'Portal Template')]:
        ok, msg = validate_uploaded_file(file_obj, label)
        if not ok:
            return render_template('upload.html', app_name=APP_NAME,
                                   version=VERSION, upload_error=msg)

    # ── Save uploads with UUID names ─────────────────────────────────────
    raw_path,    raw_original    = save_upload(raw_file)
    portal_path, portal_original = save_upload(portal_file)

    log.info(f"Uploaded: raw='{raw_original}', portal='{portal_original}'")

    errors_pre = []

    # ── Password protection check ────────────────────────────────────────
    for path, label, fname in [
        (raw_path,    'Raw Result Sheet', raw_original),
        (portal_path, 'Portal Template',  portal_original)
    ]:
        if is_password_protected(str(path)):
            errors_pre.append({
                'file': fname, 'message': f'{label} is password-protected.',
                'detail': 'ResultSync cannot open password-protected files.',
                'action': 'Remove the password in Excel (Review → Protect → '
                          'Remove Protection) and re-upload.'
            })

    # ── File integrity + security checks (per format) ───────────────────
    for path, label, fname in [
        (raw_path,    'Raw Result Sheet', raw_original),
        (portal_path, 'Portal Template',  portal_original)
    ]:
        ext = fname.lower().rsplit('.', 1)[-1]
        if ext == 'xlsx':
            ok, msg = is_valid_xlsx(str(path))
            if not ok:
                errors_pre.append({'file': fname, 'message': msg, 'detail': '',
                                    'action': 'Re-save in Excel and re-upload.'})
                continue
            safe, smsg = sanitise_xlsx(str(path))
            if not safe:
                errors_pre.append({'file': fname, 'message': f'Security issue in {label}.',
                                    'detail': smsg,
                                    'action': 'Remove macros or external links and re-upload.'})
        elif ext == 'docx':
            ok, msg = is_valid_docx(str(path))
            if not ok:
                errors_pre.append({'file': fname, 'message': msg, 'detail': '',
                                    'action': 'Re-save in Word and re-upload.'})
                continue
            safe, smsg = sanitise_docx(str(path))
            if not safe:
                errors_pre.append({'file': fname, 'message': f'Security issue in {label}.',
                                    'detail': smsg, 'action': 'Remove macros and re-upload.'})
        elif ext == 'pdf':
            ok, msg = is_valid_pdf(str(path))
            if not ok:
                errors_pre.append({'file': fname, 'message': msg, 'detail': '',
                                    'action': 'Ensure this is a valid PDF and re-upload.'})

    if errors_pre:
        cleanup_uploads(raw_path, portal_path)
        return render_template('validation.html',
                               app_name=APP_NAME, version=VERSION,
                               pre_errors=errors_pre,
                               raw_filename=raw_original,
                               portal_filename=portal_original)

    # ── Parse both files ─────────────────────────────────────────────────
    raw_parsed    = parse_file(str(raw_path))
    portal_parsed = parse_file(str(portal_path))

    # ── Run all validation checks ────────────────────────────────────────
    validation = validate(raw_parsed, portal_parsed, raw_original, portal_original)

    # Store session state
    session['raw_path']        = str(raw_path)
    session['portal_path']     = str(portal_path)
    session['raw_original']    = raw_original
    session['portal_original'] = portal_original
    session['raw_data']        = raw_parsed.get('data', [])

    # Store only what the transfer engine needs (not full parsed objects)
    session['portal_header_row'] = portal_parsed.get('header_row')
    session['portal_col_info']   = portal_parsed.get('col_info', {})
    session['course_meta']       = portal_parsed.get('course_meta', {})
    session['validation_stats']  = validation.get('stats', {})

    log.info(f"Validation: passed={validation['passed']}, "
             f"errors={len(validation['errors'])}, "
             f"warnings={len(validation['warnings'])}")

    # If hard errors exist — show them, do NOT transfer
    if not validation['passed']:
        cleanup_uploads(raw_path, portal_path)
        session.pop('raw_path', None)
        session.pop('portal_path', None)
        return render_template('validation.html',
                               app_name=APP_NAME, version=VERSION,
                               validation=validation,
                               raw_filename=raw_original,
                               portal_filename=portal_original)

    # No hard errors — show warnings/info and ask to confirm (or auto-proceed)
    return render_template('validation.html',
                           app_name=APP_NAME, version=VERSION,
                           validation=validation,
                           raw_filename=raw_original,
                           portal_filename=portal_original,
                           ready_to_transfer=True)


@app.route('/transfer', methods=['POST'])
def do_transfer():
    """Execute the score transfer and generate output files."""
    # Retrieve session data
    raw_path        = session.get('raw_path')
    portal_path     = session.get('portal_path')
    raw_original    = session.get('raw_original', 'raw_file.xlsx')
    portal_original = session.get('portal_original', 'portal_file.xlsx')
    raw_data        = session.get('raw_data', [])
    course_meta     = session.get('course_meta', {})

    # Reconstruct minimal portal_parsed for transfer engine
    portal_parsed = {
        'header_row': session.get('portal_header_row'),
        'col_info':   session.get('portal_col_info', {})
    }

    if not portal_path or not Path(portal_path).exists():
        return redirect(url_for('upload'))

    # ── Output file paths ────────────────────────────────────────────────
    session_id   = uuid.uuid4().hex[:8]
    output_fname = portal_original                   # exact same name as portal template
    audit_fname  = _audit_filename(course_meta, session_id)

    output_path  = OUTPUT_DIR / f"{session_id}_{output_fname}"
    audit_path   = OUTPUT_DIR / f"{session_id}_{audit_fname}"

    try:
        transfer_report = transfer_scores(
            portal_path   = portal_path,
            raw_data      = raw_data,
            portal_parsed = portal_parsed,
            output_path   = str(output_path)
        )

        generate_audit_report(
            transfer_report = transfer_report,
            course_meta     = course_meta,
            raw_filename    = raw_original,
            portal_filename = portal_original,
            output_path     = str(audit_path)
        )

        log.info(f"Transfer complete: full={len(transfer_report['transferred_full'])}, "
                 f"partial={len(transfer_report['transferred_ca_only']) + len(transfer_report['transferred_exam_only'])}, "
                 f"no_score={len(transfer_report['no_score_found'])}")

    except Exception as e:
        log.error(f"Transfer failed: {e}", exc_info=True)
        return render_template('upload.html', app_name=APP_NAME, version=VERSION,
                               upload_error=f"An unexpected error occurred during transfer: {str(e)}. "
                                            "Please check your files and try again.")
    finally:
        cleanup_uploads(raw_path, portal_path)

    # Store output info in session for download
    session['output_key']   = session_id
    session['output_fname'] = output_fname
    session['audit_fname']  = audit_fname
    session['transfer_report'] = {
        k: len(v) if isinstance(v, list) else v
        for k, v in transfer_report.items()
    }

    return render_template('results.html',
                           app_name=APP_NAME, version=VERSION,
                           transfer_report=transfer_report,
                           course_meta=course_meta,
                           output_fname=output_fname,
                           audit_fname=audit_fname,
                           session_id=session_id)


@app.route('/download/<session_id>/<file_type>')
def download(session_id, file_type):
    """Serve output or audit file for download."""
    if file_type not in ('output', 'audit'):
        abort(404)

    output_key = session.get('output_key')
    if not output_key or output_key != session_id:
        abort(403)

    if file_type == 'output':
        fname = session.get('output_fname', 'output.xlsx')
        path  = OUTPUT_DIR / f"{session_id}_{fname}"
        download_name = fname
    else:
        fname = session.get('audit_fname', 'audit.xlsx')
        path  = OUTPUT_DIR / f"{session_id}_{fname}"
        download_name = fname

    if not path.exists():
        abort(404)

    return send_file(str(path), as_attachment=True, download_name=download_name)


@app.route('/reset')
def reset():
    """Clear session and return to upload screen."""
    cleanup_uploads(session.get('raw_path'), session.get('portal_path'))
    session.clear()
    return redirect(url_for('upload'))


# ── Error Handlers ────────────────────────────────────────────────────────────

@app.errorhandler(413)
def file_too_large(e):
    return render_template('upload.html', app_name=APP_NAME, version=VERSION,
                           upload_error=f"File is too large. Maximum size is {MAX_FILE_SIZE_MB}MB per file."), 413


@app.errorhandler(404)
def not_found(e):
    return render_template('upload.html', app_name=APP_NAME, version=VERSION,
                           upload_error="Page not found. Please start a new session."), 404


# ── Utilities ─────────────────────────────────────────────────────────────────

def _audit_filename(meta: dict, session_id: str) -> str:
    code    = meta.get('course_code', 'COURSE').replace(' ', '').upper()
    session = meta.get('session', '').replace('/', '-')
    date    = datetime.now().strftime('%Y%m%d_%H%M%S')
    return f"AuditReport_{code}_{session}_{date}.xlsx"


# ── Entry Point ───────────────────────────────────────────────────────────────

if __name__ == '__main__':
    purge_old_outputs()
    print(f"\n{'='*55}")
    print(f"  {APP_NAME} v{VERSION}")
    print(f"  Open your browser and go to:")
    print(f"  http://127.0.0.1:5000")
    print(f"{'='*55}\n")
    log.info(f"{APP_NAME} v{VERSION} starting on http://127.0.0.1:5000")
    serve(app, host='127.0.0.1', port=5000, threads=4)
