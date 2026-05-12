"""
security.py
Sanitises uploaded Excel files before any parsing occurs.
Removes macros, external links, and other potentially harmful content.
"""
import zipfile
import shutil
import os
import re
from pathlib import Path


def sanitise_xlsx(filepath: str) -> tuple[bool, str]:
    """
    Sanitise an xlsx file by inspecting its internal XML for dangerous content.
    xlsx files are zip archives containing XML files.
    Returns (is_safe, message).
    """
    try:
        dangerous_found = []

        with zipfile.ZipFile(filepath, 'r') as zf:
            names = zf.namelist()

            # Check for VBA macros — only vbaProject.bin is a genuine macro container
            # Note: printerSettings*.bin is harmless printer config, NOT a macro
            macro_files = [n for n in names if 'vbaProject.bin' in n]
            if macro_files:
                dangerous_found.append(f"VBA macro file detected: {', '.join(macro_files)}")

            # Check workbook for external links
            if 'xl/workbook.xml' in names:
                content = zf.read('xl/workbook.xml').decode('utf-8', errors='ignore')
                if 'externalLink' in content.lower():
                    dangerous_found.append("External data links detected in workbook")

            # Check for external link definitions
            ext_links = [n for n in names if 'externalLink' in n]
            if ext_links:
                dangerous_found.append(f"External link files: {', '.join(ext_links)}")

            # Check for DDE (Dynamic Data Exchange) in sheets
            sheet_files = [n for n in names if re.match(r'xl/worksheets/sheet\d+\.xml', n)]
            for sheet_file in sheet_files:
                content = zf.read(sheet_file).decode('utf-8', errors='ignore')
                if 'ddeLink' in content or 'ddeItem' in content:
                    dangerous_found.append(f"DDE link detected in {sheet_file}")

        if dangerous_found:
            return False, "Security check failed:\n" + "\n".join(f"• {d}" for d in dangerous_found)

        return True, "File passed security check"

    except zipfile.BadZipFile:
        return False, "File appears to be corrupted or is not a valid Excel (.xlsx) file."
    except Exception as e:
        return False, f"Could not complete security scan: {str(e)}"


def is_valid_xlsx(filepath: str) -> tuple[bool, str]:
    """
    Check that the file is a genuine xlsx file (not just renamed).
    """
    try:
        with zipfile.ZipFile(filepath, 'r') as zf:
            names = zf.namelist()
            # A valid xlsx must contain these core files
            required = ['[Content_Types].xml', 'xl/workbook.xml']
            for req in required:
                if req not in names:
                    return False, f"File is not a valid Excel workbook (missing {req}). Please ensure you are uploading an .xlsx file."
        return True, "Valid xlsx file"
    except zipfile.BadZipFile:
        return False, "This file cannot be opened. It may be corrupted. Try opening it in Excel, saving it again, and re-uploading."
    except Exception as e:
        return False, f"Could not validate file: {str(e)}"


def is_password_protected(filepath: str) -> bool:
    """
    Detect if an xlsx file is password protected.
    Password-protected files use a different internal format.
    """
    try:
        with open(filepath, 'rb') as f:
            header = f.read(8)
        # CFBF (Compound File Binary Format) magic bytes = password protected Office file
        return header[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
    except Exception:
        return False


# ── Word and PDF Security Checks ────────────────────────────────────────────

def is_valid_docx(filepath: str) -> tuple:
    """Check that a .docx file is a valid zip-based Office document."""
    import zipfile
    try:
        with zipfile.ZipFile(filepath, 'r') as zf:
            names = zf.namelist()
            if 'word/document.xml' not in names:
                return False, 'This does not appear to be a valid Word document (.docx). Please re-save and re-upload.'
        return True, 'Valid docx'
    except zipfile.BadZipFile:
        return False, 'The Word file appears corrupted. Try opening it in Word, saving again, and re-uploading.'
    except Exception as e:
        return False, f'Could not validate Word file: {e}'


def is_valid_pdf(filepath: str) -> tuple:
    """Check that a file starts with the PDF magic bytes."""
    try:
        with open(filepath, 'rb') as f:
            header = f.read(5)
        if header != b'%PDF-':
            return False, 'This does not appear to be a valid PDF file.'
        return True, 'Valid PDF'
    except Exception as e:
        return False, f'Could not validate PDF: {e}'


def sanitise_docx(filepath: str) -> tuple:
    """Check a .docx file for macros."""
    import zipfile
    try:
        with zipfile.ZipFile(filepath, 'r') as zf:
            names = zf.namelist()
            macro_files = [n for n in names if 'vbaProject.bin' in n]
            if macro_files:
                return False, f'Word document contains VBA macros ({", ".join(macro_files)}). Please remove macros and re-upload.'
        return True, 'File passed security check'
    except Exception as e:
        return False, f'Could not scan Word file: {e}'
