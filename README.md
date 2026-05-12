# ResultSync v1.0.0

Automatically transfers CA and Exam scores from your raw result sheet into the university portal upload template — by matching matric numbers.

Supports raw result sheets in **Excel (.xlsx)**, **Word (.docx)**, and **PDF (.pdf)** formats.

---

## Quick Start

### Windows
Double-click **start.bat**

### Mac / Linux
```bash
chmod +x start.sh
./start.sh
```

Then open your browser at: **http://127.0.0.1:5000**

---

## Requirements

- Python 3.8 or higher
- Internet connection (first run only, to install packages)

All dependencies are installed automatically on first run.

---

## How to Use

1. Download the portal result template from your university portal
2. Open ResultSync in your browser
3. Upload your **Raw Result Sheet** — Excel, Word, or PDF
4. Upload the **Portal Template** — must be the `.xlsx` file from the portal
5. Review the validation summary
6. Click **Proceed with Transfer**
7. Download the filled portal template and the audit report

---

## Supported File Formats

### Raw Result Sheet (your personal record)

| Format | Supported | Notes |
|--------|-----------|-------|
| Excel `.xlsx` | ✔ Yes | Always |
| Word `.docx` | ✔ Yes | Must contain a result **table** |
| PDF `.pdf` | ✔ Yes | Must be **text-based** (typed or exported from Word/Excel) |
| Scanned PDF | ✘ No | Image-only PDFs cannot be read — use the original Word/Excel file |

### Portal Upload Template

The portal template must always be the `.xlsx` file downloaded directly from
the university portal. Do not convert it to another format.

---

## What ResultSync Does

- Matches students by **matric number** across both files
- Transfers **CA Score** and **Exam Score** only — nothing else in the portal template is changed
- The output file has the **exact same filename** as the portal template
- Students on the portal but missing from your raw sheet are **left blank**
- Students in your raw sheet but not on the portal are **logged in the audit report**
- An **audit report** documents every action taken — keep it as your official record

---

## Column Detection

ResultSync automatically finds the right columns using fuzzy matching.
It recognises all common header variants including:

| Column | Recognised Headers |
|--------|-------------------|
| Matric | Matric No, Matric Number, Reg No, Student ID, Registration No |
| CA | CA, CA Score, CA (30), Continuous Assessment |
| Exam | Exam, Exam Score, Exam (70), Examination |

This works across Excel, Word, and PDF files regardless of how the columns are labelled.

---

## Score Rules

- CA must be between **0 and 30**
- Exam must be between **0 and 70**
- A **blank cell is not treated as zero** — only scores that exist are transferred
- All validation errors are shown together **before** any file is written

---

## Security & Privacy

- Runs entirely on your device — no data leaves your machine
- No internet connection needed after first-time setup
- Uploaded files are deleted immediately after processing
- Output files are cleared after 24 hours
- Scanned PDFs and macro-containing files are rejected at upload

---

## Troubleshooting

**"Python is not installed"**
Download Python from https://python.org — check "Add Python to PATH" during installation.

**"File is password protected"**
In Excel: Review → Protect Workbook → remove the password, then re-upload.

**"This PDF appears to be a scanned image"**
ResultSync cannot read image-based PDFs. Ask the lecturer to share the original
Word or Excel file, or a PDF exported directly from Word/Excel (not photographed).

**"The Word document contains no tables"**
ResultSync reads result data from Word **tables**. If the scores are typed as plain
paragraphs (not in a table), ask the lecturer to format the data as a table in Word.

**Column not detected**
Rename the column header to a standard label — e.g. "Matric No", "CA Score",
"Exam Score" — and re-upload. ResultSync recognises most common variants automatically.

**"Only matched X students but expected more"**
Check that matric numbers in the raw sheet exactly match those on the portal template.
Common causes: leading zeros missing, extra spaces, or matric numbers stored as text
in one file and numbers in the other. The audit report lists all unmatched students.
