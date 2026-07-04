# Invitation PDF Generator

Generates personalized invitation letters as PDFs from an Excel contact list and a Word template — organized automatically into per-company folders.

## What it does

1. Reads contact data (`name`, `company`, `post`) from an Excel file.
2. Fills a Word template (`template.docx`) with each contact's details, choosing a salutation based on their name/title.
3. Converts the filled document to PDF.
4. Saves each PDF into a folder structure organized by company, with a numbered subfolder per recipient.
5. Creates an `HR Details.xlsx` in each company folder summarizing all recipients from that company.

**Output structure:**
```
output_pdfs_<today's date>/
├── Company A/
│   ├── 1/
│   │   └── Company A_Invitation_MMMUT.pdf
│   ├── 2/
│   │   └── Company A_Invitation_MMMUT.pdf
│   └── HR Details.xlsx
├── Company B/
│   ├── 1/
│   │   └── Company B_Invitation_MMMUT.pdf
│   └── HR Details.xlsx
```

## Requirements

- **Windows only** (uses `win32com.client` to drive Microsoft Word for PDF conversion)
- Microsoft Word installed and licensed
- Python 3.8+

### Python packages

```bash
pip install pandas openpyxl python-docx pywin32
```

## Input files

Place these in the same directory as the script (or update the paths in the script):

### `data.xlsx`
An Excel file with (at minimum) these columns — column names are case-insensitive and whitespace is trimmed automatically:

| name         | company    | post              |
|--------------|-----------|-------------------|
| Mr. John Doe | Acme Inc  | Software Engineer |
| Ms. Jane Roe | Beta Corp | Data Analyst      |

### `template.docx`
A Word document containing the following placeholders, which will be replaced with data from each row:

| Placeholder | Replaced with                                      |
|-------------|-----------------------------------------------------|
| `{name}`    | Contact's name                                       |
| `{company}` | Company name                                         |
| `{post}`    | Job title / post                                     |
| `{s}`       | Salutation (`Dear Sir,` / `Dear Ma'am,` / `Dear Sir/Ma'am`) |

> **Note:** Placeholders must exist within a single Word "run" for replacement to work reliably. If a placeholder spans multiple runs (e.g. due to Word's autocorrect splitting the text while typing), retype it in one go, or use Find & Replace within Word first to normalize it.

## Usage

```bash
python script.py
```

Output will be created in a new folder named `output_pdfs_<YYYY-MM-DD>` (today's date) in the script's directory.

## How the salutation is determined

The script checks the `name` field (case-insensitive):
- Contains `"mr"` or `"dr"` → `Dear Sir,`
- Contains `"ms"` → `Dear Ma'am,`
- Otherwise → `Dear Sir/Ma'am`

## Known limitations

- **Windows-dependent**: PDF conversion relies on Microsoft Word via COM automation and will not run on macOS/Linux.
- **Run-level placeholder matching**: `python-docx` replacement only works if a placeholder isn't split across multiple text runs.
- Assumes `name`, `company`, and `post` columns exist in `data.xlsx` (extend `replacements` in `process_row()` to support more fields).

## License

Add your preferred license here (e.g. MIT).
