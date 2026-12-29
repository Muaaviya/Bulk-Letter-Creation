# Bulk Letter Creator — Documentation

## Overview
Generates a single PDF containing one personalized copy of a letter per recipient. The letter body stays the same; only the recipient name is inserted, either after a keyword (`Dear`) or by replacing a placeholder (`{name}`).

## Requirements
Python 3 with the packages in `requirements.txt`:

```bash
pip install -r requirements.txt
```

## Configuration
| Variable | Purpose | Default |
|----------|---------|---------|
| `SECRET_KEY` | Flask session signing key for flash messages | random per process |
| `FLASK_DEBUG` | Set to `1` to run `python app.py` in debug mode | off |

Set `SECRET_KEY` in production (e.g. Vercel env vars) so flash messages work consistently across instances.

## Running locally
```bash
python app.py
```
Open `http://127.0.0.1:5000/`. For debug reloader: `FLASK_DEBUG=1 python app.py`.

## Using the web UI
1. **Generic Letter** — upload `.docx` or `.pdf` (PDF must contain extractable text; scanned images are rejected).
2. **List of Names** — upload a UTF-8 `.txt`, one name per line. Empty lines are ignored.
3. **Personalization Method**
   - **Insert name after word** (default): text field `Word to insert after` (default `Dear`). Matches case-insensitively on the same line, first occurrence only. An existing recipient token after the word up to `,`, `:`, or end of line is replaced (`Dear John,` → `Dear Asha,`, `Dear John:` → `Dear Asha:`). If nothing follows, the name is inserted with `, ` (`Dear ,` → `Dear Asha,`; `Dear` at line end → `Dear Asha, `).
   - **Replace placeholder**: text field `Placeholder to replace` (default `{name}`). Literal, case-sensitive replacement of every occurrence.
4. **Generate PDF** — downloads `Personalized_Letters.pdf`.

## Input extraction
- **DOCX**: section headers (when defined), body paragraphs, table cells (in document order after paragraphs), then section footers (when defined). Images and styling are ignored.
- **PDF**: text of each page via `pdfplumber`; layout is flattened to plain text.

## Output behavior
- Every recipient starts on a new PDF page.
- Body text is re-flowed from extracted plain text only (paragraphs joined by newlines) using bundled DejaVu Sans 12 pt (Unicode), 10 mm line height, 20 mm margins, automatic page breaks.
- Original formatting (fonts, colors, tables, images, page layout) is not preserved.
- Unicode output covers the glyphs contained in `fonts/DejaVuSans.ttf` (Latin, Greek, Cyrillic, common symbols). CJK, Indic, and Arabic shaping are not supported; add another TTF and adjust `FONT_PATH`/`add_font` for those scripts.

## Errors
Invalid submissions flash a message and redirect back to the form (no 500 pages for expected errors):
- Missing file / empty filename: `Both files are required!`
- Unsupported letter extension: `Unsupported file type for letter. Only .docx and .pdf are allowed.`
- Empty/unreadable template text: `No text could be extracted from the template...`
- Unreadable names encoding / empty names file: `No names found in the names file.` (other `ValueError` text for decode errors)
- Empty word or placeholder for the selected method: corresponding `... is required.` message
- Word/placeholder absent from the template: `The word "..." was not found in the letter template.` / `The placeholder "..." was not found in the letter template.`

Uploads and output are per-request temporary data; concurrent requests do not overwrite each other's files. The resulting PDF is returned from memory.

## Testing
```bash
python -m unittest test_app.py
```
Covers `after_word` (including existing-recipient replacement and punctuation edge cases), `replace_placeholder`, DOCX header/table extraction, PDF templates, Unicode names, missing files, unsupported types, empty names, and missing word/placeholder.

## Project structure
```
app.py                 Flask app: routes, extraction, personalization, PDF rendering
templates/index.html   Upload form + method toggle
static/style.css       Neubrutalist UI styles
script.py              Standalone legacy PyPDF2 text-replacement CLI (unused by the app)
test_app.py            Unittest suite (Flask test client + pdfplumber assertions)
fonts/                 DejaVuSans.ttf + LICENSE_DEJAVU (bundled Unicode PDF font)
requirements.txt       Python dependencies
vercel.json            Vercel Python build + catch-all route
CONTEXT.md             Architecture/constraints notes for maintainers
DOCUMENT.md            This document
```

## Deploying
`vercel.json` builds `app.py` via `@vercel/python` and routes every path to it. Uploads use a per-request temp directory (`tempfile.TemporaryDirectory`), so the deployment must allow writes to the system temp dir; temporary files are deleted after each request.

## Standalone script (`script.py`)
Not part of the web flow. Legacy helper that rewrites text inside PDF content streams:

```bash
python script.py -i input.pdf
```
Writes `<input>.result.pdf` with a hardcoded replacement map (`PDF` → `DOC`). Uses PyPDF2 3 API (`PdfReader`/`PdfWriter`, `get_data`/`set_data`).
