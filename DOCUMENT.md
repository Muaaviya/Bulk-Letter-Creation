# Bulk Letter Creator — Documentation

## Overview
Generates personalized copies of a letter for every recipient. The letter body stays the same; only the recipient name is inserted, either after a keyword (`Dear`) or by replacing a placeholder (`{name}`). Output can be one combined PDF, a ZIP of one PDF per recipient, or (for `.docx` templates) a ZIP of `.docx` files preserving original formatting. PDF templates are edited in place with PyMuPDF so original layout, images, and graphics are preserved; DOCX templates are reflowed as plain text for PDF output.

## Requirements
Python 3 with the packages in `requirements.txt` (includes `PyMuPDF` for in-place PDF edits):

```bash
pip install -r requirements.txt
```

## Configuration
| Variable | Purpose | Default |
|----------|---------|---------|
| `SECRET_KEY` | Flask session signing key for flash messages | random per process |
| `FLASK_DEBUG` | Set to `1` to run `python app.py` in debug mode | off |

Set `SECRET_KEY` in production so flash messages work consistently across instances. On Vercel:

```bash
python -c "import secrets; print(secrets.token_hex(32))"
vercel env add SECRET_KEY production
vercel --prod
```

Copy variable names from `.env.example`; a real `.env` is gitignored and not auto-loaded. Keep `FLASK_DEBUG` unset/`0` in production.

## Running locally
```bash
python app.py
```
Open `http://127.0.0.1:5000/`. For debug reloader: `FLASK_DEBUG=1 python app.py`.

## Using the web UI
1. **Generic Letter** — upload `.docx` or `.pdf` (PDF must contain extractable text; scanned images are rejected).
2. **List of Names** — upload a UTF-8 `.txt`, one name per line. Empty lines are ignored. Maximum 1000 names.
3. **Personalization Method**
   - **Insert name after word** (default): text field `Word to insert after` (default `Dear`). Matches case-insensitively everywhere in the letter (every occurrence; repeated keywords are all personalized), with or without a trailing `,` or `:`. Replaces an existing recipient token (e.g. `Dear John,` → `Dear Asha,`) or inserts the name if none exists (`Dear ,` → `Dear Asha,`, appending `, ` when there is no punctuation). If the word is not found, generation fails with an error instead of silently producing unpersonalized letters.
   - **Replace placeholder**: text field `Placeholder to replace` (default `{name}`). Literal, case-sensitive replacement of every occurrence. Missing placeholder is an error.
4. **Output Format**
   - **PDF (combined)** (default): one `Personalized_Letters.pdf` containing all recipients.
   - **PDF (individual files, ZIP)**: `Personalized_Letters.zip` with one `NNN_<Name>.pdf` per recipient; multi-page letters stay grouped per recipient.
   - **DOCX (preserves formatting, .docx templates only, zipped)**: `Personalized_Letters.zip` with one `NNN_<Name>.docx` per recipient, editing the original template runs in place so fonts/styles/images/headers/tables survive. Rejects PDF templates.
5. **Preview First Page** — optional. Validates the form, renders the first recipient's first output page as a PNG in the page (no download), and shows generation errors inline. Useful for checking the keyword/placeholder and layout before generating all recipients. On desktop (viewport ≥ 1280px) the form slides left and the preview panel appears to its right; on mobile/tablet it appears below the form.
6. **Generate** — downloads the selected output format.

## Input handling
- **DOCX**: section headers (when defined), body paragraphs, table cells (in document order after paragraphs), then section footers (when defined). For PDF output, images and styling are ignored and text is reflowed plain text. For DOCX output, the original document is personalized in place at run level for headers, body, table cells, and footers.
- **PDF**: edited in place with PyMuPDF (`fitz`); original pages, layout, images, and vector graphics are preserved. Only matched text is redacted and redrawn.
- **Limits**: total upload ≤ 10 MB, names ≤ 1000, PDF template ≤ 5 MB and ≤ 50 pages.

## Output behavior
- **PDF templates**: each recipient gets a copy of the original PDF pages with only the matched text replaced in place.
  - Placeholder mode replaces every occurrence (plus adjacent `,;:.!?` punctuation, redrawn after the name). `after_word` replaces every matching keyword occurrence's existing recipient token (e.g. `Dear John,` → `Dear Asha,`), or inserts the name when no token exists (`Dear ,` → `Dear Asha,`).
  - Matched text keeps its original position, size, color, bold/italic, and approximate font family (Times/Helvetica/Courier; MuPDF fallback families for other scripts). Font size shrinks if the new name would run into following text on the line.
  - Latin-1 names use base-14 fonts; names in other scripts (Cyrillic, Greek, Chinese/Japanese/Korean, Arabic, Hebrew, Devanagari, Tamil, Thai, etc.) are shaped with MuPDF's built-in Noto/Droid fallback fonts and embedded subsetted. Mixed-direction bidi ordering and shaping are handled by MuPDF.
  - Images, vector graphics, page dimensions, and untouched text remain intact. Missing placeholder/word in a PDF template flashes an error and redirects.
  - Custom font faces are not reproduced exactly; rotated pages are not specially handled. Placeholder/word matches must be within one line.
  - Complex-script text extraction uses rewritten ToUnicode CMaps (HarfBuzz-shaped clusters mapped to original Unicode), so copy/search in MuPDF-compatible viewers returns the original name for Arabic, Indic, Tamil, Thai, Hebrew, CJK, and mixed-script names rather than glyph forms/`(cid:...)` tokens. `pdfplumber`'s default x-sorting may still reorder RTL/pre-base characters; rare glyphs outside fallback fonts or decomposed clusters with extra glyphs can be imperfect.
- **DOCX templates (PDF output)**: every recipient starts on a new PDF page; body text is re-flowed from extracted plain text (paragraphs joined by newlines) using bundled DejaVu Sans 12, 10 mm line height, 20 mm margins, automatic page breaks. Original formatting is not preserved. Missing keyword/placeholder flashes an error. DejaVu Sans supports Unicode text (curly quotes, dashes, accented and Cyrillic/Greek names).
- **DOCX output**: each recipient gets a personalized `.docx` preserving run formatting, headers, body, tables, and footers; output is a ZIP of separate files. Placeholders split across runs work; replacement inherits the first matched run's formatting. Text inside hyperlinks/text boxes is not edited and merged table cells may repeat.
- **PDF ZIP output**: works for both template types; splits the combined PDF into per-recipient files using contiguous page ranges. Peak memory equals combined PDF + output ZIP.

## Errors
Invalid submissions flash a message and redirect back to the form (no 500 pages for expected errors):
- Missing file / empty filename: `Both files are required!`
- Unsupported letter extension: `Unsupported file type for letter. Only .docx and .pdf are allowed.`
- Empty/unreadable template text: `No text could be extracted from the template...`
- Unreadable names encoding / empty names file: `No names found in the names file.` (other `ValueError` text for decode errors)
- Empty word or placeholder for the selected method: corresponding `... is required.` message
- Missing word/placeholder in a DOCX template: `The word "..." was not found in the letter template.` / `The placeholder "..." was not found in the letter template.`
- Missing word/placeholder in a PDF template: `The word "..." was not found in the PDF template.` / `The placeholder "..." was not found in the PDF template.`
- Limits: `Too many names. Maximum is 1000.`, `The PDF template is too large (maximum 5 MB).`, `The PDF template has too many pages (maximum 50).`, `Upload too large. Maximum total upload size is 10 MB.`
- DOCX output with non-DOCX template: `DOCX output requires a .docx letter template.`
- Preview errors use the same messages but return HTTP 400 to the fetch request and are displayed in the preview panel.

Uploads and output are per-request temporary data; concurrent requests do not overwrite each other's files. The resulting PDF is returned from memory.

## Testing
```bash
python -m unittest test_app.py
```
Covers `after_word`, `replace_placeholder`, DOCX header/table extraction, in-place PDF layout/style/drawing preservation, multi-page/multi-recipient PDF copying, repeated placeholder replacement, multi-match `after_word` rules in DOCX/PDF, missing DOCX/PDF error flashes, DOCX format-preserving output (formatting, split runs, headers), per-recipient PDF ZIP, input limits (names, PDF size/pages, upload 413), long-name fitting, Unicode names and fallback fonts (Cyrillic, Greek, CJK, Arabic, Hebrew, Devanagari, Tamil, Thai), exact complex-script extraction/search via rewritten ToUnicode CMaps and PDF ZIP extraction, Unicode DOCX text and names, first-page preview PNG for first recipient/template types, preview validation errors, preview UI controls, missing files, unsupported types, empty names, and missing word.

GitHub Actions runs the suite on pushes to `development`/`main` and on pull requests (`.github/workflows/tests.yml`).

## Project structure
```
app.py                 Flask app: routes, extraction, personalization, PDF rendering
templates/index.html   Upload form + method/output-format toggles + preview panel
static/style.css       Neubrutalist UI styles + desktop preview layout
fonts/                 Bundled DejaVuSans.ttf + license for DOCX-path PDF text
script.py              Standalone legacy PyPDF2 text-replacement CLI (unused by the app)
test_app.py            Unittest suite (Flask test client + pdfplumber assertions)
requirements.txt       Python dependencies (including PyMuPDF)
vercel.json            Vercel Python build + catch-all route
CONTEXT.md             Architecture/constraints notes for maintainers
DOCUMENT.md            This document
```

## Deploying
`vercel.json` builds `app.py` via `@vercel/python` and routes every path to it. `app.py` exposes the module-level Flask `app` WSGI callable, so no separate `wsgi.py` entrypoint is required. Set `SECRET_KEY` in the Vercel project env vars (see Configuration). Uploads use a per-request temp directory (`tempfile.TemporaryDirectory`), so the deployment must allow writes to the system temp dir; temporary files are deleted after each request. `FLASK_DEBUG` stays off unless explicitly set to `1`.

## Standalone script (`script.py`)
Not part of the web flow. Legacy helper that rewrites text inside PDF content streams:

```bash
python script.py -i input.pdf
```
Writes `<input>.result.pdf` with a hardcoded replacement map (`PDF` → `DOC`). Uses PyPDF2 3 API (`PdfReader`/`PdfWriter`, `get_data`/`set_data`).
