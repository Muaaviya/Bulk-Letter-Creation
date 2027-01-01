# CONTEXT.md

Working notes for anyone (human or agent) changing this repo.

## What it is
Flask web app that generates a bulk PDF of personalized copies of one letter. Operator uploads a letter template (`.docx` or text-based `.pdf`) and a `.txt` list (one recipient name per line), picks a personalization strategy in the UI, and downloads `Personalized_Letters.pdf` with one page block per name. PDF templates are edited in place with PyMuPDF so their original layout, graphics, and images are preserved; DOCX templates are reflowed as plain text.

## Stack / runtime
- Python 3, Flask 3 (`requirements.txt`)
- `python-docx` — DOCX text extraction (headers, paragraphs, tables, footers)
- `PyMuPDF` (`fitz`) 1.24.11 — in-place PDF text redaction/replacement preserving page layout; `insert_htmlbox` supplies Unicode shaping and built-in Noto/Droid fallback fonts for non-Latin names
- `pdfplumber` — PDF text extraction (used by tests/legacy helper)
- `fpdf` 1.7.2 — output PDF rendering for DOCX templates (bundled DejaVu Sans 12 via `fonts/DejaVuSans.ttf`, 10 mm line height, 20 mm margins; `FPDF_CACHE_MODE=1`)
- Deploy target: Vercel (`vercel.json` routes all paths to `app.py` with `@vercel/python`)
- `.venv/` is local only, gitignored

## Files
- `app.py` — only entrypoint. `index()` route (`GET`/`POST` `/`) handles upload and download. `preview()` route (`POST /preview`) returns a PNG of page 1 for the first recipient. `extract_letter_text(letter_path)` extracts DOCX template text. `generate_letters(...)` reads/validates inputs and dispatches: `.pdf` templates go to `generate_pdf_letters_in_place(...)` (PyMuPDF text replacement on the original pages), `.docx` templates go through the plain-text FPDF reflow path. `_read_first_name` reads the first non-empty name; `render_preview_png` renders page 0 with PyMuPDF at 120 dpi.
- `templates/index.html` — `.layout` wrapper with the main `.container` form and sibling preview `aside`: two file inputs, radio for method (`after_word` default / `replace_placeholder`), conditional word/placeholder text inputs, Preview First Page + Generate buttons, flash messages. Inline JS fetches `/preview` with `FormData`, displays the returned PNG via an object URL, toggles `.layout.has-preview`, and shows errors inline.
- `static/style.css` — neubrutalist styling; file inputs hidden behind `.custom-file-label`. At `min-width: 1280px`, `.layout` is a centered grid; adding `.has-preview` animates the main container left while the 440px preview panel slides in on the right. Below 1280px the preview stacks below the form (mobile/tablet unchanged).
- `script.py` — standalone legacy CLI using PyPDF2 to substitute text ops inside a PDF (`-i input.pdf`, hardcoded `PDF`→`DOC`). Not imported by the app.
- `test_app.py` — unittest suite using Flask test client (`python -m unittest test_app.py`).
- `.github/workflows/tests.yml` — CI: Python 3.11, installs `requirements.txt`, runs `python -m unittest test_app.py -v` on pushes to `development`/`main` and pull requests.
- `.env.example` — documented `SECRET_KEY`/`FLASK_DEBUG` variable names (`.env` is gitignored and not auto-loaded).
- `requirements.txt`, `vercel.json`, `README.md`.

## Request flow
1. POST `/` requires both files with non-empty filenames; otherwise flash + redirect to same URL.
2. A fresh `tempfile.TemporaryDirectory()` is created per request; uploads are saved there under `secure_filename`. Output stays in memory (no shared temp output filename).
3. Names read UTF-8, stripped, blank lines dropped. Empty list raises `ValueError`. Method inputs validated: `after_word` needs non-empty `word` (stripped), `replace_placeholder` needs non-empty `placeholder`. Unsupported extensions raise `ValueError`.
4. **DOCX template path**: text extracted via headers, body paragraphs, table cells, footers (`extract_letter_text`); empty text raises `ValueError`. Per name a new PDF page is built with FPDF:
   - `after_word`: case-insensitive regex `word` + optional `,`/`:`, first match only; inserts `name` after word (adds `, ` when no existing separator). No match → name silently not inserted.
   - `replace_placeholder`: literal `str.replace` of placeholder.
5. **PDF template path** (`generate_pdf_letters_in_place`): rejects PDFs with no extractable text. Per name, reopens the original PDF with PyMuPDF and:
   - `replace_placeholder`: finds all literal occurrences per line via `rawdict` char positions, redacts the placeholder (plus adjacent sentence punctuation), and redraws `name` + punctuation at the original origin using the matched span's size/color and a base-14 Times/Helvetica/Courier alias (bold/italic preserved). Font size shrinks to fit available width before following text.
   - `after_word`: case-insensitive word-boundary first match; replaces an existing token after the word up to `,`/`:` (redrawing punctuation after the name), or inserts the name after the word when no token exists (preserving existing spacing/punctuation).
   - Latin-1 replacement text uses `insert_text` with base-14 aliases. Non-Latin-1 text (Cyrillic, Greek, CJK, Arabic, Hebrew, Indic, Thai, etc.) uses `insert_htmlbox` with CSS mapping the same family/weight/style/size/color; MuPDF shapes the text and supplies built-in Noto/Droid fallback fonts. Width is measured once in a scratch document so long names shrink to fit before following text.
   - Only matched text is redacted (`images=PDF_REDACT_IMAGE_NONE`, `graphics=PDF_REDACT_LINE_ART_NONE`), so images, vector graphics, page size, and untouched text stay in place. Missing placeholder/word raises `ValueError`.
   - Each personalized copy's pages are appended to the output document with `insert_pdf`. When Unicode HTML was used, pages are flattened with `clean_contents()` (so downstream extractors see the text), output fonts are subset with `subset_fonts()`, and bytes are saved deflated with garbage collection.
6. Output bytes are sent as attachment `Personalized_Letters.pdf` from `BytesIO`.
7. `(ValueError, ImportError)` from generation is flashed and redirected back to the form.
8. **Preview** (`POST /preview`): validates the same inputs, saves uploads to a temp dir, takes the first non-empty name into a temp one-name text file, runs `generate_letters` (so DOCX and PDF in-place paths match output), renders page 1 as PNG with PyMuPDF (`dpi=120`), and returns `image/png` with `Cache-Control: no-store`. Validation/generation errors return `400 text/plain` shown inline in the preview panel instead of flash/redirect.

## Configuration
- `SECRET_KEY` env var sets Flask `secret_key`; otherwise a random per-process key is generated. Set it in production (`vercel env add SECRET_KEY production`) so flash sessions survive across instances/restarts.
- `FLASK_DEBUG=1` enables debug mode under `python app.py` (off by default).
- WSGI: `app.py` exposes `app` at module level; Vercel routes to it directly, no separate `wsgi.py` needed.
- CI: `.github/workflows/tests.yml` runs `test_app.py` on Python 3.11 for pushes to `development`/`main` and PRs.

## Constraints / known rough edges
- DOCX output is plain paragraphs reflowed with `multi_cell`; original DOCX layout/styling is discarded.
- PDF templates keep layout/graphics/images, but custom fonts are approximated by base-14 Times/Helvetica/Courier aliases (matching size/color/bold/italic) for Latin-1 names and MuPDF built-in fallback families (Nimbus/Noto/Droid) for other scripts. Placeholder/word matches are single-line only; rotated pages are not special-cased; scanned PDFs are rejected.
- Complex-script shaping is done by MuPDF's HTML layout; text extraction/search of shaped scripts may return glyph forms or `(cid:...)` tokens even though rendering is correct. Rare glyphs outside MuPDF's built-in fallback coverage render blank.
- DOCX `after_word`: only the first occurrence is personalized; no match leaves text unchanged. PDF `after_word`: first match only, missing match now errors.
- `script.py` is legacy and untouched by tests; its BT/ET line-based replacement only matches uncompressed single-command lines (fpdf output is unaffected).
- DOCX table cells are appended after body paragraphs and merged cells may repeat text; headers/footers only included when defined (not inherited).

## Conventions
- Single-file backend; keep new logic in `app.py` unless it genuinely doesn't belong in the request path.
- Flat template/static layout; no JS build step (inline script only for toggling inputs).
- Run `.venv/Scripts/python.exe -m unittest test_app.py` for changes to app behavior.
