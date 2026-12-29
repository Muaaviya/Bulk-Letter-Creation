# CONTEXT.md

Working notes for anyone (human or agent) changing this repo.

## What it is
Flask web app that generates a bulk PDF of personalized copies of one letter. Operator uploads a letter template (`.docx` or text-based `.pdf`) and a `.txt` list (one recipient name per line), picks a personalization strategy in the UI, and downloads `Personalized_Letters.pdf` with one page block per name.

## Stack / runtime
- Python 3, Flask 3 (`requirements.txt`)
- `python-docx` — DOCX text extraction (headers, paragraphs, tables, footers)
- `pdfplumber` — PDF text extraction
- `fpdf` 1.7.2 — output PDF rendering with bundled `DejaVuSans.ttf` (12 pt, 10 mm line height, 20 mm margins); `fonts/` holds the font + license
- Deploy target: Vercel (`vercel.json` routes all paths to `app.py` with `@vercel/python`)
- `.venv/` is local only, gitignored

## Files
- `app.py` — only entrypoint. `index()` route (`GET`/`POST` `/`) handles upload and download. `extract_letter_text(letter_path)` extracts template text. `personalize_after_word(letter_text, name, word)` replaces/inserts the salutation name. `generate_letters(letter_path, names_path, personalize_method, word, placeholder)` validates, personalizes, and returns PDF bytes.
- `fonts/DejaVuSans.ttf`, `fonts/LICENSE_DEJAVU` — Unicode font for PDF output.
- `templates/index.html` — single form: two file inputs, radio for method (`after_word` default / `replace_placeholder`), conditional word/placeholder text inputs, flash messages.
- `static/style.css` — neubrutalist styling; file inputs hidden behind `.custom-file-label`.
- `script.py` — standalone legacy CLI using PyPDF2 to substitute text ops inside a PDF (`-i input.pdf`, hardcoded `PDF`→`DOC`). Not imported by the app.
- `test_app.py` — unittest suite using Flask test client (`python -m unittest test_app.py`).
- `requirements.txt`, `vercel.json`, `README.md`.

## Request flow
1. POST `/` requires both files with non-empty filenames; otherwise flash + redirect to same URL.
2. A fresh `tempfile.TemporaryDirectory()` is created per request; uploads are saved there under `secure_filename`. Output stays in memory (no shared temp output filename).
3. Letter text extracted: DOCX via header paragraphs, body paragraphs, table cells, footer paragraphs; PDF via `pdfplumber`. Empty text raises `ValueError`. Unsupported extension raises `ValueError`.
4. Names read UTF-8, stripped, blank lines dropped. Empty list raises `ValueError`.
5. Method inputs validated: `after_word` needs non-empty `word` (stripped), `replace_placeholder` needs non-empty `placeholder`. If `word` (case-insensitive) or `placeholder` is absent from the template, `ValueError` is raised so the request redirects with a flash instead of silently emitting unpersonalized letters.
6. Per name, new PDF page:
   - `after_word`: case-insensitive match of `word` (word boundary) on the same line, first occurrence only. If text already follows `word` before `,`/`:`/newline (e.g. `Dear John,`), that token is replaced with `name` preserving trailing punctuation (`Dear Asha,`). Otherwise `name` is inserted after the word, adding `, ` when no punctuation exists.
   - `replace_placeholder`: literal `str.replace` of placeholder (all occurrences).
   - fallback: unmodified text.
7. PDF bytes returned from `generate_letters` via `pdf.output(dest='S')` (latin-1), sent as attachment `Personalized_Letters.pdf` from `BytesIO`.
8. `(ValueError, ImportError)` from generation is flashed and redirected back to the form.

## Configuration
- `SECRET_KEY` env var sets Flask `secret_key`; otherwise a random per-process key is generated. Set it in production so flash sessions survive across instances/restarts.
- `FLASK_DEBUG=1` enables debug mode under `python app.py` (off by default).

## Constraints / known rough edges
- Output text is plain paragraphs reflowed with `multi_cell`; original DOCX/PDF layout, styling, and images are discarded.
- PDF extraction loses layout across pages; scanned PDFs yield no text and are rejected.
- Bundled DejaVu Sans covers Latin, Greek, Cyrillic, and common symbols; CJK/Indic/Arabic glyphs and complex shaping are not supported by fpdf 1.7 (bundle another TTF and adjust `FONT_PATH`/`add_font` to extend).
- Only first occurrence of `word` is personalized per letter; missing word/placeholder now errors out instead of emitting unchanged copies.
- `script.py` is legacy and untouched by tests; its BT/ET line-based replacement only matches uncompressed single-command lines (fpdf output is unaffected).
- DOCX table cells are appended after body paragraphs and merged cells may repeat text; headers/footers only included when defined (not inherited).

## Conventions
- Single-file backend; keep new logic in `app.py` unless it genuinely doesn't belong in the request path.
- Flat template/static layout; no JS build step (inline script only for toggling inputs).
- Run `.venv/Scripts/python.exe -m unittest test_app.py` for changes to app behavior.
