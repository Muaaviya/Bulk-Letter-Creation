import os
import re
import tempfile
import zipfile
from io import BytesIO

from docx import Document
from fpdf import FPDF, set_global
from flask import Flask, flash, redirect, render_template, request, send_file
from PyPDF2 import PdfReader, PdfWriter
from werkzeug.utils import secure_filename

FONT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fonts', 'DejaVuSans.ttf')
set_global('FPDF_CACHE_MODE', 1)  # don't write .pkl cache next to the font (read-only deploys)

MAX_CONTENT_LENGTH = 10 * 1024 * 1024  # total upload size
MAX_NAMES = 1000
MAX_PDF_PAGES = 50
MAX_PDF_BYTES = 5 * 1024 * 1024  # PDF letter template size


def _format_size(num_bytes):
    return f'{num_bytes / (1024 * 1024):g} MB'


app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = MAX_CONTENT_LENGTH
app.secret_key = os.environ.get('SECRET_KEY') or os.urandom(24)


@app.errorhandler(413)
def upload_too_large(_error):
    limit = app.config.get('MAX_CONTENT_LENGTH') or MAX_CONTENT_LENGTH
    flash(f'Upload too large. Maximum total upload size is {_format_size(limit)}.')
    return redirect('/')


@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        letter_file = request.files.get('letter')
        names_file = request.files.get('names')
        personalize_method = request.form.get('personalize_method')
        output_format = request.form.get('output_format', 'pdf')
        word = request.form.get('word')
        placeholder = request.form.get('placeholder')
        if not letter_file or not letter_file.filename or not names_file or not names_file.filename:
            flash('Both files are required!')
            return redirect(request.url)
        with tempfile.TemporaryDirectory() as tmpdir:
            letter_path = os.path.join(tmpdir, secure_filename(letter_file.filename))
            names_path = os.path.join(tmpdir, secure_filename(names_file.filename))
            letter_file.save(letter_path)
            names_file.save(names_path)
            try:
                if output_format == 'docx':
                    result_bytes = generate_docx_letters(letter_path, names_path, personalize_method, word, placeholder)
                    mimetype, download_name = 'application/zip', 'Personalized_Letters.zip'
                elif output_format == 'pdf':
                    result_bytes = generate_letters(letter_path, names_path, personalize_method, word, placeholder)
                    mimetype, download_name = 'application/pdf', 'Personalized_Letters.pdf'
                elif output_format == 'pdf_zip':
                    result_bytes = generate_pdf_letters_zip(letter_path, names_path, personalize_method, word, placeholder)
                    mimetype, download_name = 'application/zip', 'Personalized_Letters.zip'
                else:
                    raise ValueError('Unsupported output format.')
            except (ValueError, ImportError) as e:
                flash(str(e))
                return redirect(request.url)
        return send_file(
            BytesIO(result_bytes),
            mimetype=mimetype,
            as_attachment=True,
            download_name=download_name,
        )
    return render_template('index.html')


def extract_letter_text(letter_path):
    ext = os.path.splitext(letter_path)[1].lower()
    if ext == '.docx':
        doc = Document(letter_path)
        parts = []
        for section in doc.sections:
            if not section.header.is_linked_to_previous:
                parts.extend(p.text for p in section.header.paragraphs)
        parts.extend(p.text for p in doc.paragraphs)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
        for section in doc.sections:
            if not section.footer.is_linked_to_previous:
                parts.extend(p.text for p in section.footer.paragraphs)
        return '\n'.join(parts)
    if ext == '.pdf':
        if os.path.getsize(letter_path) > MAX_PDF_BYTES:
            raise ValueError(f'The PDF template is too large (maximum {_format_size(MAX_PDF_BYTES)}).')
        try:
            import pdfplumber
        except ImportError:
            raise ImportError('Please install pdfplumber: pip install pdfplumber')
        text = ''
        with pdfplumber.open(letter_path) as pdf:
            if len(pdf.pages) > MAX_PDF_PAGES:
                raise ValueError(f'The PDF template has too many pages (maximum {MAX_PDF_PAGES}).')
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + '\n'
        return text
    raise ValueError('Unsupported file type for letter. Only .docx and .pdf are allowed.')


def _after_word_pattern(word):
    # Match the word plus the token already on that line (e.g. "Dear John,") up to a comma/colon.
    return re.compile(
        r'(' + re.escape(word) + r'\b)([ \t]*)([^,\n:]*)([,:]?)',
        re.IGNORECASE,
    )


def _after_word_replacement(match, name):
    w, space, existing, punct = match.groups()
    if existing.strip():
        return f"{w}{space}{name}{punct}"
    return f"{w}{space or ' '}{name}{punct or ', '}"


def personalize_after_word(letter_text, name, word):
    return _after_word_pattern(word).subn(lambda m: _after_word_replacement(m, name), letter_text)


def load_letter_inputs(letter_path, names_path, personalize_method, word, placeholder):
    letter_text = extract_letter_text(letter_path)
    if not letter_text.strip():
        raise ValueError('No text could be extracted from the template. If you uploaded a PDF, it may be a scanned image or use a non-standard format. Try using a different file or a DOCX template.')

    names = []
    with open(names_path, 'r', encoding='utf-8') as f:
        for line in f:
            name = line.strip()
            if not name:
                continue
            if len(names) >= MAX_NAMES:
                raise ValueError(f'Too many names. Maximum is {MAX_NAMES}.')
            names.append(name)
    if not names:
        raise ValueError('No names found in the names file.')

    if personalize_method == 'after_word':
        word = (word or '').strip()
        if not word:
            raise ValueError('A word to insert after is required.')
        _, count = personalize_after_word(letter_text, 'x', word)
        if count == 0:
            raise ValueError(f'The word "{word}" was not found in the letter template.')
    elif personalize_method == 'replace_placeholder':
        if not (placeholder or '').strip():
            raise ValueError('A placeholder to replace is required.')
        if placeholder not in letter_text:
            raise ValueError(f'The placeholder "{placeholder}" was not found in the letter template.')
    else:
        raise ValueError('Unsupported personalization method.')
    return letter_text, names, word


def _docx_paragraphs(doc):
    for section in doc.sections:
        if not section.header.is_linked_to_previous:
            yield from section.header.paragraphs
    yield from doc.paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs
    for section in doc.sections:
        if not section.footer.is_linked_to_previous:
            yield from section.footer.paragraphs


def _paragraph_text(paragraph):
    return ''.join(run.text for run in paragraph.runs)


def _replace_span_in_paragraph(paragraph, start, end, replacement):
    pos = 0
    inserted = False
    for run in paragraph.runs:
        text = run.text
        run_start = pos
        run_end = pos + len(text)
        pos = run_end
        if run_end <= start or run_start >= end:
            continue
        local_start = max(start, run_start) - run_start
        local_end = min(end, run_end) - run_start
        if inserted:
            run.text = text[:local_start] + text[local_end:]
        else:
            run.text = text[:local_start] + replacement + text[local_end:]
            inserted = True


def _replace_text_in_paragraph(paragraph, placeholder, name):
    text = _paragraph_text(paragraph)
    starts = []
    idx = text.find(placeholder)
    while idx != -1:
        starts.append(idx)
        idx = text.find(placeholder, idx + len(placeholder))
    for start in reversed(starts):
        _replace_span_in_paragraph(paragraph, start, start + len(placeholder), name)


def _personalize_docx(doc, personalize_method, word, placeholder, name):
    if personalize_method == 'replace_placeholder':
        for paragraph in _docx_paragraphs(doc):
            _replace_text_in_paragraph(paragraph, placeholder, name)
    else:
        pattern = _after_word_pattern(word)
        for paragraph in _docx_paragraphs(doc):
            text = _paragraph_text(paragraph)
            matches = list(pattern.finditer(text))
            for match in reversed(matches):
                _replace_span_in_paragraph(paragraph, match.start(), match.end(), _after_word_replacement(match, name))


def _safe_file_name(index, name, extension):
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).strip(' .') or 'letter'
    return f'{index:03d}_{safe}{extension}'


def generate_docx_letters(letter_path, names_path, personalize_method, word, placeholder):
    if os.path.splitext(letter_path)[1].lower() != '.docx':
        raise ValueError('DOCX output requires a .docx letter template.')
    _, names, word = load_letter_inputs(letter_path, names_path, personalize_method, word, placeholder)

    output = BytesIO()
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
        for index, name in enumerate(names, start=1):
            doc = Document(letter_path)
            _personalize_docx(doc, personalize_method, word, placeholder, name)
            buf = BytesIO()
            doc.save(buf)
            archive.writestr(_safe_file_name(index, name, '.docx'), buf.getvalue())
    return output.getvalue()


def _personalize_text(letter_text, personalize_method, word, placeholder, name):
    if personalize_method == 'after_word':
        personalized, _ = personalize_after_word(letter_text, name, word)
        return personalized
    if personalize_method == 'replace_placeholder':
        return letter_text.replace(placeholder, name)
    return letter_text


def _render_combined_pdf(letter_text, names, personalize_method, word, placeholder):
    pdf = FPDF()
    margin = 20  # mm
    pdf.set_auto_page_break(auto=True, margin=margin)
    pdf.add_font('DejaVu', '', FONT_PATH, uni=True)
    pdf.set_font('DejaVu', '', 12)
    page_ranges = []
    for name in names:
        start_page = pdf.page + 1
        pdf.add_page()
        pdf.set_margins(margin, margin, margin)
        personalized = _personalize_text(letter_text, personalize_method, word, placeholder, name)
        for line in personalized.split('\n'):
            pdf.multi_cell(0, 10, line)
        page_ranges.append((start_page, pdf.page))
    return pdf.output(dest='S').encode('latin1'), page_ranges


def generate_letters(letter_path, names_path, personalize_method, word, placeholder):
    letter_text, names, word = load_letter_inputs(letter_path, names_path, personalize_method, word, placeholder)
    pdf_bytes, _ = _render_combined_pdf(letter_text, names, personalize_method, word, placeholder)
    return pdf_bytes


def generate_pdf_letters_zip(letter_path, names_path, personalize_method, word, placeholder):
    letter_text, names, word = load_letter_inputs(letter_path, names_path, personalize_method, word, placeholder)
    combined_pdf, page_ranges = _render_combined_pdf(letter_text, names, personalize_method, word, placeholder)
    reader = PdfReader(BytesIO(combined_pdf))

    output = BytesIO()
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
        for index, (name, (start_page, end_page)) in enumerate(zip(names, page_ranges), start=1):
            writer = PdfWriter()
            for page_index in range(start_page - 1, end_page):
                writer.add_page(reader.pages[page_index])
            buf = BytesIO()
            writer.write(buf)
            archive.writestr(_safe_file_name(index, name, '.pdf'), buf.getvalue())
    return output.getvalue()


if __name__ == '__main__':
    app.run(debug=os.environ.get('FLASK_DEBUG', '0') == '1')
