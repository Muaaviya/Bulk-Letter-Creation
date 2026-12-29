import os
import re
import tempfile
from io import BytesIO

from docx import Document
from fpdf import FPDF, set_global
from flask import Flask, flash, redirect, render_template, request, send_file
from werkzeug.utils import secure_filename

FONT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fonts', 'DejaVuSans.ttf')
set_global('FPDF_CACHE_MODE', 1)  # don't write .pkl cache next to the font (read-only deploys)

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY') or os.urandom(24)


@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        letter_file = request.files.get('letter')
        names_file = request.files.get('names')
        personalize_method = request.form.get('personalize_method')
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
                pdf_bytes = generate_letters(letter_path, names_path, personalize_method, word, placeholder)
            except (ValueError, ImportError) as e:
                flash(str(e))
                return redirect(request.url)
        return send_file(
            BytesIO(pdf_bytes),
            mimetype='application/pdf',
            as_attachment=True,
            download_name='Personalized_Letters.pdf',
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
        try:
            import pdfplumber
        except ImportError:
            raise ImportError('Please install pdfplumber: pip install pdfplumber')
        text = ''
        with pdfplumber.open(letter_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + '\n'
        return text
    raise ValueError('Unsupported file type for letter. Only .docx and .pdf are allowed.')


def personalize_after_word(letter_text, name, word):
    # Match the word plus the token already on that line (e.g. "Dear John,") up to a comma/colon.
    pattern = re.compile(
        r'(' + re.escape(word) + r'\b)([ \t]*)([^,\n:]*)([,:]?)',
        re.IGNORECASE,
    )
    def replacer(match):
        w, space, existing, punct = match.groups()
        if existing.strip():
            return f"{w}{space}{name}{punct}"
        return f"{w}{space or ' '}{name}{punct or ', '}"
    return pattern.subn(replacer, letter_text, count=1)


def generate_letters(letter_path, names_path, personalize_method, word, placeholder):
    letter_text = extract_letter_text(letter_path)
    if not letter_text.strip():
        raise ValueError('No text could be extracted from the template. If you uploaded a PDF, it may be a scanned image or use a non-standard format. Try using a different file or a DOCX template.')

    with open(names_path, 'r', encoding='utf-8') as f:
        names = [line.strip() for line in f if line.strip()]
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

    pdf = FPDF()
    margin = 20  # mm
    pdf.set_auto_page_break(auto=True, margin=margin)
    pdf.add_font('DejaVu', '', FONT_PATH, uni=True)
    pdf.set_font('DejaVu', '', 12)
    for name in names:
        pdf.add_page()
        pdf.set_margins(margin, margin, margin)
        if personalize_method == 'after_word' and word:
            personalized, _ = personalize_after_word(letter_text, name, word)
        elif personalize_method == 'replace_placeholder' and placeholder:
            personalized = letter_text.replace(placeholder, name)
        else:
            personalized = letter_text
        for line in personalized.split('\n'):
            pdf.multi_cell(0, 10, line)
    return pdf.output(dest='S').encode('latin1')


if __name__ == '__main__':
    app.run(debug=os.environ.get('FLASK_DEBUG', '0') == '1')
