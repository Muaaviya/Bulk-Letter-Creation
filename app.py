from flask import Flask, render_template, request, send_file, redirect, url_for, flash
import os
from werkzeug.utils import secure_filename
from docx import Document
from fpdf import FPDF
import tempfile

app = Flask(__name__)
app.secret_key = 'your_secret_key'
UPLOAD_FOLDER = tempfile.gettempdir()
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        letter_file = request.files.get('letter')
        names_file = request.files.get('names')
        personalize_method = request.form.get('personalize_method')
        word = request.form.get('word')
        placeholder = request.form.get('placeholder')
        if not letter_file or not names_file:
            flash('Both files are required!')
            return redirect(request.url)
        letter_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(letter_file.filename))
        names_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(names_file.filename))
        letter_file.save(letter_path)
        names_file.save(names_path)
        output_pdf = generate_letters(letter_path, names_path, personalize_method, word, placeholder)
        return send_file(output_pdf, as_attachment=True, download_name='Personalized_Letters.pdf')
    return render_template('index.html')

def generate_letters(letter_path, names_path, personalize_method, word, placeholder):
    ext = os.path.splitext(letter_path)[1].lower()
    letter_text = ''
    if ext == '.docx':
        doc = Document(letter_path)
        letter_text = '\n'.join([p.text for p in doc.paragraphs])
    elif ext == '.pdf':
        try:
            import pdfplumber
        except ImportError:
            raise ImportError('Please install pdfplumber: pip install pdfplumber')
        letter_text = ''
        with pdfplumber.open(letter_path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    letter_text += text + '\n'
    else:
        raise ValueError('Unsupported file type for letter. Only .docx and .pdf are allowed.')

    # Show error if no text was extracted
    if not letter_text.strip():
        raise ValueError('No text could be extracted from the template. If you uploaded a PDF, it may be a scanned image or use a non-standard format. Try using a different file or a DOCX template.')

    # Read names from text file
    with open(names_path, 'r', encoding='utf-8') as f:
        names = [line.strip() for line in f if line.strip()]
    # Create PDF
    pdf = FPDF()
    margin = 20  # mm
    pdf.set_auto_page_break(auto=True, margin=margin)
    import re
    for name in names:
        pdf.add_page()
        pdf.set_margins(margin, margin, margin)
        if personalize_method == 'after_word' and word:
            # Insert name after the specified word (case-insensitive, with or without comma/colon)
            pattern = re.compile(r'(' + re.escape(word) + r'\s*)([,:]?\s*)', re.IGNORECASE)
            def replacer(match):
                w = match.group(1)
                after = match.group(2)
                return f"{w}{name}{after if after.strip() else ', '}"
            result, count = pattern.subn(replacer, letter_text, count=1)
            personalized = result if count > 0 else letter_text
        elif personalize_method == 'replace_placeholder' and placeholder:
            personalized = letter_text.replace(placeholder, name)
        else:
            personalized = letter_text
        pdf.set_font('Arial', '', 12)
        for line in personalized.split('\n'):
            pdf.multi_cell(0, 10, line)
    output_path = os.path.join(tempfile.gettempdir(), 'Personalized_Letters.pdf')
    pdf.output(output_path)
    return output_path

if __name__ == '__main__':
    app.run(debug=True)
