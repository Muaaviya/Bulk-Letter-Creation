import os
import re
import tempfile
from io import BytesIO

import fitz
from docx import Document
from fpdf import FPDF
from flask import Flask, flash, redirect, render_template, request, send_file
from werkzeug.utils import secure_filename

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


_PDF_FONT_ALIASES = {
    'helv': {(False, False): 'helv', (True, False): 'hebo', (False, True): 'heit', (True, True): 'hebi'},
    'tiro': {(False, False): 'tiro', (True, False): 'tibo', (False, True): 'tiit', (True, True): 'tibi'},
    'cour': {(False, False): 'cour', (True, False): 'cobo', (False, True): 'coit', (True, True): 'cobi'},
}


def _pdf_char_lines(page):
    lines = []
    data = page.get_text('rawdict')
    for block in data.get('blocks', []):
        if block.get('type') != 0:
            continue
        for line in block.get('lines', []):
            chars = []
            for span in line.get('spans', []):
                for ch in span.get('chars', []):
                    chars.append({
                        'c': ch['c'],
                        'bbox': fitz.Rect(ch['bbox']),
                        'origin': ch['origin'],
                        'font': span.get('font', ''),
                        'size': span.get('size', 12) or 12,
                        'color': span.get('color', 0),
                        'flags': span.get('flags', 0),
                    })
            if chars:
                lines.append((''.join(c['c'] for c in chars), chars))
    return lines


def _pdf_style(ch):
    lower = (ch['font'] or '').lower()
    flags = ch['flags']
    bold = bool(flags & fitz.TEXT_FONT_BOLD) or any(w in lower for w in ('bold', 'black', 'heavy'))
    italic = bool(flags & fitz.TEXT_FONT_ITALIC) or any(w in lower for w in ('italic', 'oblique'))
    if 'courier' in lower or 'mono' in lower or (flags & fitz.TEXT_FONT_MONOSPACED):
        base = 'cour'
    elif 'times' in lower or (flags & fitz.TEXT_FONT_SERIFED):
        base = 'tiro'
    else:
        base = 'helv'
    alias = _PDF_FONT_ALIASES[base][(bold, italic)]
    size = float(ch['size'])
    color = fitz.sRGB_to_pdf(ch['color'])
    return alias, size, color


def _pdf_union_rect(chars):
    rect = fitz.Rect(chars[0]['bbox'])
    for ch in chars[1:]:
        rect |= fitz.Rect(ch['bbox'])
    return rect


def _pdf_max_width(page, chars, next_index, start_x):
    next_x = None
    for ch in chars[next_index:]:
        if ch['c'].strip():
            next_x = ch['bbox'].x0
            break
    if next_x is None:
        margin = min(36.0, max(0.0, page.rect.width * 0.05))
        next_x = page.rect.x1 - margin
    return max(1.0, next_x - start_x - 0.5)


def _pdf_fit_fontsize(text, fontname, fontsize, max_width):
    size = fontsize
    while size > 4 and fitz.get_text_length(text, fontname=fontname, fontsize=size) > max_width:
        size -= 0.5
    return size


def _pdf_make_edit(page, chars, redact_range, origin, new_text, style_char, next_index):
    fontname, size, color = _pdf_style(style_char)
    max_width = _pdf_max_width(page, chars, next_index, origin[0])
    fontsize = _pdf_fit_fontsize(new_text, fontname, size, max_width)
    redact_rect = _pdf_union_rect(chars[redact_range[0]:redact_range[1]]) if redact_range else None
    return {
        'redact': redact_rect,
        'origin': (origin[0], origin[1]),
        'text': new_text,
        'fontname': fontname,
        'fontsize': fontsize,
        'color': color,
    }


def _pdf_placeholder_edits(page, placeholder, name):
    edits = []
    for line_text, chars in _pdf_char_lines(page):
        start = 0
        while True:
            idx = line_text.find(placeholder, start)
            if idx < 0:
                break
            end = idx + len(placeholder)
            suffix = ''
            consume_end = end
            while consume_end < len(chars) and chars[consume_end]['c'] in ',;:.!?':
                suffix += chars[consume_end]['c']
                consume_end += 1
            origin = chars[idx]['origin']
            edits.append(_pdf_make_edit(
                page, chars, (idx, consume_end), origin, name + suffix, chars[idx], consume_end,
            ))
            start = end
    return edits


def _pdf_after_word_edits(page, word, name):
    pattern = re.compile(r'\b' + re.escape(word) + r'\b', re.IGNORECASE)
    for line_text, chars in _pdf_char_lines(page):
        match = pattern.search(line_text)
        if not match:
            continue
        word_start, word_end = match.start(), match.end()
        i = word_end
        while i < len(chars) and chars[i]['c'] in ' \t':
            i += 1
        token_start = i
        punct_idx = None
        j = i
        while j < len(chars) and chars[j]['c'] not in ',:':
            j += 1
        if j < len(chars) and chars[j]['c'] in ',:':
            punct_idx = j
        token_end = punct_idx if punct_idx is not None else len(chars)
        while token_end > token_start and chars[token_end - 1]['c'] in ' \t':
            token_end -= 1

        if token_end > token_start:
            punct = chars[punct_idx]['c'] if punct_idx is not None else ''
            consume_end = (punct_idx + 1) if punct_idx is not None else token_end
            start_char = chars[token_start]
            return [_pdf_make_edit(
                page, chars, (token_start, consume_end), start_char['origin'],
                name + punct, start_char, consume_end,
            )]
        if punct_idx is not None:
            punct = chars[punct_idx]['c']
            start_char = chars[punct_idx]
            prefix = '' if i > word_end else ' '
            return [_pdf_make_edit(
                page, chars, (punct_idx, punct_idx + 1), start_char['origin'],
                prefix + name + punct, start_char, punct_idx + 1,
            )]
        last = chars[word_end - 1]
        origin = (last['bbox'].x1, last['origin'][1])
        return [_pdf_make_edit(
            page, chars, None, origin, ' ' + name + ', ', last, word_end,
        )]
    return []


def _apply_pdf_page_edits(page, edits):
    if not edits:
        return
    for edit in edits:
        if edit['redact'] is not None:
            page.add_redact_annot(edit['redact'], fill=False)
    page.apply_redactions(
        images=fitz.PDF_REDACT_IMAGE_NONE,
        graphics=fitz.PDF_REDACT_LINE_ART_NONE,
        text=fitz.PDF_REDACT_TEXT_REMOVE,
    )
    for edit in edits:
        page.insert_text(
            edit['origin'], edit['text'],
            fontname=edit['fontname'], fontsize=edit['fontsize'], color=edit['color'],
        )


def generate_pdf_letters_in_place(letter_path, names, personalize_method, word, placeholder):
    template = fitz.open(letter_path)
    try:
        if not any(page.get_text().strip() for page in template):
            raise ValueError('No text could be extracted from the template. If you uploaded a PDF, it may be a scanned image or use a non-standard format. Try using a different file or a DOCX template.')
    finally:
        template.close()

    output = fitz.open()
    try:
        for name in names:
            doc = fitz.open(letter_path)
            try:
                if personalize_method == 'replace_placeholder':
                    count = 0
                    for page in doc:
                        edits = _pdf_placeholder_edits(page, placeholder, name)
                        count += len(edits)
                        _apply_pdf_page_edits(page, edits)
                elif personalize_method == 'after_word':
                    count = 0
                    for page in doc:
                        edits = _pdf_after_word_edits(page, word, name)
                        if edits:
                            count += len(edits)
                            _apply_pdf_page_edits(page, edits)
                            break
                else:
                    raise ValueError('Unsupported personalization method.')
                if count == 0:
                    if personalize_method == 'replace_placeholder':
                        raise ValueError(f'The placeholder "{placeholder}" was not found in the PDF template.')
                    raise ValueError(f'The word "{word}" was not found in the PDF template.')
                output.insert_pdf(doc)
            finally:
                doc.close()
        return output.tobytes()
    finally:
        output.close()


def generate_letters(letter_path, names_path, personalize_method, word, placeholder):
    with open(names_path, 'r', encoding='utf-8') as f:
        names = [line.strip() for line in f if line.strip()]
    if not names:
        raise ValueError('No names found in the names file.')

    if personalize_method == 'after_word':
        word = (word or '').strip()
        if not word:
            raise ValueError('A word to insert after is required.')
    if personalize_method == 'replace_placeholder' and not (placeholder or '').strip():
        raise ValueError('A placeholder to replace is required.')

    ext = os.path.splitext(letter_path)[1].lower()
    if ext == '.pdf':
        return generate_pdf_letters_in_place(letter_path, names, personalize_method, word, placeholder)
    if ext != '.docx':
        raise ValueError('Unsupported file type for letter. Only .docx and .pdf are allowed.')

    letter_text = extract_letter_text(letter_path)
    if not letter_text.strip():
        raise ValueError('No text could be extracted from the template. If you uploaded a PDF, it may be a scanned image or use a non-standard format. Try using a different file or a DOCX template.')

    pdf = FPDF()
    margin = 20  # mm
    pdf.set_auto_page_break(auto=True, margin=margin)
    pdf.set_font('Arial', '', 12)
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
        for line in personalized.split('\n'):
            pdf.multi_cell(0, 10, line)
    return pdf.output(dest='S').encode('latin1')


if __name__ == '__main__':
    app.run(debug=os.environ.get('FLASK_DEBUG', '0') == '1')
