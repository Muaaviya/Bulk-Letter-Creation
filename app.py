import html
import os
import re
import tempfile
import zipfile
from io import BytesIO

import fitz
import uharfbuzz as hb
from docx import Document
from fpdf import FPDF, set_global
from flask import Flask, Response, flash, redirect, render_template, request, send_file
from werkzeug.utils import secure_filename

FONT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fonts', 'DejaVuSans.ttf')
set_global('FPDF_CACHE_MODE', 1)  # avoid writing .pkl font caches in read-only deploys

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
    message = f'Upload too large. Maximum total upload size is {_format_size(limit)}.'
    if request.path == '/preview':
        return Response(message, status=400, mimetype='text/plain')
    flash(message)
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
                if output_format == 'pdf':
                    result_bytes = generate_letters(letter_path, names_path, personalize_method, word, placeholder)
                    mimetype, download_name = 'application/pdf', 'Personalized_Letters.pdf'
                elif output_format == 'pdf_zip':
                    result_bytes = generate_pdf_letters_zip(letter_path, names_path, personalize_method, word, placeholder)
                    mimetype, download_name = 'application/zip', 'Personalized_Letters.zip'
                elif output_format == 'docx':
                    result_bytes = generate_docx_letters(letter_path, names_path, personalize_method, word, placeholder)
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


def _read_first_name(names_path):
    with open(names_path, 'r', encoding='utf-8') as f:
        for line in f:
            name = line.strip()
            if name:
                return name
    raise ValueError('No names found in the names file.')


def render_preview_png(pdf_bytes):
    doc = fitz.open(stream=pdf_bytes, filetype='pdf')
    try:
        if len(doc) == 0:
            raise ValueError('Generated PDF has no pages.')
        return doc[0].get_pixmap(dpi=120, alpha=False).tobytes('png')
    finally:
        doc.close()


@app.route('/preview', methods=['POST'])
def preview():
    letter_file = request.files.get('letter')
    names_file = request.files.get('names')
    personalize_method = request.form.get('personalize_method')
    word = request.form.get('word')
    placeholder = request.form.get('placeholder')
    if not letter_file or not letter_file.filename or not names_file or not names_file.filename:
        return Response('Both files are required!', status=400, mimetype='text/plain')
    with tempfile.TemporaryDirectory() as tmpdir:
        letter_path = os.path.join(tmpdir, secure_filename(letter_file.filename))
        names_path = os.path.join(tmpdir, secure_filename(names_file.filename))
        letter_file.save(letter_path)
        names_file.save(names_path)
        try:
            first_name = _read_first_name(names_path)
            preview_names_path = os.path.join(tmpdir, 'preview_names.txt')
            with open(preview_names_path, 'w', encoding='utf-8') as f:
                f.write(first_name)
            pdf_bytes = generate_letters(letter_path, preview_names_path, personalize_method, word, placeholder)
            png_bytes = render_preview_png(pdf_bytes)
        except (ValueError, ImportError) as e:
            return Response(str(e), status=400, mimetype='text/plain')
    response = send_file(BytesIO(png_bytes), mimetype='image/png', max_age=0)
    response.headers['Cache-Control'] = 'no-store'
    return response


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


_PDF_FONT_ALIASES = {
    'helv': {(False, False): 'helv', (True, False): 'hebo', (False, True): 'heit', (True, True): 'hebi'},
    'tiro': {(False, False): 'tiro', (True, False): 'tibo', (False, True): 'tiit', (True, True): 'tibi'},
    'cour': {(False, False): 'cour', (True, False): 'cobo', (False, True): 'coit', (True, True): 'cobi'},
}

_PDF_CSS_FONTS = {
    'helv': ('Helvetica, Arial, sans-serif', 'normal', 'normal'),
    'hebo': ('Helvetica, Arial, sans-serif', 'bold', 'normal'),
    'heit': ('Helvetica, Arial, sans-serif', 'normal', 'italic'),
    'hebi': ('Helvetica, Arial, sans-serif', 'bold', 'italic'),
    'tiro': ('"Times New Roman", Times, serif', 'normal', 'normal'),
    'tibo': ('"Times New Roman", Times, serif', 'bold', 'normal'),
    'tiit': ('"Times New Roman", Times, serif', 'normal', 'italic'),
    'tibi': ('"Times New Roman", Times, serif', 'bold', 'italic'),
    'cour': ('"Courier New", Courier, monospace', 'normal', 'normal'),
    'cobo': ('"Courier New", Courier, monospace', 'bold', 'normal'),
    'coit': ('"Courier New", Courier, monospace', 'normal', 'italic'),
    'cobi': ('"Courier New", Courier, monospace', 'bold', 'italic'),
}


def _pdf_css(fontname, fontsize, color):
    family, weight, style = _PDF_CSS_FONTS[fontname]
    red, green, blue = (max(0, min(255, round(c * 255))) for c in color)
    return (
        f'body {{ margin: 0; padding: 0; line-height: 1; white-space: nowrap; '
        f'font-family: {family}; font-size: {fontsize}pt; font-weight: {weight}; '
        f'font-style: {style}; color: #{red:02x}{green:02x}{blue:02x}; }}'
    )


def _pdf_unicode_width(text, fontname, fontsize, color):
    scratch = fitz.open()
    try:
        height = max(80.0, fontsize * 4)
        page = scratch.new_page(width=6000, height=height)
        spare_height, _ = page.insert_htmlbox(
            fitz.Rect(10, 10, 5990, height - 10),
            html.escape(text),
            css=_pdf_css(fontname, fontsize, color),
            scale_low=1,
        )
        if spare_height < 0:
            return 0.0
        spans = [
            span
            for block in page.get_text('dict').get('blocks', [])
            for line in block.get('lines', [])
            for span in line.get('spans', [])
        ]
        if not spans:
            return 0.0
        return max(span['bbox'][2] for span in spans) - min(span['bbox'][0] for span in spans)
    finally:
        scratch.close()


def _pdf_fit_unicode_text(text, fontname, fontsize, color, max_width):
    base_size = fontsize
    leading_space = text.startswith(' ')
    content = text.strip(' ')
    space_width = fitz.get_text_length(' ', fontname=fontname, fontsize=base_size) if leading_space else 0.0
    width = _pdf_unicode_width(content, fontname, base_size, color) if content else 0.0
    needed = width + space_width
    if needed > max_width and needed > 0:
        fontsize = max(4.0, base_size * max_width / needed)
        space_width *= fontsize / base_size
    offset = space_width if leading_space else 0.0
    return fontsize, offset, content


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


_SCRIPT_BLOCKS = (
    (0x0600, 0x06FF, 'arab'), (0x0750, 0x077F, 'arab'), (0x08A0, 0x08FF, 'arab'),
    (0xFB50, 0xFDFF, 'arab'), (0xFE70, 0xFEFF, 'arab'),
    (0x0900, 0x097F, 'deva'), (0x0980, 0x09FF, 'beng'), (0x0A00, 0x0A7F, 'guru'),
    (0x0A80, 0x0AFF, 'gujr'), (0x0B00, 0x0B7F, 'orya'), (0x0B80, 0x0BFF, 'taml'),
    (0x0C00, 0x0C7F, 'telu'), (0x0C80, 0x0CFF, 'knda'), (0x0D00, 0x0D7F, 'mlym'),
    (0x0D80, 0x0DFF, 'sinh'), (0x0E00, 0x0E7F, 'thai'), (0x0E80, 0x0EFF, 'lao'),
    (0x1000, 0x109F, 'mymr'), (0x1780, 0x17FF, 'khmr'), (0x0590, 0x05FF, 'hebr'),
    (0x4E00, 0x9FFF, 'hani'), (0x3040, 0x30FF, 'kana'), (0xAC00, 0xD7AF, 'hang'),
)


def _script_of(ch):
    code = ord(ch)
    for start, end, script in _SCRIPT_BLOCKS:
        if start <= code <= end:
            return script
    return 'latn' if ch.isalnum() else None


def _script_runs(text):
    runs = []
    start = 0
    current = ''
    script = None
    for index, ch in enumerate(text):
        char_script = _script_of(ch)
        if char_script is None:
            current += ch
        elif script is None:
            script = char_script
            current += ch
        elif char_script == script:
            current += ch
        else:
            runs.append((start, current, script))
            start = index
            current = ch
            script = char_script
    if current:
        runs.append((start, current, script))
    return runs


def _normalize_font_name(name):
    return re.sub(r'[^a-z0-9]', '', (name or '').lower())


def _build_tounicode_cmap(mapping):
    lines = [
        '/CIDInit /ProcSet findresource begin', '12 dict begin', 'begincmap',
        '/CIDSystemInfo <</Registry(Adobe)/Ordering(UCS)/Supplement 0>> def',
        '/CMapName /Adobe-Identity-UCS def', '/CMapType 2 def',
        '1 begincodespacerange', '<0000> <FFFF>', 'endcodespacerange',
    ]
    items = sorted(mapping.items())
    for i in range(0, len(items), 100):
        chunk = items[i:i + 100]
        lines.append(f'{len(chunk)} beginbfchar')
        for gid, value in chunk:
            lines.append(f'<{gid:04X}> <{value.encode("utf-16-be").hex().upper()}>')
        lines.append('endbfchar')
    lines += ['endcmap', 'CMapName currentdict /CMap defineresource pop', 'end', 'end']
    return '\n'.join(lines).encode('ascii')


def _distribute_cluster_text(cluster_text, gids):
    chars = list(cluster_text)
    if len(gids) == 1:
        return {gids[0]: cluster_text}
    result = {}
    if len(chars) >= len(gids):
        for i, gid in enumerate(gids):
            result[gid] = ''.join(chars[i:]) if i == len(gids) - 1 else chars[i]
    else:
        for i, gid in enumerate(gids):
            result[gid] = chars[i] if i < len(chars) else '\u200b'
    return result


def _font_glyph_mapping(font_bytes, text, trace_gids):
    if not trace_gids:
        return {}
    face = hb.Face(font_bytes)
    font = hb.Font(face)
    mapping = {}
    matched = False
    cursor = 0
    for _, run_text, _ in _script_runs(text):
        buf = hb.Buffer()
        buf.add_str(run_text)
        buf.guess_segment_properties()
        hb.shape(font, buf)
        infos = list(buf.glyph_infos)
        clusters = sorted({info.cluster for info in infos})
        for ci, cluster in enumerate(clusters):
            end = clusters[ci + 1] if ci + 1 < len(clusters) else len(run_text)
            cluster_text = run_text[cluster:end]
            gids = []
            for info in infos:
                if info.cluster == cluster and info.codepoint and info.codepoint not in gids:
                    gids.append(info.codepoint)
            if not gids:
                continue
            positioned = []
            for gid in gids:
                try:
                    pos = trace_gids.index(gid, cursor)
                except ValueError:
                    continue
                positioned.append((pos, gid))
            if not positioned:
                continue
            matched = True
            positioned.sort()
            ordered_gids = [gid for _, gid in positioned]
            cursor = positioned[-1][0] + 1
            for gid, value in _distribute_cluster_text(cluster_text, ordered_gids).items():
                if gid not in mapping:
                    mapping[gid] = value
    return mapping if matched else {}


def _patch_unicode_tounicode(doc, page, text, new_font_xrefs, inserted_rects):
    if not text or not new_font_xrefs:
        return
    trace = page.get_texttrace()
    font_names = {}
    for xref in new_font_xrefs:
        info = doc.extract_font(xref)
        if info[3]:
            font_names[_normalize_font_name(info[0])] = (xref, info[3])
    for xref, font_bytes in font_names.values():
        trace_gids = []
        for span in trace:
            if _normalize_font_name(span.get('font')) not in font_names:
                continue
            for unicode_val, gid, origin, bbox in span.get('chars', ()):
                char_rect = fitz.Rect(bbox) + (-1, -1, 1, 1)
                if inserted_rects and not any(char_rect.intersects(rect) for rect in inserted_rects):
                    continue
                trace_gids.append(gid)
        mapping = _font_glyph_mapping(font_bytes, text, trace_gids)
        if not mapping:
            continue
        obj = doc.xref_object(xref, compressed=True)
        match = re.search(r'/ToUnicode (\d+) 0 R', obj)
        if match:
            doc.update_stream(int(match.group(1)), _build_tounicode_cmap(mapping))


def _pdf_make_edit(page, chars, redact_range, origin, new_text, style_char, next_index):
    fontname, size, color = _pdf_style(style_char)
    max_width = _pdf_max_width(page, chars, next_index, origin[0])
    redact_rect = _pdf_union_rect(chars[redact_range[0]:redact_range[1]]) if redact_range else None
    edit = {
        'redact': redact_rect,
        'origin': (origin[0], origin[1]),
        'text': new_text,
        'fontname': fontname,
        'fontsize': size,
        'color': color,
        'max_width': max_width,
        'unicode_text': None,
        'offset': 0.0,
    }
    try:
        new_text.encode('latin-1')
    except UnicodeEncodeError:
        fontsize, offset, content = _pdf_fit_unicode_text(new_text, fontname, size, color, max_width)
        edit['fontsize'] = fontsize
        edit['unicode_text'] = content
        edit['offset'] = offset
    else:
        edit['fontsize'] = _pdf_fit_fontsize(new_text, fontname, size, max_width)
    return edit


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
    edits = []
    for line_text, chars in _pdf_char_lines(page):
        for match in pattern.finditer(line_text):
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
                edits.append(_pdf_make_edit(
                    page, chars, (token_start, consume_end), start_char['origin'],
                    name + punct, start_char, consume_end,
                ))
            elif punct_idx is not None:
                punct = chars[punct_idx]['c']
                start_char = chars[punct_idx]
                prefix = '' if i > word_end else ' '
                edits.append(_pdf_make_edit(
                    page, chars, (punct_idx, punct_idx + 1), start_char['origin'],
                    prefix + name + punct, start_char, punct_idx + 1,
                ))
            else:
                last = chars[word_end - 1]
                origin = (last['bbox'].x1, last['origin'][1])
                edits.append(_pdf_make_edit(
                    page, chars, None, origin, ' ' + name + ', ', last, word_end,
                ))
    return edits


def _apply_pdf_page_edits(page, edits):
    if not edits:
        return False
    existing_fonts = {font[0] for font in page.get_fonts(full=True)}
    for edit in edits:
        if edit['redact'] is not None:
            page.add_redact_annot(edit['redact'], fill=False)
    page.apply_redactions(
        images=fitz.PDF_REDACT_IMAGE_NONE,
        graphics=fitz.PDF_REDACT_LINE_ART_NONE,
        text=fitz.PDF_REDACT_TEXT_REMOVE,
    )
    used_unicode = False
    unicode_text = None
    inserted_rects = []
    for edit in edits:
        if edit['unicode_text'] is None:
            page.insert_text(
                edit['origin'], edit['text'],
                fontname=edit['fontname'], fontsize=edit['fontsize'], color=edit['color'],
            )
            continue
        used_unicode = True
        unicode_text = edit['unicode_text'] if unicode_text is None else unicode_text
        fontsize = edit['fontsize']
        baseline = edit['origin'][1]
        x0 = edit['origin'][0] + edit['offset']
        width = max(1.0, edit['max_width'] - edit['offset'])
        rect = fitz.Rect(x0, baseline - fontsize * 0.8, x0 + width, baseline + fontsize * 1.2)
        inserted_rects.append(rect + (-1, -1, 1, 1))
        page.insert_htmlbox(
            rect,
            html.escape(edit['unicode_text']),
            css=_pdf_css(edit['fontname'], fontsize, edit['color']),
            scale_low=1,
        )
    if used_unicode:
        new_fonts = [font[0] for font in page.get_fonts(full=True) if font[0] not in existing_fonts]
        _patch_unicode_tounicode(page.parent, page, unicode_text, new_fonts, inserted_rects)
        page.clean_contents()
    return used_unicode


def _after_word_pattern(word):
    return re.compile(r'(' + re.escape(word) + r'\b)([ \t]*)([^,\n:]*)([,:]?)', re.IGNORECASE)


def _after_word_replacement(match, name):
    w, space, existing, punct = match.groups()
    if existing.strip():
        return f'{w}{space}{name}{punct}'
    return f"{w}{space or ' '}{name}{punct or ', '}"


def personalize_after_word(letter_text, name, word):
    return _after_word_pattern(word).subn(lambda m: _after_word_replacement(m, name), letter_text)


def _load_names(names_path):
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
    return names


def _prepare_request(names_path, personalize_method, word, placeholder):
    names = _load_names(names_path)
    if personalize_method == 'after_word':
        word = (word or '').strip()
        if not word:
            raise ValueError('A word to insert after is required.')
    elif personalize_method == 'replace_placeholder':
        if not (placeholder or '').strip():
            raise ValueError('A placeholder to replace is required.')
    else:
        raise ValueError('Unsupported personalization method.')
    return names, word


def _validate_docx_template(letter_path, personalize_method, word, placeholder):
    letter_text = extract_letter_text(letter_path)
    if not letter_text.strip():
        raise ValueError('No text could be extracted from the template. If you uploaded a PDF, it may be a scanned image or use a non-standard format. Try using a different file or a DOCX template.')
    if personalize_method == 'after_word':
        _, count = personalize_after_word(letter_text, 'x', word)
        if count == 0:
            raise ValueError(f'The word "{word}" was not found in the letter template.')
    elif placeholder not in letter_text:
        raise ValueError(f'The placeholder "{placeholder}" was not found in the letter template.')
    return letter_text


def _validate_pdf_template(letter_path):
    if os.path.getsize(letter_path) > MAX_PDF_BYTES:
        raise ValueError(f'The PDF template is too large (maximum {_format_size(MAX_PDF_BYTES)}).')
    template = fitz.open(letter_path)
    try:
        if len(template) > MAX_PDF_PAGES:
            raise ValueError(f'The PDF template has too many pages (maximum {MAX_PDF_PAGES}).')
        if not any(page.get_text().strip() for page in template):
            raise ValueError('No text could be extracted from the template. If you uploaded a PDF, it may be a scanned image or use a non-standard format. Try using a different file or a DOCX template.')
    finally:
        template.close()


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


def _render_pdf_template_letters(letter_path, names, personalize_method, word, placeholder):
    _validate_pdf_template(letter_path)
    output = fitz.open()
    page_ranges = []
    try:
        used_unicode = False
        for name in names:
            start_page = output.page_count + 1
            doc = fitz.open(letter_path)
            try:
                count = 0
                if personalize_method == 'replace_placeholder':
                    for page in doc:
                        edits = _pdf_placeholder_edits(page, placeholder, name)
                        count += len(edits)
                        used_unicode = _apply_pdf_page_edits(page, edits) or used_unicode
                else:
                    for page in doc:
                        edits = _pdf_after_word_edits(page, word, name)
                        count += len(edits)
                        used_unicode = _apply_pdf_page_edits(page, edits) or used_unicode
                if count == 0:
                    if personalize_method == 'replace_placeholder':
                        raise ValueError(f'The placeholder "{placeholder}" was not found in the PDF template.')
                    raise ValueError(f'The word "{word}" was not found in the PDF template.')
                output.insert_pdf(doc)
                page_ranges.append((start_page, output.page_count))
            finally:
                doc.close()
        if used_unicode:
            output.subset_fonts()
            return output.tobytes(garbage=4, deflate=True), page_ranges
        return output.tobytes(), page_ranges
    finally:
        output.close()


def generate_pdf_letters_in_place(letter_path, names, personalize_method, word, placeholder):
    pdf_bytes, _ = _render_pdf_template_letters(letter_path, names, personalize_method, word, placeholder)
    return pdf_bytes


def generate_letters(letter_path, names_path, personalize_method, word, placeholder):
    names, word = _prepare_request(names_path, personalize_method, word, placeholder)
    ext = os.path.splitext(letter_path)[1].lower()
    if ext == '.pdf':
        pdf_bytes, _ = _render_pdf_template_letters(letter_path, names, personalize_method, word, placeholder)
        return pdf_bytes
    if ext != '.docx':
        raise ValueError('Unsupported file type for letter. Only .docx and .pdf are allowed.')
    letter_text = _validate_docx_template(letter_path, personalize_method, word, placeholder)
    pdf_bytes, _ = _render_combined_pdf(letter_text, names, personalize_method, word, placeholder)
    return pdf_bytes


def _split_pdf_to_zip(pdf_bytes, names, page_ranges):
    source = fitz.open(stream=pdf_bytes, filetype='pdf')
    output = BytesIO()
    try:
        with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
            for index, (name, (start_page, end_page)) in enumerate(zip(names, page_ranges), start=1):
                part = fitz.open()
                try:
                    part.insert_pdf(source, from_page=start_page - 1, to_page=end_page - 1)
                    archive.writestr(_safe_file_name(index, name, '.pdf'), part.tobytes())
                finally:
                    part.close()
    finally:
        source.close()
    return output.getvalue()


def generate_pdf_letters_zip(letter_path, names_path, personalize_method, word, placeholder):
    names, word = _prepare_request(names_path, personalize_method, word, placeholder)
    ext = os.path.splitext(letter_path)[1].lower()
    if ext == '.pdf':
        pdf_bytes, page_ranges = _render_pdf_template_letters(letter_path, names, personalize_method, word, placeholder)
    elif ext == '.docx':
        letter_text = _validate_docx_template(letter_path, personalize_method, word, placeholder)
        pdf_bytes, page_ranges = _render_combined_pdf(letter_text, names, personalize_method, word, placeholder)
    else:
        raise ValueError('Unsupported file type for letter. Only .docx and .pdf are allowed.')
    return _split_pdf_to_zip(pdf_bytes, names, page_ranges)


def generate_docx_letters(letter_path, names_path, personalize_method, word, placeholder):
    if os.path.splitext(letter_path)[1].lower() != '.docx':
        raise ValueError('DOCX output requires a .docx letter template.')
    names, word = _prepare_request(names_path, personalize_method, word, placeholder)
    _validate_docx_template(letter_path, personalize_method, word, placeholder)
    output = BytesIO()
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
        for index, name in enumerate(names, start=1):
            doc = Document(letter_path)
            _personalize_docx(doc, personalize_method, word, placeholder, name)
            buf = BytesIO()
            doc.save(buf)
            archive.writestr(_safe_file_name(index, name, '.docx'), buf.getvalue())
    return output.getvalue()


if __name__ == '__main__':
    app.run(debug=os.environ.get('FLASK_DEBUG', '0') == '1')
