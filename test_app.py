import io
import unittest
import zipfile
from unittest.mock import patch

import fitz
import pdfplumber
from docx import Document
from fpdf import FPDF

from app import app


def make_docx(paragraphs, header=None, table=None):
    doc = Document()
    if header:
        doc.sections[0].header.paragraphs[0].text = header
    for text in paragraphs:
        doc.add_paragraph(text)
    if table:
        tbl = doc.add_table(rows=1, cols=1)
        tbl.cell(0, 0).text = table
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def make_pdf(text):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font('Arial', '', 12)
    pdf.multi_cell(0, 10, text)
    return io.BytesIO(pdf.output(dest='S').encode('latin1'))


def make_layout_pdf(text='Dear {name},', body='Body text stays put.', pages=1, extra=None):
    doc = fitz.open()
    for _ in range(pages):
        page = doc.new_page(width=595, height=842)
        page.draw_rect(fitz.Rect(50, 75, 380, 115), color=(0, 0.4, 0), fill=(0.9, 1, 0.9))
        page.insert_text((72, 100), text, fontname='times-roman', fontsize=14, color=(0.8, 0, 0))
        page.insert_text((72, 130), body, fontname='helv', fontsize=11)
        if extra:
            page.insert_text((72, 160), extra, fontname='helv', fontsize=11)
    data = doc.tobytes()
    doc.close()
    return io.BytesIO(data)


def find_span(page, needle):
    for block in page.get_text('dict')['blocks']:
        for line in block.get('lines', []):
            for span in line.get('spans', []):
                if needle in span['text']:
                    return span
    return None


def post_letter(client, letter, names, method='after_word', word='Dear', placeholder='{name}', filename='letter.docx', output_format='pdf'):
    return client.post(
        '/',
        data={
            'letter': (letter, filename),
            'names': (io.BytesIO(names.encode('utf-8')), 'names.txt'),
            'personalize_method': method,
            'output_format': output_format,
            'word': word,
            'placeholder': placeholder,
        },
        content_type='multipart/form-data',
    )


def post_preview(client, letter, names, method='after_word', word='Dear', placeholder='{name}', filename='letter.docx'):
    return client.post(
        '/preview',
        data={
            'letter': (letter, filename),
            'names': (io.BytesIO(names.encode('utf-8')), 'names.txt'),
            'personalize_method': method,
            'word': word,
            'placeholder': placeholder,
        },
        content_type='multipart/form-data',
    )


def png_dimensions(data):
    return int.from_bytes(data[16:20], 'big'), int.from_bytes(data[20:24], 'big')


class AppTests(unittest.TestCase):
    def setUp(self):
        app.config['TESTING'] = True
        self.client = app.test_client()

    def extract_pdf_text(self, response):
        data = response.data if hasattr(response, 'data') else response
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            return [page.extract_text() or '' for page in pdf.pages]

    def test_preview_returns_first_recipient_first_page_png(self):
        response = post_preview(
            self.client,
            make_docx(['Dear ,', 'Body text']),
            'Asha\nRavi\n',
        )
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, 'image/png')
        self.assertTrue(response.data.startswith(b'\x89PNG\r\n\x1a\n'))
        width, height = png_dimensions(response.data)
        self.assertGreater(width, 0)
        self.assertGreater(height, width)
        self.assertEqual(response.headers.get('Cache-Control'), 'no-store')

        same_first = post_preview(
            self.client,
            make_docx(['Dear ,', 'Body text']),
            'Asha\n',
        )
        other_first = post_preview(
            self.client,
            make_docx(['Dear ,', 'Body text']),
            'Ravi\nAsha\n',
        )
        self.assertEqual(same_first.data, response.data)
        self.assertNotEqual(other_first.data, response.data)

    def test_preview_handles_unicode_text_in_docx(self):
        response = post_preview(
            self.client,
            make_docx(['Dear ,', 'It’s “quoted” — café Привет.']),
            'José\n',
        )
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, 'image/png')
        width, height = png_dimensions(response.data)
        self.assertGreater(height, width)

    def test_preview_works_with_pdf_inplace_template(self):
        response = post_preview(
            self.client,
            make_layout_pdf(),
            'Иван\nAsha\n',
            method='replace_placeholder',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, 'image/png')
        width, height = png_dimensions(response.data)
        self.assertGreater(height, width)

    def test_preview_errors_return_400(self):
        missing = self.client.post(
            '/preview',
            data={'letter': (io.BytesIO(b''), ''), 'names': (io.BytesIO(b'Asha'), 'names.txt')},
            content_type='multipart/form-data',
        )
        self.assertEqual(missing.status_code, 400)
        self.assertIn(b'Both files are required!', missing.data)

        empty_names = post_preview(self.client, make_docx(['Dear {name}']), '\n  \n',
                                   method='replace_placeholder')
        self.assertEqual(empty_names.status_code, 400)
        self.assertIn(b'No names found in the names file.', empty_names.data)

        bad_type = post_preview(
            self.client, io.BytesIO(b'plain text'), 'Asha\n',
            method='replace_placeholder', filename='letter.txt',
        )
        self.assertEqual(bad_type.status_code, 400)
        self.assertIn(b'Unsupported file type', bad_type.data)

        missing_placeholder = post_preview(
            self.client, make_layout_pdf(text='No placeholder here'), 'Asha\n',
            method='replace_placeholder', filename='letter.pdf',
        )
        self.assertEqual(missing_placeholder.status_code, 400)
        self.assertIn(b'was not found in the PDF template', missing_placeholder.data)

        missing_word = post_preview(
            self.client, make_docx(['Dear ,']), 'Asha\n',
            word='',
        )
        self.assertEqual(missing_word.status_code, 400)
        self.assertIn(b'A word to insert after is required.', missing_word.data)

    def test_index_includes_preview_controls(self):
        response = self.client.get('/')
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'id="preview-btn"', response.data)
        self.assertIn(b'id="preview-image"', response.data)
        self.assertIn(b"fetch('/preview'", response.data)
        self.assertIn(b'Preview First Page', response.data)

    def test_after_word_personalizes_each_page(self):
        response = post_letter(
            self.client,
            make_docx(['Dear ,', 'Body text']),
            'Asha\nRavi\n',
        )
        self.assertEqual(response.status_code, 200)
        pages = self.extract_pdf_text(response)
        self.assertEqual(len(pages), 2)
        self.assertIn('Dear Asha,', pages[0])
        self.assertIn('Dear Ravi,', pages[1])

    def test_replace_placeholder_includes_docx_header_and_table(self):
        response = post_letter(
            self.client,
            make_docx(['Hi {name}'], header='Letterhead', table='TableInfo'),
            'Asha\n',
            method='replace_placeholder',
        )
        self.assertEqual(response.status_code, 200)
        page = self.extract_pdf_text(response)[0]
        self.assertIn('Hi Asha', page)
        self.assertIn('Letterhead', page)
        self.assertIn('TableInfo', page)

    def test_pdf_inplace_unicode_names_preserve_layout(self):
        names = 'Иван\nΑλέξανδρος\n你好世界\nJosé\n'
        template = make_layout_pdf()
        tpl = fitz.open(stream=template.getvalue(), filetype='pdf')
        tpl_body_bbox = find_span(tpl[0], 'Body text stays put.')['bbox']
        expected_drawings = len(tpl[0].get_drawings())
        response = post_letter(
            self.client, template, names,
            method='replace_placeholder', filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        with pdfplumber.open(io.BytesIO(response.data)) as pdf:
            pages = [page.extract_text() or '' for page in pdf.pages]
        self.assertEqual(len(pages), 4)
        for text, name in zip(pages, ['Иван', 'Αλέξανδρος', '你好世界', 'José']):
            self.assertIn(name, text)
            self.assertIn('Body text stays put.', text)
            self.assertNotIn('{name}', text)

        out = fitz.open(stream=response.data, filetype='pdf')
        self.assertEqual(len(out), 4)
        for page in out:
            self.assertEqual(page.rect, fitz.Rect(0, 0, 595, 842))
            self.assertEqual(find_span(page, 'Body text stays put.')['bbox'], tpl_body_bbox)
            self.assertEqual(len(page.get_drawings()), expected_drawings)
        cyr_span = find_span(out[0], 'Иван')
        self.assertAlmostEqual(cyr_span['size'], 14.0, places=1)
        self.assertEqual(cyr_span['color'], 0xCC0000)
        self.assertLess(len(response.data), 500_000)

    def test_pdf_inplace_complex_scripts_use_fallback_fonts(self):
        names = 'हिंदी\nسلام دنیا\nשלום\nதமிழ்\nสวัสดี\n'
        response = post_letter(
            self.client,
            make_layout_pdf(),
            names,
            method='replace_placeholder', filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        self.assertEqual(len(out), 5)
        expected_script_fonts = ['Devanagari', 'Arabic', 'Hebrew', 'Tamil', 'Thai']
        for page, script_font in zip(out, expected_script_fonts):
            self.assertIn('Body text stays put.', page.get_text('text', sort=True))
            fonts = ' '.join(font[3] for font in page.get_fonts(full=True))
            self.assertIn(script_font, fonts)

    def test_pdf_inplace_complex_scripts_extract_original_text(self):
        names = ['سلام دنیا', 'हिंदी', 'தமிழ்', 'สวัสดี', 'שלום', 'Mr. سلام', 'ཀོ་ཁོ', 'తెలుగు']
        response = post_letter(
            self.client,
            make_layout_pdf('Dear {name},'),
            '\n'.join(names) + '\n',
            method='replace_placeholder', filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        self.assertEqual(len(out), len(names))
        for page, name in zip(out, names):
            text = page.get_text('text')
            self.assertIn(name, text)
            self.assertNotIn('\ufffd', text)
            self.assertNotIn('(cid:', text)
            self.assertTrue(page.search_for(name), f'{name!r} not searchable')

    def test_pdf_inplace_after_word_complex_script_extracts_exact(self):
        response = post_letter(
            self.client,
            make_layout_pdf(text='Dear John,'),
            'سلام دنیا\n',
            word='Dear', filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        text = out[0].get_text('text')
        self.assertIn('سلام دنیا', text)
        self.assertTrue(out[0].search_for('سلام دنیا'))

    def test_pdf_zip_preserves_complex_script_extraction(self):
        response = post_letter(
            self.client,
            make_layout_pdf('Dear {name},'),
            'سلام دنیا\nहिंदी\n',
            method='replace_placeholder', filename='letter.pdf', output_format='pdf_zip',
        )
        self.assertEqual(response.status_code, 200)
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        self.assertEqual(archive.namelist(), ['001_سلام دنیا.pdf', '002_हिंदी.pdf'])
        for entry, name in zip(archive.namelist(), ['سلام دنیا', 'हिंदी']):
            out = fitz.open(stream=archive.read(entry), filetype='pdf')
            self.assertIn(name, out[0].get_text('text'))

    def test_pdf_inplace_after_word_unicode_name(self):
        response = post_letter(
            self.client, make_layout_pdf(text='Dear John,'), 'Иван\n',
            method='after_word', word='Dear', filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        with pdfplumber.open(io.BytesIO(response.data)) as pdf:
            text = pdf.pages[0].extract_text() or ''
        self.assertEqual(text, 'Dear Иван,\nBody text stays put.')

    def test_pdf_letter_template(self):
        response = post_letter(
            self.client,
            make_pdf('Hello {name},'),
            'Asha\n',
            method='replace_placeholder',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn('Hello Asha,', self.extract_pdf_text(response)[0])

    def test_pdf_inplace_preserves_layout_and_style(self):
        response = post_letter(
            self.client,
            make_layout_pdf(),
            'Asha\n',
            method='replace_placeholder',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        template = fitz.open(stream=make_layout_pdf().getvalue(), filetype='pdf')
        out = fitz.open(stream=response.data, filetype='pdf')
        self.assertEqual(len(out), 1)
        page = out[0]
        self.assertEqual(page.rect, fitz.Rect(0, 0, 595, 842))
        text = page.get_text('text', sort=True)
        self.assertIn('Dear Asha,', text)
        self.assertNotIn('{name}', text)
        self.assertIn('Body text stays put.', text)
        self.assertEqual(find_span(page, 'Body text')['bbox'], find_span(template[0], 'Body text')['bbox'])
        self.assertEqual(len(page.get_drawings()), len(template[0].get_drawings()))
        self.assertGreaterEqual(len(page.get_drawings()), 1)
        asha_span = find_span(page, 'Asha')
        self.assertIsNotNone(asha_span)
        self.assertEqual(asha_span['size'], 14.0)
        self.assertEqual(asha_span['color'], 13369344)

    def test_pdf_inplace_personalizes_each_recipient_and_page(self):
        response = post_letter(
            self.client,
            make_layout_pdf(pages=2),
            'Asha\nRavi\n',
            method='replace_placeholder',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        self.assertEqual(len(out), 4)
        self.assertIn('Dear Asha,', out[0].get_text('text', sort=True))
        self.assertIn('Dear Asha,', out[1].get_text('text', sort=True))
        self.assertIn('Dear Ravi,', out[2].get_text('text', sort=True))
        self.assertIn('Dear Ravi,', out[3].get_text('text', sort=True))
        self.assertIn('Body text stays put.', out[3].get_text('text', sort=True))

    def test_pdf_inplace_fits_long_name_before_following_text(self):
        response = post_letter(
            self.client,
            make_layout_pdf(text='Dear {name}, welcome'),
            'Alexandra\n',
            method='replace_placeholder',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        self.assertIn('Dear Alexandra, welcome', out[0].get_text('text', sort=True))

    def test_pdf_inplace_placeholder_replaces_every_occurrence(self):
        response = post_letter(
            self.client,
            make_layout_pdf(extra='Again {name}!'),
            'Asha\n',
            method='replace_placeholder',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        text = out[0].get_text('text', sort=True)
        self.assertIn('Dear Asha,', text)
        self.assertIn('Again Asha!', text)

    def test_pdf_inplace_after_word_replaces_existing_token(self):
        response = post_letter(
            self.client,
            make_layout_pdf(text='Dear John,'),
            'Asha\n',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        text = out[0].get_text('text', sort=True)
        self.assertIn('Dear Asha,', text)
        self.assertNotIn('John', text)
        self.assertIn('Body text stays put.', text)

    def test_pdf_inplace_after_word_inserts_when_token_missing(self):
        response = post_letter(
            self.client,
            make_layout_pdf(text='Dear ,'),
            'Asha\n',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        self.assertIn('Dear Asha,', out[0].get_text('text', sort=True))

    def test_pdf_inplace_missing_placeholder_redirects_with_flash(self):
        page = post_letter(
            self.client,
            make_layout_pdf(text='No placeholder here'),
            'Asha\n',
            method='replace_placeholder',
            filename='letter.pdf',
        )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'was not found in the PDF template', response.data)

    def test_pdf_inplace_missing_word_redirects_with_flash(self):
        page = post_letter(
            self.client,
            make_layout_pdf(text='Hello there'),
            'Asha\n',
            word='Dearest',
            filename='letter.pdf',
        )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'was not found in the PDF template', response.data)

    def test_missing_filename_redirects(self):
        response = self.client.post(
            '/',
            data={'letter': (io.BytesIO(b''), ''), 'names': (io.BytesIO(b'Asha'), 'names.txt')},
            content_type='multipart/form-data',
        )
        self.assertEqual(response.status_code, 302)

    def test_unsupported_letter_type_redirects_with_flash(self):
        page = post_letter(
            self.client,
            io.BytesIO(b'plain text'),
            'Asha\n',
            method='replace_placeholder',
            filename='letter.txt',
        )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'Unsupported file type', response.data)

    def test_empty_names_redirects(self):
        page = post_letter(
            self.client,
            make_docx(['Hello {name}']),
            '\n  \n',
            method='replace_placeholder',
        )
        self.assertEqual(page.status_code, 302)

    def test_missing_word_redirects(self):
        page = post_letter(
            self.client,
            make_docx(['Dear ,']),
            'Asha\n',
            word='',
        )
        self.assertEqual(page.status_code, 302)

    def test_docx_after_word_replaces_all_tokens_and_punctuation(self):
        response = post_letter(
            self.client,
            make_docx(['Dear John,', 'Second Dear Jane:']),
            'Asha\n',
        )
        self.assertEqual(response.status_code, 200)
        pages = self.extract_pdf_text(response)
        self.assertIn('Dear Asha,', pages[0])
        self.assertIn('Second Dear Asha:', pages[0])
        self.assertNotIn('John', pages[0])
        self.assertNotIn('Jane', pages[0])

    def test_docx_missing_word_redirects_with_flash(self):
        page = post_letter(self.client, make_docx(['Hello there']), 'Asha\n', word='Dear')
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'was not found in the letter template', response.data)

    def test_docx_missing_placeholder_redirects_with_flash(self):
        page = post_letter(
            self.client,
            make_docx(['Hello there']),
            'Asha\n',
            method='replace_placeholder',
            placeholder='{name}',
        )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'was not found in the letter template', response.data)

    def test_pdf_inplace_after_word_replaces_all_matches(self):
        response = post_letter(
            self.client,
            make_layout_pdf(text='Dear John, Dear Jane,'),
            'Asha\n',
            filename='letter.pdf',
        )
        self.assertEqual(response.status_code, 200)
        out = fitz.open(stream=response.data, filetype='pdf')
        text = out[0].get_text('text', sort=True)
        self.assertEqual(text.count('Dear Asha,'), 2)
        self.assertNotIn('John', text)
        self.assertNotIn('Jane', text)

    def test_docx_output_preserves_formatting(self):
        doc = Document()
        p = doc.add_paragraph()
        bold = p.add_run('Dear ')
        bold.bold = True
        italic = p.add_run('{name},')
        italic.italic = True
        doc.add_paragraph('Body text')
        doc.sections[0].header.paragraphs[0].text = 'Ref {name}'
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)

        response = post_letter(
            self.client, buf, 'Asha\nRavi\n',
            method='replace_placeholder', output_format='docx',
        )
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, 'application/zip')
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        self.assertEqual(archive.namelist(), ['001_Asha.docx', '002_Ravi.docx'])
        out = Document(io.BytesIO(archive.read('001_Asha.docx')))
        first = out.paragraphs[0]
        self.assertEqual(first.text, 'Dear Asha,')
        self.assertTrue(first.runs[0].bold)
        self.assertTrue(first.runs[1].italic)
        self.assertEqual(out.paragraphs[1].text, 'Body text')
        self.assertEqual(out.sections[0].header.paragraphs[0].text, 'Ref Asha')

    def test_docx_output_replaces_placeholder_split_across_runs(self):
        doc = Document()
        p = doc.add_paragraph()
        p.add_run('Dear {')
        italic = p.add_run('name},')
        italic.italic = True
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        response = post_letter(
            self.client, buf, 'Asha\n',
            method='replace_placeholder', output_format='docx',
        )
        self.assertEqual(response.status_code, 200)
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        out = Document(io.BytesIO(archive.read('001_Asha.docx')))
        self.assertEqual(out.paragraphs[0].text, 'Dear Asha,')
        last_run = out.paragraphs[0].runs[-1]
        self.assertEqual(last_run.text, ',')
        self.assertTrue(last_run.italic)

    def test_docx_output_preserves_formatting_for_after_word(self):
        doc = Document()
        p = doc.add_paragraph()
        run = p.add_run('Dear John,')
        run.bold = True
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        response = post_letter(self.client, buf, 'Asha\n', output_format='docx')
        self.assertEqual(response.status_code, 200)
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        out = Document(io.BytesIO(archive.read('001_Asha.docx')))
        self.assertEqual(out.paragraphs[0].text, 'Dear Asha,')
        self.assertTrue(out.paragraphs[0].runs[0].bold)

    def test_docx_output_rejects_pdf_template(self):
        response = post_letter(
            self.client, make_layout_pdf('Hello {name},'), 'Asha\n',
            method='replace_placeholder', filename='letter.pdf', output_format='docx',
        )
        self.assertEqual(response.status_code, 302)
        page = self.client.get(response.headers['Location'])
        self.assertIn(b'DOCX output requires a .docx letter template', page.data)

    def test_pdf_zip_outputs_one_file_per_recipient(self):
        response = post_letter(
            self.client,
            make_docx(['Dear {name},', 'Body text']),
            'Asha\nRavi\n',
            method='replace_placeholder',
            output_format='pdf_zip',
        )
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, 'application/zip')
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        self.assertEqual(archive.namelist(), ['001_Asha.pdf', '002_Ravi.pdf'])
        asha_pages = self.extract_pdf_text(archive.read('001_Asha.pdf'))
        ravi_pages = self.extract_pdf_text(archive.read('002_Ravi.pdf'))
        self.assertEqual(len(asha_pages), 1)
        self.assertIn('Dear Asha,', asha_pages[0])
        self.assertNotIn('Ravi', asha_pages[0])
        self.assertIn('Dear Ravi,', ravi_pages[0])
        self.assertNotIn('Asha', ravi_pages[0])

    def test_pdf_zip_keeps_multipage_letter_ranges_separate(self):
        long_text = ' '.join(['filler'] * 800)
        response = post_letter(
            self.client,
            make_docx(['Dear John,', long_text]),
            'Asha\nRavi\n',
            output_format='pdf_zip',
        )
        self.assertEqual(response.status_code, 200)
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        asha_pages = self.extract_pdf_text(archive.read('001_Asha.pdf'))
        ravi_pages = self.extract_pdf_text(archive.read('002_Ravi.pdf'))
        self.assertGreater(len(asha_pages), 1)
        self.assertEqual(len(asha_pages), len(ravi_pages))
        self.assertIn('Dear Asha,', asha_pages[0])
        self.assertIn('Dear Ravi,', ravi_pages[0])

    def test_pdf_zip_works_with_pdf_inplace_template(self):
        response = post_letter(
            self.client,
            make_layout_pdf('Dear {name},', pages=2),
            'Asha\nRavi\n',
            method='replace_placeholder',
            filename='letter.pdf',
            output_format='pdf_zip',
        )
        self.assertEqual(response.status_code, 200)
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        self.assertEqual(archive.namelist(), ['001_Asha.pdf', '002_Ravi.pdf'])
        asha_pages = self.extract_pdf_text(archive.read('001_Asha.pdf'))
        ravi_pages = self.extract_pdf_text(archive.read('002_Ravi.pdf'))
        self.assertEqual(len(asha_pages), 2)
        self.assertIn('Asha', ' '.join(asha_pages))
        self.assertIn('Ravi', ' '.join(ravi_pages))

    def test_too_many_names_redirects_with_flash(self):
        with patch('app.MAX_NAMES', 2):
            page = post_letter(self.client, make_docx(['Dear ,']), 'Asha\nRavi\nMeera\n')
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'Too many names. Maximum is 2.', response.data)

    def test_pdf_too_many_pages_redirects_with_flash(self):
        with patch('app.MAX_PDF_PAGES', 1):
            page = post_letter(
                self.client,
                make_layout_pdf('Hello {name},', pages=2),
                'Asha\n',
                method='replace_placeholder',
                filename='letter.pdf',
            )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'too many pages', response.data)

    def test_pdf_too_large_redirects_with_flash(self):
        with patch('app.MAX_PDF_BYTES', 10):
            page = post_letter(
                self.client,
                make_layout_pdf('Hello {name},'),
                'Asha\n',
                method='replace_placeholder',
                filename='letter.pdf',
            )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'PDF template is too large', response.data)

    def test_upload_too_large_redirects_with_flash(self):
        old_limit = app.config['MAX_CONTENT_LENGTH']
        app.config['MAX_CONTENT_LENGTH'] = 512
        try:
            response = self.client.post(
                '/',
                data={
                    'letter': (io.BytesIO(b'x' * 1024), 'letter.docx'),
                    'names': (io.BytesIO(b'Asha\n'), 'names.txt'),
                    'personalize_method': 'after_word',
                    'output_format': 'pdf',
                    'word': 'Dear',
                },
                content_type='multipart/form-data',
                follow_redirects=True,
            )
        finally:
            app.config['MAX_CONTENT_LENGTH'] = old_limit
        self.assertEqual(response.status_code, 200)
        self.assertIn(b'Upload too large', response.data)


if __name__ == '__main__':
    unittest.main()
