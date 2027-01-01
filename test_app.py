import io
import unittest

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


def post_letter(client, letter, names, method='after_word', word='Dear', placeholder='{name}', filename='letter.docx'):
    return client.post(
        '/',
        data={
            'letter': (letter, filename),
            'names': (io.BytesIO(names.encode('utf-8')), 'names.txt'),
            'personalize_method': method,
            'word': word,
            'placeholder': placeholder,
        },
        content_type='multipart/form-data',
    )


class AppTests(unittest.TestCase):
    def setUp(self):
        app.config['TESTING'] = True
        self.client = app.test_client()

    def extract_pdf_text(self, response):
        with pdfplumber.open(io.BytesIO(response.data)) as pdf:
            return [page.extract_text() or '' for page in pdf.pages]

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
            self.client, make_layout_pdf(), names,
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


if __name__ == '__main__':
    unittest.main()
