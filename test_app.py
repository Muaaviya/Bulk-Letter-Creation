import io
import unittest

import pdfplumber
from docx import Document
from fpdf import FPDF

from app import app, personalize_after_word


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

    def test_after_word_replaces_existing_recipient(self):
        response = post_letter(
            self.client,
            make_docx(['Dear John,', 'Body text']),
            'Asha\n',
        )
        self.assertEqual(response.status_code, 200)
        page = self.extract_pdf_text(response)[0]
        self.assertIn('Dear Asha,', page)
        self.assertNotIn('John', page)

    def test_after_word_token_edge_cases(self):
        self.assertEqual(personalize_after_word('Dear John:', 'Asha', 'Dear'), ('Dear Asha:', 1))
        self.assertEqual(personalize_after_word('Dear,', 'Asha', 'Dear'), ('Dear Asha,', 1))
        self.assertEqual(personalize_after_word('Dear\nBody', 'Asha', 'Dear'), ('Dear Asha, \nBody', 1))
        self.assertEqual(personalize_after_word('Dear ,\nBody', 'Asha', 'Dear'), ('Dear Asha,\nBody', 1))

    def test_unicode_names_render(self):
        names = 'José\nИван\nΑλέξανδρος\n'
        response = post_letter(
            self.client,
            make_docx(['Dear {name},']),
            names,
            method='replace_placeholder',
        )
        self.assertEqual(response.status_code, 200)
        pages = self.extract_pdf_text(response)
        self.assertEqual(len(pages), 3)
        self.assertIn('José', pages[0])
        self.assertIn('Иван', pages[1])
        self.assertIn('Αλέξανδρος', pages[2])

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

    def test_word_not_found_in_template_redirects_with_flash(self):
        page = post_letter(
            self.client,
            make_docx(['Hello there']),
            'Asha\n',
            word='Dearest',
        )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'was not found in the letter template', response.data)

    def test_placeholder_not_found_in_template_redirects_with_flash(self):
        page = post_letter(
            self.client,
            make_docx(['Hello there']),
            'Asha\n',
            method='replace_placeholder',
        )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'was not found in the letter template', response.data)


if __name__ == '__main__':
    unittest.main()
