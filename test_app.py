import io
import unittest
import zipfile
from unittest.mock import patch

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


def make_pdf(text, pages=1):
    pdf = FPDF()
    for _ in range(pages):
        pdf.add_page()
        pdf.set_font('Arial', '', 12)
        pdf.multi_cell(0, 10, text)
    return io.BytesIO(pdf.output(dest='S').encode('latin1'))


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


class AppTests(unittest.TestCase):
    def setUp(self):
        app.config['TESTING'] = True
        self.client = app.test_client()

    def extract_pdf_text(self, response):
        data = response.data if hasattr(response, 'data') else response.getvalue()
        with pdfplumber.open(io.BytesIO(data)) as pdf:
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

    def test_after_word_replaces_all_matches(self):
        self.assertEqual(
            personalize_after_word('Dear John, and Dear Jane,', 'Asha', 'Dear'),
            ('Dear Asha, and Dear Asha,', 2),
        )
        response = post_letter(
            self.client,
            make_docx(['Dear John,', 'Body', 'Dear Jane,']),
            'Asha\n',
        )
        self.assertEqual(response.status_code, 200)
        page = self.extract_pdf_text(response)[0]
        self.assertEqual(page.count('Dear Asha,'), 2)
        self.assertNotIn('John', page)
        self.assertNotIn('Jane', page)

    def test_docx_output_replaces_all_after_word_matches(self):
        doc = Document()
        doc.add_paragraph('Dear John,')
        doc.add_paragraph('Body')
        doc.add_paragraph('Dear Jane,')
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)

        response = post_letter(self.client, buf, 'Asha\n', output_format='docx')
        self.assertEqual(response.status_code, 200)
        archive = zipfile.ZipFile(io.BytesIO(response.data))
        out = Document(io.BytesIO(archive.read('001_Asha.docx')))
        self.assertEqual(
            [p.text for p in out.paragraphs],
            ['Dear Asha,', 'Body', 'Dear Asha,'],
        )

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
            self.client,
            buf,
            'Asha\nRavi\n',
            method='replace_placeholder',
            output_format='docx',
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
            self.client,
            buf,
            'Asha\n',
            method='replace_placeholder',
            output_format='docx',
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

        asha_pages = self.extract_pdf_text(io.BytesIO(archive.read('001_Asha.pdf')))
        ravi_pages = self.extract_pdf_text(io.BytesIO(archive.read('002_Ravi.pdf')))
        self.assertEqual(len(asha_pages), 1)
        self.assertEqual(len(ravi_pages), 1)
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
        asha_pages = self.extract_pdf_text(io.BytesIO(archive.read('001_Asha.pdf')))
        ravi_pages = self.extract_pdf_text(io.BytesIO(archive.read('002_Ravi.pdf')))
        self.assertGreater(len(asha_pages), 1)
        self.assertEqual(len(asha_pages), len(ravi_pages))
        self.assertIn('Dear Asha,', asha_pages[0])
        self.assertIn('Dear Ravi,', ravi_pages[0])

    def test_docx_output_rejects_pdf_template(self):
        response = post_letter(
            self.client,
            make_pdf('Hello {name},'),
            'Asha\n',
            method='replace_placeholder',
            filename='letter.pdf',
            output_format='docx',
        )
        self.assertEqual(response.status_code, 302)
        page = self.client.get(response.headers['Location'])
        self.assertIn(b'DOCX output requires a .docx letter template', page.data)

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

    def test_too_many_names_redirects_with_flash(self):
        with patch('app.MAX_NAMES', 2):
            page = post_letter(
                self.client,
                make_docx(['Dear ,']),
                'Asha\nRavi\nMeera\n',
            )
        self.assertEqual(page.status_code, 302)
        response = self.client.get(page.headers['Location'])
        self.assertIn(b'Too many names. Maximum is 2.', response.data)

    def test_pdf_too_many_pages_redirects_with_flash(self):
        with patch('app.MAX_PDF_PAGES', 1):
            page = post_letter(
                self.client,
                make_pdf('Hello {name},', pages=2),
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
                make_pdf('Hello {name},'),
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
