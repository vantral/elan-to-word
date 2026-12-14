import unittest
from io import BytesIO
from pathlib import Path
from tempfile import SpooledTemporaryFile
from unittest.mock import patch

from docx import Document

from flask_version.app import app


def descriptor_only_wrapper(stream, block_size):
    # Model the PythonAnywhere wrapper that requires a real file descriptor.
    stream.fileno()


class LegacyUploadStream(SpooledTemporaryFile):
    @property
    def seekable(self):
        raise AttributeError('Python 3.10 SpooledTemporaryFile has no seekable method')


class DownloadTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()
        self.environ = {'wsgi.file_wrapper': descriptor_only_wrapper}

    def post_gloss(self, gloss='ACC', **fields):
        source = Document()
        source.add_paragraph().add_run(gloss).font.small_caps = True
        buffer = BytesIO()
        source.save(buffer)
        buffer.seek(0)
        return self.client.post(
            '/list_of_abbr',
            data={'textupload': (buffer, 'input.docx'), **fields},
            environ_overrides=self.environ,
        )

    def test_gloss_download_without_json(self):
        for empty_field in (False, True):
            with self.subTest(empty_field=empty_field):
                fields = {'jsonupload': (BytesIO(), '')} if empty_field else {}
                response = self.post_gloss(gloss='1PL ACC', **fields)
                self.assertEqual(response.status_code, 200)
                self.assertIn('List of abbreviations.docx', response.headers['Content-Disposition'])
                paragraph = Document(BytesIO(response.data)).paragraphs[0]
                self.assertEqual(paragraph.text, '1pl\u00a0—\u00a0; acc\u00a0—\u00a0;')
                self.assertTrue(paragraph.runs[0].font.small_caps)

    def test_gloss_download_with_json(self):
        response = self.post_gloss(gloss='1PL ACC', jsonupload=(BytesIO(b'{"acc":"accusative"}'), 'gloss.json'))
        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            Document(BytesIO(response.data)).paragraphs[0].text,
            '1pl\u00a0—\u00a0; acc\u00a0—\u00a0accusative.',
        )

    def test_gloss_download_with_python_310_upload_stream(self):
        with LegacyUploadStream(mode='w+b') as upload:
            with patch.object(app.request_class, '_get_file_stream', return_value=upload):
                response = self.post_gloss()
        self.assertEqual(response.status_code, 200)
        self.assertEqual(Document(BytesIO(response.data)).paragraphs[0].text, 'acc\u00a0—\u00a0;')

    def test_invalid_json_returns_form_with_error(self):
        response = self.post_gloss(jsonupload=(BytesIO(b'invalid'), 'gloss.json'))
        self.assertEqual(response.status_code, 400)
        self.assertIn(b'role="alert"', response.data)

    def test_eaf_download_uses_same_compatible_response(self):
        source = Path(__file__).resolve().parents[1] / 'example.eaf'
        with source.open('rb') as upload:
            response = self.client.post(
                '/results',
                data={'fileupload': (upload, source.name)},
                environ_overrides=self.environ,
            )
        self.assertEqual(response.status_code, 200)
        paragraphs = Document(BytesIO(response.data)).paragraphs
        self.assertEqual(sum(p.style.name == 'List Number' for p in paragraphs), 6)
