import json
import sys
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.shared import Cm, Pt
from flask import Flask, Response, render_template, request
from lxml.etree import XMLSyntaxError
from werkzeug.utils import secure_filename

if not __package__:
    # Also support launching with python flask_version/app.py.
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from converter import FONT_NAME, FONT_POINTS, GLOSS_CODE, create_document, read_annotations


app = Flask(__name__)
METADATA_FIELDS = ('informant', 'date', 'expe', 'others', 'theme')
DOCX_MIMETYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'


def download_document(document, filename):
    buffer = BytesIO()
    document.save(buffer)
    # PythonAnywhere's WSGI file wrapper expects a file descriptor.
    response = Response(buffer.getvalue(), mimetype=DOCX_MIMETYPE)
    response.headers.set('Content-Disposition', 'attachment', filename=filename)
    return response


def get_small_caps_list(document):
    abbreviations = set()
    for paragraph in document.paragraphs:
        text = []
        flags = []
        for run in paragraph.runs:
            text.append(run.text)
            flags.extend([run.font.small_caps is True] * len(run.text))
        for match in GLOSS_CODE.finditer(''.join(text)):
            if any(flags[match.start():match.end()]):
                abbreviations.add(match.group().lower())
    return sorted(abbreviations)


@app.get('/')
def index():
    return render_template('index.html')


@app.get('/gloss')
def gloss():
    return render_template('gloss.html')


@app.post('/results')
def convert():
    upload = request.files.get('fileupload')
    metadata = {field: request.form.get(field, '') for field in METADATA_FIELDS}
    if not upload:
        return render_template('index.html', error='Выберите файл ELAN.', metadata=metadata), 400
    try:
        segments = read_annotations(upload.read(), upload.filename)
        document = create_document(segments, **metadata)
    except ValueError as error:
        return render_template('index.html', error=str(error), metadata=metadata), 400
    name = 'eve_{informant}_{date}_{expe}.docx'.format(**metadata)
    return download_document(document, secure_filename(name))


@app.post('/list_of_abbr')
def write_small_caps():
    upload = request.files.get('textupload')
    if not upload:
        return render_template('gloss.html', error='Выберите файл Word.'), 400
    mapping_file = request.files.get('jsonupload')
    try:
        mapping = json.loads(mapping_file.read().decode('utf-8-sig')) if mapping_file else {}
        if not isinstance(mapping, dict) or not all(isinstance(value, str) for value in mapping.values()):
            raise ValueError('Ожидался JSON-словарь со строковыми значениями.')
        stream = upload.stream
        # On Python 3.10, SpooledTemporaryFile lacks the seekable() ZIP reads require.
        if not hasattr(stream, 'seekable'):
            stream = BytesIO(stream.read())
        abbreviations = get_small_caps_list(Document(stream))
        document = Document()
        section = document.sections[0]
        section.top_margin = section.bottom_margin = section.right_margin = Cm(1.5)
        section.left_margin = Cm(2.5)
        style = document.styles['Normal']
        style.font.name = FONT_NAME
        style.font.size = Pt(FONT_POINTS)
        paragraph = document.add_paragraph()
        for index, abbreviation in enumerate(abbreviations, start=1):
            paragraph.add_run(abbreviation).font.small_caps = True
            definition = mapping.get(abbreviation, '')
            paragraph.add_run(f'\u00a0—\u00a0{definition}')
            if index < len(abbreviations):
                paragraph.add_run('; ')
            else:
                paragraph.add_run('.' if definition else ';')
    except (ValueError, KeyError, BadZipFile, PackageNotFoundError, XMLSyntaxError):
        return render_template('gloss.html', error='Проверьте формат DOCX и словаря JSON.'), 400
    return download_document(document, 'List of abbreviations.docx')


if __name__ == '__main__':
    app.run()
