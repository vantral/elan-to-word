import argparse
import re
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal
from functools import lru_cache
from itertools import zip_longest
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt
from PIL import ImageFont


LAYERS = ('transcription', 'translation', 'gloss', 'comment')
FONT_NAME = 'Times New Roman'
FONT_POINTS = 12
GLOSS_CODE = re.compile(r'[0-9]*[A-Za-z][A-Za-z0-9]*')
TEXT_TIME = re.compile(r'(?:(\d+):([0-5]\d):)?(\d+(?:\.\d{1,3})?)')


@dataclass(frozen=True)
class Annotation:
    layer: str
    text: str
    interval: tuple[int | None, int | None]
    reference: str | None = None


def parse_text_time(value):
    match = TEXT_TIME.fullmatch(value.strip())
    if not match:
        raise ValueError(f'Некорректная временная метка: {value!r}.')
    hours, minutes, seconds = match.groups()
    return int(1000 * (3600 * int(hours or 0) + 60 * int(minutes or 0) + Decimal(seconds)))


def read_txt(data):
    annotations = {}
    for number, line in enumerate(data.decode('utf-8-sig').splitlines(), start=1):
        if not line.strip():
            continue
        columns = line.split('\t')
        if len(columns) == 9:
            start, end, value = columns[2], columns[4], columns[8]
        elif len(columns) == 5:
            start, end, value = columns[2:5]
        else:
            raise ValueError(f'Строка {number}: ожидалось 5 или 9 столбцов, получено {len(columns)}.')
        if columns[0] in LAYERS:
            try:
                interval = (parse_text_time(start), parse_text_time(end))
            except ValueError as error:
                raise ValueError(f'Строка {number}: {error}') from error
            annotations[str(number)] = Annotation(columns[0], value, interval)
    return annotations


def read_eaf(data):
    try:
        root = ET.fromstring(data)
        if root.tag != 'ANNOTATION_DOCUMENT':
            raise ValueError('Ожидался файл ELAN EAF.')
        times = {
            slot.attrib['TIME_SLOT_ID']: int(slot.attrib['TIME_VALUE']) if 'TIME_VALUE' in slot.attrib else None
            for slot in root.findall('TIME_ORDER/TIME_SLOT')
        }
        annotations = {}
        for tier in root.findall('TIER'):
            layer = tier.attrib['TIER_ID']
            for node in tier.findall('ANNOTATION/*'):
                annotation_id = node.attrib['ANNOTATION_ID']
                if annotation_id in annotations:
                    raise ValueError(f'В файле EAF повторяется идентификатор аннотации {annotation_id!r}.')
                value = node.findtext('ANNOTATION_VALUE', default='')
                if node.tag == 'ALIGNABLE_ANNOTATION':
                    interval = (times[node.attrib['TIME_SLOT_REF1']], times[node.attrib['TIME_SLOT_REF2']])
                    annotations[annotation_id] = Annotation(layer, value, interval)
                elif node.tag == 'REF_ANNOTATION':
                    annotations[annotation_id] = Annotation(layer, value, (None, None), node.attrib['ANNOTATION_REF'])
        return annotations
    except (ET.ParseError, KeyError) as error:
        raise ValueError(f'Некорректный файл EAF: {error}.') from error


def group_annotations(annotations):
    groups = {}
    intervals = {}
    transcriptions = defaultdict(list)

    def add(group, layer, value, interval):
        groups.setdefault(group, defaultdict(list))[layer].append(value)
        intervals[group] = interval

    def reference_chain(annotation):
        chain = []
        seen = set()
        while annotation.reference is not None:
            ref = annotation.reference
            if ref in seen or ref not in annotations:
                raise ValueError(f'Некорректная ссылка EAF на аннотацию {ref!r}.')
            seen.add(ref)
            chain.append(ref)
            annotation = annotations[ref]
        return chain, annotation.interval

    for annotation_id, annotation in annotations.items():
        if annotation.layer == 'transcription':
            _, interval = reference_chain(annotation)
            group = ('annotation', annotation_id)
            add(group, annotation.layer, annotation.text, interval)
            if None not in interval:
                transcriptions[interval].append(group)

    for annotation_id, annotation in annotations.items():
        if annotation.layer not in LAYERS[1:]:
            continue
        chain, interval = reference_chain(annotation)
        explicit = next((('annotation', ref) for ref in chain if annotations[ref].layer == 'transcription'), None)
        matching = transcriptions.get(interval, [])
        if explicit is not None:
            group = explicit
        elif len(matching) == 1:
            group = matching[0]
        elif chain:
            group = ('unmatched-annotation', chain[-1])
        elif None not in interval:
            group = ('interval', interval)
        else:
            group = ('unmatched-annotation', annotation_id)
        add(group, annotation.layer, annotation.text, intervals.get(group, interval))

    def sort_key(group):
        return tuple(time if time is not None else float('inf') for time in intervals[group])

    return [(intervals[group], groups[group]) for group in sorted(groups, key=sort_key)]


def read_annotations(data, filename):
    suffix = Path(filename).suffix.lower()
    if suffix == '.eaf':
        annotations = read_eaf(data)
    elif suffix == '.txt':
        try:
            annotations = read_txt(data)
        except UnicodeDecodeError as error:
            raise ValueError('Текстовый экспорт ELAN должен быть в кодировке UTF-8.') from error
    else:
        raise ValueError('Выберите файл .eaf или текстовый экспорт ELAN .txt.')
    segments = group_annotations(annotations)
    if not segments:
        raise ValueError('В файле нет аннотаций слоёв transcription, translation, gloss или comment.')
    return segments


def format_time(milliseconds):
    if milliseconds is None:
        return '?'
    seconds, fraction = divmod(milliseconds, 1000)
    minutes, seconds = divmod(seconds, 60)
    hours, minutes = divmod(minutes, 60)
    return f'{hours:02}:{minutes:02}:{seconds:02}.{fraction:03}'


@lru_cache(maxsize=2)
def measurement_font(italic=False):
    backup = Path(__file__).with_name('1.ttf')
    for filename in ('timesi.ttf' if italic else 'times.ttf', str(backup)):
        try:
            return ImageFont.truetype(filename, FONT_POINTS * 4)
        except OSError:
            continue
    return ImageFont.load_default(size=FONT_POINTS * 4)


def interlinear_lines(transcription, gloss, available_width):
    line = []
    width = 0
    for word, label in zip_longest(transcription.split(), gloss.split(), fillvalue=''):
        # Measure in points, allowing for the uppercase forms of small-cap labels.
        pair_width = max(measurement_font(True).getlength(word),
                         measurement_font().getlength(label.upper())) / 4
        if line and width + pair_width > available_width:
            yield line
            line = []
            width = 0
        line.append((word, label, width))
        width += pair_width + 5
    if line:
        yield line


def add_interlinear(document, transcription, gloss, section):
    indent = Cm(0.5)
    width = section.page_width - section.left_margin - section.right_margin - indent
    p_labels = None
    for line in interlinear_lines(transcription, gloss, width / Pt(1)):
        words, labels, positions = zip(*line)
        p_words = document.add_paragraph()
        p_words.add_run('\t'.join(words)).italic = True
        p_words.paragraph_format.keep_with_next = True
        p_labels = document.add_paragraph()
        label_text = '\t'.join(labels)
        offset = 0
        for match in GLOSS_CODE.finditer(label_text):
            p_labels.add_run(label_text[offset:match.start()])
            p_labels.add_run(match.group()).font.small_caps = True
            offset = match.end()
        p_labels.add_run(label_text[offset:])
        for paragraph in (p_words, p_labels):
            fmt = paragraph.paragraph_format
            fmt.space_after = Pt(0)
            fmt.left_indent = indent
            for position in positions[1:]:
                fmt.tab_stops.add_tab_stop(indent + Pt(position))
    return p_labels


def create_document(segments, informant='', date='', expe='', others='', theme=''):
    document = Document()
    section = document.sections[0]
    section.top_margin = section.bottom_margin = section.right_margin = Cm(1.5)
    section.left_margin = Cm(2.5)
    for name in ('Normal', 'List Number'):
        document.styles[name].font.name = FONT_NAME
        document.styles[name].font.size = Pt(FONT_POINTS)

    document.add_paragraph()
    metadata = (
        ('Информант', informant),
        ('Экспедиционер', expe),
        ('Дата', date),
        ('Кто ещё был на паре', others),
        ('Примерная тематика', theme),
    )
    table = document.add_table(rows=len(metadata), cols=2)
    label_width = Cm(4.5)
    value_width = section.page_width - section.left_margin - section.right_margin - label_width
    table.columns[0].width, table.columns[1].width = label_width, value_width
    for row, values in zip(table.rows, metadata):
        for cell, value, width in zip(row.cells, values, (label_width, value_width)):
            cell.width = width
            cell.text = value
            cell.paragraphs[0].paragraph_format.space_after = Pt(0)
    document.add_paragraph().paragraph_format.space_after = Pt(0)

    for number, (interval, layers) in enumerate(segments, start=1):
        header = document.add_paragraph(f'{informant}_{date}@{expe}_{number}', style='List Number')
        header.paragraph_format.space_after = Cm(0.1)
        header.paragraph_format.keep_with_next = True
        transcription = ' '.join(layers.get('transcription', []))
        gloss = ' '.join(layers.get('gloss', []))
        last_paragraph = add_interlinear(document, transcription, gloss, section) or header
        translations = '\n'.join(f'‘{text}’' for text in layers.get('translation', []) if text)
        if translations:
            last_paragraph = document.add_paragraph(translations)
            last_paragraph.paragraph_format.left_indent = Cm(0.5)
            last_paragraph.paragraph_format.space_after = Cm(0.1)
        last_paragraph.paragraph_format.keep_with_next = True
        start, end = map(format_time, interval)
        comment = '\n'.join(text for text in layers.get('comment', []) if text)
        document.add_paragraph(f'{start} — {end}' + (f' {comment}' if comment else ''))
    return document


def main():
    parser = argparse.ArgumentParser(description='Конвертация аннотаций ELAN в Word.')
    parser.add_argument('source', nargs='?', help='Файл .eaf или .txt (по умолчанию 1.eaf)')
    parser.add_argument('-o', '--output', type=Path, help='Путь к итоговому файлу .docx')
    args = parser.parse_args()
    source = Path(args.source or input('Путь к файлу ELAN [1.eaf]: ').strip().strip('"') or '1.eaf')
    try:
        segments = read_annotations(source.read_bytes(), source.name)
        informant = input('Код информанта: ')
        date = input('Дата: ')
        expe = input('Код экспедиционера: ')
        others = input('Кто ещё был на паре? ')
        theme = input('Примерная тематика: ')
        destination = args.output or Path(f'eve_{informant}_{date}_{expe}.docx')
        create_document(segments, informant, date, expe, others, theme).save(destination)
    except (OSError, ValueError) as error:
        parser.exit(1, f'{error}\n')
    print(f'Сохранено: {destination}')


if __name__ == '__main__':
    main()
