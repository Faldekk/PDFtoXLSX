from __future__ import annotations

import argparse
import json
import logging
import os
import re
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path

from pdf_tools.paths import ROOT

LOG = logging.getLogger('pdf2xlsx')


def json_value(value):
    if hasattr(value, 'model_dump'):
        return value.model_dump(mode='json')
    if isinstance(value, dict):
        return {str(k): json_value(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [json_value(v) for v in value]
    return value


def find_inputs(path):
    if path.is_dir():
        return sorted(
            p for p in path.iterdir() if p.is_file() and p.suffix.lower() == '.pdf'
        )
    if path.is_file() and path.suffix.lower() == '.pdf':
        return [path]
    return []


def report_failed(report):
    return not report['tables'] or any(
        str(w[3]).startswith(('BLAD STRONY', 'Niepelna konwersja'))
        for w in report['warnings']
    )


def typed_value(text, header=False):
    """Conservative Polish number conversion; keep ambiguous values as text."""
    text = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text)
    s = text.strip().replace('\u00a0', ' ').replace('\u202f', ' ')
    if header or not s:
        return text, None
    if re.fullmatch(r'\d{4}-\d{2}-\d{2}', s):
        try:
            return datetime.strptime(s, '%Y-%m-%d'), None
        except ValueError:
            return text, 'Nieprawidlowa data'
    # Two decimal places are unambiguous for reference rates; 1.234 stays text.
    if re.fullmatch(r'-?(?:0|[1-9]\d*)\.\d{2}%?', s):
        digits = s.replace('-', '').replace('.', '').replace('%', '')
        if len(digits) <= 15:
            value = float(s.removesuffix('%'))
            return value / 100 if s.endswith('%') else value, None
    if re.fullmatch(r'\d{2}\.\d{2}\.\d{4}', s):
        try:
            return datetime.strptime(s, '%d.%m.%Y'), None
        except ValueError:
            return text, 'Nieprawidlowa data'
    if re.fullmatch(r'-?(?:\d{1,3}(?: \d{3})+|\d+)(?:,\d+)?%?', s):
        numeric = s.removesuffix('%').replace(' ', '')
        digits = numeric.lstrip('-').split(',')[0]
        if (len(digits) > 1 and digits.startswith('0')) or len(
            numeric.replace('-', '').replace(',', '')
        ) > 15:
            return text, None
        if ',' in numeric or s.endswith('%'):
            number = float(numeric.replace(',', '.'))
            return number / 100 if s.endswith('%') else number, None
        return int(numeric), None
    if re.search(r'\d', s) and re.search(r'[OoIl|]', s):
        return text, 'Mozliwa pomylka OCR: O/0 lub I/l/1; bez automatycznej korekty'
    return text, None


def find_tesseract():
    executable = shutil.which('tesseract')
    if executable:
        return executable
    if os.name == 'nt':
        program_files = Path(os.environ.get('ProgramFiles', r'C:\Program Files'))
        installed = program_files / 'Tesseract-OCR' / 'tesseract.exe'
        if installed.is_file():
            return str(installed)
    return None


def tesseract_languages(executable):
    output = subprocess.run(
        [executable, '--list-langs'], capture_output=True, text=True, check=True
    ).stdout
    return set(output.splitlines()[1:])


def make_converter(engine, languages):
    from docling.datamodel.base_models import InputFormat
    from docling.datamodel.pipeline_options import PdfPipelineOptions, TableFormerMode
    from docling.document_converter import DocumentConverter, PdfFormatOption

    options = PdfPipelineOptions()
    options.do_ocr = True
    options.do_table_structure = True
    options.table_structure_options.mode = TableFormerMode.ACCURATE
    options.table_structure_options.do_cell_matching = True
    if engine == 'tesseract':
        from docling.datamodel.pipeline_options import TesseractCliOcrOptions

        cls = TesseractCliOcrOptions
        kwargs = {
            'lang': languages.split('+'),
            'tesseract_cmd': find_tesseract() or 'tesseract',
        }
    elif engine == 'rapidocr':
        from docling.datamodel.pipeline_options import RapidOcrOptions

        cls = RapidOcrOptions
        kwargs = {
            'lang': ['en'],
            'backend': 'onnxruntime',
            'scale': 4.17,
            'rapidocr_params': {
                'EngineConfig.onnxruntime.intra_op_num_threads': 4,
                'EngineConfig.onnxruntime.inter_op_num_threads': 1,
            },
        }
    else:
        from docling.datamodel.pipeline_options import EasyOcrOptions

        cls = EasyOcrOptions
        kwargs = {
            'lang': [
                'pl' if x == 'pol' else 'en' if x == 'eng' else x
                for x in languages.split('+')
            ],
            'use_gpu': False,
        }
    # Support Docling versions before and after OcrMode was introduced.
    if 'mode' in cls.model_fields:
        from docling.datamodel.pipeline_options import OcrMode

        kwargs['mode'] = OcrMode.FULL_PAGE
    else:
        kwargs['force_full_page_ocr'] = True
    options.ocr_options = cls(**kwargs)
    return DocumentConverter(
        format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=options)}
    )


def prepare(image, mode):
    import cv2
    import numpy as np
    from PIL import Image

    if mode == 'none':
        return image.convert('RGB'), 0.0
    gray = cv2.cvtColor(np.array(image.convert('RGB')), cv2.COLOR_RGB2GRAY)
    # Estimate small skew from long horizontal rules/text lines. Avoid guessing 90-degree rotations.
    edges = cv2.Canny(gray, 50, 150)
    lines = cv2.HoughLinesP(
        edges,
        1,
        np.pi / 1800,
        100,
        minLineLength=max(80, gray.shape[1] // 5),
        maxLineGap=20,
    )
    angles = []
    if lines is not None:
        for x1, y1, x2, y2 in lines[:, 0]:
            angle = float(np.degrees(np.arctan2(y2 - y1, x2 - x1)))
            if abs(angle) <= 7:
                angles.append(angle)
    angle = float(np.median(angles)) if len(angles) >= 3 else 0.0
    if abs(angle) > 0.15:
        h, w = gray.shape
        matrix = cv2.getRotationMatrix2D((w / 2, h / 2), angle, 1)
        gray = cv2.warpAffine(
            gray, matrix, (w, h), flags=cv2.INTER_CUBIC, borderValue=255
        )
    gray = cv2.fastNlMeansDenoising(gray, h=7)
    gray = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(gray)
    if mode == 'binary':
        gray = cv2.adaptiveThreshold(
            gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 41, 15
        )
    return Image.fromarray(gray).convert('RGB'), angle


def extract(source, converter, args):
    import pypdfium2 as pdfium

    report = {
        'schema_version': 1,
        'source': str(source.resolve()),
        'settings': {
            'engine': args.engine,
            'languages': args.languages,
            'dpi': args.dpi,
            'preprocess': args.preprocess,
        },
        'pages': [],
        'tables': [],
        'warnings': [],
    }
    pdf = pdfium.PdfDocument(str(source))
    try:
        for index in range(len(pdf)):
            page_no = index + 1
            LOG.info('%s: strona %d/%d', source.name, page_no, len(pdf))
            try:
                with tempfile.TemporaryDirectory(prefix='pdf2xlsx-') as tmp:
                    page = pdf[index]
                    bitmap = None
                    try:
                        width, height = page.get_size()
                        if width * height * (args.dpi / 72) ** 2 > 40_000_000:
                            raise ValueError(
                                'Strona przekracza limit 40 MP; zmniejsz --dpi'
                            )
                        bitmap = page.render(scale=args.dpi / 72)
                        image, angle = prepare(bitmap.to_pil().copy(), args.preprocess)
                    finally:
                        if bitmap is not None:
                            bitmap.close()
                        page.close()
                    prepared = Path(tmp) / 'page.pdf'
                    image.save(prepared, 'PDF', resolution=args.dpi)
                    cache = (
                        args.output
                        / (source.stem + '_debug')
                        / f'page_{page_no:04d}.json'
                    )
                    if args.resume and cache.exists():
                        from docling_core.types.doc import DoclingDocument
                        from types import SimpleNamespace

                        doc = DoclingDocument.model_validate_json(
                            cache.read_text(encoding='utf-8')
                        )
                        result = SimpleNamespace(confidence=None)
                        status = 'success'
                        LOG.info('Wznowiono strone %d z cache', page_no)
                    else:
                        result = converter.convert(prepared)
                        status = str(getattr(result.status, 'value', result.status))
                        doc = result.document
                    report['pages'].append(
                        {
                            'page': page_no,
                            'deskew_degrees': angle,
                            'status': status,
                            'text': doc.export_to_markdown(),
                            'confidence': json_value(
                                getattr(result, 'confidence', None)
                            ),
                        }
                    )
                    if status.lower() != 'success':
                        report['warnings'].append(
                            [page_no, '', '', 'Niepelna konwersja: ' + status]
                        )
                    if args.debug:
                        debug = args.output / (source.stem + '_debug')
                        debug.mkdir(parents=True, exist_ok=True)
                        image.save(debug / f'page_{page_no:04d}.png')
                        (debug / f'page_{page_no:04d}.json').write_text(
                            json.dumps(
                                doc.export_to_dict(), ensure_ascii=False, indent=2
                            ),
                            encoding='utf-8',
                        )
                    for table in doc.tables:
                        cells = []
                        for cell in table.data.table_cells:
                            cells.append(
                                {
                                    'text': cell.text,
                                    'row': cell.start_row_offset_idx,
                                    'row_end': cell.end_row_offset_idx,
                                    'col': cell.start_col_offset_idx,
                                    'col_end': cell.end_col_offset_idx,
                                    'header': cell.column_header,
                                    'bbox': (
                                        cell.bbox.model_dump(mode='json')
                                        if cell.bbox
                                        else None
                                    ),
                                }
                            )
                        report['tables'].append(
                            {
                                'page': page_no,
                                'rows': table.data.num_rows,
                                'cols': table.data.num_cols,
                                'cells': cells,
                            }
                        )
                    if not doc.tables:
                        report['warnings'].append(
                            [
                                page_no,
                                '',
                                '',
                                'Nie wykryto tabeli; tekst zachowany w JSON',
                            ]
                        )
            except Exception as exc:
                LOG.exception('Blad strony %d', page_no)
                report['warnings'].append([page_no, '', '', 'BLAD STRONY: ' + str(exc)])
    finally:
        pdf.close()
    return report


def write_excel(report, target):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    check = wb.active
    check.title = 'Kontrola'
    check.append(['Strona', 'Arkusz', 'Komorka', 'Uwaga'])
    warnings = list(report['warnings'])
    warnings.append(
        [
            '',
            '',
            '',
            'Wynik OCR wymaga weryfikacji ze skanem; brak oceny pewnosci pojedynczych komorek.',
        ]
    )
    for number, table in enumerate(report['tables'], 1):
        ws = wb.create_sheet(f'P{table["page"]}_T{number}')
        if table['rows'] > 1_048_576 or table['cols'] > 16_384:
            raise ValueError('Tabela przekracza limity XLSX')
        occupied = set()
        for item in table['cells']:
            r, c, re_, ce = (
                item['row'] + 1,
                item['col'] + 1,
                item['row_end'],
                item['col_end'],
            )
            if not (1 <= r <= re_ <= table['rows'] and 1 <= c <= ce <= table['cols']):
                warnings.append(
                    [
                        table['page'],
                        ws.title,
                        '',
                        'Nieprawidlowy zakres komorki: ' + item['text'],
                    ]
                )
                continue
            region = {(rr, cc) for rr in range(r, re_ + 1) for cc in range(c, ce + 1)}
            if region & occupied:
                warnings.append(
                    [
                        table['page'],
                        ws.title,
                        f'{r},{c}',
                        'Nakladajace sie komorki; tekst w JSON: ' + item['text'],
                    ]
                )
                continue
            occupied.update(region)
            value, warning = typed_value(item['text'], item['header'])
            if isinstance(value, str) and len(value) > 32767:
                warnings.append(
                    [
                        table['page'],
                        ws.title,
                        f'{r},{c}',
                        'Tekst przekracza limit 32767 znakow XLSX; pelny odczyt w JSON',
                    ]
                )
                value = value[:32767]
            cell = ws.cell(r, c, value)
            if isinstance(value, str):
                cell.data_type = (
                    's'  # OCR content must never become an executable formula.
                )
            elif isinstance(value, datetime):
                cell.number_format = 'dd.mm.yyyy'
            elif item['text'].strip().endswith('%'):
                cell.number_format = '0.00%'
            elif isinstance(value, float):
                cell.number_format = '#,##0.00############'
            cell.alignment = Alignment(vertical='top', wrap_text=True)
            if item['header']:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='254B6E')
            if warning:
                cell.fill = PatternFill('solid', fgColor='FFF2CC')
                warnings.append([table['page'], ws.title, cell.coordinate, warning])
            if re_ > r or ce > c:
                ws.merge_cells(start_row=r, start_column=c, end_row=re_, end_column=ce)
        for col in range(1, table['cols'] + 1):
            ws.column_dimensions[get_column_letter(col)].width = 22
        ws.freeze_panes = 'A2'
    for row in warnings:
        check.append(row)
    # Warning strings are also untrusted OCR content.
    for row in check:
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = 's'
            cell.alignment = Alignment(wrap_text=True, vertical='top')
    for column, width in [('A', 12), ('B', 22), ('C', 16), ('D', 100)]:
        check.column_dimensions[column].width = width
    check.freeze_panes = 'A2'
    try:
        # Build in the destination directory; never leave a partially written XLSX.
        with tempfile.TemporaryDirectory(
            prefix='.xlsx-', dir=target.parent
        ) as directory:
            staged = Path(directory) / 'result.xlsx'
            wb.save(staged)
            if target.exists():
                raise FileExistsError(f'Wynik juz istnieje: {target}')
            staged.rename(target)
    finally:
        wb.close()


def main():
    parser = argparse.ArgumentParser(
        description='Lokalny OCR PDF -> tabele XLSX + diagnostyczny JSON'
    )
    parser.add_argument(
        'input',
        type=Path,
        nargs='?',
        default=ROOT / 'data',
        help='PDF lub folder PDF; domyslnie data obok skryptu',
    )
    parser.add_argument('-o', '--output', type=Path, default=ROOT / 'output')
    parser.add_argument(
        '--engine', choices=['tesseract', 'easyocr', 'rapidocr'], default='tesseract'
    )
    parser.add_argument('--languages', default='pol+eng')
    parser.add_argument(
        '--dpi', type=int, choices=range(150, 601), default=300, metavar='150..600'
    )
    parser.add_argument(
        '--preprocess', choices=['none', 'gentle', 'binary'], default='gentle'
    )
    parser.add_argument(
        '--debug', action='store_true', help='Zachowaj obrazy i surowy wynik Docling'
    )
    parser.add_argument(
        '--resume',
        action='store_true',
        help='Wznow z surowych wynikow w katalogach debug',
    )
    parser.add_argument(
        '--export',
        choices=['tables', 'wibid'],
        default='tables',
        help='Format XLSX. Eksport stawek WIBID/WIBOR wymaga wyboru wibid.',
    )
    args = parser.parse_args()
    export_workbook = write_excel
    if args.export == 'wibid':
        from pdf_tools.conversion.wibid_export import write_wibid

        export_workbook = write_wibid
    logging.basicConfig(level=logging.INFO, format='%(levelname)s %(message)s')
    files = find_inputs(args.input)
    if not files:
        parser.error(f'Brak plikow PDF w: {args.input}. Umiesc skany w folderze data.')
    languages = [x.strip() for x in args.languages.split('+')]
    if not all(languages):
        parser.error('Nieprawidlowe --languages; przyklad: pol+eng')
    args.languages = '+'.join(languages)
    if args.engine == 'tesseract':
        executable = find_tesseract()
        if not executable:
            parser.error(
                'Brak tesseract w PATH. Zainstaluj go z pol+eng lub uzyj --engine easyocr'
            )
        try:
            installed = tesseract_languages(executable)
        except (OSError, subprocess.CalledProcessError) as exc:
            parser.error(f'Nie mozna odczytac jezykow Tesseract: {exc}')
        missing = set(args.languages.split('+')) - installed
        if missing:
            parser.error('Brak jezykow Tesseract: ' + ', '.join(sorted(missing)))
    args.output.mkdir(parents=True, exist_ok=True)
    LOG.info('Inicjalizacja OCR (%s), liczba plikow PDF: %d', args.engine, len(files))
    try:
        converter = make_converter(args.engine, args.languages)
    except ImportError as exc:
        parser.error(
            f'Brak zaleznosci: {exc}. Zainstaluj requirements.txt i opcjonalnie easyocr.'
        )
    failed = False
    for source in files:
        target = args.output / (source.stem + '.xlsx')
        sidecar = target.with_suffix('.json')
        if target.exists() or sidecar.exists():
            LOG.error('Wynik juz istnieje: %s. Wybierz inny folder wyjsciowy.', target)
            failed = True
            continue
        try:
            LOG.info('Przetwarzanie: %s', source.name)
            report = extract(source, converter, args)
            sidecar.write_text(
                json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8'
            )
            export_workbook(report, target)
            LOG.info('Zapisano %s (%d tabel)', target, len(report['tables']))
            failed |= report_failed(report)
        except Exception:
            LOG.exception('Nie udalo sie przetworzyc %s', source)
            failed = True
    return 1 if failed else 0


if __name__ == '__main__':
    raise SystemExit(main())
