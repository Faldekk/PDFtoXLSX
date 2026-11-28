"""Resume batch with date-anchored OCR, bypassing learned table row merging."""

import json
import logging
import tempfile
from pathlib import Path
from PIL import Image
import pypdfium2 as pdfium
from pdf_tools.conversion.pdf2xlsx import make_converter, prepare
from pdf_tools.paths import ROOT
from pdf_tools.conversion.row_reconstruction import reconstruct
from pdf_tools.workflows.batch_2014_2025 import save_combined, YEARS, OUT

WORK = OUT / 'date_rows_2014_2025'


def process(source, converter):
    folder = WORK / source.stem
    folder.mkdir(parents=True, exist_ok=True)
    report = {
        'schema_version': 2,
        'source': str(source),
        'settings': {'method': 'date_anchored_raw_ocr'},
        'tables': [],
        'pages': [],
        'warnings': [],
    }
    pdf = pdfium.PdfDocument(source)
    try:
        for index in range(len(pdf)):
            page_no = index + 1
            cached = folder / f'page_{page_no:04d}.json'
            image_path = folder / f'page_{page_no:04d}.png'
            logging.info('%s strona %d/%d', source.stem, page_no, len(pdf))
            if cached.exists():
                record = json.loads(cached.read_text(encoding='utf-8'))
            else:
                old = OUT / 'ocr_2014_2025' / (source.stem + '_debug') / image_path.name
                if old.exists():
                    image = Image.open(old).convert('RGB')
                else:
                    page = pdf[index]
                    bitmap = page.render(scale=300 / 72)
                    try:
                        image, _ = prepare(bitmap.to_pil().copy(), 'gentle')
                    finally:
                        bitmap.close()
                        page.close()
                image.save(image_path)
                with tempfile.TemporaryDirectory(prefix='dated-ocr-') as tmp:
                    path = Path(tmp) / 'page.pdf'
                    image.save(path, 'PDF', resolution=300)
                    result = converter.convert(path)
                    status = str(getattr(result.status, 'value', result.status))
                    if status != 'success':
                        raise RuntimeError(f'{source.name} strona {page_no}: {status}')
                    raw = [c.model_dump(mode='json') for c in result.pages[0].cells]
                    record = {
                        'height': result.pages[0].size.height,
                        'raw': raw,
                        'source_page': page_no,
                    }
                    cached.write_text(
                        json.dumps(record, ensure_ascii=False, indent=2),
                        encoding='utf-8',
                    )
            table, warnings = reconstruct(record['raw'], page_no, record['height'])
            report['warnings'].extend(warnings)
            if table:
                report['tables'].append(table)
                logging.info(
                    'WERYFIKACJA: %d dat, %d kolumn stawek',
                    table['rows'] - 1,
                    table['cols'] - 1,
                )
            else:
                report['warnings'].append(
                    [page_no, '', '', 'Pusta strona: brak dat i liczb']
                )
            report['pages'].append({'page': page_no, 'ocr_boxes': len(record['raw'])})
    finally:
        pdf.close()
    return report


def main():
    logging.basicConfig(
        level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s'
    )
    WORK.mkdir(parents=True, exist_ok=True)
    from docling.datamodel.base_models import InputFormat

    converter = make_converter('rapidocr', 'eng')
    options = converter.format_to_options[InputFormat.PDF].pipeline_options
    options.do_table_structure = False
    options.generate_parsed_pages = True
    reports = {}
    for year in YEARS:
        source = ROOT / 'data' / f'WIBID_WIBOR_stawki_referencyjne_{year}.pdf'
        saved = WORK / f'{year}.json'
        if saved.exists():
            reports[year] = json.loads(saved.read_text(encoding='utf-8'))
            logging.info('Wznowiono gotowy rocznik %d', year)
            continue
        report = process(source, converter)
        (WORK / f'{year}.json').write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8'
        )
        reports[year] = report
        save_combined(reports, complete=len(reports) == len(YEARS))
    save_combined(reports, complete=True)
    logging.info('GOTOWE: wszystkie lata 2014-2025')


if __name__ == '__main__':
    try:
        main()
    except Exception:
        logging.exception(
            'KONWERSJA ZATRZYMANA: dane stron zachowane; nie oznaczono wyniku jako kompletnego'
        )
        raise
