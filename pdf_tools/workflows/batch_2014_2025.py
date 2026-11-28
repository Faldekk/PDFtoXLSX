"""Batch 2014-2025 -> one workbook, with source provenance and explicit completeness."""

import json
import logging
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from pdf_tools.conversion.pdf2xlsx import extract, make_converter
from pdf_tools.paths import ROOT
from pdf_tools.conversion.wibid_export import build_series

YEARS = list(range(2014, 2026))
HEADERS = ['Data'] + [
    f'{kind} {term}'
    for term in ('ON', 'TN', 'SW', '2W', '1M', '3M', '6M', '9M', '1Y')
    for kind in ('WIBID', 'WIBOR')
]
OUT = ROOT / 'end_product'
WORK = OUT / 'ocr_2014_2025'
TARGET = OUT / 'WIBID_WIBOR_2014_2025.xlsx'


def save_combined(reports, complete=False):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Stawki'
    ws.append(HEADERS + ['Plik zrodlowy', 'Strona PDF'])
    check = wb.create_sheet('Kontrola')
    check.append(
        [
            'Rok',
            'Strona PDF',
            'Wiersz Stawki',
            'Kolumna',
            'Odczyt',
            'Drugi OCR',
            'Uwaga',
        ]
    )
    status = wb.create_sheet('Zakres')
    status.append(['Stan', 'ZAKONCZONO' if complete else 'W TRAKCIE - WYNIK NIEPELNY'])
    status.append(['Zakres docelowy', '2014-2025'])
    status.append(['Lata zapisane', ', '.join(str(y) for y in sorted(reports))])
    status.append(
        ['Rok', 'Daty', 'Pierwsza data', 'Ostatnia data', 'Brakujace kolumny w zrodle']
    )
    seen = set()
    for year, report in sorted(reports.items()):
        headers, rows, issues = build_series(report)
        mapping = {name: i for i, name in enumerate(headers)}
        missing = [h for h in HEADERS if h not in mapping]
        date_pages = {}
        for table in report['tables']:
            for c in table['cells']:
                if c['col'] == 0:
                    date_pages[c['text'].strip()] = table['page']
        first_output_row = ws.max_row + 1
        for offset, values in enumerate(rows):
            current_row = first_output_row + offset
            date = values[0]
            if not isinstance(date, datetime) or date.year != year:
                raise ValueError(f'{year}: nieprawidlowa data {date!r}')
            if date in seen:
                raise ValueError(f'Powtorzona data: {date}')
            seen.add(date)
            row = [values[mapping[h]] if h in mapping else None for h in HEADERS]
            page = date_pages.get(date.strftime('%Y-%m-%d'))
            ws.append(row + [Path(report['source']).name, page])
            for idx in range(2, 20):
                if isinstance(ws.cell(current_row, idx).value, str):
                    ws.cell(current_row, idx).fill = PatternFill(
                        'solid', fgColor='FFF2CC'
                    )
            for bid in range(2, 20, 2):
                a, b = (
                    ws.cell(current_row, bid).value,
                    ws.cell(current_row, bid + 1).value,
                )
                if (
                    isinstance(a, (int, float))
                    and isinstance(b, (int, float))
                    and a > b
                ):
                    check.append(
                        [
                            year,
                            page,
                            current_row,
                            HEADERS[bid - 1],
                            a,
                            b,
                            'WIBID > WIBOR; sprawdz ze skanem',
                        ]
                    )
                    ws.cell(current_row, bid).fill = PatternFill(
                        'solid', fgColor='FFF2CC'
                    )
                    ws.cell(current_row, bid + 1).fill = PatternFill(
                        'solid', fgColor='FFF2CC'
                    )
        for issue in issues:
            page, row, col, raw, second, reason = issue
            excel_row = first_output_row + row - 2
            check.append([year, page, excel_row, col, raw, second, reason])
            ws.cell(excel_row, HEADERS.index(col) + 1).fill = PatternFill(
                'solid', fgColor='FFF2CC'
            )
        for warning in report['warnings']:
            check.append([year, warning[0], '', '', '', '', warning[3]])
        dates = [r[0] for r in rows]
        status.append([year, len(dates), min(dates), max(dates), ', '.join(missing)])
        if len(dates) < 200:
            check.append(
                [
                    year,
                    '',
                    '',
                    '',
                    '',
                    '',
                    'Mniej niz 200 dat: sprawdz kompletnosc rocznika',
                ]
            )
    ws.freeze_panes = 'B2'
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor='147FA0')
        cell.font = Font(bold=True, color='FFFFFF')
    ws.row_dimensions[1].height = 32
    ws.column_dimensions['A'].width = 15
    for col in range(2, 20):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.column_dimensions['T'].width = 48
    ws.column_dimensions['U'].width = 14
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = 'yyyy-mm-dd'
        for c in row[1:19]:
            c.number_format = '0.00'
    for sheet in (check, status):
        for col in range(1, sheet.max_column + 1):
            sheet.column_dimensions[get_column_letter(col)].width = (
                22 if col < sheet.max_column else 90
            )
        sheet.freeze_panes = 'A2'
    for sheet in wb:
        for row in sheet:
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical='top')
                if isinstance(c.value, str):
                    c.data_type = 's'
                if isinstance(c.value, datetime):
                    c.number_format = 'yyyy-mm-dd'
    staged = TARGET.with_suffix('.working.xlsx')
    wb.save(staged)
    wb.close()
    # Validate the saved artifact before replacing the previous checkpoint.
    verified = load_workbook(staged, read_only=True)
    assert verified['Stawki'].max_row - 1 == len(seen)
    assert [c.value for c in verified['Stawki'][1]][:19] == HEADERS
    verified.close()
    staged.replace(TARGET)
    (OUT / 'status_2014_2025.json').write_text(
        json.dumps(
            {
                'complete': complete,
                'years': sorted(reports),
                'rows': len(seen),
                'target': str(TARGET),
            },
            indent=2,
        ),
        encoding='utf-8',
    )
    logging.info(
        'ZAPISANO JEDEN XLSX: %d lat, %d dat, complete=%s',
        len(reports),
        len(seen),
        complete,
    )


def main():
    import argparse

    parser = argparse.ArgumentParser()
    parser.add_argument('--table-model', choices=['v1', 'v2'], default='v2')
    args = parser.parse_args()
    logging.basicConfig(
        level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s'
    )
    OUT.mkdir(exist_ok=True)
    WORK.mkdir(exist_ok=True)
    converter = make_converter('rapidocr', 'eng')
    if args.table_model == 'v2':
        from docling.datamodel.base_models import InputFormat
        from docling.datamodel.pipeline_options import TableStructureV2Options

        converter.format_to_options[
            InputFormat.PDF
        ].pipeline_options.table_structure_options = TableStructureV2Options()
    reports = {}
    for year in YEARS:
        source = ROOT / 'data' / f'WIBID_WIBOR_stawki_referencyjne_{year}.pdf'
        cached = WORK / f'{year}.json'
        if cached.exists():
            report = json.loads(cached.read_text(encoding='utf-8'))
        else:
            settings = SimpleNamespace(
                engine='rapidocr',
                languages='eng',
                dpi=300,
                preprocess='gentle',
                output=WORK,
                debug=True,
                resume=True,
            )
            report = extract(source, converter, settings)
            cached.write_text(
                json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8'
            )
        if any(
            str(w[3]).startswith(('BLAD STRONY', 'Niepelna konwersja'))
            for w in report['warnings']
        ):
            raise RuntimeError(f'{year}: bledy konwersji. Dane zachowane w {cached}')
        reports[year] = report
        save_combined(reports, complete=len(reports) == len(YEARS))
    logging.info('GOTOWE: %s', TARGET)


if __name__ == '__main__':
    main()
