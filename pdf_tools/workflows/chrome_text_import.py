"""Import text copied from Chrome PDF OCR without silently shifting columns."""

import argparse
import json
import re
from datetime import datetime
from pathlib import Path
from pdf_tools.conversion.wibid_export import write_wibid

HEADERS = ['Data'] + [
    f'{kind} {term}'
    for term in ('ON', 'TN', 'SW', '2W', '1M', '3M', '6M', '9M', '1Y')
    for kind in ('WIBID', 'WIBOR')
]


def parse_chrome_text(text):
    matches = list(re.finditer(r'(?<!\d)\d{4}-\d{2}-\d{2}(?!\d)', text))
    if not matches:
        raise ValueError('Brak dat ISO w skopiowanym tekscie')
    cells = [
        {'row': 0, 'col': c, 'text': h, 'header': True} for c, h in enumerate(HEADERS)
    ]
    issues = []
    for row, match in enumerate(matches, 1):
        date = match.group()
        datetime.strptime(date, '%Y-%m-%d')
        end = matches[row].start() if row < len(matches) else len(text)
        raw = text[match.end() : end].strip()
        tokens = raw.split()
        valid = len(tokens) == 18 and all(
            re.fullmatch(r'-?\d{1,2}[.,]\d{2}', t) for t in tokens
        )
        cells.append({'row': row, 'col': 0, 'text': date, 'header': False})
        if not valid:
            issues.append(
                {
                    'date': date,
                    'count': len(tokens),
                    'raw': raw,
                    'reason': 'Oczekiwano 18 stawek; caly wiersz pozostawiono pusty, aby nie przesunac kolumn',
                }
            )
        for col in range(1, 19):
            cell = {
                'row': row,
                'col': col,
                'text': tokens[col - 1] if valid else '',
                'header': False,
            }
            if not valid:
                cell['review_reason'] = (
                    f'Niepelny wiersz z Chrome: {len(tokens)}/18 stawek. Surowy tekst w arkuszu Import Chrome.'
                )
            cells.append(cell)
    return {
        'schema_version': 1,
        'source': 'WIBID_WIBOR: tekst skopiowany z Chrome przez uzytkownika',
        'settings': {'method': 'chrome_text_import', 'header_schema': HEADERS},
        'pages': [],
        'tables': [{'page': 1, 'rows': len(matches) + 1, 'cols': 19, 'cells': cells}],
        'warnings': [],
        'import_issues': issues,
        'raw_text': text,
    }


def convert(source, target):
    from openpyxl import load_workbook

    report = parse_chrome_text(source.read_text(encoding='utf-8-sig'))
    if target.exists() or target.with_suffix('.json').exists():
        raise FileExistsError('Plik wynikowy istnieje; wybierz nowa nazwe')
    target.parent.mkdir(parents=True, exist_ok=True)
    summary = write_wibid(report, target)
    wb = load_workbook(target)
    ws = wb.create_sheet('Import Chrome')
    ws.append(['Data', 'Liczba stawek', 'Surowy tekst niepelnego wiersza', 'Powod'])
    for issue in report['import_issues']:
        ws.append([issue['date'], issue['count'], issue['raw'], issue['reason']])
    for col, width in [('A', 16), ('B', 18), ('C', 110), ('D', 80)]:
        ws.column_dimensions[col].width = width
    from openpyxl.styles import Alignment

    for row in ws:
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            if isinstance(cell.value, str):
                cell.data_type = 's'
    wb.save(target)
    wb.close()
    target.with_suffix('.json').write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8'
    )
    return summary


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path)
    parser.add_argument('-o', '--output', type=Path, required=True)
    args = parser.parse_args()
    print(json.dumps(convert(args.input, args.output), ensure_ascii=False))
