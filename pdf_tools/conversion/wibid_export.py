"""Export WIBID/WIBOR pages as one dated series with explicit column names."""

import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def date_value(text):
    for pattern in ('%Y-%m-%d', '%d.%m.%Y'):
        try:
            return datetime.strptime(text.strip(), pattern)
        except ValueError:
            pass
    return None


def column_headers(cols):
    if cols not in (17, 19):
        raise ValueError(f'Nieobslugiwany uklad tabeli: {cols} kolumn')
    terms = (
        ('ON', 'TN', 'SW', '2W', '1M', '3M', '6M', '9M', '1Y')
        if cols == 19
        else ('ON', 'TN', 'SW', '2W', '1M', '3M', '6M', '1Y')
    )
    return ['Data'] + [
        f'{kind} {term}' for term in terms for kind in ('WIBID', 'WIBOR')
    ]


def build_series(report):
    tables = report['tables']
    if not tables:
        raise ValueError('Brak tabel do eksportu')
    headers = column_headers(max(t['cols'] for t in tables))
    series, issues = [], []
    seen = set()
    for table in tables:
        local_headers = column_headers(table['cols'])
        rows = defaultdict(dict)
        for cell in table['cells']:
            if cell['col'] in rows[cell['row']]:
                raise ValueError('Nakladajace sie komorki w tabeli')
            rows[cell['row']][cell['col']] = cell
        for row_no, mapping in sorted(rows.items()):
            raw_date = mapping.get(0, {}).get('text', '').strip()
            is_heading = (
                row_no == 0
                and (raw_date == 'Data' or not raw_date)
                and any(
                    'WIBID' in c.get('text', '') or 'WIBOR' in c.get('text', '')
                    for c in mapping.values()
                )
            )
            if is_heading:
                continue
            date = date_value(raw_date)
            values = [None] * len(headers)
            values[0] = date or raw_date
            excel_row = len(series) + 2
            if date is None:
                issues.append(
                    [
                        table['page'],
                        excel_row,
                        'Data',
                        raw_date,
                        '',
                        'Nieodczytana lub nieprawidlowa data',
                    ]
                )
            elif date in seen:
                issues.append(
                    [table['page'], excel_row, 'Data', raw_date, '', 'Powtorzona data']
                )
            elif (
                series and isinstance(series[-1][0], datetime) and date <= series[-1][0]
            ):
                issues.append(
                    [
                        table['page'],
                        excel_row,
                        'Data',
                        raw_date,
                        '',
                        'Daty poza kolejnoscia',
                    ]
                )
            if date:
                seen.add(date)
            for col in range(1, table['cols']):
                cell = mapping.get(col, {})
                raw = cell.get('text', '').strip()
                if cell.get('verified_blank'):
                    values[headers.index(local_headers[col])] = None
                    continue
                value_text = cell.get('verified_text', raw).replace(',', '.')
                valid = bool(re.fullmatch(r'-?\d{1,2}\.\d{2}', value_text))
                name = local_headers[col]
                values[headers.index(name)] = float(value_text) if valid else raw
                reason = cell.get('review_reason', '')
                if not valid:
                    reason = (
                        reason + '; ' if reason else ''
                    ) + 'Niepelny odczyt stawki; wymaga sprawdzenia skanu'
                if reason:
                    issues.append(
                        [
                            table['page'],
                            excel_row,
                            name,
                            raw,
                            cell.get('second_ocr', ''),
                            reason,
                        ]
                    )
            series.append(values)
    return headers, series, issues


def write_wibid(report, target):
    headers, rows, issues = build_series(report)
    wb = Workbook()
    ws = wb.active
    ws.title = 'Stawki'
    ws.append(headers)
    for values in rows:
        ws.append(values)
    ws.freeze_panes = 'B2'
    ws.auto_filter.ref = ws.dimensions
    ws.column_dimensions['A'].width = 15
    for col in range(2, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 15
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor='147FA0')
        cell.font = Font(color='FFFFFF', bold=True)
        cell.alignment = Alignment(wrap_text=True)
    ws.row_dimensions[1].height = 32
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = 'yyyy-mm-dd'
        for cell in row[1:]:
            cell.number_format = '0.00'
    check = wb.create_sheet('Kontrola')
    check.append(
        [
            'Strona PDF',
            'Wiersz Stawki',
            'Kolumna',
            'Odczyt pierwotny',
            'Drugi OCR',
            'Uwaga',
        ]
    )
    for issue in issues:
        check.append(issue)
        column = headers.index(issue[2]) + 1
        ws.cell(issue[1], column).fill = PatternFill('solid', fgColor='FFF2CC')
    for warning in report['warnings']:
        check.append([warning[0], '', '', '', '', warning[3]])
    check.append(
        [
            '',
            '',
            '',
            '',
            '',
            'Brak oznaczenia nie jest gwarancja poprawnosci OCR; porownaj ze skanem.',
        ]
    )
    for col, width in zip('ABCDEF', (14, 18, 22, 24, 24, 90)):
        check.column_dimensions[col].width = width
    check.freeze_panes = 'A2'
    check.auto_filter.ref = check.dimensions
    for sheet in wb:
        for row in sheet:
            for cell in row:
                if isinstance(cell.value, str):
                    cell.data_type = 's'
                cell.alignment = Alignment(vertical='top', wrap_text=True)
    target = Path(target)
    if target.exists():
        raise FileExistsError(target)
    wb.save(target)
    wb.close()
    return {'rows': len(rows), 'columns': len(headers), 'flagged_cells': len(issues)}
