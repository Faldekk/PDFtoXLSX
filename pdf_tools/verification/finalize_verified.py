"""Apply source-verified corrections, write final master, and validate its content."""

import json
from pathlib import Path
from datetime import datetime
from collections import Counter
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pdf_tools.workflows.batch_2014_2025 import (
    OUT,
    YEARS,
    HEADERS,
    TARGET,
    save_combined,
)
from pdf_tools.workflows.batch_date_rows import WORK
from pdf_tools.conversion.wibid_export import build_series, column_headers


def main():
    status = json.loads((OUT / 'status_2014_2025.json').read_text())
    if not status.get('second_ocr_review_complete'):
        raise RuntimeError('Konwersja lub kontrola drugim OCR jeszcze trwa')
    reports = {
        year: json.loads((WORK / f'{year}_reviewed.json').read_text(encoding='utf-8'))
        for year in YEARS
    }
    manual = json.loads((OUT / 'manual_verifications.json').read_text(encoding='utf-8'))
    corrections = []
    for item in manual:
        report = reports[item['year']]
        source_table = next(t for t in report['tables'] if t['page'] == item['page'])
        target_row = (
            next(
                c['row']
                for c in source_table['cells']
                if c['col'] == 0 and c['text'] == item['date']
            )
            if item.get('date')
            else item['row']
        )
        matches = [
            c
            for c in source_table['cells']
            if c['row'] == target_row and c['col'] == item['col']
        ]
        if len(matches) != 1:
            raise ValueError(f'Nieaktualna korekta: {item}')
        c = matches[0]
        if item.get('verified_blank'):
            c['verified_blank'] = True
        else:
            c['verified_text'] = item['verified_text']
        c['verification'] = item['verification']
        c.pop('review_reason', None)
        if item.get('verified_blank') or item['primary'].replace(',', '.') != item[
            'verified_text'
        ].replace(',', '.'):
            table = next(t for t in report['tables'] if t['page'] == item['page'])
            date = next(
                x['text']
                for x in table['cells']
                if x['row'] == target_row and x['col'] == 0
            )
            labels = column_headers(table['cols'])
            corrections.append(
                [
                    item['year'],
                    date,
                    labels[item['col']],
                    item['primary'],
                    (
                        'Brak stawki (-)'
                        if item.get('verified_blank')
                        else item['verified_text']
                    ),
                    item['page'],
                    'Sprawdzono wizualnie na wycinku strony PDF',
                ]
            )
    for date_fix in json.loads(
        (OUT / 'date_corrections.json').read_text(encoding='utf-8')
    ):
        date = date_fix['verified_text']
        corrections.append(
            [
                int(date[:4]),
                date,
                'Data',
                date_fix['primary'],
                date,
                int(Path(date_fix['path']).stem.split('_')[-1]),
                'Data sprawdzona wizualnie na skanie',
            ]
        )
    save_combined(reports, complete=True)
    wb = load_workbook(TARGET)
    audit = wb.create_sheet('Korekty')
    audit.append(
        [
            'Rok',
            'Data',
            'Kolumna',
            'Odczyt OCR',
            'Po sprawdzeniu skanu',
            'Strona PDF',
            'Metoda',
        ]
    )
    for row in corrections:
        audit.append(row)
    for c in audit[1]:
        c.fill = PatternFill('solid', fgColor='147FA0')
        c.font = Font(color='FFFFFF', bold=True)
    for col, width in [
        ('A', 10),
        ('B', 16),
        ('C', 20),
        ('D', 20),
        ('E', 24),
        ('F', 14),
        ('G', 65),
    ]:
        audit.column_dimensions[col].width = width
    for row in audit:
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if isinstance(c.value, str):
                c.data_type = 's'
    audit.freeze_panes = 'A2'
    wb['Zakres'].append(['Komorki sprawdzone wizualnie', len(manual)])
    wb['Zakres'].append(['Poprawione odczyty', len(corrections)])
    wb['Zakres'].append(
        ['Kontrola', 'Niepewne lub niekompletne odczyty pozostaja w arkuszu Kontrola.']
    )
    staged = TARGET.with_suffix('.final.xlsx')
    wb.save(staged)
    wb.close()
    checked = load_workbook(staged, read_only=True)
    sheet = checked['Stawki']
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    dates = [r[0] for r in rows]
    assert all(isinstance(d, datetime) and 2014 <= d.year <= 2025 for d in dates)
    assert len(dates) == len(set(dates))
    assert all(a < b for a, b in zip(dates, dates[1:]))
    assert set(d.year for d in dates) == set(YEARS)
    assert [c.value for c in sheet[1]][:19] == HEADERS
    bad_rates = [
        (r[0], HEADERS[i], v)
        for r in rows
        for i, v in enumerate(r[:19])
        if i > 0 and v is not None and not isinstance(v, (int, float))
    ]
    unresolved = []
    for year, report in reports.items():
        _, _, issues = build_series(report)
        unresolved.extend({'year': year, 'issue': x} for x in issues)
    summary = {
        'complete': True,
        'years': YEARS,
        'rows': len(rows),
        'rows_by_year': dict(Counter(d.year for d in dates)),
        'second_ocr_review_complete': True,
        'visual_checks': len(manual),
        'corrections': len(corrections),
        'unresolved_cells': len(unresolved),
        'non_numeric_rates': len(bad_rates),
        'target': str(TARGET),
    }
    checked.close()
    staged.replace(TARGET)
    (OUT / 'status_2014_2025.json').write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8'
    )
    (OUT / 'unresolved_cells.json').write_text(
        json.dumps(unresolved, ensure_ascii=False, indent=2), encoding='utf-8'
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
