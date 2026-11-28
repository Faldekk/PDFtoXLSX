"""Download the public GPW Benchmark table and export daily 2026 ON rates."""

import argparse
import csv
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from decimal import Decimal
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from pdf_tools.paths import ROOT

URL = 'https://gpwbenchmark.pl/dane-opoznione'
HEADERS = ['Data', 'WIBID ON', 'WIBOR ON']


def scrape():
    response = requests.get(URL, timeout=45)
    response.raise_for_status()
    soup = BeautifulSoup(response.content, 'html.parser')
    candidates = [
        t
        for t in soup.find_all('table')
        if 'Data/Termin' in t.get_text() and 'WIBID' in t.get_text()
    ]
    if len(candidates) != 1:
        raise ValueError('Nie rozpoznano jednoznacznie tabeli GPW')
    rows = candidates[0].find_all('tr')
    groups = rows[0].find_all(['td', 'th'])
    assert [c.get_text(' ', strip=True) for c in groups] == ['', 'WIBID', 'WIBOR']
    assert (
        int(groups[1].get('colspan', 1)) == 5 and int(groups[2].get('colspan', 1)) == 6
    )
    labels = [c.get_text(' ', strip=True) for c in rows[1].find_all(['th', 'td'])]
    assert labels == [
        'Data/Termin',
        'ON',
        '1M',
        '3M',
        '6M',
        'SW',
        'ON',
        '1M',
        '3M',
        '6M',
        '1Y',
        'SW',
    ]
    values = []
    unpublished = []
    for row in rows[2:]:
        cells = [c.get_text(' ', strip=True) for c in row.find_all(['th', 'td'])]
        if not cells:
            continue
        if len(cells) != 12:
            raise ValueError(f'Nieoczekiwana liczba kolumn: {cells}')
        date = datetime.strptime(cells[0], '%Y-%m-%d')
        if date.year != 2026:
            raise ValueError(f'Nieoczekiwany rok {date}')
        bid, offer = cells[1], cells[6]
        if bid == '-' and offer == '-':
            unpublished.append(cells[0])
            continue
        if '-' in (bid, offer):
            raise ValueError(f'Niepelna para ON: {cells}')
        values.append(
            (
                date,
                float(Decimal(bid.replace(',', '.'))),
                float(Decimal(offer.replace(',', '.'))),
            )
        )
    values.sort()
    assert values and len({r[0] for r in values}) == len(values)
    assert values[0][0] == datetime(2026, 1, 2) and values[-1][0] == datetime(
        2026, 9, 30
    )
    assert all(r[0] < datetime(2026, 10, 1) for r in values)
    assert all(
        datetime.strptime(d, '%Y-%m-%d') >= datetime(2026, 10, 1) for d in unpublished
    )
    assert values[-1][1:] == (3.24, 3.53)
    return values, unpublished, response.content


def format_sheet(sheet):
    sheet.freeze_panes = 'B2'
    sheet.auto_filter.ref = sheet.dimensions
    for c in sheet[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='147FA0')
    for col in 'ABC':
        sheet.column_dimensions[col].width = 18
    for row in sheet.iter_rows(min_row=2):
        row[0].number_format = 'yyyy-mm-dd'
        for c in row[1:]:
            c.number_format = '0.00'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('-o', '--output', type=Path, default=ROOT / 'end_product')
    parser.add_argument('--base', type=Path)
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    values, unpublished, html = scrape()
    target = args.output / 'WIBID_WIBOR_ON_2026.xlsx'
    csv_path = target.with_suffix('.csv')
    for path in (target, csv_path):
        if path.exists():
            raise FileExistsError(path)
    w = Workbook()
    s = w.active
    s.title = 'Stawki'
    s.append(HEADERS)
    for r in values:
        s.append(r)
    format_sheet(s)
    w.save(target)
    w.close()
    with csv_path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.writer(f, delimiter=';')
        writer.writerow(HEADERS)
        writer.writerows(
            (
                d.strftime('%Y-%m-%d'),
                f'{b:.2f}'.replace('.', ','),
                f'{a:.2f}'.replace('.', ','),
            )
            for d, b, a in values
        )
    result = {
        'source': URL,
        'downloaded_at_utc': datetime.now(timezone.utc).isoformat(),
        'source_sha256': hashlib.sha256(html).hexdigest(),
        'rows_2026': len(values),
        'first_date': values[0][0].strftime('%Y-%m-%d'),
        'last_date': values[-1][0].strftime('%Y-%m-%d'),
        'excluded_dates_without_ON': unpublished,
        'xlsx': str(target.resolve()),
        'csv': str(csv_path.resolve()),
    }
    if args.base:
        base = load_workbook(args.base)
        assert base.sheetnames == ['Stawki']
        s = base['Stawki']
        assert list(next(s.values)) == HEADERS and s.max_column == 3
        before = list(s.iter_rows(min_row=2, values_only=True))
        assert before[-1][0] == datetime(2025, 12, 31)
        for row in values:
            s.append(row)
        format_sheet(s)
        combined = args.output / 'WIBID_WIBOR_2014_2026_FINAL.xlsx'
        if combined.exists():
            raise FileExistsError(combined)
        base.save(combined)
        base.close()
        check = load_workbook(combined, read_only=True)
        actual = list(check['Stawki'].iter_rows(min_row=2, values_only=True))
        check.close()
        assert actual == before + values
        assert len({r[0] for r in actual}) == len(actual)
        result['combined_xlsx'] = str(combined.resolve())
        result['combined_rows'] = len(actual)
    check = load_workbook(target, read_only=True)
    assert list(check['Stawki'].iter_rows(min_row=2, values_only=True)) == values
    check.close()
    (args.output / 'gpw_2026_source.html').write_bytes(html)
    (args.output / 'gpw_2026_metadata.json').write_text(
        json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8'
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
