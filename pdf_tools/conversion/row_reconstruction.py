"""Reconstruct table rows from independent OCR boxes anchored to actual dates."""

import re
from statistics import median
from datetime import datetime

DATE = re.compile(r'^\d{4}-\d{2}-\d{2}$')
NUMBER = re.compile(r'^-?[\d.,]+$')


def bounds(cell, height):
    rect = cell['rect']
    xs = [rect[f'r_x{i}'] for i in range(4)]
    ys = [rect[f'r_y{i}'] for i in range(4)]
    if rect.get('coord_origin') == 'BOTTOMLEFT':
        ys = [height - y for y in ys]
    return min(xs), min(ys), max(xs), max(ys)


def reconstruct(raw, page_no, height):
    boxes = []
    for c in raw:
        x0, y0, x1, y1 = bounds(c, height)
        boxes.append(
            {
                **c,
                'text': c['text'].strip(),
                'x': (x0 + x1) / 2,
                'y': (y0 + y1) / 2,
                'bbox': {'l': x0, 't': y0, 'r': x1, 'b': y1, 'coord_origin': 'TOPLEFT'},
            }
        )
    dates = [c for c in boxes if DATE.fullmatch(c['text'])]
    if not dates:
        if any(re.search(r'\d', c['text']) for c in boxes):
            raise ValueError(
                'Strona zawiera liczby, ale OCR nie odczytal dat; nie pomijam jej'
            )
        return None, []
    for c in dates:
        datetime.strptime(c['text'], '%Y-%m-%d')
    date_x = median(c['x'] for c in dates)
    dates = [c for c in dates if abs(c['x'] - date_x) < 10]
    dates.sort(key=lambda c: c['y'])
    if len({c['text'] for c in dates}) != len(dates):
        raise ValueError('Powtorzone daty na stronie')
    gaps = [b['y'] - a['y'] for a, b in zip(dates, dates[1:])]
    spacing = median(gaps) if gaps else 12
    numbers = [
        c
        for c in boxes
        if NUMBER.fullmatch(c['text'])
        and c['x'] > date_x + 20
        and dates[0]['y'] - spacing * 0.48 <= c['y'] <= dates[-1]['y'] + spacing * 0.48
    ]
    clusters = []
    for c in sorted(numbers, key=lambda c: c['x']):
        if not clusters or c['x'] - median(x['x'] for x in clusters[-1]) > 9:
            clusters.append([c])
        else:
            clusters[-1].append(c)
    support = min(3, max(1, int(len(dates) * 0.25)))
    discarded = [c for group in clusters if len(group) < support for c in group]
    clusters = [group for group in clusters if len(group) >= support]
    centers = [median(c['x'] for c in group) for group in clusters]
    if len(centers) not in (16, 18):
        raise ValueError(f'OCR: {len(centers)} kolumn stawek zamiast 16/18')
    gaps = [b['y'] - a['y'] for a, b in zip(dates, dates[1:])]
    spacing = median(gaps) if gaps else 12
    if gaps and min(gaps) < spacing * 0.6:
        raise ValueError('Daty nakladaja sie w pionie')
    terms = (
        ('ON', 'TN', 'SW', '2W', '1M', '3M', '6M', '9M', '1Y')
        if len(centers) == 18
        else ('ON', 'TN', 'SW', '2W', '1M', '3M', '6M', '1Y')
    )
    headers = ['Data'] + [
        f'{kind} {term}' for term in terms for kind in ('WIBID', 'WIBOR')
    ]
    cells = [
        {'row': 0, 'col': i, 'row_end': 1, 'col_end': i + 1, 'text': h, 'header': True}
        for i, h in enumerate(headers)
    ]
    slots = {}
    warnings = [
        [
            page_no,
            '',
            '',
            f'Odrzucony odosobniony znak poza kolumnami: {c["text"]}; x={c["x"]:.2f}',
        ]
        for c in discarded
    ]
    for c in numbers:
        row = min(range(len(dates)), key=lambda r: abs(c['y'] - dates[r]['y']))
        if abs(c['y'] - dates[row]['y']) > spacing * 0.48:
            warnings.append(
                [
                    page_no,
                    '',
                    '',
                    f'Nieprzypisana wartosc OCR: {c["text"]}; y={c["y"]:.2f}',
                ]
            )
            continue
        col = min(range(len(centers)), key=lambda i: abs(c['x'] - centers[i])) + 1
        slots.setdefault((row, col), []).append(c)
    for r, date in enumerate(dates, 1):
        cells.append(
            {
                'row': r,
                'col': 0,
                'row_end': r + 1,
                'col_end': 1,
                'text': date['text'],
                'header': False,
                'bbox': date['bbox'],
            }
        )
        for col in range(1, len(headers)):
            found = slots.get((r - 1, col), [])
            item = {
                'row': r,
                'col': col,
                'row_end': r + 1,
                'col_end': col + 1,
                'header': False,
                'text': ' '.join(c['text'] for c in found),
            }
            if len(found) == 1:
                item.update(
                    bbox=found[0]['bbox'], ocr_confidence=found[0].get('confidence')
                )
                if found[0].get('confidence', 1) < 0.95:
                    item['review_reason'] = (
                        'Niska pewnosc OCR (<0.95); porownaj ze skanem'
                    )
            else:
                item['review_reason'] = (
                    f'OCR: {len(found)} odczytow w komorce; wymaga sprawdzenia skanu'
                )
            cells.append(item)
    return {
        'page': page_no,
        'rows': len(dates) + 1,
        'cols': len(headers),
        'cells': cells,
    }, warnings
