"""Independent second-engine check of every historical date and ON value."""

import csv
import io
import json
import re
import subprocess
import tempfile
import time
from pathlib import Path
from statistics import median
from datetime import datetime
import cv2
import numpy as np
from PIL import Image
from openpyxl import load_workbook
from pdf_tools.paths import ROOT

OUT = ROOT / 'end_product/independent_on_audit'
ENGINE = 'C:/Program Files/Tesseract-OCR/tesseract.exe'
WORK = ROOT / 'end_product/date_rows_2014_2025'


def clean_crop(crop):
    gray = np.array(crop.convert('L'))
    ink = (gray < 120).astype('uint8')
    ink[ink.sum(axis=1) > ink.shape[1] * 0.8, :] = 0
    ink[:, ink.sum(axis=0) > ink.shape[0] * 0.93] = 0
    _, _, stats, _ = cv2.connectedComponentsWithStats(ink)
    parts = [
        a
        for a in stats[1:]
        if a[3] >= max(7, ink.shape[0] * 0.33) and a[2] < ink.shape[1] * 0.6
    ]
    if parts:
        left = min(a[0] for a in parts)
        right = max(a[0] + a[2] for a in parts)
        top = min(a[1] for a in parts)
        bottom = max(a[1] + a[3] for a in parts)
        left = max(0, left - int((bottom - top) * 0.8))
        ink = ink[max(0, top - 1) : min(ink.shape[0], bottom + 1), left:right]
    gray = 255 - ink * 255
    h, w = gray.shape
    factor = min(270 / max(w, 1), 60 / max(h, 1))
    gray = cv2.resize(
        gray,
        (max(1, int(w * factor)), max(1, int(h * factor))),
        interpolation=cv2.INTER_CUBIC,
    )
    canvas = np.full((100, 300), 255, np.uint8)
    y = (100 - gray.shape[0]) // 2
    x = (300 - gray.shape[1]) // 2
    canvas[y : y + gray.shape[0], x : x + gray.shape[1]] = gray
    return canvas


def main():
    OUT.mkdir(exist_ok=True)
    path = ROOT / 'end_product/WIBID_WIBOR_2014_2026_FINAL.xlsx'
    if not path.exists():
        raise FileNotFoundError(path)
    wb = load_workbook(path, read_only=True)
    rows = list(wb['Stawki'].iter_rows(min_row=2, values_only=True))
    wb.close()
    final = {r[0].strftime('%Y-%m-%d'): r for r in rows if r[0].year <= 2025}
    jobs = []
    for year in range(2014, 2026):
        report = json.loads((WORK / f'{year}_reviewed.json').read_text())
        for table in report['tables']:
            page = table['page']
            folder = WORK / Path(report['source']).stem
            record = json.loads((folder / f'page_{page:04d}.json').read_text())
            picture = folder / f'page_{page:04d}.png'
            if not picture.exists():
                picture = (
                    ROOT
                    / 'end_product/ocr_2014_2025'
                    / (Path(report['source']).stem + '_debug')
                    / picture.name
                )
            image = Image.open(picture).convert('RGB')
            scale = image.height / record['height']
            centers = {
                col: median(
                    (c['bbox']['l'] + c['bbox']['r']) / 2
                    for c in table['cells']
                    if c['col'] == col and c.get('bbox')
                )
                for col in range(4)
            }
            dates = [c for c in table['cells'] if c['col'] == 0 and c.get('bbox')]
            ys = [(c['bbox']['t'] + c['bbox']['b']) / 2 for c in dates]
            gap = median(b - a for a, b in zip(ys, ys[1:])) if len(ys) > 1 else 12
            for datecell, y in zip(dates, ys):
                date = datecell['text']
                expected = final[date]
                for col in range(3):
                    left = (
                        (centers[col - 1] + centers[col]) / 2
                        if col
                        else centers[0] - (centers[1] - centers[0]) * 0.7
                    )
                    right = (centers[col] + centers[col + 1]) / 2
                    box = [
                        int(left * scale),
                        int((y - gap * 0.48) * scale),
                        int(right * scale),
                        int((y + gap * 0.48) * scale),
                    ]
                    crop = image.crop(box)
                    jobs.append(
                        {
                            'date': date,
                            'column': col,
                            'expected': date if col == 0 else f'{expected[col]:.2f}',
                            'year': year,
                            'page': page,
                            'image': str(picture),
                            'box': box,
                            'crop': clean_crop(crop),
                        }
                    )
    results = []
    for start in range(0, len(jobs), 100):
        group = jobs[start : start + 100]
        with tempfile.TemporaryDirectory(prefix='independent-on-') as tmp:
            image_path = Path(tmp) / 'cells.png'
            Image.fromarray(np.vstack([j['crop'] for j in group])).save(image_path)
            run = subprocess.run(
                [
                    ENGINE,
                    str(image_path),
                    'stdout',
                    '-l',
                    'eng',
                    '--psm',
                    '6',
                    '-c',
                    'tessedit_char_whitelist=0123456789.-',
                    'tsv',
                ],
                capture_output=True,
                text=True,
                check=True,
            )
        words = {}
        for row in csv.DictReader(io.StringIO(run.stdout), delimiter='\t'):
            if row.get('level') != '5' or not row.get('text', '').strip():
                continue
            slot = (int(row['top']) + int(row['height']) // 2) // 100
            words.setdefault(slot, []).append(
                (int(row['left']), row['text'].strip(), float(row['conf']))
            )
        for i, job in enumerate(group):
            found = sorted(words.get(i, []))
            text = ''.join(x[1] for x in found)
            score = min((x[2] for x in found), default=0)
            result = {k: v for k, v in job.items() if k != 'crop'}
            result.update(
                second_ocr=text,
                confidence=score,
                agreement=text == job['expected'],
                confident_agreement=text == job['expected'] and score >= 80,
            )
            results.append(result)
        print(f'Checked {len(results)}/{len(jobs)} cells', flush=True)
    assert len(results) == 3027 * 3
    (OUT / 'cell_comparisons.json').write_text(
        json.dumps(results, indent=2), encoding='utf-8'
    )
    review = [r for r in results if not r['confident_agreement']]
    (OUT / 'review_needed.json').write_text(
        json.dumps(review, indent=2), encoding='utf-8'
    )
    summary = {
        'historical_rows': 3027,
        'date_cells': sum(r['column'] == 0 for r in results),
        'rate_cells': sum(r['column'] > 0 for r in results),
        'exact_agreements': sum(r['agreement'] for r in results),
        'confident_agreements': sum(r['confident_agreement'] for r in results),
        'needs_visual_review': len(review),
        'disagreements': sum(not r['agreement'] for r in results),
    }
    (OUT / 'summary.json').write_text(json.dumps(summary, indent=2), encoding='utf-8')
    print(json.dumps(summary), flush=True)


if __name__ == '__main__':
    main()
