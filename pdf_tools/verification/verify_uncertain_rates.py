"""Check uncertain rate cells using a second OCR engine; never guess missing digits."""

import csv
import io
import json
import logging
import re
import subprocess
import tempfile
import time
from pathlib import Path
import cv2
import numpy as np
from PIL import Image
from pdf_tools.workflows.batch_2014_2025 import OUT, YEARS, save_combined
from pdf_tools.workflows.batch_date_rows import WORK

ENGINE = Path('C:/Program Files/Tesseract-OCR/tesseract.exe')
RATE = re.compile(r'^-?\d{1,2}[.,]\d{2}$')


def crop_digits(image, bbox, scale):
    x0 = max(0, int(bbox['l'] * scale))
    x1 = min(image.shape[1], int(bbox['r'] * scale) + 1)
    y0 = max(0, int(bbox['t'] * scale))
    y1 = min(image.shape[0], int(bbox['b'] * scale) + 1)
    gray = cv2.cvtColor(image[y0:y1, x0:x1], cv2.COLOR_RGB2GRAY)
    ink = (gray < 120).astype('uint8')
    ink[ink.sum(axis=1) > ink.shape[1] * 0.75, :] = 0
    ink[:, ink.sum(axis=0) > ink.shape[0] * 0.90] = 0
    _, _, stats, _ = cv2.connectedComponentsWithStats(ink)
    parts = [
        a
        for a in stats[1:]
        if a[3] >= max(8, ink.shape[0] * 0.35) and a[2] < ink.shape[1] * 0.5
    ]
    if parts:
        left = min(a[0] for a in parts)
        right = max(a[0] + a[2] for a in parts)
        top = min(a[1] for a in parts)
        bottom = max(a[1] + a[3] for a in parts)
        ink = ink[top:bottom, left:right]
    gray = 255 - ink * 255
    h, w = gray.shape
    factor = min(150 / max(w, 1), 48 / max(h, 1))
    gray = cv2.resize(
        gray,
        (max(1, int(w * factor)), max(1, int(h * factor))),
        interpolation=cv2.INTER_CUBIC,
    )
    canvas = np.full((80, 200), 255, np.uint8)
    y = (80 - gray.shape[0]) // 2
    x = (200 - gray.shape[1]) // 2
    canvas[y : y + gray.shape[0], x : x + gray.shape[1]] = gray
    return canvas


def review(year):
    report = json.loads((WORK / f'{year}.json').read_text(encoding='utf-8'))
    jobs = []
    for table in report['tables']:
        page = table['page']
        folder = WORK / Path(report['source']).stem
        record = json.loads(
            (folder / f'page_{page:04d}.json').read_text(encoding='utf-8')
        )
        picture = folder / f'page_{page:04d}.png'
        if not picture.exists():
            picture = (
                OUT
                / 'ocr_2014_2025'
                / (Path(report['source']).stem + '_debug')
                / picture.name
            )
        image = np.array(Image.open(picture).convert('RGB'))
        scale = image.shape[0] / record['height']
        for cell in table['cells']:
            if cell.get('review_reason') and cell.get('bbox') and cell['col'] > 0:
                jobs.append((cell, crop_digits(image, cell['bbox'], scale)))
    agreed = 0
    different = 0
    for start in range(0, len(jobs), 100):
        group = jobs[start : start + 100]
        montage = np.vstack([crop for _, crop in group])
        with tempfile.TemporaryDirectory(prefix='rate-review-') as tmp:
            image_path = Path(tmp) / 'rates.png'
            Image.fromarray(montage).save(image_path)
            result = subprocess.run(
                [
                    str(ENGINE),
                    str(image_path),
                    'stdout',
                    '-l',
                    'eng',
                    '--psm',
                    '6',
                    '-c',
                    'tessedit_char_whitelist=0123456789.,-',
                    'tsv',
                ],
                capture_output=True,
                text=True,
                check=True,
            )
        readings = {}
        for row in csv.DictReader(io.StringIO(result.stdout), delimiter='\t'):
            text = row.get('text', '').strip()
            if row.get('level') != '5' or not text:
                continue
            slot = (int(row['top']) + int(row['height']) // 2) // 80
            readings.setdefault(slot, []).append(
                (int(row['left']), text, float(row['conf']))
            )
        for i, (cell, _) in enumerate(group):
            words = sorted(readings.get(i, []))
            second = ''.join(w[1] for w in words)
            confidence = min((w[2] for w in words), default=0)
            cell['second_ocr'] = second
            cell['second_ocr_confidence'] = confidence
            primary = cell['text'].replace(',', '.')
            if (
                RATE.fullmatch(second)
                and second.replace(',', '.') == primary
                and confidence >= 80
            ):
                cell['verification'] = (
                    'Two independent OCR engines agree; second confidence >=80'
                )
                cell.pop('review_reason', None)
                agreed += 1
            else:
                cell['review_reason'] = (
                    'Niska pewnosc pierwszego OCR; drugi odczyt: '
                    + repr(second)
                    + f' (pewnosc {confidence:.1f}/100). Sprawdz skan.'
                )
                different += 1
    report['quality_review'] = {
        'checked': len(jobs),
        'agreed': agreed,
        'remaining': different,
    }
    (WORK / f'{year}_reviewed.json').write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8'
    )
    logging.info(
        '%d: porownano %d; zgodnych %d; pozostaje %d',
        year,
        len(jobs),
        agreed,
        different,
    )
    return report


def main():
    logging.basicConfig(
        level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s'
    )
    reports = {}
    while len(reports) < len(YEARS):
        for year in YEARS:
            if year in reports:
                continue
            if not (WORK / f'{year}.json').exists():
                continue
            reviewed = WORK / f'{year}_reviewed.json'
            reports[year] = (
                json.loads(reviewed.read_text(encoding='utf-8'))
                if reviewed.exists()
                else review(year)
            )
        if len(reports) < len(YEARS):
            time.sleep(15)
    # Wait for the primary writer to finish, preventing concurrent workbook writes.
    while True:
        status = json.loads((OUT / 'status_2014_2025.json').read_text(encoding='utf-8'))
        if status.get('complete'):
            break
        time.sleep(5)
    save_combined(reports, complete=True)
    status = json.loads((OUT / 'status_2014_2025.json').read_text(encoding='utf-8'))
    status['second_ocr_review_complete'] = True
    status['quality_by_year'] = {y: r['quality_review'] for y, r in reports.items()}
    (OUT / 'status_2014_2025.json').write_text(
        json.dumps(status, indent=2), encoding='utf-8'
    )
    logging.info('GOTOWE: zapisano zbiorczy XLSX po kontroli drugim silnikiem')


if __name__ == '__main__':
    main()
