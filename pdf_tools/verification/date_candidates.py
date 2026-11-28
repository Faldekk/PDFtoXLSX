"""Build a contact sheet for suspicious date OCR readings."""

import json
from pathlib import Path
from statistics import median

from PIL import Image, ImageDraw

from pdf_tools.conversion.row_reconstruction import DATE, bounds


def main():
    report_dir = Path('end_product/date_rows_2014_2025')
    tiles = []
    items = []

    for page_path in report_dir.glob('WIBID*/page_*.json'):
        report = json.loads(page_path.read_text())
        cells = report['raw']
        page_height = report['height']
        date_boxes = [
            bounds(cell, page_height) for cell in cells if DATE.fullmatch(cell['text'])
        ]
        if not date_boxes:
            continue

        date_column_center = median(
            (left + right) / 2 for left, _, right, _ in date_boxes
        )
        for index, cell in enumerate(cells):
            text = cell['text']
            box = bounds(cell, page_height)
            left, _, right, _ = box
            cell_center = (left + right) / 2
            if abs(cell_center - date_column_center) >= 12:
                continue
            if sum(char.isdigit() for char in text) < 5 or DATE.fullmatch(text):
                continue

            with Image.open(page_path.with_suffix('.png')) as page_image:
                image = page_image.convert('RGB')
                scale = image.height / page_height
                pixel_box = tuple(int(coordinate * scale) for coordinate in box)
                crop = image.crop(pixel_box).resize((400, 100))

            tile = Image.new('RGB', (420, 140), 'white')
            tile.paste(crop, (10, 30))
            ImageDraw.Draw(tile).text((5, 5), f'{len(items)}: {text}', fill='black')
            tiles.append(tile)
            items.append({'path': str(page_path), 'index': index, 'primary': text})

    sheet = Image.new('RGB', (420, len(tiles) * 140), 'white')
    for index, tile in enumerate(tiles):
        sheet.paste(tile, (0, 140 * index))
    sheet.save('tmp/date_candidates.png')
    Path('tmp/date_candidates.json').write_text(json.dumps(items, indent=2))


if __name__ == '__main__':
    main()
