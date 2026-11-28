import unittest
from pdf_tools.conversion.row_reconstruction import reconstruct
from pdf_tools.conversion.wibid_export import build_series


def box(text, x, y):
    return {
        'text': text,
        'confidence': 1,
        'rect': {
            'r_x0': x - 4,
            'r_x1': x + 4,
            'r_x2': x + 4,
            'r_x3': x - 4,
            'r_y0': y - 3,
            'r_y1': y - 3,
            'r_y2': y + 3,
            'r_y3': y + 3,
            'coord_origin': 'TOPLEFT',
        },
    }


class RowReconstructionTests(unittest.TestCase):
    def test_dates_anchor_separate_rows_even_when_input_is_shuffled(self):
        cells = [box('2014-01-02', 100, 50), box('2014-01-03', 100, 65)]
        for row, y in enumerate([50, 65]):
            cells.extend(
                box(f'{2+row}.50', 140 + i * 30, y + (i % 2) * 0.4) for i in range(18)
            )
        cells.append(box('1', 740, 550))  # Page footer must not become a table column.
        table, warnings = reconstruct(list(reversed(cells)), 1, 600)
        self.assertEqual(table['rows'], 3)
        self.assertEqual(table['cols'], 19)
        self.assertEqual(
            [c['text'] for c in table['cells'] if c['col'] == 0],
            ['Data', '2014-01-02', '2014-01-03'],
        )
        self.assertEqual(
            [c['text'] for c in table['cells'] if c['row'] == 2 and c['col'] > 0],
            ['3.50'] * 18,
        )
        self.assertEqual(warnings, [])

    def test_missing_cell_is_not_filled_by_neighbor(self):
        cells = [box('2022-01-03', 100, 50), box('2022-01-04', 100, 65)]
        for r, y in enumerate([50, 65]):
            cells.extend(
                box('1.25', 140 + i * 30, y) for i in range(16) if (r, i) != (0, 3)
            )
        table, _ = reconstruct(cells, 1, 600)
        cell = next(c for c in table['cells'] if c['row'] == 1 and c['col'] == 4)
        self.assertEqual(cell['text'], '')
        self.assertIn('review_reason', cell)
        self.assertEqual(table['cols'], 17)


class MultiPageExportTests(unittest.TestCase):
    def test_repeated_real_header_is_not_a_date(self):
        tables = []
        for page, date in [(1, '2014-01-02'), (2, '2014-01-03')]:
            raw = [box(date, 100, 50)] + [
                box('2.50', 140 + i * 30, 50) for i in range(18)
            ]
            table, _ = reconstruct(raw, page, 600)
            tables.append(table)
        headers, rows, issues = build_series({'tables': tables})
        self.assertEqual(len(rows), 2)
        self.assertEqual(
            [r[0].strftime('%Y-%m-%d') for r in rows], ['2014-01-02', '2014-01-03']
        )
        self.assertEqual(issues, [])


class ChangingColumnsTests(unittest.TestCase):
    def test_midyear_drop_of_9m_keeps_1y_in_its_column(self):
        a, _ = reconstruct(
            [box('2020-01-02', 100, 50)]
            + [box('1.25', 140 + i * 30, 50) for i in range(18)],
            1,
            600,
        )
        b, _ = reconstruct(
            [box('2020-12-01', 100, 50)]
            + [box('2.50', 140 + i * 30, 50) for i in range(16)],
            2,
            600,
        )
        headers, rows, issues = build_series({'tables': [a, b]})
        self.assertEqual(len(headers), 19)
        self.assertEqual(rows[1][15:17], [None, None])
        self.assertEqual(rows[1][17:19], [2.5, 2.5])
        self.assertEqual(issues, [])


class VerifiedBlankTests(unittest.TestCase):
    def test_source_dash_is_blank_only_after_explicit_verification(self):
        table, _ = reconstruct(
            [box('2020-02-03', 100, 50)]
            + [box('1.25', 140 + i * 30, 50) for i in range(18)],
            1,
            600,
        )
        cell = next(c for c in table['cells'] if c['row'] == 1 and c['col'] == 15)
        cell['text'] = ''
        self.assertEqual(len(build_series({'tables': [table]})[2]), 1)
        cell['verified_blank'] = True
        headers, rows, issues = build_series({'tables': [table]})
        self.assertIsNone(rows[0][15])
        self.assertEqual(issues, [])


if __name__ == '__main__':
    unittest.main()
