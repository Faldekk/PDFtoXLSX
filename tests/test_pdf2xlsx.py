import tempfile
import unittest
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
from pdf_tools.conversion.pdf2xlsx import (
    typed_value,
    write_excel,
    find_inputs,
    json_value,
    report_failed,
)


class ConversionTests(unittest.TestCase):
    def test_input_folder_ignores_directories_and_other_files(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / 'scan.PDF').touch()
            (root / 'note.txt').touch()
            (root / 'folder.pdf').mkdir()
            self.assertEqual(find_inputs(root), [root / 'scan.PDF'])
            self.assertEqual(find_inputs(root / 'missing.pdf'), [])

    def test_partial_conversion_is_failure(self):
        self.assertTrue(
            report_failed(
                {
                    'tables': [1],
                    'warnings': [[1, '', '', 'Niepelna konwersja: partial_success']],
                }
            )
        )
        self.assertFalse(report_failed({'tables': [1], 'warnings': []}))
        self.assertTrue(report_failed({'tables': [], 'warnings': []}))

    def test_confidence_dictionary_serialization(self):
        class Score:
            def model_dump(self, mode):
                return {'score': 0.5}

        self.assertEqual(json_value({1: Score()}), {'1': {'score': 0.5}})

    def test_polish_values_and_identifiers(self):
        for text, expected in [
            ('1 234,56', 1234.56),
            ('-12,5%', -0.125),
            ('00123', '00123'),
            ('1234567890123456', '1234567890123456'),
            ('=1+1', '=1+1'),
            ('1.234', '1.234'),
        ]:
            with self.subTest(text=text):
                self.assertEqual(typed_value(text)[0], expected)
        self.assertEqual(typed_value('30.10.2026')[0], datetime(2026, 10, 30))
        self.assertIsNotNone(typed_value('31.02.2026')[1])
        self.assertIsNotNone(typed_value('1O0')[1])
        self.assertEqual(typed_value('123', header=True)[0], '123')

    def test_export_merge_numbers_formula_and_overlap(self):
        report = {
            'warnings': [[1, '', '', '=2+2']],
            'tables': [
                {
                    'page': 1,
                    'rows': 3,
                    'cols': 2,
                    'cells': [
                        {
                            'row': 0,
                            'col': 0,
                            'row_end': 1,
                            'col_end': 2,
                            'text': 'Naglowek',
                            'header': True,
                        },
                        {
                            'row': 1,
                            'col': 0,
                            'row_end': 2,
                            'col_end': 1,
                            'text': '1 234,56',
                            'header': False,
                        },
                        {
                            'row': 1,
                            'col': 1,
                            'row_end': 2,
                            'col_end': 2,
                            'text': '=1+1',
                            'header': False,
                        },
                        {
                            'row': 2,
                            'col': 0,
                            'row_end': 3,
                            'col_end': 1,
                            'text': '00123',
                            'header': False,
                        },
                        {
                            'row': 0,
                            'col': 1,
                            'row_end': 1,
                            'col_end': 2,
                            'text': 'overlap',
                            'header': False,
                        },
                    ],
                }
            ],
        }
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / 'test.xlsx'
            write_excel(report, target)
            wb = load_workbook(target)
            ws = wb['P1_T1']
            self.assertIn('A1:B1', {str(x) for x in ws.merged_cells.ranges})
            self.assertEqual(ws['A2'].value, 1234.56)
            self.assertEqual(ws['A2'].data_type, 'n')
            self.assertEqual(ws['B2'].value, '=1+1')
            self.assertEqual(ws['B2'].data_type, 's')
            self.assertEqual(ws['A3'].value, '00123')
            self.assertEqual(wb['Kontrola']['D2'].data_type, 's')
            self.assertTrue(
                any(
                    'Nakladajace' in str(row[3])
                    for row in wb['Kontrola'].iter_rows(values_only=True)
                )
            )
            wb.close()


if __name__ == '__main__':
    unittest.main()
