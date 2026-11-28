import unittest
from pdf_tools.workflows.chrome_text_import import parse_chrome_text
from pdf_tools.conversion.wibid_export import build_series


class ChromeImportTests(unittest.TestCase):
    def test_wrapped_row_and_headers(self):
        text = 'WIBID WIBOR\n2006-01-02 ' + ' '.join(['4.39', '4.60'] * 9)
        text = text.replace('4.60 4.39', '4.60\n4.39', 1)
        report = parse_chrome_text(text)
        headers, rows, issues = build_series(report)
        self.assertEqual(len(headers), 19)
        self.assertEqual(headers[:3], ['Data', 'WIBID ON', 'WIBOR ON'])
        self.assertEqual(rows[0][1:], [4.39, 4.60] * 9)
        self.assertEqual(issues, [])

    def test_missing_value_does_not_shift_columns(self):
        report = parse_chrome_text('2006-01-04 ' + ' '.join(['4.35'] * 17))
        _, rows, issues = build_series(report)
        self.assertEqual(rows[0][1:], [''] * 18)
        self.assertEqual(report['import_issues'][0]['count'], 17)
        self.assertEqual(len(issues), 18)


if __name__ == '__main__':
    unittest.main()
