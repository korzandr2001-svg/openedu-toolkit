import unittest
from io import BytesIO
from openpyxl import load_workbook, Workbook
from openedu.core import Table, aggregate, compare, comparison_report, demo, read_xlsx, workbook


class CoreTests(unittest.TestCase):
    def setUp(self):
        self.before, self.after = map(read_xlsx, demo())

    def test_comparison(self):
        result = compare(self.before, self.after, "School ID")
        self.assertEqual(result["counts"], {"unchanged": 2, "changed": 1, "added": 1, "removed": 1})
        self.assertIn(["S-102", "Staff FTE", 0.5, 0.75], result["changes"])

    def test_order_does_not_change_results(self):
        self.after.rows.reverse()
        self.assertEqual(compare(self.before, self.after, "School ID")["counts"]["changed"], 1)

    def test_duplicate_keys_rejected(self):
        self.before.rows.append(self.before.rows[0])
        with self.assertRaisesRegex(ValueError, "Duplicate key"):
            compare(self.before, self.after, "School ID")

    def test_empty_keys_rejected(self):
        self.before.rows[0]["School ID"] = " "
        with self.assertRaisesRegex(ValueError, "nonempty"):
            compare(self.before, self.after, "School ID")

    def test_missing_column(self):
        with self.assertRaisesRegex(ValueError, "Missing columns"):
            compare(self.before, self.after, "Unknown")

    def test_schema_difference(self):
        after = Table(["School ID", "Activities"], self.after.rows)
        result = compare(self.before, after, "School ID")
        self.assertEqual(result["before_only"], ["District", "Staff FTE"])

    def test_numeric_group(self):
        headers, rows, totals = aggregate(self.after, "District", "Staff FTE")
        self.assertEqual(rows[0], ["North", 2, 1.75, 2])
        self.assertEqual(totals, ["Grand total", 4, 3.0, 4])

    def test_count_only(self):
        self.assertEqual(aggregate(self.after, "District")[2], ["Grand total", 4])

    def test_invalid_metric(self):
        with self.assertRaisesRegex(ValueError, "numbers"):
            aggregate(self.after, "District", "School ID")

    def test_blank_metric(self):
        self.after.rows[0]["Staff FTE"] = None
        self.assertEqual(aggregate(self.after, "District", "Staff FTE")[2], ["Grand total", 4, 2.0, 3])

    def test_report_sheets_and_values(self):
        data = comparison_report(self.before, self.after, "School ID", compare(self.before, self.after, "School ID"))
        wb = load_workbook(BytesIO(data), data_only=True)
        self.assertEqual(len(wb.sheetnames), 6)
        self.assertEqual(wb["Cell changes"]["C2"].value, 0.5)
        wb.close()

    def test_formula_text_is_not_executable(self):
        data = workbook([("Data", ["Text"], [["=1+1"], ["+cmd"], ["@test"]])])
        wb = load_workbook(BytesIO(data))
        self.assertEqual(wb.active["A2"].data_type, "s")
        self.assertEqual(wb.active["A2"].value, "=1+1")
        wb.close()

    def test_invalid_workbook(self):
        with self.assertRaisesRegex(ValueError, "Could not read"):
            read_xlsx(b"not excel")

    def test_duplicate_headers(self):
        wb = Workbook()
        wb.active.append(["Name", "Name"])
        stream = BytesIO()
        wb.save(stream)
        with self.assertRaisesRegex(ValueError, "unique"):
            read_xlsx(stream.getvalue())

    def test_missing_sheet(self):
        with self.assertRaisesRegex(ValueError, "Worksheet not found"):
            read_xlsx(demo()[0], "Unknown")


if __name__ == "__main__":
    unittest.main()
