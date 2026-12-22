import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from excelflow import merge


class MergeTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.out = Path(folder.name) / "result.xlsx"
        self.files = [Path("examples") / f"{name}.xlsx" for name in ("north", "south")]

    def source(self, rows):
        path = self.out.with_name("input.xlsx")
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(path)
        return path

    def test_examples(self):
        self.assertEqual(merge(self.files, self.out, "Sales", True), 3)
        book = load_workbook(self.out)
        self.assertEqual(list(book["Data"].values)[1:], [
            ("A01", "Книга", 2), ("A02", "Ручка", 5), ("A03", "Тетрадь", 3)])
        self.assertEqual(list(book["Audit"].values)[1:], [
            ("north.xlsx", 3, 1, 0, 2), ("south.xlsx", 2, 0, 1, 1)])

    def test_default_keeps_repeated_sales(self):
        self.assertEqual(merge(self.files, self.out), 4)

    def test_no_overwrite(self):
        self.out.write_bytes(b"original")
        with self.assertRaises(FileExistsError):
            merge(self.files, self.out)
        self.assertEqual(self.out.read_bytes(), b"original")

    def test_schema_mismatch(self):
        with self.assertRaises(ValueError):
            merge(self.files + [self.source([["Other"]])], self.out)
        self.assertFalse(self.out.exists())

    def test_invalid_tables(self):
        for rows in ([], [["A", " A "]], [["A"], [1, 2]], [["A"], ["=1+1"]]):
            with self.subTest(rows=rows), self.assertRaises(ValueError):
                merge([self.source(rows)], self.out)

    def test_literal_text(self):
        merge([self.source([["Name"], [" =1+1"]])], self.out)
        self.assertEqual(load_workbook(self.out)["Data"]["A2"].data_type, "s")

    def test_distinct_types(self):
        self.assertEqual(merge([self.source([["X"], [0], [False], ["0"]])],
                               self.out, dedupe=True), 3)
