import codecs
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from csv_keep import decoding_options, read_csv, save_xlsx


class ReadCsvTests(unittest.TestCase):
    def test_decoding_options_and_manual_switch(self):
        plain = "이름,값\n한글,00123\n"
        utf8 = plain.encode("utf-8")
        cp949 = plain.encode("cp949")
        bom = codecs.BOM_UTF8 + utf8
        self.assertEqual(decoding_options(utf8)[0], "UTF-8")
        self.assertEqual(decoding_options(cp949), ("CP949",))
        self.assertEqual(decoding_options(bom), ("UTF-8 BOM",))
        self.assertEqual(decoding_options(b"Name,Code\nA,00123\n"), ("UTF-8", "CP949"))

        # This non-ASCII payload forms valid but different strings with both codecs.
        ambiguous = "é".encode("utf-8")
        self.assertEqual(decoding_options(ambiguous), ("UTF-8", "CP949"))
        self.assertEqual(read_csv(ambiguous, "UTF-8"), [["é"]])
        self.assertNotEqual(read_csv(ambiguous, "CP949"), [["é"]])
        for data, encoding in ((utf8, "UTF-8"), (bom, "UTF-8 BOM"), (cp949, "CP949")):
            with self.subTest(encoding=encoding):
                self.assertEqual(read_csv(data, encoding), [["이름", "값"], ["한글", "00123"]])

    def test_rejects_invalid_bytes_and_mismatched_bom_choices(self):
        with self.assertRaises(ValueError):
            decoding_options(b"\xff")
        with self.assertRaises(UnicodeDecodeError):
            decoding_options(codecs.BOM_UTF8 + b"\xff")
        with self.assertRaises(UnicodeDecodeError):
            read_csv(b"\xff", "CP949")
        with self.assertRaises(ValueError):
            read_csv(codecs.BOM_UTF8 + b"header", "UTF-8")
        with self.assertRaises(ValueError):
            read_csv(b"header", "UTF-8 BOM")

    def test_csv_quoting_line_endings_and_empty_fields(self):
        data = b'\r\na,b,c\r\n"one,two","line 1\r\nline ""2""",\r\n\r\n,,\r\n'
        self.assertEqual(
            read_csv(data, "UTF-8"), [["a", "b", "c"], ["one,two", 'line 1\r\nline "2"', ""], ["", "", ""]]
        )

    def test_rejects_malformed_csv_and_incompatible_cells(self):
        for data in (b"", b"\n", b'a\n"x', b'a\n"x"z', b"a,b\nc", b"a\nb,c", b"a\n\x00"):
            with self.subTest(data=data), self.assertRaises(ValueError):
                read_csv(data, "UTF-8")
        for value in ("a" * 32_768, "🙂" * 16_384, "\ufffe"):
            with self.subTest(value=value[:1]), self.assertRaises(ValueError):
                read_csv(value.encode("utf-8"), "UTF-8")
        with patch("csv_keep.MAX_COLUMNS", 1), self.assertRaises(ValueError):
            read_csv(b"a,b", "UTF-8")
        with patch("csv_keep.MAX_ROWS", 1), self.assertRaises(ValueError):
            read_csv(b"a\nb", "UTF-8")


class SaveXlsxTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.path = Path(directory.name)
        self.source = self.path / "input.csv"
        self.destination = self.path / "output.xlsx"

    def test_cell_types_formula_safety_and_source_bytes(self):
        data = (
            "=1+1,identifier,number,note,formula\r\n"
            "00123,12345678901234567890,42,\"안녕\r\n세계\",=1+1\r\n"
            "12345,12,123456789012345,-1+2,+1+2\r\n"
            "00001,#N/A,1234567890123456,@SUM(A2),\r\n,,,,\r\n"
        ).encode("utf-8")
        self.source.write_bytes(data)
        save_xlsx(read_csv(data, "UTF-8"), {1, 2}, self.source, self.destination)
        self.assertEqual(self.source.read_bytes(), data)
        workbook = load_workbook(self.destination)
        self.addCleanup(workbook.close)
        sheet = workbook["CSV"]
        expected = {
            "A1": ("s", "=1+1"),
            "A2": ("s", "00123"),
            "A3": ("s", "12345"),
            "B2": ("s", "12345678901234567890"),
            "B3": ("s", "12"),
            "B4": ("s", "#N/A"),
            "C2": ("n", 42),
            "C3": ("n", 123456789012345),
            "C4": ("s", "1234567890123456"),
            "D2": ("s", "안녕\n세계"),
            "D3": ("s", "-1+2"),
            "D4": ("s", "@SUM(A2)"),
            "E2": ("s", "=1+1"),
            "E3": ("s", "+1+2"),
        }
        for address, pair in expected.items():
            with self.subTest(address=address):
                self.assertEqual((sheet[address].data_type, sheet[address].value), pair)
        self.assertEqual((sheet.max_row, sheet.max_column), (5, 5))
        self.assertIsNone(sheet["E4"].value)
        self.assertIsNone(sheet["E5"].value)

    def test_rejects_source_paths(self):
        self.source.write_bytes(b"original")
        with self.assertRaises(ValueError):
            save_xlsx([["a"]], set(), self.source, self.source)
        alias = self.path / "alias.xlsx"
        alias.symlink_to(self.source)
        with self.assertRaises(ValueError):
            save_xlsx([["a"]], set(), self.source, alias)
        alias.unlink()
        alias.hardlink_to(self.source)
        with self.assertRaises(ValueError):
            save_xlsx([["a"]], set(), self.source, alias)
        with self.assertRaises(ValueError):
            save_xlsx([["a"]], set(), self.destination, self.destination)
        self.assertEqual(self.source.read_bytes(), b"original")

    def test_failed_save_leaves_previous_file_and_cleans_temporary_file(self):
        self.destination.write_bytes(b"old xlsx")
        with patch("csv_keep.Workbook.save", side_effect=OSError("disk failure")):
            with self.assertRaises(OSError):
                save_xlsx([["a"]], set(), self.source, self.destination)
        self.assertEqual(self.destination.read_bytes(), b"old xlsx")
        self.assertEqual(list(self.path.iterdir()), [self.destination])


if __name__ == "__main__":
    unittest.main()
