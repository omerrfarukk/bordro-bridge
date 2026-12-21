import csv
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from bordro_bridge.core import ConversionError, convert, normalize_header, parse_money, parse_period


class ParsingTests(unittest.TestCase):
    def test_turkish_headers(self):
        self.assertEqual(normalize_header("  BRÜT ÜCRET (TL) "), "brutucrettl")
        self.assertEqual(normalize_header("SİCİL_NO"), "sicilno")

    def test_explicit_money_locales(self):
        for value, expected in [("1.234,56", "1234.56"), ("0", "0.00"), ("-250,50 TL", "-250.50"), ("₺ 1.250", "1250.00")]:
            with self.subTest(value=value):
                self.assertEqual(parse_money(value), Decimal(expected))
        self.assertEqual(parse_money("1,234.56", "en"), Decimal("1234.56"))
        self.assertEqual(parse_money(1234.56), Decimal("1234.56"))
        self.assertIsNone(parse_money(""))
        self.assertEqual(parse_money("1.234"), Decimal("1234.00"))

    def test_invalid_money_never_becomes_zero(self):
        for value in ["1.23,45", "1,234.56", "1,234", "NaN", "1e5", "  ", True, float("inf"), "9" * 100, 1.234]:
            if value == "  ":
                self.assertIsNone(parse_money(value))
                continue
            with self.subTest(value=value), self.assertRaises(ValueError):
                parse_money(value)

    def test_periods(self):
        for value in ["2026-12", "2026/12", "12.2026", "12/2026", datetime(2026, 12, 1)]:
            self.assertEqual(parse_period(value), "2026-12")
        for value in ["2026-13", "2026-00", "2026-2", "12/26", None]:
            with self.subTest(value=value), self.assertRaises(ValueError):
                parse_period(value)


class ConversionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.source = self.root / "input.csv"
        self.output = self.root / "output.xlsx"

    def tearDown(self):
        self.temp.cleanup()

    def csv(self, records, headers=None):
        with self.source.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(headers or ["Sicil No", "Ad Soyad", "Dönem", "Brüt Ücret", "Net Ücret", "Gün"])
            writer.writerows(records)

    def read_output(self):
        wb = load_workbook(self.output, data_only=False)
        self.addCleanup(wb.close)
        return wb

    def test_csv_roundtrip_preserves_ids_cents_blanks_and_unicode(self):
        self.csv([["0007", "Örnek Çalışan A", "12.2026", "45.000,25", "", 30], ["0008", "Örnek Çalışan B", "2026-12", "0", "0", 0]])
        result = convert(self.source, self.output)
        self.assertEqual((result.input_rows, result.valid_rows, result.rejected_rows), (2, 2, 0))
        wb = self.read_output()
        ws = wb["Bordro"]
        self.assertEqual(ws["A2"].value, "0007")
        self.assertEqual(ws["B2"].value, "Örnek Çalışan A")
        self.assertEqual(ws["C2"].value, "2026-12")
        self.assertEqual(Decimal(str(ws["D2"].value)), Decimal("45000.25"))
        self.assertIsNone(ws["E2"].value)
        self.assertEqual(ws["D3"].value, 0)
        self.assertEqual(ws["F3"].value, 0)
        self.assertEqual(ws["D2"].data_type, "n")
        self.assertEqual(ws["A2"].data_type, "s")
        self.assertEqual(ws.freeze_panes, "A2")

    def test_invalid_and_all_duplicate_rows_are_rejected(self):
        self.csv([["001", "A", "2026-12", "12,34", "", 30], ["001", "B", "2026-12", "55,01", "", 30], ["002", "C", "2026-12", "yanlış", "", 30], ["003", "D", "2026-12", "", "", 30]])
        result = convert(self.source, self.output)
        self.assertEqual((result.valid_rows, result.rejected_rows, result.issue_count), (0, 4, 4))
        wb = self.read_output()
        errors = list(wb["Hatalar"].values)
        self.assertEqual(sum(r[2] == "DUPLICATE" for r in errors[1:]), 2)
        self.assertNotIn("yanlış", json.dumps(errors, ensure_ascii=False))

    def test_invalid_duplicate_cannot_leave_other_occurrence_accepted(self):
        self.csv([["001", "A", "2026-12", "12,34", "", 30], ["001", "B", "2026-12", "oops", "", 30]])
        result = convert(self.source, self.output)
        self.assertEqual(result.valid_rows, 0)
        self.assertEqual(result.rejected_rows, 2)

    def test_duplicate_is_detected_even_when_other_amount_is_formula(self):
        self.csv([["001", "A", "2026-12", "12,34", "", 30], ["001", "B", "2026-12", "=1+1", "", 30]])
        result = convert(self.source, self.output)
        self.assertEqual(result.valid_rows, 0)
        self.assertEqual(result.rejected_rows, 2)

    def test_cli_invalid_encoding_error_does_not_echo_input_bytes(self):
        self.source.write_bytes(b"secret\xffprivate")
        process = subprocess.run([sys.executable, "-m", "bordro_bridge", str(self.source), str(self.output)], capture_output=True, text=True)
        self.assertEqual(process.returncode, 1)
        self.assertNotIn("private", process.stderr)
        self.assertNotIn("Traceback", process.stderr)

    def test_cli_preserves_success_with_ascii_only_output_stream(self):
        self.csv([["001", "Example A", "2026-12", "12,34", "", 30]])
        environment = dict(os.environ, PYTHONIOENCODING="ascii:strict")
        process = subprocess.run([sys.executable, "-m", "bordro_bridge", str(self.source), str(self.output)],
                                 capture_output=True, text=True, encoding="ascii", env=environment)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertTrue(self.output.exists())
        self.assertNotIn("Traceback", process.stderr)

    def test_formula_input_rejected_and_text_written_as_text(self):
        self.csv([["001", "=1+1", "2026-12", "1", "", 30], ["002", "+Literal name", "2026-12", "1", "", 30]])
        result = convert(self.source, self.output)
        self.assertEqual((result.valid_rows, result.rejected_rows), (1, 1))
        wb = self.read_output()
        self.assertEqual(wb["Bordro"]["B2"].data_type, "s")
        self.assertEqual(wb["Bordro"]["B2"].value, "+Literal name")
        self.assertFalse(any(c.data_type == "f" for ws in wb for row in ws for c in row))

    def test_custom_mapping_default_period_and_english_amount(self):
        self.csv([["A-001", "Demo A", "1,234.56"]], ["My ID", "My Name", "My Amount"])
        result = convert(self.source, self.output, period="2026-12", money_locale="en", mapping={"employee_id": "My ID", "full_name": "My Name", "net_pay": "My Amount"})
        self.assertEqual(result.valid_rows, 1)
        wb = self.read_output()
        self.assertIsNone(wb["Bordro"]["D2"].value)
        self.assertEqual(wb["Bordro"]["E2"].value, 1234.56)

    def test_blank_period_filled_existing_period_not_overwritten(self):
        self.csv([["001", "A", "2026-11", "1", "", 30], ["002", "B", "", "1", "", 30]])
        convert(self.source, self.output, period="2026-12")
        wb = self.read_output()
        self.assertEqual([wb["Bordro"][f"C{i}"].value for i in (2, 3)], ["2026-11", "2026-12"])

    def test_ambiguous_headers_fail_instead_of_guessing(self):
        self.csv([["001", "A", "2026-12", "1", "2"]], ["Sicil", "Ad Soyad", "Dönem", "Brüt", "Brüt Ücret"])
        with self.assertRaises(ConversionError):
            convert(self.source, self.output)
        self.assertFalse(self.output.exists())

    def test_missing_required_header_fails(self):
        self.csv([["A", "1"]], ["Ad Soyad", "Net"])
        with self.assertRaises(ConversionError):
            convert(self.source, self.output)

    def test_non_object_mapping_fails(self):
        self.csv([["001", "A", "2026-12", "1", "", 30]])
        for mapping in [[], "", ["a"], "bad", {"unknown": "x"}]:
            with self.subTest(mapping=mapping), self.assertRaises(ConversionError):
                convert(self.source, self.output, mapping=mapping)

    def test_xlsx_sheet_header_offset_formula_and_numeric_id(self):
        source = self.root / "input.xlsx"
        wb = Workbook()
        wb.active.title = "Ignore"
        ws = wb.create_sheet("Export")
        ws.append(["Demo"])
        ws.append(["Sicil", "Ad Soyad", "Dönem", "Net"])
        ws.append(["0001", "A", datetime(2026, 12, 1), 100.25])
        ws.append([2, "B", "2026-12", 50])
        ws.append(["0003", "C", "2026-12", "=2*50"])
        wb.save(source)
        wb.close()
        result = convert(source, self.output, sheet="Export", header_row=2)
        self.assertEqual((result.valid_rows, result.rejected_rows), (1, 2))

    def test_cp1254_and_explicit_delimiter(self):
        self.source.write_bytes("Sicil;Ad Soyad;Dönem;Net\n0001;Örnek Çalışan;2026-12;123,45\n".encode("cp1254"))
        result = convert(self.source, self.output, encoding="cp1254", delimiter=";")
        self.assertEqual(result.valid_rows, 1)

    def test_existing_output_and_source_are_not_overwritten(self):
        self.csv([["001", "A", "2026-12", "1", "", 30]])
        self.output.write_bytes(b"keep this")
        with self.assertRaises(ConversionError):
            convert(self.source, self.output)
        self.assertEqual(self.output.read_bytes(), b"keep this")
        with self.assertRaises(ConversionError):
            convert(self.source, self.source, overwrite=True)

    def test_overwrite_is_explicit(self):
        self.csv([["001", "A", "2026-12", "1", "", 30]])
        self.output.write_bytes(b"old")
        result = convert(self.source, self.output, overwrite=True)
        self.assertEqual(result.valid_rows, 1)

    def test_empty_input_and_unsupported_extension(self):
        self.source.write_text("")
        with self.assertRaises(ConversionError):
            convert(self.source, self.output)
        source = self.root / "input.xls"
        source.write_text("not a workbook")
        with self.assertRaises(ConversionError):
            convert(source, self.output)

    def test_oversized_archive_rejected_before_parsing(self):
        import zipfile
        from unittest.mock import patch
        source = self.root / "input.xlsx"
        with zipfile.ZipFile(source, "w") as archive:
            archive.writestr("doc.xml", "x" * 128)
        with patch("bordro_bridge.core.MAX_EXPANDED_BYTES", 64), self.assertRaises(ConversionError):
            convert(source, self.output)

    def test_blank_rows_do_not_count(self):
        self.csv([["", "", "", "", "", ""], ["001", "A", "2026-12", "0", "", ""]])
        result = convert(self.source, self.output)
        self.assertEqual((result.input_rows, result.valid_rows), (1, 1))

    def test_cli_exit_codes_and_no_row_values_on_stderr(self):
        self.csv([["001", "PRIVATE NAME", "2026-12", "SECRET WRONG AMOUNT", "", 30]])
        process = subprocess.run([sys.executable, "-m", "bordro_bridge", str(self.source), str(self.output)], capture_output=True, text=True)
        self.assertEqual(process.returncode, 2, process.stderr)
        self.assertNotIn("PRIVATE NAME", process.stdout + process.stderr)
        self.assertNotIn("SECRET WRONG AMOUNT", process.stdout + process.stderr)
        process = subprocess.run([sys.executable, "-m", "bordro_bridge", str(self.source), str(self.output)], capture_output=True, text=True)
        self.assertEqual(process.returncode, 1)


if __name__ == "__main__":
    unittest.main()
