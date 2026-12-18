import contextlib
import csv
import io
import tempfile
import unittest
from pathlib import Path
import zipfile

import openpyxl
from openpyxl.styles import Font, PatternFill

import flat_data_model_processor as processor


HEADER_FILL = PatternFill(fill_type="solid", fgColor="FFD8D8D8")
EMPTY_FILL = PatternFill(fill_type="solid", fgColor="FF808080")
MAPPING = (
    "Account= 'FR_05_010'\n"
    "Dest 2 = 'NC'\n"
    "Dest 3 = 'FR_IFRS,FR_NGAAP'\n"
    "Dest 4 = 'FR_05_005'\n"
    "Dest 5 = 'NC'\n"
    "Category= '$AMOUNT'\n"
    "DB Storage Sign= 'positive'\n"
    "EBA Sign= 'positive'"
)


def create_workbook(path):
    workbook = openpyxl.Workbook()
    reference = workbook.active
    reference.title = "F_00.01"
    reference["A1"].fill = EMPTY_FILL
    reference["A2"] = "0010"
    reference["A2"].fill = HEADER_FILL
    reference["B1"] = "0010"
    reference["B1"].fill = HEADER_FILL

    target = workbook.create_sheet("F_05.01")
    target["A1"].fill = EMPTY_FILL
    target["A2"] = "0010"
    target["A2"].fill = HEADER_FILL
    target["A2"].font = Font(italic=True)
    target["A3"] = "0020"
    target["A3"].fill = HEADER_FILL
    target["A3"].font = Font(bold=True)
    target["B1"] = "0005"
    target["B1"].fill = HEADER_FILL
    target["B1"].font = Font(italic=True)
    target["C1"] = "0010"
    target["C1"].fill = HEADER_FILL
    target["C1"].font = Font(bold=True)
    target["B2"] = MAPPING
    target["C3"] = MAPPING
    workbook.save(path)


class ExtractRecordsTests(unittest.TestCase):
    def test_extracts_sheet_headers_with_sheet_specific_styles(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "model.xlsx"
            create_workbook(path)
            records = processor.extract_records(path)

        target_records = [r for r in records if r["Id_Tab"] == "F_05.01"]
        self.assertEqual(len(target_records), 2)
        self.assertEqual(
            [(r["Row"], r["Column"]) for r in target_records],
            [("r0010", "c0005"), ("r0020", "c0010")],
        )
        self.assertEqual(
            [r["Cod_Conto"] for r in target_records],
            ["FR_05_010", "FR_05_010"],
        )

    def test_cli_writes_raw_and_exploded_archive(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            workbook_path = Path(temp_dir) / "model.xlsx"
            archive_path = Path(temp_dir) / "output" / "model.zip"
            create_workbook(workbook_path)
            output = io.StringIO()

            with contextlib.redirect_stdout(output):
                status = processor.main(
                    [
                        "--input",
                        str(workbook_path),
                        "--output",
                        str(archive_path),
                    ]
                )

            self.assertEqual(status, 0)
            self.assertIn("2 raw records, 4 exploded records", output.getvalue())
            with zipfile.ZipFile(archive_path) as archive:
                self.assertEqual(
                    set(archive.namelist()),
                    {"model_raw.csv", "model_exploded.csv"},
                )
                raw = list(
                    csv.DictReader(
                        io.StringIO(archive.read("model_raw.csv").decode("utf-8-sig"))
                    )
                )
                exploded = list(
                    csv.DictReader(
                        io.StringIO(
                            archive.read("model_exploded.csv").decode("utf-8-sig")
                        )
                    )
                )
            self.assertEqual(len(raw), 2)
            self.assertEqual(len(exploded), 4)
            self.assertTrue(all(row["Id_Tab"] == "F_05.01" for row in exploded))


if __name__ == "__main__":
    unittest.main()
