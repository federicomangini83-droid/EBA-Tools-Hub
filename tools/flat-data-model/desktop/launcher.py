import base64
import csv
import io
import json
import sys
import tempfile
import zipfile
from pathlib import Path

from app import run_app
from flat_data_model_processor import process_workbook


def self_test():
    import openpyxl
    from openpyxl.styles import PatternFill

    header_fill = PatternFill(fill_type="solid", fgColor="FFD8D8D8")
    empty_fill = PatternFill(fill_type="solid", fgColor="FF808080")
    mapping = (
        "Account= 'FR_05_010'\n"
        "Dest 2 = 'NC'\n"
        "Dest 3 = 'FR_IFRS,FR_NGAAP'\n"
        "Dest 4 = 'FR_05_005'\n"
        "Dest 5 = 'NC'\n"
        "Category= '$AMOUNT'\n"
        "DB Storage Sign= 'positive'\n"
        "EBA Sign= 'positive'"
    )

    with tempfile.TemporaryDirectory() as temp_dir:
        workbook_path = Path(temp_dir) / "smoke.xlsx"
        workbook = openpyxl.Workbook()
        reference = workbook.active
        reference.title = "F_00.01"
        reference["A1"].fill = empty_fill
        reference["A2"] = "0010"
        reference["A2"].fill = header_fill
        reference["B1"] = "0010"
        reference["B1"].fill = header_fill

        target = workbook.create_sheet("F_05.01")
        target["A1"].fill = empty_fill
        target["A2"] = "0010"
        target["A2"].fill = header_fill
        target["B1"] = "0005"
        target["B1"].fill = header_fill
        target["B2"] = mapping
        workbook.save(workbook_path)

        result = json.loads(process_workbook(workbook_path, "smoke"))
        if result["count"] != 1 or result["count_exploded"] != 2:
            raise RuntimeError("The bundled processor returned unexpected record counts.")

        archive_bytes = base64.b64decode(result["zip_base64"], validate=True)
        with zipfile.ZipFile(io.BytesIO(archive_bytes)) as archive:
            raw = list(
                csv.DictReader(
                    io.StringIO(archive.read("smoke_raw.csv").decode("utf-8-sig"))
                )
            )
            exploded = list(
                csv.DictReader(
                    io.StringIO(
                        archive.read("smoke_exploded.csv").decode("utf-8-sig")
                    )
                )
            )
        if len(raw) != 1 or len(exploded) != 2:
            raise RuntimeError("The bundled ZIP output failed its smoke test.")
        if {row["Cod_Dest3"] for row in exploded} != {"FR_IFRS", "FR_NGAAP"}:
            raise RuntimeError("The bundled ZIP contains unexpected exploded values.")


if __name__ == "__main__":
    if sys.argv[1:] == ["--self-test"]:
        self_test()
    else:
        run_app()
