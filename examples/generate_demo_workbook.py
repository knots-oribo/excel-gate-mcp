from pathlib import Path
import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

def build_demo(out_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Invoice"
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "ItemCode", "Description", "Amount", "Terms"
    ws["A2"], ws["B2"], ws["C2"], ws["D2"] = "00451", "Initial Setup", 1200, "Net 30"
    ws["A2"].number_format = "@"
    ws["C26"] = "=SUM(C2:C25)"

    dv = DataValidation(type="list", formula1='"Net 15,Net 30,Net 60"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("D2:D25")

    summary = wb.create_sheet("Summary")
    summary["A1"], summary["B1"] = "Total Invoice", "=Invoice!C26"
    wb.save(out_path)

if __name__ == "__main__":
    target = Path(__file__).resolve().parent / "invoice_trap_demo.xlsx"
    build_demo(target)
    print("Generated:", target)
