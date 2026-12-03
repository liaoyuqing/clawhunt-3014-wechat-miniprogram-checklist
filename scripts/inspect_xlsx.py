"""把 checklist.xlsx 的结构打印成纯文本，供打不开 Excel 的评审核对。

输出内容：工作表、列宽、冻结窗格、表头、数据验证（下拉）覆盖范围、条件格式、前两行样例。
用法（仓库根目录）：python scripts/inspect_xlsx.py > docs/checks/xlsx-structure.txt
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "checklist.xlsx"


def main() -> int:
    wb = load_workbook(XLSX)
    print("file: checklist.xlsx")
    print("sheets: " + " | ".join(wb.sheetnames))
    print("")
    for name in wb.sheetnames:
        ws = wb[name]
        print("== " + name + " ==")
        print("dimensions: " + str(ws.dimensions) + "  max_row=" + str(ws.max_row)
              + "  max_col=" + str(ws.max_column))
        if ws.freeze_panes:
            print("freeze_panes: " + str(ws.freeze_panes))
        if ws.auto_filter.ref:
            print("auto_filter: " + str(ws.auto_filter.ref))
        widths = [(get_column_letter(c), ws.column_dimensions[get_column_letter(c)].width)
                  for c in range(1, ws.max_column + 1)
                  if ws.column_dimensions[get_column_letter(c)].width]
        if widths:
            print("column_widths: " + ", ".join(a + "=" + str(round(b, 1)) for a, b in widths))
        if name == "自查清单":
            print("header: " + " | ".join(str(c.value) for c in ws[2]))
            for row in ws.iter_rows(min_row=3, max_row=4, values_only=True):
                print("sample: " + " | ".join((str(v)[:28] if v else "") for v in row))
            print("data_validations:")
            for dv in ws.data_validations.dataValidation:
                print("  - type=" + str(dv.type) + " formula1=" + str(dv.formula1)
                      + " range=" + str(dv.sqref))
            print("conditional_formatting: " + str(len(list(ws.conditional_formatting))))
        if name == "统计":
            for row in ws.iter_rows(min_row=3, max_row=9, max_col=7, values_only=True):
                print("row: " + " | ".join("" if v is None else str(v) for v in row))
        print("")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
