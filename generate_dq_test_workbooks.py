"""Generate anonymized workbooks for Data Quality Validation checks."""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


OUTPUT_DIR = Path(__file__).resolve().parent / "測試資料"

MASTER = [
    ["分類", "ERP品號", "品名", "基本單位", "採購單位", "換算倍率", "單位成本"],
    ["測試", "V-100", "測試食材甲", "g", "包", 100, 1.2],
    ["測試", "V-200", "測試食材乙", "ml", "瓶", 500, 0.8],
    ["測試", "V-300", "測試食材丙", "pcs", "盒", 10, 2],
]
PURCHASE = [["進貨日期", "品號", "收貨數"], ["2026-01-15", "V-100", 2], ["2026-01-18", "V-200", 1]]
POS = [
    ["合成測試資料"],
    ["POS品號", "SKU", "POS品名", "欄位4", "欄位5", "單價", "銷售數量"],
    ["SKIP-ROW", "", "略過標記", "", "", 0, 0],
    ["P-001", "", "示範品項", "", "", 10, 2],
]
BOM = [["POS品號", "POS品名", "ERP品號", "食材品名", "每份標準用量", "基本單位"], ["P-001", "示範品項", "V-100", "測試食材甲", 10, "g"]]


def add_sheet(workbook, name, rows):
    sheet = workbook.create_sheet(name)
    for row in rows:
        sheet.append(row)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for column in sheet.columns:
        width = min(max(max(len(str(cell.value or "")) for cell in column) + 2, 12), 36)
        sheet.column_dimensions[column[0].column_letter].width = width
    return sheet


def create(path, include_duplicate, include_master=True):
    workbook = Workbook()
    workbook.remove(workbook.active)
    if include_master:
        add_sheet(workbook, "食材資料", MASTER)
    add_sheet(workbook, "進貨資料表", PURCHASE)
    inventory = [
        ["盤點日期", "品號", "品名", "庫存數量", "庫存單位"],
        ["2026-01-01", "V-100", "測試食材甲", 100, "g"],
        ["2026-01-31", "V-100", "測試食材甲", 90, "g"],
        ["2026-01-01", "V-200", "測試食材乙", 200, "ml"],
        ["2026-01-31", "V-200", "測試食材乙", 180, "L"],
        ["2026-01-31", "UNKNOWN-9", "未建檔測試品項", 5, "kg"],
        ["2026-01-01", "V-300", "測試食材丙", 20, "pcs"],
    ]
    if include_duplicate:
        inventory.extend([
            ["2026-01-31", "V-300", "測試食材丙", 15, "pcs"],
            ["2026-01-31", "V-300", "測試食材丙", 16, "pcs"],
        ])
    else:
        inventory.append(["2026-01-31", "V-300", "測試食材丙", 18, "pcs"])
    add_sheet(workbook, "盤點資料表", inventory)
    add_sheet(workbook, "POS銷售資料", POS)
    add_sheet(workbook, "BOM 配方表", BOM)
    add_sheet(workbook, "測試案例", [
        ["測試類型", "預期結果"],
        ["DQ_異常整合測試", "duplicate_sku 阻斷成本分析；同時回報 missing_mapping、uom_mismatch。"],
        ["DQ_警示續算測試", "排除未對應與單位異常品項後，使用有效列繼續計算。"],
        ["DQ_主檔不存在測試", "未設定外部主檔且缺少內嵌主檔時，以 master_missing 阻斷。"],
    ])
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


if __name__ == "__main__":
    create(OUTPUT_DIR / "DQ_異常整合測試.xlsx", include_duplicate=True)
    create(OUTPUT_DIR / "DQ_警示續算測試.xlsx", include_duplicate=False)
    create(OUTPUT_DIR / "DQ_主檔不存在測試.xlsx", include_duplicate=False, include_master=False)
    print("已產生三個資料品質合成測試活頁簿。")
