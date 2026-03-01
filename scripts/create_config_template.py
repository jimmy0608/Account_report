"""建立 系統設定檔.xlsx 範本檔案"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# === 樣式 ===
FONT_HEADER = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
FONT_DATA = Font(name="微軟正黑體", size=10)
FILL_HEADER = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def _apply_header(ws, row, cols):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = THIN_BORDER


def _apply_data(ws, row, cols):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = FONT_DATA
        cell.border = THIN_BORDER


def create_config():
    wb = openpyxl.Workbook()

    # ================================================================
    # Sheet 1: 科目主檔
    # ================================================================
    ws1 = wb.active
    ws1.title = "科目主檔"

    headers1 = ["科目代碼", "科目名稱", "類別", "正常餘額", "排序"]
    for i, h in enumerate(headers1, 1):
        ws1.cell(row=1, column=i, value=h)
    _apply_header(ws1, 1, len(headers1))

    accounts = [
        # 資產
        ("1111", "現金", "資產", "借", 10),
        ("1112", "零用金", "資產", "借", 20),
        ("111200", "銀行存款", "資產", "借", 25),
        ("1131", "應收帳款", "資產", "借", 30),
        ("1194", "進項稅額", "資產", "借", 40),
        ("1421", "房屋及建築", "資產", "借", 50),
        ("1432", "累計折舊-房屋", "資產", "貸", 60),
        ("1441", "運輸設備", "資產", "借", 70),
        ("1452", "累計折舊-運輸設備", "資產", "貸", 80),
        ("1461", "辦公設備", "資產", "借", 90),
        ("1472", "累計折舊-辦公設備", "資產", "貸", 100),
        # 負債
        ("2111", "應付帳款", "負債", "貸", 200),
        ("2124", "應付稅款", "負債", "貸", 205),
        ("2159A", "銷項稅額", "負債", "貸", 210),
        ("2171", "應付薪資", "負債", "貸", 220),
        ("2178", "其他應付款", "負債", "貸", 230),
        # 權益
        ("3111", "資本", "權益", "貸", 300),
        ("3351", "累積盈虧", "權益", "貸", 310),
        # 收入
        ("4111", "銷貨收入", "收入", "貸", 400),
        ("4171", "租金收入", "收入", "貸", 410),
        ("4191", "其他營業收入", "收入", "貸", 420),
        ("4611", "利息收入", "收入", "貸", 430),
        # 費用（營業成本）
        ("5111", "銷貨成本", "費用", "借", 500),
        # 費用（營業費用 — 6xxx 系列）
        ("6111", "薪資支出", "費用", "借", 600),
        ("6131", "租金支出", "費用", "借", 610),
        ("6136", "水電瓦斯費", "費用", "借", 620),
        ("6141", "保險費", "費用", "借", 630),
        ("6161", "折舊費用", "費用", "借", 640),
        ("6191", "雜項支出", "費用", "借", 650),
        ("6211", "交際費", "費用", "借", 660),
        # 費用（管理費用 — 8xxx 系列，對應真實日記帳）
        ("8110", "薪資支出", "費用", "借", 800),
        ("8111", "租金支出", "費用", "借", 810),
        ("8112", "文具用品", "費用", "借", 820),
        ("8114", "運費", "費用", "借", 830),
        ("8115", "郵電費", "費用", "借", 840),
        ("8118", "水電瓦斯費", "費用", "借", 850),
        ("8119", "水電瓦斯費", "費用", "借", 855),
        ("8120", "交際費", "費用", "借", 860),
        ("8121", "折舊費用", "費用", "借", 870),
        ("8130", "佣金支出", "費用", "借", 880),
        ("813202", "交通費", "費用", "借", 890),
        ("813203", "樣品費", "費用", "借", 895),
        ("813205", "雜費", "費用", "借", 898),
    ]

    for idx, (code, name, cat, direction, sort) in enumerate(accounts, 2):
        ws1.cell(row=idx, column=1, value=code)
        ws1.cell(row=idx, column=2, value=name)
        ws1.cell(row=idx, column=3, value=cat)
        ws1.cell(row=idx, column=4, value=direction)
        ws1.cell(row=idx, column=5, value=sort)
        _apply_data(ws1, idx, len(headers1))

    # 欄寬
    ws1.column_dimensions["A"].width = 14
    ws1.column_dimensions["B"].width = 22
    ws1.column_dimensions["C"].width = 10
    ws1.column_dimensions["D"].width = 10
    ws1.column_dimensions["E"].width = 8

    # ================================================================
    # Sheet 2: 科目對照表
    # ================================================================
    ws2 = wb.create_sheet(title="科目對照表")

    headers2 = ["原始名稱", "標準科目代碼", "備註"]
    for i, h in enumerate(headers2, 1):
        ws2.cell(row=1, column=i, value=h)
    _apply_header(ws2, 1, len(headers2))

    mappings = [
        ("現金", "1111", "常用簡稱"),
        ("零用金", "1112", ""),
        ("銀行存款", "111200", ""),
        ("應收", "1131", "省略「帳款」"),
        ("應付", "2111", "省略「帳款」"),
        ("薪資", "6111", "簡稱→薪資支出"),
        ("薪資支出", "8110", "管理費用→薪資支出"),
        ("租金", "6131", "簡稱→租金支出"),
        ("租金費用", "6131", "別名"),
        ("租金支出", "8111", "管理費用→租金支出"),
        ("水電費", "6136", "簡稱→水電瓦斯費"),
        ("保險費", "6141", ""),
        ("折舊", "6161", "簡稱→折舊費用"),
        ("雜費", "813205", "→管理費用-雜費"),
        ("雜支", "6191", "簡稱→雜項支出"),
        ("交際費", "8120", ""),
        ("銷貨收入", "4111", ""),
        ("利息收入", "4611", ""),
        # --- 真實日記帳全文對照（處理同代碼不同名稱的衝突）---
        ("8120水電瓦斯費", "8118", "代碼衝突：原始碼8120應為8118"),
        ("813203交通費", "813202", "代碼衝突：交通費應使用813202"),
    ]

    for idx, (orig, code, note) in enumerate(mappings, 2):
        ws2.cell(row=idx, column=1, value=orig)
        ws2.cell(row=idx, column=2, value=code)
        ws2.cell(row=idx, column=3, value=note)
        _apply_data(ws2, idx, len(headers2))

    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 16
    ws2.column_dimensions["C"].width = 24

    # ================================================================
    # Sheet 3: 期初餘額
    # ================================================================
    ws3 = wb.create_sheet(title="期初餘額")

    headers3 = ["科目代碼", "科目名稱", "金額", "借貸"]
    for i, h in enumerate(headers3, 1):
        ws3.cell(row=1, column=i, value=h)
    _apply_header(ws3, 1, len(headers3))

    opening = [
        ("1111", "現金", 1798457, "借"),
        ("111200", "銀行存款", 0, "借"),
        ("1131", "應收帳款", 0, "借"),
        ("1421", "房屋及建築", 3500000, "借"),
        ("1432", "累計折舊-房屋", 702777, "貸"),
        ("1441", "運輸設備", 750000, "借"),
        ("1452", "累計折舊-運輸設備", 437500, "貸"),
        ("1461", "辦公設備", 150000, "借"),
        ("1472", "累計折舊-辦公設備", 100000, "貸"),
        ("2111", "應付帳款", 0, "貸"),
        ("2171", "應付薪資", 0, "貸"),
        ("3111", "資本", 4000000, "貸"),
        ("3351", "累積盈虧", 958180, "貸"),
    ]

    for idx, (code, name, amount, direction) in enumerate(opening, 2):
        ws3.cell(row=idx, column=1, value=code)
        ws3.cell(row=idx, column=2, value=name)
        ws3.cell(row=idx, column=3, value=amount)
        ws3.cell(row=idx, column=4, value=direction)
        _apply_data(ws3, idx, len(headers3))
        # 金額格式
        ws3.cell(row=idx, column=3).number_format = "#,##0"

    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 22
    ws3.column_dimensions["C"].width = 14
    ws3.column_dimensions["D"].width = 8

    # ================================================================
    # 儲存
    # ================================================================
    output = "系統設定檔.xlsx"
    wb.save(output)
    wb.close()
    print(f"✅ 已建立 {output}")


if __name__ == "__main__":
    create_config()
