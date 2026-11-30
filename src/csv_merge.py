
import pandas as pd
from openpyxl.chart import BarChart, Reference
from pathlib import Path

from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook

# =================================
# 1. フォルダ設定
# =================================

BASE_DIR = Path(__file__).resolve().parent.parent

input_folder = BASE_DIR / "input"
output_folder = BASE_DIR / "output"

# 出力フォルダがなければ作成
output_folder.mkdir(parents=True, exist_ok=True)

# 出力ファイル名を設定
csv_output = output_folder / "merged_sales.csv"
excel_file = output_folder / "sales_report.xlsx"

# 必須の列名を設定
required_columns = ["日付", "商品名", "数量", "単価"]

# グラフサイズを設定
chart_height = 8
chart_width = 15


# =================================
# 2. CSVファイル読み込み
# =================================

csv_files = list(input_folder.glob("*.csv"))

if not csv_files:
    raise FileNotFoundError("CSVファイルが見つかりません")


data_list = []

for file in csv_files:

    df = pd.read_csv(file, encoding="utf-8-sig")

    # 必要な列があるかチェック
    missing_columns = [
        col for col in required_columns
        if col not in df.columns
    ]

    # 不足している列があればエラー
    if missing_columns:
        raise ValueError(
            f"{file.name} に必要な列がありません："
            f"{missing_columns}"
        )

    
    # 数量・単価が数値かチェック
    for col in ["数量", "単価"]:

        numeric_values = pd.to_numeric(
            df[col],
            errors="coerce"
        )

        # 空欄や数値以外をチェック
        invalid_mask = numeric_values.isna()

        if invalid_mask.any():

            # CSV上の行番号（ヘッダーを1行目として数える）
            error_rows = (df.index[invalid_mask] + 2).tolist()

            raise ValueError(
                f"{file.name} の {col} に不正な値があります。"
                f"行番号：{error_rows}"
            )

        # 正常な数値に変換
        df[col] = numeric_values


    data_list.append(df)


print(f"読み込んだCSVファイル：{len(csv_files)}件")


# =================================
# 3. CSVファイル結合
# =================================

merged_df = pd.concat(data_list, ignore_index=True)

print(f"結合後のデータ：{len(merged_df)}件")


# =================================
# 4. 重複データ削除
# =================================

before_count = len(merged_df)

merged_df = merged_df.drop_duplicates()

after_count = len(merged_df)

print(f"削除した重複データ：{before_count - after_count}件")


# =================================
# 5. 売上金額計算
# =================================

merged_df["売上"] = merged_df["数量"] * merged_df["単価"]

# 日付変換
merged_df["日付"] = pd.to_datetime(merged_df["日付"])

# 月の列を作成
merged_df["月"] = merged_df["日付"].dt.strftime("%Y年%m月")


# =================================
# 6. 月別売上集計
# =================================

monthly_sales = merged_df.groupby("月")["売上"].sum()

print("\n【月別売上】")
print(monthly_sales)


# =================================
# 7. 商品別売上集計
# =================================

product_sales = merged_df.groupby("商品名")["売上"].sum()

print("\n【商品別売上】")
print(product_sales)


# =================================
# 8. CSV出力
# =================================

merged_df.to_csv(
    csv_output,
    index=False,
    encoding="utf-8-sig"
)

print("\nCSVファイルを保存しました！")



# =================================
# 9. Excel出力
# =================================

with pd.ExcelWriter(excel_file, engine="openpyxl") as writer:

    # 全売上データ
    merged_df.to_excel(
        writer,
        sheet_name="全売上データ",
        index=False
    )

    # 月別売上（合計行を追加）
    monthly_sales_df = monthly_sales.reset_index()

    monthly_sales_df.loc[len(monthly_sales_df)] = [
        "合計",
        monthly_sales.sum()
    ]

    monthly_sales_df.to_excel(
        writer,
        sheet_name="月別売上",
        index=False
    )

    # 商品別売上（合計行を追加）
    product_sales_df = product_sales.reset_index()

    product_sales_df.loc[len(product_sales_df)] = [
        "合計",
        product_sales.sum()
    ]

    product_sales_df.to_excel(
        writer,
        sheet_name="商品別売上",
        index=False
    )

print("\nExcelファイルを作成しました！")
print(f"保存先：{excel_file}")


# =================================
# 10. Excelの書式設定
# =================================

wb = load_workbook(excel_file)

# 見出しの色
header_fill = PatternFill(
    fill_type="solid",
    fgColor="1F4E78"
)

# 見出しの文字
header_font = Font(
    bold=True,
    color="FFFFFF"
)

# 罫線
thin_border = Border(
    bottom=Side(style="thin", color="D9E2F3")
)

# 各シートを処理
for ws in wb.worksheets:

    # 1行目を装飾
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    # 罫線・配置
    for row in ws.iter_rows():
        for cell in row:
            cell.border = thin_border

    # 列幅を自動調整
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)

        for cell in column:
            if cell.value is not None:
                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        ws.column_dimensions[column_letter].width = max_length + 4

        
    # 金額の列に3桁区切りを設定
    for cell in ws[1]:
        if cell.value in ["売上", "単価"]:
            column_letter = cell.column_letter

            for row in range(2, ws.max_row + 1):
                ws[f"{column_letter}{row}"].number_format = '#,##0"円"'



    # 見出しを固定
    ws.freeze_panes = "A2"


# =================================
# 11. 月別売上グラフ作成
# =================================

ws = wb["月別売上"]

chart = BarChart()

chart.type = "col"
chart.title = "月別売上推移（円）"
chart.y_axis.title = None
chart.x_axis.title = "月"

#横軸の設定
chart.legend.position = "b"

# 縦軸の設定
chart.y_axis.scaling.min = 0
chart.y_axis.scaling.max = 22000
chart.y_axis.majorUnit = 5000
chart.y_axis.tickLblPos = "nextTo"
chart.y_axis.delete = False

# 売上列だけを指定（合計行は除外）
data = Reference(
    ws,
    min_col=2,
    min_row=1,
    max_row=ws.max_row - 1
)

# 月の列を指定
categories = Reference(
    ws,
    min_col=1,
    min_row=2,
    max_row=ws.max_row - 1
)

chart.add_data(data, titles_from_data=True)
chart.set_categories(categories)

chart.height = chart_height
chart.width = chart_width

ws.add_chart(chart, "D2")



# =================================
# 12. 商品別売上グラフ作成
# =================================

ws = wb["商品別売上"]

# 棒グラフを作成
chart = BarChart()

chart.title = "商品別売上（円）"
chart.x_axis.title = "商品名"
chart.y_axis.title = None

# 縦軸の設定
chart.y_axis.scaling.min = 0
chart.y_axis.scaling.max = 17000
chart.y_axis.majorUnit = 5000
chart.y_axis.tickLblPos = "nextTo"
chart.y_axis.delete = False

# 売上データを取得（合計行は除外）
data = Reference(
    ws,
    min_col=2,
    min_row=1,
    max_row=ws.max_row - 1
)

# 商品名を取得
categories = Reference(
    ws,
    min_col=1,
    min_row=2,
    max_row=ws.max_row - 1
)

# グラフにデータを追加
chart.add_data(data, titles_from_data=True)
chart.set_categories(categories)

# グラフの大きさ
chart.height = chart_height
chart.width = chart_width

# ExcelのD2にグラフを配置
ws.add_chart(chart, "D2")

# Excel保存
wb.save(excel_file)

print("Excelの書式設定が完了しました！")

print("\nすべての処理が完了しました！")
