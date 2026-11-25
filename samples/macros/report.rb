# samples/macros/report.rb
#
# mruby マクロのデモ。
# 空ブックから売上レポートを組み立て、セル値・数式・書式・結合・
# 列幅・行高・固定ペインをまとめて設定する。
#
# mruby macro demo.
# Builds a sales report from an empty workbook and sets values, formulas,
# styles, merges, column widths, row heights, and frozen panes.
#
# 使い方 / Usage:
#   json2xlsx macro samples/macros/report.rb
#   （カレントディレクトリに report.xlsx と report.md を出力 /
#    writes report.xlsx and report.md to the current directory）

# シートを選択する（なければ作成）
# Select a sheet, creating it if it does not exist.
sheet "売上レポート"

# タイトル
# Title.
set "A1", "2026年 売上レポート",
    bold: true, size: 18, color: "FFFFFF", fill: "1F4E78",
    align: :center, valign: :center
merge "A1:E1"
row_height 1, 36

# ヘッダー行
# Header row.
headers = %w[月 売上 前年売上 前年比 達成率]
cols    = %w[A B C D E]

cols.each_with_index do |col, i|
  set "#{col}2", headers[i],
      bold: true, fill: "D9E1F2", align: :center, valign: :center
end
border "A2:E2", style: :thin, color: "8EA9DB"

# データ行
# Data rows.
months = %w[1月 2月 3月 4月 5月]
sales  = [120_000, 135_000, 128_000, 150_000, 162_000]
prev   = [110_000, 125_000, 130_000, 140_000, 145_000]

months.each_with_index do |month, i|
  row = i + 3

  set "A#{row}", month, align: :center
  set "B#{row}", sales[i], num_fmt: "#,##0"
  set "C#{row}", prev[i],  num_fmt: "#,##0"
  formula "D#{row}", "B#{row}/C#{row}", num_fmt: "0.0%"
  formula "E#{row}", "B#{row}/$B$8",    num_fmt: "0.0%"
end

# 合計行
# Total row.
set "A8", "合計", bold: true, fill: "FFF2CC", align: :center
formula "B8", "SUM(B3:B7)", bold: true, num_fmt: "#,##0", fill: "FFF2CC"
formula "C8", "SUM(C3:C7)", bold: true, num_fmt: "#,##0", fill: "FFF2CC"
formula "D8", "B8/C8",      bold: true, num_fmt: "0.0%",  fill: "FFF2CC"
formula "E8", "B8/$B$8",    bold: true, num_fmt: "0.0%",  fill: "FFF2CC"

border "A3:E7", style: :thin,   color: "D9E1F2"
border "A8:E8", style: :double, color: "1F4E78"

# 列幅と固定ペイン
# Column widths and frozen panes.
col_width "A", 10
col_width "B", 14
col_width "C", 14
col_width "D", 10
col_width "E", 10
freeze_panes row: 2

# マクロから既存のセル値を読む例
# Example of reading an existing cell value from the macro.
puts "B3 = #{value("B3")}"

# 2枚目: メモシート
# Second sheet: a memo.
sheet "メモ"
set "A1", "このブックは mruby マクロで生成しました。",
    italic: true, color: "666666"
col_width "A", 50

# 出力（パスを省略すると標準出力）
# compute: true で数式のキャッシュ値を埋める。
#
# Output (omit the path to write to stdout).
# compute: true fills cached formula values.
to_xlsx "report.xlsx", compute: true
to_md "report.md", mode: :both, compute: true
