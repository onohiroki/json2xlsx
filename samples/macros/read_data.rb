# samples/macros/read_data.rb
#
# JSON と CSV を Ruby のオブジェクトとして読み込み、抽出した値をセルに代入する例。
# カレントディレクトリ（リポジトリのルート）から実行する。
#
# Read JSON and CSV as Ruby objects and assign selected values to cells.
# Run this from the repository root.
#
# 使い方 / Usage:
#   json2xlsx macro samples/macros/read_data.rb
#
# 入力 / Input:
#   samples/macros/data.json
#   samples/macros/data.csv
# 出力 / Output:
#   samples/macros/read_data.xlsx

new_workbook

# JSON: ネストした配列とハッシュから値を取り出す
# JSON: extract values from nested arrays and hashes.
sheet "From JSON"
set "A1", "Name", bold: true
set "B1", "Score", bold: true

json = read_json("samples/macros/data.json")
json["items"].each_with_index do |item, i|
  row = i + 2
  set "A#{row}", item["name"]
  set "B#{row}", item["score"]
end

# CSV: headers: true でヘッダーをキーにしたハッシュとして読む
# 数値として使う場合は to_i / to_f で変換する。
#
# CSV: with headers: true, each row is a hash keyed by the header row.
# Use to_i / to_f when a field should be treated as a number.
sheet "From CSV"
set "A1", "Name", bold: true
set "B1", "Score", bold: true

csv = read_csv("samples/macros/data.csv", headers: true)
csv.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row["name"]
  set "B#{r}", row["score"].to_i
end

col_width "A", 16
col_width "B", 10

# ファイルに出力（パス省略時は標準出力）
# Write to a file (omit the path to write to stdout).
to_xlsx "samples/macros/read_data.xlsx"
