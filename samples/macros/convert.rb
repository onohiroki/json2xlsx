# samples/macros/convert.rb
#
# 既存の XLSX を読み込み、複数の形式に変換する例。
# カレントディレクトリに input.xlsx を置いて実行する。
#
# Convert an existing XLSX file into multiple formats.
# Run it with input.xlsx in the current directory.
#
# 使い方 / Usage:
#   json2xlsx macro samples/macros/convert.rb
#
# 出力 / Output:
#   output.json / output.md / output.html / output.csv

# 入力を読み込む（XLSX / JSON を自動判定）
# Load the input (XLSX vs JSON is detected automatically).
load "input.xlsx"

# 各形式に出力する。
# mode: :both は値と数式の両方、grid: true は枠線を表示する。
#
# Write each format.
# mode: :both shows both values and formulas; grid: true draws grid lines.
to_json "output.json"
to_md   "output.md", mode: :both
to_html "output.html", grid: true
to_csv  "output.csv"
