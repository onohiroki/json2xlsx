# samples/macros/convert.rb
#
# 既存の XLSX を読み込み、複数の形式に変換する例。
# カレントディレクトリに input.xlsx を置いて実行する。
#
#   json2xlsx macro samples/macros/convert.rb
#
# 出力:
#   output.json / output.md / output.html / output.csv

load "input.xlsx"

to_json "output.json"
to_md   "output.md", mode: :both
to_html "output.html", grid: true
to_csv  "output.csv"
