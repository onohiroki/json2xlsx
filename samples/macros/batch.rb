# samples/macros/batch.rb
#
# 複数の JSON を順に読み込み、それぞれ XLSX に変換する例。
# 入力ファイルはカレントディレクトリに置く。
#
# Convert multiple JSON files to XLSX one after another.
# Put the input files in the current directory.
#
# 使い方 / Usage:
#   json2xlsx macro samples/macros/batch.rb --max-time 30s --max-instructions 20000000
#
# 入力 / Input:
#   input1.json / input2.json
# 出力 / Output:
#   input1.xlsx / input2.xlsx

%w[input1.json input2.json].each do |src|
  # load はカレントブックを置き換える。
  # replace_ext は最後の拡張子だけを置き換える。
  #
  # load replaces the current workbook.
  # replace_ext replaces only the last file extension.
  load src
  to_xlsx replace_ext(src, ".xlsx")
end
