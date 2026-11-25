# samples/macros/batch.rb
#
# 複数の JSON を順に読み込み、それぞれ XLSX に変換する例。
# 入力ファイルはカレントディレクトリに置く。
#
#   json2xlsx macro samples/macros/batch.rb --max-time 30s --max-instructions 20000000
#
# 入力: input1.json / input2.json
# 出力: input1.xlsx / input2.xlsx

%w[input1.json input2.json].each do |src|
  load src
  to_xlsx replace_ext(src, ".xlsx")
end
