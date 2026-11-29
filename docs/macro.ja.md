# mruby マクロ

`json2xlsx macro` は，mruby で書かれたマクロを実行するサブコマンドです．
マクロは純 Go 実装の mruby コンパイラ [go-mrbc](https://github.com/onohiroki/go-mrbc) と
仮想マシン [go-mrbvm](https://github.com/onohiroki/go-mrbvm) で実行されます．

マクロは 1 つの「カレントワークブック」を操作します．`load` で入力を読み込み，
`sheet` / `set` / `formula` などで編集し，`to_xlsx` / `to_json` / `to_md` / `to_html` / `to_csv`
で出力します．入出力はすべてマクロ内で指定するため，CLI に `-i` / `-o` はありません．

```bash
json2xlsx macro report.rb
```

バッチ処理などで実行上限を広げたい場合は，次のオプションを使います．

```bash
json2xlsx macro batch.rb --max-time 30s --max-instructions 20000000
```

- `--max-time` は実行時間の上限（Go の duration 形式．既定 `3s`）
- `--max-instructions` は VM 命令数の上限（既定 `5000000`）
- どちらも正の値のみ指定できます．

VM はこのほかに，同時に有効な Fiber を 64 個，Enumerator を 64 個までに制限し，
ヒープ増加量を 512 MiB までに制限します．

## 基本ワークフロー

```ruby
# 入力
load "input.xlsx"

# 編集
sheet "Report"
set "A1", "2026年 売上レポート", bold: true, size: 18
formula "B8", "SUM(B3:B7)", num_fmt: "#,##0"

# 出力
to_xlsx "report.xlsx", compute: true
to_md   "report.md", mode: :both, compute: true
```

マクロは空のワークブックから開始します．`new_workbook` でカレントを空に戻せます．

## ロード

| 関数 | 説明 |
|------|------|
| `load(path, data_json: false, table_json: false)` | ファイルを読み込み，カレントワークブックを置き換える |
| `new_workbook` | カレントワークブックを空にする |

- `path` はカレントディレクトリ基準の相対パス，または絶対パスです．
- `path` に `"-"` を指定すると標準入力から読み込みます．
- XLSX と JSON は先頭の magic byte で自動判定します．
- JSON は SheetJS 形式 / データ JSON / table JSON を自動判定します．`data_json` / `table_json` で明示できます．
- `load` はカレントワークブックを置き換えます．シート選択・スタイル ID・画像の基準ディレクトリもリセットされます．
- XLSX のグラフは対応範囲内で保持されます．

```ruby
load "input.xlsx"
load "input.json"
load "data.json", data_json: true
load "table.json", table_json: true
load "-"                       # stdin

new_workbook
```

## データ読み込み（JSON / CSV）

`load` がワークブックを置き換えるのに対し，`read_text` / `read_json` / `read_csv` は
Ruby の値だけを返します．カレントワークブック・選択中のシート・スタイル ID は変更しません．

| 関数 | 戻り値 |
|------|--------|
| `read_text(path)` | ファイル内容（String） |
| `read_json(path)` | `JSON.parse` した Hash / Array |
| `read_csv(path, headers: false, col_sep: ",")` | 配列の配列，または `headers: true` でハッシュの配列 |

- `path` はカレントディレクトリ基準，または絶対パスです．`"-"` は stdin．
- 先頭の UTF-8 BOM は除去します．
- JSON のキーは文字列です．数値・真偽値・nil・ネストした配列/ハッシュに対応します．
- CSV のフィールドはすべて文字列です．数値として使う場合は `.to_i` / `.to_f` を使います．
- `headers: true` は 1 行目をキーにします．重複ヘッダーは後勝ち，短い行は nil，余分な列は無視します．
- `col_sep: "\t"` で TSV も読めます．
- 1 回の読み込みは 16MB，CSV は 10 万行までです．stdin は読み切りのため複数回は使えません．

### JSON の例

```ruby
new_workbook
sheet "Report"

data = read_json("data.json")
data["items"].each_with_index do |item, i|
  row = i + 2
  set "A#{row}", item["name"]
  set "B#{row}", item["score"]
end

to_xlsx "report.xlsx"
```

### CSV の例

```ruby
rows = read_csv("data.csv", headers: true)
rows.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row["name"]
  set "B#{r}", row["score"].to_i
end
```

`headers: false`（既定）では配列の配列になります．

```ruby
rows = read_csv("data.csv")
body = rows[1, rows.length - 1]
body.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row[0]
  set "B#{r}", row[1].to_i
end
```

## 編集

| 関数 | 説明 |
|------|------|
| `sheet(name)` | シートを選択する．なければ作成する |
| `set(ref, value, **opts)` | セルに値と書式を設定する |
| `formula(ref, expr, **opts)` | セルに数式を設定する |
| `style(range, **opts)` | 範囲に書式を適用する（既存書式はマージ） |
| `border(range, style:, color:)` | 範囲に罫線を適用する |
| `merge(range)` | セルを結合する |
| `col_width(col, width)` | 列幅を設定する |
| `row_height(row, height)` | 行の高さを設定する |
| `freeze_panes(row:, col:)` | 固定ペインを設定する |
| `set_range(anchor, rows, **opts)` | 2 次元配列を `anchor` から書き込む |
| `append_rows(rows, **opts)` | 使用範囲の下に A 列から行を追加する |
| `link(ref, target, tooltip: nil)` | ハイパーリンクを設定する |
| `unlink(ref)` | ハイパーリンクを解除する |
| `clear_range(range, mode:)` | 値・書式・両方をクリアする |
| `unmerge(range)` | 交差する結合を解除する |
| `copy_range(from, to)` | 値・数式・書式・リンクをコピーする |
| `insert_rows(at, count)` / `delete_rows(at, count)` | 行を挿入・削除する |
| `insert_cols(col, count)` / `delete_cols(col, count)` | 列を挿入・削除する |
| `hide_rows(from, to, hidden:)` / `hide_cols(from, to, hidden:)` | 行・列を非表示／表示する |
| `rename_sheet(old, new)` | シート名を変更する |
| `delete_sheet(name)` | シートを削除する |
| `move_sheet(name, index)` | シートを 1 始まりの位置へ移動する |
| `add_table(range, **opts)` / `remove_table(name)` / `tables` | テーブルを管理する |
| `add_conditional_format(range, rules)` / `remove_conditional_formats(range)` / `conditional_formats` | 条件付き書式を管理する |
| `add_chart(type, **opts)` / `remove_chart(id)` / `charts` | グラフを管理する |
| `write_text(path, text)` | 許可ディレクトリ内に任意テキストを書き出す |
| `value(ref)` | セルの値（キャッシュ値）を読み取る |
| `replace_ext(path, ext)` | ファイル名の拡張子を置き換える（例: `replace_ext("a.json", ".xlsx")` → `"a.xlsx"`） |

`set` / `formula` / `style` の書式オプション:

| オプション | 例 | 説明 |
|------------|----|------|
| `bold` / `italic` | `bold: true` | フォントスタイル |
| `size` | `size: 18` | フォントサイズ |
| `font` | `font: "Arial"` | フォント名 |
| `color` | `color: "FFFFFF"` | フォント色（RGB） |
| `fill` | `fill: "1F4E78"` | 塗りつぶし色（RGB） |
| `align` / `valign` | `align: :center` | 水平・垂直配置 |
| `wrap` | `wrap: true` | 折り返し |
| `num_fmt` | `num_fmt: "#,##0"` | 数値書式 |
| `border` / `border_color` | `border: :thin` | 罫線スタイルと色 |

未知の書式オプションはエラーになります（typo の検出のため）．

## 一括書き込み

大きな表には `set_range` / `append_rows` を使います．`values` は行の配列の配列で，
各セルはスカラーにします．

```ruby
set_range "A1", [["Name", "Score"], ["Alice", 10], ["Bob", 20]],
          bold: true
append_rows [["Carol", 30], ["Dave", 40]]
```

- `set_range(anchor, rows, **opts)` は `anchor` から書き込みます．`anchor` は
  単一セル (`"B2"`) でも範囲 (`"B2:C4"`) でもよいです．範囲指定の場合，行数・列数が
  範囲内に収まる必要があります．
- `append_rows(rows, **opts)` は使用範囲の直下，A 列から書き込みます．
- `set` の書式オプションは書き込む全セルに適用されます．
- `nil` は値をクリアします．書式オプション付きなら書式だけのセルになります．
- 1 回の書き込みは最大 100,000 セルです．

## シート操作

```ruby
rename_sheet "Data", "Report"
delete_sheet "Old"
move_sheet "Report", 1
```

- シート名は大文字小文字を無視して照合します．`move_sheet` の位置は 1 始まりです．
- 操作後はカレントシートが更新されます．カレントシートを削除した場合は次の残った
  シートが選ばれ，シートがなければ未選択になります．
- シート名の変更では数式参照やグラフの系列名に含まれる旧シート名は書き換えません．
  必要に応じて手動で更新してください．

## 行・列操作

```ruby
insert_rows 5, 2
delete_rows 10, 1
insert_cols "C", 1
delete_cols "D", 1

hide_rows 3, 5
hide_rows 3, hidden: false
hide_cols "B", "D"
```

- `insert_*` は指定行・列の前に挿入し，`delete_*` は指定行・列を削除します．
  行は 1 始まり，列は列記号で指定します．
- 結合，行高，列幅，固定ペイン，テーブル，オートフィルタ，条件付き書式，
  スパークライン，画像，グラフのアンカーはシフトします．
- **数式とグラフ系列の参照は書き換えません**．数式またはグラフがある場合は
  `insert_*` / `delete_*` に `force: true` が必要で，警告が出ます．
- 非表示フラグは XLSX に保存され，読み込み時にも復元されます．

## テーブル・条件付き書式・グラフ

```ruby
add_table "A1:C10", name: "Sales", style: "TableStyleMedium2"
remove_table "Sales"
tables

add_conditional_format "A1:A10", {
  "type" => "cell", "criteria" => ">", "value" => "5",
  "style" => {"fill" => {"type" => "pattern", "pattern" => 1, "color" => ["FFC7CE"]}}
}
remove_conditional_formats "A1:A10"
conditional_formats

add_chart "bar", anchor: "D2", cat: "A2:A5", val: "B2:B5",
          title: "Sales", name: "2026"
remove_chart "chart1"
charts
```

- テーブル名は大文字小文字を無視し，省略時は `Table1`, `Table2` ... になります．
  テーブル範囲は重複できません．
- 条件付き書式のルールは JSON の `ConditionalRule` フィールドを使います．
  `criteria` は `">"` などの Excel 形式と `greaterThan` などの別名を受け付けます．
  カラースケール以外のルールには `style` が必要です．
- グラフの種類は `col` / `bar` / `line` / `area` / `pie` / `doughnut` /
  `scatter` / `radar` です．シート名を含まない系列範囲にはカレントシート名を
  自動付与します．ID 省略時は `chart1`, `chart2` ... になります．
- `tables` / `conditional_formats` / `charts` はカレントシートの情報を返します．
- `write_text` は `--allow-dir` の制約下でテキストファイルを書き出します．

## シートの確認

`sheet(name)` でカレントシートを選択します．次の関数は選択状態を変更せずに確認できます．

| 関数 | 戻り値 |
|------|--------|
| `current_sheet` | カレントシート名の String．シート未選択なら `nil` |
| `current_sheet_info` | カレントシートの情報を持つ Hash．未選択なら `nil` |
| `sheet_names` | ワークブック内の全シート名を順番に並べた Array |
| `sheet_info(name)` | 指定シートの情報を持つ Hash．存在しなければ `nil` |
| `sheet?(name)` | シートが存在すれば `true` |

```ruby
sheet "Report"
puts current_sheet          # Report
puts sheet_names.inspect    # ["Report", "Data"]
puts current_sheet_info.inspect
# {"name"=>"Report", "index"=>1, "rows"=>8, "cols"=>5, "cells"=>40, "empty"=>false}

puts sheet_info("Data")["name"]
puts sheet?("data")         # true
```

`sheet_info` / `sheet?` は大文字小文字を無視し，カレントシートを変更しません．
`sheet_info(current_sheet)` は `current_sheet_info` と同じ形です．

`current_sheet_info` のキー:

- `name`: シート名
- `index`: 1 始まりのシート位置
- `rows` / `cols`: 使用範囲の最大行・最大列
- `cells`: 値または数式を持つセル数
- `empty`: 値・数式セルが 1 つもなければ `true`

書式だけのセルは `rows` / `cols` に含まれますが，`cells` には数えません．

## セルとレイアウトの確認

| 関数 | 戻り値 |
|------|--------|
| `cell(ref, compute: false)` | セル状態の Hash．セルが存在しなければ `nil` |
| `range_values(range = nil, compute: false)` | キャッシュ値の二次元 Array |
| `merges` | 結合範囲の Array |
| `col_widths` | `{"col"=>"A", "width"=>20.0, "hidden"=>false}` の Array |
| `row_heights` | `{"row"=>1, "height"=>30.0, "hidden"=>false}` の Array |
| `freeze_info` | `{"row"=>2, "col"=>0}` または `nil` |

```ruby
set "A1", 10, num_fmt: "#,##0", bold: true
cell("A1")
# {"t"=>"n", "v"=>10, "z"=>"#,##0",
#  "style"=>{"font"=>{"bold"=>true}}}

merges          # ["A1:B2"]
col_widths      # [{"col"=>"A", "width"=>20.0}]
row_heights     # [{"row"=>1, "height"=>30.0}]
freeze_info     # {"row"=>2, "col"=>0}
```

`cell` は JSON のセル形式と同じ `t` / `v` / `f` / `z` / `l` に加えて，
解決済みの `style` Hash を返します．書式だけのセルは `v` を持たず，
存在しないセルは `nil` になります．

`range_values` は空セルを `nil` にした二次元配列を返し，Ruby の型を保持します．
引数を省略するとカレントシートの使用範囲を返します．1 回の範囲は最大
100,000 セルです．数式セルはキャッシュ値を返します．評価が必要な場合は
`cell` / `range_values` に `compute: true` を指定します．

`merges` / `col_widths` / `row_heights` は明示的に設定されたレイアウトだけを
返します．非表示の行・列は `"hidden"=>true` で現れます．
`freeze_info` は固定ペインがなければ `nil` です．

## カレントシートの読み取り

次の関数はカレントシートをメモリ上で変換し，Ruby の値として返します．
標準出力やファイルには書き出しません．シートの切り替えは `sheet(name)` で行います．

| 関数 | 戻り値 |
|------|--------|
| `current_json(book: true, date_mode: :serial, compute: false)` | カレントシートの Hash |
| `workbook_json(book: true, date_mode: :serial, compute: false)` | ワークブック全体の Hash |
| `current_csv(headers: false, range: nil, compute: false)` | 文字列配列の配列，または `headers: true` で Hash 配列 |
| `current_md(mode: :f, first_row_header: false, compact: false, range: nil, compute: false)` | Markdown の String |
| `current_html(mode: :v, grid: false, range: nil, compute: false)` | HTML の String |

```ruby
sheet "Data"

json = current_json
json_flat = current_json(book: false)
book = workbook_json

rows = current_csv
rows = current_csv(headers: true)
markdown = current_md
html = current_html
```

- `current_json` はカレントシートだけを返します．`book: true`（既定）では
  `version` + `book` ラッパー，`book: false` ではシート単体の Hash になります．
- `workbook_json` は全シートを変換します．同じオプションなら，
  `to_json` で書き出したファイルを `read_json` した値と同じになります．
- `current_csv` の値は `read_csv` と同じく文字列です．数値は `.to_i` /
  `.to_f` で変換してください．
- 空のカレントシートでは `current_csv` は `[]`，`current_md` /
  `current_html` は `""` を返します．
- メモリ上の JSON は常に画像を base64 にします．`image_mode: :file` は
  指定できません．`current_json` はグラフを含みませんが，`workbook_json`
  は `to_json` と同じくグラフを含みます．

## 出力

出力関数の `path` を省略するか `"-"` を指定すると **標準出力** に書き出します．
文字列を指定すると **ファイル** に書き出します．既存ファイルは上書きします．

```ruby
to_xlsx "report.xlsx"   # ファイル
to_xlsx                 # 標準出力

to_json "report.json"
to_md   "report.md", mode: :both
to_html "report.html", grid: true
to_csv  "report.csv", sheet: "Report"
```

複数の形式を同時に出力できます．ファイル出力は一時ファイルに書いてから rename します．

### `to_xlsx`

```ruby
to_xlsx(path = nil, compute: false, autofit: false)
```

- `compute`: 数式を評価してキャッシュ値を埋める
- `autofit`: 列幅を内容に合わせて自動調整する

### `to_json`

```ruby
to_json(path = nil, date_mode: :serial, book: true, compute: false,
        image_mode: :base64, overwrite_images: false)
```

- `date_mode`: `:serial`（既定）/ `:display` / `:rfc3339`
- `book`: `true` で `version` + `book` ラッパー形式，`false` で単一シート形式
- `compute`: 数式を評価してから出力する
- `image_mode`: `:base64`（既定）/ `:file`
- `overwrite_images`: `image_mode: :file` で既存画像を上書きする

`image_mode: :file` の画像は，出力先ファイルと同じディレクトリ（標準出力の場合はカレントディレクトリ）に書き出されます．

### `to_md`

```ruby
to_md(path = nil, mode: :f, first_row_header: false, compact: false,
      range: nil, compute: false)
```

- `mode`: `:f`（数式優先，既定）/ `:v`（値優先）/ `:both`
- `first_row_header`: 最初の行をテーブルヘッダとして扱う
- `compact`: 列のパディングを抑制する
- `range`: `"A1:F20"` のような出力範囲
- `compute`: 数式を評価してから出力する

### `to_html`

```ruby
to_html(path = nil, mode: :v, grid: false, range: nil, compute: false)
```

- `mode`: `:f` / `:v`（既定）/ `:both`
- `grid`: 枠線未指定セルにグレーの細枠線を表示する
- `range`: 出力範囲
- `compute`: 数式を評価してから出力する

### `to_csv`

```ruby
to_csv(path = nil, sheet: nil, sheet_index: 0, range: nil, compute: false)
```

- `sheet`: シート名
- `sheet_index`: 1 始まりのシート番号（`sheet` が優先）
- `range`: 出力範囲
- `compute`: 数式を評価してから出力する

## 標準出力と標準エラー出力

| 出力 | 行き先 |
|------|--------|
| `to_xlsx` / `to_json` / `to_md` / `to_html` / `to_csv`（パス省略） | 標準出力 |
| `puts` / `print` / `STDOUT`（mruby 側） | 標準エラー出力 |
| 変換時の警告 | 標準エラー出力 |

`puts` は診断用として標準エラー出力に出ます．データ出力と混ざらないためです．

```sh
# 標準出力に Markdown を出す
cat input.json | json2xlsx macro to_md.rb > output.md
```

```ruby
# to_md.rb
load "-"
to_md
```

## CLI サブコマンドとの対応

| CLI | マクロ |
|-----|--------|
| `to-xlsx -i a.json -o b.xlsx` | `load "a.json"` + `to_xlsx "b.xlsx"` |
| `to-json -i a.xlsx -o b.json` | `load "a.xlsx"` + `to_json "b.json"` |
| `to-md -i a.xlsx -o b.md --mode both` | `load "a.xlsx"` + `to_md "b.md", mode: :both` |
| `to-html -i a.xlsx -o b.html --grid` | `load "a.xlsx"` + `to_html "b.html", grid: true` |
| `to-csv -i a.xlsx -o b.csv --sheet Sales` | `load "a.xlsx"` + `to_csv "b.csv", sheet: "Sales"` |
| `to-xlsx -i a.json -o b.xlsx --compute` | `load "a.json"` + `to_xlsx "b.xlsx", compute: true` |

## バッチ処理

`load` はカレントワークブックを置き換えるため，ループの中で複数ファイルを順に処理できます．
`new_workbook` は，`load` せずに毎回空のブックから組み立てる場合に使います．

```ruby
%w[input1.json input2.json].each do |src|
  load src
  to_xlsx replace_ext(src, ".xlsx")
end
```

入出力を明示的に対にすると，ファイル名の変換を避けられます．

```ruby
[
  ["data/a.json", "out/a.xlsx"],
  ["data/b.json", "out/b.xlsx"],
].each do |src, dst|
  load src
  to_xlsx dst
end
```

マクロ全体の実行時間・命令数には上限があるため，大量のファイルを処理するときは
`--max-time` / `--max-instructions` を指定してください．

## ファイル IO と sandbox

- `load` と `to_*` は Go 側のホスト関数として実装されています．`os.Open` / `os.Create` などの
  ファイル IO は Go が行うため，mruby 側に `File` / `IO` は不要です．
- mruby の sandbox ポリシーは Ruby レベルの `eval` / `load` / `require` / `File` / `IO` /
  `Network` を拒否します．上記の DSL `load` はホスト関数なので利用できます．
  マクロがファイルにアクセスできるのは DSL と出力関数経由だけです．
- ファイル IO は既定で **カレントディレクトリとその配下** だけを許可します．
- `--allow-dir DIR` を指定すると，**指定したディレクトリだけ**が許可されます．
  cwd も使う場合は `--allow-dir .` を明示してください．複数指定できます．

```bash
# cwd 配下のみ
json2xlsx macro script.rb

# cwd と /tmp/data を許可
json2xlsx macro script.rb --allow-dir . --allow-dir /tmp/data

# /tmp/sandbox のみ許可（cwd は許可されない）
json2xlsx macro script.rb --allow-dir /tmp/sandbox
```

- 相対パスは cwd 基準で解決します．symlink は実パスに解決し，許可ルート外への escape は拒否します．
- 出力は親ディレクトリの実パスを検査します．
- `load` した JSON の `pictures[].path` / `background.path` と，`to_json(image_mode: :file)` の
  画像出力先も同じ制限の対象です．`to_json` を stdout に出しつつ `image_mode: :file` を使う場合，
  画像の基準は cwd なので cwd を許可しておく必要があります．
- stdin / stdout は常に許可します．マクロファイル自体は `--allow-dir` の対象外です．
- `--allow-dir` のディレクトリは事前に存在している必要があります．
- MCP サーバからマクロは実行できません．

## 例

### 新規作成

```ruby
new_workbook
sheet "売上レポート"

set "A1", "2026年 売上レポート",
    bold: true, size: 18, color: "FFFFFF", fill: "1F4E78", align: :center
merge "A1:E1"

set "A2", "月", bold: true, fill: "D9E1F2"
set "B2", "売上", bold: true, fill: "D9E1F2"

set "A3", "1月"
set "B3", 120_000, num_fmt: "#,##0"
formula "B4", "SUM(B3:B3)", num_fmt: "#,##0"

col_width "A", 10
col_width "B", 16
freeze_panes row: 2

to_xlsx "report.xlsx", compute: true
to_md   "report.md", mode: :both, compute: true
```

完全なデモは [`samples/macros/report.rb`](../samples/macros/report.rb) にあります．

### 既存ファイルの変換

```ruby
load "input.xlsx"
to_json "output.json"
to_md   "output.md", mode: :both
```

[`samples/macros/convert.rb`](../samples/macros/convert.rb) も参照してください．

### データ JSON から CSV

```ruby
load "data.json", data_json: true
to_csv "data.csv"
```

## 埋め込み構成

```text
macro.rb
  → go-mrbc (Prism → RITE 04.00)
  → go-mrbvm (VM)
       prelude.rb: set / load / to_md などの DSL を定義
       __j2x_apply(json): Go 側のホスト関数
  → カレントの json2xlsx.Workbook を更新
  → to_xlsx は ConvertWorkbook，to_md / to_html / to_csv は Workbook 変換，
    to_json はメモリ上の XLSX を経由して既存変換を再利用
```

- mruby のホスト関数にはキーワード引数が渡らないため，prelude が `**opts` を
  `JSON.generate` で JSON に変換し，`__j2x_apply` 1 本にまとめて渡します．
- `load` は XLSX / JSON を自動判定し，グラフも `Workbook` に再付与します．
- `to_json` はカレントワークブックをメモリ上で XLSX にシリアライズし，
  CLI と同じ変換関数に渡します．そのため日付・画像・スタイルの扱いが CLI と揃います．
- `to_csv` は `ToCSVWorkbook` でワークブックから直接 CSV を生成します．
- `.mrb` を指定した場合も DSL を使えるように，prelude は実行前にコンパイルされます．

## 制限

- mruby 4.0.0 のサブセットです．未対応構文はコンパイル時にファイル名・行番号付きで失敗します．
- カレントワークブックは 1 つだけです．複数ブックの同時保持は未対応です．
- `to_info` と従来の `rows` アクセサは未対応です．メモリ上で読む場合は
  `range_values` / `current_json` / `current_csv` / `current_sheet_info` を使います．
- 数式は自動では評価されません．出力関数，`cell`，`range_values` の
  `compute: true` で評価されます．シート名の変更や行・列の挿入・削除では
  数式参照やグラフ系列の参照は書き換えられません．
- `value(ref)` が返すセル値はスカラー（文字列・数値・真偽値・nil）です．
  構造化されたセルデータが必要なら `current_json` を使います．
- 1 回の `style` / `border` で適用できる範囲は 100,000 セルまでです．
- `to_json` はメモリ上の XLSX を経由するため，JSON 入力の一部の表現
  （画像パスなど）は正規化されます．
- マクロは CLI 専用です．MCP サーバからは実行できません．

## AI エージェント向けスキル

AI エージェントにマクロを書かせるためのスキルを同梱しています。

- `skills/json2xlsx-mruby-macro-writer/SKILL.md`
- `skills/json2xlsx-mruby-macro-writer/SKILL.ja.md`

`load` / `read_json` / `read_csv`，`set` / `formula`，`to_*` の使い方に加えて，
よくある間違い，実行上限，検証手順を含みます。

## 依存関係

マクロは `go-mrbc` v0.1.1 と `go-mrbvm` v0.1.2 で実行されます．
