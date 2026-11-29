---
name: json2xlsx-mruby-macro-writer
description: json2xlsx の macro コマンド用に，ワークブックの読み込み，JSON / CSV の Ruby データとしての読み込み，セルの書式設定，XLSX / JSON / Markdown / HTML / CSV 出力を行う完全な mruby マクロを書くためのスキル．
---

# json2xlsx-mruby-macro-writer

次のような依頼で使います。

- XLSX を作成・編集する mruby マクロ
- JSON / CSV から XLSX への変換
- 既存ワークブックから XLSX / JSON / Markdown / HTML / CSV への変換
- 複数ファイルのバッチ変換

単なる SheetJS JSON や高レベルな `tables` JSON の出力には，
`sheetjs-json-writer` / `table-json-writer` を使ってください。

## 絶対ルール

- 完全に実行可能な `.rb` マクロを 1 つ出力する．断片化したり，出力呼び出しを省略したりしない．
- `json2xlsx macro` に `-i` / `-o` はない．マクロ自身が読み込みと書き出しを行う．
- ここに書かれた DSL だけを使う．`File` / `IO` / ネットワーク / `eval` / Ruby の `load` / `require` / gem は使わない．
- `puts` / `print` / `STDOUT` は診断用で stderr に出る．ワークブックの出力は `to_*` で stdout またはファイルに出す．
- 数式のキャッシュ値が必要なら，該当する `to_*` に `compute: true` を付ける．
- ファイル名の拡張子変換には `replace_ext` を使う．現在の mruby VM では Regexp を使った `sub` / `gsub` も動作する．
- コマンド実行環境があるなら `json2xlsx macro <file.rb>` で検証する．MCP の `json2xlsx_validate` / `json2xlsx_preview` はマクロの検証には使わない．
- マクロは CLI 専用．MCP にマクロ実行ツールはない．MCP しか使えない場合は `.rb` を書き，実行コマンドをユーザーに示す．
- ファイル IO は既定でカレントディレクトリ配下のみ．`--allow-dir` を指定すると指定ディレクトリだけが許可される．cwd も使うなら `--allow-dir .` を明示する．
- 実際に実行して確認していないのに，マクロが動いた・ファイルができたと報告しない．

## ワークフロー

1. 入力を決める
   - 新規: `new_workbook`
   - 既存ワークブック: `load`
   - 抽出用データ: `read_json` / `read_csv` / `read_text`
2. `sheet` / `set` / `formula` / `style` / `border` / `merge` / `col_width` / `row_height` / `freeze_panes` でワークブックを組み立てる．
3. `to_xlsx` / `to_json` / `to_md` / `to_html` / `to_csv` の出力を 1 つ以上入れる．
   `current_*` / `workbook_json` は読み取り専用で，出力には数えない．
4. 可能なら実行して生成物を確認する．
5. 最後にチェックリストを確認する．

## 基本形

### 新規ワークブック

```ruby
new_workbook
sheet "Report"
set "A1", "Title", bold: true, size: 16
formula "B2", "SUM(B3:B5)", num_fmt: "#,##0"
to_xlsx "report.xlsx", compute: true
```

### 既存ワークブックの編集

```ruby
load "input.xlsx"
sheet "Report"
set "A1", "Updated"
to_xlsx "output.xlsx"
```

### JSON データ

```ruby
new_workbook
sheet "Data"

data = read_json("data.json")
data["items"].each_with_index do |item, i|
  row = i + 2
  set "A#{row}", item["name"]
  set "B#{row}", item["score"]
end

to_xlsx "data.xlsx"
```

### CSV データ

```ruby
new_workbook
sheet "Data"

rows = read_csv("data.csv", headers: true)
rows.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row["name"]
  set "B#{r}", row["score"].to_i
end

to_xlsx "data.xlsx"
```

## DSL リファレンス

### ワークブックの読み込み

| 関数 | 説明 |
|---|---|
| `new_workbook` | カレントワークブックを空にする |
| `load(path, data_json: false, table_json: false)` | XLSX またはワークブック JSON を読み込み，カレントを置き換える |

- `load` は XLSX / JSON を自動判定する．JSON は SheetJS / データ JSON / table JSON を受け付ける．
- `load` はカレントを置き換え，シート選択・スタイル ID・画像の基準ディレクトリをリセットする．
- `load "-"` は stdin．
- `load` はワークブック用．任意の JSON データを読むには `read_json` を使う．
- `load` の前に `new_workbook` を置く必要はない．

### データ読み込み

これらは Ruby の値を返すだけで，カレントワークブック・シート選択・スタイル ID を変更しない．

| 関数 | 戻り値 |
|---|---|
| `read_text(path)` | ファイル内容（String） |
| `read_json(path)` | `JSON.parse` した Hash / Array |
| `read_csv(path, headers: false, col_sep: ",")` | 配列の配列，または `headers: true` でハッシュの配列 |

- JSON のキーは文字列．`data["items"]` のようにアクセスする．
- 提供された JSON の実際の構造に合わせる．`items` キーがあると決めつけない．
- JSON の値は型を保持する．数値・文字列・真偽値・nil・ネストした配列/ハッシュに対応．
- CSV のフィールドはすべて文字列．数値にする場合は `.to_i` / `.to_f` を使う．
- `headers: true` は 1 行目をキーにする．重複ヘッダーは後勝ち，短い行は `nil`，余分な列は無視．
- TSV は `col_sep: "\t"`．
- `path` に `"-"` を指定すると stdin．stdin は読み切りで，複数回は使えない．
- 先頭の UTF-8 BOM は除去する．
- 1 回の読み込みは 16MB，CSV は 10 万行まで．

### シートの確認

| 関数 | 戻り値 |
|---|---|
| `current_sheet` | カレントシート名，未選択なら `nil` |
| `current_sheet_info` | `name` / `index` / `rows` / `cols` / `cells` / `empty` を持つ Hash |
| `sheet_names` | 全シート名の Array |
| `sheet_info(name)` | 指定シートの情報 Hash．存在しなければ `nil` |
| `sheet?(name)` | シートが存在すれば `true` |

```ruby
sheet "Data"
puts current_sheet          # Data
puts sheet_names.inspect    # ["Data", "Report"]
puts current_sheet_info["rows"]
puts sheet?("data")         # true
```

- シートの切り替えは `sheet(name)`．存在しなければ作成する．
- `load` は先頭シートを選択する．`new_workbook` 後はシート未選択．
- `current_sheet_info["cells"]` は値・数式セルの数．書式だけのセルは `rows` / `cols` にだけ影響する．
- `sheet_info` / `sheet?` は大文字小文字を無視し，カレントシートを変更しない．

### セルとレイアウトの確認

| 関数 | 戻り値 |
|---|---|
| `cell(ref, compute: false)` | `t` / `v` / `f` / `z` / `l` / `style` を持つ Hash．なければ `nil` |
| `range_values(range = nil, compute: false)` | キャッシュ値の二次元 Array |
| `merges` | 結合範囲の Array |
| `col_widths` | `{"col", "width"}` の Array |
| `row_heights` | `{"row", "height"}` の Array |
| `freeze_info` | `{"row", "col"}` または `nil` |

```ruby
set "A1", 10, num_fmt: "#,##0", bold: true
cell("A1")["v"]                 # 10
cell("A1")["z"]                 # "#,##0"
cell("A1")["style"]["font"]["bold"]

range_values("A1:C3")
range_values                    # 使用範囲
merges
col_widths
row_heights
freeze_info
```

- `cell` は存在しないセルで `nil`．書式だけのセルは `style` を持ち `v` を持たない．
- `range_values` は空セルを `nil` にし，Ruby の型を保持する．最大 100,000 セル．
- `cell` / `range_values` は数式のキャッシュ値を返す．評価するには `compute: true` を渡す．
- レイアウトの getter は明示的に設定された値だけを返す．

### カレントシートの読み取り

Ruby の値を返すだけで，stdout やファイルには書き出さない．

| 関数 | 戻り値 |
|---|---|
| `current_json(book: true, date_mode: :serial, compute: false)` | カレントシートの Hash |
| `workbook_json(book: true, date_mode: :serial, compute: false)` | ワークブック全体の Hash |
| `current_csv(headers: false, range: nil, compute: false)` | 文字列配列の配列，`headers: true` で Hash 配列 |
| `current_md(mode: :f, first_row_header: false, compact: false, range: nil, compute: false)` | Markdown の String |
| `current_html(mode: :v, grid: false, range: nil, compute: false)` | HTML の String |

```ruby
sheet "Data"
json = current_json
rows = current_csv(headers: true)
markdown = current_md
```

- `current_*` はカレントシートだけを対象にする．先に `sheet(name)` で選択する．
- `current_json` の既定は `version` + `book` ラッパー．シート単体にするには `book: false`．
- `workbook_json` は同じオプションの `to_json` を `read_json` した値と同じになる．
- `current_json` はグラフを含まない．`workbook_json` は含む．
- メモリ上の JSON は画像を base64 にする．
- CSV の値は `read_csv` と同じく文字列．
- 空シートでは `current_csv` は `[]`，`current_md` / `current_html` は `""`．

### 編集

| 関数 | 説明 |
|---|---|
| `sheet(name)` | シートを選択する．なければ作成する |
| `set(ref, value, **opts)` | セルに値と書式を設定する |
| `formula(ref, expr, **opts)` | セルに数式を設定する |
| `style(range, **opts)` | 範囲に書式を適用する（既存書式はマージ） |
| `border(range, style:, color:)` | 範囲に罫線を適用する |
| `merge(range)` | セルを結合する |
| `col_width(col, width)` | 列幅を設定する |
| `row_height(row, height)` | 行の高さを設定する |
| `freeze_panes(row:, col:)` | 固定ペインを設定する |
| `set_range(anchor, rows, **opts)` | 2 次元配列をアンカーから書き込む |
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
| `write_text(path, text)` | 任意テキストを書き出す |
| `value(ref)` | セルのキャッシュ値を読み取る |
| `replace_ext(path, ext)` | 最後の拡張子を置き換える |

`set` / `formula` / `style` の書式オプション:

| オプション | 例 | 説明 |
|---|---|---|
| `bold` / `italic` | `bold: true` | フォントスタイル |
| `size` | `size: 18` | フォントサイズ |
| `font` | `font: "Arial"` | フォント名 |
| `color` | `color: "FFFFFF"` | フォント色 |
| `fill` | `fill: "1F4E78"` | 塗りつぶし色 |
| `align` / `valign` | `align: :center` | 水平・垂直配置 |
| `wrap` | `wrap: true` | 折り返し |
| `num_fmt` | `num_fmt: "#,##0"` | 数値書式 |
| `border` / `border_color` | `border: :thin` | 罫線スタイルと色 |

ルール:

- `set` に渡せるのは String / Integer / Float / true / false / nil のスカラーだけ．Hash / Array は渡さない．
- 数式は `formula` を使う．`set` に `=` で始まる数式文字列を渡さない．
- 数式の式には通常，先頭の `=` を付けない．
- `value(ref)` はキャッシュ値だけを返す．マクロが追加した数式は，`compute: true` を使うまで値を持たない．
- `freeze` ではなく `freeze_panes` を使う．
- 未知の書式オプションはエラーになる．存在しないオプション名を書かない．
- シート名は 31 文字以内．`[]:*?/\` は使えない．

### リンクと範囲編集

```ruby
link "A1", "https://example.com", tooltip: "Example"
unlink "A1"
write_text "notes.txt", text

clear_range "A1:C10"                 # 値・書式・リンク
clear_range "A1:C10", mode: :values
clear_range "A1:C10", mode: :styles
unmerge "A1:B2"
copy_range "A1:C10", "E1"
```

- `copy_range` は値・数式・書式・リンクをコピーし，コピー元の空セルでコピー先もクリアする．
- `clear_range` / `copy_range` は最大 100,000 セル．
- `write_text` は `--allow-dir` の制約下．`"-"` で stdout．
- `unmerge` は交差する結合を解除する．

### 行・列操作

```ruby
insert_rows 5, 2
delete_rows 10, 1
insert_cols "C", 1
delete_cols "D", 1
hide_rows 3, 5
hide_cols "B", "D"
```

- 行は 1 始まり，列は列記号．
- 数式・グラフ参照は書き換えない．数式やグラフがある場合は `force: true` が必要．
- 非表示フラグは XLSX に保存・復元される．

### テーブル・条件付き書式・グラフ

```ruby
add_table "A1:C10", name: "Sales", style: "TableStyleMedium2"
remove_table "Sales"
tables

add_conditional_format "A1:A10", {
  "type" => "cell", "criteria" => ">", "value" => "5",
  "style" => {"fill" => {"type" => "pattern", "pattern" => 1, "color" => ["FFC7CE"]}}
}
conditional_formats
remove_conditional_formats "A1:A10"

add_chart "bar", anchor: "D2", cat: "A2:A5", val: "B2:B5", title: "Sales"
charts
remove_chart "chart1"
```

- テーブル名は省略時 `Table1`, `Table2` ...．範囲は重複不可．
- 条件付き書式の `criteria` は `">"` などの Excel 形式と `greaterThan` などの別名を受け付ける．
  カラースケール以外は `style` が必要．
- グラフ種類: `col` / `bar` / `line` / `area` / `pie` / `doughnut` / `scatter` / `radar`．
- シート名を含まない系列範囲にはカレントシート名を付与する．
- `tables` / `conditional_formats` / `charts` はカレントシートの情報を返す．

### 一括書き込み

```ruby
set_range "A1", [["Name", "Score"], ["Alice", 10], ["Bob", 20]], bold: true
append_rows [["Carol", 30], ["Dave", 40]]
```

- `values` は行の配列の配列．各セルはスカラー．
- `set_range` はセル (`"B2"`) または範囲 (`"B2:C4"`) をアンカーにする．範囲指定では値が収まる必要がある．
- `append_rows` は使用範囲の直下，A 列から追加する．
- 書式オプションは書き込む全セルに適用される．
- 1 回の書き込みは最大 100,000 セル．

### シート操作

```ruby
rename_sheet "Data", "Report"
delete_sheet "Old"
move_sheet "Report", 1
```

- シート名は大文字小文字を無視．`move_sheet` の位置は 1 始まり．
- 操作後はカレントシートが更新される．
- 名前変更では数式参照は自動更新されない．必要なら手動で更新する．

### 出力

| 関数 | オプション |
|---|---|
| `to_xlsx(path = nil, compute: false, autofit: false)` | 数式評価・列幅自動調整 |
| `to_json(path = nil, date_mode: :serial, book: true, compute: false, image_mode: :base64, overwrite_images: false)` | 日付・book ラッパー・画像 |
| `to_md(path = nil, mode: :f, first_row_header: false, compact: false, range: nil, compute: false)` | Markdown の表示モードと範囲 |
| `to_html(path = nil, mode: :v, grid: false, range: nil, compute: false)` | HTML の表示モードと枠線 |
| `to_csv(path = nil, sheet: nil, sheet_index: 0, range: nil, compute: false)` | シート選択と範囲 |

- `path` を省略するか `"-"` を指定すると stdout．
- 文字列を指定するとファイル．既存ファイルは上書きされる．
- ファイル IO は許可ディレクトリ内に限られる．既定はカレントディレクトリとその配下．`--allow-dir DIR`（複数可）を指定すると allowlist になり，cwd も使うには `--allow-dir .` を明示する．
- `to_json` は既定で book ラッパー形式．単一シート形式にするには `book: false`．
- `date_mode` は `:serial` / `:display` / `:rfc3339`．
- `image_mode` は `:base64` / `:file`．
- Markdown / HTML の `mode` は `:f`（数式優先）/ `:v`（値優先）/ `:both`．
- `sheet_index` は 1 始まり．
- 複数出力も可能．ただし stdout に複数のバイナリ/テキストを出すと連結されるので，明示的に求められていない限り避ける．
- 変換時の警告は stderr に出て，マクロは継続する．

## 例

### 書式付きレポート

```ruby
new_workbook
sheet "Sales"

set "A1", "2026 Sales Report",
    bold: true, size: 18, color: "FFFFFF", fill: "1F4E78", align: :center
merge "A1:D1"
row_height 1, 32

set "A2", "Month",  bold: true, fill: "D9E1F2"
set "B2", "Sales",  bold: true, fill: "D9E1F2"
set "C2", "Cost",   bold: true, fill: "D9E1F2"
set "D2", "Profit", bold: true, fill: "D9E1F2"

set "A3", "Jan"
set "B3", 120_000, num_fmt: "#,##0"
set "C3",  80_000, num_fmt: "#,##0"
formula "D3", "B3-C3", num_fmt: "#,##0"

formula "B4", "SUM(B3:B3)", num_fmt: "#,##0", bold: true
formula "C4", "SUM(C3:C3)", num_fmt: "#,##0", bold: true
formula "D4", "B4-C4",      num_fmt: "#,##0", bold: true

border "A2:D4", style: :thin, color: "8EA9DB"
col_width "A", 10
col_width "B", 14
col_width "C", 14
col_width "D", 14
freeze_panes row: 2

to_xlsx "sales.xlsx", compute: true
```

### JSON の抽出

```ruby
new_workbook
sheet "Items"

set "A1", "Name", bold: true
set "B1", "Score", bold: true

data = read_json("data.json")
data["items"].each_with_index do |item, i|
  row = i + 2
  set "A#{row}", item["name"]
  set "B#{row}", item["score"]
end

to_xlsx "items.xlsx"
```

### CSV（ヘッダーあり）

```ruby
new_workbook
sheet "Items"

set "A1", "Name", bold: true
set "B1", "Score", bold: true

rows = read_csv("data.csv", headers: true)
rows.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row["name"]
  set "B#{r}", row["score"].to_i
end

to_xlsx "items.xlsx"
```

### CSV（配列）

```ruby
new_workbook
sheet "Items"

rows = read_csv("data.csv")
body = rows[1, rows.length - 1]

set "A1", rows[0][0], bold: true
set "B1", rows[0][1], bold: true

body.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row[0]
  set "B#{r}", row[1].to_i
end

to_xlsx "items.xlsx"
```

### 既存ワークブックの変換

```ruby
load "input.xlsx"

to_json "output.json", date_mode: :rfc3339
to_md   "output.md", mode: :both
to_html "output.html", grid: true
to_csv  "output.csv"
```

### バッチ変換

```ruby
%w[input1.json input2.json].each do |src|
  load src
  to_xlsx replace_ext(src, ".xlsx")
end
```

大量に処理する場合は上限を広げます。

```sh
json2xlsx macro batch.rb --max-time 30s --max-instructions 20000000
```

既定値はマクロ全体で 3 秒 / 500 万命令です．

## よくある間違い

- 任意の JSON に `load "data.json"` を使う．→ `read_json "data.json"` を使う．
- JSON のハッシュを `data.items` でアクセスする．→ `data["items"]`．
- `set` に Hash / Array を渡す．→ 先にスカラーを取り出す．
- CSV の文字列を数値として使う．→ `.to_i` / `.to_f`．
- `compute: true` を忘れて，`to_xlsx` / `to_json` / `to_csv` に数式結果が出ないと期待する．
- `json2xlsx macro` に `-i` / `-o` を付ける．
- `to_*` の出力呼び出しを忘れる．`current_*` は出力ではない．
- `sheet` / `load` でシートを選ぶ前に `current_*` を呼ぶ．
- `current_json` に全シートが入ると思い込む．全体は `workbook_json`．
- 数式や書式が必要なのに `value(ref)` を使う．→ `cell(ref)`．
- `range_values` が数式を評価すると思い込む．→ `compute: true` を渡す．
- 大きな表を 1 セルずつ `set` する．→ `set_range` / `append_rows`．
- シート名を変更して数式参照も自動更新されると思う．
- 数式やグラフがあるブックで `force: true` なしに行・列を挿入・削除する．
- カラースケール以外の条件付き書式に `style` を付け忘れる．
- `File` / `IO` / `eval` / `require` / ネットワークを使う．
- `freeze` を使う．→ `freeze_panes`．
- 複数の出力を stdout に出して，別ストリームになると思い込む．
- 大量ファイルを処理するのに `--max-time` / `--max-instructions` を上げない．
- `--allow-dir` なしでカレントディレクトリ外に書き込む．
- `--allow-dir` を指定すれば cwd も自動許可されると誤解する．
- バッチで同じ出力パスを繰り返す．
- MCP の `json2xlsx_validate` / `json2xlsx_preview` をマクロに使う．

## 検証

コマンド実行環境がある場合:

1. マクロを `.rb` として保存する．
2. `json2xlsx macro file.rb` を実行する．
3. バッチなら `--max-time` / `--max-instructions` を付ける．
4. `json2xlsx info -i out.xlsx` / `json2xlsx to-md` / `json2xlsx to-json` で生成物を確認する．
5. エラーは `file.rb:行` 形式で出るので，その行を修正する．
6. 実行できない場合は「実行していない」と明示し，ユーザーに実行コマンドを提示する．

## 最終チェックリスト

- 完全に実行可能な `.rb` になっているか？
- 意図したワークブックまたはデータを読んでいるか？
- `to_*` の出力を 1 つ以上書いているか？
- `current_*` を使う前にシートを選択しているか？
- JSON のキーを文字列でアクセスしているか？
- CSV の数値を必要に応じて変換しているか？
- 数式の値が必要なときに `compute: true` を付けているか？
- バッチで出力パスが重複していないか？
- ファイルパスが許可ディレクトリ（`--allow-dir`）内か？
- バッチの実行上限は足りているか？
- `-i` / `-o` / `File` / `IO` を避けているか？

## 参照

- [マクロ DSL ドキュメント](../../docs/macro.ja.md)
- [レポートのサンプル](../../samples/macros/report.rb)
- [変換のサンプル](../../samples/macros/convert.rb)
- [バッチのサンプル](../../samples/macros/batch.rb)
- [JSON / CSV 読み込みのサンプル](../../samples/macros/read_data.rb)
