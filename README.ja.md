# json2xlsx

[ [English](README.md) | 日本語 ]

`json2xlsx` は，SheetJS風の JSON または二次元配列形式の JSON から Excel の `.xlsx` ファイルを生成する Go 製 CLI ツールです．Go 側は **JSON → XLSX 変換だけ** を担当し，AI 呼び出しは含みません．[1][2]

あわせて，AI に SheetJS 風 JSON を安定して出力させるためのスキル `sheetjs-json-writer`（`skills/` ディレクトリに同梱）を併用する想定です．[3][4]

## 目的

このプロジェクトの目的は，次の 2 段階を分離して扱うことです．

1. AI が表や集計内容を **SheetJS 風 JSON** として出力する．
2. `json2xlsx` がその JSON を読み取り，`.xlsx` に変換する．[5]

全体を通して JSON は SheetJS 風を扱いますが，外部ツールとのデータやり取りの利便性のために，二次元配列形式の JSON の入力も受け付けます．

この分離により，Go ツールは軽量・テスト容易・OSS 公開しやすい構成になります．

### なぜ `json2xlsx` を使うのか — AI 生成コードの非決定性を排除する

AI コーディングツールに「その場で XLSX を生成するコードを書かせる」ことでも一見同じ目的は達成できますが，以下の問題があります：

- **非決定性** — 同じプロンプトでも毎回異なるコード・異なる出力になり得る．品質の再現が保証されない．
- **実行リスク** — AI が生成したコードをその場で実行する必要がある．ライブラリのインストール・バージョン競合・潜在的なセキュリティ問題が発生し得る．
- **デバッグ困難** — 出力がおかしいとき，「コードのどこが間違っているか」を人間が追う必要がある．

`json2xlsx` はこの問題を **「AI に JSON だけを出させる」** ことで解決します：

- **JSON は決定論的** — 同じ JSON なら常に同じ XLSX が得られる．AI の「ブレ」は JSON 生成に閉じ込められ，変換パイプラインは安定．
- **実行不要** — AI は JSON を出力するだけでよく，コードを実行する必要がない（JSON の検証は軽い）．
- **デバッグが人間に優しい** — JSON は人間が読んで編集できる．間違いがあれば直接修正して再変換できる．
- **ツールは独立テスト可能** — `json2xlsx` 自体の品質は一度担保すれば使い回せる．毎回テストする必要がない．

要するに **「AI にコードを書かせる」ではなく「AI にデータを出させる」** という設計思想で，LLM の非決定性を吸収するレイヤーとして JSON を挟んでいる点が本質的な違いです．

## 特徴

- Go 1.25+ で動作する軽量 CLI．[2]
- 主要依存は `excelize` (XLSX 読み書き)，`jsonschema/v6` (JSON バリデーション)，`modelcontextprotocol/go-sdk` (MCP サーバ)．[1]
- SheetJS 風の Cell Object に加え，シンプルな二次元配列形式の JSON を入力できる．[4][3]
- **高レベルな table JSON** — `--table-json` で `tables` / `header` / `rows` 形式を受け付ける．列単位の書式，名前付きスタイル，数式テンプレート，固定ペイン，オートフィルタに対応する．
- **MCP サーバ** — `json2xlsx mcp` で変換・検証・プレビュー・情報取得・スキーマ resources をローカル MCP クライアントに公開する．
- 基本表，数式，改行，枠線，色，数値書式，リンク，固定ペインなどをサポート（二次元配列形式は数式やスタイルには非対応）．
- AI 生成部を切り離しているため，任意の LLM と組み合わせやすい．
- **グラフ生成** — 棒・折れ線・円・散布図など 8 種類のチャートをサポート．タイトル・凡例・軸・データラベルも設定可能．
- **画像埋め込み** — ファイルパスまたは base64 データからシートに画像を埋め込み可能．シートの背景画像にも対応．
- **日本語対応** — 系列名に日本語（例: `予算`，`実績`）が含まれていても Excel 凡例に正しく表示されます．

## インストール

### `go install`（推奨）

```bash
go install github.com/onohiroki/json2xlsx/cmd/json2xlsx@latest
```

### ローカルビルド

```bash
git clone git@github.com:onohiroki/json2xlsx.git
cd json2xlsx
go build -o json2xlsx ./cmd/json2xlsx
```

## 使い方

`json2xlsx` は単一バイナリの CLI で，XLSX と JSON を相互変換します．サブコマンドは `to-json` (XLSX → JSON)，`to-xlsx` (JSON → XLSX)，`to-md` (JSON / XLSX → Markdown テーブル)，`to-html` (JSON / XLSX → HTML `<table>`)，`to-csv` (JSON / XLSX → CSV)，`info` (入力のサマリ)，`eval` (数式の単体評価)，`functions` (対応関数一覧)，`macro` (mruby マクロの実行)，`mcp` (ローカル stdio MCP サーバ)，`schema` (入力 JSON スキーマの表示) の 11 種類で，**サブコマンドを省略した場合は `to-xlsx` として動作**します．

### `to-json` — XLSX → JSON

XLSX を読み込み，`json2xlsx` に入力可能な JSON (セルマップ形式) を出力します．

```bash
json2xlsx to-json -i input.xlsx -o output.json
json2xlsx to-json -i input.xlsx -o output.json --date-display
json2xlsx to-json -i input.xlsx -o output.json --date-rfc3339
json2xlsx to-json -i input.xlsx -o output.json --image-mode file
json2xlsx to-json -i input.xlsx -o output.json --image-mode file --overwrite-images
```

`-i` を省略すると標準入力，`-o` を省略すると標準出力を使います．

```bash
cat input.xlsx | json2xlsx to-json > output.json
```

日時セル (`t: "d"`) は，デフォルトでは Excel の内部シリアル値を数値として `v` に出力します．
`--date-rfc3339` を指定すると RFC3339 (UTC) 文字列を `v` に出力します（ラウンドトリップ可能）．
`--date-serial` を明示的に指定してもデフォルトと同じ動作です（互換性のためのエイリアス）．
時刻だけの値 (`9:05`) は **日付なしの時刻** として扱います．

`--date-display` は **非推奨** です．Excel の表示文字列を出力しますが，日付表示形式はロケール依存のため `to-xlsx` で確実にラウンドトリップできません．
ラウンドトリップ可能な人読可能な出力には `--date-rfc3339` を，人読表示には `to-md` / `to-html` を使用してください．

**画像出力モード** — `--image-mode` で XLSX 内の画像の出力方法を制御します：
- `base64`（デフォルト）: JSON 出力内に base64 エンコードされた画像データを `data` フィールドとして埋め込みます．
- `file`: 画像を個別のファイル（`image_1.png`，`image_2.jpg` など）として JSON 出力と一緒に保存します．JSON 内の `path` フィールドがファイルを参照します．既存の画像ファイルがある場合は「already exists」エラーになります．上書きするには `--overwrite-images` を指定してください．画像は JSON と同じディレクトリの一時ディレクトリにステージされ，JSON の書き込みが成功した後に最終ファイルへ移動されます．

### `to-xlsx` — JSON → XLSX (デフォルト)

JSON を読み込み，`.xlsx` を出力します．デフォルトでは SheetJS 形式の Workbook JSON を受け付けます．`--data-json` を指定すると，二次元配列（例: `[["A", 1], ["B", 2]]`），オブジェクト配列，Map-of-Arrays の各形式に対応します．データ JSON 形式（`--data-json`）では数式やスタイルは指定できません．`--table-json` を指定すると，後述する高レベルな table 形式を受け付けます．

```bash
json2xlsx to-xlsx -i input.json -o output.xlsx
json2xlsx to-xlsx -i data.json -o output.xlsx --data-json
json2xlsx to-xlsx -i table.json -o output.xlsx --table-json
```

`--compute` を指定すると，キャッシュ値 (`v`) がない数式 (`t: "f"`) を組み込みの数式エンジンで評価します．評価に失敗したセルはスキップされ，警告が stderr に出力されます．

```bash
json2xlsx to-xlsx -i input.json -o output.xlsx --compute
```

### `macro` — mruby マクロ

mruby で書かれたマクロ (`.rb`) または RITE 04.00 バイトコード (`.mrb`) を実行します．
マクロはカレントワークブックに対して `load` で入力，`set` / `formula` などで編集，
`to_xlsx` / `to_json` / `to_md` / `to_html` / `to_csv` で出力します．入出力はマクロ内で指定します．

```bash
json2xlsx macro samples/macros/report.rb
```

出力先はパス省略時に標準出力，パス指定時にファイルです．`puts` は標準エラー出力に出ます．
バッチ処理では `--max-time` / `--max-instructions` で実行上限を変更できます．
ファイル IO は既定でカレントディレクトリ配下のみ許可され，`--allow-dir` で追加できます（指定時は cwd も明示が必要）．
`read_json` / `read_csv` を使うと，JSON / CSV を Ruby の配列・ハッシュとして読んでセルに代入できます．
`current_json` / `current_csv` / `current_md` / `current_html` でカレントシートをメモリ上で読み取れ，
`workbook_json` でワークブック全体，`current_sheet` / `sheet_names` / `cell` / `range_values`
でシート・セル・レイアウトを確認できます．一括書き込みは `set_range` / `append_rows`，
シート操作は `rename_sheet` / `delete_sheet` / `move_sheet`，
構造変更は `insert_rows` / `insert_cols` / `hide_rows` / `hide_cols` を使います．
ハイパーリンク，テーブル，条件付き書式，グラフも操作できます．
AI エージェントにマクロを書かせるためのスキルは [skills/json2xlsx-mruby-macro-writer/](skills/json2xlsx-mruby-macro-writer/) にあります．
DSL とファイル IO の詳細は [docs/macro.ja.md](docs/macro.ja.md) を参照してください．

### 数式エンジン

組み込みの数式エンジンはセル単位で数式を評価します．以下に対応一覧を示します．

**文字列リテラル:** `"Hello"` (ダブルクォートで囲む．`""` はエスケープで 1 つの `"` を表す)

**連結演算子:** `&`

**算術演算子:** `+`, `-`, `*`, `/`

**比較演算子:** `<`, `>`, `=`, `<=`, `>=`, `<>` (等しくない)．比較結果は `1` (真) または `0` (偽) です．文字列同士は大文字小文字を区別せず比較します．型混在時は「数値 < 文字列」の順序規則に従います (Excel 準拠)．

**クロスシート参照:** `Sheet1!A1`，`'Sales 2026'!A1`，`'売上'!A1` に対応します．シート名は大文字小文字を区別しません．`SUM(Sales!D2:D5)` のような範囲参照は，集計系・条件系・ルックアップ系の関数で利用できます．3D 参照 (`Sheet1:Sheet3!A1`) と外部ブック参照 (`[Book.xlsx]Sheet1!A1`) は未対応です．空白や非 ASCII 文字を含むシート名はクォートしてください．

**対応関数:**

| 関数 | 説明 |
|------|------|
| `SUM(n1, n2, ...)` | 数値の合計 |
| `AVERAGE(n1, n2, ...)` | 算術平均 |
| `COUNT(n1, n2, ...)` | 数値セルの個数 |
| `COUNTA(n1, n2, ...)` | 空でないセルの個数 |
| `MIN(n1, n2, ...)` | 最小値 |
| `MAX(n1, n2, ...)` | 最大値 |
| `ABS(x)` | 絶対値 |
| `ROUND(x, digits)` | 指定桁数に丸める |
| `ROUNDUP(x, digits)` | 切り上げ |
| `ROUNDDOWN(x, digits)` | 切り捨て |
| `INT(x)` | 整数部 |
| `TRUNC(x, digits)` | 0 に向かって切り詰め |
| `SIGN(x)` | x の符号 (-1, 0, または 1) |
| `PI()` | 円周率 (3.14159...) |
| `RAND()` | 0 以上 1 未満の乱数 |
| `PRODUCT(n1, n2, ...)` | 乗算 |
| `SUMPRODUCT(a1, a2, ...)` | 要素ごとの積の和 |
| `POWER(x, y)` | x の y 乗 |
| `SQRT(x)` | 平方根 |
| `LN(x)` | 自然対数 |
| `LOG(x, [base])` | 対数 (底省略で自然対数) |
| `LOG10(x)` | 常用対数 |
| `EXP(x)` | e の x 乗 |
| `MOD(x, y)` | x / y の剰余 |
| `FLOOR(x, significance)` | 指定した倍数に切り下げ |
| `CEILING(x, significance)` | 指定した倍数に切り上げ |
| `SIN(x)` | 正弦 (ラジアン) |
| `COS(x)` | 余弦 (ラジアン) |
| `TAN(x)` | 正接 (ラジアン) |
| `ASIN(x)` | 逆正弦 |
| `ACOS(x)` | 逆余弦 |
| `ATAN(x)` | 逆正接 |
| `ATAN2(x, y)` | y/x の逆正接 |
| `DEGREES(x)` | ラジアンを度に変換 |
| `RADIANS(x)` | 度をラジアンに変換 |
| `SINH(x)` | 双曲線正弦 |
| `COSH(x)` | 双曲線余弦 |
| `TANH(x)` | 双曲線正接 |
| `ASINH(x)` | 逆双曲線正弦 |
| `ACOSH(x)` | 逆双曲線余弦 |
| `ATANH(x)` | 逆双曲線正接 |
| `FACT(x)` | 階乗 |
| `MEDIAN(n1, n2, ...)` | 中央値 |
| `STDEV.S(n1, n2, ...)` | 標本標準偏差 |
| `STDEV.P(n1, n2, ...)` | 母標準偏差 |
| `VAR.S(n1, n2, ...)` | 標本分散 |
| `VAR.P(n1, n2, ...)` | 母分散 |
| `RANK(x, range, [order])` | 範囲内での順位 (0=降順, 非0=昇順) |
| `RANK.EQ(x, range, [order])` | RANK の別名 |
| `LARGE(range, k)` | k 番目に大きい値 |
| `SMALL(range, k)` | k 番目に小さい値 |
| `IF(cond, t_val, f_val)` | 条件分岐 (cond != 0 → t_val, それ以外 → f_val) |
| `IFERROR(expr, fallback)` | エラー時にフォールバック値を返す |
| `AND(n1, n2, ...)` | 論理積 (すべて非ゼロなら 1) |
| `OR(n1, n2, ...)` | 論理和 (いずれか非ゼロなら 1) |
| `NOT(x)` | 論理否定 (ゼロなら 1) |
| `SUMIF(check_range, criteria, [sum_range])` | 条件に合うセルの合計 |
| `COUNTIF(range, criteria)` | 条件に合うセルの個数 |
| `AVERAGEIF(check_range, criteria, [avg_range])` | 条件に合うセルの平均 |
| `SUMIFS(sum_range, crit_range1, crit1, ...)` | 複数条件での合計 |
| `COUNTIFS(crit_range1, crit1, ...)` | 複数条件での個数 |
| `AVERAGEIFS(avg_range, crit_range1, crit1, ...)` | 複数条件での平均 |
| `VLOOKUP(value, table, col_index)` | 縦方向検索 (完全一致) |
| `XLOOKUP(value, lookup_arr, return_arr, [not_found])` | 最新検索関数 (デフォルト値指定可) |
| `INDEX(range, row, [col])` | 指定行・列の値 |
| `MATCH(value, range, match_type)` | 範囲内の位置を返す |
| `CHOOSE(index, val1, val2, ...)` | インデックスで値を選択 |
| `TODAY()` | 現在日付をシリアル値で返す |
| `NOW()` | 現在日時をシリアル値で返す |
| `CONCAT(str1, str2, ...)` | 文字列を連結する |
| `CONCATENATE(str1, str2, ...)` | CONCAT の別名 |
| `LEFT(str, n)` | 先頭から `n` 文字 (rune 単位，日本語対応) |
| `RIGHT(str, n)` | 末尾から `n` 文字 (rune 単位，日本語対応) |
| `MID(str, start, n)` | `start` 位置から `n` 文字 (1 始点，rune 単位) |
| `LEN(str)` | 文字数 (rune 単位，日本語対応) |
| `UPPER(str)` | 大文字に変換 |
| `LOWER(str)` | 小文字に変換 |
| `TRIM(str)` | 前後の空白を除去し，内部の連続空白を 1 つの半角スペースに |
| `FIND(find, within, [start])` | 大文字小文字を区別して検索 (1 始点) |
| `TEXT(value, format)` | 数値を書式コードに従って文字列に変換 (`0.00`, `#,##0`, `yyyy/mm/dd` 等) |

**制限:**

- 範囲参照 (`A1:A10` など) は関数の引数内でのみ有効です．単独の範囲はエラーになります．
- セル参照は A1 形式のみ対応 (R1C1 は不可)．列文字は 3 文字以内 (`A`–`ZZZ`)．
- シート間参照に対応します (`Sheet1!A1`，`'Sales 2026'!A1`)．空白や非 ASCII 文字を含むシート名はクォートしてください．3D 参照 (`Sheet1:Sheet3!A1`) と外部ブック参照は未対応です．
- 配列数式，揮発性フラグ，反復計算は **非対応** です．
- 循環参照は検出されて警告として報告されます．その他の評価エラーは該当セルがスキップされます．

サブコマンド省略時も同じ動作になります．

```bash
json2xlsx -i input.json -o output.xlsx
```

標準入力からも受け付けます．

```bash
cat input.json | json2xlsx to-xlsx -o output.xlsx
```

### `to-md` — JSON / XLSX → Markdown

`Workbook` を Markdown のテーブルに変換します．入力は **JSON (json2xlsx 互換 Workbook) と XLSX の両方** に対応し，先頭 4 バイトの magic byte (`PK\x03\x04`) で自動判定します．AI への提示や `cat` での内容確認用の中間表現として使えます．`--compute` を指定すると，出力前に数式を評価できます．

```bash
json2xlsx to-md -i input.json -o output.md
json2xlsx to-md -i input.xlsx -o output.md
json2xlsx to-md -i input.json -o output.md --compute
cat input.xlsx | json2xlsx to-md > output.md
```

#### オプション

- `--mode f` (デフォルト): 数式があれば `=B1*2` を表示，無ければ `v` を表示．
- `--mode v`: `v` を優先表示．`v` が無ければ `=B1*2` にフォールバック．
- `--mode both`: `v` と数式の両方がある場合 `84<br />=B1*2` のように併記．
- `--first-row-header`: 最初の行をテーブルヘッダとして扱う．A/B/C 列名 + 行番号を抑制する．
- `--range A1:F20`: 指定した矩形範囲だけを出力する．単一セル `A1` も受け付ける．列名・行番号は絶対座標で表示する．範囲が実データと交差しない場合はエラー．
- `--data-json`: JSON 入力をデータ JSON（二次元配列 / オブジェクト配列 / Map-of-Arrays）として扱う．
- `--table-json`: JSON 入力を高レベルな table JSON（`tables` / `header` / `rows`）として扱う．
- `--compute`: 出力前に数式を評価する．

ロングオプションは `--name` 形式で表記しています．短い `-i` / `-o` はそのまま `-` 1 文字で指定します．`-mode` のようにハイフン 1 つでも受け付けますが，ドキュメント上の表記は `--` に統一しています．

#### 出力例

`--mode f` (デフォルト):

```text
|   | A | B | C | D |
| --- | --- | --- | --- | --- |
| 1 | 製品 | 数量 | 単価 | 合計 |
| 2 | 商品A | 100 | 5000 | =B2*C2 |
```

`--first-row-header` (最初の行をヘッダとして扱う):

```text
| 製品 | 数量 | 単価 | 合計 |
| --- | --- | --- | --- |
| 商品A | 100 | 5000 | =B2*C2 |
```

#### 複数シート

複数シートの `Workbook` を渡すと，シートごとに `## <シート名>` 見出し付きのテーブルが連結されます．単一シート時は見出しは省略されます．

#### 注意点

- セル内の `|`, `\`, 改行は GFM のテーブルセルとして安全な形 (`\|`, `\\`, `<br />`) にエスケープされます．
- スタイル (色・罫線・フォント)，列幅，行高は Markdown には反映されません．
- マージセルは左上セルの値のみ出力され，それ以外は空セルになります．

### `to-html` — JSON / XLSX → HTML `<table>`

`Workbook` を HTML の `<table>` フラグメントに変換します．入力判定は `to-md` と同様に magic byte で自動判定します．

```bash
json2xlsx to-html -i input.json -o output.html
json2xlsx to-html -i input.xlsx -o output.html
json2xlsx to-html -i input.json -o output.html --grid
json2xlsx to-html -i input.json -o output.html --range B2:F10
cat input.xlsx | json2xlsx to-html > output.html
```

#### オプション

- `--mode v` (デフォルト): 数式セルは計算結果 (`v`) を表示．ヘッダ行なし．
- `--mode f`: 数式 (`=B2*C2`) を表示．A/B/C 列名 + 行番号を `<th>` で表示．
- `--mode both`: `v` と数式の両方を `v<br />=f` のように併記．
- `--range A1:F20`: 指定した矩形範囲だけを出力する．単一セル `A1` も受け付ける．
- `--data-json`: JSON 入力をデータ JSON（二次元配列 / オブジェクト配列 / Map-of-Arrays）として扱う．
- `--table-json`: JSON 入力を高レベルな table JSON（`tables` / `header` / `rows`）として扱う．
- `--grid`: 空セルを含む全セルに灰色の細枠線を表示する（cellspacing を collapsed にする）．
- `--compute`: 出力前に数式を評価する．

#### スタイル反映

- 背景色 (Fill) → `background-color`
- 太字 (Font.Bold) → `font-weight: bold`
- 文字色 (Font.Color) → `color`
- 斜体 (Font.Italic) → `font-style: italic`
- フォントサイズ (Font.Size) → `font-size`
- 配置 (Alignment) → `text-align`, `vertical-align`, `white-space`
- 罫線 (Border) → `border`

### `to-csv` — JSON / XLSX -> CSV

JSON または XLSX を CSV に変換します．json2xlsx 形式の JSON，`csvtk csv2json` の出力，`xlsx-cli -j` の出力などをサポートしています．`--data-json` を指定すると，二次元配列・オブジェクト配列・Map-of-Arrays の各形式にも対応します．

```bash
json2xlsx to-csv -i input.json -o output.csv
json2xlsx to-csv -i data.json -o output.csv --data-json
json2xlsx to-csv -i input.xlsx -o output.csv --sheet "Sheet1"
json2xlsx to-csv -i input.xlsx -o output.csv --sheet-index 1
cat input.json | json2xlsx to-csv > output.csv
```

オプション:

- `--sheet`: シート名で特定のシートを抽出する（複数シートの XLSX / Workbook JSON 用）．
- `--sheet-index`: 1 始まりのインデックスでシートを抽出する（複数シートの XLSX / Workbook JSON 用）．
- `--range A1:F20`: 指定した矩形範囲だけを出力する．単一セル `A1` も受け付ける．`--data-json` / `--table-json` を含むすべての入力に適用される．
- `--data-json`: JSON 入力をデータ JSON（二次元配列 / オブジェクト配列 / Map-of-Arrays）として扱う．
- `--table-json`: JSON 入力を高レベルな table JSON（`tables` / `header` / `rows`）として扱う．
- `--compute`: 出力前に数式を評価する．

日付セル (`t: "d"`) は自動的に人読可能な文字列に変換されます（シリアル値 → RFC3339 形式，文字列値 → そのまま）．

### `info` — 入力のサマリ

XLSX または JSON を読み込み，シート構成を要約します．XLSX と JSON は magic byte で自動判定し，`-i` を省略すると標準入力を使います．JSON は SheetJS / データ JSON / table JSON を自動判定します．`--data-json` / `--table-json` を指定すると判定を上書きできます．列名が `rows` や `styles` と衝突する Map-of-Arrays など，判定が曖昧な場合は明示的にフラグを指定してください．

```bash
json2xlsx info -i input.xlsx
json2xlsx info -i input.xlsx --json
json2xlsx info -i input.xlsx --sheet "売上"
json2xlsx info -i table.json --table-json
json2xlsx info -i data.json --data-json
cat input.xlsx | json2xlsx info
```

各シートについて，使用範囲 (`A1:F20`)，行数・列数，セル数，数式数，マージ数，テーブル数，条件付き書式数，グラフ数，画像数，スパークライン数を出力します．`--sheet` で 1 シートに絞り込めます．`--json` はスキーマ `json2xlsx-info/1` のオブジェクトを出力します．

### `eval` — 数式の単体評価

1 つの数式を組み込みの数式エンジンで評価します．`-i` に XLSX または Workbook JSON を渡すと，そのセルを参照できます（`-i` を省略し標準入力がパイプの場合は標準入力を読み込みます）．数式は位置引数として，フラグの前後どちらにも置けます．

```bash
json2xlsx eval '=SUM(1,2,3)'
json2xlsx eval '=PMT(0.05/12,360,-300000)'
json2xlsx eval -i book.xlsx '=SUM(B2:C2)'
json2xlsx eval -i book.xlsx --sheet 売上 --cell B2 '=B2*2'
cat book.xlsx | json2xlsx eval '=SUM(B2:C2)'
```

- `--sheet`: 評価文脈に使うシート名（省略時は先頭シート）．
- `--cell`: 評価原点セル（既定 `A1`）．循環参照検出とキャッシュに使う．
- `--json`: `{"value": <値>}` または `{"error": {"code": "#DIV/0!", "message": "..."}}` を出力する．

数式エラー (`#DIV/0!` など) は **終了コード 0** で出力されます（`--json` の `error`，または人間向けにはエラーコード）．使用法の誤りや入出力の失敗のみ非零終了です．

**注意:** 評価には組込みエンジンを使うため **Excel 完全互換ではありません**．配列数式・3D 参照・外部ブック参照・一部の文字列条件などは未対応です．「Excel の答え」ではなく「`--compute` が出す答え」を返します．

### `functions` — 対応関数一覧

`--compute` / `eval` が対応する関数をカテゴリ付きで一覧します．

```bash
json2xlsx functions
json2xlsx functions --search lookup
json2xlsx functions --category date
json2xlsx functions --json
```

- `--search X`: 関数名の部分一致（大文字小文字無視）．
- `--category C`: カテゴリの完全一致 (`math`, `logical`, `statistical`, `conditional`, `lookup`, `text`, `date`, `info`, `trig`)．
- `--json`: `[{"name": "SUM", "category": "math"}, ...]` を出力する．

### `schema` — 入力 JSON スキーマの表示

入力形式の JSON Schema を stdout に出力します．引数を省略すると利用可能なスキーマ名を一覧表示します．

```bash
json2xlsx schema
json2xlsx schema sheetjs
json2xlsx schema workbook   # sheetjs の別名
json2xlsx schema table
```

- `sheetjs` / `workbook`: SheetJS 形式の Workbook JSON のスキーマ（`schemas/json2xlsx.schema.json`）．
- `table`: 高レベルな table JSON のスキーマ（`schemas/table.schema.json`）．

同じスキーマは MCP の resource（`json2xlsx://schema`，`json2xlsx://schema/table`）としても公開されています．

### `mcp` — ローカル stdio MCP サーバ

stdin/stdout でローカル MCP サーバを起動します．シェルを持たない MCP クライアント（チャットアプリ，サンドボックス化されたエージェントなど）から `json2xlsx` を直接呼び出せます．

```bash
json2xlsx mcp
json2xlsx mcp --allow-dir /path/to/work --allow-dir /tmp
json2xlsx mcp --create-allow-dir --allow-dir . --allow-dir /tmp/json2xlsx-out
```

公開するツール:

| ツール | 役割 |
|---|---|
| `json2xlsx_convert` | JSON (table / SheetJS / data) → XLSX．`output_path` は必須 |
| `json2xlsx_validate` | ファイルを書かずに入力を検証し `issues[]` を返す |
| `json2xlsx_preview` | XLSX を書かずに Markdown として表示する |
| `json2xlsx_inspect` | XLSX または JSON (SheetJS / データ / table) のサマリを返す |
| `json2xlsx_to_json` | XLSX → JSON をファイルに出力する |
| `json2xlsx_functions` | 対応する数式関数を検索する |

resources として `json2xlsx://schema`，`json2xlsx://schema/table`，`json2xlsx://skill/sheetjs`，`json2xlsx://skill/table`，および一部の `json2xlsx://samples/*` を公開します．

オプション:

- `--allow-dir DIR`: サーバが読み書きを許可するディレクトリ．複数指定可．既定はカレントディレクトリ．
- `--create-allow-dir`: 起動時に存在しない `--allow-dir` を作成する．既定は無効．
- `--max-input-bytes N`: 入力サイズ上限（既定 33554432）．
- `--max-output-bytes N`: 出力サイズ上限（既定 134217728）．
- `--max-cells N`，`--max-sheets N`，`--max-preview-bytes N`: 追加の上限．

`json2xlsx_to_json` で `image_mode: "file"` を使う場合，既存の画像ファイルがあると `IMAGE_EXISTS` になります．`overwrite: true` を指定すると上書きします．画像は一時ディレクトリにステージされ，JSON の書き込みが成功した後に最終ファイルへ移動されます．

Claude Desktop の設定例:

```json
{
  "mcpServers": {
    "json2xlsx": {
      "command": "/usr/local/bin/json2xlsx",
      "args": ["mcp", "--allow-dir", "/Users/me/work"]
    }
  }
}
```

OpenCode の設定例:

```json
{
  "$schema": "https://opencode.ai/config.json",
  "mcp": {
    "servers": {
      "json2xlsx": {
        "type": "local",
        "command": ["json2xlsx", "mcp", "--allow-dir", "."]
      }
    }
  }
}
```

相対パスの `input_path`，`output_path`，`base_dir` は最初の `--allow-dir` を基準に解決されます．

サーバはログを stderr にのみ出力します．XLSX のバイナリを stdout に書くことはないため，MCP のプロトコルストリームは汚れません．

## 入力JSONの考え方

`json2xlsx` は，SheetJS 互換を意識した JSON を受け取り，セル単位で `.xlsx` に変換します．[3][4]

### 3形式の比較

| 観点 | SheetJS 形式 | データ JSON | table JSON |
|---|---|---|---|
| 指定方法 | フラグなし | `--data-json` | `--table-json` |
| 入力の形 | セルマップ / `sheets` / `book` | 二次元配列 / オブジェクト配列 / Map-of-Arrays | `tables` / `header` / `rows` |
| 複数シート | ○ | × | ○ |
| 数式 | ○ | × | ○ |
| スタイル・書式 | ○ | × | ○ |
| グラフ・画像・条件付き書式 | ○ | × | × |
| 入力検証 | 緩い | ほぼなし | 厳格 |
| 主な用途 | 凝った帳簿・XLSX 往復 | CSV / SQL 由来の生データ | 一般的な表・レポート |

**選び方**

- 普通の表・レポート → **table JSON**
- CSV / SQL / API の生データ → **データ JSON**
- グラフ・画像・条件付き書式・XLSX 往復 → **SheetJS 形式**

詳細は [入力JSONの比較](docs/input-json.ja.md) を参照してください．

### 各形式の詳細

入力表現は 3 つのモードがあります．

**デフォルト（`--data-json` なし）:** SheetJS 形式の Workbook / Sheet JSON（セル参照形式または Cell Object 形式）を受け付けます．互換性のため，`SheetNames` と `Sheets` を持つ SheetJS ライブラリ形式の Workbook も受け付けます．`!ref` や `!cols` などの内部キーは無視されます．`book` ラッパー形式では `book.sheetOrder` でシート順を指定できます（未指定時はシート名のアルファベット順）．重複するシート名は大文字小文字を無視してエラーになります．

**`--data-json` 指定時:** 以下のデータ指向形式を受け付けます．
- 二次元配列形式の JSON（例: `[["ヘッダ1", "ヘッダ2"], ["値1", 123]]`）
- オブジェクト配列形式（例: `[{"Name": "Alice", "Age": 30}, ...]`）
- Map-of-Arrays 形式（例: `{"Name": ["Alice", "Bob"], "Age": [30, 25]}`）

※ データ JSON 形式は純粋なデータ用であり，数式やスタイルはサポートされません．数式やスタイルを利用する場合は SheetJS 形式の Cell Object 形式を使用してください．

**`--table-json` 指定時:** セルマップより LLM が生成しやすい高レベルな table 形式を受け付けます．複数シート，ヘッダ，データ行，列単位の書式，名前付きスタイル，固定ペイン，オートフィルタに対応します．

```json
{
  "tables": [
    {
      "name": "Sales",
      "columns": [
        { "key": "商品", "header": "商品", "width": 18 },
        { "key": "数量", "header": "数量", "format": "#,##0" },
        { "key": "単価", "header": "単価", "format": "#,##0" },
        { "key": "金額", "header": "金額", "format": "#,##0", "formula": "={数量}*{単価}" }
      ],
      "rows": [
        { "商品": "A", "数量": 10, "単価": 100 },
        { "商品": "B", "数量": 5,  "単価": 200 }
      ],
      "styles": {
        "header": {
          "font": { "bold": true },
          "fill": { "type": "pattern", "pattern": 1, "color": ["#E0EBF5"] }
        }
      },
      "headerStyle": "header",
      "freezeHeader": true,
      "autoFilter": true
    }
  ]
}
```

主なポイント:

- `tables` は必須．1 要素が 1 シートに対応する．
- `header` は省略可．指定時は 1 行目がヘッダになり，データは 2 行目から始まる．`columns[].header` がある列はそちらが優先される．
- `rows` は配列（`[["A", 10]]`）またはオブジェクト（`[{"商品": "A", "数量": 10}]`）のどちらか．同じ表で混在させない．
- オブジェクト行では，すべての列に `columns[].key` が必要．キーには日本語を使えるが，空白・`{`・`}`・`:` は使えない．`r` は予約語．
- `=` で始まる文字列は数式になる．リテラルは `{ "v": "=text" }` を使う．
- `columns[].formula` はデータ行に適用される．`{key}` は現在行のセル，`{key:col}` は列記号，`{r}` は行番号に置換される．たとえば `={数量}*{単価}` は `=B2*C2`，`=SUM({金額:col}2:{金額:col}6)` は `=SUM(D2:D6)` になる．
- 未知のプレースホルダは検証エラーになる．配列行と `=B{r}*C{r}` のようなリテラル列参照はそのまま使える．
- 数式から他のシートを参照できる: `=SUM(Sales!D2:D5)` や `=SUM('売上'!D2:D5)`．空白や非 ASCII 文字を含むシート名はクォートする．
- セルオブジェクト (`{ "v": ..., "f": ..., "format": ..., "style": ..., "align": ..., "t": ... }`) をエスケープハッチとして使える．
- スタイルは `styles` に名前付きで定義する．`headerStyle` / `bodyStyle` がヘッダとデータに適用される．優先順位は `bodyStyle`/`headerStyle` < `columns[].style` < セルの `style` で，`format` と `align` はその上に適用される．
- シート名は 31 文字以内にし，`[]:*?/\` を含めない．
- グラフ・画像・条件付き書式・スパークラインなどが必要な場合は SheetJS 形式を使う．

JSON Schema は `schemas/table.schema.json` にあります．専用スキルは `skills/table-json-writer/` にあります．

### 例: Cell Object 形式

```json
{
  "cells": {
    "A1": {"t": "s", "v": "製品"},
    "B1": {"t": "s", "v": "数量"},
    "C1": {"t": "s", "v": "単価"},
    "D1": {"t": "s", "v": "合計", "s": 1},
    "A2": {"t": "s", "v": "商品A\n特価"},
    "B2": {"t": "n", "v": 100},
    "C2": {"t": "n", "v": 5000},
    "D2": {"t": "f", "f": "B2*C2", "v": 500000, "s": 1}
  },
  "styles": [
    {
      "id": 1,
      "fill": {"type": "pattern", "pattern": 1, "color": ["#E0EBF5"]},
      "border": [{"style": "thin", "color": "#000000"}],
      "numFmt": "#,##0"
    }
  ]
}
```

### 例: マップ・オブ・アレイ形式

キーが JSON 宣言順に保持されてヘッダ行になり，各配列が列データになります．配列の長さが異なる場合は `null` で埋められます．

```json
{
  "name": ["Alice", "Bob", "Carol"],
  "age":  [30,      25,    41],
  "city": ["Tokyo", "Osaka", "Nagoya"]
}
```

この入力は次のテーブルに変換されます．

| name | age | city |
|------|-----|------|
| Alice | 30 | Tokyo |
| Bob | 25 | Osaka |
| Carol | 41 | Nagoya |

詳しい例は `samples/table_map_of_array.json` を参照してください．

## グラフ

`book` ラッパー形式でのみグラフに対応しています．`charts` 配列にグラフオブジェクトを指定します．

### グラフオブジェクトのフィールド

| フィールド | 型 | 説明 |
|-----------|-----|------|
| `id` | string | グラフ識別子 |
| `t` | string | `"chart"` 固定 |
| `mode` | string | `"embedded"`（デフォルト，シート内に埋め込み）または `"chartSheet"`（専用チャートシート） |
| `ct` | string | チャート種別: `"col"`, `"bar"`, `"line"`, `"area"`, `"pie"`, `"doughnut"`, `"scatter"`, `"radar"` |
| `sheet` | string | 埋め込み先のシート名 |
| `anchor` | string | アンカーセル（例: `"E2"`） |
| `dim` | object | `{w, h, offx, offy, sx, sy}` — 幅/高さ(px)，オフセット(EMU)，拡大率 |
| `title` | object | `{tx, overlay}` — グラフタイトル文字列とオーバーレイフラグ |
| `legend` | object | `{show, pos}` — `pos`: `"top"`, `"bottom"`, `"left"`, `"right"`, `"topRight"` |
| `xAxis` | object | `{title, minimum, maximum, majorUnit, minorUnit, reverseOrder, majorGridLines, minorGridLines, numFmt}` |
| `yAxis` | object | `xAxis` と同じ構造 |
| `plot` | object | `{varyColors, showBlanksAs}` — プロットエリアオプション |
| `ser` | array | 系列オブジェクトの配列（下記参照） |

### 系列オブジェクトのフィールド

| フィールド | 型 | 説明 |
|-----------|-----|------|
| `name` | string | 系列名（リテラル文字列，または `"Sheet1!$A$1"` 形式のセル参照） |
| `cat` | string | カテゴリ範囲（例: `"部門予算!$A$2:$A$7"`） |
| `val` | string | 値範囲（例: `"部門予算!$B$2:$B$7"`） |
| `xVal` | string | X 値範囲（散布図のみ） |
| `yVal` | string | Y 値範囲（散布図のみ） |
| `bubble` | string | バブルサイズ範囲（バブルチャートのみ） |
| `line` | object | `{width}` — 線幅(pt) |
| `fill` | object | `{color}` — 塗りつぶし色（例: `"#FF0000"`） |
| `marker` | object | `{symbol, size}` — マーカー記号とサイズ |
| `dLbls` | object | `{showVal, showCatName, showSerName, showPercent, showLeaderLn}` — データラベル |

### 例

```json
{
  "version": "0.2",
  "book": {
    "sheets": {
      "部門予算": {
        "cells": {
          "A1": { "t": "s", "v": "部門" },
          "B1": { "t": "s", "v": "予算(百万円)" },
          "A2": { "t": "s", "v": "営業" }, "B2": { "t": "n", "v": 120 },
          "A3": { "t": "s", "v": "開発" }, "B3": { "t": "n", "v": 200 }
        }
      }
    },
    "charts": [
      {
        "id": "chart1",
        "t": "chart",
        "mode": "embedded",
        "ct": "col",
        "sheet": "部門予算",
        "anchor": "E2",
        "dim": { "w": 640, "h": 360 },
        "title": { "tx": "部門別予算と実績" },
        "legend": { "pos": "bottom" },
        "ser": [
          { "name": "予算", "cat": "部門予算!$A$2:$A$7", "val": "部門予算!$B$2:$B$7" },
          { "name": "実績", "cat": "部門予算!$A$2:$A$7", "val": "部門予算!$C$2:$C$7" }
        ]
      }
    ]
  }
}
```

詳細な例は `samples/chart_bar.json`，`samples/chart_scatter.json`，`samples/chart_timeseries.json` を参照してください．

## 画像

シート内の `pictures` 配列で画像を埋め込めます．各画像はファイルパスまたは base64 データで指定できます．シートレベルの背景画像は `background` フィールドで設定します．

### Picture オブジェクトのフィールド

| フィールド | 型 | 説明 |
|-----------|-----|------|
| `cell` | string | アンカーセル（例: `"B1"`） |
| `path` | string | 画像ファイルのパス（相対/絶対） |
| `data` | string | base64 エンコードされた画像データ（`path` の代替） |
| `extension` | string | ファイル拡張子（`png`，`jpg`，`gif`）— `data` 使用時に必須 |
| `altText` | string | 代替テキスト |
| `offsetX` | int | アンカーセルからの水平オフセット（EMU） |
| `offsetY` | int | アンカーセルからの垂直オフセット（EMU） |
| `scaleX` | float | 水平方向の拡大率 |
| `scaleY` | float | 垂直方向の拡大率 |
| `positioning` | string | `"oneCell"`（セルと共に移動/サイズ変更）または `"absolute"` |
| `hyperlink` | string | ハイパーリンク URL |
| `printObject` | bool | 画像を印刷するか |
| `locked` | bool | 画像をロックするか |
| `lockAspectRatio` | bool | 縦横比を固定するか |

### Background オブジェクトのフィールド

| フィールド | 型 | 説明 |
|-----------|-----|------|
| `path` | string | 画像ファイルのパス |
| `data` | string | base64 エンコードされた画像データ（`path` の代替） |
| `extension` | string | ファイル拡張子 — `data` 使用時に必須 |

### 例

```json
{
  "sheets": [
    {
      "name": "Sheet1",
      "cells": {
        "A1": { "t": "s", "v": "Image from path" },
        "A2": { "t": "s", "v": "Image from base64" }
      },
      "pictures": [
        {
          "cell": "B1",
          "path": "images/sample.png",
          "altText": "Sample image",
          "scaleX": 0.5,
          "scaleY": 0.5
        },
        {
          "cell": "B2",
          "data": "iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAIAAAACUFjqAAAAF0lEQVR4nGL5z4APMOGVHbHSgAAAAP//RM4BFjLZ0j4AAAAASUVORK5CYII=",
          "extension": "png",
          "altText": "Image from base64"
        }
      ],
      "background": {
        "path": "images/background.png"
      }
    }
  ]
}
```

完全な例は `samples/pictures.json` および `samples/pictures_new.json` を参照してください．

## 対応予定機能

| 機能 | 初期対応 | 備考 |
|------|----------|------|
| 基本表生成 | Yes | 文字列・数値の配置 [1] |
| 数式 | Yes | セル参照式を想定 |
| セル内改行 | Yes | `\n` を改行として扱う |
| 枠線 | Yes | thin / medium など |
| 背景色 | Yes | Fill を利用 |
| 数値書式 | Yes | `z` / `numFmt` 相当 [6] |
| ハイパーリンク | Yes | `L` フィールドで指定 |
| マージセル | Yes | `merges` 配列で指定 |
| グラフ | Yes | 棒，折れ線，円，散布図など 8 種 |
| 画像埋め込み | Yes | ファイルパスまたは base64，シート背景画像 |
| 固定ペイン | Yes | `freeze` フィールドで行/列の固定を指定 |
| リッチテキスト | No | 初期対象外 [4] |

## Goの依存パッケージ

現時点の依存関係は以下の通りです．

```go
require (
    github.com/araddon/dateparse v0.0.0-20210429162001-6b43995a97de
    github.com/mattn/go-runewidth v0.0.24
    github.com/modelcontextprotocol/go-sdk v1.8.0
    github.com/onohiroki/go-mrbc v0.1.1
    github.com/onohiroki/go-mrbvm v0.1.2
    github.com/santhosh-tekuri/jsonschema/v6 v6.0.2
    github.com/xuri/excelize/v2 v2.8.1
    golang.org/x/text v0.14.0
)
```

`excelize` は Excel ファイルの読み書き，`jsonschema` は JSON 入力の検証，`go-runewidth` は Markdown 出力時の文字幅計算，`dateparse` は日付文字列の解析，`modelcontextprotocol/go-sdk` はローカル MCP サーバ，`go-mrbc` / `go-mrbvm` はマクロ用の mruby コンパイラと VM，`golang.org/x/text` はエラーメッセージの多言語対応に使用しています．[2][1]

## Goのデータ構造

```go
type Cell struct {
    T string      `json:"t,omitempty"`
    V interface{} `json:"v,omitempty"`
    F string      `json:"f,omitempty"`
    Z string      `json:"z,omitempty"`
    S int         `json:"s,omitempty"`
    L interface{} `json:"l,omitempty"`
}

type Fill struct {
    Type    string   `json:"type"`
    Pattern int      `json:"pattern"`
    Color   []string `json:"color"`
}

type Border struct {
    Style string `json:"style"`
    Color string `json:"color"`
    Side  string `json:"side,omitempty"`
}

type Font struct {
    Name   string  `json:"name,omitempty"`
    Size   float64 `json:"size,omitempty"`
    Bold   bool    `json:"bold,omitempty"`
    Italic bool    `json:"italic,omitempty"`
    Color  string  `json:"color,omitempty"`
}

type Alignment struct {
    Horizontal string `json:"horizontal,omitempty"`
    Vertical   string `json:"vertical,omitempty"`
    WrapText   bool   `json:"wrapText,omitempty"`
}

type Style struct {
    ID        int        `json:"id"`
    Fill      *Fill      `json:"fill,omitempty"`
    Border    []Border   `json:"border,omitempty"`
    Font      *Font      `json:"font,omitempty"`
    Alignment *Alignment `json:"alignment,omitempty"`
    NumFmt    string     `json:"numFmt,omitempty"`
}

type ColInfo struct {
    Col   string  `json:"col"`
    Width float64 `json:"width"`
}

type RowInfo struct {
    Row    int     `json:"row"`
    Height float64 `json:"height"`
}

type FreezePane struct {
    Row int `json:"row,omitempty"`
    Col int `json:"col,omitempty"`
}

type Picture struct {
    Cell            string  `json:"cell"`
    Path            string  `json:"path,omitempty"`
    Data            string  `json:"data,omitempty"`
    Extension       string  `json:"extension,omitempty"`
    AltText         string  `json:"altText,omitempty"`
    PrintObject     *bool   `json:"printObject,omitempty"`
    Locked          *bool   `json:"locked,omitempty"`
    LockAspectRatio *bool   `json:"lockAspectRatio,omitempty"`
    OffsetX         int     `json:"offsetX,omitempty"`
    OffsetY         int     `json:"offsetY,omitempty"`
    ScaleX          float64 `json:"scaleX,omitempty"`
    ScaleY          float64 `json:"scaleY,omitempty"`
    Hyperlink       string  `json:"hyperlink,omitempty"`
    Positioning     string  `json:"positioning,omitempty"`
}

type SheetBackground struct {
    Path      string `json:"path,omitempty"`
    Data      string `json:"data,omitempty"`
    Extension string `json:"extension,omitempty"`
}
```

## `sheetjs-json-writer` との関係

`skills/` ディレクトリに同梱されている `sheetjs-json-writer` は，AI に対して次のような制約を与えるための SKILL.md です．

- JSON だけを出力する．
- Markdown の説明を付けない．
- `t`, `v`, `f`, `s` などのフィールドを正しく使う．
- 数式，改行，スタイルを決まった形式で出す．[4][3]

このため，`json2xlsx` 側は「正しい形式の JSON が来る」前提でシンプルに保てます．

単純な表には，`skills/table-json-writer/` の `table-json-writer` スキルを使って，セルマップではなく高レベルな `tables` 形式を出力させるのが有効です．この形式は短く，誤りも少なくなります．グラフ・画像・条件付き書式などが必要な場合は，引き続き `sheetjs-json-writer` を使います．

mruby マクロを書かせる場合は，`skills/json2xlsx-mruby-macro-writer/` の `json2xlsx-mruby-macro-writer` スキルを使います．`load` / `read_json` / `read_csv` と `to_xlsx` / `to_json` / `to_md` / `to_html` / `to_csv` を使った，完全で実行可能な `.rb` を生成するための制約を与えます．

また，SheetJS 互換の仕様を参考にした再実装は，互換実装として整理可能です．[5][4]

## 作者

ONO Hiroki（GitHub: [@onohiroki](https://github.com/onohiroki)）

## ライセンス

Copyright (c) 2026 ONO Hiroki.

このツールは **MIT ライセンス** のもとで公開されています。

直接依存のライセンスは以下の通りです：
- `dateparse`: MIT
- `go-runewidth`: MIT
- `modelcontextprotocol/go-sdk`: Apache-2.0（一部のコントリビューションは MIT）
- [`go-mrbc`](https://github.com/onohiroki/go-mrbc): MIT（Copyright (c) 2026 onohiroki and go-mrbc contributors）
- [`go-mrbvm`](https://github.com/onohiroki/go-mrbvm): MIT（Copyright (c) 2026 onohiroki and go-mrbvm contributors）
- `jsonschema/v6`: Apache-2.0
- `excelize`: BSD 3-Clause
- `golang.org/x/text`: BSD 3-Clause

実行時依存とテスト専用依存の完全な一覧は [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md) を参照してください。

## 参考

- Excelize documentation / package reference[1]
- Excelize repository[2]
- SheetJS API reference[3]
- SheetJS Cell Objects[4]
- SheetJS license[5]
- SheetJS Number Formats[6]

情報源
[1] excelize package - github.com/xuri/excelize/v2 https://pkg.go.dev/github.com/xuri/excelize/v2
[2] qax-os/excelize: Go language library for reading and ... https://github.com/qax-os/excelize
[3] API Reference https://docs.sheetjs.com/docs/api/
[4] Cell Objects https://docs.sheetjs.com/docs/csf/cell/
[5] License https://docs.sheetjs.com/docs/miscellany/license/
[6] Number Formats https://docs.sheetjs.com/docs/csf/features/nf/
