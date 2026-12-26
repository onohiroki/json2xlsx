# json2xlsx

[ English | [日本語](README.ja.md) ]

`json2xlsx` is a Go-based CLI tool that generates Excel `.xlsx` files from SheetJS-style JSON or 2D array JSON. The Go side is responsible only for the JSON → XLSX conversion and does not include any AI calls.[1][2]

It is intended to be used together with the `sheetjs-json-writer` skill (included in the `skills/` directory) to make AI reliably output SheetJS-style JSON.[3][4]

## Purpose

The goal of this project is to separate the following two stages:

1. The AI emits tables and aggregate results as SheetJS-style JSON.
2. `json2xlsx` reads that JSON and converts it to `.xlsx`.[5]

While the AI primarily outputs SheetJS-style JSON, `json2xlsx` also accepts 2D array JSON input for convenience when interacting with other tools.

This separation keeps the Go tool lightweight, easy to test, and suitable for OSS distribution.

### Why use `json2xlsx` — eliminate nondeterminism from AI-generated code

You could ask an AI coding tool to write code that generates XLSX on the spot, but that approach has several issues:

- **Nondeterminism** — the same prompt may produce different code and different output each time; reproducible quality is not guaranteed.
- **Execution risk** — generated code must be executed, which can require library installation, cause version conflicts, or introduce security concerns.
- **Hard to debug** — when output is wrong, a human must trace which part of generated code is incorrect.

`json2xlsx` solves this by making the AI output only JSON:

- **JSON is deterministic** — the same JSON always yields the same XLSX. AI variance is confined to the JSON generation step, while the conversion pipeline remains stable.
- **No code execution required** — the AI only needs to produce JSON; running arbitrary generated code is unnecessary (JSON validation is lightweight).
- **Human-friendly debugging** — JSON can be inspected and edited by humans; fix the JSON and re-convert.
- **The tool is independently testable** — once `json2xlsx` correctness is established, it can be reused without re-testing every time.

In short: the design philosophy is to "have the AI produce data, not code" — inserting a JSON layer absorbs LLM nondeterminism.

## Features

- Lightweight CLI that runs on Go 1.25+.[2]
- Main dependencies are `excelize` (XLSX read/write), `jsonschema/v6` (JSON validation), and `modelcontextprotocol/go-sdk` (MCP server).[1]
- Accepts JSON in both SheetJS-style Cell Objects and simple 2D array formats.[4][3]
- **High-level table JSON** — `--table-json` accepts a compact `tables` / `header` / `rows` format with per-column formats, named styles, formula templates, freeze panes, and autofilter.
- **MCP server** — `json2xlsx mcp` exposes conversion, validation, preview, inspection, and schema resources to local MCP clients.
- Supports formulas, newlines, borders, colors, number formats, links, freeze panes, etc. (Note: 2D array format does not support formulas or styles).
- Because the AI generation part is separated, it can be combined with any LLM.
- **Chart generation** — bar, column, line, area, pie, doughnut, scatter, radar charts with customizable titles, legends, axes, and data labels.
- **Picture / image support** — embed images in cells from file paths or base64 data; includes sheet background images.
- **Japanese-friendly** — series names containing Japanese characters (e.g., `予算`, `実績`) are automatically preserved in Excel legends.

## Installation

### `go install` (recommended)

```bash
go install github.com/onohiroki/json2xlsx/cmd/json2xlsx@latest
```

### Build from source

```bash
git clone git@github.com:onohiroki/json2xlsx.git
cd json2xlsx
go build -o json2xlsx ./cmd/json2xlsx
```

## Usage

`json2xlsx` is a single-binary CLI that converts between XLSX and JSON. Subcommands are `to-json` (XLSX → JSON), `to-xlsx` (JSON → XLSX), `to-md` (JSON / XLSX → Markdown table), `to-html` (JSON / XLSX → HTML `<table>`), `to-csv` (JSON / XLSX → CSV), `info` (summarize the input), `eval` (evaluate a single formula), `functions` (list supported functions), `macro` (run an mruby macro), `mcp` (local stdio MCP server), and `schema` (print input JSON schemas). If the subcommand is omitted, it behaves as `to-xlsx` by default.

### `to-json` — XLSX → JSON

Read an XLSX and output JSON in a format acceptable to `json2xlsx` (cell map format).

```bash
json2xlsx to-json -i input.xlsx -o output.json
json2xlsx to-json -i input.xlsx -o output.json --date-display
json2xlsx to-json -i input.xlsx -o output.json --date-rfc3339
json2xlsx to-json -i input.xlsx -o output.json --image-mode file
json2xlsx to-json -i input.xlsx -o output.json --image-mode file --overwrite-images
```

If `-i` is omitted, standard input is used; if `-o` is omitted, standard output is used.

```bash
cat input.xlsx | json2xlsx to-json > output.json
```

Date/time cells (`t: "d"`) default to outputting Excel's internal serial value as a number in `v`. Use `--date-rfc3339` to output RFC3339 (UTC) strings for round-trippable human-readable dates. The `--date-serial` flag is a compatibility alias that behaves identically to the default. Time-only values (`9:05`) are treated as time without a date.

`--date-display` is **deprecated** — it outputs Excel's display string, which does not reliably round-trip through `to-xlsx` because date display formats vary by locale. Use `--date-rfc3339` for round-trippable output, or use `to-md`/`to-html` for human-readable display.

**Image output mode** — `--image-mode` controls how embedded images in the XLSX are exported:
- `base64` (default): images are embedded directly in the JSON output as base64-encoded strings in the `data` field.
- `file`: images are written to separate files on disk (named `image_1.png`, `image_2.jpg`, etc.) alongside the JSON output. The `path` field in the JSON will reference the file. If an image file already exists, `to-json` fails with an "already exists" error. Use `--overwrite-images` to replace existing image files. Images are staged in a temporary directory next to the JSON and moved into place only after the JSON is written successfully.

### `to-xlsx` — JSON → XLSX (default)

Read JSON and output `.xlsx`. Input is expected in SheetJS-style Workbook JSON by default. With `--data-json`, accepts 2D array (e.g. `[["A", 1], ["B", 2]]`), array of objects, or map-of-arrays JSON. Note that data JSON formats (`--data-json`) do not support formulas or styles. With `--table-json`, accepts the high-level table format described below.

```bash
json2xlsx to-xlsx -i input.json -o output.xlsx
json2xlsx to-xlsx -i data.json -o output.xlsx --data-json
json2xlsx to-xlsx -i table.json -o output.xlsx --table-json
```

Use `--compute` to evaluate formulas (`t: "f"`) that lack a cached value (`v`). Cells that fail evaluation are skipped with a warning on stderr.

```bash
json2xlsx to-xlsx -i input.json -o output.xlsx --compute
```

### `macro` — mruby macros

Run an mruby macro (`.rb`) or RITE 04.00 bytecode (`.mrb`).
A macro loads input with `load`, edits it with `set` / `formula`, and writes output with
`to_xlsx` / `to_json` / `to_md` / `to_html` / `to_csv`. Input and output are specified
inside the macro.

```bash
json2xlsx macro samples/macros/report.rb
```

Omit an output path to write to stdout; pass a path to write a file. `puts` goes to stderr.
For batch jobs, raise the limits with `--max-time` / `--max-instructions`.
File IO defaults to the current directory; add `--allow-dir` for other directories
(the current directory is not implicit when --allow-dir is specified).
Use `read_json` / `read_csv` to read JSON / CSV as Ruby arrays and hashes and assign them to cells.
Use `current_json` / `current_csv` / `current_md` / `current_html` to read the selected sheet in memory,
`workbook_json` for the whole workbook, and `current_sheet` / `sheet_names` / `cell` / `range_values`
to inspect sheets, cells, and layout. Use `set_range` / `append_rows` for bulk writes,
`rename_sheet` / `delete_sheet` / `move_sheet` for sheet management, and
`insert_rows` / `insert_cols` / `hide_rows` / `hide_cols` for structural edits.
Hyperlinks, tables, conditional formats, and charts are also available.
A skill for AI agents writing macros is in [skills/json2xlsx-mruby-macro-writer/](skills/json2xlsx-mruby-macro-writer/).
See [docs/macro.md](docs/macro.md) for the full DSL and file IO details.

### Formula engine

The built-in formula engine evaluates formulas cell-by-cell. Below is the full list of supported features.

**String literals:** `"Hello"` (double-quoted; `""` inside a literal represents a single quote)

**Concatenation operator:** `&`

**Arithmetic operators:** `+`, `-`, `*`, `/`

**Comparison operators:** `<`, `>`, `=`, `<=`, `>=`, `<>` (not equal). Comparison results are `1` (true) or `0` (false). Strings are compared case-insensitively. Mixed types follow the Excel order: numbers < strings.

**Cross-sheet references:** `Sheet1!A1`, `'Sales 2026'!A1`, and `'売上'!A1` are supported. Sheet names are case-insensitive. Ranges such as `SUM(Sales!D2:D5)` work with aggregate, criteria, and lookup functions. 3D references (`Sheet1:Sheet3!A1`) and external workbook references (`[Book.xlsx]Sheet1!A1`) are not supported. Sheet names containing spaces or non-ASCII characters must be quoted.

**Supported functions:**

| Function | Description |
|----------|-------------|
| `SUM(n1, n2, ...)` | Sum of numbers |
| `AVERAGE(n1, n2, ...)` | Arithmetic mean |
| `COUNT(n1, n2, ...)` | Count of numeric cells |
| `COUNTA(n1, n2, ...)` | Count of non-empty cells |
| `MIN(n1, n2, ...)` | Minimum value |
| `MAX(n1, n2, ...)` | Maximum value |
| `ABS(x)` | Absolute value |
| `ROUND(x, digits)` | Round to specified digits |
| `ROUNDUP(x, digits)` | Round away from zero |
| `ROUNDDOWN(x, digits)` | Round toward zero |
| `INT(x)` | Integer portion |
| `TRUNC(x, digits)` | Truncate toward zero |
| `SIGN(x)` | Sign of x (-1, 0, or 1) |
| `PI()` | π (3.14159...) |
| `RAND()` | Random number in [0, 1) |
| `PRODUCT(n1, n2, ...)` | Multiply numbers |
| `SUMPRODUCT(a1, a2, ...)` | Sum of element-wise products |
| `POWER(x, y)` | x raised to the power y |
| `SQRT(x)` | Square root |
| `LN(x)` | Natural logarithm |
| `LOG(x, [base])` | Logarithm (default: natural) |
| `LOG10(x)` | Base-10 logarithm |
| `EXP(x)` | e raised to the power x |
| `MOD(x, y)` | Remainder of x / y |
| `FLOOR(x, significance)` | Round down to nearest multiple |
| `CEILING(x, significance)` | Round up to nearest multiple |
| `SIN(x)` | Sine (radians) |
| `COS(x)` | Cosine (radians) |
| `TAN(x)` | Tangent (radians) |
| `ASIN(x)` | Arc sine |
| `ACOS(x)` | Arc cosine |
| `ATAN(x)` | Arc tangent |
| `ATAN2(x, y)` | Arc tangent of y/x |
| `DEGREES(x)` | Convert radians to degrees |
| `RADIANS(x)` | Convert degrees to radians |
| `SINH(x)` | Hyperbolic sine |
| `COSH(x)` | Hyperbolic cosine |
| `TANH(x)` | Hyperbolic tangent |
| `ASINH(x)` | Inverse hyperbolic sine |
| `ACOSH(x)` | Inverse hyperbolic cosine |
| `ATANH(x)` | Inverse hyperbolic tangent |
| `FACT(x)` | Factorial |
| `MEDIAN(n1, n2, ...)` | Median value |
| `STDEV.S(n1, n2, ...)` | Sample standard deviation |
| `STDEV.P(n1, n2, ...)` | Population standard deviation |
| `VAR.S(n1, n2, ...)` | Sample variance |
| `VAR.P(n1, n2, ...)` | Population variance |
| `RANK(x, range, [order])` | Rank of x in range (0=desc, non-zero=asc) |
| `RANK.EQ(x, range, [order])` | Alias for RANK |
| `LARGE(range, k)` | k-th largest value |
| `SMALL(range, k)` | k-th smallest value |
| `IF(cond, t_val, f_val)` | Conditional (cond != 0 → t_val, else f_val) |
| `IFERROR(expr, fallback)` | Return fallback if expr errors |
| `AND(n1, n2, ...)` | Logical AND (1 if all non-zero) |
| `OR(n1, n2, ...)` | Logical OR (1 if any non-zero) |
| `NOT(x)` | Logical NOT (1 if zero) |
| `SUMIF(check_range, criteria, [sum_range])` | Sum cells matching criteria |
| `COUNTIF(range, criteria)` | Count cells matching criteria |
| `AVERAGEIF(check_range, criteria, [avg_range])` | Average cells matching criteria |
| `SUMIFS(sum_range, crit_range1, crit1, ...)` | Sum with multiple criteria |
| `COUNTIFS(crit_range1, crit1, ...)` | Count with multiple criteria |
| `AVERAGEIFS(avg_range, crit_range1, crit1, ...)` | Average with multiple criteria |
| `VLOOKUP(value, table, col_index)` | Vertical lookup (exact match) |
| `XLOOKUP(value, lookup_arr, return_arr, [not_found])` | Modern lookup with optional default |
| `INDEX(range, row, [col])` | Value at given row/col |
| `MATCH(value, range, match_type)` | Position of value in range |
| `CHOOSE(index, val1, val2, ...)` | Select by 1-based index |
| `TODAY()` | Current date as serial number |
| `NOW()` | Current date and time as serial number |
| `CONCAT(str1, str2, ...)` | Concatenate strings |
| `CONCATENATE(str1, str2, ...)` | Alias for CONCAT |
| `LEFT(str, n)` | First `n` characters (rune-based, Japanese-safe) |
| `RIGHT(str, n)` | Last `n` characters (rune-based, Japanese-safe) |
| `MID(str, start, n)` | `n` characters starting at `start` (1-based, rune-based) |
| `LEN(str)` | Length in characters (rune-based, Japanese-safe) |
| `UPPER(str)` | Convert to uppercase |
| `LOWER(str)` | Convert to lowercase |
| `TRIM(str)` | Remove leading/trailing spaces; collapse internal whitespace |
| `FIND(find, within, [start])` | Case-sensitive search; returns 1-based position |
| `TEXT(value, format)` | Format number as text using Excel-style format codes (`0.00`, `#,##0`, `yyyy/mm/dd`, etc.) |

**Limitations:**

- Range references (e.g. `A1:A10`) are valid only inside function arguments; standalone ranges produce an error.
- Cell references use A1-style only (no R1C1). Column letters are limited to 3 characters (`A`–`ZZZ`).
- Cross-sheet references are supported (`Sheet1!A1`, `'Sales 2026'!A1`). Sheet names with spaces or non-ASCII characters must be quoted. 3D references (`Sheet1:Sheet3!A1`) and external workbook references are not supported.
- Array formulas, volatile flags, and iterative calculation are **not** supported.
- Circular references are detected and reported as warnings. All other evaluation errors cause the cell to be skipped.

Omitting the subcommand has the same behavior.

```bash
json2xlsx -i input.json -o output.xlsx
```

Standard input is also supported.

```bash
cat input.json | json2xlsx to-xlsx -o output.xlsx
```

### `to-md` — JSON / XLSX → Markdown

Convert a Workbook to Markdown tables. Input accepts both JSON (json2xlsx-compatible Workbook) and XLSX; auto-detection is done via the first 4 magic bytes (`PK\x03\x04`). Useful as an intermediate representation to show to AI or to inspect with `cat`. Use `--compute` to evaluate formulas before output.

```bash
json2xlsx to-md -i input.json -o output.md
json2xlsx to-md -i input.xlsx -o output.md
json2xlsx to-md -i input.json -o output.md --compute
cat input.xlsx | json2xlsx to-md > output.md
```

#### Options

- `--mode f` (default): show formula if present (`=B1*2`), otherwise show `v`.
- `--mode v`: prefer `v`. If `v` is missing, fall back to the formula `=B1*2`.
- `--mode both`: when both `v` and a formula exist, display both like `84<br />=B1*2`.
- `--first-row-header`: treat the first row as the table header. Suppress A/B/C column names and row numbers.
- `--range A1:F20`: output only the given rectangular range. A single cell (`A1`) is also accepted. Column names and row numbers are shown in absolute coordinates. A range that does not intersect the data is an error.
- `--data-json`: treat JSON input as data JSON (2D array, array of objects, or map-of-arrays).
- `--table-json`: treat JSON input as high-level table JSON (`tables` / `header` / `rows`).
- `--compute`: evaluate formulas before output.

Long options are shown in `--name` form. Short `-i` / `-o` remain single-dash. Single-dash variants (e.g. `-mode`) may also be accepted, but the docs use `--` for consistency.

#### Output example

`--mode f` (default):

```text
|   | A | B | C | D |
| --- | --- | --- | --- | --- |
| 1 | 製品 | 数量 | 単価 | 合計 |
| 2 | 商品A | 100 | 5000 | =B2*C2 |
```

`--first-row-header` (treat first row as header):

```text
| 製品 | 数量 | 単価 | 合計 |
| --- | --- | --- | --- |
| 商品A | 100 | 5000 | =B2*C2 |
```

#### Multiple sheets

When passing a multi-sheet Workbook, tables are concatenated with `## <sheet name>` headings per sheet. For single-sheet input, the heading is omitted.

#### Notes

- Characters inside cells such as `|`, `\`, and newlines are escaped for GFM table safety (`\|`, `\\`, `<br />`).
- Styles (color, borders, fonts), column widths, and row heights are not reflected in Markdown.
- Merged cells output only the value of the top-left cell; other cells are empty.

### `to-html` — JSON / XLSX → HTML `<table>`

Convert a Workbook to an HTML `<table>` fragment. Input detection works like `to-md` using magic bytes.

```bash
json2xlsx to-html -i input.json -o output.html
json2xlsx to-html -i input.xlsx -o output.html
json2xlsx to-html -i input.json -o output.html --grid
json2xlsx to-html -i input.json -o output.html --range B2:F10
cat input.xlsx | json2xlsx to-html > output.html
```

#### Options

- `--mode v` (default): formula cells display their computed value (`v`). No header row.
- `--mode f`: show formulas (`=B2*C2`). Column names A/B/C and row numbers are shown in `<th>`.
- `--mode both`: show both `v` and formula like `v<br />=f`.
- `--range A1:F20`: output only the given rectangular range. A single cell (`A1`) is also accepted.
- `--data-json`: treat JSON input as data JSON (2D array, array of objects, or map-of-arrays).
- `--table-json`: treat JSON input as high-level table JSON (`tables` / `header` / `rows`).
- `--grid`: show thin gray borders on all cells, including empty ones (collapses cellspacing).
- `--compute`: evaluate formulas before output.

#### Style mapping

- Fill → `background-color`
- Font.Bold → `font-weight: bold`
- Font.Color → `color`
- Font.Italic → `font-style: italic`
- Font.Size → `font-size`
- Alignment → `text-align`, `vertical-align`, `white-space`
- Border → `border`

### `to-csv` — JSON / XLSX -> CSV

Convert JSON or XLSX to CSV. Supports json2xlsx Workbook JSON, `csvtk csv2json` output, and `xlsx-cli -j` output. With `--data-json`, accepts 2D array, array of objects, or map-of-arrays JSON.

```bash
json2xlsx to-csv -i input.json -o output.csv
json2xlsx to-csv -i data.json -o output.csv --data-json
json2xlsx to-csv -i input.xlsx -o output.csv --sheet "Sheet1"
json2xlsx to-csv -i input.xlsx -o output.csv --sheet-index 1
cat input.json | json2xlsx to-csv > output.csv
```

Options:

- `--sheet`: extract a specific sheet by name (for multi-sheet XLSX or Workbook JSON).
- `--sheet-index`: extract a sheet by 1-based index (for multi-sheet XLSX or Workbook JSON).
- `--range A1:F20`: output only the given rectangular range. A single cell (`A1`) is also accepted. Applies to all inputs, including `--data-json` and `--table-json`.
- `--data-json`: treat JSON input as data JSON (2D array, array of objects, or map-of-arrays).
- `--table-json`: treat JSON input as high-level table JSON (`tables` / `header` / `rows`).
- `--compute`: evaluate formulas before output.

Date cells (`t: "d"`) are automatically converted to readable strings (serial values → RFC3339-like, string values → pass-through).

### `info` — summarize the input

Read an XLSX or JSON and summarize its structure. XLSX vs JSON is auto-detected via magic bytes, and SheetJS / data / table JSON is auto-detected when no format flag is given; when `-i` is omitted, standard input is used. If detection is ambiguous (for example a map-of-arrays with a column named `rows` or `styles`), pass the format flag explicitly.

```bash
json2xlsx info -i input.xlsx
json2xlsx info -i input.xlsx --json
json2xlsx info -i input.xlsx --sheet "Sales"
json2xlsx info -i table.json --table-json
json2xlsx info -i data.json --data-json
cat input.xlsx | json2xlsx info
```

For each sheet it reports the used range (`A1:F20`), rows/cols, cell count, formula count, merges, tables, conditional formats, charts, pictures, and sparklines. Use `--sheet` to restrict to one sheet. `--json` emits an object with schema `json2xlsx-info/1`.

### `eval` — evaluate a single formula

Evaluate one formula with the built-in formula engine. Passing an XLSX or Workbook JSON via `-i` lets the formula reference its cells. When `-i` is omitted and standard input is a pipe, standard input is read. The formula is a positional argument and may appear before or after the flags.

```bash
json2xlsx eval '=SUM(1,2,3)'
json2xlsx eval '=PMT(0.05/12,360,-300000)'
json2xlsx eval -i book.xlsx '=SUM(B2:C2)'
json2xlsx eval -i book.xlsx --sheet Sales --cell B2 '=B2*2'
cat book.xlsx | json2xlsx eval '=SUM(B2:C2)'
```

- `--sheet`: sheet name for the evaluation context (default: first sheet).
- `--cell`: origin cell for the evaluation context (default `A1`), used for circular-reference detection and caching.
- `--json`: emit `{"value": <value>}` or `{"error": {"code": "#DIV/0!", "message": "..."}}`.

Formula errors (such as `#DIV/0!`) exit with code **0**; only usage errors and I/O failures exit non-zero.

**Note:** evaluation uses the built-in engine, so it is **not fully Excel-compatible**. Array formulas, 3D references, external workbook references, and some string criteria are unsupported. It returns what `--compute` would produce, not necessarily what Excel would.

### `functions` — list supported functions

List the functions supported by `--compute` / `eval`, with categories.

```bash
json2xlsx functions
json2xlsx functions --search lookup
json2xlsx functions --category date
json2xlsx functions --json
```

- `--search X`: filter by name substring (case-insensitive).
- `--category C`: filter by exact category (`math`, `logical`, `statistical`, `conditional`, `lookup`, `text`, `date`, `info`, `trig`).
- `--json`: emit `[{"name": "SUM", "category": "math"}, ...]`.

### `schema` — print input JSON schemas

Print the JSON Schema for an input format to stdout. With no argument it lists available schema names.

```bash
json2xlsx schema
json2xlsx schema sheetjs
json2xlsx schema workbook   # alias of sheetjs
json2xlsx schema table
```

- `sheetjs` / `workbook`: Schema for the SheetJS-style workbook JSON (`schemas/json2xlsx.schema.json`).
- `table`: Schema for the high-level table JSON (`schemas/table.schema.json`).

The same schemas are also exposed as MCP resources (`json2xlsx://schema`, `json2xlsx://schema/table`).

### `mcp` — local stdio MCP server

Start a local MCP server over stdin/stdout. This lets MCP clients without a shell (chat apps, sandboxed agents, etc.) call `json2xlsx` directly.

```bash
json2xlsx mcp
json2xlsx mcp --allow-dir /path/to/work --allow-dir /tmp
json2xlsx mcp --create-allow-dir --allow-dir . --allow-dir /tmp/json2xlsx-out
```

The server exposes these tools:

| Tool | Purpose |
|---|---|
| `json2xlsx_convert` | JSON (table / SheetJS / data) → XLSX. `output_path` is required |
| `json2xlsx_validate` | Validate input and return `issues[]` without writing files |
| `json2xlsx_preview` | Render as Markdown without writing an XLSX |
| `json2xlsx_inspect` | Summarize an XLSX or JSON (SheetJS / data / table) |
| `json2xlsx_to_json` | XLSX → JSON on disk |
| `json2xlsx_functions` | Search supported formula functions |

Resources include `json2xlsx://schema`, `json2xlsx://schema/table`, `json2xlsx://skill/sheetjs`, `json2xlsx://skill/table`, and selected `json2xlsx://samples/*` entries.

Options:

- `--allow-dir DIR`: directory the server may read and write. Repeatable. Defaults to the current directory.
- `--create-allow-dir`: create missing `--allow-dir` directories at startup. Off by default.
- `--max-input-bytes N`: input size limit (default 33554432).
- `--max-output-bytes N`: output size limit (default 134217728).
- `--max-cells N`, `--max-sheets N`, `--max-preview-bytes N`: additional limits.

`json2xlsx_to_json` uses `image_mode: "file"` only when requested. Existing image files cause `IMAGE_EXISTS` unless `overwrite: true` is set. Images are staged in a temporary directory and moved into place only after the JSON is written successfully.

Example Claude Desktop configuration:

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

Example OpenCode configuration:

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

Relative `input_path`, `output_path`, and `base_dir` values are resolved against the first `--allow-dir`.

The server writes logs to stderr only. It never writes binary XLSX data to stdout, so the MCP protocol stream stays clean.

## Input JSON concepts

`json2xlsx` accepts JSON inspired by SheetJS compatibility and converts it to `.xlsx` on a per-cell basis.[3][4]

### Comparing the three formats

| Aspect | SheetJS format | Data JSON | table JSON |
|---|---|---|---|
| Flag | none | `--data-json` | `--table-json` |
| Input shape | Cell map / `sheets` / `book` | 2D array / array of objects / map-of-arrays | `tables` / `header` / `rows` |
| Multiple sheets | Yes | No | Yes |
| Formulas | Yes | No | Yes |
| Styles and number formats | Yes | No | Yes |
| Charts, images, conditional formatting | Yes | No | No |
| Input validation | Lenient | Almost none | Strict |
| Typical use | Detailed workbooks, XLSX round-trips | Raw CSV / SQL data | Ordinary tables and reports |

**How to choose**

- Ordinary tables and reports → **table JSON**
- Raw CSV / SQL / API data → **Data JSON**
- Charts, images, conditional formatting, or XLSX round-trips → **SheetJS format**

See [Input JSON comparison](docs/input-json.md) for details.

### Details for each format

The expected input representations come in three modes:

**Default (no `--data-json`):** expects SheetJS-style Workbook / Sheet JSON (cell reference or Cell Object form). For compatibility, SheetJS library workbook objects with `SheetNames` and `Sheets` are also accepted. Internal keys such as `!ref` and `!cols` are ignored. In the `book` wrapper form, `book.sheetOrder` controls sheet order (alphabetical when omitted). Duplicate sheet names are rejected case-insensitively.

**With `--data-json`:** accepts the following data-oriented formats:
- 2D array JSON (e.g. `[["Header1", "Header2"], ["val1", 123]]`)
- Array-of-objects form (e.g. `[{"Name": "Alice", "Age": 30}, ...]`)
- Map-of-arrays form (e.g. `{"Name": ["Alice", "Bob"], "Age": [30, 25]}`)

Note: data JSON formats are for pure data and do not support formulas or styles. For formulas and styles, use the SheetJS-style Cell Object form.

**With `--table-json`:** accepts a higher-level table format that is easier for LLMs to generate than a cell map. It supports multiple sheets, headers, data rows, per-column formats, named styles, freeze panes, and autofilter.

```json
{
  "tables": [
    {
      "name": "Sales",
      "columns": [
        { "key": "item",  "header": "item",  "width": 18 },
        { "key": "qty",   "header": "qty",   "format": "#,##0" },
        { "key": "price", "header": "price", "format": "#,##0" },
        { "key": "amount","header": "amount","format": "#,##0", "formula": "={qty}*{price}" }
      ],
      "rows": [
        { "item": "A", "qty": 10, "price": 100 },
        { "item": "B", "qty": 5,  "price": 200 }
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

Key points:

- `tables` is required. One element becomes one worksheet.
- `header` is optional. When present it occupies row 1 and data starts on row 2. `columns[].header` overrides the top-level header for that column.
- `rows` can be arrays (`[["A", 10]]`) or objects (`[{"item": "A", "qty": 10}]`). Do not mix both forms in one table.
- Object rows require `columns[].key` for every column. Keys may contain Japanese characters, but must not contain whitespace, `{`, `}`, or `:`. The key `r` is reserved.
- A string starting with `=` is a formula. Use `{ "v": "=text" }` for a literal string.
- `columns[].formula` applies to every data row. `{key}` is the current row cell, `{key:col}` is the column letter, and `{r}` is the row number. For example, `={qty}*{price}` becomes `=B2*C2`, and `=SUM({amount:col}2:{amount:col}6)` becomes `=SUM(D2:D6)`.
- Unknown formula placeholders are validation errors. Array rows and literal column references such as `=B{r}*C{r}` still work.
- Formulas may reference other sheets: `=SUM(Sales!D2:D5)` or `=SUM('売上'!D2:D5)`. Quote sheet names with spaces or non-ASCII characters.
- Cell objects (`{ "v": ..., "f": ..., "format": ..., "style": ..., "align": ..., "t": ... }`) are available as an escape hatch.
- Styles are named in `styles`. `headerStyle` / `bodyStyle` apply to the header and data. Precedence is `bodyStyle`/`headerStyle` < `columns[].style` < cell `style`; `format` and `align` are applied on top.
- Sheet names must be at most 31 characters and must not contain `[]:*?/\`.
- For charts, pictures, conditional formatting, sparklines, and other advanced features, use the SheetJS form.

The JSON Schema is available at `schemas/table.schema.json`. A companion skill is in `skills/table-json-writer/`.

### Example: Cell Object form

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

### Example: Map-of-arrays form

Keys preserve their JSON declaration order to become the header row; each array becomes a column. Arrays of different lengths are padded with `null`.

```json
{
  "name": ["Alice", "Bob", "Carol"],
  "age":  [30,      25,    41],
  "city": ["Tokyo", "Osaka", "Nagoya"]
}
```

This produces:

| name | age | city |
|------|-----|------|
| Alice | 30 | Tokyo |
| Bob | 25 | Osaka |
| Carol | 41 | Nagoya |

See `samples/table_map_of_array.json` for a full example.

## Charts

Charts are supported in the `book` wrapper format via the `charts` array. Each chart object can be embedded in a sheet or placed on its own chart sheet.

### Chart object fields

| Field | Type | Description |
|-------|------|-------------|
| `id` | string | Chart identifier |
| `t` | string | Always `"chart"` |
| `mode` | string | `"embedded"` (default, anchored in a sheet) or `"chartSheet"` (standalone chart sheet) |
| `ct` | string | Chart type: `"col"`, `"bar"`, `"line"`, `"area"`, `"pie"`, `"doughnut"`, `"scatter"`, `"radar"` |
| `sheet` | string | Sheet name for embedded charts |
| `anchor` | string | Anchor cell (e.g. `"E2"`) for embedded charts |
| `dim` | object | `{w, h, offx, offy, sx, sy}` — width/height in pixels, offsets in EMU, scale factors |
| `title` | object | `{tx, overlay}` — chart title text and overlay flag |
| `legend` | object | `{show, pos}` — `pos`: `"top"`, `"bottom"`, `"left"`, `"right"`, `"topRight"` |
| `xAxis` | object | `{title, minimum, maximum, majorUnit, minorUnit, reverseOrder, majorGridLines, minorGridLines, numFmt}` |
| `yAxis` | object | Same as `xAxis` |
| `plot` | object | `{varyColors, showBlanksAs}` — plot area options |
| `ser` | array | Array of series objects (see below) |

### Series object fields

| Field | Type | Description |
|-------|------|-------------|
| `name` | string | Series name (literal string like `"予算"` or cell reference like `"Sheet1!$A$1"`) |
| `cat` | string | Categories range (e.g. `"部門予算!$A$2:$A$7"`) |
| `val` | string | Values range (e.g. `"部門予算!$B$2:$B$7"`) |
| `xVal` | string | X-values range (scatter only) |
| `yVal` | string | Y-values range (scatter only) |
| `bubble` | string | Bubble size range (bubble chart only) |
| `line` | object | `{width}` — line width in pt |
| `fill` | object | `{color}` — fill color (e.g. `"#FF0000"`) |
| `marker` | object | `{symbol, size}` — marker symbol and size |
| `dLbls` | object | `{showVal, showCatName, showSerName, showPercent, showLeaderLn}` — data labels |

### Example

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

See `samples/chart_bar.json`, `samples/chart_scatter.json`, `samples/chart_timeseries.json` for more examples.

## Pictures

Images can be embedded in sheets via the `pictures` array in a Sheet object. Each picture can reference a file on disk or be provided as base64-encoded data. A sheet-level background image is set via the `background` field.

### Picture object fields

| Field | Type | Description |
|-------|------|-------------|
| `cell` | string | Anchor cell (e.g. `"B1"`) |
| `path` | string | Image file path (relative or absolute) |
| `data` | string | Base64-encoded image data (alternative to `path`) |
| `extension` | string | File extension (`png`, `jpg`, `gif`) — required when using `data` |
| `altText` | string | Alternative text |
| `offsetX` | int | Horizontal offset from the anchor cell in EMU |
| `offsetY` | int | Vertical offset from the anchor cell in EMU |
| `scaleX` | float | Horizontal scale factor |
| `scaleY` | float | Vertical scale factor |
| `positioning` | string | `"oneCell"` (move and size with cells) or `"absolute"` |
| `hyperlink` | string | Hyperlink target URL |
| `printObject` | bool | Whether to print the picture |
| `locked` | bool | Whether the picture is locked |
| `lockAspectRatio` | bool | Whether to lock the aspect ratio |

### Background object fields

| Field | Type | Description |
|-------|------|-------------|
| `path` | string | Image file path |
| `data` | string | Base64-encoded image data (alternative to `path`) |
| `extension` | string | File extension — required when using `data` |

### Example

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

See `samples/pictures.json` and `samples/pictures_new.json` for complete examples.

## Planned features

| Feature | Initial support | Notes |
|------|----------|------|
| Basic table generation | Yes | placement of strings and numbers [1] |
| Formulas | Yes | assumes cell-reference formulas |
| Newlines in cells | Yes | treat `\n` as newline |
| Borders | Yes | thin / medium, etc. |
| Background color | Yes | use Fill |
| Number formats | Yes | equivalent to `z` / `numFmt` [6] |
| Hyperlinks | Yes | specified via `L` field |
| Merged cells | Yes | specified with `merges` array |
| Charts | Yes | bar, column, line, area, pie, doughnut, scatter, radar |
| Pictures / images | Yes | file path or base64, sheet background |
| Freeze panes | Yes | freeze rows/columns via `freeze` field |
| Rich text | No | out of initial scope [4] |

## Go dependencies

Current dependencies are:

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

`excelize` reads and writes Excel files, `jsonschema` validates JSON input, `go-runewidth` calculates text width for Markdown output, `dateparse` parses date strings, `modelcontextprotocol/go-sdk` provides the local MCP server, `go-mrbc` and `go-mrbvm` provide the mruby compiler and VM for macros, and `golang.org/x/text` handles locale-aware error messages.[2][1]

## Go data structures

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

## Relationship with `sheetjs-json-writer`

The `sheetjs-json-writer` skill included in the `skills/` directory is a SKILL.md intended to impose the following constraints on AI:

- Output only JSON.
- Do not add Markdown explanations.
- Use fields like `t`, `v`, `f`, `s` correctly.
- Emit formulas, newlines, and styles in a defined format.[4][3]

This allows `json2xlsx` to remain simple under the assumption that "correctly formatted JSON will be provided".

For simple tables, the companion `table-json-writer` skill in `skills/table-json-writer/` asks the AI to emit the higher-level `tables` format instead of a cell map. That format is usually shorter and less error-prone, while `sheetjs-json-writer` remains the right choice for charts, pictures, conditional formatting, and other advanced features.

For mruby macros, the `json2xlsx-mruby-macro-writer` skill in `skills/json2xlsx-mruby-macro-writer/` constrains the AI to produce complete runnable `.rb` files using `load` / `read_json` / `read_csv` and the `to_*` output functions.

A reimplementation referencing SheetJS-compatible specs can also be organized as a compatible implementation.[5][4]

## Author

ONO Hiroki ([@onohiroki](https://github.com/onohiroki))

## Licensing

Copyright (c) 2026 ONO Hiroki.

This tool is licensed under the **MIT License**.

The direct dependencies are licensed as follows:
- `dateparse`: MIT
- `go-runewidth`: MIT
- `modelcontextprotocol/go-sdk`: Apache-2.0 (with MIT for some contributions)
- [`go-mrbc`](https://github.com/onohiroki/go-mrbc): MIT (Copyright (c) 2026 onohiroki and go-mrbc contributors)
- [`go-mrbvm`](https://github.com/onohiroki/go-mrbvm): MIT (Copyright (c) 2026 onohiroki and go-mrbvm contributors)
- `jsonschema/v6`: Apache-2.0
- `excelize`: BSD 3-Clause
- `golang.org/x/text`: BSD 3-Clause

For the complete list of runtime and test-only modules, see [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md).

## References

- Excelize documentation / package reference[1]
- Excelize repository[2]
- SheetJS API reference[3]
- SheetJS Cell Objects[4]
- SheetJS license[5]
- SheetJS Number Formats[6]

Sources
[1] excelize package - github.com/xuri/excelize/v2 https://pkg.go.dev/github.com/xuri/excelize/v2
[2] qax-os/excelize: Go language library for reading and ... https://github.com/qax-os/excelize
[3] API Reference https://docs.sheetjs.com/docs/api/
[4] Cell Objects https://docs.sheetjs.com/docs/csf/cell/
[5] License https://docs.sheetjs.com/docs/miscellany/license/
[6] Number Formats https://docs.sheetjs.com/docs/csf/features/nf/
