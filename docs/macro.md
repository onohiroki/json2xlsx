# mruby macros

`json2xlsx macro` is a subcommand that runs mruby scripts.
Macros run on the pure-Go mruby compiler [go-mrbc](https://github.com/onohiroki/go-mrbc) and
virtual machine [go-mrbvm](https://github.com/onohiroki/go-mrbvm).

A macro operates on one "current workbook". Use `load` to read input, edit it with
`sheet` / `set` / `formula`, and write output with `to_xlsx` / `to_json` / `to_md` /
`to_html` / `to_csv`. Input and output are specified inside the macro, so the CLI has
no `-i` / `-o` flags.

```bash
json2xlsx macro report.rb
```

For batch jobs, raise the execution limits with these options:

```bash
json2xlsx macro batch.rb --max-time 30s --max-instructions 20000000
```

- `--max-time` is the wall-clock limit (Go duration syntax; default `3s`)
- `--max-instructions` is the VM instruction limit (default `5000000`)
- Both must be positive.

The VM also limits a macro to 64 active Fibers, 64 active Enumerators, and
512 MiB of heap growth.

## Basic flow

```ruby
# input
load "input.xlsx"

# edit
sheet "Report"
set "A1", "2026 Sales Report", bold: true, size: 18
formula "B8", "SUM(B3:B7)", num_fmt: "#,##0"

# output
to_xlsx "report.xlsx", compute: true
to_md   "report.md", mode: :both, compute: true
```

A macro starts with an empty workbook. Use `new_workbook` to discard the current one.

## Loading

| Function | Description |
|----------|-------------|
| `load(path, data_json: false, table_json: false)` | Read a file and replace the current workbook |
| `new_workbook` | Reset the current workbook to empty |

- `path` is relative to the current working directory, or absolute.
- `path` may be `"-"` to read from stdin.
- XLSX vs JSON is detected by magic bytes.
- JSON accepts SheetJS, data JSON, and table JSON with automatic detection.
  Use `data_json` / `table_json` to force a format.
- `load` replaces the current workbook and resets the selected sheet, style IDs,
  and the image base directory.
- XLSX charts are preserved within the supported range.

```ruby
load "input.xlsx"
load "input.json"
load "data.json", data_json: true
load "table.json", table_json: true
load "-"                       # stdin

new_workbook
```

## Reading JSON and CSV

`load` replaces the current workbook. In contrast, `read_text` / `read_json` /
`read_csv` only return Ruby values and do not change the current workbook,
selected sheet, or style IDs.

| Function | Result |
|----------|--------|
| `read_text(path)` | File contents as a String |
| `read_json(path)` | Hash / Array parsed by `JSON.parse` |
| `read_csv(path, headers: false, col_sep: ",")` | Array of arrays, or an array of hashes with `headers: true` |

- `path` is relative to the current working directory or absolute. Use `"-"` for stdin.
- A leading UTF-8 BOM is removed.
- JSON keys are strings. Numbers, booleans, nil, and nested arrays/hashes are supported.
- CSV fields are always strings. Use `.to_i` / `.to_f` for numbers.
- `headers: true` uses the first row as keys. Duplicate headers are last-wins; short rows yield nil and extra columns are ignored.
- Use `col_sep: "\t"` for TSV.
- A single read is limited to 16MB; CSV is limited to 100,000 rows. Stdin is consumed and cannot be read twice.

### JSON example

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

### CSV example

```ruby
rows = read_csv("data.csv", headers: true)
rows.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row["name"]
  set "B#{r}", row["score"].to_i
end
```

With `headers: false` (the default), rows are arrays:

```ruby
rows = read_csv("data.csv")
body = rows[1, rows.length - 1]
body.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row[0]
  set "B#{r}", row[1].to_i
end
```

## Editing

| Function | Description |
|----------|-------------|
| `sheet(name)` | Select a sheet, creating it if needed |
| `set(ref, value, **opts)` | Set a cell value and formatting |
| `formula(ref, expr, **opts)` | Set a cell formula |
| `style(range, **opts)` | Apply formatting to a range (merges with existing styles) |
| `border(range, style:, color:)` | Apply borders to a range |
| `merge(range)` | Merge cells |
| `col_width(col, width)` | Set a column width |
| `row_height(row, height)` | Set a row height |
| `freeze_panes(row:, col:)` | Freeze panes |
| `set_range(anchor, rows, **opts)` | Write a two-dimensional array starting at `anchor` |
| `append_rows(rows, **opts)` | Append rows at column A below the used range |
| `link(ref, target, tooltip: nil)` | Add a hyperlink |
| `unlink(ref)` | Remove a hyperlink |
| `clear_range(range, mode:)` | Clear values, styles, or both |
| `unmerge(range)` | Remove intersecting merged ranges |
| `copy_range(from, to)` | Copy values, formulas, styles, and links |
| `insert_rows(at, count)` / `delete_rows(at, count)` | Insert or delete rows |
| `insert_cols(col, count)` / `delete_cols(col, count)` | Insert or delete columns |
| `hide_rows(from, to, hidden:)` / `hide_cols(from, to, hidden:)` | Hide or show rows / columns |
| `rename_sheet(old, new)` | Rename a sheet |
| `delete_sheet(name)` | Delete a sheet |
| `move_sheet(name, index)` | Move a sheet to a 1-based position |
| `add_table(range, **opts)` / `remove_table(name)` / `tables` | Manage structured tables |
| `add_conditional_format(range, rules)` / `remove_conditional_formats(range)` / `conditional_formats` | Manage conditional formats |
| `add_chart(type, **opts)` / `remove_chart(id)` / `charts` | Manage embedded charts |
| `write_text(path, text)` | Write arbitrary text under the allowed directories |
| `value(ref)` | Read a cell value (cached value) |
| `replace_ext(path, ext)` | Replace the file extension (e.g. `replace_ext("a.json", ".xlsx")` → `"a.xlsx"`) |

Formatting options for `set` / `formula` / `style`:

| Option | Example | Description |
|--------|---------|-------------|
| `bold` / `italic` | `bold: true` | Font style |
| `size` | `size: 18` | Font size |
| `font` | `font: "Arial"` | Font family |
| `color` | `color: "FFFFFF"` | Font color (RGB) |
| `fill` | `fill: "1F4E78"` | Fill color (RGB) |
| `align` / `valign` | `align: :center` | Horizontal/vertical alignment |
| `wrap` | `wrap: true` | Text wrapping |
| `num_fmt` | `num_fmt: "#,##0"` | Number format |
| `border` / `border_color` | `border: :thin` | Border style and color |

Unknown formatting options are rejected to catch typos.

## Bulk writing

Use `set_range` and `append_rows` for larger tables. `values` must be an array
of row arrays, and each cell must be a scalar.

```ruby
set_range "A1", [["Name", "Score"], ["Alice", 10], ["Bob", 20]],
          bold: true
append_rows [["Carol", 30], ["Dave", 40]]
```

- `set_range(anchor, rows, **opts)` starts at `anchor`. The anchor may be a
  single cell (`"B2"`) or a range (`"B2:C4"`). With a range, the rows must fit
  inside it.
- `append_rows(rows, **opts)` starts at column A, immediately below the used
  range.
- Formatting options from `set` are applied to every written cell.
- A `nil` cell clears the value. With formatting options it leaves a
  style-only cell.
- One call can write at most 100,000 cells.

## Sheet management

```ruby
rename_sheet "Data", "Report"
delete_sheet "Old"
move_sheet "Report", 1
```

- Sheet names are matched case-insensitively. `move_sheet` takes a 1-based
  position.
- The current selection is updated after the operation. Deleting the current
  sheet selects the next remaining sheet, or leaves no sheet selected.
- Renaming does not rewrite formula references or chart series that use the
  old sheet name; update those explicitly if needed.

## Row and column operations

```ruby
insert_rows 5, 2
delete_rows 10, 1
insert_cols "C", 1
delete_cols "D", 1

hide_rows 3, 5
hide_rows 3, hidden: false
hide_cols "B", "D"
```

- `insert_*` inserts before the given row or column. `delete_*` removes the
  given row or column. Positions are 1-based for rows and letters for columns.
- Merges, row heights, column widths, freeze panes, tables, auto filters,
  conditional formats, sparklines, pictures, and chart anchors are shifted.
- Formulas and chart series references are **not** rewritten. If the workbook
  contains formulas or charts, `insert_*` / `delete_*` require `force: true`
  and print a warning. Use `force: true` only after checking the references.
- Hidden flags round-trip through XLSX.

## Tables, conditional formats, and charts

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

- Table names are case-insensitive and default to `Table1`, `Table2`, and so
  on. Table ranges cannot overlap.
- Conditional format rules use the JSON `ConditionalRule` fields. Criteria
  accepts Excel forms such as `">"` and aliases such as `greaterThan`.
  Non-color-scale rules require a `style`.
- Chart types are `col`, `bar`, `line`, `area`, `pie`, `doughnut`, `scatter`,
  and `radar`. Series ranges without `!` are qualified with the current
  sheet name. Chart IDs default to `chart1`, `chart2`, and so on.
- `charts` and `tables` / `conditional_formats` describe the current sheet.
- `write_text` writes a text file and is subject to `--allow-dir`.

## Inspecting sheets

`sheet(name)` selects the current sheet. These functions report the current
selection without changing it.

| Function | Result |
|----------|--------|
| `current_sheet` | Current sheet name as a String, or `nil` when no sheet is selected |
| `current_sheet_info` | Hash with the current sheet shape, or `nil` |
| `sheet_names` | Array of all sheet names in workbook order |
| `sheet_info(name)` | Hash for the named sheet, or `nil` |
| `sheet?(name)` | `true` when the sheet exists |

```ruby
sheet "Report"
puts current_sheet          # Report
puts sheet_names.inspect    # ["Report", "Data"]
puts current_sheet_info.inspect
# {"name"=>"Report", "index"=>1, "rows"=>8, "cols"=>5, "cells"=>40, "empty"=>false}

puts sheet_info("Data")["name"]
puts sheet?("data")         # true
```

`sheet_info` and `sheet?` are case-insensitive and do not change the current
sheet. `sheet_info(current_sheet)` has the same shape as
`current_sheet_info`.

`current_sheet_info` contains:

- `name`: sheet name
- `index`: 1-based sheet position
- `rows` / `cols`: maximum used row and column
- `cells`: number of cells with a value or formula
- `empty`: `true` when there are no value/formula cells

Style-only cells are included in `rows` / `cols` but not in `cells`.

## Inspecting cells and layout

| Function | Result |
|----------|--------|
| `cell(ref, compute: false)` | Hash with the cell state, or `nil` when the cell does not exist |
| `range_values(range = nil, compute: false)` | Rectangular Array of cached values |
| `merges` | Array of merged range strings |
| `col_widths` | Array of `{"col"=>"A", "width"=>20.0, "hidden"=>false}` |
| `row_heights` | Array of `{"row"=>1, "height"=>30.0, "hidden"=>false}` |
| `freeze_info` | `{"row"=>2, "col"=>0}` or `nil` |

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

`cell` returns the same `t` / `v` / `f` / `z` / `l` fields as the JSON cell
format, plus a resolved `style` Hash. A style-only cell returns a Hash with
`style` but no `v`; a missing cell returns `nil`.

`range_values` returns a rectangular array with `nil` for empty cells and keeps
Ruby value types. With no argument it uses the current sheet's used range.
A range may contain at most 100,000 cells. Formula cells return their cached
value; pass `compute: true` to `cell` or `range_values` to evaluate formulas
first.

`merges`, `col_widths`, and `row_heights` return only explicitly set layout
information. Hidden rows and columns appear with `"hidden"=>true`.
`freeze_info` returns `nil` when no panes are frozen.

## Reading the current sheet

These functions convert the current sheet in memory and return Ruby values.
They do not write to stdout or files. Use `sheet(name)` to switch sheets.

| Function | Result |
|----------|--------|
| `current_json(book: true, date_mode: :serial, compute: false)` | Hash for the current sheet |
| `workbook_json(book: true, date_mode: :serial, compute: false)` | Hash for the whole workbook |
| `current_csv(headers: false, range: nil, compute: false)` | Array of String arrays, or an array of hashes with `headers: true` |
| `current_md(mode: :f, first_row_header: false, compact: false, range: nil, compute: false)` | Markdown String |
| `current_html(mode: :v, grid: false, range: nil, compute: false)` | HTML String |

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

- `current_json` returns the current sheet only. With `book: true` (default) it
  uses the `version` + `book` wrapper; `book: false` returns the sheet object.
- `workbook_json` converts every sheet. With the same options it returns the
  same value as `read_json` on a file written by `to_json`.
- `current_csv` uses the same string values as `read_csv`; use `.to_i` /
  `.to_f` for numbers.
- An empty current sheet yields `[]` from `current_csv` and `""` from
  `current_md` / `current_html`.
- In-memory JSON always uses base64 images; `image_mode: :file` is not
  supported. `current_json` does not include charts, while `workbook_json`
  keeps the same charts as `to_json`.

## Output

Omit the `path` argument or pass `"-"` to write to **stdout**. Pass a string to
write a **file**. Existing files are overwritten.

```ruby
to_xlsx "report.xlsx"   # file
to_xlsx                 # stdout

to_json "report.json"
to_md   "report.md", mode: :both
to_html "report.html", grid: true
to_csv  "report.csv", sheet: "Report"
```

You can write multiple formats in one macro. File output is written to a
temporary file and renamed into place.

### `to_xlsx`

```ruby
to_xlsx(path = nil, compute: false, autofit: false)
```

- `compute`: evaluate formulas and fill cached values
- `autofit`: auto-fit column widths to their contents

### `to_json`

```ruby
to_json(path = nil, date_mode: :serial, book: true, compute: false,
        image_mode: :base64, overwrite_images: false)
```

- `date_mode`: `:serial` (default), `:display`, or `:rfc3339`
- `book`: `true` for the `version` + `book` wrapper, `false` for the single-sheet shape
- `compute`: evaluate formulas before writing
- `image_mode`: `:base64` (default) or `:file`
- `overwrite_images`: overwrite existing images with `image_mode: :file`

With `image_mode: :file`, images are written next to the output file (or the
current directory when writing to stdout).

### `to_md`

```ruby
to_md(path = nil, mode: :f, first_row_header: false, compact: false,
      range: nil, compute: false)
```

- `mode`: `:f` (formula first, default), `:v` (value first), or `:both`
- `first_row_header`: treat the first row as a table header
- `compact`: suppress column padding
- `range`: output range such as `"A1:F20"`
- `compute`: evaluate formulas before writing

### `to_html`

```ruby
to_html(path = nil, mode: :v, grid: false, range: nil, compute: false)
```

- `mode`: `:f`, `:v` (default), or `:both`
- `grid`: show thin gray borders on cells without explicit borders
- `range`: output range
- `compute`: evaluate formulas before writing

### `to_csv`

```ruby
to_csv(path = nil, sheet: nil, sheet_index: 0, range: nil, compute: false)
```

- `sheet`: sheet name
- `sheet_index`: 1-based sheet index (`sheet` takes precedence)
- `range`: output range
- `compute`: evaluate formulas before writing

## stdout and stderr

| Output | Destination |
|--------|-------------|
| `to_xlsx` / `to_json` / `to_md` / `to_html` / `to_csv` without a path | stdout |
| `puts` / `print` / `STDOUT` in mruby | stderr |
| conversion warnings | stderr |

`puts` is diagnostic output so that it does not corrupt data written to stdout.

```sh
# write Markdown to stdout
cat input.json | json2xlsx macro to_md.rb > output.md
```

```ruby
# to_md.rb
load "-"
to_md
```

## CLI equivalence

| CLI | Macro |
|-----|-------|
| `to-xlsx -i a.json -o b.xlsx` | `load "a.json"` + `to_xlsx "b.xlsx"` |
| `to-json -i a.xlsx -o b.json` | `load "a.xlsx"` + `to_json "b.json"` |
| `to-md -i a.xlsx -o b.md --mode both` | `load "a.xlsx"` + `to_md "b.md", mode: :both` |
| `to-html -i a.xlsx -o b.html --grid` | `load "a.xlsx"` + `to_html "b.html", grid: true` |
| `to-csv -i a.xlsx -o b.csv --sheet Sales` | `load "a.xlsx"` + `to_csv "b.csv", sheet: "Sales"` |
| `to-xlsx -i a.json -o b.xlsx --compute` | `load "a.json"` + `to_xlsx "b.xlsx", compute: true` |

## Batch processing

`load` replaces the current workbook, so a loop can process multiple files one after another.
Use `new_workbook` when you build each workbook from scratch instead of loading a file.

```ruby
%w[input1.json input2.json].each do |src|
  load src
  to_xlsx replace_ext(src, ".xlsx")
end
```

Explicit input/output pairs avoid filename manipulation entirely:

```ruby
[
  ["data/a.json", "out/a.xlsx"],
  ["data/b.json", "out/b.xlsx"],
].each do |src, dst|
  load src
  to_xlsx dst
end
```

The execution time and instruction budget apply to the whole macro, so use
`--max-time` / `--max-instructions` when processing many files.

## File IO and sandbox

- `load` and `to_*` are Go host functions. File IO uses `os.Open` / `os.Create`
  on the Go side, so mruby does not need `File` / `IO`.
- The mruby sandbox denies Ruby-level `eval`, `load`, `require`, `File`, `IO`,
  and `Network`. The DSL `load` above is a host function and remains available.
  Macros can access files only through the DSL and the output functions.
- File IO defaults to the **current directory and its descendants**.
- `--allow-dir DIR` restricts IO to **only the specified directories**.
  Add `--allow-dir .` if the current directory should remain available.
  The flag is repeatable.

```bash
# current directory only
json2xlsx macro script.rb

# current directory and /tmp/data
json2xlsx macro script.rb --allow-dir . --allow-dir /tmp/data

# only /tmp/sandbox (the current directory is not allowed)
json2xlsx macro script.rb --allow-dir /tmp/sandbox
```

- Relative paths are resolved against the current directory. Symlinks are
  resolved to real paths, and escapes outside an allowed root are rejected.
- Output paths are checked through their parent directory's real path.
- Picture paths from loaded JSON (`pictures[].path`, `background.path`) and
  image files written by `to_json(image_mode: :file)` are subject to the same
  restrictions. When `to_json` writes to stdout with `image_mode: :file`, the
  image base directory is the current directory, so that directory must be allowed.
- stdin / stdout are always allowed. The macro file itself is not restricted by
  `--allow-dir`.
- Directories passed to `--allow-dir` must already exist.
- The MCP server does not expose macros.

## Examples

### Create a workbook

```ruby
new_workbook
sheet "Sales"

set "A1", "2026 Sales Report",
    bold: true, size: 18, color: "FFFFFF", fill: "1F4E78", align: :center
merge "A1:E1"

set "A2", "Month", bold: true, fill: "D9E1F2"
set "B2", "Sales", bold: true, fill: "D9E1F2"

set "A3", "Jan"
set "B3", 120_000, num_fmt: "#,##0"
formula "B4", "SUM(B3:B3)", num_fmt: "#,##0"

col_width "A", 10
col_width "B", 16
freeze_panes row: 2

to_xlsx "report.xlsx", compute: true
to_md   "report.md", mode: :both, compute: true
```

The full demo lives in [`samples/macros/report.rb`](../samples/macros/report.rb).

### Convert an existing file

```ruby
load "input.xlsx"
to_json "output.json"
to_md   "output.md", mode: :both
```

See also [`samples/macros/convert.rb`](../samples/macros/convert.rb).

### Data JSON to CSV

```ruby
load "data.json", data_json: true
to_csv "data.csv"
```

## Embedding

```text
macro.rb
  → go-mrbc (Prism → RITE 04.00)
  → go-mrbvm (VM)
       prelude.rb: defines set / load / to_md and friends
       __j2x_apply(json): host function
  → update the current json2xlsx.Workbook
  → to_xlsx uses ConvertWorkbook; to_md / to_html / to_csv use Workbook converters;
    to_json serializes to in-memory XLSX and reuses the CLI converter
```

- Host functions do not receive Ruby keyword arguments, so the prelude serializes
  `**opts` with `JSON.generate` and sends a single JSON operation to `__j2x_apply`.
- `load` detects XLSX vs JSON and reattaches charts to the workbook.
- `to_json` serializes the current workbook to an in-memory XLSX and calls the
  same converter as the CLI, keeping date, image, and style handling consistent.
- `to_csv` uses `ToCSVWorkbook` to generate CSV directly from the workbook.
- The prelude is compiled before the macro, so `.mrb` macros can use the DSL too.

## Limitations

- Only the mruby 4.0.0 subset is supported. Unsupported syntax fails at compile time
  with file name, line, and column.
- There is exactly one current workbook. Multiple workbooks are not supported.
- `to_info` and the legacy `rows` accessor are not implemented. Use
  `range_values` / `current_json` / `current_csv` / `current_sheet_info` for
  in-memory reads.
- Formulas are not evaluated automatically; use `compute: true` on output,
  `cell`, or `range_values`. Renaming sheets or inserting/deleting rows or
  columns does not rewrite formula or chart series references.
- `value(ref)` returns a scalar (string, number, boolean, or nil). Use
  `current_json` when structured cell data is needed.
- A single `style` / `border` call can cover at most 100,000 cells.
- `to_json` goes through an in-memory XLSX, so some JSON-only representations
  (such as image paths) are normalized.
- Macros are CLI-only and are not exposed through the MCP server.

## Skill for AI agents

A skill for AI agents that write macros is included:

- `skills/json2xlsx-mruby-macro-writer/SKILL.md`
- `skills/json2xlsx-mruby-macro-writer/SKILL.ja.md`

It covers `load` / `read_json` / `read_csv`, `set` / `formula`, `to_*`,
common mistakes, execution limits, and a validation checklist.

## Dependencies

Macros run on `go-mrbc` v0.1.1 and `go-mrbvm` v0.1.2.
