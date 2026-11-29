---
name: json2xlsx-mruby-macro-writer
description: Write complete mruby macros for the json2xlsx macro command: load workbooks, read JSON/CSV as Ruby data, format cells, and output XLSX, JSON, Markdown, HTML, or CSV.
---

# json2xlsx-mruby-macro-writer

Use this skill when the user asks for:

- an mruby macro that creates or edits an XLSX workbook,
- a JSON or CSV to XLSX transformation,
- conversion of an existing workbook to XLSX, JSON, Markdown, HTML, or CSV,
- batch conversion of multiple files.

For plain SheetJS JSON or high-level `tables` JSON, use the
`sheetjs-json-writer` or `table-json-writer` skill instead.

## Absolute rules

- Deliver one complete, runnable `.rb` macro. Do not split it into fragments, and do not omit the output call.
- `json2xlsx macro` has no `-i` / `-o`. The macro must read and write files itself.
- Use only the DSL described here. Do not use `File`, `IO`, network access, `eval`, Ruby `load`/`require`, or gems.
- `puts` / `print` / `STDOUT` in the macro are diagnostic and go to stderr. Workbook output goes to stdout or a file through `to_*`.
- If formulas need cached values, pass `compute: true` to the relevant `to_*` call.
- Use `replace_ext` for file-name changes. Regexp-based `sub` / `gsub` also works in the current mruby VM.
- If a command runner is available, validate with `json2xlsx macro <file.rb>`. Do not use MCP `json2xlsx_validate` / `json2xlsx_preview` to validate macro source.
- Macros are CLI-only. There is no MCP tool that executes them. If only MCP tools are available, write the `.rb` file and give the user the exact command.
- File IO is restricted to the current directory by default. With `--allow-dir`, only the listed directories are allowed; add `--allow-dir .` to keep the current directory available.
- Never claim that a macro ran or produced a file unless you actually ran it and checked the result.

## Workflow

1. Decide the input:
   - new workbook: `new_workbook`
   - existing workbook: `load`
   - data for extraction: `read_json` / `read_csv` / `read_text`
2. Write the workbook with `sheet`, `set`, `formula`, `style`, `border`, `merge`, `col_width`, `row_height`, and `freeze_panes`.
3. Add at least one output call: `to_xlsx`, `to_json`, `to_md`, `to_html`, or `to_csv`.
   `current_*` / `workbook_json` only read data and do not count as output.
4. If possible, run the macro and inspect the generated files.
5. Run the checklist at the end.

## Canonical skeletons

### New workbook

```ruby
new_workbook
sheet "Report"
set "A1", "Title", bold: true, size: 16
formula "B2", "SUM(B3:B5)", num_fmt: "#,##0"
to_xlsx "report.xlsx", compute: true
```

### Existing workbook

```ruby
load "input.xlsx"
sheet "Report"
set "A1", "Updated"
to_xlsx "output.xlsx"
```

### JSON data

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

### CSV data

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

## DSL reference

### Workbook loading

| Function | Description |
|---|---|
| `new_workbook` | Reset the current workbook to empty |
| `load(path, data_json: false, table_json: false)` | Read XLSX or workbook JSON and replace the current workbook |

- `load` auto-detects XLSX vs JSON. JSON accepts SheetJS, data JSON, and table JSON.
- `load` replaces the current workbook and resets the selected sheet, style IDs, and image base directory.
- `load "-"` reads stdin.
- `load` is for workbooks. For arbitrary JSON data, use `read_json`.
- `new_workbook` before `load` is unnecessary.

### Data readers

These return Ruby values and do not change the current workbook, selected sheet, or style IDs.

| Function | Result |
|---|---|
| `read_text(path)` | File contents as a String |
| `read_json(path)` | Hash / Array parsed with `JSON.parse` |
| `read_csv(path, headers: false, col_sep: ",")` | Array of arrays, or an array of hashes with `headers: true` |

- JSON keys are strings: use `data["items"]`, not `data.items`.
- Use the actual structure of the provided JSON. Do not assume that an `items` key exists.
- JSON values keep their types: numbers, strings, booleans, nil, nested arrays, and nested hashes.
- CSV fields are always strings. Use `.to_i` / `.to_f` before writing numbers.
- `headers: true` uses the first row as hash keys. Duplicate headers are last-wins; short rows yield `nil`; extra columns are ignored.
- Use `col_sep: "\t"` for TSV.
- `path` may be `"-"` for stdin. Stdin is consumed and cannot be read twice.
- A leading UTF-8 BOM is removed.
- A single read is limited to 16MB; CSV is limited to 100,000 rows.

### Inspecting sheets

| Function | Result |
|---|---|
| `current_sheet` | Current sheet name, or `nil` |
| `current_sheet_info` | Hash with `name`, `index`, `rows`, `cols`, `cells`, and `empty` |
| `sheet_names` | Array of all sheet names |
| `sheet_info(name)` | Hash for the named sheet, or `nil` |
| `sheet?(name)` | `true` when the sheet exists |

```ruby
sheet "Data"
puts current_sheet          # Data
puts sheet_names.inspect    # ["Data", "Report"]
puts current_sheet_info["rows"]
puts sheet?("data")         # true
```

- Use `sheet(name)` to switch the current sheet. It creates the sheet if it does not exist.
- `load` selects the first sheet; `new_workbook` leaves no sheet selected.
- `current_sheet_info["cells"]` counts value/formula cells; style-only cells affect `rows` / `cols` only.
- `sheet_info` / `sheet?` are case-insensitive and do not change the current sheet.

### Inspecting cells and layout

| Function | Result |
|---|---|
| `cell(ref, compute: false)` | Hash with `t` / `v` / `f` / `z` / `l` / `style`, or `nil` |
| `range_values(range = nil, compute: false)` | Rectangular array of cached values |
| `merges` | Array of merged range strings |
| `col_widths` | Array of `{"col", "width"}` |
| `row_heights` | Array of `{"row", "height"}` |
| `freeze_info` | `{"row", "col"}` or `nil` |

```ruby
set "A1", 10, num_fmt: "#,##0", bold: true
cell("A1")["v"]                 # 10
cell("A1")["z"]                 # "#,##0"
cell("A1")["style"]["font"]["bold"]

range_values("A1:C3")
range_values                    # used range
merges
col_widths
row_heights
freeze_info
```

- `cell` returns `nil` for a missing cell; a style-only cell has `style` but no `v`.
- `range_values` uses `nil` for empty cells, keeps Ruby types, and is limited to 100,000 cells.
- `cell` / `range_values` return cached formula values. Pass `compute: true` to evaluate formulas.
- Layout getters return only explicitly set values.

### Reading the current sheet

These return Ruby values and do not write to stdout or files.

| Function | Result |
|---|---|
| `current_json(book: true, date_mode: :serial, compute: false)` | Hash for the current sheet |
| `workbook_json(book: true, date_mode: :serial, compute: false)` | Hash for the whole workbook |
| `current_csv(headers: false, range: nil, compute: false)` | Array of String arrays, or hashes with `headers: true` |
| `current_md(mode: :f, first_row_header: false, compact: false, range: nil, compute: false)` | Markdown String |
| `current_html(mode: :v, grid: false, range: nil, compute: false)` | HTML String |

```ruby
sheet "Data"
json = current_json
rows = current_csv(headers: true)
markdown = current_md
```

- `current_*` use only the selected sheet. Call `sheet(name)` first.
- `current_json` defaults to the `version` + `book` wrapper. Use `book: false` for the sheet object.
- `workbook_json` matches `read_json` of a file written by `to_json` with the same options.
- `current_json` omits charts; `workbook_json` preserves them.
- In-memory JSON uses base64 images only.
- CSV values are strings, like `read_csv`.
- Empty sheets: `current_csv` returns `[]`; `current_md` / `current_html` return `""`.

### Editing

| Function | Description |
|---|---|
| `sheet(name)` | Select a sheet, creating it if needed |
| `set(ref, value, **opts)` | Set a cell value and formatting |
| `formula(ref, expr, **opts)` | Set a cell formula |
| `style(range, **opts)` | Apply formatting to a range, merging with existing styles |
| `border(range, style:, color:)` | Apply borders to a range |
| `merge(range)` | Merge cells |
| `col_width(col, width)` | Set a column width |
| `row_height(row, height)` | Set a row height |
| `freeze_panes(row:, col:)` | Freeze panes |
| `set_range(anchor, rows, **opts)` | Write a 2D array from an anchor cell or range |
| `append_rows(rows, **opts)` | Append rows at column A below the used range |
| `link(ref, target, tooltip: nil)` | Add a hyperlink |
| `unlink(ref)` | Remove a hyperlink |
| `clear_range(range, mode:)` | Clear values, styles, or both |
| `unmerge(range)` | Remove intersecting merges |
| `copy_range(from, to)` | Copy values, formulas, styles, and links |
| `insert_rows(at, count)` / `delete_rows(at, count)` | Insert or delete rows |
| `insert_cols(col, count)` / `delete_cols(col, count)` | Insert or delete columns |
| `hide_rows(from, to, hidden:)` / `hide_cols(from, to, hidden:)` | Hide or show rows / columns |
| `rename_sheet(old, new)` | Rename a sheet |
| `delete_sheet(name)` | Delete a sheet |
| `move_sheet(name, index)` | Move a sheet to a 1-based position |
| `add_table(range, **opts)` / `remove_table(name)` / `tables` | Manage tables |
| `add_conditional_format(range, rules)` / `remove_conditional_formats(range)` / `conditional_formats` | Manage conditional formats |
| `add_chart(type, **opts)` / `remove_chart(id)` / `charts` | Manage charts |
| `write_text(path, text)` | Write arbitrary text |
| `value(ref)` | Read a cell's cached value |
| `replace_ext(path, ext)` | Replace the last file extension |

Formatting options for `set` / `formula` / `style`:

| Option | Example | Description |
|---|---|---|
| `bold` / `italic` | `bold: true` | Font style |
| `size` | `size: 18` | Font size |
| `font` | `font: "Arial"` | Font family |
| `color` | `color: "FFFFFF"` | Font color |
| `fill` | `fill: "1F4E78"` | Fill color |
| `align` / `valign` | `align: :center` | Horizontal / vertical alignment |
| `wrap` | `wrap: true` | Text wrapping |
| `num_fmt` | `num_fmt: "#,##0"` | Number format |
| `border` / `border_color` | `border: :thin` | Border style and color |

Rules:

- `set` accepts only scalars: String, Integer, Float, true, false, or nil. Do not pass a Hash or Array.
- Use `formula` for formulas. Do not write a formula with `set` and a leading `=`.
- Formula expressions normally omit the leading `=`.
- `value(ref)` returns only a cached value. A formula added by the macro has no cached value unless `compute: true` was used.
- Use `freeze_panes`, not `freeze`.
- Unknown formatting options are errors. Do not invent option names.
- Sheet names are limited to 31 characters and must not contain `[]:*?/\`.

### Links and range edits

```ruby
link "A1", "https://example.com", tooltip: "Example"
unlink "A1"
write_text "notes.txt", text

clear_range "A1:C10"                 # values, styles, and links
clear_range "A1:C10", mode: :values
clear_range "A1:C10", mode: :styles
unmerge "A1:B2"
copy_range "A1:C10", "E1"
```

- `copy_range` copies values, formulas, styles, and links; source blanks clear the destination.
- `clear_range` and `copy_range` are limited to 100,000 cells.
- `write_text` follows `--allow-dir`; `"-"` writes to stdout.
- `unmerge` removes any merge that intersects the range.

### Row and column operations

```ruby
insert_rows 5, 2
delete_rows 10, 1
insert_cols "C", 1
delete_cols "D", 1
hide_rows 3, 5
hide_cols "B", "D"
```

- Positions are 1-based for rows; columns use letters.
- Formulas and chart references are not rewritten. Pass `force: true` when formulas or charts exist.
- Hidden flags round-trip through XLSX.

### Tables, conditional formats, and charts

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

- Table names default to `Table1`, `Table2`, ...; ranges cannot overlap.
- Conditional format criteria accept Excel forms (`">"`) and aliases (`greaterThan`); non-color-scale rules need `style`.
- Chart types: `col`, `bar`, `line`, `area`, `pie`, `doughnut`, `scatter`, `radar`.
- Series ranges without `!` are qualified with the current sheet.
- `tables` / `conditional_formats` / `charts` describe the current sheet.

### Bulk writing

```ruby
set_range "A1", [["Name", "Score"], ["Alice", 10], ["Bob", 20]], bold: true
append_rows [["Carol", 30], ["Dave", 40]]
```

- `values` is an array of row arrays; cells must be scalars.
- `set_range` accepts a cell anchor (`"B2"`) or a range (`"B2:C4"`); values must fit a range.
- `append_rows` starts at column A below the used range.
- Formatting options are applied to every written cell.
- One call can write at most 100,000 cells.

### Sheet management

```ruby
rename_sheet "Data", "Report"
delete_sheet "Old"
move_sheet "Report", 1
```

- Names are case-insensitive; `move_sheet` positions are 1-based.
- The current selection is updated after each operation.
- Renaming does not rewrite formula references; update them manually if needed.

### Output

| Function | Options |
|---|---|
| `to_xlsx(path = nil, compute: false, autofit: false)` | Formula evaluation, column auto-fit |
| `to_json(path = nil, date_mode: :serial, book: true, compute: false, image_mode: :base64, overwrite_images: false)` | Date mode, book wrapper, images |
| `to_md(path = nil, mode: :f, first_row_header: false, compact: false, range: nil, compute: false)` | Markdown display mode and range |
| `to_html(path = nil, mode: :v, grid: false, range: nil, compute: false)` | HTML display mode and grid lines |
| `to_csv(path = nil, sheet: nil, sheet_index: 0, range: nil, compute: false)` | Sheet selection and range |

- Omit `path` or pass `"-"` to write to stdout.
- Pass a string to write a file. Existing files are overwritten.
- File IO is restricted to the allowed directories. By default that is the current directory and its descendants. `--allow-dir DIR` (repeatable) switches to an allowlist; `--allow-dir .` must be added explicitly to keep the current directory.
- `to_json` uses the book wrapper by default. Use `book: false` for the single-sheet shape.
- `date_mode` is `:serial`, `:display`, or `:rfc3339`.
- `image_mode` is `:base64` or `:file`.
- `mode` for Markdown/HTML is `:f` (formula first), `:v` (value first), or `:both`.
- `sheet_index` is 1-based.
- Multiple outputs are allowed. Do not mix multiple binary or text outputs on stdout unless the user explicitly wants concatenated data.
- Conversion warnings go to stderr; the macro continues.

## Examples

### Formatted report

```ruby
new_workbook
sheet "Sales"

set "A1", "2026 Sales Report",
    bold: true, size: 18, color: "FFFFFF", fill: "1F4E78", align: :center
merge "A1:D1"
row_height 1, 32

set "A2", "Month", bold: true, fill: "D9E1F2"
set "B2", "Sales", bold: true, fill: "D9E1F2"
set "C2", "Cost",  bold: true, fill: "D9E1F2"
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

### JSON extraction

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

### CSV extraction with headers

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

### CSV extraction as arrays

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

### Convert an existing workbook

```ruby
load "input.xlsx"

to_json "output.json", date_mode: :rfc3339
to_md   "output.md", mode: :both
to_html "output.html", grid: true
to_csv  "output.csv"
```

### Batch conversion

```ruby
%w[input1.json input2.json].each do |src|
  load src
  to_xlsx replace_ext(src, ".xlsx")
end
```

Run batch macros with larger limits when needed:

```sh
json2xlsx macro batch.rb --max-time 30s --max-instructions 20000000
```

The defaults are 3 seconds and 5,000,000 instructions for the whole macro.

## Common mistakes

- Using `load "data.json"` for arbitrary JSON. Use `read_json "data.json"` instead.
- Accessing JSON hashes as `data.items`. Use `data["items"]`.
- Passing a Hash or Array to `set`. Extract a scalar value first.
- Using CSV strings as numbers. Convert with `.to_i` / `.to_f`.
- Forgetting `compute: true` and expecting formula results in `to_xlsx` / `to_json` / `to_csv`.
- Using `-i` / `-o` with `json2xlsx macro`.
- Forgetting to call any `to_*` output function. `current_*` are readers, not outputs.
- Calling `current_*` before selecting a sheet with `sheet` or `load`.
- Expecting `current_json` to contain every sheet; use `workbook_json` for the whole workbook.
- Using `value(ref)` when the formula or style is needed; use `cell(ref)`.
- Expecting `range_values` to evaluate formulas; pass `compute: true`.
- Writing large tables with one `set` per cell; use `set_range` / `append_rows`.
- Renaming a sheet and expecting formula references to update automatically.
- Inserting/deleting rows or columns in a workbook with formulas/charts without `force: true`.
- Adding a non-color-scale conditional format without `style`.
- Using `File`, `IO`, `eval`, `require`, or network access.
- Using `freeze` instead of `freeze_panes`.
- Writing multiple outputs to stdout and expecting separate streams.
- Processing many files without raising `--max-time` / `--max-instructions`.
- Writing outside the current directory without `--allow-dir`.
- Assuming `--allow-dir` keeps the current directory allowed.
- Reusing the same output path in a batch loop.
- Using MCP `json2xlsx_validate` / `json2xlsx_preview` on a macro file.

## Validation

If a command runner is available:

1. Write the macro to a `.rb` file.
2. Run `json2xlsx macro file.rb`.
3. For batch work, add `--max-time` and `--max-instructions`.
4. Inspect outputs with `json2xlsx info -i out.xlsx`, `json2xlsx to-md`, or `json2xlsx to-json`.
5. Compile/runtime errors include `file.rb:line`; fix the reported line.
6. If execution is not possible, say that the macro was not run and provide the exact command for the user.

## Final checklist

- Is the macro a complete runnable `.rb` file?
- Does it read the intended workbook or data?
- Does it write at least one `to_*` output?
- Does it select a sheet before using `current_*`?
- Are JSON keys accessed as strings?
- Are CSV values converted to numbers where needed?
- Is `compute: true` set when formula values are required?
- Are output paths distinct in batch loops?
- Are all file paths inside the allowed directories (`--allow-dir`)?
- Are execution limits sufficient for batch work?
- Does it avoid `-i` / `-o`, `File` / `IO`?

## References

- [Macro DSL documentation](../../docs/macro.md)
- [Report sample](../../samples/macros/report.rb)
- [Conversion sample](../../samples/macros/convert.rb)
- [Batch sample](../../samples/macros/batch.rb)
- [JSON/CSV reading sample](../../samples/macros/read_data.rb)
