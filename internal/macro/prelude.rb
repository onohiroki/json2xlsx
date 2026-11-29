# json2xlsx mruby macro DSL prelude.
#
# The Go side registers a single host function, __j2x_apply(json), and this
# prelude turns the keyword-argument DSL into JSON operations. The VM passes
# positional arguments to host functions only, so **opts is serialized here.

$j2x_sheet = nil

def self.new_workbook
  __j2x_apply(JSON.generate({"op" => "new_workbook"}))
  $j2x_sheet = nil
end

# Replace the last file extension. The extension may omit the leading dot.
# Examples: replace_ext("a.json", ".xlsx") => "a.xlsx"
#           replace_ext("dir/a", "xlsx")   => "dir/a.xlsx"
def self.replace_ext(path, ext)
  s = path.to_s
  e = ext.to_s
  e = "." + e unless e.start_with?(".")

  slash = s.rindex("/")
  backslash = s.rindex("\\")
  sep = slash
  sep = backslash if backslash && (!sep || backslash > sep)

  dot = s.rindex(".")
  name_start = sep ? sep + 1 : 0
  if dot && dot > name_start
    s[0, dot] + e
  else
    s + e
  end
end

def self.load(path, data_json: false, table_json: false)
  __j2x_apply(JSON.generate({
    "op" => "load",
    "path" => path.to_s,
    "data_json" => data_json,
    "table_json" => table_json
  }))
  $j2x_sheet = nil
end

def self.read_text(path)
  __j2x_apply(JSON.generate({
    "op" => "read",
    "format" => "text",
    "path" => path.to_s
  }))
end

def self.read_json(path)
  JSON.parse(read_text(path))
end

# Convert CSV rows to an array of hashes keyed by the first row.
def self.__j2x_rows_to_hashes(rows)
  return [] if rows.length < 2

  keys = rows[0]
  rows[1, rows.length - 1].map do |row|
    h = {}
    keys.each_with_index do |key, i|
      h[key] = row[i]
    end
    h
  end
end

# Read CSV as an array of arrays. With headers: true, the first row is used as
# keys and an array of hashes is returned. All fields are strings.
def self.read_csv(path, headers: false, col_sep: ",")
  rows = __j2x_apply(JSON.generate({
    "op" => "read",
    "format" => "csv",
    "path" => path.to_s,
    "col_sep" => col_sep.to_s
  }))
  return rows unless headers
  __j2x_rows_to_hashes(rows)
end

def self.sheet(name)
  $j2x_sheet = name.to_s
  __j2x_apply(JSON.generate({
    "op" => "sheet",
    "name" => $j2x_sheet
  }))
end

def self.rename_sheet(old_name, new_name)
  __j2x_apply(JSON.generate({
    "op" => "rename_sheet",
    "old_name" => old_name.to_s,
    "new_name" => new_name.to_s
  }))
  $j2x_sheet = current_sheet
end

def self.delete_sheet(name)
  __j2x_apply(JSON.generate({
    "op" => "delete_sheet",
    "name" => name.to_s
  }))
  $j2x_sheet = current_sheet
end

def self.move_sheet(name, index)
  __j2x_apply(JSON.generate({
    "op" => "move_sheet",
    "name" => name.to_s,
    "index" => index
  }))
  $j2x_sheet = current_sheet
end

def self.insert_rows(at, count = 1, force: false)
  __j2x_apply(JSON.generate({
    "op" => "insert_rows",
    "sheet" => $j2x_sheet,
    "at" => at.to_i,
    "count" => count.to_i,
    "force" => force
  }))
end

def self.delete_rows(at, count = 1, force: false)
  __j2x_apply(JSON.generate({
    "op" => "delete_rows",
    "sheet" => $j2x_sheet,
    "at" => at.to_i,
    "count" => count.to_i,
    "force" => force
  }))
end

def self.insert_cols(at, count = 1, force: false)
  __j2x_apply(JSON.generate({
    "op" => "insert_cols",
    "sheet" => $j2x_sheet,
    "at" => at.to_s,
    "count" => count.to_i,
    "force" => force
  }))
end

def self.delete_cols(at, count = 1, force: false)
  __j2x_apply(JSON.generate({
    "op" => "delete_cols",
    "sheet" => $j2x_sheet,
    "at" => at.to_s,
    "count" => count.to_i,
    "force" => force
  }))
end

def self.hide_rows(from, to = nil, hidden: true)
  __j2x_apply(JSON.generate({
    "op" => "hide_rows",
    "sheet" => $j2x_sheet,
    "from" => from.to_i,
    "to" => (to || from).to_i,
    "hidden" => hidden
  }))
end

def self.hide_cols(from, to = nil, hidden: true)
  __j2x_apply(JSON.generate({
    "op" => "hide_cols",
    "sheet" => $j2x_sheet,
    "from" => from.to_s,
    "to" => (to || from).to_s,
    "hidden" => hidden
  }))
end

def self.__j2x_sheet_state
  JSON.parse(__j2x_apply(JSON.generate({"op" => "sheet_state"})))
end

def self.current_sheet
  __j2x_sheet_state["current"]
end

def self.current_sheet_info
  __j2x_sheet_state["info"]
end

def self.sheet_names
  __j2x_sheet_state["sheets"]
end

def self.sheet_info(name)
  JSON.parse(__j2x_apply(JSON.generate({
    "op" => "sheet_info",
    "name" => name.to_s
  })))
end

def self.sheet?(name)
  !sheet_info(name).nil?
end

# Return the full cell state, or nil when the cell does not exist.
def self.cell(ref, compute: false)
  raw = __j2x_apply(JSON.generate({
    "op" => "cell_info",
    "ref" => ref.to_s,
    "compute" => compute
  }))
  return nil if raw.nil?
  JSON.parse(raw)
end

# Return a rectangular array of cached values for a range. With no range,
# use the current sheet's used range.
def self.range_values(range = nil, compute: false)
  __j2x_apply(JSON.generate({
    "op" => "range_values",
    "range" => range && range.to_s,
    "compute" => compute
  }))
end

def self.__j2x_layout
  JSON.parse(__j2x_apply(JSON.generate({"op" => "layout"})))
end

def self.merges
  __j2x_layout["merges"]
end

def self.col_widths
  __j2x_layout["col_widths"]
end

def self.row_heights
  __j2x_layout["row_heights"]
end

def self.freeze_info
  __j2x_layout["freeze"]
end

def self.set(ref, value = nil, **opts)
  __j2x_apply(JSON.generate({
    "op" => "set",
    "sheet" => $j2x_sheet,
    "ref" => ref.to_s,
    "value" => value,
    "opts" => opts
  }))
end

def self.set_range(anchor, values, **opts)
  __j2x_apply(JSON.generate({
    "op" => "set_range",
    "sheet" => $j2x_sheet,
    "range" => anchor.to_s,
    "values" => values,
    "opts" => opts
  }))
end

def self.append_rows(values, **opts)
  __j2x_apply(JSON.generate({
    "op" => "append_rows",
    "sheet" => $j2x_sheet,
    "values" => values,
    "opts" => opts
  }))
end

def self.link(ref, target, tooltip: nil)
  __j2x_apply(JSON.generate({
    "op" => "link",
    "sheet" => $j2x_sheet,
    "ref" => ref.to_s,
    "target" => target.to_s,
    "tooltip" => tooltip && tooltip.to_s
  }))
end

def self.unlink(ref)
  __j2x_apply(JSON.generate({
    "op" => "unlink",
    "sheet" => $j2x_sheet,
    "ref" => ref.to_s
  }))
end

def self.write_text(path, text)
  __j2x_apply(JSON.generate({
    "op" => "write_text",
    "path" => path.to_s,
    "text" => text.to_s
  }))
end

def self.clear_range(range, mode: :all)
  __j2x_apply(JSON.generate({
    "op" => "clear_range",
    "sheet" => $j2x_sheet,
    "range" => range.to_s,
    "mode" => mode
  }))
end

def self.unmerge(range)
  __j2x_apply(JSON.generate({
    "op" => "unmerge",
    "sheet" => $j2x_sheet,
    "range" => range.to_s
  }))
end

def self.copy_range(from, to)
  __j2x_apply(JSON.generate({
    "op" => "copy_range",
    "sheet" => $j2x_sheet,
    "from" => from.to_s,
    "to" => to.to_s
  }))
end

def self.add_table(range, name: nil, style: "TableStyleMedium2",
                  header_row: true, banded_rows: true, banded_columns: false,
                  first_column: false, last_column: false)
  __j2x_apply(JSON.generate({
    "op" => "add_table",
    "sheet" => $j2x_sheet,
    "range" => range.to_s,
    "name" => name && name.to_s,
    "style" => style && style.to_s,
    "header_row" => header_row,
    "banded_rows" => banded_rows,
    "banded_columns" => banded_columns,
    "first_column" => first_column,
    "last_column" => last_column
  }))
end

def self.remove_table(name)
  __j2x_apply(JSON.generate({
    "op" => "remove_table",
    "sheet" => $j2x_sheet,
    "name" => name.to_s
  }))
end

def self.tables
  JSON.parse(__j2x_apply(JSON.generate({
    "op" => "tables",
    "sheet" => $j2x_sheet
  })))
end

def self.add_conditional_format(range, rules)
  rules = [rules] unless rules.is_a?(Array)
  __j2x_apply(JSON.generate({
    "op" => "add_conditional_format",
    "sheet" => $j2x_sheet,
    "range" => range.to_s,
    "rules" => rules
  }))
end

def self.remove_conditional_formats(range = nil)
  __j2x_apply(JSON.generate({
    "op" => "remove_conditional_formats",
    "sheet" => $j2x_sheet,
    "range" => range && range.to_s
  }))
end

def self.conditional_formats
  JSON.parse(__j2x_apply(JSON.generate({
    "op" => "conditional_formats",
    "sheet" => $j2x_sheet
  })))
end

def self.add_chart(chart_type, anchor:, cat: nil, val: nil, series: nil,
                   title: nil, name: nil, width: nil, height: nil, id: nil)
  __j2x_apply(JSON.generate({
    "op" => "add_chart",
    "sheet" => $j2x_sheet,
    "type" => chart_type.to_s,
    "anchor" => anchor.to_s,
    "cat" => cat && cat.to_s,
    "val" => val && val.to_s,
    "series" => series,
    "title" => title && title.to_s,
    "name" => name && name.to_s,
    "width" => width,
    "height" => height,
    "id" => id && id.to_s
  }))
end

def self.remove_chart(id)
  __j2x_apply(JSON.generate({
    "op" => "remove_chart",
    "sheet" => $j2x_sheet,
    "id" => id.to_s
  }))
end

def self.charts
  JSON.parse(__j2x_apply(JSON.generate({
    "op" => "charts",
    "sheet" => $j2x_sheet
  })))
end

def self.formula(ref, expr, **opts)
  __j2x_apply(JSON.generate({
    "op" => "formula",
    "sheet" => $j2x_sheet,
    "ref" => ref.to_s,
    "expr" => expr.to_s,
    "opts" => opts
  }))
end

def self.style(range, **opts)
  __j2x_apply(JSON.generate({
    "op" => "style",
    "sheet" => $j2x_sheet,
    "range" => range.to_s,
    "opts" => opts
  }))
end

def self.border(range, style: "thin", color: "000000")
  self.style(range, border: style, border_color: color)
end

def self.merge(range)
  __j2x_apply(JSON.generate({
    "op" => "merge",
    "sheet" => $j2x_sheet,
    "range" => range.to_s
  }))
end

def self.col_width(col, width)
  __j2x_apply(JSON.generate({
    "op" => "col_width",
    "sheet" => $j2x_sheet,
    "col" => col.to_s,
    "width" => width
  }))
end

def self.row_height(row, height)
  __j2x_apply(JSON.generate({
    "op" => "row_height",
    "sheet" => $j2x_sheet,
    "row" => row,
    "height" => height
  }))
end

def self.freeze_panes(row: 0, col: 0)
  __j2x_apply(JSON.generate({
    "op" => "freeze",
    "sheet" => $j2x_sheet,
    "row" => row,
    "col" => col
  }))
end

def self.value(ref)
  __j2x_apply(JSON.generate({
    "op" => "get",
    "sheet" => $j2x_sheet,
    "ref" => ref.to_s
  }))
end

def self.to_xlsx(path = nil, compute: false, autofit: false)
  __j2x_apply(JSON.generate({
    "op" => "output",
    "format" => "xlsx",
    "path" => path && path.to_s,
    "opts" => {
      "compute" => compute,
      "autofit" => autofit
    }
  }))
end

def self.to_json(path = nil, date_mode: :serial, book: true, compute: false,
                 image_mode: :base64, overwrite_images: false)
  __j2x_apply(JSON.generate({
    "op" => "output",
    "format" => "json",
    "path" => path && path.to_s,
    "opts" => {
      "date_mode" => date_mode,
      "book" => book,
      "compute" => compute,
      "image_mode" => image_mode,
      "overwrite_images" => overwrite_images
    }
  }))
end

def self.to_md(path = nil, mode: :f, first_row_header: false, compact: false,
               range: nil, compute: false)
  __j2x_apply(JSON.generate({
    "op" => "output",
    "format" => "md",
    "path" => path && path.to_s,
    "opts" => {
      "mode" => mode,
      "first_row_header" => first_row_header,
      "compact" => compact,
      "range" => range && range.to_s,
      "compute" => compute
    }
  }))
end

def self.to_html(path = nil, mode: :v, grid: false, range: nil, compute: false)
  __j2x_apply(JSON.generate({
    "op" => "output",
    "format" => "html",
    "path" => path && path.to_s,
    "opts" => {
      "mode" => mode,
      "grid" => grid,
      "range" => range && range.to_s,
      "compute" => compute
    }
  }))
end

def self.to_csv(path = nil, sheet: nil, sheet_index: 0, range: nil, compute: false)
  __j2x_apply(JSON.generate({
    "op" => "output",
    "format" => "csv",
    "path" => path && path.to_s,
    "opts" => {
      "sheet" => sheet && sheet.to_s,
      "sheet_index" => sheet_index,
      "range" => range && range.to_s,
      "compute" => compute
    }
  }))
end

# Return the current sheet as parsed JSON.
def self.current_json(book: true, date_mode: :serial, compute: false)
  JSON.parse(__j2x_apply(JSON.generate({
    "op" => "render",
    "format" => "json",
    "workbook" => false,
    "opts" => {
      "book" => book,
      "date_mode" => date_mode,
      "compute" => compute
    }
  })))
end

# Return the whole workbook as parsed JSON, matching to_json + read_json.
def self.workbook_json(book: true, date_mode: :serial, compute: false)
  JSON.parse(__j2x_apply(JSON.generate({
    "op" => "render",
    "format" => "json",
    "workbook" => true,
    "opts" => {
      "book" => book,
      "date_mode" => date_mode,
      "compute" => compute
    }
  })))
end

# Return the current sheet as CSV rows. All fields are strings.
def self.current_csv(headers: false, range: nil, compute: false)
  rows = __j2x_apply(JSON.generate({
    "op" => "render",
    "format" => "csv",
    "workbook" => false,
    "opts" => {
      "range" => range && range.to_s,
      "compute" => compute
    }
  }))
  return rows unless headers
  __j2x_rows_to_hashes(rows)
end

def self.current_md(mode: :f, first_row_header: false, compact: false,
                    range: nil, compute: false)
  __j2x_apply(JSON.generate({
    "op" => "render",
    "format" => "md",
    "workbook" => false,
    "opts" => {
      "mode" => mode,
      "first_row_header" => first_row_header,
      "compact" => compact,
      "range" => range && range.to_s,
      "compute" => compute
    }
  }))
end

def self.current_html(mode: :v, grid: false, range: nil, compute: false)
  __j2x_apply(JSON.generate({
    "op" => "render",
    "format" => "html",
    "workbook" => false,
    "opts" => {
      "mode" => mode,
      "grid" => grid,
      "range" => range && range.to_s,
      "compute" => compute
    }
  }))
end
