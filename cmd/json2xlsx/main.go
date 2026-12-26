package main

import (
	"bytes"
	"context"
	"encoding/json"
	"flag"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"runtime/debug"
	"strconv"
	"strings"
	"text/tabwriter"

	assets "github.com/onohiroki/json2xlsx"
	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/onohiroki/json2xlsx/internal/macro"
	"github.com/onohiroki/json2xlsx/internal/mcpserver"
)

// inputBaseDir returns the directory component of an input file path.
// It is used to resolve relative image paths when converting JSON → XLSX.
// If the caller passes an empty string (e.g., stdin), the returned
// value is also an empty string so that callers can treat it as “no base”.
func inputBaseDir(input string) string {
	if input == "" {
		return ""
	}
	return filepath.Dir(input)
}

var version = "dev"

func getVersion() string {
	if version != "dev" {
		return version
	}
	info, ok := debug.ReadBuildInfo()
	if !ok {
		return "dev"
	}
	if info.Main.Version != "" && info.Main.Version != "(devel)" {
		return info.Main.Version
	}
	return "dev"
}

// Note: Japanese text in this file uses "，" and "．" as punctuation
// (not "、" and "。"). Keep this consistent when editing help messages.

func usage() {
	if isJapanese() {
		usageJa()
	} else {
		usageEn()
	}
}

func isJapanese() bool {
	lang := os.Getenv("LANG")
	return lang == "ja" || strings.HasPrefix(lang, "ja_") || strings.HasPrefix(lang, "ja.") || strings.HasPrefix(lang, "ja-")
}

func usageJa() {
	fmt.Fprintln(os.Stderr, `json2xlsx - XLSX <-> JSON 相互変換 CLI

Usage:
  json2xlsx to-json [-i input.xlsx] [-o output.json] [--date-display|--date-rfc3339|--date-serial] [--image-mode base64|file]
  json2xlsx to-xlsx [-i input.json] [-o output.xlsx] [--data-json|--table-json] [--compute] [--autofit]
  json2xlsx to-md   [-i input.(json|xlsx)] [-o output.md] [--mode f|v|both] [--first-row-header] [--compact] [--range A1:F20] [--data-json|--table-json] [--compute]
  json2xlsx to-html [-i input.(json|xlsx)] [-o output.html] [--mode f|v|both] [--grid] [--range A1:F20] [--data-json|--table-json] [--compute]
  json2xlsx to-csv  [-i input.(json|xlsx)] [-o output.csv] [--sheet name] [--sheet-index n] [--range A1:F20] [--data-json|--table-json] [--compute]
  json2xlsx info    [-i input.(json|xlsx)] [--sheet name] [--data-json|--table-json] [--json]
  json2xlsx eval    [-i input.(json|xlsx)] [--sheet name] [--cell A1] [--json] '<formula>'
  json2xlsx functions [--search X] [--category C] [--json]
  json2xlsx macro  <macro.rb|macro.mrb> [--allow-dir DIR]... [--max-time DURATION] [--max-instructions N]
  json2xlsx mcp      [--allow-dir DIR]... [--create-allow-dir] [--max-input-bytes N] [--max-output-bytes N]
  json2xlsx schema   [sheetjs|workbook|table]
  json2xlsx         [-i input.json] [-o output.xlsx] [--autofit]

オプション:
  -i                   入力ファイル (省略時 stdin)．JSON (SheetJS 形式 / データ JSON) または XLSX
  -o                   出力ファイル (省略時 stdout)
  --data-json          入力をデータ JSON (二次元配列 / オブジェクト配列 / Map-of-Arrays) として扱う
  --table-json         入力を高レベルな table JSON (tables / header / rows) として扱う
  --compute            数式 (t=f) を評価し v を補完する
  --autofit            列幅を内容に合わせて自動調整し，改行セルに折り返しを設定する
  --max-time           macro の最大実行時間 (既定 3s，例 30s / 2m，正の値のみ)
  --max-instructions   macro の最大命令数 (既定 5000000，正の値のみ)
  --sheet              to-csv / info / eval で対象にするシート名
  --sheet-index        to-csv で入力 XLSX または JSON から抽出するシート番号 (1から開始)
  --range              to-md / to-html / to-csv で出力する矩形範囲 (例 A1:F20，単一セル A1)．範囲外はエラー
  --cell               eval で数式の評価原点にするセル (既定 A1)
  --json               info / eval / functions で JSON を出力する
  --search             functions で関数名を部分一致 (大文字小文字無視) で絞り込む
  --category           functions でカテゴリを完全一致で絞り込む
  --date-serial        to-json で日時セルを Excel シリアル値で出力する (既定)
  --date-display       to-json で日時セルを表示文字列で出力する (非推奨，--date-rfc3339 を推奨)
  --date-rfc3339       to-json で日時セルを RFC3339 (UTC) に再解釈して出力する
  --image-mode         to-json の画像出力モード: base64 (JSON に埋め込み) または file (外部ファイル)
  --overwrite-images   to-json の --image-mode file で既存画像を上書きする (既定はエラー)
  --mode               セル表示モード (f=数式優先, v=値優先, both=併記)．to-md デフォルト f, to-html デフォルト v
  --first-row-header   to-md で最初の行をテーブルヘッダとして扱う (A/B/C 列名 + 行番号を抑制)
  --compact / -c       to-md で列のパディングを抑制しコンパクトに表示する
  --grid               to-html で枠線未指定セルにグレーの細枠線を表示する
  --allow-dir          mcp / macro で読み書きを許可するディレクトリ (複数指定可，既定はカレントディレクトリ)
  --create-allow-dir   mcp の起動時に存在しない --allow-dir を作成する
  --max-input-bytes    mcp の入力サイズ上限 (既定 33554432)
  --max-output-bytes   mcp の出力サイズ上限 (既定 134217728)

ロングオプションは --name 形式，短いオプションは -i / -o 形式で指定します
(-name / --i のような表記も受け付けますが，ドキュメントでは上記表記に統一しています)．
to-md / to-html / to-xlsx は入力の magic byte (PK\x03\x04) で XLSX か JSON を自動判定する．
JSON の場合は SheetJS Cell Object 形式を基本とするが，--data-json を指定すると二次元配列・オブジェクト配列・Map-of-Arrays の 3 形式を受け付ける．
--table-json を指定すると，tables / header / rows を使う高レベルな表形式を受け付ける．
to-csv は JSON (SheetJS / 二次元配列 / csvtk / xlsx-cli) または XLSX を CSV に戻す．
info は XLSX と JSON (SheetJS / データ JSON / table JSON) を受け付け，JSON の形式は未指定時に自動判定する (-i 省略時 stdin)．
eval は XLSX と Workbook JSON を受け付ける (-i 省略時 stdin)．
eval は組込みの数式エンジンで評価するため Excel 完全互換ではない (配列数式・3D 参照・外部ブック参照などは未対応)．
macro は mruby で書かれたマクロ (.rb) またはバイトコード (.mrb) を実行する．
マクロは空のブックから開始し，load で入力，to_xlsx / to_json / to_md / to_html / to_csv で出力する．
マクロの puts は stderr，変換結果はパス省略時に stdout へ出力される．実行時間と命令数には上限がある．
macro の --allow-dir は指定時にカレントディレクトリを含まない．cwd も許可するには --allow-dir . を追加する．
--range は A1:F20 または単一セル A1 のみを受け付ける．範囲外はエラーになる．
schema は入力 JSON の JSON Schema を stdout に出力する．引数省略時は利用可能なスキーマ名を一覧表示する．
サブコマンドを省略した場合は to-xlsx として動作する．`)
}

func usageEn() {
	fmt.Fprintln(os.Stderr, `json2xlsx - XLSX <-> JSON CLI conversion tool

Usage:
  json2xlsx to-json [-i input.xlsx] [-o output.json] [--date-display|--date-rfc3339|--date-serial] [--image-mode base64|file]
  json2xlsx to-xlsx [-i input.json] [-o output.xlsx] [--data-json|--table-json] [--compute] [--autofit]
  json2xlsx to-md   [-i input.(json|xlsx)] [-o output.md] [--mode f|v|both] [--first-row-header] [--compact] [--range A1:F20] [--data-json|--table-json] [--compute]
  json2xlsx to-html [-i input.(json|xlsx)] [-o output.html] [--mode f|v|both] [--grid] [--range A1:F20] [--data-json|--table-json] [--compute]
  json2xlsx to-csv  [-i input.(json|xlsx)] [-o output.csv] [--sheet name] [--sheet-index n] [--range A1:F20] [--data-json|--table-json] [--compute]
  json2xlsx info    [-i input.(json|xlsx)] [--sheet name] [--data-json|--table-json] [--json]
  json2xlsx eval    [-i input.(json|xlsx)] [--sheet name] [--cell A1] [--json] '<formula>'
  json2xlsx functions [--search X] [--category C] [--json]
  json2xlsx macro  <macro.rb|macro.mrb> [--allow-dir DIR]... [--max-time DURATION] [--max-instructions N]
  json2xlsx mcp      [--allow-dir DIR]... [--create-allow-dir] [--max-input-bytes N] [--max-output-bytes N]
  json2xlsx schema   [sheetjs|workbook|table]
  json2xlsx         [-i input.json] [-o output.xlsx] [--autofit]

Options:
  -i                   Input file (default: stdin). JSON (SheetJS / data JSON) or XLSX
  -o                   Output file (default: stdout)
  --data-json          Treat input as data JSON (2D array / array of objects / map-of-arrays)
  --table-json         Treat input as high-level table JSON (tables / header / rows)
  --compute            Evaluate formulas (t=f) and fill cached values
  --autofit            Auto-adjust column widths and enable wrap text for cells with newlines
  --max-time           Maximum macro wall-clock time (default 3s, e.g. 30s / 2m; must be positive)
  --max-instructions   Maximum macro VM instructions (default 5000000; must be positive)
  --sheet              Sheet name for to-csv / info / eval
  --sheet-index        Sheet index for to-csv (1-based)
  --range              Rectangular range for to-md / to-html / to-csv (e.g. A1:F20 or single cell A1)
  --cell               eval origin cell for the evaluation context (default A1)
  --json               Output JSON for info / eval / functions
  --search             functions: filter by name substring (case-insensitive)
  --category           functions: filter by exact category
  --date-serial        Emit date cells as Excel serial values (default)
  --date-display       Emit date cells as display strings
  --date-rfc3339       Reinterpret date/time serial as RFC3339 (UTC)
  --image-mode         Image output mode: base64 (embed in JSON) or file (write to disk)
  --overwrite-images   Overwrite existing image files with --image-mode file (default: error)
  --mode               Cell display mode (f=formula, v=value, both=both). Default to-md=f, to-html=v
  --first-row-header   Treat first row as table header (suppress A/B/C and row numbers)
  --compact / -c       Suppress column alignment padding for compact tables (to-md only)
  --grid               Show light gray gridlines for empty cells in to-html
  --allow-dir          Directory the mcp server or macro may read and write (repeatable, default: cwd)
  --create-allow-dir   Create missing --allow-dir directories at startup
  --max-input-bytes    mcp input size limit (default: 33554432)
  --max-output-bytes   mcp output size limit (default: 134217728)

Long options use --name, short options use -i / -o.
schema prints the JSON Schema for an input format to stdout. With no argument it lists available schema names.
When subcommand is omitted, defaults to to-xlsx.
to-md / to-html / to-xlsx auto-detects XLSX vs JSON using magic bytes (PK\x03\x04).
Without --data-json, JSON input must be SheetJS Cell Object format.
With --data-json, accepts 2D array / array of objects / map-of-arrays.
With --table-json, accepts the high-level tables / header / rows format.
to-csv converts JSON or XLSX back to CSV.
info accepts XLSX and JSON (SheetJS / data / table) and auto-detects the JSON format when no flag is given (stdin when -i is omitted).
eval accepts both XLSX and Workbook JSON (stdin when -i is omitted).
eval uses the built-in formula engine, so it is not fully Excel-compatible
(array formulas, 3D references, external workbook references, etc. are unsupported).
macro runs an mruby macro (.rb) or bytecode (.mrb).
A macro starts from an empty workbook, uses load for input, and
to_xlsx / to_json / to_md / to_html / to_csv for output.
Macro puts output goes to stderr; conversion output goes to stdout when no path is given.
Macro execution is subject to instruction-count and wall-clock limits.
When macro --allow-dir is specified, the current directory is not implicitly allowed;
add --allow-dir . to allow it.
--range accepts A1:F20 or a single cell A1 only; out-of-range is an error.`)
}

func main() {
	args := os.Args[1:]
	sub := "to-xlsx"
	if len(args) > 0 {
		switch args[0] {
		case "to-json", "to-xlsx", "to-md", "to-html", "to-csv", "info", "eval", "functions", "macro", "mcp", "schema":
			sub = args[0]
			args = args[1:]
		case "-h", "--help", "help":
			fmt.Fprintln(os.Stderr, "json2xlsx", getVersion())
			usage()
			return
		case "-version", "--version", "version":
			fmt.Fprintln(os.Stderr, "json2xlsx", getVersion())
			return
		}
	}

	switch sub {
	case "to-json":
		runToJSON(args)
	case "to-xlsx":
		runToXLSX(args)
	case "to-md":
		runToMD(args)
	case "to-html":
		runToHTML(args)
	case "to-csv":
		runToCSV(args)
	case "info":
		runInfo(args)
	case "eval":
		runEval(args)
	case "functions":
		runFunctions(args)
	case "macro":
		runMacro(args)
	case "mcp":
		runMCP(args)
	case "schema":
		runSchema(args)
	default:
		usage()
		os.Exit(2)
	}
}

func runToJSON(args []string) {
	fs := flag.NewFlagSet("to-json", flag.ExitOnError)
	fs.Usage = usage
	var input, output string
	var dateDisplay, dateRFC3339, dateSerial bool
	var imageMode string
	var overwriteImages bool
	fs.StringVar(&input, "i", "", "input XLSX file (default: stdin)")
	fs.StringVar(&output, "o", "", "output JSON file (default: stdout)")
	fs.BoolVar(&dateDisplay, "date-display", false, "emit date cells as display strings")
	fs.BoolVar(&dateRFC3339, "date-rfc3339", false, "reinterpret date/time serial values as RFC3339 (UTC)")
	fs.BoolVar(&dateSerial, "date-serial", false, "emit date cells as Excel serial values")
	fs.StringVar(&imageMode, "image-mode", "base64", "image output mode: base64 (embed in JSON) or file (write to disk)")
	fs.BoolVar(&overwriteImages, "overwrite-images", false, "overwrite existing image files with --image-mode file")
	_ = fs.Parse(args)

	dateMode, err := json2xlsx.ResolveDateMode(dateDisplay, dateRFC3339, dateSerial)
	if err != nil {
		fmt.Fprintf(os.Stderr, "to-json: %v\n", err)
		os.Exit(2)
	}

	imageModeVal := json2xlsx.ImageMode(imageMode)
	if imageModeVal != json2xlsx.ImageModeBase64 && imageModeVal != json2xlsx.ImageModeFile {
		fmt.Fprintf(os.Stderr, "to-json: --image-mode must be 'base64' or 'file'\n")
		os.Exit(2)
	}

	r, closeR, err := openInput(input)
	if err != nil {
		fmt.Fprintf(os.Stderr, "open input: %v\n", err)
		os.Exit(1)
	}
	defer closeR()

	opts := json2xlsx.ToJSONOptions{
		DateMode:        dateMode,
		WrapWithBook:    true,
		ImageMode:       imageModeVal,
		BaseDir:         outputBaseDir(output),
		OverwriteImages: overwriteImages,
	}

	if output == "" {
		var buf bytes.Buffer
		stager, err := json2xlsx.ToJSONWithOptionsStaged(r, &buf, opts)
		if err != nil {
			fmt.Fprintf(os.Stderr, "to-json: %v\n", err)
			os.Exit(1)
		}
		if stager != nil {
			defer stager.Cleanup()
			if err := stager.Commit(); err != nil {
				fmt.Fprintf(os.Stderr, "to-json: %v\n", err)
				os.Exit(1)
			}
		}
		if _, err := os.Stdout.Write(buf.Bytes()); err != nil {
			if stager != nil {
				_ = stager.Rollback()
			}
			fmt.Fprintf(os.Stderr, "to-json: write stdout: %v\n", err)
			os.Exit(1)
		}
		if stager != nil {
			if err := stager.Finalize(); err != nil {
				fmt.Fprintf(os.Stderr, "to-json: %v\n", err)
				os.Exit(1)
			}
		}
		return
	}

	tmp, err := os.CreateTemp(filepath.Dir(output), ".json2xlsx-json-*")
	if err != nil {
		fmt.Fprintf(os.Stderr, "create output: %v\n", err)
		os.Exit(1)
	}
	tmpName := tmp.Name()
	cleanupTmp := func() {
		_ = tmp.Close()
		_ = os.Remove(tmpName)
	}

	stager, err := json2xlsx.ToJSONWithOptionsStaged(r, tmp, opts)
	if err != nil {
		cleanupTmp()
		fmt.Fprintf(os.Stderr, "to-json: %v\n", err)
		os.Exit(1)
	}
	if err := tmp.Chmod(0o644); err != nil {
		cleanupTmp()
		fmt.Fprintf(os.Stderr, "to-json: chmod temporary output: %v\n", err)
		os.Exit(1)
	}
	if err := tmp.Close(); err != nil {
		_ = os.Remove(tmpName)
		fmt.Fprintf(os.Stderr, "to-json: close temporary output: %v\n", err)
		os.Exit(1)
	}

	if stager != nil {
		defer stager.Cleanup()
		if err := stager.Commit(); err != nil {
			_ = os.Remove(tmpName)
			fmt.Fprintf(os.Stderr, "to-json: %v\n", err)
			os.Exit(1)
		}
	}
	renameErr := os.Rename(tmpName, output)
	if renameErr != nil {
		// Windows では既存ファイルがあると rename が失敗するため，削除して再試行する．
		if _, statErr := os.Stat(output); statErr == nil {
			if rmErr := os.Remove(output); rmErr == nil {
				renameErr = os.Rename(tmpName, output)
			}
		}
	}
	if renameErr != nil {
		if stager != nil {
			_ = stager.Rollback()
		}
		_ = os.Remove(tmpName)
		fmt.Fprintf(os.Stderr, "to-json: write output: %v\n", renameErr)
		os.Exit(1)
	}
	if stager != nil {
		if err := stager.Finalize(); err != nil {
			fmt.Fprintf(os.Stderr, "to-json: %v\n", err)
			os.Exit(1)
		}
	}
}

func outputBaseDir(output string) string {
	if output == "" {
		cwd, _ := os.Getwd()
		return cwd
	}
	return filepath.Dir(output)
}

func runToXLSX(args []string) {
	fs := flag.NewFlagSet("to-xlsx", flag.ExitOnError)
	fs.Usage = usage
	var input, output string
	var dataJSON, tableJSON, compute, autoFit bool
	fs.StringVar(&input, "i", "", "input JSON file (default: stdin)")
	fs.StringVar(&output, "o", "", "output XLSX file (default: stdout)")
	fs.BoolVar(&dataJSON, "data-json", false, "accept 2D array, array of objects, or map-of-arrays JSON")
	fs.BoolVar(&tableJSON, "table-json", false, "accept high-level table JSON (tables/header/rows)")
	fs.BoolVar(&compute, "compute", false, "evaluate simple formulas and fill cached values")
	fs.BoolVar(&autoFit, "autofit", false, "auto-adjust column widths and apply wrap text")
	_ = fs.Parse(args)

	r, closeR, err := openInput(input)
	if err != nil {
		fmt.Fprintf(os.Stderr, "open input: %v\n", err)
		os.Exit(1)
	}
	defer closeR()

	w, closeW, err := openOutput(output)
	if err != nil {
		fmt.Fprintf(os.Stderr, "create output: %v\n", err)
		os.Exit(1)
	}
	defer closeW()

	baseDir := inputBaseDir(input)
	if err := json2xlsx.Convert(r, w, json2xlsx.ConvertOptions{DataJSON: dataJSON, TableJSON: tableJSON, EvalFormulas: compute, AutoFit: autoFit, BaseDir: baseDir}); err != nil {
		fmt.Fprintf(os.Stderr, "to-xlsx: %v\n", err)
		os.Exit(1)
	}
}

func runToMD(args []string) {
	fs := flag.NewFlagSet("to-md", flag.ExitOnError)
	fs.Usage = usage
	var input, output, mode, rangeStr string
	var firstRowHeader, dataJSON, tableJSON, compute, compact bool
	fs.StringVar(&input, "i", "", "input file: JSON Workbook or XLSX (default: stdin)")
	fs.StringVar(&output, "o", "", "output Markdown file (default: stdout)")
	fs.StringVar(&mode, "mode", "f", "cell display mode: f|v|both")
	fs.StringVar(&rangeStr, "range", "", "output only the given range (e.g. A1:F20)")
	fs.BoolVar(&firstRowHeader, "first-row-header", false, "use first row as table header (suppress A/B/C column headers and row numbers)")
	fs.BoolVar(&dataJSON, "data-json", false, "accept 2D array, array of objects, or map-of-arrays JSON")
	fs.BoolVar(&tableJSON, "table-json", false, "accept high-level table JSON (tables/header/rows)")
	fs.BoolVar(&compute, "compute", false, "evaluate formulas (t=f) and fill cached values")
	fs.BoolVar(&compact, "compact", false, "compact output, suppress column alignment padding")
	fs.BoolVar(&compact, "c", false, "compact output (alias for --compact)")
	_ = fs.Parse(args)

	if err := json2xlsx.ValidateMode(json2xlsx.MarkdownMode(mode)); err != nil {
		fmt.Fprintf(os.Stderr, "to-md: %v\n", err)
		os.Exit(2)
	}

	r, closeR, err := openInput(input)
	if err != nil {
		fmt.Fprintf(os.Stderr, "open input: %v\n", err)
		os.Exit(1)
	}
	defer closeR()

	w, closeW, err := openOutput(output)
	if err != nil {
		fmt.Fprintf(os.Stderr, "create output: %v\n", err)
		os.Exit(1)
	}
	defer closeW()

	explicitMode := false
	fs.Visit(func(f *flag.Flag) {
		if f.Name == "mode" {
			explicitMode = true
		}
	})

	opts := json2xlsx.MarkdownOptions{
		Mode:           json2xlsx.MarkdownMode(mode),
		FirstRowHeader: firstRowHeader,
		RowIndex:       !firstRowHeader,
		ExplicitMode:   explicitMode,
		DataJSON:       dataJSON,
		TableJSON:      tableJSON,
		EvalFormulas:   compute,
		Compact:        compact,
		Range:          rangeStr,
	}
	if err := json2xlsx.ToMarkdown(r, w, opts); err != nil {
		fmt.Fprintf(os.Stderr, "to-md: %v\n", err)
		os.Exit(1)
	}
}

func runToHTML(args []string) {
	fs := flag.NewFlagSet("to-html", flag.ExitOnError)
	fs.Usage = usage
	var input, output, mode, rangeStr string
	var grid, dataJSON, tableJSON, compute bool
	fs.StringVar(&input, "i", "", "input file: JSON Workbook or XLSX (default: stdin)")
	fs.StringVar(&output, "o", "", "output HTML file (default: stdout)")
	fs.StringVar(&mode, "mode", "v", "cell display mode: f|v|both (default: v)")
	fs.StringVar(&rangeStr, "range", "", "output only the given range (e.g. A1:F20)")
	fs.BoolVar(&grid, "grid", false, "collapse cellspacing and show thin gray borders on all cells")
	fs.BoolVar(&dataJSON, "data-json", false, "accept 2D array, array of objects, or map-of-arrays JSON")
	fs.BoolVar(&tableJSON, "table-json", false, "accept high-level table JSON (tables/header/rows)")
	fs.BoolVar(&compute, "compute", false, "evaluate formulas (t=f) and fill cached values")
	_ = fs.Parse(args)

	if err := json2xlsx.ValidateMode(json2xlsx.MarkdownMode(mode)); err != nil {
		fmt.Fprintf(os.Stderr, "to-html: %v\n", err)
		os.Exit(2)
	}

	r, closeR, err := openInput(input)
	if err != nil {
		fmt.Fprintf(os.Stderr, "open input: %v\n", err)
		os.Exit(1)
	}
	defer closeR()

	w, closeW, err := openOutput(output)
	if err != nil {
		fmt.Fprintf(os.Stderr, "create output: %v\n", err)
		os.Exit(1)
	}
	defer closeW()

	explicitMode := false
	fs.Visit(func(f *flag.Flag) {
		if f.Name == "mode" {
			explicitMode = true
		}
	})

	opts := json2xlsx.HTMLOptions{
		Mode:         json2xlsx.MarkdownMode(mode),
		GridLines:    grid,
		ExplicitMode: explicitMode,
		DataJSON:     dataJSON,
		TableJSON:    tableJSON,
		EvalFormulas: compute,
		Range:        rangeStr,
	}
	if err := json2xlsx.ToHTML(r, w, opts); err != nil {
		fmt.Fprintf(os.Stderr, "to-html: %v\n", err)
		os.Exit(1)
	}
}

func runToCSV(args []string) {
	fs := flag.NewFlagSet("to-csv", flag.ExitOnError)
	fs.Usage = usage
	var input, output, sheet, rangeStr string
	var sheetIndex int
	var dataJSON, tableJSON, compute bool
	fs.StringVar(&input, "i", "", "input CSV JSON or XLSX file (default: stdin)")
	fs.StringVar(&output, "o", "", "output CSV file (default: stdout)")
	fs.StringVar(&sheet, "sheet", "", "sheet name for XLSX or Workbook JSON")
	fs.IntVar(&sheetIndex, "sheet-index", 0, "sheet index (1-based) for XLSX or Workbook JSON")
	fs.StringVar(&rangeStr, "range", "", "output only the given range (e.g. A1:F20)")
	fs.BoolVar(&dataJSON, "data-json", false, "accept 2D array, array of objects, or map-of-arrays JSON")
	fs.BoolVar(&tableJSON, "table-json", false, "accept high-level table JSON (tables/header/rows)")
	fs.BoolVar(&compute, "compute", false, "evaluate formulas (t=f) and fill cached values")
	_ = fs.Parse(args)

	r, closeR, err := openInput(input)
	if err != nil {
		fmt.Fprintf(os.Stderr, "open input: %v\n", err)
		os.Exit(1)
	}
	defer closeR()

	w, closeW, err := openOutput(output)
	if err != nil {
		fmt.Fprintf(os.Stderr, "create output: %v\n", err)
		os.Exit(1)
	}
	defer closeW()

	if err := json2xlsx.ToCSVWithFormat(r, w, sheet, sheetIndex, dataJSON, tableJSON, compute, rangeStr); err != nil {
		fmt.Fprintf(os.Stderr, "to-csv: %v\n", err)
		os.Exit(1)
	}
}

type stringList []string

func (s *stringList) String() string { return strings.Join(*s, ",") }

func (s *stringList) Set(v string) error {
	*s = append(*s, v)
	return nil
}

func runMacro(args []string) {
	// -i / -o were removed in favor of load/to_* in the macro. List them as
	// value-taking flags so flag.Parse can report them as unknown flags instead
	// of treating their values as extra positional arguments.
	macroPath, rest, err := extractPositionalArg(args, map[string]bool{
		"i":                true,
		"o":                true,
		"max-time":         true,
		"max-instructions": true,
		"allow-dir":        true,
	})
	if err != nil {
		fmt.Fprintf(os.Stderr, "macro: %v\n", err)
		os.Exit(2)
	}

	fs := flag.NewFlagSet("macro", flag.ExitOnError)
	fs.Usage = usage
	var allowDirs stringList
	maxTime := macro.DefaultMaxTime
	maxInstructions := macro.DefaultMaxInstructions
	fs.Var(&allowDirs, "allow-dir", "directory the macro may read and write (repeatable, default: cwd)")
	fs.DurationVar(&maxTime, "max-time", macro.DefaultMaxTime, "maximum macro wall-clock time")
	fs.Uint64Var(&maxInstructions, "max-instructions", macro.DefaultMaxInstructions, "maximum macro VM instructions")
	_ = fs.Parse(rest)

	if macroPath == "" {
		fmt.Fprintln(os.Stderr, "macro: macro file is required")
		usage()
		os.Exit(2)
	}
	if maxTime <= 0 {
		fmt.Fprintln(os.Stderr, "macro: --max-time must be positive")
		os.Exit(2)
	}
	if maxInstructions == 0 {
		fmt.Fprintln(os.Stderr, "macro: --max-instructions must be positive")
		os.Exit(2)
	}

	opts := macro.Options{
		AllowDirs:       allowDirs,
		MaxTime:         maxTime,
		MaxInstructions: maxInstructions,
	}
	if err := macro.RunFile(context.Background(), macroPath, opts); err != nil {
		fmt.Fprintf(os.Stderr, "macro: %v\n", err)
		os.Exit(1)
	}
}

func runMCP(args []string) {
	fs := flag.NewFlagSet("mcp", flag.ExitOnError)
	fs.Usage = usage
	var allowDirs stringList
	var createAllowDirs bool
	var maxInputBytes, maxOutputBytes int64
	var maxCells, maxSheets, maxPreviewBytes int
	fs.Var(&allowDirs, "allow-dir", "directory the server may read and write (repeatable, default: cwd)")
	fs.BoolVar(&createAllowDirs, "create-allow-dir", false, "create missing allow-dir directories at startup")
	fs.Int64Var(&maxInputBytes, "max-input-bytes", mcpserver.DefaultMaxInputBytes, "maximum input size in bytes")
	fs.Int64Var(&maxOutputBytes, "max-output-bytes", mcpserver.DefaultMaxOutputBytes, "maximum output size in bytes")
	fs.IntVar(&maxCells, "max-cells", mcpserver.DefaultMaxCells, "maximum number of cells per workbook")
	fs.IntVar(&maxSheets, "max-sheets", mcpserver.DefaultMaxSheets, "maximum number of sheets per workbook")
	fs.IntVar(&maxPreviewBytes, "max-preview-bytes", mcpserver.DefaultMaxPreviewBytes, "maximum Markdown preview size in bytes")
	_ = fs.Parse(args)

	opts := mcpserver.Options{
		Version:         getVersion(),
		AllowDirs:       allowDirs,
		CreateAllowDirs: createAllowDirs,
		MaxInputBytes:   maxInputBytes,
		MaxOutputBytes:  maxOutputBytes,
		MaxCells:        maxCells,
		MaxSheets:       maxSheets,
		MaxPreviewBytes: maxPreviewBytes,
	}
	if err := mcpserver.Run(context.Background(), opts); err != nil {
		fmt.Fprintf(os.Stderr, "mcp: %v\n", err)
		os.Exit(1)
	}
}

func runFunctions(args []string) {
	fs := flag.NewFlagSet("functions", flag.ExitOnError)
	fs.Usage = usage
	var asJSON bool
	var search, category string
	fs.BoolVar(&asJSON, "json", false, "output as JSON")
	fs.StringVar(&search, "search", "", "filter by name substring (case-insensitive)")
	fs.StringVar(&category, "category", "", "filter by category")
	_ = fs.Parse(args)

	if category != "" {
		valid := false
		for _, c := range json2xlsx.FunctionCategories() {
			if c == category {
				valid = true
				break
			}
		}
		if !valid {
			fmt.Fprintf(os.Stderr, "functions: unknown category %q (valid: %s)\n", category, strings.Join(json2xlsx.FunctionCategories(), ", "))
			os.Exit(2)
		}
	}

	funcs := json2xlsx.FilterFunctions(search, category)

	if asJSON {
		enc := json.NewEncoder(os.Stdout)
		enc.SetIndent("", "  ")
		if err := enc.Encode(funcs); err != nil {
			fmt.Fprintf(os.Stderr, "functions: %v\n", err)
			os.Exit(1)
		}
		return
	}

	w := tabwriter.NewWriter(os.Stdout, 0, 0, 2, ' ', 0)
	for _, fi := range funcs {
		fmt.Fprintf(w, "%s\t%s\n", fi.Name, fi.Category)
	}
	if err := w.Flush(); err != nil {
		fmt.Fprintf(os.Stderr, "functions: %v\n", err)
		os.Exit(1)
	}
}

func runInfo(args []string) {
	fs := flag.NewFlagSet("info", flag.ExitOnError)
	fs.Usage = usage
	var input, sheet string
	var asJSON, dataJSON, tableJSON bool
	fs.StringVar(&input, "i", "", "input XLSX or Workbook JSON file (default: stdin)")
	fs.StringVar(&sheet, "sheet", "", "restrict output to one sheet name")
	fs.BoolVar(&asJSON, "json", false, "output as JSON")
	fs.BoolVar(&dataJSON, "data-json", false, "accept 2D array, array of objects, or map-of-arrays JSON")
	fs.BoolVar(&tableJSON, "table-json", false, "accept high-level table JSON (tables/header/rows)")
	_ = fs.Parse(args)

	if dataJSON && tableJSON {
		fmt.Fprintln(os.Stderr, "info: --data-json and --table-json cannot be used together")
		os.Exit(2)
	}

	r, closeR, err := openInput(input)
	if err != nil {
		fmt.Fprintf(os.Stderr, "open input: %v\n", err)
		os.Exit(1)
	}
	defer closeR()

	wb, charts, err := json2xlsx.ReadBookInfoSourceWithFormat(r, dataJSON, tableJSON)
	if err != nil {
		fmt.Fprintf(os.Stderr, "info: %v\n", err)
		os.Exit(1)
	}

	info := json2xlsx.BuildBookInfoWithCharts(wb, charts)

	if sheet != "" {
		filtered := make([]json2xlsx.SheetInfo, 0, 1)
		found := false
		for _, s := range info.Sheets {
			if s.Name == sheet {
				filtered = append(filtered, s)
				found = true
			}
		}
		if !found {
			fmt.Fprintf(os.Stderr, "info: sheet %q not found\n", sheet)
			os.Exit(1)
		}
		info.Sheets = filtered
		info.Totals = json2xlsx.TotalsForSheets(filtered)
	}

	if asJSON {
		enc := json.NewEncoder(os.Stdout)
		enc.SetIndent("", "  ")
		enc.SetEscapeHTML(false)
		if err := enc.Encode(info); err != nil {
			fmt.Fprintf(os.Stderr, "info: %v\n", err)
			os.Exit(1)
		}
		return
	}

	w := tabwriter.NewWriter(os.Stdout, 0, 0, 2, ' ', 0)
	for _, s := range info.Sheets {
		rng := s.UsedRange
		if rng == "" {
			rng = "-"
		}
		fmt.Fprintf(w, "%s\t%s\trows=%d\tcols=%d\tcells=%d\tformulas=%d\tmerges=%d\ttables=%d\tcondFormats=%d\tcharts=%d\tpictures=%d\tsparklines=%d\n",
			s.Name, rng, s.Rows, s.Cols, s.Cells, s.Formulas, s.Merges, len(s.Tables), s.ConditionalFormats, s.Charts, s.Pictures, s.Sparklines)
	}
	fmt.Fprintf(w, "totals\tsheets=%d\tcells=%d\tformulas=%d\tmerges=%d\ttables=%d\tcharts=%d\tpictures=%d\n",
		info.Totals.Sheets, info.Totals.Cells, info.Totals.Formulas, info.Totals.Merges, info.Totals.Tables, info.Totals.Charts, info.Totals.Pictures)
	if err := w.Flush(); err != nil {
		fmt.Fprintf(os.Stderr, "info: %v\n", err)
		os.Exit(1)
	}
}

func runEval(args []string) {
	formula, rest, err := extractFormulaArg(args)
	if err != nil {
		fmt.Fprintf(os.Stderr, "eval: %v\n", err)
		os.Exit(2)
	}

	fs := flag.NewFlagSet("eval", flag.ExitOnError)
	fs.Usage = usage
	var input, sheet, cell string
	var asJSON bool
	fs.StringVar(&input, "i", "", "input XLSX or Workbook JSON for cell context (default: none)")
	fs.StringVar(&sheet, "sheet", "", "sheet name for cell context")
	fs.StringVar(&cell, "cell", "A1", "origin cell for evaluation context")
	fs.BoolVar(&asJSON, "json", false, "output as JSON")
	_ = fs.Parse(rest)

	if formula == "" {
		fmt.Fprintln(os.Stderr, "eval: formula is required")
		usage()
		os.Exit(2)
	}

	var wb *json2xlsx.Workbook
	switch {
	case input != "":
		r, closeR, err := openInput(input)
		if err != nil {
			fmt.Fprintf(os.Stderr, "open input: %v\n", err)
			os.Exit(1)
		}
		defer closeR()
		wb, _, err = json2xlsx.ReadBookInfoSource(r)
		if err != nil {
			fmt.Fprintf(os.Stderr, "eval: %v\n", err)
			os.Exit(1)
		}
	case stdinIsPiped():
		wb, _, err = json2xlsx.ReadBookInfoSource(os.Stdin)
		if err != nil {
			fmt.Fprintf(os.Stderr, "eval: %v\n", err)
			os.Exit(1)
		}
	}

	res, err := json2xlsx.EvalFormula(formula, wb, json2xlsx.EvalOptions{Sheet: sheet, Cell: cell})
	if err != nil {
		fmt.Fprintf(os.Stderr, "eval: %v\n", err)
		os.Exit(2)
	}

	if asJSON {
		enc := json.NewEncoder(os.Stdout)
		enc.SetEscapeHTML(false)
		enc.SetIndent("", "  ")
		if err := enc.Encode(res); err != nil {
			fmt.Fprintf(os.Stderr, "eval: %v\n", err)
			os.Exit(1)
		}
		return
	}

	if res.Code != "" || res.Error != "" {
		fmt.Fprintln(os.Stdout, res.Code)
		return
	}
	fmt.Fprintln(os.Stdout, formatEvalValue(res.Value))
}

// formatEvalValue は eval の人間向け出力を整形する．
func formatEvalValue(v any) string {
	switch t := v.(type) {
	case string:
		return t
	case float64:
		return strconv.FormatFloat(t, 'f', -1, 64)
	default:
		return fmt.Sprint(v)
	}
}

// extractFormulaArg は eval の位置引数 (数式) を 1 つ抜き出し，
// 残り (フラグ) を返す．数式はフラグの前後どちらにも置ける．
func extractFormulaArg(args []string) (string, []string, error) {
	return extractPositionalArg(args, map[string]bool{"i": true, "sheet": true, "cell": true})
}

// extractPositionalArg は位置引数を 1 つ抜き出し，残り (フラグ) を返す．
// フラグは位置引数の前後どちらにも置ける．valueFlags は値を取る
// ロング/ショートオプション名 (ダッシュなし) を表す．
func extractPositionalArg(args []string, valueFlags map[string]bool) (string, []string, error) {
	var positional string
	rest := []string{}
	for i := 0; i < len(args); i++ {
		a := args[i]
		if strings.HasPrefix(a, "-") {
			rest = append(rest, a)
			name := strings.TrimLeft(a, "-")
			if eq := strings.IndexByte(name, '='); eq >= 0 {
				name = name[:eq]
			} else if valueFlags[name] && i+1 < len(args) {
				i++
				rest = append(rest, args[i])
			}
			continue
		}
		if positional != "" {
			return "", nil, fmt.Errorf("unexpected argument %q", a)
		}
		positional = a
	}
	return positional, rest, nil
}

// stdinIsPiped は標準入力が端末ではなくパイプ/ファイルかを返す．
// eval で -i 省略時に，端末で待ち続けないための判定に使う．
func stdinIsPiped() bool {
	fi, err := os.Stdin.Stat()
	if err != nil {
		return false
	}
	return fi.Mode()&os.ModeCharDevice == 0
}

func openInput(path string) (io.Reader, func(), error) {
	if path == "" {
		return os.Stdin, func() {}, nil
	}
	f, err := os.Open(path)
	if err != nil {
		return nil, nil, err
	}
	return f, func() { f.Close() }, nil
}

func openOutput(path string) (io.Writer, func(), error) {
	if path == "" {
		return os.Stdout, func() {}, nil
	}
	f, err := os.Create(path)
	if err != nil {
		return nil, nil, err
	}
	return f, func() { f.Close() }, nil
}

func runSchema(args []string) {
	if len(args) > 1 {
		fmt.Fprintln(os.Stderr, "Error: schema takes at most one argument")
		fmt.Fprintln(os.Stderr, "Usage: json2xlsx schema [sheetjs|workbook|table]")
		os.Exit(2)
	}

	name := ""
	if len(args) == 1 {
		name = args[0]
	}

	switch name {
	case "", "-h", "--help", "help", "list":
		fmt.Fprintln(os.Stdout, "sheetjs")
		fmt.Fprintln(os.Stdout, "table")
		fmt.Fprintln(os.Stdout)
		fmt.Fprintln(os.Stdout, "Aliases:")
		fmt.Fprintln(os.Stdout, "  workbook -> sheetjs")
		return
	}

	var file string
	switch name {
	case "sheetjs", "workbook":
		file = "schemas/json2xlsx.schema.json"
	case "table":
		file = "schemas/table.schema.json"
	default:
		fmt.Fprintf(os.Stderr, "Error: unknown schema %q (available: sheetjs, table)\n", name)
		os.Exit(2)
	}

	b, err := assets.FS.ReadFile(file)
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	if _, err := os.Stdout.Write(b); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}
