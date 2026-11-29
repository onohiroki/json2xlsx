package macro

import (
	"bytes"
	"encoding/csv"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	"github.com/onohiroki/go-mrbvm/mrbvm"
	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
)

const (
	maxDataReadBytes int64 = 16 << 20
	maxCSVRows             = 100_000
)

func (b *bridge) newWorkbook() {
	b.reset(&json2xlsx.Workbook{})
	b.sourceBaseDir = b.baseDir()
}

func (b *bridge) load(op loadOp) error {
	if strings.TrimSpace(op.Path) == "" {
		return fmt.Errorf("load path is required")
	}
	if op.DataJSON && op.TableJSON {
		return fmt.Errorf("data_json and table_json cannot be used together")
	}

	reader, cleanup, baseDir, err := b.openDataFile(op.Path)
	if err != nil {
		return err
	}
	defer cleanup()

	wb, charts, err := json2xlsx.ReadBookInfoSourceWithFormat(reader, op.DataJSON, op.TableJSON)
	if err != nil {
		return fmt.Errorf("load %s: %w", op.Path, err)
	}
	if err := b.validateWorkbookPaths(wb, baseDir); err != nil {
		return fmt.Errorf("load %s: %w", op.Path, err)
	}
	if len(charts) > 0 {
		if wb.Book == nil {
			wb.Book = &json2xlsx.Book{}
		}
		wb.Book.Charts = append(wb.Book.Charts, charts...)
	}
	b.reset(wb)
	b.sourceBaseDir = baseDir
	return nil
}

func (b *bridge) validateWorkbookPaths(wb *json2xlsx.Workbook, baseDir string) error {
	for _, sheet := range wb.Sheets {
		for _, picture := range sheet.Pictures {
			if picture.Path == "" {
				continue
			}
			if err := b.policy.checkReferencedRead(baseDir, picture.Path); err != nil {
				return fmt.Errorf("picture %s: %w", picture.Cell, err)
			}
		}
		if sheet.Background != nil && sheet.Background.Path != "" {
			if err := b.policy.checkReferencedRead(baseDir, sheet.Background.Path); err != nil {
				return fmt.Errorf("background picture: %w", err)
			}
		}
	}
	return nil
}

// read returns file contents as Ruby data without touching the current workbook.
func (b *bridge) read(op readOp) (mrbvm.Value, error) {
	if strings.TrimSpace(op.Path) == "" {
		return mrbvm.Nil, fmt.Errorf("read path is required")
	}
	format := strings.ToLower(strings.TrimSpace(op.Format))
	switch format {
	case "text", "csv":
	default:
		return mrbvm.Nil, fmt.Errorf("unknown read format %q (expected text or csv)", op.Format)
	}

	reader, cleanup, _, err := b.openDataFile(op.Path)
	if err != nil {
		return mrbvm.Nil, err
	}
	defer cleanup()

	data, err := readAllLimited(reader, maxDataReadBytes)
	if err != nil {
		return mrbvm.Nil, fmt.Errorf("read %s: %w", op.Path, err)
	}
	data = trimUTF8BOM(data)

	if format == "text" {
		return mrbvm.StringValue(string(data)), nil
	}
	value, err := csvValue(data, op.ColSep)
	if err != nil {
		return mrbvm.Nil, fmt.Errorf("read %s: %w", op.Path, err)
	}
	return value, nil
}

// openDataFile opens path for reading ("-" means stdin) and returns the reader,
// a cleanup function, and the base directory for resolving relative paths.
func (b *bridge) openDataFile(path string) (io.Reader, func(), string, error) {
	if path == "-" {
		return b.stdin, func() {}, b.baseDir(), nil
	}
	real, err := b.policy.checkRead(path)
	if err != nil {
		return nil, nil, "", err
	}
	f, err := os.Open(real)
	if err != nil {
		return nil, nil, "", fmt.Errorf("open %s: %w", path, err)
	}
	return f, func() { _ = f.Close() }, filepath.Dir(real), nil
}

func readAllLimited(r io.Reader, max int64) ([]byte, error) {
	data, err := io.ReadAll(io.LimitReader(r, max+1))
	if err != nil {
		return nil, err
	}
	if int64(len(data)) > max {
		return nil, fmt.Errorf("data is too large (max %d bytes)", max)
	}
	return data, nil
}

func trimUTF8BOM(data []byte) []byte {
	return bytes.TrimPrefix(data, []byte{0xEF, 0xBB, 0xBF})
}

func csvValue(data []byte, colSep string) (mrbvm.Value, error) {
	reader := csv.NewReader(bytes.NewReader(data))
	reader.FieldsPerRecord = -1
	if colSep != "" {
		runes := []rune(colSep)
		if len(runes) != 1 || runes[0] == '\r' || runes[0] == '\n' || runes[0] == 0 {
			return mrbvm.Nil, fmt.Errorf("col_sep must be a single non-newline character")
		}
		reader.Comma = runes[0]
	}

	rows := make([]mrbvm.Value, 0, 64)
	for {
		record, err := reader.Read()
		if err == io.EOF {
			break
		}
		if err != nil {
			return mrbvm.Nil, err
		}
		if len(rows) >= maxCSVRows {
			return mrbvm.Nil, fmt.Errorf("CSV has too many rows (max %d)", maxCSVRows)
		}
		fields := make([]mrbvm.Value, len(record))
		for i, field := range record {
			fields[i] = mrbvm.StringValue(field)
		}
		rows = append(rows, mrbvm.ArrayValue(fields))
	}
	return mrbvm.ArrayValue(rows), nil
}

func (b *bridge) output(op outputOp) error {
	switch strings.ToLower(strings.TrimSpace(op.Format)) {
	case "xlsx":
		return b.outputXLSX(op.Path, op.Opts)
	case "json":
		return b.outputJSON(op.Path, op.Opts)
	case "md":
		return b.outputMarkdown(op.Path, op.Opts)
	case "html":
		return b.outputHTML(op.Path, op.Opts)
	case "csv":
		return b.outputCSV(op.Path, op.Opts)
	default:
		return fmt.Errorf("unknown output format %q (expected xlsx, json, md, html, or csv)", op.Format)
	}
}

func (b *bridge) outputXLSX(path string, opts outputOptions) error {
	convertOpts := json2xlsx.ConvertOptions{
		EvalFormulas: opts.Compute,
		AutoFit:      opts.AutoFit,
		BaseDir:      b.sourceBaseDir,
		Warn:         b.warn,
	}
	return b.writeFile(path, func(w io.Writer) error {
		err := json2xlsx.ConvertWorkbook(b.wb, w, convertOpts)
		if err != nil && !json2xlsx.IsWarningOnly(err) {
			return err
		}
		return nil
	})
}

func (b *bridge) outputJSON(path string, opts outputOptions) error {
	toOpts, err := jsonOptions(opts)
	if err != nil {
		return err
	}
	imageMode := toOpts.ImageMode
	data, err := b.workbookXLSX(opts.Compute)
	if err != nil {
		return err
	}

	if path == "" || path == "-" {
		if imageMode == json2xlsx.ImageModeFile {
			if err := b.policy.checkDirAllowed(b.baseDir()); err != nil {
				return fmt.Errorf("image output directory: %w", err)
			}
		}
		toOpts.BaseDir = b.baseDir()
		return json2xlsx.ToJSONWithOptions(bytes.NewReader(data), b.stdout, toOpts)
	}

	target, err := b.policy.checkWrite(path)
	if err != nil {
		return err
	}
	dir := filepath.Dir(target)
	toOpts.BaseDir = dir

	tmp, err := os.CreateTemp(dir, ".json2xlsx-macro-*")
	if err != nil {
		return fmt.Errorf("create output %s: %w", path, err)
	}
	tmpName := tmp.Name()
	removeTemp := func() {
		_ = tmp.Close()
		_ = os.Remove(tmpName)
	}

	stager, err := json2xlsx.ToJSONWithOptionsStaged(bytes.NewReader(data), tmp, toOpts)
	if err != nil {
		removeTemp()
		return err
	}
	if stager != nil {
		defer stager.Cleanup()
	}
	if err := tmp.Chmod(0o644); err != nil {
		removeTemp()
		return fmt.Errorf("chmod output %s: %w", path, err)
	}
	if err := tmp.Close(); err != nil {
		_ = os.Remove(tmpName)
		return fmt.Errorf("close output %s: %w", path, err)
	}
	if stager != nil {
		if err := stager.Commit(); err != nil {
			_ = os.Remove(tmpName)
			return err
		}
	}
	if err := renameFile(tmpName, target); err != nil {
		if stager != nil {
			_ = stager.Rollback()
		}
		_ = os.Remove(tmpName)
		return fmt.Errorf("write output %s: %w", path, err)
	}
	if stager != nil {
		if err := stager.Finalize(); err != nil {
			return err
		}
	}
	return nil
}

func (b *bridge) outputMarkdown(path string, opts outputOptions) error {
	mdOpts, err := markdownOptions(opts, b.warn)
	if err != nil {
		return err
	}
	return b.writeFile(path, func(w io.Writer) error {
		return json2xlsx.ToMarkdownWorkbook(b.wb, w, mdOpts)
	})
}

func (b *bridge) outputHTML(path string, opts outputOptions) error {
	htmlOpts, err := htmlOptions(opts, b.warn)
	if err != nil {
		return err
	}
	return b.writeFile(path, func(w io.Writer) error {
		return json2xlsx.ToHTMLWorkbook(b.wb, w, htmlOpts)
	})
}

func (b *bridge) outputCSV(path string, opts outputOptions) error {
	return b.writeFile(path, func(w io.Writer) error {
		return json2xlsx.ToCSVWorkbook(b.wb, w, opts.Sheet, opts.SheetIndex, opts.Compute, opts.Range)
	})
}

// workbookXLSX serializes the current workbook to an in-memory XLSX so that
// conversions can reuse the same code paths as the CLI commands.
func (b *bridge) workbookXLSX(compute bool) ([]byte, error) {
	return b.workbookXLSXFor(b.wb, compute)
}

func (b *bridge) workbookXLSXFor(wb *json2xlsx.Workbook, compute bool) ([]byte, error) {
	var buf bytes.Buffer
	convertOpts := json2xlsx.ConvertOptions{
		EvalFormulas: compute,
		BaseDir:      b.sourceBaseDir,
		Warn:         b.warn,
	}
	if err := json2xlsx.ConvertWorkbook(wb, &buf, convertOpts); err != nil && !json2xlsx.IsWarningOnly(err) {
		return nil, err
	}
	return buf.Bytes(), nil
}

func (b *bridge) writeFile(path string, fn func(io.Writer) error) error {
	if path == "" || path == "-" {
		return fn(b.stdout)
	}
	target, err := b.policy.checkWrite(path)
	if err != nil {
		return err
	}
	dir := filepath.Dir(target)
	tmp, err := os.CreateTemp(dir, ".json2xlsx-macro-*")
	if err != nil {
		return fmt.Errorf("create output %s: %w", path, err)
	}
	tmpName := tmp.Name()
	removeTemp := func() {
		_ = tmp.Close()
		_ = os.Remove(tmpName)
	}
	if err := fn(tmp); err != nil {
		removeTemp()
		return err
	}
	if err := tmp.Chmod(0o644); err != nil {
		removeTemp()
		return fmt.Errorf("chmod output %s: %w", path, err)
	}
	if err := tmp.Close(); err != nil {
		_ = os.Remove(tmpName)
		return fmt.Errorf("close output %s: %w", path, err)
	}
	if err := renameFile(tmpName, target); err != nil {
		_ = os.Remove(tmpName)
		return fmt.Errorf("write output %s: %w", path, err)
	}
	return nil
}

func renameFile(from, to string) error {
	err := os.Rename(from, to)
	if err == nil {
		return nil
	}
	// Windows does not replace an existing file with os.Rename.
	if _, statErr := os.Stat(to); statErr == nil {
		if rmErr := os.Remove(to); rmErr == nil {
			if retry := os.Rename(from, to); retry == nil {
				return nil
			}
		}
	}
	return err
}

func (b *bridge) warn(msg string) {
	fmt.Fprintln(b.stderr, msg)
}

func jsonOptions(opts outputOptions) (json2xlsx.ToJSONOptions, error) {
	dateMode, err := parseDateMode(opts.DateMode)
	if err != nil {
		return json2xlsx.ToJSONOptions{}, err
	}
	imageMode, err := parseImageMode(opts.ImageMode)
	if err != nil {
		return json2xlsx.ToJSONOptions{}, err
	}
	wrapWithBook := true
	if opts.Book != nil {
		wrapWithBook = *opts.Book
	}
	return json2xlsx.ToJSONOptions{
		DateMode:        dateMode,
		WrapWithBook:    wrapWithBook,
		ImageMode:       imageMode,
		OverwriteImages: opts.OverwriteImages,
	}, nil
}

func markdownOptions(opts outputOptions, warn func(string)) (json2xlsx.MarkdownOptions, error) {
	mode := strings.TrimSpace(opts.Mode)
	if mode == "" {
		mode = "f"
	}
	mdMode := json2xlsx.MarkdownMode(mode)
	if err := json2xlsx.ValidateMode(mdMode); err != nil {
		return json2xlsx.MarkdownOptions{}, err
	}
	return json2xlsx.MarkdownOptions{
		Mode:           mdMode,
		FirstRowHeader: opts.FirstRowHeader,
		RowIndex:       !opts.FirstRowHeader,
		ExplicitMode:   strings.TrimSpace(opts.Mode) != "",
		EvalFormulas:   opts.Compute,
		Compact:        opts.Compact,
		Range:          opts.Range,
		Warn:           warn,
	}, nil
}

func htmlOptions(opts outputOptions, warn func(string)) (json2xlsx.HTMLOptions, error) {
	mode := strings.TrimSpace(opts.Mode)
	if mode == "" {
		mode = "v"
	}
	htmlMode := json2xlsx.MarkdownMode(mode)
	if err := json2xlsx.ValidateMode(htmlMode); err != nil {
		return json2xlsx.HTMLOptions{}, err
	}
	return json2xlsx.HTMLOptions{
		Mode:         htmlMode,
		GridLines:    opts.Grid,
		ExplicitMode: strings.TrimSpace(opts.Mode) != "",
		EvalFormulas: opts.Compute,
		Range:        opts.Range,
		Warn:         warn,
	}, nil
}

func parseDateMode(mode string) (json2xlsx.DateMode, error) {
	switch strings.ToLower(strings.TrimSpace(mode)) {
	case "", "serial":
		return json2xlsx.DateModeSerial, nil
	case "display":
		return json2xlsx.DateModeDisplay, nil
	case "rfc3339":
		return json2xlsx.DateModeRFC3339, nil
	default:
		return "", fmt.Errorf("invalid date_mode %q (expected serial, display, or rfc3339)", mode)
	}
}

func parseImageMode(mode string) (json2xlsx.ImageMode, error) {
	switch strings.ToLower(strings.TrimSpace(mode)) {
	case "", "base64":
		return json2xlsx.ImageModeBase64, nil
	case "file":
		return json2xlsx.ImageModeFile, nil
	default:
		return "", fmt.Errorf("invalid image_mode %q (expected base64 or file)", mode)
	}
}
