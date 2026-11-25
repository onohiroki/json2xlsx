package macro

import (
	"bytes"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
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

	reader := b.stdin
	baseDir := b.baseDir()
	if op.Path != "-" {
		path, err := b.resolvePath(op.Path)
		if err != nil {
			return err
		}
		f, err := os.Open(path)
		if err != nil {
			return fmt.Errorf("open %s: %w", op.Path, err)
		}
		defer func() { _ = f.Close() }()
		reader = f
		baseDir = filepath.Dir(path)
	}

	wb, charts, err := json2xlsx.ReadBookInfoSourceWithFormat(reader, op.DataJSON, op.TableJSON)
	if err != nil {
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
	dateMode, err := parseDateMode(opts.DateMode)
	if err != nil {
		return err
	}
	imageMode, err := parseImageMode(opts.ImageMode)
	if err != nil {
		return err
	}
	data, err := b.workbookXLSX(opts.Compute)
	if err != nil {
		return err
	}
	wrapWithBook := true
	if opts.Book != nil {
		wrapWithBook = *opts.Book
	}
	toOpts := json2xlsx.ToJSONOptions{
		DateMode:        dateMode,
		WrapWithBook:    wrapWithBook,
		ImageMode:       imageMode,
		OverwriteImages: opts.OverwriteImages,
	}

	if path == "" || path == "-" {
		toOpts.BaseDir = b.baseDir()
		return json2xlsx.ToJSONWithOptions(bytes.NewReader(data), b.stdout, toOpts)
	}

	resolved, err := b.resolvePath(path)
	if err != nil {
		return err
	}
	dir := filepath.Dir(resolved)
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
	if err := renameFile(tmpName, resolved); err != nil {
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
	mode := strings.TrimSpace(opts.Mode)
	if mode == "" {
		mode = "f"
	}
	mdMode := json2xlsx.MarkdownMode(mode)
	if err := json2xlsx.ValidateMode(mdMode); err != nil {
		return err
	}
	mdOpts := json2xlsx.MarkdownOptions{
		Mode:           mdMode,
		FirstRowHeader: opts.FirstRowHeader,
		RowIndex:       !opts.FirstRowHeader,
		ExplicitMode:   strings.TrimSpace(opts.Mode) != "",
		EvalFormulas:   opts.Compute,
		Compact:        opts.Compact,
		Range:          opts.Range,
		Warn:           b.warn,
	}
	return b.writeFile(path, func(w io.Writer) error {
		return json2xlsx.ToMarkdownWorkbook(b.wb, w, mdOpts)
	})
}

func (b *bridge) outputHTML(path string, opts outputOptions) error {
	mode := strings.TrimSpace(opts.Mode)
	if mode == "" {
		mode = "v"
	}
	htmlMode := json2xlsx.MarkdownMode(mode)
	if err := json2xlsx.ValidateMode(htmlMode); err != nil {
		return err
	}
	htmlOpts := json2xlsx.HTMLOptions{
		Mode:         htmlMode,
		GridLines:    opts.Grid,
		ExplicitMode: strings.TrimSpace(opts.Mode) != "",
		EvalFormulas: opts.Compute,
		Range:        opts.Range,
		Warn:         b.warn,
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
	var buf bytes.Buffer
	convertOpts := json2xlsx.ConvertOptions{
		EvalFormulas: compute,
		BaseDir:      b.sourceBaseDir,
		Warn:         b.warn,
	}
	if err := json2xlsx.ConvertWorkbook(b.wb, &buf, convertOpts); err != nil && !json2xlsx.IsWarningOnly(err) {
		return nil, err
	}
	return buf.Bytes(), nil
}

func (b *bridge) writeFile(path string, fn func(io.Writer) error) error {
	if path == "" || path == "-" {
		return fn(b.stdout)
	}
	resolved, err := b.resolvePath(path)
	if err != nil {
		return err
	}
	dir := filepath.Dir(resolved)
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
	if err := renameFile(tmpName, resolved); err != nil {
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

func (b *bridge) resolvePath(path string) (string, error) {
	path = strings.TrimSpace(path)
	if path == "" {
		return "", fmt.Errorf("path is empty")
	}
	if filepath.IsAbs(path) {
		return filepath.Clean(path), nil
	}
	return filepath.Join(b.baseDir(), path), nil
}

func (b *bridge) warn(msg string) {
	fmt.Fprintln(b.stderr, msg)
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
