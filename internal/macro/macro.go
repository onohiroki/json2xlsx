// Package macro runs mruby macros against json2xlsx workbooks.
package macro

import (
	"context"
	_ "embed"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"time"

	"github.com/onohiroki/go-mrbc/bytecode"
	"github.com/onohiroki/go-mrbc/mrbc"
	"github.com/onohiroki/go-mrbvm/mrbvm"
	"github.com/onohiroki/go-mrbvm/sandbox"
	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
)

//go:embed prelude.rb
var preludeSource string

var (
	preludeOnce     sync.Once
	preludeBytecode []byte
	preludeErr      error
)

const (
	// DefaultMaxInstructions is the default VM instruction budget for a macro.
	DefaultMaxInstructions uint64 = 5_000_000
	// DefaultMaxTime is the default wall-clock limit for a macro.
	DefaultMaxTime = 3 * time.Second
	// DefaultMaxOutputBytes is the default limit for macro stdout/stderr output.
	DefaultMaxOutputBytes = 1 << 20
	// DefaultMaxFibers is the default limit for active Fibers in a macro.
	DefaultMaxFibers = 64
	// DefaultMaxEnumerators is the default limit for active Enumerators in a macro.
	DefaultMaxEnumerators = 64
	// DefaultMaxMemory is the default coarse heap-growth limit for a macro.
	DefaultMaxMemory  int64 = 512 << 20
	maxMacroFileBytes       = 1 << 20
)

// Options controls macro execution.
type Options struct {
	// Stdin is used by load("-"). Defaults to os.Stdin.
	Stdin io.Reader
	// Stdout receives workbook output written without a path. Defaults to os.Stdout.
	Stdout io.Writer
	// Stderr receives the macro's puts/print output and conversion warnings.
	// Defaults to os.Stderr so that data written to stdout is not corrupted.
	Stderr io.Writer
	// WorkDir is the base directory for relative load/output paths. Empty uses the
	// current working directory.
	WorkDir string
	// AllowDirs restricts macro file IO to these directories. If empty, WorkDir
	// (or the current directory) is allowed. When non-empty, WorkDir is not
	// implicitly allowed; include "." to allow it.
	AllowDirs []string
	// MaxInstructions overrides DefaultMaxInstructions when non-zero.
	MaxInstructions uint64
	// MaxTime overrides DefaultMaxTime when positive.
	MaxTime time.Duration
	// MaxOutputBytes overrides DefaultMaxOutputBytes when positive.
	MaxOutputBytes int
}

func (o Options) stdin() io.Reader {
	if o.Stdin != nil {
		return o.Stdin
	}
	return os.Stdin
}

func (o Options) stdout() io.Writer {
	if o.Stdout != nil {
		return o.Stdout
	}
	return os.Stdout
}

func (o Options) stderr() io.Writer {
	if o.Stderr != nil {
		return o.Stderr
	}
	return os.Stderr
}

// RunFile executes an mruby macro file. The macro starts with an empty
// workbook and uses load/output functions from the DSL to read and write data.
//
// Files ending in .rb are compiled with go-mrbc; files ending in .mrb are
// loaded as RITE 04.00 bytecode. In both cases the json2xlsx DSL prelude runs
// first.
func RunFile(ctx context.Context, path string, opts Options) error {
	info, err := os.Stat(path)
	if err != nil {
		return fmt.Errorf("open macro %s: %w", path, err)
	}
	if info.IsDir() {
		return fmt.Errorf("%s is a directory", path)
	}
	if info.Size() > maxMacroFileBytes {
		return fmt.Errorf("%s is too large (max %d bytes)", path, maxMacroFileBytes)
	}
	data, err := os.ReadFile(path)
	if err != nil {
		return fmt.Errorf("read macro %s: %w", path, err)
	}

	switch strings.ToLower(filepath.Ext(path)) {
	case ".mrb":
		return runBytecode(ctx, data, nil, opts)
	case ".rb", "":
		return runSource(ctx, path, data, nil, opts)
	default:
		return fmt.Errorf("unsupported file extension %q (expected .rb or .mrb)", filepath.Ext(path))
	}
}

// RunSource executes macro source. It is primarily for tests; wb may be nil to
// start from an empty workbook.
func RunSource(ctx context.Context, path string, src []byte, wb *json2xlsx.Workbook, opts Options) error {
	return runSource(ctx, path, src, wb, opts)
}

func runSource(ctx context.Context, path string, src []byte, wb *json2xlsx.Workbook, opts Options) error {
	prelude, err := loadPrelude()
	if err != nil {
		return fmt.Errorf("macro prelude: %w", err)
	}
	state, err := newState(wb, opts)
	if err != nil {
		return err
	}
	defer state.Close()
	if _, err := state.Run(ctx, prelude); err != nil {
		return fmt.Errorf("macro prelude: %w", err)
	}
	return executeSource(ctx, state, path, src)
}

func runBytecode(ctx context.Context, data []byte, wb *json2xlsx.Workbook, opts Options) error {
	prelude, err := loadPrelude()
	if err != nil {
		return fmt.Errorf("macro prelude: %w", err)
	}
	state, err := newState(wb, opts)
	if err != nil {
		return err
	}
	defer state.Close()
	if _, err := state.Run(ctx, prelude); err != nil {
		return fmt.Errorf("macro prelude: %w", err)
	}
	_, err = state.Run(ctx, data)
	return err
}

// loadPrelude compiles the embedded DSL prelude once per process. The prelude
// is trusted code, so compilation deliberately uses a background context and
// is not subject to the macro's execution limits.
func loadPrelude() ([]byte, error) {
	preludeOnce.Do(func() {
		irep, err := mrbc.Compile(context.Background(), []byte(preludeSource), mrbc.Options{
			FilePath:  "prelude.rb",
			DebugInfo: true,
		})
		if err != nil {
			preludeErr = err
			return
		}
		preludeBytecode, preludeErr = mrbc.DumpWithOptions(irep, bytecode.DumpOptions{DebugInfo: true})
	})
	return preludeBytecode, preludeErr
}

func executeSource(ctx context.Context, state *mrbvm.State, path string, src []byte) error {
	irep, err := mrbc.Compile(ctx, src, mrbc.Options{
		FilePath:  path,
		DebugInfo: true,
	})
	if err != nil {
		return err
	}
	_, err = state.Execute(ctx, irep)
	return err
}

func newState(wb *json2xlsx.Workbook, opts Options) (*mrbvm.State, error) {
	if wb == nil {
		wb = &json2xlsx.Workbook{}
	}
	b, err := newBridge(wb, opts)
	if err != nil {
		return nil, err
	}

	maxInstructions := opts.MaxInstructions
	if maxInstructions == 0 {
		maxInstructions = DefaultMaxInstructions
	}
	maxTime := opts.MaxTime
	if maxTime <= 0 {
		maxTime = DefaultMaxTime
	}
	maxOutputBytes := opts.MaxOutputBytes
	if maxOutputBytes <= 0 {
		maxOutputBytes = DefaultMaxOutputBytes
	}

	state := mrbvm.New(mrbvm.Options{
		// Macro puts/print is diagnostic output. Keep data stdout clean.
		Stdout:          opts.stderr(),
		Stderr:          opts.stderr(),
		Policy:          sandbox.New(),
		LoadMrblib:      true,
		MaxInstructions: maxInstructions,
		MaxTime:         maxTime,
		MaxOutputBytes:  maxOutputBytes,
		MaxDepth:        100,
		MaxArraySize:    100_000,
		MaxHashSize:     100_000,
		MaxStringSize:   16 << 20,
		MaxFibers:       DefaultMaxFibers,
		MaxEnumerators:  DefaultMaxEnumerators,
		MaxMemory:       DefaultMaxMemory,
	})
	state.DefineFunction("__j2x_apply", func(ctx context.Context, s *mrbvm.State, self mrbvm.Value, args []mrbvm.Value, block mrbvm.Value) (mrbvm.Value, error) {
		return b.apply(ctx, s, args)
	})
	return state, nil
}
