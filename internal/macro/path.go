package macro

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
)

// pathPolicy restricts macro file IO to a set of allowed directory roots.
type pathPolicy struct {
	baseDir string
	roots   []string
}

func newPathPolicy(workDir string, allowDirs []string) (*pathPolicy, error) {
	base, err := filepath.Abs(workDir)
	if err != nil {
		return nil, fmt.Errorf("resolve work directory: %w", err)
	}
	if len(allowDirs) == 0 {
		allowDirs = []string{"."}
	}

	roots := make([]string, 0, len(allowDirs))
	seen := make(map[string]bool, len(allowDirs))
	for _, dir := range allowDirs {
		if strings.TrimSpace(dir) == "" {
			return nil, fmt.Errorf("allow-dir must not be empty")
		}
		path := dir
		if !filepath.IsAbs(path) {
			path = filepath.Join(base, path)
		}
		real, err := filepath.EvalSymlinks(path)
		if err != nil {
			return nil, fmt.Errorf("allow-dir %q: %w", dir, err)
		}
		info, err := os.Stat(real)
		if err != nil {
			return nil, fmt.Errorf("allow-dir %q: %w", dir, err)
		}
		if !info.IsDir() {
			return nil, fmt.Errorf("allow-dir %q is not a directory", dir)
		}
		if !seen[real] {
			seen[real] = true
			roots = append(roots, real)
		}
	}
	if len(roots) == 0 {
		return nil, fmt.Errorf("no valid allow-dir was provided")
	}
	return &pathPolicy{baseDir: base, roots: roots}, nil
}

func (p *pathPolicy) resolve(path string) (string, error) {
	path = strings.TrimSpace(path)
	if path == "" {
		return "", fmt.Errorf("path is empty")
	}
	if filepath.IsAbs(path) {
		return filepath.Clean(path), nil
	}
	return filepath.Join(p.baseDir, path), nil
}

// checkRead resolves a readable file and verifies that its real path is inside
// one of the allowed directories.
func (p *pathPolicy) checkRead(path string) (string, error) {
	resolved, err := p.resolve(path)
	if err != nil {
		return "", err
	}
	real, err := filepath.EvalSymlinks(resolved)
	if err != nil {
		return "", fmt.Errorf("open %s: %w", path, err)
	}
	if err := p.checkWithin(real); err != nil {
		return "", err
	}
	info, err := os.Stat(real)
	if err != nil {
		return "", fmt.Errorf("open %s: %w", path, err)
	}
	if info.IsDir() {
		return "", fmt.Errorf("%s is a directory", path)
	}
	return real, nil
}

// checkWrite resolves a writable target. The parent directory must already
// exist and be inside an allowed directory. If the target already exists as a
// symlink, its destination is checked as well.
func (p *pathPolicy) checkWrite(path string) (string, error) {
	resolved, err := p.resolve(path)
	if err != nil {
		return "", err
	}
	parent := filepath.Dir(resolved)
	parentReal, err := filepath.EvalSymlinks(parent)
	if err != nil {
		return "", fmt.Errorf("output directory %q: %w", parent, err)
	}
	if err := p.checkWithin(parentReal); err != nil {
		return "", err
	}
	target := filepath.Join(parentReal, filepath.Base(resolved))
	if info, err := os.Lstat(target); err == nil {
		if info.IsDir() {
			return "", fmt.Errorf("output %s is a directory", path)
		}
		if real, err := filepath.EvalSymlinks(target); err == nil {
			if err := p.checkWithin(real); err != nil {
				return "", err
			}
		}
	}
	return target, nil
}

// checkReferencedRead checks a file path referenced by the workbook itself,
// such as a picture path. Missing files are tolerated here; the converter will
// report them later. Their parent directory must still be allowed.
func (p *pathPolicy) checkReferencedRead(baseDir, path string) error {
	if strings.TrimSpace(path) == "" {
		return nil
	}
	resolved := path
	if !filepath.IsAbs(resolved) {
		resolved = filepath.Join(baseDir, resolved)
	}
	resolved = filepath.Clean(resolved)

	if real, err := filepath.EvalSymlinks(resolved); err == nil {
		return p.checkWithin(real)
	}
	if parentReal, err := filepath.EvalSymlinks(filepath.Dir(resolved)); err == nil {
		return p.checkWithin(parentReal)
	}
	return p.checkWithin(resolved)
}

func (p *pathPolicy) checkDirAllowed(dir string) error {
	real, err := filepath.EvalSymlinks(dir)
	if err != nil {
		return err
	}
	return p.checkWithin(real)
}

func (p *pathPolicy) checkWithin(target string) error {
	for _, root := range p.roots {
		rel, err := filepath.Rel(root, target)
		if err == nil && filepath.IsLocal(rel) {
			return nil
		}
	}
	return fmt.Errorf("path %q is outside the allowed directories %s (use --allow-dir to add a directory; use --allow-dir . to allow the current directory)", target, strings.Join(p.roots, ", "))
}
