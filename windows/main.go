package main

import (
	"bytes"
	_ "embed"
	"fmt"
	"net/url"
	"os"
	"path/filepath"
	"strings"
)

//go:embed index.html
var page []byte

// Write only the static UI. Input files never pass through the launcher.
func prepare(root string) (string, error) {
	dir := filepath.Join(root, "SverkaFonda")
	if err := os.MkdirAll(dir, 0700); err != nil {
		return "", err
	}
	path := filepath.Join(dir, "index.html")
	if existing, err := os.ReadFile(path); err == nil && bytes.Equal(existing, page) {
		return path, nil
	}
	f, err := os.CreateTemp(dir, "ui-*.tmp")
	if err != nil {
		return "", err
	}
	defer os.Remove(f.Name())
	_, err = f.Write(page)
	closeErr := f.Close()
	if err != nil {
		return "", err
	}
	if closeErr != nil {
		return "", closeErr
	}
	if err = os.Rename(f.Name(), path); err != nil {
		if b, e := os.ReadFile(path); e != nil || !bytes.Equal(b, page) {
			return "", err
		}
	}
	return path, nil
}

func localURL(path string) string {
	p := strings.ReplaceAll(path, "\\", "/")
	u := url.URL{Scheme: "file", Path: "/" + p}
	if strings.HasPrefix(p, "//") {
		u.Host, u.Path, _ = strings.Cut(p[2:], "/")
		u.Path = "/" + u.Path
	}
	return u.String()
}

func run() error {
	root, err := os.UserCacheDir()
	if err != nil {
		return err
	}
	path, err := prepare(root)
	if err != nil {
		return fmt.Errorf("Не удалось подготовить интерфейс в папке %s.\n%v", root, err)
	}
	return launch(path, root)
}
