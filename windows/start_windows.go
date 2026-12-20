package main

import (
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"syscall"
	"unsafe"
)

func ptr(s string) *uint16 { p, _ := syscall.UTF16PtrFromString(s); return p }
func launch(path, root string) error {
	for _, browser := range []string{"Microsoft/Edge/Application/msedge.exe", "Google/Chrome/Application/chrome.exe"} {
		for _, base := range []string{os.Getenv("ProgramFiles(x86)"), os.Getenv("ProgramFiles"), root} {
			if !filepath.IsAbs(base) {
				continue
			}
			exe := filepath.Join(base, browser)
			if fi, err := os.Stat(exe); err != nil || fi.IsDir() {
				continue
			}
			cmd := exec.Command(exe, "--app="+localURL(path), "--window-size=1190,850")
			if cmd.Start() == nil {
				cmd.Process.Release()
				return nil
			}
		}
	}
	shell := syscall.NewLazyDLL("shell32.dll").NewProc("ShellExecuteW")
	code, _, _ := shell.Call(0, uintptr(unsafe.Pointer(ptr("open"))), uintptr(unsafe.Pointer(ptr(path))), 0, 0, 1)
	if code <= 32 {
		return fmt.Errorf("Не удалось открыть окно. Проверьте наличие Edge или Chrome и доступ к локальным HTML-файлам.\n%s", path)
	}
	return nil
}
func main() {
	if err := run(); err != nil {
		box := syscall.NewLazyDLL("user32.dll").NewProc("MessageBoxW")
		box.Call(0, uintptr(unsafe.Pointer(ptr(err.Error()))), uintptr(unsafe.Pointer(ptr("Сверка фонда"))), 0x10)
	}
}
