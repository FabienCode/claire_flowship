package main

import (
	"archive/zip"
	"bytes"
	"context"
	"crypto/sha256"
	_ "embed"
	"fmt"
	"golang.org/x/sys/windows"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"sync"
	"syscall"
	"time"
	"unsafe"
)

//go:embed engine/bundle.zip
var bundle []byte

//go:embed engine/worker.zip
var worker []byte

var user = windows.NewLazySystemDLL("user32.dll")
var workspace struct {
	sync.Mutex
	home, channel string
	cmd           *exec.Cmd
	dead          chan struct{}
}

func nativeWindow() uintptr {
	var result uintptr
	cb := syscall.NewCallback(func(h, ignored uintptr) uintptr {
		var pid uint32
		user.NewProc("GetWindowThreadProcessId").Call(h, uintptr(unsafe.Pointer(&pid)))
		var name [256]uint16
		user.NewProc("GetWindowTextW").Call(h, uintptr(unsafe.Pointer(&name[0])), 256)
		if pid == uint32(os.Getpid()) && strings.HasPrefix(windows.UTF16ToString(name[:]), "FlowShip") {
			result = h
			return 0
		}
		return 1
	})
	user.NewProc("EnumWindows").Call(cb, 0)
	return result
}
func extract() (string, error) {
	base := workspace.home
	hash := sha256.Sum256(bundle)
	dest := filepath.Join(base, fmt.Sprintf("engine-%x", hash[:8]))
	if _, e := os.Stat(filepath.Join(dest, "flow.ico")); e == nil {
		return installWorker(dest)
	}
	dir, e := os.MkdirTemp(base, ".extract-")
	if e != nil {
		return "", e
	}
	defer os.RemoveAll(dir)
	z, e := zip.NewReader(bytes.NewReader(bundle), int64(len(bundle)))
	if e != nil {
		return "", e
	}
	for _, f := range z.File {
		if !filepath.IsLocal(f.Name) {
			return "", fmt.Errorf("invalid resource")
		}
		path := filepath.Join(dir, f.Name)
		if e = os.MkdirAll(filepath.Dir(path), 0700); e != nil {
			return "", e
		}
		r, err := f.Open()
		if err != nil {
			return "", err
		}
		out, err := os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0600)
		if err != nil {
			r.Close()
			return "", err
		}
		_, err = io.Copy(out, r)
		r.Close()
		ce := out.Close()
		if err != nil {
			return "", err
		}
		if ce != nil {
			return "", ce
		}
	}
	if e = os.Rename(dir, dest); e != nil {
		return "", e
	}
	return installWorker(dest)
}
func writePage(val string) error {
	path := filepath.Join(workspace.channel, "page")
	if e := os.WriteFile(path+".tmp", []byte(val), 0600); e != nil {
		return e
	}
	return os.Rename(path+".tmp", path)
}
func (a *App) Surface(route, x, y, w, h int) error {
	if route < -4 || route > 9 || x < 0 || y < 0 || w < 0 || h < 0 {
		return fmt.Errorf("无效页面")
	}
	workspace.Lock()
	defer workspace.Unlock()
	if workspace.cmd != nil {
		select {
		case <-workspace.dead:
			workspace.cmd = nil
		default:
		}
	}
	val := fmt.Sprintf("%d,%d,%d,%d,%d", route, x, y, w, h)
	if workspace.cmd == nil {
		if route == 0 {
			return nil
		}
		host := nativeWindow()
		if host == 0 {
			return fmt.Errorf("找不到主窗口")
		}
		dir, e := extract()
		if e != nil {
			return e
		}
		channel, e := os.MkdirTemp(workspace.home, ".route-")
		if e != nil {
			return e
		}
		workspace.channel = channel
		if e = writePage(val); e != nil {
			return e
		}
		cmd := exec.Command(filepath.Join(dir, "Documents.exe"))
		cmd.Dir = dir
		cmd.Env = append(os.Environ(), fmt.Sprintf("FLOW_PARENT=%d", host), "FLOW_CHANNEL="+channel, "FLOW_HOME="+workspace.home)
		if e = cmd.Start(); e != nil {
			return e
		}
		workspace.cmd = cmd
		dead := make(chan struct{})
		workspace.dead = dead
		go func() { cmd.Wait(); close(dead) }()
	} else if e := writePage(val); e != nil {
		return e
	}
	for n := 0; n < 400; n++ {
		if b, e := os.ReadFile(filepath.Join(workspace.channel, "error")); e == nil {
			return fmt.Errorf("文档引擎启动失败 %s", b)
		}
		if b, e := os.ReadFile(filepath.Join(workspace.channel, "ready")); e == nil && string(b) == val {
			return nil
		}
		select {
		case <-workspace.dead:
			return fmt.Errorf("文档引擎意外退出")
		case <-time.After(50 * time.Millisecond):
		}
	}
	return fmt.Errorf("文档模块未响应，请检查弹窗或重试")
}
func shutdown(_ context.Context) {
	workspace.Lock()
	defer workspace.Unlock()
	if workspace.cmd == nil {
		return
	}
	os.WriteFile(filepath.Join(workspace.channel, "close"), nil, 0600)
	select {
	case <-workspace.dead:
		os.RemoveAll(workspace.channel)
	case <-time.After(time.Second):
	}
}
func (a *App) OpenFolder() error { return exec.Command("explorer.exe", workspace.home).Start() }

func installWorker(dir string) (string, error) {
	z, e := zip.NewReader(bytes.NewReader(worker), int64(len(worker)))
	if e != nil {
		return "", e
	}
	f := z.File[0]
	path := filepath.Join(dir, "Documents.exe")
	marker := filepath.Join(dir, fmt.Sprintf("worker-%x", f.CRC32))
	if _, e := os.Stat(marker); e == nil {
		return dir, nil
	}
	r, e := f.Open()
	if e != nil {
		return "", e
	}
	defer r.Close()
	b, e := io.ReadAll(r)
	if e != nil {
		return "", e
	}
	if e = os.WriteFile(path+".tmp", b, 0700); e != nil {
		return "", e
	}
	if e = os.Rename(path+".tmp", path); e != nil {
		return "", e
	}
	return dir, os.WriteFile(marker, []byte("OK"), 0600)
}
func setWindowIcons(ctx context.Context) {
	hwnd := nativeWindow()
	if hwnd == 0 {
		return
	}
	exe, err := os.Executable()
	if err != nil {
		return
	}
	name, err := windows.UTF16PtrFromString(exe)
	if err != nil {
		return
	}
	var big, small uintptr
	windows.NewLazySystemDLL("shell32.dll").NewProc("ExtractIconExW").Call(uintptr(unsafe.Pointer(name)), 0, uintptr(unsafe.Pointer(&big)), uintptr(unsafe.Pointer(&small)), 1)
	for i, h := range []uintptr{small, big} {
		if h != 0 {
			user.NewProc("SendMessageW").Call(hwnd, 0x80, uintptr(i), h)
		}
	}
}
