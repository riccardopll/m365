// Package config stores m365's private files under the user's config directory.
package config

import (
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"syscall"
	"time"
)

// UserError is an error whose message is meant to be shown to the user as is.
type UserError struct{ Message string }

func (e *UserError) Error() string { return e.Message }

func Errorf(format string, args ...any) error {
	return &UserError{Message: fmt.Sprintf(format, args...)}
}

func BaseDir() string {
	if configured := os.Getenv("XDG_CONFIG_HOME"); filepath.IsAbs(configured) {
		return configured
	}
	home, err := os.UserHomeDir()
	if err != nil {
		return ".config"
	}
	return filepath.Join(home, ".config")
}

func Dir() string { return filepath.Join(BaseDir(), "m365") }

func ensureDir(dir string) error {
	if err := os.MkdirAll(dir, 0o700); err != nil {
		return err
	}
	info, err := os.Lstat(dir)
	if err != nil {
		return err
	}
	if !info.IsDir() || !ownedByUser(info) {
		return Errorf("The m365 config directory %s must be a directory owned by you.", dir)
	}
	return os.Chmod(dir, 0o700)
}

func ownedByUser(info os.FileInfo) bool {
	stat, ok := info.Sys().(*syscall.Stat_t)
	return ok && int(stat.Uid) == os.Getuid()
}

func secureFile(file *os.File) error {
	info, err := file.Stat()
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() || !ownedByUser(info) {
		return Errorf("The m365 config files must be regular files owned by you.")
	}
	return file.Chmod(0o600)
}

func asUserError(err error, format string, args ...any) error {
	var userError *UserError
	if errors.As(err, &userError) {
		return err
	}
	return Errorf(format, args...)
}

// Read returns the contents of a private file, or nil when it does not exist.
func Read(dir, name string) ([]byte, error) {
	path := filepath.Join(dir, name)
	if err := ensureDir(dir); err != nil {
		return nil, asUserError(err, "Could not read %s.", path)
	}
	file, err := os.OpenFile(path, os.O_RDONLY|syscall.O_NOFOLLOW|syscall.O_NONBLOCK, 0)
	if errors.Is(err, os.ErrNotExist) {
		return nil, nil
	}
	if err != nil {
		return nil, Errorf("Could not read %s.", path)
	}
	defer file.Close()
	if err := secureFile(file); err != nil {
		return nil, asUserError(err, "Could not read %s.", path)
	}
	data, err := io.ReadAll(file)
	if err != nil {
		return nil, Errorf("Could not read %s.", path)
	}
	return data, nil
}

// Write replaces a private file atomically, so readers never see a partial file.
func Write(dir, name string, data []byte) error {
	path := filepath.Join(dir, name)
	if err := ensureDir(dir); err != nil {
		return asUserError(err, "Could not save %s.", path)
	}
	temporary, err := os.CreateTemp(dir, "."+name+"-*.tmp")
	if err != nil {
		return Errorf("Could not save %s.", path)
	}
	defer os.Remove(temporary.Name())
	err = secureFile(temporary)
	if err == nil {
		_, err = temporary.Write(data)
	}
	if err == nil {
		err = temporary.Sync()
	}
	if closeErr := temporary.Close(); err == nil {
		err = closeErr
	}
	if err == nil {
		err = os.Rename(temporary.Name(), path)
	}
	if err != nil {
		return asUserError(err, "Could not save %s.", path)
	}
	return nil
}

func Remove(dir, name string) error {
	path := filepath.Join(dir, name)
	if err := os.Remove(path); err != nil && !errors.Is(err, os.ErrNotExist) {
		return Errorf("Could not remove %s.", path)
	}
	return nil
}

// Lock serializes read-refresh-write of the config directory across m365 processes.
func Lock(dir string) (unlock func(), err error) {
	file, err := openLock(dir, "auth.lock", "Could not open the m365 credential lock.")
	if err != nil {
		return nil, err
	}
	deadline := time.Now().Add(60 * time.Second)
	for {
		err := syscall.Flock(int(file.Fd()), syscall.LOCK_EX|syscall.LOCK_NB)
		if err == nil {
			return func() { file.Close() }, nil
		}
		if !errors.Is(err, syscall.EWOULDBLOCK) && !errors.Is(err, syscall.EINTR) {
			file.Close()
			return nil, Errorf("Could not take the m365 credential lock.")
		}
		if time.Now().After(deadline) {
			file.Close()
			return nil, Errorf("Another m365 process is updating credentials. Retry.")
		}
		time.Sleep(100 * time.Millisecond)
	}
}

func TryLock(dir, name, busy string) (unlock func(), err error) {
	failed := fmt.Sprintf("Could not open %s.", filepath.Join(dir, name))
	file, err := openLock(dir, name, failed)
	if err != nil {
		return nil, err
	}
	if err := syscall.Flock(int(file.Fd()), syscall.LOCK_EX|syscall.LOCK_NB); err != nil {
		file.Close()
		if errors.Is(err, syscall.EWOULDBLOCK) {
			return nil, Errorf("%s", busy)
		}
		return nil, Errorf("%s", failed)
	}
	return func() { file.Close() }, nil
}

func openLock(dir, name, failed string) (*os.File, error) {
	if err := ensureDir(dir); err != nil {
		return nil, asUserError(err, "%s", failed)
	}
	file, err := os.OpenFile(
		filepath.Join(dir, name),
		os.O_CREATE|os.O_RDWR|syscall.O_NOFOLLOW|syscall.O_NONBLOCK,
		0o600,
	)
	if err != nil {
		return nil, Errorf("%s", failed)
	}
	if err := secureFile(file); err != nil {
		file.Close()
		return nil, asUserError(err, "%s", failed)
	}
	return file, nil
}
