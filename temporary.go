package excel

import (
	"context"
	"crypto/rand"
	"os"
	"path"
	"path/filepath"

	"go.laravel.com/storage"
)

// diskOf returns the storage disk named name of ctx's application.
func diskOf(ctx context.Context, name string) *storage.Disk {
	return storage.From(ctx).Disk(name)
}

// temporaryName returns a new temporary file's name, ending in ext.
func temporaryName(ext string) string {
	return "laravel-excel-" + rand.Text() + ext
}

// putTemporary keeps data as the temporary file name, in
// TemporaryFiles.LocalPath or on TemporaryFiles.RemoteDisk.
func (e *Excel) putTemporary(ctx context.Context, name string, data []byte) error {
	tf := e.config.TemporaryFiles
	if tf.RemoteDisk != "" {
		return diskOf(ctx, tf.RemoteDisk).Put(ctx, path.Join(tf.RemotePrefix, name), data)
	}
	if err := os.MkdirAll(tf.LocalPath, 0o755); err != nil {
		return err
	}

	return os.WriteFile(filepath.Join(tf.LocalPath, name), data, 0o600)
}

// getTemporary returns the temporary file name.
func (e *Excel) getTemporary(ctx context.Context, name string) ([]byte, error) {
	tf := e.config.TemporaryFiles
	if tf.RemoteDisk != "" {
		return diskOf(ctx, tf.RemoteDisk).Get(ctx, path.Join(tf.RemotePrefix, name))
	}

	return os.ReadFile(filepath.Join(tf.LocalPath, name))
}

// deleteTemporary deletes the temporary files names, if they exist.
func (e *Excel) deleteTemporary(ctx context.Context, names ...string) error {
	tf := e.config.TemporaryFiles
	for _, name := range names {
		var err error
		if tf.RemoteDisk != "" {
			err = diskOf(ctx, tf.RemoteDisk).Delete(ctx, path.Join(tf.RemotePrefix, name))
		} else if err = os.Remove(filepath.Join(tf.LocalPath, name)); os.IsNotExist(err) {
			err = nil
		}
		if err != nil {
			return err
		}
	}

	return nil
}
