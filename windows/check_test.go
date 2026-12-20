package main

import (
	"bytes"
	"os"
	"testing"
)

func TestEmbeddedUI(t *testing.T) {
	root := t.TempDir()
	for i := 0; i < 3; i++ {
		p, e := prepare(root)
		if e != nil {
			t.Fatal(e)
		}
		b, e := os.ReadFile(p)
		if e != nil || !bytes.Equal(page, b) {
			t.Fatal("page mismatch")
		}
		if i == 1 {
			if e = os.WriteFile(p, []byte("old"), 0600); e != nil {
				t.Fatal(e)
			}
		}
	}
	if localURL("C:\\Users\\И В#1\\test.html") != "file:///C:/Users/%D0%98%20%D0%92%231/test.html" {
		t.Fatal("URL escaping")
	}
}
