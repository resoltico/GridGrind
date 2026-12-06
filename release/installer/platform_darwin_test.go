package main

import (
	"os/exec"
	"os/user"
	"testing"
)

func TestDarwinDirectoryACLAuthority(t *testing.T) {
	root := physicalTempDir(t)
	account, err := user.Current()
	if err != nil {
		t.Fatal(err)
	}
	chmod := func(args ...string) {
		t.Helper()
		output, err := exec.Command("/bin/chmod", append(args, root)...).CombinedOutput()
		if err != nil {
			t.Fatalf("chmod: %v\n%s", err, output)
		}
	}
	t.Cleanup(func() { chmod("-N") })
	chmod("+a", "everyone deny delete")
	chmod("+a", account.Username+" allow list,search")
	if err := prepareDirectory(root, false); err != nil {
		t.Fatalf("refused deny and read-only ACL entries: %v", err)
	}
	chmod("+a", account.Username+" allow add_file")
	if err := prepareDirectory(root, false); err == nil {
		t.Fatal("accepted a directory ACL that grants write authority")
	}
}
