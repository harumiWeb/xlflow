package main

import (
	"flag"
	"fmt"
	"os/exec"
	"regexp"
	"strings"
)

var python3Version = regexp.MustCompile(`^Python 3\.[0-9]+\.[0-9]+[a-zA-Z0-9.+-]*$`)

type pythonInterpreter struct {
	executable string
	explicit   bool
	prepared   string
}

func pythonFlag(flags *flag.FlagSet) *pythonInterpreter {
	p := &pythonInterpreter{executable: "python3"}
	flags.Func("python-executable", "explicit Python 3 executable path or command (one argument; default python3)", func(value string) error {
		if strings.TrimSpace(value) == "" || strings.ContainsRune(value, '\x00') {
			return fmt.Errorf("--python-executable requires one nonempty executable path or command")
		}
		p.executable, p.explicit = value, true
		return nil
	})
	return p
}

func (p *pythonInterpreter) command(args ...string) *exec.Cmd {
	// One executable, not a shell command: do not split or strip path quoting.
	return exec.Command(p.executable, args...)
}

func (p *pythonInterpreter) prepare() error {
	if !p.explicit || p.prepared != "" {
		return nil
	}
	body, err := p.command("--version").CombinedOutput()
	if err != nil {
		return fmt.Errorf("--python-executable version probe failed: %w", err)
	}
	version := strings.TrimSpace(string(body))
	if !python3Version.MatchString(version) {
		return fmt.Errorf("--python-executable must report a Python 3 version")
	}
	p.prepared = version
	return nil
}

func (p *pythonInterpreter) version(combined bool) (string, error) {
	if p.explicit {
		if err := p.prepare(); err != nil {
			return "", err
		}
		return p.prepared, nil
	}
	// Preserve each legacy entry point's output/error behavior by default.
	var body []byte
	var err error
	if combined {
		body, err = p.command("--version").CombinedOutput()
	} else {
		body, err = p.command("--version").Output()
	}
	return strings.TrimSpace(string(body)), err
}
