#!/usr/bin/env python3
"""Exercise saved reference discovery/apply with an isolated native Linux CLI.

Run in a network-disabled Linux container. Inputs are generated locally by the
public blank/template writer; no Office extraction data or fixture is needed.
"""

import argparse
import hashlib
import json
import os
from pathlib import Path
import platform
import shutil
import shlex
import subprocess
import tempfile


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--binary", required=True, type=Path)
    parser.add_argument("--work-dir", required=True, type=Path)
    parser.add_argument("--evidence-dir", required=True, type=Path)
    args = parser.parse_args()
    if platform.system() != "Linux":
        raise SystemExit("Run this file-only acceptance script on Linux")
    binary = args.binary.resolve(strict=True)
    args.work_dir.mkdir(parents=True, exist_ok=True)
    root = Path(tempfile.mkdtemp(prefix="saved-references-", dir=args.work_dir)).resolve()
    args.evidence_dir.mkdir(parents=True, exist_ok=True)
    home = root / "home"
    home.mkdir()
    cache = home / "empty-typedb"
    cache.mkdir()
    env = dict(os.environ)
    env.update(
        HOME=str(home), USERPROFILE=str(home), XDG_CACHE_HOME=str(home / "cache"),
        XDG_CONFIG_HOME=str(home / "config"), XLFLOW_TYPE_DB_DIR=str(cache),
        XLFLOW_WSL="0", NO_COLOR="1",
    )
    records = []

    def run(cwd, *command, ok=True):
        result = subprocess.run(
            [str(binary), "--wsl=false", "--json", *command], cwd=cwd,
            env=env, text=True, capture_output=True, timeout=90,
        )
        records.append(dict(cwd=str(cwd), args=list(command), code=result.returncode,
                            stdout=result.stdout, stderr=result.stderr))
        (root / "commands.json").write_text(json.dumps(records, indent=2), encoding="utf-8")
        (args.evidence_dir / "commands.json").write_text(json.dumps(records, indent=2), encoding="utf-8")
        assert (result.returncode == 0) == ok, records[-1]
        payload = json.loads(result.stdout)
        assert payload["status"] == ("ok" if ok else "failed"), payload
        if ok and command[0] in ("new", "init"):
            hint = next(line.split("scope: ", 1)[1] for line in payload["logs"] if line.startswith("Review saved references before configuring semantic scope: "))
            assert shlex.split(hint) == ["xlflow", "inspect", "references", "--path", payload["workbook"], "--out", "references.json"], hint
        return payload

    def inspect(cwd, workbook, filename):
        payload = run(cwd, "inspect", "references", "--path", str(workbook), "--out", filename)
        inventory = payload["inspect"]["inventory"]
        assert inventory["complete"] is False, inventory
        assert inventory["source"] == "saved-workbook", inventory
        assert inventory == json.loads((cwd / filename).read_text(encoding="utf-8"))
        for ref in inventory["references"]:
            assert ref["effective"] is None and ref["broken"] is None, ref
        assert [ref["name"] for ref in inventory["references"]] == ["stdole", "Office"], inventory
        assert inventory["references"][1]["stored"]["minor"] == 0, inventory
        assert "references_complete = false" in payload["inspect"]["semantic_toml"]
        hint = next(line.split("; apply explicitly with ", 1)[1] for line in payload["logs"] if "; apply explicitly with " in line)
        assert shlex.split(hint) == ["xlflow", "type", "db", "apply-references", "--inventory", filename], hint
        return inventory

    for plain in (False, True):
        project = root / ("plain" if plain else "default")
        project.mkdir()
        flags = ["--plain"] if plain else []
        run(project, "new", "Book", "--code-page", "932", "--no-update-check", *flags)
        config = project / "xlflow.toml"
        original = config.read_bytes()
        review = "review with 'quote' $HOME;[x].json" if plain else "review.json"
        inventory = inspect(project, "build/Book.xlsm", review)
        assert inventory["code_page"] == 932
        assert config.read_bytes() == original
        run(project, "inspect", "references", "--path", "build/Book.xlsm", "--out", review, ok=False)
        run(project, "type", "db", "apply-references", "--inventory", review)
        applied = config.read_bytes()
        assert applied.startswith(original)
        assert b"references_complete = false" in applied and b"minor = 8" not in applied
        run(project, "type", "db", "apply-references", "--inventory", review, ok=False)
        assert config.read_bytes() == applied
        run(project, "type", "db", "apply-references", "--inventory", review, "--replace-semantic")
        tampered = dict(inventory, complete=True)
        (project / "tampered.json").write_text(json.dumps(tampered), encoding="utf-8")
        current = config.read_bytes()
        run(project, "type", "db", "apply-references", "--inventory", "tampered.json", "--replace-semantic", ok=False)
        assert config.read_bytes() == current

        run(project, "pack", "--blank", "--out", "Blank.xlsm")
        inspect(project, "Blank.xlsm", "blank-review.json")
        run(project, "pack", "--out", "Template.xlsm")
        inspect(project, "Template.xlsm", "template-review.json")
        imported = root / (project.name + "-init")
        imported.mkdir()
        run(imported, "init", str(project / "Template.xlsm"), "--no-update-check")
        inspected = run(imported, "inspect", "references")
        assert inspected["inspect"]["inventory"] == inventory
        assert b"[semantic]" not in (imported / "xlflow.toml").read_bytes()
        inspect(imported, "build/Template.xlsm", "init-review.json")

    assert not list(cache.iterdir()), "TypeDB cache was populated"
    assert not list(home.rglob("*.generated.json")), "native acquisition output appeared"
    summary = dict(
        passed=True, platform=platform.platform(), root=str(root), commands=len(records),
        binary=str(binary), binary_sha256=hashlib.sha256(binary.read_bytes()).hexdigest(),
        runtime_typedb_empty=True, live_vbe_validation="not_performed",
        network_isolation="required from caller container",
    )
    (root / "summary.json").write_text(json.dumps(summary, indent=2) + "\n", encoding="utf-8")
    shutil.copytree(root, args.evidence_dir / root.name)
    print(json.dumps(summary))


if __name__ == "__main__":
    main()
