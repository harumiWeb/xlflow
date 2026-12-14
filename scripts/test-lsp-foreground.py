#!/usr/bin/env python3
"""Compare the legacy elapsed guard with foreground admission under CPU contention.

The overlay changes only the test helper, never the production scheduler/handlers.
Legacy failures count as explained only when telemetry proves hover was running,
with no interactive permit waiter. All other failures fail this investigation.
"""

import argparse
import hashlib
import json
import multiprocessing
import os
from pathlib import Path
import re
import subprocess
import tempfile
import time

BASELINE = "28d62ea4917bbe38ffe79ff9a2eac956e333a497"
TEST = "TestLargeDidOpenFastPublishesBeforeWorkspaceIndexReady"
FIXTURE = "internal/lspserver/diagnostics_test.go"


def burn(stop, ready):
    value = 1
    ready.put(os.getpid())
    while not stop.is_set():
        for _ in range(10000):
            value = (value * 1664525 + 1013904223) & 0xFFFFFFFF


def helper(source):
    start = source.index("func assertInteractiveRequestsComplete(")
    end = source.index("\nfunc ", start + 1)
    return source[start:end]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--evidence", type=Path, required=True)
    parser.add_argument("--baseline", default=BASELINE)
    parser.add_argument("--count", type=int, default=5)
    parser.add_argument("--workers", type=int, default=min(8, (os.cpu_count() or 1) * 2))
    args = parser.parse_args()
    root = Path(__file__).resolve().parent.parent
    os.chdir(root)
    baseline_ref = subprocess.check_output(["git", "rev-parse", "--verify", args.baseline + "^{commit}"], text=True).strip()
    # A fixture comparison is not a valid baseline if execution changed too.
    subprocess.run(["git", "diff", "--exit-code", baseline_ref, "HEAD", "--",
                    "internal/lspserver/server.go", "internal/lspserver/analysis_scheduler.go",
                    "internal/lspserver/performance.go"], check=True)
    baseline = subprocess.check_output(["git", "show", f"{baseline_ref}:{FIXTURE}"], text=True)
    current = (root / FIXTURE).read_text(encoding="utf-8")
    original_helper = helper(baseline)
    observed_helper = original_helper.replace(
        't.Fatalf("%s waited behind background work", request.name)',
        't.Fatalf("%s exceeded legacy 1s elapsed guard: interactive=%+v queued=%d background=%+v", '
        'request.name, s.analysisScheduler.state(analysisWorkInteractive), '
        's.analysisScheduler.waiterCount(analysisWorkInteractive), '
        's.analysisScheduler.state(analysisWorkBackground))')
    observed_helper = observed_helper.replace("done := make(chan error, 1)",
                                            "started := time.Now()\n\t\tdone := make(chan error, 1)")
    observed_helper = observed_helper.replace("case err := <-done:",
        'case err := <-done:\n\t\t\tt.Logf("legacy %s elapsed=%s interactive_permit_waits=%d", '
        'request.name, time.Since(started), s.performance.counterTotal(performanceCounterInteractivePermitWaits))')
    assert observed_helper != original_helper
    evidence = {"baseline": baseline_ref,
                "head": subprocess.check_output(["git", "rev-parse", "HEAD"], text=True).strip(),
                "uname": list(os.uname()) if hasattr(os, "uname") else os.name,
                "workers": args.workers, "count_per_round": args.count,
                "cpu_count": os.cpu_count(), "gomaxprocs": os.environ.get("GOMAXPROCS", "default"),
                "cpu_affinity": sorted(os.sched_getaffinity(0)) if hasattr(os, "sched_getaffinity") else None,
                "legacy_helper_sha256": hashlib.sha256(original_helper.encode()).hexdigest(),
                "current_helper_sha256": hashlib.sha256(helper(current).encode()).hexdigest(),
                "production_diff": "none: server.go, analysis_scheduler.go, performance.go",
                "compilations": [], "rounds": []}
    args.evidence.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="xlflow-foreground-") as temporary:
        temporary = Path(temporary)
        overlaid = temporary / "diagnostics_test.go"
        overlaid.write_text(current.replace(helper(current), observed_helper), encoding="utf-8")
        overlay = temporary / "overlay.json"
        overlay.write_text(json.dumps({"Replace": {str(root / FIXTURE): str(overlaid)}}), encoding="utf-8")
        binaries = {}
        for label in ("legacy", "admission"):
            binary = temporary / (label + (".exe" if os.name == "nt" else ""))
            command = ["go", "test", "-c", "-o", str(binary)]
            if label == "legacy":
                command += ["-overlay", str(overlay)]
            command += ["./internal/lspserver"]
            subprocess.run(command, check=True)
            evidence["compilations"].append({"label": label, "command": command,
                                             "binary_sha256": hashlib.sha256(binary.read_bytes()).hexdigest()})
            binaries[label] = binary
        # Prove the revised fixture detects an actual scheduling regression,
        # rather than merely allowing more wall time. This isolated overlay
        # makes interactive work wait for the held background worker.
        scheduler_path = root / "internal/lspserver/analysis_scheduler.go"
        scheduler = scheduler_path.read_text(encoding="utf-8")
        marker = "func (s *analysisScheduler) canAcquireLocked(class analysisWorkClass) bool {"
        assert scheduler.count(marker) == 1
        mutant = temporary / "analysis_scheduler.go"
        mutant.write_text(scheduler.replace(marker, marker + "\n" +
                          "\tif class == analysisWorkInteractive && s.active[analysisWorkBackground] > 0 { return false }"),
                          encoding="utf-8")
        mutation_overlay = temporary / "mutation.json"
        mutation_overlay.write_text(json.dumps({"Replace": {str(scheduler_path): str(mutant)}}), encoding="utf-8")
        mutation_binary = temporary / ("negative-control.exe" if os.name == "nt" else "negative-control")
        subprocess.run(["go", "test", "-c", "-overlay", str(mutation_overlay), "-o", str(mutation_binary),
                        "./internal/lspserver"], check=True)
        mutation = subprocess.run([str(mutation_binary), f"-test.run=^{TEST}$", "-test.v", "-test.timeout=30s"],
                                  text=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        args.evidence.with_name(args.evidence.stem + "-negative-control.txt").write_text(mutation.stdout, encoding="utf-8")
        assert mutation.returncode != 0 and "queued behind held background work" in mutation.stdout, mutation.stdout
        evidence["negative_control"] = "detected interactive waiting for held background worker"
        context = multiprocessing.get_context("spawn")
        stop = context.Event()
        ready = context.Queue()
        workers = [context.Process(target=burn, args=(stop, ready)) for _ in range(args.workers)]
        for worker in workers:
            worker.start()
        try:
            evidence["load_worker_pids"] = [ready.get(timeout=30) for _ in workers]
            for number, label in enumerate(("legacy", "admission", "admission", "legacy"), 1):
                command = [str(binaries[label]), "-test.v", f"-test.run=^{TEST}$",
                           f"-test.count={args.count}", "-test.timeout=3m"]
                started = time.monotonic()
                result = subprocess.run(command, text=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
                log = args.evidence.with_name(f"{args.evidence.stem}-{number}-{label}.txt")
                log.write_text(result.stdout, encoding="utf-8")
                failures = re.findall(r"--- FAIL: (\S+)", result.stdout)
                running_at_legacy_deadline = len(re.findall(
                    r"exceeded legacy 1s elapsed guard: interactive=\{Current:1 Maximum:1\} queued=0", result.stdout))
                explained = (label == "legacy" and bool(failures) and
                             all(name == TEST for name in failures) and
                             len(failures) == running_at_legacy_deadline and
                             not any(marker in result.stdout for marker in
                                     ("panic:", "fatal error:", "WARNING: DATA RACE")))
                evidence["rounds"].append({"label": label, "exit_code": result.returncode,
                                           "elapsed_seconds": time.monotonic() - started,
                                           "legacy_running_not_queued_failures": running_at_legacy_deadline,
                                           "log": str(log), "command": command})
                args.evidence.write_text(json.dumps(evidence, indent=2), encoding="utf-8")
                print(json.dumps(evidence["rounds"][-1]), flush=True)
                if result.returncode and not explained:
                    print(result.stdout)
                    raise SystemExit("Unexplained baseline failure or foreground admission regression")
        finally:
            stop.set()
            for worker in workers:
                worker.join(timeout=5)
                if worker.is_alive():
                    worker.terminate()
                    worker.join()
            ready.close()


if __name__ == "__main__":
    main()
