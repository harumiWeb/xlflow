"""Fail closed on the exact set of required GitHub Actions job results."""
import argparse
import json
import os


def check(needs, required):
    if set(needs) != set(required):
        raise ValueError("missing or unexpected required jobs")
    failed = {job: needs[job].get("result", "unknown") for job in required
              if needs[job].get("result") != "success"}
    if failed:
        raise ValueError(f"acceptance incomplete (failure/cancelled/skipped/unknown): {failed}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("required", nargs="+")
    args = parser.parse_args()
    try:
        check(json.loads(os.environ["GATE_NEEDS"]), args.required)
    except (KeyError, ValueError, TypeError, AttributeError) as error:
        raise SystemExit(str(error)) from error
    print("All required jobs succeeded; no skipped or infrastructure failure was accepted.")
