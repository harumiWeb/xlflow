#!/bin/sh
# Build/link evidence only; never execute the arm64 target on an Intel Mac.
set -eu
[ "$(uname -s)" = Darwin ] && [ "$(uname -m)" = x86_64 ] || {
  echo 'Intel Darwin host with Apple SDK required for cross-build' >&2
  exit 1
}
sh scripts/release/archive-darwin.sh arm64 cross-build "${1:-dev}" "${2:-dist-cross}"
