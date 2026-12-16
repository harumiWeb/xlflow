#!/bin/sh
# Native candidates only. Cross-builds have a separate, non-executing entrypoint.
set -eu
[ "$(uname -s)" = Darwin ] || { echo 'Darwin runner required' >&2; exit 1; }
case "$(uname -m)" in
  arm64) arch=arm64 ;;
  x86_64) arch=x86_64 ;;
  *) echo 'Unsupported Darwin architecture' >&2; exit 1 ;;
esac
sh scripts/release/archive-darwin.sh "$arch" native "${1:-dev}" "${2:-dist}"
