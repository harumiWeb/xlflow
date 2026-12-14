#!/bin/sh
# Native CGO builds only: each runner executes the archive it produces.
set -eu
[ "$(uname -s)" = Darwin ] || { echo 'Darwin runner required' >&2; exit 1; }
case "$(uname -m)" in
  arm64) goarch=arm64; archivearch=arm64 ;;
  x86_64) goarch=amd64; archivearch=x86_64 ;;
  *) echo 'Unsupported Darwin architecture' >&2; exit 1 ;;
esac
version=${1:-dev}
commit=$(git rev-parse HEAD)
build_date=$(date -u +%Y-%m-%dT%H:%M:%SZ)
out=${2:-dist}
mkdir -p "$out"
stage=$(mktemp -d)
trap 'rm -rf "$stage"' EXIT
export CGO_ENABLED=1 CC=clang GOOS=darwin GOARCH=$goarch
# macOS 15 is the oldest native CI image used for both architectures.
export MACOSX_DEPLOYMENT_TARGET=15.0
go mod verify
go build -trimpath -ldflags "-s -w -X main.version=$version -X main.commit=$commit -X main.date=$build_date" -o "$stage/xlflow" ./cmd/xlflow
# Ad-hoc integrity signature only, never a Developer ID or notarization claim.
codesign --force --sign - "$stage/xlflow"
codesign --verify --strict "$stage/xlflow"
otool -L "$stage/xlflow" > "$out/dependencies-darwin-$archivearch.txt"
if tail -n +2 "$out/dependencies-darwin-$archivearch.txt" | grep -vE '^[[:space:]]+(/usr/lib/|/System/Library/)'; then
  echo 'Non-system dynamic dependency in Darwin binary' >&2
  exit 1
fi
"$stage/xlflow" version --json
"$stage/xlflow" capabilities --json
cp LICENSE README.md "$stage/"
archive=xlflow_darwin_$archivearch.tar.gz
tar -czf "$out/$archive" -C "$stage" xlflow LICENSE README.md
(cd "$out" && shasum -a 256 "$archive" > "checksums-darwin-$archivearch.txt")
{
  uname -a
  go version
  clang --version
  printf 'source_commit=%s\nnative_arch=%s\n' "$commit" "$goarch"
  shasum -a 256 "$stage/xlflow" "$out/$archive"
} > "$out/evidence-darwin-$archivearch.txt"
