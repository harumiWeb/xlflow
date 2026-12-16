#!/bin/sh
# Shared Apple SDK compile/package mechanics; native acceptance is separate.
set -eu
arch=$1
mode=$2
version=$3
out=$4
case "$arch" in
  arm64) goarch=arm64 ;;
  x86_64) goarch=amd64 ;;
  *) echo 'Unsupported Darwin target' >&2; exit 1 ;;
esac
commit=$(git rev-parse HEAD)
build_date=$(date -u +%Y-%m-%dT%H:%M:%SZ)
sdk=$(xcrun --sdk macosx --show-sdk-path)
clang=$(xcrun --sdk macosx --find clang)
mkdir -p "$out"
stage=$(mktemp -d)
trap 'rm -rf "$stage"' EXIT
export CGO_ENABLED=1 GOOS=darwin GOARCH=$goarch
export CC="$clang -arch $arch -isysroot $sdk"
export CGO_CFLAGS="-arch $arch -isysroot $sdk -mmacosx-version-min=15.0"
export CGO_LDFLAGS="-arch $arch -isysroot $sdk -mmacosx-version-min=15.0"
export MACOSX_DEPLOYMENT_TARGET=15.0
go mod verify
go build ./...
go build -trimpath -ldflags "-s -w -X main.version=$version -X main.commit=$commit -X main.date=$build_date" -o "$stage/xlflow" ./cmd/xlflow
codesign --force --sign - "$stage/xlflow"
codesign --verify --strict "$stage/xlflow"
otool -L "$stage/xlflow" > "$out/dependencies-darwin-$arch.txt"
if [ "$mode" = native ]; then
  "$stage/xlflow" version --json
  "$stage/xlflow" capabilities --json
fi
cp LICENSE README.md "$stage/"
archive=xlflow_darwin_$arch.tar.gz
tar -czf "$out/$archive" -C "$stage" xlflow LICENSE README.md
(cd "$out" && shasum -a 256 "$archive" > "checksums-darwin-$arch.txt")
python3 scripts/release/darwin-evidence.py record "$out" "$stage/xlflow" "$arch" "$mode" "$version"
