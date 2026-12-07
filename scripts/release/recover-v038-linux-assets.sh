#!/usr/bin/env bash
set -euo pipefail

readonly repo=harumiWeb/xlflow
readonly tag=v0.38.0
readonly source_sha=b78ef7b0dc4fbac060aebcbe6f8fc626442e588e
readonly release_id=472395618
readonly archive=xlflow_linux_x86_64.tar.gz
readonly sbom="$archive.sbom.json"
readonly checksums=checksums-linux.txt
readonly evidence=xlflow-linux-source.json
readonly -a assets=("$archive" "$sbom" "$checksums")

die() {
  echo "$*" >&2
  exit 1
}

verify_payload() {
  local file computed
  for file in "${assets[@]}"; do
    [[ -s "$file" && -f "$file" && ! -L "$file" ]] || die "Missing or invalid asset: $file"
  done
  computed=$(sha256sum -- "$archive" "$sbom")
  diff -u "$checksums" <(printf '%s\n' "$computed")
  jq -e --arg module "github.com/$repo" '
    .spdxVersion == "SPDX-2.3" and .SPDXID == "SPDXRef-DOCUMENT" and
    any(.packages[]; .name == $module)
  ' "$sbom" >/dev/null
}

smoke_archive() {
  local extract version
  extract=$(mktemp -d "${RUNNER_TEMP:-/tmp}/xlflow-linux-smoke.XXXXXXXX")
  tar -xzf "$archive" -C "$extract" -- LICENSE README.md xlflow
  test -s "$extract/LICENSE" && test -s "$extract/README.md" || die 'Missing archive documentation'
  "$extract/xlflow" --help
  version=$("$extract/xlflow" version)
  printf '%s\n' "$version"
  awk -v version="${tag#v}" -v commit="$source_sha" '
    $1 == "Version:" && $2 == version { version_ok = 1 }
    $1 == "Commit:" && $2 == commit { commit_ok = 1 }
    END { exit !(version_ok && commit_ok) }
  ' <<< "$version" || die 'Unexpected version or commit in the archived binary'
}

source_evidence() {
  jq -n --arg repository "https://github.com/$repo" --arg ref "refs/tags/$tag" --arg commit "$1" \
    '{$repository, $ref, $commit}'
}

verify_provenance() {
  local workflow_sha=${1:-} expected statement
  [[ $# == 1 && "$workflow_sha" =~ ^[0-9a-f]{40}$ ]] || die 'Expected the trusted recovery workflow commit SHA'
  jq -es --slurpfile expected <(source_evidence "$source_sha") '. == $expected' \
    "$evidence" >/dev/null || die 'Source evidence does not identify the original v0.38.0 tag commit'
  expected=$(sha256sum -- "${assets[@]}" "$evidence" | jq -Rn '
    [inputs | capture("^(?<sha256>[a-f0-9]{64})  (?<name>.+)$") | {name, digest: {sha256}}] | sort_by(.name)
  ')
  statement=$(gh attestation verify "$evidence" --repo "$repo" \
    --signer-workflow "$repo/.github/workflows/recover-v038-linux-assets.yml" \
    --signer-digest "$workflow_sha" --source-ref refs/heads/main --deny-self-hosted-runners \
    --predicate-type https://slsa.dev/provenance/v1 --format json)
  jq -e --argjson expected "$expected" '
    any(.[]; (.verificationResult.statement.subject | sort_by(.name)) == $expected)
  ' <<< "$statement" >/dev/null || die 'No verified statement binds the tag evidence and all three Linux asset digests'
  echo 'Verified standard GitHub provenance and signed exact-tag evidence for all three Linux assets'
}

# Verify the entire allowlist before writing anything. A failed API request,
# incomplete upload, or missing digest is a conflict, never absence.
read_release() {
  local tag_ref release
  tag_ref=$(gh api "repos/$repo/git/ref/tags/$tag")
  jq -e --arg sha "$source_sha" --arg ref "refs/tags/$tag" \
    '.ref == $ref and .object.type == "commit" and .object.sha == $sha' \
    <<< "$tag_ref" >/dev/null || die 'Remote release tag differs from the original commit'
  release=$(gh api "repos/$repo/releases/tags/$tag")
  jq -e --argjson id "$release_id" --arg tag "$tag" \
    '.id == $id and .tag_name == $tag and .draft == false and .prerelease == false and .immutable == false' \
    <<< "$release" >/dev/null || die 'Expected the original editable public release'
  gh api --paginate --slurp "repos/$repo/releases/$release_id/assets?per_page=100" | jq -e 'add | arrays'
}

require_asset() {
  local release_assets=$1 name=$2 digest=$3
  jq -e --arg name "$name" --arg digest "$digest" '
    map(select(.name == $name)) | length == 1 and .[0].state == "uploaded" and .[0].digest == $digest
  ' <<< "$release_assets" >/dev/null || die "Conflicting or missing asset: $name (expected $digest)"
}

plan_uploads() {
  local release_assets=$1 file hash
  missing=()
  require_asset "$release_assets" checksums.txt sha256:10af17ed2d34e7b9373f8ceac1dfd1a547ce939c1545eed4c1517c28a495cc17
  require_asset "$release_assets" xlflow_windows_x86_64.zip sha256:7b1c2c8f600dcaaed44a5aee20efec3a11250eebf54a184ec40a4fa06debdfaa
  require_asset "$release_assets" xlflow_windows_x86_64.zip.sbom.json sha256:6f5934ca1820a9a973db4f6c7c5a2d1e596cd397d3efeff6a5439e92f2538d67

  for file in "${assets[@]}"; do
    hash=$(sha256sum -- "$file")
    if jq -e --arg name "$file" 'any(.[]; .name == $name)' <<< "$release_assets" >/dev/null; then
      require_asset "$release_assets" "$file" "sha256:${hash%% *}"
      printf 'Already present with matching SHA-256: %s\n' "$file"
    else
      printf 'Missing: %s (sha256:%s)\n' "$file" "${hash%% *}"
      missing+=("$file")
    fi
  done
}

upload_missing() {
  local file
  for file in "${missing[@]}"; do
    printf 'Uploading %s\n' "$file"
    # POST to the original release ID. GitHub rejects a duplicate name rather than replacing it.
    curl --disable --fail-with-body --silent --show-error --max-time 120 \
      --header "Authorization: Bearer $GH_TOKEN" \
      --header 'Content-Type: application/octet-stream' \
      --data-binary "@$file" \
      "https://uploads.github.com/repos/$repo/releases/$release_id/assets?name=$file"
    printf '\n'
  done
}

verify_payload
case ${1:-} in
  verify)
    smoke_archive
    ;;
  record-source)
    checkout_sha=$(git -C .. rev-parse HEAD)
    [[ "$checkout_sha" == "$source_sha" && "$(git -C .. rev-parse "refs/tags/$tag^{commit}")" == "$source_sha" ]] || die 'Source checkout differs from the original v0.38.0 tag commit'
    source_evidence "$checkout_sha"
    ;;
  verify-provenance)
    shift
    verify_provenance "$@"
    ;;
  plan|publish)
    [[ "${GITHUB_REPOSITORY:-}" == "$repo" && "${GITHUB_REF:-}" == refs/heads/main ]] || die 'Invalid workflow repository or ref'
    : "${GH_TOKEN:?Repository workflow token is required}"
    release_assets=$(read_release)
    plan_uploads "$release_assets"
    if [[ "$1" == publish && ${#missing[@]} -gt 0 ]]; then
      upload_missing
      release_assets=$(read_release)
      plan_uploads "$release_assets"
      [[ ${#missing[@]} -eq 0 ]] || die 'Some assets are still missing after upload'
    fi
    ;;
  *) die 'Usage: recover-v038-linux-assets.sh verify|record-source|verify-provenance WORKFLOW_SHA|plan|publish' ;;
esac
