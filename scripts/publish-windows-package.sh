#!/usr/bin/env bash
set -euo pipefail

tag="${GITHUB_REF_NAME:?Release tag is required}"
manifest_root="$(cd "$2" && pwd)"

case "$1" in
  scoop)
    repository=harumiWeb/scoop-bucket
    branch=main
    manifest_dir=bucket
    files=(xlflow.json)
    message="Scoop update for xlflow version $tag"
    author="github-actions[bot]"
    email="41898282+github-actions[bot]@users.noreply.github.com"
    secret=SCOOP_BUCKET_GITHUB_TOKEN
    ;;
  winget)
    if [[ "${tag%%+*}" == *-* ]]; then
      echo "WinGet publishing is skipped for prerelease $tag"
      exit 0
    fi
    repository=harumiWeb/winget-pkgs
    branch="xlflow-${tag#v}"
    manifest_dir="manifests/h/HarumiWeb/Xlflow/${tag#v}"
    files=(HarumiWeb.Xlflow.yaml HarumiWeb.Xlflow.installer.yaml HarumiWeb.Xlflow.locale.en-US.yaml)
    message="HarumiWeb.Xlflow: $tag"
    author=goreleaserbot
    email=bot@goreleaser.com
    secret=WINGET_GITHUB_TOKEN
    ;;
  *)
    echo "Unknown package channel: $1" >&2
    exit 1
    ;;
esac

if [[ -z "${GH_TOKEN:-}" ]]; then
  echo "::error::Missing Actions secret $secret for $repository"
  exit 1
fi

source_dir="$manifest_root/$1/$manifest_dir"
for file in "${files[@]}"; do
  if [[ ! -s "$source_dir/$file" ]]; then
    echo "::error::Missing generated $1 manifest: $manifest_dir/$file"
    exit 1
  fi
done

# Check authentication explicitly. Anonymous Git reads of a public repo can succeed.
if ! default_branch="$(gh api "repos/$repository" --jq .default_branch)"; then
  echo "::error::GitHub rejected access to $repository with $secret. Check the API error above and the credential's repository access."
  exit 1
fi

remote="https://github.com/$repository.git"
export GIT_TERMINAL_PROMPT=0
export GIT_CONFIG_COUNT=2
export GIT_CONFIG_KEY_0=credential.https://github.com.helper
export GIT_CONFIG_VALUE_0=
export GIT_CONFIG_KEY_1=credential.https://github.com.helper
export GIT_CONFIG_VALUE_1='!gh auth git-credential'

base="$branch"
if [[ "$1" == winget ]]; then
  if git ls-remote --exit-code "$remote" "refs/heads/$branch" >/dev/null; then
    :
  elif [[ $? == 2 ]]; then
    base="$default_branch"
  else
    exit 1
  fi
fi

work="$(mktemp -d)"
trap 'rm -rf -- "$work"' EXIT
git clone --depth=1 --filter=blob:none --sparse --branch "$base" "$remote" "$work"
cd "$work"
git sparse-checkout set "$manifest_dir"
mkdir -p "$manifest_dir"
for file in "${files[@]}"; do
  cp "$source_dir/$file" "$manifest_dir/$file"
  git add --chmod=-x -- "$manifest_dir/$file"
done

if ! git diff --cached --quiet; then
  git -c user.name="$author" -c user.email="$email" commit -m "$message"
fi
git push origin "HEAD:refs/heads/$branch" || {
  status=$?
  echo "::error::Failed to push to $repository (refs/heads/$branch) using $secret. For permission errors, check the credential's repository access, Contents write permission, and rules for the target branch." >&2
  exit "$status"
}
