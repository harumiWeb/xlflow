#!/usr/bin/env bash
set -euo pipefail

publisher="$(cd "$(dirname "$0")" && pwd)/publish-windows-package.sh"
work="$(mktemp -d)"
trap 'rm -rf -- "$work"' EXIT

export REAL_GIT="$(command -v git)"
export GIT_CONFIG_NOSYSTEM=1 GIT_CONFIG_GLOBAL="$work/gitconfig"
# The Git fixture must remain offline even if a URL rewrite stops matching.
export GIT_ALLOW_PROTOCOL=file
unset GIT_CONFIG_COUNT GIT_CONFIG_PARAMETERS
mkdir "$work/bin"
cd "$work"

seed_repository() {
  local repository="$1" branch="$2"
  git init -q --bare --initial-branch="$branch" "$repository.git"
  git --git-dir="$repository.git" config uploadpack.allowFilter true
  git init -q --initial-branch="$branch" "$repository"
  git -C "$repository" -c user.name=Test -c user.email=test@example.invalid commit -q --allow-empty -m Seed
  git -C "$repository" push -q "$work/$repository.git" "$branch"
  git config --global "url.file://$work/$repository.git.insteadOf" "https://github.com/harumiWeb/$repository.git"
}

seed_repository winget-pkgs master
seed_repository scoop-bucket main
export STALE_HELPER_LOG="$work/stale-helper-used"
git config --global credential.https://github.com.helper '!f() { touch "$STALE_HELPER_LOG"; }; f'

cat > "$work/bin/gh" <<'EOF'
#!/usr/bin/env bash
set -euo pipefail
case "$GH_TOKEN" in
  fake-winget) repository=winget-pkgs; branch=master ;;
  fake-scoop) repository=scoop-bucket; branch=main ;;
  *) exit 90 ;;
esac
case "$*" in
  "api repos/harumiWeb/$repository --jq .default_branch") printf '%s\n' "$branch" ;;
  'auth git-credential get')
    request="$(cat)"
    [[ "$request" == *'host=github.com'* ]]
    printf 'username=fake-user\npassword=%s\n' "$GH_TOKEN"
    ;;
  'auth git-credential store'|'auth git-credential erase') cat >/dev/null ;;
  *) exit 91 ;;
esac
EOF

cat > "$work/bin/git" <<'EOF'
#!/usr/bin/env bash
set -euo pipefail
if [[ "$1" == push ]]; then
  remote="$("$REAL_GIT" remote get-url --push origin)"
  case "$remote $*" in
    'file://'*'/winget-pkgs.git push origin HEAD:refs/heads/xlflow-0.39.0') token=fake-winget ;;
    'file://'*'/scoop-bucket.git push origin HEAD:refs/heads/main') token=fake-scoop ;;
    *) exit 92 ;;
  esac
  [[ "$GIT_TERMINAL_PROMPT" == 0 ]]
  # Exercise Git's helper chain before simulating the remote's push decision.
  credential="$(printf 'protocol=https\nhost=github.com\n\n' | "$REAL_GIT" credential fill)"
  [[ "$credential" == *"password=$token"* ]]
  if [[ "$token" == fake-winget && "${DENY_WINGET_PUSH:-}" == 1 ]]; then
    echo 'remote: Permission to harumiWeb/winget-pkgs.git denied to harumiWeb.' >&2
    echo 'fatal: The requested URL returned error: 403' >&2
    exit 128
  fi
fi
exec "$REAL_GIT" "$@"
EOF
chmod +x "$work/bin/gh" "$work/bin/git"
export PATH="$work/bin:$PATH"

export GITHUB_REF_NAME=v0.39.0
winget_dir=manifests/h/HarumiWeb/Xlflow/0.39.0
mkdir -p "artifact/winget/$winget_dir" artifact/scoop/bucket
for file in HarumiWeb.Xlflow{,.installer,.locale.en-US}.yaml; do
  printf 'Fixture: %s\n' "$file" > "artifact/winget/$winget_dir/$file"
done
printf '{"version":"0.39.0"}\n' > artifact/scoop/bucket/xlflow.json

status=0
GH_TOKEN=fake-winget DENY_WINGET_PUSH=1 bash "$publisher" winget artifact > denied.log 2>&1 || status=$?
test "$status" -eq 128
grep -Fq '3 files changed' denied.log
grep -Fq 'The requested URL returned error: 403' denied.log
grep -Fq 'Failed to push to harumiWeb/winget-pkgs (refs/heads/xlflow-0.39.0) using WINGET_GITHUB_TOKEN' denied.log
if git --git-dir=winget-pkgs.git show-ref --verify --quiet refs/heads/xlflow-0.39.0; then
  echo 'The denied push unexpectedly created a branch.' >&2
  exit 1
fi

GH_TOKEN=fake-scoop DENY_WINGET_PUSH=1 bash "$publisher" scoop artifact
git --git-dir=scoop-bucket.git show main:bucket/xlflow.json | cmp - artifact/scoop/bucket/xlflow.json
GH_TOKEN=fake-winget bash "$publisher" winget artifact
first_commit="$(git --git-dir=winget-pkgs.git rev-parse refs/heads/xlflow-0.39.0)"
for file in "artifact/winget/$winget_dir/"*; do
  git --git-dir=winget-pkgs.git show "$first_commit:$winget_dir/${file##*/}" | cmp - "$file"
done
GH_TOKEN=fake-winget bash "$publisher" winget artifact
test "$first_commit" = "$(git --git-dir=winget-pkgs.git rev-parse refs/heads/xlflow-0.39.0)"
test ! -e "$STALE_HELPER_LOG"
echo 'Windows package publishing checks passed.'
