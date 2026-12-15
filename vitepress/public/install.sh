#!/bin/sh
set -eu

action="install"
install_dir="${XLFLOW_INSTALL_DIR:-$HOME/.local/bin}"
owner="${XLFLOW_OWNER:-harumiWeb}"
repo="${XLFLOW_REPO:-xlflow}"
modify_path="1"
tag=""
github_auth="0"

# Keep URL segments and matching rules independent of the user's locale.
export LC_ALL=C

info() {
  printf '[xlflow] %s\n' "$1"
}

fail() {
  printf '[xlflow] ERROR: %s\n' "$1" >&2
  exit 1
}

usage() {
  cat <<'EOF'
Usage: install.sh [options]

Install the xlflow CLI for native Linux, WSL, or macOS development.

Options:
  --install-dir DIR   Install directory (default: $HOME/.local/bin)
  --uninstall         Remove xlflow from the install directory
  --no-modify-path    Do not add the install directory to a shell profile
  --owner OWNER       GitHub owner (default: harumiWeb)
  --repo REPO         GitHub repo (default: xlflow)
  --version TAG       Install an exact release tag (default: latest)
  --github-auth       Authenticate legacy asset lookup on api.github.com
  -h, --help          Show this help

Environment:
  XLFLOW_INSTALL_DIR  Install directory override
  XLFLOW_OWNER        GitHub owner override
  XLFLOW_REPO         GitHub repo override
  GH_TOKEN            Token for --github-auth (preferred)
  GITHUB_TOKEN        Fallback token for --github-auth

Public downloads use GitHub Releases directly. Only a missing standard archive
triggers the same-tag API lookup for legacy asset names.
EOF
}

while [ "$#" -gt 0 ]; do
  case "$1" in
    --install-dir)
      [ "$#" -ge 2 ] || fail "--install-dir requires a value"
      install_dir="$2"
      shift 2
      ;;
    --uninstall)
      action="uninstall"
      shift
      ;;
    --no-modify-path)
      modify_path="0"
      shift
      ;;
    --owner)
      [ "$#" -ge 2 ] || fail "--owner requires a value"
      owner="$2"
      shift 2
      ;;
    --repo)
      [ "$#" -ge 2 ] || fail "--repo requires a value"
      repo="$2"
      shift 2
      ;;
    --version)
      [ "$#" -ge 2 ] || fail "--version requires a tag, for example v0.38.0"
      tag="$2"
      case "$tag" in
        '' | [!a-zA-Z0-9]* | *[!a-zA-Z0-9._-]*) fail "invalid release tag; use an exact tag such as v0.38.0" ;;
      esac
      shift 2
      ;;
    --github-auth)
      github_auth="1"
      shift
      ;;
    -h | --help)
      usage
      exit 0
      ;;
    *)
      fail "unknown option: $1"
      ;;
  esac
done

need_cmd() {
  command -v "$1" >/dev/null 2>&1 || fail "required command not found: $1"
}

without_tokens() (
  unset GH_TOKEN GITHUB_TOKEN
  "$@"
)

write_api_credentials() (
  set +x
  umask 077
  token=${GH_TOKEN:-${GITHUB_TOKEN:-}}
  case "$token" in
    '') fail "--github-auth requires GH_TOKEN or GITHUB_TOKEN for legacy asset lookup" ;;
    *[!a-zA-Z0-9_-]*) fail "the GitHub token contains unsupported characters" ;;
  esac
  if [ "$downloader" = curl ]; then
    printf 'Authorization: Bearer %s\n' "$token" >"$tmp_root/auth"
  else
    printf 'header = Authorization: Bearer %s\n' "$token" >"$tmp_root/auth"
  fi
)

fetch() {
  fetch_url="$1"
  fetch_path="$2"
  fetch_kind=${3:-asset}
  fetch_result=0
  : >"$headers"

  # API URLs are constructed locally. Credentials are read from a private file.
  if [ "$fetch_kind" = api ] && [ "$github_auth" = "1" ]; then
    write_api_credentials || release_recovery
  fi

  if [ "$downloader" = curl ]; then
    set -- -q -fsS --proto '=https' -A xlflow-install-script -D "$headers" -o "$fetch_path"
    if [ "$fetch_kind" = api ]; then
      set -- "$@" -H 'Accept: application/vnd.github+json'
      if [ "$github_auth" = "1" ]; then
        set -- "$@" -H "@$tmp_root/auth"
      fi
    else
      set -- "$@" -L
    fi
    without_tokens curl "$@" "$fetch_url" 2>/dev/null || fetch_result=$?
  else
    set -- --no-verbose --server-response --user-agent=xlflow-install-script -O "$fetch_path"
    if [ "$fetch_kind" = api ]; then
      set -- "$@" --max-redirect=0 --header='Accept: application/vnd.github+json'
      if [ "$github_auth" = "1" ]; then
        set -- "$@" --config="$tmp_root/auth"
      else
        set -- "$@" --no-config
      fi
    else
      set -- "$@" --no-config
    fi
    without_tokens wget "$@" "$fetch_url" 2>"$headers" || fetch_result=$?
  fi
  if [ "$fetch_kind" = api ] && [ "$github_auth" = "1" ]; then
    rm -f "$tmp_root/auth"
  fi

  http_status=$(awk '
    { sub(/\r$/, "") }
    $1 ~ /^HTTP\/[0-9.]+$/ && $2 ~ /^[0-9][0-9][0-9]$/ { status = $2 }
    END { print status }
  ' "$headers")
  [ "$fetch_result" = "0" ] && [ "$http_status" = "200" ]
}

tag_from_archive_redirect() {
  awk -v base="$release_root/download/" -v name="$archive_name" '
    { sub(/\r$/, "") }
    $1 ~ /^HTTP\/[0-9.]+$/ { redirect = ($2 ~ /^30[12378]$/) }
    redirect && tolower($1) == "location:" {
      url = $2
      if (substr(url, 1, 1) == "/") url = "https://github.com" url
      if (tolower(substr(url, 1, length(base))) != tolower(base)) exit
      rest = substr(url, length(base) + 1)
      if (split(rest, parts, "/") == 2 && parts[1] ~ /^[a-zA-Z0-9][a-zA-Z0-9._-]*$/ && parts[2] == name) {
        print parts[1]
      }
      exit
    }
  ' "$headers"
}

select_legacy_archive_name() {
  awk -v base="$release_root/download/" -v tag="$tag" -v standard="$standard_archive" '
    {
      line = $0
      while (match(line, /"browser_download_url"[[:space:]]*:[[:space:]]*"[^"]+"/)) {
        field = substr(line, RSTART, RLENGTH)
        line = substr(line, RSTART + RLENGTH)
        split(field, quoted, "\"")
        url = quoted[4]
        rest = substr(url, length(base) + 1)
        name = substr(rest, length(tag) + 2)
        if (tolower(substr(url, 1, length(base))) == tolower(base) &&
            substr(rest, 1, length(tag) + 1) == tag "/" &&
            name ~ /^[a-zA-Z0-9][a-zA-Z0-9._-]*\.tar\.gz$/ &&
            tolower(name) ~ /linux.*(x86_64|amd64)/ && name != standard) {
          print name
          exit
        }
      }
    }
  ' "$tmp_root/release.json"
}

download_failure() {
  case "$http_status" in
    403 | 429) reason="HTTP $http_status (access denied or rate limited)" ;;
    404) reason="HTTP 404 (asset or release not found)" ;;
    '') reason="no HTTP response (downloader exit $fetch_result)" ;;
    *) reason="HTTP $http_status (downloader exit $fetch_result)" ;;
  esac
  printf '[xlflow] ERROR: %s for %s (release %s)\n' "$reason" "$1" "${tag:-latest, tag unresolved}" >&2
  case "$fetch_kind:$http_status:$github_auth" in
    api:403:0 | api:429:0)
      printf '%s\n' 'To retry legacy asset lookup with authentication, set GH_TOKEN or GITHUB_TOKEN and add --github-auth.' >&2
      ;;
  esac
  release_recovery
}

release_recovery() {
  retry_tag=${tag:-TAG}
  printf '%s\n' \
    "Release page: $release_url" \
    "Archive: $download_root/$archive_name" \
    "Checksums: $download_root/$checksum_name" \
    "Older releases: $download_root/checksums.txt (only if the platform manifest is missing)" \
    "For manual installation, download the archive and checksum file from one tag. Run sha256sum $archive_name and compare the hash with the exact filename entry before extracting." \
    "Retry with: sh install-xlflow.sh --version $retry_tag" >&2
  if [ -z "$tag" ]; then
    printf '%s\n' 'Replace TAG with an exact tag from the release page.' >&2
  fi
  printf '%s\n' 'Repeat any custom installer options on retry.' >&2
  exit 1
}

verify_checksum() {
  checksums_path="$tmp_root/checksums"
  checksums_url="$download_root/$checksum_name"
  if ! fetch "$checksums_url" "$checksums_path"; then
    [ "$http_status" = "404" ] || download_failure "$checksums_url"
    checksums_url="$download_root/checksums.txt"
    fetch "$checksums_url" "$checksums_path" || download_failure "$checksums_url"
  fi

  expected=$(awk -v name="$archive_name" '
    { sub(/\r$/, "") }
    $2 == name || $2 == "*" name { count++; hash = $1 }
    END {
      if (count == 1 && length(hash) == 64 && hash ~ /^[[:xdigit:]]+$/) print tolower(hash)
    }
  ' "$checksums_path")
  [ -n "$expected" ] || fail "missing or invalid SHA-256 entry for $archive_name in $checksums_url"

  if command -v sha256sum >/dev/null 2>&1; then
    actual=$(sha256sum <"$archive_path")
  elif command -v shasum >/dev/null 2>&1; then
    actual=$(shasum -a 256 <"$archive_path")
  else
    fail "sha256sum or shasum is required for checksum verification"
  fi

  [ "${actual%% *}" = "$expected" ] || fail "checksum verification failed for $archive_name against $checksums_url"
  info "Verified checksum for $archive_name"
}

profile_file() {
  shell_name=$(basename "${SHELL:-sh}")
  case "$shell_name" in
    zsh)
      printf '%s\n' "$HOME/.zshrc"
      ;;
    bash)
      printf '%s\n' "$HOME/.bashrc"
      ;;
    *)
      printf '%s\n' "$HOME/.profile"
      ;;
  esac
}

path_entry_expr() {
  case "$install_dir" in
    "$HOME"/*)
      suffix=${install_dir#"$HOME"/}
      printf '$HOME/%s\n' "$suffix"
      ;;
    *)
      printf '%s\n' "$install_dir"
      ;;
  esac
}

ensure_path_profile() {
  [ "$modify_path" = "1" ] || return 0

  case ":$PATH:" in
    *":$install_dir:"*) return 0 ;;
  esac

  profile=$(profile_file)
  entry=$(path_entry_expr)

  touch "$profile"
  if grep -q '>>> xlflow installer >>>' "$profile"; then
    info "PATH block already exists in $profile"
    return 0
  fi

  {
    printf '\n# >>> xlflow installer >>>\n'
    printf 'export PATH="%s:$PATH"\n' "$entry"
    printf '# <<< xlflow installer <<<\n'
  } >>"$profile"

  info "Added $install_dir to PATH in $profile"
  info "Open a new shell or run: export PATH=\"$install_dir:\$PATH\""
}

remove_path_profile() {
  profile=$(profile_file)
  [ -f "$profile" ] || return 0
  tmp_file=$(mktemp)
  sed '/# >>> xlflow installer >>>/,/# <<< xlflow installer <<</d' "$profile" >"$tmp_file"
  if ! cmp -s "$profile" "$tmp_file"; then
    mv "$tmp_file" "$profile"
    info "Removed xlflow PATH block from $profile"
  else
    rm -f "$tmp_file"
  fi
}

install_xlflow() {
  # Select before downloading or changing the installation. Do not infer Mac
  # architecture from shell paths or choose a Linux/Windows fallback asset.
  case "$(uname -s):$(uname -m)" in
    Linux:x86_64 | Linux:amd64) platform=linux; archivearch=x86_64 ;;
    Darwin:arm64 | Darwin:aarch64) platform=darwin; archivearch=arm64 ;;
    Darwin:x86_64 | Darwin:amd64) platform=darwin; archivearch=x86_64 ;;
    *) fail "unsupported OS/architecture; supported: Linux x86_64, macOS arm64 or x86_64" ;;
  esac
  checksum_name="checksums-$platform.txt"
  need_cmd tar
  need_cmd sed
  need_cmd grep
  need_cmd awk
  need_cmd find
  need_cmd mktemp

  case "$owner" in
    *[!a-zA-Z0-9-]*) fail "invalid GitHub owner" ;;
  esac
  case "$repo" in
    . | .. | *[!a-zA-Z0-9._-]*) fail "invalid GitHub repo" ;;
  esac
  if command -v curl >/dev/null 2>&1; then
    downloader=curl
  elif command -v wget >/dev/null 2>&1; then
    downloader=wget
  else
    fail "curl or wget is required"
  fi

  release_root="https://github.com/$owner/$repo/releases"
  release_url="$release_root/latest"
  download_root="$release_root/latest/download"
  tmp_root=$(mktemp -d)

  cleanup() {
    rm -rf "$tmp_root"
    if [ -n "${staged_install:-}" ]; then
      rm -f "$staged_install"
    fi
  }
  trap cleanup EXIT
  trap 'exit 1' INT TERM

  headers="$tmp_root/headers"
  standard_archive="xlflow_${platform}_${archivearch}.tar.gz"
  archive_name="$standard_archive"
  archive_path="$tmp_root/xlflow.tar.gz"
  extract_dir="$tmp_root/extract"

  if [ -n "$tag" ]; then
    download_root="$release_root/download/$tag"
  fi
  archive_url="$download_root/$archive_name"
  info "Downloading $archive_url"
  archive_received=0
  if fetch "$archive_url" "$archive_path"; then
    archive_received=1
  fi

  # The asset CDN URL does not contain the release tag. Read the GitHub
  # redirect before any other request, including on a missing archive.
  if [ -z "$tag" ]; then
    tag=$(tag_from_archive_redirect)
    if [ -z "$tag" ]; then
      [ "$archive_received" = "1" ] || download_failure "$archive_url"
      printf '%s\n' '[xlflow] ERROR: could not resolve the release tag from the latest archive redirect' >&2
      release_recovery
    fi
  fi
  release_url="$release_root/tag/$tag"
  download_root="$release_root/download/$tag"

  if [ "$archive_received" = "0" ]; then
    [ "$http_status" = "404" ] || download_failure "$archive_url"
    [ "$platform" = "linux" ] || download_failure "$archive_url"
    api_url="https://api.github.com/repos/$owner/$repo/releases/tags/$tag"
    info "Standard archive missing for $tag. Looking up legacy assets."
    fetch "$api_url" "$tmp_root/release.json" api || download_failure "$api_url"
    legacy_archive=$(select_legacy_archive_name)
    if [ -z "$legacy_archive" ]; then
      http_status=404
      download_failure "$download_root/$archive_name"
    fi
    archive_name="$legacy_archive"
    archive_url="$download_root/$archive_name"
    info "Downloading $archive_url"
    fetch "$archive_url" "$archive_path" || download_failure "$archive_url"
  fi
  verify_checksum

  info "Extracting archive"
  mkdir -p "$extract_dir"
  tar -xzf "$archive_path" -C "$extract_dir"

  xlflow_bin=$(find "$extract_dir" -type f -name xlflow -perm -u+x | head -n 1)
  if [ -z "$xlflow_bin" ]; then
    xlflow_bin=$(find "$extract_dir" -type f -name xlflow | head -n 1)
  fi
  [ -n "$xlflow_bin" ] || fail "downloaded archive did not contain xlflow"

  info "Installing to $install_dir"
  mkdir -p "$install_dir"
  staged_install=$(mktemp "$install_dir/.xlflow-install.XXXXXXXX")
  cp "$xlflow_bin" "$staged_install"
  chmod 0755 "$staged_install"
  info "Verifying candidate before replacing installation"
  without_tokens "$staged_install" version
  mv -f "$staged_install" "$install_dir/xlflow"
  staged_install=""
  ensure_path_profile

  info "Install complete."
  info "Saved-workbook setup: https://harumiweb.github.io/xlflow/guides/linux-saved-workbook"
  info "Local file workflows are ready. Windows Excel delegation is available only from WSL: xlflow doctor --wsl --json"
  if [ "$platform" = "darwin" ]; then
    info "Darwin artifacts have an ad-hoc signature, without Developer ID notarization. Respect Gatekeeper warnings; do not disable system protections."
  fi
  info "Release source: $release_url"
}

uninstall_xlflow() {
  if [ -f "$install_dir/xlflow" ]; then
    rm -f "$install_dir/xlflow"
    info "Removed $install_dir/xlflow"
  else
    info "No xlflow binary found at $install_dir/xlflow"
  fi
  remove_path_profile
  info "Uninstall complete."
}

case "$action" in
  install)
    install_xlflow
    ;;
  uninstall)
    uninstall_xlflow
    ;;
  *)
    fail "unsupported action: $action"
    ;;
esac
