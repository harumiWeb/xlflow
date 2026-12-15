"""Exercise the POSIX installer with deterministic curl and GNU Wget responses."""

import hashlib
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tarfile
import tempfile
import unittest


INSTALLER = Path(__file__).resolve().parents[1] / "vitepress/public/install.sh"
RELEASES = "https://github.com/ExampleOrg/example-cli/releases"
TAG = "v0.38.0"
LATEST = f"{RELEASES}/latest/download"
PINNED = f"{RELEASES}/download/{TAG}"
API = f"https://api.github.com/repos/ExampleOrg/example-cli/releases/tags/{TAG}"
CDN = "https://release-assets.githubusercontent.com/fixture"
ARCHIVE = "xlflow_linux_x86_64.tar.gz"
LEGACY = "xlflow-linux-amd64.tar.gz"
CHECKSUM = "checksums-linux.txt"
FALLBACK_CHECKSUM = "checksums.txt"
PRIMARY_TOKEN = "fake_gh_token"
SECONDARY_TOKEN = "fake_github_token"

DOWNLOADER = r'''
import json
import os
from pathlib import Path
import sys

kind = Path(sys.argv[0]).name
options = sys.argv[1:-1]
url = sys.argv[-1]
fixture = Path(os.environ["INSTALLER_FIXTURE"])
routes = json.loads((fixture / "routes.json").read_text())
with (fixture / "requests").open("a") as log:
    log.write(url + "\n")

assert "GH_TOKEN" not in os.environ and "GITHUB_TOKEN" not in os.environ
assert not any("fake_" in option for option in options), options
assert url.startswith("https://")
api = url.startswith("https://api.github.com/")
if kind == "curl":
    assert options[0] == "-q"
    assert ("-L" in options) == (not api)
    assert options[options.index("--proto") + 1] == "=https"
    auth = [option[1:] for option in options if option.startswith("@")]
else:
    assert ("--max-redirect=0" in options) == api
    auth = [option.split("=", 1)[1] for option in options if option.startswith("--config=")]
    assert ("--no-config" in options) == (not auth)

route = routes.pop(0)
assert url == route["url"], (url, route["url"])
(fixture / "routes.json").write_text(json.dumps(routes))
if route["token"]:
    assert api and len(auth) == 1
    auth_file = Path(auth[0])
    assert auth_file.stat().st_mode & 0o077 == 0
    prefix = "header = " if kind == "wget" else ""
    assert auth_file.read_text() == prefix + "Authorization: Bearer " + route["token"] + "\n"
else:
    assert not auth, options

headers = ""
for status, location in route["responses"]:
    if kind == "curl":
        headers += f"HTTP/2 {status}\r\n"
        if location:
            headers += f"location: {location}\r\n"
        headers += "\r\n"
    else:
        headers += f"  HTTP/1.1 {status} status\n"
        if location:
            headers += f"  Location: {location}\n"
if kind == "curl":
    Path(options[options.index("-D") + 1]).write_bytes(headers.encode())
else:
    sys.stderr.write(headers)
output = Path(options[options.index("-o" if kind == "curl" else "-O") + 1])
if route["body"] is not None:
    output.write_bytes((fixture / route["body"]).read_bytes())
if status >= 400:
    sys.exit(22 if kind == "curl" else 8)
if status >= 300 and kind == "wget":
    sys.exit(8)
'''


def route(url, status=200, body=None, *, redirects=(), token=None, location=None):
    return {
        "url": url,
        "responses": [*[(302, target) for target in redirects], (status, location)],
        "body": body,
        "token": token,
    }


class InstallerTest(unittest.TestCase):
    def run_case(self, downloader, routes, args=(), error=None, *, profile=False, gh_token=PRIMARY_TOKEN,
                 system="Linux", machine="x86_64", archive_name=ARCHIVE):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            binary_dir = root / "bin"
            binary_dir.mkdir()
            for cmd in ("awk", "basename", "cat", "chmod", "cmp", "cp", "find", "grep", "gzip", "head",
                        "mkdir", "mktemp", "mv", "rm", "sed", "sha256sum", "shasum", "tar", "touch"):
                if executable := shutil.which(cmd):
                    (binary_dir / cmd).symlink_to(executable)
            (binary_dir / "uname").write_text(
                f'#!/bin/sh\ncase "$1" in -s) echo {system};; -m) echo {machine};; esac\n')
            (binary_dir / "uname").chmod(0o755)
            fake = binary_dir / downloader
            fake.write_text(f"#!{sys.executable}\n{DOWNLOADER}", encoding="utf-8")
            fake.chmod(0o755)

            with tarfile.open(root / "archive", "w:gz") as archive:
                executable = (
                    b"#!/bin/sh\n"
                    b"test -z \"${GH_TOKEN+x}${GITHUB_TOKEN+x}\" || exit 1\n"
                    b"printf 'xlflow fixture version\\n'\n"
                )
                entry = tarfile.TarInfo("nested/xlflow")
                entry.mode = 0o755
                entry.size = len(executable)
                archive.addfile(entry, io.BytesIO(executable))
            digest = hashlib.sha256((root / "archive").read_bytes()).hexdigest()
            (root / "checksums").write_text(f"{digest}  {archive_name}\n{digest.upper()} *{LEGACY}\n")
            (root / "missing-entry").write_text(f"{digest}  xlflow_windows_x86_64.zip\n")
            (root / "bad-hash").write_text(f"{'0' * 64}  {ARCHIVE}\n")
            (root / "invalid-hash").write_text(f"invalid  {ARCHIVE}\n")
            (root / "duplicate").write_text(f"{digest}  {ARCHIVE}\n" * 2)
            # A compact response with earlier assets from another tag and host.
            (root / "api").write_text(json.dumps({"assets": [
                {"browser_download_url": f"{RELEASES}/download/v0.39.0/{LEGACY}"},
                {"browser_download_url": f"https://example.invalid/{LEGACY}"},
                {"browser_download_url": f"{PINNED}/{LEGACY}"},
            ]}))
            (root / "empty-api").write_text(json.dumps({"assets": [
                {"browser_download_url": f"{RELEASES}/download/v0.39.0/{LEGACY}"},
                {"browser_download_url": f"https://example.invalid/{LEGACY}"},
            ]}))
            (root / "routes.json").write_text(json.dumps(routes))
            (root / "requests").touch()

            env = {
                "PATH": str(binary_dir),
                "HOME": str(root),
                "SHELL": "/bin/sh",
                "XLFLOW_OWNER": "ExampleOrg",
                "XLFLOW_REPO": "example-cli",
                "INSTALLER_FIXTURE": str(root),
                "GH_TOKEN": gh_token,
                "GITHUB_TOKEN": SECONDARY_TOKEN,
            }
            command = ["/bin/sh", str(INSTALLER)]
            installed = root / ".local/bin/xlflow"
            user_profile = root / ".profile"
            user_profile.write_text("# user profile\n")
            if error:
                installed.parent.mkdir(parents=True)
                installed.write_bytes(b"existing binary")
            if not profile:
                command.append("--no-modify-path")
            result = subprocess.run([*command, *args], env=env, capture_output=True, text=True, timeout=15)
            output = result.stdout + result.stderr
            self.assertNotIn(PRIMARY_TOKEN, output)
            self.assertNotIn(SECONDARY_TOKEN, output)
            self.assertEqual(json.loads((root / "routes.json").read_text()), [], output)
            self.assertEqual((root / "requests").read_text().splitlines(), [entry["url"] for entry in routes])
            if error:
                self.assertNotEqual(result.returncode, 0, output)
                for fragment in error:
                    self.assertIn(fragment, output)
                self.assertEqual(installed.read_bytes(), b"existing binary")
                self.assertEqual(user_profile.read_text(), "# user profile\n")
                return

            self.assertEqual(result.returncode, 0, output)
            self.assertTrue(installed.is_file())
            self.assertIn("xlflow fixture version", output)
            if profile:
                self.assertIn('export PATH="$HOME/.local/bin:$PATH"', user_profile.read_text())
            else:
                self.assertEqual(user_profile.read_text(), "# user profile\n")
            subprocess.run([*command, "--uninstall"], env=env, check=True, capture_output=True, timeout=15)
            self.assertFalse(installed.exists())
            self.assertNotIn("xlflow installer", user_profile.read_text())

    def test_darwin_architecture_selection(self):
        for machine, arch in (("arm64", "arm64"), ("x86_64", "x86_64")):
            archive = f"xlflow_darwin_{arch}.tar.gz"
            with self.subTest(machine=machine):
                self.run_case("curl", [
                    route(f"{PINNED}/{archive}", body="archive"),
                    route(f"{PINNED}/checksums-darwin.txt", body="checksums"),
                ], ("--version", TAG), system="Darwin", machine=machine, archive_name=archive)

    def test_unsupported_platform_preserves_installation(self):
        for system, machine in (("Darwin", "ppc64"), ("Linux", "aarch64"), ("FreeBSD", "x86_64")):
            with self.subTest(system=system, machine=machine):
                self.run_case("curl", [], error=("unsupported OS/architecture",), system=system, machine=machine)

    def test_standard_downloads(self):
        for client in ("curl", "wget"):
            with self.subTest(client=client, mode="latest"):
                # Only the resolved tag is available after latest/download.
                target = f"{PINNED}/{ARCHIVE}"
                if client == "wget":
                    target = target.removeprefix("https://github.com")
                self.run_case(client, [
                    route(f"{LATEST}/{ARCHIVE}", body="archive", redirects=(target, CDN)),
                    route(f"{PINNED}/{CHECKSUM}", body="checksums", redirects=(CDN,)),
                ], ("--github-auth",), profile=True)
            with self.subTest(client=client, mode="pinned"):
                self.run_case(client, [
                    route(f"{PINNED}/{ARCHIVE}", body="archive", redirects=(CDN,)),
                    route(f"{PINNED}/{CHECKSUM}", 404),
                    route(f"{PINNED}/{FALLBACK_CHECKSUM}", body="checksums"),
                ], ("--version", TAG, "--owner", "ExampleOrg", "--repo", "example-cli"))

    def test_legacy_lookup(self):
        for client in ("curl", "wget"):
            for token in (None, PRIMARY_TOKEN, SECONDARY_TOKEN):
                with self.subTest(client=client, token=token):
                    self.run_case(client, [
                        route(f"{LATEST}/{ARCHIVE}", 404, redirects=(f"{PINNED}/{ARCHIVE}",)),
                        route(API, body="api", token=token),
                        route(f"{PINNED}/{LEGACY}", body="archive"),
                        route(f"{PINNED}/{CHECKSUM}", body="checksums"),
                    ], ("--github-auth",) if token else (), gh_token="" if token == SECONDARY_TOKEN else PRIMARY_TOKEN)

    def test_http_failures(self):
        for client in ("curl", "wget"):
            for status in (403, 429):
                expected = (f"HTTP {status}", TAG, f"{PINNED}/{ARCHIVE}", f"{PINNED}/{CHECKSUM}", "--version")
                with self.subTest(client=client, status=status, failure="archive"):
                    self.run_case(client, [
                        route(f"{LATEST}/{ARCHIVE}", status, redirects=(f"{PINNED}/{ARCHIVE}",)),
                    ], error=expected, profile=True)
                with self.subTest(client=client, status=status, failure="legacy API"):
                    self.run_case(client, [
                        route(f"{PINNED}/{ARCHIVE}", 404),
                        route(API, status),
                    ], ("--version", TAG), error=(*expected, API, "--github-auth"))
                with self.subTest(client=client, status=status, failure="manifest"):
                    self.run_case(client, [
                        route(f"{PINNED}/{ARCHIVE}", body="archive"),
                        route(f"{PINNED}/{CHECKSUM}", status),
                    ], ("--version", TAG), error=expected)

    def test_missing_assets(self):
        for client in ("curl", "wget"):
            with self.subTest(client=client, failure="archive"):
                self.run_case(client, [
                    route(f"{PINNED}/{ARCHIVE}", 404),
                    route(API, body="empty-api"),
                ], ("--version", TAG), error=("HTTP 404", f"{PINNED}/{ARCHIVE}", "manual installation"))
            with self.subTest(client=client, failure="both manifests"):
                self.run_case(client, [
                    route(f"{PINNED}/{ARCHIVE}", body="archive"),
                    route(f"{PINNED}/{CHECKSUM}", 404),
                    route(f"{PINNED}/{FALLBACK_CHECKSUM}", 404),
                ], ("--version", TAG), error=("HTTP 404", f"{PINNED}/{FALLBACK_CHECKSUM}", "manual installation"))
            with self.subTest(client=client, failure="unresolved latest"):
                self.run_case(client, [route(f"{LATEST}/{ARCHIVE}", 404)], error=("HTTP 404", "tag unresolved"))

    def test_api_redirect_is_rejected(self):
        for client in ("curl", "wget"):
            with self.subTest(client=client):
                self.run_case(client, [
                    route(f"{PINNED}/{ARCHIVE}", 404),
                    route(API, 302, token=PRIMARY_TOKEN, location="https://example.invalid/redirect"),
                ], ("--version", TAG, "--github-auth"), error=("HTTP 302", API))

    def test_checksum_protection(self):
        for client in ("curl", "wget"):
            for body in ("missing-entry", "bad-hash", "invalid-hash", "duplicate"):
                with self.subTest(client=client, manifest=body):
                    self.run_case(client, [
                        route(f"{PINNED}/{ARCHIVE}", body="archive"),
                        route(f"{PINNED}/{CHECKSUM}", body=body),
                    ], ("--version", TAG), error=("checksum" if body == "bad-hash" else "SHA-256 entry",
                                                 f"{PINNED}/{CHECKSUM}"), profile=True)


if __name__ == "__main__":
    unittest.main()
