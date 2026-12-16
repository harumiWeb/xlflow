# WinGet release recovery

The release workflow publishes the WinGet manifests to the xlflow branch for
the version on `harumiWeb/winget-pkgs`. The upstream submission to
`microsoft/winget-pkgs` is a separate operation.

## Confirm the publication state

Check the version branch on the fork and the version directory on both the
fork's default branch and upstream. Check for an existing upstream PR from the
version branch. If the branch exists, review its diff before using it for an
upstream submission. The publisher uses a normal push and can retry from the
existing branch when the manifests already match.

After a Git push permission error, the secret owner should verify that
`WINGET_GITHUB_TOKEN` supplies an active credential for a principal with write
access to `harumiWeb/winget-pkgs`. For a fine-grained PAT, verify resource owner
`harumiWeb`, repository access to `winget-pkgs`, and repository **Contents**
permission set to **Read and write**. Check the rules for creating or updating
the version branch. A successful request to this public fork's metadata
endpoint confirms access to repository metadata. The `contents: read` job
permission applies to xlflow's automatic `GITHUB_TOKEN`. The package publish
step uses its own secret.

## Recover from the original Windows artifacts

New release runs scope the handoff artifact as
`windows-package-manifests-<source-sha>-<run-attempt>` and publish packages only
after all-platform acceptance. Always select the same accepted attempt as the
published Windows archive; never mix a rebuilt ZIP with earlier manifests.
The historical artifact name and v0.39.0 recovery example below remain valid
for that original run.

Use the `windows-package-manifests` artifact from the original release run and
the Windows ZIP and `checksums.txt` from the existing GitHub Release. Confirm
the artifact is still available, then download these files into a fresh
directory. For v0.39.0 the source run is `48009936304` and the manifest artifact
is `16145758633`.

```bash
gh run download 48009936304 --repo harumiWeb/xlflow --name windows-package-manifests --dir package-manifests
gh release download v0.39.0 --repo harumiWeb/xlflow --pattern xlflow_windows_x86_64.zip --pattern checksums.txt --dir release-assets
```

Check that the three WinGet files describe `HarumiWeb.Xlflow` version `0.39.0`
in `package-manifests/winget/manifests/h/HarumiWeb/Xlflow/0.39.0`. Verify the
installer URL references the published v0.39.0 ZIP, and match the SHA-256 of the
downloaded ZIP against both `checksums.txt` and `InstallerSha256`. Ensure the
x64 portable installer points at `xlflow.exe` inside the ZIP. Run
`winget validate --manifest <version-directory>` on Windows. If the artifact
has expired, use a retained verified copy or recover the manifests against the
published ZIP and review them before attempting publication.

After approval and confirmation of the fork credential, use an isolated
environment with the reviewed publisher script, `GITHUB_REF_NAME=v0.39.0`, and
the authorized fork credential provided as `GH_TOKEN` only for that process.
Run `bash scripts/publish-windows-package.sh winget package-manifests`. Read
back `refs/heads/xlflow-0.39.0` and verify the three published manifests against
the verified artifact. This procedure publishes only to the fork and reuses the
original release assets. A rerun of the original workflow uses the original
tagged script and is subject to GitHub's rerun and artifact retention limits.
