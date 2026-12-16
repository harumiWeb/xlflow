"""One-off recovery of the accepted v0.40.0 draft; never rebuild or move its tag."""
import argparse
import hashlib
import importlib.util
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import zipfile

REPO = 'harumiWeb/xlflow'
TAG = 'v0.40.0'
SOURCE = '19fcb42344d13024e0bc9365e9092207820df5cb'
RUN = '49819953000'
ATTEMPT = '1'
ARTIFACT = 17013472714
RELEASE = 484976632
WORKFLOW = '.github/workflows/recover-v040-publication.yml'


def module(name, filename):
    spec = importlib.util.spec_from_file_location(name, Path(__file__).with_name(filename))
    result = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(result)
    return result


transport = module('publication_assets', 'publication-assets.py')
darwin = module('recovery_darwin', 'darwin-evidence.py')


def require(condition, message):
    if not condition:
        raise ValueError(message)


def gh(*args):
    return json.loads(subprocess.check_output(['gh', *args]))


def context(environ):
    require(environ.get('GITHUB_ACTIONS') == 'true' and
            environ.get('GITHUB_REPOSITORY') == REPO and
            environ.get('GITHUB_EVENT_NAME') == 'workflow_dispatch' and
            environ.get('GITHUB_REF') == 'refs/heads/main' and
            environ.get('GITHUB_WORKFLOW_REF') == f'{REPO}/{WORKFLOW}@refs/heads/main' and
            re.fullmatch(r'[0-9a-f]{40}', environ.get('GITHUB_SHA', '')),
            'reviewed official main recovery workflow context required')


def origin():
    run = gh('api', f'repos/{REPO}/actions/runs/{RUN}')
    require(run['repository']['full_name'] == REPO and run['head_sha'] == SOURCE and
            run['head_branch'] == TAG and run['event'] == 'push' and
            run['path'] == '.github/workflows/release.yml' and run['run_attempt'] == 1 and
            run['status'] == 'completed' and run['conclusion'] == 'failure',
            'original failed publication run changed')
    jobs = gh('api', f'repos/{REPO}/actions/runs/{RUN}/attempts/1/jobs?per_page=100')
    require(jobs['total_count'] == len(jobs['jobs']), 'incomplete original job inventory')
    expected = {'build-windows', 'build-linux', 'build-darwin (macos-15, arm64)',
                'build-darwin (macos-15-intel, x86_64)', 'Release acceptance'}
    for name in expected:
        found = [j for j in jobs['jobs'] if j['name'] == name]
        require(len(found) == 1 and found[0]['conclusion'] == 'success', f'original gate failed: {name}')
    artifact = gh('api', f'repos/{REPO}/actions/artifacts/{ARTIFACT}')
    require(not artifact['expired'] and artifact['workflow_run']['id'] == int(RUN) and
            artifact['workflow_run']['head_sha'] == SOURCE and
            artifact['name'] == f'release-verified-{SOURCE}-1' and
            re.fullmatch(r'sha256:[0-9a-f]{64}', artifact.get('digest', '')),
            'original accepted artifact identity unavailable')
    ref = gh('api', f'repos/{REPO}/git/ref/tags/{TAG}')['object']
    require(ref['type'] == 'tag' and ref['sha'] == '50f35d1df761c8ef7a17a4ec492f6c27c6622d86',
            'original annotated tag changed')
    peeled = gh('api', f'repos/{REPO}/git/tags/{ref["sha"]}')['object']
    require(peeled == {'sha': SOURCE, 'type': 'commit',
                       'url': f'https://api.github.com/repos/{REPO}/git/commits/{SOURCE}'},
            'original tag no longer peels to accepted source')
    return artifact


def validate_assets(release, assets, *, published=False):
    require(release['id'] == RELEASE and release['tag_name'] == TAG and
            not release['prerelease'] and release['draft'] is (not published) and
            bool(release['published_at']) == published, 'original release state/identity differs')
    names = set()
    for asset in release['assets']:
        name = asset['name']
        require(name not in names and name in assets, f'duplicate or unexpected existing asset: {name}')
        names.add(name)
        expected = assets[name]
        require(asset['state'] == 'uploaded' and asset['size'] == expected['size'] and
                asset.get('digest') == 'sha256:' + expected['sha256'],
                f'existing asset differs; never overwrite: {name}')
    return sorted(set(assets) - names)


def bind_archive(directory, artifact):
    """Bind every accepted input to GitHub's sealed original artifact ZIP."""
    cache = directory.parent / 'accepted-artifact.zip'
    if not cache.exists():
        temporary = cache.with_suffix('.downloading')
        with temporary.open('xb') as stream:
            subprocess.run(['gh', 'api', f'repos/{REPO}/actions/artifacts/{ARTIFACT}/zip'],
                           stdout=stream, check=True)
        with temporary.open('rb') as stream:
            require('sha256:' + hashlib.file_digest(stream, 'sha256').hexdigest() == artifact['digest'],
                    'downloaded original artifact ZIP digest differs')
        temporary.rename(cache)
    with cache.open('rb') as stream:
        require('sha256:' + hashlib.file_digest(stream, 'sha256').hexdigest() == artifact['digest'],
                'cached original artifact ZIP digest differs')
    with zipfile.ZipFile(cache) as archive:
        names = archive.namelist()
        require(len(names) == len(set(names)), 'duplicate accepted ZIP members')
        for name in names:
            require(Path(name).name == name and '\\' not in name, 'unsafe accepted ZIP member')
            path = directory / name
            require(path.is_file() and not path.is_symlink() and path.read_bytes() == archive.read(name),
                    f'local candidate differs from sealed accepted artifact: {name}')
        derived = {transport.BUNDLE, 'publication-plan.json', 'recovery-provenance.json', 'publication-assets.txt'}
        require({p.name for p in directory.iterdir()} <= set(names) | derived,
                'unexpected local candidate member')


def validate(directory, *, published=False):
    artifact = origin()
    bind_archive(directory, artifact)
    verify_native_copy(directory)
    for manifest in ('checksums.txt', 'checksums-linux.txt', 'checksums-darwin.txt'):
        seen = set()
        for line in (directory / manifest).read_text(encoding='utf-8').splitlines():
            expected, name = line.split()
            require(name not in seen and Path(name).name == name and name in transport.CORE,
                    'unsafe/duplicate checksum entry')
            seen.add(name)
            require(transport.digest((directory / name).read_bytes()) == expected, 'checksum mismatch')
        require(seen, 'empty checksum manifest')
    assets = transport.prepare(directory)
    release = gh('api', f'repos/{REPO}/releases/{RELEASE}')
    missing = validate_assets(release, assets, published=published)
    predicate = {
        'buildDefinition': {
            'buildType': f'https://github.com/{REPO}/release-recovery/v1',
            'externalParameters': {'tag': TAG, 'originalRun': RUN, 'originalAttempt': ATTEMPT,
                                   'releaseID': RELEASE, 'operation': 'publish-accepted-bytes-without-rebuild'},
            'resolvedDependencies': [
                {'uri': f'git+https://github.com/{REPO}@refs/tags/{TAG}', 'digest': {'gitCommit': SOURCE}},
                {'uri': f'https://api.github.com/repos/{REPO}/actions/artifacts/{ARTIFACT}',
                 'digest': {'sha256': artifact['digest'].split(':')[1]}},
            ],
        },
        'runDetails': {'builder': {'id': f'https://github.com/{REPO}/{WORKFLOW}@refs/heads/main'},
                       'metadata': {'invocationId': f'https://github.com/{REPO}/actions/runs/'
                                    f'{os.environ.get("GITHUB_RUN_ID", "not-executed")}/attempts/'
                                    f'{os.environ.get("GITHUB_RUN_ATTEMPT", "0")}'}}
    }
    (directory / 'recovery-provenance.json').write_text(json.dumps(predicate, indent=2), encoding='utf-8')
    plan = {'source': SOURCE, 'run': RUN, 'attempt': ATTEMPT, 'artifact': artifact,
            'release_id': RELEASE, 'assets': assets, 'missing': missing}
    (directory / 'publication-plan.json').write_text(json.dumps(plan, indent=2), encoding='utf-8')
    return plan, predicate


def verify_native_copy(directory):
    # The shared verifier writes a combined checksum manifest. On Windows
    # text newline translation can change its bytes; never run it in the
    # sealed accepted input directory.
    with tempfile.TemporaryDirectory(prefix='xlflow-recovery-verify-') as temporary:
        copied = Path(temporary) / 'candidates'
        shutil.copytree(directory, copied)
        darwin.verify(copied, SOURCE, TAG, RUN, ATTEMPT)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('command', choices=('inspect', 'stage', 'publish', 'homebrew'))
    parser.add_argument('directory', type=Path)
    args = parser.parse_args()
    if args.command != 'inspect':
        context(os.environ)
    plan, predicate = validate(args.directory, published=args.command == 'homebrew')
    if args.command == 'stage':
        if plan['missing']:
            subprocess.run(['gh', 'release', 'upload', TAG, '--repo', REPO,
                            *[str(args.directory / name) for name in plan['missing']]], check=True)
        require(not validate_assets(gh('api', f'repos/{REPO}/releases/{RELEASE}'), plan['assets']),
                'draft still incomplete after missing-only uploads')
    elif args.command == 'publish':
        require(not plan['missing'], 'draft incomplete')
        # Verify every original archive/checksum/SBOM subject before public mutation.
        # The certificate identifies this recovery publisher, not the old tag workflow.
        for name in transport.CORE:
            results = gh('attestation', 'verify', str(args.directory / name), '--repo', REPO,
                         '--signer-workflow', f'{REPO}/{WORKFLOW}', '--source-ref', 'refs/heads/main',
                         '--source-digest', os.environ['GITHUB_SHA'], '--deny-self-hosted-runners', '--format=json')
            require(any(r['verificationResult']['statement']['predicate'] == predicate for r in results),
                    f'original accepted-input recovery predicate missing: {name}')
        require(not validate_assets(gh('api', f'repos/{REPO}/releases/{RELEASE}'), plan['assets']),
                'draft assets changed after attestation verification')
        origin()
        subprocess.run(['gh', 'release', 'edit', TAG, '--repo', REPO, '--draft=false'], check=True)
        require(not validate_assets(gh('api', f'repos/{REPO}/releases/{RELEASE}'), plan['assets'], published=True),
                'published asset read-back differs')
    elif args.command == 'homebrew':
        require(not plan['missing'], 'public release incomplete')
        homebrew = module('recovery_homebrew', 'homebrew.py')
        homebrew.publish_verified_context(args.directory, TAG, SOURCE, RUN, ATTEMPT)
    print(json.dumps({'command': args.command, 'release': RELEASE, 'missing': plan['missing'],
                      'assets': len(plan['assets'])}, indent=2))


if __name__ == '__main__':
    main()
