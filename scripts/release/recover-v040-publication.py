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
ORIGIN_EVIDENCE = 'recovery-origin.json'
SUBJECTS_FILE = 'recovery-subjects.txt'
SLSA_TYPE = 'https://slsa.dev/provenance/v1'
GITHUB_BUILD_TYPE = 'https://actions.github.io/buildtypes/workflow/v1'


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
        derived = {transport.BUNDLE, 'publication-plan.json', ORIGIN_EVIDENCE, SUBJECTS_FILE, 'publication-assets.txt'}
        require({p.name for p in directory.iterdir()} <= set(names) | derived,
                'unexpected local candidate member')


def validate(directory, *, published=False):
    publication = None
    if os.environ.get('GITHUB_ACTIONS') == 'true':
        context(os.environ)
        if published:
            publication = published_context(os.environ)
        else:
            recovery_main_gates()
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
    evidence = write_origin_evidence(directory, artifact, assets)
    release = gh('api', f'repos/{REPO}/releases/{RELEASE}')
    missing = validate_assets(release, assets, published=published)
    plan = {'source': SOURCE, 'run': RUN, 'attempt': ATTEMPT, 'artifact': artifact,
            'release_id': RELEASE, 'assets': assets, 'missing': missing, 'publication': publication}
    (directory / 'publication-plan.json').write_text(json.dumps(plan, indent=2), encoding='utf-8')
    return plan, evidence


def recovery_main_gates():
    context(os.environ)
    gates = module('recovery_main_acceptance', 'main-acceptance.py')
    accepted = gates.verify(os.environ['GITHUB_SHA'], gh)
    print(json.dumps({'recovery_main_gates': accepted}))
    return accepted


def publication_record(accepted, environ):
    standard_predicate(environ)  # Require a complete genuine workflow context.
    return {'source': environ['GITHUB_SHA'], 'run': int(environ['GITHUB_RUN_ID']),
            'attempt': int(environ['GITHUB_RUN_ATTEMPT']), 'gates': accepted,
            'release': RELEASE, 'tag': TAG, 'binary_source': SOURCE}


def publication_environment(record, environ):
    standard_predicate(environ)
    require(set(record) == {'source', 'run', 'attempt', 'gates', 'release', 'tag', 'binary_source'} and
            record['source'] == environ['GITHUB_SHA'] and
            type(record['run']) is int and record['run'] == int(environ['GITHUB_RUN_ID']) and
            type(record['attempt']) is int and 0 < record['attempt'] <= int(environ['GITHUB_RUN_ATTEMPT']) and
            record['release'] == RELEASE and record['tag'] == TAG and record['binary_source'] == SOURCE,
            'only the original successful publisher run/source may resume downstream')
    return {**environ, 'GITHUB_RUN_ATTEMPT': str(record['attempt'])}


def published_context(environ):
    # GitHub supplies this successful publish-job output even on a failed-job
    # rerun. It is not a manual input or a new publication authorization.
    record = json.loads(environ.get('RECOVERY_PUBLICATION', 'null'))
    require(isinstance(record, dict), 'successful original publication output required')
    publication_environment(record, environ)
    gates = module('recorded_main_acceptance', 'main-acceptance.py')
    run = gh('api', f'repos/{REPO}/actions/runs/{record["run"]}/attempts/{record["attempt"]}')
    require(run['id'] == record['run'] and run['run_attempt'] == record['attempt'] and
            run['repository']['full_name'] == REPO and run['head_sha'] == record['source'] and
            run['head_branch'] == 'main' and run['event'] == 'workflow_dispatch' and run['path'] == WORKFLOW,
            'original recovery publisher identity differs')
    pages = gh('api', f'repos/{REPO}/actions/runs/{record["run"]}/attempts/{record["attempt"]}/jobs?per_page=100',
               '--paginate', '--slurp')
    jobs = gates.inventory(pages, 'jobs')
    require(len({job['id'] for job in jobs}) == len(jobs), 'duplicate recovery job inventory')
    publishers = [job for job in jobs if job['name'] == 'publish']
    require(len(publishers) == 1, 'successful original publisher job missing')
    publisher = publishers[0]
    steps = [step for step in publisher['steps'] if step['name'] ==
             'Verify every subject\'s recovery identity and signed original origin, then publish']
    require(publisher['run_id'] == record['run'] and publisher['head_sha'] == record['source'] and
            publisher['status'] == 'completed' and publisher['conclusion'] == 'success' and
            publisher.get('runner_id', 0) > 0 and len(steps) == 1 and
            steps[0]['status'] == 'completed' and steps[0]['conclusion'] == 'success',
            'original publication did not complete successfully; inspect public state individually')
    gates.verify_recorded(record['source'], record['gates'], gh)
    return record


def canonical_json(value):
    return (json.dumps(value, sort_keys=True, indent=2) + '\n').encode('utf-8')


def origin_evidence(artifact, assets):
    # Stable across recovery invocations: an already-staged record must never
    # need replacement when a later run signs the same original bytes.
    return {
        'format_version': 1, 'repository': f'https://github.com/{REPO}',
        'operation': 'verify-original-accepted-bytes-and-publish-without-rebuild',
        'tag': TAG, 'tag_object': '50f35d1df761c8ef7a17a4ec492f6c27c6622d86',
        'source': darwin.source_metadata(SOURCE), 'release_id': RELEASE,
        'accepted': {'run_id': int(RUN), 'attempt': int(ATTEMPT), 'artifact_id': ARTIFACT,
                     'artifact_sha256': artifact['digest'].split(':')[1]},
        'accepted_assets': assets,
    }


def write_origin_evidence(directory, artifact, assets):
    evidence = origin_evidence(artifact, assets.copy())
    data = canonical_json(evidence)
    (directory / ORIGIN_EVIDENCE).write_bytes(data)
    assets[ORIGIN_EVIDENCE] = {'size': len(data), 'sha256': transport.digest(data)}
    subjects = expected_subjects(assets)
    (directory / SUBJECTS_FILE).write_bytes(''.join(
        f'{item["digest"]["sha256"]}  {item["name"]}\n' for item in subjects).encode('utf-8'))
    return evidence


def expected_subjects(assets):
    return [{'name': name, 'digest': {'sha256': assets[name]['sha256']}}
            for name in sorted(transport.CORE + [ORIGIN_EVIDENCE])]


def standard_predicate(environ):
    # This is verifier policy matching pinned @actions/attest 3.2.0's OIDC
    # template. The action itself generates the predicate; we never submit a
    # hand-written SLSA document or relabel the original tag as the signer.
    context(environ)
    for key in ('GITHUB_RUN_ID', 'GITHUB_RUN_ATTEMPT'):
        require(re.fullmatch(r'[1-9]\d*', environ.get(key, '')), f'missing recovery identity: {key}')
    return {
        'buildDefinition': {
            'buildType': GITHUB_BUILD_TYPE,
            'externalParameters': {'workflow': {'ref': 'refs/heads/main',
                'repository': f'https://github.com/{REPO}', 'path': WORKFLOW}},
            'internalParameters': {'github': {'event_name': 'workflow_dispatch',
                'repository_id': '1225553373', 'repository_owner_id': '164025931',
                'runner_environment': 'github-hosted'}},
            'resolvedDependencies': [{'uri': f'git+https://github.com/{REPO}@refs/heads/main',
                'digest': {'gitCommit': environ['GITHUB_SHA']}}],
        },
        'runDetails': {'builder': {'id': f'https://github.com/{REPO}/{WORKFLOW}@refs/heads/main'},
            'metadata': {'invocationId': f'https://github.com/{REPO}/actions/runs/'
                f'{environ["GITHUB_RUN_ID"]}/attempts/{environ["GITHUB_RUN_ATTEMPT"]}'}},
    }


def matches_statement(statement, subjects, predicate):
    try:
        return (set(statement) == {'_type', 'predicateType', 'subject', 'predicate'} and
                statement['_type'] == 'https://in-toto.io/Statement/v1' and
                statement['predicateType'] == SLSA_TYPE and statement['predicate'] == predicate and
                sorted(statement['subject'], key=lambda item: item['name']) == subjects)
    except (KeyError, TypeError):
        return False


def verify_attestations(directory, assets, environ):
    predicate = standard_predicate(environ)
    subjects = expected_subjects(assets)
    # Every CORE file and the fixed origin record must verify to a single
    # complete 12-subject statement, not disconnected signed claims.
    for item in subjects:
        name = item['name']
        results = gh('attestation', 'verify', str(directory / name), '--repo', REPO,
                     '--signer-workflow', f'{REPO}/{WORKFLOW}',
                     '--signer-digest', environ['GITHUB_SHA'], '--source-ref', 'refs/heads/main',
                     '--source-digest', environ['GITHUB_SHA'], '--deny-self-hosted-runners',
                     '--predicate-type', SLSA_TYPE, '--format=json')
        require(any(matches_statement(r['verificationResult']['statement'], subjects, predicate) for r in results),
                f'complete recovery provenance/original-origin binding missing: {name}')


def verify_native_copy(directory):
    # The shared verifier writes a combined checksum manifest. On Windows
    # text newline translation can change its bytes; never run it in the
    # sealed accepted input directory.
    with tempfile.TemporaryDirectory(prefix='xlflow-recovery-verify-') as temporary:
        copied = Path(temporary) / 'candidates'
        shutil.copytree(directory, copied)
        darwin.verify(copied, SOURCE, TAG, RUN, ATTEMPT)


def execute(command, directory):
    if command != 'inspect':
        context(os.environ)
    plan, _ = validate(directory, published=command == 'homebrew')
    if command == 'stage':
        if plan['missing']:
            recovery_main_gates()
            subprocess.run(['gh', 'release', 'upload', TAG, '--repo', REPO,
                            *[str(directory / name) for name in plan['missing']]], check=True)
        require(not validate_assets(gh('api', f'repos/{REPO}/releases/{RELEASE}'), plan['assets']),
                'draft still incomplete after missing-only uploads')
    elif command == 'sign-check':
        require(not plan['missing'], 'draft incomplete before signing')
        recovery_main_gates()
    elif command == 'publish':
        require(not plan['missing'], 'draft incomplete')
        verify_attestations(directory, plan['assets'], os.environ)
        require(not validate_assets(gh('api', f'repos/{REPO}/releases/{RELEASE}'), plan['assets']),
                'draft assets changed after attestation verification')
        origin()
        accepted = recovery_main_gates()
        subprocess.run(['gh', 'release', 'edit', TAG, '--repo', REPO, '--draft=false'], check=True)
        require(not validate_assets(gh('api', f'repos/{REPO}/releases/{RELEASE}'), plan['assets'], published=True),
                'published asset read-back differs')
        record = publication_record(accepted, os.environ)
        with Path(os.environ['GITHUB_OUTPUT']).open('a', encoding='utf-8', newline='\n') as output:
            output.write('publication=' + json.dumps(record, separators=(',', ':')) + '\n')
    elif command == 'homebrew':
        require(not plan['missing'], 'public release incomplete')
        signer = publication_environment(plan['publication'], os.environ)
        verify_attestations(directory, plan['assets'], signer)
        homebrew = module('recovery_homebrew', 'homebrew.py')
        homebrew.publish_verified_context(directory, TAG, SOURCE, RUN, ATTEMPT)
    print(json.dumps({'command': command, 'release': RELEASE, 'missing': plan['missing'],
                      'assets': len(plan['assets'])}, indent=2))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('command', choices=('inspect', 'stage', 'sign-check', 'publish', 'homebrew'))
    parser.add_argument('directory', type=Path)
    args = parser.parse_args()
    execute(args.command, args.directory)


if __name__ == '__main__':
    main()
