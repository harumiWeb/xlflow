"""Require executed official main gates for the exact recovery signer commit."""
import re

REPO = 'harumiWeb/xlflow'
NATIVE = {
    'Native Darwin (arm64)': ('macos-15', 'Native build and complete acceptance'),
    'Native Darwin (x86_64)': ('macos-15-intel', 'Native build and complete acceptance'),
    'macOS native acceptance': ('ubuntu-latest', 'Verify both native candidate provenances'),
}
NATIVE_ROUTING = {'Darwin native (amd64)', 'Darwin cross-build (arm64, not executed)', 'macOS PR gate'}
BREW = {
    'Homebrew plan': ('ubuntu-latest', 'Select exact PR or main targets'),
    'Homebrew candidate gate': ('ubuntu-latest', 'Require the exact planned candidate route'),
    **{f'Homebrew candidate ({target})': (runner, 'Ruby syntax, style, audit, install, version and saved-file tests')
       for target, runner in [('darwin_arm64', 'macos-15'), ('darwin_x86_64', 'macos-15-intel'),
                              ('linux_x86_64', 'ubuntu-24.04')]},
}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def inventory(pages, key):
    require(isinstance(pages, list) and pages, 'missing paginated gate inventory')
    count = pages[0]['total_count']
    require(isinstance(count, int) and count >= 0, 'invalid gate inventory count')
    values = [item for page in pages for item in page[key]]
    require(all(page['total_count'] == count for page in pages) and len(values) == count,
            'incomplete gate inventory')
    return values


POLICIES = [('homebrew.yml', BREW, set()), ('macos.yml', NATIVE, NATIVE_ROUTING)]


def current_source(source, gh):
    ref = gh('api', f'repos/{REPO}/git/ref/heads/main')['object']
    require(ref['type'] == 'commit' and ref['sha'] == source, 'recovery signer is no longer current main')


def latest(workflow, source, gh):
    pages = gh('api', f'repos/{REPO}/actions/workflows/{workflow}/runs?branch=main&event=push&head_sha={source}&per_page=100',
               '--paginate', '--slurp')
    runs = inventory(pages, 'workflow_runs')
    require(runs and len({run['id'] for run in runs}) == len(runs), 'missing or duplicate main gate runs')
    return max(runs, key=lambda item: item['id'])


def run_identity(run, workflow, source):
    require(run['repository']['full_name'] == REPO and run['head_sha'] == source and
            run['head_branch'] == 'main' and run['event'] == 'push' and
            run['path'] == f'.github/workflows/{workflow}' and run['status'] == 'completed' and
            run['conclusion'] == 'success' and type(run['run_attempt']) is int and run['run_attempt'] > 0,
            f'exact main gate incomplete or wrong identity: {workflow}')
    return {'run': run['id'], 'attempt': run['run_attempt'], 'source': source}


def verify_jobs(run, required, routing, source, gh):
    pages = gh('api', f'repos/{REPO}/actions/runs/{run["id"]}/attempts/{run["run_attempt"]}/jobs?per_page=100',
               '--paginate', '--slurp')
    jobs = inventory(pages, 'jobs')
    require(len({job['id'] for job in jobs}) == len(jobs) and
            len({job['name'] for job in jobs}) == len(jobs) and
            {job['name'] for job in jobs} == set(required) | routing, 'wrong main gate job set')
    for job in jobs:
        require(job['run_id'] == run['id'] and job['head_sha'] == source and job['head_branch'] == 'main',
                'job belongs to a different run/source/branch')
        if job['name'] in routing:
            require(job['conclusion'] == 'skipped' and not job['steps'], 'unexpected PR route execution on main')
            continue
        runner, step = required[job['name']]
        steps = [item for item in job['steps'] if item['name'] == step]
        require(job['status'] == 'completed' and job['conclusion'] == 'success' and
                isinstance(job.get('runner_id'), int) and job['runner_id'] > 0 and
                job.get('labels') == [runner] and len(steps) == 1 and
                steps[0]['status'] == 'completed' and steps[0]['conclusion'] == 'success',
                f'required native/planner/install/gate did not execute successfully: {job["name"]}')


def verify(source, gh):
    require(re.fullmatch(r'[0-9a-f]{40}', source), 'full recovery signer source required')
    current_source(source, gh)
    accepted = {}
    for workflow, required, routing in POLICIES:
        run = latest(workflow, source, gh)
        accepted[workflow] = run_identity(run, workflow, source)
        verify_jobs(run, required, routing, source, gh)
    # Detect observed main/run/attempt changes during the multi-request read.
    # GitHub provides no transaction spanning these reads and the later effect.
    for workflow, _, _ in POLICIES:
        require(run_identity(latest(workflow, source, gh), workflow, source) == accepted[workflow],
                'main gate changed during authorization')
    current_source(source, gh)
    return accepted


def verify_recorded(source, accepted, gh):
    """Historical acceptance is usable only by a verified post-publication retry."""
    require(re.fullmatch(r'[0-9a-f]{40}', source), 'full recorded recovery signer source required')
    require(set(accepted) == {item[0] for item in POLICIES}, 'incomplete recorded main gates')
    for workflow, required, routing in POLICIES:
        record = accepted[workflow]
        require(set(record) == {'run', 'attempt', 'source'} and record['source'] == source and
                type(record['run']) is int and record['run'] > 0 and
                type(record['attempt']) is int and record['attempt'] > 0, 'invalid recorded main gate')
        run = gh('api', f'repos/{REPO}/actions/runs/{record["run"]}/attempts/{record["attempt"]}')
        require(run_identity(run, workflow, source) == record, 'recorded gate identity differs')
        verify_jobs(run, required, routing, source, gh)
