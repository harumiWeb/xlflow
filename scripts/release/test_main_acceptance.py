import copy
import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch


def load(name, filename):
    spec = importlib.util.spec_from_file_location(name, Path(__file__).with_name(filename))
    result = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(result)
    return result


routes = load('brew_ci_test', 'homebrew-ci.py')
acceptance = load('main_acceptance_test', 'main-acceptance.py')
recovery = load('main_gate_recovery_test', 'recover-v040-publication.py')
SOURCE = 'a' * 40


class HomebrewRoutes(unittest.TestCase):
    def test_exact_pr_and_main_targets(self):
        self.assertEqual(routes.matrix('pull_request', 'refs/pull/1029/merge'), {'include': [
            {'runner': 'macos-15-intel', 'target': 'darwin_x86_64'},
            {'runner': 'ubuntu-24.04', 'target': 'linux_x86_64'}]})
        self.assertEqual(routes.matrix('push', 'refs/heads/main'), {'include': [
            {'runner': 'macos-15', 'target': 'darwin_arm64'},
            {'runner': 'macos-15-intel', 'target': 'darwin_x86_64'},
            {'runner': 'ubuntu-24.04', 'target': 'linux_x86_64'}]})

    def test_unknown_event_or_ref_is_not_an_empty_success(self):
        for event, ref in [('schedule', 'refs/heads/main'), ('workflow_dispatch', 'refs/heads/main'),
                           ('push', 'refs/heads/other'), ('push', 'refs/tags/v0.40.0'),
                           ('pull_request', 'refs/heads/main'), ('unknown', '')]:
            with self.subTest(event=event, ref=ref), self.assertRaises(ValueError):
                routes.matrix(event, ref)

    def test_gate_rejects_bad_plan_and_all_incomplete_results(self):
        for event, ref in [('pull_request', 'refs/pull/1/merge'), ('push', 'refs/heads/main')]:
            plan = routes.matrix(event, ref)
            good = {key: {'result': 'success'} for key in ('plan', 'candidate')}
            routes.check(event, ref, plan, good)
            for bad in ({'include': []}, {'include': plan['include'][:-1]},
                        {'include': plan['include'] * 2}, {'include': [{'runner': 'fake', 'target': 'unknown'}]}):
                with self.subTest(plan=bad), self.assertRaises(ValueError):
                    routes.check(event, ref, bad, good)
            for key in good:
                for outcome in ('failure', 'cancelled', 'skipped', 'queued', 'unknown', None):
                    bad = copy.deepcopy(good)
                    bad[key]['result'] = outcome
                    with self.subTest(key=key, outcome=outcome), self.assertRaises(ValueError):
                        routes.check(event, ref, plan, bad)
            for bad in ({}, {'plan': good['plan']}, {**good, 'extra': {'result': 'success'}}):
                with self.assertRaises(ValueError):
                    routes.check(event, ref, plan, bad)

    def test_real_planner_cli_writes_parseable_output_and_fails_without_output(self):
        with tempfile.TemporaryDirectory() as temp:
            output = Path(temp) / 'output'
            with patch.dict('os.environ', {'GITHUB_EVENT_NAME': 'push', 'GITHUB_REF': 'refs/heads/main',
                                           'GITHUB_OUTPUT': str(output)}):
                subprocess.run([sys.executable, str(Path(routes.__file__)), 'plan'], check=True)
                self.assertEqual(json.loads(output.read_text().strip().split('=', 1)[1]),
                                 routes.matrix('push', 'refs/heads/main'))
                before = output.read_bytes()
                with patch.dict('os.environ', {'GITHUB_EVENT_NAME': 'unknown'}):
                    result = subprocess.run([sys.executable, str(Path(routes.__file__)), 'plan'], capture_output=True)
                self.assertNotEqual(result.returncode, 0)
                self.assertEqual(output.read_bytes(), before)


class MainAcceptance(unittest.TestCase):
    def answers(self):
        responses = [{'object': {'type': 'commit', 'sha': SOURCE}}]
        for index, (workflow, expected, skipped) in enumerate([
                ('homebrew.yml', acceptance.BREW, set()), ('macos.yml', acceptance.NATIVE, acceptance.NATIVE_ROUTING)]):
            run = {'id': 100 + index, 'repository': {'full_name': acceptance.REPO}, 'head_sha': SOURCE,
                   'head_branch': 'main', 'event': 'push', 'path': f'.github/workflows/{workflow}',
                   'status': 'completed', 'conclusion': 'success', 'run_attempt': 2}
            jobs = [{'id': number + 1, 'name': name, 'status': 'completed', 'conclusion': 'success',
                     'runner_id': 99, 'labels': [runner],
                     'steps': [{'name': step, 'status': 'completed', 'conclusion': 'success'}]}
                    for number, (name, (runner, step)) in enumerate(expected.items())]
            jobs += [{'id': len(jobs) + n + 1, 'name': name, 'status': 'completed', 'conclusion': 'skipped',
                      'steps': []} for n, name in enumerate(sorted(skipped))]
            for job in jobs:
                job.update(run_id=run['id'], head_sha=SOURCE, head_branch='main')
            responses += [[{'total_count': 1, 'workflow_runs': [run]}], [{'total_count': len(jobs), 'jobs': jobs}]]
        return responses + copy.deepcopy([responses[1], responses[3], responses[0]])

    def verify(self, answers):
        client = Mock(side_effect=answers)
        result = acceptance.verify(SOURCE, client)
        for call in client.call_args_list:
            if '/actions/' in call.args[1]:
                self.assertEqual(call.args[-2:], ('--paginate', '--slurp'))
        return result

    def test_exact_executed_main_gates_and_attempts(self):
        result = self.verify(self.answers())
        self.assertEqual(result['homebrew.yml'], {'run': 100, 'attempt': 2, 'source': SOURCE})
        self.assertEqual(result['macos.yml']['run'], 101)

    def test_current_main_and_every_run_identity_field_are_required(self):
        bad = self.answers()
        bad[0]['object']['sha'] = 'b' * 40
        with self.assertRaises(ValueError):
            self.verify(bad)
        for index in (1, 3):
            for key, value in [('head_sha', 'b' * 40), ('head_branch', 'other'), ('event', 'pull_request'),
                               ('path', '.github/workflows/foreign.yml'), ('status', 'queued'),
                               ('conclusion', 'failure'), ('conclusion', 'cancelled'), ('conclusion', 'skipped'),
                               ('conclusion', 'unknown'), ('run_attempt', 0)]:
                bad = self.answers()
                bad[index][0]['workflow_runs'][0][key] = value
                with self.subTest(index=index, key=key, value=value), self.assertRaises(ValueError):
                    self.verify(bad)
            bad = self.answers()
            bad[index][0]['workflow_runs'][0]['repository']['full_name'] = 'foreign/repo'
            with self.assertRaises(ValueError):
                self.verify(bad)

    def test_required_jobs_and_executed_native_smoke_steps_fail_closed(self):
        for index in (2, 4):
            for position in range(len(self.answers()[index][0]['jobs'])):
                original = self.answers()[index][0]['jobs'][position]
                if original['name'] in acceptance.NATIVE_ROUTING:
                    continue
                for key, value in [('conclusion', 'failure'), ('conclusion', 'cancelled'),
                                   ('conclusion', 'skipped'), ('conclusion', 'unknown'), ('status', 'queued'),
                                   ('runner_id', 0), ('labels', ['wrong-runner']), ('steps', []),
                                   ('head_sha', 'b' * 40), ('run_id', 999), ('head_branch', 'other')]:
                    bad = self.answers()
                    bad[index][0]['jobs'][position][key] = value
                    with self.subTest(job=original['name'], key=key, value=value), self.assertRaises(ValueError):
                        self.verify(bad)
                bad = self.answers()
                bad[index][0]['jobs'][position]['steps'][0]['conclusion'] = 'skipped'
                with self.assertRaises(ValueError):
                    self.verify(bad)

    def test_missing_unknown_duplicate_or_truncated_inventory_is_rejected(self):
        for index in (2, 4):
            for mutation in ('missing', 'unknown', 'duplicate', 'truncated'):
                bad = self.answers()
                page = bad[index][0]
                if mutation == 'missing': page['jobs'].pop(); page['total_count'] -= 1
                if mutation == 'unknown': page['jobs'][0]['name'] = 'unknown'
                if mutation == 'duplicate': page['jobs'].append(copy.deepcopy(page['jobs'][0])); page['total_count'] += 1
                if mutation == 'truncated': page['total_count'] += 1
                with self.subTest(index=index, mutation=mutation), self.assertRaises(ValueError):
                    self.verify(bad)
        for index in (1, 3):
            bad = self.answers()
            bad[index] = [{'total_count': 0, 'workflow_runs': []}]
            with self.assertRaises(ValueError):
                self.verify(bad)

    def test_newer_failure_cannot_be_hidden_by_older_success(self):
        bad = self.answers()
        page = bad[1][0]
        newer = {**page['workflow_runs'][0], 'id': 500, 'conclusion': 'failure'}
        page['workflow_runs'].append(newer)
        page['total_count'] = 2
        with self.assertRaises(ValueError):
            self.verify(bad)

    def test_all_job_pages_are_required_and_read(self):
        answers = self.answers()
        for index in (2, 4):
            page = answers[index][0]
            middle = len(page['jobs']) // 2
            answers[index] = [{'total_count': page['total_count'], 'jobs': page['jobs'][:middle]},
                              {'total_count': page['total_count'], 'jobs': page['jobs'][middle:]}]
        self.verify(answers)

    def test_recovery_validation_checks_main_before_touching_original_or_draft(self):
        environment = {'GITHUB_ACTIONS': 'true', 'GITHUB_REPOSITORY': recovery.REPO,
                       'GITHUB_EVENT_NAME': 'workflow_dispatch', 'GITHUB_REF': 'refs/heads/main',
                       'GITHUB_WORKFLOW_REF': f'{recovery.REPO}/{recovery.WORKFLOW}@refs/heads/main',
                       'GITHUB_SHA': SOURCE}
        guard = Mock()
        guard.verify.side_effect = ValueError('main pending')
        with patch.dict('os.environ', environment), patch.object(recovery, 'module', return_value=guard), \
                patch.object(recovery, 'origin') as original:
            with self.assertRaisesRegex(ValueError, 'main pending'):
                recovery.validate(Path('never-read'))
            guard.verify.assert_called_once_with(SOURCE, recovery.gh)
            original.assert_not_called()

    def test_changes_during_main_gate_snapshot_are_rejected(self):
        for mutation in ('main', 'new run', 'new attempt', 'gate failure'):
            answers = self.answers()
            if mutation == 'main': answers[7]['object']['sha'] = 'b' * 40
            if mutation == 'new run': answers[5][0]['workflow_runs'][0]['id'] += 100
            if mutation == 'new attempt': answers[6][0]['workflow_runs'][0]['run_attempt'] += 1
            if mutation == 'gate failure': answers[6][0]['workflow_runs'][0]['conclusion'] = 'failure'
            with self.subTest(mutation=mutation), self.assertRaises(ValueError):
                self.verify(answers)

    def test_recorded_acceptance_requires_exact_historical_source_run_and_attempt(self):
        original = self.answers()
        record = {workflow: {'run': 100 + index, 'attempt': 2, 'source': SOURCE}
                  for index, (workflow, _, _) in enumerate(acceptance.POLICIES)}
        replies = [original[1][0]['workflow_runs'][0], original[2],
                   original[3][0]['workflow_runs'][0], original[4]]
        client = Mock(side_effect=copy.deepcopy(replies))
        acceptance.verify_recorded(SOURCE, record, client)
        self.assertTrue(all('/git/ref/' not in call.args[1] and '/workflows/' not in call.args[1]
                            for call in client.call_args_list))
        self.assertTrue(all('/attempts/2' in call.args[1] for call in client.call_args_list))
        for change in ('source', 'attempt', 'run', 'failure', 'missing gate'):
            changed, responses = copy.deepcopy(record), copy.deepcopy(replies)
            if change == 'source': changed['homebrew.yml']['source'] = 'b' * 40
            if change == 'attempt': changed['homebrew.yml']['attempt'] = 3
            if change == 'run': changed['homebrew.yml']['run'] = 999
            if change == 'failure': responses[0]['conclusion'] = 'failure'
            if change == 'missing gate': del changed['macos.yml']
            with self.subTest(change=change), self.assertRaises(ValueError):
                acceptance.verify_recorded(SOURCE, changed, Mock(side_effect=responses))


if __name__ == '__main__':
    unittest.main()
