import copy
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch


def load(name, filename):
    spec = importlib.util.spec_from_file_location(name, Path(__file__).with_name(filename))
    result = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(result)
    return result


recovery = load('continuation_recovery', 'recover-v040-publication.py')
gates = load('continuation_gates', 'main-acceptance.py')
ENV = {'GITHUB_ACTIONS': 'true', 'GITHUB_REPOSITORY': recovery.REPO,
       'GITHUB_EVENT_NAME': 'workflow_dispatch', 'GITHUB_REF': 'refs/heads/main',
       'GITHUB_WORKFLOW_REF': f'{recovery.REPO}/{recovery.WORKFLOW}@refs/heads/main',
       'GITHUB_SHA': 'a' * 40, 'GITHUB_RUN_ID': '999', 'GITHUB_RUN_ATTEMPT': '2'}
ACCEPTED = {name: {'source': ENV['GITHUB_SHA'], 'run': 100 + i, 'attempt': 1}
            for i, name in enumerate(('homebrew.yml', 'macos.yml'))}


class RecoveryContinuation(unittest.TestCase):
    def record(self):
        return recovery.publication_record(ACCEPTED, {**ENV, 'GITHUB_RUN_ATTEMPT': '1'})

    def publisher(self):
        run = {'id': 999, 'run_attempt': 1, 'repository': {'full_name': recovery.REPO},
               'head_sha': ENV['GITHUB_SHA'], 'head_branch': 'main', 'event': 'workflow_dispatch',
               'path': recovery.WORKFLOW, 'status': 'completed', 'conclusion': 'failure'}
        # The overall original run can have failed only in a downstream job.
        job = {'id': 5, 'run_id': 999, 'head_sha': ENV['GITHUB_SHA'], 'name': 'publish',
               'status': 'completed', 'conclusion': 'success', 'runner_id': 88, 'steps': [{
                   'name': "Verify every subject's recovery identity and signed original origin, then publish",
                   'status': 'completed', 'conclusion': 'success'}]}
        return [run, [{'total_count': 1, 'jobs': [job]}]]

    def test_downstream_context_reuses_only_the_successful_recorded_publisher(self):
        environment = {**ENV, 'RECOVERY_PUBLICATION': json.dumps(self.record())}
        with patch.object(recovery, 'module', return_value=gates), \
                patch.object(gates, 'verify_recorded') as historical, \
                patch.object(recovery, 'gh', side_effect=self.publisher()) as client:
            record = recovery.published_context(environment)
        historical.assert_called_once_with(ENV['GITHUB_SHA'], ACCEPTED, client)
        self.assertEqual(record['attempt'], 1)
        self.assertTrue(all('/attempts/1' in call.args[1] for call in client.call_args_list))
        self.assertEqual(recovery.publication_environment(record, environment)['GITHUB_RUN_ATTEMPT'], '1')

    def test_missing_or_foreign_record_cannot_authorize_a_new_dispatch(self):
        for change in ('missing', 'source', 'run', 'attempt', 'release', 'tag', 'binary_source', 'extra'):
            record = self.record()
            if change in ('source', 'tag', 'binary_source'): record[change] = 'wrong'
            if change in ('run', 'release'): record[change] += 1
            if change == 'attempt': record['attempt'] = 3
            if change == 'extra': record['untrusted'] = True
            environment = {**ENV, 'RECOVERY_PUBLICATION': json.dumps(record)}
            if change == 'missing': environment.pop('RECOVERY_PUBLICATION')
            with self.subTest(change=change), patch.object(recovery, 'gh') as client:
                with self.assertRaises(ValueError):
                    recovery.published_context(environment)
                client.assert_not_called()

    def test_all_twelve_subjects_require_the_original_attempt_predicate(self):
        assets = {name: {'sha256': 'a' * 64} for name in recovery.transport.CORE + [recovery.ORIGIN_EVIDENCE]}
        original = recovery.publication_environment(self.record(), ENV)
        statement = {'_type': 'https://in-toto.io/Statement/v1', 'predicateType': recovery.SLSA_TYPE,
                     'subject': recovery.expected_subjects(assets), 'predicate': recovery.standard_predicate(original)}
        verified = [{'verificationResult': {'statement': statement}}]
        with patch.object(recovery, 'gh', return_value=verified) as verifier:
            recovery.verify_attestations(Path('candidates'), assets, original)
            self.assertEqual(verifier.call_count, 12)
        with patch.object(recovery, 'gh', return_value=verified), self.assertRaises(ValueError):
            recovery.verify_attestations(Path('candidates'), assets, ENV)

    def test_failed_missing_or_foreign_original_publish_is_rejected(self):
        environment = {**ENV, 'RECOVERY_PUBLICATION': json.dumps(self.record())}
        for mutation in ('source', 'workflow', 'event', 'attempt', 'missing job', 'failed job',
                         'skipped step', 'no step', 'runner zero', 'truncated jobs'):
            replies = self.publisher()
            if mutation == 'source': replies[0]['head_sha'] = 'b' * 40
            if mutation == 'workflow': replies[0]['path'] = '.github/workflows/foreign.yml'
            if mutation == 'event': replies[0]['event'] = 'push'
            if mutation == 'attempt': replies[0]['run_attempt'] = 2
            page = replies[1][0]
            if mutation == 'missing job': page.update(total_count=0, jobs=[])
            if mutation == 'failed job': page['jobs'][0]['conclusion'] = 'failure'
            if mutation == 'skipped step': page['jobs'][0]['steps'][0]['conclusion'] = 'skipped'
            if mutation == 'no step': page['jobs'][0]['steps'] = []
            if mutation == 'runner zero': page['jobs'][0]['runner_id'] = 0
            if mutation == 'truncated jobs': page['total_count'] += 1
            with self.subTest(mutation=mutation), patch.object(recovery, 'module', return_value=gates), \
                    patch.object(recovery, 'gh', side_effect=replies), patch.object(gates, 'verify_recorded') as historical:
                with self.assertRaises(ValueError):
                    recovery.published_context(environment)
                historical.assert_not_called()

    def plan(self, missing=None):
        return {'assets': {'known': {'size': 1, 'sha256': 'a' * 64}},
                'missing': missing or [], 'publication': self.record()}

    def test_downstream_only_executes_original_signature_and_public_bytes_checks(self):
        homebrew = Mock()
        with patch.dict('os.environ', ENV), patch.object(recovery, 'validate', return_value=(self.plan(), {})) as validate, \
                patch.object(recovery, 'recovery_main_gates') as current_main, \
                patch.object(recovery, 'verify_attestations') as signatures, \
                patch.object(recovery, 'module', return_value=homebrew), patch.object(recovery.subprocess, 'run') as effect:
            recovery.execute('homebrew', Path('candidates'))
        validate.assert_called_once_with(Path('candidates'), published=True)
        self.assertEqual(signatures.call_args.args[2]['GITHUB_RUN_ATTEMPT'], '1')
        self.assertEqual(signatures.call_args.args[2]['GITHUB_SHA'], ENV['GITHUB_SHA'])
        current_main.assert_not_called()
        effect.assert_not_called()  # No edit, upload, signing or republish path.
        homebrew.publish_verified_context.assert_called_once_with(Path('candidates'), recovery.TAG,
                                                                  recovery.SOURCE, recovery.RUN, recovery.ATTEMPT)

    def test_signature_failure_or_missing_public_asset_prevents_tap_operation(self):
        for missing in ([], ['recovery-origin.json']):
            with patch.dict('os.environ', ENV), patch.object(recovery, 'validate', return_value=(self.plan(missing), {})), \
                    patch.object(recovery, 'verify_attestations', side_effect=ValueError('wrong original signature')), \
                    patch.object(recovery, 'module') as tap:
                with self.assertRaises(ValueError):
                    recovery.execute('homebrew', Path('candidates'))
                tap.assert_not_called()

    def test_required_public_state_and_original_asset_hash_are_not_relaxed(self):
        assets = self.plan()['assets']
        release = {'id': recovery.RELEASE, 'tag_name': recovery.TAG, 'draft': False, 'prerelease': False,
                   'published_at': 'now', 'assets': [{'name': 'known', 'size': 1, 'state': 'uploaded',
                                                     'digest': 'sha256:' + 'a' * 64}]}
        self.assertEqual(recovery.validate_assets(release, assets, published=True), [])
        for mutation in ('draft', 'hash'):
            changed = copy.deepcopy(release)
            if mutation == 'draft': changed.update(draft=True, published_at=None)
            if mutation == 'hash': changed['assets'][0]['digest'] = 'sha256:' + 'b' * 64
            with self.assertRaises(ValueError):
                recovery.validate_assets(changed, assets, published=True)

    def test_changed_gate_at_effect_boundary_prevents_upload_signing_or_publication(self):
        for command in ('stage', 'sign-check', 'publish'):
            plan = self.plan(['new'] if command == 'stage' else [])
            with self.subTest(command=command), patch.dict('os.environ', ENV), \
                    patch.object(recovery, 'validate', return_value=(plan, {})), \
                    patch.object(recovery, 'verify_attestations'), patch.object(recovery, 'origin'), \
                    patch.object(recovery, 'gh', return_value={}), patch.object(recovery, 'validate_assets', return_value=[]), \
                    patch.object(recovery, 'recovery_main_gates', side_effect=ValueError('acceptance changed')), \
                    patch.object(recovery.subprocess, 'run') as effect:
                with self.assertRaisesRegex(ValueError, 'acceptance changed'):
                    recovery.execute(command, Path('candidates'))
                effect.assert_not_called()

    def test_receipt_is_emitted_only_after_successful_public_readback(self):
        for readback in ('success', 'failed'):
            with tempfile.TemporaryDirectory() as temp:
                output = Path(temp) / 'job-output'
                events = []
                def state(*args, **kwargs):
                    events.append('public' if kwargs.get('published') else 'draft')
                    if readback == 'failed' and kwargs.get('published'):
                        raise ValueError('public readback failed; inspect live state')
                    return []
                with patch.dict('os.environ', {**ENV, 'GITHUB_OUTPUT': str(output)}), \
                        patch.object(recovery, 'validate', return_value=(self.plan(), {})), \
                        patch.object(recovery, 'verify_attestations', side_effect=lambda *a: events.append('signatures')), \
                        patch.object(recovery, 'origin', side_effect=lambda: events.append('original')), \
                        patch.object(recovery, 'gh', return_value={}), patch.object(recovery, 'validate_assets', side_effect=state), \
                        patch.object(recovery, 'recovery_main_gates', side_effect=lambda: events.append('final gates') or ACCEPTED), \
                        patch.object(recovery.subprocess, 'run', side_effect=lambda *a, **k: events.append('edit')):
                    if readback == 'failed':
                        with self.assertRaises(ValueError):
                            recovery.execute('publish', Path('candidates'))
                        self.assertFalse(output.exists())
                    else:
                        recovery.execute('publish', Path('candidates'))
                        record = json.loads(output.read_text().strip().split('=', 1)[1])
                        self.assertEqual(record, recovery.publication_record(ACCEPTED, ENV))
                self.assertEqual(events, ['signatures', 'draft', 'original', 'final gates', 'edit', 'public'])


if __name__ == '__main__':
    unittest.main()
