import copy
import hashlib
import importlib.util
import io
import json
from pathlib import Path
import tarfile
import tempfile
import unittest
from unittest.mock import patch
import zipfile


def load(name, filename):
    spec = importlib.util.spec_from_file_location(name, Path(__file__).with_name(filename))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


assets = load('asset_tests', 'publication-assets.py')
recovery = load('recovery_tests', 'recover-v040-publication.py')


class PublicationTests(unittest.TestCase):
    def fixture(self, directory):
        for name in assets.CORE + assets.EVIDENCE:
            (directory / name).write_bytes(b'' if name.startswith('vet-') else name.encode())

    def test_empty_logs_survive_transport_without_changing_original_bytes(self):
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            self.fixture(directory)
            original = {p.name: p.read_bytes() for p in directory.iterdir()}
            selected = assets.prepare(directory)
            bundle = (directory / assets.BUNDLE).read_bytes()
            self.assertNotIn('vet-darwin-arm64.log', selected)
            self.assertTrue(all(item['size'] > 0 for item in selected.values()))
            with tarfile.open(fileobj=io.BytesIO(bundle)) as archive:
                self.assertEqual(sorted(archive.getnames()), sorted(assets.EVIDENCE))
                for name in assets.EVIDENCE:
                    self.assertEqual(archive.extractfile(name).read(), original[name])
            self.assertEqual(assets.prepare(directory), selected)
            self.assertEqual((directory / assets.BUNDLE).read_bytes(), bundle)
            for name, data in original.items():
                self.assertEqual((directory / name).read_bytes(), data)

    def test_missing_or_empty_core_is_rejected_before_bundle(self):
        for mutation in ('empty', 'missing'):
            with self.subTest(mutation=mutation), tempfile.TemporaryDirectory() as temp:
                directory = Path(temp)
                self.fixture(directory)
                target = directory / assets.CORE[0]
                if mutation == 'empty':
                    target.write_bytes(b'')
                else:
                    target.unlink()
                with self.assertRaises(ValueError):
                    assets.prepare(directory)
                self.assertFalse((directory / assets.BUNDLE).exists())

    def test_existing_asset_mismatch_extra_and_duplicate_never_overwrite(self):
        selected = {'known': {'size': 1, 'sha256': 'a' * 64}}
        release = {'id': recovery.RELEASE, 'tag_name': recovery.TAG, 'draft': True,
                   'prerelease': False, 'published_at': None, 'assets': [
                       {'name': 'known', 'state': 'uploaded', 'size': 1, 'digest': 'sha256:' + 'a' * 64}]}
        self.assertEqual(recovery.validate_assets(release, selected), [])
        for change in ('hash', 'size', 'state', 'extra', 'duplicate', 'public', 'identity'):
            with self.subTest(change=change):
                mutated = copy.deepcopy(release)
                if change == 'hash': mutated['assets'][0]['digest'] = 'sha256:' + 'b' * 64
                if change == 'size': mutated['assets'][0]['size'] = 2
                if change == 'state': mutated['assets'][0]['state'] = 'starter'
                if change == 'extra': mutated['assets'][0]['name'] = 'unknown'
                if change == 'duplicate': mutated['assets'] *= 2
                if change == 'public': mutated.update(draft=False, published_at='now')
                if change == 'identity': mutated['id'] += 1
                with self.assertRaises(ValueError):
                    recovery.validate_assets(mutated, selected)

    def test_recovery_context_does_not_impersonate_a_tag_push(self):
        good = {'GITHUB_ACTIONS': 'true', 'GITHUB_REPOSITORY': recovery.REPO,
                'GITHUB_EVENT_NAME': 'workflow_dispatch', 'GITHUB_REF': 'refs/heads/main',
                'GITHUB_WORKFLOW_REF': f'{recovery.REPO}/{recovery.WORKFLOW}@refs/heads/main',
                'GITHUB_SHA': 'a' * 40}
        recovery.context(good)
        for key in good:
            with self.subTest(key=key), self.assertRaises(ValueError):
                recovery.context({**good, key: 'wrong'})

    def test_sealed_artifact_rejects_candidate_tampering_and_wrong_zip(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            directory = root / 'candidates'
            directory.mkdir()
            (directory / 'vet.log').write_bytes(b'')
            with zipfile.ZipFile(root / 'accepted-artifact.zip', 'w') as archive:
                archive.writestr('vet.log', b'')
            digest = hashlib.sha256((root / 'accepted-artifact.zip').read_bytes()).hexdigest()
            recovery.bind_archive(directory, {'digest': 'sha256:' + digest})
            (directory / 'vet.log').write_bytes(b'not the accepted empty file')
            with self.assertRaises(ValueError):
                recovery.bind_archive(directory, {'digest': 'sha256:' + digest})
            (directory / 'vet.log').write_bytes(b'')
            with self.assertRaises(ValueError):
                recovery.bind_archive(directory, {'digest': 'sha256:' + '0' * 64})

    def test_normal_homebrew_context_is_still_required(self):
        homebrew = recovery.module('normal_homebrew_guard_test', 'homebrew.py')
        with patch.dict('os.environ', {}, clear=True), patch.object(homebrew, 'publish_verified_context') as core:
            with self.assertRaises(ValueError):
                homebrew.publish(Path('.'), recovery.TAG, recovery.SOURCE)
            core.assert_not_called()

    def test_native_verifier_mutation_is_confined_to_temporary_copy(self):
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            original = b'accepted checksum\n'
            (directory / 'checksums-darwin.txt').write_bytes(original)
            def mutate(copied, *args):
                (copied / 'checksums-darwin.txt').write_bytes(b'changed checksum\r\n')
            with patch.object(recovery.darwin, 'verify', side_effect=mutate):
                recovery.verify_native_copy(directory)
            self.assertEqual((directory / 'checksums-darwin.txt').read_bytes(), original)

    def test_original_run_tag_and_acceptance_are_mandatory(self):
        run = {'repository': {'full_name': recovery.REPO}, 'head_sha': recovery.SOURCE,
               'head_branch': recovery.TAG, 'event': 'push', 'path': '.github/workflows/release.yml',
               'run_attempt': 1, 'status': 'completed', 'conclusion': 'failure'}
        names = ['build-windows', 'build-linux', 'build-darwin (macos-15, arm64)',
                 'build-darwin (macos-15-intel, x86_64)', 'Release acceptance']
        jobs = {'total_count': len(names), 'jobs': [{'name': n, 'conclusion': 'success'} for n in names]}
        artifact = {'expired': False, 'workflow_run': {'id': int(recovery.RUN), 'head_sha': recovery.SOURCE},
                    'name': f'release-verified-{recovery.SOURCE}-1', 'digest': 'sha256:' + 'a' * 64}
        ref = {'object': {'type': 'tag', 'sha': '50f35d1df761c8ef7a17a4ec492f6c27c6622d86'}}
        tag = {'object': {'type': 'commit', 'sha': recovery.SOURCE,
                          'url': f'https://api.github.com/repos/{recovery.REPO}/git/commits/{recovery.SOURCE}'}}
        answers = [run, jobs, artifact, ref, tag]
        with patch.object(recovery, 'gh', side_effect=copy.deepcopy(answers)):
            recovery.origin()
        for mutation in ('source', 'attempt', 'gate', 'expired', 'tag'):
            bad = copy.deepcopy(answers)
            if mutation == 'source': bad[0]['head_sha'] = 'b' * 40
            if mutation == 'attempt': bad[0]['run_attempt'] = 2
            if mutation == 'gate': bad[1]['jobs'][0]['conclusion'] = 'skipped'
            if mutation == 'expired': bad[2]['expired'] = True
            if mutation == 'tag': bad[4]['object']['sha'] = 'b' * 40
            with self.subTest(mutation=mutation), patch.object(recovery, 'gh', side_effect=bad):
                with self.assertRaises(ValueError):
                    recovery.origin()


if __name__ == '__main__':
    unittest.main()
