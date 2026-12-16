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

    def signing_environment(self):
        return {'GITHUB_ACTIONS': 'true', 'GITHUB_REPOSITORY': recovery.REPO,
                'GITHUB_EVENT_NAME': 'workflow_dispatch', 'GITHUB_REF': 'refs/heads/main',
                'GITHUB_WORKFLOW_REF': f'{recovery.REPO}/{recovery.WORKFLOW}@refs/heads/main',
                'GITHUB_SHA': 'a' * 40, 'GITHUB_RUN_ID': '999', 'GITHUB_RUN_ATTEMPT': '2'}

    def signed_statement(self, assets):
        return {'_type': 'https://in-toto.io/Statement/v1', 'predicateType': recovery.SLSA_TYPE,
                'subject': recovery.expected_subjects(assets),
                'predicate': recovery.standard_predicate(self.signing_environment())}

    def signing_assets(self):
        return {n: {'size': 1, 'sha256': hashlib.sha256(n.encode()).hexdigest()}
                for n in assets.CORE + [recovery.ORIGIN_EVIDENCE]}

    def test_fixed_origin_record_binds_original_inputs_and_all_assets(self):
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            self.fixture(directory)
            original = assets.prepare(directory)
            artifact = {'digest': 'sha256:' + 'b' * 64}
            source = {'source_commit': recovery.SOURCE, 'source_tree': 'c' * 40, 'source_parents': ['d' * 40]}
            with patch.object(recovery.darwin, 'source_metadata', return_value=source):
                selected = copy.deepcopy(original)
                evidence = recovery.write_origin_evidence(directory, artifact, selected)
                first = (directory / recovery.ORIGIN_EVIDENCE).read_bytes()
                with patch.dict('os.environ', {'GITHUB_SHA': 'e' * 40, 'GITHUB_RUN_ID': '1234'}):
                    recovery.write_origin_evidence(directory, artifact, copy.deepcopy(original))
                self.assertEqual(first, (directory / recovery.ORIGIN_EVIDENCE).read_bytes())
            self.assertEqual(evidence['source'], source)
            self.assertEqual(evidence['tag'], recovery.TAG)
            self.assertEqual(evidence['release_id'], recovery.RELEASE)
            self.assertEqual(evidence['accepted'], {'run_id': int(recovery.RUN), 'attempt': 1,
                             'artifact_id': recovery.ARTIFACT, 'artifact_sha256': 'b' * 64})
            self.assertEqual(evidence['accepted_assets'], original)
            self.assertEqual(len(selected), 27)
            self.assertEqual(len(recovery.expected_subjects(selected)), 12)
            lines = (directory / recovery.SUBJECTS_FILE).read_bytes().splitlines()
            self.assertEqual(len(lines), 12)
            self.assertTrue(first.endswith(b'\n') and b'\r' not in first)
            for line in lines:
                digest, name = line.decode().split()
                self.assertEqual(digest, selected[name]['sha256'])

    def test_standard_statement_rejects_identity_predicate_and_subject_mutations(self):
        selected = self.signing_assets()
        expected = self.signed_statement(selected)
        predicate = expected['predicate']
        subjects = expected['subject']
        self.assertTrue(recovery.matches_statement(expected, subjects, predicate))
        mutations = [
            ('predicateType',), ('buildType',), ('repository',), ('workflow',), ('ref',),
            ('event_name',), ('repository_id',), ('repository_owner_id',), ('runner_environment',),
            ('publisher source',), ('builder',), ('invocation',), ('extra predicate',),
            ('missing core',), ('missing origin',), ('extra subject',), ('duplicate subject',), ('hash',),
        ]
        for (change,) in mutations:
            with self.subTest(change=change):
                bad = copy.deepcopy(expected)
                build = bad['predicate']['buildDefinition']
                if change == 'predicateType': bad['predicateType'] = 'wrong'
                if change == 'buildType': build['buildType'] = 'https://github.com/harumiWeb/xlflow/release-recovery/v1'
                if change == 'repository': build['externalParameters']['workflow']['repository'] = 'https://github.com/foreign/repo'
                if change == 'workflow': build['externalParameters']['workflow']['path'] = '.github/workflows/release.yml'
                if change == 'ref': build['externalParameters']['workflow']['ref'] = f'refs/tags/{recovery.TAG}'
                if change in ('event_name', 'repository_id', 'repository_owner_id', 'runner_environment'):
                    build['internalParameters']['github'][change] = 'wrong'
                if change == 'publisher source': build['resolvedDependencies'][0]['digest']['gitCommit'] = recovery.SOURCE
                if change == 'builder': bad['predicate']['runDetails']['builder']['id'] = 'wrong'
                if change == 'invocation': bad['predicate']['runDetails']['metadata']['invocationId'] = 'wrong'
                if change == 'extra predicate': bad['predicate']['unverified'] = True
                if change == 'missing core': bad['subject'] = bad['subject'][1:]
                if change == 'missing origin': bad['subject'] = [s for s in bad['subject'] if s['name'] != recovery.ORIGIN_EVIDENCE]
                if change == 'extra subject': bad['subject'].append({'name': 'extra', 'digest': {'sha256': 'f' * 64}})
                if change == 'duplicate subject': bad['subject'].append(bad['subject'][0])
                if change == 'hash': bad['subject'][0]['digest']['sha256'] = 'f' * 64
                self.assertFalse(recovery.matches_statement(bad, subjects, predicate))

    def test_wrong_signed_original_metadata_cannot_be_substituted(self):
        selected = self.signing_assets()
        expected = self.signed_statement(selected)
        for field in ('tag', 'source', 'run', 'attempt', 'artifact', 'artifact_sha256', 'release', 'asset_hash'):
            with self.subTest(field=field):
                changed_metadata_hash = hashlib.sha256(('wrong original ' + field).encode()).hexdigest()
                bad = copy.deepcopy(expected)
                next(s for s in bad['subject'] if s['name'] == recovery.ORIGIN_EVIDENCE)['digest']['sha256'] = changed_metadata_hash
                self.assertFalse(recovery.matches_statement(bad, expected['subject'], expected['predicate']))

    def test_every_core_and_origin_requires_one_complete_cryptographically_verified_statement(self):
        selected = self.signing_assets()
        statement = self.signed_statement(selected)
        verified = [{'verificationResult': {'statement': statement}}]
        with patch.object(recovery, 'gh', return_value=verified) as verifier:
            recovery.verify_attestations(Path('candidates'), selected, self.signing_environment())
        self.assertEqual(verifier.call_count, 12)
        for call in verifier.call_args_list:
            argv = call.args
            self.assertEqual(argv[:2], ('attestation', 'verify'))
            for flag in ('--signer-workflow', '--signer-digest', '--source-digest', '--source-ref', '--deny-self-hosted-runners', '--predicate-type'):
                self.assertIn(flag, argv)
        incomplete = copy.deepcopy(statement)
        incomplete['subject'] = incomplete['subject'][:1]
        with patch.object(recovery, 'gh', return_value=[{'verificationResult': {'statement': incomplete}}]):
            with self.assertRaises(ValueError):
                recovery.verify_attestations(Path('.'), selected, self.signing_environment())

    def test_incomplete_recovery_invocation_identity_is_rejected(self):
        for key in ('GITHUB_RUN_ID', 'GITHUB_RUN_ATTEMPT'):
            with self.subTest(key=key), self.assertRaises(ValueError):
                recovery.standard_predicate({**self.signing_environment(), key: ''})


if __name__ == '__main__':
    unittest.main()
