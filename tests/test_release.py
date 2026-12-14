"""Release safety checks use temporary fake builds, never modify real artifacts."""
from hashlib import sha256
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest

spec = importlib.util.spec_from_file_location('release', Path(__file__).resolve().parents[1] / 'scripts/package-release.py')
release = importlib.util.module_from_spec(spec)
spec.loader.exec_module(release)


class ReleaseEvidenceTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory(prefix='isc4-release-test-')
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.version = '3.2.0'
        self.info_path = self.root / 'dist/isc4-extension/build-info.json'
        paths = ['package.json', 'bun.lock', 'LICENSE', 'THIRD-PARTY-NOTICES.txt',
                 'scripts/build.js', 'scripts/package-release.py', 'extension/m365-auth.js', 'extension/manifest.json',
                 'licenses/KaTeX-LICENSE.txt']
        paths.extend('dist/isc4-extension/' + name for name in release.EXTENSION_FILES)
        for name in paths:
            self.write(name, name)
        inputs = release.build_input_paths(self.root)
        outputs = set(paths) - inputs
        self.info = {'schemaVersion': 1, 'version': self.version,
                     'inputs': self.hashes(inputs), 'outputs': self.hashes(outputs)}
        self.save_info()

    def write(self, name, content):
        path = self.root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content, encoding='utf-8')

    def hashes(self, paths):
        return {name: sha256((self.root / name).read_bytes()).hexdigest() for name in paths}

    def save_info(self):
        self.info_path.write_text(json.dumps(self.info), encoding='utf-8')

    def test_unchanged_build_is_accepted(self):
        release.verify_build(self.root, self.version)

    def test_changed_source_or_output_is_rejected(self):
        for name in ('extension/m365-auth.js', 'dist/isc4-extension/background.js'):
            with self.subTest(name=name):
                self.write(name, 'changed after build')
                with self.assertRaisesRegex(SystemExit, 'Stale or changed'):
                    release.verify_build(self.root, self.version)
                self.write(name, name)

    def test_new_source_or_output_is_rejected(self):
        for name in ('src/added.js', 'dist/isc4-extension/unexpected.txt'):
            with self.subTest(name=name):
                self.write(name, 'new file')
                with self.assertRaisesRegex(SystemExit, 'inventory changed'):
                    release.verify_build(self.root, self.version)
                (self.root / name).unlink()

    def test_missing_evidence_or_wrong_version_is_rejected(self):
        with self.assertRaisesRegex(SystemExit, 'version mismatch'):
            release.verify_build(self.root, '9.9.9')
        self.info_path.unlink()
        with self.assertRaisesRegex(SystemExit, 'missing or invalid'):
            release.verify_build(self.root, self.version)

    def test_missing_auth_ui_evidence_is_rejected(self):
        name = 'dist/isc4-extension/m365-ui.css'
        del self.info['outputs'][name]
        (self.root / name).unlink()
        self.save_info()
        with self.assertRaisesRegex(SystemExit, 'Extension build evidence incomplete'):
            release.verify_build(self.root, self.version)

    def test_legacy_bundle_even_with_evidence_is_rejected(self):
        name = 'dist/isc4-extension/m365-session.js'
        self.write(name, 'legacy bundle')
        self.info['outputs'].update(self.hashes([name]))
        self.save_info()
        with self.assertRaisesRegex(SystemExit, 'unexpected'):
            release.verify_build(self.root, self.version)

    def test_unsafe_path_and_invalid_hash_are_rejected(self):
        self.info['inputs']['../outside.txt'] = '0' * 64
        self.save_info()
        with self.assertRaisesRegex(SystemExit, 'unsafe path'):
            release.verify_build(self.root, self.version)
        del self.info['inputs']['../outside.txt']
        self.info['inputs']['extension/m365-auth.js'] = 'invalid'
        self.save_info()
        with self.assertRaisesRegex(SystemExit, 'invalid SHA-256'):
            release.verify_build(self.root, self.version)


if __name__ == '__main__':
    unittest.main()
