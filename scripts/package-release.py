# /// script
# requires-python = ">=3.12"
# dependencies = []
# ///
# How to run: uv run scripts/package-release.py
"""Package existing build outputs; verify every ZIP entry and published checksum."""

from hashlib import sha256
import json
from pathlib import Path, PurePosixPath
import re
from zipfile import ZIP_STORED, ZipFile, ZipInfo


def build_input_paths(root: Path) -> set[str]:
    names = {'package.json', 'bun.lock', 'LICENSE', 'THIRD-PARTY-NOTICES.txt',
             'scripts/build.js', 'scripts/package-release.py'}
    for directory in ('src', 'extension', 'licenses'):
        names.update(p.relative_to(root).as_posix() for p in (root / directory).rglob('*') if p.is_file())
    return names


def verify_build(root: Path, version: str) -> None:
    """Reject stale source, changed output bytes and unexpected packaged files."""
    extension = root / 'dist' / 'isc4-extension'
    try:
        info = json.loads((extension / 'build-info.json').read_text(encoding='utf-8'))
    except (OSError, ValueError) as error:
        raise SystemExit('Build evidence missing or invalid. Run bun run build before packaging.') from error
    if not isinstance(info, dict) or info.get('schemaVersion') != 1 or info.get('version') != version:
        raise SystemExit('Build evidence version mismatch. Run bun run build.')
    for group in ('inputs', 'outputs'):
        inventory = info.get(group)
        if not isinstance(inventory, dict) or not inventory:
            raise SystemExit('Build evidence inventory is invalid. Run bun run build.')
        for name, expected in inventory.items():
            path = PurePosixPath(name)
            if not name or path.is_absolute() or '..' in path.parts or '\\' in name or ':' in name or str(path) != name:
                raise SystemExit('Build evidence contains an unsafe path.')
            if not isinstance(expected, str) or not re.fullmatch('[0-9a-f]{64}', expected):
                raise SystemExit('Build evidence contains an invalid SHA-256.')
            try:
                actual = sha256((root / name).read_bytes()).hexdigest()
            except OSError as error:
                raise SystemExit(f'Build file missing: {name}. Run bun run build.') from error
            if actual != expected:
                raise SystemExit(f'Stale or changed build file: {name}. Run bun run build.')
    if set(info['inputs']) != build_input_paths(root):
        raise SystemExit('Build source inventory changed. Run bun run build.')
    expected_outputs = {f'dist/isc4-extension/{name}' for name in EXTENSION_FILES}
    if set(info['outputs']) != expected_outputs:
        raise SystemExit('Extension build evidence incomplete or unexpected. Run bun run build.')
    actual_outputs = {p.relative_to(root).as_posix() for p in extension.rglob('*') if p.is_file() and p != extension / 'build-info.json'}
    if expected_outputs != actual_outputs:
        raise SystemExit('Built output inventory changed. Rebuild in a clean output directory.')


EXTENSION_FILES = {
    'manifest.json', 'background.js', 'workspace.html', 'workspace.js', 'workspace.css',
    'popup.html', 'popup.js', 'popup.css', 'm365-ui.css', 'LICENSE',
    'THIRD-PARTY-NOTICES.txt', 'licenses/KaTeX-LICENSE.txt',
}


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    version = json.loads((root / 'package.json').read_text(encoding='utf-8'))['version']
    if not re.fullmatch(r'\d+\.\d+\.\d+', version):
        raise SystemExit('Invalid version.')
    verify_build(root, version)
    output = root / 'dist'
    extension_dir = output / 'isc4-extension'
    extension_files = {name: (extension_dir / name).read_bytes() for name in sorted(EXTENSION_FILES)}
    manifest = json.loads(extension_files['manifest.json'])
    if manifest['name'] != 'ISC4 Chat Exporter' or manifest['version'] != version:
        raise SystemExit('Built extension identity/version mismatch.')
    if manifest.get('content_scripts') or 'identity' not in manifest['permissions']:
        raise SystemExit('Expected an on-demand extension with Microsoft sign-in.')
    archive = output / f'ISC4-Chat-Exporter-{version}-extension.zip'
    with ZipFile(archive, 'w', compression=ZIP_STORED) as bundle:
        for name, data in extension_files.items():
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.create_system = 3  # Encode the same Unix file mode on Windows and CI.
            info.external_attr = 0o100644 << 16
            bundle.writestr(info, data)
    with ZipFile(archive) as bundle:
        if bundle.testzip() is not None or set(bundle.namelist()) != EXTENSION_FILES:
            raise SystemExit('ZIP integrity or file inventory check failed.')
        for name, data in extension_files.items():
            if bundle.read(name) != data:
                raise SystemExit(f'ZIP entry differs from its source: {name}')
    checksum = f'{sha256(archive.read_bytes()).hexdigest()}  {archive.name}\n'
    (output / 'SHA256SUMS.txt').write_text(checksum, encoding='utf-8', newline='\n')
    print(f'Verified {len(extension_files)} extension files. SHA-256: {checksum.strip()}')


if __name__ == '__main__':
    main()
