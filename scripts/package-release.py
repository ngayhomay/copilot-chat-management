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
    if 'dist/isc4-extension/m365-session.js' not in info['outputs']:
        raise SystemExit('M365 session capture build evidence missing. Run bun run build.')
    actual_outputs = {p.relative_to(root).as_posix() for p in extension.rglob('*') if p.is_file() and p.name != 'build-info.json'}
    actual_outputs.update({f'ISC4-Chat-Exporter-{version}.user.js', f'ISC4-Chat-Exporter-{version}.txt'})
    if set(info['outputs']) != actual_outputs:
        raise SystemExit('Built output inventory changed. Rebuild in a clean output directory.')


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    scripts = sorted(root.glob('ISC4-Chat-Exporter-*.user.js'))
    if len(scripts) != 1:
        raise SystemExit('Expected exactly one current userscript at the project root.')
    script = scripts[0]
    payload = script.read_bytes()
    metadata = re.search(rb'^// @version\s+(\d+\.\d+\.\d+)\s*$', payload, re.MULTILINE)
    if metadata is None:
        raise SystemExit('Userscript version metadata is missing or invalid.')
    version = metadata[1].decode('ascii')
    if json.loads((root / 'package.json').read_text(encoding='utf-8'))['version'] != version:
        raise SystemExit('Package version and userscript metadata disagree.')
    text_copy = root / f'ISC4-Chat-Exporter-{version}.txt'
    if script.name != f'ISC4-Chat-Exporter-{version}.user.js':
        raise SystemExit('Userscript filename and metadata version disagree.')
    if text_copy.read_bytes() != payload:
        raise SystemExit('The userscript and TXT copy must be byte-identical.')
    if re.search(rb'\bEXPORTER_VERSION\s*=\s*"' + version.encode() + rb'"', payload) is None:
        raise SystemExit('Runtime version and userscript metadata disagree.')
    verify_build(root, version)

    names = [
        script.name, text_copy.name, 'README.md', 'HUONG-DAN-VI.txt',
        'CONTRIBUTING.md', 'CHANGELOG.md', 'TEST-REPORT.md', 'LICENSE',
        'THIRD-PARTY-NOTICES.txt', 'DESIGN.md',
    ]
    files = {name: (root / name).read_bytes() for name in names}
    for directory in ('docs', 'src', 'scripts', 'extension', 'licenses', 'tests', '.github'):
        for path in sorted((root / directory).rglob('*')):
            if not path.is_file() or '__pycache__' in path.parts:
                continue
            if 'current' in path.relative_to(root / directory).parts:
                continue
            relative = path.relative_to(root).as_posix()
            if relative.startswith('tests/browser-evidence/') or relative.startswith('tests/release-evidence/2.') or relative in ('tests/node-results.tap', 'tests/browser-results.txt'):
                continue
            files[relative] = path.read_bytes()
    files['package.json'] = (root / 'package.json').read_bytes()
    files['bun.lock'] = (root / 'bun.lock').read_bytes()
    files['SHA256SUMS.txt'] = ''.join(
        f'{sha256(data).hexdigest()}  {name}\n'
        for name, data in sorted(files.items())
    ).encode('utf-8')

    output = root / 'dist'
    output.mkdir(exist_ok=True)
    extension_dir = output / 'isc4-extension'
    manifest = json.loads((extension_dir / 'manifest.json').read_text(encoding='utf-8'))
    if manifest['name'] != 'ISC4 Chat Exporter' or manifest['version'] != version:
        raise SystemExit('Built extension identity/version mismatch.')
    extension_files = {p.relative_to(extension_dir).as_posix(): p.read_bytes() for p in sorted(extension_dir.rglob('*')) if p.is_file()}
    extension_zip = output / f'ISC4-Chat-Exporter-{version}-extension.zip'
    with ZipFile(extension_zip, 'w', compression=ZIP_STORED) as bundle:
        for name, data in extension_files.items():
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0)); info.external_attr = 0o100644 << 16
            bundle.writestr(info, data)
    with ZipFile(extension_zip) as bundle:
        if bundle.testzip() is not None or any(bundle.read(name) != data for name, data in extension_files.items()):
            raise SystemExit('Built extension ZIP verification failed.')
    for name, data in extension_files.items():
        files['isc4-extension/' + name] = data
    files['SHA256SUMS.txt'] = ''.join(f'{sha256(data).hexdigest()}  {name}\n' for name, data in sorted(files.items()) if name != 'SHA256SUMS.txt').encode('utf-8')
    archive = output / f'ISC4-Chat-Exporter-{version}-full.zip'
    with ZipFile(archive, 'w', compression=ZIP_STORED) as bundle:
        for name, data in sorted(files.items()):
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.external_attr = 0o100644 << 16
            bundle.writestr(info, data)
    with ZipFile(archive) as bundle:
        if bundle.testzip() is not None or set(bundle.namelist()) != set(files):
            raise SystemExit('ZIP integrity or file inventory check failed.')
        for name, data in files.items():
            if bundle.read(name) != data:
                raise SystemExit(f'ZIP entry differs from its source: {name}')

    assets = {script.name: payload, text_copy.name: payload}
    for name, data in assets.items():
        (output / name).write_bytes(data)
    assets[archive.name] = archive.read_bytes()
    assets[extension_zip.name] = extension_zip.read_bytes()
    checksums = ''.join(
        f'{sha256(data).hexdigest()}  {name}\n'
        for name, data in sorted(assets.items())
    )
    (output / 'SHA256SUMS.txt').write_text(checksums, encoding='utf-8', newline='\n')
    print(f'Verified {len(files)} ZIP entries and {len(assets)} release assets for {version}.')
    print(f'ZIP SHA-256: {sha256(assets[archive.name]).hexdigest()}')


if __name__ == '__main__':
    main()
