# /// script
# requires-python = ">=3.12"
# dependencies = []
# ///
# How to run: uv run scripts/package-release.py
"""Package existing build outputs; verify every ZIP entry and published checksum."""

from hashlib import sha256
import json
from pathlib import Path
import re
from zipfile import ZIP_STORED, ZipFile, ZipInfo


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    scripts = sorted(root.glob('M365-Copilot-Exporter-*.user.js'))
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
    text_copy = root / f'Copilot-{version}.txt'
    if script.name != f'M365-Copilot-Exporter-{version}.user.js':
        raise SystemExit('Userscript filename and metadata version disagree.')
    if text_copy.read_bytes() != payload:
        raise SystemExit('The userscript and TXT copy must be byte-identical.')
    if re.search(rb'\bEXPORTER_VERSION\s*=\s*"' + version.encode() + rb'"', payload) is None:
        raise SystemExit('Runtime version and userscript metadata disagree.')

    names = [
        script.name, text_copy.name, 'README.md', 'HUONG-DAN-VI.txt',
        'CONTRIBUTING.md', 'CHANGELOG.md', 'TEST-REPORT.md', 'LICENSE',
        'THIRD-PARTY-NOTICES.txt', 'CHANGES-2.2.4-to-2.2.5.diff',
    ]
    files = {name: (root / name).read_bytes() for name in names}
    for directory in ('docs', 'src', 'scripts', 'source', 'tests', '.github'):
        for path in sorted((root / directory).rglob('*')):
            if not path.is_file() or '__pycache__' in path.parts:
                continue
            if 'current' in path.relative_to(root / directory).parts:
                continue
            files[path.relative_to(root).as_posix()] = path.read_bytes()
    files['package.json'] = (root / 'package.json').read_bytes()
    files['SHA256SUMS.txt'] = ''.join(
        f'{sha256(data).hexdigest()}  {name}\n'
        for name, data in sorted(files.items())
    ).encode('utf-8')

    output = root / 'dist'
    output.mkdir(exist_ok=True)
    archive = output / f'M365-Copilot-Exporter-{version}.zip'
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
    checksums = ''.join(
        f'{sha256(data).hexdigest()}  {name}\n'
        for name, data in sorted(assets.items())
    )
    (output / 'SHA256SUMS.txt').write_text(checksums, encoding='utf-8', newline='\n')
    print(f'Verified {len(files)} ZIP entries and {len(assets)} release assets for {version}.')
    print(f'ZIP SHA-256: {sha256(assets[archive.name]).hexdigest()}')


if __name__ == '__main__':
    main()
