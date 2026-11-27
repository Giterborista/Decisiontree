"""Create a checked local ZIP from manifest-listed files. Does not upload anything."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]

def main():
    subprocess.run([sys.executable, '-B', str(ROOT / 'scripts/verify_release.py')], check=True)
    manifest = json.loads((ROOT / 'verification/MANIFEST.json').read_text())
    files = sorted(manifest['files']) + ['verification/MANIFEST.json']
    target = ROOT.parent / (ROOT.name + '.zip')
    with ZipFile(target, 'w', compression=ZIP_DEFLATED) as package:
        for name in files:
            package.write(ROOT / name, ROOT.name + '/' + name)
    with ZipFile(target) as package:
        assert package.testzip() is None
        assert len(package.namelist()) == len(files)
        for name, record in manifest['files'].items():
            assert hashlib.sha256(package.read(ROOT.name + '/' + name)).hexdigest() == record['sha256'], name
    digest = hashlib.sha256(target.read_bytes()).hexdigest()
    target.with_suffix('.zip.sha256').write_text(digest + '  ' + target.name + '\n')
    print('Verified local review archive: ' + target.name + ' (' + str(len(files)) + ' files)')

if __name__ == '__main__':
    main()
