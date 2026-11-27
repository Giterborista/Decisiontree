"""Read-only comparison with runtime files separately retrieved from the host."""
import argparse
import hashlib
from pathlib import Path
from build_flat_upload import FILES, ROOT

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('retrieved_directory', type=Path)
    args = parser.parse_args()
    differences = 0
    for name in FILES:
        retrieved = args.retrieved_directory / name
        packaged = ROOT / 'WebPage_Codes_and_Docs' / name
        if not retrieved.is_file():
            status = 'MISSING'
        elif hashlib.sha256(retrieved.read_bytes()).digest() == hashlib.sha256(packaged.read_bytes()).digest():
            status = 'MATCH'
        elif name == 'ELSC_Project_UI.pdf':
            status = 'DIFFERS (release intentionally replaces obsolete English guide)'
        else:
            status = 'DIFFERS'
        print(status + ': ' + name)
        differences += status != 'MATCH'
    print('Review differences before identifying this candidate with the deployed site.')
    return int(bool(differences))

if __name__ == '__main__':
    raise SystemExit(main())
