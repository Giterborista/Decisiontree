"""Copy only deployment files to a flat upload/ folder without changing source files."""
import hashlib
from pathlib import Path
import shutil

ROOT = Path(__file__).resolve().parents[1]
FILES = ('app.py', 'localization.py', 'ui_fr.json', 'Questionnaire.xlsx', 'Questionnaire_FR.xlsx',
         'intro.md', 'intro_FR.md', 'Overview.png', 'Overview_FR.png', 'Feedback_form.xlsx',
         'Feedback_form_FR.xlsx', 'ELSC_Project_UI.pdf', 'ELSC_Project_UI_FR.pdf')

def main():
    target = ROOT / 'upload'
    target.mkdir(exist_ok=True)
    unexpected = set(path.name for path in target.iterdir()) - set(FILES)
    if unexpected:
        raise RuntimeError('Refusing to overwrite an upload folder containing unrelated files: ' + repr(sorted(unexpected)))
    for name in FILES:
        source = ROOT / 'WebPage_Codes_and_Docs' / name
        shutil.copy2(source, target / name)
        assert hashlib.sha256(source.read_bytes()).digest() == hashlib.sha256((target / name).read_bytes()).digest()
    print('Created upload/: 13 files, no subfolders. Upload its files beside app.py.')

if __name__ == '__main__':
    main()
