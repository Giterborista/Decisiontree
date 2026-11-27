"""Check the local candidate. --publication additionally requires actual team decisions."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import subprocess
import sys
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from export_questionnaires import build as build_questionnaire
from generate_example import build as build_example
from build_flat_upload import FILES

IGNORED = {'.git', '.venv', '__pycache__', 'user_outputs', 'upload', 'dist', 'tmp'}
MANIFEST = 'verification/MANIFEST.json'

def payload():
    return sorted(path for path in ROOT.rglob('*') if path.is_file()
                  and not any(part in IGNORED for part in path.relative_to(ROOT).parts)
                  and path.name not in {'.DS_Store', '.env'} and path.suffix != '.pyc'
                  and path.relative_to(ROOT).as_posix() != MANIFEST)

def hash_file(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def check_documentation():
    markdown = [path for path in payload() if path.suffix == '.md']
    project_guides = {path.relative_to(ROOT).as_posix() for path in markdown
                      if path.parent != ROOT / 'WebPage_Codes_and_Docs'}
    assert project_guides == {'README.md', 'DEVELOPER_GUIDE.md'}, 'Project documentation must remain two guides.'
    for path in markdown:
        for target in re.findall(r'\[[^\]\n]*\]\(([^\s)]+)\)', path.read_text(encoding='utf-8')):
            if re.match(r'^[A-Za-z][A-Za-z0-9+.-]*:', target):
                continue
            relative, _, anchor = target.partition('#')
            destination = (path.parent / relative).resolve() if relative else path
            assert destination.exists(), 'Broken local document link: ' + str(path.relative_to(ROOT)) + ' -> ' + target
            if anchor and destination.suffix == '.md':
                headings = re.findall(r'^#{1,6}\s+(.+)$', destination.read_text(encoding='utf-8'), flags=re.M)
                anchors = {re.sub(r'[^\w -]', '', heading.lower()).replace(' ', '-') for heading in headings}
                assert anchor in anchors, 'Broken document anchor: ' + target
    source = json.loads((ROOT / 'data/user_guide.en.json').read_text(encoding='utf-8'))
    assert source['language'] == 'en' and source['blocks']
    assert all(block['kind'] in {'title', 'section', 'paragraph'} and block['text'] for block in source['blocks'])

def check_content():
    check_documentation()
    version = (ROOT / 'VERSION').read_text().strip()
    citation = json.loads((ROOT / 'CITATION.cff').read_text())
    assert citation['version'] == version
    assert citation['cff-version'] == '1.2.0'
    assert citation['authors'] and citation['title'] and citation['message']
    assert 'doi' not in citation or citation['doi'], 'No empty/fabricated DOI placeholder permitted.'
    for name in FILES:
        assert (ROOT / 'WebPage_Codes_and_Docs' / name).is_file(), name
    sources = json.loads((ROOT / 'verification/SOURCE_SNAPSHOT.json').read_text())
    for record in sources['files']:
        assert hash_file(ROOT / record['release']) == record['sha256'], record['release']
    for language in ('en', 'fr'):
        derived = json.loads((ROOT / 'data' / ('questionnaire.' + language + '.json')).read_text())
        assert derived == build_questionnaire(language), 'Stale questionnaire derivative: ' + language
    assert json.loads((ROOT / 'examples/synthetic_answers_and_outputs.json').read_text()) == build_example(), 'Stale example.'
    private_patterns = [re.compile(r'-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----'),
                        re.compile(r'ghp_[A-Za-z0-9]{36}'), re.compile(r'ELSC_Empa_20[0-9]{2}')]
    for path in payload():
        if path.suffix.lower() in {'.xlsx'}:
            with ZipFile(path) as z:
                text = '\n'.join(z.read(name).decode('utf-8', errors='replace') for name in z.namelist() if name.endswith('.xml'))
        elif path.suffix.lower() in {'.py', '.md', '.txt', '.json', '.cff', '.yml', '.example'} or path.name == 'LICENSE':
            text = path.read_text(encoding='utf-8')
        else:
            continue
        assert not any(pattern.search(text) for pattern in private_patterns), 'Review credential pattern in ' + str(path.relative_to(ROOT))
    result = subprocess.run(['dot', '-Tsvg'], input='digraph release_check { q -> a; }', text=True, capture_output=True, check=True)
    assert '<svg' in result.stdout
    return version

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--write-manifest', action='store_true')
    parser.add_argument('--publication', action='store_true')
    args = parser.parse_args()
    version = check_content()
    files = {path.relative_to(ROOT).as_posix(): {'bytes': path.stat().st_size, 'sha256': hash_file(path)} for path in payload()}
    if args.write_manifest:
        document = {'version': version, 'algorithm': 'SHA-256', 'scope': 'Release payload; excludes manifest itself, local Git state, outputs, caches, preview upload and environment.', 'files': files}
        (ROOT / MANIFEST).write_text(json.dumps(document, indent=2) + '\n', encoding='utf-8')
    else:
        document = json.loads((ROOT / MANIFEST).read_text())
        assert document['version'] == version
        assert document['files'] == files, 'Payload differs from manifest. Review intentional changes before refreshing it.'
    print('PASS: source hashes, EN/FR JSON, synthetic example, citation metadata, limited credential-pattern checks, Graphviz and ' + str(len(files)) + ' payload hashes.')
    if args.publication:
        decisions = json.loads((ROOT / 'publication/decisions.json').read_text())
        required = ['authorship_confirmed', 'licences_approved', 'content_and_privacy_reviewed', 'snapshot_selected_for_release', 'publication_approved']
        pending = [name for name in required if decisions.get(name) is not True]
        if 'REUSE LICENCE PENDING' in (ROOT / 'LICENSE').read_text():
            pending.append('replace review licence notice with actual approved terms')
        if not decisions.get('code_licence_spdx') or not decisions.get('content_licence_spdx'):
            pending.append('record approved licence identifiers')
        if not decisions.get('final_version') or 'rc' in version:
            pending.append('finalize release version consistently')
        if pending:
            print('PUBLICATION PENDING: ' + '; '.join(pending))
            return 2
    return 0

if __name__ == '__main__':
    raise SystemExit(main())
