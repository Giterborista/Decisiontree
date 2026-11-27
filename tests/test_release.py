"""Additional handover checks; the original bilingual suite is retained separately."""
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from export_questionnaires import build as build_questionnaire
from generate_example import build as build_example
import app

class ReleaseTests(unittest.TestCase):
    def test_sources_match_snapshot(self):
        for record in json.loads((ROOT / 'verification/SOURCE_SNAPSHOT.json').read_text())['files']:
            self.assertEqual(hashlib.sha256((ROOT / record['release']).read_bytes()).hexdigest(), record['sha256'], record['release'])

    def test_json_derivatives_match_authoritative_inputs(self):
        for language in ('en', 'fr'):
            self.assertEqual(json.loads((ROOT / 'data' / ('questionnaire.' + language + '.json')).read_text()), build_questionnaire(language))

    def test_synthetic_example_is_literal_and_canonical(self):
        result = build_example()
        self.assertEqual(result, json.loads((ROOT / 'examples/synthetic_answers_and_outputs.json').read_text()))
        self.assertTrue(result['synthetic'])
        self.assertFalse(result['complete_assessment'])
        self.assertIn(['Object of analysis', 'Product'], result['answers_log'])
        self.assertIn('Synthetic researcher', str(result['answers_log']))
        self.assertIn('Produit', str(result['readable']['fr']))
        self.assertIn('Product', str(result['structured']['fr']))

    def test_real_graphviz_renders_both_languages(self):
        for language in ('en', 'fr'):
            with app.app.test_request_context('/'):
                app.session['language'] = language
                dot = app.build_decision_tree_dot(app.get_questions(), [], None, app.question_depths)
                svg = app.render_dot_to_svg(dot)
                self.assertIsNotNone(svg)
                self.assertIn('<svg', svg)

    def test_production_wrapper_rejects_missing_secret(self):
        environment = os.environ.copy()
        environment.pop('FLASK_SECRET_KEY', None)
        result = subprocess.run([sys.executable, '-B', '-c', 'from deployment.wsgi import application'], cwd=ROOT, env=environment, capture_output=True, text=True)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn('FLASK_SECRET_KEY', result.stderr)

    def test_production_wrapper_private_outputs_and_language(self):
        environment = os.environ.copy()
        environment['FLASK_SECRET_KEY'] = 'a' * 64
        with TemporaryDirectory() as folder:
            environment['ELSC_OUTPUT_DIR'] = folder
            program = """from deployment.wsgi import application
import app
import os
assert application.config['DEBUG'] is False
assert application.config['SESSION_COOKIE_SECURE'] is True
assert str(app.USER_OUTPUTS_DIR) == os.environ['ELSC_OUTPUT_DIR']
c=application.test_client()
assert c.post('/language',data={'language':'fr','page':'intro'},base_url='https://localhost').status_code==302
r=c.get('/intro',base_url='https://localhost')
assert r.status_code==200 and 'ACV' in r.get_data(as_text=True)
"""
            result = subprocess.run([sys.executable, '-B', '-c', program], cwd=ROOT, env=environment, capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, result.stderr)

    def test_citation_and_version_agree(self):
        citation = json.loads((ROOT / 'CITATION.cff').read_text())
        self.assertEqual(citation['version'], (ROOT / 'VERSION').read_text().strip())
        self.assertEqual(citation['cff-version'], '1.2.0')
        self.assertNotIn('doi', citation)

    def test_no_automatic_publication_workflow(self):
        text = (ROOT / '.github/workflows/checks.yml').read_text()
        self.assertIn('contents: read', text)
        self.assertNotIn('git push', text)
        self.assertNotIn('ZENODO_TOKEN', text)
        decisions = json.loads((ROOT / 'publication/decisions.json').read_text())
        self.assertIn(decisions['status'], ('local_review_only', 'private_review_push_authorized', 'private_review_repository'))

if __name__ == '__main__':
    unittest.main(verbosity=2)
