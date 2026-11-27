"""Create a small synthetic example through actual Flask submissions; no real data."""
import json
from pathlib import Path
import sys
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'WebPage_Codes_and_Docs'))
import app

BASE = 'https://localhost'
SYNTHETIC = 'Synthetic researcher; demonstration group; fictional membrane project'

def build():
    client = app.app.test_client()
    client.get('/intro', base_url=BASE)
    with client.session_transaction() as state:
        state.update(language='en', intro_seen=True, current_qid='Q1', history=[], answers_log=[], presets=[], nav_index=-1)
    with patch.object(app, 'render_dot_to_svg', return_value=None):
        response = client.post('/', data={'action': 'next', 'text_Q1': SYNTHETIC}, base_url=BASE)
        assert response.status_code == 302
        # A deliberately partial example; position at Q8 to demonstrate canonical Product.
        with client.session_transaction() as state:
            state['current_qid'] = 'Q8'
        data = {'action': 'next'}
        with app.app.test_request_context('/'):
            app.session.update(language='en', presets=[])
            chain = app.collect_aggregated_chain(app.questions['Q8'], stop_at_menu=False)
            for question in chain:
                if question.answers:
                    option = question.answers[-1] if question.question_id == 'Q10' else question.answers[0]
                    data['answer_' + question.question_id] = option.answer_id
                    for candidate in question.answers:
                        data['freeform_' + candidate.answer_id] = 'Synthetic example explanation'
                data['text_' + question.question_id] = {
                    'Q9': 'Fictional membrane module - synthetic example',
                    'Q11': '2026', 'Q12': 'Switzerland - synthetic location'
                }.get(question.question_id, 'Synthetic example description')
        response = client.post('/', data=data, base_url=BASE)
        assert response.status_code == 302
    with client.session_transaction() as state:
        history = state['history']
        answers = state['answers_log']
    assert any(item[0] == 'Q8' for item in history), 'Grouped submission was incomplete.'
    assert ['Object of analysis', 'Product'] in [list(pair) for pair in answers]
    result = {'synthetic': True, 'complete_assessment': False,
              'description': 'Partial demonstration generated through Q1 and the grouped screen starting at Q8; intermediate path questions were omitted intentionally. Not a complete or real assessment.',
              'history': history, 'answers_log': answers, 'readable': {}, 'structured': {}}
    for language in ('en', 'fr'):
        with app.app.test_request_context('/'):
            app.session.update(language=language, history=history)
            mapping = dict(answers)
            result['readable'][language] = app.build_review_rows(history, mapping)
            result['structured'][language] = app.build_structured_parameter_rows(history, mapping)
    return json.loads(json.dumps(result, ensure_ascii=False))

if __name__ == '__main__':
    path = ROOT / 'examples/synthetic_answers_and_outputs.json'
    path.write_text(json.dumps(build(), ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print('Generated clearly labelled synthetic partial-session example.')
