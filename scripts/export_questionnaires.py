"""Export cached worksheets and parsed graphs, without saving or recalculating XLSX."""
from dataclasses import asdict
from datetime import date, datetime
import hashlib
import json
from pathlib import Path
import sys
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'WebPage_Codes_and_Docs'))
import app

def plain(value):
    if isinstance(value, set):
        return sorted(value)
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    raise TypeError(type(value).__name__)

def build(language):
    path = app.WORKBOOK_PATH if language == 'en' else app.FRENCH_WORKBOOK_PATH
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheets = []
    try:
        for sheet in workbook:
            rows = sheet.iter_rows(values_only=True)
            sheets.append({'name': sheet.title, 'headers': list(next(rows)),
                           'rows': [{'excel_row': number, 'values': list(row)} for number, row in enumerate(rows, 2)]})
    finally:
        workbook.close()
    questions = app.questions if language == 'en' else app.french_questions
    result = {'schema_version': '1.0.0', 'language': language,
              'source': {'workbook': path.name, 'sha256': hashlib.sha256(path.read_bytes()).hexdigest(),
                         'formula_policy': 'stored cached results; formulas and native features remain in original XLSX'},
              'start_qid': app.start_qid, 'question_order': app.question_order,
              'sheets': sheets, 'questions': [asdict(questions[qid]) for qid in app.question_order]}
    return json.loads(json.dumps(result, ensure_ascii=False, default=plain))

def main():
    for language in ('en', 'fr'):
        path = ROOT / 'data' / ('questionnaire.' + language + '.json')
        path.write_text(json.dumps(build(language), ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print('Generated EN/FR JSON derivatives; source workbooks unchanged.')

if __name__ == '__main__':
    main()
