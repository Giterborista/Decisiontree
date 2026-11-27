"""EN/FR regression checks; run with Python + Flask + openpyxl, no pytest needed."""
import io
import re
import sys
import unittest
from pathlib import Path
from unittest.mock import patch
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1] / 'WebPage_Codes_and_Docs'
sys.path.insert(0, str(ROOT))
import app as questionnaire
from flask import session
from openpyxl import load_workbook

BASE = 'https://localhost'
SAMPLE = 'Projet pilote - membrane été 2026'


def client(language='en', qid='Q1'):
    result = questionnaire.app.test_client()
    result.get('/intro', base_url=BASE)
    with result.session_transaction() as state:
        state.update(language=language, intro_seen=True, current_qid=qid,
                     history=[], answers_log=[], presets=[], nav_index=-1)
    return result


def screen_data(qid, language, target_option=None):
    with questionnaire.app.test_request_context('/'):
        session.update(language=language, current_qid=qid, presets=[], is_admin=True)
        q = questionnaire.get_questions()[qid]
        chain = questionnaire.collect_aggregated_chain(q, stop_at_menu=False)
        data = {'action':'next'}
        for member in chain:
            option = member.answers[0] if member.answers else None
            if target_option and member.question_id == qid:
                option = next(o for o in member.answers if o.answer_id == target_option)
            if not option:
                continue
            data['answer_'+member.question_id] = option.answer_id
            data['text_'+member.question_id] = SAMPLE
            for candidate in member.answers:
                data['freeform_'+candidate.answer_id] = SAMPLE
        return data


def snapshot(c):
    with c.session_transaction() as state:
        return {k:state.get(k) for k in ['current_qid','history','answers_log','presets','nav_index','chain_stack']}


class BilingualTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        questionnaire.app.config.update(TESTING=True)
        cls.renderer = patch.object(questionnaire, 'render_dot_to_svg', return_value=None)
        cls.renderer.start()

    @classmethod
    def tearDownClass(cls):
        cls.renderer.stop()

    def test_all_questions_and_options_have_identical_logic(self):
        self.assertEqual(len(questionnaire.questions),42)
        option_count = 0
        for qid,en in questionnaire.questions.items():
            fr = questionnaire.french_questions[qid]
            for field in ['question_id','type_of_answer','aggregate_range','exclude_presets','displayed_parameters','report_kg_terms','order_index']:
                self.assertEqual(getattr(en,field),getattr(fr,field),(qid,field))
            self.assertEqual(len(en.answers),len(fr.answers))
            for eo,fo in zip(en.answers,fr.answers):
                option_count += 1
                for field in ['answer_id','next_qid','parameter','preset','exclude_presets','data_points','displayed_parameters']:
                    self.assertEqual(getattr(eo,field),getattr(fo,field),(qid,eo.answer_id,field))
                self.assertEqual(eo.text,fo.stored_text())
        self.assertEqual(option_count,119)

    def test_every_option_submission_matches_english(self):
        for qid,q in questionnaire.questions.items():
            for option in q.answers:
                with self.subTest(question=qid,option=option.answer_id):
                    en,fr = client('en',qid),client('fr',qid)
                    for c,language in [(en,'en'),(fr,'fr')]:
                        response = c.post('/',data=screen_data(qid,language,option.answer_id),base_url=BASE)
                        self.assertEqual(response.status_code,302)
                    self.assertEqual(snapshot(en),snapshot(fr))

    def test_every_question_renders_in_both_languages(self):
        for qid in questionnaire.questions:
            for language in ['en','fr']:
                with self.subTest(question=qid,language=language):
                    c=client(language,qid)
                    with c.session_transaction() as state:
                        state['is_admin']=True
                    response=c.get('/',base_url=BASE)
                    self.assertEqual(response.status_code,200)
                    self.assertIn(f'<html lang="{language}">'.encode(),response.data)

    def test_language_switch_preserves_answers_and_reset_preserves_language(self):
        c=client('en')
        c.post('/',data={'action':'next','text_Q1':SAMPLE},base_url=BASE)
        before=snapshot(c)
        c.post('/language',data={'language':'fr'},base_url=BASE)
        self.assertEqual(snapshot(c),before)
        self.assertIn('Devez-vous suivre'.encode(),c.get('/',base_url=BASE).data)
        c.post('/language',data={'language':'en'},base_url=BASE)
        self.assertEqual(snapshot(c),before)
        c.post('/language',data={'language':'fr'},base_url=BASE)
        c.post('/',data={'action':'reset'},base_url=BASE)
        with c.session_transaction() as state:
            self.assertEqual(state['language'],'fr')
            self.assertEqual(state['history'],[])

    def test_two_clients_do_not_share_language(self):
        en,fr=client('en','Q8'),client('fr','Q8')
        self.assertTrue(re.search(r'<div>Product\s*</div>',en.get('/',base_url=BASE).get_data(as_text=True)))
        self.assertTrue(re.search(r'<div>Produit\s*</div>',fr.get('/',base_url=BASE).get_data(as_text=True)))
        self.assertTrue(re.search(r'<div>Product\s*</div>',en.get('/',base_url=BASE).get_data(as_text=True)))

    def test_localized_export_retains_canonical_values_and_free_text(self):
        c=client('fr','Q8')
        c.post('/',data=screen_data('Q8','fr','A8.1'),base_url=BASE)
        response=c.post('/',data={'action':'download'},base_url=BASE)
        self.assertEqual(response.status_code,200)
        wb=load_workbook(io.BytesIO(response.data),data_only=True)
        self.assertEqual(wb.sheetnames,['Réponses au questionnaire','Paramètres structurés'])
        readable=str(list(wb.worksheets[0].values))
        self.assertIn('Produit',readable)
        structured=[row for row in wb.worksheets[1].values if row[0]=='Object of analysis']
        self.assertEqual(structured[0][1],'Product')
        self.assertIn('Projet pilote',str(list(wb.worksheets[1].values)))
        wb.close()
        with c.session_transaction() as state:
            self.assertIn(['Object of analysis','Product'],[list(x) for x in state['answers_log']])

    def test_server_save_uses_same_localized_export(self):
        c=client('fr')
        c.post('/',data={'action':'next','text_Q1':SAMPLE},base_url=BASE)
        with c.session_transaction() as state:
            state['current_qid']=None
        with TemporaryDirectory() as folder, patch.object(questionnaire,'USER_OUTPUTS_DIR',Path(folder)):
            response=c.post('/',data={'action':'save_results'},base_url=BASE,follow_redirects=True)
            self.assertEqual(response.status_code,200)
            self.assertIn('enregistrées sur le serveur'.encode(),response.data)
            files=list(Path(folder).glob('*.xlsx'))
            self.assertEqual(len(files),1)
            wb=load_workbook(files[0],data_only=True)
            self.assertIn(SAMPLE,str(list(wb.worksheets[0].values)))
            wb.close()

    def test_downloads_and_introduction_follow_language(self):
        for language,suffix in [('en',''),('fr','_FR')]:
            c=client(language)
            for endpoint,name in [('/download-feedback-form','Feedback_form'+suffix+'.xlsx'),('/download-ui-guide','ELSC_Project_UI'+suffix+'.pdf')]:
                response=c.get(endpoint,base_url=BASE)
                self.assertEqual(response.status_code,200)
                self.assertIn(name,response.headers['Content-Disposition'])
                response.close()
            intro=c.get('/intro',base_url=BASE)
            self.assertEqual(intro.status_code,200)
            if language=='fr':
                self.assertIn(b'Overview_FR.png',intro.data)
                self.assertNotIn(b'Go to questionnaire',intro.data)
                self.assertIn('Retour d’expérience et contact'.encode(),intro.data)

    def test_invalid_language_is_rejected(self):
        c=client('fr')
        self.assertEqual(c.post('/language',data={'language':'de'},base_url=BASE).status_code,400)
        with c.session_transaction() as state:
            self.assertEqual(state['language'],'fr')

    def test_multiple_answers_and_back_navigation_match(self):
        en,fr=client('en','Q40'),client('fr','Q40')
        data=screen_data('Q40','en')
        options=questionnaire.questions['Q40'].answers[:2]
        data['answer_Q40']=[option.answer_id for option in options]
        for i,option in enumerate(options):
            data['freeform_'+option.answer_id]=SAMPLE+' '+str(i)
        for c in (en,fr):
            self.assertEqual(c.post('/',data=data,base_url=BASE).status_code,302)
        self.assertEqual(snapshot(en),snapshot(fr))
        with en.session_transaction() as state:
            self.assertEqual(sum(qid=='Q40' for qid,_,_ in state['history']),2)
        for c in (en,fr):
            c.post('/',data={'action':'back'},base_url=BASE)
        self.assertEqual(snapshot(en),snapshot(fr))

    def test_derived_labels_and_literal_free_text(self):
        with questionnaire.app.test_request_context('/'):
            session['language']='fr'
            self.assertEqual(questionnaire.display_value('Audience','Internal_Audience'),'Public interne')
            self.assertEqual(questionnaire.display_value('Area of application','Accounting'),'Comptabilité')
            self.assertEqual(questionnaire.display_value('Reference system','Functional unit'),'Unité fonctionnelle')
            session['history']=[('Q7',questionnaire.questions['Q7'].answers[0].answer_id,[('Audience','Internal_Audience')])]
            self.assertEqual(questionnaire.display_value('Audience','Internal_Audience'),'Internal_Audience')

    def test_french_asset_with_existing_content_directory(self):
        c=client('fr')
        with TemporaryDirectory() as folder, patch.object(questionnaire,'INTRO_ASSETS_DIR',Path(folder)):
            response=c.get('/intro-assets/Overview_FR.png',base_url=BASE)
            self.assertEqual(response.status_code,200)
            self.assertEqual(response.data,(ROOT/'Overview_FR.png').read_bytes())
            response.close()

    def test_graph_uses_french_labels_and_same_edges(self):
        with questionnaire.app.test_request_context('/'):
            session['language']='fr'
            fr=questionnaire.build_decision_tree_dot(questionnaire.french_questions,[],None,questionnaire.question_depths)
            session['language']='en'
            en=questionnaire.build_decision_tree_dot(questionnaire.questions,[],None,questionnaire.question_depths)
        self.assertIn('Produit',fr)
        self.assertEqual([line for line in en.splitlines() if ' -> ' in line], [line for line in fr.splitlines() if ' -> ' in line])

    def test_all_formulas_caches_styles_and_non_display_members_preserved(self):
        ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        allowed={'I','J','K','N','U','W','X'}
        with ZipFile(ROOT/'Questionnaire.xlsx') as en, ZipFile(ROOT/'Questionnaire_FR.xlsx') as fr:
            self.assertEqual(en.namelist(),fr.namelist())
            for member in en.namelist():
                if member!='xl/worksheets/sheet1.xml':
                    self.assertEqual(en.read(member),fr.read(member),member)
            def cells(z):
                return {c.attrib['r']:c for c in ET.fromstring(z.read('xl/worksheets/sheet1.xml')).findall('.//s:c',ns)}
            left,right=cells(en),cells(fr)
            self.assertEqual(set(left),set(right))
            for address,element in left.items():
                column=''.join(c for c in address if c.isalpha())
                row_number=int(''.join(c for c in address if c.isdigit()))
                if column not in allowed or row_number==1:
                    self.assertEqual(ET.tostring(element),ET.tostring(right[address]),address)
                else:
                    self.assertEqual(element.attrib.get('s'),right[address].attrib.get('s'),address)
                    self.assertEqual(ET.tostring(element.find('s:f',ns)) if element.find('s:f',ns) is not None else None,
                                     ET.tostring(right[address].find('s:f',ns)) if right[address].find('s:f',ns) is not None else None,address)

    def test_feedback_native_structure_and_numeric_values_preserved(self):
        ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        with ZipFile(ROOT/'Feedback_form.xlsx') as en, ZipFile(ROOT/'Feedback_form_FR.xlsx') as fr:
            self.assertEqual(en.namelist(),fr.namelist())
            for member in en.namelist():
                if not re.fullmatch(r'xl/worksheets/sheet\d+\.xml',member):
                    self.assertEqual(en.read(member),fr.read(member),member)
                    continue
                left,right=ET.fromstring(en.read(member)),ET.fromstring(fr.read(member))
                self.assertEqual([ET.tostring(node) for node in left if not node.tag.endswith('sheetData')],
                                 [ET.tostring(node) for node in right if not node.tag.endswith('sheetData')],member)
                lc={node.attrib['r']:node for node in left.findall('.//s:c',ns)}
                rc={node.attrib['r']:node for node in right.findall('.//s:c',ns)}
                self.assertEqual(set(lc),set(rc),member)
                for address,node in lc.items():
                    self.assertEqual(node.attrib.get('s'),rc[address].attrib.get('s'),(member,address))
                    if node.attrib.get('t') not in ('s','inlineStr') or node.find('s:f',ns) is not None:
                        self.assertEqual(ET.tostring(node),ET.tostring(rc[address]),(member,address))


if __name__=='__main__':
    unittest.main(verbosity=2)
