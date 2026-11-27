import unittest, json, os
from unittest.mock import patch, MagicMock
from excel_automation import ExcelAutomation
import gemini_engine as g
class GeminiTests(unittest.TestCase):
    def setUp(self):
        self.e=ExcelAutomation(); self.e.active_sheet.append(['ID','Name','January Sales','Department']); self.e.active_sheet.append([1,'Ravi',25000,'IT']); self.e.active_sheet.append([2,'Priya',35000,'IT'])
    def call(self,a,**p): return g.resolve(self.e,g.validate(self.e,{'action':a,'params':p}))
    def test_search_followup(self):
        self.assertTrue(self.call('search_record',value=1,identifier=True)['success']); self.assertEqual(self.call('record_fields',fields=['January Sales'])['query_data'],[['January Sales'],[25000]])
    def test_count(self): self.assertIn('2 matching',self.call('count_category',column='Department',value='IT')['message'])
    def test_aggregate(self): self.assertIn('60000',self.call('aggregate',column='January Sales',operation='sum')['message'])
    def test_reject(self):
        for a,p in [('write_cell',{'value':1}),('write_cell',{'cell':'A0','value':1}),('write_cell',{'cell':'A1','value':'=WEBSERVICE("x")'}),('delete_sheet',{'name':'missing'}),('exec',{}),('chart_bar',{'data_range':'A1:X999999'})]:
            with self.assertRaises(ValueError): g.validate(self.e,{'action':a,'params':p})
    def test_mock_rest(self):
        reply={'candidates':[{'content':{'parts':[{'text':json.dumps({'action':'search_record','params':{'value':'Ravi'}})}]}}]}
        response=MagicMock(); response.__enter__.return_value.read.return_value=json.dumps(reply)
        with patch.dict(os.environ,{'GEMINI_API_KEY':'test-only'}),patch('gemini_engine.urlopen',return_value=response) as call:
            self.assertEqual(g.planner(self.e,'Track down Ravi')['action'],'search_record'); self.assertIn('generateContent',call.call_args.args[0].full_url)
    def test_500_rows(self):
        for n in range(3,500): self.e.active_sheet.append([n,'Name',n,'IT'])
        self.assertEqual(len(self.e.get_data_preview()),500); self.assertTrue(self.call('search_record',value=499,identifier=True)['success'])

    def test_search_with_requested_fields(self):
        result = self.call('search_record', value=1, identifier=True, fields=['January Sales'])
        self.assertEqual(result['query_data'], [['January Sales'], [25000]])

    def test_calculation_destination(self):
        plan = g.validate(self.e, {'action': 'sum', 'params': {
            'start': 'C2', 'end': 'C3', 'result': 'C4'}})
        self.assertEqual(plan['params']['result'], 'C4')
        with self.assertRaises(ValueError):
            g.validate(self.e, {'action': 'sum', 'params': {
                'start': 'C2', 'end': 'C3', 'result': 'C2'}})

    def test_english_request_and_history_reach_planner(self):
        self.e.gemini_history = [{'user': 'Locate person one', 'assistant': 'Which field?'}]
        request = 'Could you tell me just what they sold in the first month?'
        reply = {'candidates': [{'content': {'parts': [{'text': json.dumps({
            'action': 'record_fields', 'params': {'fields': ['January Sales']}})}]}}]}
        response = MagicMock()
        response.__enter__.return_value.read.return_value = json.dumps(reply)
        with patch.dict(os.environ, {'GEMINI_API_KEY': 'test-only'}), patch('gemini_engine.urlopen', return_value=response) as call:
            g.planner(self.e, request)
            body = json.loads(call.call_args.args[0].data)
            prompt = body['contents'][0]['parts'][0]['text']
            self.assertIn(request, prompt)
            self.assertIn('Locate person one', prompt)
            self.assertIn('January Sales', prompt)
