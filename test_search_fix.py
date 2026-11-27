import unittest
from excel_automation import ExcelAutomation
from conversation import answer
class SearchFix(unittest.TestCase):
    def test_variants(self):
        e=ExcelAutomation(); w=e.active_sheet
        w.append(['Name','January Sales','Code']); w.append(['Ravi Kumar',1.0,'001']); w.append(['Priya',11,'ABC-123'])
        for q in ['Find number 1','Could you look up 1.0 in the sheet?','Find number one','Find Ravi Kumar','Find Kumar','Find ABC-123']:
            self.assertTrue(answer(e,q)['success'],q)
        answer(e,'Find number 1'); self.assertEqual(answer(e,"only January's sales")['query_data'],[['January Sales'],[1.0]])
    def test_identifier_preference_and_fallback(self):
        e=ExcelAutomation(); w=e.active_sheet
        w.append(['Employee ID','Name','Sales']); w.append([1,'Ravi',50]); w.append([2,'Priya',1]);
        self.assertIn('1 record',answer(e,'Find number 1')['message']); self.assertEqual(answer(e,'Name')['query_data'],[['Name'],['Ravi']]); self.assertTrue(answer(e,'Find number 50')['success'])
if __name__=='__main__': unittest.main()
