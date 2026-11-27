import unittest
from excel_automation import ExcelAutomation
from conversation import answer
from tempfile import TemporaryDirectory
from pathlib import Path
class WorkbookSearch(unittest.TestCase):
    def test_other_sheet(self):
        e=ExcelAutomation(); w=e.workbook.create_sheet('Sales'); w.append(['ID','January Sales']); w.append([42,500]); self.assertTrue(answer(e,'Find number 42')['success']); self.assertEqual(answer(e,'January sales')['query_data'],[['January Sales'],[500]])
    def test_headerless(self):
        e=ExcelAutomation(); e.active_sheet.append([42,'Ravi']); self.assertTrue(answer(e,'Find number 42')['success']); self.assertEqual(answer(e,'B')['query_data'],[['B'],['Ravi']])
    def test_csv(self):
        with TemporaryDirectory() as d:
            p=Path(d)/'data.csv'; p.write_text('ID,Name\n42,Ravi\n'); e=ExcelAutomation(); self.assertFalse(e.load_workbook(str(p)).startswith('Error')); self.assertTrue(answer(e,'Find number 42')['success'])

    def test_explicit_id_beats_an_unrelated_number_on_the_active_sheet(self):
        excel = ExcelAutomation()
        excel.active_sheet.append(['Count'])
        excel.active_sheet.append([1])
        sales = excel.workbook.create_sheet('Sales')
        sales.append(['ID', 'January Sales', 'February Sales'])
        sales.append([1, 25000, 40000])
        found = answer(excel, 'Find number one')
        self.assertIn('What specific details do you need?', found['message'])
        self.assertIn('Sales', found['message'])
        result = answer(excel, 'Jan month oda sales matum')
        self.assertEqual(result['query_data'], [['January Sales'], [25000]])

    def test_preview_preserves_rows_and_wide_columns(self):
        excel = ExcelAutomation()
        excel.active_sheet['AA125'] = 'Last cell'
        page = excel.get_data_preview(rows=25, start_row=101)
        self.assertEqual(len(page), 25)
        self.assertEqual(len(page[-1]), 27)
        self.assertEqual(page[-1][-1], 'Last cell')
