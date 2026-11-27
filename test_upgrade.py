import unittest
from excel_automation import ExcelAutomation
from upgrade import snapshot, remember, undo_redo, extra, query, chart_data
class UpgradeTests(unittest.TestCase):
    def test_full_preview(self):
        e=ExcelAutomation()
        for i in range(1,501):e.active_sheet.cell(i,30,i)
        p=e.get_data_preview();self.assertEqual(len(p),500);self.assertEqual(p[-1][29],500)
    def test_undo_redo(self):
        e=ExcelAutomation();e.active_sheet['A1']='before';b=snapshot(e);e.active_sheet['A1']='after';remember(e,b)
        self.assertTrue(undo_redo(e)['success']);self.assertEqual(e.active_sheet['A1'].value,'before');self.assertTrue(undo_redo(e,True)['success']);self.assertEqual(e.active_sheet['A1'].value,'after')
    def test_sheet_commands(self):
        e=ExcelAutomation();e.create_sheet('Sales');self.assertEqual(extra(e,'Take me to Sales')['params']['name'],'Sales');self.assertEqual(extra(e,'Rename this sheet to Reports')['params']['new_name'],'Reports')
    def test_count(self):
        e=ExcelAutomation();e.active_sheet.append(['Name','Department']);e.active_sheet.append(['A','IT']);e.active_sheet.append(['B','IT']);e.active_sheet.append(['C','HR']);self.assertIn('2 matching',query(e,'Count records in Department = IT')['message'])
    def test_chart_range(self):
        e=ExcelAutomation();e.active_sheet['C1']='Name';e.active_sheet['D1']='Sales';e.active_sheet['C2']='A';e.active_sheet['D2']=0;e.active_sheet['C3']='B';e.active_sheet['D3']=5
        self.assertEqual(chart_data(e,{'data_range':'C1:D3'}),[['Name','Sales'],['A',0],['B',5]]);self.assertIn('Total 5',e.chart_summary)
