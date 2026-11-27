import unittest, tempfile
from pathlib import Path
from excel_automation import ExcelAutomation
from conversation import answer, shortcut
import persistence
class Tests(unittest.TestCase):
    def test_search(self):
        e=ExcelAutomation(); e.active_sheet.append(['ID','Name','January Sales','February Sales']);e.active_sheet.append([1,'Ravi',500,600]);e.active_sheet.append([11,'Other',1,900]);
        self.assertIn('1 record',answer(e,'Find number 1')['message']);self.assertEqual(answer(e,"only January's sales")['query_data'],[['January Sales'],[500]])
    def test_shortcuts(self):
        self.assertEqual(shortcut('Could you place Ravi in B2')['params']['value'],'Ravi');self.assertEqual(shortcut('Update B2 to 500')['params']['cell'],'B2')
    def test_persistence(self):
        old=persistence.PATH
        try:
            with tempfile.TemporaryDirectory() as d:
                persistence.PATH=Path(d)/'workspace.xlsx';e=ExcelAutomation();e.active_sheet['A1']='Saved';persistence.persist(e);self.assertEqual(persistence.restore(ExcelAutomation()).active_sheet['A1'].value,'Saved')
        finally:persistence.PATH=old
if __name__=='__main__':unittest.main()
