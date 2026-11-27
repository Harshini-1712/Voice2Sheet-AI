import unittest
from voice2sheet_pipeline import extract, validate

class PipelineTests(unittest.TestCase):
    def test_extraction(self):
        r = extract('Customer Ravi, product laptop, quantity three, price 50000, date 2026-11-17')
        self.assertEqual(r['name'], 'Ravi')
        self.assertEqual(r['quantity'], 3)
        self.assertEqual(r['unit_price'], 50000)
        clean, errors = validate(r)
        self.assertFalse(errors)
        self.assertEqual(clean['date'], '2026-11-17')

    def test_invalid_quantity(self):
        _, errors = validate({'name':'Ravi', 'quantity':-3})
        self.assertIn('quantity', errors)

    def test_no_fields(self):
        _, errors = validate(extract('hello there'))
        self.assertIn('record', errors)

if __name__ == '__main__': unittest.main()
