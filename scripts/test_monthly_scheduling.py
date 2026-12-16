import unittest
from types import SimpleNamespace
from unittest.mock import patch
from bentan_monthly_create import add_supplements
from journal_month_workbook import verify_session_sequence


class MonthlySchedulingTests(unittest.TestCase):
    def test_special_titles_and_repeated_rows(self):
        row = dict(date='2027-01-04', displayTitle='数学　　補講①', time='2:55～4:25', room='②')
        result = {}
        add_supplements(result, '本校', [row, dict(row, displayTitle='数学 補講1'),
                         dict(row, displayTitle='英検対策①')], 2027, 1, 2026)
        self.assertEqual(list(result), ['本校数学補講_2026.xlsx'])
        entries = result['本校数学補講_2026.xlsx']['classes']['S']
        self.assertEqual(len(entries), 1)
        self.assertEqual(entries[0][8], '数学補講1')
        self.assertTrue(entries[0][10])

    def test_wrong_month_stops(self):
        with self.assertRaises(ValueError):
            add_supplements({}, '本校', [dict(date='2027-02-01', displayTitle='英語補講②')], 2027, 1, 2026)

    def test_nonconsecutive_and_ambiguous_are_rejected(self):
        sheet = SimpleNamespace(title='2027-01')
        for values in [{'S':[{'counter':33,'column':2},{'counter':35,'column':12}]},
                       {'A':[{'counter':21,'column':2}], 'S':[{'counter':32,'column':2}]}]:
            with patch('journal_class_alignment.class_session_entries', return_value=values):
                with self.assertRaises(ValueError):
                    verify_session_sequence(sheet, {'S':32,'A':20})
