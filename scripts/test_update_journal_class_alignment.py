"""Regression tests for the existing-month updater's production entry point."""
import importlib.util
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest

import openpyxl
from export_by_grade_subject import patch_counter_formulas

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location('update_journal', ROOT / 'update_journal.py')
updater = importlib.util.module_from_spec(spec)
spec.loader.exec_module(updater)


class DailyClassAlignmentTests(unittest.TestCase):
    def make_book(self, path, ahead, *, wrong=False, special=False, previous=True):
        book = openpyxl.Workbook()
        nov = book.active
        nov.title = '2026-11'
        nov['F2'] = 43
        dec = book.create_sheet('2026-12')
        dec['F2'] = 44
        for sheet in (nov, dec):
            for left in (2, 12, 22, 32, 42):
                sheet.cell(6, left, 'クラス')
            patch_counter_formulas(sheet)
        classes = {}
        for klass, top in zip('SAB', (6, 26, 46)):
            nov.cell(top + 5, 2, '25')
            if klass == ahead:
                nov.cell(top + 5, 12, '30')
            col = 2 if klass != ahead or wrong else (22 if special else 12)
            day = 7 if klass == ahead else 2
            dec.cell(top + 5, col, str(day))
            dec.cell(top + 1, col + 2, f'{klass}の授業本文')
            dec.cell(top + 15, col + 1, f'{klass}の備考')
            classes[klass] = [SimpleNamespace(day=day, special=False, time='18:30', wday='月', teacher='更新後')]
        if special:
            dec['P2'] = '特'
            dec['L27'] = '特'
            dec['L31'] = '5'
            classes['A'].append(SimpleNamespace(day=5, special=True, time='18:30', wday='土', teacher='特別'))
        if not previous:
            book.remove(nov)
        book.save(path)
        book.close()
        return classes

    def invoke(self, path, classes):
        return updater.update_main_workbook(path, 2026, 12, *(classes[k] for k in 'SAB'))

    def test_preserves_s_and_a_carryovers_through_the_save_path(self):
        for ahead, special, previous in [('S', True, True), ('A', False, True), ('S', False, False)]:
            with self.subTest(ahead=ahead, special=special, previous=previous), tempfile.TemporaryDirectory() as temp:
                path = Path(temp) / 'journal.xlsx'
                classes = self.make_book(path, ahead, special=special, previous=previous)
                self.assertTrue(self.invoke(path, classes))
                book = openpyxl.load_workbook(path)
                try:
                    sheet = book['2026-12']
                    top = 6 if ahead == 'S' else 26
                    col = 22 if special else 12
                    self.assertIn(sheet.cell(top + 5, 2).value, (None, ''))
                    self.assertEqual(sheet.cell(top + 5, col).value, '7')
                    self.assertEqual(sheet.cell(top + 8, col).value, '更新後')
                    self.assertEqual(sheet.cell(top + 1, col + 2).value, f'{ahead}の授業本文')
                    self.assertEqual(sheet.cell(top + 15, col + 1).value, f'{ahead}の備考')
                    self.assertEqual(sheet['F2'].value, 44)
                    if special:
                        self.assertEqual(sheet['P2'].value, '特')
                finally:
                    book.close()

    def test_already_shifted_workbook_is_not_saved(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / 'journal.xlsx'
            classes = self.make_book(path, 'S', wrong=True)
            before = path.read_bytes()
            self.assertFalse(self.invoke(path, classes))
            self.assertEqual(path.read_bytes(), before)
            self.assertFalse((path.parent / '_backup').exists())

    def test_does_not_move_a_recorded_lesson_after_a_schedule_insertion(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / 'journal.xlsx'
            classes = self.make_book(path, 'S')
            classes['S'].insert(0, SimpleNamespace(day=6, special=False, time='18:30', wday='日', teacher='講師'))
            before = path.read_bytes()
            self.assertFalse(self.invoke(path, classes))
            self.assertEqual(path.read_bytes(), before)
