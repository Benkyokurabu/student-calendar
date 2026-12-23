import unittest
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch
from prepare_full_month_journal import prepare_full_month
from prepare_read_only_journal_publication import safely_approved_fields
from read_full_month_journal import extract_books


class MonthlyReader(unittest.TestCase):
    def test_changed_book_invalidates_previous_extraction(self):
        entries = {"a": {"content": "old"}, "b": {"content": "retained"}}
        with patch("read_full_month_journal.openpyxl.load_workbook") as loader, \
                patch("read_full_month_journal.make_entry_key", side_effect=lambda e: e), \
                patch("read_full_month_journal.read_slot", return_value=None):
            extract_books(Path("."), {"a.xlsx": ["a"], "b.xlsx": ["b"]}, {}, {"a.xlsx"}, entries)
            loader.assert_called_once_with(Path("a.xlsx"), data_only=True)
            loader.return_value.close.assert_called_once()
        self.assertEqual(entries, {"a": {}, "b": {"content": "retained"}})

    def test_conflicts_are_local_and_do_not_advance_time(self):
        template = dict(content="単元テスト④実施日", teacher="T", sessionNumber="3",
                        report="", page="", homework=[])
        cases = [{}, {"teacher": "other"}, {"report": ""}, {"content": "電話"},
                 {"sessionNumber": "4"}, {"content": ""}, {"content": "単元テスト②"}]
        keys = [f"2026-12-01|{i}" for i in range(len(cases))]
        before = {k: dict(template) for k in keys}
        rows = {k: dict(dict(template, content="lesson", report="private"), **args)
                for k, args in zip(keys, cases)}
        result, summary = prepare_full_month(
            dict(entries=before, generatedAt="old"), dict(entries=rows), set(keys), set(keys),
            "2026-12-02", safely_approved_fields, datetime.now(timezone.utc))
        self.assertEqual(summary["replacedPlans"], 1)
        self.assertEqual(result["generatedAt"], "old")
        self.assertEqual(result["entries"][keys[0]], dict(template, content="lesson"))
        for k in keys[1:]:
            self.assertEqual(result["entries"][k], template)
