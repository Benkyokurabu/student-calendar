import copy
from datetime import date
import unittest

from extract_journal_to_json import make_entry_key, workbook_filename_from_event
from read_only_journal_publication import prepare_independent_publication


class ReadOnlyJournalPublicationTests(unittest.TestCase):
    def setUp(self):
        self.today = date(2026, 12, 12)
        self.event = dict(date='2026-12-09', time='6:35～8:05', campus='minami',
                          grade='j3', **{'class': 'A'}, subject='math',
                          groupKey='minami_j3_A_math', room='1')
        self.other = dict(self.event, **{'class': 'B'}, grade='j1', room='2',
                          groupKey='minami_j1_B_math')
        self.key = make_entry_key(self.event)
        self.other_key = make_entry_key(self.other)
        self.entry = dict(content='', page='p81', homework=[], report='internal note',
                          recordingUrl='', sessionNumber='51')
        self.baseline = dict(month='2026-12', generatedAt='unchanged',
                             entries={self.key: copy.deepcopy(self.entry), self.other_key: copy.deepcopy(self.entry)})
        self.source = dict(workbook=workbook_filename_from_event(self.event, 2026),
                           sessionNumber='51', verified_version=True, date_column_matches=True,
                           public_fields=dict(content='lesson content', homework=['exercises']))
        self.events = [self.event, self.other]

    def plan(self, sources=None, official=None):
        return prepare_independent_publication(
            self.baseline, self.events, self.events if official is None else official,
            {self.key: self.source} if sources is None else sources, self.today)

    def test_edited_workbook_does_not_block_an_independent_lesson(self):
        invalid = dict(self.source, verified_version=False)
        candidate, states = self.plan({self.key: self.source, self.other_key: invalid})
        self.assertEqual(states, {self.key: 'changed', self.other_key: 'original-unconfirmed'})
        self.assertEqual(candidate['entries'][self.other_key], self.entry)
        self.assertEqual(candidate['entries'][self.key], dict(self.entry, content='lesson content', homework=['exercises']))
        self.assertEqual(candidate['generatedAt'], self.baseline['generatedAt'])
        self.assertEqual(self.baseline['entries'][self.key], self.entry)

    def test_schedule_mismatch_keeps_old_report(self):
        candidate, states = self.plan(official=[dict(self.event, room='3'), self.other])
        self.assertEqual(states[self.key], 'timetable-disagrees')
        self.assertEqual(candidate, self.baseline)

    def test_no_match_without_stable_original_date_workbook_and_session(self):
        for override in ({'date_column_matches': False}, {'workbook':'wrong.xlsx'}, {'sessionNumber':'52'}):
            with self.subTest(override=override):
                candidate, states = self.plan({self.key:dict(self.source, **override)})
                self.assertIn(states[self.key], {'original-unconfirmed','journal-session-disagrees'})
                self.assertEqual(candidate, self.baseline)

    def test_never_relaxes_public_report_or_recording_visibility(self):
        for field in ('report', 'recordingUrl', 'absence'):
            with self.subTest(field=field):
                fields = dict(self.source['public_fields'], **{field:'unauthorized'})
                candidate, states = self.plan({self.key:dict(self.source, public_fields=fields)})
                self.assertEqual(states[self.key], 'publication-scope-unconfirmed')
                self.assertEqual(candidate, self.baseline)

    def test_empty_original_field_preserves_existing_value(self):
        candidate, states = self.plan({self.key:dict(self.source, public_fields={'page':''})})
        self.assertEqual(states[self.key], 'verified-no-change')
        self.assertEqual(candidate, self.baseline)

    def test_duplicate_timetable_stops_publication(self):
        with self.assertRaises(ValueError):
            self.plan(official=[self.event, self.event])

    def test_supplemental_and_future_slots_remain_unmodified(self):
        supplemental = dict(self.event, isSpecialLesson=True)
        candidate, states = prepare_independent_publication(
            self.baseline, [supplemental], [supplemental], {self.key:self.source}, self.today)
        self.assertEqual(states[self.key], 'no-journal-for-supplement')
        self.assertEqual(candidate,self.baseline)
        future = dict(self.event,date='2026-12-13')
        key = make_entry_key(future)
        self.baseline['entries'][key] = self.entry
        candidate, states = prepare_independent_publication(
            self.baseline,[future],[future],{key:self.source},self.today)
        self.assertEqual(states[key], 'future-lesson')
        self.assertEqual(candidate,self.baseline)
