from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from prepare_read_only_journal_publication import next_lessons_and_previous
from promote_read_only_journal_candidate import check_candidate, stage_publication


class JournalOnlyPromotionTests(unittest.TestCase):
    def setUp(self):
        self.name = 'journal_2026-12.json'
        self.key = '2026-12-09|6:35～8:05|minami|minami_j3_A_math|1'
        self.baseline = {'month':'2026-12','generatedAt':'yesterday','entries':{self.key:{
            'content':'','page':'old page','homework':[],'report':'staff note','recordingUrl':''}}}
        self.candidate = deepcopy(self.baseline)
        self.candidate['entries'][self.key].update(content='復習', homework=['例題 3'])

    def encode(self, value):
        return json.dumps(value,ensure_ascii=False).encode()

    def verify(self):
        return check_candidate(self.encode(self.baseline), self.encode(self.candidate), self.name, '2026-12-12')

    def test_curriculum_only_missing_fields_can_be_promoted(self):
        self.assertEqual(self.verify(), 1)

    def test_existing_content_private_fields_or_contacts_are_refused(self):
        for field,value in [('page','replace old'),('report','overwrite'),('recordingUrl','https://example.invalid'),('content','保護者に電話')]:
            with self.subTest(field=field):
                old = deepcopy(self.candidate)
                self.candidate['entries'][self.key][field] = value
                with self.assertRaises(ValueError):
                    self.verify()
                self.candidate = old

    def test_live_base_conflict_leaves_the_current_file_alone(self):
        with TemporaryDirectory() as td:
            repo = Path(td)/'repo'; repo.mkdir()
            staging = Path(td)/'plan'; staging.mkdir()
            before = self.encode(self.baseline)
            actual = before + b'\n'
            after = self.encode(self.candidate)
            (repo/self.name).write_bytes(actual)
            (staging/self.name).write_bytes(after)
            plan={'originalsWritten':0,'published':False,'files':{
                self.name:{'previousSha256':sha256(before).hexdigest(),'candidateSha256':sha256(after).hexdigest()}}}
            (staging/'publication-plan.json').write_bytes(self.encode(plan))
            with self.assertRaises(ValueError):
                stage_publication(repo,staging,'2026-12-12')
            self.assertEqual((repo/self.name).read_bytes(),actual)
            plan['files'][self.name]['previousSha256']=sha256(actual).hexdigest()
            (staging/'publication-plan.json').write_bytes(self.encode(plan))
            self.assertEqual(stage_publication(repo,staging,'2026-12-12')['changedLessons'],1)
            self.assertEqual((repo/self.name).read_bytes(),after)

    def test_next_lesson_selection_does_not_go_past_missing_last_class(self):
        from datetime import date
        base={'campus':'minami','groupKey':'minami_j3_A_math','room':'1','time':'4:45～6:15'}
        events=[dict(base,date='2026-12-'+day) for day in ('02','09','12','16')]
        planned=next_lessons_and_previous(events,date(2026,12,12))
        self.assertEqual(planned['minami_j3_A_math'][1]['date'],'2026-12-09')
