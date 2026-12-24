from datetime import datetime, timezone
from unittest import TestCase
from prepare_full_month_journal import prepare_full_month

class ProjectedTeacherTest(TestCase):
    def test_require_verified_teacher_and_report(self):
        for teacher, report, authorized in [('A','done',True),('B','done',False),('','done',False),('A','',False)]:
            old=dict(entries={'lesson': dict(teacher='',sessionNumber='3',content='単元テスト①')},generatedAt='old')
            new=dict(entries={'lesson': dict(teacher='A',sessionNumber='3',content='比例',report=report)})
            staged,result=prepare_full_month(old,new,{'lesson'},{'lesson'},'z',lambda v,c:v,
                    datetime.now(timezone.utc),verified_teachers={'lesson':teacher})
            self.assertEqual(result['replacedPlans'],int(authorized))
            self.assertEqual(staged['entries']['lesson']['content'],'比例' if authorized else '単元テスト①')
            self.assertEqual(staged['entries']['lesson']['teacher'],'')
            self.assertNotIn('report',staged['entries']['lesson'])
