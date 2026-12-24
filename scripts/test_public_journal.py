import unittest
from public_journal import project

class PublicJournalTest(unittest.TestCase):
    def setUp(self):
        self.key = '2026-12-23|17:00|hon|hon_j1_A_math|1'
        self.event = dict(teacher='staff', content='比例', page='p8', homework=['p9'],
                          report='private', absence='private', note='private', curriculumProgress='private',
                          sessionNumber='3', weekNum='2', monthNum='1', prevEntry={'report': 'private'},
                          recordingUrl='https://example.zoom.us/rec/share/new')
        self.doc = dict(month='2026-12', generatedAt='2026-12-23T10:00:00Z', entries={self.key:self.event})

    def row(self, old):
        return project(self.doc,dict(month='2026-12',entries={self.key:old}))['entries'][self.key]

    def test_minimum(self):
        self.assertEqual(self.row({}),dict(teacher='',content='比例',page='p8',homework=['p9'],recordingUrl='',
                                            sessionNumber='3',weekNum='2',monthNum='1'))
    def test_policy(self):
        url='https://example.zoom.us/rec/play/existing'
        self.assertEqual(self.row(dict(recordingUrl=url))['recordingUrl'],url)
        self.assertFalse(self.row(dict(recordingUrl=url,hidden=True))['recordingUrl'])
        self.assertFalse(self.row(dict(recordingUrl='https://zoom.us.example.com/private'))['recordingUrl'])
        self.assertFalse(self.row(dict(recordingUrl='https://user@zoom.us/rec/play/example'))['recordingUrl'])

    def test_no_pasted_private_details(self):
        self.event.update(content='欠席 1名',page='https://example.com',homework=['p4',dict(note='private')])
        row=self.row(dict(content='正負の数'))
        self.assertEqual((row['content'],row['page'],row['homework']),('正負の数','',[]))

    def test_malformed_header(self):
        self.event.update(sessionNumber='private')
        with self.assertRaises(ValueError):
            self.row({})

    def test_idempotent(self):
        result=project(self.doc,{})
        self.assertEqual(result,project(result,result))
