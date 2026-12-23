"""Regression checks for the shared, field-scoped publication path."""
from tempfile import TemporaryDirectory
from unittest import TestCase

from campaign_store import CampaignStore
from catalog import Conflict
from stage_workbook import SUMMARY, DAILY, module_import_edits, export_workbook


def edit(col, value, row=2):
    return dict(sheet=SUMMARY, row=row, col=col, value=value)


class TimingTests(TestCase):
    def setUp(self):
        self.db = CampaignStore(self.enterContext(TemporaryDirectory()))
        self.key = dict(model='车型甲', secondary='首发')
        self.db.save(0, [
            edit(1,'车型甲'), edit(2,'首发'), edit(9,'2026-08-10'), edit(10,'2026-08-20'),
            edit(11,'2026-08-20'), edit(12,'2026-08-31'),
            edit(1,'车型甲',3), edit(2,'增配',3), edit(9,'NA',3),
            edit(11,'2026-09-01',3), edit(12,'2026-09-10',3)
        ], '甲', publish=True)

    def publish(self, **changes):
        return self.db.timing(dict(self.key, revision=self.db.get()['revision'], changes=changes),'乙')

    def test_only_selected_dates_change_and_revert(self):
        self.db.save(1, [edit(3,'未发布'), edit(12,'2026-09-20',3),
                         dict(sheet=DAILY,model='车型甲',secondary='首发',date='2026-08-10',value=123)], '甲')
        previous = self.db.published()
        request = dict(self.key,revision=2,changes={'blind':['2026-08-01','2026-08-10']})
        self.assertTrue(self.db.timing(request)['changed'])
        self.assertEqual(previous,self.db.published())
        self.db.timing(request,'乙')
        with self.assertRaises(Conflict):
            self.db.timing(request,'丙')
        self.assertEqual(self.publish(small=['2026-08-23'])['after'],
                         ['2026-08-01','2026-08-23','2026-08-23','2026-09-03'])
        self.publish(launch=['2026-09-06'])
        published = self.db.published()
        row = published['sheets'][0]['rows'][1]
        self.assertEqual(row[12:14],[23,15])
        self.assertEqual(row[34:38],previous['sheets'][0]['rows'][1][8:12])
        self.assertIsNone(row[2])
        self.assertEqual(published['sheets'][0]['rows'][2][11],'2026-09-10')
        self.assertEqual(previous['sheets'][1:], published['sheets'][1:])
        self.assertEqual(self.db.get()['sheets'][0]['rows'][1][2],'未发布')
        self.assertTrue(self.db.get()['hasUnpublishedChanges'])
        self.assertEqual(self.db.published(1),previous)
        self.assertTrue(list(self.db.history_changes(4)))
        self.assertEqual(self.publish(launch=[None],small=[None],blind=[None,None])['after'],
                         ['2026-08-10','2026-08-20','2026-08-20','2026-08-31'])

    def test_timing_follows_both_aliases_without_publishing_a_rename(self):
        first = self.db.published()
        self.db.display_names = lambda: {'车型甲':'标准甲', '首发':'一期'}
        state = self.db.get()
        self.assertEqual(state['publishedTimings'][0][:2], ['标准甲', '一期'])
        for model, stage in [('车型甲', '首发'), ('标准甲','一期')]:
            result = self.db.timing(dict(model=model,secondary=stage,revision=state['revision'],
                                         changes={'small':['2026-08-22']}))
            self.assertTrue(result['changed'])
        self.key = dict(model='标准甲', secondary='一期')
        self.publish(small=['2026-08-22'])
        self.assertEqual(self.db.published(1), first)
        row = self.db.published()['sheets'][0]['rows'][1]
        self.assertEqual(row[:2], ['车型甲','首发'])
        self.assertEqual(row[9:11], ['2026-08-22','2026-08-22'])
        draft = self.db.get()
        self.assertEqual(draft['sheets'][0]['rows'][1][:2], ['标准甲','一期'])
        self.assertTrue(draft['hasUnpublishedChanges'])

    def test_timing_rejects_ambiguous_stages(self):
        before = self.db.published()
        self.db.display_names = lambda: {'增配':'首发'}
        self.assertEqual(self.db.get()['publishedTimings'], [])
        with self.assertRaisesRegex(ValueError,'多条日程'):
            self.publish(small=['2026-08-22'])
        self.assertEqual(self.db.published(), before)

    def test_partial_blind_period_and_clear_do_not_leave_phantom_draft(self):
        for changes in [dict(blind=['2026-08-01', None]), dict(blind=[None, None]),
                        dict(small=['2026-08-23']), dict(small=[None])]:
            self.publish(**changes)
            self.assertFalse(self.db.get()['hasUnpublishedChanges'])

    def test_midnight_handoff_moves_together(self):
        self.db.save(1, [edit(11, '2026-08-21')], '甲', publish=True)
        self.assertEqual(self.publish(small=['2026-08-22'])['after'],
                         ['2026-08-10','2026-08-22','2026-08-23','2026-09-02'])

    def test_no_preorder_and_bad_dates(self):
        for changes in [dict(small=['2026-08-19']),dict(launch=['2026-08-30']),
                        dict(blind=['2026-08-04','2026-08-02']),dict(small=['2026-08-24'],launch=['2026-09-01'])]:
            with self.assertRaises(ValueError):
                self.publish(**changes)
        self.key['secondary']='增配'
        with self.assertRaises(ValueError):
            self.publish(blind=['2026-08-01', None])
        self.publish(launch=['2026-09-15'])
        self.assertEqual(self.db.published()['sheets'][0]['rows'][2][8:12],[None,None,'2026-09-01','2026-09-15'])
        self.assertEqual(self.db.get()['sheets'][0]['rows'][2][8:10],['NA','NA'])

    def test_draft_only_and_excel_roundtrip(self):
        self.db.save(1,[edit(31,'2026-08-01'),edit(32,'2026-08-10'),edit(33,'2026-08-23'),
                        edit(34,'2026-09-05'),edit(1,'未发布车型',4)],'甲')
        with self.assertRaises(ValueError):
            self.db.timing({'model':'未发布车型'})
        self.publish(blind=['2026-08-01','2026-08-10'])
        self.assertEqual(self.db.published()['sheets'][0]['rows'][1][9:12],
                         ['2026-08-20','2026-08-20','2026-08-31'])
        state=self.db.get()
        self.assertEqual(state['publishedTimings'], [
            ['车型甲', '首发', '2026-08-01', '2026-08-10', None, None],
            ['车型甲', '增配', None, None, None, None],
        ])
        self.assertEqual(state['effectiveDates'][0][0:4],
                         ['2026-08-01','2026-08-23','2026-08-23','2026-09-05'])
        raw=export_workbook(state,{'scope':'schedule'})
        self.assertEqual(module_import_edits(state,raw,'schedule'),[])
