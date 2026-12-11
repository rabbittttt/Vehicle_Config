from copy import deepcopy
from io import BytesIO
import unittest
from openpyxl import Workbook, load_workbook

from stage_workbook import (DAILY, PRIMARY, PROGRESS_SHEETS, SECONDARY, SUMMARY, apply_edits, empty_workbook, generation_display_names, module_import_edits, normalize_generation_names, validate_publication)
from tests.workbook_fixture import export_workbook, import_workbook

RAW, STD = '智界RX 2027款', '智界 RX 2027款'
RULE = {RAW: STD}
METRIC = '小订期退订进度'


def as_bytes(book):
    stream = BytesIO()
    book.save(stream)
    book.close()
    return stream.getvalue()


def detail(data, name):
    return next(s for s in data['sheets'] if s['name']==name)


def schedule(name=RAW, stage='首发'):
    edits = [dict(sheet=SUMMARY,row=2,col=1,value=name),dict(sheet=SUMMARY,row=2,col=2,value=stage)]
    return apply_edits(empty_workbook(),edits)


class GenerationNameTests(unittest.TestCase):
    def test_rules_follow_explicit_chains_only_and_reject_bad_rules_on_publish(self):
        for bad in ({'甲':'乙','乙':'甲'}, {'甲':'合计'}, {'甲':'代际名','代际名':'错误车型'}):
            rules = {**bad, '通向错误':'甲', '更早的名称':RAW, **RULE, '自指':'自指'}
            self.assertEqual(generation_display_names(rules), {'更早的名称':STD, **RULE})
            with self.assertRaises(ValueError):
                generation_display_names(rules,strict=True)

    def test_legacy_workbook_uses_the_standard_schedule_to_infer_stage_on_every_metric(self):
        book = load_workbook(BytesIO(export_workbook(schedule())))
        for name in PROGRESS_SHEETS:
            sheet = book[name]
            sheet.delete_rows(1,sheet.max_row)
            sheet.append([PRIMARY,'D1'])
            sheet.append([STD,0])
        data = import_workbook(as_bytes(book),display_names=RULE)
        self.assertEqual(detail(data,SUMMARY)['rows'][1][:2],[STD,'首发'])
        for name in PROGRESS_SHEETS:
            sheet = detail(data,name)
            self.assertEqual(sheet['rows'][1],[STD,0,'首发'])
            self.assertNotIn('historicalIdentities',sheet)
        validate_publication(data)

    def test_existing_draft_reconciles_overlapping_or_disjoint_values_and_preserves_other_text(self):
        original = schedule()
        sheet = detail(original,METRIC)
        sheet['rows'] = [[PRIMARY,'D1','D2',SECONDARY],[RAW,0,3],[STD,0,None,'首发'],['智界RX 2028款',1]]
        sheet['historicalIdentities'] = [[STD,'首发'],['智界RX 2028款','']]
        detail(original,SUMMARY)['rows'][1].append(RAW)
        data = normalize_generation_names(original,RULE)
        self.assertEqual(detail(data,METRIC)['rows'][1:],[[STD,0,3,'首发'],[],['智界RX 2028款',1]])
        self.assertEqual(detail(data,METRIC)['historicalIdentities'],[['智界RX 2028款','']])
        self.assertEqual(detail(data,SUMMARY)['rows'][1][:3],[STD,'首发',RAW])
        self.assertEqual(detail(original,METRIC)['rows'][1],[RAW,0,3])
        self.assertIs(normalize_generation_names(data,RULE),data)
        validate_publication(data)

    def test_conflicting_daily_and_progress_quantities_remain_editable(self):
        for name,axis in [(METRIC,'D1'),(DAILY,'2027-01-02')]:
            initial = schedule()
            detail(initial,name)['rows'] = [[PRIMARY,axis,SECONDARY],[RAW,3,'首发'],[STD,0,'首发']]
            draft = normalize_generation_names(initial,RULE)
            self.assertEqual(detail(draft,name)['rows'][1:],[[RAW,3,'首发'],[STD,0,'首发']])
            with self.subTest(sheet=name), self.assertRaisesRegex(ValueError,axis):
                normalize_generation_names(draft,RULE,strict=True)
            repaired = apply_edits(draft,[dict(sheet=name,row=2,col=2,value=0)],display_names=RULE)
            final = normalize_generation_names(repaired,RULE,strict=True)
            self.assertEqual([r for r in detail(final,name)['rows'][1:] if r],[[STD,0,'首发']])

    def test_module_preview_aliases_primary_and_secondary_and_does_not_modify_draft(self):
        data = schedule('智界产品',STD)
        original = deepcopy(data)
        book = Workbook()
        ws = book.active
        ws.title = METRIC
        ws.append([PRIMARY,SECONDARY,'D2'])
        ws.append(['智界产品',RAW,4])
        incoming = as_bytes(book)
        edits = module_import_edits(data,incoming,'reporting',display_names=RULE)
        self.assertEqual(edits,[dict(sheet=METRIC,model='智界产品',secondary=STD,day=2,value=4)])
        result = apply_edits(data,edits,display_names=RULE)
        self.assertEqual(module_import_edits(result,incoming,'reporting',display_names=RULE),[])
        self.assertEqual(data,original)

    def test_schedule_alias_collision_does_not_discard_either_schedule(self):
        data = apply_edits(schedule(),[dict(sheet=SUMMARY,row=3,col=1,value=STD),
                                       dict(sheet=SUMMARY,row=3,col=2,value='首发')])
        normalized = normalize_generation_names(data,RULE)
        self.assertEqual(detail(normalized,SUMMARY)['rows'],detail(data,SUMMARY)['rows'])
        with self.assertRaisesRegex(ValueError,'多个日程行'):
            normalize_generation_names(normalized,RULE,strict=True)
