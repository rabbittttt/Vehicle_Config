from io import BytesIO
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from stage_workbook import (DAILY, PRIMARY, SECONDARY, SUMMARY, apply_edits, empty_workbook, module_import_edits, normalize_daily_identities)
from tests.workbook_fixture import export_workbook, import_workbook


DATES = ['2026-05-01', '2026-05-02']
MODEL, STAGE = '车型甲', '车型甲首发'
PAIR = (MODEL, STAGE)


def xlsx(rows, roster=(PAIR,), *, daily_only=False):
    book = Workbook() if daily_only else load_workbook(BytesIO(export_workbook(empty_workbook())))
    if daily_only:
        sheet = book.active
        sheet.title = '小订进度'
    else:
        sheet = book[DAILY]
        sheet.delete_rows(1,sheet.max_row)
        for model,stage in roster:
            book[SUMMARY].append([model,stage,*([None]*6),*DATES])
    for row in rows:
        sheet.append(row)
    stream = BytesIO()
    book.save(stream)
    book.close()
    return stream.getvalue()


def records(data):
    sheet = data['sheets'][1]
    result = []
    for n,row in enumerate(sheet['rows'],1):
        if n in sheet['headerRows']:
            head = row
        elif row and row[0]:
            result.append({key:value for key,value in zip(head,row) if value is not None})
    return result


class DailyStageAliasesTests(unittest.TestCase):
    def test_legacy_alias_rows_across_date_blocks_merge_into_the_scheduled_stage(self):
        data = import_workbook(xlsx([
            [PRIMARY, SECONDARY, DATES[0]], [*PAIR,0], [STAGE,STAGE,0],
            [SECONDARY, DATES[1]], [STAGE,6],
            [PRIMARY, SECONDARY, DATES[0]], ['独立历史车型',None,5],
        ]))
        self.assertEqual(records(data), [
            {PRIMARY:MODEL, SECONDARY:STAGE, DATES[0]:0, DATES[1]:6},
            {PRIMARY:'独立历史车型',DATES[0]:5},
        ])
        self.assertEqual(data['sheets'][1]['historicalIdentities'],[['独立历史车型','']])
        self.assertEqual(data['sheets'][0]['rows'][1][15],6)

    def test_empty_primary_or_stage_only_headers_in_both_imports(self):
        data = import_workbook(xlsx([[PRIMARY,SECONDARY,DATES[0]],[None,STAGE,0]]))
        for header,row in [
            ([PRIMARY,SECONDARY,'D2'],[None,STAGE,6]), ([SECONDARY,'D2'],[STAGE,6]),
            ([PRIMARY,'D2'],[STAGE,6]), ([PRIMARY,SECONDARY,'D2'],[STAGE,STAGE,6]),
        ]:
            with self.subTest(row=row):
                raw = xlsx([header,row],daily_only=True)
                after = apply_edits(data,module_import_edits(data,raw,'reporting'))
                self.assertEqual(records(after), [{PRIMARY:MODEL,SECONDARY:STAGE,DATES[0]:0,DATES[1]:6}])

    def test_ambiguous_name_requires_an_explicit_pair(self):
        roster = [PAIR,('另一车型',STAGE),(STAGE,'同名车型的阶段')]
        for head,row in [([PRIMARY,SECONDARY,DATES[0]],[STAGE,None,1]),
                         ([SECONDARY,DATES[0]],[STAGE,1])]:
            with self.assertRaisesRegex(ValueError,'多个阶段'):
                import_workbook(xlsx([head,row],roster))
        data = import_workbook(xlsx([[PRIMARY,SECONDARY,DATES[0]],[*PAIR,1]],roster))
        self.assertEqual(records(data)[0][PRIMARY],MODEL)

    def test_exported_empty_secondary_is_an_exact_pair_even_when_model_is_another_stage(self):
        roster = [PAIR,(STAGE,'')]
        data = import_workbook(xlsx([[PRIMARY,SECONDARY,DATES[0]],[STAGE,None,3]],roster))
        self.assertEqual(records(data),[{PRIMARY:STAGE,DATES[0]:3}])
        raw = export_workbook(data,{'scope':'reporting','sheets':[DAILY]})
        self.assertEqual(module_import_edits(data,raw,'reporting'),[])
        for old,header in [(True,[PRIMARY,DATES[0]]),(False,[PRIMARY,'D1'])]:
            with self.assertRaisesRegex(ValueError,'多个阶段'):
                source = xlsx([header,[STAGE,3]],roster,daily_only=not old)
                if old:
                    import_workbook(source)
                else:
                    module_import_edits(data,source,'reporting')
        stage_only = xlsx([[SECONDARY,'D1'],[STAGE,4]],daily_only=True)
        changed = apply_edits(data,module_import_edits(data,stage_only,'reporting'))
        self.assertEqual(records(changed)[1],{PRIMARY:MODEL,SECONDARY:STAGE,DATES[0]:4})

    def test_merged_group_leaves_another_models_date_window_unchanged(self):
        data = import_workbook(xlsx([
            [PRIMARY,SECONDARY,DATES[0]],[*PAIR,0],[None,'其他首发',5],
            [PRIMARY,SECONDARY,DATES[1]],[STAGE,None,6],
        ],[PAIR,('其他车型','其他首发')]))
        self.assertEqual(data['sheets'][1]['rows'][0],[PRIMARY,SECONDARY,DATES[0]])
        self.assertEqual(records(data),[{PRIMARY:'其他车型',SECONDARY:'其他首发',DATES[0]:5},
                                       {PRIMARY:MODEL,SECONDARY:STAGE,DATES[0]:0,DATES[1]:6}])

    def test_oversize_saved_group_can_still_repair_its_alias(self):
        data = import_workbook(xlsx([[PRIMARY,SECONDARY,DATES[0]],[*PAIR,0]]))
        sheet = data['sheets'][1]
        sheet['rows'].extend([[PRIMARY,SECONDARY,DATES[1]],[STAGE,None,6]])
        sheet['headerRows'].append(3)
        with patch('stage_workbook.MAX_COLUMNS',3):
            fixed = normalize_daily_identities(data)
            with self.assertRaisesRegex(ValueError,'上限'):
                normalize_daily_identities(data,strict=True)
        self.assertEqual(records(fixed),[{PRIMARY:MODEL,SECONDARY:STAGE,DATES[0]:0},
                                         {PRIMARY:MODEL,SECONDARY:STAGE,DATES[1]:6}])

    def test_disagreeing_import_identifies_day_and_leaves_saved_observations_editable(self):
        rows = [[PRIMARY,SECONDARY,DATES[0]],[*PAIR,0],[STAGE,None,2]]
        with self.assertRaisesRegex(ValueError,'2026-05-01.*2.*3'):
            import_workbook(xlsx(rows))
        data = import_workbook(xlsx([rows[0],rows[1]]))
        data['sheets'][1]['rows'] = rows
        fixed = normalize_daily_identities(data)
        self.assertEqual(rows[2][0],STAGE)
        self.assertEqual([r[PRIMARY] for r in records(fixed)],[MODEL,MODEL])
        self.assertEqual([r[DATES[0]] for r in records(fixed)],[0,2])
        selection = {'scope':'reporting','sheets':[DAILY]}
        with self.assertRaisesRegex(ValueError,'重复'):
            export_workbook(fixed,selection)
        for corrected in (0,None):
            with self.subTest(corrected=corrected):
                clean = apply_edits(fixed,[dict(sheet=DAILY,row=3,col=3,value=corrected)])
                exported = export_workbook(clean,selection)
                self.assertEqual(module_import_edits(clean,exported,'reporting'),[])

    def test_new_schedule_adopts_a_previously_independent_observation(self):
        data = import_workbook(xlsx([[PRIMARY,DATES[0]],[STAGE,4]],roster=[]))
        repaired = apply_edits(data,[dict(sheet=SUMMARY,row=2,col=1,value=MODEL),
                                     dict(sheet=SUMMARY,row=2,col=2,value=STAGE)])
        self.assertEqual(records(repaired),[{PRIMARY:MODEL,SECONDARY:STAGE,DATES[0]:4}])
