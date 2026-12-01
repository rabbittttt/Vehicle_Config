from unittest import TestCase
from profile_excel import preview, workbook


class ProfileExcelTests(TestCase):
    def test_same_name_legacy_versions_preserve_all_links_and_blank_models(self):
        rivals=[dict(id='1',name='竞品',version='标准',price='20',models=['甲','乙']),
                dict(id='2',name='竞品',version='长续航',price='24',models=['甲']),
                dict(id='3',name='其他',version='',price='',models=['乙'])]
        raw=workbook('rivals',[['甲','竞品\n新增'],['乙','']])
        result=preview('rivals',{'raw':raw},{'benefits':[],'rivals':rivals},['甲','乙'])
        self.assertEqual(result['changes'],[['甲','竞品','竞品、新增']])
        self.assertEqual([r['models'] for r in result['rows']],[['甲','乙'],['甲'],['乙'],['甲']])
        self.assertEqual(result['rows'][1]['price'],'24')

    def test_benefit_blank_optional_fields_and_omitted_rows_are_preserved(self):
        row=dict(id='old',model='甲',name='首销',version='Pro',start='2026-01-01',end='2026-01-31',details='原内容')
        other={**row,'id':'other','model':'乙'}
        raw=workbook('benefits',[['甲','首销','','2026-01-01','','新内容','old']])
        result=preview('benefits',{'raw':raw},{'benefits':[row.copy(),other],'rivals':[]},['甲','乙'])
        self.assertEqual(result['rows'],[{**row,'details':'新内容'},other])
        self.assertEqual(len(result['changes']),1)
        with self.assertRaisesRegex(ValueError,'缺少工作表'):
            preview('rivals',{'raw':raw},{'benefits':[],'rivals':[]},[])
