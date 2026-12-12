from datetime import datetime
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile, ZipInfo

from openpyxl import Workbook

from benefit_sync import BenefitSync
from campaign_store import CampaignStore
from product_profiles import read, save


class BenefitSyncTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.directory = Path(temp.name)/'shared'/'权益'
        self.directory.mkdir(parents=True)
        self.connect = CampaignStore(Path(temp.name)/'database'/'vehicle-config').connect
        self.sync = BenefitSync(self.directory,self.connect)

    def file(self, name, details, *, year=2026, month=12, day=1):
        path = self.directory/name
        book = Workbook()
        sheet = book.active
        for row in [('车型',None,'M9'), ('品牌',None,'问界'), ('代际名',None,'M9 2026款'),
                    ('版本',None,'All'), ('明补','选配金',details)]:
            sheet.append(row)
        book.save(path)
        book.close()
        stamp = datetime(year,month,day,12).timestamp()
        os.utime(path,(stamp,stamp))
        return path

    def state(self):
        return read(self.connect)

    def test_large_workbook_imports_once_even_with_large_embedded_parts(self):
        path = self.file('权益一页纸 2026.12.1-2027.1.4.xlsx', '跨年购车礼')
        # Include unrelated workbook parts beyond both upload limits, without
        # turning the benefits sheet itself into a large table.
        block = b' ' * (1024 * 1024)
        with ZipFile(path, 'a') as archive:
            for index, (compression, count) in enumerate([(ZIP_STORED, 9), (ZIP_DEFLATED, 32)], 1):
                part = ZipInfo(f'customXml/item{index}.xml')
                part.compress_type = compression
                with archive.open(part, 'w') as output:
                    output.write(b'<data>')
                    for _ in range(count):
                        output.write(block)
                    output.write(b'</data>')
        self.assertGreater(path.stat().st_size, 8 * 1024 * 1024)
        self.assertEqual(self.sync.scan(), [])
        state = self.state()
        row, = state['draft']['benefits']
        self.assertEqual((row['details'], row['start'], row['end']), ('跨年购车礼','2026-12-01','2027-01-04'))
        self.assertEqual(BenefitSync(self.directory, self.connect).scan(), [])
        self.assertEqual(self.state(), state)

    def test_renewal_preserves_earlier_period_manual_data_and_publication(self):
        original = dict(id='manual',model='问界',version='',start='2026-01-01',end='',details='手工录入')
        published = {'benefits':[original],'rivals':[]}
        save(self.connect,published,0,'维护人',True)
        self.file('权益一页纸 12.1-1.4.xlsx','期一')
        self.file('权益一页纸 1.5-2.3.xlsx','期二',year=2027,month=1,day=2)
        self.file('~$权益一页纸 2.4-3.1.xlsx','临时')
        self.file('其他资料.xlsx','其他')
        self.assertEqual(self.sync.scan(),[])
        state = self.state()
        self.assertEqual(state['published'],published)
        self.assertEqual([r['details'] for r in state['draft']['benefits']],['手工录入','期一','期二'])
        self.assertEqual(self.sync.scan(),[])
        self.assertEqual(BenefitSync(self.directory,self.connect).scan(),[])
        self.assertEqual(self.state(),state)
        first = state['draft']['benefits'][1]
        revised = self.file('权益一页纸 12.1-1.4（更新）.xlsx','期一更新',day=3)
        self.assertEqual(self.sync.scan(),[])
        updated = self.state()['draft']['benefits']
        self.assertEqual(updated[1],{**first,'details':'期一更新'})
        revised.unlink()
        self.assertEqual(self.sync.scan(),[])
        self.assertEqual(self.state()['draft']['benefits'],updated)

    def test_stable_fallback_year_after_rename_and_touch(self):
        original = self.file('权益一页纸 12.1-1.4.xlsx','跨年')
        self.assertEqual(self.sync.scan(),[])
        before = self.state()
        self.assertEqual(before['draft']['benefits'][0]['end'],'2027-01-04')
        renamed = original.rename(self.directory/'权益一页纸 12.1-1.4 副本.xlsx')
        future = datetime(2030,12,1).timestamp()
        os.utime(renamed,(future,future))
        self.assertEqual(BenefitSync(self.directory,self.connect).scan(),[])
        self.assertEqual(self.state(),before)

    def test_malformed_file_and_manual_conflict_preserve_saved_data(self):
        path = self.file('权益一页纸 12.1-1.4.xlsx','初版')
        self.assertEqual(self.sync.scan(),[])
        state = self.state()
        state['draft']['benefits'][0]['details']='手工更正'
        edited = save(self.connect,state['draft'],state['revision'],'操作人',False)
        path.write_bytes(b'incomplete upload')
        self.assertIn(path.name,self.sync.scan()[0])
        self.assertEqual(self.state(),edited)
        self.file(path.name,'修订版',day=3)
        self.assertIn('冲突',self.sync.scan()[0])
        self.assertEqual(self.state(),edited)
        edited['draft']['benefits'][0]['details']='初版'
        save(self.connect,edited['draft'],edited['revision'],'操作人',False)
        self.assertEqual(self.sync.scan(),[])
        self.assertEqual(self.state()['draft']['benefits'][0]['details'],'修订版')
