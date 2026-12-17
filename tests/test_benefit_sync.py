from contextlib import closing
from datetime import datetime
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile, ZipInfo

from openpyxl import Workbook

from benefit_sync import clear_benefits, import_onepage
from campaign_store import CampaignStore
from catalog import Conflict
from product_profiles import read, save


class BenefitSyncTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.source = Path(temp.name)/'本地选取'
        self.source.mkdir()
        self.directory = Path(temp.name)/'shared'/'权益'
        self.connect = CampaignStore(Path(temp.name)/'database'/'vehicle-config').connect

    def file(self, name, details, *, year=2026, month=12, day=1, item='选配金', version='All'):
        path = self.source/name
        book = Workbook()
        sheet = book.active
        for row in [('车型',None,'M9'), ('品牌',None,'问界'), ('代际名',None,'M9 2026款'),
                    ('版本',None,version), ('明补',item,details)]:
            sheet.append(row)
        book.save(path)
        book.close()
        stamp = datetime(year,month,day,12).timestamp()
        os.utime(path,(stamp,stamp))
        return path

    def state(self):
        return read(self.connect)

    def upload(self, path, **kwargs):
        stat = path.stat()
        params = dict(filename=path.name, size=stat.st_size, modified_ms=stat.st_mtime_ns//1_000_000,
                      actor='权益维护人', revision=self.state()['revision'])
        with path.open('rb') as stream:
            return import_onepage(self.directory, self.connect, stream, **{**params, **kwargs})

    def snapshot(self):
        # A failed upload must leave both the source baselines and the archive intact.
        files = {p.name:p.read_bytes() if p.is_file() else None for p in self.directory.iterdir()}
        with closing(self.connect()) as db:
            data = {table:[tuple(r) for r in db.execute(f'SELECT * FROM {table} ORDER BY rowid')]
                    for table in ('benefit_import_files','benefit_import_periods','profile_versions')}
        return files, data

    def test_clear_all_periods_and_reimport_preserving_published_profiles_and_originals(self):
        file = self.file('权益一页纸 12.1-1.4.xlsx','本期',version='Max')
        self.upload(file)
        state = self.upload(self.file('权益一页纸 1.5-2.3.xlsx','下期',year=2027,month=1))['state']
        source = state['draft']['benefits'][0]['model']
        target = '问界 M9 2026款 先行者'
        other = dict(events=[dict(id='a',name='活动',time='2026-12-15',models=['问界'])],
                     rivals=[dict(id='b',name='竞品',version='',price='',models=['问界 M9'])])
        matches = dict(benefitModelMatches={source:target},benefitVersionMatches={target:{'Max':'后驱 Max'}},
                       benefitMatches={state['draft']['benefits'][0]['headerKey']:{target:'后驱 Max'}})
        before = save(self.connect,{**state['draft'],**other,**matches},state['revision'],'甲',True)
        archive, db = self.snapshot()
        cleared = clear_benefits(self.connect,actor='管理员',revision=before['revision'])
        self.assertEqual(cleared['draft'],dict(benefits=[],**other,**matches))
        self.assertEqual(cleared['published'],before['published'])
        originals, after = self.snapshot()
        self.assertEqual(originals,archive)
        self.assertEqual(after['benefit_import_files'],[])
        self.assertEqual(after['benefit_import_periods'],[])
        self.assertEqual(after['profile_versions'][:-1],db['profile_versions'])
        again = self.upload(file)['state']
        row, = again['draft']['benefits']
        self.assertEqual((row['model'],row['version']),(target,'后驱 Max'))
        reset = clear_benefits(self.connect,actor='管理员',revision=again['revision'],clear_matches=True)
        self.assertEqual(reset['draft'],dict(benefits=[],**other))
        row, = self.upload(file)['state']['draft']['benefits']
        self.assertEqual((row['model'],row['version']),(source,'Max'))
        self.assertEqual(self.snapshot()[0],archive)

    def test_clear_rejects_stale_revision_and_rolls_back_import_reset_on_save_failure(self):
        file = self.file('权益一页纸 12.1-1.4.xlsx','本期')
        state = self.upload(file)['state']
        before = self.snapshot()
        for revision, option, error in [(0,False,Conflict),(True,False,ValueError),(1,'false',ValueError)]:
            with self.assertRaises(error):
                clear_benefits(self.connect,actor='管理员',revision=revision,clear_matches=option)
        with patch('benefit_sync.product_profiles.save_in_transaction',side_effect=ValueError('保存失败')):
            with self.assertRaisesRegex(ValueError,'保存失败'):
                clear_benefits(self.connect,actor='管理员',revision=state['revision'])
        self.assertEqual(self.snapshot(),before)

    def test_confirmed_model_is_reused_without_changing_source_ids_or_published_data(self):
        name = '权益一页纸 12.1-1.4.xlsx'
        state = self.upload(self.file(name, '初版'))['state']
        row, = state['draft']['benefits']
        source, target = row['model'], '日程车型'
        matches = {source:target, target:'另一个日程车型'}
        confirmed = dict(benefits=[dict(row, model=target)], rivals=[], benefitModelMatches=matches)
        save(self.connect, confirmed, state['revision'], '甲', True)
        self.upload(self.file(name, '修订', day=2))
        self.upload(self.file('权益一页纸 1.5-2.3.xlsx', '新周期', year=2027, month=1, day=2))
        current = self.state()
        first, second = current['draft']['benefits']
        self.assertEqual(first, dict(row, model=target, details='修订'))
        self.assertEqual((second['model'], second['details']), (target, '新周期'))
        self.assertEqual(current['draft']['benefitModelMatches'], matches)
        self.assertEqual(current['published'], confirmed)
        with closing(self.connect()) as db:
            raw, = db.execute('SELECT data FROM benefit_import_periods ORDER BY start LIMIT 1').fetchone()
        self.assertEqual(json.loads(raw), [dict(row, details='修订')])
        # Replacing an imported item removes the old ID without a spurious manual-edit conflict.
        path = self.file(name, '新项目', day=3, item='限时活动')
        self.upload(path)
        current = self.state()
        self.assertEqual({(r['model'],r['details']) for r in current['draft']['benefits']},
                         {(target,'新周期'), (target,'新项目')})
        self.assertEqual(current['published'], confirmed)
        self.assertEqual(self.upload(path)['state'], current)

    def test_multiple_generations_keep_separate_edits_and_follow_confirmed_scope(self):
        name = '权益一页纸 12.1-1.4.xlsx'
        state = self.upload(self.file(name, '初版'))['state']
        raw, = state['draft']['benefits']
        source = raw['model']
        targets = ['问界 M9 2026款', '问界 M9 2026款 先行者']
        linked = dict(raw, sourceId=raw['id'], sourceModel=source)
        first = dict(linked, model=targets[0])
        second = dict(linked, model=targets[1], id='other')
        confirmed = dict(benefits=[first, second], rivals=[], benefitModelMatches={source:targets})
        save(self.connect, confirmed, state['revision'], '甲', True)
        state = self.upload(self.file(name, '修订', day=2))['state']
        self.assertEqual(state['draft']['benefits'], [dict(row, details='修订') for row in (first,second)])
        state['draft']['benefits'][1]['end'] = '2027-01-03'
        save(self.connect, state['draft'], state['revision'], '乙', False)
        state = self.upload(self.file(name, '再修订', day=3))['state']
        edited = dict(second, details='再修订', end='2027-01-03')
        self.assertEqual(state['draft']['benefits'], [dict(first, details='再修订'), edited])
        with closing(self.connect()) as db:
            baseline, = db.execute('SELECT data FROM benefit_import_periods').fetchone()
        self.assertEqual(json.loads(baseline), [dict(raw, details='再修订')])

        path = self.file('权益一页纸 1.5-2.3.xlsx', '新周期', year=2027, month=1, day=2)
        state = self.upload(path)['state']
        self.assertEqual(self.upload(path)['state'], state)
        rows = state['draft']['benefits']
        self.assertEqual(len({row['id'] for row in rows}), 4)
        new = [row for row in rows if row['details'] == '新周期']
        self.assertCountEqual([row['model'] for row in new], targets)
        self.assertEqual({row['sourceModel'] for row in new}, {source})
        self.assertEqual(len({row['sourceId'] for row in new}), 1)

        # Keeping only the second generation must not recreate its former sibling.
        state['draft'].update(benefits=[r for r in rows if r['model'] == targets[1]],
                              benefitModelMatches={source:targets[1]})
        save(self.connect, state['draft'], state['revision'], '乙', False)
        state = self.upload(self.file(name, '终版', day=4))['state']
        self.assertEqual(len(state['draft']['benefits']), 2)
        self.assertIn(dict(edited, details='终版'), state['draft']['benefits'])
        self.assertEqual(state['published'], confirmed)

    def test_s9_legacy_headings_override_a_shared_match_and_reimport_independently(self):
        source='享界 S9 老款'
        models=['享界 S9 2025款','享界 S9 2024款']
        headings=['增程版25','纯电版24']
        path=self.source/'权益一页纸 2026.12.1-2027.1.4.xlsx'
        def workbook(detail):
            book=Workbook()
            for row in [('品牌',None,'享界','享界'),('车型',None,'S9','S9'),('代际名',None,'S9 老款','S9 老款'),
                        ('主激光雷达',None,'D3P','D3P'),('版本',None,*headings),('明补','选配金',detail,'纯电权益')]:
                book.active.append(row)
            book.save(path)
            book.close()
        workbook('旧权益')
        old=[dict(model=source,version='D3P · '+heading,start='2026-12-01',end='2027-01-04',
                  category='明补',item='选配金',details=details)
             for heading,details in zip(headings,['旧权益','纯电权益'])]
        with patch('benefit_sync.parse_onepage',return_value=old):
            imported=self.upload(path)['state']
        rows=imported['draft']['benefits']
        keys=[imported['benefitHeaders'][r['id']] for r in rows]
        self.assertEqual([json.loads(key) for key in keys],[[source,'D3P',h] for h in headings])
        choices={keys[0]:{models[0]:['增程 Max','增程 Ultra']},keys[1]:{models[1]:'纯电 Max'}}
        resolved=[dict(r,model=m,version=choices[k][m],headerKey=k,sourceId=r['id'],
                       sourceModel=source,sourceVersion=r['version']) for r,k,m in zip(rows,keys,models)]
        saved=save(self.connect,dict(benefits=resolved,rivals=[],benefitMatches=choices,
                                  benefitModelMatches={source:models[1]}),imported['revision'],'甲',True)
        workbook('修订权益')
        result=self.upload(path)['state']
        self.assertEqual(result['draft']['benefits'],[dict(resolved[0],details='修订权益'),resolved[1]])
        self.assertEqual(result['published'],saved['published'])
        self.assertEqual(self.upload(path)['state'],result)

    def test_legacy_header_review_preserves_ids_and_updates_the_same_period(self):
        name='权益一页纸 12.1-1.4.xlsx'
        base,model='问界 M9 2026款','问界 M9 Ultimate 2026款'
        path=self.file(name,'初版',version='M9 Ultimate 2026款')
        # Simulate the previous importer joining the two lower headings in version.
        with patch('benefit_sync.parse_onepage',return_value=[
                dict(model=base,version='M9 Ultimate 2026款 · D5M',start='2026-12-01',end='2027-01-04',
                     category='明补',item='选配金',details='初版')]):
            legacy=self.upload(path)['state']
        row,=legacy['draft']['benefits']
        scope=legacy['benefitScopes'][row['id']]
        self.assertEqual(scope,dict(baseModel=base,model=model,version='D5M'))
        self.assertEqual(self.state(),legacy)
        matched=dict(row,baseModel=base,sourceModel=model,sourceId=row['id'],model=model,
                     version='四驱 Ultra',sourceVersion='D5M')
        data=dict(rivals=[],benefits=[matched],benefitModelMatches={model:model},
                  benefitVersionMatches={model:{'D5M':'四驱 Ultra'}})
        saved=save(self.connect,data,legacy['revision'],'甲',True)
        self.assertNotIn('benefitScopes',saved)
        for details in ('修订','再修订'):
            book=Workbook()
            for entry in [('品牌',None,'问界'),('车型',None,'M9'),('代际名',None,'M9 2026款'),
                          ('主激光雷达',None,'M9 Ultimate 2026款'),('版本',None,'D5M'),('明补','选配金',details)]:
                book.active.append(entry)
            book.save(path)
            book.close()
            updated=self.upload(path,modified_ms=int(datetime(2026,12,1).timestamp()*1000))['state']
            self.assertEqual(updated['draft']['benefits'],[dict(matched,details=details,
                             headerKey='["问界 M9 2026款","M9 Ultimate 2026款","D5M"]')])
            self.assertEqual(updated['published'],data)

    def test_confirmed_versions_reused_by_generation_preserve_overrides_and_source(self):
        name='权益一页纸 12.1-1.4.xlsx'
        raw='Max/Max+/Ultra'
        selected=['后驱 Max','四驱 Max+','四驱 Ultra']
        state=self.upload(self.file(name,'初版',version=raw))['state']
        original,=state['draft']['benefits']
        first,second=original['model'],'问界 M9 Ultimate 2026款'
        linked=dict(original,sourceId=original['id'],sourceModel=first,sourceVersion=raw)
        data=dict(rivals=[],benefits=[dict(linked,version=selected),
                  dict(linked,id='next',model=second,version='专属版')],
                  benefitModelMatches={first:[first,second]},
                  benefitVersionMatches={first:{raw:selected},second:{raw:'专属版'}})
        saved=save(self.connect,data,state['revision'],'甲',True)
        saved['draft']['benefits'][0]['version']='本期手工核定'
        save(self.connect,saved['draft'],saved['revision'],'乙',False)
        revised=self.upload(self.file(name,'修订版',day=2,version=raw))['state']
        self.assertEqual([(r['version'],r['details']) for r in revised['draft']['benefits']],
                         [('本期手工核定','修订版'),('专属版','修订版')])
        path=self.file('权益一页纸 1.5-2.3.xlsx','新周期',year=2027,month=1,version=raw)
        latest=self.upload(path)['state']
        self.assertEqual(self.upload(path)['state'],latest)
        self.assertEqual(latest['published'],data)
        new=[r for r in latest['draft']['benefits'] if r['details']=='新周期']
        self.assertEqual([(r['model'],r['version'],r['sourceVersion']) for r in new],
                         [(first,selected,raw),(second,'专属版',raw)])
        with closing(self.connect()) as db:
            for stored, in db.execute('SELECT data FROM benefit_import_periods'):
                source,=json.loads(stored)
                self.assertEqual(source['version'],raw)
                self.assertNotIn('sourceVersion',source)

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
        result = self.upload(path)
        self.assertEqual(result['count'], 1)
        self.assertEqual((self.directory/result['filename']).stat().st_size, path.stat().st_size)
        state = result['state']
        row, = state['draft']['benefits']
        self.assertEqual((row['details'], row['start'], row['end']), ('跨年购车礼','2026-12-01','2027-01-04'))
        self.assertEqual(self.upload(path)['filename'], result['filename'])
        self.assertEqual(self.state(), state)

    def test_only_selected_file_updates_draft_and_last_upload_wins_even_with_older_mtime(self):
        original = dict(id='manual',model='问界',version='',start='2026-01-01',end='',details='手工录入')
        published = {'benefits':[original],'rivals':[]}
        save(self.connect,published,0,'维护人',True)
        unselected = self.file('权益一页纸 2.4-3.1.xlsx','未选取',year=2027,month=2)
        self.directory.mkdir(parents=True)
        (self.directory/unselected.name).write_bytes(unselected.read_bytes())
        self.upload(self.file('权益一页纸 12.1-1.4.xlsx','期一',day=8))
        state = self.upload(self.file('权益一页纸 1.5-2.3.xlsx','期二',year=2027,month=1,day=2))['state']
        self.assertEqual(state['published'],published)
        self.assertEqual([r['details'] for r in state['draft']['benefits']],['手工录入','期一','期二'])
        first = state['draft']['benefits'][1]
        self.upload(self.file('权益一页纸 12.1-1.4（更新）.xlsx','期一更新',day=3))
        self.assertEqual(self.state()['draft']['benefits'],
                         [original, dict(first, details='期一更新'), state['draft']['benefits'][2]])
        self.assertEqual(self.state()['published'], published)

    def test_same_name_revisions_are_archived_without_overwrite_or_duplicate_copies(self):
        name = '权益一页纸 12.1-1.4.xlsx'
        path = self.file(name, '初版')
        first_bytes = path.read_bytes()
        first = self.upload(path)
        self.assertEqual(first['filename'], name)
        revised = self.file(name, '修订版')
        second = self.upload(revised)
        self.assertNotEqual(second['filename'], name)
        self.assertEqual(second['state']['draft']['benefits'][0]['details'], '修订版')
        self.assertEqual(self.upload(revised)['filename'], second['filename'])
        self.assertEqual(self.state(), second['state'])
        self.assertEqual(self.snapshot()[0], {name:first_bytes, second['filename']:revised.read_bytes()})
        # A deliberate re-upload of an older, already archived file restores its content.
        path.write_bytes(first_bytes)
        restored = self.upload(path)
        self.assertEqual(restored['filename'], name)
        self.assertEqual(restored['state']['draft'], first['state']['draft'])
        self.assertEqual(len(self.snapshot()[0]), 2)

    def test_stable_fallback_year_after_rename_and_touch(self):
        original = self.file('权益一页纸 12.1-1.4.xlsx','跨年',year=2024)
        before = self.upload(original)['state']
        self.assertEqual(before['draft']['benefits'][0]['end'],'2025-01-04')
        renamed = original.rename(self.source/'权益一页纸 12.1-1.4 副本.xlsx')
        future = datetime(2030,12,1).timestamp()
        os.utime(renamed,(future,future))
        self.assertEqual(self.upload(renamed)['state'],before)

    def test_invalid_upload_and_stale_revision_leave_state_and_archive_intact(self):
        path = self.file('权益一页纸 12.1-1.4.xlsx','初版')
        self.upload(path)
        before = self.snapshot()
        path = self.file(path.name, '修订版')
        with self.assertRaises(Conflict):
            self.upload(path, revision=0)
        with self.assertRaises(ValueError):
            self.upload(path, size=path.stat().st_size+1)
        with self.assertRaises(ValueError):
            self.upload(path, filename='../权益一页纸 12.1-1.4.xlsx')
        self.assertFalse((self.directory.parent/path.name).exists())
        path.write_bytes(b'incomplete upload')
        with self.assertRaises(ValueError):
            self.upload(path)
        self.assertEqual(self.snapshot(), before)

    def test_one_conflicting_period_rolls_back_the_entire_workbook(self):
        state = self.upload(self.file('权益一页纸 12.1-1.4.xlsx', '初版'))['state']
        state['draft']['benefits'][0]['details'] = '手工更正'
        edited = save(self.connect, state['draft'], state['revision'], '操作人', False)
        before = self.snapshot()
        path = self.source/'权益一页纸 多周期.xlsx'
        book = Workbook()
        for row in [('车型',None,'M9','M9'), ('品牌',None,'问界','问界'),
                    ('代际名',None,'M9 2026款','M9 2026款'),
                    ('活动周期',None,'2026.11.1-2026.11.30','2026.12.1-2027.1.4'),
                    ('明补','选配金','新增周期','修订版')]:
            book.active.append(row)
        book.save(path)
        book.close()
        with self.assertRaisesRegex(ValueError, '冲突'):
            self.upload(path)
        self.assertEqual(self.state(), edited)
        self.assertEqual(self.snapshot(), before)
        edited['draft']['benefits'][0]['details'] = '初版'
        reset = save(self.connect, edited['draft'], edited['revision'], '操作人', False)
        result = self.upload(path)
        self.assertEqual(result['count'], 2)
        self.assertEqual(result['state']['revision'], reset['revision']+1)
        with closing(self.connect()) as db:
            self.assertEqual(db.execute('SELECT actor FROM profile_versions ORDER BY id DESC LIMIT 1').fetchone()[0],
                             '权益维护人')
        self.assertCountEqual([r['details'] for r in result['state']['draft']['benefits']], ['新增周期','修订版'])

    def test_archive_failure_does_not_commit_import(self):
        self.upload(self.file('权益一页纸 12.1-1.4.xlsx', '初版'))
        before = self.snapshot()
        path = self.file('权益一页纸 12.1-1.4.xlsx', '修订版')
        # Fail the final move after the in-transaction draft and baselines have been written.
        with patch.object(Path, 'replace', side_effect=PermissionError), self.assertRaises(ValueError):
            self.upload(path)
        self.assertEqual(self.snapshot(), before)
