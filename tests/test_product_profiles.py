import copy
from io import BytesIO
from openpyxl import load_workbook
import profile_excel
from contextlib import closing
import json
import sqlite3
import unittest
from tempfile import TemporaryDirectory

from campaign_store import CampaignStore
from campaign_merge import MergeConflict
from catalog import Conflict
from product_profiles import (benefit_targets, history_changes, publish_other_profiles, read,
                              save, series_members, state)


class ProductProfilesTests(unittest.TestCase):
    def test_pasted_controls_are_removed_and_legacy_exports_remain_readable(self):
        row = dict(id='a',model='甲',version='',start='2026-01-01',end='',category='',details='甲\x0b乙\n丙\t丁')
        rival = dict(id='r',name='车\x01系',models=['甲'],version='',price='')
        event = dict(id='e',time='2026-12-24',name='冬季\x0b发布会',models=['甲'])
        with TemporaryDirectory() as directory:
            connect = CampaignStore(directory).connect
            data = dict(benefits=[row],rivals=[rival],events=[event])
            state = save(connect,data,0,'甲',False)
            self.assertEqual(state['draft']['benefits'][0]['details'],'甲乙\n丙\t丁')
            self.assertEqual(state['draft']['rivals'][0]['name'],'车系')
            self.assertEqual(state['draft']['events'][0]['name'],'冬季发布会')
            with self.assertRaisesRegex(ValueError,'同名营销事件'):
                save(connect, dict(data,events=[event,dict(event,id='e2',name='冬季发布会')]),1,'甲',False)
        for scope,rows,column,expected in [('benefits',[row],'E2','甲乙\n丙\t丁'),('rivals',[['甲',rival['name']]],'B2','车系')]:
            book=load_workbook(BytesIO(profile_excel.workbook(scope,rows)))
            self.assertEqual(book.active[column].value,expected)
            book.close()

    def test_publish_other_profiles_keeps_separate_benefits_and_match_decisions(self):
        with TemporaryDirectory() as directory:
            connect = CampaignStore(directory).connect
            row = dict(id='onepage-1',model='甲',version='后驱 Max',start='2026-12-01',end='',details='原权益')
            old = dict(benefits=[row],benefitModelMatches={'原名':'甲'},benefitVersionMatches={'甲':{'Max':'后驱 Max'}})
            pending = dict(benefits=[dict(row,model='乙',version='Max+',details='新权益')],
                           benefitModelMatches={'原名':'乙'},benefitVersionMatches={'乙':{'Max':'四驱 Max'}})
            other = dict(events=[dict(id='e',time='2026-12-02',name='车展',models=['智界'])],
                         rivals=[dict(id='r',name='竞品',models=['甲'],version='',price='')],rivalSeries=['新增车系'])
            key='["享界 S9 老款","D3P","增程版25"]'
            old['benefitMatches']={key:{'甲':'后驱 Max'}}
            pending['benefitMatches']={key:{'乙':'四驱 Max'}}
            save(connect,dict(old,rivals=[]),0,'甲',True)
            saved = save(connect,dict(pending,rivals=[]),1,'乙',False)
            with self.assertRaises(Conflict):
                publish_other_profiles(connect,other,1,'丙')
            for key in pending:
                with self.assertRaises(ValueError):
                    publish_other_profiles(connect,{**other,key:pending[key]},2,'丙')
            self.assertEqual(read(connect),saved)
            result = publish_other_profiles(connect,other,2,'丙')
            self.assertEqual(result['published'],dict(old,**other))
            self.assertEqual(result['draft'],dict(pending,**other))
            self.assertEqual(read(connect),result)
            self.assertEqual({row[0] for row in history_changes(connect,result['publishedRevision'])},
                             {'营销事件','竞品车型'})
            self.assertEqual(publish_other_profiles(connect,other,result['revision'],'丙'),result)
            final = save(connect,result['draft'],result['revision'],'乙',True)
            self.assertEqual(final['published'],result['draft'])
            self.assertEqual({row[0] for row in history_changes(connect,final['publishedRevision'])},{'购车权益'})

    def test_joint_matches_validate_and_merge_per_column(self):
        with TemporaryDirectory() as directory:
            connect=CampaignStore(directory).connect
            x='["享界 S9 老款","D3P","增程版25"]'
            y='["享界 S9 老款","D3P","纯电版24"]'
            a={'享界 S9 2025款':['增程 Max','增程 Ultra']}
            b={'享界 S9 2024款':'纯电版'}
            def data(choices):
                return dict(benefits=[],rivals=[],benefitMatches=choices)
            for invalid in [{x:{}},{x:{'甲':['重复','重复']}},{x:{'甲':42}},{'单个车型':a}]:
                with self.assertRaises(ValueError):
                    save(connect,data(invalid),0,'甲',False)
            save(connect,data({x:a}),0,'甲',False)
            both=save(connect,data({y:b}),0,'乙',False,resolutions={})
            self.assertEqual(both['draft'],data({x:a,y:b}))
            with self.assertRaises(Conflict):
                save(connect,data({x:b}),0,'丙',False,resolutions={})
            saved=save(connect,both['draft'],both['revision'],'乙',True)
            changes=list(history_changes(connect,saved['publishedRevision']))
            self.assertEqual({row[1] for row in changes},{'享界 S9 老款 · D3P · 增程版25','享界 S9 老款 · D3P · 纯电版24'})
            self.assertEqual({row[3] for row in changes},{'权益匹配'})

    def test_first_partial_publication_writes_both_snapshots_atomically(self):
        with TemporaryDirectory() as directory:
            connect = CampaignStore(directory).connect
            row = dict(id='onepage-1',model='甲',version='Max',start='2026-12-01',end='',details='待确认')
            saved = save(connect,dict(benefits=[row],rivals=[]),0,'甲',False)
            other = dict(events=[dict(id='e',time='2026-12-02',name='车展',models=['智界'])],
                         rivals=[],rivalSeries=[])
            with closing(connect()) as db, db:
                db.execute("""CREATE TRIGGER fail_draft BEFORE INSERT ON profile_versions
                              WHEN new.kind='保留草稿' BEGIN SELECT RAISE(ABORT,'写入失败'); END""")
            with self.assertRaises(sqlite3.IntegrityError):
                publish_other_profiles(connect,other,1,'乙')
            self.assertEqual(read(connect),saved)
            with closing(connect()) as db, db:
                db.execute('DROP TRIGGER fail_draft')
            result = publish_other_profiles(connect,other,1,'乙')
            self.assertEqual(result['published'],dict(benefits=[],rivals=[],events=other['events']))
            self.assertEqual(result['draft'],dict(saved['draft'],events=other['events']))

    def test_benefit_version_decisions_are_scoped_validated_and_merged(self):
        with TemporaryDirectory() as directory:
            connect = CampaignStore(directory).connect
            model='智界 S7 2026款'
            raw='D3P · Max/Max+/Ultra'
            targets=['后驱 Max','四驱 Max+','四驱 Ultra']
            old=dict(benefits=[],rivals=[])
            def data(choices):
                return dict(old,benefitVersionMatches={model:choices})
            decision=data({raw:targets})
            save(connect,decision,0,'甲',True)
            self.assertEqual(list(history_changes(connect,1)),
                             [['购车权益',model+' · '+raw,'新增','版本匹配',None,targets]])
            self.assertEqual(save(connect,old,1,'乙',False)['draft'],decision)
            both=save(connect,data({'D5M':'D5M'}),0,'乙',False,resolutions={})
            self.assertEqual(both['draft'],data({raw:targets,'D5M':'D5M'}))
            self.assertEqual(both['published'],decision)
            with self.assertRaises(Conflict):
                save(connect,data({raw:raw}),0,'丙',False,resolutions={})
            for invalid in ('',[],['a'],['a','a'],[2,'x'],['后驱 Max','']):
                with self.assertRaises(ValueError):
                    save(connect,data({raw:invalid}),both['revision'],'乙',False)

    def test_event_publication_keeps_the_most_general_selected_targets(self):
        with TemporaryDirectory() as directory:
            connect = CampaignStore(directory).connect
            events = [dict(id='a', time='2026-12-15', name='全系', models=['问界','鸿蒙智行']),
                      dict(id='b', time='2026-12-15', name='品牌', models=['问界 M9','智界 RX','问界'])]
            data = dict(benefits=[],rivals=[],events=events)
            saved = save(connect,data,0,'维护人',True)
            self.assertEqual([row['models'] for row in saved['published']['events']],
                             [['鸿蒙智行'],['智界 RX','问界']])
            self.assertEqual(saved['draft'],saved['published'])
            self.assertEqual(save(connect,data,1,'维护人',False)['revision'],1)

    def test_event_revision_conflicts_legacy_draft_and_removal(self):
        with TemporaryDirectory() as directory:
            connect = CampaignStore(directory).connect
            empty = dict(benefits=[], rivals=[])
            row = dict(id='e', time='2026-12-12 19:30', name='发布会', models=['甲','乙'])
            initial = dict(empty, events=[row])
            save(connect, initial, 0, '甲', True)
            self.assertEqual({change[3] for change in history_changes(connect,1)},
                             {'事件时间','事件名称','相关车型'})
            self.assertEqual(save(connect, empty, 1, '旧客户端', False)['draft'],initial)
            def edited(**fields):
                return dict(empty, events=[dict(row,**fields)])
            save(connect,edited(time='2026-12-13'),1,'甲',False)
            merged = save(connect,edited(name='新品发布会'),1,'乙',False,resolutions={})
            self.assertEqual(merged['draft'],edited(time='2026-12-13',name='新品发布会'))
            with self.assertRaises(MergeConflict) as conflict:
                save(connect,edited(time='2026-12-15'),1,'乙',False,resolutions={})
            self.assertEqual(conflict.exception.details['conflicts'][0]['field'],'事件时间')
            removed = save(connect,dict(empty,events=[]),3,'甲',False)
            self.assertFalse(removed['draft'].get('events'))
            self.assertEqual(removed['published'],initial)
            self.assertEqual(next(history_changes(connect,4))[:3],['营销事件','新品发布会','移除'])
            for fields in [dict(time='2026-02-29'),dict(time='2026-12-12 24:30'),
                           dict(name=''),dict(models=[]),dict(models=['甲','甲']),dict(models='甲')]:
                with self.subTest(fields=fields), self.assertRaises(ValueError):
                    save(connect,edited(**fields),4,'甲',False)
            with self.assertRaisesRegex(ValueError,'同名营销事件'):
                save(connect,dict(empty, events=[row,dict(row,id='e2')]),4,'甲',False)

    def test_benefit_split_preserves_order_source_and_published_single_target(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            source, target = '权益原名', '日程车型'
            row = dict(id='a',model=target,version='',start='2026-01-01',end='',details='原权益')
            initial = dict(benefits=[row], rivals=[], benefitModelMatches={source:target})
            save(store.connect, initial, 0, '甲', True)
            targets = [target, source]
            split = [dict(row,id=key,model=name,sourceId='a',sourceModel=source)
                     for key,name in zip(('a','b'), targets)]
            data = dict(initial, benefits=split, benefitModelMatches={source:targets})
            draft = save(store.connect, data, 1, '甲', False)
            self.assertEqual(benefit_targets(None), ())
            self.assertEqual(benefit_targets(target), (target,))
            self.assertEqual(benefit_targets(targets), (target,source))
            self.assertEqual(draft['published'], initial)
            self.assertEqual(draft['draft'], data)
            old = dict(benefits=[row,dict(row,id='b',model=source)], rivals=[])
            self.assertEqual(save(store.connect, old, 2, '旧页面', False), draft)
            published = save(store.connect, data, 2, '甲', True)
            self.assertEqual(published['published'], data)
            self.assertIn(['购车权益',source,'修改','车型匹配',target,targets],
                          list(history_changes(store.connect, published['revision'])))

    def test_split_and_concurrent_edits_to_the_same_source_require_reload(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            row = dict(id='a',model='甲',version='',start='2026-01-01',end='',details='初始')
            initial = dict(benefits=[row], rivals=[], benefitModelMatches={'原名':'甲'})
            save(store.connect, initial, 0, '甲', False)
            def split(target):
                rows = [dict(row,id=name,model=name,sourceId='a',sourceModel='原名') for name in ('甲',target)]
                return dict(initial, benefits=rows, benefitModelMatches={'原名':['甲',target]})
            current = save(store.connect, split('乙'), 1, '乙', False)
            old_editor = dict(benefits=[dict(row,details='手工改动')], rivals=[])
            for local in (split('丙'), old_editor):
                with self.assertRaisesRegex(Conflict, '原名.*重新载入'):
                    save(store.connect, local, 1, '甲', False, resolutions={})
                self.assertEqual(read(store.connect), current)
            other = dict(initial, benefits=[row,dict(row,id='other',model='独立车型')])
            merged = save(store.connect, other, 1, '甲', False, resolutions={})
            self.assertEqual(merged['draft']['benefits'], [*current['draft']['benefits'],other['benefits'][1]])
            self.assertEqual(merged['draft']['benefitModelMatches'], {'原名':['甲','乙']})

    def test_only_original_onepage_ids_can_restore_legacy_source_names(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            row = dict(id='onepage-a',model='目标',version='',start='2026-01-01',end='',details='权益')
            rows = [row,dict(row,id='manual'),dict(row,id='onepage-b'),dict(row,id='onepage-c'),
                    dict(row,id='onepage-d',sourceId='onepage-d',sourceModel='乙')]
            data = dict(benefits=rows,rivals=[],benefitModelMatches={'甲':'目标','乙':'目标'})
            saved = save(store.connect, data, 0, '甲', False)
            self.assertNotIn('benefitOrigins', saved)
            with closing(store.connect()) as db, db:
                db.execute('CREATE TABLE benefit_import_periods (data TEXT NOT NULL)')
                raw = [dict(row, model='乙'),dict(row,id='manual',model='甲'),dict(row,id='onepage-b'),
                       dict(row,id='onepage-d',model='乙')]
                db.execute('INSERT INTO benefit_import_periods VALUES (?)', (json.dumps(raw),))
            self.assertEqual(read(store.connect), dict(saved, benefitOrigins={'onepage-a':'乙'}))
            save(store.connect, dict(data,benefits=[rows[-1]]), 1, '甲', False)
            with closing(store.connect()) as db:
                queries = []
                db.set_trace_callback(queries.append)
                self.assertNotIn('benefitOrigins', state(db))
                self.assertFalse(any('benefit_import_periods' in q for q in queries))

    def test_generation_only_legacy_version_is_consumed_after_confirmation(self):
        with TemporaryDirectory() as directory:
            connect=CampaignStore(directory).connect
            base, model='问界 M9 2026款','问界 M9 Ultimate 2026款'
            raw='M9 Ultimate 2026款'
            row=dict(id='onepage-legacy',model=base,version=raw,sourceVersion=raw,
                     start='2026-12-01',end='',details='选配金')
            initial=save(connect,dict(benefits=[row],rivals=[]),0,'甲',False)
            self.assertEqual(initial['benefitScopes'][row['id']]['version'],'')
            matched=dict(row,model=model,baseModel=base,sourceId=row['id'],sourceModel=model,version='')
            del matched['sourceVersion']
            data=dict(benefits=[matched],rivals=[],benefitModelMatches={model:model})
            saved=save(connect,data,initial['revision'],'甲',False)
            self.assertNotIn('benefitScopes',saved)
            self.assertEqual(read(connect)['draft'],data)

    def test_benefit_model_decisions_are_versioned_and_preserved_by_old_editors(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            source, target = '尊界 V800/V680 2026款', '尊界 V680&V800 2026款'
            old = dict(benefits=[], rivals=[])
            data = dict(old, benefitModelMatches={source:target, '独有车型':'独有车型'})
            draft = save(store.connect, data, 0, '甲', False)
            self.assertEqual(draft['published'], old)
            self.assertEqual(read(store.connect)['draft'], data)
            self.assertEqual(save(store.connect, old, 1, '旧页面', False), draft)
            published = save(store.connect, old, 1, '旧页面', True)
            self.assertEqual(published['published'], data)
            self.assertIn(['购车权益',source,'新增','车型匹配',None,target],
                          list(history_changes(store.connect, published['revision'])))
            cleared = save(store.connect, dict(old, benefitModelMatches={}), 2, '甲', False)
            self.assertEqual(cleared['draft'], old)
            self.assertEqual(cleared['published'], data)
            self.assertEqual(store.get()['revision'], 0)

    def test_benefit_model_match_merge_preserves_independent_changes_and_resolves_once(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            def data(name, matches):
                rows = [dict(id=key, model=name, version='', start='2026-01-01', end='', details=key)
                        for key in ('甲', '乙')]
                return dict(benefits=rows, rivals=[], benefitModelMatches=matches)
            save(store.connect, data('原名', {}), 0, '甲', False)
            remote = data('日程甲', {'原名':'日程甲', '车型甲':'车型甲'})
            remote['benefits'][0]['details'] = '同步修改的内容'
            save(store.connect, remote, 1, '乙', False)
            local = data('原名', {'原名':'原名', '车型乙':'车型乙'})
            with self.assertRaises(MergeConflict) as error:
                save(store.connect, local, 1, '甲', False, resolutions={})
            conflict, = error.exception.details['conflicts']
            self.assertEqual((conflict['field'], conflict['model']), ('车型匹配', '原名'))
            self.assertEqual(read(store.connect)['draft'], remote)
            choice = {conflict['id']: dict(choice='mine', current=conflict['current'])}
            merged = save(store.connect, local, 1, '甲', False, resolutions=choice)['draft']
            self.assertEqual(merged['benefitModelMatches'], {**remote['benefitModelMatches'], **local['benefitModelMatches']})
            self.assertEqual([r['model'] for r in merged['benefits']], ['原名','原名'])
            self.assertEqual(merged['benefits'][0]['details'], '同步修改的内容')

    def test_invalid_benefit_model_decisions_are_rejected(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            for matches in [None, [], {'':'甲'}, {' 甲':'乙'}, {'甲':None}, {'甲':'乙'*257},
                            {'甲':[]}, {'甲':['乙']}, {'甲':['甲','甲']}, {'甲':['甲',None]},
                            {'甲':['甲','']}, {'甲':['甲',['乙']]}, {'甲':['M9','m9']}]:
                with self.subTest(matches=matches), self.assertRaises(ValueError):
                    save(store.connect, dict(benefits=[], rivals=[], benefitModelMatches=matches), 0, '甲', True)
            row = dict(id='a', model='甲', version='', start='2026-01-01', end='', details='原权益')
            for fields in [dict(sourceId='a'),dict(sourceModel='甲'),dict(sourceId='',sourceModel='甲'),
                           dict(sourceId='a',sourceModel=''),dict(sourceId='a',sourceModel='甲'*257)]:
                with self.subTest(fields=fields), self.assertRaises(ValueError):
                    save(store.connect, dict(benefits=[dict(row,**fields)],rivals=[]), 0, '甲', False)
            self.assertEqual(read(store.connect)['revision'], 0)

    def test_joint_save_rechecks_choices_if_a_benefit_changes_again(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            row = dict(id='b',model='车型甲',version='',start='2026-01-01',end='',details='原权益')
            def data(details):
                return {'benefits':[dict(row,details=details)],'rivals':[]}
            save(store.connect,data('原权益'),0,'甲',True)
            save(store.connect,data('新权益'),1,'乙',False)
            profile = dict(revision=1,data={'benefits':[], 'rivals':[]},resolutions={})
            edits = [dict(sheet='阶段汇总',row=2,col=1,value='车型甲')]
            for details in ('新权益','再次更新'):
                with self.assertRaises(MergeConflict) as error:
                    store.save_merged(0,edits,'甲',profiles=profile)
                self.assertEqual(store.get()['revision'],0)
                item, = error.exception.details['conflicts']
                self.assertEqual(item['current']['details'],details)
                self.assertIsNone(item['local'])
                profile['resolutions'][item['id']] = dict(choice='theirs',current=item['current'])
                if details=='新权益':
                    save(store.connect,data('再次更新'),2,'乙',False)
            result = store.save_merged(0,edits,'甲',profiles=profile)
            self.assertEqual(result['profiles']['draft'],data('再次更新'))
            self.assertEqual(result['campaign']['revision'],1)

    def test_benefit_save_preserves_concurrent_competitor_and_independent_additions(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            row = dict(id='a',model='车型甲',version='',start='2026-01-01',end='',details='礼包')
            rival = dict(id='c',name='竞品',version='',price='',models=['车型甲'])
            save(store.connect,dict(benefits=[row],rivals=[rival]),0,'乙',False)
            local = dict(benefits=[dict(row,id='b',details='补贴')],rivals=[])
            merged = save(store.connect,local,0,'甲',False,resolutions={})
            self.assertEqual(merged['draft'],dict(benefits=[row,*local['benefits']],rivals=[rival]))
            self.assertEqual(save(store.connect,local,0,'甲',False,resolutions={}),merged)
            with self.assertRaises(Conflict):
                save(store.connect,local,0,'甲',True,resolutions={})

    def test_empty_manual_series_survives_reload_publish_and_older_clients(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            empty = {'benefits': [], 'rivals': []}
            draft = save(store.connect, {**empty, 'rivalSeries':['问界M9 2027款']}, 0, '甲', False)
            expected = {**empty, 'rivalSeries':['问界 M9']}
            self.assertEqual(draft['draft'], expected)
            self.assertEqual(draft['published'], empty)
            store = CampaignStore(directory)
            self.assertEqual(read(store.connect), draft)
            self.assertEqual(save(store.connect, empty, 1, '旧页面', False), draft)
            published = save(store.connect, empty, 1, '旧页面', True)
            self.assertEqual(published['published'], expected)
            self.assertEqual(list(history_changes(store.connect, published['revision'])),
                             [['竞品车型','问界 M9','新增','车系',None,'问界 M9']])
            with self.assertRaises(Conflict):
                save(store.connect, {**empty, 'rivalSeries':[]}, 1, '过期页面', False)
            removed = save(store.connect, {**empty, 'rivalSeries':[]}, published['revision'], '甲', False)
            self.assertEqual(removed['draft'], empty)
            self.assertEqual(removed['published'], expected)
            self.assertEqual(list(history_changes(store.connect, removed['revision'])),
                             [['竞品车型','问界 M9','移除','车系','问界 M9',None]])

    def test_old_editor_preserves_category_and_explicit_clear_is_recorded(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            row = dict(id='b',model='车型甲',version='',start='2026-12-04',end='',details='购车礼包')
            classified = {**row,'category':'随车礼包'}
            legacy = json.dumps({'benefits':[classified],'rivals':[]},ensure_ascii=False)
            with closing(store.connect()) as db, db:
                db.execute('INSERT INTO profile_versions(kind,actor,time,data) VALUES(?,?,?,?)',
                           ('发布','甲','2026-12-04',legacy))
            result = save(store.connect,{'benefits':[row],'rivals':[]},1,'旧页面',False)
            self.assertEqual(result['draft']['benefits'],[{**row,'category':'明补','item':'随车礼包'}])
            self.assertEqual(result['revision'],1)
            with closing(store.connect()) as db:
                self.assertEqual(db.execute('SELECT data FROM profile_versions WHERE id=1').fetchone()[0],legacy)
            cleared = save(store.connect,{'benefits':[{**row,'category':''}],'rivals':[]},1,'甲',False)
            self.assertEqual(list(history_changes(store.connect,cleared['revision']))[0][-3:],
                             ['权益分类','明补',''])

    def test_invalid_manual_series_are_rejected_without_writing(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            for names in ('问界 M9', [None], [''], ['甲\n乙'], ['甲、乙'], ['尚界 Z7&Z7T'],
                          ['车型甲'*100], ['问界 M9 2027款','问界 m9']):
                with self.subTest(names=names), self.assertRaises(ValueError):
                    save(store.connect, {'benefits':[], 'rivals':[], 'rivalSeries':names}, 0, '甲', True)
            self.assertEqual(read(store.connect)['revision'], 0)

    def test_series_identity_preserves_distinct_models_and_unrecognised_names(self):
        for source, expected in (
            ('问界 M9 2024款', '问界 M9'),
            ('问界 M9 Ultimate 2026款', '问界 M9'),
            ('问界 M9 Ultra 2025年款', '问界 M9'),
            ('问界 M9&M9U 2026款', '问界 M9'),
            ('智界RX', '智界 RX'),
            ('智界 RX 2026款', '智界 RX'),
            ('智界 rx', '智界 RX'),
            ('尚界RX', '尚界 RX'),
            ('尚界NX', '尚界NX'),
            ('享界 S9T 2026款', '享界 S9T'),
            ('享界 S9 2026款', '享界 S9'),
            ('尊界 S800 GRAND DESIGN 典藏大观 2026款', '尊界 S800'),
            ('某品牌 旅行版 2025款', '某品牌 旅行版'),
            ('问界 M9 特别车型 2026款', '问界 M9 特别车型'),
            ('未来产品', '未来产品'),
        ):
            with self.subTest(source=source):
                self.assertEqual(series_members(source), (expected,))
                self.assertEqual(series_members(expected), (expected,))
        self.assertEqual(series_members('尚界 Z7 ＆ 尚界 Z7T 2026款'), ('尚界 Z7','尚界 Z7T'))
        self.assertEqual(series_members('Road & Track 2026款'), ('Road & Track',))
        self.assertEqual(series_members('尚界 Z7 & 未知名称 2026款'), ('尚界 Z7 & 未知名称',))

    def test_known_combined_associations_fan_out_but_members_can_be_edited_separately(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            combined = '尚界 Z7&Z7T 2026款'
            shared = dict(id='shared',name='共同竞品',version='',price='',models=[combined,'尚界 Z7 2025款'])
            benefit = dict(id='b',model=combined,version='',start='2026-01-01',end='',details='共用权益')
            solo = {**shared,'id':'solo','name':'独有竞品','models':['尚界 Z7T 2025款']}
            state = save(store.connect, {'rivals':[shared,solo],'benefits':[benefit]}, 0, '维护人', True)
            self.assertEqual([r['models'] for r in state['draft']['rivals']], [['尚界 Z7','尚界 Z7T'],['尚界 Z7T']])
            edit = copy.deepcopy(state['draft'])
            edit['rivals'][0]['models'].remove('尚界 Z7')
            saved = save(store.connect, edit, state['revision'], '维护人', False)
            self.assertEqual(saved['draft']['benefits'], [benefit])
            self.assertEqual([r['models'] for r in saved['draft']['rivals']], [['尚界 Z7T'],['尚界 Z7T']])
            self.assertEqual(saved['published'], state['draft'])

    def test_historical_links_project_on_read_and_only_new_edits_write(self):
        def rival(ident, name, *models):
            return dict(id=ident, name=name, version='早期版本', price='28', models=list(models))

        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            benefit = dict(id='权益', model='问界 M9 2024款', version='', start='2024-01-01', end='', details='充电')
            published = {'benefits': [benefit], 'rivals': [
                rival('a', '竞品甲', '问界 M9 2024款', '问界 M9 Ultimate 2026款', '享界 S9T 2026款')]}
            draft = copy.deepcopy(published)
            draft['rivals'].append(rival('b', '竞品乙', '问界 M9&M9U 2026款'))
            history = [json.dumps(data, ensure_ascii=False) for data in (published, draft)]
            with closing(store.connect()) as db, db:
                db.executemany('INSERT INTO profile_versions(kind,actor,time,data) VALUES(?,?,?,?)',
                               [(kind,'原用户','2026-01-01',raw) for kind,raw in zip(('发布','保存草稿'),history)])
            state = read(store.connect)
            self.assertEqual(state['published']['rivals'], [rival('a','竞品甲','问界 M9','享界 S9T')])
            self.assertEqual(state['draft']['rivals'], [*state['published']['rivals'], rival('b','竞品乙','问界 M9')])
            self.assertEqual(state['draft']['benefits'], [benefit])
            self.assertEqual(save(store.connect, draft, 2, '维护人', False), state)
            edited = copy.deepcopy(state['draft'])
            edited['rivals'][0]['models'].remove('问界 M9')
            self.assertEqual(save(store.connect, edited, 2, '维护人', False),
                             {**state, 'revision':3, 'draft':edited})
            with closing(store.connect()) as db:
                raw = [r['data'] for r in db.execute('SELECT data FROM profile_versions ORDER BY id')]
            self.assertEqual(raw[:2], history)
            self.assertEqual(json.loads(raw[2]), edited)

    def test_links_publish_independently_and_stale_writes_preserve_other_products(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            rivals = [{'id': 'x', 'name': '竞品甲', 'price': '19.8', 'version': '', 'models': ['产品甲', '产品乙']},
                      {'id': 'y', 'name': '竞品乙', 'price': '', 'version': '', 'models': ['产品甲']}]
            data = {'rivals': rivals, 'benefits': []}
            snapshot = save(store.connect, data, 0, '维护人', False)
            self.assertEqual(snapshot['published']['rivals'], [])
            released = save(store.connect, data, snapshot['revision'], '维护人', True)
            edited = copy.deepcopy(data)
            edited['rivals'][0]['models'].remove('产品甲')
            current = save(store.connect, edited, released['revision'], '另一位维护人', False)
            with self.assertRaises(Conflict):
                save(store.connect, data, released['revision'], '旧页面', True)
            self.assertEqual(read(store.connect), current)
            self.assertEqual(current['published'], data)
            self.assertEqual(current['draft']['rivals'][0]['models'], ['产品乙'])
            duplicate = copy.deepcopy(edited)
            duplicate['rivals'].append({**rivals[0], 'id': 'z'})
            with self.assertRaises(ValueError):
                save(store.connect, duplicate, current['revision'], '维护人', True)
            self.assertEqual(read(store.connect), current)
            empty = {'rivals':[], 'benefits':[]}
            cleared = save(store.connect, empty, current['revision'], '维护人', True)
            self.assertEqual(cleared['published'], empty)
            self.assertEqual(cleared['publishedRevision'], current['revision'] + 1)

    def test_new_benefit_has_content_only_and_old_title_still_loads(self):
        with TemporaryDirectory() as directory:
            store = CampaignStore(directory)
            new = dict(id='new',model='甲',version='',start='2026-01-01',end='',details='终身质保')
            legacy = {**new,'id':'old','details':'','name':'首销礼'}
            data = {'benefits':[new,legacy],'rivals':[]}
            save(store.connect, data, 0, '验收', True)
            self.assertEqual(read(store.connect)['published'], data)
            with self.assertRaisesRegex(ValueError, '请填写权益内容'):
                save(store.connect, {'benefits':[{**new,'details':''}],'rivals':[]}, 1, '验收', True)
            self.assertEqual(read(store.connect)['published'], data)
