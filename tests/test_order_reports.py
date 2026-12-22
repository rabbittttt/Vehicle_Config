"""Synthetic published reports; no workbench checkout or business files required."""
import os
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from order_analysis_source import load_order_facts
from order_source import ORDER_FILES, SourceError, resolve_files
from product_profiles import benefit_versions
from server import lock_workbook_path


class PublishedOrderTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.input = self.root / "shared" / "订单汇总"
        self.input.mkdir(parents=True)
        self.db = self.root / "order-preprocess.sqlite3"
        env = patch.dict(os.environ, {
            "ORDER_PREPROCESS_DB": str(self.db), "ORDER_SOURCE_MODE": "auto",
            "SHARED_DATA_ROOT": str(self.input.parent), "SOP_SOURCE_DIR": "",
        })
        env.start()
        self.addCleanup(env.stop)
        self.model = "测试 M6 2026款"
        self.lock = ORDER_FILES[2]
        self.writer = sqlite3.connect(self.db)
        self.addCleanup(self.writer.close)
        self.writer.executescript("""
            CREATE VIEW op2_contract AS SELECT 2 AS major, 0 AS minor;
            CREATE TABLE op2_head(report_id, file_name, kind, revision, saved_at, data_as_of,
                                  series_count, period_count, fact_count);
            CREATE VIEW op2_current AS SELECT * FROM op2_head;
            CREATE TABLE op2_series(series_id, report_id, subject_key, scope, name, brand, grain, phase, sort_no);
            CREATE TABLE op2_member(series_id,member_key,name);
            CREATE TABLE op2_period(series_id,period_no,period_key,start_at,end_at,status);
            CREATE TABLE op2_mix_item(series_id,item_no,role,dimension,label,basis);
            CREATE TABLE op2_mix(series_id,period_no,item_no,quantity,share,base_count);
            INSERT INTO op2_period VALUES
              (1,1,'2026-12-01','2026-12-01 00:00:00','2026-12-02 00:00:00','observed'),
              (1,2,'2026-12-02','2026-12-02 00:00:00','2026-12-03 00:00:00','observed'),
              (1,3,'total','2026-12-01 00:00:00','2026-12-03 00:00:00','observed'),
              (1,4,'last28','2026-11-05 00:00:00','2026-12-03 00:00:00','observed'),
              (2,1,'2026-12','2026-12-01 00:00:00','2026-12-03 00:00:00','observed');
            INSERT INTO op2_mix_item VALUES
              (1,1,'kpi','交车锁单','',''), (1,2,'option','版本','A','锁单'),
              (2,1,'kpi','交车锁单','',''), (2,2,'option','版本','A','锁单'), (2,3,'option','版本','B','锁单');
            INSERT INTO op2_mix VALUES
              (1,1,1,4,NULL,NULL),(1,2,1,0,NULL,NULL),(1,3,1,999,NULL,NULL),
              (1,1,2,1,0.25,4),(1,2,2,0,NULL,0),(1,4,2,5,0.5,10),
              (2,1,1,4,NULL,NULL),(2,1,2,1,0.25,4);
        """)
        with self.writer:
            self.report(1, self.lock, "lock_mix", 2, 5, 8)
            self.series(1, 1, "day")
            self.series(2, 1, "month")
        (self.input / self.lock).write_bytes(b"broken obsolete Excel")
        (self.input / self.lock.replace(".xlsx", "_2021-2025.xlsx")).write_bytes(b"old archive")

    def report(self, rid, name, kind, count, periods, facts):
        self.writer.execute("INSERT INTO op2_head VALUES (?,?,?,?,?,?,?,?,?)",
                            (rid, name, kind, f"{rid:032x}", "2026-12-03 13:00:00.000",
                             "2026-12-03 00:00:00", count, periods, facts))

    def series(self, sid, rid, grain, phase=0):
        self.writer.execute("INSERT INTO op2_series VALUES (?,?,?,'generation',?,'测试',?,?,0)",
                            (sid, rid, "gen:" + self.model, self.model, grain, phase))

    def test_native_and_excel_match_once(self):
        book = Workbook()
        book.active.title = self.model + "by天"
        book.active.append(["指标", "统计类型", "分类", "26/12/01"])
        book.active.append(["小订", "数量", "数量", 12])
        book.save(self.input / ORDER_FILES[0])
        book.close()
        before = self.db.read_bytes()
        rows, notes = load_order_facts(self.input, [self.model], reports={"lock", "small"})
        self.assertFalse(notes)
        self.assertEqual(set(rows[self.model]), {"2026-12-01", "2026-12-02"})
        self.assertEqual(rows[self.model]["2026-12-01"]["small"]["value"], 12)
        self.assertEqual(rows[self.model]["2026-12-02"]["lock"]["value"], 0)
        ref = lock_workbook_path(self.root)
        self.assertEqual(benefit_versions(ref, self.model), ("A", "B"))
        self.assertEqual(self.db.read_bytes(), before)
        self.assertFalse(list(self.root.rglob(".order-source")))
        with patch.dict(os.environ, ORDER_SOURCE_MODE="sqlite"):
            with self.assertRaisesRegex(ValueError, "缺数据"):
                load_order_facts(self.input, [self.model], reports={"lock", "small"})
        with patch.dict(os.environ, ORDER_SOURCE_MODE="excel"):
            self.assertEqual(lock_workbook_path(self.root), self.input / self.lock)

    def test_canonical_identity_survives_renaming(self):
        with self.writer:
            self.writer.execute("UPDATE op2_series SET name='测试 新名称'")
        rows, notes = load_order_facts(self.input, [self.model], reports={"lock"})
        self.assertFalse(notes)
        self.assertEqual(rows[self.model]["2026-12-01"]["lock"]["value"], 4)
        self.assertEqual(benefit_versions(lock_workbook_path(self.root), self.model), ("A", "B"))

    def test_pinned_version_and_catalog_cache(self):
        old = lock_workbook_path(self.root)
        with self.writer:
            self.writer.execute("UPDATE op2_head SET revision=?", ("a" * 32,))
        with self.assertRaises(SourceError):
            benefit_versions(old, self.model)
        ref = lock_workbook_path(self.root)
        self.assertEqual(benefit_versions(ref, self.model), ("A", "B"))
        with self.writer:
            self.writer.execute("UPDATE op2_head SET revision=?", ("b" * 32,))
            self.writer.execute("UPDATE op2_mix_item SET label='C' WHERE item_no=3")
        self.assertEqual(benefit_versions(lock_workbook_path(self.root), self.model), ("A", "C"))
        with self.writer:
            self.writer.execute("DROP VIEW op2_contract")
        with self.assertRaises(SourceError):
            resolve_files(self.input)

    def test_daily_launch_and_two_cancellation_clocks(self):
        self.writer.executescript("""
            CREATE TABLE op2_launch(series_id,period_no,converted,direct,retained,locked,retained_cum,locked_cum);
            CREATE TABLE op2_cancel_day(series_id,period_no,small_cancel,order_cancel,cancelled,small_cancel_cum);
            CREATE TABLE op2_cancel_hour(series_id,period_no,small_orders);
            INSERT INTO op2_period VALUES
              (3,1,'D1','2026-12-01 15:00:00','2026-12-02 00:00:00','observed'),
              (4,1,'2026-12-02','2026-12-02 00:00:00','2026-12-03 00:00:00','observed'),
              (5,1,'2026-12-01 09','2026-12-01 09:00:00','2026-12-01 10:00:00','observed');
            INSERT INTO op2_launch VALUES (3,1,4,3,7,2,7,2);
            INSERT INTO op2_cancel_day VALUES (4,1,3,7,10,8);
            INSERT INTO op2_cancel_hour VALUES (5,1,12);
        """)
        with self.writer:
            self.report(2, ORDER_FILES[5], "launch", 1, 1, 1)
            self.report(3, ORDER_FILES[3], "cancel", 2, 2, 2)
            self.series(3, 2, "day", 1)
            self.series(4, 3, "day")
            self.series(5, 3, "hour")
        rows, notes = load_order_facts(self.input, [self.model], reports={"lock", "launch", "cancel"})
        self.assertFalse(notes)
        day = rows[self.model]["2026-12-01"]
        self.assertEqual(day["lock"]["value"], 2)
        self.assertEqual(day["cumulative_net"]["start"], "2026-12-01")
        self.assertTrue(day["small"]["partial"])
        self.assertEqual(rows[self.model]["2026-12-02"]["small_cancel"]["value"], 3)
        self.assertEqual(rows[self.model]["2026-12-02"]["cumulative_cancel"]["value"], 8)
        with self.writer:
            self.writer.execute("UPDATE op2_cancel_day SET cancelled=13")
        with self.assertRaises(ValueError):
            load_order_facts(self.input, [self.model], reports={"cancel"})
