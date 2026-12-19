"""Order preview and benefit versions share the same per-file source policy."""
from contextlib import closing
import os
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook

import product_profiles
from order_analysis_source import load_order_facts
from server import lock_workbook_path


class OrderDatabaseTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        root = Path(temp.name)
        self.shared = root / "shared" / "订单汇总"
        self.shared.mkdir(parents=True)
        self.data = root / "database" / "vehicle-config"
        self.db = root / "database" / "order-preprocess" / "order-preprocess.sqlite3"
        self.db.parent.mkdir(parents=True)
        env = patch.dict(os.environ, {
            "ORDER_SOURCE_MODE": "auto", "ORDER_PREPROCESS_DB": "", "SOP_SOURCE_DIR": "",
            "SHARED_DATA_ROOT": str(self.shared.parent), "PLANHUB_APP_DATA_DIR": str(self.data),
        })
        env.start()
        self.addCleanup(env.stop)
        self.model = "测试 A 2026款"
        self.name = product_profiles.LOCK_WORKBOOK
        with closing(sqlite3.connect(self.db)) as db, db:
            db.executescript("""
              CREATE TABLE run_file(file_name,run_id,file_id,saved_at,sheets,rows,cells);
              CREATE TABLE sheet(run_id,parent_key,sheet_key,name,ordinal,rows,cols,freeze,state);
              CREATE TABLE cell(run_id,parent_key,sheet_key,row,col,number,number_format,data_type,text);
              CREATE TABLE "merge"(run_id,parent_key,sheet_key,min_row,min_col,max_row,max_col);
            """)
            db.execute("INSERT INTO run_file VALUES (?, 'run', 'file1', '2026-12-02 00:00:00.123', 2, 4, 2)", (self.name,))
            for i, (key, header, label, item) in enumerate([
                    ("by天", "26/12/1", "交车锁单", "数量"), ("by月", "26-12", "版本", "标准版")]):
                db.execute("INSERT INTO sheet VALUES ('run','file1',?,?,?,2,4,NULL,'visible')",
                           (key, self.model + key, i))
                for r, row in enumerate([["指标", "统计类型", "分类", header], [label, "数量", item, 23]], 1):
                    for c, v in enumerate(row, 1):
                        db.execute("INSERT INTO cell VALUES ('run','file1',?,?,?,?,?,?,?)",
                                   (key, r, c, v if isinstance(v, int) else None,
                                    "YYYY-MM-DD" if r == 1 and c == 4 else "General",
                                    "n" if isinstance(v, int) else "s", v if isinstance(v, str) else None))

    def excel(self, report, label, count):
        book = Workbook()
        book.active.title = self.model + "by天"
        book.active.append(["指标", "统计类型", "分类", "26/12/01"])
        book.active.append([label, "数量", "数量", count])
        book.save(self.shared / report)
        book.close()

    def test_mixed_preview_and_catalog(self):
        self.excel(self.name, "交车锁单", 5)
        self.excel("鸿蒙智行小订选配比例分析_2021-2025.xlsx", "小订", 10)
        facts, notes = load_order_facts(self.shared, [self.model], reports={"lock", "small"})
        self.assertFalse(notes)
        values = facts[self.model]["2026-12-01"]
        self.assertEqual((values["lock"]["value"], values["small"]["value"]), (23, 10))
        self.assertEqual(product_profiles.benefit_versions(lock_workbook_path(self.data), self.model), ("标准版",))
        os.environ["ORDER_SOURCE_MODE"] = "sqlite"
        with self.assertRaisesRegex(ValueError, "缺数据"):
            load_order_facts(self.shared, [self.model], reports={"small"})
        os.environ["ORDER_SOURCE_MODE"] = "excel"
        self.assertEqual(lock_workbook_path(self.data), self.shared / self.name)

    def test_incomplete_input_aborts_preview(self):
        self.excel(self.name, "交车锁单", 5)
        with closing(sqlite3.connect(self.db)) as db, db:
            db.execute("DELETE FROM sheet WHERE ordinal=1")
        with self.assertRaisesRegex(ValueError, "未写完整"):
            load_order_facts(self.shared, [self.model], reports={"lock"})
