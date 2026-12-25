"""第3パス(公差だけの台帳)の決まり(2026-12-25)。通常検査・キャスク・全ヵ所で同じこと。

第2 = 公差の列が無い圧縮版 / 第1の公差 9.9 / 第3の公差 = もとの正しい値(第2がもともと持っていた値)
"""
from __future__ import annotations

import sqlite3
from unittest import mock

from tests import test_business_flow as flow
from tests import test_mode_switch_lot as msl
from ufkensa.kensa import cache_registry, lot, lot_ledger, lot_third, paths

ON, OFF = paths.ONLINE, paths.OFFLINE
GRADE = "品質ｸﾞﾚｰﾄﾞ_ﾌﾗｯﾄﾈｽ"
KEEP = ("ﾛｯﾄ番号", "ｵｰﾀﾞｰ番号", *lot_third.DIMS, *lot_third.ALL_TOLERANCES, GRADE)


def make_third(tmp, nxt):
    """第2(まだ列がそろっている)から第3を作り、第2から公差と歪等級の列を落とす。"""
    third = tmp / "third"
    third.mkdir()
    src = nxt / "SIKALOT.sqlite3"
    with sqlite3.connect(src) as c:
        rows = c.execute("SELECT " + ",".join(f'"{x}"' for x in KEEP) + ' FROM "仕掛"').fetchall()
    with sqlite3.connect(third / paths.THIRD_DEFAULT_NAME) as c:
        # 本番の第3は数の列が REAL('1.200' ではなく 1.2)
        c.execute('CREATE TABLE "仕掛" (' + ",".join(
            f'"{x}" ' + ("REAL" if x in lot_third.DIMS or x in lot_third.ALL_TOLERANCES else "TEXT") for x in KEEP) + ")")
        c.executemany(f'INSERT INTO "仕掛" VALUES ({",".join("?" * len(KEEP))})',
                      [[None if v == "" else v for v in r] for r in rows])
        c.execute("CREATE TABLE _meta (key TEXT, value TEXT)")
        c.execute("INSERT INTO _meta VALUES ('generated_at', '2026-12-25T14:45:44')")
    c.close()
    with sqlite3.connect(src) as c:
        have = [r[1] for r in c.execute('PRAGMA table_info("仕掛")')]
        cols = ",".join(f'"{x}"' for x in have if x not in lot_third.ALL_TOLERANCES and x != GRADE)
        c.execute(f'CREATE TABLE t AS SELECT {cols} FROM "仕掛"')
        c.execute('DROP TABLE "仕掛"')
        c.execute('ALTER TABLE t RENAME TO "仕掛"')
    c.close()
    return third


class _Third:
    def setUp(self) -> None:
        super().setUp()
        self.third = make_third(self.tmp, self.next)
        self.tfile = self.third / paths.THIRD_DEFAULT_NAME
        paths.set_third(path=str(self.third) + "/")

    def sql(self, f, q, *a) -> None:
        with sqlite3.connect(f) as c:
            c.execute(q, a)
        c.close()

    def no_first(self) -> None:
        (self.main / "SIKALOT.sqlite3").unlink()

    def used(self, mode, why) -> None:
        t, texts = self._go(mode)
        self.assertEqual(t, self.NEXT_T, texts)
        hit = [x for x in texts if "第3パス(12月25日14時45分作成)の公差です" in x]
        self.assertEqual(len(hit), 1, texts)
        self.assertIn(why, hit[0])

    def stopped(self, mode, why) -> None:
        texts = self.stop_texts(mode)
        self.assertTrue(any("ロット登録を止めました" in x and why in x for x in texts), texts)

    def stop_texts(self, mode):
        """公差の値は見ず、知らせと止まった理由だけ。"""
        paths.set_mode(mode)
        cache_registry.clear_all()
        return self.lot_texts()

    # -- 第3を開かないとき
    def test_first_ok_never_opens_third(self) -> None:
        for mode in (OFF, ON):
            with mock.patch.object(lot_third, "_third_rows", side_effect=AssertionError("第3を開いた")):
                t, texts = self._go(mode)
            self.assertEqual(t, self.MAIN_T, (mode, texts))
            self.assertFalse([x for x in texts if "第3パス" in x], texts)

    # -- 第3で埋めるとき
    def test_first_missing(self) -> None:
        self.no_first()
        self.used(OFF, "第1パスのロット台帳が読めない")

    def test_first_missing_online(self) -> None:
        self.no_first()
        self.used(ON, "第1パスのロット台帳が読めない")

    def test_first_broken(self) -> None:
        (self.main / "SIKALOT.sqlite3").write_bytes(b"broken" * 100)
        self.used(OFF, "第1パスのロット台帳が読めない")

    def test_lot_not_in_first(self) -> None:
        self.sql(self.main / "SIKALOT.sqlite3", 'DELETE FROM "仕掛" WHERE "ﾛｯﾄ番号" = ?', self.LOT)
        self.used(OFF, "第1パスにこのロットが無い")

    def test_first_tolerance_blank(self) -> None:
        self.sql(self.main / "SIKALOT.sqlite3", 'UPDATE "仕掛" SET ' + ",".join(
            f'"{c}" = \'\'' for c in lot_third.ALL_TOLERANCES) + ' WHERE "ﾛｯﾄ番号" = ?', self.LOT)
        self.used(OFF, "第1パスの公差が空")

    def test_first_dims_differ(self) -> None:
        self.sql(self.main / "SIKALOT.sqlite3", 'UPDATE "仕掛" SET "製造板厚" = \'77.7\' WHERE "ﾛｯﾄ番号" = ?', self.LOT)
        self.used(OFF, "第1パスの製造寸法が第2パスと違う")

    # -- 第3でもだめなら止める
    def test_lot_not_in_third_stops(self) -> None:
        self.no_first()
        self.sql(self.tfile, 'DELETE FROM "仕掛" WHERE "ﾛｯﾄ番号" = ?', self.LOT)
        self.stopped(OFF, "第3パスにもこのロットがありません")

    def test_order_differs_stops(self) -> None:
        self.no_first()
        self.sql(self.tfile, 'UPDATE "仕掛" SET "ｵｰﾀﾞｰ番号" = \'1\' WHERE "ﾛｯﾄ番号" = ?', self.LOT)
        self.stopped(OFF, "オーダー番号が第2パスと違います")

    def test_third_dims_differ_stops(self) -> None:
        self.no_first()
        self.sql(self.tfile, 'UPDATE "仕掛" SET "製造板幅" = 1 WHERE "ﾛｯﾄ番号" = ?', self.LOT)
        self.stopped(OFF, "製造寸法が第2パスと違います")

    def test_third_file_missing_stops(self) -> None:
        self.no_first()
        self.tfile.unlink()
        self.stopped(OFF, "第3パスも読めません")

    def test_first_dims_differ_and_no_third_does_not_use_first(self) -> None:
        self.sql(self.main / "SIKALOT.sqlite3", 'UPDATE "仕掛" SET "製造板厚" = \'77.7\' WHERE "ﾛｯﾄ番号" = ?', self.LOT)
        self.tfile.unlink()
        self.stopped(OFF, "第1パスの製造寸法が第2パスと違う")

    # -- 設定が空なら前のまま
    def test_blank_setting_is_as_before(self) -> None:
        paths.set_third(path="")
        self.no_first()
        texts = self.stop_texts(OFF)
        self.assertFalse([x for x in texts if "第3パス" in x or "止めました" in x], texts)
        self.assertTrue([x for x in texts if "公差が 0 になります" in x], texts)


class NormalThirdTest(_Third, msl.NormalModeTest):
    def lot_texts(self):
        self.op("start")
        self.op("worker", card=flow.CARD)
        return self.texts(self.op("lot", lot=self.LOT.lower()))

    def test_quality_grade_also_filled_by_same_rule(self) -> None:
        """歪等級など、公差以外の「第2に無い列」も引く所(read_rows)で同じように埋まる。"""
        paths.set_mode(OFF)
        self.no_first()
        with sqlite3.connect(self.tfile) as c:
            c.execute(f'UPDATE "仕掛" SET "{GRADE}" = \'7\' WHERE "ﾛｯﾄ番号" = ?', (self.LOT,))
        c.close()
        cache_registry.clear_all()
        r = lot_ledger.read_rows(lot_ledger.LOT, lot_ledger.arrbox_filter(self.LOT))
        self.assertEqual({x[r.columns().index(GRADE)] for x in r.rows}, {"7"})

    def test_real_zero_length_lot_is_found_in_second(self) -> None:
        """第2の数の列(REAL)で ｵｰﾀﾞｰ板丈 が 0 のロットも、第1(文字の 0.0)と同じく見つかる。"""
        f = self.next / "SIKALOT.sqlite3"
        with sqlite3.connect(f) as c:
            cols = [r[1] for r in c.execute('PRAGMA table_info("仕掛")')]
            c.execute('CREATE TABLE t (' + ",".join(f'"{x}" {"REAL" if x == "ｵｰﾀﾞｰ板丈" else "TEXT"}' for x in cols) + ")")
            c.execute('INSERT INTO t SELECT * FROM "仕掛"')
            c.execute('DROP TABLE "仕掛"')
            c.execute('ALTER TABLE t RENAME TO "仕掛"')
            c.execute('UPDATE "仕掛" SET "ｵｰﾀﾞｰ板丈" = 0.0 WHERE "ﾛｯﾄ番号" = ?', (self.LOT,))
        c.close()
        self.no_first()
        paths.set_mode(OFF)
        cache_registry.clear_all()
        r = lot.read_lot_row(self.LOT)                    # 登録まで進めると、丈 0 は設備仕様で止まる(別の決まり)
        self.assertIsNotNone(r.values)
        self.assertIn("第3パス(", r.third)

    def test_stop_keeps_current_lot(self) -> None:
        paths.set_mode(OFF)
        self.op("start")
        self.op("worker", card=flow.CARD)
        self.op("lot", lot=self.LOT.lower())
        self.no_first()
        self.tfile.unlink()
        cache_registry.clear_all()
        d = self.op("lot", lot=self.LOT.lower())
        self.assertTrue(any("ロット登録を止めました" in x for x in self.texts(d)), self.texts(d))
        self.assertEqual(self.s.state.lot, self.LOT)


class CaskThirdTest(_Third, msl.CaskModeTest):
    def lot_texts(self):
        self.post("open")
        d = self.post("lot", lot=self.LOT.lower())
        return self.texts(d) + ([d["stop"]["text"]] if d.get("stop") else [])


class ZenThirdTest(_Third, msl.ZenModeTest):
    def lot_texts(self):
        self.s.start()
        self.s.start("一般")
        d = self.s.set_form("LotBox", self.LOT.lower()).to_dict()
        return [m["text"] for m in d.get("messages", [])] + ([d["stop"]["text"]] if d.get("stop") else [])


class SettingTest(msl.NormalModeTest):
    def test_save_reset_and_check(self) -> None:
        third = make_third(self.tmp, self.next)
        self.assertTrue(paths.check_third("")["ok"])
        paths.set_third(path=str(third), name="別名")
        self.assertEqual(paths.third_name(), "別名.sqlite3")
        self.assertIn("見つかりません", paths.check_third()["message"])
        r = paths.check_third(name="")
        self.assertTrue(r["ok"], r)
        self.assertIn("12月25日14時45分作成", r["message"])
        self.assertTrue(paths.item_changed(paths.LOT))
        self.assertRaises(ValueError, paths.set_third, name="a/b")
        paths.set_path(paths.LOT, "x", paths.FIRST)            # ほかを保存しても消えない
        self.assertEqual(paths.third_path(), str(third))
        paths.reset_item(paths.LOT)
        self.assertEqual(paths.third_file(), "")

    def test_check_tells_lacking_columns(self) -> None:
        d = self.tmp / "x"
        d.mkdir()
        with sqlite3.connect(d / paths.THIRD_DEFAULT_NAME) as c:
            c.execute('CREATE TABLE "仕掛" ("ﾛｯﾄ番号" TEXT)')
        c.close()
        r = paths.check_third(str(d))
        self.assertFalse(r["ok"])
        self.assertIn("列が足りない", r["message"])


for _cls in (NormalThirdTest, CaskThirdTest, ZenThirdTest, SettingTest):      # 受け継いだ試験は元の所で済んでいる
    for _n in [n for n in dir(_cls) if n.startswith("test_") and not hasattr(_Third, n) and n not in vars(_cls)]:
        setattr(_cls, _n, None)
