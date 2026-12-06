"""台帳の作り直しが途中で止まった日(2026-12-06 現場で起きた最悪のケース)。

元の台帳(第1パス)に PLEASE WAIT.txt が残り、中身は途中の古い値(公差・引当の受注が違う)。
控え(第2パス)は作り直した正しいデータ。本ツールには DBflag の切り替えは無く、決まりはモードだけ(0.3.18):

- オフライン: 第2パスをはじめから見る。足りない(空・列が無い)公差などだけ第1で見る
- オンライン: 第1が元。足りない分は第2で見る
- オンラインでも PLEASE WAIT.txt があれば(作り直しの途中・途中で止まった)、オフラインと同じ読み方
  (2026-12-06 ご指示)。30 分より古ければ「止まっています」と知らせる

VBA の「日稲:SIKAHIKINOW.accdbがありません_ReadCheck_HistorySave」(PLEASE WAIT.txt に引っかかって
Lot情報履歴を書かずに抜ける)は、どちらのモードでも出ないこと、Lot情報履歴が書かれることも確かめる。
"""
from __future__ import annotations

import shutil
import sqlite3

from tests import test_business_flow as flow
from ufkensa import user_settings
from ufkensa.kensa import cache_registry, paths

LOT = flow.LOT
GOOD_ORDER, OLD_ORDER = "54033469", "99999999"


class PleaseWaitTest(flow.FlowBase):
    def setUp(self) -> None:
        super().setUp()
        main, nxt = self.tmp / "main", self.tmp / "next"
        main.mkdir()
        nxt.mkdir()
        for n in ("SIKALOT", "SIKAHIKI", "SIKAODR"):
            for d in (main, nxt):
                shutil.copy(self.db_dir / f"{n}.sqlite3", d / f"{n}.sqlite3")
        (main / "PLEASE WAIT.txt").write_text("", encoding="utf-8")
        # 第1は途中の古い値: 製造公差が 9.9(控えの正しい値は 0.35)、引当の受注番号が古い
        with sqlite3.connect(main / "SIKALOT.sqlite3") as c:
            c.execute('UPDATE "仕掛" SET "板厚公差_製造_ﾌﾟﾗｽ" = \'9.9\', "板厚公差_製造_ﾏｲﾅｽ" = \'9.9\' '
                      'WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        with sqlite3.connect(main / "SIKAHIKI.sqlite3") as c:
            c.execute('UPDATE "仕掛" SET "受注番号" = ? WHERE "ﾛｯﾄ番号" = ?', (OLD_ORDER, LOT))
        d = user_settings.get(paths.KEY_PATHS, {})
        d[paths.KEY_LOT] = {paths.FIRST: str(main) + "/", paths.SECOND: str(nxt) + "/"}
        user_settings.save(paths.KEY_PATHS, d)
        self.main, self.next = main, nxt

    def register(self, mode: str) -> dict:
        paths.set_mode(mode)
        cache_registry.clear_all()
        self.op("start")
        self.op("worker", card=flow.CARD)
        return self.op("lot", lot=LOT.lower())

    def history(self) -> list[str]:
        sh = self.store.sheet("Lot情報履歴")
        return [] if sh is None else [" ".join(str(x) for x in sh.row(r)[:6]) for r in range(2, sh.last_row(3) + 1)]

    def test_offline_reads_second_from_start(self) -> None:
        d = self.register(paths.OFFLINE)
        texts = self.texts(d)
        self.assertEqual(d["view"]["header"]["lot"], LOT, texts)
        self.assertEqual(d["view"]["tolerance"]["apk"], "15.350", texts)      # 第2の正しい公差(第1の 9.9 ではない)
        self.assertFalse([t for t in texts if "がありません" in t], texts)       # VBA の HistorySave の知らせは出ない
        h = self.history()
        self.assertTrue(any(LOT in x and GOOD_ORDER in x for x in h), h)       # Lot情報履歴は第2の引当で書く
        self.assertFalse(any(OLD_ORDER in x for x in h), h)

    def test_offline_missing_tolerance_from_first(self) -> None:
        """第2で公差が空なら、第1で見る(決まりどおり。第1が途中でも)"""
        with sqlite3.connect(self.next / "SIKALOT.sqlite3") as c:
            c.execute('UPDATE "仕掛" SET "板厚公差_製造_ﾌﾟﾗｽ" = \'\', "板厚公差_製造_ﾏｲﾅｽ" = \'\' WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        d = self.register(paths.OFFLINE)
        self.assertEqual(d["view"]["tolerance"]["apk"], "24.900", self.texts(d))

    def test_online_with_flag_reads_second(self) -> None:
        d = self.register(paths.ONLINE)
        texts = self.texts(d)
        self.assertEqual(d["view"]["tolerance"]["apk"], "15.350", texts)      # 第2の正しい公差
        self.assertTrue(any("作り直しの途中" in t for t in texts), texts)
        self.assertFalse([t for t in texts if "がありません" in t], texts)
        h = self.history()
        self.assertTrue(any(LOT in x and GOOD_ORDER in x for x in h), h)
        self.assertFalse(any(OLD_ORDER in x for x in h), h)

    def test_online_with_old_flag_says_stuck(self) -> None:
        import os
        import time
        old = time.time() - 40 * 60
        os.utime(self.main / "PLEASE WAIT.txt", (old, old))
        d = self.register(paths.ONLINE)
        texts = self.texts(d)
        self.assertEqual(d["view"]["tolerance"]["apk"], "15.350", texts)
        self.assertTrue(any("止まっています" in t and "40 分前" in t for t in texts), texts)

    def test_online_with_flag_missing_tolerance_from_first(self) -> None:
        with sqlite3.connect(self.next / "SIKALOT.sqlite3") as c:
            c.execute('UPDATE "仕掛" SET "板厚公差_製造_ﾌﾟﾗｽ" = \'\', "板厚公差_製造_ﾏｲﾅｽ" = \'\' WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        d = self.register(paths.ONLINE)
        self.assertEqual(d["view"]["tolerance"]["apk"], "24.900", self.texts(d))   # 足りない公差は第1で補う

    def test_online_without_flag_reads_first(self) -> None:
        (self.main / "PLEASE WAIT.txt").unlink()
        d = self.register(paths.ONLINE)
        texts = self.texts(d)
        self.assertEqual(d["view"]["tolerance"]["apk"], "24.900", texts)      # いつもどおり第1
        self.assertFalse([t for t in texts if "作り直し" in t], texts)

    def test_online_lot_missing_in_first_uses_second(self) -> None:
        (self.main / "PLEASE WAIT.txt").unlink()
        with sqlite3.connect(self.main / "SIKALOT.sqlite3") as c:
            c.execute('DELETE FROM "仕掛" WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        with sqlite3.connect(self.main / "SIKAHIKI.sqlite3") as c:
            c.execute('DELETE FROM "仕掛" WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        d = self.register(paths.ONLINE)
        texts = self.texts(d)
        self.assertEqual(d["view"]["header"]["lot"], LOT, texts)
        self.assertEqual(d["view"]["tolerance"]["apk"], "15.350", texts)
        self.assertFalse([t for t in texts if "がありません" in t], texts)
        self.assertTrue(any(LOT in x and GOOD_ORDER in x for x in self.history()), self.history())
