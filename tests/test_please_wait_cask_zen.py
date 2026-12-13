"""キャスク・全ヵ所でも、台帳の作り直しが途中で止まった日(PLEASE WAIT.txt が残る)に第2パスで読む(2026-12-06)。

第1は途中の古い値(製造板厚公差 9.9・古い受注番号)、第2は正しい値(0.45・正しい受注番号)。オンライン。
- PLEASE WAIT.txt がある → 第2の公差・第2の引当で Lot情報履歴、「作り直しの途中」の知らせ。VBA の「…がありません」は出ない
- PLEASE WAIT.txt が無い → いつもどおり第1
"""
from __future__ import annotations

import shutil
import sqlite3
from pathlib import Path

from tests import test_screen_cask as cask_t
from tests import test_screen_zenkasho as zen_t
from ufkensa import user_settings
from ufkensa.kensa import cache_registry, paths

LOT = "RX021T0"
GOOD_ORDERS, OLD_ORDER = {"04093803", "04093316"}, "99999999"


def split_ledger(db_dir: Path, tmp: Path) -> tuple[Path, Path]:
    main, nxt = tmp / "main", tmp / "next"
    main.mkdir()
    nxt.mkdir()
    for n in ("SIKALOT", "SIKAHIKI", "SIKAODR"):
        for d in (main, nxt):
            shutil.copy(db_dir / f"{n}.sqlite3", d / f"{n}.sqlite3")
    (main / "PLEASE WAIT.txt").write_text("", encoding="utf-8")
    with sqlite3.connect(main / "SIKALOT.sqlite3") as c:
        c.execute('UPDATE "仕掛" SET "板厚公差_製造_ﾌﾟﾗｽ" = \'9.9\', "板厚公差_製造_ﾏｲﾅｽ" = \'9.9\' WHERE "ﾛｯﾄ番号" = ?', (LOT,))
    with sqlite3.connect(main / "SIKAHIKI.sqlite3") as c:
        c.execute('UPDATE "仕掛" SET "受注番号" = ? WHERE "ﾛｯﾄ番号" = ?', (OLD_ORDER, LOT))
    d = user_settings.get(paths.KEY_PATHS, {})
    d[paths.KEY_LOT] = {paths.FIRST: str(main) + "/", paths.SECOND: str(nxt) + "/"}
    user_settings.save(paths.KEY_PATHS, d)
    paths.set_mode(paths.ONLINE)
    cache_registry.clear_all()
    return main, nxt


def history_orders(store) -> list[str]:
    sh = store.sheet("Lot情報履歴")
    if sh is None:
        return []
    return [str(sh.row(r)[1]).lstrip("'") for r in range(2, sh.last_row(3) + 1) if str(sh.row(r)[2]) == LOT]


def width(lo: str, hi: str) -> float:
    return round(float(hi) - float(lo), 3)


class CaskPleaseWaitTest(cask_t.CaskScreenTest):
    def setUp(self) -> None:
        super().setUp()
        self.main, self.next = split_ledger(self.db_dir, self.tmp)

    def thick(self, d) -> float:
        t = next(x for x in d["view"]["header"]["tolerance"] if x["name"] == "厚")
        return width(t["lo"], t["hi"])

    def test_flag_reads_second(self) -> None:
        self.post("open")
        d = self.post("lot", lot=LOT.lower())
        texts = self.texts(d)
        self.assertEqual(d["view"]["form"]["lot_box"], LOT, texts)
        self.assertEqual(self.thick(d), 0.9, texts)                               # 第2の 0.45(第1の 9.9 なら 19.8)
        self.assertTrue(any("作り直しの途中" in t for t in texts), texts)
        self.assertFalse([t for t in texts if "がありません" in t], texts)
        orders = history_orders(self.store)
        self.assertTrue(orders and set(orders) <= GOOD_ORDERS, orders)            # Lot情報履歴は第2の引当

    def test_no_flag_reads_first(self) -> None:
        (self.main / "PLEASE WAIT.txt").unlink()
        cache_registry.clear_all()
        self.post("open")
        d = self.post("lot", lot=LOT.lower())
        self.assertEqual(self.thick(d), 19.8, self.texts(d))
        self.assertFalse([t for t in self.texts(d) if "作り直し" in t], self.texts(d))



for _n in [n for n in dir(cask_t.CaskScreenTest) if n.startswith("test_")]:
    setattr(CaskPleaseWaitTest, _n, None)


class ZenPleaseWaitTest(zen_t.ZenBase):
    def setUp(self) -> None:
        super().setUp()
        self.main, self.next = split_ledger(self.tmp / "db", self.tmp)

    def thick(self, d) -> float:
        g = next(x for x in d["view"]["groups"] if x["label"] == "厚")
        lo, hi = g["tol"].split("〜")
        return width(lo, hi)

    def texts(self, d) -> list[str]:
        return [m["text"] for m in d.get("messages", [])] + ([d["stop"]["text"]] if d.get("stop") else [])

    def test_flag_reads_second(self) -> None:
        d = self.open_ippan()
        texts = self.texts(d)
        self.assertEqual(self.thick(d), 0.9, texts)
        self.assertTrue(any("作り直しの途中" in t for t in texts), texts)
        self.assertFalse([t for t in texts if "がありません" in t], texts)
        orders = history_orders(self.store)
        self.assertTrue(orders and set(orders) <= GOOD_ORDERS, orders)

    def test_no_flag_reads_first(self) -> None:
        (self.main / "PLEASE WAIT.txt").unlink()
        cache_registry.clear_all()
        d = self.open_ippan()
        self.assertEqual(self.thick(d), 19.8, self.texts(d))


def age_flag(main: Path, minutes: int) -> None:
    import os
    import time
    t = time.time() - minutes * 60
    os.utime(main / "PLEASE WAIT.txt", (t, t))
    cache_registry.clear_all()


class CaskStuckTest(CaskPleaseWaitTest):
    def test_old_flag_says_stuck(self) -> None:
        age_flag(self.main, 40)
        self.post("open")
        d = self.post("lot", lot=LOT.lower())
        texts = self.texts(d)
        self.assertEqual(self.thick(d), 0.9, texts)
        self.assertTrue(any("止まっています" in t and "40 分前" in t for t in texts), texts)


class ZenStuckTest(ZenPleaseWaitTest):
    def test_old_flag_says_stuck(self) -> None:
        age_flag(self.main, 40)
        d = self.open_ippan()
        texts = self.texts(d)
        self.assertEqual(self.thick(d), 0.9, texts)
        self.assertTrue(any("止まっています" in t and "40 分前" in t for t in texts), texts)
