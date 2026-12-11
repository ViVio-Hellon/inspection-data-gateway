"""オンライン/オフラインの切り替えでロットの台帳が正しく読めるか(通常検査・キャスク・全ヵ所)。

PLEASE WAIT.txt は無い。第1(元)と第2(控え)で値を変えておく:
  第1 = 製造板厚公差 9.9・受注番号 99999999 / 第2 = 元のまま(正しい値)
- オンライン: 第1が優位。第1が空の項目だけ第2で補う
- オフライン: 第2が優位(はじめから第2)。第2が空の項目だけ第1で補う
- 同じ画面のまま オンライン→オフライン→オンライン と切り替えても、そのたび正しく読む(覚えが残らない)
Lot情報履歴 の受注番号も、優位な側の引当で書かれること。
"""
from __future__ import annotations

import shutil
import sqlite3
from pathlib import Path

from tests import test_business_flow as flow
from tests import test_screen_cask as cask_t
from tests import test_screen_zenkasho as zen_t
from ufkensa import user_settings
from ufkensa.kensa import cache_registry, paths

MAIN_ORDER = "99999999"
ON, OFF = paths.ONLINE, paths.OFFLINE


def split(db_dir: Path, tmp: Path, lot: str) -> tuple[Path, Path]:
    main, nxt = tmp / "main", tmp / "next"
    main.mkdir()
    nxt.mkdir()
    for n in ("SIKALOT", "SIKAHIKI", "SIKAODR"):
        for d in (main, nxt):
            shutil.copy(db_dir / f"{n}.sqlite3", d / f"{n}.sqlite3")
    set_tol(main, lot, "9.9")
    with sqlite3.connect(main / "SIKAHIKI.sqlite3") as c:
        olds = [r[0] for r in c.execute('SELECT DISTINCT "受注番号" FROM "仕掛" WHERE "ﾛｯﾄ番号" = ?', (lot,))]
        c.execute('UPDATE "仕掛" SET "受注番号" = ? WHERE "ﾛｯﾄ番号" = ?', (MAIN_ORDER, lot))
    with sqlite3.connect(main / "SIKAODR.sqlite3") as c:      # 第1の受注台帳も同じ番号に(引当と受注がつながるように)
        t = c.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchone()[0]
        c.execute(f'UPDATE "{t}" SET "受注番号" = ? WHERE "受注番号" = ?', (MAIN_ORDER, olds[0]))
    d = user_settings.get(paths.KEY_PATHS, {})
    d[paths.KEY_LOT] = {paths.FIRST: str(main) + "/", paths.SECOND: str(nxt) + "/"}
    user_settings.save(paths.KEY_PATHS, d)
    return main, nxt


def set_tol(folder: Path, lot: str, v: str) -> None:
    with sqlite3.connect(folder / "SIKALOT.sqlite3") as c:
        c.execute('UPDATE "仕掛" SET "板厚公差_製造_ﾌﾟﾗｽ" = ?, "板厚公差_製造_ﾏｲﾅｽ" = ? WHERE "ﾛｯﾄ番号" = ?', (v, v, lot))
    cache_registry.clear_all()


def last_order(store, lot: str) -> str:
    sh = store.sheet("Lot情報履歴")
    rows = [] if sh is None else [sh.row(r) for r in range(2, sh.last_row(3) + 1)]
    rows = [r for r in rows if str(r[2]) == lot]
    return str(rows[-1][1]).lstrip("'") if rows else ""


class _Cases:
    """各画面で同じ確かめ方。thick(mode) が (優位な側を表す値, 受注番号)。MAIN/NEXT が第1/第2の時の値。"""
    MAIN_T: object
    NEXT_T: object
    LOT: str

    def read(self, mode: str):  # -> (公差の値, texts)
        raise NotImplementedError

    def _go(self, mode: str):
        paths.set_mode(mode)
        cache_registry.clear_all()
        return self.read(mode)

    def check(self, mode: str, want_t, want_main_order: bool) -> None:
        t, texts = self._go(mode)
        self.assertEqual(t, want_t, (mode, texts))
        self.assertFalse([x for x in texts if "がありません" in x or "作り直し" in x], texts)
        o = last_order(self.store, self.LOT)
        self.assertTrue(o, "Lot情報履歴が書かれていない")
        self.assertEqual(o == MAIN_ORDER, want_main_order, (mode, o))

    def test_online_first_wins(self) -> None:
        self.check(ON, self.MAIN_T, True)

    def test_offline_second_wins(self) -> None:
        self.check(OFF, self.NEXT_T, False)

    def test_switch_back_and_forth(self) -> None:
        self.check(ON, self.MAIN_T, True)
        self.check(OFF, self.NEXT_T, False)
        self.check(ON, self.MAIN_T, True)
        self.check(OFF, self.NEXT_T, False)

    def test_online_blank_first_filled_from_second(self) -> None:
        set_tol(self.main, self.LOT, "")
        t, texts = self._go(ON)
        self.assertEqual(t, self.NEXT_T, texts)

    def test_offline_blank_second_filled_from_first(self) -> None:
        set_tol(self.next, self.LOT, "")
        t, texts = self._go(OFF)
        self.assertEqual(t, self.MAIN_T, texts)


class NormalModeTest(_Cases, flow.FlowBase):
    LOT, MAIN_T, NEXT_T = flow.LOT, "24.900", "15.350"

    def setUp(self) -> None:
        super().setUp()
        self.main, self.next = split(self.db_dir, self.tmp, self.LOT)

    def read(self, mode):
        self.op("start")
        self.op("worker", card=flow.CARD)
        d = self.op("lot", lot=self.LOT.lower())
        return d["view"]["tolerance"]["apk"], self.texts(d)


class CaskModeTest(_Cases, cask_t.CaskScreenTest):
    LOT, MAIN_T, NEXT_T = "RX021T0", 19.8, 0.9

    def setUp(self) -> None:
        super().setUp()
        self.main, self.next = split(self.db_dir, self.tmp, self.LOT)

    def read(self, mode):
        self.post("open")
        d = self.post("lot", lot=self.LOT.lower())
        t = next(x for x in d["view"]["header"]["tolerance"] if x["name"] == "厚")
        return round(float(t["hi"]) - float(t["lo"]), 3), self.texts(d)


for _n in [n for n in dir(cask_t.CaskScreenTest) if n.startswith("test_") and not hasattr(_Cases, n)]:
    setattr(CaskModeTest, _n, None)


class ZenModeTest(_Cases, zen_t.ZenBase):
    LOT, MAIN_T, NEXT_T = "RX021T0", 19.8, 0.9

    def setUp(self) -> None:
        super().setUp()
        self.main, self.next = split(self.tmp / "db", self.tmp, self.LOT)

    def read(self, mode):
        if not getattr(self, "_opened", False):
            d = self.open_ippan()
            self._opened = True
        else:                                    # 同じ画面のまま、ロットを入れ直す
            self.s.set_form("LotBox", "")
            d = self.s.set_form("LotBox", self.LOT.lower()).to_dict()
        texts = [m["text"] for m in d.get("messages", [])] + ([d["stop"]["text"]] if d.get("stop") else [])
        g = next(x for x in d["view"]["groups"] if x["label"] == "厚")
        lo, hi = g["tol"].split("〜")
        return round(float(hi) - float(lo), 3), texts
