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


class OfflineHikiTest(flow.FlowBase):
    """2026-12-11 ご指示: オフラインは 第2に引当があればそれだけ(第1は見ない)。第2に無ければ第1。

    例: 第1 = 引当A オーダー1 / 第2 = 引当C オーダー1 → オフラインは C だけ。オンラインは A に C を足す(今までどおり)。
    """
    def setUp(self) -> None:
        super().setUp()
        self.lot = flow.LOT
        self.main, self.next = split(self.db_dir, self.tmp, self.lot)
        for f, no in ((self.main, "AAAAAA"), (self.next, "CCCCCC")):
            with sqlite3.connect(f / "SIKAHIKI.sqlite3") as c:
                c.execute('UPDATE "仕掛" SET "引当番号" = ? WHERE "ﾛｯﾄ番号" = ?', (no, self.lot))

    def hiki(self, mode: str) -> tuple[list[str], list[str]]:
        paths.set_mode(mode)
        cache_registry.clear_all()
        self.op("start")
        self.op("worker", card=flow.CARD)
        d = self.op("lot", lot=self.lot.lower())
        sh = self.store.sheet("Lot情報履歴")
        got = [str(sh.row(r)[21]) for r in range(2, sh.last_row(3) + 1) if str(sh.row(r)[2]) == self.lot]
        return got, self.texts(d)

    def test_offline_second_only(self) -> None:
        got, texts = self.hiki(OFF)
        self.assertEqual(got, ["CCCCCC"], texts)
        self.assertFalse([t for t in texts if "足しました" in t], texts)

    def test_offline_falls_back_to_first_when_second_has_none(self) -> None:
        # 確認(2026-12-13 案3)には はい(op の既定)
        for n in ("SIKAHIKI", "SIKALOT"):
            with sqlite3.connect(self.next / f"{n}.sqlite3") as c:
                c.execute('DELETE FROM "仕掛" WHERE "ﾛｯﾄ番号" = ?', (self.lot,))
        got, texts = self.hiki(OFF)
        self.assertEqual(got, ["AAAAAA"], texts)

    def test_online_still_adds_from_second(self) -> None:
        got, texts = self.hiki(ON)
        self.assertEqual(got, ["AAAAAA", "CCCCCC"], texts)


def drop_lot(folder: Path, lot: str) -> None:
    for n in ("SIKAHIKI", "SIKALOT"):
        with sqlite3.connect(folder / f"{n}.sqlite3") as c:
            c.execute('DELETE FROM "仕掛" WHERE "ﾛｯﾄ番号" = ?', (lot,))
    cache_registry.clear_all()


class NormalSideTest(flow.FlowBase):
    """2026-12-13 ご指示 案1〜3(通常検査)。"""
    def setUp(self) -> None:
        super().setUp()
        self.lot = flow.LOT
        self.main, self.next = split(self.db_dir, self.tmp, self.lot)

    def register(self, mode: str) -> dict:
        paths.set_mode(mode)
        cache_registry.clear_all()
        self.op("start")
        self.op("worker", card=flow.CARD)
        return self.op("lot", lot=self.lot.lower())

    def test_missing_in_own_side_asks_and_yes_reads_other(self) -> None:
        drop_lot(self.next, self.lot)
        d = self.register(OFF)                                         # はい(既定)
        texts = self.texts(d)
        self.assertEqual(d["view"]["header"]["lot"], self.lot, texts)
        self.assertEqual(d["view"]["tolerance"]["apk"], "24.900", texts)          # 第1で読んだ
        self.assertTrue(any("このロットが無いので、第1パスで読みました" in t for t in texts), texts)

    def test_missing_in_own_side_no_cancels(self) -> None:
        drop_lot(self.next, self.lot)
        self.answers["lot_other_side"] = False
        d = self.register(OFF)
        texts = self.texts(d)
        self.assertNotEqual(d["view"]["header"]["lot"], self.lot, texts)
        self.assertTrue(any("ロット登録をやめました" in t for t in texts), texts)

    def test_question_text(self) -> None:
        drop_lot(self.next, self.lot)
        paths.set_mode(OFF)
        cache_registry.clear_all()
        self.op("start")
        self.op("worker", card=flow.CARD)
        qs = []
        r = self.c.post("/api/kensa/lot", json={"lot": self.lot, "answers": {"lot_register": True, "lot_split": False}},
                        headers=self.h).get_json()
        while r.get("question"):
            qs.append(r["question"])
            if r["question"]["key"] == "lot_other_side":
                break
            ans = {q["key"]: True for q in qs}
            r = self.c.post("/api/kensa/lot", json={"lot": self.lot, "answers": ans}, headers=self.h).get_json()
        q = next(x for x in qs if x["key"] == "lot_other_side")
        self.assertIn("第2パスのロット台帳(SIKALOT)・引当台帳(SIKAHIKI)にロット", q["text"])
        self.assertIn("第1パスで読みますか", q["text"])

    def test_unreadable_file_retries_then_moves_with_notice(self) -> None:
        from ufkensa.kensa import lot_copy
        (self.next / "SIKALOT.sqlite3").unlink()
        calls = []
        orig = lot_copy._local_copy_once
        mock = __import__("unittest").mock
        with mock.patch.object(lot_copy, "_local_copy_once", side_effect=lambda p: calls.append(p) or orig(p)), \
                mock.patch.object(lot_copy, "FAIL_HOLD_SEC", 5.0):
            d = self.register(OFF)
        texts = self.texts(d)
        self.assertEqual(d["view"]["header"]["lot"], self.lot, texts)
        self.assertTrue(any("第2パスのロット台帳(SIKALOT)が読めないので、第1パスで読みました" in t
                            and "3 回読み直しても同じ" in t for t in texts), texts)
        gone = [p for p in calls if "next" in p and "SIKALOT" in p]
        self.assertEqual(len(gone), 1 + lot_copy.RETRIES, gone)                    # 読み直しは 1 回の操作で 3 回だけ

    def test_no_question_when_own_side_has_lot(self) -> None:
        d = self.register(OFF)
        self.assertFalse([t for t in self.texts(d) if "読みました" in t or "やめました" in t], self.texts(d))


class CaskSideTest(cask_t.CaskScreenTest):
    LOT = "RX021T0"

    def setUp(self) -> None:
        super().setUp()
        self.main, self.next = split(self.db_dir, self.tmp, self.LOT)
        paths.set_mode(OFF)
        drop_lot(self.next, self.LOT)

    def test_asks_then_yes_and_no(self) -> None:
        self.post("open")
        d = self.post("lot", lot=self.LOT.lower())
        self.assertEqual(d["question"]["key"], "lot_other_side")
        d = self.post("lot", lot=self.LOT.lower(), answers={"lot_other_side": False})
        self.assertTrue(any("やめました" in t for t in self.texts(d)), self.texts(d))
        self.assertNotEqual(d["view"]["form"]["lot_box"], self.LOT)
        d = self.post("lot", lot=self.LOT.lower(), answers={"lot_other_side": True})
        self.assertEqual(d["view"]["form"]["lot_box"], self.LOT, self.texts(d))
        self.assertTrue(any("第1パスで読みました" in t for t in self.texts(d)), self.texts(d))


for _n in [n for n in dir(cask_t.CaskScreenTest) if n.startswith("test_")]:
    setattr(CaskSideTest, _n, None)


class ZenSideTest(zen_t.ZenBase):
    LOT = "RX021T0"

    def setUp(self) -> None:
        super().setUp()
        self.main, self.next = split(self.tmp / "db", self.tmp, self.LOT)
        paths.set_mode(OFF)
        drop_lot(self.next, self.LOT)

    def test_asks_then_yes_and_no(self) -> None:
        self.s.start()
        self.s.start("一般")
        d = self.s.set_form("LotBox", self.LOT.lower()).to_dict()
        self.assertEqual(d["question"]["key"], "lot_other_side")
        d = self.s.set_form("LotBox", self.LOT.lower(), {"lot_other_side": False}).to_dict()
        self.assertTrue(any("やめました" in m["text"] for m in d["messages"]), d["messages"])
        self.assertNotEqual(d["view"]["form"]["lot"], self.LOT)
        d = self.s.set_form("LotBox", self.LOT.lower(), {"lot_other_side": True}).to_dict()
        self.assertEqual(d["view"]["form"]["lot"], self.LOT)
        self.assertTrue(any("第1パスで読みました" in m["text"] for m in d["messages"]), d["messages"])
