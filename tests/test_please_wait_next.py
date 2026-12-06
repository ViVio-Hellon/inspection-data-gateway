"""台帳の更新が途中で止まった日(2026-12-06 現場で起きた最悪のケース)。

元の台帳(第1・MainPath)に PLEASE WAIT.txt が残り、中身は途中まで(そのロットの公差が空・引当が無い)。
PLEASE WAIT.txt は消せないので、控え(第2・NextPath)を作り直して正しいデータにし、「控えから読む」(DBflag)を
ON にしてロット登録する。VBA は HistorySave が MainPath の PLEASE WAIT.txt に引っかかり
「日稲:SIKAHIKINOW.accdbがありません_ReadCheck_HistorySave」で Lot情報履歴を書かずに抜ける。
Python 版では、控えの正しいデータでロット登録でき、Lot情報履歴も控えから書かれることを確かめる。
"""
from __future__ import annotations

import shutil
import sqlite3

from tests import test_business_flow as flow
from ufkensa import user_settings
from ufkensa.kensa import cache_registry, paths, store

LOT = flow.LOT


class PleaseWaitNextTest(flow.FlowBase):
    def setUp(self) -> None:
        super().setUp()
        main, nxt = self.tmp / "main", self.tmp / "next"
        main.mkdir()
        nxt.mkdir()
        for n in ("SIKALOT", "SIKAHIKI", "SIKAODR"):
            for d in (main, nxt):
                shutil.copy(self.db_dir / f"{n}.sqlite3", d / f"{n}.sqlite3")
        # 元の台帳は更新の途中で止まった姿: PLEASE WAIT.txt が残り、このロットの公差が古い(違う)値・引当が古い受注
        (main / "PLEASE WAIT.txt").write_text("", encoding="utf-8")
        with sqlite3.connect(main / "SIKALOT.sqlite3") as c:
            cols = [r[1] for r in c.execute('PRAGMA table_info("仕掛")') if "公差" in r[1]]
            c.execute('UPDATE "仕掛" SET ' + ", ".join(f'"{x}" = \'9.9\'' for x in cols) + ' WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        with sqlite3.connect(main / "SIKAHIKI.sqlite3") as c:
            c.execute('UPDATE "仕掛" SET "受注番号" = \'99999999\', "引当番号" = \'99999999\' WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        d = user_settings.get(paths.KEY_PATHS, {})
        d[paths.KEY_LOT] = {paths.FIRST: str(main) + "/", paths.SECOND: str(nxt) + "/"}
        user_settings.save(paths.KEY_PATHS, d)
        paths.set_mode(paths.ONLINE)
        cache_registry.clear_all()
        self.main, self.next = main, nxt

    def register(self, dbflag: str) -> dict:
        self.op("start")
        self.op("worker", card=flow.CARD)
        if dbflag:
            self.op("value", name="DBflag", value=dbflag)
        return self.op("lot", lot=LOT.lower())

    def history_lots(self) -> list[str]:
        sh = self.store.sheet("Lot情報履歴")
        return [] if sh is None else [" ".join(str(x) for x in sh.row(r)[:6]) for r in range(2, sh.last_row(3) + 1)]

    def test_dbflag_on_reads_next_and_writes_history(self) -> None:
        d = self.register("控え")
        texts = self.texts(d)
        v = d["view"]
        self.assertEqual(v["header"]["lot"], LOT, texts)
        self.assertEqual(v["tolerance"]["apk"], "15.350", texts)              # 控えの正しい公差
        self.assertFalse([t for t in texts if "がありません" in t], texts)       # VBA の HistorySave の知らせは出ない
        self.assertTrue(any("控え(第2)だけで登録しました" in t for t in texts), texts)
        self.assertTrue(any(LOT in h and "54033469" in h for h in self.history_lots()), self.history_lots())  # Lot情報履歴も控えから
        self.assertFalse(any("99999999" in h for h in self.history_lots()), self.history_lots())

    def test_quality_match_uses_next_customers(self) -> None:
        """品質基準の照合(納入先・取引先)も、控えから読むなら控えの引当で"""
        from ufkensa.kensa import quality
        with sqlite3.connect(self.main / "SIKAHIKI.sqlite3") as c:
            c.execute('UPDATE "仕掛" SET "受注_納入先名称" = \'古いお客様\' WHERE "ﾛｯﾄ番号" = ?', (LOT,))
        cache_registry.clear_all()
        names = [n for n, _t in quality.hiki_arr_create(LOT, dbflag="控え") or []]
        self.assertTrue(names)
        self.assertNotIn("古いお客様", names)

    def test_dbflag_off_warns_to_use_next(self) -> None:
        """控えから読むにしないまま登録したら、元の台帳が更新中だと知らせる(勝手には切り替えない。D26 改)"""
        d = self.register("")
        texts = self.texts(d)
        self.assertTrue(any("更新中" in t and "控え(第2)から読む" in t for t in texts), texts)

    def test_no_flag_no_message(self) -> None:
        """PLEASE WAIT.txt が無ければ、いつもどおり(知らせは出ない)"""
        (self.main / "PLEASE WAIT.txt").unlink()
        d = self.register("")
        self.assertFalse([t for t in self.texts(d) if "更新中" in t], self.texts(d))
