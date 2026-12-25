"""2026-12-25(現場の声): 少枚数は、枚数で決まる位置だけに欄を出し、帳票もその行だけに入る。

    枚数  厚・歪        幅・丈・対角・ラテラルボー
    5     1,2,3,4,5     1,3,5
    4     1,2,3,4       1,3,4
    3     1,2,3         1,2,3
    2     1,2           1,2
    1     1             1
"""
from __future__ import annotations

from unittest import mock

from tests.test_feature_kensa_count import CARD, LOT, CountBase
from ufkensa.kensa import layout, print_samples as ps, report_html, view
from ufkensa.kensa.model import kou_name, lateral_name

POS = "SUCDE"
WANT = {5: ("SUCDE", "SCE"), 4: ("SUCD", "SCD"), 3: ("SUC", "SUC"), 2: ("SU", "SU"), 1: ("S", "S")}


def rows_of(cols: str) -> list[int]:
    return [POS.index(p) + 1 for p in cols]


class SmallSampleTest(CountBase):
    def report(self, p: ps.Pattern):
        got = {}
        real = report_html.render

        def keep(report, **kw):
            got["r"] = report
            return real(report, **kw)
        with mock.patch.object(report_html, "render", keep):
            s = ps.make(p)
        self.assertEqual(s.problems, [])
        return s, got["r"]

    def test_print_rows(self) -> None:
        for n, (thick, size) in WANT.items():
            for right in (False, True):
                with self.subTest(sheets=n, right=right):
                    s, r = self.report(ps.Pattern(work="少枚数", sheets=n, lateral=True, right=right))
                    filled = lambda c, top: [i + 1 for i in range(5) if r.text(f"{c}{top + i}").strip()]  # noqa: E731
                    for c in "EFGHIJ":                                    # 定盤歪・ゲージ歪・厚1〜4
                        self.assertEqual(filled(c, 12), rows_of(thick), c)
                    for c in "CDEFGHI":                                   # 幅・丈・対角・差
                        self.assertEqual(filled(c, 19), rows_of(size), c)
                    self.assertEqual(filled("J", 19), rows_of(size))      # ラテラルボー(直角度があれば直角度)
                    if right:
                        self.assertEqual(filled("K", 19), rows_of(size))
                    self.assertEqual(r.text("I19"), "0.0")                # 差は対角の差(対角の値ではない)
                    shown = "".join(q["key"] for q in s.screen["grid"]["positions"] if q["visible"])
                    self.assertEqual(shown, thick)

    def test_thick_plate_is_always_four(self) -> None:
        self.assertEqual({p.at for p in ps.all_patterns() if p.work == "H(厚板)"}, {"4"})
        s = ps.make(ps.Pattern(work="H(厚板)", at="2"))
        self.assertEqual([r["visible"] for r in s.screen["grid"]["rows"][:4]], [True] * 4)
        self.assertIn("厚4ヵ所", ps.Pattern(work="H(厚板)", at="2").label())


class SmallScreenTest(CountBase):
    def setUp(self) -> None:
        super().setUp()
        self.ok(self.s.start())
        self.ok(self.s.register_worker(CARD, {"worker_register": True}))
        self.ok(self.s.register_lot(LOT, {"lot_register": True}))
        self.ok(self.s.select_work("少枚数"))
        self.ok(self.s.yama_lb("枚数"))

    def count(self, n: int) -> None:
        self.ok(self.s.set_value("KenHBox7", str(n)))
        self.ok(self.s.set_value("KenCount", str(n)))

    def shown(self, name) -> str:
        return "".join(p for p in POS if self.s.state.ctl(name(p)).visible)

    def test_lateral_after_count(self) -> None:
        """位置を決めたあとに LSelectLateral が走っても(履歴の読み戻しなど)1,3,5 に戻らない。"""
        st = self.s.state
        for n, (thick, size) in WANT.items():
            with self.subTest(sheets=n):
                self.count(n)
                layout.lselect_lateral(st, "H")
                layout.right_need_display(st, "H")
                self.assertEqual(self.shown(lateral_name), size)
                self.assertEqual(self.shown(kou_name), size)
                self.assertEqual("".join(p["key"] for p in view.build(st)["grid"]["positions"] if p["visible"]), thick)
        layout.lselect_lateral(st, "新規")
        self.assertEqual(self.shown(lateral_name), "")

    def test_reload_keeps_positions(self) -> None:
        self.count(2)
        self.ok(self.s.reload_lot())                                   # 作業選択は未選択に戻る(選び直す)
        self.ok(self.s.select_work("少枚数"))
        g = view.build(self.s.state)["grid"]
        self.assertEqual("".join(p["key"] for p in g["positions"] if p["visible"]), "SU")
        self.assertTrue(set(self.shown(lateral_name)) <= set("SU"))

    def test_back_to_thick_plate_shows_all(self) -> None:
        self.count(1)
        self.ok(self.s.select_work("厚板"))
        g = view.build(self.s.state)["grid"]
        self.assertEqual("".join(p["key"] for p in g["positions"] if p["visible"]), "SUCDE")

    def test_history(self) -> None:
        """履歴から戻したとき: 厚を測った枚数の位置だけ出す。"""
        st, h = self.s.state, self.s.hooks
        for n, (thick, size) in WANT.items():
            with self.subTest(sheets=n):
                for p in POS:
                    st.ctl(p + "1").value = "15.000" if p in thick else ""
                for call in (("LSelect", "少枚数"), ("SmallNumberCount履歴",), ("LSelectLateral", "強制")):
                    h.restore_call(st, call)
                st.ken_h[7].value = ""
                self.assertEqual(self.shown(lateral_name), size)
