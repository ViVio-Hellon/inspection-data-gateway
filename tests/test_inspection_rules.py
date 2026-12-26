"""2026-12-25 現場の決まり: 検査番号の頭と山数で決まる、検査回数・厚の測定か所・25枚の選択。"""
from __future__ import annotations

import unittest

from ufkensa.kensa import input_router, layout, print_samples as ps
from ufkensa.kensa.flow import Stop
from ufkensa.kensa.grid import OTHER_FORM, KensaState

POS = "SUCDEF"


def make(ken: str, yama: str = "", *, atu: float = 2.0, course: str = "HOT L-1 KEN") -> tuple[KensaState, ps.SampleHooks, list]:
    s = KensaState(line_name="Test", lot=ps.LOT, proofread_flag="ok", ken_no_caption=ken + "6X0001")
    s.work_caption["厚板"], s.work_caption["薄板"] = "H", ken
    ps._tol(s, atu, 1000.0, 2000.0)
    h, msgs = ps.SampleHooks(ken, atu, 3), []
    base = h.arrbox

    def arrbox(state, target, sql_filter="", use="Record"):
        if use == "Record" and target.startswith("SIKALOT"):
            return [[h.ken_no, ps.LOT, str(atu), course, ""]]
        return base(state, target, sql_filter, use)
    h.arrbox = arrbox
    layout.select_work(s, "厚板" if ken == "H" else "薄板", h, msgs)
    if yama:
        s.yama = yama
        layout.yama_change(s, h, msgs)
    return s, h, msgs


def counts(s: KensaState) -> dict[str, int]:
    n = lambda f: sum(1 for p in POS if f(p))                      # noqa: E731
    return {"厚": n(lambda p: s.ctl(p + "1").visible), "幅": n(lambda p: s.ctl(p + "5").visible),
            "丈": n(lambda p: s.ctl(p + "7").visible), "対角": n(lambda p: s.ctl(p + "9").visible),
            "平坦度": n(lambda p: s.v("FM" + p).visible)}


class InspectionRulesTest(unittest.TestCase):
    def test_thin_counts(self) -> None:
        for ken in "NKSFT":
            for yama, n in (("1", 3), ("2", 3), ("3", 5), ("4", 6)):
                with self.subTest(ken=ken, yama=yama):
                    s, _h, _m = make(ken, yama)
                    self.assertTrue(s.yama_visible)
                    self.assertEqual(set(counts(s).values()), {n}, counts(s))

    def test_h(self) -> None:
        s, _h, _m = make("H", atu=15.0)
        self.assertEqual(counts(s), {"厚": 5, "幅": 3, "丈": 3, "対角": 3, "平坦度": 5})
        self.assertEqual((s.yama_visible, s.at_butt_visible, s.inspe_butt_visible), (False, False, False))
        self.assertTrue(all(s.ctl(f"S{i}").visible for i in range(1, 5)))

    def test_thick_points_choice(self) -> None:
        """N・K・S・F は選べる(6mm 超でも)。T と 2HI 材は 4 か所固定。"""
        for ken in "NKSFT":
            for course in ("HOT L-1 KEN", "2HI L-1 KEN"):
                for atu in (2.0, 6.5):
                    for yama in "1234":
                        with self.subTest(ken=ken, course=course, atu=atu, yama=yama):
                            s, h, _m = make(ken, yama, atu=atu, course=course)
                            choice = ken != "T" and "2HI" not in course
                            self.assertEqual(s.at_butt_visible, choice)
                            self.assertTrue(s.ctl("S3").visible and s.ctl("S4").visible)      # 始めは 4 か所
                            if choice:
                                layout.at_butt_click(s, h)
                                self.assertFalse(s.ctl("S3").visible or s.ctl("S4").visible)
                                self.assertTrue(s.at_butt_visible)

    def test_25_choice(self) -> None:
        for ken in "NKSFT":
            for yama in "12":
                with self.subTest(ken=ken, yama=yama):
                    s, h, _m = make(ken, yama)
                    self.assertEqual(s.inspe_butt_visible, ken != "T")
                    if ken != "T":
                        layout.inspe_butt_click(s, h)
                        self.assertEqual(set(counts(s).values()), {2})

    def test_five_or_more_goes_to_all_points(self) -> None:
        for yama in ("5", "6", "7"):
            with self.subTest(yama=yama):
                s, h, m = make("N", yama)
                self.assertIn(OTHER_FORM, [x.text for x in m])
                s.auto, s.flag_label = "on", 1
                with self.assertRaises(Stop) as cm:
                    input_router.receive(s, "#L1000.0", h)
                self.assertIn("全ヵ所", cm.exception.text)

    def test_extras_only_where_measured(self) -> None:
        """2026-12-26: 直角度は対角の位置だけ、ラテラルボーは幅の位置だけ。スラブ・耳付はどちらも無し(見本の全組み合わせ)。"""
        seen = 0
        for p in ps.all_patterns():
            if p.free or not (p.lateral and p.right):
                continue
            with self.subTest(p.label()):
                s, _h = ps.build_state(p)
                width = {q for q in POS if s.ctl(q + "5").visible}
                self.assertEqual({q for q in POS if s.diag_kou[q].visible}, {q for q in POS if s.diag[q].visible})
                self.assertEqual({q for q in POS if s.lateral[q].visible}, width)
                seen += 1
        self.assertGreater(seen, 50)
        for work in ("スラブ", "耳付(極厚)"):
            s, _h = ps.build_state(ps.Pattern(work=work, lateral=True, right=True))
            self.assertFalse(any(c.visible for c in (*s.diag_kou.values(), *s.lateral.values())), work)
            self.assertFalse(s.ctl("L10").visible or s.ctl("L11").visible, work)
            self.assertFalse(s.cache.right_need)

    def test_25_toggle_brings_back(self) -> None:
        s, h = ps.build_state(ps.Pattern(work="N(薄板)", lateral=True, right=True))
        shown = lambda d: "".join(q for q in POS if d[q].visible)                      # noqa: E731
        self.assertEqual((shown(s.diag_kou), shown(s.lateral)), ("SCE", "SCE"))
        layout.inspe_butt_click(s, h)
        self.assertEqual((shown(s.diag_kou), shown(s.lateral)), ("SE", "SE"))
        layout.inspe_butt_click(s, h)
        self.assertEqual((shown(s.diag_kou), shown(s.lateral)), ("SCE", "SCE"))

    def test_samples_only_selectable(self) -> None:
        t = [p for p in ps.all_patterns() if p.work == "T(薄板)"]
        self.assertEqual({(p.at, p.inspe) for p in t}, {("4", "ge26")})
        self.assertIn("厚4ヵ所", ps.Pattern(work="T(薄板)", at="2").label())


if __name__ == "__main__":
    unittest.main()
