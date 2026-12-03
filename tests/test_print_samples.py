"""帳票の見本(保守 → 帳票の見本。2026-11-26): 全部の組み合わせで 測定画面 と 帳票 が作れること。"""
from __future__ import annotations

import unittest

from tests.test_screen_maint import MaintRouteTest
from ufkensa.kensa import print_samples as ps


class PrintSamplesTest(unittest.TestCase):
    def test_every_pattern_makes_screen_and_print(self) -> None:
        pats = ps.all_patterns()
        self.assertEqual(len(pats), ps.options()["total"])
        bad, layouts = [], set()
        for p in pats:
            s = ps.make(p)
            if s.problems or not s.html or s.filled == 0:
                bad.append((p.label(), s.problems))
            layouts.add((p.work, s.filled))
        self.assertEqual(bad, [])
        self.assertGreater(len(layouts), 20)                      # 組み合わせで欄の並びが変わる

    def test_options_change_screen(self) -> None:
        base = ps.make(ps.Pattern(work="N(薄板)", yama="1"))
        lat = ps.make(ps.Pattern(work="N(薄板)", yama="1", lateral=True))
        self.assertFalse(any(c.get("visible") for c in base.screen["grid"]["lateral"]))
        self.assertTrue(any(c.get("visible") for c in lat.screen["grid"]["lateral"]))
        free = ps.make(ps.Pattern(work="H(厚板)", free=True))
        self.assertEqual(free.screen["tolerance"]["flatnes_text"], "ﾌﾘｰｿﾘ要")
        self.assertIn("SAMPLE0", base.html)
        self.assertIn("500.0", ps.make(ps.Pattern(work="N(薄板)", yama="2")).html)   # 検入高さ 2 山ぶん

    def test_options_change_print(self) -> None:
        """2026-12-03(現場の声): ラテラルボー有・直角度有・フリー反り有 で帳票が変わること。"""
        import re
        cells = lambda h: re.findall(r">([^<>]+)</td>", h)            # noqa: E731
        base = cells(ps.make(ps.Pattern(work="H(厚板)")).html)
        lat = cells(ps.make(ps.Pattern(work="H(厚板)", lateral=True)).html)
        self.assertIn("ﾗﾃﾗﾙﾎﾞｰ", lat)
        self.assertNotIn("ﾗﾃﾗﾙﾎﾞｰ", base)
        self.assertIn("1.0/L", lat)
        right = cells(ps.make(ps.Pattern(work="H(厚板)", right=True)).html)
        self.assertIn("3.0", right)                                      # 直角度の公差
        free = ps.make(ps.Pattern(work="H(厚板)", free=True))
        self.assertIn("ﾌﾘｰｿﾘ", cells(free.html))
        self.assertTrue(any(z.get("visible") and z.get("value") for z in free.screen["strain"]["z"]))

    def test_right_need_follows_table(self) -> None:
        """2026-12-03(現場の決まり): 直角度は 品質基準「ラテフリ直角」で 要 なら、画面に直角度の欄・帳票に直角度の列と値。
        VBA は 住精・用途 R115 の決め打ちだった。要でなければ今までどおり出さない。"""
        import re
        cells = lambda h: re.findall(r">([^<>]+)</td>", h)            # noqa: E731
        for work in ("H(厚板)", "N(薄板)", "少枚数"):
            for lat in (False, True):
                with self.subTest(work=work, lateral=lat):
                    smp = ps.make(ps.Pattern(work=work, right=True, lateral=lat))
                    c = cells(smp.html)
                    self.assertGreater(sum(1 for k in smp.screen["grid"]["diag_kou"] if k.get("visible")), 0)
                    self.assertIn("直角度", c)
                    self.assertGreater(c.count("0.5"), 0)
                    self.assertEqual("ﾗﾃﾗﾙﾎﾞｰ" in c, lat)
            base = ps.make(ps.Pattern(work=work))
            self.assertNotIn("直角度", cells(base.html))
            self.assertFalse(any(k.get("visible") for k in base.screen["grid"]["diag_kou"]))

    def test_bad_work(self) -> None:
        with self.assertRaises(ValueError):
            ps.Pattern.from_dict({"work": "無い作業"})


class PrintSamplesRouteTest(MaintRouteTest):
    def test_routes(self) -> None:
        d = self.client.get("/api/maint/samples/options", headers=self.h).get_json()
        self.assertIn("N(薄板)", d["works"])
        r = self.post("/api/maint/samples/make", {"work": "スラブ", "right": True})
        self.assertEqual(r.status_code, 200)
        j = r.get_json()
        self.assertEqual(j["problems"], [])
        self.assertIn("<table>", j["html"])
        self.assertTrue(j["screen"]["grid"]["rows"])
        self.assertEqual(self.post("/api/maint/samples/make", {"work": "x"}).status_code, 400)
