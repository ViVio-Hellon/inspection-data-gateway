"""2026-12-03(現場の声。VBA の不具合): 少枚数のラテラルボーの欄は枚数に合わせる(最大 3)。
VBA は検査回数で欄を出し、枚数 1 なのに 3 か所のラテラルボーを求めていた。"""
from __future__ import annotations

import unittest

from ufkensa.kensa import checks, wiring
from ufkensa.kensa.grid import KensaState
from ufkensa.kensa.model import POSITIONS, lateral_name


def lateral_count(sheets: str, tb: int) -> int:
    st = KensaState(line_name="Test", lot="LOT0001", atu="10", hab="1000", tak="2000")
    st.ken_h[7].value = sheets
    ch = checks.small_number_count(tb, wiring.to_uf1(st), [], lambda *a: "", need_lateral=True)
    return sum(1 for p in POSITIONS[:5] if ch.visible.get(lateral_name(p), False))


class SmallLateralTest(unittest.TestCase):
    def test_follows_sheets_up_to_three(self) -> None:
        for tb in (1, 2, 3, 4, 5):                       # 検査回数
            for sheets, want in (("1", 1), ("2", 2), ("3", 3), ("4", 3), ("5", 3)):
                with self.subTest(tb=tb, sheets=sheets):
                    self.assertEqual(lateral_count(sheets, tb), min(want, tb, 3))

    def test_no_sheets_keeps_previous(self) -> None:
        self.assertEqual(lateral_count("", 3), 3)       # 枚数が空なら今までどおり(検査回数で)


class SmallRightTest(unittest.TestCase):
    def test_right_need_opens_kou(self) -> None:
        """2026-12-03: 少枚数の直角度の欄も ラテフリ直角 の 要(need_right)で開く(VBA は 用途 R115 だけ)。"""
        st = KensaState(line_name="Test", lot="LOT0001", atu="10", hab="1000", tak="2000", youto="H207")
        off = checks.small_number_count(3, wiring.to_uf1(st), [], lambda *a: "", need_lateral=False)
        on = checks.small_number_count(3, wiring.to_uf1(st), [], lambda *a: "", need_lateral=False, need_right=True)
        self.assertFalse(off.visible.get("L10", False))
        self.assertTrue(on.visible.get("L10", False))
