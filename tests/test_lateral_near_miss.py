"""2026-12-03(現場の決まり): 表「ラテフリ直角」に当たらないときの「ﾗﾃﾗﾙﾎﾞｰ検査不要_<理由>」を、
コードのお客様の名前の決め打ちではなく、表の行(お客様は当たったが、ほかの条件で外れた ラテラルボー=要 の行)から出す。"""
from __future__ import annotations

import sqlite3
import unittest

from tests import kensa_fixture
from ufkensa.kensa import quality as q


def table():
    c = sqlite3.connect(kensa_fixture.build() / "品質基準.sqlite3")
    cols = [r[1] for r in c.execute('PRAGMA table_info("ラテフリ直角")')]
    ta = [list(r) for r in c.execute('SELECT * FROM "ラテフリ直角"')]
    return ta, {n: i for i, n in enumerate(cols, start=1)}


NISSHA, NAMEKAWA = "ﾆﾎﾝｼﾔﾘﾖｳｾｲｿﾞｳ(ｶ", "ﾅﾒｶﾜｱﾙﾐ(ｶ"


class NearMissTest(unittest.TestCase):
    def setUp(self) -> None:
        self.ta, self.C = table()

    def reason(self, nou, tori, zai, atu, haba, take, youto="H207", tyou="H34") -> str:
        args = (nou, tori, youto, zai, tyou, atu, haba, take)
        matched, _ = q._ratefuri_old(self.ta, self.C, args)
        return "(当たった)" if matched else q.lateral_near_miss(self.ta, self.C, args)

    def test_nissha(self) -> None:
        self.assertEqual(self.reason(NISSHA, "", "5005", 3.0, 500.0, 2000.0), "(当たった)")
        self.assertEqual(self.reason(NISSHA, "", "7075", 3.0, 500.0, 2000.0), "ﾗﾃﾗﾙﾎﾞｰ検査不要_製造材質")
        self.assertEqual(self.reason(NISSHA, "", "5005", 3.0, 300.0, 2000.0), "ﾗﾃﾗﾙﾎﾞｰ検査不要_ｻｲｽﾞ幅")
        self.assertEqual(self.reason(NISSHA, "", "5005", 300.0, 500.0, 2000.0), "ﾗﾃﾗﾙﾎﾞｰ検査不要_ｻｲｽﾞ厚")
        self.assertEqual(self.reason(NISSHA, "", "5005", 3.0, 500.0, 6000.0), "ﾗﾃﾗﾙﾎﾞｰ検査不要_ｻｲｽﾞ丈")

    def test_namekawa_excluded_customers(self) -> None:
        for nou in ("K.T.N. CO. LTD", "ﾆﾎﾝﾊﾂｼﾞﾖｳ(ｶ"):
            self.assertEqual(self.reason(nou, NAMEKAWA, "5052", 3.0, 500.0, 2000.0), "ﾗﾃﾗﾙﾎﾞｰ検査不要_納入先")

    def test_unrelated_customer_has_no_reason(self) -> None:
        self.assertEqual(self.reason("ﾅﾝﾃﾞﾓﾅｲ(ｶ", "", "5052", 3.0, 500.0, 2000.0), "")

    def test_no_customer_names_in_code(self) -> None:
        """お客様の名前でラテラルボーの要否・理由を決めない(表だけで決める)。"""
        import inspect
        src = inspect.getsource(q.db_return_item)
        for name in ("ﾆﾎﾝｼﾔﾘﾖｳ", "ﾅﾒｶﾜｱﾙﾐ", "K.T.N", "ﾆﾎﾝﾊﾂｼﾞﾖｳ"):
            self.assertNotIn(name, src)
