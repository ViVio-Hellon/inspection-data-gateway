"""1 連の作業の流れ(2026-11-29 現場の声「1 連の作業の流れでテストをしてください」)。

test_business_flow は厚板 1 本だけだったので、作業の種類ごとに 画面と同じ HTTP(/api/kensa/*)で端から端まで通す:
検査員カード → ロット登録 → 作業選択(→ 山数・厚2/4ヵ所・検入)→ 「次に測る」に従って全部測る →
歪・外観・検入高さ → Min/Max → 印刷前チェック → 印刷・保存(保存用の行・帳票)→ 新規検査。
ロットは試験用の台帳(tests/fixtures/kensa)から、作業に合う厚のものを選ぶ。
"""
from __future__ import annotations

from typing import Any

from tests.test_business_flow import FlowBase
from ufkensa.kensa import instruments, store, terminal, view, vbx


class PatternFlowBase(FlowBase):
    def flow(self, lot: str, work: str, *, yama: str = "", at2: bool = False, le25: bool = False,
             line: str = "HVC", height: str = "") -> dict[str, Any]:
        # ロットの寸法が設備仕様に入るラインで(HVC 8〜200mm・LVC 1.5〜20mm・Test 0.1〜600mm。伝送用ファイル 設備仕様)
        terminal.set_facility(line)
        self.addCleanup(terminal.set_facility, "HVC")
        self.op("start")
        self.op("worker", card="9000000000001")
        d = self.op("lot", lot=lot)
        self.assertEqual(d["view"]["header"]["lot"], lot, self.texts(d))
        works = {w["key"]: w for w in d["view"]["header"]["works"]}
        self.assertTrue(works[work]["visible"], f"{lot}: 作業ボタン {work} が出ていない")
        d = self.op("work", work=work)
        self.assertEqual(d["view"]["header"]["work"], work, self.texts(d))
        if yama:
            d = self.op("yama", yama=yama)
            self.assertEqual(d["view"]["header"]["yama"], yama, self.texts(d))
        if at2:
            self.assertEqual(d["view"]["header"]["at_butt"], {"caption": "厚2ヵ所", "visible": True})
            d = self.op("at")
        if le25:
            self.assertTrue(d["view"]["header"]["inspe_butt"]["visible"])
            d = self.op("inspe")
        if height:                                               # 少枚数: 検入高さから枚数が決まり、欄が出る
            d = self.op("value", name="KenHBox1", value=height)
            self.assertIsNone(d.get("stop"), self.texts(d))
        n = self.measure_generic()
        self.assertGreater(n, 3, "測る欄が少なすぎる")
        self.strain_generic(yama)
        d = self.op("minmax")
        mm = d["view"]["minmax"]
        self.assertNotEqual(mm["amin"], "", self.texts(d))
        d = self.op("print-check")
        bad = [c for c in d["view"]["checks"] if c["ok"] is False]
        self.assertTrue(d["view"]["print_ready"], (bad, self.texts(d)))
        d = self.op("print-commit")
        rep = d["view"]["report"]
        self.assertEqual(rep["saved"]["mode"], "ADDNEW", self.texts(d))
        sheet = store.MIMI if work == "極厚" else store.HOZON       # 耳付は 耳用 に保存
        row = self.store.sheet(sheet).row(2)
        self.assertEqual(row[1], lot, sheet)
        out = {"measured": n, "report": rep, "minmax": mm}
        d = self.op("new")
        self.assertEqual(d["view"]["header"]["lot"], "")
        return out

    def strain_generic(self, yama: str) -> None:
        """歪(A 面・B 面とも。見えている欄だけ)・外観・検入高さを入れる。"""
        st = self.s.state
        for _face in range(2):
            v = view.build(st)
            for z, g in zip(v["strain"]["z"], v["strain"]["g"]):
                p = z["pos"]
                vals = []
                if z.get("visible"):
                    vals += [(f"CB{p}1", "幅"), (f"CB{p}2", "上"), (f"Z{p}", "0.3")]
                if g.get("visible"):
                    vals += [(f"CB{p}3", "幅"), (f"CB{p}4", "上"), (f"G{p}", "0.2")]
                for n, val in vals:
                    d = self.op("value", name=n, value=val)
                    self.assertIsNone(d.get("stop"), (n, self.texts(d)))
            self.op("value", name="AorB", value="")              # 面を替える(薄板は A・B 両方)
        from ufkensa.kensa.layout import lateral_name
        for c in view.build(st)["grid"]["lateral"]:              # ラテラルボー(見えている位置だけ)
            if c.get("visible") and c.get("enabled", True) and not c.get("value"):
                d = self.op("value", name=lateral_name(c["pos"]), value="1.0")
                self.assertIsNone(d.get("stop"), ("lateral", self.texts(d)))
        for p in "SUCDEF":
            for n in (f"{p}_UpVisual", f"{p}_UnderVisual"):
                if st.has_ctl(n) and st.ctl(n).visible:
                    self.op("value", name=n, value="欠陥ﾅｼ")
        for i in range(1, (int(yama) if yama.isdigit() else 1) + 1):
            self.op("value", name=f"KenHBox{i}", value="200")
        # Min/Max の範囲: 最初の位置 〜 見えている最後の位置(少枚数は位置が少ない)
        shown = [i for i, p in enumerate(view.build(st)["grid"]["positions"][:5], start=1) if p["visible"]]
        for n in (f"OPS{shown[0]}", f"OPE{shown[-1]}"):
            self.op("value", name=n, value="True")

    def measure_generic(self) -> int:
        """「次に測る」欄の行(厚・幅・丈・対角)に合う値を、公差の中で送る。全部「検査済」になるまで。"""
        st = self.s.state
        sent = 0
        for _ in range(400):
            tag = st.inp_tag
            if tag == "":
                d = self.op("click", name="")                    # 画面の余白(次の欄を探す)
                if st.inp_tag == "":
                    break
                tag = st.inp_tag
            label = self.row_label(tag)
            if "厚" in label or label == "":
                # 現場と同じく、厚とラインで決まったマイクロで測る(違うと「測定するﾏｲｸﾛを正しく選定して下さい」)
                dev = instruments.db_return_micro(st.lname, vbx.single(vbx.val(st.atu)), st.youto) or "10001"
                text = "DT" + dev + "+" + vbx.fmt(vbx.val(st.atu) + 0.01, "0000000.000") + "M"
            else:
                base = vbx.val(st.hab) if ("幅" in label or "巾" in label) else vbx.val(st.tak)
                if "対角" in label:
                    base = (vbx.val(st.hab) ** 2 + vbx.val(st.tak) ** 2) ** 0.5
                text = "#L" + vbx.fmt(base + 0.2, "0.0")
            d = self.op("receive", text=text)
            sent += 1
            self.assertIsNone(d.get("stop"), (tag, label, text, self.texts(d)))
            if st.inp_tag == tag and not any("検査済" in t for t in self.texts(d)):
                break                                            # 進まない(手入力の欄など)
        return sent

    def row_label(self, tag: str) -> str:
        if len(tag) < 2 or not tag[1:].isdigit():
            return ""
        r = int(tag[1:])
        rows = view.build(self.s.state)["grid"]["rows"]
        return rows[r - 1]["label"] if 1 <= r <= len(rows) else ""


class WorkFlowTest(PatternFlowBase):
    def test_thick_h(self) -> None:
        self.flow("H7345B0", "厚板")                               # 15mm H

    def test_small_count(self) -> None:
        self.flow("H7485T0", "少枚数", height="30")                # 10mm H・3 枚(検入高さ 30mm)

    def test_slab(self) -> None:
        self.flow("H9023H0", "スラブ", line="Test")                # 240mm(HVC は 200mm まで)

    def test_mimi(self) -> None:
        self.flow("H6525C1", "極厚")                               # 140mm(耳付)


class ThinFlowTest(PatternFlowBase):
    """薄板(N 検番 2mm)。山数 × 厚2/4ヵ所 × 検入。"""

    def test_thin_1yama(self) -> None:
        self.flow("L6530C0", "薄板", yama="1", line="LVC")

    def test_thin_2yama_at2_le25(self) -> None:
        self.flow("L6530C0", "薄板", yama="2", at2=True, le25=True, line="LVC")

    def test_thin_3yama(self) -> None:
        self.flow("L6530C0", "薄板", yama="3", line="LVC")

    def test_thin_4yama(self) -> None:
        self.flow("L6530C0", "薄板", yama="4", line="LVC")


class EquipmentRefusedTest(PatternFlowBase):
    def test_refused_lot_then_measure_does_not_crash(self) -> None:
        """2026-11-29(通しの試験で見つけた): 「設備仕様から外れています」でロットが入らなかったのに、作業ボタンを押して
        測ると TypeMismatch(CDbl(''))で止まっていた。測定値は入れず、理由を言葉で出す。"""
        self.op("start")
        self.op("worker", card="9000000000001")
        d = self.op("lot", lot="L6530C0")                       # 2mm は HVC(8〜200mm)の外
        self.assertTrue(any("設備仕様から外れています" in t for t in self.texts(d)))
        self.op("work", work="厚板")
        d = self.op("receive", text="DT10001+0000002.010M")
        texts = " ".join(self.texts(d))
        self.assertNotIn("TypeMismatch", texts)
        self.assertNotIn("処理の途中でエラー", texts)
        self.assertIn("ロット", texts)
        self.assertFalse(any(c.value for c in self.s.state.cells.values()))
