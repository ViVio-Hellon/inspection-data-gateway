"""保守の全タブの通し(2026-12-04 現場の声「保守にあるすべてのテストをしてください。保守を信じて作業することになります」)。

保守の画面が送るのと同じ要求で、タブごとに 読む → 変える → 保存 → 読み直して同じ → 悪い値・鍵が閉じているときは断る
を確かめる。DB は試験用の写し(tests/fixtures/kensa)。本物の場所には書かない。
"""
from __future__ import annotations

from unittest import mock

from tests import test_screen_maint as _tsm
from ufkensa import auth


class _Base(_tsm.MaintRouteTest):
    """MaintRouteTest の準備(管理者・鍵を開けた状態・試験用の DB)だけを使う。元の試験はそちらで動くので、ここでは動かさない。"""
    def get(self, url: str):
        r = self.client.get(url, headers=self.h)
        self.assertLess(r.status_code, 500, r.get_data(as_text=True)[:300])
        return r

    def ok(self, url: str, body: dict) -> dict:
        r = self.post(url, body)
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True)[:400])
        return r.get_json()

    def refused_when_locked(self, url: str, body: dict) -> None:
        """鍵が閉じていると書き換えは断る(画面は鍵の窓を出す)。"""
        auth.lock_master()
        try:
            with mock.patch.object(auth, "can_edit", return_value=False):
                r = self.post(url, body)
            self.assertIn(r.status_code, (401, 403, 423), (url, r.get_data(as_text=True)[:200]))
        finally:
            from ufkensa import admin_password
            auth.unlock_master(admin_password.DEFAULT_PASSWORD)


for _n in [n for n in dir(_tsm.MaintRouteTest) if n.startswith("test_")]:
    setattr(_Base, _n, None)


# ------------------------------------------------------------------
class DistTest(_Base):
    """歪公差チェック: ロットごと・全ロット・別の品質基準と比べる。"""

    def test_one_lot_and_not_found(self) -> None:
        d = self.ok("/api/maint/dist", {"lot": "H9022K1"})
        self.assertEqual(d["row"]["current"]["status"], "ok")
        self.assertEqual(d["row"]["current"]["values"]["HaHiz"], "2.5")
        d = self.ok("/api/maint/dist", {"lot": "ZZZZZZZ"})
        self.assertEqual(d["row"]["current"]["status"], "not_found")
        self.assertIn("ロットがありません", d["row"]["current"]["note"])
        self.assertEqual(self.ok("/api/maint/dist", {"lot": "AB"})["row"]["current"]["status"], "not_found")
        self.assertEqual(self.post("/api/maint/dist", {"lot": ""}).status_code, 400)          # 空は断る
        d = self.ok("/api/maint/dist", {"lot": "h9022k1"})                                    # 小文字でも引ける
        self.assertEqual(d["row"]["current"]["status"], "ok")

    def test_all_lots(self) -> None:
        d = self.ok("/api/maint/dist_all", {"prefix": "", "plate_only": False, "include_kari": True})
        self.assertEqual(d["count"], len(d["rows"]))
        self.assertEqual(d["by_status"]["error"], 0)
        self.assertGreater(d["by_status"]["ok"], 0)
        h = self.ok("/api/maint/dist_all", {"prefix": "H", "plate_only": False, "include_kari": False})
        self.assertTrue(all(r["lot"].startswith("H") for r in h["rows"]))
        self.assertLess(h["count"], d["count"])


class KariTest(_Base):
    """仮ロット: 本物のロットから写す → 保存 → 一覧に出る → 歪公差を引く → 消す。"""

    def test_copy_save_use_delete(self) -> None:
        src = self.get("/api/maint/kari/from_real?lot=H9022K1").get_json()
        self.assertEqual((src["source"], src["ken_head"]), ("H9022K1", "H"))
        body = {"lot": "KTEST01", "source": "H9022K1", "ken_head": "H", "values": src["values"],
                "hiki_extra": src["hiki_extra"], "original": ""}
        d = self.ok("/api/maint/kari", body)
        self.assertIn("KTEST01", [r["lot"] for r in d["rows"]])
        again = self.get("/api/maint/kari").get_json()
        self.assertIn("KTEST01", [r["lot"] for r in again["rows"]])
        dist = self.ok("/api/maint/kari/dist", {**body, "alt": ""})
        real = self.ok("/api/maint/dist", {"lot": "H9022K1"})
        self.assertEqual(dist["row"]["current"]["values"], real["row"]["current"]["values"])   # 同じ値なら同じ歪公差
        d = self.ok("/api/maint/kari/delete", {"lot": "KTEST01"})
        self.assertNotIn("KTEST01", [r["lot"] for r in d["rows"]])

    def test_locked_and_bad(self) -> None:
        self.refused_when_locked("/api/maint/kari", {"lot": "KTEST02", "values": {}, "source": "", "ken_head": "H"})
        self.assertEqual(self.post("/api/maint/kari", {"lot": "", "values": {}, "source": "", "ken_head": "H"}).status_code, 400)


class MasterTest(_Base):
    """マスタ管理: どの台帳も表が読める。1 行を足す → 直す → 古い姿で直すと断る → 消す → 変更履歴に残る。"""

    def test_every_source_lists_tables(self) -> None:
        srcs = self.get("/api/maint/master/sources").get_json()["sources"]
        self.assertTrue(srcs)
        for s in srcs:
            if not s["exists"]:
                continue
            t = self.get(f"/api/maint/master/tables?source={s['key']}").get_json()
            self.assertTrue(t["tables"], s["key"])
            for tb in t["tables"][:3]:
                rows = self.get(f"/api/maint/master/rows?source={s['key']}&table={tb['name']}").get_json()
                self.assertIn("columns", rows, (s["key"], tb["name"]))

    def test_add_edit_conflict_delete_history(self) -> None:
        src, table = "quality", "Q_S_QA_DIM_179_日車"
        base = self.get(f"/api/maint/master/rows?source={src}&table={table}").get_json()
        n0 = len(base["rows"])
        cols = [c["name"] for c in base["columns"] if not c["auto"]]
        added = self.ok("/api/maint/master/row", {"source": src, "table": table, "action": "add",
                                                   "values": {cols[0]: "試験の行"}})
        rid = added["rowid"]
        rows = self.get(f"/api/maint/master/rows?source={src}&table={table}").get_json()["rows"]
        self.assertEqual(len(rows), n0 + 1)
        mine = next(r for r in rows if r["__rowid"] == rid)
        seen = {k: v for k, v in mine.items() if k != "__rowid"}
        saved = self.ok("/api/maint/master/row", {"source": src, "table": table, "action": "save", "rowid": rid,
                                                   "values": {cols[0]: "試験の行2"}, "seen": seen})
        self.assertEqual(saved["rowid"], rid)
        stale = self.post("/api/maint/master/row", {"source": src, "table": table, "action": "save", "rowid": rid,
                                                     "values": {cols[0]: "古い姿から"}, "seen": seen})
        self.assertEqual(stale.status_code, 409, stale.get_data(as_text=True)[:200])   # ほかの人が先に直した
        now = next(r for r in self.get(f"/api/maint/master/rows?source={src}&table={table}").get_json()["rows"]
                   if r["__rowid"] == rid)
        self.ok("/api/maint/master/row", {"source": src, "table": table, "action": "delete", "rowid": rid,
                                          "seen": {k: v for k, v in now.items() if k != "__rowid"}})
        self.assertEqual(len(self.get(f"/api/maint/master/rows?source={src}&table={table}").get_json()["rows"]), n0)
        hist = self.get(f"/api/maint/master/history?source={src}&table={table}").get_json()["rows"]
        self.assertGreaterEqual(len(hist), 3)                                          # 足す・直す・消す
        self.refused_when_locked("/api/maint/master/row", {"source": src, "table": table, "action": "add",
                                                           "values": {cols[0]: "x"}})
        self.assertEqual(self.post("/api/maint/master/row", {"source": src, "table": table, "action": "xx"}).status_code, 400)


class LookupTest(_Base):
    """ソリ・設備仕様: 引ける・範囲外は理由・数でない値は断る。"""

    def test_sori_and_equipment(self) -> None:
        d = self.ok("/api/maint/sori", {"atu": "10", "haba": "1500", "take": "3000"})
        self.assertEqual((d["current"]["status"], d["current"]["text"]), ("ok", "幅9.0 丈6.0"))
        self.assertEqual(self.post("/api/maint/sori", {"atu": "x", "haba": "1500", "take": "3000"}).status_code, 400)
        ok = self.ok("/api/maint/equipment", {"line": "HVC", "zai": "5052", "atu": "10", "haba": "1500", "take": "3000",
                                              "wei": "100"})
        self.assertEqual(ok["text"], "可")
        ng = self.ok("/api/maint/equipment", {"line": "HVC", "zai": "5052", "atu": "1", "haba": "1500", "take": "3000",
                                              "wei": "100"})
        self.assertEqual(ng["text"], "オーダー厚 範囲外")                                 # HVC は 8mm から
        self.assertEqual(self.post("/api/maint/equipment", {"line": "HVC", "zai": "5052", "atu": "", "haba": "1500",
                                                            "take": "3000", "wei": "100"}).status_code, 400)


class ThresholdsTest(_Base):
    """寸法のしきい値: 保存 → 読み直して同じ → 検査で使う値も変わる → 範囲外・上下の逆は断る → 既定に戻す。"""

    def test_save_reload_bad_reset(self) -> None:
        from ufkensa.kensa import size_thresholds
        cur = {i["key"]: i["value"] for g in self.get("/api/maint/thresholds").get_json()["groups"] for i in g["items"]}
        d = self.ok("/api/maint/thresholds", {"values": {**cur, "zero_convex": "0.3", "kennyu_n": "30"}})
        again = {i["key"]: i["value"] for g in self.get("/api/maint/thresholds").get_json()["groups"] for i in g["items"]}
        self.assertEqual((again["zero_convex"], again["kennyu_n"]), ("0.3", "30"))
        size_thresholds.values(fresh=True)
        self.assertEqual((size_thresholds.zero_tolerance("convex"), size_thresholds.kennyu_n()), (0.3, 30))
        bad = self.post("/api/maint/thresholds", {"values": {**cur, "zero_convex": "abc"}})
        self.assertEqual(bad.status_code, 400)
        self.assertEqual(bad.get_json()["error"]["field"], "zero_convex")
        swap = self.post("/api/maint/thresholds", {"values": {**cur, "op_thin_lo": "7", "op_thin_hi": "6"}})
        self.assertEqual(swap.status_code, 400)                                       # 下限 > 上限
        self.refused_when_locked("/api/maint/thresholds", {"values": cur})
        self.ok("/api/maint/thresholds", {"values": {i["key"]: i["default"] for g in d["groups"] for i in g["items"]}})


class RulesTest(_Base):
    """照合ルール: 読める・ロットで試せる・既定のままなら結果の変わるロットは 0・理由なしの保存は断る。"""

    def test_state_trial_regression_save(self) -> None:
        st = self.get("/api/maint/match_rules").get_json()
        names = [g["name"] for g in st["groups"]]
        self.assertIn("ラテフリ直角", names)
        tr = self.ok("/api/maint/match_rules/trial", {"group": "ラテフリ直角", "lot": "H9022K1"})
        self.assertTrue(tr["cases"])
        self.assertFalse(any(c["changed"] for c in tr["cases"]))   # 既定のままなら試しても変わらない
        reg = self.ok("/api/maint/match_rules/regression", {"group": "ラテフリ直角"})
        self.assertEqual(reg.get("changed", []), [], reg)
        self.ok("/api/maint/match_rules", {"group": "ラテフリ直角", "edited": None, "reason": ""})  # 変わらないなら理由なしで保存できる
        self.assertEqual(self.post("/api/maint/match_rules", {"group": "無い群"}).status_code, 400)
        self.assertEqual(self.post("/api/maint/match_rules/trial", {"group": "ラテフリ直角", "lot": "あ!"}).status_code, 400)
        self.refused_when_locked("/api/maint/match_rules", {"group": "ラテフリ直角", "edited": None, "reason": "x"})


class DeviceTest(_Base):
    """測定機器ID: 受信した文字で機器を見分け、ロットの厚・ラインで使ってよい機器か判定する。"""

    def test_device_and_defaults(self) -> None:
        d = self.get("/api/maint/device/defaults").get_json()
        self.assertTrue(d["lines"])
        ok = self.ok("/api/maint/device/test", {"text": "DT10002", "line": "HVC", "atu": "15", "hab": "1500",
                                                "tak": "3000", "st": "S1"})
        self.assertEqual(ok["judge"]["ok"], False)
        self.assertIn("M1", ok["judge"]["text"])                                        # HVC 15mm は M1
        m1 = self.ok("/api/maint/device/test", {"text": "DT10001", "line": "HVC", "atu": "15", "hab": "1500", "tak": "3000", "st": "S1"})
        self.assertTrue(m1["judge"]["ok"])
        thick = self.ok("/api/maint/device/test", {"text": "DT10001", "line": "HVC", "atu": "40", "hab": "1500", "tak": "3000", "st": "S1"})
        self.assertIn("M2", thick["judge"]["text"])                                     # 厚い板は M2
        self.assertEqual(self.post("/api/maint/device/test", {"text": "DT10002", "line": "HVC", "atu": "15",
                                                               "st": "ZZ"}).status_code, 400)
        self.assertLess(self.get("/api/maint/com").status_code, 500)
        self.assertLess(self.get("/api/maint/rx").status_code, 500)


class JudgeDisplayTest(_Base):
    """判定の画像: 表示の時間・大きさを保存 → 読み直して同じ → 範囲外は端へ寄せる → 既定へ戻す。"""

    def test_save_clamp_reset(self) -> None:
        cur = self.get("/api/maint/judge_display").get_json()
        kinds = list(cur["display"])
        k = kinds[0]
        d = self.ok("/api/maint/judge_display", {"display": {**cur["display"], k: {"ms": cur["ms_max"] + 99999,
                                                                                   "size": cur["size_min"]}}})
        self.assertEqual(d["display"][k], {"ms": cur["ms_max"], "size": cur["size_min"]})
        self.assertEqual(self.get("/api/maint/judge_display").get_json()["display"][k], d["display"][k])
        self.refused_when_locked("/api/maint/judge_display", {"display": cur["defaults"]})
        back = self.ok("/api/maint/judge_display", {"display": cur["defaults"]})
        self.assertEqual(back["display"], cur["defaults"])


class ConfiRowsTest(_Base):
    """公差外の確認を出す行: 保存 → 読み直して同じ → 範囲外の行は断る → 既定へ戻す。"""

    def test_save_bad_reset(self) -> None:
        cur = self.get("/api/maint/confi_rows").get_json()["kinds"]
        vals = {k["kind"]: k["rows"] for k in cur}
        self.ok("/api/maint/confi_rows", {"rows": {**vals, "薄板": "2,4"}})
        again = {k["kind"]: k["rows"] for k in self.get("/api/maint/confi_rows").get_json()["kinds"]}
        self.assertEqual(again["薄板"].replace(" ", ""), "2,4")
        bad = self.post("/api/maint/confi_rows", {"rows": {**vals, "薄板": "99"}})
        self.assertEqual(bad.status_code, 400, bad.get_data(as_text=True)[:200])
        self.assertEqual(self.post("/api/maint/confi_rows", {"rows": {**vals, "薄板": "x"}}).status_code, 400)
        self.assertEqual(self.post("/api/maint/confi_rows", {}).status_code, 400)
        self.refused_when_locked("/api/maint/confi_rows", {"rows": vals})
        self.ok("/api/maint/confi_rows", {"rows": {k["kind"]: k["default"] for k in cur}})


class QfTest(_Base):
    """QF空冷時間チェックリスト: 読める・ロットで試せる・空のロットは断る。"""

    def test_qf(self) -> None:
        self.assertLess(self.get("/api/maint/qf").status_code, 500)
        self.assertLess(self.get("/api/maint/qf/preview").status_code, 500)
        r = self.post("/api/maint/qf/test", {"lot": "H9022K1", "zai": "", "tyu": ""})
        self.assertIn(r.status_code, (200, 400), r.get_data(as_text=True)[:200])
        self.assertEqual(self.post("/api/maint/qf/test", {"lot": "", "zai": "", "tyu": ""}).status_code, 400)


class IcasTest(_Base):
    """アイカスのライン: 保存 → 読み直して同じ → 長すぎるコードは断る → 既定へ戻す。"""

    def test_save_bad_reset(self) -> None:
        cur = self.get("/api/maint/icas_lines").get_json()
        rows = [dict(r) for r in cur["rows"]]
        rows[0]["code"] = "09"
        d = self.ok("/api/maint/icas_lines", {"rows": rows})
        self.assertEqual(d["rows"][0]["code"], "09")
        self.assertEqual(self.get("/api/maint/icas_lines").get_json()["rows"][0]["code"], "09")
        too_long = [dict(r) for r in rows]
        too_long[0]["code"] = "X" * (cur["max_len"] + 1)
        self.assertEqual(self.post("/api/maint/icas_lines", {"rows": too_long}).status_code, 400)
        self.assertEqual(self.post("/api/maint/icas_lines", {}).status_code, 400)
        self.refused_when_locked("/api/maint/icas_lines", {"rows": rows})
        self.ok("/api/maint/icas_lines", {"rows": cur["defaults"]})


class HistoryTest(_Base):
    """履歴出力: テスト履歴を入れる → 行を選ばない PDF は断る → CSV → テスト履歴を消す。"""

    def test_history(self) -> None:
        self.assertLess(self.get("/api/maint/history/state").status_code, 500)
        r = self.post("/api/maint/history/test", {"add": True})
        self.assertLess(r.status_code, 500, r.get_data(as_text=True)[:300])
        self.assertEqual(self.post("/api/maint/history/pdf", {"row": 0}).status_code, 400)
        self.assertLess(self.post("/api/maint/history/csv", {}).status_code, 500)
        self.assertLess(self.post("/api/maint/history/test", {"add": False}).status_code, 500)


class OutputsTest(_Base):
    """出力の確認: どの種類も一覧が出る・知らない種類と一覧に無いファイルは断る(よそのファイルを読ませない)。"""

    def test_outputs(self) -> None:
        from app.routes.maint import OUTPUT_KINDS
        for k in OUTPUT_KINDS:
            r = self.get(f"/api/maint/outputs?kind={k}")
            self.assertLess(r.status_code, 500, k)
        self.assertEqual(self.get("/api/maint/outputs?kind=zz").status_code, 400)
        self.assertEqual(self.get("/api/maint/outputs/text?kind=csv&path=/etc/passwd").status_code, 404)
        self.assertEqual(self.get("/api/maint/outputs/file?path=/etc/passwd").status_code, 404)


class NippouTest(_Base):
    """日報: 一覧が読める・紙が出る・一覧に無いファイル名は出さない。"""

    def test_nippou(self) -> None:
        self.assertIn("files", self.get("/api/maint/nippou").get_json())
        self.assertIn("<html", self.get("/maint/nippou/paper?src=now").get_data(as_text=True).lower())
        self.assertIn("一覧にありません", self.get("/maint/nippou/paper?src=file&name=../../x.csv").get_data(as_text=True))


class SamplesTest(_Base):
    """帳票の見本: 選べるもの → 1 件作る → 悪い組み合わせは断る。全件は test_print_samples で見ている。"""

    def test_make(self) -> None:
        opts = self.get("/api/maint/samples/options").get_json()
        self.assertTrue(opts)
        d = self.ok("/api/maint/samples/make", {"work": "H(厚板)"})
        self.assertEqual(self.post("/api/maint/samples/make", {"work": "H"}).status_code, 400)
        self.assertEqual(d["problems"], [], d["problems"])
        self.assertIn("<", d["html"])


class TerminalPasswordStopTest(_Base):
    """端末設定・パスワード・管理者以外停止・鍵。"""

    def test_terminal(self) -> None:
        self.assertEqual(self.post("/api/maint/terminal", {"action": "zz"}).status_code, 400)
        self.refused_when_locked("/api/maint/terminal", {"action": "clear"})
        d = self.ok("/api/maint/terminal", {"action": "clear"})
        self.assertIn("terminal", d)

    def test_password_and_lock(self) -> None:
        from ufkensa import admin_password
        r = self.post("/api/admin/password", {"current": "違う", "new": "abcdefgh1", "confirm": "abcdefgh1"})
        self.assertEqual(r.status_code, 400)
        self.assertEqual(r.get_json()["error"]["field"], "current")
        r = self.post("/api/admin/password", {"current": admin_password.DEFAULT_PASSWORD, "new": "abcdefgh1",
                                              "confirm": "zzzzzzzz1"})
        self.assertEqual(r.get_json()["error"]["field"], "confirm")
        self.ok("/api/admin/password", {"current": admin_password.DEFAULT_PASSWORD, "new": "abcdefgh1",
                                        "confirm": "abcdefgh1"})
        self.ok("/api/admin/lock", {})
        self.assertFalse(self.get("/api/admin/state").get_json()["unlocked"])
        self.assertFalse(self.ok("/api/admin/unlock", {"password": admin_password.DEFAULT_PASSWORD})["ok"])  # 古いのは通らない
        self.assertTrue(self.ok("/api/admin/unlock", {"password": "abcdefgh1"})["ok"])
        self.ok("/api/admin/password", {"current": "abcdefgh1", "new": admin_password.DEFAULT_PASSWORD,
                                        "confirm": admin_password.DEFAULT_PASSWORD})

    def test_remote_stop(self) -> None:
        self.assertLess(self.get("/api/remote_stop/state").status_code, 500)
        r = self.post("/api/remote_stop/issue", {"reason": "試験"})
        self.assertLess(r.status_code, 500, r.get_data(as_text=True)[:200])
        r = self.post("/api/remote_stop/clear", {})
        self.assertLess(r.status_code, 500, r.get_data(as_text=True)[:200])


class AdminOnlyTest(_Base):
    """2026-12-04 現場の声「権限：Administrator でなければ保守は開けないように」。画面・API・レールの全部で止める。"""

    def test_not_admin_cannot_open(self) -> None:
        from app.shell import nav_items
        with mock.patch.object(auth, "can_edit", return_value=False):
            r = self.client.get("/maint", headers=self.h)
            self.assertEqual((r.status_code, r.headers["Location"].endswith("/kensa?need=admin")), (302, True))
            for url in ("/api/maint/state", "/api/maint/match_rules", "/api/maint/thresholds", "/maint/nippou/paper"):
                r = self.client.get(url, headers=self.h)
                self.assertIn(r.status_code, (302, 403), url)
            r = self.post("/api/maint/dist", {"lot": "H9022K1"})
            self.assertEqual(r.status_code, 403)
            self.assertIn("管理者", r.get_json()["error"]["message"])
            m = next(i for i in nav_items() if i.key == "maint")
            self.assertIn("管理者", m.blocked)
            self.assertEqual(self.client.get("/kensa", headers=self.h).status_code, 200)    # ほかの画面は開ける
        self.assertEqual(self.client.get("/maint", headers=self.h).status_code, 200)        # 管理者は開ける
        self.assertEqual(next(i for i in nav_items() if i.key == "maint").blocked, "")
