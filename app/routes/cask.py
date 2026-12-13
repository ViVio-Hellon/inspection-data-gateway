"""キャスク検査の画面(VBA の UFCask + キャスク検査シート)

画面の操作 1 つ = `cask_session.CaskSession` のメソッド 1 つ。返り値は `Result`(view・messages・question・stop)。
判断はすべてセッション(部品 modes/cask.py・modes/sheet.py)が行い、ここは受け渡すだけ。
"""
from __future__ import annotations

from flask import Blueprint, jsonify, redirect, render_template

from ufkensa.kensa import cask_session
from ufkensa.logging_utils import get_logger

from ..shell import shell_context
from . import screen_common

log = get_logger("app.routes.cask")

bp = Blueprint("cask", __name__)

#: 画面の操作 → (セッションのメソッド, 受け取る引数)
OPS: dict[str, tuple[str, tuple[str, ...]]] = {
    "open": ("open", ()),
    "lot": ("set_lot", ("lot", "answers")),
    "field": ("set_field", ("name", "value")),
    "zero": ("zero", ("text",)),
    "receive": ("receive", ("text",)),
    "select": ("select", ("row", "col")),
    "transfer": ("transfer", ()),
    "print": ("print_out", ("answers",)),
    "save": ("save", ()),
    "new": ("new_sheet", ("answers",)),
    "cancel": ("cancel", ()),
    "clear": ("clear_cell", ()),                                  # 2026-11-26: キーボードの Delete(選んだ欄を消す)
    "inspection": ("toggle_inspection", ()),
    "resume": ("resume", ()),
    "proofread": ("proofread", ()),
    "close": ("close", ()),
    "pack-select": ("pack_select", ("i",)),
    "pack-close": ("pack_close", ("confirmed",)),
    "defect-reflect": ("defect_reflect", ("item", "count")),     # 2026-11-15: キャスクの不良要因
    "defect-clear": ("defect_clear", ()),
}

@bp.get("/cask")
def page():
    # 2026-12-03: 管理者でなければ、検査員を登録していないと行けない(検査の画面へ戻して理由を出す)
    from ..shell import worker_gate
    if worker_gate():
        return redirect("/kensa?need=worker")
    return render_template("cask.html", **shell_context("cask"))


@bp.get("/judge-window")
def judge_window():
    """判定を別窓で大きく(キャスク・全ヵ所。VBA の UFcount の代わり。2026-11-26)。中身は画面どうしで渡す。"""
    return render_template("judge_window.html")


@bp.get("/api/cask/state")
def state():
    return jsonify(cask_session.get().state().to_dict())


@bp.get("/api/cask/report/<path:name>")
def report(name: str):
    """印刷した帳票(D8: ブラウザで開いて印刷する HTML)。手元のデータフォルダの print にあるものだけ。"""
    return screen_common.report_file(cask_session.get().store.print_dir, name)


@bp.get("/api/cask/defect_preview")
def defect_preview():
    """不良要因票の見本(2026-11-15)。そのまま印刷できる帳票の HTML。まだ無ければ 204。"""
    from flask import Response
    h = cask_session.get().defect_preview_html()
    if h is None:
        return Response(status=204)
    return Response(h, mimetype="text/html")


@bp.get("/api/cask/pack_image")
def pack_image():
    """いま出している包装仕様書の画像(UF_PackNo.PacIM)。"""
    return screen_common.pack_image(cask_session.get().pack_image())


def _lot(s) -> dict:
    return {"lot": (s.book.cask.lot_box if s.book is not None else "") or None}


@bp.post("/api/cask/<op>")
def operate(op: str):
    return screen_common.operate(op, OPS, cask_session.get, area="cask", label="キャスク検査",
                                 required=lambda n: n != "answers", trace_fields=_lot,
                                 stop_view=lambda s: s.state().to_dict()["view"])
