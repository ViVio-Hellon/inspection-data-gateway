"""第3パス(公差だけの台帳 SIKA公差.sqlite3)で、第2に無い列を補う(2026-12-25 ご依頼)。

ふだんは第1と第2だけで読み、第3は開かない。開くのは、第2の行を使っていて、第2に無い公差を第1で補えないときだけ:
  第1のファイルが無い・壊れている / 第1にこのロットが無い / 第1の公差が空 / 第1の製造寸法が第2と違う
第3は ｵｰﾀﾞｰ番号 と 製造寸法(板厚・板幅・板丈)が第2の行と同じときだけ使い、第2に無い列だけを埋める。
使ったら必ず作成時刻つきで知らせる(`Info.notice`)。第3でも公差が取れなければ止める(`Info.stop`)。
引当(SIKAHIKI)と受注(SIKAODR)は第3から読まない。設定の第3パスが空なら、何もしない(前と同じ動き)。
"""
from __future__ import annotations

import sqlite3
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Optional, Sequence

from . import datasource, lot_columns, paths

TABLE = "仕掛"
LOT, KEN, ORDER = "ﾛｯﾄ番号", "検査番号", "ｵｰﾀﾞｰ番号"
DIMS = ("製造板厚", "製造板幅", "製造板丈")
AXES = ("板厚", "板幅", "板丈")
#: 公差が無ければ進めない寸法。板丈はコイルなどもともと空のロットがあるので、これだけでは止めない
MUST = ("板厚", "板幅")
TOLERANCES = {a: tuple(f"{a}公差_{k}_{s}" for k in ("製造", "ｵｰﾀﾞｰ") for s in ("ﾌﾟﾗｽ", "ﾏｲﾅｽ")) for a in AXES}
ALL_TOLERANCES = tuple(c for a in AXES for c in TOLERANCES[a])
_ERRORS = (OSError, ValueError, sqlite3.Error, datasource.DbMissing, datasource.TableMissing)


@dataclass
class Info:
    why: str = ""            # 第1で補えない理由("" = 第3は要らなかった)
    created: str = ""        # 第3の作成時刻
    used: bool = False       # 第3で埋めた
    stop: str = ""           # 公差が取れない(進めない)

    @property
    def notice(self) -> str:
        return f"第3パス({self.created})の公差です。{self.why}ので、第3パスで補いました" if self.used else ""


def _num(v: Any) -> Any:
    """'1.200' と 1.2 を同じとみなす。数でなければ文字のまま。"""
    s = "" if v is None else str(v).strip()
    try:
        return float(s)
    except ValueError:
        return s


def _blank(v: Any) -> bool:
    return v is None or str(v).strip() == ""


def _same_dims(a: dict, b: dict) -> bool:
    return all(_num(a.get(c)) == _num(b.get(c)) for c in DIMS)


def _blank_axes(row: dict) -> list[str]:
    """公差が 4 つとも空の寸法。長さの無いロット(製造板丈 0)の板丈は、空が正しいので数えない。"""
    return [a for a in AXES if all(_blank(row.get(c)) for c in TOLERANCES[a])
            and not (a == "板丈" and _num(row.get("製造板丈")) in ("", 0.0))]


def _is_second_only(file_path: str) -> bool:
    """第2の SIKALOT か(第1と同じファイルなら違う)。"""
    try:
        me = paths.to_local(file_path).resolve()
        first = paths.join(paths.slot_value(paths.LOT, paths.FIRST), paths.first_name("SIKALOTNOW"))
        second = paths.join(paths.slot_value(paths.LOT, paths.SECOND), paths.second_name("SIKALOTNOW"))
        return me == paths.to_local(second).resolve() and me != paths.to_local(first).resolve()
    except (OSError, ValueError):
        return False


def _native_columns(file_path: str) -> set[str]:
    """そのファイルにもともとある列(足した列は入らない)。"""
    with datasource.open_ro(file_path) as conn:
        return set(lot_columns.canonical([r[1] for r in conn.execute(f'PRAGMA table_info("{TABLE}")')]))


def created_text(path_text: Optional[str] = None) -> str:
    """第3の作成時刻(表 _meta の generated_at。無ければファイルの更新時刻)。"""
    path_text = path_text or paths.third_file()
    at = None
    try:
        with datasource.open_ro(path_text) as conn:
            r = conn.execute("SELECT value FROM _meta WHERE key = 'generated_at'").fetchone()
        at = datetime.fromisoformat(str(r[0]).strip()) if r else None
    except _ERRORS:
        pass
    if at is None:
        try:
            at = datetime.fromtimestamp(paths.to_local(path_text).stat().st_mtime)
        except _ERRORS:
            return "作成時刻不明"
    return f"{at.month}月{at.day}日{at.hour}時{at.minute:02d}分作成"


def _third_rows(lot: str) -> list[dict]:
    with datasource.open_ro(paths.third_file()) as conn:
        actual = [r[1] for r in conn.execute(f'PRAGMA table_info("{TABLE}")')]
        canon = lot_columns.canonical(actual)
        lack = [c for c in (LOT, ORDER, *DIMS, *ALL_TOLERANCES) if c not in canon]
        if lack:
            raise ValueError("列が足りません: " + "、".join(lack[:5]))
        col = actual[canon.index(LOT)].replace('"', '""')
        rows = conn.execute(f'SELECT * FROM "{TABLE}" WHERE "{col}" = ? COLLATE NOCASE ORDER BY rowid', (lot,)).fetchall()
    return [dict(zip(canon, r)) for r in rows]


def complete(file_path: str, cols: Sequence[str], values: Sequence[Any]) -> tuple[list, Info]:
    """第2の 1 行(第1で補い終えたもの)を確かめ、要るときだけ第3で埋める。返り値は (行, 結果)。"""
    out, info = list(values), Info()
    if not paths.third_file() or not _is_second_only(file_path):
        return out, info
    row = dict(zip(cols, out))
    lot = str(row.get(LOT) or "").strip()
    try:
        native = _native_columns(file_path)
    except _ERRORS:
        return out, info
    lacking = [i for i, c in enumerate(cols) if c not in native and c in lot_columns.COLUMNS["SIKALOTNOW"]]
    if not lot or not any(cols[i] in ALL_TOLERANCES for i in lacking):
        return out, info                                 # 第2に公差の列があれば、第3は要らない

    index = datasource.first_index()
    first = datasource.first_row(index, lot, row.get(KEN), row.get(ORDER)) if index is not None else None
    if index is None:
        info.why = "第1パスのロット台帳が読めない"
    elif first is None:
        info.why = "第1パスにこのロットが無い"
    elif not _same_dims(first, row):
        info.why = "第1パスの製造寸法が第2パスと違う"
        for i in lacking:                                # 違う寸法の公差は使わない
            out[i] = ""
    elif _blank_axes(row):
        info.why = "第1パスの公差が空な"
    else:
        return out, info

    fail = ""
    try:
        rows = _third_rows(lot)
        hit = next((r for r in rows if not _blank(r.get(ORDER)) and _num(r.get(ORDER)) == _num(row.get(ORDER))
                    and _same_dims(r, row)), None)
        if hit is not None:
            for i in lacking:
                v = hit.get(cols[i])
                if _blank(out[i]) and not _blank(v):
                    out[i] = datasource.as_text(v)
                    info.used = info.used or cols[i] in ALL_TOLERANCES
            if info.used:
                info.created = created_text()
            fail = "第3パスの公差も空です"
        elif not rows:
            fail = "第3パスにもこのロットがありません"
        elif not any(_num(r.get(ORDER)) == _num(row.get(ORDER)) for r in rows):
            fail = "第3パスのオーダー番号が第2パスと違います"
        else:
            fail = "第3パスの製造寸法が第2パスと違います"
    except _ERRORS as e:
        fail = f"第3パスも読めません({e})"
    bad = [a for a in _blank_axes(dict(zip(cols, out))) if a in MUST]
    if bad:
        info.used = False
        info.stop = (f"ロット {lot} の{'・'.join(bad)}の公差が取れないので、ロット登録を止めました。" + "\r\n"
                     + f"{info.why}ので第3パスを見ましたが、{fail}。" + "\r\n"
                     + "第1パスの台帳が直ってから登録し直すか、第3パスの台帳を作り直してください。")
    return out, info


def complete_rows(file_path: str, cols: Optional[Sequence[str]], rows: Optional[list]) -> Optional[list]:
    """1 ロット分の行(歪等級・指示などを引く所)も、ロット登録と同じ決まりで埋める。何ロットもある読みは触らない。"""
    if not rows or not cols or not paths.third_file() or LOT not in cols:
        return rows
    i = list(cols).index(LOT)
    if len({str(r[i]).upper() for r in rows if i < len(r)}) != 1:
        return rows
    return [complete(file_path, cols, r)[0] for r in rows]
