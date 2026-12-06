/*
  キャスク・全ヵ所の表を、通常検査の測定表と同じ見せ方にする(2026-12-06 現場の声
  「キャスク、全ヵ所がエクセルのシートから離れられていない。通常の検査の仕組みで表示」)。
  表示だけ。セルの並び(板No・位置・回数の順)と、押す・測る・判定はサーバのまま。

  通常検査から持ってくるもの
  - 表の上の「現在カーソル位置」帯(板No・項目・公差を大きく)
  - 項目のまとまりごとの色(厚=青・巾=緑・丈=橙・対角=紫。kensa.css と同じ色)
  - 数の下に、公差の中のどこにいるかの線(緑/黄/赤)
  - 行の最後に、その板の大きな OK / NG 札
  - 字の大きさは表の幅に合わせる(sheet_look.css)
*/

/** まとまりの名前 → 色の鍵(kensa.css の c-grp--* と同じ) */
export function groupKey(name) {
  const n = String(name || "");
  if (n.startsWith("厚")) return "atu";
  if (n.startsWith("巾") || n.startsWith("幅")) return "hab";
  if (n.startsWith("丈")) return "tak";
  if (n.startsWith("対角")) return "taik";
  if (n.startsWith("ラテラル") || n.startsWith("歪")) return "a";
  return "b";
}

/** "1.234〜1.345" や数 2 つから [下限, 上限]。読めなければ null */
export function range(lo, hi) {
  if (hi === undefined && typeof lo === "string") {
    const m = lo.split(/〜|~/);
    if (m.length !== 2) return null;
    [lo, hi] = m;
  }
  const a = parseFloat(lo), b = parseFloat(hi);
  return Number.isFinite(a) && Number.isFinite(b) && b > a ? [a, b] : null;
}

function make(tag, cls, text) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
}

/** 数の下に公差の中の位置の線を足す(通常検査の decorateRow と同じ決まり。端の 12% は黄) */
export function addBar(td, raw, r) {
  const x = parseFloat(raw);
  if (!r || raw === "" || !Number.isFinite(x)) return;
  const f = (x - r[0]) / (r[1] - r[0]);
  const zone = f < 0 || f > 1 ? "out" : (f < 0.12 || f > 0.88 ? "edge" : "ok");
  const bar = make("span", "tbar");
  bar.dataset.z = zone;
  bar.title = `公差 ${r[0]}〜${r[1]} の中の位置`;
  const i = make("i");
  i.style.left = `${Math.max(0, Math.min(1, f)) * 100}%`;
  bar.append(i);
  td.append(bar);
}

/** 行の最後の判定の札。測った値が 1 つも無ければ空 */
export function judgeCell(any, ng) {
  const td = make("td", "sl-judge");
  if (any) td.append(make("span", `jbig jbig--${ng ? "ng" : "ok"}`, ng ? "NG" : "OK"));
  return td;
}

/** 表の上の「現在カーソル位置」帯 */
export function renderBar(bar, { pos = "", item = "", tol = "", g = "", hint = "" } = {}) {
  if (!bar) return;
  if (!pos && !item) { bar.hidden = true; return; }
  bar.hidden = false;
  bar.dataset.g = g;
  bar.replaceChildren(make("small", "", "現在カーソル位置"), make("b", "nextbar__pos", pos),
    make("b", "nextbar__item", item), make("span", "nextbar__tol", tol), make("small", "nextbar__hint", hint));
}
