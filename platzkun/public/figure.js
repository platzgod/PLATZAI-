// プラッツ君の図（図形の問題で、プラッツ君が問題の図を描き直して、補助線や注目する所に色をつける）
//
// Claude は返事の最後に、次のような「図の命令」を書きます（生徒には文字としては見えません）。
//   [[figure
//   point A 200 40
//   point B 60 260
//   point C 340 260
//   poly A B C
//   seg A D aux
//   angle B A C x hl
//   ]]
// この命令を読み取り（parseFigure）、SVG の図にします（renderFigure）。
// Claude には決まった命令しか書かせず、絵にするのはこのファイルなので、変なものは描かれません。
//
// このファイルは塾のパソコン版がそのまま読みこみます。claude.ai 版とテストページには
// tools/sync-prompt.mjs が中身を書きこみます（直したら npm run sync:prompt）。
// <<FIGURE_CODE
const FIG_STYLES = ["hl", "aux"];

// 返事の中の最後の [[figure ...]] を読み取る。なければ null
function parseFigure(text) {
  const blocks = [...String(text).matchAll(/\[\[figure\b([^\]]*)\]\]/g)];
  if (!blocks.length) return null;
  const body = blocks[blocks.length - 1][1];
  const points = {};
  const items = [];
  for (const raw of body.split("\n")) {
    const words = raw.trim().split(/\s+/).filter(Boolean);
    if (!words.length) continue;
    const cmd = words.shift().toLowerCase();
    const style = words.length && FIG_STYLES.includes(words[words.length - 1].toLowerCase()) ? words.pop().toLowerCase() : "";
    const num = (s) => (s != null && /^-?\d+(\.\d+)?$/.test(s) ? Number(s) : NaN);
    if (cmd === "point" && words.length >= 3) {
      const x = num(words[1]), y = num(words[2]);
      if (Number.isFinite(x) && Number.isFinite(y)) points[words[0]] = { x, y, style };
    } else if (cmd === "seg" && words.length >= 2) {
      items.push({ t: "seg", p: words.slice(0, 2), style });
    } else if (cmd === "line" && words.length >= 2) {
      items.push({ t: "line", p: words.slice(0, 2), label: words.slice(2).join(" "), style });
    } else if (cmd === "poly" && words.length >= 3) {
      items.push({ t: "poly", p: words, style });
    } else if (cmd === "circle" && words.length >= 2) {
      items.push({ t: "circle", o: words[0], r: words[1], style });
    } else if (cmd === "angle" && words.length >= 3) {
      items.push({ t: "angle", p: words.slice(0, 3), label: words.slice(3).join(" "), style });
    } else if (cmd === "right" && words.length >= 3) {
      items.push({ t: "right", p: words.slice(0, 3), style });
    } else if (cmd === "len" && words.length >= 3) {
      items.push({ t: "len", p: words.slice(0, 2), label: words.slice(2).join(" "), style });
    }
  }
  // 点が足りない命令は外す
  const has = (n) => Object.prototype.hasOwnProperty.call(points, n);
  const ok = items.filter((it) => {
    if (it.t === "circle") return has(it.o) && (has(it.r) || Number(it.r) > 0);
    return it.p.every(has);
  });
  if (Object.keys(points).length < 2) return null;
  return { points, items: ok };
}

// 図を SVG にして、box（中身を入れかえる入れ物）に入れる
function renderFigure(fig, box) {
  const NS = "http://www.w3.org/2000/svg";
  const P = fig.points;
  const mk = (tag, attrs, parent) => {
    const e = document.createElementNS(NS, tag);
    for (const k in attrs) e.setAttribute(k, attrs[k]);
    (parent || svg).append(e);
    return e;
  };
  const dist = (a, b) => Math.hypot(a.x - b.x, a.y - b.y);
  const radiusOf = (it) => (P[it.r] ? dist(P[it.o], P[it.r]) : Number(it.r));

  // 図が入る範囲
  let x1 = Infinity, y1 = Infinity, x2 = -Infinity, y2 = -Infinity;
  const grow = (x, y) => { x1 = Math.min(x1, x); y1 = Math.min(y1, y); x2 = Math.max(x2, x); y2 = Math.max(y2, y); };
  for (const n in P) grow(P[n].x, P[n].y);
  for (const it of fig.items) if (it.t === "circle") {
    const o = P[it.o], r = radiusOf(it);
    grow(o.x - r, o.y - r); grow(o.x + r, o.y + r);
  }
  const size = Math.max(x2 - x1, y2 - y1, 1);
  const font = size * 0.06;
  const sw = size * 0.008;
  // 直線は両側に少しのばすので、のばした先（と名前）も入るようにする
  for (const it of fig.items) if (it.t === "line") {
    const [a, b] = it.p.map((n) => P[n]);
    const l = dist(a, b) || 1, ux = (b.x - a.x) / l, uy = (b.y - a.y) / l;
    const ext = size * 0.15 + (it.label ? font * 1.4 : 0);
    grow(a.x - ux * size * 0.15, a.y - uy * size * 0.15);
    grow(b.x + ux * ext, b.y + uy * ext);
  }
  const pad = size * 0.12;
  const cx = Object.values(P).reduce((a, p) => a + p.x, 0) / Object.keys(P).length;
  const cy = Object.values(P).reduce((a, p) => a + p.y, 0) / Object.keys(P).length;

  const svg = document.createElementNS(NS, "svg");
  svg.setAttribute("viewBox", `${x1 - pad} ${y1 - pad} ${x2 - x1 + 2 * pad} ${y2 - y1 + 2 * pad}`);
  svg.setAttribute("class", "fig-svg");
  svg.setAttribute("role", "img");
  svg.setAttribute("aria-label", "プラッツ君が描いた図");
  const cls = (style) => `fig-${style || "ink"}`;
  const width = (style) => sw * (style === "hl" ? 2.2 : 1);
  const label = (x, y, text, style) => {
    const t = mk("text", { x, y, class: `fig-label ${cls(style)}`, "font-size": font, "text-anchor": "middle", "dominant-baseline": "central" });
    t.textContent = text;
    return t;
  };
  // 「離れる向き」：図の真ん中から外へ
  const away = (x, y, d) => {
    const vx = x - cx, vy = y - cy, l = Math.hypot(vx, vy) || 1;
    return { x: x + (vx / l) * d, y: y + (vy / l) * d };
  };

  const layers = { shape: mk("g", {}), mark: mk("g", {}), text: mk("g", {}) };
  // 注目（hl）を上に重ねるため、ふつう → 補助線 → 注目 の順に描く
  const order = { "": 0, aux: 1, hl: 2 };
  const items = [...fig.items].sort((a, b) => order[a.style] - order[b.style]);

  for (const it of items) {
    const stroke = { class: `fig-line ${cls(it.style)}`, "stroke-width": width(it.style), fill: "none", "stroke-linecap": "round", "stroke-linejoin": "round" };
    if (it.style === "aux") stroke["stroke-dasharray"] = `${sw * 4} ${sw * 3}`;
    if (it.t === "seg") {
      const [a, b] = it.p.map((n) => P[n]);
      mk("line", { ...stroke, x1: a.x, y1: a.y, x2: b.x, y2: b.y }, layers.shape);
    } else if (it.t === "line") {
      // 両側に少しのばした直線
      const [a, b] = it.p.map((n) => P[n]);
      const l = dist(a, b) || 1, ex = ((b.x - a.x) / l) * size * 0.15, ey = ((b.y - a.y) / l) * size * 0.15;
      mk("line", { ...stroke, x1: a.x - ex, y1: a.y - ey, x2: b.x + ex, y2: b.y + ey }, layers.shape);
      // 直線の名前（l・m など）は、のばした先のそばに書く
      if (it.label) label(b.x + ex + (ex / (size * 0.15)) * font * 0.8, b.y + ey + (ey / (size * 0.15)) * font * 0.8, it.label, it.style);
    } else if (it.t === "poly") {
      mk("polygon", { ...stroke, points: it.p.map((n) => `${P[n].x},${P[n].y}`).join(" ") }, layers.shape);
    } else if (it.t === "circle") {
      const o = P[it.o];
      mk("circle", { ...stroke, cx: o.x, cy: o.y, r: radiusOf(it) }, layers.shape);
    } else if (it.t === "angle" || it.t === "right") {
      const [a, v, b] = it.p.map((n) => P[n]);
      const la = dist(a, v), lb = dist(b, v);
      if (!la || !lb) continue;
      const ua = { x: (a.x - v.x) / la, y: (a.y - v.y) / la };
      const ub = { x: (b.x - v.x) / lb, y: (b.y - v.y) / lb };
      const r = Math.min(size * 0.09, la * 0.45, lb * 0.45);
      if (it.t === "right") {
        const s = r * 0.7;
        const p1 = { x: v.x + ua.x * s, y: v.y + ua.y * s };
        const p3 = { x: v.x + ub.x * s, y: v.y + ub.y * s };
        const p2 = { x: p1.x + ub.x * s, y: p1.y + ub.y * s };
        mk("polyline", { ...stroke, "stroke-dasharray": "none", points: `${p1.x},${p1.y} ${p2.x},${p2.y} ${p3.x},${p3.y}` }, layers.mark);
      } else {
        const sx = v.x + ua.x * r, sy = v.y + ua.y * r, ex = v.x + ub.x * r, ey = v.y + ub.y * r;
        const cross = ua.x * ub.y - ua.y * ub.x;
        const arc = mk("path", { ...stroke, "stroke-dasharray": "none", d: `M ${sx} ${sy} A ${r} ${r} 0 0 ${cross > 0 ? 1 : 0} ${ex} ${ey}` }, layers.mark);
        if (it.style === "hl") arc.setAttribute("class", `${arc.getAttribute("class")} fig-fill-hl`);
        if (it.label) {
          let mx = ua.x + ub.x, my = ua.y + ub.y;
          const ml = Math.hypot(mx, my) || 1;
          if (Math.hypot(mx, my) < 1e-6) { mx = -ua.y; my = ua.x; }
          label(v.x + (mx / ml) * (r + font * 0.9), v.y + (my / ml) * (r + font * 0.9), it.label, it.style);
        }
      }
    } else if (it.t === "len") {
      const [a, b] = it.p.map((n) => P[n]);
      const mx = (a.x + b.x) / 2, my = (a.y + b.y) / 2;
      const l = dist(a, b) || 1;
      // 辺に垂直な向きのうち、図の外側へ
      let nx = -(b.y - a.y) / l, ny = (b.x - a.x) / l;
      if ((mx - cx) * nx + (my - cy) * ny < 0) { nx = -nx; ny = -ny; }
      label(mx + nx * font * 0.9, my + ny * font * 0.9, it.label, it.style);
    }
  }
  // 点と名前（名前が _ で始まる点は、線を引くための点なので、点も名前も出さない）
  for (const n in P) {
    if (n.startsWith("_")) continue;
    const p = P[n];
    mk("circle", { cx: p.x, cy: p.y, r: sw * 2.2, class: `fig-dot ${cls(p.style)}` }, layers.text);
    const at = away(p.x, p.y, font * 0.95);
    label(at.x, at.y, n, p.style).classList.add("fig-name");
  }
  box.replaceChildren(svg);
  return svg;
}
// FIGURE_CODE>>

export { parseFigure, renderFigure };
