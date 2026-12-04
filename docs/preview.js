// md2pptx/preview.py が返す図形情報から、スライドを HTML と SVG で描く。
// 1 インチ = 96px の「舞台」に描いてから、表示幅に合わせて縮小する。
// CSP（inline style 禁止）に合わせ、スタイルは要素の style プロパティで設定する。

const PX = 96; // 1 インチあたりの px
const PT = PX / 72; // 1 ポイントあたりの px
const SVGNS = "http://www.w3.org/2000/svg";
const FONT = '"Meiryo", "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Noto Sans JP", sans-serif';
const MONO = 'Consolas, Menlo, "SF Mono", monospace';

const px = (inch) => `${inch * PX}px`;
const hex = (c) => (c ? `#${c}` : "transparent");

function el(tag, cls) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  return e;
}

function svg(tag, attrs) {
  const e = document.createElementNS(SVGNS, tag);
  for (const [k, v] of Object.entries(attrs || {})) e.setAttribute(k, String(v));
  return e;
}

// lineHeight: 図形の文字は Meiryo（行が高い）、表の文字は Arial 基準（行が低い）に合わせる
function renderParagraphs(box, paras, lineHeight = 1.45) {
  for (const p of paras) {
    const d = el("div", "pv-p");
    d.style.textAlign = { l: "left", ctr: "center", r: "right", just: "justify" }[p.align] || "left";
    const firstSize = (p.runs.find((r) => !r.br) || { sz: 18 }).sz;
    d.style.lineHeight = String(lineHeight);
    if (p.bullet) {
      d.style.paddingLeft = px(p.marL);
      d.style.textIndent = px(p.indent);
      const b = el("span", "pv-bullet");
      b.textContent = p.bullet;
      b.style.fontSize = `${firstSize * PT}px`;
      b.style.display = "inline-block";
      b.style.width = px(-p.indent || 0.3);
      b.style.textIndent = "0";
      d.append(b);
    } else if (p.marL) {
      d.style.paddingLeft = px(p.marL);
    }
    let empty = true;
    for (const r of p.runs) {
      if (r.br) {
        d.append(el("br"));
        continue;
      }
      const s = el("span");
      s.textContent = r.t;
      if (r.t) empty = false;
      s.style.fontSize = `${r.sz * PT * (r.bl ? 0.67 : 1)}px`;
      if (r.bl) {
        // 上付き・下付き（PowerPoint と同じく、文字を小さくして上下にずらす）
        s.style.verticalAlign = `${(r.sz * PT * r.bl) / 100}px`;
        s.style.lineHeight = "0";
      }
      s.style.color = hex(r.c);
      if (r.b) s.style.fontWeight = "bold";
      if (r.i) s.style.fontStyle = "italic";
      if (r.u) s.style.textDecoration = "underline";
      s.style.fontFamily = r.f === "mono" ? MONO : FONT;
      d.append(s);
    }
    if (empty) {
      // 空の段落も 1 行ぶんの高さを取る
      d.style.minHeight = `${firstSize * PT * lineHeight}px`;
    }
    box.append(d);
  }
}

function renderText(item) {
  const box = el("div", "pv-shape");
  box.style.left = px(item.x);
  box.style.top = px(item.y);
  box.style.width = px(item.w);
  box.style.height = px(item.h);
  if (item.geom === "triangle") {
    const s = svg("svg", { width: "100%", height: "100%", viewBox: "0 0 100 100", preserveAspectRatio: "none" });
    s.style.position = "absolute";
    s.style.inset = "0";
    s.style.overflow = "visible";
    s.append(svg("polygon", {
      points: "50,0 100,100 0,100",
      fill: hex(item.fill),
      stroke: item.line ? hex(item.line.c) : "none",
      "stroke-width": item.line ? 1 : 0,
      "vector-effect": "non-scaling-stroke",
    }));
    box.append(s);
  } else {
    box.style.background = hex(item.fill);
    if (item.line) {
      box.style.border = `${Math.max(1, item.line.w * PT)}px solid ${hex(item.line.c)}`;
    }
    if (item.geom === "roundRect") {
      box.style.borderRadius = `${Math.min(item.w, item.h) * PX * 0.1667}px`;
    }
  }
  if (item.paras.some((p) => p.runs.some((r) => r.t))) {
    const inner = el("div", "pv-text");
    const [l, t, r, b] = item.ins;
    inner.style.padding = `${t * PX}px ${r * PX}px ${b * PX}px ${l * PX}px`;
    inner.style.justifyContent = { t: "flex-start", ctr: "center", b: "flex-end" }[item.anchor] || "flex-start";
    if (!item.wrap) inner.style.whiteSpace = "nowrap";
    renderParagraphs(inner, item.paras);
    box.append(inner);
  }
  return box;
}

function renderTable(item) {
  const wrap = el("div", "pv-shape");
  wrap.style.left = px(item.x);
  wrap.style.top = px(item.y);
  const table = el("table", "pv-table");
  table.style.width = px(item.cols.reduce((a, b) => a + b, 0));
  const cg = el("colgroup");
  for (const w of item.cols) {
    const c = el("col");
    c.style.width = px(w);
    cg.append(c);
  }
  table.append(cg);
  for (const row of item.rows) {
    const tr = el("tr");
    tr.style.height = px(row.h);
    for (const cell of row.cells) {
      if (cell.vMerge || cell.hMerge) continue;
      const td = el("td");
      if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
      if (cell.gridSpan > 1) td.colSpan = cell.gridSpan;
      td.style.background = hex(cell.fill);
      td.style.verticalAlign = { t: "top", ctr: "middle", b: "bottom" }[cell.anchor] || "top";
      const [l, t, r, b] = cell.mar;
      const bw = {};
      for (const [side, name] of [["l", "Left"], ["r", "Right"], ["t", "Top"], ["b", "Bottom"]]) {
        const bd = cell.borders[side];
        bw[side] = bd ? Math.max(1, bd.w * PT) : 0;
        td.style[`border${name}`] = bd ? `${bw[side]}px solid ${hex(bd.c)}` : "none";
      }
      // ブラウザは罫線の半分を行の高さに足すが、PowerPoint は足さない。
      // その分を余白から引いて、行の高さ（＝進捗バーとの位置関係）を PowerPoint に合わせる
      const pt = Math.max(0, t * PX - bw.t / 2);
      const pb = Math.max(0, b * PX - bw.b / 2);
      td.style.padding = `${pt}px ${r * PX}px ${pb}px ${l * PX}px`;
      renderParagraphs(td, cell.paras, 1.2);
      tr.append(td);
    }
    table.append(tr);
  }
  wrap.append(table);
  return wrap;
}

let markerSeq = 0;
function renderLine(item, W, H) {
  const s = svg("svg", { width: W * PX, height: H * PX, viewBox: `0 0 ${W} ${H}` });
  s.classList.add("pv-overlay");
  const sw = item.w / 72; // ポイント → インチ
  const line = svg("line", {
    x1: item.x1, y1: item.y1, x2: item.x2, y2: item.y2,
    stroke: hex(item.c), "stroke-width": sw, "stroke-linecap": "butt",
  });
  if (item.tail || item.head) {
    const id = `pv-arrow-${++markerSeq}`;
    const defs = svg("defs");
    const m = svg("marker", {
      id, viewBox: "0 0 10 10", refX: 9, refY: 5, markerWidth: 3.5, markerHeight: 3.5,
      orient: "auto-start-reverse", markerUnits: "strokeWidth",
    });
    m.append(svg("path", { d: "M0,0 L10,5 L0,10 z", fill: hex(item.c) }));
    defs.append(m);
    s.append(defs);
    if (item.tail) line.setAttribute("marker-end", `url(#${id})`);
    if (item.head) line.setAttribute("marker-start", `url(#${id})`);
  }
  s.append(line);
  return s;
}

function renderImage(item) {
  const img = el("img", "pv-shape");
  img.src = `data:${item.mime};base64,${item.data}`;
  img.alt = item.alt || "";
  img.style.left = px(item.x);
  img.style.top = px(item.y);
  img.style.width = px(item.w);
  img.style.height = px(item.h);
  return img;
}

function renderSlide(items, W, H) {
  const stage = el("div", "pv-stage");
  stage.style.width = px(W);
  stage.style.height = px(H);
  for (const item of items) {
    let node = null;
    if (item.kind === "text") node = renderText(item);
    else if (item.kind === "table") node = renderTable(item);
    else if (item.kind === "line") node = renderLine(item, W, H);
    else if (item.kind === "image") node = renderImage(item);
    else if (item.kind === "error") {
      node = el("div", "pv-error");
      node.textContent = "描画できない図形: " + item.text;
    }
    if (node) stage.append(node);
  }
  return stage;
}

// container の中身を、data のスライド一覧で置き換える
export function renderDeck(container, data) {
  const frames = [];
  const list = el("div", "pv-list");
  data.slides.forEach((items, i) => {
    const card = el("div", "pv-card");
    const frame = el("div", "pv-frame");
    const stage = renderSlide(items, data.w, data.h);
    frame.append(stage);
    const no = el("div", "pv-no");
    no.textContent = String(i + 1);
    card.append(no, frame);
    list.append(card);
    frames.push({ frame, stage });
  });
  container.replaceChildren(list);
  const fit = () => {
    for (const { frame, stage } of frames) {
      const scale = frame.clientWidth / (data.w * PX);
      stage.style.transform = `scale(${scale})`;
      frame.style.height = `${data.h * PX * scale}px`;
    }
  };
  fit();
  return fit;
}
