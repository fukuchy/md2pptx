// 画面の操作。変換そのものは worker.js（ブラウザ内の Python）が行う。
import { renderDeck } from "./preview.js";

const $ = (id) => document.getElementById(id);
const md = $("md");
const images = new Map(); // ファイル名 -> File
const KEY = "md2pptx.markdown";

// ---- Worker とのやり取り
const worker = new Worker(new URL("./worker.js", import.meta.url), { type: "module" });
const pending = new Map();
let seq = 0;
let ready = false;

worker.onmessage = (ev) => {
  const m = ev.data;
  if (m.type === "status") {
    $("status").textContent = m.text;
    if (!m.text) {
      ready = true;
      $("go").disabled = false;
      refreshOutline();
      refreshPreview();
    }
    return;
  }
  if (m.type === "fatal") {
    $("status").textContent = "読み込みに失敗しました。ページを再読み込みしてください。";
    showMsg("err", m.text);
    return;
  }
  const p = pending.get(m.id);
  if (!p) return;
  pending.delete(m.id);
  m.ok ? p.resolve(m) : p.reject(new Error(m.error));
};

function call(type, payload, transfer) {
  const id = ++seq;
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject });
    worker.postMessage({ id, type, ...payload }, transfer || []);
  });
}

function showMsg(kind, text) {
  const msg = $("msg");
  msg.className = "msg" + (kind ? " " + kind : "");
  msg.textContent = text;
}

// ---- エディタ
md.value = localStorage.getItem(KEY) || "";
let timer;
md.addEventListener("input", () => {
  localStorage.setItem(KEY, md.value);
  clearTimeout(timer);
  timer = setTimeout(refreshOutline, 300);
  schedulePreview();
});

// ---- 数式ブロック（$$ ... $$）: このページの MathJax で画像にしてから変換に渡す
const MATH_PX_PER_EM = 200; // 画像の解像度（1em あたりの px）
const mathCache = new Map(); // TeX -> { png: Uint8Array, w, h, error }
let mathJaxReady = null;

function loadMathJax() {
  if (!mathJaxReady) {
    // 設定はスクリプトより先に置く。必要な部品だけ読み込む（右クリックメニューは読み込まない:
    // 独自の <style> を足そうとして CSP に止められるため）。fontCache: local で図ごとに字形を持たせる（画像にするため）。
    // 未定義の命令は赤字で済ませず、誤りとして知らせる（noundefined / noerrors を外す）
    window.MathJax = {
      loader: { load: ["input/tex-full", "output/svg"] },
      startup: { typeset: false },
      tex: {
        packages: { "[-]": ["noundefined", "noerrors"] },
        // 誤りを赤字の画像にせず、例外にして知らせる
        formatError: (jax, err) => {
          throw err;
        },
      },
      svg: { fontCache: "local" },
    };
    mathJaxReady = new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = "mathjax/startup.js";
      s.async = true;
      s.onload = () => window.MathJax.startup.promise.then(resolve, reject);
      s.onerror = () => reject(new Error("MathJax を読み込めませんでした"));
      document.head.append(s);
    });
  }
  return mathJaxReady;
}

async function renderMath(tex) {
  await loadMathJax();
  const node = await window.MathJax.tex2svgPromise(tex, { display: true });
  const svg = node.querySelector("svg");
  // viewBox の単位は 1/1000 em
  const [, , vw, vh] = svg.getAttribute("viewBox").split(/[\s,]+/).map(Number);
  const w = vw / 1000;
  const h = vh / 1000;
  const scale = Math.min(MATH_PX_PER_EM, 8000 / Math.max(w, h, 0.01));
  const pw = Math.max(1, Math.ceil(w * scale));
  const ph = Math.max(1, Math.ceil(h * scale));
  svg.setAttribute("width", String(pw));
  svg.setAttribute("height", String(ph));
  svg.removeAttribute("style");
  const xml = new XMLSerializer().serializeToString(svg);
  const url = URL.createObjectURL(new Blob([xml], { type: "image/svg+xml" }));
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    const canvas = document.createElement("canvas");
    canvas.width = pw;
    canvas.height = ph;
    canvas.getContext("2d").drawImage(img, 0, 0, pw, ph);
    const blob = await new Promise((r) => canvas.toBlob(r, "image/png"));
    const png = new Uint8Array(await blob.arrayBuffer());
    return { png, w, h, error: "" };
  } finally {
    URL.revokeObjectURL(url);
  }
}

// Markdown の数式ブロックを画像にそろえる。{ TeX: {png, w, h} } と、書き方の誤りの一覧を返す
async function ensureMath() {
  const { list } = await call("math", { markdown: md.value });
  const out = {};
  const errors = [];
  for (const tex of list) {
    if (!mathCache.has(tex)) {
      try {
        mathCache.set(tex, await renderMath(tex));
      } catch (e) {
        mathCache.set(tex, { error: String(e.message || e) });
      }
    }
    const m = mathCache.get(tex);
    if (m.png) out[tex] = m;
    if (m.error) errors.push(`${tex.length > 30 ? tex.slice(0, 30) + "…" : tex}（${m.error}）`);
  }
  for (const k of [...mathCache.keys()]) if (!list.includes(k)) mathCache.delete(k); // 使わなくなったものは捨てる
  return { math: out, errors };
}

// ---- 変換に渡す入力（画像は Markdown で使っているものだけ）
async function gatherInputs() {
  const used = new Set(imageRefs());
  const imgs = {};
  const transfer = [];
  for (const [name, file] of images) {
    if (!used.has(name)) continue;
    const buf = await file.arrayBuffer();
    imgs[name] = buf;
    transfer.push(buf);
  }
  const tplFile = $("tpl").files[0];
  const template = tplFile ? await tplFile.arrayBuffer() : null;
  if (template) transfer.push(template);
  const { math: rendered, errors: mathErrors } = await ensureMath();
  const math = {};
  for (const [tex, m] of Object.entries(rendered)) {
    const buf = m.png.slice().buffer; // キャッシュは残し、写しを渡す
    math[tex] = { png: buf, w: m.w, h: m.h };
    transfer.push(buf);
  }
  if (mathErrors.length) showMsg("warn", "数式の書き方を確認してください: " + mathErrors.join(" / "));
  return { payload: { markdown: md.value, images: imgs, template, math }, transfer };
}

// ---- プレビュー
let pvTimer;
let pvSeq = 0;
let pvFit = null;

function schedulePreview(delay = 800) {
  if (!$("pvauto").checked) {
    $("pvstate").textContent = "（未更新）";
    return;
  }
  clearTimeout(pvTimer);
  $("preview").classList.add("stale");
  pvTimer = setTimeout(refreshPreview, delay);
}

async function refreshPreview() {
  if (!ready) return;
  const body = $("preview");
  if (!md.value.trim()) {
    const p = document.createElement("p");
    p.className = "muted";
    p.textContent = "Markdown を入力すると、ここにスライドが表示されます";
    body.replaceChildren(p);
    body.classList.remove("stale");
    $("pvstate").textContent = "";
    pvFit = null;
    return;
  }
  const mySeq = ++pvSeq;
  $("pvstate").textContent = "更新中…";
  try {
    const { payload, transfer } = await gatherInputs();
    const { data } = await call("preview", payload, transfer);
    if (mySeq !== pvSeq) return; // もっと新しい依頼がある
    const scroll = body.scrollTop;
    pvFit = renderDeck(body, data);
    body.scrollTop = scroll;
    $("pvstate").textContent = `${data.slides.length} 枚`;
  } catch (e) {
    if (mySeq !== pvSeq) return;
    $("pvstate").textContent = "エラー: " + e.message.split("\n").pop();
  } finally {
    if (mySeq === pvSeq) body.classList.remove("stale");
  }
}

$("pvrefresh").onclick = () => refreshPreview();
$("pvauto").onchange = () => {
  if ($("pvauto").checked) schedulePreview(0);
};
$("tpl").onchange = () => schedulePreview(0);
new ResizeObserver(() => pvFit && pvFit()).observe($("preview"));

async function refreshOutline() {
  checkImages();
  if (!ready) return;
  let slides;
  try {
    ({ slides } = await call("outline", { markdown: md.value }));
  } catch (e) {
    return;
  }
  const ol = $("outline");
  ol.replaceChildren();
  if (!slides.length) {
    const li = document.createElement("li");
    li.className = "muted";
    li.textContent = "スライドがありません";
    ol.append(li);
    return;
  }
  slides.forEach((s, i) => {
    const li = document.createElement("li");
    const no = document.createElement("span");
    no.className = "no";
    no.textContent = String(i + 1);
    const t = document.createElement("span");
    t.className = "t";
    t.textContent = s.title;
    const tag = document.createElement("span");
    tag.className = "tag " + s.kind.split(" ")[0];
    tag.textContent = s.kind;
    li.append(no, t, tag);
    ol.append(li);
  });
}

function imageRefs() {
  return [...md.value.matchAll(/!\[[^\]]*\]\(\s*<?([^)>\s]+)/g)].map((m) => m[1].split("/").pop());
}

function checkImages() {
  const missing = imageRefs().filter((r) => !images.has(r));
  if (missing.length) showMsg("warn", "未アップロードの画像: " + missing.join(", "));
  else if ($("msg").classList.contains("warn")) showMsg("", "");
}

// ---- 画像
function addImage(file) {
  images.set(file.name, file);
  renderImages();
  checkImages();
  schedulePreview(300);
}

function renderImages() {
  const ul = $("imgs");
  ul.replaceChildren();
  for (const [name, file] of images) {
    const li = document.createElement("li");
    const img = document.createElement("img");
    img.src = URL.createObjectURL(file);
    img.alt = "";
    const span = document.createElement("span");
    span.className = "name";
    span.textContent = name;
    const ins = document.createElement("button");
    ins.textContent = "挿入";
    ins.onclick = () => insertAtCursor(`![](${name})\n`);
    const del = document.createElement("button");
    del.textContent = "×";
    del.title = "取り除く";
    del.onclick = () => {
      images.delete(name);
      renderImages();
      checkImages();
      schedulePreview(300);
    };
    li.append(img, span, ins, del);
    ul.append(li);
  }
}

function insertAtCursor(text) {
  md.setRangeText(text, md.selectionStart, md.selectionEnd, "end");
  md.focus();
  md.dispatchEvent(new Event("input"));
}

const drop = $("drop");
drop.onclick = () => $("file").click();
$("file").onchange = (e) => {
  [...e.target.files].forEach(addImage);
  e.target.value = "";
};
drop.ondragover = (e) => {
  e.preventDefault();
  drop.classList.add("over");
};
drop.ondragleave = () => drop.classList.remove("over");
drop.ondrop = (e) => {
  e.preventDefault();
  drop.classList.remove("over");
  [...e.dataTransfer.files].filter((f) => f.type.startsWith("image/")).forEach(addImage);
};
md.addEventListener("drop", (e) => {
  const files = [...e.dataTransfer.files].filter((f) => f.type.startsWith("image/"));
  if (!files.length) return;
  e.preventDefault();
  files.forEach((f) => {
    addImage(f);
    insertAtCursor(`![](${f.name})\n`);
  });
});

// ---- サンプル
$("sample").onclick = async () => {
  if (md.value.trim() && !confirm("今の内容をサンプルで置き換えますか？")) return;
  const text = await (await fetch("sample.md")).text();
  const blob = await (await fetch("figure.png")).blob();
  images.set("figure.png", new File([blob], "figure.png", { type: "image/png" }));
  md.value = text;
  renderImages();
  md.dispatchEvent(new Event("input"));
};

// ---- 作成
$("go").onclick = async () => {
  const btn = $("go");
  btn.disabled = true;
  btn.textContent = "作成中…";
  try {
    const { payload, transfer } = await gatherInputs();
    const res = await call("convert", payload, transfer);
    const date = res.info.date || new Date().toISOString().slice(0, 10);
    const name = `${res.info.filename || "進捗報告"}_${date}.pptx`.replace(/[\\/:*?"<>|]/g, "_");
    const blob = new Blob([res.bytes], {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    const w = res.info.warnings;
    if (w.length) showMsg("warn", "作成しました（注意: " + w.join(" / ") + "）");
    else showMsg("", `「${name}」を作成しました`);
  } catch (e) {
    showMsg("err", "失敗しました: " + e.message);
  } finally {
    btn.disabled = false;
    btn.textContent = "PowerPoint を作成";
  }
};

checkImages();
