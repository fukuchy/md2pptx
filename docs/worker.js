// ブラウザの中だけで変換する Web Worker。
// Pyodide（WebAssembly 版 Python）をこのサイト自身から読み込み、md2pptx を実行する。
// 入力した Markdown や画像はどこにも送信されない。
import { loadPyodide } from "./pyodide/pyodide.mjs";

const PY_FILES = ["__init__.py", "parser.py", "builder.py", "preview.py", "texmath.py"];
const WHEELS = ["wheels/python_pptx-1.0.2-py3-none-any.whl", "wheels/xlsxwriter-3.3.5-py3-none-any.whl"];

async function fetchBytes(url) {
  const res = await fetch(url, { cache: "no-cache" });
  if (!res.ok) throw new Error(`${url} を読み込めませんでした (${res.status})`);
  return new Uint8Array(await res.arrayBuffer());
}

const ready = (async () => {
  post({ type: "status", text: "Python を準備しています…（初回のみ数秒かかります）" });
  const py = await loadPyodide({ indexURL: new URL("./pyodide/", import.meta.url).href });
  await py.loadPackage(["lxml", "pillow", "typing-extensions"]);
  for (const w of WHEELS) {
    py.unpackArchive(await fetchBytes(w), "wheel");
  }
  py.FS.mkdirTree("/home/pyodide/md2pptx");
  for (const f of PY_FILES) {
    py.FS.writeFile(`/home/pyodide/md2pptx/${f}`, await fetchBytes(`py/md2pptx/${f}`));
  }
  py.FS.writeFile("/home/pyodide/template.pptx", await fetchBytes("template.pptx"));
  await py.runPythonAsync(`
import sys, io, json
sys.path.insert(0, "/home/pyodide")
from md2pptx import convert, outline, parse, preview, math_list

def _inputs(images, template, math_png, math_size):
    imgs = {k: bytes(v) for k, v in images.to_py().items()}   # JS の Map<string, Uint8Array> → dict
    # JS の null は JsNull になるので、バイト列を持つかどうかで判定する
    tpl = io.BytesIO(template.to_bytes()) if hasattr(template, "to_bytes") else "/home/pyodide/template.pptx"
    # 数式ブロックの画像（画面側の MathJax が描いたもの）
    sizes = json.loads(math_size)
    math = {k: {"png": bytes(v), "w": sizes[k][0], "h": sizes[k][1]} for k, v in math_png.to_py().items() if k in sizes}
    return imgs, tpl, math

def _preview(md, images, template, math_png, math_size):
    imgs, tpl, math = _inputs(images, template, math_png, math_size)
    return json.dumps(preview(md, template=tpl, images=imgs, math=math), ensure_ascii=False)

def _convert(md, images, template, math_png, math_size):
    imgs, tpl, math = _inputs(images, template, math_png, math_size)
    data, warnings = convert(md, template=tpl, images=imgs, math=math)
    meta = parse(md).meta
    return data, json.dumps({"warnings": warnings, "date": meta.get("date", ""),
                             "filename": meta.get("filename", "")}, ensure_ascii=False)

def _outline(md):
    return json.dumps(outline(md), ensure_ascii=False)

def _meta(md):
    meta = parse(md).meta
    return json.dumps({"date": str(meta.get("date", "")), "filename": str(meta.get("filename", ""))}, ensure_ascii=False)

def _math_list(md):
    return json.dumps(math_list(md), ensure_ascii=False)
`);
  post({ type: "status", text: "" });
  return py;
})();

ready.catch((e) => post({ type: "fatal", text: String(e) }));

function post(msg, transfer) {
  self.postMessage(msg, transfer || []);
}

// 数式ブロックの画像: { TeX: { png: ArrayBuffer, w: 幅(em), h: 高さ(em) } } → (Map, JSON)
function mathArgs(math) {
  const png = new Map();
  const size = {};
  for (const [tex, m] of Object.entries(math || {})) {
    png.set(tex, new Uint8Array(m.png));
    size[tex] = [m.w, m.h];
  }
  return [png, JSON.stringify(size)];
}

self.onmessage = async (ev) => {
  const { id, type } = ev.data;
  try {
    const py = await ready;
    if (type === "preview") {
      const images = new Map(Object.entries(ev.data.images).map(([k, v]) => [k, new Uint8Array(v)]));
      const tpl = ev.data.template ? new Uint8Array(ev.data.template) : undefined;
      const out = py.globals.get("_preview")(ev.data.markdown, images, tpl, ...mathArgs(ev.data.math));
      post({ id, ok: true, data: JSON.parse(out) });
    } else if (type === "meta") {
      post({ id, ok: true, meta: JSON.parse(py.globals.get("_meta")(ev.data.markdown)) });
    } else if (type === "math") {
      const out = py.globals.get("_math_list")(ev.data.markdown);
      post({ id, ok: true, list: JSON.parse(out) });
    } else if (type === "outline") {
      const out = py.globals.get("_outline")(ev.data.markdown);
      post({ id, ok: true, slides: JSON.parse(out) });
    } else if (type === "convert") {
      const images = new Map(Object.entries(ev.data.images).map(([k, v]) => [k, new Uint8Array(v)]));
      const tpl = ev.data.template ? new Uint8Array(ev.data.template) : undefined;
      const result = py.globals.get("_convert")(ev.data.markdown, images, tpl, ...mathArgs(ev.data.math));
      const [bytes, infoJson] = result.toJs();   // (bytes, str) → [Uint8Array, string]
      result.destroy();
      post({ id, ok: true, bytes: bytes.buffer, info: JSON.parse(infoJson) }, [bytes.buffer]);
    }
  } catch (e) {
    post({ id, ok: false, error: String(e && e.message ? e.message : e).split("\n").slice(-3).join("\n") });
  }
};
