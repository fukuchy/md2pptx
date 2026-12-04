"""手元でサイト（docs/）を動かすための小さなサーバ。

    .venv/bin/python app.py   →  http://127.0.0.1:5050

GitHub Pages と同じく、変換はブラウザの中（Pyodide）で行う。
起動時に tools/build_site.py を実行して、docs/ を最新の変換プログラムにそろえる。
"""
import mimetypes
import os
import sys

from flask import Flask, send_from_directory

HERE = os.path.dirname(os.path.abspath(__file__))
DOCS = os.path.join(HERE, "docs")
sys.path.insert(0, os.path.join(HERE, "tools"))

mimetypes.add_type("text/javascript", ".mjs")
mimetypes.add_type("application/wasm", ".wasm")

app = Flask(__name__, static_folder=None)


@app.get("/")
def index():
    return send_from_directory(DOCS, "index.html")


@app.get("/<path:path>")
def files(path):
    return send_from_directory(DOCS, path)


if __name__ == "__main__":
    import build_site

    build_site.main()
    port = int(os.environ.get("PORT", 5050))
    app.run(host="127.0.0.1", port=port)
