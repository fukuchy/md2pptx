"""GitHub Pages 用のサイト（docs/）に、変換プログラム・公開用テンプレート・サンプルをコピーする。

    .venv/bin/python tools/make_public_template.py   # テンプレートを作り直したときだけ
    .venv/bin/python tools/build_site.py

元の進捗報告（templates/default.pptx）は決してコピーしない。
"""
import os
import shutil
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DOCS = os.path.join(ROOT, "docs")

# 公開してはいけない文字の一覧は private/forbidden.txt（1 行 1 語、公開しない）に置く。
# 一覧そのものに個人名などが入るため、リポジトリには含めない。
FORBIDDEN_FILE = os.path.join(ROOT, "private", "forbidden.txt")


def forbidden_words():
    if not os.path.exists(FORBIDDEN_FILE):
        print("注意: private/forbidden.txt がないため、非公開語のチェックを省きます")
        return []
    with open(FORBIDDEN_FILE, encoding="utf-8") as f:
        return [ln.strip().encode() for ln in f if ln.strip() and not ln.startswith("#")]


def check_clean(path):
    words = forbidden_words()
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            data = z.read(n)
            for bad in words:
                if bad in data:
                    sys.exit(f"公開用テンプレートに非公開の情報が残っています: {n}")
            if n.startswith("ppt/media/"):
                sys.exit(f"公開用テンプレートに画像が残っています: {n}")


def main():
    tpl = os.path.join(ROOT, "templates", "public.pptx")
    check_clean(tpl)
    shutil.copyfile(tpl, os.path.join(DOCS, "template.pptx"))
    dst = os.path.join(DOCS, "py", "md2pptx")
    os.makedirs(dst, exist_ok=True)
    for f in ("__init__.py", "parser.py", "builder.py", "preview.py", "texmath.py"):
        shutil.copyfile(os.path.join(ROOT, "md2pptx", f), os.path.join(dst, f))
    for f in ("sample.md", "figure.png"):
        shutil.copyfile(os.path.join(ROOT, "examples", f), os.path.join(DOCS, f))
    open(os.path.join(DOCS, ".nojekyll"), "w").close()
    print("docs/ を更新しました")


if __name__ == "__main__":
    main()
