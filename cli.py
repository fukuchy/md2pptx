"""コマンドラインから使う: python cli.py 入力.md [-o 出力.pptx] [--template テンプレート.pptx]"""
import argparse
import os
import sys

from md2pptx import convert


def main():
    ap = argparse.ArgumentParser(description="Markdown から進捗報告スライド (.pptx) を作る")
    ap.add_argument("input", help="Markdown ファイル")
    ap.add_argument("-o", "--output", help="出力先 (省略時は入力と同名の .pptx)")
    ap.add_argument("-t", "--template", help="テンプレート .pptx (省略時は templates/default.pptx)")
    a = ap.parse_args()
    with open(a.input, encoding="utf-8") as f:
        md = f.read()
    out = a.output or os.path.splitext(a.input)[0] + ".pptx"
    data, warnings = convert(md, template=a.template, base_dir=os.path.dirname(os.path.abspath(a.input)))
    with open(out, "wb") as f:
        f.write(data)
    for w in warnings:
        print("警告:", w, file=sys.stderr)
    print(out)


if __name__ == "__main__":
    main()
