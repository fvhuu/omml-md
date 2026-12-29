# -*- coding: utf-8 -*-
"""omml-md 命令行入口。"""
from __future__ import annotations

import argparse
import os
import sys

from . import __version__, convert


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="omml-md",
        description="把带 LaTeX 公式的 Markdown 转成 Word (.docx)，公式为 Word 原生 OMML（可编辑、非图片）。",
    )
    parser.add_argument("input", help="输入 Markdown 文件；写 - 表示从标准输入读取")
    parser.add_argument("-o", "--output", help="输出 .docx 路径（默认与输入同名）")
    parser.add_argument("--title", help="文档标题（默认取第一个一级标题）")
    parser.add_argument("--author", help="文档作者（写入文件属性）")
    parser.add_argument("--version", action="version", version="%(prog)s " + __version__)
    args = parser.parse_args(argv)

    if args.input == "-":
        text = sys.stdin.read()
        base_dir = os.getcwd()
        default_out = "out.docx"
    else:
        src = args.input
        if not os.path.isfile(src):
            print("找不到输入文件：%s" % src, file=sys.stderr)
            return 2
        with open(src, "r", encoding="utf-8-sig") as f:
            text = f.read()
        base_dir = os.path.dirname(os.path.abspath(src))
        default_out = os.path.splitext(src)[0] + ".docx"

    out = args.output or default_out
    data = convert(text, title=args.title, author=args.author, base_dir=base_dir)
    try:
        parent = os.path.dirname(os.path.abspath(out))
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(out, "wb") as f:
            f.write(data)
    except OSError as e:
        print("写入失败：%s（%s）" % (out, e), file=sys.stderr)
        return 1
    print("已生成：%s（%d 字节）" % (os.path.abspath(out), len(data)))
    return 0


if __name__ == "__main__":
    sys.exit(main())