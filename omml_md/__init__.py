# -*- coding: utf-8 -*-
"""omml-md：把带 LaTeX 公式的 Markdown 转成 Word 文档（原生 OMML 公式）。"""
from __future__ import annotations

import re

from .markdown import render_markdown
from .writer import DocxBuilder

__version__ = "0.1.0"
__all__ = ["convert", "convert_file", "DocxBuilder", "render_markdown", "__version__"]


def _plain_title(title):
    """从标题里去掉行内 Markdown 标记，用于文档属性。"""
    title = re.sub(r"!\[([^\]]*)\]\([^)]*\)", r"\1", title or "")
    title = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", title)
    title = re.sub(r"[*_`~$]", "", title)
    return title.strip()


def convert(markdown_text, title=None, author=None, base_dir=None):
    """Markdown 文本 → .docx 字节串。

    title 省略时取第一个一级标题；author 写入文档属性；base_dir 用于解析图片相对路径。
    """
    if title is None:
        m = re.search(r"^#\s+(.+?)\s*#*\s*$", markdown_text, re.M)
        title = m.group(1) if m else ""
    builder = DocxBuilder(title=_plain_title(title), author=author or "")
    if base_dir:
        builder.base_dir = base_dir
    render_markdown(builder, markdown_text)
    return builder.build()


def convert_file(src, dst=None, title=None, author=None):
    """读取 Markdown 文件并写出 .docx，返回输出路径。"""
    import os

    with open(src, "r", encoding="utf-8-sig") as f:
        text = f.read()
    if not dst:
        dst = os.path.splitext(src)[0] + ".docx"
    data = convert(text, title=title, author=author, base_dir=os.path.dirname(os.path.abspath(src)))
    with open(dst, "wb") as f:
        f.write(data)
    return dst