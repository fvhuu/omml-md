# -*- coding: utf-8 -*-
"""Markdown（含 LaTeX 公式）→ DOCX 渲染。

块级：标题、段落、列表、引用、代码块、分隔线、表格、``$$``/``\\[`` 显示公式。
行内：``$..$``/``\\(..\\)`` 公式、粗体、斜体、删除线、行内代码、链接、图片。
"""
from __future__ import annotations

import os
import re
import warnings
from xml.sax.saxutils import escape

from .omml import latex_to_omml

_ESCAPABLE = set("\\`*_{}[]#+-.!$~|<>")
_IMG_RE = re.compile(r"!\[([^\]]*)\]\((?:<([^>]+)>|([^)\s]+))(?:\s+\"[^\"]*\")?\)")
_LINK_RE = re.compile(r"\[([^\]]+)\]\((?:<([^>]+)>|([^)\s]+))(?:\s+\"([^\"]*)\")?\)")
_HR_RE = re.compile(r"^(?:(?:\*\s*){3,}|(?:-\s*){3,}|(?:_\s*){3,})$")
_LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")


# --------------------------------------------------------------------------
# 公式
# --------------------------------------------------------------------------

def _math_inline(builder, tex):
    # 公式以等号/不等号结尾（如 "$1+2=$ ______"）时，把末尾符号放回正文：
    # LibreOffice 的公式导入会把悬空的 "=" 显示成占位符 "¿"，拆开后各软件表现一致。
    tail = ""
    m = re.match(r"^(.*?)([=≈≤≥≠<>])\s*$", tex, re.S)
    if m and m.group(1).strip():
        tex, tail = m.group(1).rstrip(), m.group(2)
    try:
        return latex_to_omml(tex, display=False) + (builder.run(tail) if tail else "")
    except ValueError as e:
        warnings.warn(str(e))
        return builder.run("$%s$" % tex)


def _add_display_math(builder, tex):
    try:
        builder.add_math_paragraph(latex_to_omml(tex, display=True))
    except ValueError as e:
        warnings.warn(str(e))
        builder.add_paragraph(builder.run("$$%s$$" % tex), align="center")


# --------------------------------------------------------------------------
# 行内渲染
# --------------------------------------------------------------------------

def render_inline(text, builder, bold=False, italic=False, strike=False, link=False):
    out = []
    buf = []

    def flush():
        if buf:
            out.append(builder.run("".join(buf), bold=bold, italic=italic, strike=strike, link=link))
            buf.clear()

    i = 0
    n = len(text)
    while i < n:
        ch = text[i]

        # 行内公式 \( ... \)（要放在转义判断之前）
        if ch == "\\" and i + 1 < n and text[i + 1] == "(":
            j = text.find("\\)", i + 2)
            if j != -1:
                tex = text[i + 2:j].strip()
                if tex:
                    flush()
                    out.append(_math_inline(builder, tex))
                    i = j + 2
                    continue

        # 反斜杠转义
        if ch == "\\" and i + 1 < n and text[i + 1] in _ESCAPABLE:
            buf.append(text[i + 1])
            i += 2
            continue

        # 行内公式 $ ... $
        if ch == "$":
            j = i + 1
            while j < n:
                if text[j] == "\\":
                    j += 2
                    continue
                if text[j] == "$":
                    break
                j += 1
            if j < n and j > i + 1:
                tex = text[i + 1:j].strip()
                if tex:
                    flush()
                    out.append(_math_inline(builder, tex))
                    i = j + 1
                    continue
            buf.append(ch)
            i += 1
            continue

        # 行内代码
        if ch == "`":
            j = text.find("`", i + 1)
            if j > i + 1:
                flush()
                out.append(builder.run(text[i + 1:j], code=True, bold=bold, italic=italic,
                                       strike=strike, link=link))
                i = j + 1
                continue

        # 粗体 ** / __
        if text.startswith("**", i) or text.startswith("__", i):
            marker = text[i:i + 2]
            boundary_ok = marker == "**" or i == 0 or not text[i - 1].isalnum()
            if boundary_ok and i + 2 < n and text[i + 2] != " ":
                j = text.find(marker, i + 2)
                if j > i + 2 and (marker == "**" or j + 2 >= n or not text[j + 2].isalnum()):
                    flush()
                    out.append(render_inline(text[i + 2:j], builder, bold=True, italic=italic,
                                             strike=strike, link=link))
                    i = j + 2
                    continue

        # 斜体 * / _
        if ch in "*_":
            boundary_ok = ch == "*" or i == 0 or not text[i - 1].isalnum()
            if boundary_ok and i + 1 < n and text[i + 1] not in " \t\n":
                j = text.find(ch, i + 1)
                while j != -1 and ch == "_" and j + 1 < n and text[j + 1].isalnum():
                    j = text.find(ch, j + 1)
                if j > i + 1 and text[j - 1] not in " \t\n":
                    flush()
                    out.append(render_inline(text[i + 1:j], builder, bold=bold, italic=True,
                                             strike=strike, link=link))
                    i = j + 1
                    continue

        # 删除线 ~~
        if text.startswith("~~", i):
            j = text.find("~~", i + 2)
            if j > i + 2:
                flush()
                out.append(render_inline(text[i + 2:j], builder, bold=bold, italic=italic,
                                         strike=True, link=link))
                i = j + 2
                continue

        # 图片 ![alt](src)
        if ch == "!" and i + 1 < n and text[i + 1] == "[":
            m = _IMG_RE.match(text, i)
            if m:
                alt = m.group(1)
                src = m.group(2) or m.group(3)
                flush()
                img = builder.add_image(src, alt)
                if img:
                    out.append(img)
                else:
                    warnings.warn("无法嵌入图片：%s（仅支持本地 PNG/JPEG）" % src)
                    out.append(builder.run("[图片：%s]" % (alt or os.path.basename(src)),
                                           italic=True, strike=strike))
                i = m.end()
                continue

        # 链接 [text](url)
        if ch == "[":
            m = _LINK_RE.match(text, i)
            if m:
                label = m.group(1)
                url = m.group(2) or m.group(3)
                flush()
                inner = render_inline(label, builder, bold=bold, italic=italic,
                                      strike=strike, link=True)
                out.append(builder.add_hyperlink(inner, url))
                i = m.end()
                continue

        if ch == "\n":
            flush()
            out.append("<w:r><w:br/></w:r>")
            i += 1
            continue

        buf.append(ch)
        i += 1

    flush()
    return "".join(out)


# --------------------------------------------------------------------------
# 块级解析
# --------------------------------------------------------------------------

def _is_table_sep(line):
    s = line.strip()
    if "-" not in s or "|" not in s:
        return False
    for part in _split_row(s):
        if not re.match(r"^:?-{2,}:?$", part.strip()):
            return False
    return True


def _split_row(line):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = []
    buf = []
    in_math = False
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "\\" and i + 1 < len(s) and s[i + 1] == "|":
            buf.append("|")
            i += 2
            continue
        if ch == "$":
            in_math = not in_math
            buf.append(ch)
            i += 1
            continue
        if ch == "|" and not in_math:
            cells.append("".join(buf).strip())
            buf = []
            i += 1
            continue
        buf.append(ch)
        i += 1
    cells.append("".join(buf).strip())
    return cells


def _parse_aligns(sep_line):
    aligns = []
    for c in _split_row(sep_line):
        c = c.strip()
        if c.startswith(":") and c.endswith(":"):
            aligns.append("center")
        elif c.endswith(":"):
            aligns.append("right")
        else:
            aligns.append("left")
    return aligns


def _starts_new_block(lines, i):
    line = lines[i]
    s = line.strip()
    if not s:
        return True
    if s.startswith(("```", "~~~", "$$", "\\[", ">")):
        return True
    if re.match(r"^#{1,6}\s+", line):
        return True
    if _HR_RE.match(s):
        return True
    if _LIST_RE.match(line):
        return True
    if "|" in s and i + 1 < len(lines) and _is_table_sep(lines[i + 1]):
        return True
    return False


def _add_code_block(builder, code_lines):
    if not code_lines:
        builder.add_paragraph("", style="Code")
        return
    runs = []
    for idx, ln in enumerate(code_lines):
        if idx:
            runs.append("<w:r><w:br/></w:r>")
        runs.append('<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % escape(ln))
    builder.add_paragraph("".join(runs), style="Code")


def render_markdown(builder, text):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").lstrip("\ufeff").split("\n")
    n = len(lines)
    i = 0
    while i < n:
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            i += 1
            continue

        # 围栏代码块
        m = re.match(r"^(```+|~~~+)\s*([\w+-]*)\s*$", stripped)
        if m:
            fence = m.group(1)[:3]
            i += 1
            code = []
            while i < n and not lines[i].strip().startswith(fence):
                code.append(lines[i])
                i += 1
            if i < n:
                i += 1
            _add_code_block(builder, code)
            continue

        # 显示公式 $$ ... $$
        if stripped.startswith("$$"):
            rest = stripped[2:]
            if rest.endswith("$$") and len(rest) >= 2:
                tex = rest[:-2].strip()
                i += 1
            else:
                parts = []
                if rest.strip():
                    parts.append(rest)
                i += 1
                while i < n and "$$" not in lines[i]:
                    parts.append(lines[i])
                    i += 1
                if i < n:
                    before = lines[i].split("$$", 1)[0]
                    if before.strip():
                        parts.append(before)
                    i += 1
                tex = "\n".join(parts).strip()
            if tex:
                _add_display_math(builder, tex)
            continue

        # 显示公式 \[ ... \]
        if stripped.startswith("\\["):
            rest = stripped[2:]
            if "\\]" in rest:
                tex = rest.split("\\]", 1)[0].strip()
                i += 1
            else:
                parts = [rest] if rest.strip() else []
                i += 1
                while i < n and "\\]" not in lines[i]:
                    parts.append(lines[i])
                    i += 1
                if i < n:
                    before = lines[i].split("\\]", 1)[0]
                    if before.strip():
                        parts.append(before)
                    i += 1
                tex = "\n".join(parts).strip()
            if tex:
                _add_display_math(builder, tex)
            continue

        # 标题
        m = re.match(r"^(#{1,6})\s+(.*?)\s*#*\s*$", line)
        if m:
            level = len(m.group(1))
            content = render_inline(m.group(2), builder)
            builder.add_paragraph(content, style="Heading%d" % level)
            i += 1
            continue

        # 分隔线
        if _HR_RE.match(stripped):
            builder.add_paragraph("", border_bottom=True)
            i += 1
            continue

        # 表格
        if "|" in line and i + 1 < n and _is_table_sep(lines[i + 1]):
            rows = [_split_row(line)]
            aligns = _parse_aligns(lines[i + 1])
            i += 2
            while i < n and lines[i].strip() and "|" in lines[i]:
                rows.append(_split_row(lines[i]))
                i += 1
            builder.add_table(rows, aligns)
            continue

        # 引用块
        if stripped.startswith(">"):
            quote = []
            while i < n and lines[i].strip().startswith(">"):
                s = lines[i].strip()[1:]
                if s.startswith(" "):
                    s = s[1:]
                quote.append(s)
                i += 1
            builder.add_paragraph(render_inline("\n".join(quote), builder), style="Quote")
            continue

        # 列表项
        m = _LIST_RE.match(line)
        if m:
            indent = m.group(1).expandtabs(4)
            level = len(indent) // 2
            marker = m.group(2)
            content = m.group(3)
            if marker in "-*+":
                prefix = ["•", "◦", "▪", "•"][min(level, 3)] + " "
            else:
                prefix = re.sub(r"\)$", ".", marker) + " "
            inner = builder.run(prefix) + render_inline(content, builder)
            builder.add_paragraph(inner, indent_left=420 + level * 300, hanging=300,
                                  spacing_after=40, line=300, align="left")
            i += 1
            continue

        # 普通段落
        para = [line]
        i += 1
        while i < n and lines[i].strip() and not _starts_new_block(lines, i):
            para.append(lines[i])
            i += 1
        builder.add_paragraph(render_inline("\n".join(para), builder))
    return builder