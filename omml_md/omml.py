# -*- coding: utf-8 -*-
"""LaTeX → MathML（latex2mathml）→ OMML（Word 原生公式）转换。

只做一件事：把一段 LaTeX 公式变成 Word 的 ``<m:oMath>`` 元素字符串。
不依赖 Word / Microsoft XSL，纯标准库 + latex2mathml。
"""
from __future__ import annotations

import warnings
from xml.sax.saxutils import escape

MATHML_NS = "http://www.w3.org/1998/Math/MathML"

NARY_CHARS = set("∑∏∐∫∬∭∮∯∰⋃⋂⋁⋀⨁⨂")
INTEGRAL_CHARS = set("∫∬∭∮∯∰")
BREAK_OPS = set("+-=<>≤≥≠≈≡±∓,;→←⇒⇔↔∈∉⊂⊃⊆⊇∪∩")

# mover 里的重音符号 → (OMML 形式, 字符)
ACCENTS = {
    "→": "acc:\u20d7", "←": "acc:\u20d6", "↔": "acc:\u20e1",
    "^": "acc:\u0302", "ˆ": "acc:\u0302", "~": "acc:\u0303", "˜": "acc:\u0303",
    "˙": "acc:\u0307", ".": "acc:\u0307", "¨": "acc:\u0308", "´": "acc:\u0301",
    "`": "acc:\u0300", "ˇ": "acc:\u030c", "˘": "acc:\u0306",
}
BAR_CHARS = set("‾—―¯")
FUNC_LIMIT_BASES = {"lim", "max", "min", "sup", "inf", "det", "gcd", "lcm", "arg", "Pr",
                    "sin", "cos", "tan", "cot", "log", "ln", "exp"}


def _local(tag):
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _esc(text):
    return escape(text or "")


def _attr(text):
    return escape(text or "", {'"': "&quot;", "\n": " ", "\r": " ", "\t": " "})


def _run(text, sty=None):
    """一个 OMML 数学 run。sty: None(默认) / p(正体) / b / i / bi。"""
    if not text:
        return ""
    text = text.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    rpr = '<m:rPr><m:sty m:val="%s"/></m:rPr>' % sty if sty and sty != "i" else ""
    if text != text.strip() or "  " in text:
        t = '<m:t xml:space="preserve">%s</m:t>' % _esc(text)
    else:
        t = "<m:t>%s</m:t>" % _esc(text)
    return "<m:r>%s%s</m:r>" % (rpr, t)


def _delim(beg, end, inner):
    pr = ""
    if beg != "(":
        pr += '<m:begChr m:val="%s"/>' % _attr(beg)
    if end != ")":
        pr += '<m:endChr m:val="%s"/>' % _attr(end)
    return "<m:d>%s<m:e>%s</m:e></m:d>" % ("<m:dPr>%s</m:dPr>" % pr if pr else "", inner)


def _is_fence(el, form):
    if _local(el.tag) != "mo":
        return False
    if el.get("fence") == "true":
        return True
    return el.get("form") == form and (el.text or "").strip() in "()[]{}|∥⟨⟩"


def _nary_info(el):
    """若 el 是带上/下标的求和/积分等大型运算符，返回 (字符, sub节点, sup节点)。"""
    name = _local(el.tag)
    if name not in ("msubsup", "msub", "msup", "munderover", "munder", "mover"):
        return None
    kids = list(el)
    if not kids or _local(kids[0].tag) != "mo":
        return None
    ch = (kids[0].text or "").strip()
    if ch not in NARY_CHARS:
        return None
    sub = sup = None
    if name in ("msubsup", "munderover"):
        sub = kids[1] if len(kids) > 1 else None
        sup = kids[2] if len(kids) > 2 else None
    elif name in ("msub", "munder"):
        sub = kids[1] if len(kids) > 1 else None
    else:  # msup / mover
        sup = kids[1] if len(kids) > 1 else None
    return ch, sub, sup


def _build_nary(ch, sub, sup, operand_xml):
    loc = "subSup" if ch in INTEGRAL_CHARS else "undOvr"
    pr = ['<m:chr m:val="%s"/>' % _attr(ch), '<m:limLoc m:val="%s"/>' % loc]
    if sub is None:
        pr.append('<m:subHide m:val="1"/>')
    if sup is None:
        pr.append('<m:supHide m:val="1"/>')
    sub_xml = conv_node(sub) if sub is not None else ""
    sup_xml = conv_node(sup) if sup is not None else ""
    return ("<m:nary><m:naryPr>%s</m:naryPr><m:sub>%s</m:sub><m:sup>%s</m:sup>"
            "<m:e>%s</m:e></m:nary>" % ("".join(pr), sub_xml, sup_xml, operand_xml))


def _is_break_op(el):
    return _local(el.tag) == "mo" and (el.text or "").strip() in BREAK_OPS


def _paren_power(el, children, i):
    """处理 ``(a+b)^2``：latex2mathml 会把上标挂在右括号 ``)`` 上。

    在兄弟节点里向前找到匹配的左括号，把括号内的内容包成 ``m:d`` 再作为
    sSup/sSub/sSubSup 的底，返回 (起始下标, OMML)；找不到时返回 None。
    """
    name = _local(el.tag)
    if name not in ("msup", "msub", "msubsup"):
        return None
    kids = list(el)
    if not kids or _local(kids[0].tag) != "mo":
        return None
    closer = (kids[0].text or "").strip()
    if closer not in ")]}":
        return None
    opener = {")": "(", "]": "[", "}": "{"}[closer]
    depth = 0
    start = None
    for k in range(i - 1, -1, -1):
        c = children[k]
        if _local(c.tag) != "mo":
            continue
        t = (c.text or "").strip()
        if t == closer:
            depth += 1
        elif t == opener:
            if depth == 0:
                start = k
                break
            depth -= 1
    if start is None:
        return None
    inner = conv_sequence(children[start + 1:i])
    base_d = _delim(opener, closer, inner)
    sub = sup = None
    if name in ("msubsup",):
        sub = conv_node(kids[1]) if len(kids) > 1 else ""
        sup = conv_node(kids[2]) if len(kids) > 2 else ""
    elif name == "msub":
        sub = conv_node(kids[1]) if len(kids) > 1 else ""
    else:
        sup = conv_node(kids[1]) if len(kids) > 1 else ""
    if sub is not None and sup is not None:
        xml = "<m:sSubSup><m:e>%s</m:e><m:sub>%s</m:sub><m:sup>%s</m:sup></m:sSubSup>" % (base_d, sub, sup)
    elif sub is not None:
        xml = "<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>" % (base_d, sub)
    else:
        xml = "<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>" % (base_d, sup)
    return start, xml


def conv_sequence(children):
    """顺序转换一组兄弟节点；遇到大运算符时把它后面的兄弟当作被作用对象。"""
    items = []  # (起始下标, OMML)
    i = 0
    n = len(children)
    while i < n:
        el = children[i]
        merged = _paren_power(el, children, i)
        if merged is not None:
            start, xml = merged
            while items and items[-1][0] >= start:
                items.pop()
            items.append((start, xml))
            i += 1
            continue
        # 裸竖线 |x| → 绝对值定界符 m:d（Word 里可自动伸缩，LibreOffice 里也能正确解析）
        if _local(el.tag) == "mo" and (el.text or "").strip() == "|" and el.get("fence") != "true":
            close_at = None
            for k in range(i + 1, n):
                c = children[k]
                if _local(c.tag) == "mo" and (c.text or "").strip() == "|" and c.get("fence") != "true":
                    close_at = k
                    break
            if close_at is not None:
                inner = conv_sequence(children[i + 1:close_at])
                items.append((i, _delim("|", "|", inner)))
                i = close_at + 1
                continue
        info = _nary_info(el)
        if info:
            ch, sub, sup = info
            j = i + 1
            operand = []
            while j < n and not _is_break_op(children[j]):
                operand.append(conv_node(children[j]))
                j += 1
            items.append((i, _build_nary(ch, sub, sup, "".join(operand))))
            i = j
        else:
            items.append((i, conv_node(el)))
            i += 1
    return "".join(xml for _, xml in items)


def _conv_row(el):
    kids = list(el)
    if not kids:
        return ""
    first, last = kids[0], kids[-1]
    # \left( ... \right) 或 \left\{ ... \right.
    if len(kids) >= 2 and _is_fence(first, "prefix") and _is_fence(last, "postfix"):
        beg = (first.text or "").strip()
        end = (last.text or "").strip()
        return _delim(beg, end, conv_sequence(kids[1:-1]))
    # \begin{cases} ... \end{cases}：只有左花括号 + mtable
    if len(kids) >= 2 and _is_fence(first, "prefix") and _local(kids[1].tag) == "mtable":
        rest = kids[1:]
        if len(rest) >= 2 and _is_fence(rest[-1], "postfix"):
            return _delim((first.text or "").strip(), (rest[-1].text or "").strip(),
                          conv_sequence(rest[:-1]))
        return _delim((first.text or "").strip(), "", conv_sequence(rest))
    # ( mtable ) / ( mfrac ) 这种三件套（pmatrix、binom）
    if (len(kids) == 3 and _local(first.tag) == "mo" and _local(last.tag) == "mo"
            and (first.text or "").strip() in "([{" and (last.text or "").strip() in ")]}"):
        return _delim((first.text or "").strip(), (last.text or "").strip(), conv_node(kids[1]))
    return conv_sequence(kids)


def _mi_style(el, text):
    mv = el.get("mathvariant")
    if mv == "normal" or mv == "double-struck":
        return "p"
    if mv == "bold":
        return "b"
    if mv == "bold-italic":
        return "bi"
    if len(text) > 1 and all(ch.isalpha() for ch in text):
        return "p"  # sin, cos, lim 等函数名
    return None


def conv_node(el):
    name = _local(el.tag)
    if name in ("math", "mrow"):
        return _conv_row(el) if name == "mrow" else conv_sequence(list(el))
    if name == "mi":
        text = el.text or ""
        return _run(text, _mi_style(el, text))
    if name in ("mn", "mo"):
        return _run(el.text or "")
    if name == "mtext":
        return _run(el.text or "", "p")
    if name == "mspace":
        return _run(" ")
    if name == "mfenced":
        open_ch = el.get("open", "(")
        close_ch = el.get("close", ")")
        return _delim(open_ch, close_ch, conv_sequence(list(el)))
    if name == "mfrac":
        kids = list(el)
        num = conv_node(kids[0]) if kids else ""
        den = conv_node(kids[1]) if len(kids) > 1 else ""
        no_bar = (el.get("linethickness") or "").strip() in ("0", "0px", "0em", "0pt", "0ex")
        pr = '<m:fPr><m:type m:val="noBar"/></m:fPr>' if no_bar else ""
        return "<m:f>%s<m:num>%s</m:num><m:den>%s</m:den></m:f>" % (pr, num, den)
    if name == "msqrt":
        return ("<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/>"
                "<m:e>%s</m:e></m:rad>" % conv_sequence(list(el)))
    if name == "mroot":
        kids = list(el)
        base = conv_node(kids[0]) if kids else ""
        deg = conv_node(kids[1]) if len(kids) > 1 else ""
        return "<m:rad><m:deg>%s</m:deg><m:e>%s</m:e></m:rad>" % (deg, base)
    if name in ("msup", "msub", "msubsup", "munder", "mover", "munderover"):
        info = _nary_info(el)
        if info:
            # 没有后续操作数时也要输出合法的 nary
            ch, sub, sup = info
            return _build_nary(ch, sub, sup, "")
        kids = list(el)
        base = kids[0] if kids else None
        base_xml = conv_node(base) if base is not None else ""
        sub = sup = None
        if name in ("msubsup", "munderover"):
            sub = kids[1] if len(kids) > 1 else None
            sup = kids[2] if len(kids) > 2 else None
        elif name in ("msub", "munder"):
            sub = kids[1] if len(kids) > 1 else None
        else:
            sup = kids[1] if len(kids) > 1 else None

        base_text = (base.text or "").strip() if base is not None else ""
        is_func_name = (_local(base.tag) == "mo" or _local(base.tag) == "mi") and base_text in FUNC_LIMIT_BASES

        if name in ("mover",) and sup is not None and _local(sup.tag) == "mo":
            over_ch = (sup.text or "").strip()
            if over_ch in ACCENTS:
                kind, ch = ACCENTS[over_ch].split(":", 1)
                return ("<m:acc><m:accPr><m:chr m:val=\"%s\"/></m:accPr><m:e>%s</m:e></m:acc>"
                        % (_attr(ch), base_xml))
            if over_ch in BAR_CHARS:
                return ("<m:bar><m:barPr><m:pos m:val=\"top\"/></m:barPr><m:e>%s</m:e></m:bar>"
                        % base_xml)
        if is_func_name and name in ("msub", "munder") and sub is not None:
            return "<m:limLow><m:e>%s</m:e><m:lim>%s</m:lim></m:limLow>" % (
                _run(base_text, "p"), conv_node(sub))
        if name in ("munder", "mover") and is_func_name and sup is not None:
            return "<m:limUpp><m:e>%s</m:e><m:lim>%s</m:lim></m:limUpp>" % (
                _run(base_text, "p"), conv_node(sup))
        if name in ("munder", "munderover") and is_func_name and sub is not None:
            low = "<m:limLow><m:e>%s</m:e><m:lim>%s</m:lim></m:limLow>" % (
                _run(base_text, "p"), conv_node(sub))
            if sup is None:
                return low
            return "<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>" % (low, conv_node(sup))
        if sub is not None and sup is not None:
            return "<m:sSubSup><m:e>%s</m:e><m:sub>%s</m:sub><m:sup>%s</m:sup></m:sSubSup>" % (
                base_xml, conv_node(sub), conv_node(sup))
        if sub is not None:
            return "<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>" % (base_xml, conv_node(sub))
        if sup is not None:
            return "<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>" % (base_xml, conv_node(sup))
        return base_xml
    if name == "mtable":
        rows = []
        for mtr in list(el):
            if _local(mtr.tag) != "mtr":
                continue
            cells = "".join("<m:e>%s</m:e>" % conv_node(mtd) for mtd in list(mtr))
            rows.append("<m:mr>%s</m:mr>" % cells)
        return "<m:m>%s</m:m>" % "".join(rows)
    if name == "mstyle":
        # \displaystyle 等只影响排版，直接展开子节点
        return conv_sequence(list(el))
    if name in ("semantics",):
        kids = list(el)
        return conv_node(kids[0]) if kids else ""
    if name in ("annotation", "annotation-xml"):
        return ""
    if name in ("mphantom", "menclose", "mpadded", "merror"):
        return conv_sequence(list(el))
    # 未知标签：若有子节点就展开，否则当文本
    kids = list(el)
    if kids:
        return conv_sequence(kids)
    return _run(el.text or "")


def mathml_to_omml_inner(mathml_text):
    """把 MathML 字符串转为 OMML 片段（m:r / m:f / ... 的串联，不含 m:oMath 外壳）。"""
    import xml.etree.ElementTree as ET

    root = ET.fromstring(mathml_text)
    return conv_node(root)


def latex_to_omml(tex, display=False):
    """LaTeX 公式 → 完整 OMML 元素字符串。

    display=False: ``<m:oMath>...</m:oMath>``（可嵌入段落）
    display=True:  ``<m:oMathPara>...</m:oMathPara>``（独占一段）
    解析失败抛 ValueError（调用方负责回退为普通文本）。
    """
    from latex2mathml.converter import convert as _l2m

    tex = (tex or "").strip()
    if not tex:
        return ""
    try:
        mathml = _l2m(tex)
        inner = mathml_to_omml_inner(mathml)
    except Exception as e:  # latex2mathml 对部分命令会抛各种异常
        raise ValueError("无法解析 LaTeX 公式: %s (%s)" % (tex[:80], e))
    if not inner:
        raise ValueError("公式为空: %s" % tex[:80])
    if display:
        return "<m:oMathPara><m:oMath>%s</m:oMath></m:oMathPara>" % inner
    return "<m:oMath>%s</m:oMath>" % inner