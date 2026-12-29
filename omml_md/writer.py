# -*- coding: utf-8 -*-
"""极简 DOCX 生成器：只依赖标准库，直接拼 OOXML 并打包为 .docx。

负责段落、标题样式、表格、超链接、图片与页面设置；公式由 :mod:`omml_md.omml`
生成后作为 ``<m:oMath>`` 嵌入段落。
"""
from __future__ import annotations

import datetime
import io
import os
import struct
import zipfile
from xml.sax.saxutils import escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAX_IMAGE_WIDTH_EMU = 14 * 360000  # 14 cm
EMU_PER_PIXEL = 9525  # 96 dpi


def _x(text):
    return escape(text or "")


def _xa(text):
    return escape(text or "", {'"': "&quot;", "\n": " ", "\r": " ", "\t": " "})


CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Default Extension="jpeg" ContentType="image/jpeg"/>
<Default Extension="jpg" ContentType="image/jpeg"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""

SETTINGS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:settings xmlns:w="%s" xmlns:m="%s">'
    '<w:zoom w:percent="100"/><w:defaultTabStop w:val="420"/>'
    '<w:characterSpacingControl w:val="compressPunctuation"/>'
    '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
    '<m:mathPr><m:mathFont m:val="Cambria Math"/><m:brkBin m:val="before"/><m:brkBinSub m:val="--"/>'
    '<m:smallFrac m:val="0"/><m:dispDef/><m:lMargin m:val="0"/><m:rMargin m:val="0"/>'
    '<m:defJc m:val="centerGroup"/><m:wrapIndent m:val="1440"/>'
    '<m:intLim m:val="subSup"/><m:naryLim m:val="undOvr"/></m:mathPr>'
    '</w:settings>'
) % (W_NS, M_NS)


def _heading_style(level, size_half_pt, before, after, align=None, color=None):
    ppr = "<w:keepNext/>"
    if align:
        ppr += '<w:jc w:val="%s"/>' % align
    ppr += '<w:spacing w:before="%d" w:after="%d" w:line="300" w:lineRule="auto"/>' % (before, after)
    ppr += '<w:outlineLvl w:val="%d"/>' % (level - 1)
    rpr = ('<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/>'
           '<w:b/><w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size_half_pt, size_half_pt))
    if color:
        rpr += '<w:color w:val="%s"/>' % color
    return ('<w:style w:type="paragraph" w:styleId="Heading%d"><w:name w:val="heading %d"/>'
            '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'
            '<w:pPr>%s</w:pPr><w:rPr>%s</w:rPr></w:style>' % (level, level, ppr, rpr))


STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:styles xmlns:w="%s">'
    '<w:docDefaults>'
    '<w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>'
    '<w:sz w:val="21"/><w:szCs w:val="21"/>'
    '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>'
    '</w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr></w:pPrDefault>'
    '</w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    + _heading_style(1, 32, 80, 240, align="center")
    + _heading_style(2, 30, 240, 120)
    + _heading_style(3, 28, 200, 100)
    + _heading_style(4, 24, 160, 80)
    + _heading_style(5, 22, 140, 60)
    + _heading_style(6, 21, 120, 60, color="404040")
    + '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/>'
      '<w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="BFBFBF"/></w:pBdr>'
      '<w:shd w:val="clear" w:color="auto" w:fill="F7F7F7"/>'
      '<w:spacing w:before="60" w:after="120" w:line="320" w:lineRule="auto"/>'
      '<w:ind w:left="360" w:right="240"/><w:jc w:val="left"/></w:pPr>'
      '<w:rPr><w:color w:val="595959"/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/>'
      '<w:pPr><w:shd w:val="clear" w:color="auto" w:fill="F4F4F4"/>'
      '<w:spacing w:before="60" w:after="120" w:line="260" w:lineRule="auto"/>'
      '<w:ind w:left="200"/><w:jc w:val="left"/></w:pPr>'
      '<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="等线" w:cs="Consolas"/>'
      '<w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="TableText"><w:name w:val="TableText"/><w:basedOn w:val="Normal"/>'
      '<w:pPr><w:spacing w:before="20" w:after="20" w:line="260" w:lineRule="auto"/><w:jc w:val="left"/></w:pPr>'
      '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
    + '</w:styles>'
) % W_NS


def _image_info(data):
    """返回 (ext, width_px, height_px)；无法识别返回 None。"""
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        w, h = struct.unpack(">II", data[16:24])
        return "png", w, h
    if data[:2] == b"\xff\xd8":
        i = 2
        n = len(data)
        while i + 4 <= n:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            seg_len = struct.unpack(">H", data[i + 2:i + 4])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                          0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return "jpeg", w, h
            i += 2 + seg_len
    return None


class DocxBuilder:
    """收集文档内容并打包成 .docx。"""

    def __init__(self, title="", author=""):
        self.title = title or ""
        self.author = author or "omml-md"
        self.base_dir = os.getcwd()
        self._body = []
        self._extra_rels = []      # (rId, type_suffix, target, external)
        self._images = []          # (media_name, bytes)
        self._next_rid = 10
        self._next_docpr = 1

    # ---------- 基础 run ----------

    def run(self, text, bold=False, italic=False, strike=False, code=False,
            underline=False, color=None, size=None, link=False, font=None):
        if text is None or text == "":
            return ""
        text = text.replace("\t", "    ")
        rpr = []
        if code:
            rpr.append('<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="等线" w:cs="Consolas"/>')
        elif font:
            rpr.append('<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>' % (_xa(font), _xa(font), _xa(font)))
        if bold:
            rpr.append("<w:b/>")
        if italic:
            rpr.append("<w:i/>")
        if strike:
            rpr.append("<w:strike/>")
        if underline or link:
            rpr.append('<w:u w:val="single"/>')
        if color or link:
            rpr.append('<w:color w:val="%s"/>' % (color or "0563C1"))
        if code:
            rpr.append('<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>')
        if size:
            rpr.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size, size))
        rpr_xml = "<w:rPr>%s</w:rPr>" % "".join(rpr) if rpr else ""
        if text.startswith(" ") or text.endswith(" ") or "  " in text or text.startswith("\u3000"):
            t = '<w:t xml:space="preserve">%s</w:t>' % _x(text)
        else:
            t = "<w:t>%s</w:t>" % _x(text)
        return "<w:r>%s%s</w:r>" % (rpr_xml, t)

    # ---------- 块级 ----------

    def add_paragraph(self, inner, style=None, align=None, indent_left=None, hanging=None,
                      first_line=None, spacing_before=None, spacing_after=None,
                      line=None, border_bottom=False, keep_next=False, shading=None):
        ppr = []
        if style:
            ppr.append('<w:pStyle w:val="%s"/>' % style)
        if keep_next:
            ppr.append("<w:keepNext/>")
        if border_bottom:
            ppr.append('<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="A6A6A6"/></w:pBdr>')
        if shading:
            ppr.append('<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % shading)
        sp = []
        if spacing_before is not None:
            sp.append('w:before="%d"' % spacing_before)
        if spacing_after is not None:
            sp.append('w:after="%d"' % spacing_after)
        if line is not None:
            sp.append('w:line="%d" w:lineRule="auto"' % line)
        if sp:
            ppr.append("<w:spacing %s/>" % " ".join(sp))
        if indent_left is not None:
            ind = 'w:left="%d"' % indent_left
            if hanging is not None:
                ind += ' w:hanging="%d"' % hanging
            if first_line is not None:
                ind += ' w:firstLine="%d"' % first_line
            ppr.append("<w:ind %s/>" % ind)
        if align:
            ppr.append('<w:jc w:val="%s"/>' % align)
        ppr_xml = "<w:pPr>%s</w:pPr>" % "".join(ppr) if ppr else ""
        self._body.append("<w:p>%s%s</w:p>" % (ppr_xml, inner))

    def add_math_paragraph(self, omml_para):
        """独占一段的显示公式（已含 m:oMathPara），居中。"""
        self._body.append(
            '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="60" w:after="100" w:line="300" w:lineRule="auto"/></w:pPr>%s</w:p>'
            % omml_para)

    def add_table(self, rows, aligns, header=True):
        ncols = max(len(r) for r in rows) if rows else 0
        if ncols == 0:
            return
        total_w = 8306  # A4 内容宽度（twips 近似）
        col_w = total_w // ncols
        grid = "".join('<w:gridCol w:w="%d"/>' % col_w for _ in range(ncols))
        out = ['<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>'
               '<w:tblBorders>'
               '<w:top w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
               '<w:left w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
               '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
               '<w:right w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
               '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>'
               '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>'
               '</w:tblBorders>'
               '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
               '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'
               '</w:tblPr><w:tblGrid>%s</w:tblGrid>' % grid]
        for ri, row in enumerate(rows):
            is_head = header and ri == 0
            trpr = "<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" if is_head else "<w:trPr><w:cantSplit/></w:trPr>"
            cells = []
            for ci in range(ncols):
                text = row[ci] if ci < len(row) else ""
                al = aligns[ci] if ci < len(aligns) else "left"
                fill = '<w:shd w:val="clear" w:color="auto" w:fill="EDEDED"/>' if is_head else ""
                inner = self.render_inline(text, bold=is_head)
                cells.append(
                    '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s<w:vAlign w:val="center"/></w:tcPr>'
                    '<w:p><w:pPr><w:pStyle w:val="TableText"/><w:jc w:val="%s"/></w:pPr>%s</w:p></w:tc>'
                    % (col_w, fill, al, inner))
            out.append("<w:tr>%s%s</w:tr>" % (trpr, "".join(cells)))
        out.append("</w:tbl>")
        # 表格后补一个很小的空段落，避免两个表格粘连
        self._body.append("".join(out))
        self._body.append('<w:p><w:pPr><w:spacing w:after="40" w:line="240" w:lineRule="auto"/></w:pPr></w:p>')

    # ---------- 超链接 / 图片 ----------

    def _new_rid(self):
        rid = "rId%d" % self._next_rid
        self._next_rid += 1
        return rid

    def add_hyperlink(self, inner, url):
        rid = self._new_rid()
        self._extra_rels.append((rid, "hyperlink", url, True))
        return '<w:hyperlink r:id="%s" w:history="1">%s</w:hyperlink>' % (rid, inner)

    def add_image(self, src, alt=""):
        path = src
        if not os.path.isabs(path):
            path = os.path.join(self.base_dir, path)
        try:
            with open(path, "rb") as f:
                data = f.read()
        except OSError:
            return None
        info = _image_info(data)
        if info is None:
            return None
        ext, w_px, h_px = info
        if w_px <= 0 or h_px <= 0:
            return None
        cx = min(MAX_IMAGE_WIDTH_EMU, w_px * EMU_PER_PIXEL)
        cy = int(cx * h_px / w_px)
        idx = len(self._images) + 1
        media_name = "image%d.%s" % (idx, ext)
        rid = self._new_rid()
        self._images.append((media_name, data))
        self._extra_rels.append((rid, "image", "media/" + media_name, False))
        docpr = self._next_docpr
        self._next_docpr += 1
        return (
            '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
            '<wp:extent cx="%d" cy="%d"/><wp:docPr id="%d" name="Picture %d"/>'
            '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
            '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
            % (cx, cy, docpr, docpr, _xa(os.path.basename(path)), rid, cx, cy))

    # ---------- 行内渲染（供表格/段落共用，由 markdown 模块注入） ----------

    def render_inline(self, text, **kwargs):
        from .markdown import render_inline as _ri
        return _ri(text, self, **kwargs)

    # ---------- 打包 ----------

    def build(self):
        body = "".join(self._body)
        sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
                '<w:pgMar w:top="1440" w:right="1418" w:bottom="1440" w:left="1418" '
                'w:header="851" w:footer="992" w:gutter="0"/>'
                '<w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>')
        document = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<w:document xmlns:w="%s" xmlns:r="%s" xmlns:m="%s" xmlns:wp="%s" xmlns:a="%s" xmlns:pic="%s">'
            '<w:body>%s%s</w:body></w:document>'
            % (W_NS, R_NS, M_NS, WP_NS, A_NS, PIC_NS, body, sect)
        )

        rels = [
            '<Relationship Id="rId1" Type="%s/styles" Target="styles.xml"/>' % REL_TYPE,
            '<Relationship Id="rId2" Type="%s/settings" Target="settings.xml"/>' % REL_TYPE,
        ]
        for rid, suffix, target, external in self._extra_rels:
            rels.append('<Relationship Id="%s" Type="%s/%s" Target="%s"%s/>'
                        % (rid, REL_TYPE, suffix, _xa(target),
                           ' TargetMode="External"' if external else ""))
        document_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
            % "".join(rels))

        now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        core = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:title>%s</dc:title><dc:creator>%s</dc:creator><cp:lastModifiedBy>%s</cp:lastModifiedBy>'
            '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
            '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>'
            '</cp:coreProperties>' % (_x(self.title), _x(self.author), _x(self.author), now, now))
        app = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<Application>omml-md</Application></Properties>')

        parts = {
            "[Content_Types].xml": CONTENT_TYPES,
            "_rels/.rels": ROOT_RELS,
            "docProps/core.xml": core,
            "docProps/app.xml": app,
            "word/document.xml": document,
            "word/styles.xml": STYLES_XML,
            "word/settings.xml": SETTINGS_XML,
            "word/_rels/document.xml.rels": document_rels,
        }
        for i, (media_name, data) in enumerate(self._images, 1):
            parts["word/media/" + media_name] = data

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, content in parts.items():
                zi = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = 0o600 << 16
                if isinstance(content, str):
                    content = content.encode("utf-8")
                zf.writestr(zi, content)
        return buf.getvalue()