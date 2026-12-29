import base64
import os
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from omml_md import convert, convert_file

DEMO = os.path.join(ROOT, "examples", "demo.md")
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def doc_xml(md, **kwargs):
    import io
    data = convert(md, **kwargs)
    zf = zipfile.ZipFile(io.BytesIO(data))
    return zf.read("word/document.xml").decode("utf-8"), zf, data


def _omml_root(xml):
    body = xml.split("<w:body>", 1)[1].rsplit("</w:body>", 1)[0]
    return ET.fromstring('<root xmlns:m="%s" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">%s</root>' % (M_NS, body))


def test_fraction_is_native_omml():
    xml, _, _ = doc_xml("$$\\dfrac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}$$\n")
    assert "<m:oMathPara>" in xml
    assert "<m:f>" in xml and "<m:num>" in xml and "<m:den>" in xml
    assert "<m:rad>" in xml and "<m:degHide" in xml
    root = _omml_root(xml)
    fracs = root.findall(".//{%s}f" % M_NS)
    assert len(fracs) == 1
    num_text = "".join(fracs[0].find("{%s}num" % M_NS).itertext())
    den_text = "".join(fracs[0].find("{%s}den" % M_NS).itertext())
    assert "b" in num_text and "2" in num_text  # 分子 -b ± √(b²-4ac)
    assert den_text == "2a"  # 分母 2a（不是线性斜杠）


def test_inline_math_keeps_surrounding_text():
    xml, _, _ = doc_xml("面积 $S = \\frac{1}{2}ah$，其中 $a$ 为底。\n")
    assert "面积" in xml and "其中" in xml
    assert "<m:oMath><m:r>" in xml
    assert xml.count("<m:oMath>") == 2
    assert "<m:oMathPara>" not in xml


def test_parenthesized_power_wraps_delimiter():
    xml, _, _ = doc_xml("$(a \\pm b)^2 = a^2 \\pm 2ab + b^2$\n")
    # 上标底是包好的括号 m:d，而不是孤零零的右括号
    assert "<m:sSup><m:e><m:d>" in xml
    assert "<m:sup><m:r><m:t>2</m:t></m:r></m:sup>" in xml


def test_abs_value_becomes_delimiter():
    xml, _, _ = doc_xml("$|x| \\le 1$\n")
    assert '<m:begChr m:val="|"/><m:endChr m:val="|"/>' in xml


def test_math_structures():
    xml, _, _ = doc_xml(
        "$$\\sum_{k=1}^{n} \\frac{1}{k(k+1)} = 1 - \\frac{1}{n+1}$$\n\n"
        "$\\lim_{x \\to 0} \\frac{\\sin x}{x}$\n\n"
        "$\\begin{cases} x+1, & x>0 \\\\ -x, & x\\le 0 \\end{cases}$\n\n"
        "$\\begin{pmatrix} 1 & 2 \\\\ 3 & 4 \\end{pmatrix}$\n\n"
        "$\\vec{a} + \\overline{AB} + \\sqrt[3]{8}$\n"
    )
    assert "<m:nary>" in xml and '<m:chr m:val="∑"/>' in xml and 'm:limLoc m:val="undOvr"' in xml
    assert "<m:limLow>" in xml
    assert "<m:m>" in xml and xml.count("<m:mr>") >= 3
    assert '<m:begChr m:val="{"/><m:endChr m:val=""/>' in xml
    assert "<m:acc>" in xml and "<m:bar>" in xml
    assert "<m:rad><m:deg>" in xml  # 立方根带次数


def test_trailing_equals_is_moved_out_of_math_zone():
    xml, _, _ = doc_xml("计算：$1 + 2 =$ ________\n")
    # 数学区里不再有悬空的等号，等号回到正文
    math_part = xml.split("<m:oMath>")[1].split("</m:oMath>")[0]
    assert "<m:t>=</m:t>" not in math_part
    assert "<w:t>=</w:t>" in xml


def test_markdown_blocks_and_styles():
    md = (
        "# 标题\n\n"
        "## 二级标题\n\n"
        "**粗体** 和 *斜体* 和 ~~删除~~ 和 `code`\n\n"
        "- 列表项一\n"
        "- 列表项二 $x^2$\n\n"
        "1. 第一\n2. 第二\n\n"
        "> 引用内容\n\n"
        "```python\nprint('hi')\n```\n\n"
        "| 左 | 中 | 右 |\n|:---|:---:|---:|\n| a | $x$ | 1 |\n\n"
        "---\n\n"
        "[链接](https://example.com)\n"
    )
    xml, zf, _ = doc_xml(md)
    assert '<w:pStyle w:val="Heading1"/>' in xml and '<w:pStyle w:val="Heading2"/>' in xml
    assert "<w:b/>" in xml and "<w:i/>" in xml and "<w:strike/>" in xml
    assert "<w:tbl>" in xml and '<w:jc w:val="center"/>' in xml and '<w:jc w:val="right"/>' in xml
    assert '<w:pStyle w:val="Quote"/>' in xml
    assert '<w:pStyle w:val="Code"/>' in xml and "print('hi')" in xml
    assert 'w:fill="F2F2F2"' in xml  # 行内代码底色
    rels = zf.read("word/_rels/document.xml.rels").decode("utf-8")
    assert "https://example.com" in rels and 'TargetMode="External"' in rels
    assert '<w:hyperlink r:id=' in xml


def test_image_embedding(tmp_path):
    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
    (tmp_path / "dot.png").write_bytes(png)
    md = "# 图\n\n![一个像素](dot.png)\n"
    data = convert(md, base_dir=str(tmp_path))
    with zipfile.ZipFile(__import__("io").BytesIO(data)) as zf:
        assert "word/media/image1.png" in zf.namelist()
        assert zf.read("word/media/image1.png") == png
        xml = zf.read("word/document.xml").decode("utf-8")
        assert "<w:drawing>" in xml and 'r:embed="rId' in xml
        rels = zf.read("word/_rels/document.xml.rels").decode("utf-8")
        assert "media/image1.png" in rels and "/image" in rels
        # 1x1 图片按 96dpi 映射为 9525 EMU
        assert 'cx="9525" cy="9525"' in xml


def test_missing_image_is_graceful():
    with pytest.warns(Warning):
        xml, _, _ = doc_xml("![缺失](nope.png)\n")
    assert "图片：缺失" in xml


def test_bad_formula_falls_back_to_text():
    with pytest.warns(Warning):
        xml, _, _ = doc_xml("坏公式 $\\frac{1}{$ 结束\n")
    assert "\\frac{1}{" in xml
    assert "<m:oMath>" not in xml


def test_demo_document_is_valid_package(tmp_path):
    data = convert_file(DEMO, str(tmp_path / "demo.docx"))
    with zipfile.ZipFile(data) as zf:
        names = set(zf.namelist())
        for required in ("[Content_Types].xml", "_rels/.rels", "word/document.xml",
                         "word/styles.xml", "word/settings.xml",
                         "word/_rels/document.xml.rels", "docProps/core.xml"):
            assert required in names
        for name in names:
            if name.endswith((".xml", ".rels")):
                ET.fromstring(zf.read(name))
        xml = zf.read("word/document.xml").decode("utf-8")
        assert xml.count("<m:oMath>") > 10
        assert "<m:f>" in xml and "<m:nary>" in xml and "<w:tbl>" in xml
        assert "二次函数" in xml


@pytest.mark.skipif(shutil.which("soffice") is None, reason="需要 LibreOffice 验证渲染")
def test_libreoffice_can_render(tmp_path):
    out = tmp_path / "demo.docx"
    convert_file(DEMO, str(out))
    r = subprocess.run(["soffice", "--headless", "--convert-to", "pdf", str(out),
                        "--outdir", str(tmp_path)],
                       capture_output=True, text=True, timeout=180)
    pdf = tmp_path / "demo.pdf"
    assert pdf.exists(), r.stderr
    assert pdf.read_bytes()[:4] == b"%PDF"


def test_cli(tmp_path):
    out = tmp_path / "demo.docx"
    env = dict(os.environ, PYTHONPATH=ROOT)
    r = subprocess.run([sys.executable, "-m", "omml_md", DEMO, "-o", str(out)],
                       capture_output=True, text=True, env=env)
    assert r.returncode == 0, r.stderr
    assert out.exists() and out.read_bytes()[:2] == b"PK"
    assert "已生成" in r.stdout

    r2 = subprocess.run([sys.executable, "-m", "omml_md", "no_such_file.md"],
                        capture_output=True, text=True, env=env)
    assert r2.returncode == 2