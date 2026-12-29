[![CI](https://github.com/fvhuu/omml-md/actions/workflows/ci.yml/badge.svg)](https://github.com/fvhuu/omml-md/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.9%2B-blue.svg)](https://www.python.org/)

# omml-md

**把带 LaTeX 公式的 Markdown 转成 Word（.docx），公式是 Word 原生 OMML——可编辑、可缩放、可打印，不是截图也不是 Unicode 拼字。**

- 不需要安装 Word、Pandoc 或 LaTeX；一个 Python 包 + 一个依赖（`latex2mathml`）就能跑
- `$...$` / `\(...\)` 行内公式、`$$...$$` / `\[...\]` 显示公式 → Word 公式编辑器里的真公式
- 分式是上下结构（`m:f`），根号、上下标、求和/积分、极限、矩阵、分段函数、向量、绝对值全都映射到对应的 OMML 结构
- 自带中文排版：A4 页面、宋体/Times New Roman 正文、黑体标题、1.5 倍行距，打开就能打印
- 支持标题、粗体/斜体/删除线、行内代码、代码块、引用、列表、表格、链接、本地 PNG/JPEG 图片

适合：老师出练习卷/讲义、学生写数学小论文、任何想把 Markdown 数学笔记变成 Word 文档的人。

## 安装

需要 Python 3.9+。

```bash
pip install git+https://github.com/fvhuu/omml-md

# 或者克隆后开发模式安装
git clone https://github.com/fvhuu/omml-md
cd omml-md
pip install -e .
```

## 用法

```bash
omml-md 练习卷.md                 # 生成 练习卷.docx
omml-md 练习卷.md -o 初三数学.docx  # 指定输出路径
omml-md - -o out.docx             # 从标准输入读取
```

也可以用 Python API：

```python
from omml_md import convert, convert_file

data = convert("# 标题\n\n$\\frac{1}{2} + \\frac{1}{3} = \\frac{5}{6}$\n")   # -> bytes
convert_file("练习卷.md", "练习卷.docx")
```

输入示例见 [`examples/demo.md`](examples/demo.md)（一份带公式、表格、分段函数的练习卷）。

## 支持的 Markdown

| 语法 | 效果 |
|---|---|
| `#` ~ `######` | 一级（居中）~ 六级标题，黑体 |
| `**粗体**` `*斜体*` `~~删除线~~` `` `行内代码` `` | 对应字符格式 |
| `-` / `1.` 列表（可缩进两级） | 项目符号 / 编号段落，悬挂缩进 |
| `>` 引用块 | 灰色引用样式（左侧竖线） |
| ```` ``` ```` 代码块 | 浅灰底等宽字体 |
| `---` | 分隔线 |
| `\| 表格 \|`（含对齐行 `:---:`） | Word 表格，支持左/中/右对齐 |
| `[文字](https://...)` | 超链接 |
| `![说明](本地.png)` | 嵌入本地 PNG/JPEG（最大宽 14cm，按比例缩放） |
| `$...$` / `\(...\)` | 行内公式 |
| `$$...$$` / `\[...\]` | 居中显示公式（独占一段） |

反斜杠可转义 `\*`、`\_`、`\$` 等符号；段落内的换行会转成 Word 的软换行。

## LaTeX → OMML 映射

| LaTeX | OMML 结构 |
|---|---|
| `\frac{a}{b}` `\dfrac` `\tfrac` | `m:f`（分子 `m:num` / 分母 `m:den`） |
| `\sqrt{x}` `\sqrt[3]{x}` | `m:rad` |
| `x^2` `a_i` `x_i^2` | `m:sSup` / `m:sSub` / `m:sSubSup` |
| `(a+b)^2` | 括号内容包成 `m:d` 再作底，不会把上标挂在右括号上 |
| `\sum_{i=1}^n` `\int_0^1` `\prod` `\bigcup` … | `m:nary`（求和/积分等，自动收集被作用项） |
| `\lim_{x \to 0}` `\max` `\min` … | `m:limLow` / `m:limUpp` |
| `\begin{pmatrix}` `bmatrix` `vmatrix` 等 | `m:m`（矩阵），被括号包成 `m:d` |
| `\begin{cases} ... \end{cases}` | 左花括号 `m:d` + 矩阵 `m:m` |
| `\left( ... \right)` `\left\{ ... \right.` | `m:d`（可伸缩定界符） |
| `\|x\|` | `m:d`（绝对值竖线） |
| `\vec{a}` `\overrightarrow{AB}` `\hat{x}` `\tilde{x}` | `m:acc` 重音 |
| `\overline{AB}` `\bar{x}` | `m:bar` |
| `\text{面积}` | 正体文本 run |
| 希腊字母、`\le` `\ge` `\ne` `\pm` `\times` `\div` `\angle` `\triangle` `\because` `\therefore` `\cong` … | 对应 Unicode 数学符号 |

公式末尾如果悬空一个 `=` / `<` / `>`（如 `$1+2=$ ______`），会把它放回正文文本，避免部分软件把悬空等号显示成占位符。

LaTeX 解析交给 [latex2mathml](https://github.com/roniemartinez/latex2mathml)，常规高中数学公式都能解析；解析失败时会在终端给出警告并把原公式保留为普通文本，不会让整篇文档失败。

**已知限制**：不支持 `\begin{align}` / `\begin{eqnarray}` 多行对齐环境（请拆成多个 `$$...$$` 或使用 `cases`/矩阵）；不支持自定义宏 `\newcommand`、`\label`/`\eqref` 交叉引用与编号；图片仅支持本地 PNG/JPEG（不下载网络图片）。

## 兼容性说明

- **Microsoft Word / WPS**：原生支持 OMML，公式可双击编辑。
- **LibreOffice**：可用（已用 LibreOffice 无头模式渲染成 PDF 校验过整页排版），但它导入 OMML 时走自己的公式引擎，个别定界符/矩阵的字距与 Word 略有差异，属正常现象。
- 生成过程不联网，输出的 zip 时间戳固定，同一输入得到字节级相同的 `.docx`。

## 开发与测试

```bash
pip install -e . pytest
pytest -q       # 13 项测试：OMML 结构断言、Markdown 块级渲染、图片嵌入、错误回退、CLI、LibreOffice 渲染
```

```
omml-md/
├── omml_md/
│   ├── omml.py       # LaTeX → MathML → OMML 转换器（纯字符串拼装）
│   ├── writer.py     # 极简 DOCX 生成器（OOXML 打包、样式、表格、图片）
│   ├── markdown.py   # Markdown 块级 / 行内解析
│   └── cli.py        # 命令行入口
├── examples/demo.md  # 可直接转换的示例试卷
└── tests/test_omml_md.py
```

## 相关项目

- [geogebra-ggb-generator](https://github.com/fvhuu/geogebra-ggb-generator)：用代码生成 GeoGebra `.ggb` 文件
- [geogebra-ggb-mcp](https://github.com/fvhuu/geogebra-ggb-generator/tree/main/mcp)：同款生成器的 MCP 服务器版（位于 geogebra-ggb-generator 的 mcp/ 目录）

## License

[MIT](LICENSE)