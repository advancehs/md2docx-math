---
name: md2docx-math
description: 把含数学公式的 markdown 转成 docx（Word）文件，公式正确渲染为 Word 原生公式对象。当用户要把 markdown/md 转 docx、转 word、转 Word 文档，尤其是含 LaTeX 数学公式（如 \\(...\\)、$...$、$$...$$、\\alpha、\\frac、\\sum、\\int）时，或者用户抱怨 pandoc 转 docx 后公式乱码、公式显示成源码、行内公式丢失时，必须使用本 skill。比 pandoc 直接转更可靠——pandoc 不转换行内 \\(...\\) 公式会导致 LaTeX 源码裸露成乱码，本 skill 用 latex2mathml + MML2OMML.XSL 把所有公式（行内+块级）都生成正确的 OMML 公式对象。
---

# md2docx-math：含公式的 markdown → docx

把 markdown 转成 docx，**所有数学公式（行内 `\(...\)`、`$...$` 和块级 `$$...$$`、`\[...\]`）都转成 Word 原生 OMML 公式对象**，在 Word/WPS 里正确渲染、可编辑。

## 为什么不直接用 pandoc

pandoc 把 markdown 转 docx 时，只转换块级公式 `$$...$$`，**行内 `\(...\)` 和 `$...$` 公式完全不转换**——反斜杠被吞、LaTeX 源码（如 `C^j_n`、`\alpha`）裸露在括号里或消失。结果就是满篇乱码。

本 skill 改用 **LaTeX → MathML（latex2mathml）→ OMML（Microsoft 官方 MML2OMML.XSL）** 的链路，所有公式都生成正确的 Word 公式对象，行内公式也能正常显示。

## 何时用本 skill

- 用户要把任何 `.md` 文件转成 `.docx`
- markdown 里有数学公式（哪怕只有几个行内公式）
- 用户说"pandoc 转出来公式是乱码""md 转 word 公式显示不对"

如果 markdown **完全没有公式**，pandoc 就够用，不必用本 skill。

## 怎么用

### 1. 确认依赖

需要 Python 环境（用户默认用 `D:\ProgramData\anaconda3\envs\demo\python.exe`）装了：
- `latex2mathml`、`lxml`、`python-docx`
- Microsoft Office/Word（提供 `MML2OMML.XSL`，脚本会自动定位）

缺包时直接装：`<python> -m pip install latex2mathml lxml python-docx`

### 2. 调用脚本

```bash
<python> "C:/Users/hs/.agents/skills/md2docx-math/scripts/md2docx.py" 输入.md 输出.docx
```

可选参数（覆盖默认样式）：

| 参数 | 默认 | 说明 |
|---|---|---|
| `--body-font` | 宋体 | 正文中文字体 |
| `--heading-font` | 黑体 | 标题字体 |
| `--body-size` | 12 | 正文字号 pt |
| `--xslt` | 自动定位 | MML2OMML.XSL 路径 |

示例（用楷体、11pt）：

```bash
<python> "C:/Users/hs/.agents/skills/md2docx-math/scripts/md2docx.py" 讲义.md 讲义.docx --body-font 楷体 --body-size 11
```

### 3. 验证输出

脚本运行后报告块级公式成功/失败数。生成 docx 后，用 python-docx 抽查：

```python
from docx import Document
from docx.oxml.ns import qn
d = Document('输出.docx')
print('公式对象数:', len(d.element.findall('.//'+qn('m:oMath'))))   # 应 > 0
bare = sum(1 for p in d.paragraphs if any(k in p.text for k in ['^{','_{','alpha','frac']))
print('裸露LaTeX段落:', bare)   # 应为 0
```

**关键判据：裸露 LaTeX 段落数必须为 0。** 若 > 0，说明仍有公式没转成 OMML，回到脚本看报错。

## 支持的 markdown 元素

标题（`#`~`######`）、段落、**粗体**、行内/块级公式、表格（`|...|`）、有序/无序列表、引用框（`>`）、代码块（` ``` `）。中文 `\text{...}` 在公式里能正确保留。

## 常见问题

- **找不到 MML2OMML.XSL**：说明没装 Office，或装在非标准路径。用 `--xslt` 显式指定（通常在 `.../Microsoft Office/root/Office16/MML2OMML.XSL`）。
- **个别复杂公式转换失败**：脚本会在该位置插入 `[公式转换失败: ...]` 标记。这种通常是该公式用了 latex2mathml 不认的罕见宏（如某些自定义命令），手动把该宏改成标准 LaTeX 后重跑。
- **WPS 打开公式仍异常**：WPS 对 OMML 兼容性不如 Microsoft Word。优先用 Microsoft Word 打开验证。
