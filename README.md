# md2docx-math

**Convert Markdown with mathematical formulas into Word `.docx` files, rendering every formula (inline + block) as a native Word OMML equation object.**

把含数学公式的 Markdown 转成 `.docx`,所有公式(行内 + 块级)都转成 Word 原生 OMML 公式对象,在 Word / WPS 中正确渲染、可编辑。

---

## Why not just use pandoc? / 为什么不用 pandoc?

When pandoc converts Markdown → DOCX, it only converts **block-level** formulas (`$$...$$`). Inline `\(...\)` and `$...$` formulas are **not converted at all** — the LaTeX source (e.g. `C^j_n`, `\alpha`) leaks out as raw text or disappears, leaving the document full of garbled characters.

This skill uses the pipeline **LaTeX → MathML ([latex2mathml](https://pypi.org/project/latex2mathml/)) → OMML (Microsoft's official `MML2OMML.XSL`)**, so **every** formula (inline `\(...\)`, `$...$` and block `$$...$$`, `\[...\]`) becomes a correct Word equation object. Inline formulas render properly too.

| | pandoc | **md2docx-math** |
|---|---|---|
| Block `$$...$$` | ✅ | ✅ |
| Inline `\(...\)` | ❌ source leaks | ✅ |
| Inline `$...$` | ❌ source leaks | ✅ |

---

## When to use / 何时使用

- Converting any `.md` file to `.docx`.
- The Markdown contains math formulas (even just a few inline ones).
- Someone reports "pandoc produced garbled formulas" / "md→word 公式显示不对".

If the Markdown has **no formulas at all**, plain pandoc is enough — this skill is unnecessary.

---

## Installation / 安装

### Requirements

- Python 3.8+
- Packages: `latex2mathml`, `lxml`, `python-docx`
- Microsoft Office / Word (provides `MML2OMML.XSL`, auto-located by the script)

```bash
pip install latex2mathml lxml python-docx
```

### As a Claude Code / Codex skill

Copy (or symlink) this folder into your skills directory, e.g. `~/.agents/skills/md2docx-math/` or `~/.claude/skills/md2docx-math/`. The agent will auto-load it via `SKILL.md`.

---

## Usage / 用法

```bash
python scripts/md2docx.py input.md output.docx
```

Optional arguments:

| Argument | Default | Description |
|---|---|---|
| `--body-font` | 宋体 | Body Chinese font |
| `--heading-font` | 黑体 | Heading font |
| `--body-size` | 12 | Body font size (pt) |
| `--xslt` | auto-locate | Path to `MML2OMML.XSL` |

Example (楷体, 11pt):

```bash
python scripts/md2docx.py notes.md notes.docx --body-font 楷体 --body-size 11
```

After running, the script reports the number of block formulas converted successfully / failed.

### Verify the output

```python
from docx import Document
from docx.oxml.ns import qn
d = Document('output.docx')
print('OMML formula objects:', len(d.element.findall('.//' + qn('m:oMath'))))   # should be > 0
bare = sum(1 for p in d.paragraphs if any(k in p.text for k in ['^{','_{','alpha','frac']))
print('paragraphs with bare LaTeX:', bare)   # must be 0
```

**Key criterion: paragraphs with bare LaTeX must be 0.** If > 0, some formulas weren't converted to OMML — check the script's error output.

---

## Supported Markdown elements

Headings (`#`–`######`), paragraphs, **bold**, inline & block formulas, tables (`|...|`), ordered / unordered lists, blockquotes (`>`), fenced code blocks (```` ``` ````). Chinese `\text{...}` inside formulas is preserved correctly.

---

## Troubleshooting / 常见问题

- **Cannot find `MML2OMML.XSL`**: Microsoft Office isn't installed, or installed in a non-standard path. Specify it explicitly with `--xslt` (usually under `.../Microsoft Office/root/Office16/MML2OMML.XSL`).
- **A specific complex formula fails to convert**: the script inserts a `[公式转换失败: ...]` marker at that location. This usually means the formula uses a rare macro that `latex2mathml` doesn't recognize (e.g. some custom command). Rewrite that macro as standard LaTeX and re-run.
- **WPS still shows formulas abnormally**: WPS has weaker OMML compatibility than Microsoft Word. Prefer Microsoft Word for verification.

---

## Files

```
md2docx-math/
├── SKILL.md              # Skill definition (frontmatter + workflow) for Claude Code / Codex
├── README.md             # This file
└── scripts/
    └── md2docx.py        # The converter
```

## License

MIT
