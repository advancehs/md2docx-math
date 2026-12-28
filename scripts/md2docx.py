# -*- coding: utf-8 -*-
"""md2docx.py — 把含数学公式的 markdown 转成 docx。

核心解决的问题：pandoc 转 docx 时，行内公式 \\(...\\) 和 $...$ 不转换，
LaTeX 源码会裸露成乱码。本脚本用 latex2mathml + Microsoft 官方 MML2OMML.XSL
把所有公式（行内 + 块级）都生成 Word 原生 OMML 公式对象。

用法：
    python md2docx.py input.md output.docx [--body-font 宋体] [--heading-font 黑体]
                    [--body-size 12] [--xslt PATH]

依赖（缺失会报错并提示安装命令）：
    latex2mathml, lxml, python-docx
    还需要 Microsoft Office 的 MML2OMML.XSL（随 Word 安装，脚本自动定位）。
"""
import re
import sys
import os
import glob
import argparse

# ---------- 依赖检查 ----------
def _check_deps():
    missing = []
    try:
        import latex2mathml.converter  # noqa
    except ImportError:
        missing.append('latex2mathml  (pip install latex2mathml)')
    try:
        import lxml  # noqa
    except ImportError:
        missing.append('lxml  (pip install lxml)')
    try:
        import docx  # noqa
    except ImportError:
        missing.append('python-docx  (pip install python-docx)')
    if missing:
        sys.stderr.write('缺少依赖：\n  ' + '\n  '.join(missing) + '\n')
        sys.exit(1)

_check_deps()

import latex2mathml.converter as lconv
from lxml import etree
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---------- 定位 MML2OMML.XSL ----------
def find_xslt(user_hint=None):
    """自动定位 Microsoft Office 的 MML2OMML.XSL。"""
    if user_hint and os.path.exists(user_hint):
        return user_hint
    # 常见安装路径（Office 2016/2019/365，64 位和 32 位）
    candidates = []
    for env in ['ProgramFiles', 'ProgramFiles(x86)']:
        base = os.environ.get(env, '')
        if base:
            candidates += glob.glob(os.path.join(base, 'Microsoft Office', '**', 'MML2OMML.XSL'), recursive=True)
    # 用户级 Office 365 安装
    localappdata = os.environ.get('LOCALAPPDATA', '')
    if localappdata:
        candidates += glob.glob(os.path.join(localappdata, 'Microsoft', 'Office', '**', 'MML2OMML.XSL'), recursive=True)
    if candidates:
        return candidates[0]
    sys.stderr.write(
        '找不到 MML2OMML.XSL。请确认已安装 Microsoft Office/Word，\n'
        '或用 --xslt 显式指定路径（通常在 .../Microsoft Office/root/Office16/ 下）。\n'
    )
    sys.exit(1)

_xslt = None
def get_xslt_transform(xslt_path):
    global _xslt
    if _xslt is None:
        _xslt = etree.XSLT(etree.parse(xslt_path))
    return _xslt

# ---------- LaTeX 清理与转换 ----------
def clean_latex(latex):
    """清理 latex2mathml 不认的宏，映射成它认的形式。"""
    for sp in [r'\,', r'\;', r'\!', r'\:', r'\quad', r'\qquad']:
        latex = latex.replace(sp, ' ')
    for big, plain in [(r'\Big[', '['), (r'\Big]', ']'), (r'\big[', '['), (r'\big]', ']'),
                       (r'\big(', '('), (r'\big)', ')'), (r'\left|', '|'), (r'\right|', '|'),
                       (r'\left[', '['), (r'\right]', ']'), (r'\left(', '('), (r'\right)', ')'),
                       (r'\left.', ''), (r'\right.', '')]:
        latex = latex.replace(big, plain)
    return latex

def latex_to_omml(latex, xslt_path):
    try:
        mml = lconv.convert(clean_latex(latex))
        return get_xslt_transform(xslt_path)(etree.fromstring(mml)).getroot()
    except Exception:
        return None

# ---------- 行内公式正则：\(...\) 和 $...$ ----------
INLINE_RE = re.compile(r'\\\((.+?)\\\)|(?<!\$)\$(?!\$)(.+?)(?<!\$)\$(?!\$)')

def style_run(r, body_font, size_pt, bold):
    r.font.size = Pt(size_pt)
    r.bold = bold
    rPr = r._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), body_font)
    rFonts.set(qn('w:hAnsi'), body_font)
    rFonts.set(qn('w:eastAsia'), body_font)

def add_inline(paragraph, text, body_font, size_pt, bold, xslt_path):
    """把含 \\(...\\) / $...$ 的文本拆开：文字→run，公式→OMML。"""
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            style_run(r, body_font, size_pt, bold)
        latex = m.group(1) if m.group(1) is not None else m.group(2)
        omml = latex_to_omml(latex, xslt_path)
        if omml is not None:
            paragraph._p.append(omml)
        else:
            r = paragraph.add_run('(' + latex + ')')
            style_run(r, body_font, size_pt, bold)
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        style_run(r, body_font, size_pt, bold)

def parse_bold(text):
    """拆 **粗体**，返回 [(text, bold), ...]。"""
    parts = []
    cur = 0
    for m in re.finditer(r'\*\*(.+?)\*\*', text):
        if m.start() > cur:
            parts.append((text[cur:m.start()], False))
        parts.append((m.group(1), True))
        cur = m.end()
    if cur < len(text):
        parts.append((text[cur:], False))
    return parts if parts else [(text, False)]

# ---------- 主转换 ----------
def convert(md_path, docx_path, body_font='宋体', heading_font='黑体',
            body_size=12, xslt_path=None):
    xslt_path = find_xslt(xslt_path)
    with open(md_path, encoding='utf-8') as f:
        lines = f.read().split('\n')

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = body_font
    style.font.size = Pt(body_size)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), body_font)

    i, n = 0, len(lines)
    ok_count, fail_count = 0, 0

    while i < n:
        line = lines[i]
        s = line.strip()
        if not s or s == '---':
            i += 1
            continue

        # 标题
        m = re.match(r'^(#{1,6})\s+(.+)$', s)
        if m:
            level = min(len(m.group(1)), 6)
            h = doc.add_heading(level=level)
            add_inline(h, m.group(2).strip(), heading_font,
                       max(13, 22 - level * 2), True, xslt_path)
            i += 1
            continue

        # 引用框 >
        if s.startswith('>'):
            buf = []
            while i < n and lines[i].strip().startswith('>'):
                buf.append(re.sub(r'^>\s?', '', lines[i].strip()))
                i += 1
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(24)
            for seg, bold in parse_bold(' '.join(buf)):
                add_inline(p, seg, body_font, body_size, bold, xslt_path)
            continue

        # 块级公式 $$...$$ 或 \[...\]
        if s.startswith('$$') or s.startswith('\\['):
            delim = '$$' if s.startswith('$$') else '\\['
            end_delim = '$$' if delim == '$$' else '\\]'
            if s.endswith(end_delim) and len(s) > len(delim) + len(end_delim):
                inner = s[len(delim):-len(end_delim)].strip()
            else:
                buf = [s[len(delim):]]
                i += 1
                while i < n and end_delim not in lines[i]:
                    buf.append(lines[i])
                    i += 1
                if i < n:
                    buf.append(lines[i].split(end_delim)[0])
                inner = '\n'.join(buf).strip()
            p = doc.add_paragraph()
            p.alignment = 1
            omml = latex_to_omml(inner, xslt_path)
            if omml is not None:
                p._p.append(omml)
                ok_count += 1
            else:
                fail_count += 1
                r = p.add_run('[公式转换失败: ' + inner[:40] + ']')
                style_run(r, body_font, body_size, False)
            i += 1
            continue

        # 表格
        if s.startswith('|') and '|' in s:
            tbl_lines = []
            while i < n and lines[i].strip().startswith('|'):
                tbl_lines.append(lines[i].strip())
                i += 1
            rows = []
            for tl in tbl_lines:
                if re.match(r'^\|[\s:|-]+\|$', tl):
                    continue
                rows.append([c.strip() for c in tl.strip('|').split('|')])
            if rows:
                ncols = max(len(r) for r in rows)
                table = doc.add_table(rows=len(rows), cols=ncols)
                try:
                    table.style = 'Light Grid Accent 1'
                except KeyError:
                    table.style = 'Table Grid'
                for ri, row in enumerate(rows):
                    for ci in range(ncols):
                        cell = table.cell(ri, ci)
                        cell.text = ''
                        add_inline(cell.paragraphs[0], row[ci] if ci < len(row) else '',
                                   body_font, max(body_size - 1, 9), ri == 0, xslt_path)
            continue

        # 列表
        m = re.match(r'^(\d+\.\s+|[-*]\s+)(.+)$', s)
        if m:
            prefix, content = m.group(1), m.group(2)
            try:
                p = doc.add_paragraph(style='List Bullet' if prefix in ['- ', '* '] else 'List Number')
            except KeyError:
                p = doc.add_paragraph()
            for seg, bold in parse_bold(content):
                add_inline(p, seg, body_font, body_size, bold, xslt_path)
            i += 1
            continue

        # 代码块
        if s.startswith('```'):
            i += 1
            buf = []
            while i < n and not lines[i].strip().startswith('```'):
                buf.append(lines[i])
                i += 1
            i += 1
            p = doc.add_paragraph()
            r = p.add_run('\n'.join(buf))
            r.font.name = 'Consolas'
            r.font.size = Pt(max(body_size - 2, 9))
            continue

        # 普通段落
        p = doc.add_paragraph()
        for seg, bold in parse_bold(s):
            add_inline(p, seg, body_font, body_size, bold, xslt_path)
        i += 1

    doc.save(docx_path)
    print('已生成: ' + docx_path)
    print('块级公式: 成功 %d, 失败 %d' % (ok_count, fail_count))
    print('XSLT: ' + xslt_path)

def main():
    ap = argparse.ArgumentParser(description='markdown 转 docx，公式用 OMML 正确渲染')
    ap.add_argument('input', help='输入 markdown 文件')
    ap.add_argument('output', help='输出 docx 文件')
    ap.add_argument('--body-font', default='宋体', help='正文中文字体（默认宋体）')
    ap.add_argument('--heading-font', default='黑体', help='标题字体（默认黑体）')
    ap.add_argument('--body-size', type=int, default=12, help='正文字号 pt（默认 12）')
    ap.add_argument('--xslt', default=None, help='MML2OMML.XSL 路径（默认自动定位）')
    args = ap.parse_args()
    convert(args.input, args.output, args.body_font, args.heading_font, args.body_size, args.xslt)

if __name__ == '__main__':
    main()
