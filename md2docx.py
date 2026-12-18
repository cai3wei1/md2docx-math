# -*- coding: utf-8 -*-
"""
md2docx — 把 Markdown 数学笔记转换为 Word 文档（OMML 原生公式）。

- LaTeX 公式 -> OMML（Word 原生公式），可编辑
- 支持矩阵、行列式、分段函数、可伸缩括号、重音符号
- 支持批注框（callout）、嵌套表格、普通表格、目录、图片、代码块
- 支持普通版 / 紧凑版（MD2DOCX_COMPACT=1）
- 支持两遍构建静态目录，或插入 Word 原生 TOC 域
"""
import os
import re
import random
import argparse

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

import latex2mathml.converter as l2m

HERE = os.path.dirname(os.path.abspath(__file__))
MD_PATH = os.environ.get("MD2DOCX_MD") or os.path.join(HERE, "example", "example.md")
DOCX_PATH = os.environ.get("MD2DOCX_OUT") or os.path.join(HERE, "example", "example.docx")

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

CJK_BODY = "宋体"
CJK_HEAD = "黑体"
LATIN_BODY = "Cambria"
LATIN_HEAD = "Cambria"

COLOR_IMPORTANT = RGBColor(0xC0, 0x00, 0x00)
COLOR_INFO = RGBColor(0x1F, 0x4E, 0x79)
COLOR_WARNING = RGBColor(0xB0, 0x60, 0x00)
COLOR_CODE = RGBColor(0x33, 0x33, 0x33)

CALLOUT_STYLE = {
    "important": ("★ 重要考点", COLOR_IMPORTANT, "FFF2F2", "C00000"),
    "info": ("◆ 批注", COLOR_INFO, "EFF5FB", "1F4E79"),
    "warning": ("■ 纠错与补充", COLOR_WARNING, "FFF8E8", "B06000"),
    "note": ("● 说明", COLOR_INFO, "F2F2F2", "808080"),
    "tip": ("● 提示", COLOR_INFO, "F2F2F2", "808080"),
}


def callout_header(kind, title):
    """把 kind 的图标标签与 Markdown 里的标题合并，避免出现「蓝色批注 蓝色批注」。"""
    label, color, fill, border = CALLOUT_STYLE.get(kind, CALLOUT_STYLE["note"])
    m_icon = re.match(r"^([^\s\u4e00-\u9fff]+)\s*(.*)$", label)
    icon = m_icon.group(1) if m_icon else ""
    kind_name = m_icon.group(2) if m_icon else label
    title = (title or "").strip()
    if not title:
        return label, color, fill, border
    # 标题与标签同名（或标题以标签名开头）时，只保留一份
    if title.startswith(kind_name):
        return f"{icon} {title}", color, fill, border
    return f"{icon} {kind_name}　{title}", color, fill, border


def is_callout_title_line(line):
    """判断 callout 的第一行是否真的是标题（而不是公式/正文）。"""
    s = (line or "").strip()
    if not s:
        return False
    # 公式、列表、加粗小标题都不算 callout 标题
    if s.startswith("$$") or s.startswith("$"):
        return False
    if re.match(r"^[-*+]\s", s) or re.match(r"^\d+\.\s", s):
        return False
    if s.startswith("**") and s.endswith("**"):
        return False
    if s.startswith("|"):
        return False
    return True


# --------------------------------------------------------------- 基础工具
def set_run_fonts(run, latin=LATIN_BODY, cjk=CJK_BODY, size=None, bold=None,
                  color=None):
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), cjk)
    rfonts.set(qn("w:cs"), latin)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def shade(pr, fill):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pr.append(shd)


def para_border(p, color, size=18, sides=("left",), space="6"):
    pPr = p._p.get_or_add_pPr()
    pbdr = pPr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        pPr.append(pbdr)
    for side in sides:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), space)
        el.set(qn("w:color"), color)
        pbdr.append(el)


def para_shading(p, fill):
    shade(p._p.get_or_add_pPr(), fill)


# --------------------------------------------------------------- 公式转换
def _m(tag):
    return f"{{{M_NS}}}{tag}"


def _w(tag):
    return f"{{{W_NS}}}{tag}"


def _run(text, normal=False):
    r = etree.Element(_m("r"))
    if normal:
        rpr = etree.SubElement(r, _m("rPr"))
        sty = etree.SubElement(rpr, _m("sty"))
        sty.set(_m("val"), "p")
    wrpr = etree.SubElement(r, _w("rPr"))
    rfonts = etree.SubElement(wrpr, _w("rFonts"))
    rfonts.set(_w("ascii"), "Cambria Math")
    rfonts.set(_w("hAnsi"), "Cambria Math")
    # 含中文的文本（\text{...}）指定中文字体，否则会被排成斜体
    if any("\u4e00" <= ch <= "\u9fff" for ch in text):
        rfonts.set(_w("eastAsia"), CJK_BODY)
    t = etree.SubElement(r, _m("t"))
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return r


def _wrap(tag, children):
    e = etree.Element(_m(tag))
    for c in children:
        e.append(c)
    return e


def _collect_text(el):
    return "".join(el.itertext())


# 双线体 -> 普通大写字母（避免中文字体缺字形）
_DOUBLE_STRUCK = str.maketrans({
    "\u211d": "R", "\u2115": "N", "\u2124": "Z",
    "\u211a": "Q", "\u2102": "C", "\u2119": "P",
})


_FENCE_CHARS = set("()[]{}|‖⟨⟩⌊⌋⌈⌉")


def _fence_char(el, allow_plain=False):
    """若 el 是括号/绝对值等定界符 mo，返回其字符；否则返回 None。

    allow_plain 用于 pmatrix/vmatrix：latex2mathml 给它们生成的 mo 没有
    fence/stretchy 属性，但紧挨着 mtable，仍应作为可伸缩定界符处理。
    """
    if el is None or etree.QName(el).localname != "mo":
        return None
    txt = _collect_text(el).strip()
    if txt == "":
        # \left. / \right. 的空定界符
        if el.get("fence") == "true" or el.get("stretchy") == "true":
            return ""
        return None
    if txt not in _FENCE_CHARS:
        return None
    marked = (el.get("fence") == "true" or el.get("stretchy") == "true"
              or el.get("minsize") is not None)
    if marked or allow_plain:
        return txt
    return None


def _make_delim(open_c, close_c, body_children):
    """构造 OMML 可伸缩定界符 m:d，包住 body_children。"""
    d = etree.Element(_m("d"))
    dpr = etree.SubElement(d, _m("dPr"))
    beg = etree.SubElement(dpr, _m("begChr"))
    beg.set(_m("val"), open_c)
    end = etree.SubElement(dpr, _m("endChr"))
    end.set(_m("val"), close_c)
    grow = etree.SubElement(dpr, _m("grow"))
    grow.set(_m("val"), "1")
    shp = etree.SubElement(dpr, _m("shp"))
    shp.set(_m("val"), "match")
    e = etree.SubElement(d, _m("e"))
    for c in body_children:
        e.append(c)
    return d


def mathml_to_omml(el):
    tag = etree.QName(el).localname
    kids = list(el)

    if tag in ("math", "mrow", "mstyle", "mpadded", "menclose", "semantics"):
        kids = [k for k in kids if etree.QName(k).localname != "annotation"]
        has_table = any(etree.QName(k).localname == "mtable" for k in kids)
        # 矩阵/行列式/分段函数：mtable 可能嵌在 mrow 中间（如 Df=(...)、f(x)={...），
        # 此时要找到紧邻 mtable 的左右定界符，只把 mtable 包进 m:d。
        if has_table:
            wrappers = {}
            consumed = set()
            for i, k in enumerate(kids):
                if etree.QName(k).localname != "mtable":
                    continue
                prev_i = i - 1 if i > 0 and (i - 1) not in consumed else None
                next_i = i + 1 if i + 1 < len(kids) else None
                open_c = _fence_char(kids[prev_i], allow_plain=True) if prev_i is not None else None
                close_c = _fence_char(kids[next_i], allow_plain=True) if next_i is not None else None
                if open_c is not None or close_c is not None:
                    wrappers[i] = (prev_i if open_c is not None else None,
                                   next_i if close_c is not None else None,
                                   open_c or "", close_c or "")
                    if open_c is not None:
                        consumed.add(prev_i)
                    if close_c is not None:
                        consumed.add(next_i)
            if wrappers:
                out = []
                for i, k in enumerate(kids):
                    if i in consumed:
                        continue
                    if i in wrappers:
                        body = mathml_to_omml(k)
                        if body:
                            out.append(_make_delim(wrappers[i][2], wrappers[i][3], body))
                        continue
                    out.extend(mathml_to_omml(k))
                return out
        if len(kids) >= 2:
            first, last = kids[0], kids[-1]
            open_c = _fence_char(first, allow_plain=has_table)
            close_c = _fence_char(last, allow_plain=has_table) if last is not first else None
            # 配对定界符：\left( ... \right)、\bigl( ... \bigr)、pmatrix、vmatrix
            paired = (open_c is not None and close_c is not None
                      and (first.get("fence") == "true" or first.get("stretchy") == "true"
                           or first.get("minsize") is not None or has_table))
            # 只有左定界符：cases（\left\{ ... \right.）或 \left\{ ... \right.
            left_only = (open_c is not None and has_table and close_c is None
                         and (first.get("fence") == "true" or first.get("stretchy") == "true"))
            if paired or left_only:
                body = kids[1:-1] if paired else kids[1:]
                if body:
                    body_children = []
                    for k in body:
                        body_children.extend(mathml_to_omml(k))
                    if body_children:
                        return [_make_delim(open_c, close_c if paired else "", body_children)]
        out = []
        for k in kids:
            out.extend(mathml_to_omml(k))
        return out

    if tag in ("mi", "mn", "mo", "mtext", "ms"):
        txt = _collect_text(el)
        if not txt:
            return []
        # 双线体字母（ℝ ℕ ℤ ℚ ℂ）在很多中文字体里缺字形，降级成普通大写字母
        txt = txt.translate(_DOUBLE_STRUCK)
        return [_run(txt, normal=(tag in ("mtext", "ms")))]

    if tag == "mspace":
        return [_run("\u2009")]

    if tag == "mfrac":
        num = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        den = mathml_to_omml(kids[1]) if len(kids) > 1 else []
        f = etree.Element(_m("f"))
        f.append(_wrap("num", num))
        f.append(_wrap("den", den))
        return [f]

    if tag == "msqrt":
        out = []
        for k in kids:
            out.extend(mathml_to_omml(k))
        rad = etree.Element(_m("rad"))
        rpr = etree.SubElement(rad, _m("radPr"))
        deg_hide = etree.SubElement(rpr, _m("degHide"))
        deg_hide.set(_m("val"), "1")
        etree.SubElement(rad, _m("deg"))
        rad.append(_wrap("e", out))
        return [rad]

    if tag == "mroot":
        base = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        deg = mathml_to_omml(kids[1]) if len(kids) > 1 else []
        rad = etree.Element(_m("rad"))
        rad.append(_wrap("deg", deg))
        rad.append(_wrap("e", base))
        return [rad]

    if tag == "msup":
        base = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        sup = mathml_to_omml(kids[1]) if len(kids) > 1 else []
        s = etree.Element(_m("sSup"))
        s.append(_wrap("e", base))
        s.append(_wrap("sup", sup))
        return [s]

    if tag == "msub":
        base = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        # 注意：latex2mathml 对 (矩阵)_{m×n} 生成的是
        # <msub><mo>(</mo><mtable>...</mtable><mo>)</mo><mrow>m×n</mrow></msub>，
        # 下标并不一定是 kids[1]，而是最后一个 mrow（或最后一个非定界符节点）。
        sub_index = 1
        if len(kids) > 2 and etree.QName(kids[0]).localname == "mo" and _collect_text(kids[0]).strip() in _FENCE_CHARS:
            # 找最后一个 mrow 作为下标；若没有则取最后一个节点
            sub_index = len(kids) - 1
            for idx in range(len(kids) - 1, 0, -1):
                if etree.QName(kids[idx]).localname == "mrow":
                    sub_index = idx
                    break
        sub = mathml_to_omml(kids[sub_index]) if len(kids) > sub_index else []
        # latex2mathml 对 \begin{pmatrix}...\end{pmatrix}_{m\times n} 生成的是
        # <msub><mo>(</mo><mtable>...</mtable><mo>)</mo><mrow>m×n</mrow></msub>，
        # 即把整个 (矩阵) 当成 msub 的底。这里把定界符+矩阵整体作为底，下标放到外面。
        # 注意：lxml 中 mtable 的子节点（mtr）也被视为 kids，所以先按 localname 找 mtable。
        if len(kids) > 1 and etree.QName(kids[0]).localname == "mo" and _collect_text(kids[0]).strip() in _FENCE_CHARS:
            # 找到 mtable 及其后紧跟的配对定界符 mo，用 m:d 包住矩阵作为底（下标节点除外）
            # 直接放 r("(") + m + r(")") 在 sSub 的 e 里，Word 会把括号当普通字符、矩阵拉伸异常；
            # 用 m:d 才是 Word 认可的可伸缩定界符。
            base_nodes = [kids[0]]
            for k in kids[1:sub_index]:
                base_nodes.append(k)
                if etree.QName(k).localname == "mo" and _collect_text(k).strip() in _FENCE_CHARS:
                    break
            open_c = _collect_text(base_nodes[0]).strip()
            close_c = _collect_text(base_nodes[-1]).strip() if len(base_nodes) > 1 and etree.QName(base_nodes[-1]).localname == "mo" else ""
            inner = []
            for k in base_nodes[1:-1] if close_c else base_nodes[1:]:
                inner.extend(mathml_to_omml(k))
            base_children = [_make_delim(open_c, close_c, inner)] if inner else []
            if base_children:
                s = etree.Element(_m("sSub"))
                s.append(_wrap("e", base_children))
                s.append(_wrap("sub", sub))
                return [s]
        s = etree.Element(_m("sSub"))
        s.append(_wrap("e", base))
        s.append(_wrap("sub", sub))
        return [s]

    if tag == "msubsup":
        base = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        sub = mathml_to_omml(kids[1]) if len(kids) > 1 else []
        sup = mathml_to_omml(kids[2]) if len(kids) > 2 else []
        s = etree.Element(_m("sSubSup"))
        s.append(_wrap("e", base))
        s.append(_wrap("sub", sub))
        s.append(_wrap("sup", sup))
        return [s]

    if tag == "munderover":
        sub = mathml_to_omml(kids[1]) if len(kids) > 1 else []
        sup = mathml_to_omml(kids[2]) if len(kids) > 2 else []
        op = _collect_text(kids[0]) if len(kids) > 0 else ""
        if op in ("\u2211", "\u220f", "\u2220", "\u222b", "\u222c", "\u222d",
                  "\u222e", "\u22c3", "\u22c2", "\u22c1", "\u22c0"):
            if sup:
                s = etree.Element(_m("limUpp"))
                inner = etree.Element(_m("limLow"))
                inner.append(_wrap("e", [_run(op)]))
                inner.append(_wrap("lim", sub))
                s.append(_wrap("e", [inner]))
                s.append(_wrap("lim", sup))
                return [s]
            s = etree.Element(_m("limLow"))
            s.append(_wrap("e", [_run(op)]))
            s.append(_wrap("lim", sub))
            return [s]
        base = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        if sup:
            s = etree.Element(_m("limUpp"))
            inner = etree.Element(_m("limLow"))
            inner.append(_wrap("e", base))
            inner.append(_wrap("lim", sub))
            s.append(_wrap("e", [inner]))
            s.append(_wrap("lim", sup))
            return [s]
        s = etree.Element(_m("limLow"))
        s.append(_wrap("e", base))
        s.append(_wrap("lim", sub))
        return [s]

    if tag == "munder":
        base = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        sub = mathml_to_omml(kids[1]) if len(kids) > 1 else []
        s = etree.Element(_m("limLow"))
        s.append(_wrap("e", base))
        s.append(_wrap("lim", sub))
        return [s]

    if tag == "mover":
        base = mathml_to_omml(kids[0]) if len(kids) > 0 else []
        sup = mathml_to_omml(kids[1]) if len(kids) > 1 else []
        # 重音（^ ~ ¯ 等单字符）用 m:acc，否则 Word 会当成上下限排成两行
        accent_char = _collect_text(kids[1]).strip() if len(kids) > 1 else ""
        ACCENTS = {"\u005e": "\u0302", "\u02c6": "\u0302", "\u2227": "\u0302",
                   "\u007e": "\u0303", "\u02dc": "\u0303", "\u223c": "\u0303",
                   "\u00af": "\u0305", "\u203e": "\u0305", "\u0304": "\u0305",
                   "\u2192": "\u20d7", "\u02d9": "\u0307", "\u00a8": "\u0308"}
        is_accent = (el.get("accent") == "true") or (accent_char in ACCENTS)
        if is_accent and base:
            acc = etree.Element(_m("acc"))
            apr = etree.SubElement(acc, _m("accPr"))
            chr_el = etree.SubElement(apr, _m("chr"))
            chr_el.set(_m("val"), ACCENTS.get(accent_char, accent_char or "\u0302"))
            acc.append(_wrap("e", base))
            return [acc]
        s = etree.Element(_m("limUpp"))
        s.append(_wrap("e", base))
        s.append(_wrap("lim", sup))
        return [s]

    if tag == "mfenced":
        open_c = el.get("open", "(")
        close_c = el.get("close", ")")
        seps = el.get("separators", ",")
        out = [_run(open_c)]
        for i, k in enumerate(kids):
            if i > 0:
                out.append(_run(seps))
            out.extend(mathml_to_omml(k))
        out.append(_run(close_c))
        return out

    if tag == "mtable":
        # 用 OMML 矩阵 m:m 保留行列结构（cases / 分段函数必须这样，否则会被压成一行）
        rows = [k for k in kids if etree.QName(k).localname == "mtr"]
        if not rows:
            return []
        ncols = max(len([c for c in r if etree.QName(c).localname == "mtd"]) for r in rows)
        # 列对齐：cases 左对齐，矩阵/行列式居中
        left_align = False
        for r in rows:
            for c in r:
                if etree.QName(c).localname == "mtd" and c.get("columnalign") == "left":
                    left_align = True
                    break
            if left_align:
                break
        mat = etree.Element(_m("m"))
        mpr = etree.SubElement(mat, _m("mPr"))
        plc = etree.SubElement(mpr, _m("plcHide"))
        plc.set(_m("val"), "1")
        mcs = etree.SubElement(mpr, _m("mcs"))
        mc = etree.SubElement(mcs, _m("mc"))
        mcpr = etree.SubElement(mc, _m("mcPr"))
        cnt = etree.SubElement(mcpr, _m("count"))
        cnt.set(_m("val"), str(ncols))
        jc = etree.SubElement(mcpr, _m("mcJc"))
        jc.set(_m("val"), "left" if left_align else "center")
        for r in rows:
            mr = etree.SubElement(mat, _m("mr"))
            cells = [c for c in r if etree.QName(c).localname == "mtd"]
            for ci in range(ncols):
                e = etree.SubElement(mr, _m("e"))
                if ci < len(cells):
                    for child in mathml_to_omml(cells[ci]):
                        e.append(child)
        return [mat]

    if tag in ("mtr", "mtd"):
        out = []
        for k in kids:
            out.extend(mathml_to_omml(k))
        return out

    txt = _collect_text(el)
    return [_run(txt)] if txt else []


def latex_to_math_element(latex, display=False):
    src = latex.strip()
    if not src:
        return None
    src = src.replace("\\square", "\\Box")
    src = src.replace("\\not\\to", "\\nrightarrow")
    src = src.replace("\\not\\Rightarrow", "\\nRightarrow")
    src = src.replace("\\not\\Longrightarrow", "\\nRightarrow")
    src = src.replace("\\not\\subset", "\\nsubset")
    src = src.replace("\\not\\in", "\\notin")
    src = src.replace("\\not\\le", "\\nleq")
    src = src.replace("\\not\\ge", "\\ngeq")
    src = src.replace("\\not\\equiv", "\\nequiv")
    src = src.replace("\\not\\perp", "\\notperp")
    src = src.replace("\\not=", "\\neq")
    # \iff / \Longleftrightarrow 生成 U+27FA，Cambria Math 缺字形会显示成方块
    src = src.replace("\\Longleftrightarrow", "\\Leftrightarrow")
    src = src.replace("\\iff", "\\Leftrightarrow")
    # \varlimsup / \limsup 会被转成 "lim⁆sup" 这种组合字符，Word 里显示成乱码；
    # 统一换成 \operatorname，保证能正常渲染。
    # \limits / \nolimits 在 latex2mathml 里容易出错，直接去掉（OMML 会自动排上下限）
    src = re.sub(r"\\(no)?limits\b", "", src)
    src = re.sub(r"\\var(limsup|liminf)\b", r"\\\1", src)
    # 注意：\operatorname 里不能带 \, 否则后面的上下限无法附着
    src = re.sub(r"\\limsup\b", r"\\operatorname{limsup}", src)
    src = re.sub(r"\\liminf\b", r"\\operatorname{liminf}", src)
    src = src.replace("\\Box", "\\square")
    # 注意：不要改写 \text{}。保留它才能生成 <mtext>，从而按正体 + 中文字体排版；
    # 若改成 \mathrm{} 会生成 <mi>，中文会被排成斜体。

    # latex2mathml 不支持 \\[2mm] / \\[2pt] 这类换行间距，会把 "[2mm]" 当普通文字塞进下一行。
    # 这里去掉间距参数，只保留换行本身。
    src = re.sub(r"\\\\\s*\[[^\]]+\]", r"\\\\", src)

    # 重音符号（\bar、\hat、\tilde、\vec 等）保持原样，交给 latex2mathml
    # 生成 MathML mover，再由 mathml_to_omml 转成 OMML m:acc。
    # 之前改成 \overset 会把 \bar 解析坏，渲染成 "}" 之类的字符。

    def _fix_cases(m):
        body = m.group(1)
        rows = [r.strip() for r in re.split(r"\\\\", body) if r.strip()]
        return "\\left\\{\\begin{array}{ll}" + " \\\\ ".join(rows) + "\\end{array}\\right."
    src = re.sub(r"\\begin\{cases\}(.*?)\\end\{cases\}", _fix_cases, src, flags=re.S)

    src = re.sub(r"\\(lim|varlimsup|max|min|sup|inf|liminf|limsup)\s*_\s*\{([^{}]*)\}",
                 lambda m: "\\underset{%s}{\\operatorname{%s}}" % (m.group(2), m.group(1)), src)
    src = re.sub(r"\\(lim|max|min|sup|inf)\s*_\s*([A-Za-z0-9])",
                 lambda m: "\\underset{%s}{\\operatorname{%s}}" % (m.group(2), m.group(1)), src)
    src = re.sub(r"\\(lim|max|min|sup|inf|arg|det|gcd|sin|cos|tan|ln|log|exp)(?![A-Za-z])",
                 lambda m: "\\operatorname{%s}" % m.group(1), src)

    try:
        mathml = l2m.convert(src)
        root = etree.fromstring(mathml.encode("utf-8"))
        children = mathml_to_omml(root)
    except Exception:
        return None
    if not children:
        return None
    if display:
        para = etree.Element(_m("oMathPara"))
        ppr = etree.SubElement(para, _m("oMathParaPr"))
        jc = etree.SubElement(ppr, _m("jc"))
        jc.set(_m("val"), "center")
        om = etree.SubElement(para, _m("oMath"))
        for c in children:
            om.append(c)
        return para
    om = etree.Element(_m("oMath"))
    for c in children:
        om.append(c)
    return om


# --------------------------------------------------------------- 行内解析
def _find_math_end(s, start):
    depth = 0
    i = start + 1
    n = len(s)
    while i < n:
        ch = s[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
        elif ch == "$" and depth <= 0:
            return i
        i += 1
    return -1


def split_inline(text):
    out, buf = [], []
    i, n = 0, len(text)
    while i < n:
        ch = text[i]
        if ch == "$":
            end = _find_math_end(text, i)
            if end > i + 1:
                if buf:
                    out.append(("text", "".join(buf)))
                    buf = []
                out.append(("math", text[i + 1:end]))
                i = end + 1
                continue
            buf.append(ch)
            i += 1
            continue
        if text.startswith("**", i):
            end = text.find("**", i + 2)
            if end > i + 2:
                if buf:
                    out.append(("text", "".join(buf)))
                    buf = []
                for k, v in split_inline(text[i + 2:end]):
                    out.append(("boldmath" if k == "math" else ("bold" if k == "text" else k), v))
                i = end + 2
                continue
        if ch == "`":
            end = text.find("`", i + 1)
            if end > i + 1:
                if buf:
                    out.append(("text", "".join(buf)))
                    buf = []
                out.append(("code", text[i + 1:end]))
                i = end + 1
                continue
        buf.append(ch)
        i += 1
    if buf:
        out.append(("text", "".join(buf)))
    return out


def _color_math(el, hexcolor):
    """把 OMML 里所有 run 的文字颜色设为 hexcolor（如 'FFFFFF'）。"""
    for r in el.iter(_m("r")):
        wrpr = r.find(_w("rPr"))
        if wrpr is None:
            wrpr = etree.Element(_w("rPr"))
            r.insert(0, wrpr)
        col = wrpr.find(_w("color"))
        if col is None:
            col = etree.SubElement(wrpr, _w("color"))
        col.set(_w("val"), hexcolor)


def add_inline(paragraph, text, base_size=10.5, bold=False, color=None,
               cjk=CJK_BODY, latin=LATIN_BODY):
    text = text.replace("\\|", "|")
    for kind, value in split_inline(text):
        if kind in ("math", "boldmath"):
            el = latex_to_math_element(value, display=False)
            if el is not None:
                if color is not None:
                    _color_math(el, str(color))
                paragraph._p.append(el)
            else:
                r = paragraph.add_run("$" + value + "$")
                set_run_fonts(r, latin, cjk, base_size, bold, color)
        elif kind == "bold":
            r = paragraph.add_run(value)
            set_run_fonts(r, latin, cjk, base_size, True, color)
        elif kind == "code":
            r = paragraph.add_run(value)
            set_run_fonts(r, "Consolas", "微软雅黑", base_size - 0.5, bold, COLOR_CODE)
        else:
            r = paragraph.add_run(value)
            set_run_fonts(r, latin, cjk, base_size, bold, color)


# --------------------------------------------------------------- 文档样式
def setup_styles(doc):
    # 极简版用紧凑排版：字号小一点、行距紧一点
    compact = bool(os.environ.get("MD2DOCX_COMPACT"))
    st = doc.styles["Normal"]
    st.font.name = LATIN_BODY
    st.font.size = Pt(9.5 if compact else 10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), CJK_BODY)
    pf = st.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.15 if compact else 1.3
    pf.space_after = Pt(2 if compact else 4)

    for lvl, size in [(1, 17), (2, 14.5), (3, 12.5)]:
        s = doc.styles[f"Heading {lvl}"]
        s.font.name = LATIN_HEAD
        s.font.size = Pt(size * (0.82 if compact else 1.0))
        s.font.bold = True
        s.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5C)
        rpr = s.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.set(qn("w:ascii"), LATIN_HEAD)
        rfonts.set(qn("w:hAnsi"), LATIN_HEAD)
        rfonts.set(qn("w:eastAsia"), CJK_HEAD)
        s.paragraph_format.space_before = Pt(
            (8 if lvl == 1 else 6) if compact else (14 if lvl == 1 else 10))
        s.paragraph_format.space_after = Pt(3 if compact else 6)
        s.paragraph_format.keep_with_next = True


def enable_update_fields(doc):
    settings = doc.settings.element
    uf = settings.find(qn("w:updateFields"))
    if uf is None:
        uf = OxmlElement("w:updateFields")
        settings.append(uf)
    uf.set(qn("w:val"), "true")


def add_page_number_footer(doc):
    footer = doc.sections[0].footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    for tag, attrs, text in [
        ("w:fldChar", {"w:fldCharType": "begin"}, None),
        ("w:instrText", {"xml:space": "preserve"}, " PAGE "),
        ("w:fldChar", {"w:fldCharType": "separate"}, None),
        ("w:t", {}, "1"),
        ("w:fldChar", {"w:fldCharType": "end"}, None),
    ]:
        el = OxmlElement(tag)
        for k, v in attrs.items():
            el.set(qn(k), v)
        if text is not None:
            el.text = text
        run._r.append(el)
    set_run_fonts(run, LATIN_BODY, CJK_BODY, 9, color=RGBColor(0x80, 0x80, 0x80))


def add_toc_text(p, text, level):
    """目录行：把行内公式降级成纯文本，避免 OMML 在目录行里撑高/显示成方框。"""
    size = 10.5 if level == 1 else 10
    color = RGBColor(0x1A, 0x3A, 0x5C) if level == 1 else None
    for kind, value in split_inline(text):
        if kind in ("math", "boldmath"):
            plain = latex_to_plain(value)
            r = p.add_run(plain)
            set_run_fonts(r, LATIN_BODY, CJK_BODY, size, level == 1, color)
        elif kind == "bold":
            r = p.add_run(value)
            set_run_fonts(r, LATIN_BODY, CJK_BODY, size, True, color)
        elif kind == "code":
            r = p.add_run(value)
            set_run_fonts(r, "Consolas", "微软雅黑", size - 0.5, level == 1, COLOR_CODE)
        else:
            r = p.add_run(value)
            set_run_fonts(r, LATIN_BODY, CJK_BODY, size, level == 1, color)


_SIMPLE_TEX = {
    "\\mathbb{R}": "R", "\\mathbb{N}": "N", "\\mathbb{Z}": "Z", "\\mathbb{Q}": "Q",
    "\\mathbb{C}": "C", "\\pi": "\u03c0", "\\infty": "\u221e", "\\delta": "\u03b4",
    "\\varepsilon": "\u03b5", "\\epsilon": "\u03b5", "\\alpha": "\u03b1",
    "\\beta": "\u03b2", "\\theta": "\u03b8", "\\lambda": "\u03bb", "\\mu": "\u03bc",
    "\\sigma": "\u03c3", "\\omega": "\u03c9", "\\to": "\u2192",
    "\\rightarrow": "\u2192", "\\Rightarrow": "\u21d2", "\\le": "\u2264",
    "\\ge": "\u2265", "\\neq": "\u2260", "\\in": "\u2208", "\\subset": "\u2282",
    "\\cdot": "\u00b7", "\\times": "\u00d7", "\\pm": "\u00b1", "\\ldots": "\u2026",
    "\\cdots": "\u22ef", "\\sum": "\u2211", "\\int": "\u222b", "\\partial": "\u2202",
    "\\sin": "sin", "\\cos": "cos", "\\tan": "tan", "\\ln": "ln", "\\log": "log",
    "\\lim": "lim", "\\sup": "sup", "\\inf": "inf", "\\max": "max", "\\min": "min",
    "\\, ": " ", "\\;": " ", "\\ ": " ", "\\!": "",
}


def latex_to_plain(latex):
    """把简单 LaTeX 转成可读纯文本（仅用于目录行）。"""
    s = latex
    for k in sorted(_SIMPLE_TEX, key=len, reverse=True):
        s = s.replace(k, _SIMPLE_TEX[k])
    s = re.sub(r"\\[A-Za-z]+", "", s)
    s = s.replace("{", "").replace("}", "").replace("$", "")
    s = s.replace("^2", "\u00b2").replace("^n", "\u207f").replace("^", "")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def add_toc_sdt(doc, anchor=None):
    """插入 Word 原生的自动目录（TOC 内容控件 + 域）。

    结构与 Word「引用 → 目录 → 自动目录」生成的一致：
    w:sdt(docPartGallery="Table of Contents") 包住一个 TOC 域。
    打开文档时由 settings.xml 里的 updateFields 提示更新，Word 会自动填充条目与页码。
    anchor 给出时插到该段落之后，否则插到 sectPr 之前。
    """
    sdt = OxmlElement("w:sdt")
    sdtPr = OxmlElement("w:sdtPr")

    id_el = OxmlElement("w:id")
    id_el.set(qn("w:val"), str(random.randint(100000000, 999999999)))
    sdtPr.append(id_el)

    docPartObj = OxmlElement("w:docPartObj")
    gallery = OxmlElement("w:docPartGallery")
    gallery.set(qn("w:val"), "Table of Contents")
    docPartObj.append(gallery)
    docPartObj.append(OxmlElement("w:docPartUnique"))
    sdtPr.append(docPartObj)
    sdt.append(sdtPr)

    sdtContent = OxmlElement("w:sdtContent")
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    pPr.append(spacing)
    p.append(pPr)

    def _fld_run(kind, instr=None):
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), LATIN_BODY)
        rFonts.set(qn("w:hAnsi"), LATIN_BODY)
        rFonts.set(qn("w:eastAsia"), CJK_BODY)
        rPr.append(rFonts)
        r.append(rPr)
        if instr is not None:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = instr
            r.append(it)
        else:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            if kind == "begin":
                fc.set(qn("w:dirty"), "true")
            r.append(fc)
        return r

    p.append(_fld_run("begin"))
    p.append(_fld_run(None, r' TOC \o "1-3" \h \z \u '))
    p.append(_fld_run("separate"))

    # 占位提示（Word 更新域后会替换掉）
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), LATIN_BODY)
    rFonts.set(qn("w:hAnsi"), LATIN_BODY)
    rFonts.set(qn("w:eastAsia"), CJK_BODY)
    rPr.append(rFonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "808080")
    rPr.append(color)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "20")
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = "右键此处 → 更新域，即可生成目录"
    r.append(t)
    p.append(r)

    p.append(_fld_run("end"))

    sdtContent.append(p)
    sdt.append(sdtContent)

    # 插到「目录」标题之后（sectPr 之前）
    if anchor is not None:
        anchor.addnext(sdt)
    else:
        body = doc.element.body
        sectPr = body.find(qn("w:sectPr"))
        if sectPr is not None:
            sectPr.addprevious(sdt)
        else:
            body.append(sdt)


def add_toc_field(doc, toc_entries=None):
    """插入目录。

    toc_entries 为 None 时插入 TOC 域（Word 里可更新）；
    否则直接写入静态目录（标题 + 页码），保证任何阅读器都能看到目录。
    """
    if toc_entries:
        for text, level, page in toc_entries:
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Cm(0.5 * (level - 1))
            pf.space_before = Pt(6 if level == 1 else 0)
            pf.space_after = Pt(1)
            pf.line_spacing = 1.15
            # 制表位（右对齐 + 点线引导）
            pPr = p._p.get_or_add_pPr()
            tabs = OxmlElement("w:tabs")
            tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), "right")
            tab.set(qn("w:leader"), "dot")
            tab.set(qn("w:pos"), "9000")
            tabs.append(tab)
            pPr.append(tabs)
            add_toc_text(p, text, level)
            r = p.add_run("\t" + str(page))
            set_run_fonts(r, LATIN_BODY, CJK_BODY, 10.5 if level == 1 else 10,
                          bold=(level == 1))
        return None

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(10)

    r1 = p.add_run()
    fc1 = OxmlElement("w:fldChar")
    fc1.set(qn("w:fldCharType"), "begin")
    fc1.set(qn("w:dirty"), "true")
    r1._r.append(fc1)

    r2 = p.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r' TOC \o "1-3" \h \z \u '
    r2._r.append(instr)

    r3 = p.add_run()
    fc2 = OxmlElement("w:fldChar")
    fc2.set(qn("w:fldCharType"), "separate")
    r3._r.append(fc2)

    r4 = p.add_run("【目录占位】在 Word 中右键此处 →「更新域」，即可生成带页码的目录。")
    set_run_fonts(r4, LATIN_BODY, CJK_BODY, 9.5, color=RGBColor(0x99, 0x99, 0x99))

    r5 = p.add_run()
    fc3 = OxmlElement("w:fldChar")
    fc3.set(qn("w:fldCharType"), "end")
    r5._r.append(fc3)
    return p


# --------------------------------------------------------------- 块级渲染
def add_code_block(doc, code_lines):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.left_indent = Cm(0.3)
    p.paragraph_format.right_indent = Cm(0.3)
    p.paragraph_format.line_spacing = 1.0
    para_shading(p, "F5F5F5")
    para_border(p, "BFBFBF", 6, sides=("left",))
    for idx, cl in enumerate(code_lines):
        r = p.add_run(cl.replace(" ", "\u00a0"))
        set_run_fonts(r, "Consolas", "微软雅黑", 7.5, color=COLOR_CODE)
        if idx < len(code_lines) - 1:
            r.add_break()
    return p


def _disp_width(s):
    """粗略估算一段文本的显示宽度（以半角字符为单位），用于按内容分配列宽。

    公式里的上下标、\\limits、\\displaystyle 等排版命令不占多少宽度，先去掉再估。
    """
    t = s.replace("$", "")
    t = re.sub(r"\\(limits|displaystyle|left|right|bigl|bigr|Bigl|Bigr|big|Big|,|;|!|quad|qquad)", "", t)
    t = re.sub(r"[_^]\{[^{}]*\}", "", t)     # 上下标不占宽
    t = re.sub(r"[_^][A-Za-z0-9]", "", t)
    t = re.sub(r"\\[a-zA-Z]+", "x", t)      # \dfrac 之类算一个字符
    t = t.replace("{", "").replace("}", "").replace("\\", "")
    w = 0
    for ch in t:
        w += 2 if ord(ch) > 0x2E7F else 1
    return w


def _set_auto_col_widths(table, all_rows, ncol, total=9412):
    """按每列内容的显示宽度分配列宽（不是等列宽）。

    total 为正文可用宽度（twips）：21cm 页宽 - 左右各 2.2cm 边距 ≈ 16.6cm = 9412 twips。
    """
    weights = []
    for j in range(ncol):
        mx = max((_disp_width(r[j]) if j < len(r) else 0) for r in all_rows)
        weights.append(max(mx, 6))
    s = sum(weights)
    widths = [total * w / s for w in weights]
    # 最小列宽 1.5cm（850 twips），不足的补足后从其余列按比例扣
    min_w = 850
    for _ in range(3):
        short = [i for i, w in enumerate(widths) if w < min_w]
        if not short:
            break
        need = sum(min_w - widths[i] for i in short)
        for i in short:
            widths[i] = min_w
        rest = [i for i in range(ncol) if i not in short]
        rest_sum = sum(widths[i] for i in rest)
        if rest_sum <= 0:
            break
        for i in rest:
            widths[i] -= need * widths[i] / rest_sum
    widths = [int(round(w)) for w in widths]

    tbl = table._tbl
    grid = tbl.tblGrid
    for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(w))
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is not None:
        tblW.set(qn("w:w"), str(sum(widths)))
        tblW.set(qn("w:type"), "dxa")
    for row in table.rows:
        for j, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(widths[j]))
            tcW.set(qn("w:type"), "dxa")


def _vcenter(cell):
    """单元格内容垂直居中。"""
    tcPr = cell._tc.get_or_add_tcPr()
    va = tcPr.find(qn("w:vAlign"))
    if va is None:
        va = OxmlElement("w:vAlign")
        tcPr.append(va)
    va.set(qn("w:val"), "center")


def _center_table(table):
    """表格内所有单元格：上下左右居中。"""
    for row in table.rows:
        for c in row.cells:
            _vcenter(c)
            for p in c.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_table(doc, rows):
    header = rows[0]
    body = rows[2:] if len(rows) > 1 and set(rows[1][0].strip()) <= set(":- ") else rows[1:]
    ncol = len(header)
    table = doc.add_table(rows=1, cols=ncol)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    for j, cell_text in enumerate(header):
        cell = table.rows[0].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        add_inline(p, cell_text, base_size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(cell._tc.get_or_add_tcPr(), "1F4E79")

    for i, row in enumerate(body):
        cells = table.add_row().cells
        # 禁止单行跨页断开，避免出现只剩边框的空行
        trPr = cells[0]._tc.getparent().get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        for j in range(ncol):
            txt = row[j] if j < len(row) else ""
            cell = cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.15
            add_inline(p, txt, base_size=9)
            if i % 2 == 1:
                shade(cell._tc.get_or_add_tcPr(), "F4F7FB")
    _center_table(table)
    _set_auto_col_widths(table, [header] + body, ncol)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def split_table_row(line):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    cells, buf = [], []
    i, in_math = 0, False
    while i < len(s):
        ch = s[i]
        if ch == "\\" and i + 1 < len(s) and s[i + 1] == "|":
            buf.append("\\|")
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


def _cell_borders(tc, color, size=24, sides=("left",)):
    """给表格单元格设置边框（整块绘制，不受行高影响）。"""
    tcPr = tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for side in sides:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tcPr.append(borders)


def _cell_margins(tc, left=170, right=140, top=90, bottom=90):
    tcPr = tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def _callout_nested_table(cell, rows, base_size=8.5, total=8600):
    """在 callout 单元格里插入一张真正的 Word 表格（callout 内的 Markdown 表格）。"""
    rows = [split_table_row(r) for r in rows]
    header = rows[0]
    body = rows[2:] if len(rows) > 2 and set(rows[1][0].strip()) <= set(":- |") else rows[1:]
    ncol = len(header)
    t = cell.add_table(rows=1, cols=ncol)
    try:
        t.style = "Table Grid"
    except Exception:
        pass
    t.alignment = WD_TABLE_ALIGNMENT.CENTER

    for j, txt in enumerate(header):
        c = t.rows[0].cells[j]
        c.text = ""
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        add_inline(p, txt, base_size=base_size, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(c._tc.get_or_add_tcPr(), "1F4E79")

    for i, row in enumerate(body):
        cells = t.add_row().cells
        for j in range(ncol):
            txt = row[j] if j < len(row) else ""
            c = cells[j]
            c.text = ""
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.15
            add_inline(p, txt, base_size=base_size)
            if i % 2 == 1:
                shade(c._tc.get_or_add_tcPr(), "F4F7FB")
    _center_table(t)
    _set_auto_col_widths(t, [header] + body, ncol, total=total)
    return t


def add_callout(doc, kind, lines):
    """用 1×1 表格做批注框：单元格底纹 + 左边框，竖线整块绘制，绝不因行高错位。"""
    lines = [l for l in lines if l.strip() != ""]
    if not lines:
        return
    header, color, fill, border = callout_header(kind, lines[0])
    body = lines[1:]
    # 第一行不是标题（是公式/正文）时，把它还给正文，标题只用默认标签
    if not is_callout_title_line(lines[0]):
        header, color, fill, border = callout_header(kind, "")
        body = lines

    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr

    # 去掉表格默认边框，只保留单元格左边框
    tbl_borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        tbl_borders.append(el)
    tblPr.append(tbl_borders)

    # 表格宽度铺满版心
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    tblPr.append(tblW)

    tbl_ind = OxmlElement("w:tblInd")
    tbl_ind.set(qn("w:w"), "0")
    tbl_ind.set(qn("w:type"), "dxa")
    tblPr.append(tbl_ind)

    cell = table.cell(0, 0)
    shade(cell._tc.get_or_add_tcPr(), fill)
    _cell_borders(cell._tc, border, 24, sides=("left",))
    _cell_margins(cell._tc)

    p = cell.paragraphs[0]
    pf = p.paragraph_format
    pf.space_before = Pt(3)
    pf.space_after = Pt(3)
    pf.line_spacing = 1.3

    # 图标单独一个 run（黑体自带这些字形），其余用标题字体
    m_icon = re.match(r"^([^\s\u4e00-\u9fff]+)\s*", header)
    if m_icon and m_icon.group(1):
        icon = m_icon.group(1)
        rest = header[m_icon.end():]
        ri = p.add_run(icon + " ")
        set_run_fonts(ri, LATIN_HEAD, CJK_HEAD, 10, True, color)
        add_inline(p, rest, base_size=10, bold=True, color=color,
                   cjk=CJK_HEAD, latin=LATIN_HEAD)
        p.add_run().add_break()
    else:
        add_inline(p, header, base_size=10, bold=True, color=color,
                   cjk=CJK_HEAD, latin=LATIN_HEAD)
        p.add_run().add_break()

    # 把 body 切成「文本块」与「表格块」：callout 里的 Markdown 表格要转成真表格
    blocks = []
    cur = []
    i = 0
    while i < len(body):
        st = body[i].strip()
        if st.startswith("|") and st.endswith("|"):
            tb = []
            while i < len(body) and body[i].strip().startswith("|"):
                tb.append(body[i].strip())
                i += 1
            if cur:
                blocks.append(("text", cur))
                cur = []
            blocks.append(("table", tb))
            continue
        cur.append(body[i])
        i += 1
    if cur:
        blocks.append(("text", cur))

    def _write_text(par, txtlines, leading_break):
        # 先把 callout 内跨行的 $$ ... $$ 合并成一条（矩阵、长公式常跨行）
        merged = []
        k = 0
        while k < len(txtlines):
            ln = txtlines[k].strip()
            if ln.startswith("$$") and not (len(ln) > 2 and ln.endswith("$$")):
                buf = [ln]
                k += 1
                while k < len(txtlines) and not txtlines[k].strip().endswith("$$"):
                    buf.append(txtlines[k].strip())
                    k += 1
                if k < len(txtlines):
                    buf.append(txtlines[k].strip())
                    k += 1
                merged.append(" ".join(buf))
            else:
                merged.append(txtlines[k])
                k += 1
        for k, ln in enumerate(merged):
            if k > 0 or leading_break:
                par.add_run().add_break()
            m_disp = re.fullmatch(r"\$\$(.+)\$\$", ln.strip())
            if m_disp:
                el = latex_to_math_element(m_disp.group(1), display=False)
                if el is not None:
                    par._p.append(el)
                else:
                    rr = par.add_run(ln.strip())
                    set_run_fonts(rr, LATIN_BODY, CJK_BODY, 10, color=color)
                continue
            add_inline(par, ln, base_size=10)

    first_block = True
    for bk, blines in blocks:
        if bk == "text":
            if first_block:
                _write_text(p, blines, False)
            else:
                par2 = cell.add_paragraph()
                pf2 = par2.paragraph_format
                pf2.space_before = Pt(3)
                pf2.space_after = Pt(3)
                pf2.line_spacing = 1.3
                _write_text(par2, blines, False)
            first_block = False
        else:
            _callout_nested_table(cell, blines)
            first_block = False
    # 若最后一块是表格，单元格必须以段落结尾，补一个空段落
    if blocks and blocks[-1][0] == "table":
        cell.add_paragraph()

    # 表格后补一个极小的空段落，避免与下一段粘连
    gap = doc.add_paragraph()
    gap.paragraph_format.space_before = Pt(0)
    gap.paragraph_format.space_after = Pt(0)
    gap.paragraph_format.line_spacing = 0.5
    gr = gap.add_run("")
    gr.font.size = Pt(2)


def add_quote(doc, lines):
    lines = [l for l in lines if l.strip() != ""]
    if not lines:
        return
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(0.5)
    pf.space_before = Pt(6)
    pf.space_after = Pt(6)
    para_border(p, "A6A6A6", 12, sides=("left",), space="8")
    for idx, ln in enumerate(lines):
        if idx > 0:
            p.add_run().add_break()
        add_inline(p, ln, base_size=10)


def add_display_math(doc, latex):
    el = latex_to_math_element(latex, display=True)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if el is not None:
        p._p.append(el)
    else:
        r = p.add_run(latex)
        set_run_fonts(r, "Cambria Math", CJK_BODY, 10)


def add_image(doc, rel_path, caption):
    path = os.path.join(os.path.dirname(MD_PATH), rel_path.replace("/", os.sep))
    if not os.path.exists(path):
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    width = Cm(14.4) if "global-map" in rel_path else Cm(13.5)
    p.add_run().add_picture(path, width=width)
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(2)
        cp.paragraph_format.space_after = Pt(10)
        add_inline(cp, caption, base_size=9, color=RGBColor(0x60, 0x60, 0x60))


IMG_RE = re.compile(r"^!\[([^\]]*)\]\(([^)]+)\)\s*$")


def parse_front_matter(lines):
    if not lines or lines[0].strip() != "---":
        return {}, lines
    meta, i, key = {}, 1, None
    while i < len(lines) and lines[i].strip() != "---":
        line = lines[i]
        if re.match(r"^[A-Za-z_]+:", line):
            k, v = line.split(":", 1)
            key = k.strip()
            v = v.strip()
            if v:
                meta[key] = v
                key = None
            else:
                meta[key] = []
        elif line.strip().startswith("- ") and key:
            meta[key].append(line.strip()[2:].strip())
        i += 1
    return meta, lines[i + 1:]


# --------------------------------------------------------------- 主流程
def build(toc_entries=None, out_path=None):
    with open(MD_PATH, encoding="utf-8") as f:
        raw = f.read()
    lines = raw.replace("\r\n", "\n").split("\n")
    meta, lines = parse_front_matter(lines)

    doc = Document()
    setup_styles(doc)
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.0)
    add_page_number_footer(doc)
    enable_update_fields(doc)

    i, n = 0, len(lines)
    in_code = False
    code_buf = []
    in_math = False
    math_buf = []
    table_buf = []
    toc_mode = False
    skipped_toc = 0

    def flush_table():
        nonlocal table_buf
        if table_buf:
            add_table(doc, [split_table_row(l) for l in table_buf])
            table_buf = []

    def flush_code():
        nonlocal code_buf, in_code
        if in_code:
            add_code_block(doc, code_buf)
            code_buf = []
            in_code = False

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if stripped.startswith("```"):
            if in_code:
                flush_code()
            else:
                flush_table()
                in_code = True
            i += 1
            continue
        if in_code:
            code_buf.append(line)
            i += 1
            continue

        if stripped.startswith("$$"):
            if in_math:
                math_buf.append(stripped.rstrip("$").rstrip())
                add_display_math(doc, " ".join(x for x in math_buf if x))
                math_buf, in_math = [], False
                i += 1
                continue
            body = stripped[2:]
            if body.rstrip().endswith("$$") and len(body.strip()) > 2:
                add_display_math(doc, body.rstrip()[:-2])
                i += 1
                continue
            flush_table()
            in_math = True
            if body.strip():
                math_buf.append(body)
            i += 1
            continue
        if in_math:
            if stripped.endswith("$$"):
                math_buf.append(stripped[:-2])
                add_display_math(doc, " ".join(x for x in math_buf if x))
                math_buf, in_math = [], False
            else:
                math_buf.append(stripped)
            i += 1
            continue

        if stripped.startswith("|") and stripped.count("|") >= 2:
            table_buf.append(line)
            i += 1
            continue
        else:
            flush_table()

        if stripped == "":
            i += 1
            continue

        if re.fullmatch(r"-{3,}", stripped):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            para_border(p, "D9D9D9", 6, sides=("bottom",))
            i += 1
            continue

        m = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if m:
            level = len(m.group(1))
            text = m.group(2).strip()
            if level == 1:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(16)
                add_inline(p, text, base_size=22, bold=True,
                           color=RGBColor(0x1A, 0x3A, 0x5C),
                           cjk=CJK_HEAD, latin=LATIN_HEAD)
            elif text.startswith("目录"):
                # 目录标题用普通段落，不进入 Word 的自动目录（否则目录里会出现“目录”自己）
                h = doc.add_paragraph()
                h.paragraph_format.space_before = Pt(12)
                h.paragraph_format.space_after = Pt(6)
                add_inline(h, text, base_size=15, bold=True,
                           color=RGBColor(0x1A, 0x3A, 0x5C),
                           cjk=CJK_HEAD, latin=LATIN_HEAD)
                add_toc_sdt(doc, anchor=h._p)
                toc_mode = True
                i += 1
                continue
            else:
                # 层级映射：Markdown 的 ## 章 -> Heading 1，### 小节 -> Heading 2，#### -> Heading 3
                h = doc.add_heading(level=min(level - 1, 3))
                for r in list(h.runs):
                    r._element.getparent().remove(r._element)
                add_inline(h, text, base_size={2: 15, 3: 12.5}.get(level, 11),
                           bold=True, color=RGBColor(0x1A, 0x3A, 0x5C),
                           cjk=CJK_HEAD, latin=LATIN_HEAD)
                # 每章（##）另起一页：给标题段落加「段前分页」
                # 极简版追求紧凑，用 MD2DOCX_NOPAGEBREAK=1 关掉
                if level == 2 and not os.environ.get("MD2DOCX_NOPAGEBREAK"):
                    h.paragraph_format.page_break_before = True
                    h.paragraph_format.space_before = Pt(0)
            i += 1
            continue

        if toc_mode:
            if stripped.startswith("- ") or stripped.startswith("  - "):
                skipped_toc += 1
                i += 1
                continue
            toc_mode = False

        m = IMG_RE.match(stripped)
        if m:
            add_image(doc, m.group(2), m.group(1))
            i += 1
            continue

        m = re.match(r"^>\s*\[!(\w+)\]\s*(.*)$", stripped)
        if m:
            kind = m.group(1).lower()
            body = []
            if m.group(2).strip():
                body.append(m.group(2).strip())
            i += 1
            while i < n:
                nxt = lines[i]
                ns = nxt.strip()
                # 遇到新的 callout 标记就结束当前块（相邻 callout 不能合并）
                if re.match(r"^>\s*\[!\w+\]", ns):
                    break
                if ns.startswith(">"):
                    body.append(re.sub(r"^>\s?", "", ns))
                    i += 1
                elif ns == "":
                    j = i + 1
                    while j < n and lines[j].strip() == "":
                        j += 1
                    if j < n and lines[j].strip().startswith(">"):
                        body.append("")
                        i = j
                    else:
                        break
                else:
                    break
            body = [re.sub(r"^\[!\w+\]\s*", "", b) for b in body]
            add_callout(doc, kind, body)
            continue

        if stripped.startswith(">"):
            body = []
            while i < n and lines[i].strip().startswith(">"):
                body.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            add_quote(doc, body)
            continue

        m = re.match(r"^(\s*)([-*+]|\d+\.)\s+(.*)$", line)
        if m:
            indent = len(m.group(1))
            ordered = bool(re.match(r"\d+\.", m.group(2)))
            style = "List Number" if ordered else "List Bullet"
            p = doc.add_paragraph(style=style)
            p.paragraph_format.left_indent = Cm(0.75 + 0.6 * (indent // 2))
            p.paragraph_format.space_after = Pt(2)
            add_inline(p, m.group(3))
            i += 1
            continue

        p = doc.add_paragraph()
        # 正文首行缩进两个字符（同时写 firstLine 与 firstLineChars，Word/WPS 都认）
        _compact = bool(os.environ.get("MD2DOCX_COMPACT"))
        p.paragraph_format.first_line_indent = Pt(19 if _compact else 21)
        _ind = p._p.get_or_add_pPr().find(qn("w:ind"))
        if _ind is not None:
            _ind.set(qn("w:firstLineChars"), "200")
        add_inline(p, stripped)
        i += 1

    flush_table()
    flush_code()

    target = out_path or DOCX_PATH
    doc.save(target)
    print("saved", target)
    print("skipped toc lines:", skipped_toc)
    return doc


# --------------------------------------------------------------- 目录页码测量
def collect_headings():
    """从 Markdown 中取出需要进目录的标题（H2 / H3），返回 [(text, level)]。"""
    with open(MD_PATH, encoding="utf-8") as f:
        raw = f.read()
    lines = raw.replace("\r\n", "\n").split("\n")
    _, lines = parse_front_matter(lines)
    out = []
    in_code = False
    for line in lines:
        s = line.strip()
        if s.startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            continue
        m = re.match(r"^(#{2,3})\s+(.*)$", s)
        if not m:
            continue
        text = m.group(2).strip()
        if text.startswith("目录"):
            continue
        out.append((text, len(m.group(1)) - 1))
    return out


def plain_text(md_text):
    """去掉 Markdown 标记，得到用于比对的纯文本。"""
    t = re.sub(r"\$[^$]*\$", "", md_text)
    t = t.replace("**", "").replace("`", "")
    t = re.sub(r"\s+", "", t)
    return t


def measure_pages(pdf_path, headings):
    """用 pdfium 逐页取文字，定位每个标题出现的页码。"""
    import pypdfium2 as pdfium
    pdf = pdfium.PdfDocument(pdf_path)
    page_texts = []
    for idx in range(len(pdf)):
        tp = pdf[idx].get_textpage()
        page_texts.append(re.sub(r"\s+", "", tp.get_text_range()))
    pdf.close()

    result = []
    cursor = 0
    for text, level in headings:
        key = plain_text(text)
        # 标题可能很长，取前 12 个字符匹配
        probe = key[:12]
        found = None
        for pi in range(cursor, len(page_texts)):
            if probe and probe in page_texts[pi]:
                found = pi + 1
                cursor = pi
                break
        result.append((text, level, found if found else cursor + 1))
    return result


def build_with_toc():
    """两遍构建：第一遍得到分页，第二遍写入带页码的静态目录。"""
    tmp = os.path.join(HERE, "_pass1.docx")
    build(toc_entries=None, out_path=tmp)

    headings = collect_headings()
    pdf1 = os.path.join(HERE, "_pass1.pdf")
    try:
        convert_to_pdf(tmp, pdf1)
        entries = measure_pages(pdf1, headings)
    except Exception as exc:
        print("warning: PDF conversion unavailable (%s); falling back to native TOC field." % exc)
        build(toc_entries=None, out_path=DOCX_PATH)
        return []

    build(toc_entries=entries, out_path=DOCX_PATH)
    print("toc entries:", len(entries))
    return entries


def convert_to_pdf(docx_path, pdf_path):
    """把 docx 转成 pdf（用于测量页码）。

    优先使用环境变量 MD2DOCX_NODE + MD2DOCX_LO_CLI 指定的 LibreOffice Kit；
    否则尝试系统 PATH 中的 soffice / libreoffice。
    """
    import subprocess
    import shutil

    if os.path.exists(pdf_path):
        os.remove(pdf_path)

    node = os.environ.get("MD2DOCX_NODE")
    cli = os.environ.get("MD2DOCX_LO_CLI")
    if node and cli:
        subprocess.run([node, cli, "convert", "--input", docx_path, "--output", pdf_path],
                       check=True, capture_output=True)
        return pdf_path

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        outdir = os.path.dirname(os.path.abspath(pdf_path))
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", outdir, docx_path],
                       check=True, capture_output=True)
        produced = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
        if produced != os.path.abspath(pdf_path) and os.path.exists(produced):
            os.replace(produced, pdf_path)
        return pdf_path

    raise RuntimeError("no PDF converter found; set MD2DOCX_NODE/MD2DOCX_LO_CLI or install LibreOffice")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Convert Markdown math notes to Word (OMML).")
    ap.add_argument("input", nargs="?", help="input Markdown file (default: example/example.md)")
    ap.add_argument("-o", "--output", help="output .docx file (default: example/example.docx)")
    ap.add_argument("--compact", action="store_true", help="compact layout (smaller body text)")
    ap.add_argument("--no-page-break", action="store_true", help="do not start each H2 on a new page")
    ap.add_argument("--no-toc-pages", action="store_true",
                    help="insert a native Word TOC field instead of two-pass static TOC page numbers")
    args = ap.parse_args()

    if args.input:
        MD_PATH = os.path.abspath(args.input)
    if args.output:
        DOCX_PATH = os.path.abspath(args.output)
    if args.compact:
        os.environ["MD2DOCX_COMPACT"] = "1"
    if args.no_page_break:
        os.environ["MD2DOCX_NOPAGEBREAK"] = "1"

    if args.no_toc_pages:
        build(toc_entries=None, out_path=DOCX_PATH)
    else:
        build_with_toc()
