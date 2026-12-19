"""tex2word 输出的中文排版后处理（面向国内论文/报告）。

处理项（可用开关关闭）：
  1. 题注/标题标签汉化：Figure/Table/Contents/References -> 图/表/目录/参考文献
  2. --caption-space：题注改成“图 1 说明”，去掉英文的冒号
  3. --strip-heading-numbers：去掉 Word 自动标题编号（LaTeX 里 secnumdepth=-1
     或标题自带“一、”时，否则会重复成“1 一、……”）
  4. --indent-chars N：正文段落首行缩进 N 字符（默认 2）
  5. --three-line：booktabs 表格 -> 三线表
  6. --page-numbers：页脚居中页码（PAGE 域）
  7. --body-size / --line-spacing：正文五号（10.5pt）、行距 1.25

用法：
    python zh_docx.py in.docx [-o out.docx] --cn
    python zh_docx.py in.docx -o out.docx --three-line --strip-heading-numbers
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
import zipfile
from copy import deepcopy
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": W}

LABELS = {
    "Figure": "图",
    "Table": "表",
    "Contents": "目录",
    "References": "参考文献",
    "Bibliography": "参考文献",
    "Abstract": "摘要",
    "Appendix": "附录",
    "Algorithm": "算法",
    "Listing": "代码",
}

FOOTER_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W}"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>1</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>"""


def _w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _get_or_make(parent, tag: str):
    el = parent.find(_w(tag))
    if el is None:
        el = etree.SubElement(parent, _w(tag))
    return el


# ECMA-376 CT_PPrBase child sequence (subset that we touch). Word is lenient
# about order but strict validators (and some consumers) are not, and helpers
# above append new children at the end (e.g. w:spacing after w:jc).
_PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]


_RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath",
]
_TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription", "tblPrChange",
]
_TRPR_ORDER = [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
    "ins", "del", "trPrChange",
]
_TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "cellIns", "cellDel", "cellMerge", "tcPrChange",
]
_PROPERTY_ORDERS = {
    "pPr": _PPR_ORDER,
    "rPr": _RPR_ORDER,
    "tblPr": _TBLPR_ORDER,
    "trPr": _TRPR_ORDER,
    "tcPr": _TCPR_ORDER,
}


def _normalize_children(root, local: str, order: list[str]) -> int:
    rank = {_w(name): i for i, name in enumerate(order)}
    n = len(order)
    fixed = 0
    for el in root.iter(_w(local)):
        children = list(el)
        # Sort only known WordprocessingML properties; unknown children (e.g.
        # w14 extensions) keep their relative order at the end.
        ordered = sorted(children, key=lambda c: rank.get(c.tag, n))
        if ordered != children:
            for c in children:
                el.remove(c)
            for c in ordered:
                el.append(c)
            fixed += 1
    return fixed


def normalize_ppr_order(root) -> int:
    """Reorder pPr children into schema order; returns count fixed."""
    return _normalize_children(root, "pPr", _PPR_ORDER)


def normalize_property_order(root) -> int:
    """Reorder pPr/rPr/tblPr/trPr/tcPr children into ECMA-376 schema order."""
    return sum(
        _normalize_children(root, local, order)
        for local, order in _PROPERTY_ORDERS.items()
    )


def _set_border(parent, tag: str, val: str, sz: int = 4) -> None:
    el = _get_or_make(parent, tag)
    el.set(_w("val"), val)
    for attr in ("sz", "space", "color"):
        el.attrib.pop(_w(attr), None)
    if val != "none":
        el.set(_w("sz"), str(sz))
        el.set(_w("space"), "0")
        el.set(_w("color"), "auto")


def _borders_all_hidden(borders) -> bool:
    """True when a table explicitly has all six border sides set to nil/none."""
    sides = ("top", "left", "bottom", "right", "insideH", "insideV")
    nodes = [borders.find(_w(s)) for s in sides]
    if any(n is None for n in nodes):
        return False
    return all((n.get(_w("val")) or "") in ("nil", "none") for n in nodes)


def three_line_tables(root) -> int:
    """把整表全框线改成三线表：顶线/底线加粗，去掉竖线与内部横线，表头下单线。

    原本显式无框线的表格（如 side-by-side minipage 布局表）保持无框线。
    """
    count = 0
    for tbl in root.iter(_w("tbl")):
        tblPr = tbl.find(_w("tblPr"))
        if tblPr is None:
            tblPr = etree.Element(_w("tblPr"))
            tbl.insert(0, tblPr)
        borders = tblPr.find(_w("tblBorders"))
        if borders is not None and _borders_all_hidden(borders):
            continue
        borders = _get_or_make(tblPr, "tblBorders")
        _set_border(borders, "top", "single", 8)
        _set_border(borders, "bottom", "single", 8)
        for tag in ("left", "right", "insideV", "insideH"):
            _set_border(borders, tag, "none")

        rows = tbl.findall(_w("tr"))
        if len(rows) > 1:
            for tc in rows[0].findall(_w("tc")):
                tcPr = tc.find(_w("tcPr"))
                if tcPr is None:
                    tcPr = etree.Element(_w("tcPr"))
                    tc.insert(0, tcPr)
                tcb = _get_or_make(tcPr, "tcBorders")
                _set_border(tcb, "bottom", "single", 4)
        count += 1
    return count


def keep_caption_with_table(root) -> int:
    """表题与表体不分页：给表格前紧邻的 Caption 段落加 keepNext。"""
    hits = 0
    for tbl in root.iter(_w("tbl")):
        prev = tbl.getprevious()
        if prev is None or prev.tag != _w("p"):
            continue
        if _style_of(prev) != "Caption":
            continue
        pPr = _get_or_make(prev, "pPr")
        if pPr.find(_w("keepNext")) is None:
            pPr.insert(0, etree.Element(_w("keepNext")))
            hits += 1
    return hits


def tighten_table_rows(root) -> int:
    """表格单元格用单倍行距：正文的 1.25 倍会把小字号表格撑得过高。"""
    hits = 0
    for tbl in root.iter(_w("tbl")):
        for p in tbl.iter(_w("p")):
            pPr = _get_or_make(p, "pPr")
            sp = _get_or_make(pPr, "spacing")
            sp.set(_w("line"), "240")
            sp.set(_w("lineRule"), "auto")
            sp.set(_w("before"), "0")
            sp.set(_w("after"), "0")
            hits += 1
    return hits


def _run_text(r) -> str:
    return "".join(t.text or "" for t in r.findall(_w("t")))


def _set_run_text(r, text: str) -> None:
    """Replace a run's text (keeps one w:t; preserves leading/trailing spaces)."""
    ts = r.findall(_w("t"))
    if not ts:
        if not text:
            return
        ts = [etree.SubElement(r, _w("t"))]
    for extra in ts[1:]:
        r.remove(extra)
    t = ts[0]
    t.text = text
    space = "{http://www.w3.org/XML/1998/namespace}space"
    if text[:1].isspace() or text[-1:].isspace():
        t.set(space, "preserve")
    else:
        t.attrib.pop(space, None)


def _ensure_rpr(r):
    rpr = r.find(_w("rPr"))
    if rpr is None:
        rpr = etree.Element(_w("rPr"))
        r.insert(0, rpr)  # CT_R: rPr must be the first child
    return rpr


def _set_run_bold(r, bold: bool = True) -> None:
    rpr = _ensure_rpr(r)
    b = rpr.find(_w("b"))
    if bold:
        if b is None:
            b = etree.Element(_w("b"))
            # CT_RPr order: rStyle, rFonts, b, ... -> insert after leading rStyle/rFonts
            idx = 0
            while idx < len(rpr) and rpr[idx].tag in (_w("rStyle"), _w("rFonts")):
                idx += 1
            rpr.insert(idx, b)
        else:
            b.attrib.pop(_w("val"), None)
    elif b is not None:
        b.set(_w("val"), "0")


def _ancestor_paragraph(node):
    parent = node.getparent()
    while parent is not None:
        if parent.tag == _w("p"):
            return parent
        parent = parent.getparent()
    return None


def _paragraph_text(p) -> str:
    return "".join(t.text or "" for t in p.iter(_w("t")))


def _style_of(p) -> str | None:
    st = p.find(f"{_w('pPr')}/{_w('pStyle')}")
    return st.get(_w("val")) if st is not None else None


def _split_runs_at(runs: list, pos: int) -> int:
    """Ensure a run boundary at text offset ``pos``; return run index there."""
    acc = 0
    for i, r in enumerate(runs):
        txt = _run_text(r)
        ln = len(txt)
        if pos == acc:
            return i
        if acc < pos < acc + ln:
            prefix, suffix = txt[: pos - acc], txt[pos - acc :]
            tail = deepcopy(r)
            _set_run_text(r, prefix)
            _set_run_text(tail, suffix)
            parent = r.getparent()
            parent.insert(parent.index(r) + 1, tail)
            runs.insert(i + 1, tail)
            return i + 1
        acc += ln
    return len(runs)


def style_caption_labels(root) -> int:
    """题注标签加粗并用 1em 间隔（对应 labelfont=bf, labelsep=quad）。

    Works whatever the run layout: a caption whose label, colon and body sit in
    one ``w:r`` is split so only the label is bold and ``图 1：说明`` becomes
    ``图 1`` + U+3000 + ``说明``.
    """
    hits = 0
    for p in root.iter(_w("p")):
        if _style_of(p) != "Caption":
            continue
        runs = [r for r in p.iter(_w("r")) if _run_text(r)]
        text = "".join(_run_text(r) for r in runs)
        m = re.match(r"^\s*(图|表)\s*\d+", text)
        if not m:
            continue
        start, end = m.span()
        i0 = _split_runs_at(runs, start)
        i1 = _split_runs_at(runs, end)
        for r in runs[i0:i1]:
            _set_run_bold(r, True)
        # Normalise the separator after the label to one U+3000 (labelsep=quad):
        # consume spaces / colon (half or full width) at the start of the tail.
        if i1 < len(runs):
            tail_text = "".join(_run_text(r) for r in runs[i1:])
            if tail_text.strip():
                sep = re.match(r"^[ \t:：\u3000]*", tail_text)
                consumed = sep.end() if sep else 0
                place = "\u3000"
                for r in runs[i1:]:
                    txt = _run_text(r)
                    if consumed >= len(txt):
                        consumed -= len(txt)
                        if place:
                            _set_run_text(r, place)
                            place = ""
                        else:
                            _set_run_text(r, "")
                    else:
                        rest = txt[consumed:]
                        consumed = 0
                        if place:
                            _set_run_text(r, place + rest)
                            place = ""
                        else:
                            _set_run_text(r, rest)
        hits += 1
    return hits


_LABEL_PARA_STYLES = {"Caption", "Abstract", "Title", "Subtitle"}


def localize_labels(root) -> int:
    hits = 0
    for t in root.iter(_w("t")):
        text = t.text
        if not text:
            continue
        stripped = text.strip()
        if stripped not in LABELS:
            continue
        p = _ancestor_paragraph(t)
        if p is not None:
            if _in_table(p):
                continue  # a data cell that happens to contain "Table"
            style = _style_of(p) or ""
            styled = style.startswith("Heading") or style in _LABEL_PARA_STYLES
            # A Normal paragraph gets translated only when the label is its whole
            # text (TOC headings like "Contents"); an English prose sentence
            # containing the word "Figure"/"Table" stays untouched.
            if not styled and _paragraph_text(p).strip() != stripped:
                continue
        lead = text[: len(text) - len(text.lstrip())]
        trail = text[len(text.rstrip()) :]
        t.text = lead + LABELS[stripped] + trail
        hits += 1
    return hits


def caption_separators(root) -> int:
    """Caption 段落里的 “: ” -> 空格（对应 LaTeX labelsep=quad）。"""
    hits = 0
    for p in root.iter(_w("p")):
        if _style_of(p) != "Caption":
            continue
        for t in p.iter(_w("t")):
            if t.text in (": ", ":", ":  "):
                t.text = " "
                hits += 1
    return hits


#: Headings whose text already carries its own numbering ("一、", "（一）", "1.2",
#: "第一章", ...). Only these must lose Word's automatic number under --cn; a
#: plain numbered LaTeX section ("Introduction") keeps its auto number.
_NUMBERED_HEADING_TEXT_RE = re.compile(
    r"^\s*(?:"
    r"[一二三四五六七八九十百]+[、.．]"
    r"|[（(][一二三四五六七八九十百\d]+[）)]"
    r"|第[一二三四五六七八九十百\d]+[章节篇部分]"
    r"|\d+(?:[.．]\d+)*[、.．)]\s*"
    r"|\d+(?:[.．]\d+)+"
    r"|\d+\s+"
    r"|[A-Z][.、]\s+"
    r")"
)


def _numbered_heading_text(p) -> bool:
    text = "".join(t.text or "" for t in p.iter(_w("t")))
    return bool(_NUMBERED_HEADING_TEXT_RE.match(text))


def strip_heading_numbers(root, only_if_text_numbered: bool = False) -> int:
    """Remove auto numbering from Heading paragraphs.

    ``only_if_text_numbered`` restricts it to headings whose own text already
    starts with a number ("一、问题", "1.1 背景"): safe for --cn. Without it
    every Heading loses its auto number (the explicit CLI switch).
    """
    hits = 0
    for p in root.iter(_w("p")):
        style = _style_of(p) or ""
        if not style.startswith("Heading"):
            continue
        if only_if_text_numbered and not _numbered_heading_text(p):
            continue
        pPr = p.find(_w("pPr"))
        if pPr is None:
            continue
        numPr = pPr.find(_w("numPr"))
        if numPr is not None:
            pPr.remove(numPr)
            hits += 1
    return hits


def _in_table(p) -> bool:
    parent = p.getparent()
    while parent is not None:
        if parent.tag == _w("tbl"):
            return True
        parent = parent.getparent()
    return False


def indent_body(root, chars: int) -> int:
    if chars <= 0:
        return 0
    hits = 0
    for p in root.iter(_w("p")):
        # Table cells already have narrow columns; a 2-char first-line indent
        # there eats the whole cell and forces every label to wrap.
        if _in_table(p):
            continue
        style = _style_of(p)
        if style not in (None, "Normal", "BodyText"):
            continue
        if not "".join(t.text or "" for t in p.iter(_w("t"))).strip():
            continue
        pPr = _get_or_make(p, "pPr")
        if pPr.find(_w("numPr")) is not None:
            continue  # numbered/bulleted list item: no first-line body indent
        jc = pPr.find(_w("jc"))
        if jc is not None and jc.get(_w("val")) in ("center", "end", "right"):
            continue
        ind = _get_or_make(pPr, "ind")
        ind.set(_w("firstLineChars"), str(chars * 100))
        ind.set(_w("firstLine"), str(chars * 210))
        hits += 1
    return hits


def hang_references(root, chars: int = 2) -> int:
    """参考文献条目用悬挂缩进（对应 LaTeX 的 \\hangindent=2em\\hangafter=1）。

    从“参考文献”标题后的第一段开始，到文末（或下一个一级标题）为止。
    """
    body = root.find(_w("body"))
    if body is None:
        return 0
    hits = 0
    in_refs = False
    twips = str(chars * 210)
    for p in body.iter(_w("p")):
        text = "".join(t.text or "" for t in p.iter(_w("t"))).strip()
        if not in_refs:
            if text.replace(" ", "") == "参考文献":
                in_refs = True
            continue
        if (_style_of(p) or "").startswith("Heading"):
            break
        if not text:
            continue
        pPr = _get_or_make(p, "pPr")
        ind = pPr.find(_w("ind"))
        if ind is None:
            ind = etree.SubElement(pPr, _w("ind"))
        # A bibliography paragraph tex2word already laid out (numeric \bibitem
        # entries: left/hanging 480 matching [1]\t) keeps its own indent.
        if ind.get(_w("left")) is not None or ind.get(_w("hanging")) is not None:
            continue
        for attr in ("firstLine", "firstLineChars"):
            ind.attrib.pop(_w(attr), None)
        ind.set(_w("left"), twips)
        ind.set(_w("hanging"), twips)
        hits += 1
    return hits


def body_defaults(styles_root, size_pt: float | None, line: float | None) -> int:
    dd = styles_root.find(_w("docDefaults"))
    if dd is None:
        return 0
    changed = 0
    if size_pt:
        rpr = dd.find(f"{_w('rPrDefault')}/{_w('rPr')}")
        if rpr is not None:
            sz = rpr.find(_w("sz"))
            if sz is None:
                sz = etree.SubElement(rpr, _w("sz"))
            sz.set(_w("val"), str(int(round(size_pt * 2))))
            changed += 1
    if line:
        ppr = dd.find(f"{_w('pPrDefault')}/{_w('pPr')}")
        if ppr is not None:
            sp = ppr.find(_w("spacing"))
            if sp is None:
                sp = etree.SubElement(ppr, _w("spacing"))
            sp.set(_w("line"), str(int(round(line * 240))))
            sp.set(_w("lineRule"), "auto")
            sp.set(_w("after"), "0")
            changed += 1
    return changed


def add_page_numbers(root_doc, root_rels, root_ct) -> bool:
    """加页脚 PAGE 域；返回是否改动。

    多节文档（例如 twocolumn + figure* 的连续分节）每个 sectPr 都要有
    footerReference，否则只有最后一节显示页码；已有 footerReference 的节保留原样。
    """
    def has_default_footer(sect) -> bool:
        return any(
            (fr.get(_w("type")) or "default") == "default"
            for fr in sect.findall(_w("footerReference"))
        )

    sects = [s for s in root_doc.iter(_w("sectPr")) if not has_default_footer(s)]
    if not sects:
        return False

    pkg_rel = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
    existing = {r.get("Id") for r in root_rels}
    n = 1
    while f"rId{n}" in existing:
        n += 1
    rel_id = f"rId{n}"
    el = etree.SubElement(root_rels, pkg_rel)
    el.set("Id", rel_id)
    el.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer")
    el.set("Target", "footer1.xml")

    ref_tag = _w("footerReference")
    for sect in sects:
        ref = etree.Element(ref_tag)
        ref.set(_w("type"), "default")
        ref.set(f"{{{R}}}id", rel_id)
        # headerReference/footerReference must come before the other sectPr
        # children, after any existing header/footer references.
        idx = 0
        for i, child in enumerate(sect):
            if child.tag in (_w("headerReference"), ref_tag):
                idx = i + 1
            else:
                break
        sect.insert(idx, ref)

    ct = "{http://schemas.openxmlformats.org/package/2006/content-types}"
    ov = etree.SubElement(root_ct, f"{ct}Override")
    ov.set("PartName", "/word/footer1.xml")
    ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")
    return True


def center_title(root, size_pt: float = 16.0) -> int:
    """第一个标题之前的“全加粗”段落当作题目：居中、取消缩进、设字号。"""
    body = root.find(_w("body"))
    if body is None:
        return 0
    hits = 0
    for p in body.iter(_w("p")):
        if (_style_of(p) or "").startswith("Heading"):
            break
        runs = [r for r in p.iter(_w("r")) if (r.findtext(_w("t")) or "").strip()]
        if not runs:
            continue
        def bold(r) -> bool:
            b = r.find(f"{_w('rPr')}/{_w('b')}")
            return b is not None and b.get(_w("val"), "true") not in ("0", "false")
        if not all(bold(r) for r in runs):
            continue
        pPr = _get_or_make(p, "pPr")
        ind = pPr.find(_w("ind"))
        if ind is not None:
            pPr.remove(ind)
        jc = _get_or_make(pPr, "jc")
        jc.set(_w("val"), "center")
        for r in runs:
            rPr = _get_or_make(r, "rPr")
            sz = _get_or_make(rPr, "sz")
            sz.set(_w("val"), str(int(size_pt * 2)))
        hits += 1
    return hits


def _column_weights(tbl, ncols: int) -> list[float]:
    """按每列最长单元格文字量给出权重，用于分配 tabularx 的 X/auto 列宽度。"""
    import unicodedata

    def width_of(s: str) -> int:
        return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in s)

    longest = [4] * ncols
    for tr in tbl.findall(_w("tr")):
        for i, tc in enumerate(tr.findall(_w("tc"))):
            if i >= ncols:
                break
            text = "".join(t.text or "" for t in tc.iter(_w("t")))
            if text.strip():
                longest[i] = max(longest[i], min(width_of(text.strip()), 40))
    return [float(v) for v in longest]


def fix_table_widths(root) -> int:
    """给没有宽度的列分配宽度，并把表格固定到版心宽度。

    tex2word 对 tabularx 的 X 列、l/c/r 列不写 gridCol 宽度，Word 会按自动布局
    把多列表格挤成一条；这里按版心宽度把剩余空间平均分给缺宽度的列。
    """
    sect = root.find(f"{_w('body')}/{_w('sectPr')}")
    twips = 8300
    if sect is not None:
        pg = sect.find(_w("pgSz"))
        mar = sect.find(_w("pgMar"))
        if pg is not None:
            total = int(pg.get(_w("w"), "11906"))
            if mar is not None:
                total -= int(mar.get(_w("left"), "1701")) + int(mar.get(_w("right"), "1701"))
            twips = total

    changed = 0
    for tbl in root.iter(_w("tbl")):
        grid = tbl.find(_w("tblGrid"))
        if grid is None:
            continue
        cols = grid.findall(_w("gridCol"))
        if not cols:
            continue
        widths = [int(c.get(_w("w"))) if c.get(_w("w")) else None for c in cols]
        weights = _column_weights(tbl, len(cols))
        wsum = sum(weights) or len(weights)
        widths = [w if w else max(int(twips * weights[i] / wsum), 1000) for i, w in enumerate(widths)]

        # 尽量不窄于 1000 twips（约 5 个半角字符）；超版心时从最宽的列里扣。
        # 分配截断余数，保证 sum(widths) 真正降到版心宽度以内。
        total = sum(widths)
        excess = total - twips
        if excess > 0:
            while excess > 0:
                wide = [i for i, w in enumerate(widths) if w > 1000]
                if not wide:
                    break
                room = sum(widths[i] - 1000 for i in wide)
                take = min(excess, room)
                raw = [(widths[i] - 1000) * take / room for i in wide]
                cuts = [int(x) for x in raw]
                rem = take - sum(cuts)
                order = sorted(range(len(wide)), key=lambda k: raw[k] - cuts[k], reverse=True)
                for k in order[:rem]:
                    cuts[k] += 1
                for k, i in enumerate(wide):
                    widths[i] -= cuts[k]
                if take <= 0:
                    break
                excess = sum(widths) - twips
            total = sum(widths)
        for c, w in zip(cols, widths):
            c.set(_w("w"), str(w))

        page_twips = 15840
        if sect is not None:
            pg = sect.find(_w("pgSz"))
            mar = sect.find(_w("pgMar"))
            if pg is not None:
                page_twips = int(pg.get(_w("h"), "15840"))
                if mar is not None:
                    page_twips -= int(mar.get(_w("top"), "1440")) + int(
                        mar.get(_w("bottom"), "1440")
                    )
        for tr in tbl.findall(_w("tr")):
            trPr = tr.find(_w("trPr"))
            if trPr is None:
                trPr = etree.Element(_w("trPr"))
                tr.insert(0, trPr)
            # A row taller than the page cannot honour cantSplit (Word would
            # clip it); only pin rows safely shorter than the text area.
            if (
                trPr.find(_w("cantSplit")) is None
                and not _row_likely_taller_than_page(tr, widths, page_twips)
            ):
                trPr.insert(0, etree.Element(_w("cantSplit")))

        tblPr = tbl.find(_w("tblPr"))
        if tblPr is None:
            tblPr = etree.Element(_w("tblPr"))
            tbl.insert(0, tblPr)
        tblW = _get_or_make(tblPr, "tblW")
        tblW.set(_w("w"), str(total))
        tblW.set(_w("type"), "dxa")
        layout = _get_or_make(tblPr, "tblLayout")
        layout.set(_w("type"), "fixed")
        # Slightly tighter side padding (4.5pt vs Word's 5.4pt) so a one-line
        # header such as "积极情感占比(%)" does not wrap in a 7-column table.
        mar = _get_or_make(tblPr, "tblCellMar")
        for side, val in (("left", 90), ("right", 90), ("top", 0), ("bottom", 0)):
            el = _get_or_make(mar, side)
            el.set(_w("w"), str(val))
            el.set(_w("type"), "dxa")
        changed += 1
    return changed


def _row_likely_taller_than_page(tr, widths: list[int], page_twips: int) -> bool:
    """粗估行高是否可能超过版心高度（超过时不应加 cantSplit）。

    以 10pt 字号、每半角单位约 200 twips、行高 360 twips 估算；宁可高估。
    """
    import unicodedata

    limit = int(page_twips * 0.85)
    col = 0
    cells = tr.findall(_w("tc"))
    for tc in cells:
        tcpr = tc.find(_w("tcPr"))
        span = 1
        if tcpr is not None:
            gs = tcpr.find(_w("gridSpan"))
            if gs is not None:
                try:
                    span = max(int(gs.get(_w("val"), "1")), 1)
                except ValueError:
                    span = 1
        col_w = sum(widths[col : col + span]) or 1000
        col += span
        cap = max((col_w - 180) // 200, 1)
        lines = 0
        for p in tc.findall(_w("p")):
            text = "".join(t.text or "" for t in p.iter(_w("t")))
            units = sum(
                2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in text
            )
            lines += max(1, -(-units // cap))
        if lines * 360 + 80 > limit:
            return True
    return False


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    ap.add_argument("--cn", action="store_true", help="国内论文常用版式（= 下列各项全开）")
    ap.add_argument("--no-labels", action="store_true", help="不汉化题注标签")
    ap.add_argument("--caption-space", action="store_true", help="题注用空格代替冒号")
    ap.add_argument("--strip-heading-numbers", action="store_true", help="去掉自动标题编号")
    ap.add_argument("--indent-chars", type=int, default=0, help="正文首行缩进字符数")
    ap.add_argument("--three-line", action="store_true", help="表格改三线表")
    ap.add_argument("--fit-tables", action="store_true", help="表格按版心宽度分配列宽")
    ap.add_argument("--page-numbers", action="store_true", help="页脚加页码")
    ap.add_argument("--center-title", action="store_true", help="题目居中并放大")
    ap.add_argument("--title-size", type=float, default=16.0, help="题目字号 pt（默认三号）")
    ap.add_argument("--body-size", type=float, default=None, help="正文字号 pt")
    ap.add_argument("--line-spacing", type=float, default=None, help="行距倍数")
    args = ap.parse_args()

    explicit_strip_numbers = args.strip_heading_numbers
    if args.cn:
        args.caption_space = True
        args.strip_heading_numbers = True
        args.three_line = True
        args.fit_tables = True
        args.page_numbers = True
        args.center_title = True
        args.indent_chars = args.indent_chars or 2
        args.body_size = args.body_size or 10.5
        args.line_spacing = args.line_spacing or 1.25

    src = Path(args.input)
    dst = Path(args.output) if args.output else src.with_name(src.stem + ".zh" + src.suffix)
    if dst.resolve() == src.resolve():
        print("输出不能与输入相同", file=sys.stderr)
        return 2

    stats = {"labels": 0, "tables": 0, "heads": 0, "indent": 0, "captions": 0, "styles": 0, "titles": 0, "widths": 0}
    footer_added = False
    tmp = dst.with_suffix(dst.suffix + ".tmp")

    with zipfile.ZipFile(src) as zin:
        order = [i.filename for i in zin.infolist()]
        data = {name: zin.read(name) for name in order}

    if "word/document.xml" in data:
        root = etree.fromstring(data["word/document.xml"])
        if not args.no_labels:
            stats["labels"] = localize_labels(root)
        if args.caption_space:
            stats["captions"] = caption_separators(root)
            style_caption_labels(root)
        if args.strip_heading_numbers:
            stats["heads"] = strip_heading_numbers(
                root, only_if_text_numbered=args.cn and not explicit_strip_numbers
            )
        if args.center_title:
            stats["titles"] = center_title(root, args.title_size)
        if args.indent_chars:
            stats["indent"] = indent_body(root, args.indent_chars)
        hang_references(root)
        if args.three_line:
            stats["tables"] = three_line_tables(root)
        if args.fit_tables:
            stats["widths"] = fix_table_widths(root)
            tighten_table_rows(root)
            keep_caption_with_table(root)
        if args.page_numbers and "word/footer1.xml" not in data:
            rels = etree.fromstring(data["word/_rels/document.xml.rels"])
            ct = etree.fromstring(data["[Content_Types].xml"])
            if add_page_numbers(root, rels, ct):
                footer_added = True
                data["word/_rels/document.xml.rels"] = etree.tostring(
                    rels, xml_declaration=True, encoding="UTF-8", standalone=True
                )
                data["[Content_Types].xml"] = etree.tostring(
                    ct, xml_declaration=True, encoding="UTF-8", standalone=True
                )
        normalize_property_order(root)
        data["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    if not args.no_labels:
        # Also localize standalone labels in headers/footers (e.g. a running
        # head "References"), not only the main document part.
        for name in list(data):
            if re.match(r"^word/(?:header|footer)[^/]*\.xml$", name):
                hroot = etree.fromstring(data[name])
                if localize_labels(hroot):
                    stats["labels"] += 1
                    data[name] = etree.tostring(
                        hroot, xml_declaration=True, encoding="UTF-8", standalone=True
                    )

    if "word/styles.xml" in data and (args.body_size or args.line_spacing):
        sroot = etree.fromstring(data["word/styles.xml"])
        stats["styles"] = body_defaults(sroot, args.body_size, args.line_spacing)
        data["word/styles.xml"] = etree.tostring(
            sroot, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in order:
            zout.writestr(name, data[name])
        if footer_added:
            zout.writestr("word/footer1.xml", FOOTER_XML)

    shutil.move(tmp, dst)
    print(
        f"{dst}  标签 {stats['labels']}，题目 {stats['titles']}，题注分隔 {stats['captions']}，"
        f"标题编号 {stats['heads']}，首行缩进 {stats['indent']}，"
        f"三线表 {stats['tables']}，页码 {'有' if footer_added else '无'}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
