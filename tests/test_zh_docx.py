"""Tests for tools/zh_docx.py (Chinese post-processing of converted docx)."""

from __future__ import annotations

import importlib.util
import zipfile
from pathlib import Path

from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("zh_docx", ROOT / "tools" / "zh_docx.py")
zh = importlib.util.module_from_spec(SPEC)
assert SPEC.loader is not None
SPEC.loader.exec_module(zh)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def _p(text: str, *, style: str | None = None, ind: str | None = None):
    p = etree.Element(f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    if style:
        etree.SubElement(ppr, f"{W}pStyle").set(f"{W}val", style)
    if ind == "first":
        el = etree.SubElement(ppr, f"{W}ind")
        el.set(f"{W}firstLineChars", "200")
        el.set(f"{W}firstLine", "420")
    r = etree.SubElement(p, f"{W}r")
    etree.SubElement(r, f"{W}t").text = text
    return p


def _body(*children):
    root = etree.Element(f"{W}document")
    body = etree.SubElement(root, f"{W}body")
    for c in children:
        body.append(c)
    return root


def test_normalize_ppr_order_moves_spacing_before_jc():
    root = _body(_p("正文", style="Normal"))
    ppr = root.find(f".//{W}pPr")
    etree.SubElement(ppr, f"{W}spacing").set(f"{W}line", "240")
    etree.SubElement(ppr, f"{W}jc").set(f"{W}val", "center")
    assert [c.tag.split("}")[1] for c in ppr] == ["pStyle", "spacing", "jc"]

    # Simulate a helper appending w:spacing after w:jc (the bug).
    ppr2 = root.find(f".//{W}pPr")
    ppr2.remove(ppr2.find(f"{W}spacing"))
    etree.SubElement(ppr2, f"{W}spacing").set(f"{W}line", "240")
    assert [c.tag.split("}")[1] for c in ppr2] == ["pStyle", "jc", "spacing"]

    fixed = zh.normalize_ppr_order(root)
    assert fixed == 1
    assert [c.tag.split("}")[1] for c in ppr2] == ["pStyle", "spacing", "jc"]


def test_hang_references_applies_hanging_indent_and_stops_at_next_heading():
    root = _body(
        _p("引言", style="Heading1"),
        _p("正文", ind="first"),
        _p("参考文献", style="Heading1"),
        _p("董晨宇（2018）。文一。", ind="first"),
        _p("Collins, R. (2004). Interaction ritual chains.", ind="first"),
        _p("六、附录", style="Heading1"),
        _p("附录正文", ind="first"),
    )
    hits = zh.hang_references(root)
    assert hits == 2
    body = root.find(f"{W}body")
    paras = body.findall(f"{W}p")
    assert paras[1].find(f"{W}pPr/{W}ind") is not None  # before refs untouched
    for p in paras[3:5]:
        ind = p.find(f"{W}pPr/{W}ind")
        assert ind.get(f"{W}left") == "420"
        assert ind.get(f"{W}hanging") == "420"
        assert ind.get(f"{W}firstLine") is None
        assert ind.get(f"{W}firstLineChars") is None
    # paragraph after the heading that ends the reference section keeps its indent
    ind_tail = paras[6].find(f"{W}pPr/{W}ind")
    assert ind_tail.get(f"{W}firstLine") == "420"


def test_hang_references_keeps_existing_numeric_bibliography_indent():
    root = _body(
        _p("参考文献", style="Heading1"),
        _p("[1]\tFirst entry"),
        _p("董晨宇（2018）。文一。", ind="first"),
    )
    entries = root.find(f"{W}body").findall(f"{W}p")[1:]
    # tex2word's numeric \bibitem layout: left/hanging 480
    ind0 = etree.Element(f"{W}ind")
    ind0.set(f"{W}left", "480")
    ind0.set(f"{W}hanging", "480")
    entries[0].find(f"{W}pPr").append(ind0)
    assert zh.hang_references(root) == 1
    assert entries[0].find(f"{W}pPr/{W}ind").get(f"{W}left") == "480"
    assert entries[0].find(f"{W}pPr/{W}ind").get(f"{W}hanging") == "480"
    ind1 = entries[1].find(f"{W}pPr/{W}ind")
    assert ind1.get(f"{W}left") == "420" and ind1.get(f"{W}hanging") == "420"


def test_strip_heading_numbers_smart_mode_keeps_real_numbered_sections():
    root = _body(
        _p("Introduction", style="Heading1"),
        _p("一、问题的提出", style="Heading1"),
        _p("1.2 研究设计", style="Heading2"),
    )
    for p in root.iter(f"{W}p"):
        ppr = p.find(f"{W}pPr")
        num = etree.SubElement(ppr, f"{W}numPr")
        etree.SubElement(num, f"{W}ilvl").set(f"{W}val", "0")
        etree.SubElement(num, f"{W}numId").set(f"{W}val", "1")
    assert zh.strip_heading_numbers(root, only_if_text_numbered=True) == 2
    paras = root.find(f"{W}body").findall(f"{W}p")
    assert paras[0].find(f"{W}pPr/{W}numPr") is not None  # keeps Word number
    assert paras[1].find(f"{W}pPr/{W}numPr") is None
    assert paras[2].find(f"{W}pPr/{W}numPr") is None


def _sect(width="8300", height="15840", left="0", right="0", top="0", bottom="0"):
    sect = etree.Element(f"{W}sectPr")
    pg = etree.SubElement(sect, f"{W}pgSz")
    pg.set(f"{W}w", width)
    pg.set(f"{W}h", height)
    mar = etree.SubElement(sect, f"{W}pgMar")
    for k, v in (("left", left), ("right", right), ("top", top), ("bottom", bottom)):
        mar.set(f"{W}{k}", v)
    return sect


def _caption_p(text: str, style: str = "Caption"):
    p = etree.Element(f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    etree.SubElement(ppr, f"{W}pStyle").set(f"{W}val", style)
    r = etree.SubElement(p, f"{W}r")
    etree.SubElement(r, f"{W}t").text = text
    return p


def test_style_caption_labels_splits_single_run_and_bolds_only_label():
    root = _body(
        _caption_p("图1：完整题注"),
        _caption_p("表 2: 说明文字"),
    )
    assert zh.style_caption_labels(root) == 2
    p1, p2 = root.find(f"{W}body").findall(f"{W}p")
    runs1 = p1.findall(f"{W}r")
    assert ["".join(r.itertext()) for r in runs1] == ["图1", "\u3000完整题注"]
    assert runs1[0].find(f"{W}rPr/{W}b") is not None
    assert runs1[1].find(f"{W}rPr/{W}b") is None
    # rPr must stay the first child of any run that has one
    assert runs1[0][0].tag == f"{W}rPr"
    runs2 = p2.findall(f"{W}r")
    assert ["".join(r.itertext()) for r in runs2] == ["表 2", "\u3000说明文字"]
    assert runs2[0].find(f"{W}rPr/{W}b") is not None
    assert runs2[1].find(f"{W}rPr/{W}b") is None
    for r in runs1 + runs2:
        if r.find(f"{W}rPr") is not None:
            assert r[0].tag == f"{W}rPr"


def test_localize_labels_respects_context_and_table_cells():
    root = _body(
        _p("See Figure and Table words."),
        _p("Contents"),
        _p("References", style="Heading1"),
        _p("Abstract", style="Abstract"),
        _caption_p("Figure "),
        _p("Table", style="Caption"),
    )
    tbl = etree.SubElement(root.find(f"{W}body"), f"{W}tbl")
    tr = etree.SubElement(tbl, f"{W}tr")
    tc = etree.SubElement(tr, f"{W}tc")
    cellp = etree.SubElement(tc, f"{W}p")
    cellr = etree.SubElement(cellp, f"{W}r")
    etree.SubElement(cellr, f"{W}t").text = "Table"
    hits = zh.localize_labels(root)
    texts = ["".join(p.itertext()) for p in root.iter(f"{W}p")]
    assert texts[0] == "See Figure and Table words."  # prose untouched
    assert texts[1] == "目录"
    assert texts[2] == "参考文献"
    assert texts[3] == "摘要"
    assert texts[4] == "图 "  # Caption label run
    assert texts[6] == "Table"  # table cell data untouched
    assert hits == 5


def test_cli_localizes_header_and_footer_labels(tmp_path, monkeypatch):
    from tex2word import convert_source

    raw = tmp_path / "raw.docx"
    out = tmp_path / "out.docx"
    raw.write_bytes(convert_source(r"\begin{document}正文\end{document}").docx)
    # add a header part containing a standalone "References" run
    import shutil
    shutil.copy(raw, out)
    with zipfile.ZipFile(out, "a") as z:
        z.writestr(
            "word/header1.xml",
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:hdr xmlns:w="{W_NS}"><w:p><w:r><w:t>References</w:t></w:r></w:p></w:hdr>',
        )
    monkeypatch.setattr(
        "sys.argv", ["zh_docx.py", str(out), "-o", str(tmp_path / "final.docx")]
    )
    assert zh.main() == 0
    hdr = zipfile.ZipFile(tmp_path / "final.docx").read("word/header1.xml").decode()
    assert "参考文献" in hdr and ">References<" not in hdr


def test_fix_table_widths_excess_shrink_reaches_content_width():
    tbl = etree.Element(f"{W}tbl")
    tblpr = etree.SubElement(tbl, f"{W}tblPr")
    etree.SubElement(tblpr, f"{W}tblW").set(f"{W}w", "0")
    grid = etree.SubElement(tbl, f"{W}tblGrid")
    for w in ("4001", "4001", "4001"):
        etree.SubElement(grid, f"{W}gridCol").set(f"{W}w", w)
    tr = etree.SubElement(tbl, f"{W}tr")
    for txt in ("a", "b", "c"):
        tc = etree.SubElement(tr, f"{W}tc")
        p = etree.SubElement(tc, f"{W}p")
        r = etree.SubElement(p, f"{W}r")
        etree.SubElement(r, f"{W}t").text = txt
    body = etree.SubElement(etree.Element(f"{W}document"), f"{W}body")
    body.append(tbl)
    body.append(_sect())
    root = body.getparent()
    assert zh.fix_table_widths(root) == 1
    widths = [int(c.get(f"{W}w")) for c in grid.findall(f"{W}gridCol")]
    assert sum(widths) <= 8300
    assert sum(widths) == int(tblpr.find(f"{W}tblW").get(f"{W}w"))


def test_fix_table_widths_skips_cantsplit_for_row_taller_than_page():
    tbl = etree.Element(f"{W}tbl")
    etree.SubElement(tbl, f"{W}tblPr")
    grid = etree.SubElement(tbl, f"{W}tblGrid")
    etree.SubElement(grid, f"{W}gridCol").set(f"{W}w", "5000")
    rows = []
    for text in ("短行", "长" * 3000):
        tr = etree.SubElement(tbl, f"{W}tr")
        tc = etree.SubElement(tr, f"{W}tc")
        p = etree.SubElement(tc, f"{W}p")
        r = etree.SubElement(p, f"{W}r")
        etree.SubElement(r, f"{W}t").text = text
        rows.append(tr)
    body = etree.SubElement(etree.Element(f"{W}document"), f"{W}body")
    body.append(tbl)
    body.append(_sect(height="12000"))
    zh.fix_table_widths(body.getparent())
    assert rows[0].find(f"{W}trPr/{W}cantSplit") is not None
    assert rows[1].find(f"{W}trPr/{W}cantSplit") is None


def test_indent_body_skips_table_cells_and_table_helpers():
    root = _body()
    body = root.find(f"{W}body")
    body.append(_p("正文段落"))
    tbl = etree.SubElement(body, f"{W}tbl")
    tr = etree.SubElement(tbl, f"{W}tr")
    tc = etree.SubElement(tr, f"{W}tc")
    cellp = _p("单元格")
    tc.append(cellp)
    body.append(_sect())
    cap = _caption_p("表 1 示例")
    tbl.addprevious(cap)
    assert zh.indent_body(root, 2) == 1
    assert body.find(f"{W}p/{W}pPr/{W}ind") is not None
    assert cellp.find(f"{W}pPr/{W}ind") is None
    assert zh.tighten_table_rows(root) == 1
    sp = cellp.find(f"{W}pPr/{W}spacing")
    assert sp.get(f"{W}line") == "240" and sp.get(f"{W}before") == "0"
    assert zh.keep_caption_with_table(root) == 1
    assert cap.find(f"{W}pPr/{W}keepNext") is not None
    zh.normalize_ppr_order(root)
    assert [c.tag.split("}")[1] for c in cap.find(f"{W}pPr")] == ["pStyle", "keepNext"]


def test_caption_separators_and_strip_numbers_explicit():
    root = _body(_caption_p(": "), _p("1. 标题", style="Heading1"))
    # caption_separators only rewrites a colon-only text node
    assert zh.caption_separators(root) == 1
    p1 = root.find(f"{W}body").findall(f"{W}p")[1]
    ppr = p1.find(f"{W}pPr")
    etree.SubElement(ppr, f"{W}numPr")
    # explicit unconditional strip removes numPr even without a text marker
    ppr.find(f"{W}numPr").append(etree.Element(f"{W}ilvl"))
    h1 = _p("Introduction", style="Heading1")
    hp = etree.SubElement(h1.find(f"{W}pPr"), f"{W}numPr")
    root.find(f"{W}body").append(h1)
    assert zh.strip_heading_numbers(root) == 2
    assert root.find(f"{W}body").findall(f"{W}p")[1].find(f"{W}pPr/{W}numPr") is None
    assert h1.find(f"{W}pPr/{W}numPr") is None


def test_hang_references_noop_without_reference_heading():
    root = _body(_p("正文", ind="first"))
    assert zh.hang_references(root) == 0


def test_cli_cn_postprocess_produces_valid_docx(tmp_path, monkeypatch):
    from tex2word import convert_source
    from tex2word.validate import validate_docx

    raw = tmp_path / "raw.docx"
    out = tmp_path / "out.docx"
    raw.write_bytes(convert_source(
        r"\documentclass{article}\begin{document}"
        r"\section{引言}正文内容。" + "\n\n"
        r"\begin{table}\centering\begin{tabular}{ll}a&b\\1&2\end{tabular}\end{table}"
        + "\n\n"
        r"\section*{参考文献}" + "\n"
        r"\par 董晨宇（2018）。中文文献。\par" + "\n"
        r"\par Collins, R. (2004). Chains.\par"
        r"\end{document}"
    ).docx)

    monkeypatch.setattr("sys.argv", ["zh_docx.py", str(raw), "-o", str(out), "--cn"])
    assert zh.main() == 0
    data = out.read_bytes()
    assert validate_docx(data) == []

    names = zipfile.ZipFile(out).namelist()
    assert "word/footer1.xml" in names
    root = etree.fromstring(zipfile.ZipFile(out).read("word/document.xml"))
    body = root.find(f"{W}body")
    # refs after heading get hanging indent
    paragraphs = body.findall(f"{W}p")
    ref_idx = next(i for i, p in enumerate(paragraphs)
                   if "".join(p.itertext()).strip() == "参考文献")
    ref = paragraphs[ref_idx + 1]
    ind = ref.find(f"{W}pPr/{W}ind")
    assert ind.get(f"{W}left") == "420" and ind.get(f"{W}hanging") == "420"
    # table made three-line with fixed layout
    tbl = body.find(f"{W}tbl")
    assert tbl.find(f"{W}tblPr/{W}tblLayout").get(f"{W}type") == "fixed"
    borders = tbl.find(f"{W}tblPr/{W}tblBorders")
    assert borders.find(f"{W}insideV").get(f"{W}val") == "none"
    assert borders.find(f"{W}top").get(f"{W}val") == "single"
