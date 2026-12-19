"""Regression tests for local fixes found on a ctexart Chinese paper:

* ctex font-family / size commands (``\\CJKfamily``, ``\\zihao``) are font
  selections, not body text, and must not leak literally;
* a bare ``\\par`` at end of a line is a paragraph break even without a blank
  line (bibliography entries);
* ``\\hangindent=2em`` / ``\\hangafter=1`` assignments are dropped;
* a pgfplots ``axis`` with ``\\addplot`` is real drawing, never recovered as
  cheatsheet text boxes;
* the standalone TikZ build re-loads ctex when the paper relied on its
  ctex* document class for ``\\setCJKmainfont`` / ``\\heiti`` / ``\\zihao``.
"""

from __future__ import annotations

import io
import zipfile

from lxml import etree

from tex2word import convert_source
from tex2word.backend import tikz
from tex2word.frontend import parse_document
from tex2word.frontend.preprocess import _TIKZ_DRAW_RE, preprocess

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

CTEX_PREAMBLE = "\n".join([
    r"\documentclass[10.5pt,a4paper,fontset=none]{ctexart}",
    r"\usepackage{fontspec}",
    r"\setmainfont{Times New Roman}",
    r"\setCJKmainfont{Noto Serif SC}",
    r"\setCJKsansfont{Noto Sans SC}",
    r"\setCJKfamilyfont{zhsong}{Noto Serif SC}",
    r"\setCJKfamilyfont{zhhei}{Noto Sans SC}",
    r"\newcommand*{\songti}{\CJKfamily{zhsong}}",
    r"\newcommand*{\heiti}{\CJKfamily{zhhei}}",
])


def _doc_text(docx: bytes) -> str:
    root = etree.fromstring(
        zipfile.ZipFile(io.BytesIO(docx)).read("word/document.xml")
    )
    return "".join(t.text or "" for t in root.iter(f"{{{W}}}t"))


# -- ctex font switches ------------------------------------------------------ #

def test_cjkfamily_and_zihao_do_not_leak_into_text():
    src = (
        CTEX_PREAMBLE
        + "\\begin{document}\n"
        + r"{\heiti\zihao{5} 摘要：}研究内容。" + "\n\n"
        + r"{\CJKfamily{zhhei} 标题}正文。" + "\n"
        + r"\end{document}"
    )
    result = convert_source(src)
    text = _doc_text(result.docx)
    assert "摘要：研究内容。" in text
    assert "标题正文。" in text
    for leak in ("CJKfamily", "zhhei", "zhsong", r"\zihao", "{5}"):
        assert leak not in text, f"{leak!r} leaked into the document text"
    assert not [w for w in result.report.warnings if "CJKfamily" in w.message or "zihao" in w.message]


def test_zihao_table_note_is_not_literal():
    src = (
        r"\documentclass{ctexart}\begin{document}"
        r"\begin{table}{\zihao{-5}\begin{tabular}{cc}a&b\\1&2\end{tabular}\par}"
        r"{\zihao{-5}注：说明。\par}\end{table}\end{document}"
    )
    text = _doc_text(convert_source(src).docx)
    assert "注：说明。" in text
    assert "zihao" not in text


# -- \par and \hangindent primitives ---------------------------------------- #

def test_bare_par_at_line_end_starts_new_paragraph():
    src = (
        r"\begin{document}\section*{参考文献}" + "\n"
        r"\par 董晨宇（2018）。文一。\par" + "\n"
        r"\par 蒋宁平（2025）。文二。\par" + "\n"
        r"\end{document}"
    )
    doc, _ = parse_document(src)
    paras = [b for b in doc.blocks if type(b).__name__ == "Paragraph"]
    assert len(paras) == 2
    texts = ["".join(getattr(x, "value", "") for x in p.inlines) for p in paras]
    assert texts[0].strip() == "董晨宇（2018）。文一。"
    assert texts[1].strip() == "蒋宁平（2025）。文二。"


def test_par_inside_prose_still_breaks_only_on_blank_line():
    doc, _ = parse_document(r"\begin{document}甲。乙。\end{document}")
    assert len(doc.blocks) == 1


def test_hangindent_hangafter_assignments_are_dropped():
    src = (
        r"\begin{document}\section*{参考文献}" + "\n"
        + r"\par\hangindent=2em\hangafter=1 文献条目。\par" + "\n"
        + r"\end{document}"
    )
    assert "hangindent" not in preprocess(src)
    doc, _ = parse_document(src)
    text = _doc_text(convert_source(src).docx)
    assert "文献条目。" in text
    assert "hangindent" not in text and "hangafter" not in text and "2em" not in text
    assert any(type(b).__name__ == "Paragraph" for b in doc.blocks)


def test_verbatim_code_is_not_rewritten_by_par_or_hangindent_rules():
    src = (
        "\\begin{document}\n"
        "\\begin{verbatim}\n"
        "line1\\par\n"
        "\\hangindent=2em code sample\n"
        "\\end{verbatim}\n"
        "\\end{document}\n"
    )
    out = preprocess(src)
    assert "line1\\par\n" in out
    assert "\\hangindent=2em code sample" in out
    # lstlisting (raw form before normalize_listing_envs) is protected too
    lst = (
        "\\begin{document}\n"
        "\\begin{lstlisting}\n"
        "x\\par\n"
        "\\hangafter=1 y\n"
        "\\end{lstlisting}\n"
        "\\end{document}\n"
    )
    out_lst = preprocess(lst)
    assert "x\\par\n" in out_lst and "\\hangafter=1 y" in out_lst
    # inline \verb showing the same macros is literal too
    inline = r"\begin{document}\verb|\hangindent=2em| 文本\end{document}"
    assert r"\verb|\hangindent=2em|" in preprocess(inline)


# -- pgfplots axis is drawing, not text-box TikZ ----------------------------- #

AXIS_PIC = (
    r"\begin{tikzpicture}\begin{axis}[title={分布}]"
    r"\addplot[fill=gray!55] coordinates {(1,2)(2,3)};"
    r"\node at (axis cs:1,2) {标注};"
    r"\end{axis}\end{tikzpicture}"
)


def test_addplot_counts_as_tikz_drawing():
    assert _TIKZ_DRAW_RE.search(r"\addplot[fill=gray] coordinates {(0,0)};")
    assert _TIKZ_DRAW_RE.search(r"\addplot3 coordinates {(0,0,0)};")


def test_axis_picture_is_not_recovered_as_text_boxes():
    src = r"\begin{figure}" + AXIS_PIC + r"\caption{分布图}\end{figure}"
    out = preprocess(src)
    assert AXIS_PIC in out
    assert out.strip().startswith(r"\begin{figure}")
    assert out.strip().endswith(r"\caption{分布图}\end{figure}")


# -- TikZ standalone preamble: ctex class-provided setup --------------------- #

def test_standalone_reloads_ctex_for_class_provided_font_setup():
    preamble = "\n".join([
        r"\setmainfont{Times New Roman}",
        r"\setCJKmainfont{Noto Serif SC}",
        r"\setCJKsansfont{Noto Sans SC}",
    ])
    std = tikz.build_standalone(AXIS_PIC, preamble, unicode_engine=True)
    assert r"\usepackage{ctex}" in std
    assert r"\usepackage[fontset=none]{ctex}" not in std
    # font setup must come after \usepackage{ctex} (it fails before xeCJK loads)
    assert std.index(r"\usepackage{ctex}") < std.index(r"\setCJKmainfont")


def test_standalone_ctex_uses_fontset_none_when_paper_defines_own_switches():
    src = preprocess(
        CTEX_PREAMBLE + "\\begin{document}正文\\end{document}"
    )
    from tex2word.frontend.parser import _split_document

    _, preamble = _split_document(src)
    std = tikz.build_standalone(AXIS_PIC, preamble, unicode_engine=True)
    assert r"\usepackage[fontset=none]{ctex}" in std
    assert std.index(r"\usepackage[fontset=none]{ctex}") < std.index(r"\newcommand*{\songti}")


def test_standalone_reloads_ctex_for_ctex_class_without_explicit_font_setup():
    preamble = "\\documentclass{ctexart}\n\\usepackage{tikz}"
    std = tikz.build_standalone(AXIS_PIC, preamble, unicode_engine=True)
    assert r"\usepackage{ctex}" in std
    assert r"\usepackage[fontset=none]{ctex}" not in std


def test_standalone_preserves_ctex_class_fontset_option():
    preamble = "\\documentclass[11pt,fontset=fandol]{ctexart}\n\\usepackage{tikz}"
    std = tikz.build_standalone(AXIS_PIC, preamble, unicode_engine=True)
    assert r"\usepackage[fontset=fandol]{ctex}" in std


def test_standalone_does_not_duplicate_explicit_ctex_package():
    preamble = "\n".join([
        r"\usepackage{ctex}",
        r"\setCJKmainfont{Noto Serif SC}",
    ])
    std = tikz.build_standalone(AXIS_PIC, preamble, unicode_engine=True)
    assert std.count(r"\usepackage{ctex}") == 1
    assert r"\usepackage[fontset=none]{ctex}" not in std


def test_standalone_without_cjk_setup_adds_no_ctex():
    preamble = r"\usepackage{tikz}" + "\n" + r"\usetikzlibrary{calc}"
    std = tikz.build_standalone(AXIS_PIC, preamble, unicode_engine=True)
    assert "ctex" not in std


def test_pdflatex_build_does_not_add_ctex():
    preamble = r"\setCJKmainfont{SimSun}"
    std = tikz.build_standalone(AXIS_PIC, preamble, unicode_engine=False)
    assert "ctex" not in std
