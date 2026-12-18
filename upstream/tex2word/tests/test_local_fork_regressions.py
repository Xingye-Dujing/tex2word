"""Regression tests for local fork fixes:

* manual thebibliography: numbered [1]..[n] labels + hanging indent (dfa70b8);
* table typography: a size declaration inside a table float reaches cell runs
  (899c86c);
* caption names/labelsep from captionsetup / renewed names (18d87bb);
* reading GBK/GB18030, UTF-8 BOM and UTF-16 .tex files in convert_file.
"""

from __future__ import annotations

import io
import zipfile

import pytest
from lxml import etree

from tex2word import convert_source
from tex2word.pipeline import _read_source_text, convert_file
from tex2word.validate import validate_docx

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _document(docx: bytes):
    return etree.fromstring(zipfile.ZipFile(io.BytesIO(docx)).read("word/document.xml"))


def _text(docx: bytes) -> str:
    return "".join(t.text or "" for t in _document(docx).iter(f"{{{W}}}t"))


def test_manual_thebibliography_is_numbered_with_hanging_indent():
    src = r"""\documentclass{article}
\begin{document}
Cite \cite{a,b}.
\begin{thebibliography}{9}
\bibitem{a} First entry text.
\bibitem{b} Second entry text.
\end{thebibliography}
\end{document}"""
    result = convert_source(src)
    assert validate_docx(result.docx) == []
    assert not [w for w in result.report.warnings if "bibitem" in w.message.lower()]
    paras = [
        p for p in _document(result.docx).iter(f"{{{W}}}p")
        if "".join(p.itertext()).startswith("[")
    ]
    assert [("".join(p.itertext())).split("\t")[0] for p in paras] == ["[1]", "[2]"]
    for p in paras:
        ind = p.find(f"{{{W}}}pPr/{{{W}}}ind")
        assert ind is not None
        assert ind.get(f"{{{W}}}left") == "480"
        assert ind.get(f"{{{W}}}hanging") == "480"


def test_footnotesize_inside_table_float_sizes_cell_runs():
    src = r"""\documentclass{article}
\begin{document}
\begin{table}\centering\footnotesize
\begin{tabular}{lcc}
\hline
Name & Value & Note \\ \hline
Alpha & 12.3 & good \\
\hline
\end{tabular}
\caption{Example table}
\end{table}
\end{document}"""
    result = convert_source(src)
    assert validate_docx(result.docx) == []
    root = _document(result.docx)
    tbl = next(root.iter(f"{{{W}}}tbl"))
    cell_paras = list(tbl.iter(f"{{{W}}}p"))
    assert cell_paras
    for p in cell_paras:
        sizes = {s.get(f"{{{W}}}val") for s in p.findall(f".//{{{W}}}sz")}
        assert sizes == {"15"}, (p.text, sizes)  # 7.5pt (ctex 10.5pt footnotesize)
    assert [c.get(f"{{{W}}}w") for c in tbl.find(f"{{{W}}}tblGrid")]  # widths written


def test_caption_setup_names_and_separator_from_preamble():
    src = r"""\documentclass{article}
\usepackage{caption}
\captionsetup[figure]{name=图,labelsep=quad}
\renewcommand{\tablename}{表}
\renewcommand{\refname}{参考文献}
\begin{document}
\begin{figure}\centering\fbox{x}\caption{示例图}\end{figure}
\begin{thebibliography}{9}\bibitem{a} 文献条目。\end{thebibliography}
\end{document}"""
    result = convert_source(src)
    root = _document(result.docx)
    caps = [
        "".join(t.text or "" for t in p.iter(f"{{{W}}}t"))
        for p in root.iter(f"{{{W}}}p")
        if (p.find(f"{{{W}}}pPr/{{{W}}}pStyle") is not None
            and p.find(f"{{{W}}}pPr/{{{W}}}pStyle").get(f"{{{W}}}val") == "Caption")
    ]
    assert any(t.startswith("图 1 ") for t in caps), caps
    assert "参考文献" in _text(result.docx)


@pytest.mark.parametrize("encoding,prefix", [
    ("gbk", b""),
    ("gb18030", b""),
    ("utf-8-sig", b""),
    ("utf-16", b""),
])
def test_convert_file_reads_non_utf8_inputs(tmp_path, encoding, prefix):
    tex = r"\documentclass{article}\begin{document}中文测试 content\end{document}"
    data = prefix + tex.encode(encoding)
    src = tmp_path / "input.tex"
    src.write_bytes(data)
    out, result = convert_file(str(src), str(tmp_path / "out.docx"))
    assert "中文测试" in _text(result.docx)
    assert validate_docx(open(out, "rb").read()) == []


def test_read_source_text_rejects_undecodable_bytes(tmp_path):
    src = tmp_path / "bad.tex"
    src.write_bytes(b"\xff\xff\xff")
    with pytest.raises(UnicodeDecodeError):
        _read_source_text(str(src))
