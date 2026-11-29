"""Math formulas in PDF → Word (R-formulas). Fixtures in fixtures/formulas/:
latex.pdf (pdflatex, Computer Modern), word.pdf (Word equations rendered by LibreOffice),
mathtype.pdf (Times + Symbol, radicals drawn as lines; make_mathtype.py), geometry.pdf (pyramid figure + solution; make_geometry.py),
figures2.pdf (circle beside text, function graph with a shaded area; make_figures2.py)."""
import sys, pathlib, zipfile

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[2] / "container"))
import pymupdf
import formulas
import app as appmod

FIX = pathlib.Path(__file__).parent / "fixtures"
F = FIX / "formulas"


def regions(name):
    with pymupdf.open(F / name) as d:
        return formulas.analyze(d).all


def by_text(regs, text):
    return next(r for r in regs if "".join(g.c for g in r.glyphs).startswith(text))


def docx_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


def convert(name, tmp_path):
    out = tmp_path / "out.docx"
    stats = appmod._pdf_to_word(F / name, out)
    return docx_xml(out), stats


def test_word_equations_become_omml():
    regs = regions("word.pdf")
    assert regs and all(r.omml for r in regs)
    quad = by_text(regs, "x1,2=")
    assert quad.display
    assert "<m:f>" in quad.omml and "<m:rad>" in quad.omml and "<m:sSub>" in quad.omml
    integral = by_text(regs, "I=∫")
    assert 'm:chr m:val="∫"' in integral.omml and "<m:sup>" in integral.omml
    total = by_text(regs, "S=∑")
    assert 'm:chr m:val="∑"' in total.omml and 'm:limLoc m:val="undOvr"' in total.omml


def test_latex_glyphs_are_mapped():
    regs = regions("latex.pdf")
    # TeX's extension font draws ∫ as "Z" and ∑ as "X": they must come back as operators
    assert any('m:chr m:val="∫"' in (r.omml or "") for r in regs)
    assert any('m:chr m:val="∑"' in (r.omml or "") for r in regs)
    assert any("<m:limLow>" in (r.omml or "") for r in regs)  # lim under x→0
    assert any("<m:acc>" in (r.omml or "") for r in regs)  # \vec E
    # the matrix with big brackets is not rebuilt: it becomes a picture
    pics = [r for r in regs if r.omml is None]
    assert len(pics) == 1 and pics[0].png[:4] == b"\x89PNG"


def test_drawn_radicals_mathtype():
    regs = regions("mathtype.pdf")
    assert sum("<m:rad>" in (r.omml or "") for r in regs) == 3
    assert all(r.omml for r in regs)


def test_no_formulas_in_office_documents():
    for name in ("hd.pdf", "cv.pdf"):
        with pymupdf.open(FIX / name) as d:
            assert formulas.analyze(d).all == []


def test_docx_end_to_end(tmp_path):
    xml, stats = convert("latex.pdf", tmp_path)
    assert stats["equations"] >= 12 and stats["images"] == 1 and stats["missing"] == 0
    assert "QXF" not in xml and formulas.TOKEN_FONT not in xml
    assert xml.count("<m:oMath>") >= 12 and "<m:oMathPara>" in xml
    assert "<w:drawing>" in xml
    # TeX PDFs used to lose every space between words
    assert "Physics exam: kinematics and energy" in xml


def test_word_docx_keeps_text_and_tables(tmp_path):
    xml, stats = convert("word.pdf", tmp_path)
    assert stats["missing"] == 0 and stats["images"] == 0
    assert "Một vật chuyển động thẳng biến đổi đều" in xml
    assert "<w:tbl>" in xml and "Gia tốc hướng" in xml
    assert "QXF" not in xml


def test_fallback_when_post_processing_fails(tmp_path, monkeypatch):
    def boom(*a, **k):
        raise RuntimeError("x")
    monkeypatch.setattr(formulas, "finish_docx", boom)
    out = tmp_path / "out.docx"
    assert appmod._pdf_to_word(F / "word.pdf", out) == {"fallback": 1}
    xml = docx_xml(out)
    assert "QXF" not in xml and "Câu 1." in xml


def test_omml_is_valid_xml():
    from lxml import etree
    for name in ("latex.pdf", "word.pdf", "mathtype.pdf"):
        for r in regions(name):
            if r.omml:
                etree.fromstring(f'<m:oMath xmlns:m="{formulas.M_NS}" xmlns:w="{formulas.W_NS}">{r.omml}</m:oMath>')


def test_geometry_figure_labels_stay_put():
    # a√3 written beside an edge of the pyramid is part of the figure, not a formula to move;
    # a³√3 in the solution is a power then a square root (the ³ is not the root's index)
    regs = regions("geometry.pdf")
    texts = ["".join(g.c for g in r.glyphs) for r in regs]
    assert "a√3" not in texts
    sol = by_text(regs, "V=")
    assert sol.omml and "<m:degHide" in sol.omml and "<m:sSub>" in sol.omml and "ABCD" in sol.omml


def test_figures_become_word_shapes(tmp_path):
    # geometry figures are rebuilt as Word drawing groups (lines, dashes, curves, fills) with the
    # labels as text boxes; old readers get the picture through mc:Fallback
    import re
    for name, n in (("geometry.pdf", 1), ("figures2.pdf", 2)):
        xml, stats = convert(name, tmp_path)
        assert stats["figures"] == n and stats["missing"] == 0
        assert xml.count("<wpg:wgp>") == n and xml.count("<mc:Fallback>") == n
        boxes = re.findall(r"<w:txbxContent>(.*?)</w:txbxContent>", xml, re.S)
        labels = ["".join(re.findall(r"<w:t[^>]*>([^<]*)", b)) for b in boxes]
        if name == "geometry.pdf":
            assert {"S", "A", "B", "C", "D", "a√3"} <= set(labels)
            assert 'prstDash val="dash"' in xml
            # the label no longer floats as body text
            body = re.sub(r"<wpg:wgp>.*?</wpg:wgp>", "", xml, flags=re.S)
            assert not re.search(r"<w:t[^>]*>S</w:t>", body)
        else:
            assert "2R" in labels and "O" in labels and "<a:cubicBezTo>" in xml
            assert 'srgbClr val="CCCCCC"' in xml  # the shaded area keeps its fill
            assert 'w:hRule="exact"' not in xml  # the row beside the circle may grow


def test_no_figures_in_formula_documents():
    for name in ("word.pdf", "latex.pdf", "mathtype.pdf"):
        assert not any(r.shape_xml for r in regions(name))


def test_deadline_leaves_pages_to_pdf2docx():
    import time
    with pymupdf.open(F / "word.pdf") as d:
        assert formulas.analyze(d, deadline=time.monotonic() - 1).all == []


def test_split_placeholder_is_joined():
    # pdf2docx sometimes cuts a placeholder over two runs: QXF8|FXQ
    from docx.oxml.ns import qn
    from lxml import etree
    w = formulas.W_NS
    p = etree.fromstring(f'<w:p xmlns:w="{w}"><w:r><w:t>a QXF8</w:t></w:r><w:r><w:t>FX</w:t></w:r>'
                         f'<w:r><w:t>Q b</w:t></w:r></w:p>')
    formulas._heal_tokens(p, qn)
    assert [t.text for t in p.iter(qn("w:t"))] == ["a QXF8FXQ", "", " b"]
