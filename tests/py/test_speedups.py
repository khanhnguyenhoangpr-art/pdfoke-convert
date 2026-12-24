"""speedups.py must find exactly the groups pdf2docx finds, only faster."""
import random
import time

import pymupdf
import pytest
from docx import Document

import speedups
from pdf2docx.common.Collection import Collection
from pdf2docx.common.Element import Element
from word_job import pdf_to_word


class Item(Element):
    def __init__(self, box, color=0):
        super().__init__({"bbox": box})
        self.color = color


def items(seed):
    rnd = random.Random(seed)
    out = []
    for _ in range(60):
        x, y = rnd.randint(0, 40) * 10, rnd.randint(0, 40) * 10
        w, h = rnd.choice([0, 10, 20, 35]), rnd.choice([0, 10, 12])
        out.append(Item((x, y, x + w, y + h), rnd.randint(0, 1)))
    return out


def boxes(groups):
    return [[tuple(e.bbox) for e in g] for g in groups]


@pytest.mark.parametrize("seed", range(8))
@pytest.mark.parametrize("factor", [0.0, 0.5])
def test_same_groups_as_pdf2docx(seed, factor):
    c = Collection(items(seed))
    assert boxes(speedups._group_aligned(c, 0, factor)) == boxes(
        c.group(lambda a, b: a.vertically_align_with(b, factor=factor, text_direction=False)))
    assert boxes(speedups._group_aligned(c, 1, factor)) == boxes(
        c.group(lambda a, b: a.horizontally_align_with(b, factor=factor, text_direction=False)))
    assert boxes(speedups._group_touching(c, 1.0)) == boxes(
        c.group(lambda a, b: a.color == b.color and a.bbox.intersects(b.get_expand_bbox(1.0))))


def test_big_table_converts_quickly(tmp_path):
    rows, cols = 36, 6
    src, out = tmp_path / "t.pdf", tmp_path / "t.docx"
    d = pymupdf.open()
    page = d.new_page()
    for r in range(rows):
        for c in range(cols):
            x, y = 40 + c * 85, 60 + r * 20
            page.draw_rect((x, y, x + 85, y + 20))
            page.insert_text((x + 4, y + 14), f"r{r}c{c}", fontsize=8)
    d.save(src)
    started = time.process_time()
    pdf_to_word(src, out)
    assert time.process_time() - started < 5  # was about 9 s per page
    table = Document(str(out)).tables[0]
    assert [[c.text.strip() for c in row.cells] for row in table.rows] == [
        [f"r{r}c{c}" for c in range(cols)] for r in range(rows)]


def test_rect_shortcuts_match_pymupdf():
    """The patched Rect methods answer as the originals do, checked in a fresh process."""
    import subprocess
    import sys
    from pathlib import Path

    code = """
import itertools, pymupdf
import speedups
R = pymupdf.Rect
v = [R(), R(0, 0, 10, 10), R(10, 0, 20, 10), R(5, 5, 15, 15), R(3, 3, 3, 9), R(9, 9, 2, 2),
     R(-5, -5, 0, 0), pymupdf.INFINITE_RECT(), pymupdf.EMPTY_RECT()]
def answers():
    out = [bool(a) for a in v] + [tuple(R(a)) for a in v] + [tuple(R(*map(float, a))) for a in v]
    return out + [a.intersects(b) for a, b in itertools.product(v, v)]
before = answers()
speedups.install()
assert answers() == before
"""
    subprocess.run([sys.executable, "-c", code], check=True, cwd=Path(speedups.__file__).parent)
