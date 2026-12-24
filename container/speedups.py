"""Faster versions of pdf2docx's slowest steps, with the same output.

A page with a few hundred table cells made pdf2docx compare every pair of elements through
several layers of Python calls, and python-docx rebuild the whole cell list for every single
cell. A 10-page table took over a minute of CPU, so on the small production container it hit
the time limit. These patches do the same comparisons on plain numbers and keep the cell list
while a table is being written.
"""
import numpy as np

_patched = False


def _components(collection, connected):
    """Collection.group() with the pair test as a vector operation: connected(i) returns a
    boolean array saying which elements after the i-th one are connected to it."""
    from pdf2docx.common.algorithm import graph_bfs

    items = collection._instances
    adjacent = [set() for _ in items]
    for i in range(len(items) - 1):
        for k in np.flatnonzero(connected(i)).tolist():
            adjacent[i].add(i + 1 + k)
            adjacent[i + 1 + k].add(i)
    return [collection.__class__([items[i] for i in group]) for group in graph_bfs(adjacent)]


def _group_aligned(collection, axis: int, factor: float):
    """Elements overlapping along one axis (0: x, 1: y); see Element.vertically_align_with."""
    items = collection._instances
    if len(items) < 2:
        return _components(collection, None)
    lo = np.array([e.bbox[axis] for e in items], dtype=float)
    hi = np.array([e.bbox[axis + 2] for e in items], dtype=float)
    real = np.array([bool(e) for e in items])
    size = hi - lo

    def connected(i):
        if not real[i]:
            return np.zeros(len(items) - i - 1, dtype=bool)
        rest = slice(i + 1, None)
        span = np.maximum(hi[i], hi[rest]) - np.minimum(lo[i], lo[rest])
        overlap = size[i] + size[rest] - span + 1e-3
        return real[rest] & (overlap >= factor * np.minimum(size[i], size[rest]))

    return _components(collection, connected)


def _group_touching(collection, margin: float):
    """Shapes of one color whose boxes intersect; see Shapes._merge_shapes."""
    items = collection._instances
    if len(items) < 2:
        return _components(collection, None)
    ids: dict = {}
    color = np.array([ids.setdefault(s.color, len(ids)) for s in items])
    a = np.array([tuple(s.bbox) for s in items], dtype=float)
    boxes = [s.get_expand_bbox(margin) for s in items]
    b = np.array([tuple(r) for r in boxes], dtype=float)
    a_ok = np.array([not s.bbox.is_empty and not s.bbox.is_infinite for s in items])
    b_ok = np.array([not r.is_empty and not r.is_infinite for r in boxes])

    def connected(i):
        if not a_ok[i]:
            return np.zeros(len(items) - i - 1, dtype=bool)
        r = b[i + 1:]
        return (b_ok[i + 1:] & (color[i + 1:] == color[i])
                & (a[i, 0] < r[:, 2]) & (r[:, 0] < a[i, 2])
                & (a[i, 1] < r[:, 3]) & (r[:, 1] < a[i, 3]))

    return _components(collection, connected)


def install():
    """Patch pdf2docx and python-docx once."""
    global _patched
    if _patched:
        return
    _patch_grouping()
    _patch_overlap_tests()
    _patch_cell_contents()
    _patch_shapes()
    _patch_table_cells()
    _patched = True


def _patch_grouping():
    from pdf2docx.common.Collection import Collection

    def patch(name, axis):
        orig = getattr(Collection, name)

        def grouped(self, factor=0.0, sorted=True, text_direction=False):
            if text_direction:  # the axis then depends on each element's own direction
                return orig(self, factor, sorted, text_direction)
            groups = _group_aligned(self, axis, factor)
            if sorted:
                groups.sort(key=lambda group: group.bbox[axis])
            return groups

        setattr(Collection, name, grouped)

    patch("group_by_columns", 0)
    patch("group_by_rows", 1)


def _apart(a, b) -> bool:
    """Two real, finite boxes with no common area."""
    ax0, ay0, ax1, ay1 = a.x0, a.y0, a.x1, a.y1
    bx0, by0, bx1, by1 = b.x0, b.y0, b.x1, b.y1
    return (ax0 < ax1 and ay0 < ay1 and bx0 < bx1 and by0 < by1
            and (ax1 <= bx0 or bx1 <= ax0 or ay1 <= by0 or by1 <= ay0))


def _patch_overlap_tests():
    """Most pairs tested are far apart: answer those without building new Rect objects."""
    import pymupdf
    from pdf2docx.common.Element import Element

    orig_contains = Element.contains
    orig_main = Element.get_main_bbox

    def contains(self, e, threshold=1.0):
        if threshold > 0 and _apart(self.bbox, e.bbox):
            return False
        return orig_contains(self, e, threshold)

    def get_main_bbox(self, e, threshold=0.95):
        box = getattr(e, "bbox", None)
        if isinstance(box, pymupdf.Rect) and _apart(self.bbox, box):
            return None
        return orig_main(self, e, threshold)

    Element.contains = contains
    Element.get_main_bbox = get_main_bbox

    rect = pymupdf.Rect
    orig_intersects = rect.intersects

    def intersects(self, x):
        # no common area is a plain comparison; the original handles everything else
        if type(x) is rect and not (self.x0 < x.x1 and x.x0 < self.x1
                                    and self.y0 < x.y1 and x.y0 < self.y1):
            return False
        return orig_intersects(self, x)

    rect.intersects = intersects

    # most Rects are copies or made from four floats: skip the general argument parsing
    orig_init = rect.__init__

    def __init__(self, *args, **kw):
        if not kw:
            if len(args) == 1 and type(args[0]) is rect:
                r = args[0]
                self.x0, self.y0, self.x1, self.y1 = r.x0, r.y0, r.x1, r.y1
                return
            if len(args) == 4 and all(type(a) is float for a in args):
                self.x0, self.y0, self.x1, self.y1 = args
                return
        orig_init(self, *args, **kw)

    rect.__init__ = __init__
    rect.__bool__ = lambda self: bool(self.x0 or self.y0 or self.x1 or self.y1)


def _patch_cell_contents():
    """Each table cell looks at every line and shape of the page: skip the far ones first."""
    from pdf2docx.layout.Layout import Layout

    def assign_blocks(self, blocks):
        for block in blocks:
            if not _apart(self.bbox, block.bbox):
                self._assign_block(block)

    def assign_shapes(self, shapes):
        box = self.working_bbox
        for shape in shapes:
            if box.intersects(shape.bbox):
                self.shapes.append(shape)

    Layout.assign_blocks = assign_blocks
    Layout.assign_shapes = assign_shapes


def _patch_shapes():
    from pdf2docx.common import constants
    from pdf2docx.common.Collection import Collection
    from pdf2docx.common.share import RectType
    from pdf2docx.shape.Shapes import Shapes

    def _merge_shapes(shapes):  # same as pdf2docx 0.5.13 except for how groups are found
        normal = [s for s in shapes if not s.is_determined]
        merged = []
        for group in _group_touching(Collection(normal), constants.TINY_DIST):
            box = group.bbox
            area = sum(s.bbox.get_area() for s in group)
            if area / box.get_area() >= constants.FACTOR_ALMOST:
                merged.append(group[0].update_bbox(box))
            else:
                merged.extend(group)
        merged.extend(s for s in shapes if s.equal_to_type(RectType.HYPERLINK))
        return merged

    Shapes._merge_shapes = staticmethod(_merge_shapes)


def _patch_table_cells():
    """Keep python-docx's list of cells while pdf2docx fills a table; a merge resets it."""
    from docx.table import Table, _Cell
    from pdf2docx.table.TableBlock import TableBlock

    orig_cells = Table._cells
    orig_merge = _Cell.merge
    orig_make = TableBlock.make_docx
    key = "_pdfoke_cells"

    def _cells(self):
        if key not in self.__dict__:
            return orig_cells.fget(self)
        if self.__dict__[key] is None:
            self.__dict__[key] = orig_cells.fget(self)
        return self.__dict__[key]

    def merge(self, other):
        try:
            return orig_merge(self, other)
        finally:
            if key in getattr(self._parent, "__dict__", {}):
                self._parent.__dict__[key] = None

    def make_docx(self, table):
        table.__dict__[key] = None
        try:
            return orig_make(self, table)
        finally:
            del table.__dict__[key]

    Table._cells = property(_cells)
    _Cell.merge = merge
    TableBlock.make_docx = make_docx
