"""Drawings in PDF → editable Word shapes (R-formulas, part 2: geometry figures).

pdf2docx turns a vector drawing (a pyramid, a circle with tangents, a graph) into a PNG, so the
lines cannot be edited in Word. Here each drawing on a page is found (paths with slanted lines or
curves, plus the lines and dots touching them), and rebuilt as a Word drawing group (wpg):
every PDF path becomes a shape with the same geometry, stroke width, dash and fill; the labels
around it (S, A, B, a√3) become text boxes inside the group. The group sits in its own centred
paragraph where the drawing was, wrapped in mc:AlternateContent with the old picture as the
fallback for readers without drawing groups.

Very large drawings (charts with thousands of points) are left to pdf2docx as a picture.
"""
from __future__ import annotations

import re

import pymupdf

EMU = 12700  # per point
MAX_ITEMS = 1500
MAX_SHAPES = 400


def _is_figure(d, body) -> bool:
    r = d["rect"]
    if max(r.width, r.height) < 2 * body:
        return False
    for it in d["items"]:
        if it[0] == "c":
            return True
        if it[0] == "l" and abs(it[1].x - it[2].x) > 1 and abs(it[1].y - it[2].y) > 1:
            return True
    return False


def find_figures(page, body: float, glyphs, taken_glyphs) -> list[dict]:
    """Clusters of drawings that form a figure, with their label glyphs."""
    draws = [d for d in page.get_drawings() if d["rect"].width > 0 or d["rect"].height > 0]
    seeds = [d for d in draws if _is_figure(d, body)]
    pw, ph = page.rect.width, page.rect.height
    if not seeds:
        return []
    clusters = []  # [rect, [drawings]]
    used = set()
    for s in seeds:
        if id(s) in used:
            continue
        rect = pymupdf.Rect(s["rect"])
        members = [s]
        used.add(id(s))
        grew = True
        while grew:
            grew = False
            big = rect + (-3, -3, 3, 3)
            for d in draws:
                if id(d) in used:
                    continue
                r = d["rect"]
                if not big.intersects(r) and not big.contains(r):
                    continue
                # a table rule or page frame crossing the figure is not part of it (axes are)
                if (r.width > 1.5 * rect.width + 6 and r.width > 0.5 * pw) or \
                        (r.height > 1.5 * rect.height + 6 and r.height > 0.4 * ph):
                    continue
                members.append(d)
                used.add(id(d))
                rect |= r
                grew = True
        clusters.append([rect, members])
    # merge overlapping clusters
    merged = True
    while merged:
        merged = False
        for i in range(len(clusters)):
            for j in range(i + 1, len(clusters)):
                if clusters[i][0].intersects(clusters[j][0]):
                    clusters[i][0] |= clusters[j][0]
                    clusters[i][1] += clusters[j][1]
                    del clusters[j]
                    merged = True
                    break
            if merged:
                break
    out = []
    for rect, members in clusters:
        if sum(len(d["items"]) for d in members) > MAX_ITEMS or len(members) > MAX_SHAPES:
            continue
        if rect.width < 3 * body or rect.height < 3 * body:
            continue
        # every path inside the box goes with it (pdf2docx no longer sees them)
        inside = {id(d) for d in members}
        members += [d for d in draws if id(d) not in inside and (rect + (-1.5, -1.5, 1.5, 1.5)).contains(d["rect"])]
        # labels: glyphs around the drawing whose whole text line stays near it
        zone = rect + (-1.5 * body, -1.2 * body, 1.5 * body, 1.2 * body)
        labels = [g for g in glyphs if id(g) not in taken_glyphs and zone.contains(pymupdf.Point(g.cx, (g.y0 + g.y1) / 2))]
        lines = {}
        for g in glyphs:
            lines.setdefault(round(g.oy, 1), []).append(g)
        keep = []
        for g in labels:
            row = [h for h in glyphs if abs(h.oy - g.oy) < 0.3 * body]
            # glyphs of the same row outside the zone, within a word gap: paragraph text, not a label
            near = [h for h in row if not zone.contains(pymupdf.Point(h.cx, (h.y0 + h.y1) / 2))
                    and min(abs(h.x0 - g.x1), abs(g.x0 - h.x1)) < 1.0 * body]
            if not near:
                keep.append(g)
        full = pymupdf.Rect(rect)
        for g in keep:
            full |= pymupdf.Rect(g.x0, g.y0, g.x1, g.y1)
        out.append({"rect": full, "draw_rect": rect, "drawings": members, "labels": keep})
    return out


# --------------------------------------------------------------------------- DrawingML


def _clr(c):
    if not c:
        return "000000"
    return "".join(f"{max(0, min(255, round(v * 255))):02X}" for v in c[:3])


def _emu(v):
    return max(0, int(round(v * EMU)))


def _path_xml(d, ox, oy):
    """One PDF path as a wps shape (custom geometry), positioned relative to the group origin."""
    r = d["rect"]
    w, h = max(r.width, 0.01), max(r.height, 0.01)
    x0, y0 = r.x0, r.y0

    def pt(p):
        return f'<a:pt x="{_emu(p.x - x0)}" y="{_emu(p.y - y0)}"/>'

    cmds, cur = [], None
    for it in d["items"]:
        k = it[0]
        if k == "l":
            a, b = it[1], it[2]
            if cur is None or abs(cur.x - a.x) > 0.01 or abs(cur.y - a.y) > 0.01:
                cmds.append(f"<a:moveTo>{pt(a)}</a:moveTo>")
            cmds.append(f"<a:lnTo>{pt(b)}</a:lnTo>")
            cur = b
        elif k == "c":
            a, c1, c2, b = it[1], it[2], it[3], it[4]
            if cur is None or abs(cur.x - a.x) > 0.01 or abs(cur.y - a.y) > 0.01:
                cmds.append(f"<a:moveTo>{pt(a)}</a:moveTo>")
            cmds.append(f"<a:cubicBezTo>{pt(c1)}{pt(c2)}{pt(b)}</a:cubicBezTo>")
            cur = b
        elif k == "re":
            rr = it[1]
            cmds.append(f"<a:moveTo>{pt(rr.tl)}</a:moveTo><a:lnTo>{pt(rr.tr)}</a:lnTo>"
                        f"<a:lnTo>{pt(rr.br)}</a:lnTo><a:lnTo>{pt(rr.bl)}</a:lnTo><a:close/>")
            cur = None
        elif k == "qu":
            q = it[1]
            cmds.append(f"<a:moveTo>{pt(q.ul)}</a:moveTo><a:lnTo>{pt(q.ur)}</a:lnTo>"
                        f"<a:lnTo>{pt(q.lr)}</a:lnTo><a:lnTo>{pt(q.ll)}</a:lnTo><a:close/>")
            cur = None
    if not cmds:
        return ""
    if d.get("closePath"):
        cmds.append("<a:close/>")
    kind = d.get("type") or "s"
    fill = d.get("fill")
    stroke = "s" in kind and d.get("color") is not None
    fill_xml = f'<a:solidFill><a:srgbClr val="{_clr(fill)}"/></a:solidFill>' if ("f" in kind and fill is not None) else "<a:noFill/>"
    if stroke:
        dash = ""
        ds = re.findall(r"[\d.]+", (d.get("dashes") or "").split("]")[0])
        if ds and any(float(x) > 0 for x in ds):
            lw = max(d.get("width") or 1, 0.1)
            dash = '<a:prstDash val="sysDot"/>' if float(ds[0]) <= 1.5 * lw else '<a:prstDash val="dash"/>'
        cap = {0: "flat", 1: "rnd", 2: "sq"}.get(d.get("lineCap", (0,))[0] if isinstance(d.get("lineCap"), (tuple, list)) else 0, "flat")
        ln = (f'<a:ln w="{_emu(d.get("width") or 0.75)}" cap="{cap}"><a:solidFill><a:srgbClr val="{_clr(d.get("color"))}"/>'
              f"</a:solidFill>{dash}</a:ln>")
    else:
        ln = "<a:ln><a:noFill/></a:ln>"
    path_attr = "" if ("f" in kind and fill is not None) else ' fill="none"'
    return (f'<wps:wsp><wps:cNvPr id="0" name="Net"/><wps:cNvSpPr/><wps:spPr>'
            f'<a:xfrm><a:off x="{_emu(x0 - ox)}" y="{_emu(y0 - oy)}"/><a:ext cx="{max(_emu(w), 1)}" cy="{max(_emu(h), 1)}"/></a:xfrm>'
            f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
            f'<a:pathLst><a:path w="{max(_emu(w), 1)}" h="{max(_emu(h), 1)}"{path_attr}>{"".join(cmds)}</a:path></a:pathLst></a:custGeom>'
            f"{fill_xml}{ln}</wps:spPr><wps:bodyPr/></wps:wsp>")


def _font_name(font: str) -> str:
    f = font.lower()
    if "times" in f or "serif" in f and "sans" not in f or f.startswith("cm"):
        return "Times New Roman"
    if "arial" in f or "helvet" in f or "sans" in f:
        return "Arial"
    return re.split(r"[-,+]", font)[0] or "Times New Roman"


def _esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _label_groups(labels, body):
    """Neighbouring label glyphs on one baseline → one text box."""
    rows = []
    for g in sorted(labels, key=lambda g: g.oy):
        if rows and abs(g.oy - rows[-1][0].oy) <= 0.35 * body:
            rows[-1].append(g)
        else:
            rows.append([g])
    gs = [g for row in rows for g in sorted(row, key=lambda g: g.x0)]
    out, cur = [], []
    for g in gs:
        if cur and (abs(g.oy - cur[-1].oy) > 0.35 * body or not -0.3 * body < g.x0 - cur[-1].x1 < 0.4 * body):
            out.append(cur)
            cur = []
        cur.append(g)
    if cur:
        out.append(cur)
    return out


def _label_xml(group, ox, oy, body):
    base = max(group, key=lambda g: g.size)
    runs = []
    for g in group:
        va = ""
        if g.size < 0.85 * base.size and abs(g.oy - base.oy) > 0.1 * base.size:
            va = '<w:vertAlign w:val="superscript"/>' if g.oy < base.oy else '<w:vertAlign w:val="subscript"/>'
        size = base.size if va else g.size
        fn = _font_name(g.font)
        rpr = (f'<w:rFonts w:ascii="{fn}" w:hAnsi="{fn}" w:cs="{fn}"/>' + ("<w:b/>" if g.bold else "") + ("<w:i/>" if g.italic else "")
               + f'<w:sz w:val="{round(size * 2)}"/>{va}')
        runs.append(f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{_esc(g.c or g.raw)}</w:t></w:r>')
    x0 = min(g.x0 for g in group) - 1
    x1 = max(g.x1 for g in group) + 3
    top = base.oy - 0.95 * base.size
    h = 1.3 * base.size
    return (f'<wps:wsp><wps:cNvPr id="0" name="Nhan"/><wps:cNvSpPr txBox="1"/><wps:spPr>'
            f'<a:xfrm><a:off x="{_emu(x0 - ox)}" y="{_emu(top - oy)}"/><a:ext cx="{_emu(x1 - x0)}" cy="{_emu(h)}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>'
            f'<wps:txbx><w:txbxContent><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'{"".join(runs)}</w:p></w:txbxContent></wps:txbx>'
            f'<wps:bodyPr rot="0" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp>')


def group_xml(fig: dict, body: float) -> tuple[str, int, int]:
    """The wpg group (inner XML of a:graphicData) and its size in EMU."""
    R = fig["rect"]
    ox, oy = R.x0 - 1, R.y0 - 1
    cx, cy = _emu(R.width + 2), _emu(R.height + 2)
    shapes = [x for x in (_path_xml(d, ox, oy) for d in fig["drawings"]) if x]
    shapes += [_label_xml(g, ox, oy, body) for g in _label_groups(fig["labels"], body)]
    n = iter(range(2, 10**6))
    shapes = [re.sub(r'<wps:cNvPr id="0"', lambda m: f'<wps:cNvPr id="{next(n)}"', x) for x in shapes]
    xml = (f'<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/>'
           f'<a:chOff x="0" y="0"/><a:chExt cx="{cx}" cy="{cy}"/></a:xfrm></wpg:grpSpPr>{"".join(shapes)}</wpg:wgp>')
    return xml, cx, cy


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def run_xml(group: str, cx: int, cy: int, docpr_id: int, fallback_drawing: str | None) -> str:
    """A w:r holding the group; old readers get the picture in mc:Fallback."""
    decl = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items())
    inline = (f'<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
              f'<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="{docpr_id}" name="Hinh {docpr_id}"/>'
              f'<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="{NS["wpg"]}">{group}</a:graphicData></a:graphic>'
              f"</wp:inline></w:drawing>")
    if fallback_drawing:
        body = (f'<mc:AlternateContent><mc:Choice Requires="wpg">{inline}</mc:Choice>'
                f"<mc:Fallback>{fallback_drawing}</mc:Fallback></mc:AlternateContent>")
    else:
        body = inline
    return f"<w:r {decl}>{body}</w:r>"
