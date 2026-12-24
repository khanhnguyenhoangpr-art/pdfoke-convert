"""Math formulas in PDF → Word (R-formulas).

pdf2docx turns a formula into loose text: superscripts drop to the line, fractions split into
two lines, big operators and radicals become stray letters ("Z" for ∫ in TeX fonts). This module
finds formula regions on each page before pdf2docx runs and puts them back afterwards:

1. analyze(): per page, find formula regions from glyph fonts (TeX, Cambria Math, OpenSymbol,
   Symbol, MathType...), math characters, small raised/lowered glyphs and fraction bars.
2. Each region is rebuilt as a native Word equation (OMML) from the glyph geometry: sub- and
   superscripts, fractions, radicals, ∑ ∏ ∫ with limits, lim, accents. When the geometry is not
   fully understood (matrices, big brackets, drawn radicals...), the region becomes a picture
   cropped from the page at the same size, so nothing is scrambled.
3. While pdf2docx reads the page (patched()), the region's glyphs and drawings are swapped for a
   placeholder word of the same width; finish_docx() replaces each placeholder with the
   equation or the picture.

Nothing is written to disk besides the output .docx; pictures stay in memory.
"""
from __future__ import annotations

import io
import re
import threading
import unicodedata
from contextlib import contextmanager
from dataclasses import dataclass, field

import pymupdf

TEXT_FLAGS = pymupdf.TEXT_MEDIABOX_CLIP | pymupdf.TEXT_CID_FOR_UNKNOWN_UNICODE  # same as pdf2docx
TOKEN_FONT = "PdfokeFormula"
TOKEN_RE = re.compile(r"QXF(\d{1,5})FXQ")
MAX_REGIONS_PER_PAGE = 400
IMAGE_DPI = 220

# Fonts that only ever carry math.
MATH_FONT_RE = re.compile(
    r"(?i)(?:^|[+,-])?(?:CM(?:MI|SY|EX|MIB|BSY)\d|cmmi|cmsy|cmex|Math|OpenSymbol|^Symbol|SymbolMT|"
    r"MT ?Extra|MTSY|MTEX|MTMI|Euclid|rtxmi|rtxsy|txsy|txex|txmi|pxmi|pxsy|pxex|msam|msbm|"
    r"LMMathItalic|LMMathSymbols|LMMathExtension|STIX|XITS|Asana|esint|eufm|rsfs|wasy|"
    r"MathematicalPi|Mathematica)"
)
TEX_EXT_RE = re.compile(r"(?i)CMEX|cmex|txex|pxex|LMMathExtension")
SYMBOL_FONT_RE = re.compile(r"(?i)^Symbol(MT)?$|^Symbol,|SymbolMT")
ITALIC_FONT_RE = re.compile(r"(?i)Italic|Oblique|CMMI|cmmi|MathItalic|rtxmi|txmi|pxmi|-It$|It$")
BOLD_FONT_RE = re.compile(r"(?i)Bold|CMBX|CMMIB|CMBSY")

FUNCS = {"sin", "cos", "tan", "tg", "cot", "cotg", "sec", "csc", "log", "ln", "lg", "lim", "exp",
         "det", "max", "min", "sup", "inf", "mod", "arg", "sinh", "cosh", "tanh", "arcsin",
         "arccos", "arctan", "dim", "ker", "deg", "gcd"}
NARY = {"∑", "∏", "∐", "∫", "∬", "∭", "∮", "∯", "⋃", "⋂", "⨁", "⨂"}
RELATIONS = set("=<>≤≥≈≠≡∼≃≅∝→⇒⇔↔∈∉⊂⊆⊃⊇:") | {"≪", "≫"}
ACCENTS = {"⃗": "⃗", "⃖": "⃖", "̂": "̂", "̃": "̃",
           "̄": "̅", "̅": "̅", "̇": "̇", "̈": "̈",
           "^": "̂", "ˆ": "̂", "˜": "̃", "~": "̃", "¯": "̅", "˙": "̇",
           "¨": "̈", "→": "⃗"}
ATTACH_RE = re.compile(r"^(?:[0-9]+(?:[.,][0-9]+)*[.,:;]?|[A-Za-z]|[-+=<>()\[\]{}|/!',.:;*]+|[0-9]*[A-Za-z][0-9]*)$")

# TeX extension font (CMEX): code → (unicode, depth below origin in em). Only the glyphs we can
# rebuild; delimiters and their pieces are left unknown (→ picture).
CMEX = {"P": ("∑", 1.0), "X": ("∑", 1.4), "Q": ("∏", 1.0), "Y": ("∏", 1.4), "R": ("∫", 1.11),
        "Z": ("∫", 2.22), "H": ("∮", 1.11), "I": ("∮", 2.22), "S": ("⋃", 1.0), "[": ("⋃", 1.4),
        "T": ("⋂", 1.0), "\\": ("⋂", 1.4), "p": ("√", 1.0), "q": ("√", 1.2), "r": ("√", 1.8),
        "s": ("√", 2.4)}
# Adobe Symbol encoding (fonts without a ToUnicode map, mostly MathType / old Word).
SYMBOL = dict(zip("ABGDEZHQIKLMNXOPRSTUFCYWJabgdezhqiklmnxoprstufcywjvV",
                  "ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩϑαβγδεζηθικλμνξοπρστυφχψωϕϖς"))
SYMBOL.update({chr(k): v for k, v in {
    0x2D: "−", 0x22: "∀", 0x24: "∃", 0x27: "∋", 0x2A: "∗", 0x40: "≅", 0x5C: "∴", 0x5E: "⊥",
    0x7E: "∼", 0xA2: "′", 0xA3: "≤", 0xA5: "∞", 0xAB: "↔", 0xAC: "←", 0xAD: "↑", 0xAE: "→",
    0xAF: "↓", 0xB0: "°", 0xB1: "±", 0xB2: "″", 0xB3: "≥", 0xB4: "×", 0xB5: "∝", 0xB6: "∂",
    0xB7: "•", 0xB8: "÷", 0xB9: "≠", 0xBA: "≡", 0xBB: "≈", 0xBC: "…", 0xC4: "⊗", 0xC5: "⊕",
    0xC6: "∅", 0xC7: "∩", 0xC8: "∪", 0xC9: "⊃", 0xCA: "⊇", 0xCB: "⊄", 0xCC: "⊂", 0xCD: "⊆",
    0xCE: "∈", 0xCF: "∉", 0xD0: "∠", 0xD1: "∇", 0xD5: "∏", 0xD6: "√", 0xD7: "⋅", 0xD8: "¬",
    0xD9: "∧", 0xDA: "∨", 0xDB: "⇔", 0xDC: "⇐", 0xDE: "⇒", 0xE1: "⟨", 0xE5: "∑", 0xF1: "⟩",
    0xF2: "∫"}.items()})
SYMBOL_KEEP = set("0123456789=+()[]{}|,./;:!<>#%&")


class Fail(Exception):
    """The geometry of a region is not understood: use a picture."""


# ---------------------------------------------------------------- glyphs, tokens, regions


@dataclass(eq=False)
class G:
    c: str          # unicode after mapping ("" when unknown)
    raw: str
    x0: float
    y0: float
    x1: float
    y1: float
    ox: float
    oy: float       # baseline
    size: float
    font: str
    italic: bool
    bold: bool
    vy0: float = 0.0  # visual top / bottom (TeX extension glyphs hang below their origin)
    vy1: float = 0.0

    @property
    def cx(self):
        return (self.x0 + self.x1) / 2

    @property
    def cy(self):
        return (self.vy0 + self.vy1) / 2


@dataclass(eq=False)
class Bar:
    x0: float
    x1: float
    y: float
    rect: tuple


@dataclass(eq=False)
class Region:
    id: int
    page: int
    glyphs: list = field(default_factory=list)
    bars: list = field(default_factory=list)
    other_paths: list = field(default_factory=list)
    display: bool = False
    baseline: float = 0.0
    omml: str | None = None
    png: bytes | None = None
    reason: str = ""
    body: float = 10.0
    space_before: bool = False
    space_after: bool = False
    fixed_rect: object = None  # figures: the drawing's box
    shape_xml: str | None = None  # figures: Word drawing group (figures.group_xml)
    shape_cx: int = 0
    shape_cy: int = 0

    @property
    def rect(self):
        if self.fixed_rect is not None:
            return pymupdf.Rect(self.fixed_rect)
        xs0 = [g.x0 for g in self.glyphs] + [b.x0 for b in self.bars]
        xs1 = [g.x1 for g in self.glyphs] + [b.x1 for b in self.bars]
        ys0 = [min(g.y0, g.vy0) for g in self.glyphs] + [b.y - 0.5 for b in self.bars]
        ys1 = [max(g.y1, g.vy1) for g in self.glyphs] + [b.y + 0.5 for b in self.bars]
        return pymupdf.Rect(min(xs0), min(ys0), max(xs1), max(ys1))

    @property
    def token(self):
        return f"QXF{self.id}FXQ"


def _is_math_font(font: str) -> bool:
    return bool(MATH_FONT_RE.search(font)) and not re.search(r"(?i)^CMR|^CMBX|^CMTI|^CMSS", font)


def _map_char(c: str, font: str):
    """Unicode and style overrides for one glyph. Returns (text, italic, bold) or (None,..)."""
    italic = bold = None
    o = ord(c) if c else 0
    if TEX_EXT_RE.search(font):
        return (CMEX[c][0] if c in CMEX else None), None, None
    if SYMBOL_FONT_RE.search(font) and (c in SYMBOL or 0xF020 <= o <= 0xF0FF):
        k = chr(o - 0xF000) if o >= 0xF000 else c
        if k in SYMBOL:
            return SYMBOL[k], False, None
        if k in SYMBOL_KEEP:
            return k, None, None
        return None, None, None
    if 0x1D400 <= o <= 0x1D7FF:
        name = unicodedata.name(c, "")
        base = unicodedata.normalize("NFKC", c)
        return base, ("ITALIC" in name), ("BOLD" in name)
    if c == "ℎ":
        return "h", True, None
    if c == "µ":
        return "μ", None, None
    if o < 0x20 or 0xE000 <= o <= 0xF8FF or o == 0xFFFD:
        return None, None, None
    return c, italic, bold


def _strong_char(c: str) -> bool:
    if not c:
        return True
    o = ord(c[0])
    if 0x391 <= o <= 0x3C9 or 0x1D400 <= o <= 0x1D7FF or 0x2200 <= o <= 0x22FF or 0x2A00 <= o <= 0x2AFF:
        return True
    if 0x20D0 <= o <= 0x20FF or 0x27C0 <= o <= 0x27EF:
        return True
    return c in "±×÷√∞∂∇∑∫∏≈≠≤≥−⋅′″ℏ"


def page_glyphs(page) -> list[G]:
    raw = page.get_text("rawdict", flags=TEXT_FLAGS)
    out = []
    for b in raw.get("blocks", []):
        for ln in b.get("lines", []):
            if abs(ln.get("dir", (1, 0))[0] - 1) > 1e-3:
                continue  # rotated text: leave to pdf2docx
            for s in ln["spans"]:
                font, size = s["font"], s["size"]
                fit = bool(s["flags"] & 2) or bool(ITALIC_FONT_RE.search(font))
                fbo = bool(s["flags"] & 16) or bool(BOLD_FONT_RE.search(font))
                for ch in s["chars"]:
                    raw_c = ch["c"]
                    if raw_c.isspace():
                        continue
                    c, it, bo = _map_char(raw_c, font)
                    x0, y0, x1, y1 = ch["bbox"]
                    ox, oy = ch["origin"]
                    g = G(c or "", raw_c, x0, y0, x1, y1, ox, oy, size, font,
                          fit if it is None else it, fbo if bo is None else bo)
                    # visual extent: TeX extension/radical glyphs hang below the origin
                    depth = None
                    if TEX_EXT_RE.search(font):
                        depth = CMEX[raw_c][1] if raw_c in CMEX else 2.4
                    elif c == "√" and re.search(r"(?i)CMSY|cmsy", font):
                        depth = 1.0
                    if depth is not None:
                        g.vy0, g.vy1 = oy, oy + depth * size
                    elif c in NARY or c == "√":
                        g.vy0, g.vy1 = y0, y1
                    else:
                        g.vy0, g.vy1 = oy - 0.68 * size, oy + 0.02 * size
                    out.append(g)
    return out


def page_bars(page, body: float):
    """Thin horizontal rules (fraction bars, radical overlines), radicals drawn as lines
    (MathType, Equation Editor 3) and other small paths."""
    bars, others, radicals, figures = [], [], [], []
    pw = page.rect.width
    for d in page.get_drawings():
        r = d["rect"]
        h, w = r.height, r.width
        items = d["items"]
        thin = h <= 1.6 and (d.get("width") or 0) <= 1.6
        if thin and 0.2 * body <= w <= 0.45 * pw and all(i[0] in ("l", "re") for i in items):
            bars.append(Bar(r.x0, r.x1, (r.y0 + r.y1) / 2, tuple(r)))
            continue
        rad = _drawn_radical(d, body)
        if rad:
            radicals.append(rad)
            continue
        if _is_figure(d, body):
            figures.append(r)
        elif w <= 0.45 * pw and h <= 6 * body:
            others.append(tuple(r))
    return bars, others, radicals, figures


def _is_figure(d, body) -> bool:
    """Part of a drawing (geometry figure, graph): slanted lines or curves, not table rules."""
    r = d["rect"]
    if max(r.width, r.height) < 2 * body:
        return False
    for it in d["items"]:
        if it[0] == "c":
            return True
        if it[0] == "l" and abs(it[1].x - it[2].x) > 1 and abs(it[1].y - it[2].y) > 1:
            return True
    return False


def _drawn_radical(d, body):
    """A polyline ending in a long horizontal top stroke: the hook of a radical sign."""
    segs = [(i[1], i[2]) for i in d["items"] if i[0] == "l"]
    if len(segs) < 2 or len(segs) != len(d["items"]) or d.get("fill") is not None and d.get("type") == "f":
        return None
    r = d["rect"]
    flat = [s for s in segs if abs(s[0].y - s[1].y) <= 0.6]
    if not flat:
        return None
    top = min(flat, key=lambda s: (round(s[0].y, 1), -abs(s[0].x - s[1].x)))
    a, b = sorted(top, key=lambda p: p.x)
    if b.x - a.x < 0.3 * body or abs(a.y - r.y0) > 0.8 or abs(b.x - r.x1) > 0.8:
        return None
    hook = [p for s in segs if s is not top for p in s]
    if any(p.x > a.x + 1.0 for p in hook) or r.y1 - r.y0 < 0.6 * body or a.x - r.x0 > 1.5 * body:
        return None
    g = G("√", "√", r.x0, a.y, a.x, r.y1, r.x0, r.y1, r.y1 - a.y, "drawn-radical", False, False, a.y, r.y1)
    return g, Bar(a.x, b.x, a.y, (a.x, a.y - 0.3, b.x, a.y + 0.3)), tuple(r)


@dataclass(eq=False)
class Tok:
    glyphs: list
    kind: str  # strong | script | attach | text
    x0: float = 0
    y0: float = 0
    x1: float = 0
    y1: float = 0

    def box(self):
        self.x0 = min(g.x0 for g in self.glyphs)
        self.x1 = max(g.x1 for g in self.glyphs)
        self.y0 = min(g.vy0 for g in self.glyphs)
        self.y1 = max(g.vy1 for g in self.glyphs)
        return self

    @property
    def text(self):
        return "".join(g.c or "?" for g in self.glyphs)


def _has_stack(r) -> bool:
    """Region holds something with material above/below it (bar, ∑, lim); cached by token count."""
    key = (len(r["toks"]), len(r["bars"]))
    if r.get("_sk") != key:
        r["_sk"] = key
        r["_st"] = bool(r["bars"]) or any(g.c in NARY for tt in r["toks"] for g in tt.glyphs) \
            or any(tt.text.lower() in ("lim", "max", "min") for tt in r["toks"])
    return r["_st"]


def _tokens(glyphs: list[G], body: float) -> list[Tok]:
    toks, cur = [], []
    for g in glyphs:
        if cur:
            p = cur[-1]
            same = (abs(g.oy - p.oy) < 0.05 * body and -0.3 * body <= g.x0 - p.x1 < 0.12 * body
                    and g.font == p.font and abs(g.size - p.size) < 0.1)
            if not same:
                toks.append(cur)
                cur = []
        cur.append(g)
    if cur:
        toks.append(cur)
    out = []
    for gs in toks:
        t = Tok(gs, "text").box()
        txt = t.text
        size = max(g.size for g in gs)
        if any(_strong_char(g.c) or (_is_math_font(g.font) and g.c not in ".,;:") for g in gs):
            t.kind = "strong"
        elif size <= 0.82 * body and (len(txt) <= 3 or txt.lower() in FUNCS or ATTACH_RE.match(txt)
                                       or (len(txt) <= 6 and txt.isalnum())):
            t.kind = "script"
        elif ATTACH_RE.match(txt) or txt.lower() in FUNCS or (all(g.italic for g in gs) and len(txt) <= 3):
            t.kind = "attach"
        out.append(t)
    return out


def _vov(a0, a1, b0, b1):
    return min(a1, b1) - max(a0, b0)


def find_regions(page, pno: int, start_id: int = 0) -> list[Region]:
    glyphs = page_glyphs(page)
    if not glyphs:
        return []
    sizes = {}
    for g in glyphs:
        if not _is_math_font(g.font):
            k = round(g.size * 2) / 2
            sizes[k] = sizes.get(k, 0) + 1
    body = max(sizes, key=sizes.get) if sizes else 10.0
    bars, others, radicals, figures = page_bars(page, body)
    for g, b, _ in radicals:
        glyphs.append(g)
        bars.append(b)
    toks = _tokens(glyphs, body)

    # script seeds need a full-size neighbour on the left with a different baseline
    def script_ok(t: Tok):
        for u in toks:
            if u is t or u.kind == "script":
                continue
            us = max(g.size for g in u.glyphs)
            if us <= 0.82 * body:
                continue
            gap = t.x0 - u.x1
            if -0.5 <= gap <= 0.35 * body and _vov(t.y0, t.y1, u.y0 - 0.5 * body, u.y1 + 0.5 * body) > 0:
                if abs(t.glyphs[0].oy - u.glyphs[-1].oy) >= 0.12 * body:
                    return True
        return False

    def stacked_ok(t: Tok):
        # small glyphs stacked over/under a big operator or "lim"
        for u in toks:
            if u is t:
                continue
            if u.kind == "strong" and any(g.c in NARY for g in u.glyphs) or u.text.lower() in ("lim", "max", "min", "sup", "inf"):
                if _vov(t.x0, t.x1, u.x0 - 2, u.x1 + 2) > 0 and (0 <= t.y0 - u.y1 < 0.6 * body or 0 <= u.y0 - t.y1 < 0.6 * body):
                    return True
        return False

    # fraction bars: glyphs above and below inside the bar's span; radical overlines: √ at left
    used_bars = []
    roots = [g for g in glyphs if g.c == "√"]
    for b in bars:
        rad = any(abs(g.x1 - b.x0) <= 2.5 and abs(b.y - g.vy0) <= max(2.5, 0.3 * g.size) for g in roots)
        if rad:
            used_bars.append(b)
            continue
        inside = [g for g in glyphs if b.x0 - 1 <= g.cx <= b.x1 + 1]
        above = [g for g in inside if 0 < b.y - g.cy <= 1.4 * body]
        below = [g for g in inside if 0 < g.cy - b.y <= 1.4 * body]
        if not above or not below:
            continue
        spill = [g for g in above + below if g.x0 < b.x0 - 2 or g.x1 > b.x1 + 2]
        ca = (min(g.x0 for g in above) + max(g.x1 for g in above)) / 2
        cb = (min(g.x0 for g in below) + max(g.x1 for g in below)) / 2
        mid = (b.x0 + b.x1) / 2
        tol = max(0.3 * body, 0.35 * (b.x1 - b.x0))
        if spill or abs(ca - mid) > tol or abs(cb - mid) > tol:
            continue
        # table rules touch other rules at their ends
        if any(abs(o[0] - b.x0) < 1.5 or abs(o[2] - b.x1) < 1.5 for o in others if o[3] - o[1] > 4 and o[1] - 2 <= b.y <= o[3] + 2):
            continue
        used_bars.append(b)

    regions: list[dict] = []
    for t in toks:
        if t.kind == "strong" or (t.kind == "script" and (script_ok(t) or stacked_ok(t))):
            regions.append({"toks": [t], "bars": [], "box": [t.x0, t.y0, t.x1, t.y1]})
    for b in used_bars:
        regions.append({"toks": [], "bars": [b], "box": [b.x0, b.y - 0.5, b.x1, b.y + 0.5]})
    if not regions:
        return []

    def grow(r, x0, y0, x1, y1):
        bx = r["box"]
        bx[0], bx[1], bx[2], bx[3] = min(bx[0], x0), min(bx[1], y0), max(bx[2], x1), max(bx[3], y1)

    owner = {}
    for i, r in enumerate(regions):
        for t in r["toks"]:
            owner[id(t)] = i

    def near(r, t: Tok):
        x0, y0, x1, y1 = r["box"]
        cx, cy = (t.x0 + t.x1) / 2, (t.y0 + t.y1) / 2
        if x0 - 0.5 <= cx <= x1 + 0.5 and y0 - 0.5 <= cy <= y1 + 0.5:
            return True  # inside the region box
        hgap = max(t.x0 - x1, x0 - t.x1)
        vgap = max(t.y0 - y1, y0 - t.y1)
        # every rule below needs the token within these gaps: skip the far ones cheaply
        if hgap > 0.6 * body or (vgap > 0.45 * body and t.y1 > t.y0 and y1 > y0):
            return False
        th = t.y1 - t.y0
        if t.kind == "text":
            # units glued to a formula (m/s², kg) — touching, short
            touching = max(t.x0 - x1, x0 - t.x1) <= 0.08 * body and _vov(t.y0, t.y1, y0, y1) >= 0.5 * th
            return touching and len(t.glyphs) <= 4 and all(g.c.isalpha() for g in t.glyphs)
        vo = _vov(t.y0, t.y1, y0, y1)
        if vo >= 0.35 * min(th, y1 - y0) and hgap <= 0.6 * body:
            return True
        if _has_stack(r) and _vov(t.x0, t.x1, x0 - 1, x1 + 1) > 0.3 * (t.x1 - t.x0):
            if vgap <= 0.45 * body:
                return True
        return False

    alive = [True] * len(regions)
    changed = True
    rounds = 0
    dirty = set(range(len(regions)))  # regions that changed last round; the others were checked
    while changed and rounds < 30:
        changed = False
        rounds += 1
        touched = set()
        # attach tokens
        order = sorted(dirty)
        for t in toks:
            if id(t) in owner:
                continue
            for i in order:
                r = regions[i]
                if alive[i] and near(r, t):
                    r["toks"].append(t)
                    owner[id(t)] = i
                    grow(r, t.x0, t.y0, t.x1, t.y1)
                    touched.add(i)
                    changed = True
                    break
        dirty |= touched
        # merge regions that touch
        for i in range(len(regions)):
            if not alive[i]:
                continue
            for j in range(i + 1, len(regions)):
                if not alive[j] or (i not in dirty and j not in dirty):
                    continue
                a, b = regions[i]["box"], regions[j]["box"]
                vo = _vov(a[1], a[3], b[1], b[3])
                hgap = max(b[0] - a[2], a[0] - b[2])
                minh = min(a[3] - a[1], b[3] - b[1])
                stacked = _vov(a[0], a[2], b[0], b[2]) > 0 and max(b[1] - a[3], a[1] - b[3]) <= 0.45 * body \
                    and (regions[i]["bars"] or regions[j]["bars"])
                tall = min(a[3] - a[1], b[3] - b[1]) >= 2 * body and vo >= 0.8 * minh and hgap <= 1.5 * body
                if (vo >= 0.5 * minh and hgap <= 0.6 * body) or stacked or tall or (hgap < 0 and vo > 0):
                    ri, rj = regions[i], regions[j]
                    ri["toks"] += rj["toks"]
                    ri["bars"] += rj["bars"]
                    for t in rj["toks"]:
                        owner[id(t)] = i
                    grow(ri, *rj["box"])
                    alive[j] = False
                    touched.add(i)
                    dirty.add(i)
                    changed = True
        dirty = touched

    out = []
    rid = start_id
    for i, r in enumerate(regions):
        if not alive[i]:
            continue
        gl = sorted((g for t in r["toks"] for g in t.glyphs), key=lambda g: (g.x0, g.oy))
        reg = Region(rid, pno, gl, r["bars"], body=body)
        if not gl:
            continue
        if not _worth_it(reg, body):
            continue
        # labels inside a drawing (a√3 beside an edge of a pyramid) stay where pdf2docx puts them
        rr = reg.rect
        if any(f.intersects(rr) for f in figures):
            continue
        rect = reg.rect
        reg.other_paths = [o for o in others if rect.x0 - 1 <= o[0] and o[2] <= rect.x1 + 1
                           and rect.y0 - 1 <= o[1] and o[3] <= rect.y1 + 1]
        rid += 1
        out.append(reg)
        if len(out) >= MAX_REGIONS_PER_PAGE:
            break
    # display = nothing else on the region's band
    rest = [g for g in glyphs if not any(g in r.glyphs for r in out)]
    for reg in out:
        rc = reg.rect
        band = [g for g in rest if _vov(g.vy0, g.vy1, rc.y0, rc.y1) > 0.3 * (g.vy1 - g.vy0)]
        eqno = [g for g in band if g.x0 - rc.x1 > 2.5 * body]
        reg.display = len(band) == len(eqno) and (not eqno or re.match(r"^\(\d+[a-z]?(\.\d+)?\)$", "".join(g.c for g in sorted(eqno, key=lambda g: g.x0))) is not None)
    # drawings (geometry figures) → editable Word shapes
    try:
        figs = _figure_regions(page, pno, rid, body, glyphs, out)
    except Exception:  # noqa: BLE001 - a figure we cannot rebuild stays a pdf2docx picture
        figs = []
    if figs:
        # formulas inside a drawing (a variation table) are its labels now
        inside = {id(g) for f in figs for g in f.glyphs}
        out = [r for r in out if not any(id(g) in inside for g in r.glyphs)]
    return out + figs


def _figure_regions(page, pno, rid, body, glyphs, regs):
    import figures
    out = []
    for fig in figures.find_figures(page, body, glyphs, set()):
        # formula regions mostly inside the drawing join it as labels; ones only touching its
        # edge keep their glyphs (and stay formulas)
        box = fig["draw_rect"]
        keep = {id(g) for r in regs for g in r.glyphs
                if not box.contains(pymupdf.Point(r.rect.x0 + r.rect.width / 2, r.rect.y0 + r.rect.height / 2))}
        seen, labels = set(), []
        for g in fig["labels"]:
            k = (round(g.x0, 1), round(g.oy, 1), g.c)
            if id(g) in keep or k in seen:  # TikZ sometimes draws a node's text twice
                continue
            seen.add(k)
            labels.append(g)
        fig["labels"] = labels
        fig["rect"] = pymupdf.Rect(box)
        for g in labels:
            fig["rect"] |= pymupdf.Rect(g.x0, g.y0, g.x1, g.y1)
        xml, cx, cy = figures.group_xml(fig, body)
        reg = Region(rid, pno, list(fig["labels"]), [], display=True, body=body, fixed_rect=fig["rect"],
                     shape_xml=xml, shape_cx=cx, shape_cy=cy, reason="figure")
        rid += 1
        out.append(reg)
    return out


def _worth_it(reg: Region, body: float) -> bool:
    """Leave plain one-line text (an italic variable, "≈", "a = 2") to pdf2docx."""
    if reg.bars or reg.other_paths:
        return True
    gl = reg.glyphs
    # plain text with a raised footnote mark or "m²" stays text: a formula needs a math hint
    if not any(_is_math_font(g.font) or _strong_char(g.c) or (g.italic and g.c.isalpha()) or g.c in "=+<>"
               for g in gl):
        return False
    if any(not g.c for g in gl):
        return True  # unknown glyphs (TeX extension font, private-use symbols)
    if any(g.c in NARY or g.c == "√" or g.c in ACCENTS and (0x20D0 <= ord(g.c) <= 0x20FF) for g in gl):
        return True
    if any(TEX_EXT_RE.search(g.font) for g in gl):
        return True
    main = max((g.size for g in gl if g.c not in NARY and g.c != "√"), default=body)
    base = [g.oy for g in gl if g.size >= 0.85 * main]
    if not base:
        return False
    bl = sorted(base)[len(base) // 2]
    return any(abs(g.oy - bl) >= 0.12 * body for g in gl)


# ------------------------------------------------------------------- geometry → math tree


@dataclass(eq=False)
class Box:
    """An already-built structure (fraction, radical, operator with limits) in the flow."""
    node: object
    x0: float
    y0: float
    x1: float
    y1: float
    glyphs: int
    nary: str = ""


def _union(items):
    x0 = min(_bx(i)[0] for i in items)
    y0 = min(_bx(i)[1] for i in items)
    x1 = max(_bx(i)[2] for i in items)
    y1 = max(_bx(i)[3] for i in items)
    return x0, y0, x1, y1


def _bx(i):
    if isinstance(i, G):
        return i.x0, i.vy0, i.x1, i.vy1
    if isinstance(i, Bar):
        return i.x0, i.y - 0.3, i.x1, i.y + 0.3
    return i.x0, i.y0, i.x1, i.y1


def _cx(i):
    b = _bx(i)
    return (b[0] + b[2]) / 2


def _cy(i):
    b = _bx(i)
    return (b[1] + b[3]) / 2


def _count(items):
    return sum(1 if isinstance(i, G) else (i.glyphs if isinstance(i, Box) else 0) for i in items)


def parse(items, body: float):
    """Turn glyphs/bars/boxes into a node tree. Raises Fail when unsure."""
    items = list(items)
    if not any(isinstance(i, (G, Box)) for i in items):
        raise Fail("empty")
    bars = sorted((i for i in items if isinstance(i, Bar)), key=lambda b: b.x1 - b.x0, reverse=True)
    rest = [i for i in items if not isinstance(i, Bar)]
    while bars:
        b = bars.pop(0)
        rad = next((g for g in rest if isinstance(g, G) and g.c == "√" and abs(g.x1 - b.x0) <= 2.5
                    and abs(b.y - g.vy0) <= max(2.5, 0.3 * g.size)), None)
        if rad:
            inner = [i for i in rest if i is not rad and b.x0 - 0.5 <= _cx(i) <= b.x1 + 1 and b.y < _cy(i) <= rad.vy1 + 1]
            inner_bars = [x for x in bars if b.x0 - 0.5 <= x.x0 and x.x1 <= b.x1 + 1 and b.y < x.y <= rad.vy1 + 1]
            deg = [i for i in rest if i is not rad and i not in inner and isinstance(i, G) and i.size <= 0.85 * rad.size
                   and i.x1 <= rad.x1 + 1 and i.x0 >= rad.x0 - 1 and _cy(i) < rad.cy]
            if not inner:
                raise Fail("empty radical")
            node = ("rad", parse(deg, body) if deg else None, parse(inner + inner_bars, body))
            used = [rad] + inner + deg
            box = Box(node, *_union(used + [b]), _count(used))
            for x in inner_bars:
                bars.remove(x)
        else:
            num = [i for i in rest if b.x0 - 1 <= _cx(i) <= b.x1 + 1 and _cy(i) < b.y]
            den = [i for i in rest if b.x0 - 1 <= _cx(i) <= b.x1 + 1 and _cy(i) > b.y]
            # keep only the stack right next to the bar (not limits of an operator far above)
            num = [i for i in num if b.y - _bx(i)[3] <= 1.2 * body]
            den = [i for i in den if _bx(i)[1] - b.y <= 1.2 * body]
            nb = [x for x in bars if b.x0 - 1 <= (x.x0 + x.x1) / 2 <= b.x1 + 1 and b.y - 2.5 * body < x.y < b.y]
            db = [x for x in bars if b.x0 - 1 <= (x.x0 + x.x1) / 2 <= b.x1 + 1 and b.y < x.y < b.y + 2.5 * body]
            if not num or not den:
                raise Fail("fraction without numerator/denominator")
            node = ("f", parse(num + nb, body), parse(den + db, body))
            used = num + den
            box = Box(node, *_union(used + [b]), _count(used))
            for x in nb + db:
                bars.remove(x)
        rest = [i for i in rest if i not in used] + [box]
    return _parse_flow(rest, body)


def _parse_flow(items, body):
    glyphs = [i for i in items if isinstance(i, G)]
    if any(not g.c for g in glyphs):
        raise Fail("unknown glyph")
    big = [g for g in glyphs if g.c in NARY]
    normal = [g for g in glyphs if g.c not in NARY and g.c != "√"]
    if normal:
        main = max(g.size for g in normal)
        bl_list = sorted(g.oy for g in normal if g.size >= 0.85 * main)
        baseline = bl_list[len(bl_list) // 2]
    else:
        main = max((g.size for g in glyphs), default=body)
        baseline = None

    # operators with stacked limits
    taken = set()
    boxes = [i for i in items if isinstance(i, Box)]
    for op in big:
        over = [i for i in items if i is not op and id(i) not in taken and op.x0 - 2 <= _cx(i) <= op.x1 + 2 and _bx(i)[3] <= op.vy0 + 0.15 * (op.vy1 - op.vy0)]
        under = [i for i in items if i is not op and id(i) not in taken and op.x0 - 2 <= _cx(i) <= op.x1 + 2 and _bx(i)[1] >= op.vy1 - 0.15 * (op.vy1 - op.vy0)]
        if over or under:
            for i in over + under:
                taken.add(id(i))
            node = ("naryop", op.c, parse(under, body) if under else None, parse(over, body) if over else None, "undOvr")
            boxes.append(Box(node, *_union([op] + over + under), 1 + _count(over + under), nary=op.c))
            taken.add(id(op))
    # lim / max / min with a limit underneath
    if baseline is not None:
        lowers = [g for g in glyphs if id(g) not in taken and g.oy - baseline > 0.45 * main and g.size <= 0.85 * main]
        if lowers:
            words = _runs([g for g in glyphs if id(g) not in taken and abs(g.oy - baseline) < 0.1 * main], body)
            for w in words:
                lim = [g for g in lowers if id(g) not in taken and w[0].x0 - 3 <= g.cx <= w[-1].x1 + 3]
                if lim and len(w) >= 2:
                    for g in w + lim:
                        taken.add(id(g))
                    node = ("limlow", ("r", w), parse(lim, body))
                    boxes.append(Box(node, *_union(w + lim), len(w) + len(lim)))
    flow = [i for i in items if id(i) not in taken and not isinstance(i, Box)] + [b for b in boxes if id(b) not in taken]
    flow.sort(key=lambda i: (_bx(i)[0], _cy(i)))
    if baseline is None:
        # only boxes (and maybe operators): sequence as is
        return ("seq", [_box_or_glyph(i) for i in flow])

    seq = []  # list of nodes; scripts attach to seq[-1]
    k = 0
    while k < len(flow):
        i = flow[k]
        if isinstance(i, Box):
            seq.append(i)
            k += 1
            continue
        g = i
        off = g.oy - baseline
        is_script = g.size <= 0.85 * main and abs(off) >= 0.08 * main and g.c not in NARY
        if g.c in NARY:
            is_script = False
        if not is_script and abs(off) > 0.3 * main and g.c not in NARY and g.c != "√":
            raise Fail("glyph off the baseline")
        if not is_script:
            seq.append(g)
            k += 1
            continue
        # gather a run of script glyphs (sub and/or sup) up to the next main-line item
        grp = []
        while k < len(flow) and isinstance(flow[k], G) and flow[k].size <= 0.85 * main and abs(flow[k].oy - baseline) >= 0.08 * main:
            grp.append(flow[k])
            k += 1
        if not seq:
            raise Fail("script without base")
        sups = [x for x in grp if x.oy < baseline]
        subs = [x for x in grp if x.oy > baseline]
        base = seq.pop()
        seq.append(("scr", base, parse(subs, body) if subs else None, parse(sups, body) if sups else None))
    nodes = _group_runs(seq, body)
    return ("seq", _apply_nary(nodes))


def _runs(glyphs, body):
    glyphs = sorted(glyphs, key=lambda g: g.x0)
    out, cur = [], []
    for g in glyphs:
        if cur and (g.x0 - cur[-1].x1 > 0.15 * body or not g.c.isalpha() or g.italic != cur[-1].italic):
            out.append(cur)
            cur = []
        if g.c.isalpha():
            cur.append(g)
        else:
            if cur:
                out.append(cur)
            cur = []
    if cur:
        out.append(cur)
    return out


def _box_or_glyph(i):
    if isinstance(i, Box):
        return i.node
    return ("r", [i])


def _group_runs(seq, body):
    """Merge neighbouring glyphs with the same style into runs; boxes/scripts stay nodes."""
    out = []
    for it in seq:
        if isinstance(it, G):
            if it.c in ACCENTS and 0x20D0 <= ord(it.c) <= 0x20FF or (0x300 <= ord(it.c) <= 0x36F):
                out.append(("accent", it.c))
                continue
            if out and out[-1][0] == "r" and _same_style(out[-1][1][-1], it):
                out[-1][1].append(it)
            else:
                out.append(("r", [it]))
        elif isinstance(it, Box):
            out.append(it.node)
        else:  # ("scr", base, sub, sup)
            _, base, sub, sup = it
            bnode = base.node if isinstance(base, Box) else (("r", [base]) if isinstance(base, G) else base)
            out.append(("scr", bnode, sub, sup))
    # combining accents (TeX \vec puts the arrow before its letter, Unicode after)
    fixed = []
    k = 0
    while k < len(out):
        n = out[k]
        if n[0] == "accent":
            if k + 1 < len(out):
                nxt = out[k + 1]
                if nxt[0] == "r" and len(nxt[1]) > 1:
                    first = ("r", nxt[1][:1])
                    fixed.append(("acc", n[1], first))
                    out[k + 1] = ("r", nxt[1][1:])
                else:
                    fixed.append(("acc", n[1], nxt))
                    k += 1
            elif fixed:
                fixed[-1] = ("acc", n[1], fixed[-1])
            else:
                raise Fail("lonely accent")
        else:
            fixed.append(n)
        k += 1
    return fixed


def _same_style(a: G, b: G):
    if a.c.isalpha() != b.c.isalpha():
        return True
    return a.italic == b.italic and a.bold == b.bold


def _apply_nary(nodes):
    """∑/∫ nodes take what follows them up to a relation as their operand."""
    out = []
    k = 0
    while k < len(nodes):
        n = nodes[k]
        op = None
        if n[0] == "naryop":
            op = n
        elif n[0] == "r" and len(n[1]) == 1 and n[1][0].c in NARY:
            op = ("naryop", n[1][0].c, None, None, "subSup")
        elif n[0] == "scr" and n[1][0] == "r" and len(n[1][1]) == 1 and n[1][1][0].c in NARY:
            op = ("naryop", n[1][1][0].c, n[2], n[3], "subSup")
        if op is None and n[0] == "r":
            # a run may hold the operator in the middle: split it
            cs = n[1]
            idx = next((j for j, g in enumerate(cs) if g.c in NARY), None)
            if idx is not None:
                parts = [("r", cs[:idx])] if idx else []
                parts.append(("r", [cs[idx]]))
                if idx + 1 < len(cs):
                    parts.append(("r", cs[idx + 1:]))
                nodes = nodes[:k] + parts + nodes[k + 1:]
                continue
        if op is None:
            out.append(n)
            k += 1
            continue
        # operand
        operand = []
        k += 1
        while k < len(nodes):
            m = nodes[k]
            if m[0] == "r":
                cut = next((j for j, g in enumerate(m[1]) if g.c in RELATIONS or g.c in ",;"), None)
                if cut is not None:
                    if cut:
                        operand.append(("r", m[1][:cut]))
                    nodes = nodes[:k] + [("r", m[1][cut:])] + nodes[k + 1:]
                    break
            operand.append(m)
            k += 1
        out.append(("nary", op[1], op[2], op[3], op[4], ("seq", _apply_nary(operand))))
    return out


# ------------------------------------------------------------------------- OMML output

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _mrun(text, sty=None):
    rpr = f'<m:rPr><m:sty m:val="{sty}"/></m:rPr>' if sty else ""
    return (f'<m:r>{rpr}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
            f'<m:t xml:space="preserve">{_esc(text)}</m:t></m:r>')


def _run_xml(glyphs):
    out, buf, sty = [], "", None
    for g in glyphs:
        s = None
        if g.c.isalpha() and len(g.c) == 1 and (0x41 <= ord(g.c) <= 0x7A or 0x391 <= ord(g.c) <= 0x3C9):
            s = ("bi" if g.italic else "b") if g.bold else (None if g.italic else "p")
        elif g.c.isalpha():
            s = None if g.italic else "p"
        if buf and s != sty:
            out.append(_mrun(buf, sty))
            buf = ""
        buf += g.c
        sty = s
    if buf:
        out.append(_mrun(buf, sty))
    return "".join(out)


def omml(node) -> str:
    if node is None:
        return ""
    kind = node[0]
    if kind == "seq":
        return "".join(omml(n) for n in node[1])
    if kind == "r":
        return _run_xml(node[1])
    if kind == "f":
        return f"<m:f><m:num>{omml(node[1])}</m:num><m:den>{omml(node[2])}</m:den></m:f>"
    if kind == "rad":
        if node[1] is None:
            return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{omml(node[2])}</m:e></m:rad>'
        return f"<m:rad><m:deg>{omml(node[1])}</m:deg><m:e>{omml(node[2])}</m:e></m:rad>"
    if kind == "scr":
        _, base, sub, sup = node
        b = omml(base)
        if sub is not None and sup is not None:
            return f"<m:sSubSup><m:e>{b}</m:e><m:sub>{omml(sub)}</m:sub><m:sup>{omml(sup)}</m:sup></m:sSubSup>"
        if sub is not None:
            return f"<m:sSub><m:e>{b}</m:e><m:sub>{omml(sub)}</m:sub></m:sSub>"
        return f"<m:sSup><m:e>{b}</m:e><m:sup>{omml(sup)}</m:sup></m:sSup>"
    if kind == "nary":
        _, ch, sub, sup, loc, e = node
        pr = f'<m:chr m:val="{ch}"/><m:limLoc m:val="{loc}"/>'
        if sub is None:
            pr += '<m:subHide m:val="1"/>'
        if sup is None:
            pr += '<m:supHide m:val="1"/>'
        return (f"<m:nary><m:naryPr>{pr}</m:naryPr><m:sub>{omml(sub)}</m:sub><m:sup>{omml(sup)}</m:sup>"
                f"<m:e>{omml(e)}</m:e></m:nary>")
    if kind == "naryop":  # operator with limits but nothing after it
        return omml(("nary", node[1], node[2], node[3], node[4], ("seq", [])))
    if kind == "limlow":
        return f"<m:limLow><m:e>{omml(node[1])}</m:e><m:lim>{omml(node[2])}</m:lim></m:limLow>"
    if kind == "acc":
        return f'<m:acc><m:accPr><m:chr m:val="{node[1]}"/></m:accPr><m:e>{omml(node[2])}</m:e></m:acc>'
    raise Fail(f"node {kind}")


def _count_nodes(node) -> int:
    if node is None:
        return 0
    k = node[0]
    if k == "r":
        return len(node[1])
    if k == "seq":
        return sum(_count_nodes(n) for n in node[1])
    if k == "f":
        return _count_nodes(node[1]) + _count_nodes(node[2])
    if k == "rad":
        return 1 + _count_nodes(node[1]) + _count_nodes(node[2])
    if k == "scr":
        return _count_nodes(node[1]) + _count_nodes(node[2]) + _count_nodes(node[3])
    if k == "nary":
        return 1 + _count_nodes(node[2]) + _count_nodes(node[3]) + _count_nodes(node[5])
    if k == "naryop":
        return 1 + _count_nodes(node[2]) + _count_nodes(node[3])
    if k == "limlow":
        return _count_nodes(node[1]) + _count_nodes(node[2])
    if k == "acc":
        return 1 + _count_nodes(node[2])
    return 0


def build(reg: Region, body: float):
    """Fill reg.omml or (fallback) leave it None; returns the main baseline."""
    try:
        if reg.other_paths:
            raise Fail("drawn parts")
        tree = parse(reg.glyphs + reg.bars, body)
        if _count_nodes(tree) != len(reg.glyphs):
            raise Fail("lost glyphs")
        reg.omml = omml(tree)
    except (Fail, RecursionError, ValueError, IndexError) as e:
        reg.omml = None
        reg.reason = str(e)[:60]


def _baseline(reg: Region):
    main = max((g.size for g in reg.glyphs if g.c not in NARY and g.c != "√"), default=reg.body)
    gs = [g for g in reg.glyphs if g.size >= 0.85 * main and g.c not in NARY and g.c != "√"]
    if reg.bars:
        # glyphs above or below the widest bar are numerator/denominator: the text line runs
        # through the bar (the math axis sits about 0.3 em above the baseline)
        bar = max(reg.bars, key=lambda b: b.x1 - b.x0)
        on_axis = [g for g in gs if g.vy0 < bar.y < g.vy1 or not (bar.x0 - 1 <= g.cx <= bar.x1 + 1)]
        gs = on_axis
        if not gs:
            return bar.y + 0.3 * reg.body
    bl = sorted(g.oy for g in gs)
    if bl:
        return bl[len(bl) // 2]
    return reg.rect.y1


# ------------------------------------------------------------------------- page analysis


@dataclass
class Plan:
    regions: dict  # page number → list[Region]

    @property
    def all(self):
        return [r for rs in self.regions.values() for r in rs]


OPERATOR_WORDS = re.compile(r"log|ln|lim|max|min|sin|cos|tan|cot|arc|exp|det|gcd|mod|sup|inf|đáy|xq|tp")


def _texty(reg: Region) -> bool:
    """Ordinary words (Vietnamese text swept into a region over several lines), not operators."""
    run, words = [], 0
    for g in sorted(reg.glyphs, key=lambda g: (round(g.oy), g.x0)) + [None]:
        if g is not None and g.c.isalpha() and g.c.islower() and not _is_math_font(g.font):
            run.append(g.c)
            continue
        if run:
            words += len(OPERATOR_WORDS.sub("", "".join(run)))
            run = []
    return words >= 6


def analyze(doc, deadline: float | None = None) -> Plan:
    """Formula and figure regions per page. With a deadline (time.monotonic()), pages after it
    are left to pdf2docx untouched, so a long file still converts in time."""
    import time

    regions = {}
    rid = 0
    for pno, page in enumerate(doc):
        if deadline is not None and time.monotonic() > deadline:
            break
        if page.rotation:
            continue
        try:
            regs = find_regions(page, pno, rid)
        except Exception:  # noqa: BLE001 - never break the conversion over formulas
            regs = []
        kept = []
        for r in regs:
            if r.shape_xml is not None:
                r.baseline = r.rect.y1
            else:
                r.baseline = _baseline(r)
                build(r, r.body)
            if r.omml is None and r.shape_xml is None and _texty(r):
                continue  # a picture would freeze words: leave them to pdf2docx
            if r.shape_xml is None and not r.bars and all(g.size < 0.8 * r.body for g in r.glyphs):
                continue  # only small print (the x→1⁻ under a lim that stayed text): leave it
            if r.omml is None:
                clip = r.rect + (-1.5, -1.5, 1.5, 1.5)
                r.png = page.get_pixmap(clip=clip, dpi=IMAGE_DPI, alpha=False).tobytes("png")
            kept.append(r)
        rid += len(regs)
        if kept:
            regions[pno] = kept
    return Plan(regions)


# ------------------------------------------------------------- pdf2docx extraction hooks

_local = threading.local()


def _merge_space_spans(blocks):
    """MuPDF ≥1.25 puts synthesized spaces in their own span (other char_flags); pdf2docx drops
    whitespace-only spans, so TeX PDFs lose every space. Glue them back to the previous span."""
    for b in blocks:
        for ln in b.get("lines", []):
            spans = ln.get("spans", [])
            out = []
            for s in spans:
                if out:
                    p = out[-1]
                    if (p["font"] == s["font"] and abs(p["size"] - s["size"]) < 0.01 and p["color"] == s["color"]
                            and p["flags"] == s["flags"] and p.get("alpha", 255) == s.get("alpha", 255)):
                        p["chars"] = p["chars"] + s["chars"]
                        p["bbox"] = tuple(pymupdf.Rect(p["bbox"]) | pymupdf.Rect(s["bbox"]))
                        continue
                out.append(s)
            ln["spans"] = out
    return blocks


def _token_span(reg: Region, body: float, y0: float, y1: float):
    r = reg.rect
    n = len(reg.token)
    oy = reg.baseline
    w = (r.x1 - r.x0) / n
    chars = [{"c": c, "origin": (r.x0 + k * w, oy), "bbox": (r.x0 + k * w, y0, r.x0 + (k + 1) * w, y1)}
             for k, c in enumerate(reg.token)]
    return {"size": body, "flags": 0, "bidi": 0, "char_flags": 16, "font": TOKEN_FONT, "color": 0,
            "alpha": 255, "ascender": 0.8, "descender": -0.2, "origin": (r.x0, oy),
            "bbox": (r.x0, y0, r.x1, y1), "chars": chars}


def _token_band(reg: Region, body: float, lines):
    """Vertical extent for the placeholder: the formula's height, without overlapping the text
    lines above and below (so pdf2docx keeps the paragraphs apart)."""
    r = reg.rect
    y0, y1 = r.y0, r.y1
    for ln in lines:
        lb = ln["bbox"]
        if _vov(lb[0], lb[2], r.x0 - 2 * body, r.x1 + 2 * body) <= 0:
            continue
        oy = ln["spans"][0]["origin"][1]
        if abs(oy - reg.baseline) <= 0.35 * body:
            continue  # same line of text
        if oy < reg.baseline and lb[3] > y0:
            y0 = min(lb[3] + 0.3, reg.baseline - 0.8 * body)
        elif oy > reg.baseline and lb[1] < y1:
            y1 = max(lb[1] - 0.3, reg.baseline + 0.25 * body)
    return min(y0, reg.baseline - 0.8 * body), max(y1, reg.baseline + 0.25 * body)


def _swap_text(blocks, regs):
    if not regs:
        return blocks
    sizes = {}
    for b in blocks:
        for ln in b.get("lines", []):
            for s in ln["spans"]:
                sizes[round(s["size"] * 2) / 2] = sizes.get(round(s["size"] * 2) / 2, 0) + len(s["chars"])
    body = max(sizes, key=sizes.get) if sizes else 10.0
    keys = {}
    for reg in regs:
        for g in reg.glyphs:
            keys[(round(g.x0, 2), round(g.y0, 2), g.raw)] = reg

    for b in blocks:
        for ln in b.get("lines", []):
            for s in ln["spans"]:
                s["chars"] = [c for c in s["chars"]
                              if (round(c["bbox"][0], 2), round(c["bbox"][1], 2), c["c"]) not in keys]
            ln["spans"] = [s for s in ln["spans"] if s["chars"]]
            for s in ln["spans"]:
                s["bbox"] = _chars_bbox(s["chars"])
        b["lines"] = [ln for ln in b.get("lines", []) if any(not c["c"].isspace() for s in ln["spans"] for c in s["chars"])]
        for ln in b["lines"]:
            ln["bbox"] = _union_bbox([s["bbox"] for s in ln["spans"]])
    blocks = [b for b in blocks if b.get("type", 0) != 0 or b["lines"]]
    for b in blocks:
        if b.get("type", 0) == 0:
            b["bbox"] = _union_bbox([ln["bbox"] for ln in b["lines"]])

    all_lines = [ln for b in blocks if b.get("type", 0) == 0 for ln in b["lines"]]
    own_lines = []  # lines made here for formulas that sit alone on their row
    for reg in sorted(regs, key=lambda r: (r.baseline, r.rect.x0)):
        span = _token_span(reg, body, *_token_band(reg, body, all_lines))
        target = None
        if not reg.display:
            best = None
            for b in blocks:
                if b.get("type", 0) != 0:
                    continue
                for ln in b["lines"]:
                    oy = ln["spans"][0]["origin"][1]
                    if abs(oy - reg.baseline) > 0.35 * body:
                        continue
                    lb = ln["bbox"]
                    gap = max(lb[0] - reg.rect.x1, reg.rect.x0 - lb[2], 0)
                    if gap < 1.0 * body and (best is None or gap < best[0]):
                        best = (gap, b, ln)
            if best:
                target = best
        if target:
            _, b, ln = target
            ln["spans"].append(span)
            ln["spans"].sort(key=lambda s: s["bbox"][0])
            ln["bbox"] = _union_bbox([s["bbox"] for s in ln["spans"]])
            b["bbox"] = _union_bbox([x["bbox"] for x in b["lines"]])
        else:
            row = next((x for x in own_lines if abs(x[0] - reg.baseline) <= 0.35 * body), None)
            if row:
                b, line = row[1], row[2]
                line["spans"].append(span)
                line["spans"].sort(key=lambda s: s["bbox"][0])
                line["bbox"] = _union_bbox([s["bbox"] for s in line["spans"]])
                b["bbox"] = line["bbox"]
            else:
                line = {"spans": [span], "wmode": 0, "dir": (1.0, 0.0), "bbox": span["bbox"]}
                b = {"number": 10000 + reg.id, "type": 0, "bbox": span["bbox"], "lines": [line]}
                blocks.append(b)
                own_lines.append((reg.baseline, b, line))
    blocks = _join_rows(blocks, body)
    _drop_inner_spaces(blocks)
    by_token = {r.token: r for r in regs}
    for b in blocks:
        for ln in b.get("lines", []) if b.get("type", 0) == 0 else []:
            for sp in ln["spans"]:
                if sp["font"] == TOKEN_FONT:
                    reg = by_token.get("".join(c["c"] for c in sp["chars"]))
                    if reg is not None:
                        _pad_spaces(ln["spans"], sp, reg, body)
    return blocks


def _drop_inner_spaces(blocks):
    """Spaces inside a formula (TeX puts them between its parts) overlap the placeholder, and
    pdf2docx then drops the placeholder with the whole formula."""
    for b in blocks:
        if b.get("type", 0) != 0:
            continue
        for ln in b["lines"]:
            toks = [s["bbox"] for s in ln["spans"] if s["font"] == TOKEN_FONT]
            if not toks:
                continue
            for sp in ln["spans"]:
                if sp["font"] == TOKEN_FONT:
                    continue
                keep = [c for c in sp["chars"] if not (c["c"].isspace() and any(
                    t[0] < (c["bbox"][0] + c["bbox"][2]) / 2 < t[2] for t in toks))]
                if len(keep) != len(sp["chars"]):
                    sp["chars"] = keep
                    if keep:
                        sp["bbox"] = _chars_bbox(keep)
            ln["spans"] = [sp for sp in ln["spans"] if sp["chars"]]


def _pad_spaces(spans, token, reg, body):
    """PDFs often place a formula after a gap instead of a space character; remember it so the
    .docx gets a space there (pdf2docx trims spaces at span edges)."""
    k = spans.index(token)
    if k > 0:
        last = spans[k - 1]["chars"][-1]
        reg.space_before = token["bbox"][0] - last["bbox"][2] >= 0.12 * body or last["c"].isspace()
    if k + 1 < len(spans):
        first = spans[k + 1]["chars"][0]
        reg.space_after = (first["bbox"][0] - token["bbox"][2] >= 0.12 * body or first["c"].isspace()) \
            and first["c"] not in ".,;:)!?"


def _join_rows(blocks, body):
    """Text around a formula often comes as separate lines on one row ("Maxwell:" … "and" …).
    Join lines of a row that holds a placeholder, so pdf2docx sees one line, not two columns."""
    lines = [(b, ln) for b in blocks if b.get("type", 0) == 0 for ln in b["lines"]]
    holders = [(b, ln) for b, ln in lines if any(s["font"] == TOKEN_FONT for s in ln["spans"])]
    for hb, hl in holders:
        if not hl["spans"]:
            continue
        oy = next(s["origin"][1] for s in hl["spans"] if s["font"] == TOKEN_FONT)
        changed = True
        while changed:
            changed = False
            for b, ln in lines:
                if ln is hl or not ln["spans"]:
                    continue
                if abs(ln["spans"][0]["origin"][1] - oy) > 0.35 * body:
                    continue
                gap = max(ln["bbox"][0] - hl["bbox"][2], hl["bbox"][0] - ln["bbox"][2])
                if gap > 1.5 * body:
                    continue
                hl["spans"] = sorted(hl["spans"] + ln["spans"], key=lambda s: s["bbox"][0])
                hl["bbox"] = _union_bbox([s["bbox"] for s in hl["spans"]])
                ln["spans"] = []
                changed = True
    for b in blocks:
        if b.get("type", 0) != 0:
            continue
        b["lines"] = [ln for ln in b["lines"] if ln["spans"]]
        if b["lines"]:
            b["lines"].sort(key=lambda ln: (ln["bbox"][1], ln["bbox"][0]))
            b["bbox"] = _union_bbox([ln["bbox"] for ln in b["lines"]])
    return [b for b in blocks if b.get("type", 0) != 0 or b["lines"]]


def _chars_bbox(chars):
    if not chars:
        return (0, 0, 0, 0)
    return _union_bbox([c["bbox"] for c in chars])


def _union_bbox(bbs):
    return (min(b[0] for b in bbs), min(b[1] for b in bbs), max(b[2] for b in bbs), max(b[3] for b in bbs))


_patched = False


def install_hooks():
    """Patch pdf2docx's page extraction once (no-op when no plan is active in this thread)."""
    global _patched
    if _patched:
        return
    from pdf2docx.page.RawPageFitz import RawPageFitz

    orig_text = RawPageFitz._preprocess_text
    orig_paths = RawPageFitz._init_paths

    def _preprocess_text(self, **settings):
        blocks = _merge_space_spans(orig_text(self, **settings))
        plan = getattr(_local, "plan", None)
        if plan is None:
            return blocks
        return _swap_text(blocks, plan.regions.get(self.page_engine.number, []))

    def _init_paths(self, **settings):
        plan = getattr(_local, "plan", None)
        if plan is None or not plan.regions.get(self.page_engine.number):
            return orig_paths(self, **settings)
        regs = plan.regions[self.page_engine.number]
        rects = [r.rect + (-1.5, -1.5, 1.5, 1.5) for r in regs]
        engine = self.page_engine
        real = engine.get_cdrawings

        def filtered(*a, **k):
            out = []
            for p in real(*a, **k):
                pr = pymupdf.Rect(p["rect"])
                if any(rc.contains(pr) for rc in rects):
                    continue
                # a bar reaching into a formula (√ overline over two regions) would be read as
                # underline/strike-through and cut the placeholder apart
                if pr.height <= 2 and any(rc.intersects(pr) for rc in rects):
                    continue
                out.append(p)
            return out

        engine.get_cdrawings = filtered
        try:
            return orig_paths(self, **settings)
        finally:
            try:
                del engine.get_cdrawings
            except AttributeError:
                pass

    RawPageFitz._preprocess_text = _preprocess_text
    RawPageFitz._init_paths = _init_paths
    _patch_next_id()
    _patched = True


def _patch_next_id():
    """python-docx finds a free drawing id by scanning the whole document for every picture,
    which is quadratic on long files (seconds for a few hundred pictures). Scan once per part,
    then count up."""
    from docx.parts.story import StoryPart

    orig = StoryPart.next_id

    def next_id(self):
        n = self.__dict__.get("_pdfoke_next_id")
        if n is None:
            n = orig.fget(self)
        self.__dict__["_pdfoke_next_id"] = n + 1
        return n

    StoryPart.next_id = property(next_id)


@contextmanager
def active(plan: Plan | None):
    install_hooks()
    _local.plan = plan
    try:
        yield
    finally:
        _local.plan = None


# ------------------------------------------------------------------- .docx post-processing


PH = "{urn:pdfoke}ph"
EMSP = "\u2003\u2003"


def finish_docx(path, plan: Plan) -> dict:
    """Replace the placeholders in the .docx with equations or pictures. A display formula gets
    its own centred paragraph; formulas set side by side on one row share it."""
    import docx
    from docx.oxml.ns import qn
    from lxml import etree

    regs = {r.id: r for r in plan.all}
    stats = {"equations": 0, "images": 0, "figures": 0, "missing": 0}
    if not regs:
        return stats
    d = docx.Document(str(path))
    body = d.element.body
    seen = set()
    paras = [p for p in body.iter(qn("w:p")) if "QXF" in "".join(t.text or "" for t in p.iter(qn("w:t")))]
    for p in paras:
        _heal_tokens(p, qn)
        # 1. split runs around placeholders, leave a marker element for each formula
        for r in list(p.iter(qn("w:r"))):
            txt = "".join(t.text or "" for t in r.iter(qn("w:t")))
            parts = TOKEN_RE.split(txt)
            if len(parts) == 1:
                continue
            anchor = r
            for k, part in enumerate(parts):
                if k % 2 == 0:
                    if part.strip():
                        nr = _clone_run(r, part)
                        anchor.addnext(nr)
                        anchor = nr
                    continue
                if int(part) not in regs:
                    continue
                m = etree.Element(PH)
                m.set("id", part)
                anchor.addnext(m)
                anchor = m
            r.getparent().remove(r)
        # 2. group children: text, inline formulas, display rows
        ppr = p.find(qn("w:pPr"))
        kids = [c for c in p if c is not ppr]
        segs, cur = [], []
        k = 0
        while k < len(kids):
            c = kids[k]
            if c.tag == PH and regs[int(c.get("id"))].display:
                if cur:
                    segs.append(("text", cur))
                    cur = []
                row = [c]
                k += 1
                while k < len(kids) and (kids[k].tag == PH and regs[int(kids[k].get("id"))].display or _blank(kids[k], qn)):
                    if kids[k].tag == PH:
                        row.append(kids[k])
                    k += 1
                segs.append(("disp", row))
                continue
            cur.append(c)
            k += 1
        if cur:
            segs.append(("text", cur))

        after = set()

        def fill(target, items, display_row=False):
            for c in items:
                if c.tag != PH:
                    if len(target) and id(target[-1]) in after and not _starts_space(c, qn):
                        target.append(_space_run(qn))
                    target.append(c)
                    continue
                reg = regs[int(c.get("id"))]
                seen.add(reg.id)
                if not display_row and reg.space_before and len(target) and not _ends_space(target[-1], qn):
                    target.append(_space_run(qn))
                if display_row and len(target.findall(f"{{{M_NS}}}oMath")) + len(target.findall(qn("w:r"))) and target is not None:
                    sp = etree.SubElement(target, qn("w:r"))
                    etree.SubElement(sp, qn("w:t")).text = EMSP
                    sp.find(qn("w:t")).set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                if reg.shape_xml is not None:
                    target.append(_shape_run(d, target, reg, qn))
                    stats["figures"] += 1
                elif reg.omml is not None:
                    target.append(etree.fromstring(f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{reg.omml}</m:oMath>'))
                    stats["equations"] += 1
                else:
                    target.append(_picture_run(d, target, reg, qn))
                    stats["images"] += 1
                if not display_row and reg.space_after:
                    after.add(id(target[-1]))

        if not any(s[0] == "disp" for s in segs):
            for c in kids:
                p.remove(c)
            fill(p, kids)
            _relax_spacing(p, qn)
            _free_row(p, qn)
            continue
        # split the paragraph: text before / centred formula row / text after
        anchor = p
        first = True
        for kind, items in segs:
            if kind == "text" and all(_blank(c, qn) for c in items):
                continue
            np_ = etree.Element(qn("w:p"))
            if ppr is not None:
                np_.append(_copy(ppr))
            if kind == "disp":
                _center(np_, qn)
            fill(np_, items, display_row=(kind == "disp"))
            _relax_spacing(np_, qn)
            if not first:
                _set_before(np_, qn, 0)  # the original gap is above the first part only
            if kind == "disp":
                _fit_figure(np_, [regs[int(c.get("id"))] for c in items if c.tag == PH], qn, first)
            if kind == "disp":
                maths = np_.findall(f"{{{M_NS}}}oMath")
                if len(maths) == 1 and len(np_.findall(qn("w:r"))) == 0:
                    para = etree.Element(f"{{{M_NS}}}oMathPara")
                    maths[0].addprevious(para)
                    para.append(maths[0])
            anchor.addnext(np_)
            anchor = np_
            first = False
        _free_row(p, qn)
        if not first:
            p.getparent().remove(p)
        else:
            for c in kids:
                if c.getparent() is p:
                    p.remove(c)
    stats["missing"] = len(regs) - len(seen)
    d.save(str(path))
    return stats


def _heal_tokens(p, qn):
    """pdf2docx sometimes splits a placeholder over two runs (QXF8|FXQ): join it back into the
    first run so it is found."""
    runs = [(r, r.find(qn("w:t"))) for r in p.iter(qn("w:r"))]
    runs = [(r, t) for r, t in runs if t is not None]
    texts = [t.text or "" for _, t in runs]
    joined = "".join(texts)
    starts, pos = [], 0
    for x in texts:
        starts.append(pos)
        pos += len(x)

    def at(i):  # run index holding character i
        k = 0
        while k + 1 < len(starts) and starts[k + 1] <= i:
            k += 1
        return k

    for m in reversed(list(TOKEN_RE.finditer(joined))):
        a, b = at(m.start()), at(m.end() - 1)
        if a == b:
            continue
        sa = m.start() - starts[a]
        eb = m.end() - starts[b]
        texts[a] = texts[a][:sa] + m.group(0)
        for k in range(a + 1, b):
            texts[k] = ""
        texts[b] = texts[b][eb:]
    for (_, t), x in zip(runs, texts):
        if (t.text or "") != x:
            t.text = x
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _space_run(qn):
    from lxml import etree
    r = etree.Element(qn("w:r"))
    t = etree.SubElement(r, qn("w:t"))
    t.text = " "
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return r


def _run_text(c, qn):
    return "".join(t.text or "" for t in c.iter(qn("w:t"))) if c.tag == qn("w:r") else None


def _ends_space(c, qn):
    t = _run_text(c, qn)
    return t is None or t == "" or t[-1].isspace() or c.tag == qn("w:pPr")


def _starts_space(c, qn):
    t = _run_text(c, qn)
    return t is None or t == "" or t[0].isspace() or t[0] in ".,;:)!?"


def _blank(c, qn) -> bool:
    """A run holding only spaces/tabs/breaks (pdf2docx's positioning)."""
    if c.tag != qn("w:r"):
        return False
    for x in c:
        if x.tag == qn("w:rPr"):
            continue
        if x.tag == qn("w:t") and not (x.text or "").strip():
            continue
        if x.tag in (qn("w:tab"), qn("w:br")):
            continue
        return False
    return True


def _copy(el):
    from copy import deepcopy
    return deepcopy(el)


def _center(p, qn):
    from lxml import etree
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = etree.Element(qn("w:pPr"))
        p.insert(0, ppr)
    for tag in ("w:ind", "w:tabs", "w:jc"):
        for x in ppr.findall(qn(tag)):
            ppr.remove(x)
    jc = etree.Element(qn("w:jc"))
    jc.set(qn("w:val"), "center")
    # Word rejects pPr children out of schema order: jc comes before these
    later = {qn(t) for t in ("w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
                             "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")}
    nxt = next((c for c in ppr if c.tag in later), None)
    if nxt is not None:
        nxt.addprevious(jc)
    else:
        ppr.append(jc)


def _next_shape_id(d) -> int:
    """Unique wp:docPr id. python-docx scans the whole document for each picture (slow on long
    files): scan once, then count."""
    n = getattr(d, "_pdfoke_shape_id", None)
    if n is None:
        ids = [int(x) for x in d.element.body.xpath("//wp:docPr/@id") if str(x).isdigit()]
        n = max(ids + [0])
    n += 1
    d._pdfoke_shape_id = n
    return n


def _picture_run(d, p, reg, qn):
    from docx.oxml import OxmlElement
    from docx.oxml.shape import CT_Inline
    from docx.shared import Pt
    from lxml import etree

    nr = OxmlElement("w:r")
    rid, image = d.part.get_or_add_image(io.BytesIO(reg.png))
    cx, cy = image.scaled_dimensions(Pt(reg.rect.width + 3), None)
    inline = CT_Inline.new_pic_inline(_next_shape_id(d), rid, image.filename, cx, cy)
    drawing = OxmlElement("w:drawing")
    drawing.append(inline)
    nr.append(drawing)
    drop = (reg.rect.y1 + 1.5) - reg.baseline
    if drop > 0.5:  # sit the picture on the text baseline like the original
        rpr = etree.Element(qn("w:rPr"))
        pos = etree.SubElement(rpr, qn("w:position"))
        pos.set(qn("w:val"), str(-int(round(drop * 2))))
        nr.insert(0, rpr)
    return nr


def _shape_run(d, p, reg, qn):
    """The figure as a Word drawing group; the picture stays as mc:Fallback."""
    import figures
    from lxml import etree

    pic = _picture_run(d, p, reg, qn)
    drawing = pic.find(qn("w:drawing"))
    fallback = etree.tostring(drawing, encoding="unicode") if drawing is not None else None
    return etree.fromstring(figures.run_xml(reg.shape_xml, reg.shape_cx, reg.shape_cy, _next_shape_id(d), fallback))




def _clone_run(r, text):
    from copy import deepcopy
    from docx.oxml.ns import qn

    nr = deepcopy(r)
    for c in list(nr):
        if c.tag != qn("w:rPr"):
            nr.remove(c)
    rpr = nr.find(qn("w:rPr"))
    if rpr is not None:
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is not None and TOKEN_FONT in "".join(fonts.attrib.values()):
            rpr.remove(fonts)
    if text:
        from lxml import etree
        t = etree.SubElement(nr, qn("w:t"))
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return nr


def _set_before(p, qn, twips):
    sp = p.find(qn("w:pPr") + "/" + qn("w:spacing"))
    if sp is not None and sp.get(qn("w:before")) is not None:
        sp.set(qn("w:before"), str(max(0, int(twips))))


def _fit_figure(p, rows, qn, first):
    """pdf2docx sees a figure as one tall line: its height went into the space above it."""
    figs = [r for r in rows if r.shape_xml is not None]
    sp = p.find(qn("w:pPr") + "/" + qn("w:spacing"))
    if not figs or sp is None:
        return
    h = max(r.rect.height for r in figs) * 20
    line = int(sp.get(qn("w:line")) or 240) if sp.get(qn("w:lineRule")) in ("exact", "atLeast") else 0
    if first:
        _set_before(p, qn, int(sp.get(qn("w:before")) or 0) - max(0, h - line))
    sp.set(qn("w:line"), "240")
    sp.set(qn("w:lineRule"), "auto")


def _free_row(p, qn):
    """A table row with a fixed height would clip a formula or figure taller than the text was."""
    tr = next((a for a in p.iterancestors(qn("w:tr"))), None)
    if tr is None:
        return
    for h in tr.iter(qn("w:trHeight")):
        if h.get(qn("w:hRule")) == "exact":
            h.set(qn("w:hRule"), "atLeast")


def _relax_spacing(p, qn):
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        return
    sp = ppr.find(qn("w:spacing"))
    if sp is not None and sp.get(qn("w:lineRule")) == "exact":
        sp.set(qn("w:lineRule"), "atLeast")
