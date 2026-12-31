"""Makes the animated feature pictures for the README: docs/features/<name>.svg.

Each one is a small dark sheet in the style of docs/banner.svg and docs/speed.svg, animated with CSS
keyframes (which GitHub plays in an <img>), showing one option of the add-in at work. The pictures
carry no words (only key names), so both language sections of the README use the same files.

    python tools/build_feature_svgs.py
"""
import html
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / 'docs' / 'features'

W, H = 420, 246
SX, SY = 20, 20                 # where the sheet starts
HC, HR, CW, RH = 30, 22, 50, 34  # row-number column, column-letter row, cell size
COLS, ROWS = 7, 5
GRID_W, GRID_H = HC + COLS * CW, HR + ROWS * RH

BAND = 'rgba(47,210,122,.34)'
BLUE = 'rgba(59,130,246,.5)'
ACCENT = '#2fd27a'
DUR = 10  # seconds per loop

# Where the active cell goes, one stop every 2 s: (column, row), counted from 0.
STOPS = [(2, 1), (4, 3), (1, 3), (5, 0), (3, 2)]


def hold(name, values, prop='transform'):
    """Keyframes that hold each value for an equal share of the loop and jump between them."""
    n = len(values)
    parts = []
    for i, v in enumerate(values):
        a, b = 100 * i / n, 100 * (i + 1) / n - 0.01
        parts.append(f'{a:.2f}%,{b:.2f}%{{{prop}:{v}}}')
    return f'@keyframes {name}{{{" ".join(parts)}}}'


def moves(stops=STOPS):
    """Keyframes for everything that follows the active cell."""
    return '\n'.join([
        hold('r', [f'translate(0px,{r * RH}px)' for c, r in stops]),
        hold('c', [f'translate({c * CW}px,0px)' for c, r in stops]),
        hold('a', [f'translate({c * CW}px,{r * RH}px)' for c, r in stops]),
        f'.r{{animation:r {DUR}s infinite}} .c{{animation:c {DUR}s infinite}} .a{{animation:a {DUR}s infinite}}',
    ])


def sheet(content, extra_css='', below=None, top=''):
    if below is None:
        below = tab(HC, 'Q1')
    letters = ''.join(f'<text x="{HC + i * CW + CW / 2}" y="15">{chr(65 + i)}</text>' for i in range(COLS))
    numbers = ''.join(f'<text x="{HC / 2}" y="{HR + j * RH + RH / 2 + 4}">{j + 1}</text>' for j in range(ROWS))
    lines = ''.join(f'M{HC + i * CW} 0V{GRID_H}' for i in range(COLS + 1)) + ''.join(f'M0 {HR + j * RH}H{GRID_W}' for j in range(ROWS + 1))
    css = ('text{font:600 11px "Segoe UI",system-ui,-apple-system,Arial,sans-serif;fill:#8fa99b;text-anchor:middle}'
           '@media (prefers-reduced-motion:reduce){*{animation:none!important}}' + extra_css)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}" role="img">\n'
            f'<style>{css}</style>\n'
            '<defs><linearGradient id="bg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#0d1b16"/>'
            '<stop offset="1" stop-color="#123d2a"/></linearGradient>'
            f'<clipPath id="clip"><rect width="{GRID_W}" height="{GRID_H}" rx="8"/></clipPath></defs>\n'
            f'<rect width="{W}" height="{H}" rx="16" fill="url(#bg)"/>\n'
            f'<g transform="translate({SX} {SY})"><g clip-path="url(#clip)">'
            f'<rect width="{GRID_W}" height="{GRID_H}" fill="#0f1a15"/>'
            f'<rect width="{GRID_W}" height="{HR}" fill="#15241d"/><rect width="{HC}" height="{GRID_H}" fill="#15241d"/>'
            f'{content}'
            f'<path d="{lines}" stroke="#22362c" stroke-width="1" fill="none"/>{letters}{numbers}{top}'
            f'</g><rect width="{GRID_W}" height="{GRID_H}" rx="8" fill="none" stroke="#2a4436"/>{below}</g>\n</svg>\n')


def tab(x, label, cls=''):
    """A sheet tab under the grid; with cls set, its active look is animated by that class."""
    y = GRID_H + 6
    on = (f'<rect x="{x}" y="{y}" width="56" height="20" rx="4" fill="#22362c"/>'
          f'<rect x="{x + 6}" y="{y + 17}" width="44" height="3" rx="1.5" fill="{ACCENT}"/>')
    return (f'<g><rect x="{x}" y="{y}" width="56" height="20" rx="4" fill="#15241d"/>'
            f'{f"<g class=\"{cls}\">{on}</g>" if cls else on}'
            f'<text x="{x + 28}" y="{y + 14}">{label}</text></g>')


def row_band(fill=BAND, cls='r'):
    return f'<rect class="{cls}" x="{HC}" y="{HR}" width="{COLS * CW}" height="{RH}" fill="{fill}"/>'


def col_band(fill=BAND, cls='c'):
    return f'<rect class="{cls}" x="{HC}" y="{HR}" width="{CW}" height="{ROWS * RH}" fill="{fill}"/>'


def active(stroke='#fff', width=2.5, cls='a'):
    return f'<rect class="{cls}" x="{HC}" y="{HR}" width="{CW}" height="{RH}" fill="none" stroke="{stroke}" stroke-width="{width}"/>'


def column():
    return sheet(row_band() + col_band(BLUE), moves(), top=active())


def lines():
    l = (f'<path class="r" d="M{HC} {HR}H{GRID_W}M{HC} {HR + RH}H{GRID_W}" stroke="{ACCENT}" stroke-width="2.5"/>'
         f'<path class="c" d="M{HC} {HR}V{GRID_H}M{HC + CW} {HR}V{GRID_H}" stroke="{ACCENT}" stroke-width="2.5"/>')
    return sheet('', moves(), top=l + active())


def border():
    return sheet(row_band() + col_band(), moves(), top=active(ACCENT, 4.5))


def headings():
    h = (f'<rect class="c" x="{HC}" y="0" width="{CW}" height="{HR}" fill="{ACCENT}" fill-opacity=".75"/>'
         f'<rect class="r" x="0" y="{HR}" width="{HC}" height="{RH}" fill="{ACCENT}" fill-opacity=".75"/>')
    return sheet(row_band() + col_band() + h, moves(), top=active())


def selection():
    # One cell, then a drag out to three by three, held, then back.
    css = ('@keyframes g{0%,22%{transform:scale(1,1)} 34%,88%{transform:scale(3,3)} 94%,100%{transform:scale(1,1)}}'
           '@keyframes gx{0%,22%{transform:scale(1,1)} 34%,88%{transform:scale(3,1)} 94%,100%{transform:scale(1,1)}}'
           '@keyframes gy{0%,22%{transform:scale(1,1)} 34%,88%{transform:scale(1,3)} 94%,100%{transform:scale(1,1)}}'
           '.g,.gx,.gy{transform-box:fill-box;transform-origin:0 0;animation-duration:6s;animation-iteration-count:infinite;animation-timing-function:steps(1,end)}'
           '.g{animation-name:g}.gx{animation-name:gx}.gy{animation-name:gy}')
    # steps() would jump straight to the end; a few in-between frames read as dragging instead.
    css = css.replace('steps(1,end)', 'cubic-bezier(.4,0,.2,1)')
    x, y = HC + 2 * CW, HR + RH
    content = (f'<g transform="translate(0 {RH})"><rect class="gy" x="{HC}" y="{HR}" width="{COLS * CW}" height="{RH}" fill="{BAND}"/></g>'
               f'<g transform="translate({2 * CW} 0)"><rect class="gx" x="{HC}" y="{HR}" width="{CW}" height="{ROWS * RH}" fill="{BAND}"/></g>'
               '')
    sel = f'<rect class="g" x="{x}" y="{y}" width="{CW}" height="{RH}" fill="none" stroke="#fff" stroke-width="2.5" vector-effect="non-scaling-stroke"/>'
    return sheet(content, css, top=sel)


def search():
    # The highlight shows only while Find and Replace is open, jumping between the matches.
    found = [(1, 1), (4, 2), (2, 4)]
    n = len(found)
    span = (18, 82)  # the dialog is open in this part of the loop, in percent
    step = (span[1] - span[0]) / n
    def kf(name, vals):
        parts = [f'0%,{span[0] - 0.01:.2f}%{{transform:{vals[0]}}}']
        for i, v in enumerate(vals):
            parts.append(f'{span[0] + i * step:.2f}%,{span[0] + (i + 1) * step - 0.01:.2f}%{{transform:{v}}}')
        parts.append(f'{span[1]:.2f}%,100%{{transform:{vals[-1]}}}')
        return f'@keyframes {name}{{{" ".join(parts)}}}'
    css = (kf('r', [f'translate(0px,{r * RH}px)' for c, r in found]) +
           kf('c', [f'translate({c * CW}px,0px)' for c, r in found]) +
           kf('a', [f'translate({c * CW}px,{r * RH}px)' for c, r in found]) +
           f'@keyframes o{{0%,{span[0] - 0.01:.2f}%{{opacity:0}} {span[0]:.2f}%,{span[1] - 0.01:.2f}%{{opacity:1}} {span[1]:.2f}%,100%{{opacity:0}}}}'
           f'.r{{animation:r {DUR}s infinite,o {DUR}s infinite}} .c{{animation:c {DUR}s infinite,o {DUR}s infinite}}'
           f'.a{{animation:a {DUR}s infinite}} .o{{animation:o {DUR}s infinite}}')
    marks = ''.join(f'<text x="{HC + c * CW + CW / 2}" y="{HR + r * RH + RH / 2 + 4}" style="fill:#dfe7e2">42</text>' for c, r in found)
    dx, dy = 228, 112
    dialog = (f'<g class="o"><rect x="{dx}" y="{dy}" width="140" height="72" rx="6" fill="#1b2a22" stroke="#4d6a5b"/>'
              f'<rect x="{dx}" y="{dy}" width="140" height="18" rx="6" fill="#22362c"/><rect x="{dx}" y="{dy + 12}" width="140" height="6" fill="#22362c"/>'
              f'<rect x="{dx + 10}" y="{dy + 28}" width="120" height="20" rx="3" fill="#0f1a15" stroke="#4d6a5b"/>'
              f'<circle cx="{dx + 21}" cy="{dy + 38}" r="4" fill="none" stroke="#8fa99b" stroke-width="1.5"/><path d="M{dx + 24} {dy + 41}l3 3" stroke="#8fa99b" stroke-width="1.5"/>'
              f'<text x="{dx + 42}" y="{dy + 42}" style="fill:#dfe7e2">42</text>'
              f'<rect x="{dx + 70}" y="{dy + 54}" width="60" height="12" rx="3" fill="{ACCENT}" fill-opacity=".8"/></g>')
    return sheet(row_band() + col_band(), css, top=marks + f'<g class="o">{active()}</g>' + dialog)


def off():
    # Two sheet tabs: on Q1 the highlight follows the cell, on Q2 (turned off) nothing is drawn.
    stops = [(2, 1), (4, 3), (1, 2), (3, 0)]
    half = 50
    css = (hold('r', [f'translate(0px,{r * RH}px)' for c, r in stops]) +
           hold('c', [f'translate({c * CW}px,0px)' for c, r in stops]) +
           hold('a', [f'translate({c * CW}px,{r * RH}px)' for c, r in stops]) +
           f'@keyframes on{{0%,{half - 0.01}%{{opacity:1}} {half}%,100%{{opacity:0}}}}'
           f'@keyframes off{{0%,{half - 0.01}%{{opacity:0}} {half}%,100%{{opacity:1}}}}'
           f'.r{{animation:r {DUR}s infinite,on {DUR}s infinite}} .c{{animation:c {DUR}s infinite,on {DUR}s infinite}}'
           f'.a{{animation:a {DUR}s infinite}} .on{{animation:on {DUR}s infinite}} .off{{animation:off {DUR}s infinite}}')
    y = GRID_H + 6
    # The switch beside Q2, off: grey track, knob on the left.
    sw = (f'<g class="off"><rect x="{HC + 132}" y="{y + 2}" width="30" height="16" rx="8" fill="#3a4d43"/>'
          f'<circle cx="{HC + 140}" cy="{y + 10}" r="5.5" fill="#dfe7e2"/></g>')
    below = tab(HC, 'Q1', 'on') + tab(HC + 62, 'Q2', 'off') + sw
    return sheet(row_band() + col_band(), css, below, top=active())


# ---- The options added after v1.1 ----
# These pictures run as a series of phases (Phases below); each element shows only in its phases.
HUE_BLUE, HUE_TEAL, HUE_PURPLE, HUE_ORANGE = "#3b8ff0", "#00b7c3", "#8764b8", "#ff8c00"
RIBBON_COLORS = [ACCENT, "#0078d4", HUE_TEAL, HUE_PURPLE, "#e3008c", "#e81123", HUE_ORANGE, "#ffc000"]  # the Color menu
INK, MUTED = "#dfe7e2", "#8fa99b"


def cx(i): return HC + CW * i
def ry(j): return HR + RH * j


def rgba(hex_, a):
    h = hex_.lstrip("#")
    return "rgba(%d,%d,%d,%s)" % (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16), a)


class Phases:
    """A timeline of equal-or-given-length phases; show(...) gives a class visible only in those phases."""

    def __init__(self, durs):
        self.durs, self.T = durs, sum(durs)
        self.starts, t = [], 0.0
        for d in durs:
            self.starts.append(t / self.T * 100)
            t += d
        self.css, self.done = [], {}

    def pct(self, seconds): return seconds / self.T * 100

    def show(self, *idx):
        key = tuple(sorted(set(idx)))
        if key in self.done: return self.done[key]
        name = "v" + "_".join(map(str, key))
        segs = []
        n = len(self.durs)
        for i in range(n):
            a = self.starts[i]
            b = self.starts[i + 1] - 0.01 if i + 1 < n else 100
            segs.append("%.2f%%,%.2f%%{opacity:%d}" % (a, b, 1 if i in key else 0))
        self.css.append("@keyframes %s{%s}.%s{animation:%s %.1fs infinite}" % (name, " ".join(segs), name, name, self.T))
        self.done[key] = name
        return name

    def flash(self, phase, length=0.7, scale=2.6):
        """A class that shrinks and fades once, at the start of the given phase."""
        name = "f%d" % phase
        s = self.starts[phase]
        e = s + self.pct(length)
        self.css.append(
            "@keyframes {n}{{0%,{s0:.2f}%{{opacity:0;transform:scale({k})}} {s1:.2f}%{{opacity:1;transform:scale({k})}} "
            "{e:.2f}%,100%{{opacity:0;transform:scale(1)}}}}.{n}{{animation:{n} {T:.1f}s infinite}}"
            .format(n=name, s0=max(s - 0.01, 0), s1=s, e=e, k=scale, T=self.T))
        return name


def shown(cls, body): return '<g class="%s">%s</g>' % (cls, body)


def label(x, y, s, fill=None, anchor=None, size=None):
    st = []
    if fill: st.append("fill:" + fill)
    if anchor: st.append("text-anchor:" + anchor)
    if size: st.append("font-size:%spx" % size)
    style = ' style="%s"' % ";".join(st) if st else ""
    return '<text x="%s" y="%s"%s>%s</text>' % (x, y, style, html.escape(s))


def cell_text(i, j, s, fill=INK): return label(cx(i) + CW / 2, ry(j) + 21, s, fill)


def band_fill(i, j, color, a=".34", area=None, mode="both"):
    x0, y0, x1, y1 = area or (HC, HR, GRID_W, GRID_H)
    out = ""
    if mode in ("both", "row"):
        out += '<rect x="%s" y="%s" width="%s" height="%s" fill="%s"/>' % (x0, ry(j), x1 - x0, RH, rgba(color, a))
    if mode in ("both", "col"):
        out += '<rect x="%s" y="%s" width="%s" height="%s" fill="%s"/>' % (cx(i), y0, CW, y1 - y0, rgba(color, a))
    return out


def band_lines(i, j, color, w=2.5):
    return ('<path d="M{x0} {t}H{x1}M{x0} {b}H{x1}M{l} {y0}V{y1}M{r} {y0}V{y1}" stroke="{c}" stroke-width="{w}" fill="none"/>'
            .format(x0=HC, x1=GRID_W, y0=HR, y1=GRID_H, t=ry(j), b=ry(j) + RH, l=cx(i), r=cx(i) + CW, c=color, w=w))


def cell_box(i, j, w=2.5, color="#fff"):
    return '<rect x="%s" y="%s" width="%s" height="%s" fill="none" stroke="%s" stroke-width="%s"/>' % (cx(i), ry(j), CW, RH, color, w)


def heading_marks(i, j, color):
    return ('<rect x="%s" y="0" width="%s" height="%s" fill="%s"/><rect x="0" y="%s" width="%s" height="%s" fill="%s"/>'
            % (cx(i), CW, HR, rgba(color, ".55"), ry(j), HC, RH, rgba(color, ".55")))


def chip(name, x=None, accent=False):
    w = 14 + 7 * len(name)
    x = (GRID_W - w) if x is None else x
    bg = rgba(ACCENT, ".22") if accent else "#1b2a22"
    return ('<rect x="%s" y="198" width="%s" height="20" rx="4" fill="%s" stroke="#4d6a5b"/>' % (x, w, bg)
            + label(x + w / 2, 212, name, INK))


def sheet_tab(x, name, color, on):
    out = '<rect x="%s" y="198" width="56" height="20" rx="4" fill="%s"/>' % (x, "#22362c" if on else "#15241d")
    if on: out += '<rect x="%s" y="215" width="44" height="3" rx="1.5" fill="%s"/>' % (x + 6, color)
    return out + label(x + 28, 212, name, INK if on else None)


Q1_TAB = sheet_tab(30, "Q1", ACCENT, True)


def frame(ph, under='', over='', bottom=None, cells='', top=''):
    return sheet(under, ''.join(ph.css), bottom, top=cells + over + top)


DATA = {(1, 1): "120", (2, 1): "85", (3, 1): "42", (4, 1): "310", (1, 2): "64", (2, 2): "97", (3, 2): "18",
        (4, 2): "205", (1, 3): "33", (2, 3): "71", (3, 3): "150", (4, 3): "9"}


def data_cells(d=DATA): return "".join(cell_text(i, j, s) for (i, j), s in d.items())


# 1. The highlight stays when another window is in front
def keep_on_blur():
    ph = Phases([1.6, 1.6, 4.0, 1.4])
    pos = [(1, 1), (3, 2), (3, 2), (3, 2)]
    under = "".join(shown(ph.show(k), band_fill(i, j, ACCENT)) for k, (i, j) in enumerate(pos))
    over = "".join(shown(ph.show(k), cell_box(i, j)) for k, (i, j) in enumerate(pos))
    win = ('<rect x="250" y="58" width="146" height="112" rx="6" fill="#f3f5f4" stroke="#9aa8a1"/>'
           '<rect x="250" y="58" width="146" height="18" rx="6" fill="#dfe5e2"/><rect x="250" y="70" width="146" height="6" fill="#dfe5e2"/>'
           '<circle cx="384" cy="67" r="3" fill="#e81123"/><circle cx="374" cy="67" r="3" fill="#b8c2bd"/><circle cx="364" cy="67" r="3" fill="#b8c2bd"/>'
           + "".join('<rect x="260" y="%d" width="%d" height="5" rx="2" fill="#c7cfcb"/>' % (86 + 12 * k, w)
                     for k, w in enumerate([110, 90, 120, 70, 100, 60])))
    return frame(ph, under, over, top=shown(ph.show(2), win))


# 2. Thickness and High Visibility
def thickness():
    ph = Phases([2.2, 2.2, 2.2, 2.6])
    pos = [(1, 1), (4, 3), (2, 2), (3, 1)]
    under = shown(ph.show(3), band_fill(*pos[3], ACCENT, ".6") + heading_marks(*pos[3], ACCENT))
    over = "".join(shown(ph.show(k), band_lines(*pos[k], ACCENT, w) + cell_box(*pos[k])) for k, w in enumerate([2, 4, 6]))
    over += shown(ph.show(3), cell_box(*pos[3], 4))
    bottom = Q1_TAB
    x = 214
    for k, w in enumerate([2, 4, 6]):
        bottom += ('<rect x="%d" y="198" width="36" height="20" rx="4" fill="#1b2a22" stroke="#4d6a5b"/>' % (x + 42 * k)
                   + shown(ph.show(k), '<rect x="%d" y="198" width="36" height="20" rx="4" fill="%s" stroke="%s"/>' % (x + 42 * k, rgba(ACCENT, ".3"), ACCENT))
                   + '<rect x="%d" y="%s" width="20" height="%d" rx="%s" fill="%s"/>' % (x + 42 * k + 8, 208 - w / 2, w, w / 2, INK))
    ex = x + 126
    eye = ('<path d="M{a} 208q12-9 24 0q-12 9-24 0z" fill="none" stroke="{c}" stroke-width="1.6"/><circle cx="{m}" cy="208" r="3" fill="{c}"/>'
           .format(a=ex + 8, m=ex + 20, c=INK))
    bottom += ('<rect x="%d" y="198" width="40" height="20" rx="4" fill="#1b2a22" stroke="#4d6a5b"/>' % ex
               + shown(ph.show(3), '<rect x="%d" y="198" width="40" height="20" rx="4" fill="%s" stroke="%s"/>' % (ex, rgba(ACCENT, ".3"), ACCENT)) + eye)
    return frame(ph, under, over, bottom)


# 3. A color for each sheet
def sheet_color():
    ph = Phases([2.4, 2.4, 2.4])
    cols = [ACCENT, HUE_BLUE, HUE_ORANGE]
    pos = [(2, 2), (4, 1), (1, 3)]
    under = "".join(shown(ph.show(k), band_fill(*pos[k], cols[k])) for k in range(3))
    over = "".join(shown(ph.show(k), cell_box(*pos[k])) for k in range(3))
    bottom = ""
    for k, name in enumerate(["Q1", "Q2", "Q3"]):
        bottom += shown(ph.show(*[m for m in range(3) if m != k]), sheet_tab(30 + 62 * k, name, cols[k], False))
        bottom += shown(ph.show(k), sheet_tab(30 + 62 * k, name, cols[k], True))
    return frame(ph, under, over, bottom)


# 4. Dim everything else
def dim():
    ph = Phases([2.0, 2.0, 2.0, 2.0])
    pos = [(2, 2), (4, 1), (1, 3), (5, 2)]
    d = dict(DATA)
    d.update({(5, 1): "57", (5, 2): "88", (5, 3): "14", (6, 1): "26", (6, 2): "73", (6, 3): "41",
              (1, 4): "19", (2, 4): "60", (3, 4): "35", (4, 4): "92", (5, 4): "11", (6, 4): "47", (6, 0): "", (0, 2): "Kuzey"})
    d = {k: v for k, v in d.items() if v}
    shade = "rgba(0,0,0,.62)"
    over = ""
    for k, (i, j) in enumerate(pos):
        l, r, t, b = cx(i), cx(i) + CW, ry(j), ry(j) + RH
        rects = [(HC, HR, l - HC, t - HR), (r, HR, GRID_W - r, t - HR), (HC, b, l - HC, GRID_H - b), (r, b, GRID_W - r, GRID_H - b)]
        over += shown(ph.show(k), "".join('<rect x="%s" y="%s" width="%s" height="%s" fill="%s"/>' % (x, y, w, h, shade)
                                       for x, y, w, h in rects if w > 0 and h > 0) + cell_box(i, j))
    return frame(ph, "", over, cells=data_cells(d))


# 5. Flash after a jump
def flash():
    ph = Phases([1.6, 1.6, 2.6, 2.6])
    pos = [(1, 1), (2, 1), (2, 3), (5, 3)]
    under = "".join(shown(ph.show(k), band_fill(*pos[k], ACCENT)) for k in range(4))
    over = "".join(shown(ph.show(k), cell_box(*pos[k])) for k in range(4))
    for k in (2, 3):
        i, j = pos[k]
        over += '<g transform="translate(%s %s)"><rect class="%s" x="-25" y="-17" width="50" height="34" rx="3" fill="none" stroke="%s" stroke-width="3"/></g>' % (
            cx(i) + CW / 2, ry(j) + RH / 2, ph.flash(k), ACCENT)
    bottom = Q1_TAB + shown(ph.show(1), chip("\u2192")) + shown(ph.show(2), chip("Ctrl+\u2193", accent=True)) + shown(ph.show(3), chip("Ctrl+\u2192", accent=True))
    return frame(ph, under, over, bottom)


# 6. Hide while editing
def hide_editing():
    ph = Phases([1.8, 0.45, 0.45, 1.1, 2.2])
    under = shown(ph.show(0), band_fill(2, 2, ACCENT)) + shown(ph.show(4), band_fill(2, 3, ACCENT))
    over = shown(ph.show(0, 1, 2, 3), cell_box(2, 2)) + shown(ph.show(4), cell_box(2, 3))
    typed = ["", "1", "12", "125"]
    for k in (1, 2, 3):
        s = typed[k]
        over += shown(ph.show(k), label(cx(2) + 6, ry(2) + 21, s, INK, "start")
                  + '<rect x="%s" y="%s" width="1.5" height="14" fill="%s"/>' % (cx(2) + 7 + 6.5 * len(s), ry(2) + 10, INK))
    over += shown(ph.show(4), label(cx(2) + CW - 6, ry(2) + 21, "125", INK, "end"))
    bottom = Q1_TAB + "".join(shown(ph.show(k), chip(typed[k])) for k in (1, 2, 3)) + shown(ph.show(4), chip("Enter", accent=True))
    return frame(ph, under, over, bottom)


# 7. Fill and lines
def fill_lines():
    ph = Phases([2.0] * 5)
    pos = [(2, 1), (4, 3), (1, 3), (5, 0), (3, 2)]
    under = "".join(shown(ph.show(k), band_fill(*p, ACCENT, ".26")) for k, p in enumerate(pos))
    over = "".join(shown(ph.show(k), band_lines(*p, ACCENT) + cell_box(*p)) for k, p in enumerate(pos))
    return frame(ph, under, over)


# 8. Shortcut keys
def shortcuts():
    ph = Phases([1.5, 1.6, 1.6, 1.4, 1.6, 1.6, 1.4, 1.4])
    p = (2, 2)
    spec = [("both", ACCENT), ("row", ACCENT), ("col", ACCENT), ("both", ACCENT), ("both", HUE_BLUE), ("both", HUE_TEAL), (None, None), ("both", HUE_TEAL)]
    under = "".join(shown(ph.show(k), band_fill(*p, c, mode=m)) for k, (m, c) in enumerate(spec) if m)
    over = cell_box(*p)
    keys = [None, "Ctrl+Shift+M", "Ctrl+Shift+M", "Ctrl+Shift+M", "Ctrl+Shift+C", "Ctrl+Shift+C", "Ctrl+Shift+Q", "Ctrl+Shift+Q"]
    bottom = Q1_TAB + "".join(shown(ph.show(k), chip(s, accent=True)) for k, s in enumerate(keys) if s)
    return frame(ph, under, over, bottom)


# 9. Live preview in the color dialog
def live_preview():
    ph = Phases([1.4, 1.0, 1.2, 1.2, 1.2, 0.7, 1.8])
    p = (1, 2)
    colors = [ACCENT, ACCENT, RIBBON_COLORS[1], RIBBON_COLORS[3], RIBBON_COLORS[6], RIBBON_COLORS[6], ACCENT]
    sel = [None, 0, 1, 3, 6, 6, None]
    under = "".join(shown(ph.show(k), band_fill(*p, c)) for k, c in enumerate(colors))
    over = cell_box(*p)
    dx, dy, dw, dh = 196, 30, 172, 150
    dlg = ('<rect x="%d" y="%d" width="%d" height="%d" rx="6" fill="#1b2a22" stroke="#4d6a5b"/>' % (dx, dy, dw, dh)
           + '<rect x="%d" y="%d" width="%d" height="18" rx="6" fill="#22362c"/><rect x="%d" y="%d" width="%d" height="6" fill="#22362c"/>' % (dx, dy, dw, dx, dy + 12, dw))
    sw = []
    for n, c in enumerate(RIBBON_COLORS):
        sx, sy = dx + 14 + 38 * (n % 4), dy + 30 + 34 * (n // 4)
        sw.append((sx, sy))
        dlg += '<rect x="%d" y="%d" width="30" height="24" rx="4" fill="%s"/>' % (sx, sy, c)
    for k, s in enumerate(sel):
        if s is None: continue
        sx, sy = sw[s]
        dlg += shown(ph.show(k), '<rect x="%d" y="%d" width="36" height="30" rx="6" fill="none" stroke="#fff" stroke-width="2"/>' % (sx - 3, sy - 3))
    bx, by = dx + dw - 104, dy + dh - 34
    dlg += '<rect x="%d" y="%d" width="44" height="22" rx="4" fill="#22362c" stroke="#4d6a5b"/>' % (bx, by) + label(bx + 22, by + 15, "\u2713", INK)
    dlg += '<rect x="%d" y="%d" width="44" height="22" rx="4" fill="#22362c" stroke="#4d6a5b"/>' % (bx + 52, by)
    dlg += shown(ph.show(5), '<rect x="%d" y="%d" width="44" height="22" rx="4" fill="%s" stroke="#fff"/>' % (bx + 52, by, rgba("#e81123", ".55")))
    dlg += label(bx + 74, by + 15, "\u2715", INK)
    return frame(ph, under, over, top=shown(ph.show(1, 2, 3, 4, 5), dlg))


# 10. Only within the data
def data_only():
    ph = Phases([2.0, 2.0, 2.2, 2.6])
    area = (cx(1), ry(1), cx(5), ry(4))
    wide = (cx(1), ry(1), cx(6), ry(4))
    pos = [(2, 2), (4, 1), (6, 4), (3, 3)]
    under = (shown(ph.show(0), band_fill(*pos[0], ACCENT, area=area)) + shown(ph.show(1), band_fill(*pos[1], ACCENT, area=area))
             + shown(ph.show(2), band_fill(*pos[2], ACCENT)) + shown(ph.show(3), band_fill(*pos[3], ACCENT, area=wide)))
    over = "".join(shown(ph.show(k), cell_box(*p)) for k, p in enumerate(pos))
    extra = shown(ph.show(3), cell_text(5, 1, "48") + cell_text(5, 2, "77") + cell_text(5, 3, "26"))
    return frame(ph, under, over, cells=data_cells() + extra)


# 11. Header labels
def tag(x, y, s, color):
    w = 14 + 7 * len(s)
    return ('<rect x="%s" y="%s" width="%s" height="18" rx="9" fill="%s"/>' % (x, y, w, color)
            + label(x + w / 2, y + 13, s, "#0f1a15"))


def header_labels():
    ph = Phases([2.0, 2.4, 2.0, 2.0, 1.6])
    pos = [(3, 2), (3, 2), (4, 3), (2, 1), (2, 1)]
    names = [None, ("Q3", "#214"), ("Q4", "#215"), ("Q2", "#213"), None]
    under = "".join(shown(ph.show(k), band_fill(i, j, ACCENT)) for k, (i, j) in enumerate(pos))
    over = "".join(shown(ph.show(k), cell_box(i, j)) for k, (i, j) in enumerate(pos))
    for k, ((i, j), n) in enumerate(zip(pos, names)):
        if n:
            over += shown(ph.show(k), tag(cx(i) + 4, HR + 4, n[0], ACCENT) + tag(HC + 4, ry(j) + (RH - 18) / 2, n[1], ACCENT))
    return frame(ph, under, over)


# Back and Forward: jumps away, then Alt+Left and Alt+Right walk the history, each with the flash
def history():
    ph = Phases([1.6, 1.6, 1.6, 1.8, 1.8, 1.8])
    pos = [(1, 1), (1, 4), (6, 4), (1, 4), (1, 1), (1, 4)]
    keys = [None, "Ctrl+\u2193", "Ctrl+\u2192", "Alt+\u2190", "Alt+\u2190", "Alt+\u2192"]
    under = "".join(shown(ph.show(k), band_fill(i, j, ACCENT)) for k, (i, j) in enumerate(pos))
    over = "".join(shown(ph.show(k), cell_box(i, j)) for k, (i, j) in enumerate(pos))
    for k in range(1, len(pos)):
        i, j = pos[k]
        over += '<g transform="translate(%s %s)"><rect class="%s" x="-25" y="-17" width="50" height="34" rx="3" fill="none" stroke="%s" stroke-width="3"/></g>' % (
            cx(i) + CW / 2, ry(j) + RH / 2, ph.flash(k), ACCENT)
    bottom = Q1_TAB + "".join(shown(ph.show(k), chip(keys[k], accent=keys[k].startswith("Alt"))) for k in range(1, len(pos)))
    return frame(ph, under, over, bottom)


def pin_mark(i, j, color):
    """The pinned cell: lines along its row and column, a frame around it and a small pin on its corner."""
    x, y = cx(i) + CW - 5, ry(j) + 5
    return (band_lines(i, j, color, 2) + cell_box(i, j, 2.5, color)
            + '<path d="M%s %sl-7 7" stroke="%s" stroke-width="2" stroke-linecap="round"/><circle cx="%s" cy="%s" r="4.5" fill="%s"/>'
            % (x, y, color, x, y, color))


# Pin Cell: the pinned cell stays marked in orange while the highlight moves on; Go to Pinned Cell brings it back
def pin():
    ph = Phases([1.6, 1.6, 1.8, 1.8, 1.8, 2.0])
    pos = [(2, 1), (2, 1), (5, 3), (4, 0), (1, 4), (2, 1)]
    under = "".join(shown(ph.show(k), band_fill(i, j, ACCENT)) for k, (i, j) in enumerate(pos))
    over = shown(ph.show(1, 2, 3, 4, 5), pin_mark(2, 1, HUE_ORANGE))
    over += "".join(shown(ph.show(k), cell_box(i, j)) for k, (i, j) in enumerate(pos))
    over += '<g transform="translate(%s %s)"><rect class="%s" x="-25" y="-17" width="50" height="34" rx="3" fill="none" stroke="%s" stroke-width="3"/></g>' % (
        cx(2) + CW / 2, ry(1) + RH / 2, ph.flash(5), ACCENT)
    return frame(ph, under, over)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for name, make in [('column-color', column), ('lines', lines), ('cell-border', border), ('off-here', off),
                       ('whole-selection', selection), ('search-only', search), ('headings', headings),
                       ('keep-on-blur', keep_on_blur), ('thickness', thickness), ('sheet-color', sheet_color), ('dim', dim),
                       ('flash', flash), ('hide-editing', hide_editing), ('fill-lines', fill_lines), ('shortcuts', shortcuts),
                       ('live-preview', live_preview), ('data-only', data_only), ('header-labels', header_labels),
                       ('history', history), ('pin', pin)]:
        (OUT / f'{name}.svg').write_text(make(), encoding='utf-8', newline='\n')
    print(f'wrote 20 pictures to {OUT}')


if __name__ == '__main__':
    main()
