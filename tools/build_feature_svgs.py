"""Makes the animated feature pictures for the README: docs/features/<name>.svg.

Each one is a small dark sheet in the style of docs/banner.svg and docs/speed.svg, animated with CSS
keyframes (which GitHub plays in an <img>), showing one option of the add-in at work. The pictures
carry no words, so both language sections of the README use the same files.

    python tools/build_feature_svgs.py
"""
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


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for name, make in [('column-color', column), ('lines', lines), ('cell-border', border), ('off-here', off),
                       ('whole-selection', selection), ('search-only', search), ('headings', headings)]:
        (OUT / f'{name}.svg').write_text(make(), encoding='utf-8', newline='\n')
    print(f'wrote 7 pictures to {OUT}')


if __name__ == '__main__':
    main()
