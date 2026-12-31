"""Website pages for every language in i18n/. Called by build_i18n.py."""
import datetime
import hashlib
import html
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DOCS = ROOT / 'docs'
SITE = 'https://fidanci.github.io/focuscell/'
DL = 'https://github.com/fidanci/focuscell/releases/latest'
GH = 'https://github.com/fidanci/focuscell'
INSTALL_CMD = 'irm https://fidanci.github.io/focuscell/install.ps1 | iex'
E = html.escape
VER = {}  # file -> short content hash, so browsers fetch new CSS/JS after every change

RTL = {'ar', 'he', 'fa', 'ur', 'ps', 'prs', 'ug', 'sd'}
SW = ['47,210,122', '59,130,246', '245,158,11', '236,72,153', '139,92,246']
HEX = ['#2fd27a', '#3b82f6', '#f59e0b', '#ec4899', '#8b5cf6']
IDS = ['karsilastirma', 'neden', 'kurulum', 'sss']
FEAT_ID = 'ozellikler'  # sits in the menu after 'neden'

# The features section: one card per option, titled with the option's own name on the ribbon (so it
# reads exactly as in Excel), with a small drawing of a sheet that shows what the option does.
# Drawing units: a 14-wide row-number column, a 12-high column-letter row, then 6 x 4 cells of 21.
FEATURES = ['column', 'lines', 'border', 'off', 'selection', 'search', 'headings',
            'hivis', 'thickness', 'sheetcolor', 'dim', 'filllines', 'flash', 'editing', 'dataonly', 'labels', 'shortcut',
            'history', 'pin']
# Cards whose ribbon option already has a tooltip use it as their text; the rest take the next entry of 'feat'.
TIPS = {'hivis': 'HighVisibilityTip', 'sheetcolor': 'SheetColorTip', 'flash': 'FlashTip', 'editing': 'EditingTip',
        'dataonly': 'DataOnlyTip', 'labels': 'LabelsTip', 'shortcut': 'ShortcutTip',
        'history': 'BackTip', 'pin': 'PinTip'}


def ribbon_title(kind, r):
    return {'column': r['ColumnColorLabel'], 'lines': f"{r['StyleLabel']}: {r['StyleLines']}",
            'border': r['CellBorderLabel'], 'off': r['SheetOffLabel'], 'selection': r['SelectionLabel'],
            'search': r['SearchOnlyLabel'], 'headings': r['HeadingsLabel'], 'hivis': r['HighVisibilityLabel'],
            'thickness': r['ThicknessLabel'], 'sheetcolor': r['SheetColorLabel'].rstrip('.…'),
            'dim': f"{r['StyleLabel']}: {r['StyleDim']}", 'filllines': f"{r['StyleLabel']}: {r['StyleFillLines']}",
            'flash': r['FlashLabel'], 'editing': r['EditingLabel'], 'dataonly': r['DataOnlyLabel'], 'labels': r['LabelsLabel'],
            'shortcut': r['ShortcutLabel'], 'history': f"{r['BackLabel']} / {r['ForwardLabel']}", 'pin': r['PinLabel']}[kind]


def descriptions(t):
    texts = iter(t['feat'])
    return [t['_ribbon'][TIPS[k]] if k in TIPS else next(texts) for k in FEATURES]


def drawing(kind):
    cw, x0, y0 = 21, 14, 12
    cx, cy, w, h = x0 + 2 * cw, y0 + cw, cw, cw  # the active cell, C2
    if kind == 'selection':
        w = h = 2 * cw
    s = ['<rect class="bg" width="140" height="96"/>', f'<rect class="hd" width="140" height="{y0}"/>', f'<rect class="hd" width="{x0}" height="96"/>']
    if kind == 'headings':
        s += [f'<rect class="hh" x="{cx}" width="{w}" height="{y0}"/>', f'<rect class="hh" y="{cy}" width="{x0}" height="{h}"/>']
    if kind == 'hivis':
        s += [f'<rect class="hh" x="{cx}" width="{w}" height="{y0}"/>', f'<rect class="hh" y="{cy}" width="{x0}" height="{h}"/>']
    if kind in ('column', 'border', 'selection', 'search', 'headings', 'hivis', 'filllines', 'flash', 'shortcut', 'sheetcolor', 'labels',
                'history', 'pin'):
        row = 'b2' if kind == 'sheetcolor' else 'bs' if kind == 'hivis' else 'b'
        col = 'b2' if kind in ('column', 'sheetcolor') else 'bs' if kind == 'hivis' else 'b'
        s += [f'<rect class="{row}" x="{x0}" y="{cy}" width="{140 - x0}" height="{h}"/>',
              f'<rect class="{col}" x="{cx}" y="{y0}" width="{w}" height="{96 - y0}"/>']
    if kind == 'dataonly':  # the bands stop at the edges of the data, B1:E3
        s += [f'<rect class="b" x="{x0 + cw}" y="{cy}" width="{4 * cw}" height="{h}"/>',
              f'<rect class="b" x="{cx}" y="{y0}" width="{w}" height="{3 * cw}"/>']
    s += [f'<path class="gl" d="{"".join(f"M{x0 + i * cw} 0V96" for i in range(6))}{"".join(f"M0 {y0 + j * cw}H140" for j in range(4))}"/>']
    s += [f'<text class="t" x="{x0 + i * cw + cw / 2}" y="9">{"ABCDEF"[i]}</text>' for i in range(6)]
    s += [f'<text class="t" x="7" y="{y0 + j * cw + 13.5}">{j + 1}</text>' for j in range(4)]
    if kind in ('lines', 'filllines', 'thickness'):
        s += [f'<path class="{"lnk" if kind == "thickness" else "ln"}" d="M{x0} {cy}H140M{x0} {cy + h}H140M{cx} {y0}V96M{cx + w} {y0}V96"/>']
    if kind == 'dim':  # everything but the row and the column goes dark
        s += [f'<text class="v" x="{x0 + i * cw + cw / 2}" y="{y0 + j * cw + 13.5}">{(i * 37 + j * 53) % 290 + 10}</text>'
              for j in range(4) for i in range(6)]
        s += [f'<rect class="dm" x="{x}" y="{y}" width="{ww}" height="{hh}"/>' for x, y, ww, hh in
              ((x0, y0, cx - x0, cy - y0), (cx + w, y0, 140 - cx - w, cy - y0), (x0, cy + h, cx - x0, 96 - cy - h), (cx + w, cy + h, 140 - cx - w, 96 - cy - h))]
    if kind == 'dataonly':
        s += [f'<text class="v" x="{x0 + i * cw + cw / 2}" y="{y0 + j * cw + 13.5}">{n}</text>'
              for j, row in enumerate(((120, 85, 42, 310), (64, 97, 18, 205), (33, 71, 150, 9))) for i, n in enumerate(row, 1)]
    if kind == 'editing':  # typing in the cell: no bands, the text and the caret
        s += [f'<text class="v" x="{cx + 3}" y="{cy + 13.5}" style="text-anchor:start">125</text>', f'<rect class="cr" x="{cx + 15}" y="{cy + 6}" width=".8" height="9"/>']
    s += [f'<rect class="{"bd" if kind in ("border", "hivis") else "sel"}" x="{cx}" y="{cy}" width="{w}" height="{h}"/>']
    if kind == 'flash':  # the ring that shrinks onto the cell after a jump
        s += [f'<rect class="rg" x="{cx - 5}" y="{cy - 5}" width="{w + 10}" height="{h + 10}" rx="2"/>',
              f'<rect class="rg2" x="{cx - 11}" y="{cy - 11}" width="{w + 22}" height="{h + 22}" rx="3"/>']
    if kind == 'sheetcolor':  # sheet tabs, the active one underlined in its own color
        s += ['<rect class="dlt" x="88" y="80" width="22" height="11" rx="2"/><rect class="dl" x="112" y="80" width="22" height="11" rx="2"/>',
              '<rect class="tu" x="91" y="89" width="16" height="1.6"/><text class="t" x="99" y="87.5">Q1</text><text class="t" x="123" y="87.5">Q2</text>']
    if kind == 'shortcut':  # the key chip
        s += ['<rect class="dl" x="84" y="77" width="52" height="14" rx="3"/><text class="kb" x="110" y="86.5">Ctrl+Shift+Q</text>']
    if kind == 'labels':  # the header and the row name, in small pills on the bands
        s += [f'<rect class="pl" x="{cx + 2}" y="{y0 + 2}" width="17" height="8" rx="4"/><text class="pt" x="{cx + 10.5}" y="{y0 + 8}">Q3</text>',
              f'<rect class="pl" x="{x0 + 2}" y="{cy + 6.5}" width="22" height="8" rx="4"/><text class="pt" x="{x0 + 13}" y="{cy + 12.5}">#214</text>']
    if kind == 'history':  # the cell it jumped from, and the way back to it
        s += [f'<rect class="gh" x="{x0 + 4 * cw}" y="{y0 + 3 * cw}" width="{cw}" height="{cw}"/>',
              f'<path class="ar" d="M{x0 + 4 * cw + 4} {y0 + 3 * cw + 4}Q{x0 + 4 * cw - 8} {cy + h + 2} {cx + w + 2} {cy + h - 4}"/>',
              f'<path class="ar" d="M{cx + w + 8} {cy + h - 8}L{cx + w + 2} {cy + h - 4}L{cx + w + 7} {cy + h + 1}"/>']
    if kind == 'pin':  # the pinned cell, E3, marked in orange while the active cell is elsewhere
        px, py = x0 + 4 * cw, y0 + 2 * cw
        s += [f'<path class="pn" d="M{x0} {py}H140M{x0} {py + cw}H140M{px} {y0}V96M{px + cw} {y0}V96"/>',
              f'<rect class="pnb" x="{px}" y="{py}" width="{cw}" height="{cw}"/>',
              f'<circle class="pnh" cx="{px + cw - 3}" cy="{py + 3}" r="2.6"/>']
    if kind == 'off':  # the highlight switch, turned off
        s += ['<rect class="sw0" x="98" y="64" width="34" height="20" rx="10"/><circle class="sw1" cx="108" cy="74" r="7"/>']
    if kind == 'search':  # the Find and Replace dialog
        s += ['<rect class="dl" x="84" y="56" width="50" height="34" rx="3"/><rect class="dlt" x="84" y="56" width="50" height="8" rx="3"/>',
              '<rect class="dli" x="89" y="70" width="40" height="8" rx="1.5"/><circle class="mg" cx="94" cy="74" r="2"/><path class="mg" d="M95.5 75.5l2 2"/>']
    return f'<svg viewBox="0 0 140 96" aria-hidden="true" focusable="false">{"".join(s)}</svg>'
# month, region, product, units, price, sales, target, actual %
ROWS = [(0, 'north', 'notebook', 1240, 18.5, 22940, 21000, 109), (0, 'west', 'pen', 3120, 6.25, 19500, 20000, 98),
        (1, 'south', 'folder', 860, 24, 20640, 19500, 106), (1, 'central', 'notebook', 1410, 18.5, 26085, 24000, 109),
        (2, 'east', 'planner', 540, 42, 22680, 23500, 97), (2, 'north', 'pen', 4050, 6.25, 25313, 22000, 115),
        (3, 'west', 'folder', 990, 24, 23760, 24000, 99), (3, 'northeast', 'notebook', 720, 18.5, 13320, 14000, 95),
        (4, 'south', 'planner', 610, 42, 25620, 23000, 111), (4, 'southwest', 'pen', 2380, 6.25, 14875, 15500, 96),
        (5, 'north', 'folder', 1130, 24, 27120, 25000, 108), (5, 'central', 'planner', 480, 42, 20160, 21000, 96)]
FONTS = 'https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:opsz,wght@12..96,600;12..96,800&family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500&display=swap'


def bcp47(code):
    parts = code.split('-')
    out = [parts[0]]
    for p in parts[1:]:
        out.append(p.title() if len(p) == 4 else p.upper() if len(p) == 2 else p)
    return '-'.join(out)


def og_locale(code):
    parts = code.split('-')
    region = next((p for p in reversed(parts[1:]) if len(p) == 2), '')
    return parts[0] + ('_' + region.upper() if region else '')


def slugs(codes):
    count = {}
    for c in codes:
        count[c.split('-')[0]] = count.get(c.split('-')[0], 0) + 1
    out = {}
    for c in codes:
        lang = c.split('-')[0]
        out[c] = '' if c == 'en-us' else 'tr' if c == 'tr-tr' else lang if count[lang] == 1 else c
    return out


def num(v, decimals, n):
    s = f'{v:,.{decimals}f}'
    return s.replace(',', '\0').replace('.', n['dec']).replace('\0', n['grp'])


def link(from_slug, to_slug):
    up = '../' if from_slug else ''
    return up + (to_slug + '/' if to_slug else '') or './'


def head(code, t, slug, langs, slug_of, master):
    url = SITE + (slug + '/' if slug else '')
    alts = '\n'.join(f'<link rel="alternate" hreflang="{bcp47(l["code"])}" href="{SITE}{slug_of[l["code"]] + "/" if slug_of[l["code"]] else ""}">' for l in langs)
    faq = [{'@type': 'Question', 'name': q, 'acceptedAnswer': {'@type': 'Answer', 'text': a}} for q, a in t['faq']]
    ld = {'@context': 'https://schema.org', '@graph': [
        {'@type': 'SoftwareApplication', 'name': 'FocusCell', 'description': t['ld_desc'],
         'applicationCategory': 'BusinessApplication', 'applicationSubCategory': 'Microsoft Excel add-in',
         'operatingSystem': 'Windows', 'softwareRequirements': 'Microsoft Excel 2007 or later for Windows (32-bit or 64-bit)',
         'url': url, 'downloadUrl': DL, 'image': SITE + 'social-preview.png', 'license': 'https://opensource.org/licenses/MIT',
         'isAccessibleForFree': True, 'inLanguage': [bcp47(l['code']) for l in langs],
         'offers': {'@type': 'Offer', 'price': '0', 'priceCurrency': 'USD'}, 'sameAs': [GH]},
        {'@type': 'FAQPage', 'inLanguage': bcp47(code), 'mainEntity': faq}]}
    prefix = '../' if slug else ''
    return f'''<!DOCTYPE html>
<html lang="{bcp47(code)}" dir="{'rtl' if code.split('-')[0] in RTL else 'ltr'}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{E(t['title'])}</title>
<meta name="description" content="{E(t['description'])}">
<link rel="canonical" href="{url}">
{alts}
<link rel="alternate" hreflang="x-default" href="{SITE}">
<meta property="og:type" content="website">
<meta property="og:title" content="{E(t['og_title'])}">
<meta property="og:description" content="{E(t['og_desc'])}">
<meta property="og:url" content="{url}">
<meta property="og:locale" content="{og_locale(code)}">
<meta property="og:image" content="{SITE}social-preview.png">
<meta name="twitter:card" content="summary_large_image">
<meta name="theme-color" content="#0f1512">
<script>try{{document.documentElement.dataset.theme=localStorage.getItem("fc-theme")||"dark"}}catch(e){{document.documentElement.dataset.theme="dark"}}</script>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="{FONTS}">
<link rel="stylesheet" href="{prefix}site.css?v={VER['site.css']}">
<script type="application/ld+json">
{json.dumps(ld, ensure_ascii=False, indent=1)}
</script>
</head>
'''


def picker(code, t, slug, langs, slug_of):
    other = code not in ('tr-tr', 'en-us')
    label = slug.upper() if other else t['other']
    rows = []
    for i, l in enumerate(langs):
        c = l['code']
        cur = ' aria-selected="true"' if c == code else ' aria-selected="false"'
        terms = ' '.join([l['native'], l['english'], c])
        rows.append(f'<a class="lp-row{" cur" if c == code else ""}" role="option"{cur} id="lp-{c}" href="{link(slug, slug_of[c])}" hreflang="{bcp47(c)}" data-c="{c}" data-s="{E(terms)}">'
                    f'<span>{i + 2}</span><span class="nat" lang="{bcp47(c)}" dir="auto">{E(l["native"])}</span><span class="loc">{E(l["english"])}</span><span class="code">{c}</span></a>')
    a, b, cc = t['lp_cols']
    return (f'<nav class="lang" aria-label="{E(t["lang"])}">'
            f'<a href="{link(slug, "tr")}" hreflang="tr" lang="tr" title="Türkçe"{" aria-current=page" if code == "tr-tr" else ""}>TR</a>'
            f'<a href="{link(slug, "")}" hreflang="en" lang="en" title="English"{" aria-current=page" if code == "en-us" else ""}>EN</a>'
            f'<button type="button" class="lp-btn" id="lp-btn" aria-haspopup="dialog" aria-expanded="false" aria-controls="lp"{" aria-current=page" if other else ""}>{E(label)}'
            '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg></button></nav>\n'
            f'  <div class="lp" id="lp" role="dialog" aria-label="{E(t["lp_title"])}" hidden data-count="{E(t["lp_count"])}" data-none="{E(t["lp_none"])}" data-total="{len(langs)}">\n'
            f'    <div class="lp-bar"><span class="lp-ref" id="lp-ref">A2</span><i>fx</i><input class="lp-in" id="lp-in" type="search" autocomplete="off" spellcheck="false" role="combobox" aria-expanded="true" aria-controls="lp-list" aria-autocomplete="list" placeholder="{E(t["lp_search"])}" aria-label="{E(t["lp_search"])}"><button type="button" class="lp-x" id="lp-x" aria-label="{E(t["lp_close"])}" title="{E(t["lp_close"])}">×</button></div>\n'
            '    <div class="lp-head" aria-hidden="true"><span></span><span>A</span><span>B</span><span>C</span></div>\n'
            f'    <div class="lp-row lp-title" aria-hidden="true"><span>1</span><span>{E(a)}</span><span>{E(b)}</span><span>{E(cc)}</span></div>\n'
            f'    <div class="lp-body" id="lp-list" role="listbox" aria-label="{E(t["lp_title"])}">{"".join(rows)}</div>\n'
            '    <p class="lp-empty" id="lp-empty" hidden></p>\n'
            f'    <div class="lp-foot"><span id="lp-count"></span><span>{E(t["lp_keys"])}</span></div>\n'
            '  </div>')


def body(code, t, slug, langs, slug_of):
    prefix = '../' if slug else ''
    n = t['num']
    items = list(zip(IDS, t['nav']))
    items.insert(IDS.index('neden') + 1, (FEAT_ID, t['feat_nav']))
    nav = ''.join(f'<a href="#{i}">{E(x)}</a>' for i, x in items)
    feats = ''.join(f'<div class="fcard">{drawing(k)}<h3>{E(ribbon_title(k, t["_ribbon"]))}</h3><p>{E(d)}</p></div>' for k, d in zip(FEATURES, descriptions(t)))
    sw = ''.join(f'<button type="button" class="sw" data-v="{v}" aria-label="{E(x)}" aria-pressed="{str(i == 0).lower()}" style="background:{h}"></button>' for i, (v, x, h) in enumerate(zip(SW, t['colors'], HEX)))
    ops = ''.join(f'<button type="button" class="seg" data-g="op" data-v="{i}" aria-pressed="{str(i == 1).lower()}">{E(o)}</button>' for i, o in enumerate(t['ops']))
    modes = ''.join(f'<button type="button" class="seg" data-g="mode" data-v="{v}" aria-pressed="{str(i == 0).lower()}">{E(m)}</button>' for i, (v, m) in enumerate(zip(['both', 'row', 'col'], t['modes'])))
    cols = '<span></span>' + ''.join(f'<span>{x}</span>' for x in 'ABCDEFGH')
    cell = lambda v, i: f'<div class="c{" r" if i > 2 else ""}">{E(v)}</div>'
    titles = '<div class="row titles"><span class="n">1</span>' + ''.join(cell(h, i) for i, h in enumerate(t['H'])) + '</div>'
    data = [[t['months'][m], t['regions'][r], t['products'][p], num(u, 0, n), num(pr, 2, n), num(s, 0, n), num(tg, 0, n), str(a)] for m, r, p, u, pr, s, tg, a in ROWS]
    rows = ''.join(f'<div class="row data"><span class="n">{ri + 2}</span>' + ''.join(cell(v, i) for i, v in enumerate(r)) + '</div>' for ri, r in enumerate(data))
    why = ''.join(f'<div><div class="num">{E(b)}</div><h3>{E(h)}</h3><p>{E(p)}</p></div>' for b, h, p in t['why'])
    steps = ''.join(f'<li><span class="dot">{i + 1}</span><b>{E(h)}</b><p>{E(p)}</p></li>' for i, (h, p) in enumerate(t['steps'][:4]))
    h5, p5 = t['steps'][4]
    steps += f'<li><span class="dot last" aria-hidden="true"><svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M3 12h18M12 3v18" opacity=".45"/><rect x="8" y="8" width="8" height="8" rx="1.5"/></svg></span><b class="last-t">{E(h5)}</b><p>{E(p5)}</p></li>'
    faq = ''.join(f'<div class="fq-row" role="button" tabindex="0" aria-expanded="false"><span class="fq-n">{i + 2}</span><h3 class="fq-q">{E(q)}</h3><p class="fq-a">{E(a)}</p></div>' for i, (q, a) in enumerate(t['faq']))
    mini = '<div class="mini" aria-hidden="true"><div class="h"></div><div class="v"></div><div class="p"></div></div>'
    return f'''<body data-lang="{code}" data-root="{prefix or './'}">
<header class="wrap hdr">
  <a class="brand" href="./" aria-label="{E(t['home'])}"><svg width="32" height="32" viewBox="0 0 30 30" aria-hidden="true"><rect x="1" y="1" width="28" height="28" rx="7" fill="var(--logo)"/><rect x="4" y="12" width="22" height="6" fill="#2fd27a" opacity=".6"/><rect x="12" y="4" width="6" height="22" fill="#2fd27a" opacity=".6"/><rect x="11.5" y="11.5" width="7" height="7" fill="none" stroke="var(--logoInk)" stroke-width="1.6"/></svg>FocusCell</a>
  <nav class="nav" aria-label="{E(t['sections'])}">{nav}<a href="{GH}">GitHub</a></nav>
  {picker(code, t, slug, langs, slug_of)}
  <button type="button" class="iconbtn" id="theme" aria-label="{E(t['theme'])}" data-light="{E(t['theme'])}" data-dark="{E(t['theme_dark'])}"><svg class="sun" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="12" cy="12" r="4.5"/><path d="M12 2v2.5M12 19.5V22M2 12h2.5M19.5 12H22M4.9 4.9l1.8 1.8M17.3 17.3l1.8 1.8M4.9 19.1l1.8-1.8M17.3 6.7l1.8-1.8"/></svg><svg class="moon" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 14.5A8 8 0 0 1 9.5 4a8 8 0 1 0 10.5 10.5z"/></svg></button>
  <a class="btn hdr-dl" href="{DL}">{E(t['dl'])}</a>
</header>
<main>
<section class="wrap hero">
  <div class="hero-text">
    <p class="chip">{E(t['chip'])}</p>
    <h1>{E(t['h1'])}</h1>
    <p class="lead">{E(t['lead'])}</p>
    <div class="cta-row"><a class="btn big" href="{DL}">{E(t['cta'])}</a><span class="meta">{E(t['meta1'])}<br>{E(t['meta2'])}</span></div>
  </div>
  <div class="demo" dir="ltr">
    <div class="tools">
      <button type="button" class="toggle" id="toggle" aria-pressed="true" data-on="{E(t['hl'])}" data-off="{E(t['hl_off'])}"><span class="track"><i></i></span><span id="toggle-label" dir="auto">{E(t['hl'])}</span></button>
      <div class="swatches" role="group" aria-label="{E(t['color'])}">{sw}</div>
      <div class="segs" role="group" aria-label="{E(t['opacity'])}" dir="auto">{ops}</div>
      <div class="segs" role="group" aria-label="{E(t['show'])}" dir="auto">{modes}</div>
    </div>
    <div class="fx"><span class="ref" id="ref">B4</span><span style="color:var(--faint)">=</span><span class="val" id="val" dir="auto"></span></div>
    <div class="sheet-scroll" id="sheet-scroll">
      <div class="sheet" id="sheet" role="grid" aria-label="{E(t['sheet'])}" tabindex="0">
        <div class="row cols">{cols}</div>
        <div class="grid" id="grid">
          <div class="band row" aria-hidden="true"></div><div class="band col" aria-hidden="true"></div><div class="band sel" aria-hidden="true"></div>
          {titles}{rows}
        </div>
      </div>
    </div>
    <p class="note" dir="auto">{E(t['note'])}</p>
  </div>
</section>

<section id="karsilastirma" class="race">
  <div class="wrap sec">
    <p class="eyebrow">{E(t['eyebrow'])}</p>
    <h2>{E(t['race_h'])}</h2>
    <p class="sub">{E(t['race_p'])}</p>
    <div class="race-grid">
      <div class="rcard fast"><div class="rhead"><span>FocusCell</span><span class="ms" dir="ltr">12 ms</span></div>{mini}</div>
      <div class="rcard slow"><div class="rhead"><span class="name">{E(t['excel'])}</span><span class="ms" dir="ltr">35 ms</span></div>{mini}</div>
    </div>
    <p class="fine">{E(t['race_fine'])}</p>
  </div>
</section>

<section id="neden" class="wrap why">{why}</section>

<section id="{FEAT_ID}" class="wrap feats">
  <p class="eyebrow">{E(t['feat_eyebrow'])}</p>
  <h2>{E(t['feat_h'])}</h2>
  <p class="sub">{E(t['feat_p'])}</p>
  <div class="fgrid">{feats}</div>
</section>

<section id="kurulum" class="wrap install">
  <h2>{E(t['inst_h'])}</h2>
  <div class="quick">
    <h3>{E(t['quick_h'])}</h3>
    <p>{E(t['quick_p'])}</p>
    <div class="cmd" dir="ltr"><code id="cmd">{INSTALL_CMD}</code><button type="button" class="btn copy" id="copy" data-done="{E(t['copied'])}">{E(t['copy'])}</button></div>
  </div>
  <h3 class="manual-h">{E(t['manual_h'])}</h3>
  <div style="position:relative"><div class="steps-line" aria-hidden="true"></div><ol class="steps">{steps}</ol></div>
</section>

<section class="wrap">
  <div class="cta-box"><h2>{E(t['cta_h'])}</h2><a class="btn big" href="{DL}">{E(t['cta_b'])}</a></div>
</section>

<section id="sss" class="wrap faq">
  <h2>{E(t['faq_h'])}</h2>
  <div class="fq">
    <div class="fq-bar"><span class="ref" id="fq-ref">B2</span><i>fx</i><span class="val" id="fq-val"></span></div>
    <div class="fq-head" aria-hidden="true"><span></span><span>A · {E(t['faq_a'])}</span><span class="b">B · {E(t['faq_b'])}</span></div>
    {faq}
  </div>
  <p class="hint">{E(t['faq_hint'])}</p>
</section>
</main>
<footer class="wrap"><span>FocusCell · {E(t['foot'][0])}</span><a href="{GH}">{E(t['foot'][1])}</a><a href="{GH}/releases">{E(t['foot'][2])}</a><a href="{GH}/issues/new/choose">{E(t['foot'][3])}</a></footer>
<script src="{prefix}langs.js?v={VER['langs.js']}" defer></script>
<script src="{prefix}site.js?v={VER['site.js']}" defer></script>
<script data-goatcounter="https://focuscell.goatcounter.com/count" async src="//gc.zgo.at/count.js"></script>
</body>
</html>
'''


def merged(master, data):
    """A translation with any missing or empty value filled in from English."""
    def fill(m, d):
        if isinstance(m, dict):
            return {k: fill(v, (d or {}).get(k)) for k, v in m.items()}
        if isinstance(m, list):
            d = d if isinstance(d, list) and len(d) == len(m) else [None] * len(m)
            return [fill(a, b) for a, b in zip(m, d)]
        return d if isinstance(d, str) and d.strip() else m
    return fill(master, data)


def build(master, tables, langs):
    m = master['site']
    slug_of = slugs([l['code'] for l in langs])  # from the whole catalog, so folders never move
    langs = [l for l in langs if l['code'] in tables]
    # The suggestion banner speaks the visitor's language: each language's own sentence and button.
    entries = []
    for l in langs:
        t = merged(m, tables[l['code']]['site'])
        entries.append([l['code'], slug_of[l['code']], t['sug_text'], t['sug_btn'], t['sug_close']])
    (DOCS / 'langs.js').write_text('// Made by tools/build_i18n.py. [code, folder, banner text, button, close]\nwindow.FC_LANGS=' +
                                   json.dumps(entries, ensure_ascii=False, separators=(',', ':')) + ';\n', encoding='utf-8', newline='\n')
    for name in ('site.css', 'site.js', 'langs.js'):
        VER[name] = hashlib.sha1((DOCS / name).read_bytes()).hexdigest()[:8]
    for l in langs:
        code = l['code']
        t = merged(m, tables[code]['site'])
        t['_ribbon'] = merged(master['addin'], tables[code].get('addin'))
        slug = slug_of[code]
        out = DOCS / slug / 'index.html' if slug else DOCS / 'index.html'
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(head(code, t, slug, langs, slug_of, m) + body(code, t, slug, langs, slug_of), encoding='utf-8', newline='\n')
    today = datetime.date.today().isoformat()
    urls = '\n'.join(f'  <url><loc>{SITE}{slug_of[l["code"]] + "/" if slug_of[l["code"]] else ""}</loc><lastmod>{today}</lastmod></url>' for l in langs)
    (DOCS / 'sitemap.xml').write_text(f'<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n{urls}\n</urlset>\n', encoding='utf-8', newline='\n')
    print(f'wrote {len(langs)} pages, langs.js and sitemap.xml')
