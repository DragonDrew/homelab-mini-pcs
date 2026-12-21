"""Lays out the image pages (table-dark.html and table.html) from the rows in build.py.

Models are grouped by CPU in the main table; consumer minis go in the right-hand panel.
Colour roles: green = streams, blue = network, yellow = CPU tags, pink = headings and warnings.
"""
import html
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
WIDTH = 2200  # CSS pixels; render.py uses this too

DARK = dict(bg='#313338', panel='#2B2D31', line='#1E1F22', text='#F2F3F5', muted='#B5BAC1', faint='#949BA4',
            bar='#5865F2', green='#57F287', blue='#A5ACFF', yellow='#FEE75C', pink='#F47FB0')
LIGHT = dict(bg='#FFFFFF', panel='#F2F3F5', line='#D5D8DD', text='#1E1F22', muted='#41454C', faint='#5C626B',
             bar='#5865F2', green='#14713A', blue='#3F4BC9', yellow='#805600', pink='#B0286A')

TITLE = 'Homelab Mini PCs: Which One Do You Need?'
REPO = 'github.com/DragonDrew/homelab-mini-pcs'
SUBTITLE = 'Corrections welcome. The spreadsheet and the source for every figure are in the repo.'
STREAM_DATE = '2 Dec 2026'     # date of the benchmark snapshot in data/
SPECS_DATE = 'December 2026'  # when the specs were last checked
SOURCE = (f'Made by DragonDrew (CC BY 4.0). Stream data: quicksync.ktz.me by ironicbadger, {STREAM_DATE}. '
          f'Specs checked {SPECS_DATE}.')
STREAMS = ('H.264', 'HEVC', '4K')
GEN = {'U1': 'Ultra 1', 'U2': 'Ultra 2'}

# Network text in build.py -> (blue text, small line under it). Anything not listed is shown on one line.
NET = {
    '1 GbE\n2.5 GbE option': ('1 GbE', '2.5 GbE option'),
    '1 GbE\nPCIe x8 (riser)': ('1 GbE, PCIe x8 riser', ''),
    '1 GbE, 2.5 option\nPCIe x8 (riser)': ('1 GbE, PCIe x8 riser', '2.5 GbE option'),
    '2× 1 or 2.5 GbE\n(check revision)': ('2× 1 or 2.5 GbE', 'Check the revision'),
}

# **bold** is the only markup
NOTES_STREAMS = [
    '**Streams:** how many same-resolution transcodes run at once in real time: 1080p H.264, 1080p HEVC (8-bit) and 4K H.264. **Not a 4K-to-1080p Plex or Jellyfin limit.**',
    'Each figure is the median for that iGPU, from i5 and Ultra 5 chips where tested. **10+** means the test stopped at 10. An asterisk (*) means one tester only, so a rough guide.',
    'The H.264 tests decode on the CPU, so CPU speed affects them. The HEVC test uses Quick Sync for both. Ultra 5 235T figures come from the 65 W Ultra 5 235 (same iGPU).',
    '**Idle:** measured at the wall by reviewers (one owner for both MS-01s), sometimes with a different CPU. "No test" means no reliable figure was found.',
]
NOTES_BUY = [
    '**CPUs:** each row shows one typical chip, and others were sold. Where a model came with several generations, another one can have a different iGPU and stream count, so check the listing.',
    '**DDR4/5:** sold with either, so check the unit before buying RAM. HP 600 G9 DDR4 versions have one RAM slot, a 16 GB maximum and no 2.5" drive.',
    'Risers, drive brackets and 2.5 GbE options are often sold separately. RAM is the official maximum.',
    '**Cores:** C / T = cores / threads. P, E and LP = performance, efficient and low-power cores. GHz = max boost.',
    '**Not from official spec sheets:** the M90q Gen 2 PCIe slot, the PCIe card taking the 2.5" bay on the M90q Gen 2 to Gen 4, AV1 on N-series and Core Ultra, and EU / Xe core counts.',
]

esc = html.escape
bold = lambda s: re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', esc(s))
small = lambda s, cls='': f'<small class="{cls}">{esc(s)}</small>' if s else ''
bullets = lambda items: '<ul>' + ''.join(f'<li>{bold(n)}</li>' for n in items) + '</ul>'


def models(rows, av1, sold):
    """One entry per model. An idle figure stays only with the model that was measured."""
    out = []
    for nm, yr, cpu, cores, ddr, ram, ig, streams, net, _, sto, _, idle, _, _, who, gen in rows:
        names = nm.replace(' ‡', '').split('\n')
        tested = names if len(names) == 1 else [n for n in names if who and set(who.split()) <= set(n.split())]
        if who and len(tested) != 1:
            raise SystemExit(f'Cannot tell which model "{who}" is in: {names}')
        for n in names:
            main, sub = NET.get(net, (net.replace('\n', ', '), ''))
            out.append(dict(
                name=n, year=yr, cpu=cpu, cores=cores, gen=GEN.get(gen, f'{gen}th' if isinstance(gen, int) else gen),
                ram=('DDR4/5' if ' or ' in ddr else ddr) + ', ' + ram, mixed=' or ' in ddr,
                igpu=ig, av1=av1(ig), graphics=f'{ig}, {av1(ig).replace("No AV1", "no AV1")}',
                streams=[f'{v}{mark}' for v, mark in streams], net=main, netsub=sub,
                storage=sto.replace('\n', ' '), idle=idle if n in tested else 'No test',
                sold=f'Sold with {sold[n]}' if n in sold else ''))
    return out


def group(items, key):
    """Lists of models with the same key, in the order each key first appears."""
    out = {}
    for m in items:
        out.setdefault(key(m), []).append(m)
    return list(out.values())


def idle(m):
    return f'<span class="{"none" if m["idle"] == "No test" else "idle"}">{esc(m["idle"])}</span>'


def office_html(items):
    out = []
    for g in group(items, lambda m: m['cpu']):
        c = g[0]
        years = ', '.join(dict.fromkeys(m['year'] for m in g))
        streams = ''.join(f'<div><b>{s}</b>{t}</div>' for s, t in zip(c['streams'], STREAMS))
        rows = ''.join(
            f'<div class=row><div><b>{esc(m["name"])}</b>{small(m["sold"], "warn")}</div>'
            f'<div>{esc(m["ram"])}{small("Check the unit" if m["mixed"] else "", "warn")}</div>'
            f'<div><span class=net>{esc(m["net"])}</span>{small(m["netsub"])}</div>'
            f'<div>{esc(m["storage"])}</div><div>{idle(m)}</div></div>' for m in g)
        out.append(f'<div class=group><div class=cpu><b>{esc(c["cpu"])}</b><sup>{c["gen"]}</sup>{small(c["cores"])}'
                   f'{small(c["graphics"])}{small("PCs from " + years, "none")}</div>'
                   f'<div class=streams>{streams}</div><div class=rows>{rows}</div></div>')
    return ''.join(out)


def consumer_html(items, sections):
    missing = [m['name'] for m in items if m['name'] not in sections]
    if missing:
        raise SystemExit(f'Add these to SECTION in build.py: {missing}')
    out = []
    for g in group(items, lambda m: sections[m['name']]):
        out.append(f'<h3>{esc(sections[g[0]["name"]])}</h3>')
        for m in g:
            net = m['net'] + (f' ({m["netsub"][0].lower()}{m["netsub"][1:]})' if m['netsub'] else '')
            streams = ', '.join(f'{s} {t}' for s, t in zip(m['streams'], STREAMS))
            lines = [('Year', esc(m['year'])), ('Cores', esc(m['cores'])), ('iGPU', esc(m['graphics'])),
                     ('Streams', f'<span class=st>{streams}</span>'), ('RAM', esc(m['ram'])),
                     ('Network', f'<span class=net>{esc(net)}</span>'), ('Storage', esc(m['storage'])), ('Idle', idle(m))]
            out.append(f'<div class=mini><b>{esc(m["name"])}</b><sup>{esc(m["cpu"])}</sup>'
                       + ''.join(f'<div><i>{k}</i><span>{v}</span></div>' for k, v in lines)
                       + small(m['sold'], 'warn') + '</div>')
    return ''.join(out)


CSS = '''
*{box-sizing:border-box}
body{margin:0;width:%(width)dpx;padding:44px;background:var(--bg);color:var(--muted);font:20px/1.22 Inter,Arial,sans-serif}
b{font-weight:800;color:var(--text)} small{display:block;font-size:16px;margin-top:3px}
sup{font-size:14px;line-height:0;vertical-align:7px;margin-left:3px;color:var(--yellow)}
.warn{color:var(--pink)} .none{color:var(--faint)} .idle{color:var(--text);font-weight:700}
.net{color:var(--blue);font-weight:700} .st{color:var(--green);font-weight:700}
header{display:flex;justify-content:space-between;align-items:flex-end;border-left:8px solid var(--bar);padding-left:22px;color:var(--faint)}
h1{margin:0 0 6px;font-size:54px;font-weight:800;color:var(--text)} header p{margin:0;font-size:22px}
.panel{background:var(--panel);border-radius:14px;padding:24px}
.picks{display:grid;grid-template-columns:1000px 1fr;gap:14px;margin:24px 0;border-left:6px solid var(--green);font-size:25px}
.picks .want{color:var(--green)}
main{display:flex;gap:24px} .office{flex:1} aside{width:480px;display:flex;flex-direction:column;gap:24px} .buy{flex:1}
h2{margin:0 0 16px;font-size:20px;font-weight:800;letter-spacing:2px;text-transform:uppercase;color:var(--faint)}
aside h2{letter-spacing:1px;margin-bottom:12px}
h3{margin:18px 0 4px;font-size:21px;font-weight:800;letter-spacing:2px;text-transform:uppercase;color:var(--pink)} h2+h3{margin-top:0}
.head,.group{display:grid;grid-template-columns:244px 118px minmax(0,1fr);column-gap:18px}
.row,.head>div{display:grid;grid-template-columns:minmax(0,1fr) 146px 204px 248px 92px;column-gap:18px}
.head{font-size:18px;font-weight:800;letter-spacing:2px;color:var(--faint);padding-bottom:10px;border-bottom:3px solid var(--line)}
.group{border-bottom:2px solid var(--line)} .row{padding:9px 0} .row+.row{border-top:1px solid var(--line)}
.row b{font-size:21px} .cpu,.streams{padding:11px 0} .cpu>b{font-size:22px} .cpu small{font-size:17px}
.streams div{font-size:16px;line-height:27px} .streams b{display:inline-block;width:62px;font-size:21px;font-weight:700;color:var(--green)}
.mini{padding:6px 0;border-bottom:2px solid var(--line);font-size:17px} .mini:last-child{border:0;padding-bottom:0}
.mini>div{display:flex;gap:8px;margin-top:1px} .mini i{width:72px;font-style:normal;color:var(--faint)} .mini>b{font-size:20px}
ul{margin:0;padding-left:20px;font-size:18px} .office ul{margin-top:22px} li{margin-top:8px} li::marker{color:var(--faint)}
footer{margin-top:24px;font-size:16px;color:var(--faint)}
'''


def write(theme, name, office, consumer, picks, av1, sold, sections):
    fonts = ''.join(f'@font-face{{font-family:Inter;font-weight:{w};src:url(fonts/inter-latin-{w}-normal.woff2)}}'
                    for w in (400, 700, 800))
    colours = ':root{' + ''.join(f'--{k}:{v};' for k, v in theme.items()) + '}'
    wants = ''.join(f'<div>If you want <b class=want>{esc(want)}</b>, get the '
                    + ' or '.join(f'<b>{esc(p)}</b>' for p in get) + '.</div>' for want, get in picks)
    page = f'''<!DOCTYPE html><html lang=en><meta charset=utf-8><title>{TITLE}</title><style>{fonts}{colours}{CSS % dict(width=WIDTH)}</style>
<header><div><h1>{TITLE}</h1><p>{SUBTITLE}</p></div><span>{REPO}</span></header>
<div class="panel picks">{wants}</div>
<main><div class="panel office"><h2>Office minis, mostly bought used</h2>
<div class=head><span>CPU</span><span class=st>STREAMS</span><div><span>MINI PC</span><span>RAM (MAX)</span><span class=net>NETWORK</span><span>STORAGE</span><span>IDLE</span></div></div>
{office_html(models(office, av1, sold))}{bullets(NOTES_STREAMS)}</div>
<aside><div class=panel><h2>Consumer and enthusiast minis</h2>{consumer_html(models(consumer, av1, sold), sections)}</div>
<div class="panel buy"><h2>Before you buy</h2>{bullets(NOTES_BUY)}</div></aside></main>
<footer>{SOURCE}</footer></html>'''
    with open(os.path.join(HERE, name), 'w', encoding='utf-8') as f:
        f.write(page)
