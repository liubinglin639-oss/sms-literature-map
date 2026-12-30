"""两种版式的气泡图。"""
import os, re, math

FONT = "font-family='Liberation Sans, Arial, Helvetica, Noto Sans CJK SC, Microsoft YaHei, SimHei, sans-serif'"
esc = lambda s: str(s).replace('&', '&amp;').replace('<', '&lt;')
def count(P):
    inc = P['_in']   # 通过全部筛选条件的论文
    a = {(f['key'], c['key']): sum(f['key'] in p['focus'] and c['key'] in p['contribution'] for p in inc) for f in P['focus'] for c in P['contribution']}
    b = {(f['key'], r['key']): sum(f['key'] in p['focus'] and p['research'] == r['key'] for p in inc) for f in P['focus'] for r in P['research']}
    return a, b, len(inc)

def wrap(s, n):
    if '\n' in s: return s.split('\n')
    o = ['']
    for w in s.split():
        if o[-1] and len(o[-1]) + 1 + len(w) > n: o.append(w)
        else: o[-1] = (o[-1] + ' ' + w).strip()
    return o
def svg(w, h, b): return f"<svg xmlns='http://www.w3.org/2000/svg' width='{w}' height='{h}' viewBox='0 0 {w} {h}'><defs><filter id='s' x='-60%' y='-60%' width='220%' height='220%'><feGaussianBlur stdDeviation='2.6'/></filter></defs><rect width='100%' height='100%' fill='white'/>{b}</svg>"
def line(x1, y1, x2, y2, c='#444', w=1.2, d=''): return f"<line x1='{x1}' y1='{y1}' x2='{x2}' y2='{y2}' stroke='{c}' stroke-width='{w}'" + (f" stroke-dasharray='{d}'" if d else '') + '/>'
def text(x, y, t, s=15, an='middle', wt='normal', st='normal', halo=0):
    h = "stroke='white' stroke-width='5' stroke-linejoin='round' paint-order='stroke'" if halo else ''
    return ''.join(f"<text x='{x:.1f}' y='{y + i * s * 1.16:.1f}' font-size='{s}' text-anchor='{an}' font-weight='{wt}' font-style='{st}' {FONT} fill='#111' {h}>{esc(l)}</text>" for i, l in enumerate([t] if isinstance(t, str) else t))
def bub(x, y, n, k, sh):
    r = k * math.sqrt(n); fs = 15 if r >= 17 else 13 if r >= 12 else 12
    o = f"<circle cx='{x + sh * .6}' cy='{y + sh}' r='{r:.2f}' fill='#000' opacity='.55' filter='url(#s)'/><circle cx='{x}' cy='{y}' r='{r:.2f}' fill='white' stroke='#111' stroke-width='1.8'/>"
    return o + (text(x, y + fs * .355, str(n), fs) if r >= 5 * len(str(n)) + 3 else ''), r, r >= 5 * len(str(n)) + 3
pc = lambda n, N: f'{100 * n / N:.2f}%' if n else '0%'

def gap(P, a, b, k, NA, NB):
    """列距。百分比写在气泡右下角，列距要保证它不压到右边的气泡。"""
    dx = 112
    for cs, t, S in ((P['contribution'], a, NA), (P['research'], b, NB)):
        for f in P['focus']:
            for c, d in zip(cs, cs[1:]):
                n, m = t[f['key'], c['key']], t[f['key'], d['key']]
                if n and m:
                    r, q = k * math.sqrt(n), k * math.sqrt(m); h = max(0, r * .72 + 2); dx = max(dx, r * .62 + 5 + 7.4 * len(pc(n, S)) + math.sqrt(max(0, q * q - h * h)) + 6)
    return math.ceil(dx)
def draw_A(P, zh):   # 版式出自 Petersen 等 2008 的图 3：虚线网格、中央共用纵轴、篇数加百分比
    F, C, T = P['focus'], P['contribution'], P['research']; a, b, _ = count(P); NA, NB = sum(a.values()), sum(b.values()); N = P['facet_names']
    k = min(14, 55.5 / math.sqrt(max([1, *a.values(), *b.values()]))); dx = gap(P, a, b, k, NA, NB); fl = [wrap(f['en'], 22) + ([f['zh']] if zh else []) for f in F]
    dy = max(112, 40 + 17.4 * max(map(len, fl)) + 22); Ls = [190 + i * dx for i in range(len(C))]; ax = Ls[-1] + 190; Rs = [ax + 190 + i * dx for i in range(len(T))]; Y = [122 + i * dy for i in range(len(F))]
    cl = lambda c: wrap(c['en'], 13) + ([c['zh']] if zh else []); m = max(len(cl(c)) for c in C + T); base = Y[-1] + 104; W = Rs[-1] + 190; H = base + 62 + 17.4 * m + 20; o = lab = ''
    for x in Ls + Rs: o += line(x, 76, x, base, d='11 6')
    for y in Y: o += line(Ls[0] - 32, y, Rs[-1] + 46, y, d='11 6')
    o += line(ax, 82, ax, base + 10, '#111', 2) + line(Ls[0] - 32, base, Rs[-1] + 62, base, '#111', 2)
    for y in Y: o += line(ax - 15, y, ax + 15, y, '#111', 1.6)
    for x in Ls + Rs: o += line(x, base - 8, x, base + 10, '#111', 1.6)
    o += text(ax, 40, [N['focus']['en'] + ' Facet'] + ([N['focus']['zh']] if zh else []), 17, wt='bold')
    for y, f in zip(Y, fl): o += text(ax, y + 19, f, 15, halo=1)
    for xs, cs, t, S in ((Ls, C, a, NA), (Rs, T, b, NB)):
        for x, c in zip(xs, cs):
            for y, f in zip(Y, F):
                n = t[f['key'], c['key']]
                if n: s, r, inside = bub(x, y, n, k, 3.5); o += s; lab += text(x + r * .62 + 5, y + r * .72 + 14, pc(n, S) if inside else f'{n} ({pc(n, S)})', 13.5, 'start', halo=1)
            n = sum(t[f['key'], c['key']] for f in F); o += text(x, base + 32, cl(c)) + text(x, base + 36 + 17.4 * m, f'{n} ({pc(n, S)})')
    for x, nm, S in ((80, N['contribution'], NA), (Rs[-1] + 122, N['research'], NB)):
        q = [nm['en'], 'Facet'] + ([nm['zh']] if zh else []); o += text(x, base + 5 - 18.6 * (len(q) - 1), q, 16, wt='bold') + text(x, base + 28, f'{S} (100%)')
    return svg(W, H, o + lab), W, H

def draw_B(P, zh):   # 版式出自 Engström 和 Runeson 2011 的图 2：灰实线网格、顶部标题、斜排横轴、只标篇数
    F, C, T = P['focus'], P['contribution'], P['research']; a, b, _ = count(P); N = P['facet_names']; k = min(14, 55.5 / math.sqrt(max([1, *a.values(), *b.values()]))); G = '#a9a9a9'
    dx = math.ceil(max([92] + [k * (math.sqrt(t[f['key'], c['key']]) + math.sqrt(t[f['key'], e['key']])) + 10 for cs, t in ((C, a), (T, b)) for f in F for c, e in zip(cs, cs[1:])]))   # 相邻气泡不相碰
    fl = [wrap(f['en'], 22) for f in F]
    wd = lambda c: len(c['en']) * 8.6 + (len(c['zh']) * 17 + 5 if zh else 0)   # 斜排标签的估算长度
    x0 = max([84] + [wd(c) * .53 + 12 - i * dx for i, c in enumerate(C)]); Ls = [x0 + i * dx for i in range(len(C))]; ax = Ls[-1] + 178; Rs = [ax + 178 + i * dx for i in range(len(T))]; dy = 112; Y = [138 + i * dy for i in range(len(F))]; base = Y[-1] + 78
    nm = lambda c: c['en'].replace('\n', ' ') + (' ' + c['zh'] if zh else ''); ln = max(map(wd, C + T)); W = Rs[-1] + 84; H = base + 50 + ln * .87; o = ''
    for x in Ls + Rs: o += line(x, 84, x, base + 12, G, 1.8)
    for y in Y + [base]: o += line(Ls[0] - 40, y, Ls[-1] + 42, y, G, 1.8) + line(Rs[0] - 42, y, Rs[-1] + 40, y, G, 1.8)
    for x, q in (((Ls[0] + Ls[-1]) / 2, 'contribution'), (ax, 'focus'), ((Rs[0] + Rs[-1]) / 2, 'research')): o += text(x, 32, [N[q]['en'] + ('' if q == 'focus' else ' Type')] + ([N[q]['zh']] if zh else []), 18, wt='bold')
    for y, f, x in zip(Y, fl, F):
        n = len(f) + zh; y0 = y + 6 - 18.6 * (n - 1) / 2; o += text(ax, y0, f, 16, st='italic', halo=1) + (text(ax, y0 + 18.6 * len(f), x['zh'], 15, halo=1) if zh else '')
    for xs, cs, t in ((Ls, C, a), (Rs, T, b)):
        for x, c in zip(xs, cs):
            for y, f in zip(Y, F):
                n = t[f['key'], c['key']]
                if n: s, r, inside = bub(x, y, n, k, 4.5); o += s + ('' if inside else text(x + r + 5, y + 5, str(n), 13, 'start', halo=1))
            o += f"<text transform='translate({x + 7},{base + 28}) rotate(-58)' text-anchor='end' font-size='17' {FONT} fill='#111'>{esc(nm(c))}</text>"
    return svg(W, H, o), W, H

def draw(d, P, styles, langs):
    jobs = []
    for s in styles:
        for l in langs:
            v, W, H = {'A': draw_A, 'B': draw_B}[s](P, l == 'zh'); p = os.path.join(d, f"SMS气泡图-{s}-{'中英对照' if l == 'zh' else '英文'}"); open(p + '.svg', 'w', encoding='utf-8').write(v); jobs.append((p, v, W, H))
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as pw:
            br = pw.chromium.launch()
            for p, v, W, H in jobs:
                g = br.new_page(viewport={'width': math.ceil(W), 'height': math.ceil(H)}, device_scale_factor=3); g.set_content(f'<style>body{{margin:0}}svg{{display:block}}</style>{v}'); g.screenshot(path=p + '.png'); g.close()
            br.close()
    except Exception as e:
        print('浏览器出图失败，改用 cairosvg（没有阴影虚化）：', str(e).split('\n')[0])
        try:
            import cairosvg
            for p, v, W, H in jobs: cairosvg.svg2png(bytestring=re.sub(r"<circle[^>]*filter='url\(#s\)'/>", '', v).encode(), write_to=p + '.png', scale=3)
        except Exception as e2: print('PNG 没有生成，只有 SVG：', e2)
    for p, *_ in jobs: print('图', os.path.basename(p), 'PNG' if os.path.exists(p + '.png') else '仅 SVG')

