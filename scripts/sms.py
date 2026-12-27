#!/usr/bin/env python3
"""SMS 文献映射工具。用法：python sms.py <命令> <项目文件夹> [选项]
  init   建项目文件夹和 project.json 模板
  merge  合并 原始导出/ 里的 WoS 表，按 UT 去重，写 WoS-合并去重.xlsx 和 检索关键词.md
  dump   打印题名和摘要供筛选      --todo 只看未判定  --ids W001,W002  --start 1 --n 40
  check  查漏标、错标、种子论文召回
  build  写 筛选清单.xlsx、SMS标注表.xlsx 并出图   --style A,B  --lang en,zh
"""
import sys, os, re, json, csv, math, shutil, argparse, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
UT = 'UT (Unique WOS ID)'
MERGED, LOG, LIST, CODE = 'WoS-合并去重.xlsx', '检索关键词.md', '筛选清单.xlsx', 'SMS标注表.xlsx'
EXTRA = ['编号', '筛选结果', '检索来源', '中科院大类分区', '预警标注']
STATUS = ('纳入', '看全文再定', '未纳入')

def load(d): return json.load(open(os.path.join(d, 'project.json'), encoding='utf-8'))
def die(m): sys.exit('错误：' + m)

# ---------- 读 WoS 导出
def rows(path):
    if path.lower().endswith('.xls'):
        import xlrd
        s = xlrd.open_workbook(path).sheet_by_index(0); data = [s.row_values(i) for i in range(s.nrows)]
    else:
        data = [list(r) for r in openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)]
    if not data or UT not in data[0]: die(f'{path} 没有“{UT}”列。请用 WoS 的 Excel 导出，内容选“完整记录”。')
    return data[0], [dict(zip(data[0], r)) for r in data[1:] if any(r)]

def clean(k, v, r):
    if k == 'DOI Link': return 'https://doi.org/' + str(r['DOI']) if r.get('DOI') else None
    if k == 'Web of Science Record': return 'https://www.webofscience.com/wos/woscc/full-record/' + r[UT]
    # 超过 15 位的编号 Excel 会舍位，存成文本
    if isinstance(v, float): return (int(v) if abs(v) < 1e15 else str(int(v))) if v == int(v) else v
    return v or None

def files_of(q): return q.get('files') or ([q['file']] if q.get('file') else [])

# ---------- 分区与预警（可选，只标注，不删除）
ni = lambda s: re.sub(r'[^0-9X]', '', str(s or '').upper())
nn = lambda s: re.sub(r'[^A-Z0-9]', '', str(s or '').upper().replace('&', 'AND'))
def zones(d, P):
    p = P.get('cas_csv')
    if not p: return lambda r: (None, None)
    p = p if os.path.isabs(p) else os.path.join(d, p)
    bi, bn = {}, {}
    for r in csv.DictReader(open(p, encoding='utf-8-sig')):
        for s in r['ISSN/EISSN'].split('/'):
            if ni(s): bi.setdefault(ni(s), r)
        bn.setdefault(nn(r['Journal']), r)
    warn = {ni(x) for x in P.get('warning_issn', [])} - {''}
    alias = {nn(k): nn(v) for k, v in P.get('journal_alias', {}).items()}
    def f(r):
        a, b, t = ni(r.get('ISSN')), ni(r.get('eISSN')), nn(r.get('Source Title'))
        x = bi.get(a) or bi.get(b) or bn.get(t) or bn.get(alias.get(t))
        w = [x['标注']] if x and x.get('标注') else []
        if {a, b} & warn: w.append('在提供的预警名单内')
        return (x['大类分区'] if x else '未查到'), '；'.join(w) or None
    return f

# ---------- 样式
def style(ws, widths, wrap=()):
    for c in ws[1]:
        c.font = Font(name='Arial', bold=True, color='FFFFFF', size=10); c.fill = PatternFill('solid', fgColor='233B50')
        c.alignment = Alignment(wrap_text=True, vertical='center')
    for r in ws.iter_rows(min_row=2):
        for c in r: c.font = Font(name='Arial', size=10); c.alignment = Alignment(vertical='top', wrap_text=c.column in wrap)
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = 'C2'; ws.auto_filter.ref = ws.dimensions

def read_merged(d):
    p = os.path.join(d, MERGED)
    if not os.path.exists(p): return []
    it = openpyxl.load_workbook(p, read_only=True).worksheets[0].iter_rows(values_only=True); h = next(it)
    return [dict(zip(h, r)) for r in it]

def status(P, i): return P['papers'].get(i, {}).get('status') or '未判定'

# ---------- init
def init(d, a):
    os.makedirs(os.path.join(d, '原始导出'), exist_ok=True); p = os.path.join(d, 'project.json')
    if os.path.exists(p): die('project.json 已存在，不覆盖。')
    shutil.copy(os.path.join(HERE, '..', 'assets', 'project-template.json'), p); print('已建', p)

# ---------- merge
def merge(d, a):
    P = load(d); old = {r[UT]: r['编号'] for r in read_merged(d)}   # 沿用旧编号，补检后不会错位
    rec, src, head, stat = {}, collections.defaultdict(list), None, []
    for q in P['queries']:
        fs = files_of(q)
        if not fs: stat.append((q, None, None)); continue
        us = set(); before = set(rec)
        for f in fs:
            h, rs = rows(os.path.join(d, '原始导出', f)); head = head or h
            for r in rs: us.add(r[UT]); rec.setdefault(r[UT], r)
        for u in us: src[u].append(q['id'])
        stat.append((q, len(us), len(us - before)))
        if q.get('hits') is not None and q['hits'] != len(us): print(f"注意：{q['id']} 页面显示 {q['hits']} 条，导出表有 {len(us)} 条，可能没导全")
    if not rec: die('没有可合并的导出表。先在 project.json 的 queries 里填 file。')
    gone = set(old) - set(rec)
    if gone: print(f'注意：旧总表有 {len(gone)} 条这次没出现，编号保留不复用')
    n = max([int(x[1:]) for x in old.values()] or [0]); ids = {}
    for u in rec:
        if u in old: ids[u] = old[u]
        else: n += 1; ids[u] = f'W{n:03d}'
    z = zones(d, P); wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合并总表'; ws.append(EXTRA + head)
    for u in sorted(rec, key=lambda u: int(ids[u][1:])):
        r = rec[u]; ws.append([ids[u], status(P, ids[u]), ', '.join(src[u]), *z(r)] + [clean(k, r.get(k), r) for k in head])
    w = {'Article Title': 70, 'Source Title': 40, 'Abstract': 60}
    style(ws, [8, 12, 18, 14, 22] + [w.get(k, 16) for k in head]); wb.save(os.path.join(d, MERGED))
    log(d, P, stat, len(rec)); print(f'合并后 {len(rec)} 条，其中新编号 {len(set(rec) - set(old))} 条')
    for q, h, new in stat: print(' ', q['id'], q['name'], '命中', h, '新增', new)

def log(d, P, stat, total):
    o = [f"# {P['title']} | 检索关键词", '', f"数据库：{P.get('database', 'Web of Science 核心合集')}。检索日期：{P.get('search_date') or '未填'}。限制条件：{P.get('limits') or '未加年份、语种、文献类型限制'}。", '',
         f"**纳入标准**　{P.get('criterion') or '未填'}", '', '| 检索组 | 命中 | 新增 | 状态 |', '|---|---:|---:|---|']
    for q, h, new in stat: o.append(f"| {q['id']} {q['name']} | {'' if h is None else h} | {'' if new is None else new} | {'已搜索并导出' if h is not None else '未搜索'} |")
    o += [f'| 合并去重 |  | {total} |  |', '', '“新增”按上表顺序去重计算。', '']
    for q, h, _ in stat:
        o += [f"## {q['id']} {q['name']}" + (f'（{h}）' if h is not None else '（未搜索）'), '']
        if q.get('query'): o += ['```text', q['query'], '```', '']
        if q.get('note'): o += [q['note'], '']
        for f in files_of(q): o += [f'导出表：`原始导出/{f}`', '']
    open(os.path.join(d, LOG), 'w', encoding='utf-8').write('\n'.join(o))

# ---------- dump
def dump(d, a):
    P = load(d); R = read_merged(d)
    if a.ids: want = set(a.ids.split(',')); R = [r for r in R if r['编号'] in want]
    if a.todo: R = [r for r in R if status(P, r['编号']) == '未判定']
    print(f'共 {len(R)} 条，显示第 {a.start} 至 {min(len(R), a.start + a.n - 1)} 条\n')
    for r in R[a.start - 1:a.start - 1 + a.n]:
        print(f"[{r['编号']}] {r['Article Title']} | {r.get('Source Title')} {r.get('Publication Year')} | {r.get('Document Type')}\n关键词: {r.get('Author Keywords')}\n{r.get('Abstract') or '（无摘要）'}\n")

# ---------- check
def check(d, a, quiet=False):
    P = load(d); R = {r['编号']: r for r in read_merged(d)}; bad = []; K = {k: [x['key'] for x in P[k]] for k in ('focus', 'contribution', 'research')}
    for k, v in K.items():
        if len(v) != len(set(v)): bad.append(f'{k} 的 key 有重复')
    for i, p in P['papers'].items():
        if i not in R: bad.append(f'{i} 不在合并总表里')
        if p.get('status') not in STATUS: bad.append(f"{i} 的 status 应为 {'/'.join(STATUS)}")
        if p.get('status') != '纳入': continue
        if not p.get('reason'): bad.append(f'{i} 没写依据')
        for k in ('focus', 'contribution'):
            v = p.get(k) or []
            if not isinstance(v, list) or not v: bad.append(f'{i} 的 {k} 应为非空列表')
            elif set(v) - set(K[k]) or len(v) != len(set(v)): bad.append(f'{i} 的 {k} 有未定义或重复的 key：{v}')
        if p.get('research') not in K['research']: bad.append(f"{i} 的 research 未定义：{p.get('research')}")
    c = collections.Counter(status(P, i) for i in R); print('筛选进度', dict(c))
    if c['未判定']: print(f"注意：还有 {c['未判定']} 条未判定，此时出的图不完整")
    dois = {str(r.get('DOI') or '').lower(): r for r in R.values()}
    for s in P.get('seeds', []):
        r = dois.get(s.lower()); print('种子', s, f"→ {r['编号']} 来自 {r['检索来源']}" if r else '→ 没搜到，检索式可能漏了这类说法，或该文不在数据库内')
    for b in bad: print('×', b)
    if bad: die(f'{len(bad)} 处标注有问题，改好再出图')
    if not quiet: print('标注检查通过')
    return P, R

# ---------- 计数
def count(P):
    inc = [p for p in P['papers'].values() if p['status'] == '纳入']
    a = {(f['key'], c['key']): sum(f['key'] in p['focus'] and c['key'] in p['contribution'] for p in inc) for f in P['focus'] for c in P['contribution']}
    b = {(f['key'], r['key']): sum(f['key'] in p['focus'] and p['research'] == r['key'] for p in inc) for f in P['focus'] for r in P['research']}
    return a, b, len(inc)

# ---------- 表
def tables(d, P, R):
    wb = openpyxl.Workbook(); num = lambda i: int(i[1:])
    for k, st in enumerate(STATUS[:2]):
        ws = wb.active if k == 0 else wb.create_sheet(); ws.title = st; ws.append(['编号', '题名', '年', '期刊', '中科院大类分区', '预警标注', '类别', '判定依据', 'DOI'])
        for i in sorted((i for i, p in P['papers'].items() if p['status'] == st), key=num):
            r, p = R[i], P['papers'][i]; ws.append([i, r['Article Title'], r.get('Publication Year'), r.get('Source Title'), r['中科院大类分区'], r['预警标注'], p.get('group'), p.get('reason'), r.get('DOI')])
        style(ws, [8, 62, 7, 34, 14, 18, 20, 62, 30], (2, 8))
    wb.save(os.path.join(d, LIST))

    F, C, T = P['focus'], P['contribution'], P['research']; wb = openpyxl.Workbook(); w = wb.active; w.title = '逐篇标注'
    w.append(['编号', '题名', '年', '类别'] + [x['zh'] for x in F + C + T] + ['标注依据', 'DOI']); ids = sorted((i for i, p in P['papers'].items() if p['status'] == '纳入'), key=num)
    for i in ids:
        p, r = P['papers'][i], R[i]
        w.append([i, r['Article Title'], r.get('Publication Year'), p.get('group')] + [1 if x['key'] in p['focus'] else None for x in F] + [1 if x['key'] in p['contribution'] else None for x in C] + [1 if x['key'] == p['research'] else None for x in T] + [p.get('evidence') or p['reason'], r.get('DOI')])
    nf, nc, nt = len(F), len(C), len(T); m = 4 + nf + nc + nt; n = len(ids) + 1; style(w, [8, 58, 7, 20] + [10] * (m - 4) + [62, 30], (2, m + 1)); w.row_dimensions[1].height = 48
    col = ['233B50'] * 4 + ['336B87'] * nf + ['6B5B95'] * nc + ['796035'] * nt + ['233B50'] * 2
    for c, k in zip(w[1], col): c.fill = PatternFill('solid', fgColor=k)
    t = wb.create_sheet('气泡计数'); t.append([P['facet_names']['focus']['zh']] + [x['zh'] for x in C + T] + ['本行论文数'])
    g = lambda c: f"逐篇标注!${L(c)}$2:${L(c)}${n}"; J = range(nc + nt); e = nf + 1; s = e + 1
    for k, f in enumerate(F): t.append([f['zh']] + [f'=SUMPRODUCT({g(5 + k)}*{g(5 + nf + j)})' for j in J] + [f'=SUM({g(5 + k)})'])
    t.append(['气泡合计'] + [f'=SUM({L(j + 2)}2:{L(j + 2)}{e})' for j in J])
    side = lambda j: (2, nc + 1) if j < nc else (nc + 2, nc + nt + 1)
    t.append(['占本侧比例'] + [f'=IFERROR({L(j + 2)}{s}/SUM(${L(side(j)[0])}${s}:${L(side(j)[1])}${s}),0)' for j in J])
    t.append(['论文数'] + [f'=SUM({g(5 + nf + j)})' for j in J] + [f'=COUNTA(逐篇标注!$A$2:$A${n})'])
    style(t, [26] + [13] * (nc + nt + 1)); t.auto_filter.ref = None; t.freeze_panes = 'B2'
    for j in J: t.cell(s + 1, j + 2).number_format = '0.00%'
    q = wb.create_sheet('分类定义'); q.append(['维度', '类别', 'English', '判定标准'])
    for k in ('focus', 'contribution', 'research'):
        for x in P[k]: q.append([P['facet_names'][k]['zh'], x['zh'], x['en'].replace('\n', ' '), x.get('def')])
    for x in ('每篇一个研究类型；关注点和贡献类型只在有明确依据时多选；同一篇在同一格只计一次', '百分比 = 该格篇数 ÷ 这一侧所有气泡之和，因此合计会大于论文数', P.get('coding_note') or '依据题名和摘要，单人标注，未经第二人复核'): q.append(['计数规则', None, None, x])
    style(q, [16, 24, 28, 80], (4,)); wb.save(os.path.join(d, CODE)); print(f'清单与标注表已写，纳入 {len(ids)} 篇')

# ---------- 图
FONT = "font-family='Liberation Sans, Arial, Helvetica, Noto Sans CJK SC, Microsoft YaHei, SimHei, sans-serif'"
esc = lambda s: str(s).replace('&', '&amp;').replace('<', '&lt;')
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

def draw_A(P, zh):   # 版式出自 Petersen 等 2008 的图 3：虚线网格、中央共用纵轴、篇数加百分比
    F, C, T = P['focus'], P['contribution'], P['research']; a, b, _ = count(P); NA, NB = sum(a.values()), sum(b.values()); N = P['facet_names']
    k = min(14, 55.5 / math.sqrt(max([1, *a.values(), *b.values()]))); dx = 112; fl = [wrap(f['en'], 22) + ([f['zh']] if zh else []) for f in F]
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
    F, C, T = P['focus'], P['contribution'], P['research']; a, b, _ = count(P); N = P['facet_names']; k = min(14, 55.5 / math.sqrt(max([1, *a.values(), *b.values()]))); dx = 92; G = '#a9a9a9'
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

def build(d, a):
    P, R = check(d, a, True)
    if not any(p['status'] == '纳入' for p in P['papers'].values()): die('还没有纳入的论文')
    # 把最新筛选结果写回总表
    p = os.path.join(d, MERGED); wb = openpyxl.load_workbook(p); ws = wb.active
    for r in ws.iter_rows(min_row=2, max_col=2): r[1].value = status(P, r[0].value)
    wb.save(p); tables(d, P, R); draw(d, P, a.style.split(','), a.lang.split(','))
    x, y, n = count(P); print(f'论文 {n} 篇，左侧气泡合计 {sum(x.values())}，右侧 {sum(y.values())}')
    for f in P['focus']: print(' ', f['zh'], [x[f['key'], c['key']] for c in P['contribution']], '|', [y[f['key'], r['key']] for r in P['research']])

if __name__ == '__main__':
    A = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); A.add_argument('cmd', choices=['init', 'merge', 'dump', 'check', 'build']); A.add_argument('dir')
    A.add_argument('--todo', action='store_true'); A.add_argument('--ids'); A.add_argument('--start', type=int, default=1); A.add_argument('--n', type=int, default=40); A.add_argument('--style', default='A'); A.add_argument('--lang', default='en,zh')
    a = A.parse_args(); globals()[a.cmd](a.dir, a)
