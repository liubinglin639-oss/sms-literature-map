#!/usr/bin/env python3
"""SMS 文献映射工具。用法：python sms.py <命令> <项目文件夹> [选项]
  init      建项目文件夹和 project.json 模板
  plan      按 concepts 自动生成多组检索式，写 检索关键词.md
  openalex  用接口检索 OpenAlex 的各组并存成 Excel       --max 200 每组最多取多少条
  journals  下载期刊分区、JCR 和预警名单                  --from <文件夹> 改用本地文件
  merge     合并 原始导出/ 里的表并去重，标注分区和预警，写 WoS-合并去重.xlsx
  dump      打印题名和摘要供筛选                          --todo 只看未判定  --ids W001,W002  --start 1 --n 40
  check     查漏标、错标、种子论文召回
  build     按 filters 筛选，写清单和标注表并出图          --style A,B  --lang en,zh
"""
import sys, os, re, json, shutil, argparse, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); sys.dont_write_bytecode = True
import sources as S, journals as J, chart
UT = S.UT
MERGED, LOG, LIST, CODE = '合并去重总表.xlsx', '检索关键词.md', '筛选清单.xlsx', 'SMS标注表.xlsx'
EXTRA = ['编号', '筛选结果', '判定依据', '检索来源', '数据库', '疑似重复'] + J.COLS
STATUS = ('纳入', '看全文再定', '未纳入')

def die(m): sys.exit('错误：' + m)
def load(d):
    P = json.load(open(os.path.join(d, 'project.json'), encoding='utf-8'))
    for x in P['queries']: x.setdefault('db', 'wos')
    return P
def save(d, P):
    p = os.path.join(d, 'project.json'); json.dump({k: v for k, v in P.items() if k[0] != '_'}, open(p + '.tmp', 'w', encoding='utf-8'), ensure_ascii=False, indent=1); os.replace(p + '.tmp', p)
def files_of(q): return q.get('files') or ([q['file']] if q.get('file') else [])
def status(P, i): return P['papers'].get(i, {}).get('status') or '未判定'
def industry(p): return p.get('industry') or p.get('group')
def tk(t): return re.sub(r'[\W_]+', '', str(t or '').lower())
def style(ws, widths, wrap=()):
    for c in ws[1]: c.font = Font(name='Arial', bold=True, color='FFFFFF', size=10); c.fill = PatternFill('solid', fgColor='233B50'); c.alignment = Alignment(wrap_text=True, vertical='center')
    for r in ws.iter_rows(min_row=2):
        for c in r: c.font = Font(name='Arial', size=10); c.alignment = Alignment(vertical='top', wrap_text=c.column in wrap)
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = 'C2'; ws.auto_filter.ref = ws.dimensions
def old_path(d): return next((p for p in (os.path.join(d, MERGED), os.path.join(d, 'WoS-合并去重.xlsx')) if os.path.exists(p)), None)
def read_merged(d):
    p = old_path(d)
    if not p: return []
    it = openpyxl.load_workbook(p, read_only=True).worksheets[0].iter_rows(values_only=True); h = next(it); return [dict(zip(h, r)) for r in it]

def init(d, a):
    os.makedirs(os.path.join(d, '原始导出'), exist_ok=True); p = os.path.join(d, 'project.json')
    if os.path.exists(p): die('project.json 已存在，不覆盖。')
    shutil.copy(os.path.join(HERE, '..', 'assets', 'project-template.json'), p); print('已建', p)

def plan(d, a):
    P = load(d); new = S.plan(P); save(d, P); log(d, P, [(q, None, None) if not files_of(q) else (q, q.get('hits'), None) for q in P['queries']], None)
    print(f'新生成 {len(new)} 组，已写入 {LOG}')
    for q in new: print(f"  {q['id']} [{S.DB[q['db']][1]}] {q['name']}")

def journals(d, a): J.fetch(a.src)

def openalex(d, a):
    P = load(d); Y = [P.get('filters', {}).get(k) for k in ('year_from', 'year_to')]; todo = [q for q in P['queries'] if q['db'] == 'openalex' and not files_of(q)]
    if not todo: print('没有待搜的 OpenAlex 检索组。sources 里要有 openalex，并先运行 plan。')
    if todo and not S.oa_key(): print('没有 OpenAlex 密钥，每组只能取前 100 条。到 openalex.org/settings/api 免费申请，设为环境变量 OPENALEX_API_KEY。')
    for q in todo:
        n, R = S.oa_search(q, a.max, Y); f = f"{q['id']}-{re.sub(r'[^\w一-龥]+', '_', q['name'])}-{len(R)}.xlsx"; S.save_xlsx(os.path.join(d, '原始导出', f), R); q.update(hits=n, file=f)
        if len(R) < n: q.update(partial=True, note=f'共 {n} 条，按相关度取回 {len(R)} 条（已去掉软件和数据集记录）。')
        save(d, P); print(f"  {q['id']} {q['name']}：命中 {n}，取回 {len(R)}")

def merge(d, a):
    P = load(d); ids = {}; top = 0
    for r in read_merged(d):   # 沿用旧编号，补检后标注不会错位
        top = max(top, int(r['编号'][1:]))
        for k in keys(r): ids.setdefault(k, r['编号'])
    rec, ix, head, stat = [], {}, None, []
    for q in P['queries']:
        fs = files_of(q)
        if not fs: stat.append((q, None, None)); continue
        n0 = len(rec); hit = set(); raw = 0
        for f in fs:
            p = os.path.join(d, '原始导出', f)
            if not os.path.exists(p): die(f'找不到 原始导出/{f}')
            h, rs = S.read(p); head = head or h; raw += len(rs)
            for r in rs:
                j = find(r, rec, ix)
                if j is None: j = len(rec); rec.append({'r': r, 'q': [], 'db': []})
                else:
                    for k in S.BASE:
                        if not rec[j]['r'].get(k) and r.get(k): rec[j]['r'][k] = r[k]
                for k in keys(r): ix.setdefault(k, []).append(j) if j not in ix.get(k, []) else None
                e = rec[j]; hit.add(j)
                if q['id'] not in e['q']: e['q'].append(q['id'])
                if S.DB[q['db']][1] not in e['db']: e['db'].append(S.DB[q['db']][1])
        stat.append((q, len(hit), len(rec) - n0))
        if q.get('hits') is not None and q['hits'] != raw and not q.get('partial'): print(f"注意：{q['id']} 页面显示 {q['hits']} 条，导出表有 {raw} 条，可能没导全")
    if not rec: die('没有可合并的导出表。先搜索，并在 queries 里填 file。')
    for e in rec:
        e['id'] = next((ids[k] for k in keys(e['r']) if k in ids), None)
    seen = set(); new = 0
    for e in rec:
        if not e['id'] or e['id'] in seen: top += 1; new += 1; e['id'] = f'W{top:03d}'
        seen.add(e['id'])
    T = similar(rec)
    z = J.Lookup(P) if J.ready() else None
    if not z: print('没有期刊分区数据，分区和预警留空。需要就先运行 journals。')
    H = list(head or []); H += [k for k in S.BASE if k not in H]; wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合并总表'; ws.append(EXTRA + H)
    for e in sorted(rec, key=lambda e: int(e['id'][1:])):
        r = e['r']; same = sorted(T.get(e['id'], ()))
        ws.append([e['id'], status(P, e['id']), P['papers'].get(e['id'], {}).get('reason'), ', '.join(e['q']), ', '.join(e['db']), ', '.join(same) or None] + (z(r) if z else [None] * 5) + [clean(k, r.get(k), r) for k in H])
    w = {'Article Title': 70, 'Source Title': 40, 'Abstract': 60}; style(ws, [8, 12, 44, 18, 18, 14, 10, 10, 10, 10, 24] + [w.get(k, 16) for k in H]); wb.save(os.path.join(d, MERGED))
    log(d, P, stat, len(rec)); save(d, P); print(f'合并后 {len(rec)} 条，其中新编号 {new} 条')
    for q, h, n in stat: print(' ', q['id'], q['name'], '命中', h, '新增', n)
    m = sum(not str(e['r'].get('Abstract') or '').strip() for e in rec)
    if m: print(f'注意：{m} 条没有摘要，筛选时要另查')
    if T: print('注意：题名很像，可能是同一项工作的会议版、期刊版或预印本，请看摘要决定：', '；'.join(f'{a} 和 {b}' for a in sorted(T) for b in sorted(T[a]) if a < b))
def similar(rec):
    """题名用词重合四分之三以上的标为疑似重复，不自动合并。"""
    T = collections.defaultdict(set); W = [(e['id'], set(re.findall(r'[a-z0-9]+|[一-龥]', str(e['r']['Article Title']).lower())) - {'a', 'an', 'the', 'of', 'for', 'and', 'in', 'to', 'on', 'with', 'using', 'based', 'by', 'from'}) for e in rec]
    W = sorted((w for w in W if len(w[1]) >= 4), key=lambda w: len(w[1]))
    for i, (a, x) in enumerate(W):
        for b, y in W[i + 1:]:
            if len(x) < .75 * len(y): break
            if len(x & y) >= .75 * len(x | y): T[a].add(b); T[b].add(a)
    return T
def keys(r):
    k = []
    if r.get(UT): k.append('u' + str(r[UT]))
    if r.get('DOI'): k.append('d' + str(r['DOI']).lower().strip())
    t = tk(r.get('Article Title')); return k + (['t' + t] if len(t) > 20 or re.search('[一-龥]{6}', t) else [])
def find(r, rec, ix):
    """同一 UT 或 DOI 算同一篇；题名相同且年份相差不超过 1 年、又没有冲突的 DOI 也算。两条都是 WoS 记录时只看 UT。"""
    for k in keys(r):
        for j in ix.get(k, []):
            o = rec[j]['r']
            if k[0] != 'u' and r.get(UT) and o.get(UT): continue
            if k[0] == 't':
                if r.get('DOI') and o.get('DOI'): continue
                y = [x.get('Publication Year') for x in (r, o)]
                if all(y) and abs(int(y[0]) - int(y[1])) > 1: continue
            return j
def clean(k, v, r):
    if k == 'DOI Link': return 'https://doi.org/' + str(r['DOI']) if r.get('DOI') else None
    if k == 'Web of Science Record': return 'https://www.webofscience.com/wos/woscc/full-record/' + r[UT] if r.get(UT) else None
    if isinstance(v, float): return (int(v) if abs(v) < 1e15 else str(int(v))) if v == int(v) else v   # 超过 15 位 Excel 会舍位，存成文本
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', v)[:32700] or None if isinstance(v, str) else v

def log(d, P, stat, total):
    o = [f"# {P['title']} | 检索关键词", '', f"检索日期：{P.get('search_date') or '未填'}。检索范围：{P.get('limits') or '未加年份、语种、文献类型限制'}。", '', f"**纳入标准**　{P.get('criterion') or '未填'}", '']
    if P.get('concepts'):
        C = P['concepts']; o += ['| 概念 | 词 |', '|---|---|'] + [f"| 对象：{k} | {', '.join(v)} |" for k, v in C.get('objects', {}).items()] + [f"| {n} | {', '.join(C[k])} |" for k, n in (('actions', '动作'), ('results', '结果'), ('methods', '方法'), ('exclude', '排除')) if C.get(k)] + ['']
    o += ['| 检索组 | 数据库 | 命中 | 新增 | 状态 |', '|---|---|---:|---:|---|']
    for q, h, n in stat: o.append(f"| {q['id']} {q['name']} | {S.DB[q['db']][1]} | {'' if h is None else h} | {'' if n is None else n} | {'已搜索并导出' if files_of(q) else '未搜索'} |")
    o += ([f'| 合并去重 |  |  | {total} |  |', '', '“新增”按上表顺序去重计算。'] if total else []) + ['']
    for q, h, _ in stat:
        o += [f"## {q['id']} {q['name']} · {S.DB[q['db']][1]}" + (f'（{h}）' if h is not None else '（未搜索）'), '']
        if q.get('query'): o += ['```text', q['query'], '```', '']
        if q.get('title_query'): o += ['并且题名里要有：', '', '```text', q['title_query'], '```', '']
        if q.get('note'): o += [q['note'], '']
        for f in files_of(q): o += [f'导出表：`原始导出/{f}`', '']
    open(os.path.join(d, LOG), 'w', encoding='utf-8').write('\n'.join(o))

def dump(d, a):
    P = load(d); R = read_merged(d)
    if a.ids: want = set(a.ids.split(',')); R = [r for r in R if r['编号'] in want]
    if a.todo: R = [r for r in R if status(P, r['编号']) == '未判定']
    print(f'共 {len(R)} 条，显示第 {a.start} 至 {min(len(R), a.start + a.n - 1)} 条\n')
    for r in R[a.start - 1:a.start - 1 + a.n]: print(f"[{r['编号']}] {r['Article Title']} | {r.get('Source Title')} {r.get('Publication Year')} | {r.get('Document Type')}\n关键词: {r.get('Author Keywords')}\n{r.get('Abstract') or '（无摘要）'}\n")

def check(d, a, quiet=False):
    P = load(d); R = {r['编号']: r for r in read_merged(d)}; bad = []; K = {k: [x['key'] for x in P[k]] for k in ('focus', 'contribution', 'research')}; F = P.get('filters', {})
    for k, v in K.items():
        if len(v) != len(set(v)): bad.append(f'{k} 的 key 有重复')
    for i, p in P['papers'].items():
        if i not in R: bad.append(f'{i} 不在合并总表里')
        if p.get('status') not in STATUS: bad.append(f"{i} 的 status 应为 {'/'.join(STATUS)}")
        if p.get('status') != '纳入': continue
        if not p.get('reason'): bad.append(f'{i} 没写依据')
        if F.get('industries') and not industry(p): bad.append(f'{i} 没标行业，无法按行业筛选')
        for k in ('focus', 'contribution'):
            v = p.get(k) or []
            if not isinstance(v, list) or not v: bad.append(f'{i} 的 {k} 应为非空列表')
            elif set(v) - set(K[k]) or len(v) != len(set(v)): bad.append(f'{i} 的 {k} 有未定义或重复的 key：{v}')
        if p.get('research') not in K['research']: bad.append(f"{i} 的 research 未定义：{p.get('research')}")
    # 一篇都还没标为纳入时，不核对行业名
    have = {industry(p) for p in P['papers'].values() if p.get('status') == '纳入'}
    for x in set(F.get('industries') or []) - have if have else []: bad.append(f'filters 里的行业“{x}”没有论文用到，检查写法。现有：{sorted(h for h in have if h)}')
    if (F.get('drop_zones') or F.get('drop_jcr') or F.get('drop_warning')) and not any(r.get('新锐2026') for r in R.values()): bad.append('要按分区或预警筛选，但总表没有期刊数据。先运行 journals 再运行 merge')
    c = collections.Counter(status(P, i) for i in R); print('筛选进度', dict(c)); D = {str(r.get('DOI') or '').lower(): r for r in R.values()}
    if c['未判定']: print(f"注意：还有 {c['未判定']} 条未判定，此时出的图不完整")
    for s in P.get('seeds', []):
        r = D.get(s.lower()); print('种子', s, f"→ {r['编号']} 来自 {r['检索来源']}" if r else '→ 没搜到，检索式可能漏了这类说法，或该文不在数据库内')
    for b in bad: print('×', b)
    if bad: die(f'{len(bad)} 处标注有问题，改好再出图')
    if not quiet: print('标注检查通过')
    return P, R

def why_out(P, p, r):
    """返回被哪个筛选条件去掉，没有则返回 None。查不到分区的（多为会议论文）默认保留。"""
    F = P.get('filters', {}); y = r.get('Publication Year'); z = r.get(F.get('zone_table') or '新锐2026')
    if F.get('industries') and industry(p) not in F['industries']: return '行业', industry(p)
    if y and (F.get('year_from') and int(y) < F['year_from'] or F.get('year_to') and int(y) > F['year_to']): return '年份', str(y)
    if F.get('drop_zones') and z in F['drop_zones']: return '分区', f"{F.get('zone_table') or '新锐2026'} {z}"
    if F.get('drop_jcr') and r.get('JCR2025') in F['drop_jcr']: return 'JCR', r['JCR2025']
    if F.get('drop_unlisted') and z in (None, '未收录'): return '未收录', '分区表里没有'
    if F.get('drop_warning'):
        w = [x for x in str(r.get('预警记录') or '').split('；') if x.split(' ')[0] in (F.get('warning_years') or ['2025', '新锐2026', '自备名单'])]
        if w: return '预警', '；'.join(w)

def tables(d, P, R, out):
    wb = openpyxl.Workbook(); num = lambda i: int(i[1:]); wb.remove(wb.active); H = ['编号', '题名', '年', '期刊或会议', '数据库'] + J.COLS + ['行业', '判定依据', 'DOI']
    for t, st in (('入图', '纳入'), ('筛选条件去掉', '纳入'), ('看全文再定', '看全文再定')):
        ws = wb.create_sheet(t); ws.append(H + (['去掉原因'] if t == '筛选条件去掉' else []))
        for i in sorted((i for i, p in P['papers'].items() if p['status'] == st), key=num):
            if t == '入图' and i in out or t == '筛选条件去掉' and i not in out: continue
            r, p = R[i], P['papers'][i]; ws.append([i, r['Article Title'], r.get('Publication Year'), r.get('Source Title'), r.get('数据库')] + [r.get(c) for c in J.COLS] + [industry(p), p.get('reason'), r.get('DOI')] + (['：'.join(out[i])] if t == '筛选条件去掉' else []))
        style(ws, [8, 62, 7, 34, 18, 10, 10, 9, 10, 24, 18, 62, 30, 24], (2, 12))
    c = collections.Counter(status(P, i) for i in R); k = collections.Counter(v[0] for v in out.values()); ws = wb.create_sheet('筛选流程', 0); ws.append(['步骤', '篇数', '说明'])
    ws.append(['各组命中合计', sum(q.get('_n') or 0 for q in P['queries']), '含重复']); ws.append(['去重后', len(R), None]); ws.append(['读摘要后未纳入', c['未纳入'], None]); ws.append(['看全文再定', c['看全文再定'], '未入图'])
    if c['未判定']: ws.append(['还没判定', c['未判定'], '未入图'])
    ws.append(['符合纳入标准', c['纳入'], P.get('criterion')])
    for x in ('行业', '年份', '分区', 'JCR', '未收录', '预警'):
        if k[x]: ws.append([f'按{x}去掉', k[x], '、'.join(sorted({v[1] for v in out.values() if v[0] == x}))])
    ws.append(['入图', c['纳入'] - len(out), None]); style(ws, [22, 10, 90], (3,)); ws.auto_filter.ref = None; wb.save(os.path.join(d, LIST))

    F, C, T = P['focus'], P['contribution'], P['research']; wb = openpyxl.Workbook(); w = wb.active; w.title = '逐篇标注'
    w.append(['编号', '题名', '年', '行业'] + [x['zh'] for x in F + C + T] + ['标注依据', 'DOI']); ids = sorted((i for i, p in P['papers'].items() if p['status'] == '纳入' and i not in out), key=num)
    for i in ids:
        p, r = P['papers'][i], R[i]
        w.append([i, r['Article Title'], r.get('Publication Year'), industry(p)] + [1 if x['key'] in p['focus'] else None for x in F] + [1 if x['key'] in p['contribution'] else None for x in C] + [1 if x['key'] == p['research'] else None for x in T] + [p.get('evidence') or p['reason'], r.get('DOI')])
    nf, nc, nt = len(F), len(C), len(T); m = 4 + nf + nc + nt; n = len(ids) + 1; style(w, [8, 58, 7, 20] + [10] * (m - 4) + [62, 30], (2, m + 1)); w.row_dimensions[1].height = 48
    for c, k in zip(w[1], ['233B50'] * 4 + ['336B87'] * nf + ['6B5B95'] * nc + ['796035'] * nt + ['233B50'] * 2): c.fill = PatternFill('solid', fgColor=k)
    t = wb.create_sheet('气泡计数'); t.append([P['facet_names']['focus']['zh']] + [x['zh'] for x in C + T] + ['本行论文数'])
    g = lambda c: f"逐篇标注!${L(c)}$2:${L(c)}${n}"; Q = range(nc + nt); e = nf + 1; s = e + 1
    for k, f in enumerate(F): t.append([f['zh']] + [f'=SUMPRODUCT({g(5 + k)}*{g(5 + nf + j)})' for j in Q] + [f'=SUM({g(5 + k)})'])
    t.append(['气泡合计'] + [f'=SUM({L(j + 2)}2:{L(j + 2)}{e})' for j in Q]); side = lambda j: (2, nc + 1) if j < nc else (nc + 2, nc + nt + 1)
    t.append(['占本侧比例'] + [f'=IFERROR({L(j + 2)}{s}/SUM(${L(side(j)[0])}${s}:${L(side(j)[1])}${s}),0)' for j in Q]); t.append(['论文数'] + [f'=SUM({g(5 + nf + j)})' for j in Q] + [f'=COUNTA(逐篇标注!$A$2:$A${n})'])
    style(t, [26] + [13] * (nc + nt + 1)); t.auto_filter.ref = None; t.freeze_panes = 'B2'
    for j in Q: t.cell(s + 1, j + 2).number_format = '0.00%'
    q = wb.create_sheet('分类定义'); q.append(['维度', '类别', 'English', '判定标准'])
    for k in ('focus', 'contribution', 'research'):
        for x in P[k]: q.append([P['facet_names'][k]['zh'], x['zh'], x['en'].replace('\n', ' '), x.get('def')])
    for x in ('每篇一个研究类型；关注点和贡献类型只在有明确依据时多选；同一篇在同一格只计一次', '百分比 = 该格篇数 ÷ 这一侧所有气泡之和，因此合计会大于论文数', P.get('coding_note') or '依据题名和摘要，单人标注，未经第二人复核'): q.append(['计数规则', None, None, x])
    style(q, [16, 24, 28, 80], (4,)); wb.save(os.path.join(d, CODE))

def build(d, a):
    P, R = check(d, a, True); inc = {i: p for i, p in P['papers'].items() if p['status'] == '纳入'}; out = {i: w for i, p in inc.items() if (w := why_out(P, p, R[i]))}
    P['_in'] = [p for i, p in inc.items() if i not in out]
    if not P['_in']: die('筛选后没有论文可画')
    src = collections.Counter(x for r in R.values() for x in str(r['检索来源']).split(', '))
    for q in P['queries']: q['_n'] = src[q['id']]
    p = old_path(d); wb = openpyxl.load_workbook(p); ws = wb.active
    c = {x.value: x.column for x in ws[1]}   # 按表头找列，旧版总表没有“判定依据”列
    if '判定依据' not in c: print('总表是旧版格式，没有“判定依据”列。重新运行 merge 和 build 就会加上。')
    for k in range(2, ws.max_row + 1):
        i = ws.cell(k, c['编号']).value; ws.cell(k, c['筛选结果']).value = status(P, i) + (f'，因{out[i][0]}去掉' if i in out else '')
        if '判定依据' in c: ws.cell(k, c['判定依据']).value = P['papers'].get(i, {}).get('reason')
    wb.save(p); tables(d, P, R, out); chart.draw(d, P, a.style.split(','), a.lang.split(','))
    x, y, n = chart.count(P); print(f'符合纳入标准 {len(inc)} 篇，筛选条件去掉 {len(out)} 篇 {dict(collections.Counter(v[0] for v in out.values()))}，入图 {n} 篇。左侧气泡合计 {sum(x.values())}，右侧 {sum(y.values())}')
    for f in P['focus']: print(' ', f['zh'], [x[f['key'], c['key']] for c in P['contribution']], '|', [y[f['key'], r['key']] for r in P['research']])

if __name__ == '__main__':
    for o in (sys.stdout, sys.stderr): getattr(o, 'reconfigure', lambda **k: 0)(encoding='utf-8', errors='replace')   # Windows 控制台默认不是 UTF-8
    A = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); A.add_argument('cmd', choices=['init', 'plan', 'openalex', 'journals', 'merge', 'dump', 'check', 'build']); A.add_argument('dir', nargs='?', default='.')
    A.add_argument('--todo', action='store_true'); A.add_argument('--ids'); A.add_argument('--start', type=int, default=1); A.add_argument('--n', type=int, default=40); A.add_argument('--style', default='A'); A.add_argument('--lang', default='en,zh'); A.add_argument('--max', type=int, default=200); A.add_argument('--from', dest='src')
    a = A.parse_args(); globals()[a.cmd](a.dir, a)
