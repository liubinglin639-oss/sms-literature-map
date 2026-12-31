"""检索式生成、OpenAlex 接口检索、各数据库导出表读取。"""
import os, re, csv, json, time, html, io, urllib.parse, urllib.request, urllib.error
import openpyxl

UT = 'UT (Unique WOS ID)'
BASE = ['Article Title', 'Authors', 'Source Title', 'Publication Year', 'Document Type', 'Author Keywords', 'Abstract', 'DOI', 'ISSN', 'eISSN', UT]
DB = {'wos': ('WOS', 'Web of Science'), 'openalex': ('OA', 'OpenAlex'), 'ieee': ('IE', 'IEEE Xplore'), 'scopus': ('SC', 'Scopus'), 'scholar': ('GS', 'Google Scholar'), 'cnki': ('CN', '中国知网'), 'other': ('X', '其他')}

# ================= 检索式生成
def q(t):
    t = t.strip().strip('"')
    return f'"{t}"' if re.search(r'[\s\-&/]', t) else t
def ors(ts):
    s = list(dict.fromkeys(q(t) for t in ts if t.strip())); return '(' + ' OR '.join(s) + ')'
REVIEW = ['review', 'survey', 'overview', 'systematic mapping', 'state of the art']

def split(obj):
    """只有一个行业时，把对象词按顺序每 4 个拆成一组，避免检索组太少。想自己分就把 objects 写成“行业/子类”。"""
    if len(obj) > 1: return obj
    k, v = next(iter(obj.items())) if obj else ('', [])
    if len(v) <= 4: return obj
    c = [v[i:i + 4] for i in range(0, len(v), 4)]
    if len(c[-1]) == 1: c[-2] += c.pop()
    return {f'{k} {i}': x for i, x in enumerate(c, 1)}

def groups(C):
    """概念表 -> [(名称, 类型, 参数)]。每个行业单独一组，再加五种跨行业的组。"""
    obj = split(C['objects']); allo = [t for v in obj.values() for t in v]; A, R, M = C.get('actions', []), C.get('results', []), C.get('methods', [])
    if not allo or not A: raise SystemExit('错误：concepts 里至少要有 objects 和 actions')
    g = [(f'行业 {k}', 'near', (v, A, 10, [])) for k, v in obj.items() if v] if len(obj) > 1 else []
    if R: g.append(('严格 对象+动作+结果', 'near', (allo, A, 10, R)))
    if M: g.append(('放宽 对象+动作+方法', 'near', (allo, A, 15, M)))
    if R: g.append(('结果词 不限动作', 'near', (allo, R, 10, [])))
    if not R and not M: g.append(('对象+动作', 'near', (allo, A, 10, [])))
    g += [('题名补检', 'title', (allo, A + R)), ('综述', 'review', (allo, A + R))]
    return g

def wos(kind, p, ex):
    if kind == 'near': s = f'TS=({ors(p[0])} NEAR/{p[2]} {ors(p[1])})' + (f' AND TS={ors(p[3])}' if p[3] else '')
    elif kind == 'title': s = f'TI={ors(p[0])} AND TI={ors(p[1])}'
    else: s = f'(TS=({ors(p[0])} NEAR/10 {ors(p[1])}) OR TI={ors(p[0])}) AND (DT=(Review) OR TI={ors(REVIEW)})'
    return s + (f' NOT TS={ors(ex)}' if ex else '')
def scopus(kind, p, ex):
    K = 'TITLE-ABS-KEY'
    if kind == 'near': s = f'{K}({ors(p[0])} W/{p[2]} {ors(p[1])})' + (f' AND {K}{ors(p[3])}' if p[3] else '')
    elif kind == 'title': s = f'TITLE{ors(p[0])} AND TITLE{ors(p[1])}'
    else: s = f'({K}({ors(p[0])} W/10 {ors(p[1])}) OR TITLE{ors(p[0])}) AND (DOCTYPE(re) OR TITLE{ors(REVIEW)})'
    return s + (f' AND NOT {K}{ors(ex)}' if ex else '')
def oat(ts):   # 通配符前的那个词至少 3 个字符，P&ID* 这类改成单复数两种写法
    o = []
    for t in ts: o += [t[:-1], t[:-1] + 's'] if t.endswith('*') and len(re.split(r'\W+', t[:-1])[-1]) < 3 else [t]
    return o
def openalex(kind, p, ex):   # 没有跨组的 NEAR，改为同时出现在题名或摘要
    p = [oat(x) if isinstance(x, list) else x for x in p]; ex = oat(ex)
    if kind == 'near': s = ' AND '.join(ors(x) for x in (p[0], p[1], p[3]) if x)
    elif kind == 'title': s = f'{ors(p[0])} AND {ors(p[1])}'
    else: s = f'{ors(p[0])} AND {ors(p[1])}'   # 综述词另外限定在题名里，见 plan
    return s + (f' NOT {ors(ex)}' if ex else '')
def openalex_groups(C):
    """OpenAlex 没有邻近检索：行业组也要求有结果词，不再单设严格、放宽、结果词三组，否则噪声太多。"""
    R = C.get('results', []); G = groups(C); near = [g for g in G if g[0].startswith('行业')]
    return [(n, k, (p[0], p[1], p[2], R)) for n, k, p in near] + [g for g in G if g[1] != 'near' or not near and g[0][:2] in ('严格', '对象')]
def ieee(C):
    """IEEE 每条最多 25 个词（短语按单词数算）、10 个通配符，所以拆成多条短的。"""
    words = lambda t: len(re.split(r'[\s\-]+', t.strip())); A, n, stars = [], 0, 0
    for t in C['actions']:
        if n + words(t) <= 9 and stars + t.count('*') <= 6: A.append(t); n += words(t); stars += t.count('*')
    out = []
    for k, v in C['objects'].items():
        cur, c = [], 0; parts = []
        for t in v:
            t = t.replace('*', '')   # IEEE 自动匹配词形变化
            if cur and c + words(t) > 25 - n: parts.append(cur); cur, c = [], 0
            cur.append(t); c += words(t)
        if cur: parts.append(cur)
        out += [(f'行业 {k}' + (f' {i}' if len(parts) > 1 else ''), f'{ors(x)} AND {ors(A)}') for i, x in enumerate(parts, 1)]
    return out

def plan(P):
    """生成检索式。已经搜过的不动，没搜过的自动检索式按新概念表重写。"""
    C = P['concepts']; ex = C.get('exclude', []); keep = [x for x in P['queries'] if not x.get('auto') or x.get('file') or x.get('files')]
    have = {(x.get('db'), x['query']) for x in keep}; used = {x['id'] for x in keep}; out = []
    for db in P.get('sources', ['wos']):
        if db in ('scholar', 'cnki', 'other'): continue
        if db == 'ieee': items = ieee(C)
        else: items = [(n, {'wos': wos, 'scopus': scopus, 'openalex': openalex}[db](k, p, ex)) for n, k, p in (openalex_groups(C) if db == 'openalex' else groups(C))]
        i = 0
        for n, s in items:
            if (db, s) in have: continue
            i += 1
            while f'{DB[db][0]}{i}' in used: i += 1
            used.add(f'{DB[db][0]}{i}'); out.append({'id': f'{DB[db][0]}{i}', 'db': db, 'name': n, 'query': s, 'auto': True, 'field': 'title' if n == '题名补检' else 'tiab', **({'title_query': ors(REVIEW)} if db == 'openalex' and n == '综述' else {}), 'hits': None, 'file': ''})
    P['queries'] = keep + out; return out

# ================= OpenAlex
def oa_key():
    p = os.path.expanduser('~/.config/sms-literature-map/openalex_key')
    return os.environ.get('OPENALEX_API_KEY') or (open(p).read().strip() if os.path.exists(p) else '')
def oa_get(params, tries=6):
    url = 'https://api.openalex.org/works?' + urllib.parse.urlencode(params)
    if len(url) > 8100: raise SystemExit('错误：检索式太长，超过 OpenAlex 网址上限。把 objects 按行业拆开，或删掉少用的词。')
    for i in range(tries):
        try: return json.load(urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': 'sms-literature-map'}), timeout=60))
        except urllib.error.HTTPError as e:
            m = e.read().decode('utf-8', 'replace')[:900]
            w = re.search(r'"retryAfter":\s*(\d+)', m); w = int(w[1]) if w else 3   # 当天额度用完时等待时间很长，直接报错
            if (e.code in (500, 502, 503) or e.code == 429 and w <= 30) and i < tries - 1: time.sleep(w + 1); continue
            raise SystemExit(f'错误：OpenAlex 返回 {e.code}：{m}')
        except urllib.error.URLError as e:
            if i == tries - 1: raise SystemExit(f'错误：连不上 OpenAlex（{e.reason}）。检查网络或代理。')
            time.sleep(2 * (i + 1))
def oa_row(w):
    inv = w.get('abstract_inverted_index') or {}; pos = sorted((i, t) for t, ix in inv.items() for i in ix); s = ((w.get('primary_location') or {}).get('source') or {}); iss = s.get('issn') or []
    return {'Article Title': html.unescape(re.sub(r'<[^>]+>', '', w.get('title') or '')), 'Authors': '; '.join(a['author'].get('display_name') or '' for a in w.get('authorships') or []),
            'Source Title': html.unescape(s.get('display_name') or (w.get('primary_location') or {}).get('raw_source_name') or ''), 'Publication Year': w.get('publication_year'), 'Document Type': w.get('type'),
            'Author Keywords': '; '.join(k['display_name'] for k in w.get('keywords') or []), 'Abstract': html.unescape(' '.join(t for _, t in pos)), 'DOI': (w.get('doi') or '').replace('https://doi.org/', ''),
            'ISSN': iss[0] if iss else '', 'eISSN': iss[1] if len(iss) > 1 else '', '记录编号': w['id'].rsplit('/', 1)[-1]}
def oa_search(x, cap, years=None):
    key = oa_key(); f = 'search.title.exact' if x.get('field') == 'title' else 'search.title_and_abstract.exact'
    pr = {f: x['query'], 'per_page': 100, 'select': 'id,doi,title,publication_year,type,primary_location,authorships,abstract_inverted_index,keywords'}
    if x.get('title_query'): pr['search.title.exact'] = x['title_query']
    if key: pr.update(api_key=key, cursor='*')
    if years and any(years): pr['filter'] = f"publication_year:{years[0] or ''}-{years[1] or ''}"
    got, total, skip = [], None, {'software', 'dataset', 'paratext', 'peer-review', 'erratum', 'retraction', 'supplementary-materials'}
    while True:
        d = oa_get(pr); total = d['meta']['count']; got += [oa_row(w) for w in d['results'] if w.get('type') not in skip]; nx = d['meta'].get('next_cursor')
        if not key or not nx or not d['results'] or len(got) >= cap: break
        pr['cursor'] = nx; time.sleep(1.1)
    return total, got[:cap]

# ================= 读导出表
ALIAS = {'Article Title': 'article title|document title|title|ti|题名|标题|篇名|论文题目', 'Authors': 'authors|author|author full names|au|作者', 'Source Title': 'source title|publication title|source|journal|so|来源|刊名|期刊|文献来源',
         'Publication Year': 'publication year|year|py|年|年份|发表年', 'Document Type': 'document type|type|dt|文献类型', 'Author Keywords': 'author keywords|keywords|de|关键词', 'Abstract': 'abstract|ab|摘要',
         'DOI': 'doi|di', 'ISSN': 'issn|sn', 'eISSN': 'eissn|ei', UT: UT.lower() + '|ut', '记录编号': '记录编号|accession number|eid'}
AL = {a: k for k, v in ALIAS.items() for a in v.split('|')}
def table(data, path):
    h = [str(x or '').strip().lstrip('\ufeff') for x in data[0]]
    if UT in h: return h, [dict(zip(h, r)) for r in data[1:] if any(r)], 'wos'
    m = {}
    for i, x in enumerate(h):
        k = AL.get(x.lower())
        if k and k not in m: m[k] = i
    if 'Article Title' not in m: raise SystemExit(f'错误：{os.path.basename(path)} 里找不到题名列。表头是：{h[:12]}')
    return None, [{k: (r[i] if i < len(r) else '') for k, i in m.items()} for r in data[1:] if any(r)], None
def text_of(path):
    b = open(path, 'rb').read()
    for e in ('utf-8-sig', 'utf-16', 'gb18030'):
        if e == 'utf-16' and b[:2] not in (b'\xff\xfe', b'\xfe\xff'): continue
        try: return b.decode(e)
        except UnicodeDecodeError: pass
    return b.decode('utf-8', 'replace')
def add(r, k, v, multi=False):
    v = v.strip()
    if v: r[k] = f'{r[k]}; {v}' if multi and r.get(k) else r.get(k) or v
RIS = {'TI': 'Article Title', 'T1': 'Article Title', 'AU': 'Authors', 'A1': 'Authors', 'JO': 'Source Title', 'JF': 'Source Title', 'T2': 'Source Title', 'PY': 'Publication Year', 'Y1': 'Publication Year', 'AB': 'Abstract', 'N2': 'Abstract', 'KW': 'Author Keywords', 'DO': 'DOI', 'SN': 'ISSN', 'TY': 'Document Type'}
ENW = {'T': 'Article Title', 'A': 'Authors', 'J': 'Source Title', 'B': 'Source Title', 'D': 'Publication Year', 'X': 'Abstract', 'K': 'Author Keywords', 'R': 'DOI', '@': 'ISSN', '0': 'Document Type'}
def tagged(t, pat, M, start):
    out, r, last = [], {}, None
    for l in t.splitlines():
        m = re.match(pat, l)
        if m:
            tag, v = m[1], m[2]
            if tag == start and r.get('Article Title'): out.append(r); r = {}
            last = M.get(tag)
            if last: add(r, last, v, last in ('Authors', 'Author Keywords'))
        elif last in ('Abstract', 'Article Title') and l.strip(): r[last] = f'{r.get(last, "")} {l.strip()}'.strip()
    return out + ([r] if r.get('Article Title') else [])
def bib(t):
    out = []
    for m in re.finditer(r'@(\w+)\s*\{\s*[^,]*,', t):
        i, r = m.end(), {'Document Type': m[1]}
        while True:
            f = re.compile(r'[\s,]*([\w\-]+)\s*=\s*').match(t, i)
            if not f: break
            i = f.end()
            if t[i:i + 1] in '{"':
                c, d, j = t[i], 1, i + 1
                while j < len(t) and d:
                    if c == '{': d += {'{': 1, '}': -1}.get(t[j], 0)
                    elif t[j] == '"': d = 0
                    j += 1
                v = t[i + 1:j - 1]; i = j
            else: e = re.compile(r'[^,}\s]*').match(t, i); v = e[0]; i = e.end()
            k = {'title': 'Article Title', 'author': 'Authors', 'journal': 'Source Title', 'booktitle': 'Source Title', 'year': 'Publication Year', 'abstract': 'Abstract', 'keywords': 'Author Keywords', 'doi': 'DOI', 'issn': 'ISSN'}.get(f[1].lower())
            if k: add(r, k, re.sub(r'\s+', ' ', v.replace('{', '').replace('}', '')))
        if r.get('Article Title'): out.append(r)
    return out
def read(path):
    """返回 (WoS 原表头或 None, 记录列表)。字段统一成 WoS 的列名。"""
    e = os.path.splitext(path)[1].lower()
    if e == '.xls':
        import xlrd
        s = xlrd.open_workbook(path).sheet_by_index(0); h, R, _ = table([s.row_values(i) for i in range(s.nrows)], path)
    elif e == '.xlsx': h, R, _ = table([list(r) for r in openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)], path)
    else:
        t = text_of(path); h = None
        if e == '.bib' or re.match(r'\s*@\w+\s*\{', t): R = bib(t)
        elif re.search(r'^TY  - ', t, re.M): R = tagged(t, r'^([A-Z][A-Z0-9])  -\s?(.*)$', RIS, 'TY')
        elif re.search(r'^%0 ', t, re.M): R = tagged(t, r'^%(\S)\s+(.*)$', ENW, '0')
        else: h, R, _ = table(list(csv.reader(io.StringIO(t), delimiter='\t' if '\t' in t.split('\n', 1)[0] else ',')), path)
    out = []
    for r in R:
        if not str(r.get('Article Title') or '').strip(): continue
        d = re.search(r'10\.\d{4,9}/\S+', str(r.get('DOI') or '')); y = re.search(r'(19|20)\d\d', str(r.get('Publication Year') or ''))
        
        if not h: r['DOI'] = d[0].rstrip('.;,') if d else ''
        r['Publication Year'] = int(y[0]) if y else None
        if not h:
            iss = re.findall(r'\d{4}-?\d{3}[\dXx]', str(r.get('ISSN') or '')); r['ISSN'] = iss[0] if iss else ''; r['eISSN'] = r.get('eISSN') or (iss[1] if len(iss) > 1 else '')
        out.append(r)
    return h, out
def save_xlsx(path, R):
    w = openpyxl.Workbook(); s = w.active; H = BASE[:-1] + ['记录编号']; s.append(H)
    for r in R: s.append([re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', v)[:32000] if isinstance(v := r.get(k), str) else v for k in H])
    s.freeze_panes = 'A2'; w.save(path)
