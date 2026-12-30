"""期刊分区与预警。数据来自 GitHub 仓库 hitfyd/ShowJCR，用时下载，不随技能分发。"""
import os, re, csv, shutil, urllib.parse, urllib.request
REPO = 'https://raw.githubusercontent.com/hitfyd/ShowJCR/master/' + urllib.parse.quote('中科院分区表及JCR原始数据文件') + '/'
FILES = ['XR2026-UTF8.csv', 'FQBJCR2025-UTF8.csv', 'JCR2025-UTF8.csv'] + [f'GJQKYJMD{y}.csv' for y in (2020, 2021, 2023, 2024, 2025)]
HOME = os.path.expanduser('~/.cache/sms-literature-map')
COLS = ['新锐2026', '中科院2025', 'JCR2025', '影响因子2025', '预警记录']
ni = lambda s: re.sub(r'[^0-9X]', '', str(s or '').upper())
nn = lambda s: re.sub(r'[^A-Z0-9]', '', str(s or '').upper().replace('&', 'AND'))

def num(v):
    try: return float(v)
    except (TypeError, ValueError): return None

def fetch(src=None):
    os.makedirs(HOME, exist_ok=True)
    for f in FILES:
        p = os.path.join(HOME, f)
        if src: shutil.copy(os.path.join(src, f), p)
        else:
            try: b = urllib.request.urlopen(REPO + f, timeout=120).read()
            except Exception as e: raise SystemExit(f'错误：下载 {f} 失败（{e}）。可以手动下载 github.com/hitfyd/ShowJCR，再用 --from 指向“中科院分区表及JCR原始数据文件”文件夹。')
            if b.count(b'\n') < 3 or not (b.lstrip(b'\xef\xbb\xbf')).startswith(b'Journal'): raise SystemExit(f'错误：{f} 内容不对，仓库结构可能变了')
            open(p, 'wb').write(b)
    print('期刊数据已就绪：新锐分区 2026、中科院分区 2025、JCR 2025、国际预警名单 2020/2021/2023/2024/2025')
def ready(): return all(os.path.exists(os.path.join(HOME, f)) for f in FILES)

class Lookup:
    def __init__(s, P):
        R = lambda f: list(csv.DictReader(open(os.path.join(HOME, f), encoding='utf-8-sig'))); s.i, s.n = {}, {}
        s.alias = {nn(k): nn(v) for k, v in P.get('journal_alias', {}).items()}; s.extra = {ni(x) for x in P.get('warning_issn', [])} - {''}; s.w = {}
        for t, f, iss in (('xr', 'XR2026-UTF8.csv', lambda r: (r['ISSN'], r['EISSN'])), ('cas', 'FQBJCR2025-UTF8.csv', lambda r: r['ISSN/EISSN'].split('/')), ('jcr', 'JCR2025-UTF8.csv', lambda r: (r['ISSN'], r['EISSN']))):
            I, N = {}, {}
            for r in R(f):
                for x in iss(r):
                    if len(ni(x)) == 8: I.setdefault(ni(x), r)
                N.setdefault(nn(r['Journal']), r)
            s.i[t], s.n[t] = I, N
        # 预警名单只有刊名，先借三张表把刊名换成 ISSN，再按 ISSN 对，期刊写法不同也能认出
        for y in (2020, 2021, 2023, 2024, 2025):
            for r in R(f'GJQKYJMD{y}.csv'):
                v = list(r.values())
                if not (v[0] or '').strip(): continue
                ks = {('n', nn(v[0]))}
                for t in s.n:
                    j = s.n[t].get(nn(v[0]))
                    if j: ks |= {('i', ni(x)) for x in re.split('/', j.get('ISSN/EISSN') or f"{j.get('ISSN')}/{j.get('EISSN')}") if len(ni(x)) == 8}
                for k in ks: s.w.setdefault(k, {})[str(y)] = (v[1] or '').strip()
    def get(s, t, r):
        k = nn(r.get('Source Title')); a, b = ni(r.get('ISSN')), ni(r.get('eISSN'))
        return s.i[t].get(a) or s.i[t].get(b) or s.n[t].get(k) or s.n[t].get(s.alias.get(k))
    def __call__(s, r):
        x, c, j = (s.get(t, r) for t in ('xr', 'cas', 'jcr')); z = lambda v: (m[0] + '区') if (m := re.match(r'\s*[1-4]', v or '')) else None
        q = sorted(v for k, v in (j or {}).items() if k.startswith('IF Quartile') and re.fullmatch('Q[1-4]', v or '')); W = {}
        for k in (('n', nn(r.get('Source Title'))), ('i', ni(r.get('ISSN'))), ('i', ni(r.get('eISSN')))): W.update(s.w.get(k, {}))
        W = {y: W[y] for y in sorted(W)}
        if x and x.get('预警标记'): W['新锐2026'] = x['预警标记']
        if {ni(r.get('ISSN')), ni(r.get('eISSN'))} & s.extra: W['自备名单'] = '在列'
        return [z(x and x['大类新锐分区']) or '未收录', z(c and c['大类分区']) or '未收录', q[0] if q else '未收录', num((j or {}).get('IF(2025)')), '；'.join(f'{y} {v}' for y, v in W.items()) or None]
