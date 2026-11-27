# 批次对比：比较两个批次处理后的 04_最终结果
#   同月核对（same）：同一个月的两份数据（如手动导出 vs 脚本爬取），找数据差异
#   跨月对比（cross）：两个不同月份，看新出现 / 消失的商品和销量变化
#   商品按 父ASIN（为空时用 ASIN）对应；品牌组沿用品类配置里的「重点品牌」
#   输出：分析/批次对比/{批次对比|月份对比}_<A>_vs_<B>.xlsx + 同名 .json（网页预览）
import os, re, collections, datetime
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L
from . import paths as PT, config as C, pipeline as P, analysis as A

# 逐个比较的字段：(列名, 是否数值, 数字格式)
FIELDS = [('ASIN', False, None), ('品牌', False, None), ('小类目', False, None), ('月销量', True, '#,##0'),
          ('月销售额($)', True, '$#,##0'), ('价格($)', True, '$#,##0.00'), ('评分', True, '0.0'), ('评分数', True, '#,##0')]
ST_FILL = {'新增': 'E2EFDA', '缺失': 'FCE4D6', '增加': 'DDEBF7', '减少': 'FFF2CC', '销量不同': 'FFF2CC', '一致': None}
ST_COLOR = {'新增': '00804A', '缺失': 'C00000', '增加': '2F5597', '减少': 'BF8F00', '销量不同': 'BF8F00', '一致': '7F7F7F'}


# 两种模式下的文字
TEXT = {
    'same': {'title': '批次对比', 'a': '基准', 'b': '对比', 'only_a': '只在基准批次', 'only_b': '只在对比批次', 'diffs': '数据不同',
             'miss': '未抓到', 'miss_why': '{o}的原始数据里没有这个商品（ASIN 和父ASIN 都找不到）',
             'diffs_title': '两边都有、但字段数据不同的商品'},
    'cross': {'title': '月份对比', 'a': '前', 'b': '后', 'only_a': '消失的商品', 'only_b': '新出现的商品', 'diffs': '销量变化',
              'miss': '未上榜', 'miss_why': '{o}的原始数据里没有这个商品（可能下架、断货，或没被关键词搜到）',
              'diffs_title': '两个月都有的商品：销量 / 价格等变化'},
}


def month_of(b):
    m = re.match(r'(\d{4})[-.]?(\d{2})', b or '')
    return f'{m.group(1)}-{m.group(2)}' if m else None


def auto_mode(ba, bb):
    """批次名开头的月份相同（如 2025-03 与 2025-03_爬取）→ 同月核对，否则跨月对比"""
    ma, mb = month_of(ba), month_of(bb)
    return 'same' if ma and ma == mb else 'cross'


def key(r): return r.get('父ASIN') or r.get('ASIN')


def subcat(v):  # 有的小类目单元格里是多行（一个商品挂多个小类目），合成一行
    return ' / '.join(x.strip() for x in str(v).splitlines() if x.strip()) if v else ''


def num(v):
    try: return float(v)
    except (TypeError, ValueError): return None


def cmp_dir(cat): return PT.ensure(os.path.join(PT.report_dir(cat), '批次对比'))


def load_side(cat, b, cfg, lib):
    f = os.path.join(PT.out_dir(cat, b), f'04_最终结果_{b}.xlsx')
    if not os.path.exists(f): raise RuntimeError(f'批次「{b}」还没有导出结果（04），请先跑完这个批次')
    H, it = PT.read_sheet(f)
    final = {}
    for r in it:
        d = dict(zip(H, r))
        if d.get('ASIN'):
            d['品牌组'] = A.group_of(d.get('品牌')); d['小类目'] = subcat(d.get('小类目')); final[key(d)] = d
    _, merged = P.load_merged(cat, b)  # 去重后全部商品，用来解释「为什么另一边没有」
    groups = P.classify_rows(cat, merged, cfg, lib)
    judged = {key(x): x for g in groups.values() for x in g}
    H2, it2 = PT.read_sheet(os.path.join(PT.out_dir(cat, b), '01_汇总去重.xlsx'), '全部汇总(未去重)')
    ia, ip = H2.index('ASIN'), H2.index('父ASIN')
    raw = {r[ia]: r[ip] for r in it2 if r[ia]}
    return {'final': final, 'judged': judged, 'raw': raw}


def why_missing(x, other, label, T):
    """x 在一边的最终结果里，另一边 other（批次名 label）没有 → 原因"""
    k = key(x); j = other['judged'].get(k)
    if j: return '被筛掉', f'{label} 里有这个商品，但判定为「{j["判定"]}」：{j["原因"]}'
    p = other['raw'].get(x['ASIN'])
    if p and p != k:
        return '父体不同', f'{label} 里这个 ASIN 属于父体 {p}' + ('（该父体在最终结果里）' if p in other['final'] else '')
    return T['miss'], T['miss_why'].format(o=label + ' ')


def status_of(na, nb, ua, ub):
    if na == 0 and nb > 0: return '新增'
    if na > 0 and nb == 0: return '缺失'
    if nb > na: return '增加'
    if nb < na: return '减少'
    if round(ua) != round(ub): return '销量不同'
    return '一致'


def agg(rows):
    return {'n': len(rows), 'u': sum(num(r.get('月销量')) or 0 for r in rows),
            'rev': sum(num(r.get('月销售额($)')) or 0 for r in rows)}


def build(cat, ba, bb, cfg, mode='same'):
    A.configure(cfg); lib = C.load_lib(cat); T = TEXT[mode]
    print(f'  读取 {ba} ...', flush=True); sa = load_side(cat, ba, cfg, lib)
    print(f'  读取 {bb} ...', flush=True); sb = load_side(cat, bb, cfg, lib)
    fa, fb = sa['final'], sb['final']
    both = [k for k in fa if k in fb]
    only_a = [{**fa[k], '_类型': t, '_说明': s} for k in fa if k not in fb for t, s in [why_missing(fa[k], sb, bb, T)]]
    only_b = [{**fb[k], '_类型': t, '_说明': s} for k in fb if k not in fa for t, s in [why_missing(fb[k], sa, ba, T)]]
    for lst in (only_a, only_b): lst.sort(key=lambda r: (A.GROUPS.index(r['品牌组']), -(num(r.get('月销量')) or 0)))
    diffs = []
    for k in both:
        x, y = fa[k], fb[k]; ch = []
        for f, isnum, _ in FIELDS:
            u, v = x.get(f), y.get(f)
            if isnum:
                if (num(u) is None) != (num(v) is None) or (num(u) is not None and abs(num(u) - num(v)) > 1e-6): ch.append(f)
            elif (u or '') != (v or ''): ch.append(f)
        if ch: diffs.append({'a': x, 'b': y, 'fields': ch})
    diffs.sort(key=lambda d: (A.GROUPS.index(d['b']['品牌组']), -abs((num(d['b'].get('月销量')) or 0) - (num(d['a'].get('月销量')) or 0))))
    # 品牌组 × 小类目
    gsub = []
    for g in A.GROUPS + ['合计']:
        ra = [r for r in fa.values() if g == '合计' or r['品牌组'] == g]; rb = [r for r in fb.values() if g == '合计' or r['品牌组'] == g]
        subs = sorted({r.get('小类目') or '（空）' for r in ra + rb})
        lines = []
        for s in subs:
            xa = agg([r for r in ra if (r.get('小类目') or '（空）') == s]); xb = agg([r for r in rb if (r.get('小类目') or '（空）') == s])
            lines.append({'sub': s, 'a': xa, 'b': xb, 'st': status_of(xa['n'], xb['n'], xa['u'], xb['u'])})
        lines.sort(key=lambda l: -max(l['a']['u'], l['b']['u']))
        ta, tb = agg(ra), agg(rb)
        gsub.append({'g': g, 'a': ta, 'b': tb, 'st': status_of(ta['n'], tb['n'], ta['u'], tb['u']), 'subs': lines})
    # 品牌
    brands = collections.defaultdict(lambda: ([], []))
    for r in fa.values(): brands[r.get('品牌') or '（空）'][0].append(r)
    for r in fb.values(): brands[r.get('品牌') or '（空）'][1].append(r)
    blist = []
    for n, (ra, rb) in brands.items():
        xa, xb = agg(ra), agg(rb)
        blist.append({'brand': n, 'g': A.group_of(n), 'a': xa, 'b': xb, 'st': status_of(xa['n'], xb['n'], xa['u'], xb['u'])})
    blist.sort(key=lambda x: (A.GROUPS.index(x['g']), -max(x['a']['u'], x['b']['u'])))
    return {'ba': ba, 'bb': bb, 'mode': mode, 'T': T, 'fa': fa, 'fb': fb, 'both': both, 'only_a': only_a, 'only_b': only_b,
            'diffs': diffs, 'gsub': gsub, 'brands': blist}


def pct(a, b):
    return f'{(b / a - 1):+.1%}' if a else ('新增' if b else '—')


def insights(R):
    if R['mode'] == 'cross': return insights_cross(R)
    out = []
    for x in R['gsub']:
        if x['g'] == '其他': continue
        g, a, b = x['g'], x['a'], x['b']
        t = f'{g}：基准 {a["n"]} 款 / 对比 {b["n"]} 款，月销量 {a["u"]:,.0f} → {b["u"]:,.0f}'
        new = [l['sub'] for l in x['subs'] if l['st'] == '新增']; lost = [l['sub'] for l in x['subs'] if l['st'] == '缺失']
        if new: t += f'；新增小类目：{"、".join(new)}'
        if lost: t += f'；缺失小类目：{"、".join(lost)}'
        if not new and not lost and x['st'] == '一致': t += '；完全一致'
        out.append(t)
    for g in A.KEY:
        la = [r for r in R['only_a'] if r['品牌组'] == g]; lb = [r for r in R['only_b'] if r['品牌组'] == g]
        if la: out.append(f'{g} 有 {len(la)} 款只在基准批次：' + '；'.join(f'{r["ASIN"]}（{r["_类型"]}）' for r in la[:5]) + ('…' if len(la) > 5 else ''))
        if lb: out.append(f'{g} 有 {len(lb)} 款只在对比批次：' + '；'.join(f'{r["ASIN"]}（{r["_类型"]}）' for r in lb[:5]) + ('…' if len(lb) > 5 else ''))
    c = collections.Counter(r['_类型'] for r in R['only_a'])
    if c.get('未抓到'): out.append(f'基准批次有、对比批次原始数据里完全没有的商品 {c["未抓到"]} 款，可能是爬取关键词/月份没覆盖到，建议看「只在基准批次」表')
    return out


def insights_cross(R):
    ba, bb, out = R['ba'], R['bb'], []
    sales = lambda r: num(r.get('月销量')) or 0
    for x in R['gsub']:
        g, a, b = x['g'], x['a'], x['b']
        t = f'{g}：{a["n"]} 款 → {b["n"]} 款，月销量 {a["u"]:,.0f} → {b["u"]:,.0f}（{pct(a["u"], b["u"])}），月销售额 ${a["rev"]:,.0f} → ${b["rev"]:,.0f}（{pct(a["rev"], b["rev"])}）'
        if g != '合计':
            nb = [r for r in R['only_b'] if r['品牌组'] == g]; na = [r for r in R['only_a'] if r['品牌组'] == g]
            if nb: t += f'；新出现 {len(nb)} 款'
            if na: t += f'；消失 {len(na)} 款'
            new = [l['sub'] for l in x['subs'] if l['st'] == '新增']; lost = [l['sub'] for l in x['subs'] if l['st'] == '缺失']
            if new: t += f'；新增小类目：{"、".join(new)}'
            if lost: t += f'；小类目消失：{"、".join(lost)}'
        out.append(t)
    for g in A.KEY:
        ch = [(sales(d['b']) - sales(d['a']), d) for d in R['diffs'] if d['b']['品牌组'] == g]
        up = sorted([c for c in ch if c[0] > 0], key=lambda c: -c[0])[:3]; dn = sorted([c for c in ch if c[0] < 0], key=lambda c: c[0])[:3]
        if up: out.append(f'{g} 涨得最多：' + '；'.join(f'{d["b"]["ASIN"]} {sales(d["a"]):,.0f}→{sales(d["b"]):,.0f}（{c:+,.0f}）' for c, d in up))
        if dn: out.append(f'{g} 跌得最多：' + '；'.join(f'{d["b"]["ASIN"]} {sales(d["a"]):,.0f}→{sales(d["b"]):,.0f}（{c:+,.0f}）' for c, d in dn))
        lb = [r for r in R['only_b'] if r['品牌组'] == g]; la = [r for r in R['only_a'] if r['品牌组'] == g]
        if lb: out.append(f'{g} {bb} 新出现：' + '；'.join(f'{r["ASIN"]}（月销 {sales(r):,.0f}）' for r in lb[:5]) + ('…' if len(lb) > 5 else ''))
        if la: out.append(f'{g} {bb} 消失（{ba} 还在）：' + '；'.join(f'{r["ASIN"]}（{ba} 月销 {sales(r):,.0f}，{r["_类型"]}）' for r in la[:5]) + ('…' if len(la) > 5 else ''))
    return out


# ---------------- Excel ----------------
def _st(ws, r, c, st):
    A.cell(ws, r, c, st, bold=True, color=ST_COLOR[st], fill=ST_FILL[st])


def _img(ws, r, c, url):
    p = PT.path_of(url) if url else None
    if p and os.path.exists(p):
        im = XLImage(p); s = 70 / max(im.width, im.height); im.width, im.height = int(im.width * s), int(im.height * s)
        ws.add_image(im, f'{L(c)}{r}')


def sheet_overview(wb, R, sub):
    ws = wb.create_sheet('总览'); W = 9; T = R['T']; la, lb = (T['a'], T['b']) if R['mode'] == 'same' else (R['ba'], R['bb'])
    A.title(ws, f'{T["title"]}：{R["ba"]}（{T["a"]}） vs {R["bb"]}（{T["b"]}）', sub, W)
    r = A.section(ws, 4, W, '一、整体')
    ta, tb = agg(list(R['fa'].values())), agg(list(R['fb'].values()))
    for j, h in enumerate(['', la, lb, '差值'], 1): A.head(ws, r, j, h)
    r += 1
    for lab, x, y, f in (('最终保留款数', ta['n'], tb['n'], '#,##0'), ('月销量合计', ta['u'], tb['u'], '#,##0'), ('月销售额合计', ta['rev'], tb['rev'], '$#,##0')):
        A.cell(ws, r, 1, lab, bold=True, fill='F2F2F2'); A.cell(ws, r, 2, x, fmt=f); A.cell(ws, r, 3, y, fmt=f); A.signed(ws, r, 4, y - x, f); r += 1
    r += 1
    for j, h in enumerate(['两边都有', T['only_a'], T['only_b'], T['diffs']], 1): A.head(ws, r, j, h)
    r += 1
    for j, (v, col) in enumerate(((len(R['both']), '262626'), (len(R['only_a']), 'C00000'), (len(R['only_b']), '00804A'), (len(R['diffs']), 'BF8F00')), 1):
        A.cell(ws, r, j, v, bold=True, size=16, color=col, fmt='#,##0')
    ws.row_dimensions[r].height = 30; r += 2
    r = A.section(ws, r, W, '二、要点')
    for t in insights(R) or ['两个批次的最终结果完全一致 ✓']:
        A.merge(ws, r, 1, r, W, t, align='left', wrap=True, size=12); ws.row_dimensions[r].height = 36; r += 1
    r += 1
    r = A.section(ws, r, W, '三、品牌组')
    hs = ['品牌组', f'{la}款数', f'{lb}款数', '款数差', f'{la}月销量', f'{lb}月销量', '销量差', '状态', '小类目变化']
    for j, h in enumerate(hs, 1): A.head(ws, r, j, h)
    r += 1
    for x in R['gsub']:
        g = x['g']; fill = A.GFILL.get(g)
        A.cell(ws, r, 1, g, bold=True, color='FFFFFF', fill=A.GCOLOR[g])
        A.cell(ws, r, 2, x['a']['n'], fill=fill); A.cell(ws, r, 3, x['b']['n'], fill=fill); A.signed(ws, r, 4, x['b']['n'] - x['a']['n'], '+#,##0;-#,##0;0', fill=fill)
        A.cell(ws, r, 5, x['a']['u'], fmt='#,##0', fill=fill); A.cell(ws, r, 6, x['b']['u'], fmt='#,##0', fill=fill)
        A.signed(ws, r, 7, x['b']['u'] - x['a']['u'], '+#,##0;-#,##0;0', fill=fill); _st(ws, r, 8, x['st'])
        c = collections.Counter(l['st'] for l in x['subs'] if l['st'] != '一致')
        A.cell(ws, r, 9, '　'.join(f'{k}{v}' for k, v in c.items()) or '无变化', align='left', fill=fill)
        ws.row_dimensions[r].height = 26; r += 1
    A.widths(ws, [16, 14, 14, 12, 14, 14, 12, 12, 40]); ws.sheet_view.showGridLines = False


def sheet_gsub(wb, R, sub):
    T = R['T']; la, lb = (T['a'], T['b']) if R['mode'] == 'same' else (R['ba'], R['bb'])
    ws = wb.create_sheet('品牌组×小类目'); hs = ['品牌组', '小类目', f'{la}款数', f'{lb}款数', '款数差', f'{la}月销量', f'{lb}月销量', '销量差', f'{la}月销售额', f'{lb}月销售额', '状态']
    A.title(ws, '品牌组 × 小类目：哪些小类目新增 / 缺失 / 数量变化', sub, len(hs))
    A.merge(ws, 3, 1, 3, len(hs), f'状态：新增 = 只在 {R["bb"]} 出现的小类目；缺失 = 只在 {R["ba"]} 出现；增加/减少 = 款数变化；销量不同 = 款数相同但销量合计不同。',
            size=11, color='833C0B', fill='FCE4D6', align='left', wrap=True, border=False)
    ws.row_dimensions[3].height = 30
    r = 5
    for x in R['gsub']:
        g = x['g']
        for j, h in enumerate(hs, 1): A.head(ws, r, j, h, fill=A.GCOLOR[g])
        r += 1
        for l in x['subs']:
            fill = ST_FILL[l['st']]
            A.cell(ws, r, 1, g, bold=True, color=A.GCOLOR[g]); A.cell(ws, r, 2, l['sub'], align='left', bold=l['st'] != '一致', fill=fill)
            A.cell(ws, r, 3, l['a']['n']); A.cell(ws, r, 4, l['b']['n']); A.signed(ws, r, 5, l['b']['n'] - l['a']['n'], '+#,##0;-#,##0;0')
            A.cell(ws, r, 6, l['a']['u'], fmt='#,##0'); A.cell(ws, r, 7, l['b']['u'], fmt='#,##0'); A.signed(ws, r, 8, l['b']['u'] - l['a']['u'], '+#,##0;-#,##0;0')
            A.cell(ws, r, 9, l['a']['rev'], fmt='$#,##0'); A.cell(ws, r, 10, l['b']['rev'], fmt='$#,##0'); _st(ws, r, 11, l['st'])
            ws.row_dimensions[r].height = 24; r += 1
        A.cell(ws, r, 1, g, bold=True, fill='D9D9D9'); A.cell(ws, r, 2, '小计', bold=True, fill='D9D9D9')
        for j, (v, f) in enumerate(((x['a']['n'], '#,##0'), (x['b']['n'], '#,##0'), (x['b']['n'] - x['a']['n'], '+#,##0;-#,##0;0'), (x['a']['u'], '#,##0'), (x['b']['u'], '#,##0'),
                                    (x['b']['u'] - x['a']['u'], '+#,##0;-#,##0;0'), (x['a']['rev'], '$#,##0'), (x['b']['rev'], '$#,##0')), 3):
            A.cell(ws, r, j, v, bold=True, fmt=f, fill='D9D9D9')
        _st(ws, r, 11, x['st']); ws.row_dimensions[r].height = 26; r += 2
    A.widths(ws, [12, 34, 11, 11, 10, 13, 13, 12, 15, 15, 11]); ws.freeze_panes = 'C5'; ws.sheet_view.showGridLines = False


def sheet_brands(wb, R, sub):
    T = R['T']; la, lb = (T['a'], T['b']) if R['mode'] == 'same' else (R['ba'], R['bb'])
    ws = wb.create_sheet('品牌对比'); hs = ['品牌组', '品牌', f'{la}款数', f'{lb}款数', '款数差', f'{la}月销量', f'{lb}月销量', '销量差', '状态']
    A.title(ws, '品牌对比（所有品牌）', sub, len(hs)); r = 4
    for j, h in enumerate(hs, 1): A.head(ws, r, j, h)
    r += 1
    for x in R['brands']:
        fill = A.HL if x['g'] in A.KEY else None
        A.cell(ws, r, 1, x['g'], bold=True, color='FFFFFF', fill=A.GCOLOR[x['g']]); A.cell(ws, r, 2, x['brand'], align='left', fill=fill)
        A.cell(ws, r, 3, x['a']['n'], fill=fill); A.cell(ws, r, 4, x['b']['n'], fill=fill); A.signed(ws, r, 5, x['b']['n'] - x['a']['n'], '+#,##0;-#,##0;0', fill=fill)
        A.cell(ws, r, 6, x['a']['u'], fmt='#,##0', fill=fill); A.cell(ws, r, 7, x['b']['u'], fmt='#,##0', fill=fill)
        A.signed(ws, r, 8, x['b']['u'] - x['a']['u'], '+#,##0;-#,##0;0', fill=fill); _st(ws, r, 9, x['st'])
        ws.row_dimensions[r].height = 22; r += 1
    A.widths(ws, [12, 28, 11, 11, 10, 13, 13, 12, 11]); ws.freeze_panes = 'C5'
    ws.auto_filter.ref = f'A4:{L(len(hs))}{r - 1}'; ws.sheet_view.showGridLines = False


def sheet_only(wb, name, rows, sub, desc, color):
    ws = wb.create_sheet(name)
    cols = [('主图', 11), ('品牌组', 11), ('原因类型', 11), ('原因说明', 46), ('ASIN', 14), ('父ASIN', 14), ('品牌', 16), ('小类目', 26),
            ('月销量', 11), ('月销售额($)', 13), ('价格($)', 10), ('商品标题', 60)]
    A.title(ws, name, sub, len(cols))
    A.merge(ws, 3, 1, 3, len(cols), desc, size=11, color='833C0B', fill='FCE4D6', align='left', wrap=True, border=False)
    ws.row_dimensions[3].height = 34; r = 5
    for j, (h, w) in enumerate(cols, 1): A.head(ws, r, j, h, fill=color); ws.column_dimensions[L(j)].width = w
    r += 1
    if not rows: A.merge(ws, r, 1, r, len(cols), '没有 ✓', color='00804A'); return
    tc = {'未抓到': 'C00000', '未上榜': 'C00000', '被筛掉': 'BF8F00', '父体不同': '2F5597'}
    for x in rows:
        fill = A.HL if x['品牌组'] in A.KEY else None
        A.cell(ws, r, 1, None); _img(ws, r, 1, x.get('商品主图'))
        A.cell(ws, r, 2, x['品牌组'], bold=True, color='FFFFFF', fill=A.GCOLOR[x['品牌组']])
        A.cell(ws, r, 3, x['_类型'], bold=True, color=tc.get(x['_类型'], '262626'), fill=fill)
        A.cell(ws, r, 4, x['_说明'], align='left', wrap=True, size=11, fill=fill)
        for j, (k, f) in enumerate((('ASIN', None), ('父ASIN', None), ('品牌', None), ('小类目', None), ('月销量', '#,##0'), ('月销售额($)', '$#,##0'), ('价格($)', '$#,##0.00')), 5):
            c = A.cell(ws, r, j, x.get(k), fmt=f, fill=fill, align='left' if k in ('品牌', '小类目') else 'center', wrap=k == '小类目')
            if k == 'ASIN' and x.get(k): c.hyperlink = f'https://www.amazon.com/dp/{x[k]}'; c.font = Font(name=A.FONT, size=A.SZ, color='0563C1', underline='single')
        A.cell(ws, r, 12, x.get('商品标题'), align='left', wrap=True, size=10, fill=fill)
        ws.row_dimensions[r].height = 58; r += 1
    ws.freeze_panes = 'E6'; ws.auto_filter.ref = f'A5:{L(len(cols))}{r - 1}'; ws.sheet_view.showGridLines = False


def sheet_diffs(wb, R, sub):
    T = R['T']; la, lb = (T['a'], T['b']) if R['mode'] == 'same' else (R['ba'], R['bb'])
    ws = wb.create_sheet(T['diffs'])
    fs = [f for f, _, _ in FIELDS]
    W = 4 + len(fs) * 2
    A.title(ws, T['diffs_title'], sub, W)
    A.merge(ws, 3, 1, 3, W, '同一父体在两个批次里都保留了，但下列字段不同（黄底 = 不同）。ASIN 不同表示同父体保留了不同的子体（按月销量最高保留）。'
            + ('按销量变化幅度排序。' if R['mode'] == 'cross' else ''),
            size=11, color='833C0B', fill='FCE4D6', align='left', wrap=True, border=False)
    ws.row_dimensions[3].height = 30
    r = 5
    for j, h in enumerate(['主图', '品牌组', '父ASIN', '不同的字段'], 1): A.head(ws, r, j, h, r2=r + 1)
    for i, f in enumerate(fs):
        c = 5 + i * 2; A.head(ws, r, c, f, c2=c + 1); A.head(ws, r + 1, c, la, fill='7F7F7F'); A.head(ws, r + 1, c + 1, lb, fill='595959')
    r += 2
    if not R['diffs']: A.merge(ws, r, 1, r, W, '没有 ✓', color='00804A')
    for d in R['diffs']:
        a, b = d['a'], d['b']
        A.cell(ws, r, 1, None); _img(ws, r, 1, b.get('商品主图'))
        A.cell(ws, r, 2, b['品牌组'], bold=True, color='FFFFFF', fill=A.GCOLOR[b['品牌组']]); A.cell(ws, r, 3, key(b))
        A.cell(ws, r, 4, '、'.join(d['fields']), align='left', wrap=True, size=11, bold=True, color='BF8F00')
        for i, (f, isnum, fm) in enumerate(FIELDS):
            hl = A.HL if f in d['fields'] else None
            A.cell(ws, r, 5 + i * 2, a.get(f), fmt=fm, fill=hl, wrap=not isnum, size=11); A.cell(ws, r, 6 + i * 2, b.get(f), fmt=fm, fill=hl, wrap=not isnum, size=11, bold=bool(hl))
        ws.row_dimensions[r].height = 50; r += 1
    A.widths(ws, [11, 11, 14, 20] + [14, 14, 12, 12, 18, 18] + [11] * 10)
    ws.freeze_panes = 'E7'; ws.sheet_view.showGridLines = False


def run(cat, ba, bb, cfg, mode=None):
    mode = mode if mode in TEXT else auto_mode(ba, bb); T = TEXT[mode]
    print(f'  模式：{"同月核对" if mode == "same" else "跨月对比"}', flush=True)
    R = build(cat, ba, bb, cfg, mode)
    sub = f'{T["a"]}：{ba}　｜　{T["b"]}：{bb}　｜　按父ASIN对应　｜　生成时间：{datetime.datetime.now():%Y-%m-%d %H:%M}　｜　品牌组：{" / ".join(A.GROUPS)}'
    print(f'  生成：总览 / 品牌组×小类目 / 品牌对比 / {T["only_a"]} / {T["only_b"]} / {T["diffs"]} ...', flush=True)
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    sheet_overview(wb, R, sub); sheet_gsub(wb, R, sub); sheet_brands(wb, R, sub)
    m = T['miss']
    sheet_only(wb, T['only_a'], R['only_a'], sub, f'这些商品在 {ba} 的最终结果里，但不在 {bb} 的最终结果里。{m} = {bb} 原始数据里根本没有；被筛掉 = {bb} 里有但判为剔除/边界；父体不同 = 同一 ASIN 在 {bb} 里挂在别的父体下。', 'C00000')
    sheet_only(wb, T['only_b'], R['only_b'], sub, f'这些商品在 {bb} 的最终结果里，但不在 {ba} 的最终结果里（原因类型含义同上，方向相反）。', '00804A')
    sheet_diffs(wb, R, sub)
    for ws, c in zip(wb.worksheets, ['1F3864', '0E7C7B', '7030A0', 'C00000', '00804A', 'BF8F00']): ws.sheet_properties.tabColor = c
    p = os.path.join(cmp_dir(cat), PT.safe_name(f'{T["title"]}_{ba}_vs_{bb}') + '.xlsx')
    for i in range(3):
        try: wb.save(p); break
        except PermissionError:
            if i == 2: raise RuntimeError(f'文件被占用：{os.path.basename(p)}。请在 Excel 里关闭后重新生成。')
            import time; time.sleep(3)
    print('已生成：', p, flush=True)
    sl = lambda x: {'a': x.get('ASIN'), 'p': key(x), 'b': x.get('品牌') or '', 'g': x['品牌组'], 't': x.get('商品标题') or '', 'sub': x.get('小类目') or '',
                    's': num(x.get('月销量')), 'rev': num(x.get('月销售额($)')), 'pr': num(x.get('价格($)')),
                    'u': x.get('商品主图') or '', 'img': PT.img_name(x['商品主图']) if x.get('商品主图') else ''}
    la, lb = (T['a'], T['b']) if mode == 'same' else (ba, bb)
    summary = {'name': os.path.basename(p), 'mode': mode, 'labels': {**T, 'a': la, 'b': lb}, 'ba': ba, 'bb': bb, 'time': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'),
               'groups': A.GROUPS + ['合计'], 'colors': {g: A.GCOLOR[g] for g in A.GROUPS + ['合计']},
               'counts': {'a': len(R['fa']), 'b': len(R['fb']), 'both': len(R['both']), 'only_a': len(R['only_a']), 'only_b': len(R['only_b']), 'diffs': len(R['diffs'])},
               'insights': insights(R), 'gsub': R['gsub'],
               'only_a': [{**sl(x), 'type': x['_类型'], 'why': x['_说明']} for x in R['only_a']],
               'only_b': [{**sl(x), 'type': x['_类型'], 'why': x['_说明']} for x in R['only_b']],
               'diffs': [{**sl(d['b']), 'fields': d['fields'], 'va': {f: d['a'].get(f) for f in d['fields']}, 'vb': {f: d['b'].get(f) for f in d['fields']}} for d in R['diffs']]}
    P.jdump(summary, os.path.splitext(p)[0] + '.json')
    print(f'  两边都有 {len(R["both"])} · {T["only_a"]} {len(R["only_a"])} · {T["only_b"]} {len(R["only_b"])} · {T["diffs"]} {len(R["diffs"])}', flush=True)
    return p, summary
