# 竞品分析：读取各批次 04_最终结果，按品类配置里的「重点品牌」分组（其余归为 其他），输出逐月对比的分析报表
#   python analysis.py [批次1 批次2 ...]   不传参数 = 数据文件夹里所有已有 04 结果的批次（按名称排序）
import os, re, sys, glob, datetime, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import PieChart, BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import DataBarRule, ColorScaleRule
from .paths import path_of
from . import paths as PT

# 以下由 configure(cfg) 按品类配置设置
GROUPS, KEY, MATCH, GCOLOR, GFILL, BANDS, CATNAME = ['其他'], [], [], {}, {}, [], ''
PALETTE = ['1F4E78', '0E7C7B', '7030A0', 'C65911', '2F5597', '548235', 'BF8F00', 'C00000']


def tint(hx, k=0.82):
    rgb = [int(hx[i:i + 2], 16) for i in (0, 2, 4)]
    return ''.join(f'{int(c + (255 - c) * k):02X}' for c in rgb)


def sheet_name(s):
    return re.sub(r'[\\/:*?\[\]]', '_', s)[:31]


def configure(cfg):
    global GROUPS, KEY, MATCH, GCOLOR, GFILL, BANDS, CATNAME
    a = cfg.get('分析', {}); kb = [x for x in a.get('重点品牌', []) if x.get('名称')]
    KEY = [x['名称'] for x in kb]; GROUPS = KEY + ['其他']
    MATCH = [(x['名称'], [w.strip().lower() for w in (x.get('匹配词') or [x['名称']]) if w.strip()]) for x in kb]
    GCOLOR = {x['名称']: (x.get('颜色') or PALETTE[i % len(PALETTE)]).lstrip('#').upper() for i, x in enumerate(kb)}
    GCOLOR.update({'其他': '7F7F7F', '合计': '262626'})
    GFILL = {g: tint(c) for g, c in GCOLOR.items()}; GFILL.update({'其他': 'EDEDED', '合计': 'D9D9D9'})
    cuts = sorted(float(x) for x in (a.get('价格段') or [15, 25, 40, 60, 100]))
    fm = lambda v: f'{v:g}'
    BANDS = [(0, cuts[0], f'<${fm(cuts[0])}')] + [(cuts[i], cuts[i + 1], f'${fm(cuts[i])}-{fm(cuts[i + 1])}') for i in range(len(cuts) - 1)] \
        + [(cuts[-1], 1e12, f'≥${fm(cuts[-1])}')]
    CATNAME = cfg.get('名称', '') + (f'（{cfg["描述"]}）' if cfg.get('描述') else '')
FONT = '微软雅黑'
SZ = 12  # 正文字号
HL = 'FFF2CC'  # 重点高亮底色
UP, DOWN = '00804A', 'C00000'
thin = Side(style='thin', color='BFBFBF')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def num(v):
    try: return float(v)
    except (TypeError, ValueError): return None


def group_of(brand):
    b = (brand or '').lower()
    for g, ws in MATCH:
        if any(w in b for w in ws): return g
    return '其他'


YEARS = {'multi': False}   # 所选月份跨年时，月份简称带上年份（如 24年11月），避免 2024-11 和 2025-11 都叫「11月」


def short(m):
    x = re.fullmatch(r'(\d{4})-(\d{2})', m)
    if not x: return m
    return f'{x.group(1)[2:]}年{int(x.group(2))}月' if YEARS['multi'] else f'{int(x.group(2))}月'


# ---------------- 数据 ----------------
def load_batch(batch):
    bn = os.path.basename(os.path.normpath(batch))
    f = os.path.join(batch, 'output', f'04_最终结果_{bn}.xlsx')
    H, it = PT.read_sheet(f)
    rows = []
    for r in it:
        d = dict(zip(H, r))
        if not d.get('ASIN'): continue
        d['品牌组'] = group_of(d['品牌']); d['月份'] = bn
        d['_销量'] = num(d['月销量']) or 0
        d['_销量缺失'] = num(d['月销量']) is None
        d['_销售额'] = num(d.get('父体销售额校正($)')) or num(d['月销售额($)']) or 0  # 有父体校正值时优先用
        d['_价格'] = num(d['价格($)']); d['_评分'] = num(d['评分']); d['_评分数'] = num(d['评分数']) or 0
        d['_天数'] = num(d['上架天数']); d['_子体数'] = int(num(d.get('同父体子体数(本批)')) or 1)
        rows.append(d)
    return bn, rows


def load_raw(batch):
    """去重前的全部原始行：ASIN -> 父ASIN"""
    H, it = PT.read_sheet(os.path.join(batch, 'output', '01_汇总去重.xlsx'), '全部汇总(未去重)')
    ia, ip = H.index('ASIN'), H.index('父ASIN')
    return {r[ia]: r[ip] for r in it if r[ia]}


def agg(rows, total_units, total_rev):
    n = len(rows); u = sum(r['_销量'] for r in rows); rev = sum(r['_销售额'] for r in rows)
    prices = [r['_价格'] for r in rows if r['_价格']]; rates = [r['_评分'] for r in rows if r['_评分']]
    days = [r['_天数'] for r in rows if r['_天数'] is not None]
    srt = sorted(rows, key=lambda r: -r['_销售额']); top = srt[0] if srt else None
    return {'ASIN数': n, '月销量': u, '销量份额': u / total_units if total_units else 0,
            '月销售额': rev, '销售额份额': rev / total_rev if total_rev else 0,
            '均价': sum(prices) / len(prices) if prices else None, '成交均价': rev / u if u else None,
            '最低价': min(prices) if prices else None, '最高价': max(prices) if prices else None,
            '平均评分': sum(rates) / len(rates) if rates else None, '评分数合计': sum(r['_评分数'] for r in rows),
            '平均上架天数': sum(days) / len(days) if days else None,
            '新品数(≤180天)': sum(1 for d in days if d <= 180),
            '单品平均月销': u / n if n else None, 'top': top,
            'Top1占比': top['_销售额'] / rev if top and rev else None,
            'Top3集中度': sum(r['_销售额'] for r in srt[:3]) / rev if rev else None}


def summarize(rows):
    tu = sum(r['_销量'] for r in rows); tr = sum(r['_销售额'] for r in rows)
    s = {g: agg([r for r in rows if r['品牌组'] == g], tu, tr) for g in GROUPS}
    s['合计'] = agg(rows, tu, tr)
    return s


def growth(a, b):
    return (a / b - 1) if (a is not None and b) else None


# ---------------- 样式工具 ----------------
def cell(ws, r, c, v=None, bold=False, color='262626', fill=None, size=SZ, fmt=None, align='center', wrap=False, border=True):
    x = ws.cell(r, c); x.value = v
    x.font = Font(name=FONT, bold=bold, color=color, size=size)
    x.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    if fill: x.fill = PatternFill('solid', fgColor=fill)
    if fmt: x.number_format = fmt
    if border: x.border = BOX
    return x


def merge(ws, r1, c1, r2, c2, v=None, **kw):
    for rr in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell(ws, rr, cc, None, fill=kw.get('fill'), border=kw.get('border', True))
    x = cell(ws, r1, c1, v, **kw)
    if (r1, c1) != (r2, c2): ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    return x


def head(ws, r, c, v, fill='404040', color='FFFFFF', r2=None, c2=None):
    return merge(ws, r, c, r2 or r, c2 or c, v, bold=True, color=color, fill=fill, wrap=True)


def na(ws, r, c, text='—', c2=None):
    return merge(ws, r, c, r, c2 or c, text, color='A6A6A6', fill='F7F7F7', size=SZ - 1)


def signed(ws, r, c, v, fmt, bold=True, fill=None):
    x = cell(ws, r, c, v, bold=bold, fmt=fmt, fill=fill)
    if v is not None: x.font = Font(name=FONT, bold=bold, size=SZ, color=DOWN if v < 0 else UP)
    return x


def title(ws, text, sub, width):
    merge(ws, 1, 1, 1, width, text, bold=True, size=20, color='FFFFFF', fill='1F3864', border=False)
    ws.row_dimensions[1].height = 42
    merge(ws, 2, 1, 2, width, sub, size=11, color='595959', fill='F2F2F2', align='left', border=False)
    ws.row_dimensions[2].height = 24


def section(ws, r, width, text):
    merge(ws, r, 1, r, width, text, bold=True, size=15, color='1F3864', align='left', border=False)
    ws.row_dimensions[r].height = 30
    return r + 1


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1): ws.column_dimensions[L(i)].width = w


FMT = {'ASIN数': '#,##0', '月销量': '#,##0', '销量份额': '0.0%', '月销售额': '$#,##0', '销售额份额': '0.0%',
       '均价': '$#,##0.00', '成交均价': '$#,##0.00', '平均评分': '0.00', '评分数合计': '#,##0',
       '平均上架天数': '#,##0', '新品数(≤180天)': '#,##0', '单品平均月销': '#,##0', 'Top1占比': '0.0%',
       'Top3集中度': '0.0%', '环比': '+0.0%;-0.0%;0.0%', 'pp': '+0.0"pp";-0.0"pp";0.0"pp"'}
KEYMET = {'月销售额', '销售额份额'}  # 重点指标：加粗放大 + 品牌色


def color_points(series):
    from openpyxl.chart.series import DataPoint
    for i, g in enumerate(GROUPS):
        pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = GCOLOR[g]
        pt.graphicalProperties.line.solidFill = 'FFFFFF'; series.dPt.append(pt)


def style_series(ch, line=False):
    for sr, g in zip(ch.series, GROUPS):
        if line:
            sr.graphicalProperties.line.solidFill = GCOLOR[g]; sr.graphicalProperties.line.width = 32000; sr.smooth = False
            sr.marker.symbol = 'circle'; sr.marker.size = 8
            sr.marker.graphicalProperties.solidFill = GCOLOR[g]; sr.marker.graphicalProperties.line.solidFill = GCOLOR[g]
        else:
            sr.graphicalProperties.solidFill = GCOLOR[g]; sr.graphicalProperties.line.solidFill = 'FFFFFF'
    ch.x_axis.delete = False; ch.y_axis.delete = False


# ---------------- 总览 ----------------
def insights(months, data):
    first, last = months[0], months[-1]
    S = {m: data[m]['sum'] for m in months}
    tl = [S[m]['合计']['月销售额'] for m in months]
    out = []
    t = '品类规模：月销售额 ' + ' → '.join(f'{short(m)} ${S[m]["合计"]["月销售额"]:,.0f}' for m in months)
    if len(months) > 1:
        t += f'；{short(last)} 较 {short(months[-2])} {growth(tl[-1], tl[-2]):+.1%}，较 {short(first)} {growth(tl[-1], tl[0]):+.1%}'
    out.append(t)
    for g in GROUPS:
        sh = ' → '.join(f'{S[m][g]["销售额份额"]:.1%}' for m in months)
        rv = ' → '.join(f'${S[m][g]["月销售额"]:,.0f}' for m in months)
        top = S[last][g]['top']
        t = f'{g}：销售额份额 {sh}；月销售额 {rv}；款数 ' + ' → '.join(str(S[m][g]['ASIN数']) for m in months)
        if top:
            sh1 = S[last][g]['Top1占比']
            t += f'；{short(last)} 销冠 {top["ASIN"]}（月销 {top["_销量"]:,.0f}，${top["_销售额"]:,.0f}' + (f'，占组内 {sh1:.0%}' if sh1 is not None else '') + '）'
        out.append(t)
    for m in months:
        for x in data[m]['rows']:
            if x['品牌组'] in KEY and x['_子体数'] > 1 and x['_销售额'] >= 0.3 * (S[m][x['品牌组']]['月销售额'] or 1):
                out.append(f'注意：{short(m)} {x["品牌组"]} 的 {x["ASIN"]} 为合并父体（本批 {x["_子体数"]} 个子体，月销量是整个父体的合计），'
                           f'款数变少是父体合并造成的，对比请看销量/销售额')
    return out


def sheet_overview(wb, months, data, sub, gaps=()):
    ws = wb.create_sheet('总览'); W = 12
    title(ws, f'{CATNAME} 竞品分析 · 总览', sub, W)
    r = 3
    if gaps:
        by = collections.defaultdict(list)
        for g in gaps: by[g['缺失月份']].append(g)
        msg = '；'.join(f"{short(m)} 缺 {len(v)} 款前月在售商品（" + '、'.join(f"{k} {n}款" for k, n in collections.Counter(x['品牌组'] for x in v).items())
                       + f"，前月合计 ${sum(x['最近月销售额'] for x in v):,.0f}）" for m, v in by.items())
        merge(ws, r, 1, r, W, f'⚠ 数据覆盖提醒：{msg}。详见「数据覆盖检查」', size=11, color='9C0006', fill='FFC7CE',
              align='left', border=False, wrap=True)
        ws.row_dimensions[r].height = 40; r += 1
    r += 1
    # 核心结论
    r = section(ws, r, W, '★ 核心结论')
    for t in insights(months, data):
        merge(ws, r, 1, r, W, t, size=SZ, color='262626', fill=HL, align='left', wrap=True, border=False)
        ws.row_dimensions[r].height = 22 * max(1, -(-len(t) // 95)); r += 1
    r += 1
    # 月度核心指标卡
    r = section(ws, r, W, '一、每月核心指标')
    hs = ['月份', '商品数', '总月销量', '总月销售额', '销售额环比', '成交均价'] + [f'{g} 份额' for g in GROUPS] + (['重点品牌合计份额'] if len(KEY) > 1 else [])
    for j, k in enumerate(hs, 1): head(ws, r, j, k)
    ws.row_dimensions[r].height = 30; r += 1
    for i, m in enumerate(months):
        s = data[m]['sum']; t = s['合计']
        cell(ws, r, 1, m, bold=True, size=14, fill='F2F2F2')
        cell(ws, r, 2, t['ASIN数'], size=14, fmt='#,##0')
        cell(ws, r, 3, t['月销量'], size=14, fmt='#,##0')
        cell(ws, r, 4, t['月销售额'], bold=True, size=16, color='C00000', fmt='$#,##0', fill=HL)
        if i: signed(ws, r, 5, growth(t['月销售额'], data[months[i - 1]]['sum']['合计']['月销售额']), FMT['环比'])
        else: na(ws, r, 5)
        cell(ws, r, 6, t['成交均价'], size=14, fmt='$#,##0.00')
        for j, g in enumerate(GROUPS, 7):
            cell(ws, r, j, s[g]['销售额份额'], bold=True, size=16 if g in KEY else 14, color=GCOLOR[g], fmt='0.0%', fill=GFILL[g])
        if len(KEY) > 1: cell(ws, r, 7 + len(GROUPS), sum(s[g]['销售额份额'] for g in KEY), bold=True, size=14, fmt='0.0%')
        ws.row_dimensions[r].height = 34; r += 1
    r += 1
    # 品牌组汇总（每月）
    r = section(ws, r, W, '二、品牌组汇总（每月）')
    cols = ['ASIN数', '月销量', '销量份额', '月销售额', '销售额份额', '成交均价', '均价', '平均评分', '新品数(≤180天)', '单品平均月销']
    head(ws, r, 1, '月份'); head(ws, r, 2, '品牌组')
    for j, k in enumerate(cols, 3): head(ws, r, j, k)
    ws.row_dimensions[r].height = 34; r += 1
    for m in months:
        s = data[m]['sum']; start = r
        for g in GROUPS + ['合计']:
            tot = g == '合计'
            cell(ws, r, 2, g, bold=True, color='FFFFFF', fill=GCOLOR[g])
            for j, k in enumerate(cols, 3):
                key = k in KEYMET and not tot
                cell(ws, r, j, s[g][k], bold=tot or key, size=SZ + 1 if key else SZ,
                     color=GCOLOR[g] if key else '262626', fill=GFILL[g] if (tot or key) else None, fmt=FMT[k])
            ws.row_dimensions[r].height = 26; r += 1
        merge(ws, start, 1, r - 1, 1, m, bold=True, size=13, fill='F2F2F2')
    r += 1
    # 销冠（每月）
    r = section(ws, r, W, '三、各组销冠商品（每月）')
    for c, k in ((1, '月份'), (2, '品牌组'), (3, 'ASIN')): head(ws, r, c, k)
    head(ws, r, 4, '商品标题', c2=8)
    for c, k in ((9, '月销量'), (10, '月销售额'), (11, '价格'), (12, '占组内销售额')): head(ws, r, c, k)
    ws.row_dimensions[r].height = 30; r += 1
    for m in months:
        s = data[m]['sum']; start = r
        for g in GROUPS:
            top = s[g]['top']
            if not top: continue
            cell(ws, r, 2, g, bold=True, color='FFFFFF', fill=GCOLOR[g]); cell(ws, r, 3, top['ASIN'])
            merge(ws, r, 4, r, 8, (top['商品标题'] or '')[:90], align='left', wrap=True, size=SZ - 1)
            cell(ws, r, 9, top['_销量'], fmt='#,##0', bold=True)
            cell(ws, r, 10, top['_销售额'], fmt='$#,##0', bold=True, color='C00000')
            cell(ws, r, 11, top['_价格'], fmt='$#,##0.00'); cell(ws, r, 12, s[g]['Top1占比'], fmt='0.0%')
            ws.row_dimensions[r].height = 36; r += 1
        merge(ws, start, 1, r - 1, 1, m, bold=True, size=13, fill='F2F2F2')
    r += 1
    # 图表
    r = section(ws, r, W, '四、图表')
    base = r
    head(ws, r, 1, '月份', fill='D9E1F2', color='262626')
    for j, g in enumerate(GROUPS, 2): head(ws, r, j, f'{g} 销售额', fill='D9E1F2', color='262626')
    for j, g in enumerate(GROUPS, 5): head(ws, r, j, f'{g} 份额', fill='D9E1F2', color='262626')
    for i, m in enumerate(months, 1):
        cell(ws, r + i, 1, m)
        for j, g in enumerate(GROUPS, 2): cell(ws, r + i, j, data[m]['sum'][g]['月销售额'], fmt='$#,##0')
        for j, g in enumerate(GROUPS, 5): cell(ws, r + i, j, data[m]['sum'][g]['销售额份额'], fmt='0.0%')
    n = len(months); r += n + 2
    bar = BarChart(); bar.type = 'col'; bar.grouping = 'stacked'; bar.overlap = 100
    bar.title = '各月销售额（按品牌组堆叠）'; bar.height, bar.width = 9, 15
    bar.add_data(Reference(ws, min_col=2, max_col=4, min_row=base, max_row=base + n), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=1, min_row=base + 1, max_row=base + n))
    style_series(bar); bar.y_axis.numFmt = '$#,##0'; bar.y_axis.majorGridlines = None
    ws.add_chart(bar, f'A{r}')
    if n > 1:
        ln = LineChart(); ln.title = '销售额份额趋势'; ln.height, ln.width = 9, 15
        ln.add_data(Reference(ws, min_col=5, max_col=7, min_row=base, max_row=base + n), titles_from_data=True)
        ln.set_categories(Reference(ws, min_col=1, min_row=base + 1, max_row=base + n))
        style_series(ln, line=True); ln.y_axis.numFmt = '0%'
        ws.add_chart(ln, f'G{r}')
    widths(ws, [14, 13, 16, 18, 14, 14, 14, 14, 14, 14, 14, 15])
    ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90


# ---------------- 月度对比 ----------------
def sheet_monthly(wb, months, data, sub):
    ws = wb.create_sheet('月度对比'); n = len(months)
    mets = ['月销售额', '销售额份额', '月销量', '销量份额', 'ASIN数', '成交均价', '均价', '平均评分', '新品数(≤180天)', '单品平均月销']
    W = 1 + n + max(0, n - 1) + (1 if n > 2 else 0)
    title(ws, '月度对比（按品牌组，每个指标一张表）', sub, max(W, 8))
    merge(ws, 3, 1, 3, max(W, 8), '环比：份额类为百分点差(pp)，其余为增长率；绿色=增长，红色=下降', size=11, color='595959',
          align='left', border=False)
    r = 5
    for k in mets:
        key = k in KEYMET
        merge(ws, r, 1, r, W, f'■ {k}', bold=True, size=14, color='FFFFFF', fill='C00000' if key else '1F3864', align='left')
        ws.row_dimensions[r].height = 28; r += 1
        head(ws, r, 1, '品牌组')
        for j, m in enumerate(months, 2): head(ws, r, j, m, fill='D9E1F2', color='262626')
        c = 2 + n
        for i in range(1, n): head(ws, r, c, f'{short(months[i])} vs {short(months[i - 1])}', fill='FCE4D6', color='262626'); c += 1
        if n > 2: head(ws, r, c, f'{short(months[-1])} vs {short(months[0])}', fill='F8CBAD', color='262626')
        ws.row_dimensions[r].height = 28; r += 1
        for g in GROUPS + ['合计']:
            tot = g == '合计'
            cell(ws, r, 1, g, bold=True, color='FFFFFF', fill=GCOLOR[g])
            vals = [data[m]['sum'][g][k] for m in months]
            for j, v in enumerate(vals, 2):
                cell(ws, r, j, v, bold=tot or key, size=SZ + 1 if key else SZ, fmt=FMT[k],
                     color=GCOLOR[g] if key and not tot else '262626', fill=GFILL[g] if tot else None)
            pairs = [(vals[i], vals[i - 1]) for i in range(1, n)] + ([(vals[-1], vals[0])] if n > 2 else [])
            for j, (a, b) in enumerate(pairs, 2 + n):
                if '份额' in k: v, f = ((a or 0) - (b or 0)) * 100, FMT['pp']
                else: v, f = growth(a, b), FMT['环比']
                if tot and '份额' in k: na(ws, r, j)
                else: signed(ws, r, j, v, f, fill=GFILL[g] if tot else None)
            ws.row_dimensions[r].height = 26; r += 1
        r += 1
    widths(ws, [14] + [16] * n + [15] * (W - n - 1))
    # 趋势图放右侧
    if n > 1:
        base = 5; cc = W + 2
        cell(ws, base, cc, '月份', bold=True, fill='D9E1F2')
        for j, g in enumerate(GROUPS, cc + 1): cell(ws, base, j, g, bold=True, fill='D9E1F2')
        k = len(GROUPS)
        for j, g in enumerate(GROUPS, cc + 1 + k): cell(ws, base, j, g, bold=True, fill='D9E1F2')
        for i, m in enumerate(months, 1):
            cell(ws, base + i, cc, m)
            for j, g in enumerate(GROUPS, cc + 1): cell(ws, base + i, j, data[m]['sum'][g]['月销售额'], fmt='$#,##0')
            for j, g in enumerate(GROUPS, cc + 1 + k): cell(ws, base + i, j, data[m]['sum'][g]['月销量'], fmt='#,##0')
        for col, t, f, anchor in ((cc + 1, '各品牌组月销售额趋势', '$#,##0', base + n + 2), (cc + 1 + k, '各品牌组月销量趋势', '#,##0', base + n + 22)):
            ch = LineChart(); ch.title = t; ch.height, ch.width = 9, 16
            ch.add_data(Reference(ws, min_col=col, max_col=col + k - 1, min_row=base, max_row=base + n), titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=cc, min_row=base + 1, max_row=base + n))
            style_series(ch, line=True); ch.y_axis.numFmt = f
            ws.add_chart(ch, f'{L(cc)}{anchor}')
        for i in range(cc, cc + 1 + 2 * k): ws.column_dimensions[L(i)].width = 13
    ws.freeze_panes = 'B5'; ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90


# ---------------- 重点品牌对比 ----------------
def sheet_key_compare(wb, months, data, sub):
    nk = len(KEY); n = len(months); W = 1 + nk * n
    nm = ' vs '.join(KEY); ws = wb.create_sheet(sheet_name(nm if len(nm) <= 31 else '重点品牌对比'))
    title(ws, f'重点品牌对比：{nm}（产品结构 · 逐月）', sub, max(W, 1 + 3 * nk))
    r = section(ws, 4, max(W, 9), '一、产品结构对比')
    head(ws, r, 1, '指标', r2=r + 1)
    for i, m in enumerate(months):
        c = 2 + nk * i; head(ws, r, c, m, fill='1F3864', c2=c + nk - 1); ws.row_dimensions[r].height = 26
        for j, g in enumerate(KEY): head(ws, r + 1, c + j, g, fill=GCOLOR[g])
    ws.row_dimensions[r + 1].height = 26; r += 2
    rows = [('在售款数', 'ASIN数'), ('月销量', '月销量'), ('月销售额', '月销售额'), ('销售额份额(占全品类)', '销售额份额'),
            ('销量份额(占全品类)', '销量份额'), ('成交均价', '成交均价'), ('均价(挂牌)', '均价'), ('价格区间', None),
            ('单品平均月销', '单品平均月销'), ('销冠商品', 'top'), ('销冠月销量', 'top销量'), ('销冠占组内销售额', 'Top1占比'),
            ('Top3 集中度', 'Top3集中度'), ('平均评分', '平均评分'), ('评分数合计', '评分数合计'), ('新品数(≤180天)', '新品数(≤180天)')]
    for lab, k in rows:
        key = k in KEYMET
        cell(ws, r, 1, lab, bold=True, fill=HL if key else 'F2F2F2', align='left')
        for i, m in enumerate(months):
            for j, g in enumerate(KEY):
                s = data[m]['sum'][g]; c = 2 + nk * i + j
                if k is None:
                    v = f"${s['最低价']:,.0f} ~ ${s['最高价']:,.0f}" if s['最低价'] else None; f = None
                elif k == 'top': v = s['top']['ASIN'] if s['top'] else None; f = None
                elif k == 'top销量': v = s['top']['_销量'] if s['top'] else None; f = '#,##0'
                else: v = s[k]; f = FMT[k]
                cell(ws, r, c, v, fmt=f, bold=key, size=SZ + 2 if key else SZ, color=GCOLOR[g] if key else '262626',
                     fill=GFILL[g] if key else None)
        ws.row_dimensions[r].height = 26; r += 1
    # 每月 Top5 对比
    r += 1
    r = section(ws, r, max(W, 1 + 3 * nk), '二、每月 Top5 商品（按月销售额；标题见各品牌「商品逐月」表）')
    pos = [(2 + 3 * j, g) for j, g in enumerate(KEY)]
    for m in months:
        merge(ws, r, 1, r, 1 + 3 * nk, m, bold=True, size=13, color='FFFFFF', fill='1F3864'); ws.row_dimensions[r].height = 26; r += 1
        head(ws, r, 1, '排名')
        for c0, g in pos:
            for j, k in enumerate(['ASIN', '月销量', '月销售额']): head(ws, r, c0 + j, f'{g} {k}', fill=GCOLOR[g])
        ws.row_dimensions[r].height = 26; r += 1
        lists = {g: sorted([x for x in data[m]['rows'] if x['品牌组'] == g], key=lambda x: -x['_销售额'])[:5] for g in KEY}
        for i in range(max(len(v) for v in lists.values())):
            cell(ws, r, 1, i + 1, bold=True, fill=HL if i == 0 else 'F2F2F2')
            for c0, g in pos:
                xs = lists[g]
                if i < len(xs):
                    x = xs[i]; hi = i == 0; f = HL if hi else None
                    cell(ws, r, c0, x['ASIN'], bold=hi, fill=f)
                    cell(ws, r, c0 + 1, x['_销量'], fmt='#,##0', bold=hi, fill=f)
                    cell(ws, r, c0 + 2, x['_销售额'], fmt='$#,##0', bold=True, color=GCOLOR[g], fill=f)
                else:
                    for j in range(3): na(ws, r, c0 + j, '')
            ws.row_dimensions[r].height = 26; r += 1
        r += 1
    widths(ws, [26] + [18] * max(3 * nk, W - 1))
    ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90


# ---------------- 商品逐月对照（每个品牌组一张）----------------
# 一行 = 一个父ASIN（每月的父ASIN都取该月 01_汇总去重 里的原始记录，不用别的月份覆盖）：
# 同一父ASIN 各月保留的代表子体不同也在同一行；父ASIN 不同就是不同行。
# 父体合并 / 拆分 / 换编号时，相关的几行在备注里互相写明（link_notes）。
def parent_children(d):
    if '_kids' not in d:
        kids = {}
        for a, pa in d['raw'].items(): kids.setdefault(pa or a, set()).add(a)
        d['_kids'] = kids
    return d['_kids']


def product_groups(months, data, g):
    groups = {}
    for i, m in enumerate(months):
        for x in data[m]['rows']:
            if x['品牌组'] != g: continue
            pa = x['父ASIN'] or x['ASIN']
            q = groups.setdefault(pa, {'parent': pa, 'per': [[] for _ in months], 'asins': set()})
            q['per'][i].append(x); q['asins'].add(x['ASIN'])
    return list(groups.values())


def combine(xs):
    """同一个月同一商品有多行（那个月它们还是各自独立的父体）→ 合计成一格显示"""
    if len(xs) == 1: return xs[0]
    t = max(xs, key=lambda x: x['_销售额'])
    return {**t, '_销量': sum(x['_销量'] for x in xs), '_销售额': sum(x['_销售额'] for x in xs),
            '_销量缺失': any(x['_销量缺失'] for x in xs), '_子体数': sum(x['_子体数'] for x in xs), '_多父体': xs}


def product_status(grp, months, data):
    """返回 (每月: row 或 缺失说明, 在售的月份下标, 在售状态)"""
    per, present = [], []
    for i, m in enumerate(months):
        xs = grp['per'][i]
        if xs: per.append(combine(xs)); present.append(i)
        elif any(a in data[m]['raw'] for a in grp['asins']): per.append('本月未入选')
        else: per.append('本月未上榜')
    N = len(months)
    if len(present) == N: st = ('每月在售', UP)
    elif len(present) == 1: st = (f'仅{short(months[present[0]])}', 'C65911')
    elif present[0] > 0 and present == list(range(present[0], N)): st = (f'{short(months[present[0]])}起新进', '2F75B5')
    elif present[-1] < N - 1 and present == list(range(0, present[-1] + 1)): st = (f'{short(months[present[-1] + 1])}起未上榜', DOWN)
    else: st = ('间断在售', 'C65911')
    return per, present, st


def rep_notes(months, per, present, main, grp):
    """同一父体各月保留的代表子体"""
    by = {}
    for i in present:
        if per[i]['ASIN'] != main: by.setdefault(per[i]['ASIN'], []).append(short(months[i]))
    return [f'{"/".join(ms)}保留的代表子体是 {a}' for a, ms in by.items()]


def link_notes(grps, months, data):
    """父ASIN 变化（换编号 / 合并 / 拆分 / 并入）：跟踪每个子体每月属于哪一行，在相关的几行里互相写明"""
    ev = {q['parent']: [] for q in grps}   # 父ASIN -> [(月份下标, 说明)]
    seq = {}   # 子体 -> [(月份下标, 行)]
    for q in grps:
        for i, xs in enumerate(q['per']):
            if xs:
                for c in parent_children(data[months[i]]).get(q['parent'], set()) | {x['ASIN'] for x in xs}: seq.setdefault(c, []).append((i, q))
    src, dst = {}, {}   # (行, 月) -> 来源行 / 去向行
    for c, lst in seq.items():
        lst.sort(key=lambda t: t[0])
        for (j, o), (i, q) in zip(lst, lst[1:]):
            if o is not q:
                src.setdefault((q['parent'], i), {})[o['parent']] = o
                dst.setdefault((o['parent'], i), {})[q['parent']] = q
    first = {q['parent']: next(i for i, xs in enumerate(q['per']) if xs) for q in grps}
    live = lambda o, i: bool(o['per'][i])
    for (pa, i), S in sorted(src.items(), key=lambda t: t[0][1]):
        m = short(months[i]); names = '、'.join(S)
        if len(S) > 1: ev[pa].append((i, f'{m}起由父体 {names} 合并而来'))
        else:
            o = next(iter(S.values()))
            if live(o, i) or len(dst[(o['parent'], i)]) > 1: ev[pa].append((i, f'{m}起从父体 {names} 拆出来'))
            elif first[pa] == i: ev[pa].append((i, f'{m}起接替父体 {names}（亚马逊换了父ASIN）'))
            else: ev[pa].append((i, f'{m}起父体 {names} 的子体并入这里'))
    for (pa, i), T in sorted(dst.items(), key=lambda t: t[0][1]):
        m = short(months[i]); names = '、'.join(T); here = next(q for q in grps if q['parent'] == pa)
        if len(T) > 1: ev[pa].append((i, f'{m}起拆成父体 {names}（见这几行）' if not live(here, i) else f'{m}起有子体拆出去成为父体 {names}（见这几行）'))
        else:
            q = next(iter(T.values())); S = src[(q['parent'], i)]
            if len(S) > 1: ev[pa].append((i, f'{m}起和 {"、".join(x for x in S if x != pa)} 合并成新父体 {names}（见该行）'))
            elif live(here, i): ev[pa].append((i, f'{m}起有子体拆出去成为父体 {names}（见该行）'))
            elif first[q['parent']] == i: ev[pa].append((i, f'{m}起父ASIN换成 {names}（见该行）'))
            else: ev[pa].append((i, f'{m}起并入父体 {names}（见该行）'))
    return {pa: [x for _, x in sorted(v, key=lambda e: e[0])] for pa, v in ev.items()}


def sheet_products(wb, g, months, data, sub):
    ws = wb.create_sheet(sheet_name(f'{g} 商品逐月')); n = len(months)
    mets = [('价格', '$#,##0.00'), ('月销量', '#,##0'), ('月销售额', '$#,##0'), ('组内份额', '0.0%')]
    W = 4 + 4 * n + 3
    title(ws, f'{g} 商品逐月对照（每个商品一行，看每月表现与上下架）', sub, W)
    merge(ws, 3, 1, 3, W, '一行 = 一个父ASIN（按各月导出数据里的父ASIN）：同一父体各月保留的代表子体不同也在同一行；父ASIN不同就分开成不同行，父体合并 / 拆分 / 换编号在备注里写明对应哪一行；'
          '黄色底 = 当月组内销售额前 3；「本月未入选」= 当月原始数据里有、但没进最终结果；「本月未上榜」= 当月导出数据里没有它',
          size=11, color='595959', align='left', border=False, wrap=True)
    ws.row_dimensions[3].height = 36
    r = 5
    for c, k in ((1, '主图'), (2, '父ASIN\n(最近一月代表子体)'), (3, '商品标题'), (4, '上架时间')): head(ws, r, c, k, r2=r + 1)
    for i, m in enumerate(months):
        c = 5 + 4 * i; head(ws, r, c, m, fill=GCOLOR[g], c2=c + 3); ws.row_dimensions[r].height = 26
        for j, (k, _) in enumerate(mets): head(ws, r + 1, c + j, k, fill=GFILL[g], color='262626')
    c = 5 + 4 * n
    for j, k in enumerate(['在售状态', f'销量变化\n(末月vs首月)', '备注']): head(ws, r, c + j, k, r2=r + 1)
    ws.row_dimensions[r + 1].height = 36
    r += 2; first = r
    grps = product_groups(months, data, g); lnotes = link_notes(grps, months, data)
    top3 = {m: {x['ASIN'] for x in sorted([x for x in data[m]['rows'] if x['品牌组'] == g], key=lambda x: -x['_销售额'])[:3]}
            for m in months}
    for grp in sorted(grps, key=lambda q: -sum(x['_销售额'] for xs in q['per'] for x in xs)):
        per, present, (st, sc) = product_status(grp, months, data)
        last = per[present[-1]]; a = last['ASIN']
        cell(ws, r, 1, None); cell(ws, r, 2, grp['parent'] if a == grp['parent'] else f"{grp['parent']}\n子体 {a}", bold=True, wrap=True)
        cell(ws, r, 3, (last['商品标题'] or '')[:110], align='left', wrap=True, size=SZ - 2)
        cell(ws, r, 4, last['上架时间'])
        notes = lnotes[grp['parent']] + rep_notes(months, per, present, a, grp); multi_c, no_u = [], []
        for i, m in enumerate(months):
            c = 5 + 4 * i; v = per[i]
            if isinstance(v, str):
                na(ws, r, c, v, c2=c + 3); continue
            hi = any(x['ASIN'] in top3[m] for x in grp['per'][i]); f = HL if hi else None; gs = data[m]['sum'][g]['月销售额']
            cell(ws, r, c, v['_价格'], fmt=mets[0][1], fill=f)
            if v['_销量缺失']: cell(ws, r, c + 1, '无数据', color='A6A6A6', fill=f, size=SZ - 1)
            else: cell(ws, r, c + 1, v['_销量'], fmt=mets[1][1], bold=hi, fill=f)
            cell(ws, r, c + 2, v['_销售额'], fmt=mets[2][1], bold=True, color=GCOLOR[g] if hi else '262626', fill=f)
            cell(ws, r, c + 3, v['_销售额'] / gs if gs else None, fmt=mets[3][1], fill=f)
            if v['_子体数'] > 1 and not v.get('_多父体'): multi_c.append(short(m))
            if v['_销量缺失']: no_u.append(short(m))
        if multi_c: notes.append(f'{"/".join(multi_c)}父体含多个子体（销量为父体合计）')
        if no_u: notes.append(f'{"/".join(no_u)}月销量无数据')
        c = 5 + 4 * n
        cell(ws, r, c, st, bold=True, color=sc)
        if len(present) > 1:
            a0, a1 = per[present[0]]['_销量'], per[present[-1]]['_销量']
            signed(ws, r, c + 1, growth(a1, a0), FMT['环比'])
        else: na(ws, r, c + 1)
        cell(ws, r, c + 2, '；'.join(notes) or None, align='left', wrap=True, size=SZ - 2)
        p = path_of(last['商品主图']) if last.get('商品主图') else None
        if p and os.path.exists(p):
            try:
                img = XLImage(p); s = 60 / max(img.width, img.height)
                img.width, img.height = int(img.width * s), int(img.height * s); ws.add_image(img, f'A{r}')
            except Exception: pass
        ws.row_dimensions[r].height = 50; r += 1
    # 合计
    merge(ws, r, 1, r, 4, f'{g} 合计', bold=True, color='FFFFFF', fill=GCOLOR[g])
    for i, m in enumerate(months):
        c = 5 + 4 * i; s = data[m]['sum'][g]
        cell(ws, r, c, f'{s["ASIN数"]}款', bold=True, fill=GFILL[g]); cell(ws, r, c + 1, s['月销量'], bold=True, fmt='#,##0', fill=GFILL[g])
        cell(ws, r, c + 2, s['月销售额'], bold=True, size=SZ + 1, color=GCOLOR[g], fmt='$#,##0', fill=GFILL[g])
        cell(ws, r, c + 3, s['销售额份额'], bold=True, fmt='0.0%', fill=GFILL[g])
    for j in range(3): cell(ws, r, 5 + 4 * n + j, None, fill=GFILL[g])
    ws.row_dimensions[r].height = 30
    merge(ws, r + 1, 1, r + 1, W, '合计行的份额 = 该组占当月全品类销售额的比例', size=10, color='7F7F7F', align='left', border=False)
    # 月销量数据条
    for i in range(n if r - 1 >= first else 0):
        col = L(5 + 4 * i + 1)
        ws.conditional_formatting.add(f'{col}{first}:{col}{r - 1}', DataBarRule(start_type='num', start_value=0, end_type='max', color='9BC2E6'))
    widths(ws, [11, 17, 46, 12] + [11, 11, 13, 10] * n + [13, 14, 28])
    ws.freeze_panes = ws.cell(first, 5); ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 85


# ---------------- 价格段 ----------------
def sheet_price(wb, months, data, sub):
    ws = wb.create_sheet('价格段'); n = len(months); G = GROUPS + ['合计']; K = len(G); W = 1 + K * n
    title(ws, '价格段分布（逐月）', sub, W)
    r = 4
    for k, f in (('月销售额', '$#,##0'), ('月销量', '#,##0'), ('ASIN数', '#,##0')):
        merge(ws, r, 1, r, W, f'■ 各价格段{k}', bold=True, size=14, color='FFFFFF', fill='C00000' if k == '月销售额' else '1F3864', align='left')
        ws.row_dimensions[r].height = 28; r += 1
        head(ws, r, 1, '价格段', r2=r + 1)
        for i, m in enumerate(months):
            c = 2 + K * i; head(ws, r, c, m, fill='1F3864', c2=c + K - 1); ws.row_dimensions[r].height = 24
            for j, g in enumerate(G): head(ws, r + 1, c + j, g, fill=GCOLOR[g])
        r += 2; first = r
        for lo, hi, name in BANDS + [(None, None, '合计')]:
            tot = name == '合计'
            cell(ws, r, 1, name, bold=True, fill='D9D9D9' if tot else 'F2F2F2')
            for i, m in enumerate(months):
                for j, g in enumerate(G):
                    sel = [x for x in data[m]['rows'] if (g == '合计' or x['品牌组'] == g)
                           and (tot or (x['_价格'] is not None and lo <= x['_价格'] < hi))]
                    v = {'月销售额': sum(x['_销售额'] for x in sel), '月销量': sum(x['_销量'] for x in sel), 'ASIN数': len(sel)}[k]
                    cell(ws, r, 2 + K * i + j, v or None, bold=tot or g == '合计', fmt=f, fill='D9D9D9' if tot else None)
            ws.row_dimensions[r].height = 24; r += 1
        for i in range(n):
            for j in range(K):
                col = L(2 + K * i + j)
                ws.conditional_formatting.add(f'{col}{first}:{col}{r - 2}', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='F4B183'))
        r += 1
    widths(ws, [13] + [13] * (K * n))
    ws.freeze_panes = 'B4'; ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90


# ---------------- 品牌排名（逐月）----------------
def sheet_brands(wb, months, data, sub):
    ws = wb.create_sheet('品牌排名'); n = len(months)
    mets = [('排名', '0'), ('款数', '#,##0'), ('月销量', '#,##0'), ('月销售额', '$#,##0'), ('份额', '0.0%')]
    W = 2 + 5 * n + 1
    title(ws, '品牌排名（逐月，按总销售额排序；排名为当月全品类名次）', sub, W)
    r = 4
    head(ws, r, 1, '品牌组', r2=r + 1); head(ws, r, 2, '品牌', r2=r + 1)
    for i, m in enumerate(months):
        c = 3 + 5 * i; head(ws, r, c, m, fill='1F3864', c2=c + 4); ws.row_dimensions[r].height = 24
        for j, (k, _) in enumerate(mets): head(ws, r + 1, c + j, k, fill='D9E1F2', color='262626')
    head(ws, r, W, '在榜月数', r2=r + 1); ws.row_dimensions[r + 1].height = 26
    r += 2
    stat = {}
    for m in months:
        by = collections.defaultdict(list)
        for x in data[m]['rows']: by[(x['品牌组'], x['品牌'] or '(无品牌)')].append(x)
        tr = data[m]['sum']['合计']['月销售额']
        ranked = sorted(by.items(), key=lambda kv: -sum(x['_销售额'] for x in kv[1]))
        stat[m] = {b: (i, len(xs), sum(x['_销量'] for x in xs), sum(x['_销售额'] for x in xs),
                       sum(x['_销售额'] for x in xs) / tr if tr else 0) for i, (b, xs) in enumerate(ranked, 1)}
    for g in GROUPS:
        brands = {b for m in months for b in stat[m] if b[0] == g}
        if not brands: continue
        brands = sorted(brands, key=lambda b: -sum(stat[m].get(b, (0, 0, 0, 0, 0))[3] for m in months))
        start = r
        for k, b in enumerate(brands):
            cell(ws, r, 2, b[1], align='left', bold=g in KEY)
            for i, m in enumerate(months):
                c = 3 + 5 * i; v = stat[m].get(b)
                if not v: na(ws, r, c, '未上榜', c2=c + 4); continue
                hi = v[0] <= 3; f = HL if hi else None
                for j, ((_, fm), val) in enumerate(zip(mets, v)):
                    cell(ws, r, c + j, val, fmt=fm, fill=f, bold=hi or j == 3,
                         color=('C00000' if hi else '262626') if j == 0 else (GCOLOR[g] if j == 3 and g in KEY else '262626'))
            cell(ws, r, W, sum(1 for m in months if b in stat[m]))
            ws.row_dimensions[r].height = 24; r += 1
        merge(ws, start, 1, r - 1, 1, g if len(brands) == 1 else f'{g}\n（{len(brands)}个品牌）', bold=True, color='FFFFFF', fill=GCOLOR[g], wrap=True)
        if len(brands) == 1: continue
        cell(ws, r, 1, f'{g} 小计', bold=True, fill=GFILL[g]); cell(ws, r, 2, None, fill=GFILL[g])
        for i, m in enumerate(months):
            s = data[m]['sum'][g]; c = 3 + 5 * i
            for j, v, fm in ((0, None, None), (1, s['ASIN数'], '#,##0'), (2, s['月销量'], '#,##0'), (3, s['月销售额'], '$#,##0'), (4, s['销售额份额'], '0.0%')):
                cell(ws, r, c + j, v, bold=True, fill=GFILL[g], fmt=fm)
        cell(ws, r, W, None, fill=GFILL[g]); ws.row_dimensions[r].height = 26; r += 1
    cell(ws, r, 1, '总计', bold=True, color='FFFFFF', fill='262626'); cell(ws, r, 2, None, fill='D9D9D9')
    for i, m in enumerate(months):
        s = data[m]['sum']['合计']; c = 3 + 5 * i
        for j, v, fm in ((0, None, None), (1, s['ASIN数'], '#,##0'), (2, s['月销量'], '#,##0'), (3, s['月销售额'], '$#,##0'), (4, 1, '0.0%')):
            cell(ws, r, c + j, v, bold=True, fill='D9D9D9', fmt=fm)
    cell(ws, r, W, None, fill='D9D9D9')
    widths(ws, [15, 24] + [8, 8, 11, 13, 9] * n + [10])
    ws.freeze_panes = 'C6'; ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90


# ---------------- 商品明细 ----------------
def sheet_detail(wb, months, data, sub):
    ws = wb.create_sheet('商品明细')
    cols = [('品牌组', 13), ('主图', 11), ('月份', 12), ('ASIN', 15), ('品牌', 16), ('商品标题', 54), ('价格($)', 11),
            ('月销量', 11), ('月销售额($)', 14), ('销售额份额', 12), ('销量环比', 11), ('评分', 8), ('评分数', 10),
            ('上架时间', 12), ('上架天数', 10), ('小类目', 28)]
    title(ws, '商品明细（按月份 → 品牌组分块，含小计/总计）', sub, len(cols))
    r = 4
    for j, (k, w) in enumerate(cols, 1):
        head(ws, r, j, k); ws.column_dimensions[L(j)].width = w
    r += 1
    for m in months:
        rows = data[m]['rows']; tr = sum(x['_销售额'] for x in rows)
        merge(ws, r, 1, r, len(cols), f'{m}', bold=True, size=14, color='FFFFFF', fill='1F3864', align='left')
        ws.row_dimensions[r].height = 28; r += 1
        for g in GROUPS:
            xs = sorted([x for x in rows if x['品牌组'] == g], key=lambda x: -x['_销售额'])
            if not xs: continue
            start = r
            for i, x in enumerate(xs):
                hi = i < 3; f = HL if hi else None
                vals = [None, None, m, x['ASIN'], x['品牌'], x['商品标题'], x['_价格'], x['_销量'], x['_销售额'],
                        x['_销售额'] / tr if tr else 0, num(x['销量环比增长率']), x['_评分'], x['_评分数'],
                        x['上架时间'], x['_天数'], x['小类目']]
                fmts = [None, None, None, None, None, None, '$#,##0.00', '#,##0', '$#,##0', '0.0%', '+0%;-0%;0%', '0.0', '#,##0', None, '#,##0', None]
                for j, (v, fm) in enumerate(zip(vals, fmts), 1):
                    if j > 1:
                        cell(ws, r, j, v, fmt=fm, align='left' if j in (5, 6, 16) else 'center', wrap=j in (6, 16),
                             size=SZ - 2 if j in (6, 16) else SZ, bold=hi and j in (8, 9),
                             color=GCOLOR[g] if hi and j == 9 else '262626', fill=f if j > 2 else None)
                p = path_of(x['商品主图']) if x.get('商品主图') else None
                if p and os.path.exists(p):
                    try:
                        img = XLImage(p); s = 60 / max(img.width, img.height)
                        img.width, img.height = int(img.width * s), int(img.height * s); ws.add_image(img, f'B{r}')
                    except Exception: pass
                ws.row_dimensions[r].height = 50; r += 1
            merge(ws, start, 1, r - 1, 1, f'{g}\n{len(xs)}款', bold=True, color='FFFFFF', fill=GCOLOR[g], wrap=True)
            s = data[m]['sum'][g]
            merge(ws, r, 1, r, 6, f'{m} · {g} 小计', bold=True, fill=GFILL[g], align='right')
            for j, v, fm in ((7, s['成交均价'], '$#,##0.00'), (8, s['月销量'], '#,##0'), (9, s['月销售额'], '$#,##0'),
                             (10, s['销售额份额'], '0.0%'), (11, None, None), (12, s['平均评分'], '0.0'), (13, s['评分数合计'], '#,##0'),
                             (14, None, None), (15, s['平均上架天数'], '#,##0'), (16, None, None)):
                cell(ws, r, j, v, bold=True, fill=GFILL[g], fmt=fm)
            ws.row_dimensions[r].height = 26; r += 1
        s = data[m]['sum']['合计']
        merge(ws, r, 1, r, 6, f'{m} · 总计（{s["ASIN数"]}款）', bold=True, color='FFFFFF', fill='262626', align='right')
        for j, v, fm in ((7, s['成交均价'], '$#,##0.00'), (8, s['月销量'], '#,##0'), (9, s['月销售额'], '$#,##0'),
                         (10, 1, '0.0%'), (11, None, None), (12, s['平均评分'], '0.0'), (13, s['评分数合计'], '#,##0'),
                         (14, None, None), (15, s['平均上架天数'], '#,##0'), (16, None, None)):
            cell(ws, r, j, v, bold=True, fill='D9D9D9', fmt=fm)
        ws.row_dimensions[r].height = 28; r += 2
    ws.freeze_panes = 'D5'; ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 85


# ---------------- 覆盖检查 / 说明 ----------------
def coverage_gaps(months, data):
    """前面月份保留过的商品，在后面某月的原始数据（未去重、未筛选）里完全没出现 → 数据源可能漏导"""
    gaps, seen = [], {}
    for i, m in enumerate(months):
        if i:
            raw = data[m]['raw']; parents = set(raw.values())
            for a, x in seen.items():
                if a not in raw and not (x['父ASIN'] and x['父ASIN'] in parents):
                    gaps.append({'缺失月份': m, '品牌组': x['品牌组'], 'ASIN': a, '品牌': x['品牌'],
                                 '最近出现月份': x['月份'], '最近月销量': x['_销量'], '最近月销售额': x['_销售额'],
                                 '商品标题': x['商品标题']})
        for x in data[m]['rows']: seen[x['ASIN']] = x
    gaps.sort(key=lambda g: (g['缺失月份'], GROUPS.index(g['品牌组']), -g['最近月销售额']))
    return gaps


def sheet_coverage(wb, months, gaps, sub):
    ws = wb.create_sheet('数据覆盖检查')
    cols = [('缺失月份', 12), ('品牌组', 11), ('ASIN', 15), ('品牌', 16), ('最近出现月份', 14), ('最近月销量', 13),
            ('最近月销售额', 15), ('商品标题', 70)]
    title(ws, '数据覆盖检查：前月在售、本月原始数据中缺失的商品', sub, len(cols))
    merge(ws, 3, 1, 3, len(cols), '说明：这些商品在前面月份被保留，但在该月卖家精灵导出的原始表里完全没有出现（ASIN 和父ASIN 都找不到），'
          '可能是下架/掉出榜单，也可能是导出不全。小卖家零星缺失属正常；重点品牌缺失建议补导。',
          size=11, color='833C0B', fill='FCE4D6', align='left', wrap=True, border=False)
    ws.row_dimensions[3].height = 40
    r = 5
    for j, (k, w) in enumerate(cols, 1):
        head(ws, r, j, k); ws.column_dimensions[L(j)].width = w
    r += 1
    if not gaps:
        merge(ws, r, 1, r, len(cols), '未发现缺失 ✓', color='00804A'); return
    for g in gaps:
        for j, (k, _) in enumerate(cols, 1):
            f = {'最近月销量': '#,##0', '最近月销售额': '$#,##0'}.get(k)
            if k == '品牌组': cell(ws, r, j, g[k], bold=True, color='FFFFFF', fill=GCOLOR[g[k]])
            else: cell(ws, r, j, g[k], fmt=f, align='left' if k in ('品牌', '商品标题') else 'center',
                       size=SZ - 1 if k == '商品标题' else SZ, fill=HL if g['品牌组'] in KEY else None)
        ws.row_dimensions[r].height = 24; r += 1
    ws.freeze_panes = 'A6'; ws.auto_filter.ref = f'A5:{L(len(cols))}{r - 1}'; ws.sheet_view.showGridLines = False


def sheet_notes(wb, months, data):
    ws = wb.create_sheet('口径说明')
    title(ws, '口径说明', '', 4)
    notes = [('数据来源', f'各批次 output\\04_最终结果_<批次>.xlsx（规则筛选+人工核查后保留的 {CATNAME}）'),
             ('批次', '、'.join(months)),
             ('品牌组', '；'.join(f'品牌名含 {"/".join(ws)} → {g}' for g, ws in MATCH) + '；其余 → 其他'),
             ('月销量 / 月销售额', '卖家精灵导出的「月销量」「月销售额($)」字段（父体口径，已按父ASIN去重）'),
             ('父体销售额校正', '同一父体下有多个子体且价格差异大时，卖家精灵的月销售额=父体销量×单个子体价格，会失真；此时改用 Σ子体销售额×父体月销量÷Σ子体销量'),
             ('销量份额 / 销售额份额', '该组合计 ÷ 当月全部保留商品合计'),
             ('均价 / 成交均价', '均价=各商品挂牌价简单平均；成交均价=月销售额÷月销量'),
             ('Top1占比 / Top3集中度', '组内销冠（或前三）销售额 ÷ 组内销售额'),
             ('新品数(≤180天)', '上架天数 ≤ 180 的商品数'),
             ('环比', '相邻月份对比；份额类为百分点差(pp)，其余为增长率'),
             ('商品逐月状态', '每月在售 / X月起新进 / X月起未上榜 / 仅X月 / 间断在售 / 本月未入选 / 本月未上榜；一行 = 一个父ASIN，同一父体各月保留的代表子体不同也在同一行；父ASIN不同就分成不同行，合并 / 拆分 / 换编号在备注里写明对应关系'),
             ('高亮', '黄色底 = 当月 Top3 / 重点数据；绿色 = 增长，红色 = 下降'),
             ('价格段', ' / '.join(b[2] for b in BANDS))]
    r = 4
    for k, v in notes:
        cell(ws, r, 1, k, bold=True, fill='F2F2F2', align='left'); merge(ws, r, 2, r, 4, v, align='left', wrap=True)
        ws.row_dimensions[r].height = 36; r += 1
    ws.column_dimensions['A'].width = 24
    for c in 'BCD': ws.column_dimensions[c].width = 44
    ws.sheet_view.showGridLines = False


def run(cat, batch_names, cfg):
    """生成分析报告，返回 (文件路径, 网页预览用摘要)"""
    configure(cfg)
    data, months = {}, []
    for bn in batch_names:
        b = PT.batch_dir(cat, bn)
        print(f'  读取 {bn} ...', flush=True)
        bn, rows = load_batch(b); months.append(bn)
        d = {'rows': rows, 'sum': summarize(rows), 'batch': b, 'raw': load_raw(b),
             'by_asin': {x['ASIN']: x for x in rows}, 'by_parent': {}}
        for x in rows:
            if x['父ASIN']: d['by_parent'][x['父ASIN']] = x
        data[bn] = d
    YEARS['multi'] = len({m[:4] for m in months}) > 1
    sub = f'数据批次：{" / ".join(months)}　｜　生成时间：{datetime.datetime.now():%Y-%m-%d %H:%M}　｜　品牌组：{" / ".join(GROUPS)}'
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    gaps = coverage_gaps(months, data)
    print('  生成：总览 / 月度对比 / 重点品牌对比 ...', flush=True)
    sheet_overview(wb, months, data, sub, gaps)
    sheet_monthly(wb, months, data, sub)
    if KEY: sheet_key_compare(wb, months, data, sub)
    print('  生成：商品逐月对照（含主图）...', flush=True)
    for g in GROUPS: sheet_products(wb, g, months, data, sub)
    print('  生成：品牌排名 / 价格段 / 商品明细 ...', flush=True)
    sheet_brands(wb, months, data, sub)
    sheet_price(wb, months, data, sub)
    sheet_detail(wb, months, data, sub)
    sheet_coverage(wb, months, gaps, sub)
    sheet_notes(wb, months, data)
    tabs = ['1F3864', 'C00000'] + (['0E7C7B'] if KEY else []) + [GCOLOR[g] for g in GROUPS]
    for ws, c in zip(wb.worksheets, tabs): ws.sheet_properties.tabColor = c
    od = PT.ensure(PT.report_dir(cat))
    name = months[0] if len(months) == 1 else f'{months[0]}至{months[-1]}'
    p = os.path.join(od, f'竞品分析_{name}.xlsx')
    for i in range(3):
        try: wb.save(p); break
        except PermissionError:
            if i == 2: raise RuntimeError(f'文件被占用：{os.path.basename(p)}。请在 Excel 里关闭后重新生成。')
            import time; time.sleep(3)
    print('已生成：', p, flush=True)
    cols = ['ASIN数', '月销量', '销量份额', '月销售额', '销售额份额', '成交均价', '均价', '平均评分', '新品数(≤180天)']
    summary = {'name': os.path.basename(p), 'months': months, 'groups': GROUPS + ['合计'],
               'colors': {g: GCOLOR[g] for g in GROUPS + ['合计']}, 'cols': cols,
               'table': {m: {g: {k: data[m]['sum'][g][k] for k in cols} for g in GROUPS + ['合计']} for m in months},
               'tops': {m: {g: (lambda t: t and {'a': t['ASIN'], 't': (t['商品标题'] or '')[:80], 's': t['_销量'], 'rev': t['_销售额']})(data[m]['sum'][g]['top'])
                            for g in GROUPS} for m in months},
               'insights': insights(months, data),
               'gaps': [{k: g[k] for k in ('缺失月份', '品牌组', 'ASIN', '品牌', '最近月销售额')} for g in gaps],
               'time': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'), 'batches': list(batch_names)}
    for m in months:
        s = data[m]['sum']
        print(m, ' | '.join(f"{g}: {s[g]['ASIN数']}款 销量{s[g]['月销量']:,.0f} 销售额${s[g]['月销售额']:,.0f} ({s[g]['销售额份额']:.1%})" for g in GROUPS), flush=True)
    return p, summary
