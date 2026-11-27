# 批次处理流程（与品类无关，规则来自品类配置）
#   merge    汇总去重   -> output/01_汇总去重.xlsx        web/merge.json
#   images   主图放置   -> output/02_主图_*.xlsx/txt/html  web/images.json
#   classify 规则筛选   -> output/03_相关性筛选.xlsx      web/classify.json
#   (review) 人工核查   -> 品类/人工判定库.json（网页里直接改）
#   export   导出结果   -> output/04_最终结果 / 05_剔除明细  web/export.json
import os, io, glob, json, html, time, collections, datetime, hashlib
import openpyxl, requests
from concurrent.futures import ThreadPoolExecutor
from openpyxl.utils import get_column_letter
from PIL import Image
from . import paths as PT, config as C
from .rules import Classifier
from .style import write_sheet, write_kv, reorder

STEPS = ['merge', 'images', 'classify', 'export']
STEP_NAMES = {'import': '导入数据', 'merge': '汇总去重', 'images': '主图放置', 'classify': '规则筛选',
              'review': '人工核查', 'export': '导出结果'}
COLOR = {'保留': 'green', '边界': 'amber', '剔除': 'red'}


def num(v):
    try: return float(v)
    except (TypeError, ValueError): return -1


def log(msg): print(time.strftime('[%H:%M:%S] ') + str(msg), flush=True)


def now(): return datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def safe_save(wb, path):
    for i in range(3):
        try:
            wb.save(path); return
        except PermissionError:
            if i == 2: raise RuntimeError(f'文件被占用：{os.path.basename(path)}。请在 Excel 里关闭它，然后重新运行这一步。')
            log(f'  文件被占用（{os.path.basename(path)}），3 秒后重试...'); time.sleep(3)


def jdump(obj, path):
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f: json.dump(obj, f, ensure_ascii=False, default=str)
    os.replace(tmp, path)


def jload(path, default=None):
    try: return json.load(open(path, encoding='utf-8'))
    except (OSError, ValueError): return default


# ---------------- 状态 ----------------
def raw_files(cat, b):
    return sorted(p for p in glob.glob(os.path.join(PT.raw_dir(cat, b), '*.xlsx')) if not os.path.basename(p).startswith('~$'))


def raw_sig(cat, b, cfg):
    s = [(os.path.basename(p), os.path.getsize(p), int(os.path.getmtime(p))) for p in raw_files(cat, b)]
    s.append(json.dumps([cfg.get('必需列'), cfg.get('去重')], ensure_ascii=False))
    return hashlib.md5(json.dumps(s, ensure_ascii=False).encode()).hexdigest()[:12]


def state_path(cat, b): return os.path.join(PT.web_dir(cat, b), 'state.json')
def load_state(cat, b): return jload(state_path(cat, b), {})


def set_state(cat, b, step, **kw):
    PT.ensure(PT.web_dir(cat, b))
    st = load_state(cat, b); st[step] = {**st.get(step, {}), **kw}
    jdump(st, state_path(cat, b))


def current_sigs(cat, b, cfg, st=None):
    st = st if st is not None else load_state(cat, b)
    mt = st.get('merge', {}).get('time', '')
    rh = C.rules_hash(cfg)
    return {'merge': raw_sig(cat, b, cfg), 'images': mt, 'classify': f'{mt}|{rh}',
            'export': f'{mt}|{rh}|{C.lib_hash(cat)}'}


def status(cat, b, cfg=None):
    """每步：todo / done / stale(需重跑) / error，以及统计和时间"""
    cfg = cfg or C.load(cat); st = load_state(cat, b); sig = current_sigs(cat, b, cfg, st)
    out, upstream_ok = {}, True
    nfiles = len(raw_files(cat, b))
    out['import'] = {'status': 'done' if nfiles else 'todo', 'stats': {'files': nfiles}}
    for s in STEPS:
        x = st.get(s, {})
        if not x.get('time') and x.get('status') != 'error': stt = 'todo'
        elif x.get('status') == 'error': stt = 'error'
        elif x.get('sig') != sig[s] or not upstream_ok: stt = 'stale'
        else: stt = 'done'
        out[s] = {'status': stt, 'time': x.get('time'), 'stats': x.get('stats', {}), 'error': x.get('error'),
                  'seconds': x.get('seconds')}
        if s != 'images': upstream_ok = upstream_ok and stt == 'done'
        if s == 'classify':
            out['review'] = {'status': 'done' if stt == 'done' else 'todo', 'stats': {}}
    return out


# ---------------- 网页用的精简行 ----------------
def slim(r):
    u = r.get('商品主图') or ''
    d = r.get('上架时间')
    return {'a': r.get('ASIN'), 'p': r.get('父ASIN'), 'b': r.get('品牌') or '', 't': r.get('商品标题') or '',
            'u': u, 'img': PT.img_name(u) if u else '', 's': r.get('月销量'), 'rev': r.get('父体销售额校正($)') or r.get('月销售额($)'),
            'pr': r.get('价格($)'), 'rt': r.get('评分'), 'rn': r.get('评分数'), 'sub': r.get('小类目') or '',
            'cat': r.get('类目路径') or '', 'date': str(d)[:10] if d else '', 'src': r.get('来源文件') or '',
            'link': r.get('商品详情页链接') or '', 'kids': r.get('同父体子体数(本批)'), 'cs': r.get('子体销量')}


# ---------------- 导入检查 ----------------
def scan_files(cat, b, cfg=None):
    """每个原始表：行数、是否缺必需列（按文件大小+修改时间缓存）"""
    cfg = cfg or C.load(cat); req = cfg['必需列']
    cp = os.path.join(PT.ensure(PT.web_dir(cat, b)), 'files.json'); cache = jload(cp, {})
    out, changed = [], False
    for p in raw_files(cat, b):
        n = os.path.basename(p); k = f'v2|{n}|{os.path.getsize(p)}|{int(os.path.getmtime(p))}'
        if k not in cache:
            try:
                tabs, miss = PT.read_tables(p, req)
                cache[k] = {'rows': sum(len(t[2]) for t in tabs), 'sheets': [f'{t[0]}（{len(t[2])}行）' for t in tabs],
                            'missing': [] if tabs else sorted({x for m in miss.values() for x in m}, key=req.index)}
            except Exception as e:
                cache[k] = {'rows': 0, 'header': [], 'err': str(e)[:200]}
            changed = True
        c = cache[k]
        miss = c.get('missing', [])
        out.append({'name': n, 'size': os.path.getsize(p), 'mtime': datetime.datetime.fromtimestamp(os.path.getmtime(p)).strftime('%Y-%m-%d %H:%M'),
                    'rows': c['rows'], 'missing': miss, 'err': c.get('err'), 'ok': not miss and not c.get('err'),
                    'sheets': c.get('sheets', [])})
    if changed: jdump(cache, cp)
    return out


# ---------------- 汇总去重 ----------------
def run_merge(cat, b):
    cfg = C.load(cat); req = cfg['必需列']; dd = cfg['去重']
    od, wd = PT.ensure(PT.out_dir(cat, b), PT.web_dir(cat, b))
    files = raw_files(cat, b)
    header, rows, finfo = None, [], []
    for f in files:
        fn = os.path.basename(f)
        tabs, miss = PT.read_tables(f, req)
        if not tabs:
            m = sorted({x for v in miss.values() for x in v}, key=req.index)
            log(f'  跳过 {fn}：缺少列 {m}'); finfo.append({'name': fn, 'rows': 0, 'skipped': True, 'missing': m}); continue
        for sh, h, data in tabs:
            if header is None: header = h
            src = fn if len(tabs) == 1 else f'{fn}#{sh}'
            for r in data:
                d = dict(zip(h, r)); d['来源文件'] = src; rows.append(d)
            finfo.append({'name': src, 'rows': len(data), 'skipped': False, 'missing': []})
            log(f'  读取 {src}：{len(data)} 行')
        for sh, m in miss.items():
            if len(miss) < len(tabs) + len(miss): log(f'  （{fn} 的 sheet「{sh}」不是竞品表，已忽略）')
    if not rows: raise RuntimeError('没有可用的数据表：请先在「导入数据」里放入卖家精灵导出的 .xlsx')
    nf = C.fill_parents(cat, {r['ASIN']: r.get('父ASIN') for r in rows if r.get('父ASIN')})
    if nf: log(f'  人工判定库：给 {nf} 条判定补上了父ASIN（同父体的其他子体也会沿用这些判定）')
    extra = []  # 不同文件列可能不同：以第一个文件为准，其他文件多出来的列补在后面
    for r in rows:
        for k in r:
            if k not in header and k != '来源文件' and k not in extra and k: extra.append(k)
    H = ['来源文件'] + [h for h in header if h] + extra
    gk = dd.get('分组列') or '父ASIN'
    key = lambda r: r.get(gk) or r['ASIN']
    rank = lambda r: tuple(num(r.get(c)) for c in dd.get('排序列') or ['月销量'])
    best = {}
    for i, r in enumerate(rows):
        k = key(r)
        if k not in best or rank(r) > rank(rows[best[k]]): best[k] = i
    keep_idx = set(best.values())
    kept = [r for i, r in enumerate(rows) if i in keep_idx]
    # 父体销售额校正：卖家精灵「月销售额」= 父体月销量 × 该子体价格；同父体多个子体价格差异大时会失真
    fam = collections.defaultdict(dict)
    for r in rows:
        if r.get('父ASIN'): fam[r['父ASIN']][r['ASIN']] = r
    H.extend(['同父体子体数(本批)', '父体销售额校正($)'])
    nfix = 0
    for r in kept:
        kids = fam.get(r.get('父ASIN'), {})
        r['同父体子体数(本批)'] = len(kids) if len(kids) > 1 else None
        r['父体销售额校正($)'] = None
        su = sum(num(k.get('子体销量')) for k in kids.values() if num(k.get('子体销量')) > 0)
        sr = sum(num(k.get('子体销售额($)')) for k in kids.values() if num(k.get('子体销量')) > 0 and num(k.get('子体销售额($)')) > 0)
        if len(kids) > 1 and su > 0 and sr > 0 and num(r['月销量']) > 0:
            r['父体销售额校正($)'] = round(sr * num(r['月销量']) / su); nfix += 1
    dropped = []
    for i, r in enumerate(rows):
        if i not in keep_idx:
            k = rows[best[key(r)]]
            dropped.append({**r, '同父体保留的ASIN': k['ASIN'], '保留ASIN的月销量': k['月销量']})
    dropped.sort(key=lambda r: (str(key(r)), -num(r['月销量'])))
    log(f'  原始 {len(rows)} 行 -> 去重后 {len(kept)} 行，正在写 01_汇总去重.xlsx ...')
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    write_sheet(wb.create_sheet('汇总去重'), H, kept, color='blue')
    write_sheet(wb.create_sheet('被删除的重复项'), reorder(H, ['同父体保留的ASIN', '保留ASIN的月销量', '父ASIN', 'ASIN']), dropped, color='red')
    write_sheet(wb.create_sheet('全部汇总(未去重)'), H, rows, color='gray')
    write_kv(wb.create_sheet('说明', 0), [['项目', '内容'], ['批次', b], ['数据源文件数', len(files)],
             ['原始合计行数', len(rows)], ['去重后行数', len(kept)], ['删除重复行数', len(dropped)],
             ['去重规则', f'按{gk}去重（为空时用ASIN）；同组保留 {"→".join(dd.get("排序列") or ["月销量"])} 最高的一条']])
    safe_save(wb, os.path.join(od, '01_汇总去重.xlsx'))
    jdump({'files': finfo, 'raw': len(rows), 'kept': len(kept), 'dropped': len(dropped), 'header': H,
           'kept_rows': [slim(r) for r in kept],
           'dropped_rows': [{**slim(r), 'keep_a': r['同父体保留的ASIN'], 'keep_s': r['保留ASIN的月销量']} for r in dropped]},
          os.path.join(wd, 'merge.json'))
    log(f'汇总去重完成：原始 {len(rows)} 行 -> 去重后 {len(kept)} 行（删除重复 {len(dropped)} 行，父体销售额校正 {nfix} 个）')
    return {'files': len([x for x in finfo if not x['skipped']]), 'skipped': len([x for x in finfo if x['skipped']]),
            'raw': len(rows), 'kept': len(kept), 'dropped': len(dropped), 'fixed': nfix}


def load_merged(cat, b):
    p = os.path.join(PT.out_dir(cat, b), '01_汇总去重.xlsx')
    if not os.path.exists(p): raise RuntimeError('还没有汇总去重结果，请先运行「汇总去重」')
    H, it = PT.read_sheet(p, '汇总去重')
    return H, [dict(zip(H, r)) for r in it]


# ---------------- 主图 ----------------
def _fetch(url):
    if not url: return url, '无链接'
    p = PT.path_of(url)
    if os.path.exists(p): return url, None
    err = ''
    for i in range(2):
        try:
            r = requests.get(url, timeout=10, headers={'User-Agent': 'Mozilla/5.0'})
            r.raise_for_status()
            im = Image.open(io.BytesIO(r.content)).convert('RGB'); im.thumbnail((160, 160))
            im.save(p, 'JPEG', quality=85); return url, None
        except Exception as e:
            err = str(e)[:120]; time.sleep(1 + i)
    return url, err


def _download(urls, threads, label):
    errs, done = {}, 0
    with ThreadPoolExecutor(threads) as ex:
        for u, e in ex.map(_fetch, urls):
            done += 1
            if e: errs[u] = e
            if done % 100 == 0 or done == len(urls):
                log(f'  {label}：{done}/{len(urls)}（失败 {len(errs)}）')
    return errs


def run_images(cat, b):
    H, rows = load_merged(cat, b)
    od, wd = PT.ensure(PT.out_dir(cat, b), PT.web_dir(cat, b), PT.IMGD)[:2]
    need = list(dict.fromkeys(r['商品主图'] for r in rows if r.get('商品主图') and not os.path.exists(PT.path_of(r['商品主图']))))
    cached = len(rows) - len(need)
    log(f'共 {len(rows)} 张主图，缓存已有 {cached}，需下载 {len(need)}')
    errs = _download(need, 16, '下载') if need else {}
    if errs:
        log(f'  {len(errs)} 张失败，5 秒后补下载一轮...'); time.sleep(5)
        errs = _download(list(errs), 4, '补下载')
    fails = [{'ASIN': r['ASIN'], '商品主图': r.get('商品主图'), '错误': errs.get(r.get('商品主图'), '无链接')}
             for r in rows if not r.get('商品主图') or r['商品主图'] in errs]
    log('  正在生成 02_主图_公式版 / 粘贴用txt / Excel直接打开版html ...')
    col = get_column_letter(H.index('商品主图') + 2)
    wb = openpyxl.Workbook(); w = wb.active; w.title = '汇总去重'
    write_sheet(w, ['主图公式'] + H, [{**r, '主图公式': f'="<table><img src="&{col}{n}&" height=50 width=50></table>"'}
                                     for n, r in enumerate(rows, start=2)], color='blue')
    safe_save(wb, os.path.join(od, '02_主图_公式版.xlsx'))
    with open(os.path.join(od, '02_主图公式结果_粘贴用.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(f'<table><img src={r.get("商品主图")} height=50 width=50></table>' for r in rows))
    e = lambda v: '' if v is None else html.escape(str(v))
    with open(os.path.join(od, '02_主图_Excel直接打开版.html'), 'w', encoding='utf-8') as f:
        f.write('<html><head><meta charset="utf-8"></head><body><table border=1><tr><th>主图</th>' + ''.join(f'<th>{e(h)}</th>' for h in H) + '</tr>')
        for r in rows:
            f.write(f'<tr style="height:52px"><td><img src="{e(r.get("商品主图"))}" height=50 width=50></td>' + ''.join(f'<td>{e(r.get(h))}</td>' for h in H) + '</tr>')
        f.write('</table></body></html>')
    log(f'  正在生成 02_主图_嵌图版.xlsx（{len(rows)} 张图嵌入，约1~2分钟）...')
    wb = openpyxl.Workbook(); w = wb.active; w.title = '汇总去重'
    write_sheet(w, ['主图'] + H, rows, color='blue', img_col='主图')
    if fails: write_sheet(wb.create_sheet('图片下载失败'), ['ASIN', '商品主图', '错误'], fails, color='red')
    safe_save(wb, os.path.join(od, '02_主图_嵌图版.xlsx'))
    jdump({'total': len(rows), 'cached': cached, 'downloaded': len(need) - len(errs), 'fails': fails}, os.path.join(wd, 'images.json'))
    log(f'主图完成：成功 {len(rows) - len(fails)}，失败 {len(fails)}（失败的下次运行会自动重试）')
    return {'total': len(rows), 'cached': cached, 'downloaded': len(need) - len(errs), 'fails': len(fails)}


# ---------------- 分类 ----------------
def classify_rows(cat, rows, cfg=None, lib=None, clf=None):
    """返回 groups{判定: [row+判定/原因/命中词/_规则判定/_规则原因]}"""
    cfg = cfg or C.load(cat); lib = C.load_lib(cat) if lib is None else lib
    clf = clf or Classifier(cfg); groups = collections.defaultdict(list); idx = C.lib_index(lib)
    for r in rows:
        d0, why0, hit = clf.classify(r.get('商品标题'), r.get('类目路径'), r.get('小类目'))
        d, why = d0, why0
        e, via = C.lib_get(lib, idx, r['ASIN'], r.get('父ASIN'))
        if e and e['判定'] != d0:
            src = f'同父体 {via} 的判定 · ' if via else ''
            d, why = e['判定'], f'{e.get("备注", "人工改判")}（{src}{e.get("批次", "")} · 规则原判: {d0}/{why0}）'
        groups[d].append({**r, '判定': d, '原因': why, '命中词': hit, '_规则判定': d0, '_规则原因': why0})
    for g in groups.values(): g.sort(key=lambda x: (x['原因'], -num(x['月销量'])))
    for d in ('保留', '边界', '剔除'): groups.setdefault(d, [])
    return groups


def _stats(groups, ds):
    out = [['判定', '原因', '数量']]
    for d in ds:
        for why, n in collections.Counter(x['原因'] for x in groups[d]).most_common(): out.append([d, why, n])
        out.append([d, '【小计】', len(groups[d])])
    return out


def run_classify(cat, b):
    cfg = C.load(cat); H, rows = load_merged(cat, b)
    od, wd = PT.ensure(PT.out_dir(cat, b), PT.web_dir(cat, b))
    groups = classify_rows(cat, rows, cfg)
    log(f'规则判定：保留 {len(groups["保留"])} · 边界 {len(groups["边界"])} · 剔除 {len(groups["剔除"])}，正在写 03_相关性筛选.xlsx（约1分钟）...')
    H3 = ['主图'] + reorder(H, ['判定', '原因', '命中词'])
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    st = _stats(groups, ('保留', '边界', '剔除')); st.append(['合计', '', sum(len(g) for g in groups.values())])
    write_kv(wb.create_sheet('统计'), st)
    for d, t in (('保留', '保留(相关)'), ('边界', '边界(不相关-待核查)'), ('剔除', '剔除(不相关)')):
        write_sheet(wb.create_sheet(t), H3, groups[d], color=COLOR[d], img_col='主图')
    safe_save(wb, os.path.join(od, '03_相关性筛选.xlsx'))
    allr = [x for d in ('保留', '边界', '剔除') for x in groups[d]]
    jdump({'rows': [{**slim(x), 'd0': x['_规则判定'], 'why0': x['_规则原因'], 'hit': x['命中词']} for x in allr]},
          os.path.join(wd, 'classify.json'))
    c0 = collections.Counter(x['_规则判定'] for x in allr)
    log(f'规则筛选完成（纯规则：保留 {c0["保留"]} · 边界 {c0["边界"]} · 剔除 {c0["剔除"]}）')
    return {'保留': c0['保留'], '边界': c0['边界'], '剔除': c0['剔除'],
            'final': {d: len(groups[d]) for d in ('保留', '边界', '剔除')}}


# ---------------- 导出 ----------------
def run_export(cat, b):
    cfg = C.load(cat); H, rows = load_merged(cat, b)
    od, wd = PT.ensure(PT.out_dir(cat, b), PT.web_dir(cat, b))
    lib = C.load_lib(cat)
    groups = classify_rows(cat, rows, cfg, lib)
    log(f'正在导出 04_最终结果_{b}.xlsx（{len(groups["保留"])} 条）...')
    keep = sorted(groups['保留'], key=lambda x: -num(x['月销量']))
    wb = openpyxl.Workbook(); w = wb.active; w.title = '最终结果'
    write_sheet(w, ['主图'] + reorder(H), keep, color='green', img_col='主图')
    safe_save(wb, os.path.join(od, f'04_最终结果_{b}.xlsx'))
    log(f'正在导出 05_剔除明细_{b}.xlsx ...')
    H5 = ['主图'] + reorder(H, ['ASIN', '原因', '命中词'])
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    write_kv(wb.create_sheet('统计'), _stats(groups, ('剔除', '边界')))
    write_sheet(wb.create_sheet('剔除'), H5, groups['剔除'], color='red', img_col='主图')
    write_sheet(wb.create_sheet('边界(不相关)'), H5, groups['边界'], color='amber', img_col='主图')
    safe_save(wb, os.path.join(od, f'05_剔除明细_{b}.xlsx'))
    allr = [x for d in ('保留', '边界', '剔除') for x in groups[d]]
    ov = [x for x in allr if x['判定'] != x['_规则判定']]
    idx = C.lib_index(lib); le = lambda x: C.lib_get(lib, idx, x['ASIN'], x.get('父ASIN'))[0] or {}
    jdump({'keep': [{**slim(x), 'why': x['原因']} for x in keep],
           'overrides': [{**slim(x), 'd0': x['_规则判定'], 'why0': x['_规则原因'], 'd': x['判定'],
                          'note': le(x).get('备注', ''), 'lb': le(x).get('批次', '')} for x in ov]},
          os.path.join(wd, 'export.json'))
    plus = sum(1 for x in ov if x['判定'] == '保留'); minus = sum(1 for x in ov if x['_规则判定'] == '保留')
    log(f'导出完成：最终保留 {len(keep)} 条（人工改判 {len(ov)} 条：改为保留 +{plus}，从保留改掉 -{minus}）')
    return {'keep': len(keep), 'border': len(groups['边界']), 'drop': len(groups['剔除']), 'overrides': len(ov),
            'plus': plus, 'minus': minus}


RUNNERS = {'merge': run_merge, 'images': run_images, 'classify': run_classify, 'export': run_export}


def run_step(cat, b, step):
    cfg = C.load(cat)
    t0 = time.time(); set_state(cat, b, step, status='running', error=None)
    try:
        stats = RUNNERS[step](cat, b)
    except Exception as e:
        set_state(cat, b, step, status='error', error=str(e)); raise
    st = load_state(cat, b)
    if step == 'merge': st['merge'] = {**st.get('merge', {}), 'time': now()}; jdump(st, state_path(cat, b))
    sig = current_sigs(cat, b, cfg)[step]
    set_state(cat, b, step, status='done', time=load_state(cat, b).get(step, {}).get('time') if step == 'merge' else now(),
              sig=sig, stats=stats, seconds=round(time.time() - t0), error=None)
    return stats
