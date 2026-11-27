# 通用分类引擎：按品类配置里的「规则」从上到下匹配，命中第一条即给出判定；都不命中走「兜底」
#
# 关键词写法：
#   普通词         按整词匹配（不区分大小写），可以用正则片段，如 off[- ]?road、monitors?
#   re:开头        原样正则，不加整词边界，如 re:lights?[\s-]?bars?\b
# 规则字段：
#   名称 / 类型(标题|类目路径|小类目) / 关键词 / 判定(剔除|边界|保留|边界或剔除) / 剔除原因
#   需形态词 / 需特征词            标题里同时要有形态词/特征词，规则才生效
#   排除词                         标题含这些词时本规则不生效
#   排除规则                       标题命中这些规则（按名称）的关键词时本规则不生效
#   强标题跳过 / 强标题仍生效词    标题同时含形态词+特征词时跳过本规则，除非命中“仍生效词”
#   边界或剔除                     标题含特征词 → 边界，否则 → 剔除（原因用「剔除原因」，没填用名称）
import re

DECISIONS = ('保留', '边界', '剔除')
FIELDS = ('标题', '类目路径', '小类目')
FALLBACK_KEYS = ('形态词+特征词', '仅形态词', '特征词+品类词', '都不满足')


def compile_words(words, field='标题'):
    ws = [w.strip() for w in (words or []) if w and w.strip()]
    if not ws: return None
    plain = [w for w in ws if not w.startswith('re:')]
    raw = [w[3:] for w in ws if w.startswith('re:')]
    if field == '类目路径':  # 类目路径按“开头是”匹配
        return re.compile('^(' + '|'.join(plain + raw) + ')', re.I)
    if field == '小类目':    # 小类目按“包含”匹配
        return re.compile('|'.join(plain + raw), re.I)
    parts = ([r'\b(' + '|'.join(plain) + r')\b'] if plain else []) + raw
    return re.compile('|'.join(parts), re.I)


def validate(cfg):
    """返回错误列表（空 = 没问题）"""
    errs = []
    w = cfg.get('词表', {})
    for k in ('形态词', '特征词', '品类词'):
        try: compile_words(w.get(k))
        except re.error as e: errs.append(f'词表「{k}」正则错误：{e}')
    names = set()
    for i, r in enumerate(cfg.get('规则', []), 1):
        tag = f'第{i}条规则「{r.get("名称", "")}」'
        if not r.get('名称'): errs.append(f'第{i}条规则没有名称')
        if r.get('类型', '标题') not in FIELDS: errs.append(f'{tag}类型无效')
        if r.get('判定') not in DECISIONS + ('边界或剔除',): errs.append(f'{tag}判定无效')
        if not [x for x in r.get('关键词', []) if x.strip()]: errs.append(f'{tag}没有关键词')
        for k in ('关键词', '强标题仍生效词'):
            try: compile_words(r.get(k), r.get('类型', '标题'))
            except re.error as e: errs.append(f'{tag}「{k}」正则错误：{e}')
        try: compile_words(r.get('排除词'))
        except re.error as e: errs.append(f'{tag}「排除词」正则错误：{e}')
        names.add(r.get('名称'))
    for i, r in enumerate(cfg.get('规则', []), 1):
        for n in r.get('排除规则', []):
            if n not in names: errs.append(f'第{i}条规则的排除规则「{n}」不存在')
    fb = cfg.get('兜底', {})
    for k in FALLBACK_KEYS:
        if fb.get(k, {}).get('判定') not in DECISIONS: errs.append(f'兜底「{k}」判定无效')
    return errs


class Classifier:
    def __init__(self, cfg):
        w = cfg.get('词表', {})
        self.BAR = compile_words(w.get('形态词')); self.FEAT = compile_words(w.get('特征词'))
        self.GEN = compile_words(w.get('品类词'))
        self.fb = cfg.get('兜底', {})
        self.rules, byname = [], {}
        for r in cfg.get('规则', []):
            if not r.get('启用', True): continue
            fld = r.get('类型', '标题')
            cr = dict(r, 类型=fld, _p=compile_words(r.get('关键词'), fld), _ex=compile_words(r.get('排除词')),
                      _keep=compile_words(r.get('强标题仍生效词'), fld))
            if cr['_p'] is None: continue
            self.rules.append(cr)
            if fld == '标题': byname.setdefault(r['名称'], cr['_p'])
        for cr in self.rules:
            cr['_exr'] = [byname[n] for n in cr.get('排除规则', []) if n in byname]

    def classify(self, title, cat_path, subcat):
        """返回 (判定, 原因, 命中词)"""
        t, cat, sub = title or '', cat_path or '', subcat or ''
        b = self.BAR.search(t) if self.BAR else None
        f = self.FEAT.search(t) if self.FEAT else None
        strong = bool(b and f)
        for r in self.rules:
            fld = r['类型']; val = t if fld == '标题' else cat if fld == '类目路径' else sub
            m = r['_p'].search(val)
            if not m: continue
            if r.get('需形态词') and not b: continue
            if r.get('需特征词') and not f: continue
            if r['_ex'] and r['_ex'].search(t): continue
            if any(p.search(t) for p in r['_exr']): continue
            if r.get('强标题跳过') and strong and not (r['_keep'] and r['_keep'].search(val)): continue
            hit = m.group(0) if fld == '标题' else (cat.split(':')[0] if fld == '类目路径' else sub)
            d = r['判定']
            if d == '边界或剔除':
                return ('边界', r['名称'], hit) if f else ('剔除', r.get('剔除原因') or r['名称'], hit)
            return d, r['名称'], hit
        def fb(k, hit):
            x = self.fb.get(k, {}); return x.get('判定', '剔除'), x.get('原因', k), hit
        if b and f: return fb('形态词+特征词', b.group(0))
        if b: return fb('仅形态词', b.group(0))
        if f and self.GEN and self.GEN.search(t): return fb('特征词+品类词', f.group(0))
        return fb('都不满足', '')
