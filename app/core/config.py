# 品类配置：读写 / 新建 / 模板
import os, json, glob, shutil, hashlib, copy, datetime
from . import paths as PT
from .rules import validate

REQUIRED_DEFAULT = ['ASIN', '父ASIN', '商品标题', '商品主图', '月销量', '类目路径', '小类目']

BLANK = {
    '名称': '', '描述': '',
    '必需列': REQUIRED_DEFAULT,
    '去重': {'分组列': '父ASIN', '排序列': ['月销量', '子体销量']},
    '词表': {'形态词': [], '特征词': [], '品类词': []},
    '规则': [],
    '兜底': {'形态词+特征词': {'判定': '保留', '原因': '目标商品'},
             '仅形态词': {'判定': '剔除', '原因': '形态符合但无特征词'},
             '特征词+品类词': {'判定': '边界', '原因': '有特征但形态不符'},
             '都不满足': {'判定': '剔除', '原因': '不相关'}},
    '分析': {'重点品牌': [], '价格段': [15, 25, 40, 60, 100]},
}


def list_cats():
    PT.ensure(PT.CATS)
    return sorted(os.path.basename(os.path.dirname(p)) for p in glob.glob(os.path.join(PT.CATS, '*', 'config.json')))


def load(cat):
    cfg = json.load(open(os.path.join(PT.cat_dir(cat), 'config.json'), encoding='utf-8'))
    for k, v in BLANK.items(): cfg.setdefault(k, copy.deepcopy(v))
    return cfg


def save(cat, cfg):
    errs = validate(cfg)
    if errs: return errs
    p = os.path.join(PT.cat_dir(cat), 'config.json')
    if os.path.exists(p):  # 留一份历史版本，改坏了可以找回
        hd = PT.ensure(os.path.join(PT.cat_dir(cat), '配置历史'))
        shutil.copy2(p, os.path.join(hd, datetime.datetime.now().strftime('config_%Y%m%d_%H%M%S.json')))
    json.dump(cfg, open(p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return []


def create(name, desc='', copy_from=None):
    name = PT.safe_name(name)
    d = PT.cat_dir(name)
    if os.path.exists(os.path.join(d, 'config.json')): raise ValueError(f'品类「{name}」已存在')
    cfg = load(copy_from) if copy_from else copy.deepcopy(BLANK)
    cfg['名称'] = name
    if desc: cfg['描述'] = desc
    PT.ensure(d, PT.batches_dir(name), PT.ref_dir(name), PT.report_dir(name))
    json.dump(cfg, open(os.path.join(d, 'config.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    json.dump({}, open(PT.lib_path(name), 'w', encoding='utf-8'))
    return name


def rules_hash(cfg):
    s = json.dumps({k: cfg.get(k) for k in ('必需列', '去重', '词表', '规则', '兜底')}, ensure_ascii=False, sort_keys=True)
    return hashlib.md5(s.encode()).hexdigest()[:12]


def load_lib(cat):
    p = PT.lib_path(cat)
    return json.load(open(p, encoding='utf-8')) if os.path.exists(p) else {}


def save_lib(cat, lib):
    p = PT.lib_path(cat); tmp = p + '.tmp'
    json.dump(lib, open(tmp, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    os.replace(tmp, p)


# 人工判定按「商品」生效：先按 ASIN 找；找不到再按父ASIN 找同父体其他子体的判定
# （不同月份同一父体可能保留了不同的子体，只按 ASIN 匹配会漏掉）
def lib_index(lib):
    idx = {}
    for a, e in lib.items():
        p = e.get('父ASIN')
        if p and (p not in idx or e.get('时间', '') > idx[p][1].get('时间', '')): idx[p] = (a, e)
    return idx


def lib_get(lib, idx, asin, parent):
    """返回 (判定条目, 来源ASIN)。来源ASIN 为 None 表示就是这个 ASIN 本身的判定"""
    e = lib.get(asin)
    if e: return e, None
    if parent and parent in idx: return idx[parent][1], idx[parent][0]
    return None, None


def fill_parents(cat, amap):
    """给判定库里缺父ASIN 的条目补上（amap: ASIN -> 父ASIN），返回补了几条"""
    lib = load_lib(cat); n = 0
    for a, e in lib.items():
        if not e.get('父ASIN') and amap.get(a): e['父ASIN'] = amap[a]; n += 1
    if n: save_lib(cat, lib)
    return n


def lib_hash(cat):
    p = PT.lib_path(cat)
    return hashlib.md5(open(p, 'rb').read()).hexdigest()[:12] if os.path.exists(p) else '-'
