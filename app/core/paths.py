# 目录约定
#   竞品筛选系统/
#     图片缓存/                       所有品类共用
#     品类/<品类>/config.json         品类配置（规则、品牌组等）
#     品类/<品类>/人工判定库.json
#     品类/<品类>/参考图/
#     品类/<品类>/批次/<批次>/原始/    卖家精灵导出的表
#     品类/<品类>/批次/<批次>/output/  01~05 Excel 中间结果
#     品类/<品类>/批次/<批次>/web/     网页查看用的中间结果 + 运行日志 + state.json
#     品类/<品类>/分析/
import os, re, hashlib

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
IMGD = os.path.join(ROOT, '图片缓存')
CATS = os.path.join(ROOT, '品类')
BAD = re.compile(r'[\\/:*?"<>|]')


def safe_name(s):
    s = BAD.sub('_', (s or '').strip()).strip('. ')
    if not s: raise ValueError('名称不能为空')
    return s


def img_name(url):
    return hashlib.md5(url.encode()).hexdigest()[:16] + '.jpg'


def path_of(url):
    return os.path.join(IMGD, img_name(url))


def cat_dir(cat): return os.path.join(CATS, cat)
def lib_path(cat): return os.path.join(CATS, cat, '人工判定库.json')
def ref_dir(cat): return os.path.join(CATS, cat, '参考图')
def report_dir(cat): return os.path.join(CATS, cat, '分析')
def batches_dir(cat): return os.path.join(CATS, cat, '批次')
def batch_dir(cat, b): return os.path.join(CATS, cat, '批次', b)
def raw_dir(cat, b): return os.path.join(CATS, cat, '批次', b, '原始')
def out_dir(cat, b): return os.path.join(CATS, cat, '批次', b, 'output')
def web_dir(cat, b): return os.path.join(CATS, cat, '批次', b, 'web')


def ensure(*ds):
    for d in ds: os.makedirs(d, exist_ok=True)
    return ds[0] if len(ds) == 1 else ds


def read_sheet(path, sheet=None):
    """读取 Excel 一个 sheet（只读模式），返回 (表头, 行列表)，读完立即关闭文件，避免占用"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        h = list(next(it, []))
        return h, list(it)
    finally:
        wb.close()


def read_tables(path, required):
    """读取一个工作簿里所有含必需列的 sheet（支持多个表合在一个文件的不同 sheet 里）。
    返回 (表列表[(sheet名, 表头, 数据行)], 缺列信息{sheet名: 缺的列})。
    数据行会跳过空行和中间重复出现的表头行（多张表直接上下拼接时常见）。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        out, miss = [], {}
        for ws in wb.worksheets:
            it = ws.iter_rows(values_only=True)
            h = list(next(it, []) or [])
            m = [k for k in required if k not in h]
            if m: miss[ws.title] = m; continue
            ia = h.index('ASIN')
            rows = [r for r in it if r and len(r) > ia and r[ia] and str(r[ia]).strip() != 'ASIN']
            out.append((ws.title, h, rows))
        return out, miss
    finally:
        wb.close()
