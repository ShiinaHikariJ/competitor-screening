# 共用表格样式：表头、列宽、数字格式、斑马纹、主图嵌入
import os
from .paths import path_of, IMGD
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter




FONT = '微软雅黑'
HEAD_COLORS = {'blue': '1F4E78', 'green': '375623', 'amber': '7F6000', 'red': '843C0C', 'gray': '404040'}
ZEBRA = 'F5F8FC'
thin = Side(style='thin', color='D9D9D9')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

# 关键列前置顺序
KEY_COLS = ['ASIN', '父ASIN', '品牌', '商品标题', '月销量', '月销售额($)', '价格($)', '评分', '评分数',
            '小类目', '上架时间', '商品详情页链接']
WIDTH = {'主图': 13, '主图公式': 30, '判定': 8, '原因': 26, '命中词': 14, '人工复核(填写改判)': 14, '来源文件': 18,
         'ASIN': 13, '父ASIN': 13, 'SKU': 18, '品牌': 14, '商品标题': 55, '亮点': 40, '详细参数': 40,
         '商品详情页链接': 22, '商品主图': 22, '品牌链接': 18, '类目路径': 30, '大类目': 18, '小类目': 22,
         '月销量': 9, '月销售额($)': 12, '价格($)': 9, '评分': 7, '评分数': 9, '上架时间': 11, '卖家信息': 18,
         'BuyBox卖家': 16, '卖家首页': 18, 'AC关键词': 18}
PCT = {'大类BSR增长率', '销量环比增长率', '销量同比增长率', '留评率', '毛利率'}
MONEY = {'月销售额($)', '子体销售额($)', '价格($)', 'prime价格($)', 'FBA($)', '买家运费($)'}
INT = {'月销量', '子体销量', '大类BSR', '大类BSR增长数', '评分数', '月新增评分数', '上架天数', '变体数', 'Q&A', '卖家数'}
WRAP = {'商品标题', '原因', '亮点', '详细参数', '类目路径'}



def reorder(header, front=()):
    """返回新列顺序（列名列表）：front + KEY_COLS + 其余"""
    order = list(front)
    order += [c for c in KEY_COLS if c in header and c not in order]
    order += [c for c in header if c not in order]
    return order


def write_sheet(ws, header, rows, color='blue', img_col=None, url_key='商品主图', zebra=True):
    """header: 列名列表; rows: dict 列表（列名->值）。img_col: 放图片的列名（值留空）"""
    ws.append(header)
    hf = PatternFill('solid', fgColor=HEAD_COLORS[color])
    for c in ws[1]:
        c.font = Font(name=FONT, bold=True, color='FFFFFF', size=10)
        c.fill = hf
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[1].height = 30
    zf = PatternFill('solid', fgColor=ZEBRA)
    body_font = Font(name=FONT, size=10)
    link_font = Font(name=FONT, size=10, color='0563C1', underline='single')
    for i, r in enumerate(rows, start=2):
        ws.append([None if h == img_col else r.get(h) for h in header])
        ws.row_dimensions[i].height = 62 if img_col else 30
        for j, h in enumerate(header, start=1):
            c = ws.cell(i, j)
            c.border = BORDER
            c.font = body_font
            c.alignment = Alignment(vertical='center', wrap_text=h in WRAP,
                                    horizontal='center' if h in ('判定', '主图', 'ASIN', '父ASIN', '评分') else None)
            if zebra and i % 2 == 1:
                c.fill = zf
            v = c.value
            if isinstance(v, str) and v.startswith('http') and h != '主图公式':
                c.hyperlink = v; c.font = link_font
            if isinstance(v, (int, float)):
                if h in PCT: c.number_format = '0.0%'
                elif h in MONEY: c.number_format = '$#,##0.00'
                elif h in INT: c.number_format = '#,##0'
        if img_col:
            u = r.get(url_key)
            p = path_of(u) if u else None
            if p and os.path.exists(p):
                img = XLImage(p); s = 78 / max(img.width, img.height)
                img.width, img.height = int(img.width * s), int(img.height * s)
                col = get_column_letter(header.index(img_col) + 1)
                ws.add_image(img, f'{col}{i}')
    for j, h in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(j)].width = WIDTH.get(h, 12)
    freeze = header.index('商品标题') + 2 if '商品标题' in header and header.index('商品标题') < 12 else 2
    ws.freeze_panes = ws.cell(2, min(freeze, 6))
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.zoomScale = 90


def write_kv(ws, rows, color='gray'):
    """统计/说明类小表"""
    write_sheet(ws, rows[0], [dict(zip(rows[0], r)) for r in rows[1:]], color=color, zebra=True)
    for j in range(1, len(rows[0]) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 40 if j == 2 else 16
    ws.freeze_panes = 'A2'
