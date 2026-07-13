import openpyxl
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

src = r'C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-19\s-bc2f7c49\r-6aa47711\输入-竞争店铺--棉咻咻旗舰店_2026-06-19.xlsx'
out = r'C:\Users\ALIENWARE\Desktop\竞店-类目链接词根分析.xlsx'

wb0 = openpyxl.load_workbook(src, data_only=True)
ws0 = wb0[wb0.sheetnames[0]]
rows = list(ws0.iter_rows(values_only=True))
items = []
for idx, r in enumerate(rows[1:], start=1):
    if not r or not r[0]:
        continue
    def num(v):
        try:
            return float(v or 0)
        except:
            return 0.0
    items.append({
        '序号': idx,
        '商品名称': str(r[0]),
        '商品ID': str(r[1]),
        '现价': num(r[4]),
        '收货人数': num(r[5]),
        '同款数': num(r[6]),
        '类目': str(r[7]),
    })

# 儿童贴身品类专属词表
func_terms = ['抗菌','透气','吸汗','不夹屁屁','不夹','防臭','超薄','网眼','凉感','速干','防滑']
material_terms = ['纯棉','棉质','冰丝','蚕丝']
ppl_terms = ['男童','女童','宝宝','婴儿','儿童','中大童','小学生','发育期']
scene_terms = ['夏季','夏天','春夏','薄款']
style_terms = ['短袜','中筒袜','船袜','三角','四角','平角','裤袜','连裤袜','安全裤','背心','吊带']
cert_terms = ['A类','AAA','抑菌']

category_rules = [
    ('儿童袜子', lambda t: '袜' in t and '裤袜' not in t and '连裤袜' not in t),
    ('儿童内裤', lambda t: '内裤' in t or '底裤' in t),
    ('婴儿袜', lambda t: '婴儿' in t and '袜' in t),
    ('裤袜/连裤袜', lambda t: '裤袜' in t or '连裤袜' in t),
    ('安全裤/打底裤', lambda t: '安全裤' in t or '打底裤' in t),
    ('家居服/睡裙', lambda t: '睡衣' in t or '家居服' in t or '睡裙' in t),
    ('防晒衣', lambda t: '防晒' in t),
    ('背心/吊带', lambda t: '背心' in t or '吊带' in t),
]

def pick_terms(title, terms):
    return [t for t in terms if t in title]

for item in items:
    title = item['商品名称']
    func = pick_terms(title, func_terms)
    material = pick_terms(title, material_terms)
    ppl = pick_terms(title, ppl_terms)
    scene = pick_terms(title, scene_terms)
    style = pick_terms(title, style_terms)
    cert = pick_terms(title, cert_terms)
    item['功能词根'] = '·'.join(func) if func else '-'
    item['材质词根'] = '·'.join(material) if material else '-'
    item['人群词根'] = '·'.join(ppl) if ppl else '-'
    item['场景词根'] = '·'.join(scene) if scene else '-'
    item['款式词根'] = '·'.join(style) if style else '-'
    item['认证词根'] = '·'.join(cert) if cert else '-'
    road = []
    if ppl:
        road.append(ppl[0])
    if scene:
        road.append(scene[0])
    if style:
        road.append(style[0])
    elif '内裤' in title:
        road.append('内裤')
    elif '袜' in title:
        road.append('袜子')
    item['词路组合'] = '-'.join(road) if road else '基础款'
    if item['同款数'] >= 50:
        item['竞争评级'] = '🔴红海'
    elif item['同款数'] >= 10:
        item['竞争评级'] = '🟠高竞争'
    elif item['同款数'] >= 3:
        item['竞争评级'] = '🟡中竞争'
    else:
        item['竞争评级'] = '🟢轻竞争'
    item['类目归属'] = [name for name, rule in category_rules if rule(title)]

# 词根体系总览
summary_blocks = []
term_groups = [
    ('【1】🔴功能词根', func_terms, '🔴功能词根'),
    ('【2】🟠材质词根', material_terms, '🟠材质词根'),
    ('【3】🟡人群词根', ppl_terms, '🟡人群词根'),
    ('【4】🟢场景词根', scene_terms, '🟢场景词根'),
    ('【5】🔵款式/认证词根', style_terms + cert_terms, '🔵款式/认证词根'),
]
for block_name, terms, cat_name in term_groups:
    rows_block = []
    no = 1
    for term in terms:
        arr = [x for x in items if term in x['商品名称']]
        if not arr:
            continue
        cnt = len(arr)
        ratio = f"{round(cnt / len(items) * 100, 1)}%"
        avg_recv = round(sum(x['收货人数'] for x in arr) / cnt, 1)
        avg_same = round(sum(x['同款数'] for x in arr) / cnt, 1)
        comp = '🟠高竞争' if avg_same >= 10 else ('🟡中竞争' if avg_same >= 3 else '🟢轻竞争')
        rows_block.append([no, term, cat_name, cnt, ratio, avg_recv, avg_same, comp])
        no += 1
    summary_blocks.append((block_name, rows_block))

# 词路top50
road_map = defaultdict(list)
for it in items:
    road_map[it['词路组合']].append(it)
road_rows = []
for road, arr in road_map.items():
    avg_recv = round(sum(x['收货人数'] for x in arr) / len(arr), 1)
    avg_same = round(sum(x['同款数'] for x in arr) / len(arr), 1)
    road_rows.append([0, road, len(arr), f"{round(len(arr) / len(items) * 100, 1)}%", avg_recv, avg_same, '🟠高竞争' if avg_same >= 10 else ('🟡中竞争' if avg_same >= 3 else '🟢轻竞争')])
road_rows.sort(key=lambda x: (-x[2], -x[4]))
for i, r in enumerate(road_rows[:50], start=1):
    r[0] = i

# 卖点分布
sellpoint_rules = [
    ('抗菌透气袜', lambda x: '抗菌' in x['功能词根'] and ('袜' in x['商品名称'])),
    ('网眼薄款袜', lambda x: ('网眼' in x['功能词根'] or '薄款' in x['场景词根']) and '袜' in x['商品名称']),
    ('发育期内裤', lambda x: '发育期' in x['人群词根'] and '内裤' in x['商品名称']),
    ('女童三角内裤', lambda x: '女童' in x['人群词根'] and '三角' in x['款式词根']),
    ('男童平角内裤', lambda x: '男童' in x['人群词根'] and ('平角' in x['款式词根'] or '四角' in x['款式词根'])),
    ('婴儿薄款袜', lambda x: '婴儿' in x['人群词根'] and '袜' in x['商品名称']),
    ('安全裤/打底裤', lambda x: '安全裤' in x['款式词根'] or '打底裤' in x['商品名称']),
]
point_rows = []
for name, rule in sellpoint_rules:
    arr = [x for x in items if rule(x)]
    if not arr:
        continue
    point_rows.append([0, name, len(arr), f"{round(len(arr) / len(items) * 100, 1)}%", round(sum(x['收货人数'] for x in arr) / len(arr), 1), '🟢强势' if len(arr) >= 20 else ('🟡中等' if len(arr) >= 5 else '🟠潜力')])
point_rows.sort(key=lambda x: (-x[2], -x[4]))
for i, r in enumerate(point_rows, start=1):
    r[0] = i

# 全部明细
all_detail_rows = []
for it in items:
    all_detail_rows.append([
        it['序号'], it['商品名称'], int(it['收货人数']), round(it['现价'], 2), int(it['同款数']), it['功能词根'], it['材质词根'],
        it['人群词根'], it['场景词根'], it['款式词根'], it['认证词根'], it['竞争评级'], it['词路组合']
    ])

category_data = defaultdict(list)
for it in items:
    for cat in it['类目归属']:
        category_data[cat].append(it)

wb = Workbook()
wb.remove(wb.active)

thin = Side(style='thin', color='D9D9D9')
title_fill = PatternFill('solid', fgColor='7F6000')
header_fill = PatternFill('solid', fgColor='1F4E78')
sub_fill = PatternFill('solid', fgColor='EAF2F8')
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)
title_font = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
header_font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
body_font = Font(name='微软雅黑', size=10)
sub_font = Font(name='微软雅黑', size=10, bold=True)

def base_style(ws, title, merge_to=8):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=merge_to)
    c = ws.cell(1, 1, title)
    c.fill = title_fill
    c.font = title_font
    c.alignment = center
    ws.freeze_panes = 'A4'

def style_cell(cell, header=False, sub=False, left_align=False):
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.alignment = left if left_align else center
    if header:
        cell.fill = header_fill
        cell.font = header_font
    elif sub:
        cell.fill = sub_fill
        cell.font = sub_font
    else:
        cell.font = body_font

# 1-词根体系总览
ws = wb.create_sheet('1-词根体系总览')
base_style(ws, '📊 竞店 - 类目链接词根分析', 8)
row = 3
for block_name, block_rows in summary_blocks:
    ws.cell(row, 1, block_name)
    for c in range(1, 9):
        style_cell(ws.cell(row, c), sub=True, left_align=(c == 1))
    row += 1
    headers = ['序号', '词根', '类别', '链接数', '占比', '均收货', '均同款', '竞争评级']
    for i, h in enumerate(headers, start=1):
        ws.cell(row, i, h)
        style_cell(ws.cell(row, i), header=True)
    row += 1
    for r in block_rows:
        for i, v in enumerate(r, start=1):
            ws.cell(row, i, v)
            style_cell(ws.cell(row, i), left_align=(i in [2, 3]))
        row += 1
    row += 1

# 2-词路分布TOP50
ws = wb.create_sheet('2-词路分布TOP50')
base_style(ws, '📊 竞店 - 词路分布TOP50', 7)
headers = ['排名', '词路组合', '链接数', '占比', '均收货', '均同款', '竞争评级']
for i, h in enumerate(headers, start=1):
    ws.cell(3, i, h)
    style_cell(ws.cell(3, i), header=True)
for r_idx, r in enumerate(road_rows[:50], start=4):
    for i, v in enumerate(r, start=1):
        ws.cell(r_idx, i, v)
        style_cell(ws.cell(r_idx, i), left_align=(i == 2))

# 3-营销卖点分布
ws = wb.create_sheet('3-营销卖点分布')
base_style(ws, '📊 竞店 - 营销卖点分布', 6)
headers = ['序号', '卖点组合', '链接数', '占比', '均收货', '评级']
for i, h in enumerate(headers, start=1):
    ws.cell(3, i, h)
    style_cell(ws.cell(3, i), header=True)
for r_idx, r in enumerate(point_rows, start=4):
    for i, v in enumerate(r, start=1):
        ws.cell(r_idx, i, v)
        style_cell(ws.cell(r_idx, i), left_align=(i == 2))

# 4-链接词根拆解明细
ws = wb.create_sheet('4-链接词根拆解明细')
base_style(ws, '📊 竞店 - 链接词根拆解明细（共{}条）'.format(len(items)), 13)
headers = ['序号', '商品名称', '收货人数', '现价', '同款数', '🔴功能词根', '🟠材质词根', '🟡人群词根', '🟢场景词根', '🔵款式词根', '认证词根', '竞争评级', '词路组合']
for i, h in enumerate(headers, start=1):
    ws.cell(3, i, h)
    style_cell(ws.cell(3, i), header=True)
for r_idx, r in enumerate(all_detail_rows, start=4):
    for i, v in enumerate(r, start=1):
        ws.cell(r_idx, i, v)
        style_cell(ws.cell(r_idx, i), left_align=(i in [2, 6, 7, 8, 9, 10, 11, 13]))

sheet_order = ['儿童袜子', '儿童内裤', '婴儿袜', '裤袜/连裤袜', '安全裤/打底裤', '家居服/睡裙', '防晒衣', '背心/吊带']
sheet_name_map = {
    '裤袜/连裤袜': '裤袜连裤袜',
    '安全裤/打底裤': '安全裤打底裤',
    '家居服/睡裙': '家居服睡裙',
    '背心/吊带': '背心吊带',
}
for cat in sheet_order:
    arr = category_data.get(cat, [])
    if not arr:
        continue
    sheet_title = sheet_name_map.get(cat, cat)
    ws = wb.create_sheet(sheet_title)
    base_style(ws, f'📊 竞店 - {cat}（共{len(arr)}条）', 13)
    total_recv = int(sum(x['收货人数'] for x in arr)) if arr else 0
    avg_price = round(sum(x['现价'] for x in arr) / len(arr), 1) if arr else 0
    avg_same = round(sum(x['同款数'] for x in arr) / len(arr), 1) if arr else 0
    top = max(arr, key=lambda x: x['收货人数']) if arr else None
    top_text = f"总收货{total_recv} | 均价¥{avg_price} | 均同款{avg_same}"
    if top:
        top_text += f" | TOP1: {top['商品名称'][:40]}({int(top['收货人数'])}收货)"
    ws.cell(3, 1, top_text)
    for c in range(1, 14):
        style_cell(ws.cell(3, c), sub=True, left_align=(c == 1))
    headers = ['序号', '商品名称', '收货人数', '现价', '同款数', '🔴功能词根', '🟠材质词根', '🟡人群词根', '🟢场景词根', '🔵款式词根', '认证词根', '竞争评级', '词路组合']
    for i, h in enumerate(headers, start=1):
        ws.cell(4, i, h)
        style_cell(ws.cell(4, i), header=True)
    row = 5
    arr = sorted(arr, key=lambda x: (-x['收货人数'], x['现价']))
    for n, it in enumerate(arr, start=1):
        values = [n, it['商品名称'], int(it['收货人数']), round(it['现价'], 2), int(it['同款数']), it['功能词根'], it['材质词根'], it['人群词根'], it['场景词根'], it['款式词根'], it['认证词根'], it['竞争评级'], it['词路组合']]
        for i, v in enumerate(values, start=1):
            ws.cell(row, i, v)
            style_cell(ws.cell(row, i), left_align=(i in [2, 6, 7, 8, 9, 10, 11, 13]))
        row += 1

for ws in wb.worksheets:
    widths = {}
    for row in ws.iter_rows():
        for c in row:
            txt = '' if c.value is None else str(c.value)
            widths[c.column] = max(widths.get(c.column, 0), min(max(len(txt) + 2, 10), 45))
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    for r in range(1, ws.max_row + 1):
        ws.row_dimensions[r].height = 23

wb.save(out)
print(out)
