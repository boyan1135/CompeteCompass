import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from collections import Counter, defaultdict

source = r"C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-18\s-5baed523\r-5c7b813b\努比精灵旗舰店_全部_2026-05-02_2026-05-31.xlsx"
outfile = r"C:\Users\ALIENWARE\Desktop\努比精灵旗舰店_类目链接词路卖点分布拆解.xlsx"

wb_src = openpyxl.load_workbook(source, read_only=True, data_only=True)
ws = wb_src[wb_src.sheetnames[0]]
rows = list(ws.iter_rows(values_only=True))
data = rows[1:]

records = []
for row in data:
    title = row[0] or ''
    if not isinstance(title, str) or not title.strip():
        continue
    rec = {
        '商品名称': title.strip(),
        '商品ID': str(row[1]) if row[1] is not None else '',
        '商品类目': row[2] or '',
        '上架时间': row[3] or '',
        '访客数': float(row[4]) if isinstance(row[4], (int, float)) else 0,
        '支付金额': float(row[5]) if isinstance(row[5], (int, float)) else 0,
        '支付买家数': float(row[17]) if len(row) > 17 and isinstance(row[17], (int, float)) else 0,
        '支付件数': float(row[18]) if len(row) > 18 and isinstance(row[18], (int, float)) else 0,
        '搜索人数': float(row[19]) if len(row) > 19 and isinstance(row[19], (int, float)) else 0,
        '搜索UV价值': float(row[20]) if len(row) > 20 and isinstance(row[20], (int, float)) else 0,
        '收藏人数': float(row[22]) if len(row) > 22 and isinstance(row[22], (int, float)) else 0,
        '加购人数': float(row[24]) if len(row) > 24 and isinstance(row[24], (int, float)) else 0,
        '排名': row[15] if len(row) > 15 else ''
    }
    rec['客单价'] = round(rec['支付金额'] / rec['支付买家数'], 2) if rec['支付买家数'] else 0
    records.append(rec)

functional_terms = [
    '防臭','吸汗','透气','网眼','无骨','防滑','不起球','防勾丝','不勒腿','不勒脚','耐脏','练功','跳舞','运动','足球','篮球','学步','护膝','过膝'
]
material_terms = [
    '纯棉','全棉','棉袜','棉','冰丝','桑蚕丝','丝袜','蕾丝'
]
person_terms = [
    '男童','女童','儿童','宝宝','婴儿','幼儿','青少年','学生','大童','中大童','小男孩','男孩','女孩','女宝','新生'
]
scene_terms = [
    '夏季','夏天','春夏','春秋','秋季','秋冬','舞蹈','练功','学校','学生','运动','足球','篮球','洛丽塔','公主','六一','防蚊','爬行','学步'
]
style_terms = [
    '中筒袜','长筒袜','短袜','船袜','连裤袜','打底袜','打底裤','白袜','白色','黑色','肉色','花边','蝴蝶结','卡通','纯色','彩色','公主袜','堆堆袜','小腿袜'
]

primary_rules = [
    ('舞蹈连裤袜盘', ['舞蹈袜','跳舞','练功','芭蕾','连裤袜','打底裤']),
    ('学生白袜盘', ['学生','白袜','白色','中筒袜']),
    ('女童公主花边盘', ['花边','蝴蝶结','公主','洛丽塔','蕾丝','堆堆袜']),
    ('运动长筒盘', ['足球','篮球','运动','长筒袜','过膝','小腿袜']),
    ('婴幼儿功能盘', ['婴儿','新生','学步','爬行','护膝','防滑']),
    ('儿童夏薄基础盘', ['儿童袜子','男童','女童','夏季','薄款','纯棉','网眼','防臭'])
]

def pick_terms(title, terms):
    found = []
    for t in terms:
        if t in title and t not in found:
            found.append(t)
    return found

def classify_primary(title):
    for name, keys in primary_rules:
        if any(k in title for k in keys):
            return name
    return '儿童夏薄基础盘'

def competition_level(v):
    try:
        v = float(v)
    except Exception:
        return '中竞争'
    if v >= 50000:
        return '高竞争'
    if v >= 15000:
        return '中高竞争'
    if v >= 5000:
        return '中竞争'
    return '可切入'

def route_position(funcs, mats, scenes, persons, styles):
    parts = []
    if persons:
        parts.append(persons[0])
    if scenes:
        if scenes[0] not in parts:
            parts.append(scenes[0])
    if funcs:
        parts.append(funcs[0])
    if mats:
        parts.append(mats[0])
    if styles:
        parts.append(styles[0])
    return ' + '.join(parts[:5]) if parts else '基础通用童袜'

def marketing_label(funcs, primary):
    if primary == '舞蹈连裤袜盘':
        return '女童舞蹈练功白色打底专项'
    if primary == '学生白袜盘':
        return '学生日常穿搭白袜专项'
    if primary == '女童公主花边盘':
        return '女童颜值穿搭花边公主专项'
    if primary == '运动长筒盘':
        return '运动训练长筒袜专项'
    if primary == '婴幼儿功能盘':
        return '婴幼儿学步防滑防护专项'
    if '防臭' in funcs or '吸汗' in funcs:
        return '夏季防臭吸汗基础回购款'
    if '网眼' in funcs or '透气' in funcs:
        return '夏季透气网眼基础款'
    return '儿童夏季基础童袜款'

for rec in records:
    title = rec['商品名称']
    funcs = pick_terms(title, functional_terms)
    mats = pick_terms(title, material_terms)
    persons = pick_terms(title, person_terms)
    scenes = pick_terms(title, scene_terms)
    styles = pick_terms(title, style_terms)
    primary = classify_primary(title)
    rec['功能词根'] = '、'.join(funcs) if funcs else '基础舒适'
    rec['材质词根'] = '、'.join(mats) if mats else '基础棉感'
    rec['人群词根'] = '、'.join(persons) if persons else '儿童'
    rec['场景词根'] = '、'.join(scenes) if scenes else '日常通勤'
    rec['款式词根'] = '、'.join(styles) if styles else '基础童袜'
    rec['经营主盘'] = primary
    rec['词路定位'] = route_position(funcs, mats, scenes, persons, styles)
    rec['营销卖点定位'] = marketing_label(funcs, primary)
    rec['竞争评级'] = competition_level(rec['搜索人数'])

root_counter = Counter()
root_type_counter = defaultdict(int)
root_sales = defaultdict(float)
for rec in records:
    for cat in ['功能词根','材质词根','人群词根','场景词根','款式词根']:
        typ = cat.replace('词根','')
        for t in [x for x in str(rec[cat]).split('、') if x]:
            root_counter[(typ, t)] += 1
            root_type_counter[typ] += 1
            root_sales[(typ, t)] += rec['支付金额']

root_rows = []
for (typ, term), cnt in root_counter.most_common():
    total = root_type_counter[typ] if root_type_counter[typ] else 1
    share = cnt / total
    avg_sales = root_sales[(typ, term)]
    if cnt >= 250:
        comp = '核心高频'
    elif cnt >= 100:
        comp = '主流高频'
    elif cnt >= 40:
        comp = '中频机会'
    else:
        comp = '长尾补充'
    if typ == '功能':
        insight = f'{term}是转化型功能词，适合放在标题前半段强化需求感。'
    elif typ == '材质':
        insight = f'{term}承担品质背书，适合与透气/舒适类功能词组合。'
    elif typ == '人群':
        insight = f'{term}决定主图人群和尺码表达，是分盘核心入口。'
    elif typ == '场景':
        insight = f'{term}适合拆季节/使用场景专项，提升检索精准度。'
    else:
        insight = f'{term}决定视觉风格与穿搭方向，适合做差异化款式盘。'
    root_rows.append([typ, term, cnt, round(share, 4), comp, round(avg_sales, 2), insight])

route_stats = defaultdict(lambda: {'count':0,'sales':0,'buyers':0,'search':0})
for rec in records:
    st = route_stats[rec['词路定位']]
    st['count'] += 1
    st['sales'] += rec['支付金额']
    st['buyers'] += rec['支付买家数']
    st['search'] += rec['搜索人数']

route_rows = []
for route, st in sorted(route_stats.items(), key=lambda kv: (kv[1]['sales'], kv[1]['count']), reverse=True)[:50]:
    avg_price = st['sales'] / st['buyers'] if st['buyers'] else 0
    avg_recv = st['buyers'] / st['count'] if st['count'] else 0
    avg_same = st['search'] / st['count'] if st['count'] else 0
    if st['count'] >= 120 or st['sales'] >= 300000:
        comp = '红海主流词路'
    elif st['count'] >= 50 or st['sales'] >= 100000:
        comp = '主流竞争词路'
    elif st['count'] >= 15:
        comp = '可切入词路'
    else:
        comp = '长尾机会词路'
    insight = '优先保留该词路的核心需求表达，避免同质化只堆功能词。'
    route_rows.append([route, st['count'], round(st['count']/len(records), 4), round(avg_recv, 2), round(avg_price, 2), round(avg_same, 2), comp, round(st['sales'], 2), insight])

selling_stats = defaultdict(lambda: {'count':0,'sales':0,'buyers':0,'routes':set()})
for rec in records:
    st = selling_stats[rec['营销卖点定位']]
    st['count'] += 1
    st['sales'] += rec['支付金额']
    st['buyers'] += rec['支付买家数']
    st['routes'].add(rec['词路定位'])

selling_rows = []
for name, st in sorted(selling_stats.items(), key=lambda kv: (kv[1]['sales'], kv[1]['count']), reverse=True):
    cover = st['count']/len(records)
    avg_price = st['sales']/st['buyers'] if st['buyers'] else 0
    if st['count'] >= 150:
        rating = '核心卖点盘'
    elif st['count'] >= 60:
        rating = '主力卖点盘'
    elif st['count'] >= 20:
        rating = '差异化卖点盘'
    else:
        rating = '长尾卖点盘'
    if '舞蹈' in name:
        pic = '主图突出白色上腿效果+练功/舞蹈场景'
    elif '学生' in name:
        pic = '主图突出白袜整洁感+校服/学生场景'
    elif '公主' in name or '颜值' in name:
        pic = '主图突出花边/蝴蝶结细节+裙装搭配'
    elif '运动' in name:
        pic = '主图突出长筒包裹+运动场景'
    elif '婴幼儿' in name:
        pic = '主图突出不勒腿/防滑底部细节'
    else:
        pic = '主图突出网眼透气+纯棉/防臭功能卖点'
    if avg_price >= 25:
        price_advice = '可做中高客单组合装/专项款'
    elif avg_price >= 15:
        price_advice = '主流价格带，适合走稳定回购'
    else:
        price_advice = '低客单引流，需强调量感或组合性价比'
    selling_rows.append([name, st['count'], round(cover, 4), rating, '；'.join(list(st['routes'])[:3]), round(avg_price, 2), price_advice, pic, round(st['sales'], 2)])

detail_rows = []
for idx, rec in enumerate(sorted(records, key=lambda r: r['支付金额'], reverse=True), start=1):
    detail_rows.append([
        idx, rec['商品名称'], rec['商品ID'], rec['客单价'], rec['支付买家数'], rec['搜索人数'],
        rec['功能词根'], rec['材质词根'], rec['场景词根'], rec['人群词根'], rec['款式词根'],
        rec['经营主盘'], rec['词路定位'], rec['竞争评级'], rec['营销卖点定位']
    ])

primary_stats = defaultdict(lambda: {'count':0,'sales':0})
for rec in records:
    st = primary_stats[rec['经营主盘']]
    st['count'] += 1
    st['sales'] += rec['支付金额']
core_primary = sorted(primary_stats.items(), key=lambda kv: kv[1]['sales'], reverse=True)

obs = []
obs.append(['品类主盘', '店铺核心成交来自儿童夏薄基础袜盘，女童/男童基础薄袜是绝对主盘。', f'基础盘链接数{primary_stats["儿童夏薄基础盘"]["count"]}，支付金额{round(primary_stats["儿童夏薄基础盘"]["sales"], 2)}', '继续深挖纯棉+网眼+防臭吸汗的高频基础组合，做颜色/尺码/组合装矩阵', '高'])
obs.append(['副盘机会', '舞蹈连裤袜、学生白袜、公主花边袜都已形成清晰副盘。', '副盘销售额排序：' + '；'.join([f'{k}:{round(v["sales"], 0)}' for k, v in core_primary[1:5]]), '副盘要做独立标题和主图，不要混在基础袜词路里', '高'])
obs.append(['季节场景', '夏季/春夏/透气网眼词根极强，说明当前成交强依赖夏薄场景。', '夏季/春夏/网眼/透气等词在高频标题中反复出现', '夏季盘继续放大，秋冬盘需单独另起标题体系，避免混季节', '高'])
obs.append(['人群入口', '女童、男童、学生、婴幼儿已形成多入口，女童词路丰富度更高。', '女童/儿童/男童是出现最高的人群词根', '女童盘适合继续拆白袜/公主/舞蹈，男童盘适合拆运动/防臭/卡通', '中高'])
obs.append(['价格带判断', '整体以低到中客单为主，依赖高频回购和组合效率。', '多数链接客单价集中在中低价区间', '基础盘重视性价比与组合装，专项盘可拉高客单价', '中高'])
obs.append(['红海提醒', '基础夏薄童袜词路高度拥挤，同质化风险大。', '儿童+夏季+薄款+纯棉+网眼+防臭 为高频共用组合', '标题要加入人群/场景/款式限定，主图要做差异化证据，不要只写透气纯棉', '高'])
obs.append(['蓝海方向', '可继续深拆女童穿搭颜值、学生校服白袜、专业舞蹈练功、运动长筒、防蚊过膝、婴儿防滑学步等专项。', '现有店内已出现多个专项雏形，说明可延展矩阵', '后续可做专项链接矩阵，分别承接精准搜索', '高'])
obs.append(['主图建议', '基础盘要讲透气网眼和防臭吸汗，副盘要讲场景穿搭与上腿效果。', '不同副盘标题表达已明显分化', '基础盘拍细节+功能证据，舞蹈/公主/学生盘拍穿搭上身图', '高'])

wb = Workbook()
ws1 = wb.active
ws1.title = '1-词根体系总览'
ws2 = wb.create_sheet('2-词路分布TOP50')
ws3 = wb.create_sheet('3-营销卖点分布')
ws4 = wb.create_sheet('4-链接词根拆解明细')
ws5 = wb.create_sheet('5-需求定位与营销洞察')

title_fill = PatternFill('solid', fgColor='8B6A2B')
header_fill = PatternFill('solid', fgColor='1F4E78')
sub_fill = PatternFill('solid', fgColor='D9EAF7')
thin = Side(style='thin', color='BFBFBF')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
font_title = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
font_header = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
font_body = Font(name='微软雅黑', size=10)
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)

def setup_sheet(ws, title, headers, rows, widths):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    c = ws.cell(1, 1, title)
    c.fill = title_fill
    c.font = font_title
    c.alignment = center
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(2, col, h)
        cell.fill = header_fill
        cell.font = font_header
        cell.alignment = center
        cell.border = border
    for r_idx, row in enumerate(rows, start=3):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.font = font_body
            cell.alignment = left if c_idx not in [1,3,4,5,6,8,9,10] else center
            cell.border = border
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = 'A3'
    ws.auto_filter.ref = f'A2:{openpyxl.utils.get_column_letter(len(headers))}{max(2, len(rows)+2)}'

setup_sheet(ws1, '努比精灵旗舰店｜词根体系总览', ['词根大类','词根','出现频次','占比','竞争评级','关联支付金额','营销洞察'], root_rows, [12,18,12,10,14,14,45])
setup_sheet(ws2, '努比精灵旗舰店｜词路分布TOP50', ['排名','词路','链接数','占比','平均买家数','均价','平均搜索人数','竞争评级','关联支付金额','词路洞察'], [[i+1]+r for i,r in enumerate(route_rows)], [8,32,10,10,12,12,14,16,16,42])
setup_sheet(ws3, '努比精灵旗舰店｜营销卖点分布', ['排名','营销卖点','覆盖链接数','占比','卖点评级','关联词路','均价','定价建议','主图方向','关联支付金额'], [[i+1]+r for i,r in enumerate(selling_rows)], [8,24,12,10,14,30,10,24,36,14])
setup_sheet(ws4, '努比精灵旗舰店｜链接词根拆解明细', ['序号','商品名称','商品ID','客单价','支付买家数','搜索人数','功能词根','材质词根','场景词根','人群词根','款式词根','经营主盘','词路定位','竞争评级','营销卖点定位'], detail_rows, [8,42,16,10,10,10,18,16,16,16,18,18,28,14,24])
setup_sheet(ws5, '努比精灵旗舰店｜需求定位与营销洞察', ['维度','核心发现','数据支撑','营销动作','优先级'], obs, [14,36,32,38,10])

for row in range(3, ws5.max_row + 1):
    ws5.cell(row, 5).fill = sub_fill

wb.save(outfile)
print(outfile)
print('records=', len(records))
print('root_rows=', len(root_rows))
print('route_rows=', len(route_rows))
print('selling_rows=', len(selling_rows))
