# -*- coding: utf-8 -*-
"""
竞店店铺规划深度分析 - 标准模板脚本 v2.0
生成 12-Sheet 深度拆解 Excel，严格遵循标准格式规范。

使用方式：
1. 修改 src 为实际输入文件路径
2. 修改 shop_name 为实际店铺名
3. 根据实际类目调整 keywords 词根字典
4. 运行脚本生成标准格式 Excel
"""
import openpyxl
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

# ==================== 配置区 ====================
src = r'输入文件路径.xlsx'
out = r'竞店-店铺规划深度分析.xlsx'
shop_name = '店铺名'

# ==================== 读取原始数据 ====================
wb0 = openpyxl.load_workbook(src, data_only=True)
ws0 = wb0[wb0.sheetnames[0]]
rows = list(ws0.iter_rows(values_only=True))

items = []
for r in rows[1:]:
    if not r or not r[0]:
        continue
    def num(v):
        try:
            return float(v) if v is not None else 0.0
        except:
            return 0.0
    def s(v):
        return str(v).strip() if v is not None else ''
    cat = s(r[7])
    if cat == '官方暂无数据':
        cat = '未分类'
    sub_cat = cat.split('>')[-1].strip() if '>' in cat else cat
    items.append({
        '标题': s(r[0]),
        '商品ID': s(r[1]),
        '现价': num(r[4]),
        '收货': num(r[5]),
        '同款': num(r[6]),
        '类目': cat,
        '子类目': sub_cat,
        '原价': num(r[3]),
        '占位类型': s(r[9]),
    })

# ==================== 全局统计 ====================
total_links = len(items)
has_sales = sum(1 for x in items if x['收货'] > 0)
zero_sales = total_links - has_sales
total_buyers = int(sum(x['收货'] for x in items))
total_sales = round(sum(x['现价'] * x['收货'] for x in items), 2)
avg_price_all = round(sum(x['现价'] for x in items) / len(items), 2) if items else 0
avg_receipt_all = round(sum(x['收货'] for x in items) / len(items), 1) if items else 0
avg_same_all = round(sum(x['同款'] for x in items) / len(items), 1) if items else 0
max_buyers_item = max(items, key=lambda x: x['收货']) if items else None
max_buyers = int(max_buyers_item['收货']) if max_buyers_item else 0
max_buyers_title = max_buyers_item['标题'] if max_buyers_item else ''
activity_rate = round(has_sales / total_links * 100, 1) if total_links else 0

low_price = sum(1 for x in items if x['现价'] <= 100)
mid_price = sum(1 for x in items if 100 < x['现价'] <= 500)
high_price = sum(1 for x in items if x['现价'] > 500)

# 子类目统计
cat_stats = defaultdict(list)
for x in items:
    cat_stats[x['子类目']].append(x)

cat_data = []
for sub_cat, arr in cat_stats.items():
    links = len(arr)
    has_s = sum(1 for x in arr if x['收货'] > 0)
    zero_s = links - has_s
    buyers = sum(x['收货'] for x in arr)
    sales = sum(x['现价'] * x['收货'] for x in arr)
    avg_price = round(sum(x['现价'] for x in arr) / links, 2)
    avg_same = round(sum(x['同款'] for x in arr) / links, 1)
    avg_receipt = round(sum(x['收货'] for x in arr) / links, 1)
    rate = round(has_s / links * 100, 1) if links else 0
    cat_data.append({
        '子类目': sub_cat,
        '链接数': links,
        '有销量': has_s,
        '零销量': zero_s,
        '动销率': f"{rate}%",
        '总收货': int(buyers),
        '预估GMV': round(sales, 2),
        '平均现价': avg_price,
        '平均同款': avg_same,
        '平均收货': avg_receipt,
    })
cat_data.sort(key=lambda x: (-x['总收货'], -x['链接数']))

# ==================== 订单分层 ====================
layers = [
    ('0(无销量)', lambda x: x == 0),
    ('1-5单', lambda x: 1 <= x <= 5),
    ('6-10单', lambda x: 6 <= x <= 10),
    ('11-30单', lambda x: 11 <= x <= 30),
    ('31-100单', lambda x: 31 <= x <= 100),
    ('101-300单', lambda x: 101 <= x <= 300),
    ('301单+', lambda x: x >= 301),
]

layer_data = []
for name, rule in layers:
    arr = [x for x in items if rule(x['收货'])]
    if not arr:
        continue
    buyers = sum(x['收货'] for x in arr)
    sales = sum(x['现价'] * x['收货'] for x in arr)
    avg_price = round(sum(x['现价'] for x in arr) / len(arr), 2) if arr else 0
    avg_same = round(sum(x['同款'] for x in arr) / len(arr), 1) if arr else 0
    if name == '0(无销量)':
        diag = '🔴 零动销需清理'
    elif name in ['1-5单']:
        diag = '🟡 长尾基础层'
    elif name in ['6-10单', '11-30单']:
        diag = '🟢 潜力培育层'
    else:
        diag = '🔵 爆款层'
    layer_data.append({
        '销量层级': name,
        '链接数': len(arr),
        '占比': f"{round(len(arr)/total_links*100,1)}%",
        '总收货': int(buyers),
        '预估GMV': f"¥{round(sales, 0):,.0f}" if sales else '¥0',
        '平均现价': f"¥{avg_price}",
        '平均同款': avg_same,
        '诊断': diag,
    })

# 分类目订单分层（链接数）
cat_layer_data = []
for d in cat_data:
    sub_cat = d['子类目']
    arr = cat_stats[sub_cat]
    row = {'子类目': sub_cat, '总链接': len(arr)}
    has_s = 0
    for name, rule in layers:
        cnt = sum(1 for x in arr if rule(x['收货']))
        row[name] = cnt
        if name != '0(无销量)':
            has_s += cnt
    rate = round(has_s / len(arr) * 100, 1) if arr else 0
    row['动销率'] = f"{rate}%"
    cat_layer_data.append(row)

# 分类目订单分层（总收货人数）
cat_layer_receipt = []
for d in cat_data:
    sub_cat = d['子类目']
    arr = cat_stats[sub_cat]
    total_r = sum(x['收货'] for x in arr)
    row = {'子类目': sub_cat, '总收货': int(total_r)}
    for name, rule in layers:
        r = sum(x['收货'] for x in arr if rule(x['收货']))
        row[name] = int(r)
    pct = f"{round(total_r / total_buyers * 100, 1)}%" if total_buyers else '0.0%'
    row['占比'] = pct
    cat_layer_receipt.append(row)

# 各层级子类目分布
layer_cat_dist = {}
for ld in layer_data:
    layer_name = ld['销量层级']
    rule = next((r for n, r in layers if n == layer_name), None)
    if not rule:
        continue
    arr = [x for x in items if rule(x['收货'])]
    cat_dist = defaultdict(list)
    for x in arr:
        cat_dist[x['子类目']].append(x)
    dist_rows = []
    for sub_cat, ca in cat_dist.items():
        buyers = sum(x['收货'] for x in ca)
        sales = sum(x['现价'] * x['收货'] for x in ca)
        max_r = max(x['收货'] for x in ca)
        avg_same = round(sum(x['同款'] for x in ca) / len(ca), 1)
        top_item = max(ca, key=lambda x: x['收货'])
        dist_rows.append({
            '子类目': sub_cat,
            '链接数': len(ca),
            '占比': f"{round(len(ca)/len(arr)*100,1)}%",
            '总收货': int(buyers),
            '预估GMV': f"¥{round(sales, 0):,.0f}",
            '最高收货': int(max_r),
            '平均同款': avg_same,
            '代表商品': top_item['标题'][:40],
        })
    dist_rows.sort(key=lambda x: -x['链接数'])
    layer_cat_dist[layer_name] = dist_rows

# ==================== 词根定义 ====================
keywords = {
    '🔵品类': ['裤子', '休闲裤', '运动裤', '阔腿裤', '直筒裤', '长裤', '卫裤', '工装裤', '西裤', '牛仔裤', '短裤', '九分裤', '七分裤', '内裤', '袜子', 'T恤', '卫衣', '背心'],
    '🔵人群': ['男', '男士', '男生', '男童', '女童', '宝宝', '儿童', '青少年', '青年', '中年', '学生', '胖子', '大码', '小女孩', '中大童', '小学生'],
    '🟢场景': ['夏季', '春秋', '春夏', '秋冬', '日常', '通勤', '运动', '户外', '商务', '休闲', '居家', '旅游', '睡觉', '空调房'],
    '🟡材质': ['纯棉', '棉', '棉麻', '亚麻', '冰丝', '涤纶', '牛仔', '针织', '毛呢', '真丝', '速干', '蚕丝', '天丝', '莫代尔'],
    '🔴功能': ['宽松', '直筒', '垂感', '薄款', '透气', '弹力', '免烫', '抗皱', '速干', '束脚', '抽绳', '高腰', '低腰', '抗菌', '防滑', '吸汗', '不夹'],
    '⚪其他': ['新款', '2026', '潮流', '时尚', '简约', '复古'],
}

keyword_rows = []
for typ, terms in keywords.items():
    for term in terms:
        arr = [x for x in items if term in x['标题']]
        if not arr:
            continue
        buyers = sum(x['收货'] for x in arr)
        avg_price = round(sum(x['现价'] for x in arr) / len(arr), 2)
        avg_same = round(sum(x['同款'] for x in arr) / len(arr), 1)
        max_buyers = max(x['收货'] for x in arr)
        if avg_same > 80:
            rating = '🔴高竞争'
        elif avg_same > 40:
            rating = '🟡中竞争'
        else:
            rating = '🟢低竞争'
        keyword_rows.append({
            '词根': term,
            '类别': typ,
            '出现频次': len(arr),
            '平均收货': round(buyers / len(arr), 1),
            '总收货': int(buyers),
            '最高收货': int(max_buyers),
            '平均同款': avg_same,
            '竞争评级': rating,
        })
keyword_rows.sort(key=lambda x: (-x['出现频次'], -x['总收货']))

# 词根类别汇总
keyword_cat_summary = {}
for typ, terms in keywords.items():
    matched = []
    for term in terms:
        arr = [x for x in items if term in x['标题']]
        if arr:
            matched.append({'term': term, 'count': len(arr), 'receipt': sum(x['收货'] for x in arr)})
    if matched:
        matched.sort(key=lambda x: -x['count'])
        total_count = sum(x['count'] for x in matched)
        total_receipt = sum(x['receipt'] for x in matched)
        avg_count = round(total_count / len(matched), 1)
        avg_receipt = round(total_receipt / len(matched), 1)
        top5 = '、'.join([x['term'] for x in matched[:5]])
        keyword_cat_summary[typ] = {
            '词根类别': typ,
            '词根数量': len(matched),
            '平均频次': avg_count,
            '平均收货': avg_receipt,
            '总收货': int(total_receipt),
            '代表词根TOP5': top5,
        }

# 分类目词根明细
cat_keyword_rows = []
for d in cat_data:
    sub_cat = d['子类目']
    arr = cat_stats[sub_cat]
    for typ, terms in keywords.items():
        for term in terms:
            matched = [x for x in arr if term in x['标题']]
            if not matched:
                continue
            buyers = sum(x['收货'] for x in matched)
            avg_same = round(sum(x['同款'] for x in matched) / len(matched), 1)
            if avg_same > 80:
                rating = '🔴高竞争'
            elif avg_same > 40:
                rating = '🟡中竞争'
            else:
                rating = '🟢低竞争'
            cat_keyword_rows.append({
                '子类目': sub_cat,
                '词根': term,
                '类别': typ,
                '频次': len(matched),
                '平均收货': round(buyers / len(matched), 1),
                '总收货': int(buyers),
                '平均同款': avg_same,
                '竞争评级': rating,
            })
cat_keyword_rows.sort(key=lambda x: (-x['总收货'], -x['频次']))

# TOP5链接词路拆解（按子类目）
top5_by_cat = {}
for d in cat_data:
    sub_cat = d['子类目']
    arr = cat_stats[sub_cat]
    top5 = sorted(arr, key=lambda x: (-x['收货']))[:5]
    top5_by_cat[sub_cat] = top5

def extract_word_path(title):
    paths = []
    order = ['🔵品类', '🔵人群', '🟢场景', '🟡材质', '🔴功能']
    for cat in order:
        found = [t for t in keywords.get(cat, []) if t in title]
        if found:
            cat_name = cat.replace('🔵', '').replace('🟢', '').replace('🟡', '').replace('🔴', '')
            paths.append(f"{cat_name}:{ '+'.join(found[:3]) }")
    return ' → '.join(paths) if paths else '通用款'

def extract_core_words(title):
    core = []
    for cat in ['🔵品类', '🔵人群']:
        found = [t for t in keywords.get(cat, []) if t in title]
        if found:
            core.extend(found[:2])
    return ' | '.join(core) if core else '通用款'

def extract_diff_words(title):
    diff = []
    for cat in ['🟡材质', '🔴功能', '🟢场景']:
        found = [t for t in keywords.get(cat, []) if t in title]
        if found:
            diff.extend(found[:2])
    return '、'.join(diff) if diff else '无差异化'

top5_rows = []
for sub_cat, top5 in top5_by_cat.items():
    for idx, x in enumerate(top5, 1):
        top5_rows.append({
            '类目': sub_cat,
            '排名': idx,
            '商品标题': x['标题'],
            '收货': int(x['收货']),
            '同款': int(x['同款']),
            '词路拆解': extract_word_path(x['标题']),
            '核心词路': extract_core_words(x['标题']),
            '差异化词根': extract_diff_words(x['标题']),
        })

# 子类目TOP5链接（含折扣率）
cat_top5_links = {}
for d in cat_data:
    sub_cat = d['子类目']
    arr = cat_stats[sub_cat]
    top5 = sorted(arr, key=lambda x: (-x['收货']))[:5]
    rows = []
    for idx, x in enumerate(top5, 1):
        discount = round(x['现价'] / x['原价'] * 100, 1) if x['原价'] > 0 else 100.0
        rows.append({
            '排名': idx,
            '商品名称': x['标题'],
            '现价': f"¥{x['现价']}",
            '收货': int(x['收货']),
            '同款数': int(x['同款']),
            '折扣率': f"{discount}%",
        })
    cat_top5_links[sub_cat] = rows

# ==================== 价格带分析 ====================
price_bands = [
    ('≤50元', lambda p: p <= 50),
    ('51~100元', lambda p: 50 < p <= 100),
    ('101~300元', lambda p: 100 < p <= 300),
    ('301~500元', lambda p: 300 < p <= 500),
    ('501~1000元', lambda p: 500 < p <= 1000),
    ('>1000元', lambda p: p > 1000),
]

price_band_rows = []
for name, rule in price_bands:
    arr = [x for x in items if rule(x['现价'])]
    if not arr:
        continue
    buyers = sum(x['收货'] for x in arr)
    sales = sum(x['现价'] * x['收货'] for x in arr)
    avg_same = round(sum(x['同款'] for x in arr) / len(arr), 1)
    price_band_rows.append({
        '价格带': name,
        '链接数': len(arr),
        '占比': f"{round(len(arr)/total_links*100,1)}%",
        '总收货': int(buyers),
        '预估GMV': f"¥{round(sales, 0):,.0f}",
        '平均同款': avg_same,
    })

# ==================== 经营角色诊断 ====================
role_data = []
for d in cat_data:
    sub_cat = d['子类目']
    links = d['链接数']
    buyers = d['总收货']
    sales = d['预估GMV']
    rate_val = float(d['动销率'].replace('%',''))
    avg_price = d['平均现价']
    if buyers > 5000 and rate_val > 50:
        role = '主引流盘'
        suggestion = '围绕高销量基础款扩词扩色扩尺码，保留主流量入口'
    elif buyers > 1000 and avg_price > 60:
        role = '高周转利润盘'
        suggestion = '放大高频复购与套装组合，提高连带成交'
    elif buyers > 1000 and rate_val > 40:
        role = '高意图机会盘'
        suggestion = '拆专项需求词，承接明确购买意图'
    elif buyers > 500 and rate_val > 30:
        role = '场景承接盘'
        suggestion = '强化场景表达，关联销售与搭配推荐'
    elif links > 50:
        role = '长尾承接盘'
        suggestion = '精简SKU，清理滞销，保留有动销款'
    else:
        role = '低效占位盘'
        suggestion = '评估是否保留，建议收缩或转型'
    role_data.append({
        '子类目': sub_cat,
        '经营角色': role,
        '链接数': links,
        '动销率': d['动销率'],
        '总收货': buyers,
        '预估GMV': f"¥{sales:,.0f}",
        '平均现价': f"¥{avg_price}",
        '平均同款': d['平均同款'],
        '经营建议': suggestion,
    })

# ==================== 竞争机会诊断 ====================
opportunity_rows = [
    {
        '专项方向': f'{cat_data[0]["子类目"]}基础盘' if cat_data else '主盘基础',
        '对应词路': '品类词+人群词+材质词+场景词',
        '竞店现状': '店铺已有大量布局，是核心流量盘',
        '机会类型': '基础走量机会',
        '竞争强度': '中竞争',
        '切入难度': '中难度',
        '推荐打法': '按材质/功能/款式/人群做细分矩阵',
        '优先级': '高',
    },
    {
        '专项方向': f'{cat_data[1]["子类目"]}专项' if len(cat_data) > 1 else '次盘专项',
        '对应词路': '品类词+功能词+场景词',
        '竞店现状': '高频需求，适合持续做长尾承接',
        '机会类型': '长尾专项',
        '竞争强度': '中竞争',
        '切入难度': '中低难度',
        '推荐打法': '拆功能/场景/人群词路，做差异化承接',
        '优先级': '高',
    },
]
if len(cat_data) > 2:
    for d in cat_data[2:5]:
        if d['总收货'] > 100:
            opportunity_rows.append({
                '专项方向': f'{d["子类目"]}专项',
                '对应词路': '场景词+功能词+人群词',
                '竞店现状': '有布局但链接数少，可强化',
                '机会类型': '场景/人群专项',
                '竞争强度': '较低竞争' if d['平均同款'] < 30 else '中竞争',
                '切入难度': '中难度',
                '推荐打法': '围绕具体使用场景或人群做精准承接',
                '优先级': '中高' if d['总收货'] > 500 else '中',
            })

# ==================== 场景空间需求看板 ====================
scene_rows = [
    {
        '场景专项': '夏季日常穿搭',
        '核心需求': '轻薄透气+亲肤舒适',
        '使用空间': '日常通勤/居家/外出',
        '使用流程': '晨起穿搭→日间活动→晚间替换',
        '推荐承接类目': f'{cat_data[0]["子类目"]}/{cat_data[1]["子类目"]}' if len(cat_data) >= 2 else '主盘类目',
    },
    {
        '场景专项': '运动健身场景',
        '核心需求': '速干排汗+高弹+束脚不拖沓',
        '使用空间': '健身房/跑道/户外',
        '使用流程': '热身训练→有氧运动→拉伸放松',
        '推荐承接类目': '运动裤/卫裤/速干裤',
    },
    {
        '场景专项': '商务通勤场景',
        '核心需求': '挺括有型+免烫+沉稳配色',
        '使用空间': '办公室/会议室/正式场合',
        '使用流程': '出门穿搭→通勤途中→职场活动',
        '推荐承接类目': '西裤/直筒休闲裤/深色系长裤',
    },
    {
        '场景专项': '居家休闲场景',
        '核心需求': '柔软亲肤+无束缚+可外穿',
        '使用空间': '家中/社区/临时外出',
        '使用流程': '居家穿着→下楼取物→临时会客',
        '推荐承接类目': '宽松阔腿裤/亚麻长裤/薄款卫裤',
    },
    {
        '场景专项': '基础换洗补货',
        '核心需求': '高频复购+尺码覆盖+多色可选',
        '使用空间': '家庭衣柜/收纳场景',
        '使用流程': '换季清点→集中补货→多色多条替换',
        '推荐承接类目': f'{cat_data[0]["子类目"]}',
    },
]

# ==================== 行动优先级看板 ====================
main_cats = [d['子类目'] for d in cat_data[:2]] if len(cat_data) >= 2 else ['主盘A', '主盘B']
sec_cats = [d['子类目'] for d in cat_data[2:4]] if len(cat_data) >= 4 else ['辅盘A', '辅盘B']
action_rows = [
    {
        '批次': '第一批',
        '优先动作': '先放大基础高需求盘',
        '重点专项': '、'.join(main_cats),
        '经营目标': '吃下更稳定的基础搜索与复购流量',
        '标题策略': '标题围绕人群+品类+材质+季节展开',
        '视觉策略': '主图突出材质手感、透气性、尺码覆盖',
    },
    {
        '批次': '第二批',
        '优先动作': '补强场景承接盘',
        '重点专项': '、'.join(sec_cats) if sec_cats else '场景细分盘',
        '经营目标': '承接更具体的穿着场景和人群需求',
        '标题策略': '标题增加居家/运动/通勤等场景词',
        '视觉策略': '主图突出穿着场景与舒适体验',
    },
    {
        '批次': '第三批',
        '优先动作': '做功能型差异化长尾',
        '重点专项': '功能升级/空白类目测试',
        '经营目标': '扩充季节性和功能型长尾流量',
        '标题策略': '标题写清功能/材质/场景用途',
        '视觉策略': '主图突出功能点和使用情境',
    },
    {
        '批次': '总原则',
        '优先动作': '减少重复铺货、强化专项矩阵',
        '重点专项': '保留强盘、压缩低效盘',
        '经营目标': '提升店铺内部盘子分工清晰度',
        '标题策略': '每个子类目建立主词路与副词路',
        '视觉策略': '视觉上按人群/场景/功能做独立表达',
    },
]

# ==================== TOP链接学习价值判断 ====================
top_links = sorted(items, key=lambda x: (-x['收货']))[:10]
top_learning_rows = []
for idx, x in enumerate(top_links, 1):
    title = x['标题']
    if any(t in title for t in ['棉麻', '亚麻', '冰丝', '天丝']):
        learn = '学人群词+品类词+材质词前置，学高频基础需求词路组合'
    elif any(t in title for t in ['宽松', '直筒', '阔腿']):
        learn = '学版型差异化表达，学舒适度心智构建'
    else:
        learn = '学人群词+品类词+材质词前置，学高频基础需求词路组合'
    top_learning_rows.append({
        '类目': x['子类目'],
        '排名': idx,
        '商品标题': title,
        '收货': int(x['收货']),
        '同款': int(x['同款']),
        '学什么': learn,
        '不学什么': '不学重复铺货、不学混乱堆词、不学无分工链接',
        '怎么学': '抽取标题结构、价格带、尺码颜色布局与场景承接逻辑',
        '怎么落地': '按专项方向重写标题和主图，形成清晰矩阵链接',
    })

# ==================== 样式定义 ====================
wb = Workbook()
wb.remove(wb.active)
thin = Side(style='thin', color='D9D9D9')
title_fill = PatternFill('solid', fgColor='7F6000')
header_fill = PatternFill('solid', fgColor='1F4E78')
sub_fill = PatternFill('solid', fgColor='D9EAF7')
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)
title_font = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
header_font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
body_font = Font(name='微软雅黑', size=10)
sub_font = Font(name='微软雅黑', size=10, bold=True)

def base(ws, title, merge_to):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=merge_to)
    c = ws.cell(1, 1, title)
    c.fill = title_fill
    c.font = title_font
    c.alignment = center
    ws.freeze_panes = 'A3'

def section_title(ws, row, text, merge_to):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=merge_to)
    c = ws.cell(row, 1, text)
    c.font = sub_font
    c.alignment = left
    c.fill = sub_fill
    for col in range(1, merge_to + 1):
        ws.cell(row, col).border = Border(left=thin, right=thin, top=thin, bottom=thin)

def sub_section_title(ws, row, text, merge_to):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=merge_to)
    c = ws.cell(row, 1, text)
    c.font = sub_font
    c.alignment = left
    for col in range(1, merge_to + 1):
        ws.cell(row, col).border = Border(left=thin, right=thin, top=thin, bottom=thin)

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

def auto_width(ws):
    widths = {}
    for row in ws.iter_rows():
        for c in row:
            txt = '' if c.value is None else str(c.value)
            widths[c.column] = max(widths.get(c.column, 0), min(max(len(txt) + 2, 10), 50))
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    for r in range(1, ws.max_row + 1):
        ws.row_dimensions[r].height = 24

# ==================== Sheet1: 销售数据指标看板 ====================
ws = wb.create_sheet('销售数据指标看板')
base(ws, f'📊 {shop_name} - 销售数据指标看板', 6)

# 分节1: 核心指标总览
section_title(ws, 3, '【1】核心指标总览', 6)
headers = ['指标', '数值', '说明']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)

overview = [
    ['总链接数', total_links, '全店商品链接'],
    ['有销量链接', has_sales, f'占比 {round(has_sales/total_links*100,1)}%'],
    ['零销量链接', zero_sales, f'占比 {round(zero_sales/total_links*100,1)}%'],
    ['总收货人数', total_buyers, '全店累计收货'],
    ['预估GMV', f"¥{total_sales:,.0f}", '收货人数×现价估算'],
    ['平均现价', f"¥{avg_price_all}", '所有链接均价'],
    ['平均收货', avg_receipt_all, '单链接平均收货'],
    ['最高收货链接', max_buyers_title[:35], f'收货{max_buyers}'],
    ['平均同款数', avg_same_all, '同款竞争强度'],
    ['动销率', f"{activity_rate}%", '有销量/总链接'],
    ['低价链接(≤100)', low_price, f'占比 {round(low_price/total_links*100,1)}%'],
    ['中价链接(100~500)', mid_price, f'占比 {round(mid_price/total_links*100,1)}%'],
    ['高价链接(>500)', high_price, f'占比 {round(high_price/total_links*100,1)}%'],
]
for r, row in enumerate(overview, start=5):
    for c, v in enumerate(row, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 3]))

# 分节2: 子类目链接数量统计
current_row = 5 + len(overview) + 1
section_title(ws, current_row, '【2】子类目链接数量统计（智能标题分类）', 6)
current_row += 1
headers = ['子类目', '链接数', '占比', '有销量数', '平均收货', '平均同款']
for i, h in enumerate(headers, start=1):
    ws.cell(current_row, i, h)
    style_cell(ws.cell(current_row, i), header=True)
current_row += 1
for d in cat_data:
    vals = [d['子类目'], d['链接数'], f"{round(d['链接数']/total_links*100,1)}%", d['有销量'], d['平均收货'], d['平均同款']]
    for c, v in enumerate(vals, start=1):
        ws.cell(current_row, c, v)
        style_cell(ws.cell(current_row, c), left_align=(c == 1))
    current_row += 1

# 分节3: 价格带分析
current_row += 1
section_title(ws, current_row, '【3】价格带分析', 6)
current_row += 1
headers = ['价格带', '链接数', '占比', '总收货', '预估GMV', '平均同款']
for i, h in enumerate(headers, start=1):
    ws.cell(current_row, i, h)
    style_cell(ws.cell(current_row, i), header=True)
current_row += 1
for d in price_band_rows:
    vals = [d['价格带'], d['链接数'], d['占比'], d['总收货'], d['预估GMV'], d['平均同款']]
    for c, v in enumerate(vals, start=1):
        ws.cell(current_row, c, v)
        style_cell(ws.cell(current_row, c), left_align=(c == 1))
    current_row += 1

# ==================== Sheet2: 订单分层看板 ====================
ws = wb.create_sheet('订单分层看板')
base(ws, f'📈 {shop_name} - 订单分层看板', 8)

# 分节1: 订单分层总览
section_title(ws, 3, '【1】订单分层总览', 8)
headers = ['销量层级', '链接数', '占比', '总收货', '预估GMV', '平均现价', '平均同款', '诊断']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(layer_data, start=5):
    vals = [d['销量层级'], d['链接数'], d['占比'], d['总收货'], d['预估GMV'], d['平均现价'], d['平均同款'], d['诊断']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 8]))

# 分节2: 各层级子类目分布明细
current_row = 5 + len(layer_data) + 1
section_title(ws, current_row, '【2】各层级子类目分布明细', 8)
current_row += 1

for ld in layer_data:
    layer_name = ld['销量层级']
    dist = layer_cat_dist.get(layer_name, [])
    if not dist:
        continue
    sub_section_title(ws, current_row, f'▶ {layer_name} ({ld["链接数"]}条)', 8)
    current_row += 1
    headers = ['子类目', '链接数', '占比', '总收货', '预估GMV', '最高收货', '平均同款', '代表商品']
    for i, h in enumerate(headers, start=1):
        ws.cell(current_row, i, h)
        style_cell(ws.cell(current_row, i), header=True)
    current_row += 1
    for d in dist:
        vals = [d['子类目'], d['链接数'], d['占比'], d['总收货'], d['预估GMV'], d['最高收货'], d['平均同款'], d['代表商品']]
        for c, v in enumerate(vals, start=1):
            ws.cell(current_row, c, v)
            style_cell(ws.cell(current_row, c), left_align=(c in [1, 8]))
        current_row += 1
    current_row += 1

# ==================== Sheet3: 子类目链接数量明细 ====================
ws = wb.create_sheet('子类目链接数量明细')
base(ws, f'📂 {shop_name} - 子类目链接数量明细', 10)

# 分节1: 子类目核心指标对比
section_title(ws, 3, '【1】子类目核心指标对比', 10)
headers = ['子类目', '链接数', '占比', '有销量', '零销量', '动销率', '总收货', '平均现价', '平均同款', '诊断']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(cat_data, start=5):
    rate_val = float(d['动销率'].replace('%',''))
    diag = '🟢 健康' if rate_val >= 60 else ('🟡 一般' if rate_val >= 40 else '🔴 需优化')
    vals = [d['子类目'], d['链接数'], f"{round(d['链接数']/total_links*100,1)}%", d['有销量'], d['零销量'], d['动销率'], d['总收货'], f"¥{d['平均现价']}", d['平均同款'], diag]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 10]))

# 分节2: 子类目销量TOP5链接
current_row = 5 + len(cat_data) + 1
section_title(ws, current_row, '【2】子类目销量TOP5链接', 10)
current_row += 1

for d in cat_data:
    sub_cat = d['子类目']
    top5 = cat_top5_links.get(sub_cat, [])
    if not top5:
        continue
    sub_section_title(ws, current_row, f'▶ {sub_cat} TOP5', 10)
    current_row += 1
    headers = ['排名', '商品名称', None, '现价', '收货', '同款数', '折扣率']
    for i, h in enumerate(headers, start=1):
        if h:
            ws.cell(current_row, i, h)
            style_cell(ws.cell(current_row, i), header=True)
    current_row += 1
    for t in top5:
        vals = [t['排名'], t['商品名称'], None, t['现价'], t['收货'], t['同款数'], t['折扣率']]
        for c, v in enumerate(vals, start=1):
            if v is not None:
                ws.cell(current_row, c, v)
            style_cell(ws.cell(current_row, c), left_align=(c == 2))
        current_row += 1
    current_row += 1

# ==================== Sheet4: 分类目订单分层 ====================
ws = wb.create_sheet('分类目订单分层')
base(ws, f'📊 {shop_name} - 分类目订单分层交叉分析', 10)

# 分节1: 交叉表（链接数）
section_title(ws, 3, '【1】子类目×订单层级 交叉表（链接数）', 10)
headers = ['子类目', '总链接', '0(无销量)', '1-5单', '6-10单', '11-30单', '31-100单', '101-300单', '301单+', '动销率']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(cat_layer_data, start=5):
    vals = [d['子类目'], d['总链接'], d['0(无销量)'], d['1-5单'], d['6-10单'], d['11-30单'], d['31-100单'], d['101-300单'], d['301单+'], d['动销率']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c == 1))

# 分节2: 交叉表（总收货人数）
current_row = 5 + len(cat_layer_data) + 1
section_title(ws, current_row, '【2】子类目×订单层级 交叉表（总收货人数）', 10)
current_row += 1
headers = ['子类目', '总收货', '0(无销量)', '1-5单', '6-10单', '11-30单', '31-100单', '101-300单', '301单+', '占比']
for i, h in enumerate(headers, start=1):
    ws.cell(current_row, i, h)
    style_cell(ws.cell(current_row, i), header=True)
current_row += 1
for d in cat_layer_receipt:
    vals = [d['子类目'], d['总收货'], d['0(无销量)'], d['1-5单'], d['6-10单'], d['11-30单'], d['31-100单'], d['101-300单'], d['301单+'], d['占比']]
    for c, v in enumerate(vals, start=1):
        ws.cell(current_row, c, v)
        style_cell(ws.cell(current_row, c), left_align=(c == 1))
    current_row += 1

# ==================== Sheet5: 词根拆解分析 ====================
ws = wb.create_sheet('词根拆解分析')
base(ws, f'🔤 {shop_name} - 标题词根拆解分析', 8)

# 分节1: 词根全量分析
section_title(ws, 3, '【1】词根全量分析TOP150（按频次排序）', 8)
headers = ['词根', '类别', '出现频次', '平均收货', '总收货', '最高收货', '平均同款', '竞争评级']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(keyword_rows[:150], start=5):
    vals = [d['词根'], d['类别'], d['出现频次'], d['平均收货'], d['总收货'], d['最高收货'], d['平均同款'], d['竞争评级']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 2, 8]))

# 分节2: 词根类别汇总
current_row = 5 + min(len(keyword_rows), 150) + 1
section_title(ws, current_row, '【2】词根类别汇总', 8)
current_row += 1
headers = ['词根类别', '词根数量', '平均频次', '平均收货', '总收货', '代表词根TOP5']
for i, h in enumerate(headers, start=1):
    ws.cell(current_row, i, h)
    style_cell(ws.cell(current_row, i), header=True)
current_row += 1
for d in keyword_cat_summary.values():
    vals = [d['词根类别'], d['词根数量'], d['平均频次'], d['平均收货'], d['总收货'], d['代表词根TOP5']]
    for c, v in enumerate(vals, start=1):
        ws.cell(current_row, c, v)
        style_cell(ws.cell(current_row, c), left_align=(c in [1, 6]))
    current_row += 1

# ==================== Sheet6: 分类目词根明细 ====================
ws = wb.create_sheet('分类目词根明细')
base(ws, f'🔎 {shop_name} - 分类目词根明细', 8)

current_row = 3
for d in cat_data:
    sub_cat = d['子类目']
    cat_kws = [k for k in cat_keyword_rows if k['子类目'] == sub_cat][:30]
    if not cat_kws:
        continue
    section_title(ws, current_row, f'▶ {sub_cat}（{d["链接数"]}条链接）TOP30词根', 8)
    current_row += 1
    headers = ['子类目', '词根', '类别', '频次', '平均收货', '总收货', '平均同款', '竞争评级']
    for i, h in enumerate(headers, start=1):
        ws.cell(current_row, i, h)
        style_cell(ws.cell(current_row, i), header=True)
    current_row += 1
    for k in cat_kws:
        vals = [k['子类目'], k['词根'], k['类别'], k['频次'], k['平均收货'], k['总收货'], k['平均同款'], k['竞争评级']]
        for c_idx, v in enumerate(vals, start=1):
            ws.cell(current_row, c_idx, v)
            style_cell(ws.cell(current_row, c_idx), left_align=(c_idx in [1, 2, 3, 8]))
        current_row += 1
    current_row += 1

# ==================== Sheet7: TOP5链接词路拆解 ====================
ws = wb.create_sheet('TOP5链接词路拆解')
base(ws, f'🔗 {shop_name} - 分类目TOP5链接词路拆解', 8)
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=8)
c = ws.cell(3, 1, '【说明】词路拆解方法：将标题拆解为 品牌→品类→人群→场景→风格→材质→功能→属性 的词路路径')
c.font = body_font
c.alignment = left
for col in range(1, 9):
    ws.cell(3, col).border = Border(left=thin, right=thin, top=thin, bottom=thin)

current_row = 5
for sub_cat, top5 in top5_by_cat.items():
    sub_section_title(ws, current_row, f'▶ {sub_cat}（TOP5链接词路拆解）', 8)
    current_row += 1
    headers = ['类目', '排名', '商品标题', '收货', '同款', '词路拆解', '核心词路', '差异化词根']
    for i, h in enumerate(headers, start=1):
        ws.cell(current_row, i, h)
        style_cell(ws.cell(current_row, i), header=True)
    current_row += 1
    for t in top5_rows:
        if t['类目'] != sub_cat:
            continue
        vals = [t['类目'], t['排名'], t['商品标题'], t['收货'], t['同款'], t['词路拆解'], t['核心词路'], t['差异化词根']]
        for c_idx, v in enumerate(vals, start=1):
            ws.cell(current_row, c_idx, v)
            style_cell(ws.cell(current_row, c_idx), left_align=(c_idx in [1, 3, 6, 7, 8]))
        current_row += 1
    current_row += 1

# ==================== Sheet8: 经营角色诊断 ====================
ws = wb.create_sheet('经营角色诊断')
base(ws, '经营角色诊断', 9)
section_title(ws, 3, '【1】按子类目经营角色进行判断', 9)
headers = ['子类目', '经营角色', '链接数', '动销率', '总收货', '预估GMV', '平均现价', '平均同款', '经营建议']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(role_data, start=5):
    vals = [d['子类目'], d['经营角色'], d['链接数'], d['动销率'], d['总收货'], d['预估GMV'], d['平均现价'], d['平均同款'], d['经营建议']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 2, 9]))

# ==================== Sheet9: 竞争机会诊断 ====================
ws = wb.create_sheet('竞争机会诊断')
base(ws, '竞争机会诊断', 8)
section_title(ws, 3, '【1】按专项方向识别可切入机会', 8)
headers = ['专项方向', '对应词路', '竞店现状', '机会类型', '竞争强度', '切入难度', '推荐打法', '优先级']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(opportunity_rows, start=5):
    vals = [d['专项方向'], d['对应词路'], d['竞店现状'], d['机会类型'], d['竞争强度'], d['切入难度'], d['推荐打法'], d['优先级']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 2, 3, 7, 8]))

# ==================== Sheet10: 场景空间需求看板 ====================
ws = wb.create_sheet('场景空间需求看板')
base(ws, '场景空间需求看板', 5)
section_title(ws, 3, '【1】按真实使用空间 / 流程拆场景需求', 5)
headers = ['场景专项', '核心需求', '使用空间', '使用流程', '推荐承接类目']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(scene_rows, start=5):
    vals = [d['场景专项'], d['核心需求'], d['使用空间'], d['使用流程'], d['推荐承接类目']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 2, 3, 4, 5]))

# ==================== Sheet11: 行动优先级看板 ====================
ws = wb.create_sheet('行动优先级看板')
base(ws, '行动优先级看板', 6)
section_title(ws, 3, '【1】按先后批次给出经营动作', 6)
headers = ['批次', '优先动作', '重点专项', '经营目标', '标题策略', '视觉策略']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(action_rows, start=5):
    vals = [d['批次'], d['优先动作'], d['重点专项'], d['经营目标'], d['标题策略'], d['视觉策略']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 2, 3, 4, 5, 6]))

# ==================== Sheet12: TOP链接学习价值判断 ====================
ws = wb.create_sheet('TOP链接学习价值判断')
base(ws, 'TOP链接学习价值判断', 9)
section_title(ws, 3, '【1】判断TOP链接的学习价值与落地方向', 9)
headers = ['类目', '排名', '商品标题', '收货', '同款', '学什么', '不学什么', '怎么学', '怎么落地']
for i, h in enumerate(headers, start=1):
    ws.cell(4, i, h)
    style_cell(ws.cell(4, i), header=True)
for r, d in enumerate(top_learning_rows, start=5):
    vals = [d['类目'], d['排名'], d['商品标题'], d['收货'], d['同款'], d['学什么'], d['不学什么'], d['怎么学'], d['怎么落地']]
    for c, v in enumerate(vals, start=1):
        ws.cell(r, c, v)
        style_cell(ws.cell(r, c), left_align=(c in [1, 3, 6, 7, 8, 9]))

# ==================== 自动调整列宽 ====================
for ws in wb.worksheets:
    auto_width(ws)

wb.save(out)
print(f'已生成: {out}')
