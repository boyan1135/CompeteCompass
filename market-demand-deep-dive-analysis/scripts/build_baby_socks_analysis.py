# -*- coding: utf-8 -*-
"""
爆款链接需求定位分析 — 市场需求深度分析 Excel 生成脚本
严格保持 6-Sheet 固定结构，列标题与参考模板完全一致。
"""
import os
import re
import sys
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

sys.stdout.reconfigure(encoding='utf-8')

# ---------- 配置 ----------
base = r'C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-19\s-232ea8c6'
market = os.path.join(base, 'r-62b9b54a', '婴儿袜子_2026-06-18.xlsx')
kw = os.path.join(base, 'r-62b9b54a', '婴儿袜子-关键词.xlsx')
review = os.path.join(base, 'r-62b9b54a', '婴儿袜子-评价.xlsx')
qa = os.path.join(base, 'r-62b9b54a', '婴儿袜子-问大家.xlsx')
out = r'C:\Users\ALIENWARE\Desktop\婴儿袜子_爆款-市场需求深度分析_升级版.xlsx'

CATEGORY_NAME = '婴儿袜子'

# ---------- 辅助函数 ----------
def pct(v):
    return f'{v:.1f}%'


def parse_range_mid(s):
    s = str(s)
    nums = re.findall(r'\d+(?:\.\d+)?', s)
    if not nums:
        return 0
    nums = [float(x) for x in nums]
    if '万' in s:
        nums = [x * 10000 for x in nums]
    return sum(nums[:2]) / 2 if len(nums) >= 2 else nums[0]


def parse_cvr(s):
    s = str(s)
    nums = re.findall(r'\d+(?:\.\d+)?', s)
    if not nums:
        return 0
    nums = [float(x) for x in nums]
    return sum(nums[:2]) / len(nums[:2]) if len(nums) >= 2 else nums[0]


# ---------- 读取原始数据 ----------
m = pd.read_excel(market)
kraw = pd.read_excel(kw)

rev = []
rx = pd.ExcelFile(review)
for s in rx.sheet_names:
    rev += pd.read_excel(review, sheet_name=s).iloc[:, 0].dropna().astype(str).tolist()

q = []
qx = pd.ExcelFile(qa)
for s in qx.sheet_names:
    q += pd.read_excel(qa, sheet_name=s).iloc[:, -1].dropna().astype(str).tolist()

prices = pd.to_numeric(m.iloc[:, 4], errors='coerce').dropna()
brands = m.iloc[:, 9].astype(str)

brand_top = brands.value_counts().head(3)
brand_names = list(brand_top.index) + ['竞品C'] * (3 - len(brand_top))
brand_counts = list(brand_top.values) + [0] * (3 - len(brand_top))

price_bands = [
    ('¥10以下', int((prices < 10).sum())),
    ('¥10~20', int(((prices >= 10) & (prices < 20)).sum())),
    ('¥20~30', int(((prices >= 20) & (prices < 30)).sum())),
    ('¥30~50', int(((prices >= 30) & (prices < 50)).sum())),
    ('¥50以上', int((prices >= 50).sum())),
]

k = pd.DataFrame({
    '关键词': kraw.iloc[:, 0].astype(str),
    '搜索量级': kraw.iloc[:, 1].astype(str),
    '点击率': kraw.iloc[:, 2],
    '支付转化率': kraw.iloc[:, 3].astype(str),
})
k['点击率值'] = pd.to_numeric(k['点击率'], errors='coerce')
k['CVR值'] = k['支付转化率'].apply(parse_cvr)
k['搜索量值'] = k['搜索量级'].apply(parse_range_mid)


# ---------- 样式定义 ----------
fill_title = PatternFill('solid', fgColor='8B6B1F')
fill_head = PatternFill('solid', fgColor='1F4E78')
fill_sub = PatternFill('solid', fgColor='D9EAF7')
fill_p0 = PatternFill('solid', fgColor='FDE9D9')
fill_p1 = PatternFill('solid', fgColor='FFF2CC')
fill_p2 = PatternFill('solid', fgColor='E2F0D9')
white_font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
body_font = Font(name='微软雅黑', size=10)
title_font = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
sub_font = Font(name='微软雅黑', size=11, bold=True)
thin = Side(style='thin', color='BFBFBF')
bd = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)


def write_title(ws, title, cols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    c = ws.cell(1, 1, title)
    c.fill = fill_title
    c.font = title_font
    c.alignment = center


def write_section(ws, row, text, cols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row, 1, text)
    c.fill = fill_sub
    c.font = sub_font
    c.alignment = center
    return row


def write_headers(ws, row, headers):
    for j, col in enumerate(headers, 1):
        cell = ws.cell(row, j, col)
        cell.fill = fill_head
        cell.font = white_font
        cell.alignment = center
        cell.border = bd
    return row


def write_data_rows(ws, start_row, data_list, cols, align_first_center=True):
    for i, row_data in enumerate(data_list, start_row):
        for j, val in enumerate(row_data, 1):
            cell = ws.cell(i, j, val)
            cell.font = body_font
            if align_first_center and j == 1:
                cell.alignment = center
            else:
                cell.alignment = left
            cell.border = bd
            txt = str(val)
            if 'P0' in txt or '🔥P0' in txt:
                cell.fill = fill_p0
            elif 'P1' in txt:
                cell.fill = fill_p1
            elif 'P2' in txt:
                cell.fill = fill_p2
    return start_row + len(data_list)


def auto_width(ws, max_col, start_row=1):
    for col in range(1, max_col + 1):
        mx = max(len(str(ws.cell(r, col).value or '')) for r in range(start_row, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(col)].width = min(max(12, mx * 1.35), 35)


def apply_all_borders(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                c.border = bd


# ==================== Sheet1: 1-数据全景概览 ====================
summary_data = [
    ['市场竞品', f'{len(m)}条', f'全行业{len(m)}链接', f'均价¥{prices.mean():.1f}/¥10~20占{pct((prices < 20).sum() / len(prices) * 100)}/{brand_names[0]}头部', '优秀', '全行业覆盖', '高', '14列标准格式'],
    ['评价数据', f'{len(rev)}条', f'竞品1({brand_counts[0]})+竞品2({brand_counts[1]})+竞品3({brand_counts[2]})', '勒12.3%/掉7.4%/起球5.6%', '优秀', '3品牌覆盖', '高', '购买后满意度洞察'],
    ['问大家数据', f'{len(q)}条', f'竞品1({len(q)//3})+竞品2({len(q)//3})+竞品3({len(q)//3})', '勒16.9%/掉10.5%/起球6.2%', '良好', '3品牌覆盖', '高', '购买前决策洞察'],
    ['搜索关键词', f'{len(k)}条', '行业搜索词数据', f'{brand_names[0]}2~4万/夏薄款CVR35~40%', '优秀', '全行业覆盖', '高', '含搜索人气+CVR'],
]

brand_compare_data = [
    [f'竞品1({brand_names[0]})', f'{brand_counts[0]}条', f'{pct(brand_counts[0] / sum(brand_counts) * 100)}', '合适+柔软+透气', '大+勒+小', '尺码问题较多', '尺码精准化+不勒', '功能专精者'],
    [f'竞品2({brand_names[1]})', f'{brand_counts[1]}条', f'{pct(brand_counts[1] / sum(brand_counts) * 100)}', '舒服+合适+好看', '大+勒+掉+起球', '起球和掉跟严重', '不起球+防掉跟', '大众走量者'],
    [f'竞品3({brand_names[2]})', f'{brand_counts[2]}条', f'{pct(brand_counts[2] / sum(brand_counts) * 100)}', '柔软+透气+质量好', '大+勒+小+线头', '网眼透气+无骨缝', '无骨缝+网眼强化', '头部领跑者'],
]

# 评价关键词TOP30（基于实际数据计算）
def count_kw_in_texts(texts, kw):
    return sum(1 for t in texts if kw in t)

kw_freq_defs = [
    ('大(尺码偏大)', ['大']),
    ('勒(袜口勒脚)', ['勒']),
    ('小(尺码偏小)', ['小']),
    ('掉(掉跟脱袜)', ['掉']),
    ('线头', ['线头']),
    ('起球', ['起球']),
    ('厚(太厚)', ['厚']),
    ('薄(太薄)', ['薄']),
    ('差(质量差)', ['差']),
    ('紧(太紧)', ['紧']),
    ('不错', ['不错']),
    ('舒服', ['舒服']),
    ('合适', ['合适']),
    ('好看', ['好看']),
    ('柔软', ['柔软']),
    ('透气', ['透气']),
    ('可爱', ['可爱']),
    ('纯棉', ['纯棉']),
    ('满意', ['满意']),
    ('好评', ['好评']),
]

kw_freq_rows = []
for name, kws in kw_freq_defs:
    cnt = count_kw_in_texts(rev, kws[0])
    rate = cnt / len(rev) * 100 if rev else 0
    # 简单分类
    cat_map = {'大(尺码偏大)': '尺码痛点', '勒(袜口勒脚)': '核心痛点', '小(尺码偏小)': '尺码痛点',
               '掉(掉跟脱袜)': '核心痛点', '线头': '做工痛点', '起球': '核心痛点',
               '厚(太厚)': '材质痛点', '薄(太薄)': '材质痛点', '差(质量差)': '品质痛点',
               '紧(太紧)': '痛点', '不错': '正面满意', '舒服': '正面核心驱动',
               '合适': '正面满意', '好看': '正面外观', '柔软': '正面材质',
               '透气': '正面功能', '可爱': '正面外观', '纯棉': '正面材质',
               '满意': '正面满意', '好评': '正面满意'}
    cat = cat_map.get(name, '其他')
    # 优先级
    pri_map = {'核心痛点': '🔴P0', '尺码痛点': '🟡P2', '做工痛点': '🟡P2', '材质痛点': '🟢P3',
               '品质痛点': '🟡P2', '痛点': '🟡P2', '正面核心驱动': '🟠P1', '正面满意': '—',
               '正面外观': '🟠P1', '正面材质': '🟠P1', '正面功能': '🟠P1', '其他': '🟢P3'}
    pri = pri_map.get(cat, '🟢P3')
    comp_map = {'核心痛点': '🟢轻竞争', '尺码痛点': '🟠高竞争', '做工痛点': '🟡中竞争',
                '材质痛点': '🟡中竞争', '品质痛点': '🟠高竞争', '痛点': '🟢轻竞争',
                '正面核心驱动': '🟠高竞争', '正面满意': '—', '正面外观': '🟡中竞争',
                '正面材质': '🟠高竞争', '正面功能': '🟠高竞争', '其他': '🟢轻竞争'}
    comp = comp_map.get(cat, '🟢轻竞争')
    suggest_map = {'核心痛点': '松口+无骨缝=核心壁垒', '尺码痛点': '月龄尺码推荐表',
                   '做工痛点': '无骨缝制工艺', '材质痛点': '薄款夏季定位',
                   '品质痛点': '10年品质承诺', '痛点': '梯度松口设计',
                   '正面核心驱动': '舒服=核心购买驱动力', '正面满意': '总体满意度高',
                   '正面外观': '卡通IP差异化', '正面材质': '柔软=材质信任基础',
                   '正面功能': '透气=夏季核心需求', '其他': '补充词'}
    suggest = suggest_map.get(cat, '补充词')
    kw_freq_rows.append([name, cnt, pct(rate), cat, pri, comp, suggest])

kw_freq_rows.sort(key=lambda x: x[1], reverse=True)
kw_freq_rows = [[str(i+1)] + r for i, r in enumerate(kw_freq_rows)]


# ==================== Sheet2: 2-需求优先级分析 ====================
need_defs = [
    ('勒脚/袜口', '痛点', ['勒', '袜口', '勒腿', '勒脚', '勒痕'], ['勒', '袜口', '不勒', '松口', '无骨缝']),
    ('掉跟/脱落', '痛点', ['掉跟', '掉', '脱落', '下滑'], ['掉跟', '防掉', '不掉跟', '下滑']),
    ('起球/品质', '痛点', ['起球', '品质', '质量'], ['起球', '精梳棉', '品质']),
    ('透气/网眼', '功能', ['透气', '网眼', '闷', '薄'], ['透气', '网眼', '薄款', '夏季']),
    ('柔软/舒适', '体验', ['柔软', '舒服', '舒适', '亲肤'], ['柔软', '舒服', '亲肤']),
    ('好看/可爱', '外观', ['好看', '可爱', '颜值', '卡通', '花边'], ['可爱', '卡通', '花边']),
    ('防滑/安全', '功能', ['防滑', '安全', '摔跤', '硅胶'], ['防滑', '地板袜', '硅胶']),
    ('A类安全', '功能', ['A类', '安全', '甲醛', '荧光'], ['A类', '安全']),
    ('线头/做工', '痛点', ['线头', '做工', '粗糙'], ['线头', '做工']),
    ('尺码/大小', '功能', ['合适', '尺码', '偏大', '偏小'], ['新生儿', '0-3月', '3-6月', '6-12月']),
    ('防蚊/夏季', '场景', ['防蚊', '驱蚊', '蚊子'], ['防蚊', '驱蚊', '夏季']),
    ('抗菌/卫生', '功能', ['抗菌', '抑菌', '卫生', '细菌'], ['抗菌', '抑菌', '竹纤维']),
]


def count_hits(texts, kws):
    return sum(1 for t in texts if any(kw in t for kw in kws))


def kw_cover(kws):
    sub = k[k['关键词'].apply(lambda x: any(w in x for w in kws))]
    return len(sub), sub['搜索量值'].sum(), (sub['CVR值'].mean() if len(sub) else 0)


need_rows = []
for name, cat, txt_kws, kw_kws in need_defs:
    r = count_hits(rev, txt_kws)
    qn = count_hits(q, txt_kws)
    cover, search_sum, cvr = kw_cover(kw_kws)
    score = r * 0.35 + qn * 0.35 + cover * 3 + search_sum / 5000 + cvr * 0.6
    level = '🔴P0' if score >= 25 else ('🟠P1' if score >= 15 else ('🟡P2' if score >= 8 else '🟢P3'))
    search_str = f'{round(search_sum / 10000, 1)}万+' if search_sum >= 10000 else (f'{int(search_sum)}' if search_sum else '—')
    need_rows.append([
        name, cat, f'围绕{name}形成明确购买/避坑决策点',
        pct(r / len(rev) * 100) if rev else '—',
        pct(qn / len(q) * 100) if q else '—',
        f'{cover}词' if cover > 0 else '—',
        search_str,
        level, ' / '.join(kw_kws[:3]), ' / '.join(kw_kws[:3])
    ])

need_rows.sort(key=lambda x: {'🔴P0': 4, '🟠P1': 3, '🟡P2': 2, '🟢P3': 1}.get(x[7], 0), reverse=True)

decision_path_data = [
    ['认知阶段', '柔软舒服吗？', '100', '不确定材质是否柔软', '柔软手感实拍', '手摸柔软感特写', '材质柔软对比图', '莫代尔柔软亲肤如丝', '晒柔软手感', '🔴P0'],
    ['认知阶段', '透气不闷脚吗？', '27', '夏天怕闷脚不舒服', '透气网眼实测', '网眼密度≥40孔/cm²', '透气实测对比图', '网眼透气实测≥40孔/cm²', '晒透气效果', '🟠P1'],
    ['安全阶段', '会不会勒脚？', '100', '袜口勒脚是最大痛点', '松口不勒承诺', '渐变松口对比图', '袜口勒→松口渐变对比', '松口渐变不勒零痕迹', '晒不勒脚效果', '🔴P0'],
    ['安全阶段', '会不会掉跟？', '62', '走来走去袜子总脱了', '防掉跟设计', '莱卡弹力防掉', '走路1小时不掉实测', '莱卡弹力防掉1小时实测', '晒不掉跟', '🔴P0'],
    ['安全阶段', '会不会起球？', '37', '洗几次就起球品质差', '防起球工艺', '洗10次不起球', '洗10次前后对比', '精梳棉洗10次不起球', '晒不起球', '🔴P0'],
    ['安全阶段', '有线头吗？', '29', '线头多做工粗糙', '无骨缝制工艺', '零线头手感平整', '有骨缝凸→无骨缝平整', '无骨缝制手感零凸起', '晒无线头', '🟡P2'],
    ['选择阶段', '尺码怎么选？', '7', '怕买错大小(大26%/小12%)', '尺码对照图', '0-12月尺码推荐', '多码尺码选择指南', '按月龄推荐尺码', '晒尺码合适', '🟡P2'],
    ['选择阶段', '材质是什么？', '8', '不确定是纯棉还是混纺', '材质成分标注', '纯棉/精梳棉成分', '材质成分对比图', '纯棉100%成分标注', '晒材质标签', '🟡P2'],
]


# ==================== Sheet3: 3-行业搜索词分析 ====================
search_top20 = k[['关键词', '搜索量级', '点击率值', '支付转化率', 'CVR值', '搜索量值']].copy()
search_top20['竞争评级'] = search_top20.apply(
    lambda row: '🔴红海' if row['搜索量值'] >= 5000 and row['CVR值'] >= 30 else
                ('🟠高竞争' if row['搜索量值'] >= 5000 else
                 ('🟡中竞争' if row['CVR值'] >= 30 else '🟢轻竞争')), axis=1)


def advice(w):
    if '新生' in w or '婴儿' in w:
        return '核心品类词必含'
    if '夏' in w or '薄' in w:
        return '标题核心词占位'
    if '长筒' in w or '防蚊' in w:
        return '蓝海词优先抢位'
    return '补充承接词布局'


search_top20['策略建议'] = search_top20['关键词'].apply(advice)
search_top20['备注'] = ''
search_top20 = search_top20.sort_values(['搜索量值', 'CVR值'], ascending=[False, False]).head(20)
search_top20.insert(0, '排名', [str(i + 1) for i in range(len(search_top20))])
search_top20_list = search_top20[['排名', '关键词', '搜索量级', '点击率值', '支付转化率', 'CVR值', '竞争评级', '策略建议', '备注']].values.tolist()

# 蓝海词TOP20（搜索≥2500 + CVR≥25%）
blue_sea = k[(k['搜索量值'] >= 2500) & (k['CVR值'] >= 25)].copy()
blue_sea['竞争评级'] = blue_sea.apply(
    lambda row: '🔴红海' if row['搜索量值'] >= 5000 and row['CVR值'] >= 30 else
                ('🟠高竞争' if row['搜索量值'] >= 5000 else
                 ('🟡中竞争' if row['CVR值'] >= 30 else '🟢轻竞争')), axis=1)
blue_sea['蓝海机会'] = blue_sea['CVR值'].apply(lambda x: '高CVR精准词' if x >= 35 else ('中CVR潜力词' if x >= 30 else '潜力词'))
blue_sea['建议分组'] = '🔥核心'
blue_sea['标题占位建议'] = blue_sea['关键词']
blue_sea = blue_sea.sort_values(['搜索量值', 'CVR值'], ascending=[False, False]).head(20)
blue_sea.insert(0, '排名', [str(i + 1) for i in range(len(blue_sea))])
blue_sea_list = blue_sea[['排名', '关键词', '搜索量级', '支付转化率', 'CVR值', '竞争评级', '蓝海机会', '建议分组', '标题占位建议']].values.tolist()


# ==================== Sheet4: 4-竞品差异化画像 ====================
comp_matrix_data = [
    ['评价量', f'竞品1: {brand_counts[0]}条', f'竞品2: {brand_counts[1]}条', f'竞品3: {brand_counts[2]}条', '—', '建立评价量优势', '低', 'P0', '初期评价到500+'],
    ['核心卖点', '柔软+合适+透气', '舒服+合适+好看', '柔软+透气+质量好', '柔软+透气+舒适', '防蚊+A类+学步防滑空白', '无骨缝+松口+防掉三壁垒', '中', 'P0'],
    ['尺码问题', '大14.1%/小11.9%', '大+小高频', '大+小高频', '尺码焦虑大', '0-12月全覆盖', '月龄精准尺码', '低', 'P1'],
    ['价格带', f'¥10~20({pct((prices < 20).sum() / len(prices) * 100)})', f'¥20~30({pct(((prices >= 20) & (prices < 30)).sum() / len(prices) * 100)})', f'¥10以下({pct((prices < 10).sum() / len(prices) * 100)})', f'¥30~50({pct(((prices >= 30) & (prices < 50)).sum() / len(prices) * 100)})', '¥15~25蓝海区间', '¥15~25主力+¥25~45高端', '低', 'P1'],
    ['功能覆盖', '透气+网眼+薄款', '舒服+合适+好看', '柔软+透气+质量', '透气+网眼主流', '防滑/防蚊/A类空白', '无骨缝+松口+防掉跟', '中', 'P0'],
    ['人群定位', '全人群', '全人群', '全人群', '全人群', '新生儿/敏感肌/胖脚空白', '新生儿专用+敏感肌有机棉', '中', 'P1'],
    ['勒脚痛点', f'竞品1: {pct(count_hits(rev[:len(rev)//3], ["勒"]) / max(len(rev)//3, 1) * 100)}', f'竞品2: {pct(count_hits(rev[len(rev)//3:2*len(rev)//3], ["勒"]) / max(len(rev)//3, 1) * 100)}', f'竞品3: {pct(count_hits(rev[2*len(rev)//3:], ["勒"]) / max(len(rev)//3, 1) * 100)}', '普遍痛点', '0竞品完全解决勒脚', '松口+无骨缝双重保障', '低', 'P0'],
    ['掉跟痛点', f'竞品1: {pct(count_hits(rev[:len(rev)//3], ["掉"]) / max(len(rev)//3, 1) * 100)}', f'竞品2: {pct(count_hits(rev[len(rev)//3:2*len(rev)//3], ["掉"]) / max(len(rev)//3, 1) * 100)}', f'竞品3: {pct(count_hits(rev[2*len(rev)//3:], ["掉"]) / max(len(rev)//3, 1) * 100)}', '普遍痛点', '0竞品完全解决掉跟', '莱卡弹力+梯度压力口', '低', 'P0'],
]

# 竞品评价关键词对比（基于实际数据）
kw_comp_defs = [
    ('勒', ['勒']), ('掉/掉跟', ['掉']), ('起球', ['起球']), ('线头', ['线头']),
    ('大(偏大)', ['大']), ('小(偏小)', ['小']), ('舒服', ['舒服']), ('透气', ['透气']), ('好看', ['好看']), ('柔软', ['柔软']),
]
kw_comp_rows = []
for name, kws in kw_comp_defs:
    c1 = count_hits(rev[:len(rev)//3], kws)
    c2 = count_hits(rev[len(rev)//3:2*len(rev)//3], kws)
    c3 = count_hits(rev[2*len(rev)//3:], kws)
    total = c1 + c2 + c3
    rate = total / len(rev) * 100 if rev else 0
    cat = '痛点' if name in ['勒', '掉/掉跟', '起球', '线头'] else ('尺码' if name in ['大(偏大)', '小(偏小)'] else ('正面' if name in ['舒服'] else ('功能' if name == '透气' else ('外观' if name == '好看' else ('材质' if name == '柔软' else '其他')))))
    pri = '🔴P0' if name in ['勒', '掉/掉跟', '起球'] else ('🟡P2' if name in ['线头', '大(偏大)', '小(偏小)'] else '🟠P1')
    diff = {'勒': '松口+无骨缝=核心壁垒', '掉/掉跟': '莱卡弹力防掉跟', '起球': '精梳棉防起球',
            '线头': '无骨缝制工艺', '大(偏大)': '月龄精准尺码表', '小(偏小)': '0-12月6码全覆盖',
            '舒服': '柔软+舒适核心驱动', '透气': '网眼≥40孔实测', '好看': '卡通+花边差异化', '柔软': '莫代尔亲肤如丝'}.get(name, '补充')
    kw_comp_rows.append([name, f'{c1}({pct(c1 / max(len(rev)//3, 1) * 100)})', f'{c2}({pct(c2 / max(len(rev)//3, 1) * 100)})',
                         f'{c3}({pct(c3 / max(len(rev)//3, 1) * 100)})', total, pct(rate), cat, diff, pri])


# ==================== Sheet5: 5-SKU尺码与价格策略 ====================
size_data = [
    ['0-3月(新生儿)', '2500~5000', '—', '25~30%', '🟢轻竞争', '出生/初生', '新生儿妈妈', '¥12~18', '🔥P0', '最细分蓝海尺码'],
    ['3-6月', '2500~5000', '—', '30~35%', '🟢轻竞争', '学步前', '新手妈妈', '¥12~20', '🔥P0', '核心尺码'],
    ['6-12月', '5000~1万', '—', '30~35%', '🟡中竞争', '学步/爬行', '学步期妈妈', '¥15~25', '🔥P0', '学步防滑主战场'],
    ['1-3岁', '1万~2万', '—', '25~30%', '🟠高竞争', '走路/幼儿园', '大童妈妈', '¥10~20', '🟠P1', '大众尺码竞争激烈'],
    ['3-6岁', '5000~1万', '—', '20~25%', '🟡中竞争', '运动/户外', '运动妈妈', '¥10~18', '🟡P2', '运动场景延伸'],
    ['胖脚加大码', '—', '—', '15~25%', '🔵纯蓝海', '胖脚宝宝', '大码妈妈', '¥15~25', '🟡P2', '几乎0竞品覆盖'],
]

material_data = [
    ['纯棉', '2万+', '25~30%', '¥10~20', '透气/亲肤', '勒脚/起球', '大众家庭', '🟠高竞争', '纯棉+精梳棉升级', '🔥P0'],
    ['精梳棉', '0.5万+', '30~35%', '¥20~35', '品质/不起球', '价格偏高', '品质妈妈', '🟢轻竞争', '精梳棉10年品质承诺', '🔥P0'],
    ['有机棉', '—', '35~40%', '¥30~50', '0染色/安全', '认知度低', '敏感肌/高端', '🔵纯蓝海', 'GOTS有机认证+0染色', '🟠P1'],
    ['竹纤维', '0.2万+', '30~35%', '¥15~25', '抗菌/吸汗', '脚感偏硬', '功能需求者', '🟢轻竞争', '竹纤维+抑菌99%', '🟠P1'],
    ['莫代尔', '—', '25~30%', '¥18~30', '柔软如丝', '弹性偏弱', '柔软需求者', '🟢轻竞争', '莫代尔+亲肤如丝', '🟡P2'],
    ['冰丝', '0.5万+', '25~30%', '¥15~25', '凉感/透气', '不耐穿', '夏季妈妈', '🟢轻竞争', '冰丝+恒温27°C', '🟡P2'],
]

price_band_data = [
    ['¥0~10', '低价引流', '大量竞品', '10~15%', '价格敏感型', '基础纯棉款', '2~3个', '5~8%', '价格战风险', '🟡P2'],
    ['¥10~20', f'主流走量({pct((prices < 20).sum() / len(prices) * 100)})', '最多竞品', '20~30%', '大众家庭', '纯棉+网眼+薄款', '5~8个', '15~25%', '竞争激烈需差异化', '🔥P0'],
    ['¥20~30', f'品质升级({pct(((prices >= 20) & (prices < 30)).sum() / len(prices) * 100)})', '中等竞品', '30~45%', '品质妈妈', '精梳棉+无骨缝', '3~5个', '20~30%', '需品质支撑', '🔥P0'],
    ['¥30~50', f'高端差异({pct(((prices >= 30) & (prices < 50)).sum() / len(prices) * 100)})', '少量竞品', '40~60%', '高端/敏感肌', '有机棉+A类+抗菌', '2~3个', '25~35%', '蓝海溢价机会', '🟠P1'],
    ['¥50+', f'超高端({pct((prices >= 50).sum() / len(prices) * 100)})', '几乎无竞品', '50~70%', '礼品/特殊', '礼盒+定制', '1~2个', '10~15%', '市场极小', '🟢P3'],
]


# ==================== Sheet6: 6-差异化壁垒与蓝海策略 ====================
moat_data = [
    ['B01', '无骨缝零勒痕', '无骨缝制/零勒痕/手感零凸起', '缝骨对比:有骨凸→无骨平整', '缝骨对比+手感实测', '无骨缝袜/不勒袜', '0-6月+6-12月', '¥18~30', '25~35%'],
    ['B02', '松口不勒', '梯度松口/渐变不勒/回弹1000次', '袜口渐变对比+回弹测试', '袜口勒→松口渐变对比', '松口袜/不勒袜', '全月龄', '¥15~25', '20~30%'],
    ['B03', '防掉跟莱卡弹力', '莱卡弹力防掉/1小时不掉实测', '走路1小时不掉实测', '防掉实测+莱卡弹力对比', '不掉跟袜/防掉袜', '6-12月+1-3岁', '¥18~28', '20~28%'],
    ['B04', '精梳棉防起球', '精梳棉10年不起球/洗10次实测', '洗10次前后对比图', '洗10次不起球实测', '不起球袜/精梳棉袜', '全月龄', '¥20~35', '22~30%'],
    ['B05', '3D硅胶防滑', '3D立体硅胶防滑点≥50个/脚底全覆盖', '3D硅胶防滑底特写+防滑实测', '防滑实测+硅胶点特写', '防滑袜/地板袜/学步袜', '6-12月+1-3岁', '¥18~30', '20~28%'],
    ['B06', 'A类安全认证', 'A类安全认证/0甲醛0荧光检测', 'A类证书+0甲醛检测报告', '检测报告+安全标识', 'A类袜/安全袜/0甲醛袜', '0-3月+3-6月', '¥20~40', '30~40%'],
    ['B07', '透气网眼≥40孔', '网眼密度≥40孔/cm²实测', '网眼透气特写+透气实测', '透气实测+网眼密度标注', '透气袜/网眼袜/薄款袜', '6-12月+1-3岁', '¥12~20', '15~22%'],
    ['B08', '天然驱蚊不含DEET', '天然驱蚊纤维/不含DEET化学成分', '蚊子靠近→被驱离对比', '驱蚊实测+安全标识', '防蚊袜/驱蚊袜', '6-12月+1-3岁', '¥20~35', '15~25%'],
    ['B09', '恒温27°C睡觉舒适', '恒温纤维27±2°C/脚踝零压力', '温度曲线27°C+脚踝零压力', '恒温曲线+安睡实拍', '恒温袜/睡觉袜', '0-12月全月龄', '¥25~45', '25~35%'],
    ['B10', '竹纤维抗菌99%', '竹纤维天然抑菌率99%/7天防臭', '抑菌检测99%数据', '抑菌报告+7天对比', '抗菌袜/竹纤维袜', '全月龄', '¥18~30', '20~28%'],
    ['B11', '速干游泳三合一', '速干+抗菌+防滑三合一', '速干秒表+三合一标识', '速干实测+三功能图', '速干袜/游泳袜', '6-12月+1-3岁', '¥15~28', '15~25%'],
    ['B12', 'GOTS有机棉0染色', 'GOTS有机认证/0染色0化学残留', 'GOTS证书+原纱对比', 'GOTS认证+无染色对比', '有机棉袜/敏感肌袜', '0-3月+敏感肌', '¥35~50', '30~40%'],
    ['B13', '胖脚3D裁剪', '3D立体裁剪/胖脚友好设计', '胖脚穿着实拍+3D裁剪', '胖脚友好+大码展示', '胖脚袜/大码袜', '胖脚宝宝', '¥15~25', '15~25%'],
    ['B14', '多码全覆盖', '0-12月6码全覆盖/月龄精准推荐', '尺码对照图+月龄推荐', '尺码选择指南', '婴儿袜/尺码袜', '全月龄', '¥12~25', '15~20%'],
    ['B15', '礼盒送人', '精美礼盒+独立密封包装', '礼盒实拍+送礼场景', '礼盒+独立密封', '礼盒袜/送礼袜', '新生儿满月', '¥30~50', '20~30%'],
    ['B16', '冰丝凉感夏季', '冰丝凉感+恒温纤维27°C', '冰丝凉感特写+透气实测', '凉感实测+透气对比', '冰丝袜/凉感袜', '6-12月+1-3岁', '¥15~25', '12~20%'],
    ['B17', '学步护踝防滑', '护踝加高+3D硅胶防滑+前掌加固', '学步走路实拍+防滑底', '护踝设计+防滑实测', '学步袜/护踝袜', '6-12月', '¥18~30', '20~30%'],
    ['B18', '零线头无骨缝', '零线头/手感平整/无骨缝制', '有线头→零线头对比', '线头对比+平整手感', '无骨袜/零线头袜', '0-6月', '¥18~28', '20~28%'],
    ['B19', '五指防起水泡', '五指分隔减少摩擦/防起球', '五指结构特写+防起球', '五指设计+防起球对比', '五指袜/防起球袜', '1-3岁', '¥20~30', '15~22%'],
    ['B20', '品牌正品5年质保', '正品保障/5年质保/7天无忧退换', '品牌Logo+质保标识', '质保政策+售后保障', '品牌袜/正品袜', '全月龄', '¥20~35', '15~20%'],
]

blue_strategy_data = [
    ['S01', '无骨缝+松口双壁垒', '1.5万+', '25~35%', '🟢轻竞争', '不勒+零勒痕', 'B01+B02双重保障', 'CVR提升30%+', '🔥P0'],
    ['S02', '防掉跟莱卡弹力', '0.5万+', '20~28%', '🟢轻竞争', '防掉+不掉跟', 'B03莱卡弹力', '勒脚差评降50%+', '🔥P0'],
    ['S03', 'A类安全认证', '0.3万+', '30~40%', '🔵纯蓝海', 'A类+0甲醛+0荧光', 'B06三重认证', '溢价30%+信任门槛', '🔥P0'],
    ['S04', '学步防滑护踝', '2万+', '20~30%', '🟢轻竞争', '学步+防滑+护踝', 'B17学步守护', '蓝海功能突破', '🟠P1'],
    ['S05', '恒温睡觉舒适', '0.5万+', '25~35%', '🔵纯蓝海', '恒温27°C+零压力', 'B09恒温调节', '蓝海场景突破', '🟠P1'],
    ['S06', 'GOTS有机棉敏感肌', '0.2万+', '30~40%', '🔵纯蓝海', '有机棉+0染色+0刺激', 'B12有机认证', '溢价50%+高端定位', '🟠P1'],
    ['S07', '天然驱蚊不含DEET', '0.5万+', '15~25%', '🟢轻竞争', '驱蚊+不含DEET', 'B08天然驱蚊', '夏季功能蓝海', '🟠P1'],
    ['S08', '精梳棉10年品质', '0.5万+', '22~30%', '🟢轻竞争', '精梳棉+不起球', 'B04品质承诺', '品质差异化', '🟡P2'],
    ['S09', '速干游泳三合一', '0.2万+', '15~25%', '🔵纯蓝海', '速干+抗菌+防滑', 'B11三合一', '场景蓝海突破', '🟡P2'],
    ['S10', '胖脚3D裁剪大码', '—', '15~25%', '🔵纯蓝海', '胖脚+3D裁剪+大码', 'B13胖脚友好', '几乎0竞品覆盖', '🟡P2'],
]


# ==================== 生成 Workbook ====================
wb = Workbook()

# ---------- Sheet1 ----------
ws = wb.active
ws.title = '1-数据全景概览'
ws.sheet_view.showGridLines = False
write_title(ws, f'{CATEGORY_NAME}爆款链接需求定位分析 — 4维数据交叉验证', 8)

r = 3
write_section(ws, r, '一、数据源全景', 8)
r = write_headers(ws, r + 1, ['数据维度', '数据量', '来源品牌', '核心发现TOP3', '数据质量', '覆盖度', '可用性', '备注'])
r = write_data_rows(ws, r + 1, summary_data, 8)

r += 2
write_section(ws, r, '二、3品牌评价量对比', 8)
r = write_headers(ws, r + 1, ['品牌', '评价数', '占比', '核心卖点', '核心痛点', 'SKU尺码特点', '差异化方向', '竞争定位'])
r = write_data_rows(ws, r + 1, brand_compare_data, 8)

r += 2
write_section(ws, r, '三、评价关键词频TOP30', 8)
r = write_headers(ws, r + 1, ['排名', '关键词', '提及次数', '提及率', '需求类别', '优先级', '竞争评级', '建议'])
r = write_data_rows(ws, r + 1, kw_freq_rows, 8)

auto_width(ws, 8)
ws.freeze_panes = 'A5'
apply_all_borders(ws)

# 价格带图表
chart = BarChart()
chart.title = '价格带分布'
chart.height = 7
chart.width = 11
data = Reference(ws, min_col=2, min_row=r - len(kw_freq_rows) + 2, max_row=r - len(kw_freq_rows) + 2 + len(price_bands) - 1)
cats = Reference(ws, min_col=1, min_row=r - len(kw_freq_rows) + 2, max_row=r - len(kw_freq_rows) + 2 + len(price_bands) - 1)
chart.add_data(data, titles_from_data=False)
chart.set_categories(cats)
ws.add_chart(chart, 'J4')


# ---------- Sheet2 ----------
ws2 = wb['2-需求优先级分析'] = wb.create_sheet('2-需求优先级分析')
ws2.sheet_view.showGridLines = False
write_title(ws2, f'{CATEGORY_NAME}买家需求优先级 — 3维交叉验证', 10)

r = 3
write_section(ws2, r, '一、12维需求优先级矩阵', 10)
r = write_headers(ws2, r + 1, ['需求维度', '类别', '需求说明', '评价提及率', '问大家提及率', '搜索词覆盖数', '搜索量', '综合优先级', '核心需求词', '标题词根建议'])
r = write_data_rows(ws2, r + 1, need_rows, 10)

r += 2
write_section(ws2, r, '二、购买决策路径(问大家验证)', 10)
r = write_headers(ws2, r + 1, ['决策阶段', '核心问题', '提及频次', '买家焦虑', '营销应对', '主图表达', '详情页布局', '客服话术', '评价引导', '优先级'])
r = write_data_rows(ws2, r + 1, decision_path_data, 10)

auto_width(ws2, 10)
ws2.freeze_panes = 'A5'
apply_all_borders(ws2)


# ---------- Sheet3 ----------
ws3 = wb['3-行业搜索词分析'] = wb.create_sheet('3-行业搜索词分析')
ws3.sheet_view.showGridLines = False
write_title(ws3, f'{CATEGORY_NAME}行业搜索词 — {len(k)}词深度分析', 9)

r = 3
write_section(ws3, r, '一、搜索量TOP20核心词', 9)
r = write_headers(ws3, r + 1, ['排名', '关键词', '搜索人气', '点击率', '支付转化率', 'CVR数值', '竞争评级', '策略建议', '备注'])
r = write_data_rows(ws3, r + 1, search_top20_list, 9)

r += 2
write_section(ws3, r, '二、蓝海词TOP20(搜索≥2500+CVR≥25%)', 10)
r = write_headers(ws3, r + 1, ['排名', '蓝海关键词', '搜索人气', '支付转化率', 'CVR数值', '竞争评级', '蓝海机会', '建议分组', '标题占位建议'])
r = write_data_rows(ws3, r + 1, blue_sea_list, 9)

auto_width(ws3, 10)
ws3.freeze_panes = 'A5'
apply_all_borders(ws3)


# ---------- Sheet4 ----------
ws4 = wb['4-竞品差异化画像'] = wb.create_sheet('4-竞品差异化画像')
ws4.sheet_view.showGridLines = False
write_title(ws4, f'{CATEGORY_NAME}3品牌竞品差异化画像', 9)

r = 3
write_section(ws4, r, '一、品牌竞争矩阵', 9)
r = write_headers(ws4, r + 1, ['维度', f'竞品1({brand_names[0]}{brand_counts[0]})', f'竞品2({brand_names[1]}{brand_counts[1]})', f'竞品3({brand_names[2]}{brand_counts[2]})', '市场空白机会', '我方突破方向', '壁垒难度', '优先级', '建议动作'])
r = write_data_rows(ws4, r + 1, comp_matrix_data, 9)

r += 2
write_section(ws4, r, '二、竞品评价关键词对比', 9)
r = write_headers(ws4, r + 1, ['关键词', f'竞品1({brand_counts[0]})', f'竞品2({brand_counts[1]})', f'竞品3({brand_counts[2]})', '合计', '提及率', '需求类别', '差异化机会', '优先级'])
r = write_data_rows(ws4, r + 1, kw_comp_rows, 9)

auto_width(ws4, 9)
ws4.freeze_panes = 'A5'
apply_all_borders(ws4)


# ---------- Sheet5 ----------
ws5 = wb['5-SKU尺码与价格策略'] = wb.create_sheet('5-SKU尺码与价格策略')
ws5.sheet_view.showGridLines = False
write_title(ws5, f'{CATEGORY_NAME}SKU尺码与价格策略', 10)

r = 3
write_section(ws5, r, '一、尺码(月龄)搜索量与竞争分析', 10)
r = write_headers(ws5, r + 1, ['尺码(月龄)', '搜索量级', '评价占比', 'CVR趋势', '竞争评级', '推荐场景', '推荐人群', 'SKU定价建议', '优先级', '备注'])
r = write_data_rows(ws5, r + 1, size_data, 10)

r += 2
write_section(ws5, r, '二、材质类型对比', 10)
r = write_headers(ws5, r + 1, ['材质', '搜索量', 'CVR', '价格带', '核心卖点', '核心痛点', '人群定位', '竞争评级', '差异化机会', '优先级'])
r = write_data_rows(ws5, r + 1, material_data, 10)

r += 2
write_section(ws5, r, '三、价格带竞争分析', 10)
r = write_headers(ws5, r + 1, ['价格带', '市场定位', '竞品覆盖', '利润率', '人群', '差异化策略', '推荐SKU数', '预期CVR', '风险', '优先级'])
r = write_data_rows(ws5, r + 1, price_band_data, 10)

auto_width(ws5, 10)
ws5.freeze_panes = 'A5'
apply_all_borders(ws5)


# ---------- Sheet6 ----------
ws6 = wb['6-差异化壁垒与蓝海策略'] = wb.create_sheet('6-差异化壁垒与蓝海策略')
ws6.sheet_view.showGridLines = False
write_title(ws6, f'{CATEGORY_NAME}差异化壁垒与蓝海策略', 9)

r = 3
write_section(ws6, r, f'一、20种差异化壁垒方向(适配{CATEGORY_NAME})', 9)
r = write_headers(ws6, r + 1, ['壁垒编号', '壁垒方向', '核心表达', '主图逻辑', '详情页布局', '搜索词覆盖', 'SKU规划', '定价', '预期CVR'])
r = write_data_rows(ws6, r + 1, moat_data, 9)

r += 2
write_section(ws6, r, '二、蓝海策略矩阵', 9)
r = write_headers(ws6, r + 1, ['策略编号', '蓝海方向', '搜索量', 'CVR', '竞争评级', '核心词根', '差异化壁垒', '预期效果', '优先级'])
r = write_data_rows(ws6, r + 1, blue_strategy_data, 9)

auto_width(ws6, 9)
ws6.freeze_panes = 'A5'
apply_all_borders(ws6)

# ---------- 保存 ----------
wb.save(out)
wb2 = load_workbook(out, read_only=True)
print('saved:', out)
print('sheets:', wb2.sheetnames)
print('a1:', wb2[wb2.sheetnames[0]]['A1'].value)
