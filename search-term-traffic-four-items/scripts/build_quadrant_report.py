import pandas as pd, openpyxl, os, re, sys
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding='utf-8')

base = r'C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-18\s-77399a1c'
market_file = os.path.join(base, r'r-ce233669\婴儿袜子_2026-06-18.xlsx')
kw_file = os.path.join(base, r'r-ce233669\婴儿袜子-关键词.xlsx')
review_file = os.path.join(base, r'r-ce233669\婴儿袜子-评价.xlsx')
qa_file = os.path.join(base, r'r-ce233669\婴儿袜子-问大家.xlsx')
out = r'C:\Users\ALIENWARE\Desktop\婴儿袜子_搜索词流量转化四象限分析_升级美化版.xlsx'

def parse_range(text):
    s = str(text)
    if '2万' in s and '4万' in s: return 30000
    if '1万' in s and '2万' in s: return 15000
    if '5000' in s and '1万' in s: return 7500
    if '2500' in s and '5000' in s: return 3750
    if '1200' in s and '2500' in s: return 1850
    nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', s)]
    if nums:
        if len(nums) >= 2: return sum(nums[:2]) / 2
        return nums[0]
    return 0

def parse_pct(text):
    s = str(text)
    nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', s)]
    if nums:
        if len(nums) >= 2: return sum(nums[:2]) / 2
        return nums[0]
    return 0

def cnt_keywords(texts, vocab):
    c = Counter()
    for t in texts:
        for k in vocab:
            if k in t:
                c[k]+=1
    return c

def top_counter_text(counter, total, topn=5):
    arr=[]
    for k,v in counter.most_common(topn):
        pct = v/total*100 if total else 0
        arr.append(f'{k}:{v}次({pct:.1f}%)')
    return ' | '.join(arr)

def join_or_dash(items):
    vals=[x for x in items if x]
    return '、'.join(vals) if vals else '-'

def split_roots(word):
    func=[]; mat=[]; people=[]; scene=[]; style=[]
    func_map=['防蚊','防滑','透气','网眼','不勒','松口','抗菌','防臭','吸汗','起球']
    mat_map=['纯棉','全棉','棉','A类']
    people_map=['婴儿','宝宝','新生儿','男宝宝','女宝宝','男童','女童','0到3个月','3个月']
    scene_map=['夏薄款','薄款','夏季','夏天','春夏','地板','居家']
    style_map=['长筒','中筒','短筒','船袜','地板袜','过膝']
    for x in func_map:
        if x in word: func.append(x)
    for x in mat_map:
        if x in word: mat.append(x)
    for x in people_map:
        if x in word: people.append(x)
    for x in scene_map:
        if x in word: scene.append(x)
    for x in style_map:
        if x in word: style.append(x)
    if '宝宝' in word and not any('宝宝' in p for p in people):
        people.append('宝宝')
    if '婴儿' in word and '婴儿' not in people:
        people.append('婴儿')
    if '夏' in word and not scene:
        scene.append('夏季')
    return func, mat, people, scene, style

def root_desc(func, mat, people, scene, style):
    parts=[]
    if func: parts.append('🔴功能:'+'+'.join(func))
    if mat: parts.append('🟠材质:'+'+'.join(mat))
    if people: parts.append('🟡人群:'+'+'.join(people))
    if scene: parts.append('🟢场景:'+'+'.join(scene))
    if style: parts.append('🔵款式:'+'+'.join(style))
    return ' '.join(parts) if parts else '-'

def quadrant(traffic, cvr, t_line=2500, c_line=32):
    if traffic >= t_line and cvr >= c_line: return '🟡黄金词', '高流量高转化'
    if traffic >= t_line and cvr < c_line: return '🔵引流词', '高流量低转化'
    if traffic < t_line and cvr >= c_line: return '🟢精准词', '低流量高转化'
    return '⚪废弃词', '低流量低转化'

def action_strategy(q, func, mat, people, scene, style):
    demand=[]
    if '防蚊' in func or '长筒' in style: demand.append('防蚊长筒覆盖')
    if '透气' in func or '网眼' in func or '薄款' in scene or '夏薄款' in scene: demand.append('夏季透气不闷')
    if '新生儿' in people or '0到3个月' in people or '3个月' in people: demand.append('小月龄适配')
    if '防滑' in func or '地板袜' in style: demand.append('居家防滑')
    demand_text = '、'.join(demand) if demand else '基础婴童袜搜索承接'
    pain = '重点解释尺码、松紧口、是否掉跟、线头和起球情况'
    if q == '🟡黄金词':
        return ('标题前置核心词，主图1直接打核心词路', '精准匹配高出价，优先抢搜索成交', '主图突出'+demand_text+'，补充纯棉/柔软/不勒腿口', pain, '核心成交词', 'S级')
    if q == '🔵引流词':
        return ('标题中后段放置，引流不抢主词位', '广泛/短语低价引流，控PPC测点击', '主图放泛需求卖点，避免占核心卖点位', '详情页补足'+pain, '拉新引流词', 'A级')
    if q == '🟢精准词':
        return ('标题精准补位，做细分需求矩阵', '精准匹配低出价拿高ROI', '主图2-3突出细分卖点：'+demand_text, pain, '高ROI精准词', 'A+')
    return ('暂不进标题核心位，仅做观察词库', '暂不投放或极低价测试', '不占主图核心资源', '仅保留监控，等待需求抬升', '观察/放弃词', 'C级')

market = pd.read_excel(market_file)
kw = pd.read_excel(kw_file)
reviews=[]
rev_xls = pd.ExcelFile(review_file)
for s in rev_xls.sheet_names:
    df = pd.read_excel(review_file, sheet_name=s)
    reviews += [str(x) for x in df.iloc[:,0].dropna().tolist()]
qas=[]
qa_xls = pd.ExcelFile(qa_file)
for s in qa_xls.sheet_names:
    df = pd.read_excel(qa_file, sheet_name=s)
    qas += [str(x) for x in df['问题内容'].dropna().tolist()]

review_vocab=['大','勒','小','掉','线头','起球','柔软','透气','纯棉','防蚊','尺码','滑']
qa_vocab=['勒','掉','起球','质量','线头','新生儿','尺码','透气','松紧','大腿','防蚊']
review_counter=cnt_keywords(reviews, review_vocab)
qa_counter=cnt_keywords(qas, qa_vocab)

avg_price = round(pd.to_numeric(market['现价'], errors='coerce').dropna().mean(),1)
max_sales = int(pd.to_numeric(market['收货人数'], errors='coerce').dropna().max())
comp_links = len(market)

rows=[]
for _, r in kw.iterrows():
    word = str(r['搜索词'])
    traffic_raw = r['搜索人气']
    traffic = parse_range(traffic_raw)
    ctr = float(r['点击率']) if pd.notna(r['点击率']) else 0
    cvr_raw = r['支付转化率']
    cvr = parse_pct(cvr_raw)
    qtag, qpos = quadrant(traffic, cvr)
    func, mat, people, scene, style = split_roots(word)
    roots = root_desc(func, mat, people, scene, style)
    score = round(traffic/500 + ctr*12 + cvr,1)
    title_s, promo_s, mainimg_s, detail_s, role_s, priority_s = action_strategy(qtag, func, mat, people, scene, style)
    comp = '高' if traffic>=7500 else ('中' if traffic>=2500 else '低')
    demand = []
    if '薄款' in word or '夏' in word or '网眼' in word: demand.append('夏季透气')
    if '新生' in word or '0到3个月' in word: demand.append('小月龄适配')
    if '长筒' in word or '防蚊' in word: demand.append('长筒防蚊')
    if '地板' in word or '防滑' in word: demand.append('防滑居家')
    demand_text = '、'.join(demand) if demand else '基础婴童袜需求'
    rows.append({
        '序号': len(rows)+1,
        '象限分类': qpos,
        '象限组': qtag,
        '搜索词': word,
        '搜索人气(原始)': traffic_raw,
        '搜索人气(值)': traffic,
        '点击率': ctr,
        '支付转化率(原始)': cvr_raw,
        'CVR(值%)': cvr,
        '词根拆解': roots,
        '功能词根': join_or_dash(func),
        '材质词根': join_or_dash(mat),
        '人群词根': join_or_dash(people),
        '场景词根': join_or_dash(scene),
        '款式词根': join_or_dash(style),
        '综合评分': score,
        '竞争强度': comp,
        '需求承接痛点': '尺码/松紧口/掉跟/线头/起球',
        '核心需求': demand_text,
        '主图表达建议': mainimg_s,
        '标题建议': title_s,
        '推广策略': promo_s,
        '详情页重点': detail_s,
        '经营角色': role_s,
        '优先级': priority_s,
    })

all_df = pd.DataFrame(rows).sort_values(['搜索人气(值)','CVR(值%)','点击率'], ascending=[False,False,False]).reset_index(drop=True)
all_df['序号']=range(1,len(all_df)+1)

gold = all_df[all_df['象限组']=='🟡黄金词'].copy().sort_values(['综合评分','搜索人气(值)'], ascending=[False,False])
flow = all_df[all_df['象限组']=='🔵引流词'].copy().sort_values(['搜索人气(值)','点击率'], ascending=[False,False])
prec = all_df[all_df['象限组']=='🟢精准词'].copy().sort_values(['CVR(值%)','点击率','搜索人气(值)'], ascending=[False,False,False])
trash = all_df[all_df['象限组']=='⚪废弃词'].copy().sort_values(['搜索人气(值)','CVR(值%)'], ascending=[False,False])

wb = Workbook()
wb.remove(wb.active)
fill_title = PatternFill('solid', fgColor='8B6A1E')
fill_head = PatternFill('solid', fgColor='1F4E78')
fill_gold = PatternFill('solid', fgColor='FFF2CC')
fill_flow = PatternFill('solid', fgColor='DDEBF7')
fill_prec = PatternFill('solid', fgColor='E2F0D9')
fill_trash = PatternFill('solid', fgColor='F2F2F2')
fill_note = PatternFill('solid', fgColor='FCE4D6')
fill_summary = PatternFill('solid', fgColor='F4CCCC')
font_title = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
font_head = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
font_body = Font(name='微软雅黑', size=10)
font_sub = Font(name='微软雅黑', size=10, bold=True, color='333333')
border = Border(left=Side(style='thin', color='BFBFBF'), right=Side(style='thin', color='BFBFBF'), top=Side(style='thin', color='BFBFBF'), bottom=Side(style='thin', color='BFBFBF'))
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)

def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

def make_sheet_header(ws, title, subtitle, cols=15):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    ws['A1']=title
    ws['A1'].fill=fill_title; ws['A1'].font=font_title; ws['A1'].alignment=center; ws['A1'].border=border
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=cols)
    ws['A2']=subtitle
    ws['A2'].fill=fill_note; ws['A2'].font=font_sub; ws['A2'].alignment=center; ws['A2'].border=border

ws = wb.create_sheet('1-四象限总览')
make_sheet_header(ws, '婴儿袜子 — 搜索词流量转化四象限分析（升级美化版）', f'分界线: 搜索人气≥2500(高流量) | CVR≥32%(高转化) | 数据源: {len(kw)}词 + {len(reviews)}评价 + {len(qas)}问大家 + {comp_links}竞品链接')
ws.merge_cells('A3:O3'); ws['A3']=f'🟡黄金词{len(gold)}条 | 🔵引流词{len(flow)}条 | 🟢精准词{len(prec)}条 | ⚪废弃词{len(trash)}条'; ws['A3'].fill=fill_summary; ws['A3'].font=font_sub; ws['A3'].alignment=center; ws['A3'].border=border
ws.merge_cells('A4:H4'); ws['A4']='评价痛点TOP5: '+top_counter_text(review_counter, len(reviews), 5); ws['A4'].fill=fill_note; ws['A4'].font=font_sub; ws['A4'].alignment=left; ws['A4'].border=border
ws.merge_cells('I4:O4'); ws['I4']=f'市场概况: {comp_links}条竞品链接 | 均价¥{avg_price} | 最高收货{max_sales}'; ws['I4'].fill=fill_note; ws['I4'].font=font_sub; ws['I4'].alignment=left; ws['I4'].border=border
ws.merge_cells('A5:O5'); ws['A5']='问大家顾虑TOP5: '+top_counter_text(qa_counter, len(qas), 5); ws['A5'].fill=fill_note; ws['A5'].font=font_sub; ws['A5'].alignment=left; ws['A5'].border=border
headers=['序号','象限分类','搜索词','搜索人气(原始)','搜索人气(值)','点击率','支付转化率(原始)','CVR(值%)','词根拆解','综合评分','竞争强度','核心需求','经营角色','优先级','行动策略摘要']
for i,h in enumerate(headers,1):
    c=ws.cell(6,i,h); c.fill=fill_head; c.font=font_head; c.alignment=center; c.border=border
r=7
for tag, df, fill in [('🟡黄金词',gold,fill_gold),('🔵引流词',flow,fill_flow),('🟢精准词',prec,fill_prec),('⚪废弃词',trash,fill_trash)]:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=15)
    ws.cell(r,1, f'{tag} ({len(df)}条)').fill=fill; ws.cell(r,1).font=font_sub; ws.cell(r,1).alignment=left; ws.cell(r,1).border=border
    for c in range(2,16):
        ws.cell(r,c).fill=fill; ws.cell(r,c).border=border
    r+=1
    for _,x in df.iterrows():
        vals=[x['序号'],x['象限分类'],x['搜索词'],x['搜索人气(原始)'],x['搜索人气(值)'],x['点击率'],x['支付转化率(原始)'],x['CVR(值%)'],x['词根拆解'],x['综合评分'],x['竞争强度'],x['核心需求'],x['经营角色'],x['优先级'],x['推广策略']]
        for i,v in enumerate(vals,1):
            cell=ws.cell(r,i,v); cell.border=border; cell.font=font_body; cell.alignment=center if i in [1,2,4,5,6,7,8,10,11,14] else left; cell.fill=fill
        r+=1
set_widths(ws,{1:8,2:16,3:24,4:15,5:12,6:10,7:15,8:10,9:28,10:10,11:10,12:18,13:14,14:10,15:28})
ws.freeze_panes='A6'

def build_detail_sheet(name, title, subtitle, df, row_fill):
    ws=wb.create_sheet(name)
    make_sheet_header(ws, title, subtitle)
    headers=['序号','搜索词','搜索人气(值)','搜索人气(原始)','点击率','CVR(值%)','CVR(原始)','词根拆解','🔴功能词根','🟠材质词根','🟡人群词根','🟢场景词根','🔵款式词根','竞争强度','核心需求']
    for i,h in enumerate(headers,1):
        c=ws.cell(3,i,h); c.fill=fill_head; c.font=font_head; c.alignment=center; c.border=border
    r=4
    idx=1
    for _,x in df.iterrows():
        vals=[idx,x['搜索词'],x['搜索人气(值)'],x['搜索人气(原始)'],x['点击率'],x['CVR(值%)'],x['支付转化率(原始)'],x['词根拆解'],x['功能词根'],x['材质词根'],x['人群词根'],x['场景词根'],x['款式词根'],x['竞争强度'],x['核心需求']]
        for i,v in enumerate(vals,1):
            cell=ws.cell(r,i,v); cell.fill=row_fill; cell.font=font_body; cell.alignment=center if i in [1,3,4,5,6,7,14] else left; cell.border=border
        r+=1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=15)
        strategy = f"▸标题: {x['标题建议']} | 推广: {x['推广策略']} | 主图: {x['主图表达建议']} | 详情页: {x['详情页重点']} | 经营角色: {x['经营角色']}"
        ws.cell(r,1,strategy).fill=fill_note; ws.cell(r,1).font=font_body; ws.cell(r,1).alignment=left; ws.cell(r,1).border=border
        for c in range(2,16):
            ws.cell(r,c).fill=fill_note; ws.cell(r,c).border=border
        r+=1
        idx+=1
    set_widths(ws,{1:8,2:24,3:12,4:15,5:10,6:10,7:12,8:28,9:14,10:14,11:14,12:14,13:14,14:10,15:18})
    ws.freeze_panes='A3'

build_detail_sheet('2-黄金词TOP30','婴儿袜子 — 🟡黄金词详细分析（升级版）','高流量+高转化 → 标题核心词必含 + 推广精准匹配高出价 + 主图核心卖点强承接',gold,fill_gold)
build_detail_sheet('3-引流词TOP30','婴儿袜子 — 🔵引流词详细分析（升级版）','高流量+低转化 → 负责拉新进店，但必须补足尺码/线头/不勒/掉跟等转化解释',flow,fill_flow)
build_detail_sheet('4-精准词TOP30','婴儿袜子 — 🟢精准词详细分析（升级版）','低流量+高转化 → 细分需求词，适合做精准ROI投放和矩阵补位',prec,fill_prec)

ws=wb.create_sheet('5-废弃词+行动策略')
make_sheet_header(ws,'婴儿袜子 — 废弃词 + 四象限行动策略汇总（升级版）','低流量低转化词先观察；真正要看的，是四象限各自承担什么经营角色、如何落地到标题/主图/投放/详情页', cols=10)
headers=['序号','搜索词','搜索人气(值)','CVR(值%)','词根拆解','经营角色','建议','主图资源建议','观察周期','备注']
for i,h in enumerate(headers,1):
    c=ws.cell(3,i,h); c.fill=fill_head; c.font=font_head; c.alignment=center; c.border=border
r=4
idx=1
for _,x in trash.iterrows():
    vals=[idx,x['搜索词'],x['搜索人气(值)'],x['CVR(值%)'],x['词根拆解'],x['经营角色'],'暂不投放/观察3周后评估','不占主图核心资源','21天','若后续夏季/防蚊需求抬升再复盘']
    for i,v in enumerate(vals,1):
        cell=ws.cell(r,i,v); cell.fill=fill_trash; cell.font=font_body; cell.alignment=center if i in [1,3,4,9] else left; cell.border=border
    idx+=1; r+=1
r+=1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
ws.cell(r,1,'四象限行动总策略').fill=fill_title; ws.cell(r,1).font=font_title; ws.cell(r,1).alignment=center; ws.cell(r,1).border=border
for c in range(2,11):
    ws.cell(r,c).fill=fill_title; ws.cell(r,c).border=border
r+=1
headers2=['象限','经营角色','标题策略','推广策略','主图策略','详情页策略','测试周期','目标','优先级','备注']
for i,h in enumerate(headers2,1):
    c=ws.cell(r,i,h); c.fill=fill_head; c.font=font_head; c.alignment=center; c.border=border
r+=1
summary_rows=[
    ['🟡黄金词','核心成交词','标题前置核心词，优先占前10字','精准匹配高出价，抢搜索成交','主图1直打夏薄款/纯棉/不勒/防蚊等核心词','前3屏先解释材质、透气、尺码与不勒腿口','7天','CTR提升+成交放量','S级','适合承接主链路'],
    ['🔵引流词','拉新引流词','标题中后段补位，不挤核心成交词','广泛+短语低价测点击，控引流成本','主图5或副图承接泛流量，不抢核心表达','补充线头、起球、掉跟、尺码问题解释','7-14天','低价引流进店','A级','适合做人群放量'],
    ['🟢精准词','高ROI精准词','标题精准补位，做细分矩阵','精准低价高ROI，适合专项计划','主图2-3突出细分功能点和人群场景','详情页做专项解释：新生儿/防蚊/地板防滑等','7天','高ROI高转化','A+','适合专项矩阵'],
    ['⚪废弃词','观察/放弃词','不进核心标题位','暂不投放或极低价测试','不占主图核心资源','仅监控趋势，后续再看是否回升','21天','控制无效消耗','C级','避免浪费预算'],
]
for row in summary_rows:
    for i,v in enumerate(row,1):
        cell=ws.cell(r,i,v); cell.font=font_body; cell.alignment=center if i in [1,7,9] else left; cell.border=border
        if row[0]=='🟡黄金词':
            cell.fill = fill_gold if i==1 else fill_note
        elif row[0]=='🔵引流词':
            cell.fill = fill_flow if i==1 else fill_note
        elif row[0]=='🟢精准词':
            cell.fill = fill_prec if i==1 else fill_note
        else:
            cell.fill = fill_trash if i==1 else fill_note
    r+=1
set_widths(ws,{1:12,2:14,3:20,4:20,5:22,6:22,7:10,8:16,9:10,10:16})
ws.freeze_panes='A3'

for ws in wb.worksheets:
    for row in range(1, ws.max_row+1):
        if row == 1:
            ws.row_dimensions[row].height = 24
        elif row in [2,3,4,5,6]:
            ws.row_dimensions[row].height = 22
        else:
            ws.row_dimensions[row].height = 32
    ws.sheet_view.showGridLines = False

wb.save(out)
print(out)
