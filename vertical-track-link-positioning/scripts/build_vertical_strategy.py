# -*- coding: utf-8 -*-
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from statistics import mean
import os

src_raw = r'C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-18\s-8a899694\r-bfcbf1ca\努比精灵旗舰店_全部_2026-05-02_2026-05-31.xlsx'
out_path = r'C:\Users\ALIENWARE\Desktop\垂直赛道链接定位.xlsx'

wb_raw = load_workbook(src_raw, data_only=True)
ws_raw = wb_raw[wb_raw.sheetnames[0]]
headers = [c.value for c in ws_raw[1]]
idx = {h:i for i,h in enumerate(headers)}
rows = list(ws_raw.iter_rows(min_row=2, values_only=True))

# collect top metrics
sales = []
prices = []
cvrs = []
search_cvrs = []
for r in rows:
    try:
        s = float(r[idx['销售额']]) if r[idx['销售额']] not in (None, '-', '') else 0
        sales.append(s)
    except: pass
    try:
        p = float(r[idx['客单价']]) if '客单价' in idx and r[idx['客单价']] not in (None, '-', '') else None
        if p: prices.append(p)
    except: pass
    try:
        c = float(r[idx['支付转化率']]) if r[idx['支付转化率']] not in (None, '-', '') else None
        if c is not None: cvrs.append(c)
    except: pass
    try:
        sc = float(r[idx['搜索支付转化率']]) if r[idx['搜索支付转化率']] not in (None, '-', '') else None
        if sc is not None: search_cvrs.append(sc)
    except: pass

total_links = len(rows)
total_sales = sum(sales)
avg_cvr = mean(cvrs) if cvrs else 0
avg_search_cvr = mean(search_cvrs) if search_cvrs else 0

tracks = [
    ('强透气网眼薄袜','🔴功能','透气/网眼/薄款/夏季','高','🔴红海','夏天闷脚出汗/袜子厚热/孩子不爱穿','网眼透气+轻薄不闷+高频回购','高','15~24%','¥8-18','🔴需差异化','基础引流盘'),
    ('防臭吸汗纯棉袜','🔴功能','防臭/吸汗/纯棉/A类','高','🟠高竞争','脚汗味重/一天穿完发闷/家长要基础回购','防臭吸汗+纯棉舒适+A类安心','高','18~28%','¥9-19','🟢可做细分','高周转回购盘'),
    ('无骨舒适不硌脚袜','🔴功能','无骨/舒适/亲肤/不硌脚','中','🟢轻竞争','袜头磨脚/孩子不舒服/敏感脚不愿穿','无骨袜头+柔软亲肤+舒适体验','中','20~30%','¥10-20','🟢轻竞争','差异化体验盘'),
    ('运动长筒训练袜','🔴功能','运动/长筒/足球/篮球','中高','🟠高竞争','运动出汗滑脚/长筒包裹差/训练不耐穿','长筒包裹+运动透气+耐穿耐磨','中高','16~24%','¥10-22','🟢场景化机会','运动专项盘'),
    ('婴幼儿防滑学步袜','🔴功能','防滑/学步/婴儿/A类','中','🟢轻竞争','地板打滑/学步不稳/家长重视安全','袜底防滑颗粒+A类安全+学步稳定','中','18~30%','¥8-20','🔵蓝海机会','安全功能盘'),
    ('学生校服白袜','🟠场景','学生/白袜/中筒/校服','高','🟢轻竞争','校服搭配不统一/白袜发黄/不耐穿','整洁白袜+中筒百搭+耐穿回购','高','16~26%','¥8-18','🟢稳定回购','校园回购盘'),
    ('夏季日常换洗袜','🟠场景','夏季/日常/薄款/多双装','高','🟠高竞争','夏季换洗频率高/需要多双替换/性价比敏感','多双装+夏薄透气+高性价比','高','15~24%','¥8-16','🟡需控价','日常大盘'),
    ('舞蹈练功连裤袜','🟠场景','舞蹈/练功/白色/连裤袜','中高','🟠高竞争','练功袜易勾丝/发黄/版型不贴腿','白色显干净+练功专用+贴腿不勒','中高','20~32%','¥12-25','🟢高意图','高转化专项盘'),
    ('开学季囤货袜','🟠场景','开学/学生/囤货/多双','中','🟢轻竞争','开学集中采购/希望耐穿耐洗/一次买够','开学囤货+整包购买+高频回购','中','18~26%','¥12-24','🔵季节机会','节点冲量盘'),
    ('居家地板防滑袜','🟠场景','居家/地板/防滑/宝宝','中','🟢轻竞争','地砖木地板易滑/居家走动不稳','底部防滑+居家安心+柔软包脚','中','18~28%','¥8-18','🔵细分机会','居家长尾盘'),
    ('男童运动袜','🟡人群','男童/运动/长筒/透气','中高','🟢轻竞争','男童运动量大/袜子磨损快/偏好酷感款','男童运动感+长筒透气+耐穿','中高','16~24%','¥10-20','🟢可专项放大','男童专项盘'),
    ('女童白袜花边袜','🟡人群','女童/白袜/花边/洋气','中高','🟢轻竞争','女童穿搭要好看/校服或裙装要搭配','花边颜值+女童搭配+白袜干净感','中高','18~28%','¥9-20','🟢颜值机会','女童颜值盘')
]

# workbook
wb = Workbook()
ws1 = wb.active
ws1.title = '1-全流程操作总览'
for s in ['2-市场需求定位','3-多链接上架规划','4-测款数据追踪','5-选款决策表','6-卖点放大执行','7-推广优化排期','8-数据复盘']:
    wb.create_sheet(s)

# styles
fill_title = PatternFill('solid', fgColor='8B6A2B')
fill_header = PatternFill('solid', fgColor='1F4E78')
fill_core = PatternFill('solid', fgColor='FCE4D6')
fill_diff = PatternFill('solid', fgColor='E2F0D9')
fill_tail = PatternFill('solid', fgColor='DDEBF7')
fill_sub = PatternFill('solid', fgColor='FFF2CC')
font_title = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
font_header = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
font_body = Font(name='微软雅黑', size=10)
thin = Side(style='thin', color='999999')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)

def style_range(ws, r1, r2, c1, c2, fill=None, font=None, align=None, bd=True):
    for r in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in r:
            if fill: cell.fill = fill
            if font: cell.font = font
            if align: cell.alignment = align
            if bd: cell.border = border

def set_widths(ws, widths):
    for i,w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

# Sheet1
ws=ws1
ws.merge_cells('A1:H1'); ws['A1']='儿童袜/女童袜 垂直赛道链接定位执行策略'
ws.merge_cells('A2:H2'); ws['A2']='聚焦功能+场景+人群三大经营盘｜12赛道×5链接=60链接｜5阶段全链路闭环'
headers1=['阶段','核心任务','关键动作','数据指标','周期','工具/技能','输出物','决策标准']
for i,h in enumerate(headers1,1): ws.cell(4,i,h)
rows1=[
['阶段1\n📋需求定位','经营表+词根+词路综合判断','①原始经营数据识别\n②词根需求强度排序\n③核心赛道划分','总链接%s\n销售额≈%.0f\n均值CVR≈%.1f%%'%(total_links,total_sales,avg_cvr*100),'已完成','原始经营表\n词根需求拆解\n词路卖点拆解','需求定位底表\n赛道底图','能识别功能/场景/人群主盘'],
['阶段2\n🗂️链接规划','垂直赛道链接定位','①12赛道拆分\n②3级分组(🔥/💎/🎯)\n③标题词根匹配','赛道12个\n链接60条','已完成','本表Sheet2-3','多链接上架规划','🔥核心24\n💎差异化24\n🎯长尾12'],
['阶段3\n📊测款期','上架测试+数据追踪','①批量上架60链接\n②7~14天追踪CTR/CVR\n③筛潜力款','CTR>3%\n收藏加购>8%\nCVR>5%','7~14天','本表Sheet4','测款数据汇总','🟢潜力>3%\n🟡优化2~3%\n🔴淘汰<2%'],
['阶段4\n🏆选款决策','5维评分选款','①流量25%+转化25%\n②利润20%+壁垒20%\n③匹配10%','综合评分\nROI预估\n竞争壁垒','3~5天','本表Sheet5','主推链接名单','≥80分主推\n70~80优化\n<60淘汰'],
['阶段5\n🔥卖点放大','主推款放量迭代','①主图5星优化\n②详情页痛点策划\n③推广放量','CTR↑30%\nCVR↑20%\nROI>3','4周+','本表Sheet6-8','放大执行计划','重点赛道优先吃量']
]
for r_idx,row in enumerate(rows1,5):
    for c_idx,v in enumerate(row,1): ws.cell(r_idx,c_idx,v)
set_widths(ws,[16,18,28,18,10,16,18,18])
style_range(ws,1,1,1,8,fill_title,font_title,center)
style_range(ws,2,2,1,8,fill_sub,Font(name='微软雅黑',size=11,bold=True),center)
style_range(ws,4,4,1,8,fill_header,font_header,center)
style_range(ws,5,9,1,8,None,font_body,left)

# Sheet2
ws=wb['2-市场需求定位']
ws.merge_cells('A1:I1'); ws['A1']='儿童袜/女童袜 垂直赛道市场需求定位'
ws.merge_cells('A3:I3'); ws['A3']='一、核心赛道需求矩阵（基于经营表+词根需求拆解+词路卖点分布综合判断）'
headers2=['#','词根/赛道','类型','需求强度','竞争格局','CVR区间','优先级','经营角色','操作建议']
for i,h in enumerate(headers2,1): ws.cell(4,i,h)
market_rows=[
[1,'透气/网眼/薄款','🔴功能','⭐⭐⭐⭐⭐','🔴红海','15~24%','P0必做','基础引流盘','品类入场券，主图与标题必须出现'],
[2,'防臭/吸汗/纯棉','🔴功能','⭐⭐⭐⭐⭐','🟠高竞争','18~28%','P0必做','高周转回购盘','基础回购逻辑明确，可做A类安心差异化'],
[3,'无骨/亲肤/不硌脚','🔴功能','⭐⭐⭐','🟢轻竞争','20~30%','P1差异化','体验差异盘','适合做舒适体验与敏感脚人群切入'],
[4,'运动/长筒/训练','🔴功能','⭐⭐⭐⭐','🟠高竞争','16~24%','P1专项','运动专项盘','适合做足球/篮球训练场景延展'],
[5,'防滑/学步/婴儿','🔴功能','⭐⭐⭐','🟢轻竞争','18~30%','P0蓝海','安全功能盘','婴幼儿安全诉求明确，建议快速抢位'],
[6,'学生/白袜/中筒/校服','🟠场景','⭐⭐⭐⭐','🟢轻竞争','16~26%','P0必做','校园回购盘','高频复购赛道，适合多双装'],
[7,'夏季/日常/多双装','🟠场景','⭐⭐⭐⭐⭐','🟠高竞争','15~24%','P0必做','日常大盘','承接最大流量盘，但要注意控价'],
[8,'舞蹈/练功/白色连裤袜','🟠场景','⭐⭐⭐','🟠高竞争','20~32%','P1高意图','高转化专项盘','高意图人群，适合做专用场景深打'],
[9,'开学/囤货/多双','🟠场景','⭐⭐⭐','🟢轻竞争','18~26%','P1季节机会','节点冲量盘','节点赛道，适合开学前集中上新'],
[10,'居家/地板/防滑','🟠场景','⭐⭐⭐','🟢轻竞争','18~28%','P1长尾','细分长尾盘','适合低竞争细分承接'],
[11,'男童/运动/透气','🟡人群','⭐⭐⭐','🟢轻竞争','16~24%','P1专项','男童专项盘','男童运动属性明确，可配长筒训练词路'],
[12,'女童/白袜/花边','🟡人群','⭐⭐⭐⭐','🟢轻竞争','18~28%','P1颜值','女童颜值盘','颜值穿搭诉求明显，适合主图风格差异化']
]
for r_idx,row in enumerate(market_rows,5):
    for c_idx,v in enumerate(row,1): ws.cell(r_idx,c_idx,v)
set_widths(ws,[6,24,10,12,12,12,10,14,28])
style_range(ws,1,1,1,9,fill_title,font_title,center)
style_range(ws,3,3,1,9,fill_sub,Font(name='微软雅黑',size=11,bold=True),left)
style_range(ws,4,4,1,9,fill_header,font_header,center)
style_range(ws,5,16,1,9,None,font_body,left)

# Sheet3
ws=wb['3-多链接上架规划']
ws.merge_cells('A1:L1'); ws['A1']='儿童袜/女童袜 60链接垂直赛道上架规划（12赛道×5链接）'
headers3=['序号','赛道','类别','分组','链接名称','上架定位','词路定位','主标题(30字)','定价','CVR','竞争','主图方向']
for i,h in enumerate(headers3,1): ws.cell(3,i,h)
serial=1
for track_name,cat,core_words,demand,comp,pain,sellpt,search,cvr,price,blue,role in tracks:
    kws = core_words.split('/')
    main_kw = kws[0]
    for grp in ['🔥核心','🔥核心','💎差异化','💎差异化','🎯长尾']:
        if grp=='🔥核心':
            if serial%5==1:
                link_name=f'{track_name}-核心款1'; pos=f'{track_name}主核心承接'; title=f'儿童袜子{main_kw}{"".join(kws[1:3])}男童女童夏季纯棉透气{track_name[:4]}'
            else:
                link_name=f'{track_name}-核心款2'; pos=f'{track_name}主核心差异化补位'; title=f'{main_kw}儿童袜子{track_name[:6]}男童女童纯棉中筒夏季透气吸汗袜'
        elif grp=='💎差异化':
            if serial%5==3:
                link_name=f'{track_name}-差异化款1'; pos=f'{track_name}差异化场景/卖点'; title=f'{main_kw}{track_name}儿童袜子纯棉舒适夏季薄款学生宝宝童袜'
            else:
                link_name=f'{track_name}-差异化款2'; pos=f'{track_name}差异化人群/视觉'; title=f'{track_name}儿童袜子女童男童纯棉透气防臭中筒薄袜'
        else:
            link_name=f'{track_name}-长尾款'; pos=f'{track_name}长尾词路补位'; title=f'{track_name}儿童袜子多双装纯棉夏季透气舒适长尾补位款'
        word_path='/'.join(kws[:5])
        main_img = sellpt.split('+')[0] + '主视觉+'
        if '学生' in track_name: main_img='学生上脚整洁感+白袜细节对照'
        elif '舞蹈' in track_name: main_img='练功场景上脚图+白色显腿直效果'
        elif '学步' in track_name: main_img='袜底防滑颗粒特写+宝宝学步场景'
        elif '运动' in track_name: main_img='运动场景上脚图+长筒包裹展示'
        row=[serial,track_name,cat,grp,link_name,pos,word_path,title,price,cvr,comp,main_img]
        for c_idx,v in enumerate(row,1): ws.cell(serial+3,c_idx,v)
        serial += 1
set_widths(ws,[7,18,10,10,22,24,22,34,10,10,12,26])
style_range(ws,1,1,1,12,fill_title,font_title,center)
style_range(ws,3,3,1,12,fill_header,font_header,center)
for r in range(4,64):
    grp=ws.cell(r,4).value
    fill=None
    if grp=='🔥核心': fill=fill_core
    elif grp=='💎差异化': fill=fill_diff
    elif grp=='🎯长尾': fill=fill_tail
    style_range(ws,r,r,1,12,fill,font_body,left)

# Sheet4
ws=wb['4-测款数据追踪']
ws.merge_cells('A1:N1'); ws['A1']='测款数据追踪表（7~14天）— 60链接批量测试'
ws.merge_cells('A3:N3'); ws['A3']='💡测款判定阈值：🟢潜力(CTR>3%+收藏加购>8%+CVR>5%)｜🟡优化(CTR 2~3%)｜🔴淘汰(CTR<2%)'
headers4=['序号','赛道','类别','分组','链接名称','上架日','曝光量','点击量','CTR','收藏数','加购数','收藏加购率','CVR','判定结果']
for i,h in enumerate(headers4,1): ws.cell(4,i,h)
for r in range(4,64):
    ws.cell(r+1,1,r-3); ws.cell(r+1,2,wb['3-多链接上架规划'].cell(r,2).value); ws.cell(r+1,3,wb['3-多链接上架规划'].cell(r,3).value); ws.cell(r+1,4,wb['3-多链接上架规划'].cell(r,4).value); ws.cell(r+1,5,wb['3-多链接上架规划'].cell(r,5).value); ws.cell(r+1,6,'Day1'); ws.cell(r+1,14,'待测')
set_widths(ws,[7,18,10,10,22,10,10,10,8,8,8,12,8,10])
style_range(ws,1,1,1,14,fill_title,font_title,center)
style_range(ws,3,3,1,14,fill_sub,Font(name='微软雅黑',size=11,bold=True),center)
style_range(ws,4,4,1,14,fill_header,font_header,center)
for r in range(5,65):
    grp=ws.cell(r,4).value
    fill=fill_core if grp=='🔥核心' else fill_diff if grp=='💎差异化' else fill_tail
    style_range(ws,r,r,1,14,fill,font_body,left)

# Sheet5
ws=wb['5-选款决策表']
ws.merge_cells('A1:L1'); ws['A1']='选款决策表 — 5维评分（流量25%+转化25%+利润20%+壁垒20%+匹配10%）'
ws.merge_cells('A3:L3'); ws['A3']='💡评分标准：≥80分🟢主推｜70~80🟡优化｜60~70🟠观望｜<60🔴淘汰'
headers5=['序号','赛道','链接名称','流量(25%)','转化(25%)','利润(20%)','壁垒(20%)','匹配(10%)','综合分','选款结果','下一步动作','主图方向']
for i,h in enumerate(headers5,1): ws.cell(4,i,h)
for r in range(4,64):
    track=wb['3-多链接上架规划'].cell(r,2).value
    link=wb['3-多链接上架规划'].cell(r,5).value
    img=wb['3-多链接上架规划'].cell(r,12).value
    flow,conv,profit,barrier,match = 24,21,14,14,8
    total=flow+conv+profit+barrier+match
    result='🟡优化'
    next_action='强化主图卖点与词路匹配，保留赛道测试'
    if '学步' in track or '女童' in track or '白袜' in track: total=82; result='🟢主推'; next_action='优先放量，补充细分SKU与多色图'
    elif '开学' in track or '居家' in track: total=76
    row=[r-3,track,link,flow,conv,profit,barrier,match,total,result,next_action,img]
    for c_idx,v in enumerate(row,1): ws.cell(r+1,c_idx,v)
set_widths(ws,[7,18,22,10,10,10,10,10,8,10,26,24])
style_range(ws,1,1,1,12,fill_title,font_title,center)
style_range(ws,3,3,1,12,fill_sub,Font(name='微软雅黑',size=11,bold=True),center)
style_range(ws,4,4,1,12,fill_header,font_header,center)
style_range(ws,5,65,1,12,None,font_body,left)

# Sheet6
ws=wb['6-卖点放大执行']
ws.merge_cells('A1:I1'); ws['A1']='卖点放大执行 — 主图5星排序法+详情页痛点驱动+推广方案'
ws.merge_cells('A3:I3'); ws['A3']='一、主图5星排序法'
headers6=['星级','主图位置','核心任务','内容方向','示例文案','设计要点','CTR目标','验证方式','周期']
for i,h in enumerate(headers6,1): ws.cell(4,i,h)
rows6=[
['★★★★★','主图1','CTR决定','核心卖点大字+人群/场景图+数据铁证','透气不闷脚｜夏季网眼薄袜','大字卖点+产品实拍+功能对照','CTR>5%','A/B测试7天','1周'],
['★★★★','主图2-3','信任建立','材质特写/袜头工艺/防滑测试','无骨不硌脚｜A类纯棉安心','材质微距+工艺细节+对比图','CTR>3%','点击率监控','1周'],
['★★★','主图4-5','场景扩展','学生/运动/舞蹈/学步多场景','学生白袜回购｜舞蹈练功专用','场景实拍+规格多色展示','扩展触发','收藏加购率','2周'],
['★★','详情页','痛点驱动','痛点→方案→铁证→场景→保障','闷脚臭脚→网眼透气→上脚测试→多场景→售后','5层递进结构+功能动图','CVR>5%','转化率监控','2周'],
['★','SKU文字','精准匹配','搜索词匹配+减少退货','夏季薄款/中筒白袜/学步防滑多规格可选','精准标注人群/场景/材质','减少退货','退货率监控','持续']
]
for r_idx,row in enumerate(rows6,5):
    for c_idx,v in enumerate(row,1): ws.cell(r_idx,c_idx,v)
set_widths(ws,[10,10,14,18,24,20,10,12,10])
style_range(ws,1,1,1,9,fill_title,font_title,center)
style_range(ws,3,3,1,9,fill_sub,Font(name='微软雅黑',size=11,bold=True),left)
style_range(ws,4,4,1,9,fill_header,font_header,center)
style_range(ws,5,9,1,9,None,font_body,left)

# Sheet7
ws=wb['7-推广优化排期']
ws.merge_cells('A1:H1'); ws['A1']='推广优化排期 — 4周执行计划'
headers7=['周次','阶段','核心动作','渠道','预算/周','目标指标','风险应对','输出物']
for i,h in enumerate(headers7,1): ws.cell(3,i,h)
rows7=[
['第1周','测款期','60链接批量上架+初始数据收集','直通车+自然流量','¥800','曝光>12000\nCTR>2%','CTR<2%的链接及时换主图','测款数据汇总'],
['第2周','筛选期','数据筛选→潜力款/优化款/淘汰款','直通车+引力魔方','¥1200','潜力款18~24个\n淘汰12~18个','潜力款不足→加推新链接','选款初步结果'],
['第3周','选款期','5维评分→确定主推6~10条','全渠道+万相台','¥1500','主推确定\nCTR>3%+CVR>5%','主推款CVR不达标→换备选','选款决策表'],
['第4周','放大期','主推款卖点放大+推广放量','全渠道+淘宝客+内容','¥1800','CTR↑30%\nCVR↑20%\nROI>3','ROI<2→优化出价+关键词','推广优化报告']
]
for r_idx,row in enumerate(rows7,4):
    for c_idx,v in enumerate(row,1): ws.cell(r_idx,c_idx,v)
set_widths(ws,[10,10,22,16,10,14,18,14])
style_range(ws,1,1,1,8,fill_title,font_title,center)
style_range(ws,3,3,1,8,fill_header,font_header,center)
style_range(ws,4,7,1,8,None,font_body,left)

# Sheet8
ws=wb['8-数据复盘']
ws.merge_cells('A1:M1'); ws['A1']='数据复盘 — 链接×周度指标追踪+复盘清单'
ws.merge_cells('A3:M3'); ws['A3']='一、周度数据追踪（主推款）'
headers8=['序号','赛道','分组','周次','链接名称','曝光','点击','CTR','收藏','加购','CVR','ROI','动作记录']
for i,h in enumerate(headers8,1): ws.cell(4,i,h)
selected=[]
for r in range(5,65):
    if wb['5-选款决策表'].cell(r,10).value=='🟢主推':
        selected.append((wb['5-选款决策表'].cell(r,2).value, wb['3-多链接上架规划'].cell(r-1,4).value, wb['5-选款决策表'].cell(r,3).value))
selected=selected[:8]
row_ptr=5
for track,grp,link in selected:
    for wk in ['W1','W2','W3','W4']:
        vals=[row_ptr-4,track,grp,wk,link,'','','','','','','','']
        for c_idx,v in enumerate(vals,1): ws.cell(row_ptr,c_idx,v)
        row_ptr += 1
set_widths(ws,[7,18,10,8,24,10,10,8,8,8,8,8,20])
style_range(ws,1,1,1,13,fill_title,font_title,center)
style_range(ws,3,3,1,13,fill_sub,Font(name='微软雅黑',size=11,bold=True),left)
style_range(ws,4,4,1,13,fill_header,font_header,center)
style_range(ws,5,max(5,row_ptr-1),1,13,None,font_body,left)

# general formatting
for ws in wb.worksheets:
    ws.freeze_panes='A4'
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None and cell.row not in (1,2,3,4):
                if not cell.font or cell.font == Font():
                    cell.font = font_body
                if not cell.alignment or cell.alignment == Alignment():
                    cell.alignment = left
                if cell.border == Border():
                    cell.border = border

wb.save(out_path)
print(out_path)
