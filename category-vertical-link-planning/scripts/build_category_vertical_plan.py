import openpyxl, os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding='utf-8')

def style_cell(cell, fill=None, font=None, align=None, border=None):
    if fill: cell.fill = fill
    if font: cell.font = font
    if align: cell.alignment = align
    if border: cell.border = border

wb = Workbook()
wb.remove(wb.active)

# Colors
GOLD = '7F6000'
BLUE = '1F4E78'
LIGHT_BLUE = 'D9EAF7'
LIGHT_GOLD = 'FCE4D6'
LIGHT_RED = 'FDE9E7'
LIGHT_GREEN = 'E2F0D9'
LIGHT_YELLOW = 'FFF2CC'
LIGHT_PURPLE = 'E4DFEC'
WHITE = 'FFFFFF'
GRAY = 'D9D9D9'
CORE = 'F4CCCC'
DIFF = 'D9EAD3'
TAIL = 'FFF2CC'

thin = Side(style='thin', color='999999')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)

title_font = Font(name='微软雅黑', size=16, bold=True, color=WHITE)
sub_font = Font(name='微软雅黑', size=10, bold=True)
head_font = Font(name='微软雅黑', size=10, bold=True, color=WHITE)
body_font = Font(name='微软雅黑', size=10)

# Data
tracks = [
    {'id':1,'cat':'🔴功能','name':'透气网眼夏薄袜','kw':'透气/网眼/薄款/夏季','strength':'⭐⭐⭐⭐⭐','comp':'🔴红海','pain':'夏天闷脚出汗/袜子厚热/孩子不爱穿','sell':'网眼透气+夏薄不闷+上脚轻薄','search':'高','cvr':'15~24%','price':'¥8-18','blue':'🔴需差异化','prio':'⭐⭐','links':5,'wall':'网眼密度+无骨袜头+A类纯棉','dir':'基础走量盘主入口'},
    {'id':2,'cat':'🔴功能','name':'防臭吸汗基础回购袜','kw':'防臭/吸汗/纯棉/A类','strength':'⭐⭐⭐⭐⭐','comp':'🟠高竞争','pain':'脚汗味重/一天穿完发闷/家长要基础回购款','sell':'防臭吸汗+纯棉舒适+A类安心','search':'高','cvr':'18~28%','price':'¥9-19','blue':'🟢可做细分','prio':'⭐⭐⭐','links':5,'wall':'防臭吸汗对照+A类背书+学生回购场景','dir':'基础高复购利润盘'},
    {'id':3,'cat':'🔴功能','name':'无骨舒适不硌脚袜','kw':'无骨/舒适/亲肤/不硌脚','strength':'⭐⭐⭐','comp':'🟢轻竞争','pain':'袜头磨脚/孩子不舒服/敏感脚不愿穿','sell':'无骨袜头+亲肤柔软+久穿舒适','search':'中','cvr':'20~30%','price':'¥10-20','blue':'🟢轻竞争','prio':'⭐⭐⭐⭐','links':5,'wall':'无骨缝头工艺可视化','dir':'舒适体验差异化盘'},
    {'id':4,'cat':'🔴功能','name':'运动长筒训练袜','kw':'运动/长筒/足球/篮球','strength':'⭐⭐⭐⭐','comp':'🟠高竞争','pain':'运动出汗滑脚/长筒包裹差/训练不耐穿','sell':'长筒包裹+运动透气+耐穿耐磨','search':'中高','cvr':'16~24%','price':'¥10-22','blue':'🟢场景化机会','prio':'⭐⭐⭐','links':5,'wall':'训练场景主图+左右脚包裹感','dir':'运动专项盘'},
    {'id':5,'cat':'🔴功能','name':'舞蹈练功连裤袜','kw':'舞蹈/练功/连裤袜/白色','strength':'⭐⭐⭐⭐','comp':'🟠高竞争','pain':'跳舞掉档/太透太薄/颜色不正/孩子演出不统一','sell':'练功专用+白色正+连裤贴腿','search':'中','cvr':'20~32%','price':'¥12-26','blue':'🟢专项机会','prio':'⭐⭐⭐⭐','links':5,'wall':'舞蹈场景与白色统一需求','dir':'女童专项高意图盘'},
    {'id':6,'cat':'🟠场景','name':'学生校服白袜','kw':'学生/白袜/中筒/校服','strength':'⭐⭐⭐⭐','comp':'🟢轻竞争','pain':'校服搭配不统一/白袜发黄/不耐穿/回购频繁','sell':'校服百搭白袜+中筒整洁+耐穿回购','search':'中高','cvr':'22~34%','price':'¥8-18','blue':'🟢稳定回购','prio':'⭐⭐⭐⭐⭐','links':5,'wall':'校园场景+白袜整洁感','dir':'校园高复购场景盘'},
    {'id':7,'cat':'🟠场景','name':'夏季日常薄袜','kw':'夏季/春夏/日常/薄袜','strength':'⭐⭐⭐⭐⭐','comp':'🔴红海','pain':'日常穿搭怕闷热/夏季换洗频率高','sell':'春夏薄款+日常百搭+换洗方便','search':'高','cvr':'15~22%','price':'¥8-16','blue':'🔴需差异化','prio':'⭐⭐','links':5,'wall':'季节词+基础走量','dir':'日常流量承接盘'},
    {'id':8,'cat':'🟠场景','name':'舞蹈演出白色袜','kw':'舞蹈/演出/白色/女孩','strength':'⭐⭐⭐','comp':'🟢轻竞争','pain':'表演统一性差/丝袜容易勾丝/不够正式','sell':'白色统一+演出专用+不易勾丝','search':'中','cvr':'24~36%','price':'¥12-28','blue':'🟢明确需求','prio':'⭐⭐⭐⭐','links':5,'wall':'演出/考级/练功场景','dir':'高转化专项盘'},
    {'id':9,'cat':'🟠场景','name':'足球篮球训练袜','kw':'足球/篮球/训练/长筒','strength':'⭐⭐⭐','comp':'🟢轻竞争','pain':'训练滑袜/护腿板不稳/长时间运动闷脚','sell':'长筒包裹+运动透气+训练稳定','search':'中','cvr':'18~28%','price':'¥12-24','blue':'🟢专项蓝海','prio':'⭐⭐⭐⭐','links':5,'wall':'训练项目细分','dir':'运动项目专项盘'},
    {'id':10,'cat':'🟠场景','name':'婴儿学步地板袜','kw':'学步/防滑/地板袜/宝宝','strength':'⭐⭐⭐','comp':'🔵纯蓝海','pain':'地板滑/宝宝摔倒/家长担心防滑安全','sell':'防滑点胶+学步保护+宝宝安心','search':'中低','cvr':'28~40%','price':'¥9-20','blue':'🔵纯蓝海','prio':'⭐⭐⭐⭐⭐','links':5,'wall':'学步安全场景强','dir':'婴幼儿长尾高转化盘'},
    {'id':11,'cat':'🟡人群','name':'男童基础运动袜','kw':'男童/运动/防臭/透气','strength':'⭐⭐⭐⭐','comp':'🟢轻竞争','pain':'男孩脚汗重/袜子容易臭/活动量大','sell':'男童运动透气+防臭吸汗+耐穿','search':'中高','cvr':'18~28%','price':'¥9-19','blue':'🟢可专项','prio':'⭐⭐⭐⭐','links':5,'wall':'男童视觉+运动场景','dir':'男童稳定盘'},
    {'id':12,'cat':'🟡人群','name':'女童公主花边袜','kw':'女童/花边/公主/蝴蝶结','strength':'⭐⭐⭐','comp':'🔵纯蓝海','pain':'普通袜子不够好看/裙装搭配不精致','sell':'花边公主感+裙装搭配+拍照出片','search':'中','cvr':'24~38%','price':'¥10-22','blue':'🔵纯蓝海','prio':'⭐⭐⭐⭐⭐','links':5,'wall':'颜值穿搭属性强','dir':'差异化利润盘'},
    {'id':13,'cat':'🟡人群','name':'宝宝婴儿防滑袜','kw':'宝宝/婴儿/防滑/学步','strength':'⭐⭐⭐','comp':'🔵纯蓝海','pain':'宝宝脚嫩/怕滑倒/材质不放心','sell':'柔软亲肤+防滑脚底+A类安心','search':'中低','cvr':'26~40%','price':'¥10-20','blue':'🔵纯蓝海','prio':'⭐⭐⭐⭐⭐','links':5,'wall':'低龄宝宝安全刚需','dir':'低龄宝宝安全盘'},
    {'id':14,'cat':'🟡人群','name':'大童中筒学生袜','kw':'大童/中筒/学生/白袜','strength':'⭐⭐⭐','comp':'🟢轻竞争','pain':'大童脚码大/普通儿童袜偏小/学生需要整洁','sell':'大码适配+中筒包裹+学生搭配','search':'中','cvr':'20~30%','price':'¥9-18','blue':'🟢轻竞争','prio':'⭐⭐⭐⭐','links':5,'wall':'尺码适配+学生场景','dir':'大童细分盘'}
]

# helper title builder

def gen_rows(track):
    if track['cat'] == '🔴功能':
        cat = '功能'
    elif track['cat'] == '🟠场景':
        cat = '场景'
    else:
        cat = '人群'
    name = track['name']
    rows = []
    variants = [
        ('🔥核心', f'{name}-核心款1', f"{name}主核心承接", '立即上架'),
        ('🔥核心', f'{name}-核心款2', f"{name}主核心差异化补位", '立即上架'),
        ('💎差异化', f'{name}-差异化款1', f"{name}差异化场景/卖点", '第二波'),
        ('💎差异化', f'{name}-差异化款2', f"{name}差异化人群/视觉", '第二波'),
        ('🎯长尾', f'{name}-长尾款', f"{name}长尾组合承接", '补充上架'),
    ]
    for idx,(grp,link,pos,sugg) in enumerate(variants, start=1):
        func = []
        mat = []
        people = []
        scene = []
        style = []
        nm = track['name']
        if '透气' in nm or '夏薄' in nm: func += ['透气','网眼']; scene += ['夏季','春夏']; style += ['基础童袜']
        if '防臭' in nm or '吸汗' in nm: func += ['防臭','吸汗']; mat += ['纯棉','A类']; style += ['基础童袜']
        if '无骨' in nm: func += ['无骨','舒适']; mat += ['亲肤棉']; style += ['中筒袜']
        if '运动' in nm or '训练' in nm: func += ['透气','耐穿']; scene += ['运动','训练']; style += ['长筒袜']
        if '舞蹈' in nm or '连裤袜' in nm: func += ['超薄','贴腿']; scene += ['舞蹈','练功']; people += ['女童']; style += ['连裤袜','白袜']
        if '学生' in nm or '校服' in nm: scene += ['校园','校服']; people += ['学生']; style += ['中筒袜','白袜']
        if '学步' in nm or '地板袜' in nm: func += ['防滑']; scene += ['学步','居家']; people += ['宝宝']; style += ['地板袜']
        if '男童' in nm: people += ['男童']; style += ['运动袜']
        if '女童' in nm or '公主' in nm or '花边' in nm: people += ['女童']; style += ['花边袜','公主袜']
        if '婴儿' in nm or '宝宝' in nm: people += ['宝宝','婴儿']
        if '大童' in nm: people += ['大童']; style += ['中筒袜']

        func = '/'.join(dict.fromkeys(func))
        mat = '/'.join(dict.fromkeys(mat))
        people = '/'.join(dict.fromkeys(people))
        scene = '/'.join(dict.fromkeys(scene))
        style = '/'.join(dict.fromkeys(style))

        base = track['kw'].replace('/','')
        title = f"儿童袜子{name}{'男童女童' if not people else ''}{'夏季薄款' if '夏' in nm else ''}"
        if '学生' in nm or '白袜' in nm: title = f"儿童袜子{name}学生校服中筒白袜男童女童纯棉防臭吸汗"
        elif '舞蹈' in nm: title = f"女童{name}儿童白色连裤袜跳舞练功专用夏季薄款打底袜"
        elif '运动' in nm or '训练' in nm: title = f"儿童{name}男童足球篮球训练长筒袜夏季透气吸汗运动袜"
        elif '花边' in nm or '公主' in nm: title = f"女童{name}儿童花边公主袜蝴蝶结中筒袜裙装搭配宝宝袜"
        elif '学步' in nm or '地板袜' in nm or '婴儿' in nm or '宝宝' in nm: title = f"宝宝{name}婴儿学步防滑地板袜儿童薄款软底袜子"
        elif '无骨' in nm: title = f"儿童袜子{name}男童女童纯棉无骨舒适中筒袜夏季薄款"
        elif '防臭' in nm: title = f"儿童袜子{name}男童女童纯棉A类防臭吸汗夏季网眼薄袜"
        elif '透气' in nm: title = f"儿童袜子{name}男童女童夏季网眼薄款透气防臭纯棉童袜"
        elif '男童' in nm: title = f"男童袜子{name}儿童夏季薄款透气防臭吸汗运动袜"
        elif '大童' in nm: title = f"大童{name}儿童学生中筒白袜男童女童夏季校服袜"
        title = title[:30]
        subtitle1 = (title + ' 主打核心需求')[:30]
        subtitle2 = (title + ' 正品质保')[:30]
        wordroad = '/'.join([x for x in [scene, func, mat, people, style] if x])
        rows.append([idx, name, grp, link, pos, wordroad, title, func, mat, people, scene, style, track['search'], track['cvr'], track['comp'], sugg, subtitle1, subtitle2])
    return rows

all_rows = []
for t in tracks:
    all_rows.extend(gen_rows(t))

# Sheet1
ws = wb.create_sheet('1-垂直需求链接总览')
ws.append(['儿童袜/女童袜 类目品类链接垂直规划表（14赛道×5链接=70链接）'])
ws.append(['3级分组: 🔥核心2+💎差异化2+🎯长尾1=5链接/赛道', '🔴功能25+🟠场景25+🟡人群20=70链接'])
ws.append(['数据来源: 店铺原始经营表(销售/访客/转化) + 词路卖点分布5-Sheet + 词根需求拆解7-Sheet'])
ws.append(['序号','赛道类别','赛道名称','核心需求词','需求强度','竞争评级','核心痛点','核心卖点','搜索量基数','CVR区间','客单价区间','蓝海机会','上架优先级','预计链接数','差异化壁垒','主推方向'])
for t in tracks:
    ws.append([t['id'],t['cat'],t['name'],t['kw'],t['strength'],t['comp'],t['pain'],t['sell'],t['search'],t['cvr'],t['price'],t['blue'],t['prio'],t['links'],t['wall'],t['dir']])

# Sheet2-4 grouped
for sheet_name, cat_prefix, title_text in [
    ('2-功能类赛道链接','🔴','🔴 功能类垂直赛道 25链接规划（5赛道×5链接）'),
    ('3-场景类赛道链接','🟠','🟠 场景类垂直赛道 25链接规划（5赛道×5链接）'),
    ('4-人群类赛道链接','🟡','🟡 人群类垂直赛道 20链接规划（4赛道×5链接）')]:
    ws = wb.create_sheet(sheet_name)
    subset = [t for t in tracks if t['cat'].startswith(cat_prefix)]
    ws.append([title_text])
    ws.append(['🔥核心+💎差异化+🎯长尾','按真实经营盘拆赛道，不混盘'])
    for t in subset:
        ws.append([f"赛道{t['id']}: {t['name']} — {t['comp']}", f"核心词: {t['kw']}", f"痛点: {t['pain']}"])
        ws.append(['序号','赛道','分组','链接名称','上架定位','词路定位','主标题(30字)','🔴功能词根','🟠材质词根','🟡人群词根','🟢场景词根','🔵款式词根','搜索量','CVR预估','竞争评级','上架建议'])
        for row in gen_rows(t):
            ws.append(row[:16])

# Sheet5
ws = wb.create_sheet('5-标题词根匹配')
ws.append(['70链接标题与词根匹配分析'])
ws.append(['5类词根体系: 🔴功能/🟠材质/🟡人群/🟢场景/🔵款式','标题尽量承接真实需求'])
ws.append(['序号','赛道','分组','链接名称','上架定位','主标题(30字)','副标题1(30字)','副标题2(30字)','🔴功能词根','🟠材质词根','🟡人群词根','🟢场景词根','🔵款式词根','词路定位'])
for i,row in enumerate(all_rows, start=1):
    ws.append([i,row[1],row[2],row[3],row[4],row[6],row[16],row[17],row[7],row[8],row[9],row[10],row[11],row[5]])

# Sheet6
ws = wb.create_sheet('6-壁垒蓝海策略')
ws.append(['14赛道差异化壁垒与蓝海策略矩阵'])
ws.append(['每赛道核心壁垒+蓝海策略+预计CVR','按蓝海/轻竞争/高竞争排序执行'])
ws.append(['赛道','类别','竞争评级','核心痛点','核心卖点','TOP壁垒','TOP蓝海策略','预计CVR','客单价','上架优先级','执行阶段','预期效果'])
order_map = {'🔵纯蓝海':0,'🟢轻竞争':1,'🟡中竞争':2,'🟠高竞争':3,'🔴红海':4}
for t in sorted(tracks, key=lambda x: order_map.get(x['comp'],9)):
    stage = '第一周🔵' if '蓝海' in t['comp'] else ('第二周🟢' if '轻竞争' in t['comp'] else '第三周🟠')
    effect = '蓝海独占高转化' if '蓝海' in t['comp'] else ('差异化驱动转化' if '轻竞争' in t['comp'] else '主盘承接稳流量')
    strategy = t['dir'] + ' + ' + t['wall']
    ws.append([t['name'],t['cat'],t['comp'],t['pain'],t['sell'],t['wall'],strategy,t['cvr'],t['price'],t['prio'],stage,effect])

# Styling
for ws in wb.worksheets:
    ws.freeze_panes = 'A4'
    for row in ws.iter_rows():
        for cell in row:
            cell.font = body_font
            cell.alignment = left
            cell.border = border
    max_col = ws.max_column
    if ws.max_row >= 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        style_cell(ws.cell(1,1), fill=PatternFill('solid', fgColor=GOLD), font=title_font, align=center, border=border)
    if ws.max_row >= 2:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        style_cell(ws.cell(2,1), fill=PatternFill('solid', fgColor=LIGHT_GOLD), font=sub_font, align=left, border=border)
    # style header rows and race summary rows
    for r in range(3, ws.max_row+1):
        vals = [ws.cell(r,c).value for c in range(1, min(ws.max_column,4)+1)]
        first = str(vals[0]) if vals and vals[0] is not None else ''
        if first == '序号' or first == '赛道' or first == '排名' or first == '#':
            for c in range(1, ws.max_column+1):
                style_cell(ws.cell(r,c), fill=PatternFill('solid', fgColor=BLUE), font=head_font, align=center, border=border)
        elif first.startswith('赛道'):
            for c in range(1, ws.max_column+1):
                style_cell(ws.cell(r,c), fill=PatternFill('solid', fgColor=LIGHT_BLUE), font=sub_font, align=left, border=border)
        else:
            grp = str(ws.cell(r,3).value) if ws.max_column >=3 and ws.cell(r,3).value else ''
            if grp == '🔥核心':
                for c in range(1, ws.max_column+1):
                    style_cell(ws.cell(r,c), fill=PatternFill('solid', fgColor=CORE), border=border)
            elif grp == '💎差异化':
                for c in range(1, ws.max_column+1):
                    style_cell(ws.cell(r,c), fill=PatternFill('solid', fgColor=DIFF), border=border)
            elif grp == '🎯长尾':
                for c in range(1, ws.max_column+1):
                    style_cell(ws.cell(r,c), fill=PatternFill('solid', fgColor=TAIL), border=border)
    widths = [8,14,16,22,18,26,34,18,16,14,16,16,10,12,12,14,24,24]
    for i,w in enumerate(widths, start=1):
        if i <= ws.max_column:
            ws.column_dimensions[get_column_letter(i)].width = w
    for r in range(1, ws.max_row+1):
        ws.row_dimensions[r].height = 24

out = r'C:\Users\ALIENWARE\Desktop\类目品类链接垂直规划.xlsx'
wb.save(out)
print(out)
