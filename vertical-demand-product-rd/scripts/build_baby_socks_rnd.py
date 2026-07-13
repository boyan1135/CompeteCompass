import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from pathlib import Path

desktop = Path(r'C:\Users\ALIENWARE\Desktop')
outfile = desktop / '婴儿袜子_爆款-垂直需求产品研发.xlsx'

wb = Workbook()
wb.remove(wb.active)

fill_title = PatternFill('solid', fgColor='7F6000')
fill_section = PatternFill('solid', fgColor='1F4E78')
fill_header = PatternFill('solid', fgColor='D9E2F3')
fill_sub = PatternFill('solid', fgColor='FFF2CC')
white_font = Font(name='微软雅黑', size=12, bold=True, color='FFFFFF')
section_font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
header_font = Font(name='微软雅黑', size=10, bold=True)
body_font = Font(name='微软雅黑', size=10)
title_font = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)
thin = Side(style='thin', color='999999')
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_range(ws, start_row, end_row, start_col, end_col, fill=None, font=None, align=None):
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(r, c)
            cell.border = border
            if fill:
                cell.fill = fill
            if font:
                cell.font = font
            cell.alignment = align or left

def merge_title(ws, text, end_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    c = ws.cell(1, 1)
    c.value = text
    c.fill = fill_title
    c.font = title_font
    c.alignment = center
    ws.row_dimensions[1].height = 28

def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def section(ws, row, text, end_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end_col)
    c = ws.cell(row, 1)
    c.value = text
    c.fill = fill_section
    c.font = section_font
    c.alignment = left
    style_range(ws, row, row, 1, end_col, fill=fill_section, font=section_font, align=left)
    ws.row_dimensions[row].height = 22

# Sheet1
ws = wb.create_sheet('1-研发全景总览')
merge_title(ws, '婴儿袜子 · 爆款-垂直需求产品研发总览 【市场需求→产品赛道→研发优先级→后续主图/详情/视频承接】', 10)
section(ws, 3, '一、数据源与研发判断总览', 10)
headers = ['数据维度', '数据量/来源', '关键发现', '对产品研发的意义', '可信度', '承接下游']
for i, h in enumerate(headers, 1):
    ws.cell(4, i).value = h
style_range(ws, 4, 4, 1, 6, fill=fill_header, font=header_font, align=center)
rows = [
    ['市场竞品', '2372链接/行业竞品表', '价格带集中在¥10-25；夏薄、网眼、纯棉、长筒防蚊为主盘', '说明基础走量盘已经成熟，研发不能只做泛款', '高', '承接Sheet2/3'],
    ['搜索词', '53词/关键词表', '“婴儿袜子”“宝宝袜子夏薄款”“0-3个月”“长筒防蚊”形成主入口+专项入口', '可拆基础盘、月龄盘、防蚊盘、防滑盘', '高', '承接Sheet2/4'],
    ['评价数据', '2838条/3竞品', '好评集中在柔软、透气、合适；差评集中在线头、起球、勒、掉跟', '研发重点要解决“舒适+稳定+品质”三矛盾', '高', '承接Sheet3/5'],
    ['问大家', '593条/3竞品', '买前高频问题：勒不勒、掉不掉、线头多不多、适合新生儿吗、夏天闷不闷', '问大家暴露的是购买决策阻碍，必须前置到产品定义', '高', '承接Sheet3/6'],
]
for r, row in enumerate(rows, 5):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 5, 8, 1, 6, font=body_font, align=left)
section(ws, 10, '二、类目核心研发结论', 10)
for i, h in enumerate(['结论编号', '核心判断', '数据依据', '研发含义', '优先级', '建议动作'], 1):
    ws.cell(11, i).value = h
style_range(ws, 11, 11, 1, 6, fill=fill_header, font=header_font, align=center)
conclusions = [
    ['R1', '婴儿袜子不是单一类目，而是多垂直需求盘', '关键词+问大家+评价交叉验证', '不能只做一个泛款，要做赛道矩阵', 'P0', '先建立5大赛道产品池'],
    ['R2', '行业通用卖点已卷烂，真正机会在矛盾需求解决', '“不勒但不掉”“长筒防蚊但不闷”“新生儿安心但耐穿”', '产品结构和工艺要成为主卖点', 'P0', '优先做结构型研发'],
    ['R3', '新生儿/小月龄和长筒防蚊是明确可切专项', '关键词已有专项词，问大家有强决策疑问', '适合做垂直需求爆款切口', 'P0', '先打样0-3月与长筒款'],
    ['R4', '学步防滑与胖脚不勒属于增量细分盘', '需求量不如基础盘大，但差异化更强', '适合作为利润款/副爆款', 'P1', '第二阶段并行开发'],
]
for r, row in enumerate(conclusions, 12):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 12, 15, 1, 6, font=body_font, align=left)
section(ws, 17, '三、5大垂直需求赛道总览', 10)
for i, h in enumerate(['赛道', '核心人群', '核心场景', '核心痛点', '推荐产品方向', '商业角色', '优先级'], 1):
    ws.cell(18, i).value = h
style_range(ws, 18, 18, 1, 7, fill=fill_header, font=header_font, align=center)
tracks = [
    ['透气网眼夏薄款', '6-24个月通用人群', '夏季日常穿着', '闷脚、出汗、厚重', '基础走量透气网眼袜', '引流+走量', 'P0'],
    ['新生儿无骨安心款', '0-3月/3-6月新手妈妈', '出生/居家/敏感肌', '线头、骨缝、勒痕、材质焦虑', '无骨缝/A类/超柔软安心袜', '形象款+高信任', 'P0'],
    ['松口不勒防掉款', '胖脚宝宝/好动宝宝', '日常外出/久穿', '勒腿、掉跟、滑落', '松口结构+弹力防掉跟袜', '核心爆款', 'P0'],
    ['防滑学步功能款', '6-12月/1-3岁学步期', '地板/爬行/走路', '打滑、摔倒、不稳', '3D硅胶防滑学步袜', '利润款', 'P1'],
    ['长筒防蚊场景款', '夏季外出/空调房妈妈', '防蚊、空调房、露腿', '腿部防护不足、闷热、下滑', '长筒防蚊透气袜', '差异化副爆款', 'P1'],
]
for r, row in enumerate(tracks, 19):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 19, 23, 1, 7, font=body_font, align=left)
set_widths(ws, [18, 18, 18, 24, 26, 14, 10, 14, 14, 14])

# Sheet2
ws = wb.create_sheet('2-垂直赛道规划')
merge_title(ws, '婴儿袜子 · 垂直需求赛道规划 【来自市场/关键词/评价/问大家→形成产品研发主赛道】', 10)
section(ws, 3, '一、5大赛道研发定位矩阵', 10)
headers = ['赛道编号', '赛道名称', '关键词承接', '问大家承接', '评价承接', '产品核心定义', '差异化壁垒', '价格带', '开发优先级', '后续承接']
for i, h in enumerate(headers, 1):
    ws.cell(4, i).value = h
style_range(ws, 4, 4, 1, 10, fill=fill_header, font=header_font, align=center)
rows = [
    ['T01', '透气网眼夏薄款', '婴儿袜子夏薄款/宝宝夏袜', '夏天穿闷不闷', '透气/薄/舒服', '网眼面积更大、薄而不空、夏季专穿', '网眼密度+薄款实测', '¥12-19', 'P0', '主图透气/视频透气实测'],
    ['T02', '新生儿无骨安心款', '新生婴儿袜子/0到3个月', '适合新生儿吗/有线头吗', '柔软/亲肤/线头', '无骨缝+A类+月龄精准尺码', '无骨缝+0勒痕+安全认证', '¥15-25', 'P0', '详情页安全/视频亲肤'],
    ['T03', '松口不勒防掉款', '松口/不勒/不掉跟', '大腿根会不会勒/会不会掉', '不勒/不掉/合适', '袜口梯度松紧+脚踝包裹防掉', '松口不勒+防掉跟结构', '¥16-26', 'P0', '主图对比/详情页实测'],
    ['T04', '防滑学步功能款', '防滑袜/学步袜', '学步会不会滑', '防滑需求低提及但高转化', '硅胶防滑+透气+稳走', '3D硅胶点阵+抓地力测试', '¥18-30', 'P1', '视频学步场景'],
    ['T05', '长筒防蚊场景款', '婴儿长筒袜/防蚊袜婴儿', '能到大腿根吗/驱蚊有用吗', '夏天蚊子多/外出搭配', '长筒覆盖+轻薄透气+腿部防护', '长筒高度+夏季防护场景', '¥18-32', 'P1', '主图场景/视频户外防蚊'],
]
for r, row in enumerate(rows, 5):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 5, 9, 1, 10, font=body_font, align=left)
section(ws, 11, '二、赛道角色分工', 10)
for i, h in enumerate(['赛道', '链接角色', '目标', '建议链接数', '建议首发节奏', '备注'], 1):
    ws.cell(12, i).value = h
style_range(ws, 12, 12, 1, 6, fill=fill_header, font=header_font, align=center)
rows2 = [
    ['透气网眼夏薄款', '基础引流款', '承接大盘流量', '2-3', '第一批首发', '必须有高性价比多双装'],
    ['新生儿无骨安心款', '高信任爆款', '建立品牌专业度', '2', '第一批首发', '适合做A类/礼盒/安心表达'],
    ['松口不勒防掉款', '核心爆款', '解决高频痛点拿转化', '2', '第一批首发', '最适合做核心利润链接'],
    ['防滑学步功能款', '利润款', '拉高客单和功能感', '1-2', '第二批', '适合1-3岁人群扩展'],
    ['长筒防蚊场景款', '季节差异化款', '做场景专项流量', '1-2', '第二批', '适合夏季重点投放'],
]
for r, row in enumerate(rows2, 13):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 13, 17, 1, 6, font=body_font, align=left)
set_widths(ws, [12, 18, 18, 18, 18, 22, 20, 12, 10, 18])

# Sheet3
ws = wb.create_sheet('3-产品结构研发')
merge_title(ws, '婴儿袜子 · 产品结构与工艺研发 【赛道→材料/工艺/结构/尺码/SKU定义】', 10)
section(ws, 3, '一、各赛道产品结构定义', 10)
for i, h in enumerate(['赛道', '产品名称建议', '材质建议', '工艺结构', '袜口设计', '袜身设计', '脚底设计', '适配月龄', '主推SKU', '研发重点'], 1):
    ws.cell(4, i).value = h
style_range(ws, 4, 4, 1, 10, fill=fill_header, font=header_font, align=center)
rows = [
    ['透气网眼夏薄款', '夏季网眼透气婴儿袜', '精梳棉+少量弹力纱', '网眼编织/轻薄组织', '松口基础版', '大面积透气网眼', '普通底/可做轻薄底', '3-24月', '3双/5双装', '薄而不松垮、透气但不勾丝'],
    ['新生儿无骨安心款', '0-3月无骨安心袜', 'A类棉/有机棉/莫代尔混纺', '无骨缝/内里平整', '低压松口', '细腻针织/柔软触感', '柔软平底', '0-6月', '3双礼盒/5双礼盒', '线头控制、亲肤、安全感'],
    ['松口不勒防掉款', '松口不勒防掉跟婴儿袜', '精梳棉+莱卡弹力', '梯度压力+后跟包裹', '宽口渐变松紧', '包裹型袜身', '后跟加固', '3-24月', '3双/5双装', '不勒腿与不掉跟平衡'],
    ['防滑学步功能款', '学步防滑地板袜', '精梳棉+弹力纱', '防滑硅胶印点', '中压稳固口', '透气袜身', '3D硅胶防滑底', '6月-3岁', '3双装', '抓地力、耐洗、防滑点布局'],
    ['长筒防蚊场景款', '夏季长筒防蚊袜', '精梳棉+薄款网眼纱', '长筒编织/轻薄覆盖', '大腿根低压松口', '长筒网眼', '普通底/薄底', '3月-3岁', '2双/3双装', '袜筒高度、下滑控制、场景感'],
]
for r, row in enumerate(rows, 5):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 5, 9, 1, 10, font=body_font, align=left)
section(ws, 11, '二、核心工艺优先级', 10)
for i, h in enumerate(['工艺/结构', '解决痛点', '适配赛道', '必要性', '研发难度', '优先级', '说明'], 1):
    ws.cell(12, i).value = h
style_range(ws, 12, 12, 1, 7, fill=fill_header, font=header_font, align=center)
rows2 = [
    ['无骨缝', '线头/摩擦/不适', '新生儿安心款', '高', '中', 'P0', '适合做高信任与高溢价'],
    ['梯度松紧口', '勒痕/掉袜', '松口不勒防掉款/长筒款', '高', '中', 'P0', '最关键结构壁垒'],
    ['莱卡弹力后跟', '掉跟/松垮', '松口不勒防掉款', '高', '中', 'P0', '适合做实测表达'],
    ['高密度网眼', '闷脚/出汗', '透气网眼款/长筒款', '高', '低', 'P0', '夏季必须项'],
    ['3D硅胶防滑底', '学步打滑', '防滑学步款', '中', '低', 'P1', '功能感强，容易做利润款'],
    ['A类/有机棉认证', '安全焦虑', '新生儿安心款', '中', '中', 'P1', '增强高端线信任'],
]
for r, row in enumerate(rows2, 13):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 13, 18, 1, 7, font=body_font, align=left)
set_widths(ws, [16, 20, 18, 20, 14, 10, 22, 14, 14, 20])

# Sheet4
ws = wb.create_sheet('4-SKU与价格策略')
merge_title(ws, '婴儿袜子 · SKU与价格策略 【赛道×月龄×套装数×价格带】', 10)
section(ws, 3, '一、SKU分层规划', 10)
for i, h in enumerate(['赛道', '核心月龄', '建议SKU名', '套装数', '核心卖点', '建议定价', '角色定位', '是否首发'], 1):
    ws.cell(4, i).value = h
style_range(ws, 4, 4, 1, 8, fill=fill_header, font=header_font, align=center)
rows = [
    ['透气网眼夏薄款', '3-6月', '夏薄网眼透气3双装', '3双', '透气/薄款/夏季专穿', '¥12.9-16.9', '引流款', '是'],
    ['透气网眼夏薄款', '6-12月', '夏薄网眼透气5双装', '5双', '高性价比/多双换洗', '¥16.9-21.9', '走量款', '是'],
    ['新生儿无骨安心款', '0-3月', '新生儿无骨安心3双礼盒', '3双', '无骨缝/A类/亲肤', '¥19.9-25.9', '形象款', '是'],
    ['新生儿无骨安心款', '3-6月', '新生儿安心5双装', '5双', '月龄精准/柔软舒适', '¥22.9-29.9', '爆款候选', '是'],
    ['松口不勒防掉款', '6-12月', '松口不勒防掉3双装', '3双', '不勒/不掉/弹力跟', '¥18.9-24.9', '核心爆款', '是'],
    ['松口不勒防掉款', '1-3岁', '松口防掉5双装', '5双', '好动宝宝稳穿', '¥22.9-28.9', '利润爆款', '是'],
    ['防滑学步功能款', '6-12月', '学步防滑3双装', '3双', '硅胶底/抓地稳', '¥19.9-26.9', '利润款', '否'],
    ['长筒防蚊场景款', '3-12月', '长筒防蚊2双装', '2双', '长筒覆盖/透气', '¥18.9-24.9', '专项测试款', '否'],
]
for r, row in enumerate(rows, 5):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 5, 12, 1, 8, font=body_font, align=left)
section(ws, 14, '二、价格带角色规划', 10)
for i, h in enumerate(['价格带', '适合赛道', '用户认知', '建议承担角色', '注意点'], 1):
    ws.cell(15, i).value = h
style_range(ws, 15, 15, 1, 5, fill=fill_header, font=header_font, align=center)
rows2 = [
    ['¥12-16', '透气网眼基础款', '高性价比', '引流/拉新', '不要为了低价牺牲透气与版型'],
    ['¥17-22', '透气/长筒/防滑入门', '可接受主流价格', '走量/测试', '适合多双装或轻功能款'],
    ['¥23-29', '无骨安心/松口防掉', '中高客单可接受', '核心爆款/利润款', '要有明显结构或安全卖点'],
    ['¥30+', '有机棉/A类礼盒/高端专项', '高信任小众人群', '形象款', '需认证和细节支撑'],
]
for r, row in enumerate(rows2, 16):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 16, 19, 1, 5, font=body_font, align=left)
set_widths(ws, [18, 14, 24, 10, 24, 12, 14, 10, 14, 14])

# Sheet5
ws = wb.create_sheet('5-打样优先级与测试')
merge_title(ws, '婴儿袜子 · 打样优先级与测试路径 【先做什么→怎么测→如何放大】', 10)
section(ws, 3, '一、首批打样优先级', 10)
for i, h in enumerate(['优先级', '赛道', '首批样品', '打样目标', '验证指标', '淘汰条件', '建议'], 1):
    ws.cell(4, i).value = h
style_range(ws, 4, 4, 1, 7, fill=fill_header, font=header_font, align=center)
rows = [
    ['P0', '松口不勒防掉款', '2版口径+2版后跟结构', '解决不勒与不掉矛盾', '勒痕反馈/掉跟反馈/试穿稳定', '勒痕明显或走动滑落', '最优先'],
    ['P0', '新生儿无骨安心款', '2版无骨工艺+2版材质手感', '建立安心感与专业度', '线头控制/亲肤感/尺码适配', '有明显线头或偏硬', '最优先'],
    ['P0', '透气网眼夏薄款', '2版网眼密度+2版薄厚', '确认透气与耐穿平衡', '透气反馈/勾丝率/起球反馈', '薄但易勾丝', '最优先'],
    ['P1', '长筒防蚊场景款', '2版袜筒高度+1版长筒口径', '验证场景感与下滑问题', '到腿高度/闷热反馈/下滑反馈', '高度不足或明显闷热', '第二批'],
    ['P1', '防滑学步功能款', '2版硅胶点阵方案', '验证抓地力和耐洗性', '防滑反馈/洗后脱胶率', '脱胶严重', '第二批'],
]
for r, row in enumerate(rows, 5):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 5, 9, 1, 7, font=body_font, align=left)
section(ws, 11, '二、测试路径设计', 10)
for i, h in enumerate(['阶段', '目标', '动作', '观察指标', '通过后承接'], 1):
    ws.cell(12, i).value = h
style_range(ws, 12, 12, 1, 5, fill=fill_header, font=header_font, align=center)
rows2 = [
    ['阶段1-样品试穿', '先看结构体验', '内部试穿+妈妈小样反馈', '勒痕/掉袜/透气/线头/高度', '进入小批量'],
    ['阶段2-小批量测试', '看真实转化反馈', '做3-5个测试链接或小流量测图', '点击率/问大家问题/差评风险', '进入主图详情优化'],
    ['阶段3-放量验证', '筛核心爆款', '集中投放核心2-3个SKU', '转化率/复购/客诉率', '进入大货放量'],
]
for r, row in enumerate(rows2, 13):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 13, 15, 1, 5, font=body_font, align=left)
set_widths(ws, [10, 18, 24, 20, 20, 18, 12, 14, 14, 14])

# Sheet6
ws = wb.create_sheet('6-营销承接路线')
merge_title(ws, '婴儿袜子 · 研发到营销承接路线 【产品定义→主图→详情→视频执行】', 10)
section(ws, 3, '一、研发成果如何承接后续3类营销表', 10)
for i, h in enumerate(['研发赛道', '主图营销承接', '详情页承接', '视频承接', '核心表达句', '执行重点'], 1):
    ws.cell(4, i).value = h
style_range(ws, 4, 4, 1, 6, fill=fill_header, font=header_font, align=center)
rows = [
    ['透气网眼夏薄款', '主图打“透气网眼/薄款不闷”', '详情页做透气实测/网眼面积展示', '视频做吹气透气/夏季场景', '网眼更大，夏天不闷脚', '用实测图证据化'],
    ['新生儿无骨安心款', '主图打“无骨缝/A类/0勒痕”', '详情页做材质安全/线头对比', '视频做柔软亲肤/新生儿安心', '新生儿也能放心穿', '用安心与信任打动'],
    ['松口不勒防掉款', '主图打“松口不勒/走路不掉”', '详情页做勒痕对比/走动实测', '视频做走动测试/拉伸回弹', '不勒腿，也不掉袜', '用对比和实测建立转化'],
    ['防滑学步功能款', '主图打“学步防滑/抓地稳”', '详情页做地板/瓷砖防滑场景', '视频做学步走路实拍', '迈步更稳，妈妈更放心', '场景化展示是重点'],
    ['长筒防蚊场景款', '主图打“长筒防蚊/空调房可穿”', '详情页做袜筒高度/腿部防护图', '视频做户外/空调房场景', '长筒防护，夏天也透气', '要把使用场景说透'],
]
for r, row in enumerate(rows, 5):
    for c, v in enumerate(row, 1):
        ws.cell(r, c).value = v
style_range(ws, 5, 9, 1, 6, font=body_font, align=left)
section(ws, 11, '二、整套经营链路一句话', 10)
ws.merge_cells('A12:F12')
ws['A12'] = '市场需求分析 → 垂直需求产品研发 → 主图营销定位 → 详情页深度优化 → 营销视频深度策划。先定义“做什么产品”，再决定“怎么卖出去”。'
style_range(ws, 12, 12, 1, 6, fill=fill_sub, font=header_font, align=left)
set_widths(ws, [18, 24, 24, 24, 24, 18, 14, 14, 14, 14])

for ws in wb.worksheets:
    ws.freeze_panes = 'A4'

wb.save(outfile)
print(str(outfile))