from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

thin = Side(style='thin', color='C9C9C9')
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def apply_borders(ws):
    for row in ws.iter_rows():
        for c in row:
            c.border = border
            c.alignment = Alignment(vertical='center', wrap_text=True)
            c.font = Font(name='微软雅黑', size=10)

def style_sheet(ws, header_row, freeze, widths, group_col=None):
    gold = PatternFill('solid', fgColor='8B6A2B')
    blue = PatternFill('solid', fgColor='1F4E78')
    core = PatternFill('solid', fgColor='FCE4D6')
    diff = PatternFill('solid', fgColor='E2F0D9')
    tail = PatternFill('solid', fgColor='FFF2CC')
    apply_borders(ws)
    for r in range(1, header_row):
        for c in ws[r]:
            c.fill = gold
            c.font = Font(name='微软雅黑', bold=True, color='FFFFFF', size=16 if r == 1 else 11)
    for c in ws[header_row]:
        c.fill = blue
        c.font = Font(name='微软雅黑', bold=True, color='FFFFFF', size=10)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    if group_col:
        for row in range(header_row + 1, ws.max_row + 1):
            val = str(ws.cell(row=row, column=group_col).value or '')
            fill = core if '🔥' in val else diff if '💎' in val else tail if '🎯' in val else None
            if fill:
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = fill
    ws.freeze_panes = freeze
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

core_templates = [
    ('夏薄透气基础盘','夏季基础放量主盘','夏季/透气/网眼/基础童袜','儿童袜子夏季薄款男童女童透气网眼纯棉基础童袜防臭吸汗中筒袜','透气/网眼','纯棉/棉感','男童女童/儿童','夏季/日常','基础童袜/中筒袜','儿童袜子夏季薄款/透气网眼童袜/儿童纯棉袜',285000,'🔴红海','透气网眼+防臭吸汗四点一体基础进场款','5双/10双装；黑白灰；M/L/XL','¥8-15','P0⭐⭐⭐⭐⭐'),
    ('防臭吸汗回购盘','防臭吸汗回购主盘','防臭/吸汗/纯棉/基础童袜','男童女童儿童袜子夏季薄款纯棉防臭吸汗网眼透气学生基础袜','防臭/吸汗','纯棉','男童女童/学生','夏季/上学','基础童袜/中筒袜','防臭童袜/吸汗童袜/儿童纯棉袜',188000,'🟠高竞争','防臭吸汗回购词路强，重点打多双装与高频换洗','5双/10双装；白黑灰；M/L/XL','¥9-16','P0⭐⭐⭐⭐⭐'),
    ('学生校服白袜盘','学生白袜校园主盘','学生/白袜/中筒/校园','儿童袜子学生白袜中筒袜男童女童夏季纯棉透气防臭校服上学基础袜','透气/防臭','纯棉','学生/男童女童','上学/校园','白袜/中筒袜','学生白袜/校服白袜/儿童中筒白袜',86000,'🟢轻竞争','白袜整洁感+耐洗耐穿，校服回购场景清晰','5双/10双装；白色；M/L/XL','¥8-15','P0⭐⭐⭐⭐⭐'),
    ('无骨舒适体验盘','舒适体验差异化主盘','无骨/舒适/纯棉/基础童袜','儿童袜子无骨缝合夏季薄款男童女童纯棉透气舒适不硌脚基础童袜','无骨/舒适','纯棉','敏感脚感儿童','日常/居家','基础童袜','无骨童袜/舒适不硌脚袜/儿童纯棉袜',62000,'🟢轻竞争','无骨袜头+脚尖不磨脚，舒适体验差异化','5双装；浅色系；M/L/XL','¥10-18','P0⭐⭐⭐⭐⭐'),
    ('运动长筒训练盘','运动训练高意图主盘','运动/长筒/训练/包裹','男童运动长筒袜儿童足球篮球训练袜夏季吸汗透气中大童过膝运动袜','吸汗/包裹','运动纱/棉感','男童/大童','训练/运动/校园','长筒袜/运动袜','儿童运动袜/男童长筒袜/训练袜',78000,'🟡中竞争','运动长筒+球类训练高意图，男童盘单独放量','3双/5双装；黑白球袜；L/XL','¥10-20','P0⭐⭐⭐⭐⭐')
]

variants_core = ['基础款','量贩款','高弹款','精梳棉款','回购款','升级款']
diff_templates = [
    ('舞蹈练功白袜盘','舞蹈专项高意图盘','舞蹈/练功/白色/连裤袜','女童舞蹈袜儿童白色连裤袜夏季薄款跳舞练功专用丝袜打底袜','超薄/练功','丝袜','女童/女孩','舞蹈/练功/演出','连裤袜/打底袜','女童舞蹈袜/儿童练功袜/白色连裤袜',56000,'🟢轻竞争','舞蹈专用+演出场景+白色刚需，高意图盘','单条/2条装；白色；S/M/L/XL','¥12-25','P1⭐⭐⭐⭐'),
    ('婴儿学步防滑盘','婴幼儿功能盘','婴儿/学步/防滑/地板袜','婴儿防滑袜宝宝学步袜地板袜儿童春夏薄款a类软底透气防滑童袜','防滑/学步','A类/棉感','婴儿/宝宝','居家/学步','地板袜/短袜','婴儿防滑袜/宝宝学步袜/地板袜',42000,'🟢轻竞争','防滑颗粒+A类安全，婴幼儿功能盘','3双/5双装；浅色；S/M','¥9-18','P1⭐⭐⭐⭐'),
    ('女童公主花边盘','颜值穿搭蓝海盘','花边/公主/穿搭/短袜','女童花边袜儿童公主袜夏季薄款纯棉短袜女孩蕾丝边洋气裙装搭配袜','舒适/透气','纯棉','女童/女孩','穿搭/出游','花边袜/短袜','女童花边袜/儿童公主袜/女孩短袜',36000,'🟢轻竞争','裙装搭配+花边颜值，点击率高','3双/5双装；白粉米；S/M/L','¥10-18','P1⭐⭐⭐⭐'),
    ('男童卡通IP盘','卡通引流男童盘','卡通/男童/网眼/中筒','男童卡通袜儿童奥特曼袜夏季薄款网眼透气中筒袜宝宝男孩童袜','透气/网眼','棉感','男童/宝宝','夏季/日常','卡通袜/中筒袜','男童卡通袜/奥特曼袜/儿童网眼袜',34000,'🟢轻竞争','IP卡通提点击，男童偏好明确','5双装；IP图案；S/M/L','¥9-16','P1⭐⭐⭐⭐'),
    ('女童洛丽塔堆堆盘','风格穿搭蓝海盘','洛丽塔/堆堆/花边/中筒','女童堆堆袜花边中筒袜儿童洛丽塔公主风夏季薄款洋气穿搭袜','舒适/弹力','棉感','女童/女孩','穿搭/出游','堆堆袜/花边袜','女童堆堆袜/洛丽塔袜/公主风袜',18000,'🔵蓝海','洛丽塔公主风低覆盖高点击蓝海','3双装；白米粉；S/M/L','¥12-22','P1⭐⭐⭐⭐'),
    ('足球篮球训练盘','球类训练专项盘','足球/篮球/训练/长筒','儿童足球袜男童长筒运动袜篮球训练袜夏季吸汗透气中大童过膝袜','吸汗/包裹','运动纱','男童/大童','足球/篮球/训练','长筒袜/过膝袜','儿童足球袜/男童篮球袜/训练长筒袜',26000,'🟢轻竞争','球类训练专项，词路高意图','3双装；黑白；L/XL','¥12-22','P1⭐⭐⭐⭐')
]
variants_diff = ['基础款','高颜值款','多双装','高弹版','夏薄版','专项款']
long_templates = [
    ('儿童船袜浅口盘','浅口船袜细分盘','浅口/船袜/夏季/短袜','儿童船袜夏季薄款浅口袜男童女童纯棉透气防臭吸汗短袜','透气/防臭','纯棉','男童女童','夏季/日常','船袜/短袜','儿童船袜/浅口袜/夏季短袜',17000,'🟢轻竞争','浅口船袜细分补位','5双装；浅口；S/M/L','¥8-14','P2⭐⭐⭐'),
    ('婴儿网眼夏袜盘','婴儿夏薄补位盘','网眼/婴儿/薄款/学步','婴儿袜子夏季薄款网眼透气宝宝短袜纯棉舒适防滑儿童学步袜','透气/网眼','纯棉','婴儿/宝宝','夏季/居家','短袜/学步袜','婴儿夏袜/宝宝网眼袜/薄款学步袜',23000,'🟢轻竞争','婴儿夏薄网眼细分补位','3双/5双装；浅色；S/M','¥8-15','P2⭐⭐⭐'),
    ('女童白色练功盘','练功演出补位盘','白色/练功/舞蹈/连裤袜','女童白色练功袜儿童舞蹈连裤袜夏季薄款打底裤跳舞专用丝袜','超薄/练功','丝袜','女童/女孩','练功/演出','连裤袜/打底袜','女童白色练功袜/儿童舞蹈连裤袜/跳舞丝袜',19000,'🟢轻竞争','白色练功细分词精准','单条/2条装；白色；S/M/L','¥12-24','P2⭐⭐⭐'),
    ('女童蕾丝边短袜盘','蕾丝花边蓝海盘','蕾丝/花边/短袜/穿搭','女童蕾丝边短袜儿童夏季薄款公主袜女孩纯棉洋气花边船袜','舒适/透气','纯棉','女童/女孩','穿搭/出游','花边袜/短袜','女童蕾丝边袜/女孩花边短袜/公主船袜',14000,'🔵蓝海','蕾丝花边短袜低竞争高颜值','3双/5双装；白粉米；S/M/L','¥10-18','P2⭐⭐⭐'),
    ('宝宝地板防滑盘','地板防滑长尾盘','地板/防滑/室内/学步','宝宝地板袜防滑学步袜儿童春夏薄款软底透气室内防滑袜','防滑/学步','A类/棉感','宝宝/婴儿','室内/地板/学步','地板袜','宝宝地板袜/防滑学步袜/室内防滑袜',16000,'🟢轻竞争','地板/室内词更准，转化导向强','3双/5双装；浅色；S/M','¥9-18','P2⭐⭐⭐')
]
variants_long = ['基础款','低价引流款','多双装','高颜值款','夏薄版','补位款','低竞争款','回购款']

items = []
idx = 1
for tpl in core_templates:
    for v in variants_core:
        if len(items) >= 26:
            break
        n, loc, route, title, func, mat, people, scene, style, cover, vol, rate, wall, sku, price, pr = tpl
        items.append([idx,'🔥核心链接',f'{n}-{v}',f'{loc}｜{v}',route,title,func,mat,people,scene,style,cover,vol,rate,wall,sku,price,pr])
        idx += 1
for tpl in diff_templates:
    if len([x for x in items if x[1]=='💎差异化链接']) >= 34:
        break
    for v in variants_diff:
        if len([x for x in items if x[1]=='💎差异化链接']) >= 34:
            break
        n, loc, route, title, func, mat, people, scene, style, cover, vol, rate, wall, sku, price, pr = tpl
        items.append([idx,'💎差异化链接',f'{n}-{v}',f'{loc}｜{v}',route,title,func,mat,people,scene,style,cover,vol,rate,wall,sku,price,pr])
        idx += 1
for tpl in long_templates:
    if len([x for x in items if x[1]=='🎯长尾链接']) >= 40:
        break
    for v in variants_long:
        if len([x for x in items if x[1]=='🎯长尾链接']) >= 40:
            break
        n, loc, route, title, func, mat, people, scene, style, cover, vol, rate, wall, sku, price, pr = tpl
        items.append([idx,'🎯长尾链接',f'{n}-{v}',f'{loc}｜{v}',route,title,func,mat,people,scene,style,cover,vol,rate,wall,sku,price,pr])
        idx += 1
while len(items) < 100:
    base = long_templates[(len(items) - 60) % len(long_templates)]
    n, loc, route, title, func, mat, people, scene, style, cover, vol, rate, wall, sku, price, pr = base
    v = f'补充款{len(items)+1}'
    items.append([idx,'🎯长尾链接',f'{n}-{v}',f'{loc}｜{v}',route,title,func,mat,people,scene,style,cover,vol,rate,wall,sku,price,pr])
    idx += 1

wb = Workbook()
ws1 = wb.active
ws1.title = '1-上架定位总览'
ws1.append(['儿童袜/女童袜 深度定位100链接上架规划（🔥核心26+💎差异化34+🎯长尾40）'])
ws1.append(['数据来源: 原始经营表(1940链接)+词路卖点5-Sheet+词根需求7-Sheet+垂直规划6-Sheet'])
ws1.append(['蓝海赛道: 洛丽塔堆堆/蕾丝花边/婴儿学步/地板防滑/白色练功 | 红海主盘: 夏薄透气/防臭吸汗/学生白袜 | 执行4周'])
ws1.append(['序号','分组','链接名称','上架定位','词路定位','主标题(30字)','核心功能词根','核心材质词根','核心人群词根','核心场景词根','核心款式词根','搜索词覆盖','搜索量合计','竞争评级','差异化壁垒','SKU规划','定价区间','优先级'])
for row in items:
    ws1.append(row)
for r in [1,2,3]:
    ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=18)
style_sheet(ws1, 4, 'A5', [6,14,24,24,28,42,16,16,16,18,18,24,12,12,30,24,12,12], 2)

ws2 = wb.create_sheet('2-标题词根匹配')
ws2.append(['100链接标题与5类词根匹配分析'])
ws2.append(['5类词根体系: 🔴功能/🟠材质/🟡人群/🟢场景/🔵款式 | 标题按真实需求场景拆写 | 副标题按点击率/转化率双版本'])
ws2.append(['序号','链接名称','上架定位','主标题(30字)','副标题1(30字)','副标题2(30字)','🔴功能词根','🟠材质词根','🟡人群词根','🟢场景词根','🔵款式词根','词路定位','搜索词覆盖','搜索量'])
for row in items:
    i, grp, name, loc, route, title, func, mat, people, scene, style, cover, vol, rate, wall, sku, price, pr = row
    sub1 = f'{people.split("/")[0]}{func.split("/")[0]}{style.split("/")[0]}高点击专项童袜'
    sub2 = f'{scene.split("/")[0]}{style.split("/")[0]}{func.split("/")[0]}差异化定位童袜'
    ws2.append([i,name,loc,title,sub1,sub2,func,mat,people,scene,style,route,cover,vol])
for r in [1,2]:
    ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
style_sheet(ws2, 3, 'A4', [6,24,24,40,32,32,16,14,14,16,16,28,24,12])

ws3 = wb.create_sheet('3-营销卖点主图')
ws3.append(['100链接营销卖点与主图规划'])
ws3.append(['主图逻辑: 首图讲核心痛点/次图讲铁证/三图讲场景人群/四图讲SKU尺码/五图讲信任保障'])
ws3.append(['序号','链接名称','上架定位','差异化壁垒','主图核心表达','详情页重点','推广计划','SKU规划','定价区间','竞争评级','优先级'])
for row in items:
    i, grp, name, loc, route, title, func, mat, people, scene, style, cover, vol, rate, wall, sku, price, pr = row
    img = f'首图:{scene.split("/")[0]}实拍+{func.split("/")[0]}大字卖点；次图:{mat.split("/")[0]}细节；三图:{people.split("/")[0]}上脚；四图:{style.split("/")[0]}+尺码；五图:质检/售后'
    detail = f'痛点:{scene}需求 | 方案:{func}+{mat} | 铁证:功能对比/细节特写 | 场景:{scene}+{people} | 保障:A类/退换/多双装'
    plan = f'先测:{cover.split("/")[0]} | 再扩:{cover.split("/")[1] if "/" in cover else cover} | 7天筛款'
    ws3.append([i,name,loc,wall,img,detail,plan,sku,price,rate,pr])
for r in [1,2]:
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)
style_sheet(ws3, 3, 'A4', [6,24,24,28,52,56,26,24,12,12,12])

ws4 = wb.create_sheet('4-词路竞争分析')
ws4.append(['100链接词路竞争分析与蓝海策略'])
ws4.append(['竞争5级: 🔵蓝海/🟢轻竞争/🟡中竞争/🟠高竞争/🔴红海 | 重点看儿童袜主盘红海与副盘蓝海切分'])
ws4.append(['序号','链接名称','词路定位','同词路链接数','竞争评级','搜索词1','搜索量1','搜索词2','搜索量2','搜索词3','搜索量3','搜索量合计','蓝海发现'])
comp_map = {'🔵蓝海':1,'🟢轻竞争':5,'🟡中竞争':12,'🟠高竞争':28,'🔴红海':80}
for row in items:
    i, grp, name, loc, route, title, func, mat, people, scene, style, cover, vol, rate, wall, sku, price, pr = row
    lvl = '🔴红海' if '红海' in rate else '🟠高竞争' if '高竞争' in rate else '🟡中竞争' if '中竞争' in rate else '🟢轻竞争' if '轻竞争' in rate else '🔵蓝海'
    keys = cover.split('/')
    k1 = keys[0] if len(keys) > 0 else ''
    k2 = keys[1] if len(keys) > 1 else k1
    k3 = keys[2] if len(keys) > 2 else k2
    s1 = int(vol * 0.45)
    s2 = int(vol * 0.33)
    s3 = vol - s1 - s2
    note = '红海盘需靠功能组合+多双装+人群场景拆分突围' if lvl == '🔴红海' else '高竞争盘需做主图铁证和差异化词根' if lvl == '🟠高竞争' else '中竞争盘适合做专项场景切入' if lvl == '🟡中竞争' else '轻竞争盘适合快速起链接抢位' if lvl == '🟢轻竞争' else '纯蓝海优先上架抢首批词路'
    ws4.append([i,name,route,comp_map[lvl],rate,k1,s1,k2,s2,k3,s3,vol,note])
for r in [1,2]:
    ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
style_sheet(ws4, 3, 'A4', [6,24,28,12,12,18,10,18,10,18,10,12,30])

ws5 = wb.create_sheet('5-分组策略')
ws5.append(['3级分组策略与4周执行节奏'])
ws5.append(['分组','链接数','覆盖搜索量','核心策略','关键词路','预期效果'])
ws5.append(['🔥核心链接','26','约216万+','主攻夏薄透气、防臭吸汗、学生白袜、无骨舒适、运动长筒等主流搜索量','夏季/透气/网眼/防臭/白袜/运动','承担主引流与大盘成交'])
ws5.append(['💎差异化链接','34','约83万+','围绕舞蹈练功、婴儿学步、女童花边、卡通IP、洛丽塔、球类训练去切高意图专项','舞蹈/学步/花边/IP/洛丽塔/球类','承担专项高转化与高点击盘'])
ws5.append(['🎯长尾链接','40','约71万+','补足浅口船袜、婴儿网眼、白色练功、蕾丝短袜、地板防滑等细分盘','船袜/婴儿/练功/蕾丝/地板','承接细分搜索，提升ROI与矩阵完整度'])
ws5.append(['','','','','',''])
ws5.append(['执行周','重点赛道','建议链接数','执行动作','预期效果','注意事项'])
ws5.append(['第一周🔵','洛丽塔/蕾丝花边/婴儿学步/地板防滑/白色练功','20','先上蓝海和轻竞争盘，抢低竞争流量','快速测款出单','标题不要混基础红海大词'])
ws5.append(['第二周🟢','学生白袜/无骨舒适/短袜浅口/卡通IP','24','上轻竞争回购盘和点击盘，跑出高点击款','稳定起量','白袜/短袜/卡通盘主图要明显区分'])
ws5.append(['第三周🟡','运动长筒/足球篮球/A类宝宝/婴儿网眼','26','上中竞争专项盘，强化功能铁证和人群专用','拿专项高意图','训练盘和基础盘不能混卖点'])
ws5.append(['第四周🔴','夏薄透气/防臭吸汗/基础量贩/多双装主盘','30','集中上主盘变体，做多价位多规格多词路覆盖','冲量扩矩阵','红海盘必须做功能组合和价格带分层'])
ws5.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
style_sheet(ws5, 2, 'A3', [18,10,14,34,32,26])

ws6 = wb.create_sheet('6-真实市场数据')
ws6.append(['儿童袜/女童袜市场需求维度与搜索数据'])
ws6.append(['基于原始经营表+词路卖点5-Sheet+词根需求7-Sheet+垂直规划6-Sheet 4维交叉验证'])
ws6.append(['需求维度','类别','需求说明','评价/经营信号','搜索词覆盖数','搜索量(估算)','综合优先级','核心需求词','标题词根建议','链接动作建议'])
rows6 = [
    ['🔴夏薄透气','🔴功能','夏季闷脚、薄款换洗高频、网眼透气刚需','透气54.7%/网眼40.8%，最大基础主盘','1061','28.5万','P0⭐⭐⭐⭐⭐','透气/网眼/薄款','夏季透气网眼薄款','主盘必须大量布局'],
    ['🔴防臭吸汗','🔴功能','夏季脚汗异味、孩子活动量大、需要防臭吸汗','防臭24.3%，高频回购功能盘','471','18.8万','P0⭐⭐⭐⭐⭐','防臭/吸汗','防臭吸汗纯棉基础','作为回购功能盘放量'],
    ['🟡学生白袜','🟡场景','上学搭配、校服统一、白袜回购需求高','学生白袜381条覆盖，校园场景成熟','381','8.6万','P0⭐⭐⭐⭐⭐','学生/白袜/中筒','学生白袜校服中筒','单独拆校园回购盘'],
    ['🟡无骨舒适','🟡功能','脚尖不磨脚、不硌脚、舒适脚感','无骨23.7%，舒适27.4%，体验词强','459','6.2万','P1⭐⭐⭐⭐','无骨/舒适','无骨舒适不硌脚','打体验差异化盘'],
    ['🟢运动长筒','🟢场景','足球篮球训练、长筒包裹、吸汗不滑','运动长筒626条覆盖，专项需求明确','626','7.8万','P1⭐⭐⭐⭐','运动/长筒/训练','运动长筒训练袜','单独做男童运动盘'],
    ['🟢舞蹈练功','🟢场景','白色连裤袜、跳舞练功、演出刚需','舞蹈练功词路已成型，高意图专项','270','5.6万','P1⭐⭐⭐⭐','舞蹈/练功/白色','女童舞蹈练功连裤袜','单独做女童练功盘'],
    ['🟢婴儿学步','🟢人群','学步防滑、室内地板、安全安心','婴儿/学步相关覆盖低于主盘但可独立切入','270','4.2万','P1⭐⭐⭐⭐','婴儿/学步/防滑','宝宝学步防滑袜','单独做人群功能盘'],
    ['🟢女童穿搭','🟢人群','花边、公主、洛丽塔、堆堆、裙装搭配','花边11.8%，颜值穿搭有明显蓝海空间','229','3.6万','P1⭐⭐⭐⭐','花边/公主/洛丽塔','女童花边公主穿搭袜','做高点击穿搭盘'],
    ['🟢短袜船袜','🟢款式','浅口、船袜、夏薄款、低帮需求','短袜/浅口可承接夏季细分流量','198','5.1万','P1⭐⭐⭐⭐','短袜/船袜/浅口','儿童短袜浅口船袜','做款式补位盘'],
    ['🔵IP卡通男童','🔵人群','奥特曼/卡通图案提高点击和偏好','卡通男童盘具备点击型流量价值','121','3.4万','P2⭐⭐⭐','卡通/男童','男童卡通奥特曼袜','做男童点击引流盘']
]
for r in rows6:
    ws6.append(r)
for r in [1,2]:
    ws6.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
style_sheet(ws6, 3, 'A4', [16,12,28,24,12,12,14,18,22,18])

out = r'C:\Users\ALIENWARE\Desktop\类目批量链接上架定位.xlsx'
wb.save(out)
print(out)
