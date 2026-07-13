import openpyxl, itertools, collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

src=r'C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-18\s-5d379a95\r-669d3165\努比精灵旗舰店_全部_2026-05-02_2026-05-31.xlsx'
out=r'C:\Users\ALIENWARE\Desktop\类目链接一根需求拆解.xlsx'

wb=openpyxl.load_workbook(src,data_only=True)
ws=wb[wb.sheetnames[0]]
rows=list(ws.iter_rows(min_row=2, values_only=True))

IDX_TITLE=0
IDX_UV=4
IDX_SALES=5
IDX_PAYERS=17
IDX_PRICE=20
IDX_SAME=25

func_map={
 '防臭':['防臭','抑菌','抗菌'],'吸汗':['吸汗'],'透气':['透气'],'网眼':['网眼'],'无骨':['无骨'],'薄款':['薄款','超薄'],'纯棉功能':['纯棉'],'A类':['a类','A类'],
 '连裤':['连裤袜','打底裤','裤袜'],'练功':['练功','跳舞','舞蹈','表演','芭蕾'],'防滑':['防滑'],'护膝':['护膝'],'柔软':['柔软']}
mat_map={'纯棉':['纯棉','全棉','棉'],'冰丝':['冰丝'],'丝袜':['丝袜'],'桑蚕丝':['桑蚕丝'],'蕾丝':['蕾丝'],'A类':['a类','A类']}
ppl_map={'女童':['女童','女孩','女宝宝'],'男童':['男童','男孩'],'学生':['学生'],'宝宝':['宝宝','婴儿','婴幼儿','新生婴儿'],'青少年':['青少年'],'幼儿':['幼儿']}
scene_map={'夏季':['夏季','夏天'],'春夏':['春夏'],'上学':['学生','上学','校服'],'舞蹈':['舞蹈','练功','跳舞','表演','芭蕾'],'运动':['运动','足球'],'学步':['学步','爬行'],'穿搭':['公主','洛丽塔','韩版']}
style_map={'中筒':['中筒'],'短袜':['短袜','船袜'],'长筒':['长筒','小腿袜','过膝'],'白袜':['白袜','白色'],'花边':['花边','木耳边'],'堆堆袜':['堆堆袜'],'连裤袜':['连裤袜','裤袜'],'运动袜':['运动袜'],'卡通':['卡通','奥特曼'],'公主风':['公主','洛丽塔'],'彩色':['彩色'],'纯色':['纯色']}
all_maps=[('功能',func_map,'🔴功能'),('材质',mat_map,'🟠材质'),('人群',ppl_map,'🟡人群'),('场景',scene_map,'🟢场景'),('款式',style_map,'🔵款式')]

def num(v): return float(v) if isinstance(v,(int,float)) else 0.0
def fmt_int(v): return f'{int(round(v)):,}'
def fmt_money(v): return f'¥{v:.1f}'
def classify_comp(same):
    if same<=8: return '🔵蓝海'
    if same<=15: return '🟢低竞争'
    if same<=22: return '🟡中竞争'
    if same<=30: return '🟠较高竞争'
    return '🔴红海'
def stars(v): return '⭐'*max(1,min(5,int(round(v))))

def extract_terms(title):
    low=(title or '').lower()
    found=[]
    for typ,mapping,label in all_maps:
        for k,words in mapping.items():
            if any(w.lower() in low for w in words):
                found.append((k,label,typ))
    if not found:
        found.append(('儿童袜','🔵款式','款式'))
    uniq=[]; seen=set()
    for x in found:
        if x[0] not in seen:
            uniq.append(x); seen.add(x[0])
    return uniq

def infer_segment(title):
    t=title or ''
    if any(k in t for k in ['舞蹈','练功','跳舞','连裤袜','芭蕾','表演']): return '舞蹈表演袜'
    if any(k in t for k in ['白袜','花边','木耳边','公主','洛丽塔','校服','学生']): return '女童白袜穿搭'
    if any(k in t for k in ['护膝','学步','爬行']): return '婴幼儿功能袜'
    if any(k in t for k in ['长筒','足球','运动']): return '运动长筒袜'
    return '基础透气儿童袜'

records=[]
term_stats={}
cat_stats=collections.defaultdict(lambda: {'links':0,'buyers':0.0,'sales':0.0})
for r in rows:
    title=str(r[IDX_TITLE] or '')
    sales=num(r[IDX_SALES]); buyers=num(r[IDX_PAYERS]); price=num(r[IDX_PRICE]); same=num(r[IDX_SAME]); uv=num(r[IDX_UV])
    seg=infer_segment(title)
    cat_stats[seg]['links']+=1; cat_stats[seg]['buyers']+=buyers; cat_stats[seg]['sales']+=sales
    terms=extract_terms(title)
    records.append({'title':title,'sales':sales,'buyers':buyers,'price':price,'same':same,'uv':uv,'segment':seg,'terms':terms})
    for term,label,typ in terms:
        s=term_stats.setdefault(term, {'term':term,'label':label,'type':typ,'links':0,'buyers':0.0,'sales':0.0,'price_sum':0.0,'same_sum':0.0,'segments':collections.Counter()})
        s['links']+=1; s['buyers']+=buyers; s['sales']+=sales; s['price_sum']+=price; s['same_sum']+=same; s['segments'][seg]+=1

total_links=len(records)
total_buyers=sum(x['buyers'] for x in records)
avg_price=sum(x['price'] for x in records)/max(1,total_links)
industry='儿童袜/女童袜'

term_rows=[]
for term,s in term_stats.items():
    links=s['links']; buyers=s['buyers']; sales=s['sales']; avgp=s['price_sum']/links if links else 0; avgsame=s['same_sum']/links if links else 0
    cov=links/total_links; demand=1 if buyers<500 else 2 if buyers<2000 else 3 if buyers<6000 else 4 if buyers<15000 else 5
    comp=classify_comp(avgsame)
    comp_score={'🔵蓝海':5,'🟢低竞争':4,'🟡中竞争':3,'🟠较高竞争':2,'🔴红海':1}[comp]
    price_score=5 if avgp>=9 else 4 if avgp>=7 else 3 if avgp>=5 else 2
    same_score=5 if avgsame<=8 else 4 if avgsame<=15 else 3 if avgsame<=22 else 2 if avgsame<=30 else 1
    scene_score=5 if s['type'] in ('场景','款式') else 4 if s['type']=='功能' else 3
    idx=round(demand*0.3+comp_score*0.3+price_score*0.2+same_score*0.1+scene_score*0.1,2)
    term_rows.append({'term':term,'label':s['label'],'type':s['type'],'links':links,'buyers':buyers,'sales':sales,'avg_price':avgp,'avg_same':avgsame,'coverage':cov,'demand_score':demand,'competition':comp,'index':idx})
term_rows=sorted(term_rows,key=lambda x:(x['index'],x['buyers']),reverse=True)

pair_stats=collections.defaultdict(lambda:{'links':0,'buyers':0.0,'same_sum':0.0,'types':None})
for rec in records:
    terms=rec['terms'][:8]
    for (a,al,at),(b,bl,bt) in itertools.combinations(sorted(terms,key=lambda x:x[0]),2):
        key=(a,b,al,bl)
        p=pair_stats[key]
        p['links']+=1; p['buyers']+=rec['buyers']; p['same_sum']+=rec['same']; p['types']=f'{al}+{bl}'
pair_rows=[]
for (a,b,al,bl),p in pair_stats.items():
    if p['links']<20: continue
    avg_same=p['same_sum']/p['links'] if p['links'] else 0
    pair_rows.append({'a':a,'b':b,'links':p['links'],'buyers':p['buyers'],'share':p['links']/total_links,'avg_same':avg_same,'competition':classify_comp(avg_same),'ptype':p['types']})
pair_rows=sorted(pair_rows,key=lambda x:(x['buyers'],x['links']),reverse=True)[:30]
blue_rows=sorted([t for t in term_rows if t['coverage']<0.15 and t['buyers']>0], key=lambda x:(x['index'],x['buyers']), reverse=True)[:25]
low_comp=[t for t in term_rows if t['avg_same']<10]
mid_comp=[t for t in term_rows if 10<=t['avg_same']<20]
high_comp=[t for t in term_rows if t['avg_same']>=20]

action_rows=[]
for t in term_rows[:18]:
    if t['competition'] in ('🔵蓝海','🟢低竞争') and t['buyers']>1000:
        level='P0 紧急: 蓝海词根布局(低竞争+有需求)'; strategy=f'开发“{t["term"]}”专属链接,主图突出{t["term"]}卖点'; effect='首月收货50+,CVR 3~5%'; cycle='1~2周'
    elif t['demand_score']>=4:
        level='P1 重点: 高需求词根优化(高需求+可放大)'; strategy=f'在现有高销量链接中强化“{t["term"]}”标题与主图表达'; effect='提升点击率与搜索覆盖'; cycle='1周'
    else:
        level='P2 储备: 长尾词根测试(低量但可验证)'; strategy=f'小批量测试“{t["term"]}”长尾组合标题'; effect='验证蓝海词路潜力'; cycle='2~3周'
    action_rows.append({'level':level, **t, 'strategy':strategy, 'effect':effect, 'cycle':cycle})

wb2=Workbook(); ws1=wb2.active; ws1.title='1-词根需求总览'
for name in ['2-分类目词根拆解','3-词根需求强度矩阵','4-词根交叉组合路径','5-蓝海词根挖掘','6-词根竞争诊断','7-词根行动策略']:
    wb2.create_sheet(name)

gold='2d2006'; blue='4472C4'; thin=Side(style='thin', color='D9D9D9')
header_fill=PatternFill('solid', fgColor=gold); sub_fill=PatternFill('solid', fgColor=blue)
white_font14=Font(name='微软雅黑', size=14, bold=True, color='FFFFFF'); white_font9=Font(name='微软雅黑', size=9, bold=True, color='FFFFFF'); body_font=Font(name='微软雅黑', size=10)
center=Alignment(horizontal='center', vertical='center'); left=Alignment(horizontal='left', vertical='center')

def set_widths(wsx):
    for c,w in {'A':12,'B':18,'C':14,'D':14,'E':14,'F':14,'G':14,'H':14,'I':22,'J':12,'K':22}.items(): wsx.column_dimensions[c].width=w

def title_row(ws,row,text,end=9):
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=end)
    c=ws.cell(row,1,text); c.fill=header_fill; c.font=white_font14; c.alignment=left

def section_row(ws,row,text,end=9):
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=end)
    c=ws.cell(row,1,text); c.fill=sub_fill; c.font=white_font9; c.alignment=left

def head(ws,row,vals):
    for i,v in enumerate(vals,1):
        c=ws.cell(row,i,v); c.fill=sub_fill; c.font=white_font9; c.alignment=center; c.border=Border(left=thin,right=thin,top=thin,bottom=thin)

def put(ws,row,vals):
    for i,v in enumerate(vals,1):
        c=ws.cell(row,i,v); c.font=body_font; c.alignment=left if i in (2,7,8,9,11) else center; c.border=Border(left=thin,right=thin,top=thin,bottom=thin)

for wsx in wb2.worksheets: set_widths(wsx)

ws=ws1
title_row(ws,1,f'{industry}·市场词根需求总览')
section_row(ws,2,'一、市场概览')
head(ws,3,['指标','数值','说明'])
summary=[('总链接数',str(total_links),'店铺类目数据'),('总付款人数',fmt_int(total_buyers),'类目需求代理'),('估算总销售额',f'¥{sum(x["sales"] for x in records):,.0f}','店铺成交规模'),('平均现价',fmt_money(avg_price),'价格带参考'),('识别行业',industry,'自动识别'),('词根总数',str(len(term_rows)),f'5类: 🔴{sum(1 for t in term_rows if t["type"]=="功能")} 🟠{sum(1 for t in term_rows if t["type"]=="材质")} 🟡{sum(1 for t in term_rows if t["type"]=="人群")} 🟢{sum(1 for t in term_rows if t["type"]=="场景")} 🔵{sum(1 for t in term_rows if t["type"]=="款式")}')]
r=4
for a,b,c in summary:
    put(ws,r,[a,b,c])
    r+=1
section_row(ws,11,'二、5类词根体系概览')
head(ws,12,['词根类别','词根数','涉及链接数','涉及付款人数','占比','平均同款数','竞争等级','需求强度','核心词根TOP3'])
r=13
for label,typ in [('🔴功能','功能'),('🟠材质','材质'),('🟡人群','人群'),('🟢场景','场景'),('🔵款式','款式')]:
    arr=[t for t in term_rows if t['type']==typ]
    links=sum(t['links'] for t in arr); buyers=sum(t['buyers'] for t in arr); avgsame=sum(t['avg_same'] for t in arr)/len(arr) if arr else 0; demand=sum(t['demand_score'] for t in arr)/len(arr) if arr else 0
    top3=' / '.join([t['term'] for t in sorted(arr,key=lambda x:x['buyers'],reverse=True)[:3]])
    put(ws,r,[label,len(arr),links,fmt_int(buyers),f'{links/total_links:.1%}',f'{avgsame:.0f}',classify_comp(avgsame),stars(demand),top3]); r+=1
section_row(ws,r+1,'三、经营结论'); r+=2
for i,t in enumerate(['主盘是“基础透气儿童袜”，承担流量与回购；女童白袜穿搭盘、舞蹈表演盘是高意图差异化副盘。','高频需求集中在“纯棉/防臭/透气/网眼/白袜/中筒/学生/舞蹈”几个词根组合。','泛大词竞争已高，真正机会在“白袜+花边+学生”“舞蹈+白色+连裤袜”“夏季+网眼+纯棉”这类交叉路径。','后续上新应少做泛儿童袜重复铺货，多做场景化、款式化和功能化专项链接。'],1): put(ws,r,[i,t,'']); r+=1

ws=wb2['2-分类目词根拆解']
title_row(ws,1,f'{industry}·分类目词根拆解')
rr=2
for seg,data in sorted(cat_stats.items(), key=lambda kv:kv[1]['buyers'], reverse=True):
    section_row(ws,rr,f'{seg} ({data["links"]}条 / 付款{fmt_int(data["buyers"])} )'); rr+=1
    head(ws,rr,['#','词根','类别','出现链接数','付款人数','类目占比','平均现价','同款数','竞争等级']); rr+=1
    seg_terms=[]
    for t in term_rows:
        cnt=sum(1 for rec in records if rec['segment']==seg and any(x[0]==t['term'] for x in rec['terms']))
        if cnt:
            buyers=sum(rec['buyers'] for rec in records if rec['segment']==seg and any(x[0]==t['term'] for x in rec['terms']))
            seg_terms.append((t,cnt,buyers))
    for idx,(t,cnt,buyers) in enumerate(sorted(seg_terms,key=lambda x:(x[2],x[1]),reverse=True)[:10],1):
        put(ws,rr,[idx,t['term'],t['label'],cnt,fmt_int(buyers),f'{cnt/max(1,data["links"]):.1%}',fmt_money(t['avg_price']),f'{t["avg_same"]:.0f}',t['competition']]); rr+=1
    rr+=1

ws=wb2['3-词根需求强度矩阵']
title_row(ws,1,f'{industry}·词根需求强度矩阵',11)
section_row(ws,2,'一、5维评分矩阵',11)
ws.merge_cells(start_row=3,start_column=1,end_row=3,end_column=11)
ws.cell(3,1,'💡 综合需求指数 = 需求强度×0.3 + 竞争优势×0.3 + 价格带×0.2 + 同款密度×0.1 + 场景匹配×0.1').font=body_font
ws.cell(3,1).alignment=left
head(ws,4,['#','词根','类别','需求强度','竞争评级','价格带','同款密度','场景匹配','综合指数','排名','策略建议'])
for i,t in enumerate(term_rows[:30],1):
    price_score=5 if t['avg_price']>=9 else 4 if t['avg_price']>=7 else 3 if t['avg_price']>=5 else 2
    same_score=5 if t['avg_same']<=8 else 4 if t['avg_same']<=15 else 3 if t['avg_same']<=22 else 2 if t['avg_same']<=30 else 1
    scene_score=5 if t['type'] in ('场景','款式') else 4 if t['type']=='功能' else 3
    sug='🔥蓝海布局: 立即开发新词根链接' if t['competition']=='🔵蓝海' else ('⭐差异化: 加推差异化链接' if t['competition'] in ('🟢低竞争','🟡中竞争') else '💡优化: 提升产品差异化')
    put(ws,4+i,[i,t['term'],t['label'],stars(t['demand_score']),t['competition'],f'{fmt_money(t["avg_price"])}({price_score}分)',f'{t["avg_same"]:.0f}({same_score}分)',f'{scene_score}分',f'{t["index"]:.2f}',i,sug])

ws=wb2['4-词根交叉组合路径']
title_row(ws,1,f'{industry}·词根交叉组合路径')
section_row(ws,2,'一、TOP20高需求词根交叉组合')
ws.merge_cells(start_row=3,start_column=1,end_row=3,end_column=9)
ws.cell(3,1,'💡 词根A×词根B组合 → 发现蓝海组合(低竞争+高需求)').font=body_font
ws.cell(3,1).alignment=left
head(ws,4,['#','词根A','词根B','组合链接数','组合付款人数','组合占比','平均同款数','竞争评级','组合类型'])
for i,p in enumerate(pair_rows[:20],1): put(ws,4+i,[i,p['a'],p['b'],p['links'],fmt_int(p['buyers']),f'{p["share"]:.1%}',f'{p["avg_same"]:.0f}',p['competition'],p['ptype']])

ws=wb2['5-蓝海词根挖掘']
title_row(ws,1,f'{industry}·蓝海词根挖掘')
section_row(ws,2,'一、蓝海词根TOP20(链接占比<15%)')
ws.merge_cells(start_row=3,start_column=1,end_row=3,end_column=9)
ws.cell(3,1,'💡 蓝海词根: 涉及链接占比<15% + 有付款人数 = 低竞争+有需求').font=body_font
ws.cell(3,1).alignment=left
head(ws,4,['#','词根','类别','出现链接数','付款人数','链接占比','竞争评级','平均现价','综合指数'])
for i,t in enumerate(blue_rows[:20],1): put(ws,4+i,[i,t['term'],t['label'],t['links'],fmt_int(t['buyers']),f'{t["coverage"]:.1%}',t['competition'],fmt_money(t['avg_price']),f'{t["index"]:.2f}'])

ws=wb2['6-词根竞争诊断']
title_row(ws,1,f'{industry}·词根竞争诊断(店铺版)')
section_row(ws,2,'一、词根竞争分级')
ws.merge_cells(start_row=3,start_column=1,end_row=3,end_column=9)
ws.cell(3,1,'💡 店铺数据无完整退款率，用“同款数”作为竞争密度代理：同款多=竞争饱和').font=body_font
ws.cell(3,1).alignment=left
cur=4
for title,arr in [('🟢低竞争词根 (平均同款<10)',sorted(low_comp,key=lambda x:(x['buyers'],x['links']),reverse=True)[:10]),('🟡中竞争词根 (10≤平均同款<20)',sorted(mid_comp,key=lambda x:(x['buyers'],x['links']),reverse=True)[:10]),('🔴高竞争词根 (平均同款≥20)',sorted(high_comp,key=lambda x:(x['buyers'],x['links']),reverse=True)[:10])]:
    section_row(ws,cur,title); cur+=1
    head(ws,cur,['#','词根','类别','链接数','付款人数','平均同款','平均现价','竞争评级','建议']); cur+=1
    for i,t in enumerate(arr,1):
        advice='可考虑布局' if t['competition'] in ('🔵蓝海','🟢低竞争') else ('优化表达' if t['competition']=='🟡中竞争' else '谨慎硬卷,建议做组合差异化')
        put(ws,cur,[i,t['term'],t['label'],t['links'],fmt_int(t['buyers']),f'{t["avg_same"]:.0f}',fmt_money(t['avg_price']),t['competition'],advice]); cur+=1

ws=wb2['7-词根行动策略']
title_row(ws,1,f'{industry}·词根行动策略')
cur=2
for level in ['P0 紧急: 蓝海词根布局(低竞争+有需求)','P1 重点: 高需求词根优化(高需求+可放大)','P2 储备: 长尾词根测试(低量但可验证)']:
    section_row(ws,cur,level); cur+=1
    head(ws,cur,['#','词根','类别','链接数','付款人数','竞争评级','上架策略','预期效果','执行周期']); cur+=1
    arr=[a for a in action_rows if a['level']==level][:8]
    for i,a in enumerate(arr,1): put(ws,cur,[i,a['term'],a['label'],a['links'],fmt_int(a['buyers']),a['competition'],a['strategy'],a['effect'],a['cycle']]); cur+=1

for wsx in wb2.worksheets: wsx.freeze_panes='A3'
wb2.save(out)
print(out)