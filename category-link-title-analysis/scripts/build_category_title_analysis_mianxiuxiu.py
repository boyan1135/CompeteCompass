from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict
import re

src_data = r'C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-19\s-5175ff32\r-fd035f3c\输入-竞争店铺--棉咻咻旗舰店_2026-06-19.xlsx'
out_file = r'C:\Users\ALIENWARE\Desktop\竞店-类目链接标题分析.xlsx'
store_name = '棉咻咻旗舰店'
brand_word = '棉咻咻'

wb = load_workbook(src_data, read_only=True, data_only=True)
ws = wb[wb.sheetnames[0]]
rows = list(ws.iter_rows(values_only=True))
records = []
for r in rows[1:]:
    if not r or not r[0]:
        continue
    def fnum(v):
        try:
            if v in (None, ''): return 0.0
            return float(v)
        except:
            return 0.0
    records.append({
        'title': str(r[0] or '').strip(),
        'item_id': str(r[1] or '').strip(),
        'link': str(r[2] or '').strip(),
        'price': fnum(r[4]),
        'sales': fnum(r[5]),
        'same': fnum(r[6]),
        'category': str(r[7] or '').strip()
    })

CATEGORY_KEYWORDS = {
    '女童内裤': ['女童','内裤','三角裤','底裤','短裤','裆','花边'],
    '男童袜子': ['男童','男孩','男宝宝','男'],
    '女童袜子': ['女童','女孩','女宝宝','女'],
    '薄款网眼袜': ['薄款','网眼','超薄','夏季','夏天'],
    '中筒袜': ['中筒袜','中筒'],
    '短袜船袜': ['短袜','船袜','袜套'],
    '抗菌内衣': ['抗菌','A类','AAA','蚕丝抗菌'],
    '纯棉基础款': ['纯棉','棉质','全棉'],
    '发育期内裤': ['发育期','小背心','吊带','裹胸'],
    '儿童打底裤': ['打底裤','安全裤','防走光'],
    '家居睡衣': ['睡衣','家居服','居家服','套装'],
    '内衣背心': ['背心','吊带','抹胸']
}

func_terms = ['抗菌','透气','吸汗','抑菌','防臭','不夹','不勒','高弹','柔软','速干','防走光','舒适','透气吸汗']
mat_terms = ['纯棉','棉质','全棉','蚕丝抗菌','精梳棉','莫代尔']
human_terms = ['男童','女童','儿童','宝宝','男孩','女孩','小学生','中大童','大童','幼儿']
scene_terms = ['夏季','夏天','薄款','超薄','发育期','居家','运动','网眼']
style_terms = ['三角裤','短裤','中筒袜','短袜','船袜','花边','裆','丝袜','打底裤','安全裤','背心','吊带']

priority = list(CATEGORY_KEYWORDS.keys())

def price_band(p):
    if p < 20: return '低价走量'
    if p < 40: return '中端主力'
    if p < 80: return '中高端'
    return '高端专业'

def extract_terms(title, terms):
    low=title.lower(); found=[]
    for t in terms:
        if t.lower() in low and t not in found:
            found.append(t)
    return found

def choose_main_category(title):
    scores=[]
    for cat,kws in CATEGORY_KEYWORDS.items():
        score=sum(1 for k in kws if k in title)
        if score:
            scores.append((score, priority.index(cat), cat))
    if not scores:
        return '纯棉基础款'
    scores.sort(key=lambda x:(-x[0], x[1]))
    return scores[0][2]

def infer_group(rec):
    s=rec['sales']; same=rec['same']
    if s == 0 and same == 0:
        return '🔵蓝海独占', '🔵蓝海'
    if same >= 50 or (s <= 20 and same >= 30):
        return '🟠高竞争', '🟠高竞争'
    if same <= 3 and s <= 50:
        return '🟢轻竞争', '🟢轻竞争'
    if s >= 200 and same >= 20:
        return '🔴红海引流', '🔴红海'
    return '🟡中竞争', '🟡中竞争'

def diagnose(rec, funcs, mats, humans, scenes, styles):
    t=rec['title']; issues=[]
    if not humans: issues.append('⚠️缺少人群词(男童/女童/儿童/宝宝等)')
    if not scenes: issues.append('⚠️缺少场景词(夏季/薄款/发育期/居家等)')
    if '儿童' in t and '宝宝' in t: issues.append('⚠️儿童+宝宝语义重复')
    if '女童' in t and '女孩' in t: issues.append('⚠️女童+女孩语义重复')
    if '男童' in t and '男孩' in t: issues.append('⚠️男童+男孩语义重复')
    if '纯棉' in t and '棉质' in t: issues.append('⚠️纯棉+棉质语义重复')
    if '薄款' in t and '超薄' in t: issues.append('⚠️薄款+超薄语义重复')
    if brand_word not in t: issues.append(f'⚠️缺少品牌词({brand_word})')
    if len(t) < 25: issues.append(f'⚠️标题仅{len(t)}字，未充分覆盖搜索词')
    if rec['sales'] <= 30 and rec['same'] >= 30: issues.append('⚠️低收货+高同款=标题定位弱')
    return '；'.join(issues) if issues else '标题结构相对完整'

def make_suggestion(rec, funcs, mats, humans, scenes, styles):
    t=rec['title']; s=[]
    if not humans: s.append('补充人群词：男童/女童/儿童/宝宝')
    if not scenes: s.append('补充场景词：夏季/薄款/发育期/居家')
    if '儿童' in t and '宝宝' in t: s.append("语义重复：保留'儿童'删除'宝宝'")
    if '女童' in t and '女孩' in t: s.append("语义重复：保留'女童'删除'女孩'")
    if '男童' in t and '男孩' in t: s.append("语义重复：保留'男童'删除'男孩'")
    if '纯棉' in t and '棉质' in t: s.append("语义重复：保留'纯棉'删除'棉质'")
    if '薄款' in t and '超薄' in t: s.append("语义重复：保留'薄款'删除'超薄'")
    if brand_word not in t: s.append(f'补充品牌词：{brand_word}')
    if len(t) < 25: s.append('标题补足到接近30字，提升搜索覆盖')
    return '；'.join(s) if s else '保留现有结构，微调词序'

def optimize_title(rec, main_cat):
    t=rec['title']
    if main_cat == '女童内裤':
        parts=[brand_word,'女童','纯棉','抗菌内裤','三角裤' if '三角' in t else '底裤','发育期' if '发育期' in t else '舒适不夹']
    elif main_cat == '男童袜子':
        parts=[brand_word,'男童','纯棉','薄款网眼袜','透气吸汗','中大童' if '中大童' in t else '夏季']
    elif main_cat == '女童袜子':
        parts=[brand_word,'女童','纯棉','薄款短袜','透气吸汗','夏季']
    elif main_cat == '薄款网眼袜':
        parts=[brand_word,'儿童','纯棉','网眼袜','薄款透气','夏季短袜']
    elif main_cat == '中筒袜':
        parts=[brand_word,'儿童','纯棉','中筒袜','透气吸汗','夏季薄款']
    elif main_cat == '短袜船袜':
        parts=[brand_word,'儿童','纯棉','短袜','透气吸汗','夏季薄款']
    elif main_cat == '抗菌内衣':
        parts=[brand_word,'儿童','抗菌','纯棉内衣','舒适透气','贴身安心']
    elif main_cat == '纯棉基础款':
        parts=[brand_word,'儿童','纯棉','基础款','舒适透气','日常换洗']
    elif main_cat == '发育期内裤':
        parts=[brand_word,'女童','发育期','纯棉内裤','舒适不夹','小学生']
    elif main_cat == '儿童打底裤':
        parts=[brand_word,'女童','安全裤','防走光','柔软亲肤','儿童打底裤']
    elif main_cat == '家居睡衣':
        parts=[brand_word,'儿童','家居睡衣','纯棉舒适','居家透气']
    elif main_cat == '内衣背心':
        parts=[brand_word,'儿童','纯棉背心','发育期吊带','舒适透气']
    else:
        parts=[brand_word,'儿童','纯棉','舒适透气','基础款']
    new=''.join([p for p in parts if p])
    return new[:30]

processed=[]
for idx,rec in enumerate(records, start=1):
    funcs=extract_terms(rec['title'], func_terms)
    mats=extract_terms(rec['title'], mat_terms)
    humans=extract_terms(rec['title'], human_terms)
    scenes=extract_terms(rec['title'], scene_terms)
    styles=extract_terms(rec['title'], style_terms)
    main_cat=choose_main_category(rec['title'])
    group, rate=infer_group(rec)
    diag=diagnose(rec, funcs, mats, humans, scenes, styles)
    sug=make_suggestion(rec, funcs, mats, humans, scenes, styles)
    opt=optimize_title(rec, main_cat)
    pos=f"🔴功能：{'+'.join(funcs[:3]) if funcs else '未明确(需补充)'} | 🟢场景：{'+'.join(scenes[:2]) if scenes else main_cat} | 🟡人群：{'+'.join(humans[:2]) if humans else '未明确(需补充)'} | 竞争：{rate} | 价格：{price_band(rec['price'])}({rec['price']:.2f}元)"
    processed.append({**rec,'idx':idx,'group':group,'rate':rate,'funcs':funcs,'mats':mats,'humans':humans,'scenes':scenes,'styles':styles,'main_cat':main_cat,'diagnosis':diag,'suggestion':sug,'opt_title':opt,'position':pos})

out = Workbook()
ws1 = out.active
ws1.title='1-标题词根拆解与优化'
for s in ['2-词根覆盖度统计','3-标题优化对照表','4-分类目标题诊断'] + priority:
    out.create_sheet(s)

font_title = Font(name='微软雅黑', size=16, bold=True, color='FFFFFF')
font_header = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
font_body = Font(name='微软雅黑', size=10)
fill_title = PatternFill('solid', fgColor='8B6F47')
fill_header = PatternFill('solid', fgColor='1F4E78')
fill_group = {
    '🔴红海引流': PatternFill('solid', fgColor='FCE4D6'),
    '🟠高竞争': PatternFill('solid', fgColor='FDE9D9'),
    '🟡中竞争': PatternFill('solid', fgColor='FFF2CC'),
    '🟢轻竞争': PatternFill('solid', fgColor='E2F0D9'),
    '🔵蓝海独占': PatternFill('solid', fgColor='DDEBF7')
}
thin = Side(style='thin', color='BFBFBF')
border = Border(left=thin,right=thin,top=thin,bottom=thin)

def style_title_row(ws, text, max_col):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=max_col)
    c=ws.cell(1,1,text)
    c.font=font_title; c.fill=fill_title; c.alignment=Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height=24

def style_header_row(ws, row=2):
    for c in ws[row]:
        c.font=font_header; c.fill=fill_header; c.alignment=Alignment(horizontal='center', vertical='center', wrap_text=True); c.border=border

def finish_ws(ws, widths):
    for i,w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width=w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font=font_body; c.alignment=Alignment(vertical='center', wrap_text=True); c.border=border
    ws.freeze_panes='A3'

headers1=['序号','分组','原始标题','🔴功能词根','🟠材质词根','🟡人群词根','🟢场景词根','🔵款式词根','收货','现价','同款','标题诊断','优化建议','优化后标题','定位方案']
style_title_row(ws1,'竞店-类目链接标题分析',len(headers1))
ws1.append(headers1)
style_header_row(ws1)
for r in processed:
    ws1.append([r['idx'],r['group'],r['title'],'、'.join(r['funcs']) if r['funcs'] else '-','、'.join(r['mats']) if r['mats'] else '-','、'.join(r['humans']) if r['humans'] else '-','、'.join(r['scenes']) if r['scenes'] else '-','、'.join(r['styles']) if r['styles'] else '-',int(r['sales']),f"¥{r['price']:.2f}",int(r['same']),r['diagnosis'],r['suggestion'],r['opt_title'],r['position']])
for row in range(3, ws1.max_row+1):
    grp=ws1.cell(row,2).value
    if grp in fill_group:
        for col in range(1,16): ws1.cell(row,col).fill=fill_group[grp]
finish_ws(ws1,[6,12,42,18,14,18,18,14,8,10,8,40,40,34,44])

ws2=out['2-词根覆盖度统计']
style_title_row(ws2,'词根覆盖度统计',8)
ws2.append(['序号','词根','类别','出现次数','占比','均收货','均同款','竞争评级'])
style_header_row(ws2)
term_map=[]
for key, emoji in [('funcs','🔴功能'),('mats','🟠材质'),('humans','🟡人群'),('scenes','🟢场景'),('styles','🔵款式')]:
    ct=Counter(); sales_map=defaultdict(list); same_map=defaultdict(list)
    for r in processed:
        for t in r[key]:
            ct[t]+=1; sales_map[t].append(r['sales']); same_map[t].append(r['same'])
    for term,count in ct.items():
        avg_same=sum(same_map[term])/len(same_map[term]) if same_map[term] else 0
        rate='🟢轻竞争' if avg_same<=3 else ('🟠高竞争' if avg_same>=20 else '🟡中竞争')
        avg_sales=round(sum(sales_map[term])/len(sales_map[term])) if sales_map[term] else 0
        term_map.append((term,count,emoji,avg_sales,round(avg_same,1),rate))
term_map.sort(key=lambda x:(-x[1], x[0]))
for i,(term,count,cat,avg_sales,avg_same,rate) in enumerate(term_map, start=1):
    ws2.append([i,term,cat,count,f"{round(count/len(processed)*100,1)}%",avg_sales,avg_same,rate])
finish_ws(ws2,[6,18,12,10,10,10,10,12])

ws3=out['3-标题优化对照表']
style_title_row(ws3,'标题优化对照表',9)
ws3.append(['序号','子类目','原始标题','优化后标题','原字数','新字数','收货','同款','优化要点'])
style_header_row(ws3)
for i,r in enumerate(processed, start=1):
    key='微调'
    if '补充人群词' in r['suggestion']: key='补人群词'
    elif '补充场景词' in r['suggestion']: key='补场景词'
    ws3.append([i,r['main_cat'],r['title'],r['opt_title'],len(r['title']),len(r['opt_title']),int(r['sales']),int(r['same']),key])
finish_ws(ws3,[6,14,42,34,8,8,8,8,16])

ws4=out['4-分类目标题诊断']
style_title_row(ws4,'分类目标题诊断',9)
ws4.append(['序号','子类目','链接数','均收货','均同款','标题均字数','达标率(≥25字)','核心问题','优化方向'])
style_header_row(ws4)
for i,cat in enumerate(priority, start=1):
    items=[r for r in processed if r['main_cat']==cat]
    if not items: continue
    avg_sales=round(sum(r['sales'] for r in items)/len(items),1)
    avg_same=round(sum(r['same'] for r in items)/len(items),1)
    avg_len=round(sum(len(r['title']) for r in items)/len(items),1)
    rate=f"{round(sum(1 for r in items if len(r['title'])>=25)/len(items)*100)}%"
    miss_human=sum(1 for r in items if not r['humans'])
    miss_scene=sum(1 for r in items if not r['scenes'])
    short=sum(1 for r in items if len(r['title'])<25)
    issues=[]; dirs=[]
    if miss_human: issues.append(f'缺人群词({miss_human}条)'); dirs.append('补充男童/女童/儿童/宝宝等核心人群词')
    if miss_scene: issues.append(f'缺场景词({miss_scene}条)'); dirs.append('补充夏季/薄款/发育期/居家等场景词')
    if short: issues.append(f'标题过短({short}条)'); dirs.append('补足到接近30字，提升搜索覆盖')
    if not issues: issues=['结构相对完整']; dirs=['继续拉开类目词与功能词差异']
    ws4.append([i,cat,len(items),avg_sales,avg_same,avg_len,rate,'；'.join(issues),'；'.join(dirs)])
finish_ws(ws4,[6,14,10,10,10,12,14,30,34])

for cat in priority:
    ws=out[cat]
    items=[r for r in processed if r['main_cat']==cat]
    style_title_row(ws,f'{cat} - 标题词根拆解明细',15)
    ws.append(headers1)
    style_header_row(ws)
    for r in items:
        ws.append([r['idx'],r['group'],r['title'],'、'.join(r['funcs']) if r['funcs'] else '-','、'.join(r['mats']) if r['mats'] else '-','、'.join(r['humans']) if r['humans'] else '-','、'.join(r['scenes']) if r['scenes'] else '-','、'.join(r['styles']) if r['styles'] else '-',int(r['sales']),f"¥{r['price']:.2f}",int(r['same']),r['diagnosis'],r['suggestion'],r['opt_title'],r['position']])
    for row in range(3, ws.max_row+1):
        grp=ws.cell(row,2).value
        if grp in fill_group:
            for col in range(1,16): ws.cell(row,col).fill=fill_group[grp]
    finish_ws(ws,[6,12,42,18,14,18,18,14,8,10,8,40,40,34,44])

out.save(out_file)
print(out_file)
