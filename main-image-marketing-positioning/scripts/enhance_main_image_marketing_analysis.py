import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

src = r'C:\Users\ALIENWARE\AppData\Roaming\openclaw-desktop\openclaw\.openclaw\media\outbound\2026-06-19\s-8db3100c\r-a9cad9ad\输入-主图分析，行业数据带图.xlsx'
out = r'C:\Users\ALIENWARE\Desktop\竞店-主图卖点营销分析.xlsx'
wb = load_workbook(out)
raw = load_workbook(src, data_only=False)
ws_raw = raw[raw.sheetnames[0]]

header_fill = PatternFill('solid', fgColor='1F4E78')
thin = Side(style='thin', color='D9D9D9')

if '样本明细观察' in wb.sheetnames:
    del wb['样本明细观察']
ws = wb.create_sheet('样本明细观察')

headers = ['商品标题', '商品ID', '原价', '现价', '收货人数', '同款数', '类目', '推广词', '平台', '主图观察', '营销判断']
ws.append(headers)

sample_rows = [2,3,4,5,6,7,8,9,10,11,12,13]
observations = [
    ('儿童夏季薄款童袜/船袜类图，主打春夏清仓、店铺商品男童袜、5双装、薄透。','明显偏低价走量图，先抢点击再收割组合装。'),
    ('女童内裤图，粉色底+A类纯棉+10A抗菌，贴身安全感很强。','这是典型家长决策图，安全感比颜值更重要。'),
    ('短袜网眼透气图，白底成组+薄棉网眼袜，表达清晰。','用“透气可视化”快速成交，适合夏季刚需款。'),
    ('超薄冰丝内裤图，用手拉面料展示薄度，并强调10A抗菌。','强功能卖点图，适合做差异化价位。'),
    ('无骨袜上脚图，真人腿模提升真实穿着感。','这是“舒适证明型”图片，比单纯平铺更容易转化。'),
    ('安全裤长裤/打底裤图，亚光/螺纹/无痕感较强。','卖点更偏版型与百搭，适合安全裤子赛道。'),
    ('高支长绒棉图，手拿叠放面料，强调棉质升级。','这是典型材质升级图，用于抬高品质认知。'),
    ('花边袜/蕾丝袜图，上脚效果明显，偏女童穿搭盘。','好看是入口，但还要补舒适和透气才更稳。'),
    ('紫色短袜图，5双装+夏季新品，颜色和风格偏颜值路线。','适合做女童审美向分盘，但竞争也偏同质化。'),
    ('安全裤平铺图，直接写“不夹PP的”，痛点表达很直接。','这是强转化表达，属于家长一眼能懂的词。'),
    ('夏季超弹安全裤图，三条装，轻薄面料感强。','功能+组合装并行，是夏季打底裤常见打法。'),
    ('连裤袜图，A类纯棉、超薄透气、夏季网眼袜同时出现。','这类图兼顾功能与颜值，适合裙装搭配线。')
]

for idx, row_num in enumerate(sample_rows):
    vals = [ws_raw.cell(row=row_num, column=c).value for c in [1,2,5,6,7,8,9,10,14]]
    title, itemid, oldp, price, sales, samecnt, cate, promo, platform = vals
    obs, judge = observations[idx]
    ws.append([title, itemid, oldp, price, sales, samecnt, cate, promo, platform, obs, judge])

for cell in ws[1]:
    cell.font = Font(name='微软雅黑', bold=True, size=10, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    for cell in row:
        cell.font = Font(name='微软雅黑', size=10)
        cell.alignment = Alignment(vertical='top', wrap_text=True)
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
widths = [38,14,10,10,10,10,28,16,10,34,28]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'A2'

wb.save(out)
print(out)
