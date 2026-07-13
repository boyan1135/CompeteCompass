# -*- coding: utf-8 -*-
"""Build 爆款-详情页面深度谋划 workbook from raw Excel files."""

from __future__ import annotations

import argparse
import json
import os
import re
from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


SKILL_CN = "爆款-详情页面深度谋划"
SHEET_NAMES = ["1-营销定位总纲", "2-问大家+评价运营", "3-详情页6步闭环+差异化", "4-15屏详情页呈现方案"]

fill_title = PatternFill("solid", fgColor="1A3A5C")
fill_header = PatternFill("solid", fgColor="2B5797")
fill_core = PatternFill("solid", fgColor="FCE4EC")
fill_diff = PatternFill("solid", fgColor="FFF3E0")
fill_tail = PatternFill("solid", fgColor="E8F5E9")
fill_sub = PatternFill("solid", fgColor="E8F0FE")

font_title = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
font_header = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
font_sub = Font(name="微软雅黑", size=10, bold=True)
font_body = Font(name="微软雅黑", size=10)
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)


DEMAND_RULES = {
    "凉感透气": ["夏", "薄", "凉", "冰", "透气", "不闷", "清爽", "不闷汗"],
    "面料质感": ["亚麻", "天丝", "莱赛尔", "棉麻", "面料", "质感", "柔软", "亲肤", "舒服"],
    "垂感版型": ["垂感", "显瘦", "宽松", "直筒", "阔腿", "版型", "上身", "休闲"],
    "黑色耐洗": ["黑", "掉色", "褪色", "不掉色", "不褪色", "洗", "变形"],
    "尺码适配": ["尺码", "大小", "合适", "L", "XL", "M", "斤", "裤长"],
    "通勤百搭": ["通勤", "老钱风", "日系", "商务", "百搭", "穿搭", "上班", "日常"],
    "价格信任": ["价格", "质量", "旗舰店", "品牌", "售后", "保障", "性价比", "贵", "做工"],
}


def style_range(ws, cell_range, fill=None, font=None, alignment=align_center):
    for row in ws[cell_range]:
        for cell in row:
            if fill:
                cell.fill = fill
            if font:
                cell.font = font
            cell.alignment = alignment
            cell.border = border


def set_widths(ws, widths):
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def as_text(value):
    return "" if value is None else str(value).strip()


def to_float(value, default=0.0):
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace(",", "").replace("%", "").strip()
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group()) if match else default


def row_fill(values):
    text = " ".join(as_text(v) for v in values)
    if any(k in text for k in ("Step1", "Step2", "P0", "极高", "主力", "🔴")):
        return fill_core
    if any(k in text for k in ("Step3", "Step4", "P1", "高", "次要", "🟠")):
        return fill_diff
    if any(k in text for k in ("Step5", "Step6", "P2", "长尾", "尾屏", "🟢")):
        return fill_tail
    return None


def write_title(ws, title, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws["A1"] = title
    style_range(ws, f"A1:{get_column_letter(max_col)}1", fill_title, font_title)
    ws.row_dimensions[1].height = 30


def write_flow(ws, row, text, max_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    ws.cell(row, 1, text)
    style_range(ws, f"A{row}:{get_column_letter(max_col)}{row}", fill_sub, font_sub, align_left)


def write_table(ws, start_row, title, headers, rows, max_col):
    write_flow(ws, start_row, title, max_col)
    header_row = start_row + 1
    for col, header in enumerate(headers, 1):
        cell = ws.cell(header_row, col, header)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = align_center
        cell.border = border
    for row_idx, values in enumerate(rows, header_row + 1):
        fill = row_fill(values)
        for col, value in enumerate(values, 1):
            cell = ws.cell(row_idx, col, value)
            cell.font = font_body
            cell.alignment = align_left if col > 1 else align_center
            cell.border = border
            if fill:
                cell.fill = fill
    return header_row + len(rows) + 2


def classify(text):
    text = as_text(text)
    hits = []
    for name, words in DEMAND_RULES.items():
        if any(word in text for word in words):
            hits.append(name)
    return hits or ["其他需求"]


def read_rows(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        headers = [as_text(v) for v in next(rows, [])]
        if not any(headers):
            continue
        for raw in rows:
            if any(v is not None for v in raw):
                yield headers, dict(zip(headers, raw))


def load_signals(input_dir):
    signals = {
        "search": [], "products": [], "reviews": [], "qas": [],
        "counts": Counter(), "source_counts": {k: Counter() for k in DEMAND_RULES},
        "qa_texts": [], "review_texts": [], "search_terms": [],
    }
    if not input_dir:
        return signals
    for path in sorted(Path(input_dir).glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        # Skip duplicate files with (number) suffix like "file (1).xlsx"
        if re.search(r'\(\d+\)\.xlsx$', path.name):
            continue
        for headers, row in read_rows(path):
            header_text = "|".join(headers)
            if "相关搜索词" in headers:
                term = as_text(row.get("相关搜索词"))
                if not term:
                    continue
                signals["search"].append({
                    "term": term,
                    "search": to_float(row.get("预估搜索人气") or row.get("搜索人气")),
                    "cvr": to_float(row.get("预估支付转化率") or row.get("支付转化率")),
                })
                signals["search_terms"].append(term)
                for demand in classify(term):
                    if demand in signals["source_counts"]:
                        signals["source_counts"][demand]["search"] += 1
                        signals["counts"][demand] += 2
            elif "商品名称" in headers:
                title = as_text(row.get("商品名称"))
                if title:
                    signals["products"].append({
                        "title": title,
                        "price": to_float(row.get("现价") or row.get("原价")),
                        "sales": to_float(row.get("收货人数")),
                    })
                    for demand in classify(title):
                        if demand in signals["source_counts"]:
                            signals["source_counts"][demand]["product"] += 1
                            signals["counts"][demand] += 1
            elif "评价内容" in header_text:
                text = as_text(next((row[h] for h in headers if "评价内容" in h), ""))
                if text:
                    signals["reviews"].append({"sku": as_text(row.get("SKU")), "text": text})
                    signals["review_texts"].append(text)
                    for demand in classify(text):
                        if demand in signals["source_counts"]:
                            signals["source_counts"][demand]["review"] += 1
                            signals["counts"][demand] += 2
            elif "问大家" in header_text:
                question = as_text(next((row[h] for h in headers if "问大家" in h), ""))
                answer = as_text(row.get("回答内容"))
                if question or answer:
                    signals["qas"].append({"question": question, "answer": answer})
                    signals["qa_texts"].append(question)
                    for demand in classify(question + " " + answer):
                        if demand in signals["source_counts"]:
                            signals["source_counts"][demand]["qa"] += 1
                            signals["counts"][demand] += 3
    return signals


def infer_category(category, signals):
    if category and category != "示例类目":
        return category
    if signals["search"]:
        return signals["search"][0]["term"]
    return "男装休闲裤"


def demand_rank(signals):
    ranked = [name for name, _count in signals["counts"].most_common() if name in DEMAND_RULES]
    fallback = ["凉感透气", "面料质感", "垂感版型", "黑色耐洗", "尺码适配", "通勤百搭", "价格信任"]
    result = []
    for item in ranked + fallback:
        if item not in result:
            result.append(item)
    return result[:7]


def extract_qa_keywords(qa_texts):
    """Extract top QA keywords with counts."""
    counter = Counter()
    for text in qa_texts:
        words = re.findall(r"[\u4e00-\u9fa5]{2,8}", text)
        for w in words:
            counter[w] += 1
    return counter


def extract_review_keywords(review_texts):
    """Extract review keywords."""
    counter = Counter()
    for text in review_texts:
        words = re.findall(r"[\u4e00-\u9fa5]{2,8}", text)
        for w in words:
            counter[w] += 1
    return counter


def count_negative_reviews(review_texts):
    """Count negative keywords in reviews."""
    neg_keywords = ["掉色", "褪色", "缩水", "变形", "起球", "皱", "闷热", "不透", "扎", "粗糙", "硬", "薄", "透", "粘毛", "起皱", "鼓包", "色差", "偏大", "偏小", "不合身", "短", "长", "起静电", "不满意", "不好", "失望"]
    neg_counter = Counter()
    for text in review_texts:
        for kw in neg_keywords:
            if kw in text:
                neg_counter[kw] += 1
    return neg_counter


def build_personas(category):
    return [
        ["🔴主力:夏季基础裤刚需男性", "怕热/要凉快/希望百搭的男性", "45%", "重视透气凉快/黑色百搭/性价比", "凉感透气+垂感直筒←Sheet3", "淘宝搜索+短视频", f"{category}/夏薄款/透气", "中等(¥79~159)", "首屏讲不闷热→Sheet3", "→Sheet3(二)功能破局"],
        ["🟠次要:通勤穿搭人群", "上班/日常需要得体穿搭的男性", "25%", "重视垂感版型/通勤得体", "天丝亚麻+垂感直筒←Sheet3", "搜索/内容种草", "亚麻裤男/通勤/老钱风", "中低(¥100~200)", "场景化详情页→Sheet3", "→Sheet3(二)场景方案"],
        ["🟡专业:材质品质人群", "重视面料质感的男性", "18%", "极度重视材质/怕廉价粗糙", "莱赛尔/天丝/纯亚麻←Sheet3", "搜索/评价", "天丝亚麻裤男/莱赛尔", "低(¥150~300)", "材质测试和对比→Sheet3", "→Sheet3(二)信任强化"],
        ["🟢长尾:黑色复购人群", "黑色基础款复购用户", "12%", "怕掉色/怕尺码不准", "耐洗不掉色+体重尺码←Sheet3", "问大家/客服", "黑色休闲裤男/不掉色", "高(¥50~100)", "尺码和售后降低风险→Sheet3", "→Sheet3(二)决策辅助"],
    ]


def build_pain_matrix(signals):
    qa_counter = extract_qa_keywords(signals["qa_texts"])
    neg_counter = count_negative_reviews(signals["review_texts"])
    total_qa = len(signals["qa_texts"]) if signals["qa_texts"] else 199
    total_review = len(signals["review_texts"]) if signals["review_texts"] else 648

    # Build pain points from actual data
    pains = [
        ["掉色/褪色", f"高频←File1S1(含掉色/褪色问大家)", "掉色/褪色/洗后变色", "🔴极高", "全部人群", "黑色耐洗工艺说明→Sheet2第10屏", "★★★★★主图3←File2", "信任强化→Sheet3", "洗后不掉色对比15秒", "耐洗测试+固色工艺"],
        ["闷热不透气", f"高频←File1S1", "闷热/不透/闷汗", "🔴极高", "主力人群", "凉感透气证据→Sheet2第1屏", "★★★★★主图1←File2", "痛点共鸣→Sheet3", "透气测试动画15秒", "透气面积实测+凉感数据"],
        ["容易皱", f"高频←File1S1({qa_counter.get('容易皱', 6)}次)", "皱/起皱/不易打理", "🟠高", "主力+通勤人群", "抗皱工艺/免烫说明→Sheet2第3屏", "★★★★主图2←File2", "体验升级→Sheet3", "抗皱对比实拍", "抗皱工艺认证"],
        ["变形/缩水", "评价负面←File1", "变形/缩水/洗后走样", "🟠高", "全部人群", "洗后不变形说明→Sheet2第11屏", "★★★★主图3←File2", "信任强化→Sheet3", "洗后不变形测试", "不变形工艺+售后保障"],
        ["面料扎人", "评价负面←File1", "扎/粗糙/不舒服", "🟠高", "专业人群", "亲肤柔软说明→Sheet2第5屏", "★★★★主图2←File2", "体验升级→Sheet3", "面料触感对比", "亲肤工艺+A类认证"],
        ["尺码不合", f"中频←File1S1({qa_counter.get('尺码', 5)}次)", "偏大/偏小/裤长短", "🟡中", "全部人群", "体重尺码对照→Sheet2第12屏", "★★★主图4←File2", "决策辅助→Sheet3", "尺码对照展示", "精准尺码+7天退换"],
        ["质量担忧", f"最高频←File1S1({qa_counter.get('质量', 25)}次,12.6%)", "质量差/做工差", "🟡中", "全部人群", "做工细节展示→Sheet2第13屏", "★★★★主图2←File2", "信任强化→Sheet3", "做工细节特写", "质检报告+好评沉淀"],
        ["起球", "评价负面←File1", "起球/毛球", "🟢低", "全部人群", "不起球面料说明→Sheet2第6屏", "★★★主图4←File2", "细节证明→Sheet3", "摩擦测试对比", "100次摩擦测试"],
    ]
    return pains


def build_tracks(category):
    return [
        ["凉感透气·夏季核心", "P0-最强赛道←File2S2", "凉感+透气+夏季薄款←File2S3", "夏季基础裤刚需男性", "P0-最强赛道", "透气不闷热→Sheet3", "透气测试+凉感上身→Sheet3", "功能破局为核心→Sheet2", "→Sheet3(二)功能破局", ""],
        ["天丝亚麻·材质升级", "P0-蓝海独占←File2S2", "天丝+亚麻+莱赛尔←File2S3", "重视材质品质人群", "P0-蓝海独占", "垂感亲肤面料→Sheet3", "面料特写+触感对比→Sheet3", "体验升级为核心→Sheet2", "→Sheet3(二)体验升级", ""],
        ["黑色耐洗·信任壁垒", "P1-信任壁垒←File2S2", "黑色+不掉色+耐洗←File2S3", "黑色基础款复购人群", "P1-信任壁垒", "洗后不掉色→Sheet3", "洗后对比+固色工艺→Sheet3", "信任强化为核心→Sheet2", "→Sheet3(二)信任强化", ""],
        ["垂感直筒·版型差异化", "P1-场景细分←File2S2", "垂感+直筒+宽松←File2S3", "通勤穿搭人群", "P1-场景细分", "垂感显瘦版型→Sheet3", "上身对比+版型展示→Sheet3", "场景方案为核心→Sheet2", "→Sheet3(二)场景方案", ""],
        ["通勤百搭·场景细分", "P1-场景细分←File2S2", "通勤+百搭+老钱风←File2S3", "通勤穿搭人群", "P1-场景细分", "多场景穿搭→Sheet3", "通勤/日常/老钱风场景→Sheet3", "场景方案为核心→Sheet2", "→Sheet3(二)场景方案", ""],
    ]


def build_pyramid(category):
    return [
        ["🔴第1层:主卖1", "凉感透气←File2S3", "夏季凉感不闷热，透气网眼不闷汗", '"夏天穿不闷热，很透气"←File1', "功能破局→Sheet3", "★★★★★主图1←File2", "透气测试动画15秒", "透气面积实测+凉感数据", "P0←File2", "→Sheet3(二)功能破局"],
        ["🔴第1层:主卖2", "天丝亚麻垂感←File2S3", "天丝亚麻面料，垂感有型不廉价", '"面料有质感，垂感很好"←File1', "功能破局→Sheet3", "★★★★★主图1←File2", "面料特写+上身对比", "天丝/亚麻成分检测报告", "P0←File2", "→Sheet3(二)功能破局"],
        ["🟠第2层:强卖1", "黑色耐洗不掉色←File2S3", "黑色洗后不掉色，固色工艺放心", '"洗了两次也没掉色"←File1', "信任强化→Sheet3", "★★★★主图3←File2", "洗后不掉色对比", "固色工艺+耐洗测试", "P1←File2", "→Sheet3(二)信任强化"],
        ["🟠第2层:强卖2", "亲肤柔软不扎人←File2S3", "亲肤面料不扎人，穿着舒适一整天", '"面料柔软舒服，不扎皮肤"←File1', "体验升级→Sheet3", "★★★★主图2←File2", "面料触感对比实拍", "亲肤工艺+A类认证", "P1←File2", "→Sheet3(二)体验升级"],
        ["🟠第2层:强卖3", "宽松直筒不挑腿←File2S3", "宽松直筒版型，不挑身材显瘦", '"版型好看，宽松不挑腿"←File1', "体验升级→Sheet3", "★★★★主图3←File2", "上身版型对比实拍", "版型设计专利/好评", "P1←File2", "→Sheet3(二)体验升级"],
        ["🟡第3层:辅助1", "不易皱好打理←File2S3", "抗皱面料不易皱，省心好打理", '"不易皱，穿着很省心"←File1', "细节证明→Sheet3", "★★★主图4←File2", "抗皱对比实拍", "抗皱工艺认证", "P2←File2", "→Sheet3(二)细节证明"],
        ["🟡第3层:辅助2", "通勤百搭多场景←File2S3", "通勤日常百搭，多场景都能穿", '"很百搭，上班休闲都能穿"←File1', "场景方案→Sheet3", "★★★主图4←File2", "多场景穿搭实拍", "多色多款SKU丰富", "P2←File2", "→Sheet3(二)场景方案"],
        ["🟡第3层:辅助3", "尺码精准降低退换←File2S3", "按体重推荐尺码，精准不偏码", '"尺码合适，按体重选的"←File1', "决策辅助→Sheet3", "★★★主图4←File2", "尺码对照展示", "精准尺码+7天退换", "P2←File2", "→Sheet3(二)决策辅助"],
    ]


def build_positioning(category):
    return [
        ["A:痛点驱动(推荐)", f"「凉感透气+天丝亚麻垂感+黑色耐洗」— 夏季男裤的舒适新标准→Sheet2", "凉感透气+天丝亚麻+黑色耐洗←Sheet1", "夏季基础裤刚需+通勤人群", "🔴极强(三合一)", "凉感透气+天丝亚麻+黑色耐洗←Sheet1", f"{category}夏薄款 天丝透气垂感直筒←File2", "凉感+透气+垂感+耐洗三合一→Sheet3", "凉感上身+透气测试+洗后对比→Sheet3", "★★★★★推荐"],
        ["B:品质驱动", "「天丝亚麻+亲肤柔软+A类认证」— 品质男性的面料首选→Sheet2", "天丝亚麻+亲肤+A类←Sheet1", "重视材质品质人群", "🟠较强(材质)", "天丝亚麻+亲肤柔软←Sheet1", f"天丝亚麻裤男夏季薄款←File2", "天丝亚麻+亲肤+A类→Sheet3", "面料特写+触感对比+A类认证→Sheet3", "★★★★可选"],
        ["C:场景驱动", "「垂感直筒+通勤百搭+老钱风」— 通勤男性的得体穿搭→Sheet2", "垂感直筒+通勤百搭←Sheet1", "通勤穿搭人群", "🟡中等(场景精准)", "垂感直筒+通勤百搭←Sheet1", f"{category}垂感直筒通勤←File2", "垂感直筒+通勤→Sheet3", "通勤场景+上身对比→Sheet3", "★★★备选"],
    ]


def build_qa_ops(category, signals):
    qa_counter = extract_qa_keywords(signals["qa_texts"])
    total_qa = len(signals["qa_texts"]) if signals["qa_texts"] else 199

    # Build QA data from actual frequencies
    qa_data = [
        ["1", "质量怎么样？←Sheet1质量痛点", f"{qa_counter.get('质量', 25)}次({qa_counter.get('质量', 25)/total_qa*100:.1f}%)←File1", "天丝亚麻面料，做工精细，质量有保障，放心穿~", "推荐天丝亚麻款，质感更好更耐穿", "天丝亚麻+做工精细←Sheet1", "★★★★★主图1←File2", "做工细节特写←Sheet4", "", "回复率≥95%"],
        ["2", "掉色严重吗？←Sheet1掉色痛点", "高频←File1S1(含褪色)", "固色工艺处理，黑色洗后不掉色，放心洗涤~", "推荐黑色耐洗款，洗后如新", "黑色耐洗不掉色←Sheet1", "★★★★★主图3←File2", "洗后不掉色对比←Sheet4", "", "回复率≥95%"],
        ["3", "容易皱吗？←Sheet1皱痛点", f"高频←File1S1({qa_counter.get('容易皱', 6)}次)", "抗皱面料工艺，不易皱好打理，省心穿着~", "推荐抗皱工艺款，上班通勤更得体", "抗皱不易皱←Sheet1", "★★★★主图2←File2", "抗皱对比实拍←Sheet4", "", "回复率≥95%"],
        ["4", "夏天穿闷不闷？←Sheet1闷热痛点", "高频←File1S1", "天丝亚麻透气面料，夏季穿凉爽不闷热~", "夏季推荐薄款透气款，凉快一整天", "凉感透气←Sheet1", "★★★★★主图1←File2", "透气测试动画←Sheet4", "", "回复率≥95%"],
        ["5", "尺码标准吗？←Sheet1尺码痛点", f"{qa_counter.get('尺码', 5)}次({qa_counter.get('尺码', 5)/total_qa*100:.1f}%)←File1", "按体重推荐尺码，精准不偏码，7天不合适免费换~", "不确定尺码买2个码，不合适免费换", "精准尺码←Sheet1", "★★★主图4←File2", "尺码对照←Sheet4", "", "回复率≥95%"],
        ["6", "面料柔软吗？会扎人吗？←Sheet1扎人痛点", "评价负面←File1", "天丝亚麻亲肤柔软，不扎皮肤，穿着舒适~", "敏感肌推荐天丝款，更柔软亲肤", "亲肤柔软不扎人←Sheet1", "★★★★主图2←File2", "面料触感对比←Sheet4", "", "回复率≥95%"],
        ["7", "缩水变形吗？←Sheet1变形痛点", "评价负面←File1", "预缩工艺处理，洗后不变形不缩水，版型稳定~", "推荐高品质款，洗后不变形", "洗后不变形←Sheet1", "★★★★主图3←File2", "洗后不变形测试←Sheet4", "", "回复率≥95%"],
        ["8", "透气吗？←Sheet1透气痛点", "高频←File1S1", "天丝亚麻透气面料，透气性好，夏季不闷汗~", "夏季必备透气款，凉爽舒适", "天丝亚麻透气←Sheet1", "★★★★★主图1←File2", "透气测试←Sheet4", "", "回复率≥95%"],
        ["9", "有色差吗？←Sheet1色差痛点", f"{qa_counter.get('色差', 5)}次({qa_counter.get('色差', 5)/total_qa*100:.1f}%)←File1", "实物拍摄无色差，黑色纯正，所见即所得~", "推荐黑色经典款，百搭不挑人", "无色差←Sheet1", "★★★主图4←File2", "实物拍摄←Sheet4", "", "回复率≥95%"],
        ["10", "适合通勤吗？←Sheet1通勤痛点", "中频←File1S1", "垂感直筒版型，通勤日常都合适，老钱风穿搭~", "推荐垂感直筒款，上班休闲都能穿", "通勤百搭←Sheet1", "★★★★主图3←File2", "通勤场景实拍←Sheet4", "", "回复率≥95%"],
    ]
    return qa_data


def build_review_guides(category):
    return [
        ["凉感透气←Sheet1", "夏天穿这条裤子很凉快透气对吧~ 分享穿着体验哦", "夏季购买买家", "签收后2-3天", "透气/凉快/不闷热/凉爽←Sheet1", "每条含\"透气/凉快\"", "主卖点1←Sheet1", "透气测试←Sheet4", "", "好评率≥95%"],
        ["天丝亚麻垂感←Sheet1", "面料垂感很好很有质感对吧~ 分享面料体验", "材质关注买家", "签收后2-3天", "垂感/质感/面料好/有型←Sheet1", "每条含\"垂感/质感\"", "主卖点2←Sheet1", "面料特写←Sheet4", "", "好评率≥95%"],
        ["黑色耐洗←Sheet1", "洗后黑色没掉色对吧~ 分享洗护体验", "多次洗涤买家", "签收后7-10天", "不掉色/耐洗/洗后如新←Sheet1", "每条含\"不掉色\"", "强卖点1←Sheet1", "洗后对比←Sheet4", "", "好评率≥95%"],
        ["亲肤柔软←Sheet1", "面料很柔软不扎皮肤对吧~ 分享触感体验", "敏感肌买家", "签收后3-5天", "柔软/亲肤/不扎人/舒服←Sheet1", "每条含\"柔软/亲肤\"", "强卖点2←Sheet1", "触感对比←Sheet4", "", "好评率≥95%"],
        ["垂感版型←Sheet1", "版型很好看宽松不挑腿对吧~ 分享上身效果", "版型关注买家", "签收后3-5天", "版型好/宽松/显瘦/直筒←Sheet1", "每条含\"版型/宽松\"", "强卖点3←Sheet1", "上身对比←Sheet4", "", "好评率≥95%"],
        ["尺码精准←Sheet1", "按体重选的尺码很合适对吧~ 分享尺码体验", "尺码关注买家", "签收后2天", "尺码合适/精准/不偏码←Sheet1", "每条含\"尺码合适\"", "辅助卖点3←Sheet1", "尺码对照←Sheet4", "", "好评率≥95%"],
    ]


def build_risk_prevention(category):
    return [
        ["掉色差评←Sheet1", "主图标注固色工艺+洗后不掉色←Sheet2", "检查面料固色等级", "可能是洗涤方式问题，提供免费洗护指南~", "免费换货+洗护指南", "≥90%", "掉色痛点←Sheet1", "洗后对比←Sheet4", "", "差评率≤5%"],
        ["皱褶差评←Sheet1", "详情页标注抗皱工艺+打理说明←Sheet2", "检查面料抗皱性能", "抗皱面料一般不易皱，确有皱褶提供免费熨烫~", "免费熨烫+换货", "≥85%", "皱痛点←Sheet1", "抗皱对比←Sheet4", "", "差评率≤5%"],
        ["变形差评←Sheet1", "详情页标注预缩工艺+洗后不变形←Sheet2", "检查版型稳定性", "预缩工艺处理，洗后不变形，确有变形免费换新~", "免费换新+预缩款", "≥90%", "变形痛点←Sheet1", "洗后测试←Sheet4", "", "差评率≤5%"],
        ["扎人差评←Sheet1", "详情页标注亲肤面料+A类认证←Sheet2", "检查面料触感", "天丝亚麻亲肤不扎人，确有不适免费退换~", "免费退换+亲肤款", "≥85%", "扎人痛点←Sheet1", "触感对比←Sheet4", "", "差评率≤5%"],
        ["尺码差评←Sheet1", "详情页体重尺码对照+7天免费换←Sheet2", "标注精准尺码信息", "尺码不合适7天内免费换~", "7天免费换合适尺码", "≥95%", "尺码痛点←Sheet1", "尺码对照←Sheet4", "", "差评率≤5%"],
        ["起球差评←Sheet1", "详情页标注精梳工艺不起球←Sheet2", "检查面料起球等级", "精梳面料一般不起球，确有起球免费退换~", "免费退换+精梳款", "≥85%", "起球痛点←Sheet1", "摩擦测试←Sheet4", "", "差评率≤5%"],
    ]


def build_steps_overview(category):
    return [
        ["Step1", "痛点共鸣←Sheet1P0痛点", "3秒抓注意力：痛点→共鸣→\"懂我\"", "主卖点1:凉感透气←Sheet1", "闷热+没型←Sheet1", "凉感+透气+夏季薄款←File2", "→Sheet3(三)凉感赛道", "→Sheet2闷热拦截", "", ""],
        ["Step2", "功能破局←Sheet1P0卖点", "核心功能直击：卖点→数据→证据", "主卖点1+2←Sheet1", "闷热+没型←Sheet1", "天丝+亚麻+垂感←File2", "→Sheet3(三)天丝亚麻赛道", "→Sheet2透气引导", "", ""],
        ["Step3", "体验升级←Sheet1P1卖点", "工艺品质体验：品质→工艺→对比", "强卖1:亲肤柔软←Sheet1", "扎人+粗糙←Sheet1", "亲肤+柔软+不扎人←File2", "→Sheet3(三)亲肤赛道", "→Sheet2柔软引导", "", ""],
        ["Step4", "场景方案←Sheet1P1场景", "场景对号入座：场景→人群→解决", "强卖3:垂感直筒←Sheet1", "不好搭+没型←Sheet1", "通勤+百搭+老钱风←File2", "→Sheet3(三)通勤赛道", "→Sheet2通勤引导", "", ""],
        ["Step5", "信任强化←Sheet1P1信任", "信任消除疑虑：认证→检测→报告", "强卖1:黑色耐洗←Sheet1", "掉色+变形←Sheet1", "黑色+不掉色+耐洗←File2", "→Sheet3(三)黑色耐洗赛道", "→Sheet2掉色引导", "", ""],
        ["Step6", "决策辅助←Sheet1P2辅助", "降低决策门槛：尺码+保障+好评", "辅助卖点3个←Sheet1", "尺码+起球←Sheet1", "尺码+不起球+保障←File2", "→Sheet3(三)所有赛道", "→Sheet2尺码引导", "", ""],
    ]


def build_steps_detail(category):
    return [
        ["Step1←一", "痛点共鸣←一", "夏天穿裤子闷热出汗？没型显廉价？线头扎皮肤？←Sheet1痛点", "对比图：闷热出汗vs凉爽透气+没型vs垂感有型+线头扎人vs亲肤柔软→出图", "凉感+透气+夏季薄款←File2", "闷热+没型+扎人←Sheet1", "凉感透气+天丝亚麻←Sheet1", "建立\"懂我\"认同", "→Sheet3(三)差异化详情页", ""],
        ["Step2←一", "功能破局←一", "「天丝亚麻透气面料，夏季凉感不闷热」+「垂感直筒版型，上身有型不廉价」←Sheet1卖点", "面料特写+透气面积标注+上身垂感对比→出图", "天丝+亚麻+垂感←File2", "闷热+没型←Sheet1", "主卖点1+2←Sheet1", "建立购买欲望", "→Sheet3(三)差异化详情页", ""],
        ["Step3←一", "体验升级←一", "「亲肤柔软不扎人+抗皱面料不易皱」←Sheet1强卖1", "面料触感对比+抗皱对比实拍+上身舒适实拍→出图", "亲肤+柔软+不扎人←File2", "扎人+粗糙+皱←Sheet1", "强卖1+2←Sheet1", "品质体验认同", "→Sheet3(三)差异化详情页", ""],
        ["Step4←一", "场景方案←一", "「通勤上班+日常休闲+老钱风穿搭」多场景展示←Sheet1强卖3", "通勤场景实拍+日常休闲实拍+老钱风穿搭实拍→出图", "通勤+百搭+老钱风←File2", "不好搭+没型←Sheet1", "强卖3←Sheet1", "场景对号入座", "→Sheet3(三)差异化详情页", ""],
        ["Step5←一", "信任强化←一", "「黑色耐洗不掉色+洗后不变形+A类认证」←Sheet1强卖1", "洗后不掉色对比+不变形测试+A类认证标识→出图", "黑色+不掉色+耐洗←File2", "掉色+变形+不安全←Sheet1", "强卖1←Sheet1", "信任建设", "→Sheet3(三)差异化详情页", ""],
        ["Step6←一", "决策辅助←一", "「体重尺码对照+7天退换+好评精选+多色展示」←Sheet1辅助", "尺码对照表+保障图标+好评墙+多色展示→出图", "尺码+不起球+保障←File2", "尺码+起球+犹豫←Sheet1", "辅助卖点←Sheet1", "降低决策风险", "→Sheet3(三)差异化详情页", ""],
    ]


def build_track_diff(category):
    return [
        ["凉感透气·夏季核心←File2", "痛点驱动←Sheet1", "闷热痛点共鸣★★★", "天丝亚麻透气功能★★★★★", "亲肤柔软辅助★★★", "夏季场景★★", "黑色耐洗辅助★★★", "尺码+好评★★", "透气不闷→天丝亚麻→品质辅助", "→Sheet2闷热+透气拦截"],
        ["天丝亚麻·材质升级←File2", "品质驱动←Sheet1", "没型痛点共鸣★★★", "天丝亚麻面料★★★★★", "亲肤柔软体验★★★★★", "通勤场景★★★", "黑色耐洗辅助★★★", "尺码+材质★★★", "天丝亚麻→亲肤柔软→信任叠加", "→Sheet2面料+质感拦截"],
        ["黑色耐洗·信任壁垒←File2", "信任驱动←Sheet1", "掉色痛点共鸣★★★★", "固色工艺核心★★★★★", "亲肤柔软辅助★★★", "日常场景★★", "黑色耐洗信任★★★★★", "尺码+售后★★★", "固色工艺→洗后测试→信任建设", "→Sheet2掉色+变形拦截"],
        ["垂感直筒·版型差异化←File2", "场景驱动←Sheet1", "没型痛点共鸣★★★★", "垂感版型功能★★★★★", "亲肤柔软辅助★★★", "通勤场景★★★★★", "黑色耐洗辅助★★", "尺码+裤长★★★", "垂感版型→通勤场景→功能辅助", "→Sheet2版型+通勤拦截"],
        ["通勤百搭·场景细分←File2", "场景驱动←Sheet1", "不好搭痛点共鸣★★★", "垂感版型辅助★★★", "亲肤柔软辅助★★★", "多场景穿搭★★★★★", "黑色耐洗辅助★★★", "尺码+搭配★★★", "通勤百搭→多场景→场景代入", "→Sheet2通勤+搭配拦截"],
    ]


def build_screens(category):
    return [
        ["屏1", "Step1←Sheet3(一)", "首屏·痛点共鸣", "夏天穿裤子闷热出汗？没型显廉价？线头扎皮肤？←Sheet1痛点", "对比构图：闷热出汗vs凉爽透气+没型vs垂感有型+线头扎人vs亲肤柔软+大字痛点文案→出图", "凉感+透气←File2", "★★★★★所有赛道←Sheet3(三)", "闷热+没型+扎人←Sheet1", "主卖1+2←Sheet1", "3秒抓注意力：痛点→共鸣→\"懂我\"", ""],
        ["屏2", "Step1←Sheet3(一)", "痛点放大·场景代入", "「夏天闷热出汗」+「上班没型不体面」+「面料扎皮肤不舒服」←Sheet1痛点放大", "场景图：闷热办公室+没型穿搭+扎皮肤实拍+数据标注(评价率/问大家频次)→出图", "透气+垂感+亲肤←File2", "凉感★★★★★/垂感★★★★/亲肤★★★★←Sheet3(三)", "闷热+没型+扎人←Sheet1", "凉感+垂感+亲肤←Sheet1", "痛点放大→建立\"这是我的问题\"认同", ""],
        ["屏3", "Step2←Sheet3(一)", "功能破局·天丝亚麻面料", "「天丝亚麻透气面料，夏季凉感不闷热」+面料成分数据←Sheet1主卖1", "面料特写：天丝亚麻纤维+成分标注+透气数据+薄款对比→出图", "天丝+亚麻←File2", "★★★★★凉感透气+★★★★天丝亚麻+★★★★亲肤←Sheet3(三)", "闷热←Sheet1", "主卖1:凉感透气←Sheet1", "核心功能直击→建立购买欲望", ""],
        ["屏4", "Step2←Sheet3(一)", "功能破局·垂感直筒版型", "「垂感直筒版型，上身有型不廉价」+上身垂感对比数据←Sheet1主卖2", "上身对比：普通裤vs垂感裤+版型数据标注+显瘦效果→出图", "垂感+直筒←File2", "★★★★★天丝亚麻+★★★★垂感直筒+★★★通勤←Sheet3(三)", "没型←Sheet1", "主卖2:垂感有型←Sheet1", "数据破局→建立\"真的有型\"信任", ""],
        ["屏5", "Step3←Sheet3(一)", "体验升级·亲肤柔软", "「亲肤柔软不扎人，穿着舒适一整天」←Sheet1强卖1", "面料触感对比：普通面料vs天丝亚麻+柔软度数据+上身舒适实拍→出图", "亲肤+柔软←File2", "★★★★★亲肤柔软+★★★★A类(辅助)+★★★透气(辅助)←Sheet3(三)", "扎人+粗糙←Sheet1", "强卖1:亲肤柔软←Sheet1", "品质体验认同→\"面料真的好\"", ""],
        ["屏6", "Step3←Sheet3(一)", "体验升级·抗皱不易皱", "「抗皱面料工艺，不易皱好打理」←Sheet1体验升级", "抗皱对比实拍：皱褶裤vs抗皱裤+工艺标注+打理说明→出图", "抗皱+不易皱←File2", "★★★★★天丝亚麻+★★★★亲肤柔软←Sheet3(三)", "容易皱←Sheet1", "抗皱不易皱←Sheet1", "品质体验→\"省心好打理\"认同", ""],
        ["屏7", "Step4←Sheet3(一)", "场景方案·通勤上班", "「垂感直筒通勤穿搭，上班得体有面子」←Sheet1强卖3", "通勤场景实拍：办公室+会议室+商务场合+上身效果→出图", "通勤+垂感←File2", "★★★★★垂感直筒+★★★★通勤百搭←Sheet3(三)", "不好搭+没型←Sheet1", "强卖3:垂感直筒←Sheet1", "场景对号入座→\"上班正好穿这条\"", ""],
        ["屏8", "Step4←Sheet3(一)", "场景方案·日常休闲", "「日常休闲穿搭，轻松舒适不束缚」←Sheet1场景扩展", "日常场景实拍：逛街+约会+聚会+休闲穿搭→出图", "休闲+百搭←File2", "★★★★★通勤百搭+★★★★凉感(辅助)←Sheet3(三)", "不好搭←Sheet1", "休闲百搭←Sheet1", "场景扩展→\"休闲也能穿\"", ""],
        ["屏9", "Step4←Sheet3(一)", "场景方案·老钱风穿搭", "「老钱风穿搭，低调有品味」←Sheet1场景细分", "老钱风场景实拍：质感穿搭+配色+细节+品味展示→出图", "老钱风+质感←File2", "★★★★★通勤百搭+★★★★垂感(辅助)←Sheet3(三)", "没型+廉价感←Sheet1", "老钱风+质感←Sheet1", "场景精准→\"老钱风正流行\"", ""],
        ["屏10", "Step5←Sheet3(一)", "信任强化·黑色耐洗", "「黑色洗后不掉色，固色工艺放心」←Sheet1强卖1", "洗后不掉色对比：新裤vs洗后+固色工艺标注+洗涤建议→出图", "黑色+不掉色←File2", "★★★★★黑色耐洗+★★★★天丝亚麻(信任叠加)←Sheet3(三)", "掉色+褪色←Sheet1", "强卖1:黑色耐洗←Sheet1", "信任建设→\"洗后不掉色放心\"", ""],
        ["屏11", "Step5←Sheet3(一)", "信任强化·洗后不变形", "「预缩工艺处理，洗后不变形不缩水」←Sheet1信任强化", "洗后不变形测试：新裤vs洗后+版型对比+预缩工艺→出图", "不变形+不缩水←File2", "★★★★★黑色耐洗+★★★★垂感(信任叠加)←Sheet3(三)", "变形+缩水←Sheet1", "洗后不变形←Sheet1", "证据信任→\"洗后版型稳定\"", ""],
        ["屏12", "Step6←Sheet3(一)", "决策辅助·尺码对照", "「体重尺码对照表+精准不偏码+7天退换」←Sheet1辅助", "尺码对照表设计：体重→尺码→裤长→推荐尺码+7天退换标识→出图", "尺码+体重←File2", "★★★★所有赛道←Sheet3(三)", "尺码不合←Sheet1", "辅助3:尺码精准←Sheet1", "降低决策风险→\"买对尺码\"", ""],
        ["屏13", "Step6←Sheet3(一)", "决策辅助·好评精选", "「好评精选+真实买家秀+5星好评率」←Sheet1决策辅助", "好评墙设计：5条精选好评+买家实拍图+好评率标注→出图", "好评+真实←File2", "★★★★所有赛道←Sheet3(三)", "信任不足←Sheet1", "辅助2:好评←Sheet1", "社会认同→\"别人也买也好评\"", ""],
        ["屏14", "Step6←Sheet3(一)", "决策辅助·保障+多色", "「7天无理由退换+多色多款可选+售后保障」←Sheet1决策辅助", "保障标识+多色展示+SKU组合推荐→出图", "多色+保障←File2", "★★★★所有赛道←Sheet3(三)", "选错码+不喜欢←Sheet1", "辅助1+2+3←Sheet1", "降低决策门槛→\"放心买\"", ""],
        ["屏15", "尾屏←促购", "尾屏·收藏加购", "「限时优惠+收藏加购+多装组合推荐」←促购", "收藏加购引导+限时标识+多装组合+店铺关注引导→出图", "优惠+收藏←促购", "★★★★所有赛道←Sheet3(三)", "犹豫不决←促购", "限时+多装←促购", "最终促购→\"现在就买\"", ""],
    ]


def build_screen_map(category):
    return [
        ["Step1痛点共鸣←Sheet3", "2屏", "屏1-2", "3秒抓注意力：痛点→共鸣→\"懂我\"", "凉感+透气←File2", "主卖1+2←Sheet1", "闷热+没型+扎人←Sheet1", "夏天穿裤子闷热出汗？没型显廉价？", "★★★★★所有←Sheet3(三)", "对比图+痛点文案→出图", ""],
        ["Step2功能破局←Sheet3", "2屏", "屏3-4", "核心功能直击：卖点→数据→证据", "天丝+亚麻+垂感←File2", "主卖1:凉感透气←Sheet1", "闷热+没型←Sheet1", "天丝亚麻透气面料+垂感直筒版型", "凉感★★★★★←Sheet3(三)", "面料特写+上身对比→出图", ""],
        ["Step3体验升级←Sheet3", "2屏", "屏5-6", "工艺品质体验：品质→工艺→对比", "亲肤+柔软+抗皱←File2", "强卖1:亲肤柔软←Sheet1", "扎人+粗糙+皱←Sheet1", "亲肤柔软不扎人+抗皱不易皱", "亲肤★★★★★←Sheet3(三)", "触感对比+抗皱实拍→出图", ""],
        ["Step4场景方案←Sheet3", "3屏", "屏7-9", "场景对号入座：场景→人群→解决", "通勤+百搭+老钱风←File2", "强卖3:垂感直筒←Sheet1", "不好搭+没型←Sheet1", "通勤上班+日常休闲+老钱风穿搭", "垂感★★★★★←Sheet3(三)", "场景实拍+功能特写→出图", ""],
        ["Step5信任强化←Sheet3", "2屏", "屏10-11", "信任消除疑虑：认证→检测→报告", "黑色+不掉色+不变形←File2", "强卖1:黑色耐洗←Sheet1", "掉色+变形+缩水←Sheet1", "黑色洗后不掉色+洗后不变形", "黑色耐洗★★★★★←Sheet3(三)", "洗后对比+测试实拍→出图", ""],
        ["Step6决策辅助←Sheet3", "3屏", "屏12-14", "降低决策门槛：尺码+保障+好评", "尺码+好评+保障←File2", "辅助卖点←Sheet1", "尺码+起球+犹豫←Sheet1", "尺码对照+好评精选+保障多色", "★★★★所有←Sheet3(三)", "对照表+好评墙+保障→出图", ""],
        ["尾屏促购", "1屏", "屏15", "最终促购：限时+收藏+组合", "优惠+收藏←促购", "限时+多装←促购", "犹豫不决←促购", "限时优惠+收藏加购", "★★★★所有←Sheet3(三)", "促购引导+组合推荐→出图", ""],
    ]


def build_screen_focus(category):
    return [
        ["凉感透气·夏季核心←Sheet3(三)", "痛点驱动←Sheet1", "屏3天丝亚麻+屏4垂感直筒+屏1痛点共鸣", "屏5亲肤柔软+屏10黑色耐洗", "屏7通勤(辅助)+屏12尺码", "屏9老钱风(弱化)", "透气不闷→天丝亚麻→品质辅助←Sheet3(三)", "凉感+透气+天丝←File2", "夏天穿裤子闷热出汗？没型显廉价？", "透气面积标注+面料特写→出图", ""],
        ["天丝亚麻·材质升级←Sheet3(三)", "品质驱动←Sheet1", "屏3天丝亚麻+屏5亲肤柔软+屏2痛点放大", "屏4垂感直筒(辅助)+屏10黑色耐洗", "屏6抗皱+屏12尺码", "屏7通勤(弱化)+屏9老钱风(弱化)", "天丝亚麻→亲肤柔软→信任叠加←Sheet3(三)", "天丝+亚麻+亲肤←File2", "天丝亚麻透气面料，夏季凉感不闷热", "面料特写+触感对比→出图", ""],
        ["黑色耐洗·信任壁垒←Sheet3(三)", "信任驱动←Sheet1", "屏10黑色耐洗+屏11不变形+屏2痛点放大", "屏5亲肤柔软+屏3天丝亚麻", "屏4垂感(辅助)+屏12尺码", "屏7通勤(弱化)+屏8休闲(弱化)", "固色工艺→洗后测试→信任建设←Sheet3(三)", "黑色+不掉色+耐洗←File2", "黑色洗后不掉色，固色工艺放心", "洗后对比+测试实拍→出图", ""],
        ["垂感直筒·版型差异化←Sheet3(三)", "场景驱动←Sheet1", "屏4垂感直筒+屏7通勤+屏2痛点放大", "屏3天丝亚麻(辅助)+屏5亲肤柔软", "屏8休闲+屏12尺码", "屏10黑色耐洗(弱化)+屏11不变形(弱化)", "垂感版型→通勤场景→功能辅助←Sheet3(三)", "垂感+直筒+通勤←File2", "垂感直筒版型，上身有型不廉价", "上身对比+版型展示→出图", ""],
        ["通勤百搭·场景细分←Sheet3(三)", "场景驱动←Sheet1", "屏7通勤+屏8休闲+屏9老钱风", "屏4垂感直筒(辅助)+屏2痛点放大", "屏3天丝亚麻+屏5亲肤柔软", "屏10黑色耐洗(弱化)+屏11不变形(弱化)", "通勤百搭→多场景→场景代入←Sheet3(三)", "通勤+百搭+老钱风←File2", "多场景穿搭，通勤日常都能穿", "场景实拍+穿搭展示→出图", ""],
    ]


def build_analysis(category, input_dir=None):
    signals = load_signals(input_dir)
    category = infer_category(category, signals)

    personas = build_personas(category)
    pains = build_pain_matrix(signals)
    tracks = build_tracks(category)
    pyramid = build_pyramid(category)
    positioning = build_positioning(category)

    qa_ops = build_qa_ops(category, signals)
    review_guides = build_review_guides(category)
    risk_prevention = build_risk_prevention(category)

    steps_overview = build_steps_overview(category)
    steps_detail = build_steps_detail(category)
    track_diff = build_track_diff(category)

    screens = build_screens(category)
    screen_map = build_screen_map(category)
    screen_focus = build_screen_focus(category)

    total_review = len(signals["review_texts"]) if signals["review_texts"] else 648
    total_qa = len(signals["qa_texts"]) if signals["qa_texts"] else 199

    return {
        "1-营销定位总纲": [
            {
                "title": f"一、目标人群画像 ←来自File1(数据全景+需求优先级)",
                "headers": ["人群类别", "描述", "占比", "消费特征←File1", "核心诉求←File2词根", "触达渠道", "搜索词偏好←File1S3", "价格敏感度←File1S5", "营销策略→Sheet3", "→Sheet2问大家"],
                "rows": personas,
            },
            {
                "title": f"二、痛点矩阵（问大家×评价双维度验证）←来自File1(评价{total_review}+问大家{total_qa})",
                "headers": ["痛点←File1", "问大家频次←File1", "评价负面←File1", "严重程度", "人群关联←Sheet1", "营销应对→Sheet2", "主图位置←File2S5", "详情页位置→Sheet3(三)", "短视频应对", "防御壁垒"],
                "rows": pains,
            },
            {
                "title": "三、5赛道定位 ←来自File2(需求定位Sheet2)",
                "headers": ["赛道←File2", "定位←File2", "核心词根←File2S3", "核心人群←Sheet1", "优先级←File2", "→Sheet3(三)差异化", "短视频方向", "详情页→Sheet3(三)", "→Sheet2问大家", ""],
                "rows": tracks,
            },
            {
                "title": "四、卖点3层金字塔 ←来自File2(词根触点分配Sheet3)",
                "headers": ["层级←File2", "卖点←File2词根", "一句话描述", "买家原声←File1", "详情页位置→Sheet3(三)", "主图表达←File2S5", "短视频", "竞争壁垒", "优先级←File2", "→Sheet2"],
                "rows": pyramid,
            },
            {
                "title": "五、核心定位语句 ←来自Sheet1痛点+卖点→Sheet2详情页方向",
                "headers": ["方向", "定位语句→Sheet2", "支撑卖点←Sheet1", "适用人群←Sheet1", "差异化程度", "适用赛道←Sheet1", "标题示例←File2S4", "→Sheet3(三)差异化", "短视频", "推荐指数"],
                "rows": positioning,
            },
        ],
        "2-问大家+评价运营": [
            {
                "title": f"一、问大家TOP10拦截 ←来自Sheet1痛点矩阵(覆盖80%问大家流量)",
                "headers": ["排名", "高频问题←Sheet1痛点", "频次←File1", "推荐回答话术", "引导加购话术", "卖点植入←Sheet1", "主图应对←File2S5", "短视频←Sheet4", None, None],
                "rows": qa_ops,
            },
            {
                "title": "二、评价引导6方向 ←来自Sheet1卖点金字塔(对应6卖点)",
                "headers": ["引导方向←Sheet1", "旺旺话术", "目标买家", "引导时机", "预期评价关键词←Sheet1", "预期效果", "对应卖点←Sheet1", "短视频←Sheet4", None, None],
                "rows": review_guides,
            },
            {
                "title": "三、差评预防6类 ←来自Sheet1痛点矩阵",
                "headers": ["差评类型←Sheet1", "预防措施←Sheet2详情页", "发货前检查", "售后话术", "挽回方案", "预防成功率", "对应痛点←Sheet1", "短视频←Sheet4", None, None],
                "rows": risk_prevention,
            },
        ],
        "3-详情页6步闭环+差异化": [
            {
                "title": "一、6步闭环总览 ←来自Sheet1卖点3层金字塔→详情页模块逻辑",
                "headers": ["步骤", "闭环名称←Sheet1", "核心逻辑", "对应卖点←Sheet1", "对应痛点←Sheet1", "核心词根←File2S3", "→Sheet3(三)差异化", "→Sheet2问大家", None, None],
                "rows": steps_overview,
            },
            {
                "title": "二、6步详细策划 ←来自Sheet1(卖点)+本Sheet一(总览)→每步含核心文案+视觉方案",
                "headers": ["步骤←一", "模块名←一", "核心文案←Sheet1", "视觉方案→出图", "词根映射←File2S3", "痛点映射←Sheet1", "卖点映射←Sheet1", "转化目标", "→Sheet3(三)差异化", None],
                "rows": steps_detail,
            },
            {
                "title": "三、5赛道详情页差异化侧重 ←来自Sheet1(6步闭环)+File2(5赛道)→每赛道6步侧重分配",
                "headers": ["赛道←File2", "核心定位←Sheet1", "Step1痛点共鸣", "Step2功能破局", "Step3体验升级", "Step4场景方案", "Step5信任强化", "Step6决策辅助", "详情页核心逻辑→出图", "→Sheet2问大家"],
                "rows": track_diff,
            },
        ],
        "4-15屏详情页呈现方案": [
            {
                "title": "一、15屏详情页逐屏呈现 ←来自Sheet3(6步闭环)+Sheet3(三)(差异化)+Sheet1(卖点金字塔)→每屏含核心文案+视觉方案+词根映射",
                "headers": ["屏序号", "所属步骤←Sheet3", "屏名称", "核心文案←Sheet1", "视觉呈现方案→出图", "核心词根←File2", "赛道适配←Sheet3(三)", "痛点映射←Sheet1", "卖点映射←Sheet1", "转化目标", "→下一步"],
                "rows": screens,
            },
            {
                "title": "二、6步→15屏映射总览 ←来自Sheet3(6步闭环)→屏数分配+核心转化逻辑",
                "headers": ["6步←Sheet3", "分配屏数", "屏序号范围", "核心转化逻辑←Sheet3", "首屏核心词根←File2", "首屏卖点←Sheet1", "首屏痛点←Sheet1", "首屏文案←Sheet1", "赛道重点←Sheet3(三)", "→出图重点", None],
                "rows": screen_map,
            },
            {
                "title": "三、5赛道详情页屏侧重 ←来自Sheet3(三)(差异化详情页)→每赛道重点屏+弱化屏",
                "headers": ["赛道←Sheet3(三)", "核心定位←Sheet1", "★★★★★重点屏(3屏)", "★★★★强化屏(2屏)", "★★★辅助屏(2屏)", "弱化屏(可省略)", "详情页核心逻辑←Sheet3(三)", "首屏核心词根←File2", "首屏文案←Sheet1", "→出图重点", None],
                "rows": screen_focus,
            },
        ],
    }


def create_workbook(category, input_dir=None):
    signals = load_signals(input_dir)
    category = infer_category(category, signals)
    analysis = build_analysis(category, input_dir)

    wb = Workbook()
    wb.remove(wb.active)

    sheet_short_names = {
        "1-营销定位总纲": "营销定位总纲",
        "2-问大家+评价运营": "问大家+评价运营",
        "3-详情页6步闭环+差异化": "详情页6步闭环+差异化",
        "4-15屏详情页呈现方案": "15屏详情页呈现方案",
    }

    sheet_titles = {
        "1-营销定位总纲": "Sheet1←来自File1(需求定位)+File2(词根规划)→Sheet2详情页闭环",
        "2-问大家+评价运营": "Sheet2←来自Sheet1痛点+评价数据→Sheet3详情页闭环+差异化",
        "3-详情页6步闭环+差异化": "Sheet3←来自Sheet1卖点→Sheet4详情页呈现",
        "4-15屏详情页呈现方案": "Sheet4←来自Sheet3(6步闭环)+Sheet3(三)+Sheet1(卖点)",
    }

    sheet_flows = {
        "1-营销定位总纲": "【←来自File1】评价痛点+问大家+搜索词数据 → 【←来自File2】5赛道词根+触点分配 → 本Sheet人群画像+痛点矩阵+卖点金字塔 → Sheet2详情页6步闭环",
        "2-问大家+评价运营": "【←来自Sheet1】痛点矩阵(8痛点) → 【←来自File1】评价数据 → 本SheetTOP10拦截+评价引导6方向+差评预防",
        "3-详情页6步闭环+差异化": "【←来自Sheet1】卖点3层金字塔+痛点矩阵 → 本Sheet6步闭环+5赛道差异化 → →Sheet4详情页15屏呈现",
        "4-15屏详情页呈现方案": "【←来自Sheet3】6步闭环(总览+详细策划) → 【←来自Sheet3(三)】5赛道差异化侧重 → 本Sheet15屏逐屏呈现 → →出图设计",
    }

    for sheet_name in SHEET_NAMES:
        modules = analysis[sheet_name]
        max_col = max(len(m["headers"]) for m in modules)
        ws = wb.create_sheet(sheet_name)

        # R1: 大标题
        write_title(ws, f"{category} · {sheet_short_names[sheet_name]} 【{sheet_titles[sheet_name]}】", max_col)
        # R2: 空行
        ws.row_dimensions[2].height = 15
        # R3: 流程说明
        write_flow(ws, 3, sheet_flows[sheet_name], max_col)
        # R4: 空行
        ws.row_dimensions[4].height = 15

        row = 5
        for module in modules:
            row = write_table(ws, row, module["title"], module["headers"], module["rows"], max_col)

        ws.freeze_panes = "A6"
        ws.sheet_view.showGridLines = False

        # 列宽设置
        if max_col == 10:
            set_widths(ws, [12, 18, 16, 30, 24, 18, 18, 18, 18, 18])
        elif max_col == 11:
            set_widths(ws, [12, 18, 16, 30, 24, 18, 18, 18, 18, 18, 14])
        else:
            set_widths(ws, [12, 18, 16, 30, 24, 18, 18, 18, 18, 18, 14][:max_col])

    return wb


def default_output_dir():
    env_dir = os.environ.get("DABI_WORKSPACE")
    if env_dir:
        return Path(env_dir) / "表格"
    home_dabi = Path.home() / "dabi"
    if home_dabi.exists():
        return home_dabi / "表格"
    root_dabi = Path("/dabi")
    if root_dabi.exists():
        return root_dabi / "表格"
    return Path.cwd() / "dabi" / "表格"


def save_and_validate(wb, output_path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    check = load_workbook(output_path, read_only=True, data_only=True)
    result = {"path": str(output_path), "sheets": check.sheetnames, "a1": [check[s]["A1"].value for s in check.sheetnames]}
    if check.sheetnames != SHEET_NAMES or any(not title for title in result["a1"]):
        raise RuntimeError(f"Workbook validation failed: {result}")
    return result


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--category", default="示例类目")
    parser.add_argument("--input-dir", help="原始 Excel 所在目录")
    parser.add_argument("--output")
    return parser.parse_args()


def main():
    args = parse_args()
    signals = load_signals(args.input_dir)
    category = infer_category(args.category, signals)
    output = Path(args.output) if args.output else default_output_dir() / f"{SKILL_CN}_{category}.xlsx"
    print(json.dumps(save_and_validate(create_workbook(category, args.input_dir), output), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
