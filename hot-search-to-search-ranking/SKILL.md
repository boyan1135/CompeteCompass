---
name: hot-search-to-search-ranking
description: 将“热搜榜-搜索词-明细数据”Excel转换为18列标准“搜索排行”Excel，自动解析中文人数区间、按原排名在同区间内均匀估算数值、识别搜索词的品类/属性/人群/功能/场景/风格/品牌/定制词根并给命中标签标色，同时计算点击率与支付指标。用于用户提供含搜索词、搜索人数、点击人数和成交转化率的 `.xlsx` 热搜榜明细，并要求生成带词根命中颜色的搜索排行表或可供后续类目分析使用的标准数据表时。
---

# 热搜榜明细转搜索排行

## 目标

把热搜榜明细工作簿转换为18列搜索排行工作簿。保持原始行序，保留所有有效搜索词，不修改输入文件，不虚构报表属性。

## 工作流

1. 读取 [references/field-rules.md](references/field-rules.md) 与 [references/root-labeling-rules.md](references/root-labeling-rules.md)，按其中的字段、区间、词根和异常规则执行。
2. 确认输入为独立 `.xlsx` 文件，并包含 `搜索词`、`搜索人数`、`点击人数`、`成交转化率`。
3. 读取全部有效搜索词，识别真实品类，按词根规范自动建立当前任务的 `root-map.json`。不要要求用户提供词根表。
4. 检查词根映射至少覆盖当前类目的主要品类词，并补充高频人群、属性、功能、场景、风格、品牌和定制词；允许同一词根进入多个类别。
5. 调用工作区依赖加载器，取得绑定的 Node.js 和 `node_modules` 路径。不得安装依赖或改用其他 Excel 写入库。
6. 新建任务专用临时目录，把 [scripts/convert_hot_search_to_ranking.mjs](scripts/convert_hot_search_to_ranking.mjs) 复制到该目录，并在临时目录创建指向依赖加载器所返回 `node_modules` 的连接。
7. 把 [assets/search-ranking-template.xlsx](assets/search-ranking-template.xlsx) 作为 `--template` 参数传入，并把自动生成的词根映射作为 `--root-map` 参数传入：

```text
node convert_hot_search_to_ranking.mjs --input <源文件.xlsx> --output <结果.xlsx> --template <skill目录>/assets/search-ranking-template.xlsx --root-map <临时目录>/root-map.json
```

8. 默认把结果保存到 `outputs/<任务唯一标识>/<源文件名>_搜索排行.xlsx`。不得覆盖输入文件。
9. 重新导入结果，检查 `A1:R<末行>` 的值和公式；扫描 `#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A`。
10. 检查 C:J：命中标签使用 `#FAE59F`，未命中标签保持白色，多类别词必须同时出现多处颜色；禁止整列默认标色。
11. 渲染工作表或前25行进行视觉检查，确认表头、列宽、词根命中颜色、千分位和百分比格式清晰可读。
12. 只交付最终 `.xlsx` 文件，并简要报告输入行数、输出行数、各类别命中数和异常情况。

## 执行约束

- 使用绑定运行时中的 `@oai/artifact-tool` 处理和写入工作簿。
- 保留输入行顺序；不要按估算值重新排序。
- 把同一数值区间视为一个分配组；排名越靠前，估算值越接近上限。
- 保持 C:J 标签文字固定，只改变实际命中标签的背景色；不要把词根文本写入单元格。
- 无词根命中的搜索词保持全部标签白色，不要强制归为品类。
- 保留“报表属性”列但保持为空。
- 忽略“成交金额”和“快车参考价”，不要据此扩展指标。
- 遇到无法识别的必要区间时，报告源行号和字段名并停止生成错误结果。
- 遇到空白或 `--` 成交转化率时，把预估支付转化率和支付人数留空。

## 脚本命令

运行解析算法自检：

```text
node convert_hot_search_to_ranking.mjs --self-test
```

仅在维护模板时重新生成空白模板：

```text
node convert_hot_search_to_ranking.mjs --create-template <search-ranking-template.xlsx>
```

## 资源

- `scripts/convert_hot_search_to_ranking.mjs`：确定性转换、公式写入、格式设置与错误报告。
- `references/field-rules.md`：输入输出字段、计算规则、标签颜色和边界条件。
- `references/root-labeling-rules.md`：自动建立当前类目词根映射的分类标准与 JSON 结构。
- `assets/search-ranking-template.xlsx`：不含业务数据和报表属性 JSON 的标准空白模板。
