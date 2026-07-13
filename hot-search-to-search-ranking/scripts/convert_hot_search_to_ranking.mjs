import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const OUTPUT_HEADERS = [
  "排名",
  "搜索词",
  "品类需求",
  "属性需求",
  "人群需求",
  "功能需求",
  "场景需求",
  "风格需求",
  "品牌需求",
  "定制需求",
  "预估搜索人气",
  "点击人数",
  "搜索人气",
  "点击率",
  "支付人数",
  "预估支付转化率",
  "支付转化率",
  "报表属性",
];

const REQUIRED_INPUT_HEADERS = ["搜索词", "搜索人数", "点击人数", "成交转化率"];
const OPTIONAL_INPUT_HEADERS = ["点击率", "成交金额", "快车参考价"];
const FIXED_DEMANDS = ["品类", "属性", "人群", "功能", "场景", "风格", "品牌", "定制"];
const HIT_FILL_COLOR = "#FAE59F";

const DEFAULT_ROOT_MAP = {
  品类: ["足球", "篮球", "排球", "匹克球", "实心球", "球衣", "球鞋", "球门", "球网", "球星卡", "纪念品", "护膝", "护肘", "髌骨带"],
  属性: ["标准", "专业", "正版", "正品", "比赛用", "训练用"],
  人群: ["儿童", "幼儿", "宝宝", "男士", "女士", "男生", "女生", "成人", "青少年", "学生"],
  功能: ["静音", "防滑", "防摔", "耐磨", "保护", "支撑", "减震", "训练", "便携"],
  场景: ["世界杯", "联赛", "比赛", "训练", "中考", "健身", "户外", "室内", "校园", "幼儿园", "苏超", "东北超", "欧冠", "英超", "西甲"],
  风格: ["纪念品", "纪念款", "球星款", "复古", "潮流", "简约", "周边", "同款"],
  品牌: ["阿迪达斯", "adidas", "耐克", "nike", "李宁", "迪卡侬", "世达", "卡尔美", "三重浪", "摩腾", "魔腾", "匹克", "彪马", "puma", "安踏", "keep"],
  定制: ["定制", "定做", "印字", "印logo", "logo", "队徽", "团队定制", "专属"],
};

const scriptDir = path.dirname(fileURLToPath(import.meta.url));
const defaultTemplatePath = path.resolve(scriptDir, "..", "assets", "search-ranking-template.xlsx");

function parseArgs(argv) {
  const args = {};
  for (let i = 0; i < argv.length; i += 1) {
    const token = argv[i];
    if (!token.startsWith("--")) continue;
    const key = token.slice(2);
    const next = argv[i + 1];
    if (next && !next.startsWith("--")) {
      args[key] = next;
      i += 1;
    } else {
      args[key] = true;
    }
  }
  return args;
}

function normalizeHeader(value) {
  return String(value ?? "").replace(/[\s\u00A0]+/g, "").trim();
}

function normalizeRangeText(value) {
  if (value === null || value === undefined) return "";
  return String(value)
    .trim()
    .replace(/[\s\u00A0]+/g, "")
    .replace(/[～—–−至]/g, "~");
}

function normalizeRootMap(externalMap = null) {
  const normalized = Object.fromEntries(FIXED_DEMANDS.map((label) => [label, []]));
  const merge = (source) => {
    if (!source) return;
    for (const label of FIXED_DEMANDS) {
      const roots = source[label];
      if (roots === undefined) continue;
      if (!Array.isArray(roots)) throw new Error(`词根映射“${label}”必须是数组。`);
      normalized[label].push(...roots.map((root) => String(root ?? "").trim()).filter(Boolean));
    }
  };
  merge(DEFAULT_ROOT_MAP);
  merge(externalMap?.rootMap ?? externalMap);
  for (const label of FIXED_DEMANDS) {
    normalized[label] = [...new Set(normalized[label].map((root) => root.toLowerCase()))]
      .sort((a, b) => b.length - a.length || a.localeCompare(b, "zh-CN"));
  }
  return normalized;
}

async function loadRootMap(rootMapPath) {
  if (!rootMapPath) return normalizeRootMap();
  let parsed;
  try {
    parsed = JSON.parse(await fs.readFile(rootMapPath, "utf8"));
  } catch (error) {
    throw new Error(`无法读取词根映射 ${rootMapPath}：${error.message}`);
  }
  return normalizeRootMap(parsed);
}

function classifySearchTerm(searchTerm, rootMap) {
  const term = String(searchTerm ?? "").toLowerCase().replace(/[\s\u00A0]+/g, "");
  const hits = new Set();
  for (const label of FIXED_DEMANDS) {
    if (rootMap[label].some((root) => term.includes(root))) hits.add(label);
  }

  if (/\d+(?:\.\d+)?(?:号|码|厘米|cm|毫米|mm|寸|英寸)/i.test(term)) hits.add("属性");
  if (/\d+\s*(?:-|~|～|至)\s*\d+\s*岁/.test(term) || /\d+岁/.test(term)) hits.add("人群");
  return hits;
}

function unitMultiplier(unit) {
  if (unit === "亿") return 100_000_000;
  if (unit === "万") return 10_000;
  if (unit === "千") return 1_000;
  if (unit === "百") return 100;
  return 1;
}

function parseEndpoint(raw) {
  const cleaned = String(raw).replace(/,/g, "").trim();
  const match = cleaned.match(/^(-?\d+(?:\.\d+)?)(亿|万|千|百)?%?$/);
  if (!match) return null;
  return {
    rawNumber: Number(match[1]),
    unit: match[2] ?? "",
    multiplier: unitMultiplier(match[2] ?? ""),
  };
}

function parseRange(value, { percentage = false, allowMissing = false } = {}) {
  const display = normalizeRangeText(value);
  if (!display || display === "--" || display === "-") {
    if (allowMissing) return null;
    throw new Error(`区间为空或不可用：${String(value ?? "")}`);
  }

  const parts = display.split("~");
  if (parts.length > 2 || parts.some((part) => !part)) {
    throw new Error(`无法识别区间：${display}`);
  }

  const left = parseEndpoint(parts[0]);
  const right = parseEndpoint(parts.length === 2 ? parts[1] : parts[0]);
  if (!left || !right) throw new Error(`无法识别区间：${display}`);

  let lower = left.rawNumber * left.multiplier;
  let upper = right.rawNumber * right.multiplier;

  // 支持“8~10万”这类省略左侧单位的写法，同时避免把“8000~1万”误判为8000万。
  if (!left.unit && right.unit && left.rawNumber <= 100) {
    const inherited = left.rawNumber * right.multiplier;
    if (inherited <= upper) lower = inherited;
  }
  if (left.unit && !right.unit && right.rawNumber <= 100) {
    const inherited = right.rawNumber * left.multiplier;
    if (inherited >= lower) upper = inherited;
  }

  if (lower > upper) [lower, upper] = [upper, lower];
  if (percentage) {
    lower /= 100;
    upper /= 100;
  }

  return {
    lower,
    upper,
    display,
    key: `${lower}|${upper}`,
  };
}

function round(value, decimals = 8) {
  const factor = 10 ** decimals;
  return Math.round((value + Number.EPSILON) * factor) / factor;
}

function distributeByRange(records, rawKey, outputKey, inputRowKey) {
  const groups = new Map();
  const errors = [];

  for (const record of records) {
    try {
      const parsed = parseRange(record[rawKey]);
      record[`${outputKey}Range`] = parsed;
      if (!groups.has(parsed.key)) groups.set(parsed.key, []);
      groups.get(parsed.key).push(record);
    } catch (error) {
      errors.push(`第${record[inputRowKey]}行“${rawKey}”：${error.message}`);
    }
  }

  if (errors.length) {
    throw new Error(`发现无法转换的区间：\n${errors.slice(0, 20).join("\n")}${errors.length > 20 ? `\n另有${errors.length - 20}项` : ""}`);
  }

  for (const group of groups.values()) {
    const { lower, upper } = group[0][`${outputKey}Range`];
    const count = group.length;
    group.forEach((record, index) => {
      record[outputKey] = round(upper - ((index + 1) / (count + 1)) * (upper - lower));
    });
  }
}

function findInputSheet(workbook) {
  const candidates = [];
  for (const sheet of workbook.worksheets.items) {
    const used = sheet.getUsedRange(true);
    if (!used) continue;
    const values = used.values;
    if (!values?.length) continue;
    const headers = values[0].map(normalizeHeader);
    const missing = REQUIRED_INPUT_HEADERS.filter((header) => !headers.includes(header));
    if (!missing.length) return { sheet, values, headers };
    candidates.push(`${sheet.name}（缺少：${missing.join("、")}）`);
  }
  throw new Error(`未找到符合要求的数据工作表。${candidates.length ? `检查结果：${candidates.join("；")}` : "工作簿没有有效数据。"}`);
}

function rowsFromInput(values, headers) {
  const index = Object.fromEntries(headers.map((header, position) => [header, position]));
  const records = [];
  for (let rowIndex = 1; rowIndex < values.length; rowIndex += 1) {
    const row = values[rowIndex];
    const searchTerm = String(row[index["搜索词"]] ?? "").trim();
    if (!searchTerm) continue;
    records.push({
      inputRow: rowIndex + 1,
      searchTerm,
      搜索人数: row[index["搜索人数"]],
      点击人数: row[index["点击人数"]],
      成交转化率: row[index["成交转化率"]],
      sourceClickRate: index["点击率"] === undefined ? null : row[index["点击率"]],
    });
  }
  if (!records.length) throw new Error("输入工作表中没有有效搜索词数据。");
  return records;
}

function columnLetter(columnNumber) {
  let number = columnNumber;
  let result = "";
  while (number > 0) {
    number -= 1;
    result = String.fromCharCode(65 + (number % 26)) + result;
    number = Math.floor(number / 26);
  }
  return result;
}

function contiguousRuns(rows) {
  if (!rows.length) return [];
  const runs = [];
  let start = rows[0];
  let end = rows[0];
  for (let index = 1; index < rows.length; index += 1) {
    if (rows[index] === end + 1) {
      end = rows[index];
    } else {
      runs.push([start, end]);
      start = rows[index];
      end = rows[index];
    }
  }
  runs.push([start, end]);
  return runs;
}

function applyRootColors(sheet, records, rootMap, endRow) {
  sheet.getRange(`C2:J${endRow}`).format.fill = "#FFFFFF";
  const hitCounts = Object.fromEntries(FIXED_DEMANDS.map((label) => [label, 0]));
  let noHitCount = 0;
  const rowsByLabel = Object.fromEntries(FIXED_DEMANDS.map((label) => [label, []]));

  records.forEach((record, index) => {
    const hits = classifySearchTerm(record.searchTerm, rootMap);
    record.rootHits = [...hits];
    if (!hits.size) noHitCount += 1;
    for (const label of hits) {
      hitCounts[label] += 1;
      rowsByLabel[label].push(index + 2);
    }
  });

  FIXED_DEMANDS.forEach((label, index) => {
    const column = columnLetter(index + 3);
    for (const [start, end] of contiguousRuns(rowsByLabel[label])) {
      sheet.getRange(`${column}${start}:${column}${end}`).format.fill = HIT_FILL_COLOR;
    }
  });

  return { hitCounts, noHitCount };
}

function styleSheet(sheet, endRow) {
  const bodyEnd = Math.max(endRow, 2);
  const all = sheet.getRange(`A1:R${bodyEnd}`);
  all.format.font = { name: "微软雅黑", size: 12, color: "#000000" };
  all.format.borders = { preset: "all", style: "thin", color: "#BFBFBF" };
  all.format.rowHeight = 21;

  sheet.getRange("A1:Q1").format = {
    font: { name: "微软雅黑", size: 12, bold: true, color: "#000000" },
    borders: { preset: "all", style: "thin", color: "#000000" },
    verticalAlignment: "center",
  };
  sheet.getRange(`C2:J${bodyEnd}`).format.fill = "#FFFFFF";
  sheet.getRange(`K2:L${bodyEnd}`).format.numberFormat = "#,##0";
  sheet.getRange(`N2:N${bodyEnd}`).format.numberFormat = "0.0%";
  sheet.getRange(`O2:O${bodyEnd}`).format.numberFormat = "#,##0";
  sheet.getRange(`P2:P${bodyEnd}`).format.numberFormat = "0.0%";

  sheet.getRange(`R1:R${bodyEnd}`).format = {
    font: { name: "微软雅黑", size: 12, color: "#FFFFFF" },
    fill: "#FFFFFF",
    borders: { preset: "none" },
  };

  const widths = [8, 28, 12, 12, 12, 12, 12, 12, 12, 12, 16, 16, 18, 12, 16, 18, 18, 3];
  widths.forEach((width, index) => {
    const letter = columnLetter(index + 1);
    sheet.getRange(`${letter}1:${letter}${bodyEnd}`).format.columnWidth = width;
  });
  sheet.freezePanes.freezeRows(1);
  sheet.showGridLines = false;
}

function runSelfTest() {
  const cases = [
    [parseRange("10万~25万"), 100_000, 250_000],
    [parseRange("8,000~1万"), 8_000, 10_000],
    [parseRange("600~800"), 600, 800],
    [parseRange("15%~20%", { percentage: true }), 0.15, 0.2],
    [parseRange("0%", { percentage: true }), 0, 0],
  ];
  for (const [actual, lower, upper] of cases) {
    if (actual.lower !== lower || actual.upper !== upper) {
      throw new Error(`自检失败：区间解析得到 ${actual.lower}~${actual.upper}，预期 ${lower}~${upper}`);
    }
  }

  const records = [1, 2, 3].map((inputRow) => ({ inputRow, 搜索人数: "2万~4万" }));
  distributeByRange(records, "搜索人数", "estimatedSearch", "inputRow");
  const actualValues = records.map((record) => record.estimatedSearch);
  const expectedValues = [35_000, 30_000, 25_000];
  if (JSON.stringify(actualValues) !== JSON.stringify(expectedValues)) {
    throw new Error(`自检失败：均匀分配得到 ${actualValues.join("、")}`);
  }

  const rootMap = normalizeRootMap({
    品类: ["足球"],
    属性: ["5号"],
    人群: ["儿童"],
    功能: ["静音"],
    场景: ["世界杯"],
    风格: ["纪念款"],
    品牌: ["阿迪达斯"],
    定制: ["定制"],
  });
  const expectedHits = ["品类", "属性", "人群", "品牌", "定制"];
  const actualHits = [...classifySearchTerm("阿迪达斯儿童5号足球定制", rootMap)];
  if (JSON.stringify(actualHits) !== JSON.stringify(expectedHits)) {
    throw new Error(`自检失败：词根标签得到 ${actualHits.join("、")}`);
  }
  console.log(JSON.stringify({ action: "self-test", status: "passed", cases: cases.length + 2 }, null, 2));
}

async function createTemplate(outputPath) {
  const workbook = Workbook.create();
  const sheet = workbook.worksheets.add("sheet1");
  sheet.getRange("A1:R1").values = [OUTPUT_HEADERS];
  styleSheet(sheet, 1);
  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(outputPath);
  console.log(JSON.stringify({ action: "template-created", output: outputPath }, null, 2));
}

async function convert({ inputPath, outputPath, templatePath, rootMapPath, previewPath }) {
  const sourceWorkbook = await SpreadsheetFile.importXlsx(await FileBlob.load(inputPath));
  const { values, headers } = findInputSheet(sourceWorkbook);
  const missingOptional = OPTIONAL_INPUT_HEADERS.filter((header) => !headers.includes(header));
  const records = rowsFromInput(values, headers);
  const rootMap = await loadRootMap(rootMapPath);

  distributeByRange(records, "搜索人数", "estimatedSearch", "inputRow");
  distributeByRange(records, "点击人数", "estimatedClicks", "inputRow");

  for (const record of records) {
    try {
      record.conversionRange = parseRange(record.成交转化率, { percentage: true, allowMissing: true });
    } catch (error) {
      throw new Error(`第${record.inputRow}行“成交转化率”：${error.message}`);
    }
  }

  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(templatePath));
  const sheet = workbook.worksheets.getItemAt(0);
  sheet.name = "sheet1";

  const endRow = records.length + 1;
  const outputRows = records.map((record, index) => [
    String(index + 1),
    record.searchTerm,
    ...FIXED_DEMANDS,
    record.estimatedSearch,
    record.estimatedClicks,
    normalizeRangeText(record.搜索人数),
    null,
    null,
    null,
    normalizeRangeText(record.成交转化率),
    null,
  ]);
  sheet.getRange(`A2:R${endRow}`).values = outputRows;

  sheet.getRange("N2").formulasR1C1 = [["=IFERROR(RC[-2]/RC[-3],0)"]];
  sheet.getRange(`N2:N${endRow}`).fillDown();

  sheet.getRange("P2").formulasR1C1 = [[
    '=IF(OR(RC[1]="",RC[1]="--"),"",IFERROR(IF(ISNUMBER(SEARCH("~",RC[1])),(VALUE(SUBSTITUTE(LEFT(RC[1],SEARCH("~",RC[1])-1),"%",""))+VALUE(SUBSTITUTE(MID(RC[1],SEARCH("~",RC[1])+1,LEN(RC[1])),"%","")))/200,VALUE(SUBSTITUTE(RC[1],"%",""))/100),""))',
  ]];
  sheet.getRange(`P2:P${endRow}`).fillDown();

  sheet.getRange("O2").formulasR1C1 = [['=IF(OR(RC[2]="",RC[2]="--"),"",RC[-3]*RC[1])']];
  sheet.getRange(`O2:O${endRow}`).fillDown();

  styleSheet(sheet, endRow);
  const rootColoring = applyRootColors(sheet, records, rootMap, endRow);

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(outputPath);

  console.log(JSON.stringify({
    action: "converted",
    input: inputPath,
    output: outputPath,
    template: templatePath,
    sheet: sheet.name,
    rows: records.length,
    columns: OUTPUT_HEADERS.length,
    rootMap: rootMapPath ?? "built-in",
    rootColoring,
    ignoredOrMissingOptionalFields: missingOptional,
  }, null, 2));

  if (previewPath) {
    await fs.mkdir(path.dirname(previewPath), { recursive: true });
    const preview = await workbook.render({ sheetName: sheet.name, range: `A1:R${Math.min(endRow, 25)}`, scale: 1.2, format: "png" });
    if (typeof preview.save === "function") {
      await preview.save(previewPath);
    } else {
      await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));
    }
  }
}

async function main() {
  const args = parseArgs(process.argv.slice(2));
  if (args["self-test"]) {
    runSelfTest();
    return;
  }
  if (args["create-template"]) {
    const templateOutput = path.resolve(String(args["create-template"]));
    await createTemplate(templateOutput);
    return;
  }

  if (!args.input || !args.output) {
    throw new Error("用法：node convert_hot_search_to_ranking.mjs --input <数据源.xlsx> --output <结果.xlsx> [--template <模板.xlsx>] [--root-map <词根映射.json>] [--preview <预览.png>]；或使用 --create-template <模板.xlsx> / --self-test。 ");
  }

  await convert({
    inputPath: path.resolve(String(args.input)),
    outputPath: path.resolve(String(args.output)),
    templatePath: path.resolve(String(args.template ?? defaultTemplatePath)),
    rootMapPath: args["root-map"] ? path.resolve(String(args["root-map"])) : null,
    previewPath: args.preview ? path.resolve(String(args.preview)) : null,
  });
}

main().catch((error) => {
  console.error(`转换失败：${error.message}`);
  process.exitCode = 1;
});
