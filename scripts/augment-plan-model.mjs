import fs from "node:fs";
import path from "node:path";

const modelPath = path.resolve("app/intelligence_model.json");
const rawPath = path.resolve("data/plan_rows_raw.json");
const model = JSON.parse(fs.readFileSync(modelPath, "utf8").replace(/^\uFEFF/, ""));
const raw = JSON.parse(fs.readFileSync(rawPath, "utf8"));

function readOptionalJson(file, fallback = []) {
  const resolved = path.resolve(file);
  if (!fs.existsSync(resolved)) return fallback;
  return JSON.parse(fs.readFileSync(resolved, "utf8").replace(/^\uFEFF/, ""));
}

const businessNames = {
  training: "职工培训",
  resource_development: "资源开发",
  tool_development: "培训工具开发",
  evaluation: "人才评价"
};

const resourceDevelopmentLevel3 = new Set([
  "培训规范标准开发",
  "培训课件开发",
  "培训教材开发",
  "培训案例开发",
  "培训题库开发"
]);

const toolDevelopmentLevel3 = new Set(["培训教学工具开发维护", "培训仿真工具开发维护"]);

const regionTokens = [
  "北京", "天津", "河北", "冀北", "山西", "山东", "上海", "江苏", "浙江", "安徽", "福建", "湖北", "湖南", "河南", "江西",
  "四川", "重庆", "辽宁", "吉林", "黑龙江", "蒙东", "陕西", "甘肃", "青海", "宁夏", "新疆", "西藏", "广东", "广西", "云南",
  "贵州", "海南", "技术学院", "中兴", "客服中心", "综能集团", "电科院", "经研院", "信通", "英大", "直属单位"
];

function cleanCode(v) {
  return String(v ?? "").replace(/^\d+[*※]/, "").trim();
}

function amount(v) {
  const n = Number(String(v ?? "").replace(/,/g, ""));
  return Number.isFinite(n) ? n : 0;
}

function normalizeLevel3(v) {
  return cleanCode(v).replace("培训规范（标准）开发", "培训规范标准开发");
}

function classify(level1, level2, level3) {
  if (level1.includes("职工培训")) return "training";
  if (level1.includes("人才评价")) return "evaluation";
  if (toolDevelopmentLevel3.has(level3) || level2.includes("培训教学、仿真工具开发维护")) return "tool_development";
  if (resourceDevelopmentLevel3.has(level3) || level2.includes("培训资源开发")) return "resource_development";
  return "other";
}

function regionOf(...parts) {
  const text = parts.map((p) => cleanCode(p)).join(" ");
  for (const r of regionTokens) if (text.includes(r)) return r;
  const m = text.match(/国网(.{2,6}?)(?:电力|公司|培训|技术|客服|综能)/);
  return m ? m[1] : "未识别";
}

function group(rows, keyFn) {
  const m = new Map();
  for (const row of rows) {
    const k = keyFn(row) || "未识别";
    if (!m.has(k)) m.set(k, { key: k, count: 0, amount: 0, currentYearAmount: 0 });
    const g = m.get(k);
    g.count += 1;
    g.amount += row.pendingTenderAmount ?? row.budgetAmount ?? 0;
    g.currentYearAmount += row.currentYearAmount || 0;
  }
  return [...m.values()].sort((a, b) => b.amount - a.amount || b.count - a.count);
}

function normalizeText(v) {
  return String(v ?? "")
    .toLowerCase()
    .replace(/[（(].*?[）)]/g, "")
    .replace(/20\d{2}年/g, "")
    .replace(/[^\p{Script=Han}a-z0-9]+/gu, "");
}

function parseBidAmount(...values) {
  for (const value of values) {
    const text = String(value ?? "").replace(/,/g, "");
    if (!text || text === "0") continue;
    const matches = [...text.matchAll(/[-+]?\d+(?:\.\d+)?/g)].map((m) => Number(m[0])).filter(Number.isFinite);
    if (!matches.length) continue;
    const best = Math.max(...matches);
    if (text.includes("万")) return best * 10000;
    if (text.includes("亿")) return best * 100000000;
    return best;
  }
  return 0;
}

function projectMatchScore(planProject, bidText) {
  const p = normalizeText(planProject);
  const b = normalizeText(bidText);
  if (!p || !b) return 0;
  if (b.includes(p) || p.includes(b)) return 1000 + Math.min(p.length, b.length);

  const chunks = p.match(/[\p{Script=Han}a-z0-9]{2,}/gu) || [];
  if (!chunks.length) return 0;
  const hits = chunks.filter((chunk) => b.includes(chunk));
  const hitChars = hits.reduce((sum, chunk) => sum + chunk.length, 0);
  const ratio = hitChars / Math.max(1, p.length);
  return ratio >= 0.72 ? Math.round(ratio * 100) : 0;
}

function packageContent(detail) {
  const text = String(detail ?? "").replace(/\s+/g, " ").trim();
  const matches = [...text.matchAll(/包\s*[\d一二三四五六七八九十]+[^：:]*[：:]/g)];
  if (matches.length) {
    const last = matches[matches.length - 1];
    return text.slice(last.index + last[0].length).trim();
  }
  return text;
}

function sharedSuffixForPackagePart(part) {
  const yearIndex = part.search(/20\d{2}/);
  if (yearIndex < 0) return "";

  const beforeYear = part.slice(0, yearIndex);
  const yearTail = part.slice(yearIndex);
  const unitMatch = beforeYear.match(/(供电公司|公司|中心|局|分公司)$/);
  return unitMatch ? `${unitMatch[1]}${yearTail}` : yearTail;
}

function splitPackageProjects(detail) {
  const content = packageContent(detail)
    .replace(/(?:框架|折扣率|费率)?\s*\d+(?:\.\d+)?%$/g, "")
    .replace(/[(（]\s*框架\s*[)）]/g, "")
    .trim();
  if (!content) return [];

  const rawParts = content.split(/[、；;]/).map((part) => part.trim()).filter(Boolean);
  if (rawParts.length <= 1) return [content];

  const expanded = rawParts.map((part, index) => {
    if (/20\d{2}/.test(part)) return part;
    const suffixSource = rawParts.slice(index + 1).find((next) => /20\d{2}/.test(next));
    const suffix = sharedSuffixForPackagePart(suffixSource || "");
    return suffix ? `${part}${suffix}` : part;
  });

  return [...new Set([content, ...expanded].filter((part) => normalizeText(part).length >= 6))];
}

function applyTenderMatches(rows, bidRows = []) {
  const rowsByRegion = new Map();
  for (const row of rows) {
    row.tenderStatus = "否";
    row.tenderedAmount = 0;
    row.pendingTenderAmount = row.budgetAmount || 0;
    row.tenderMatchMethod = "";
    row.tenderRefs = [];
    if (!rowsByRegion.has(row.region)) rowsByRegion.set(row.region, []);
    rowsByRegion.get(row.region).push(row);
  }

  const usedRows = new Set();
  const residualByRegion = new Map();
  let projectMatched = 0;
  let amountFallbackMatched = 0;
  let bidAmountTotal = 0;

  const bids = bidRows
    .map((bid, index) => ({
      ...bid,
      index,
      region: cleanCode(bid.region),
      bidText: `${bid.project || ""} ${bid.detail || ""}`,
      packageProjects: splitPackageProjects(bid.detail),
      bidAmount: parseBidAmount(bid.winAmount, bid.quote)
    }))
    .filter((bid) => bid.region && bid.bidText.trim());

  for (const bid of bids) {
    bidAmountTotal += bid.bidAmount || 0;
    const candidates = rowsByRegion.get(bid.region) || [];
    const matchedRows = [];
    const matchTexts = bid.packageProjects.length ? bid.packageProjects : [bid.bidText];

    for (const matchText of matchTexts) {
      let best = null;
      let bestScore = 0;
      for (const row of candidates) {
        const score = projectMatchScore(row.project, matchText);
        if (score > bestScore) {
          best = row;
          bestScore = score;
        }
      }
      if (best && bestScore >= 72) {
        if (usedRows.has(best)) {
          matchedRows.push(best);
          continue;
        }
        const amountToApply = best.budgetAmount || 0;
        best.tenderStatus = "是";
        best.tenderedAmount = amountToApply;
        best.pendingTenderAmount = 0;
        best.tenderMatchMethod = bid.matchMethod || "分包项目名称匹配";
        best.tenderRefs.push({ sourceRow: bid.sourceRow, project: bid.project, detail: matchText, amount: bid.bidAmount });
        usedRows.add(best);
        matchedRows.push(best);
        projectMatched += 1;
      }
    }

    if (!matchedRows.length && bid.bidAmount > 0) {
      residualByRegion.set(bid.region, (residualByRegion.get(bid.region) || 0) + bid.bidAmount);
    }
  }

  for (const [region, residualAmount] of residualByRegion) {
    let remaining = residualAmount;
    const candidates = (rowsByRegion.get(region) || [])
      .filter((row) => !usedRows.has(row) && row.pendingTenderAmount > 0)
      .sort((a, b) => a.budgetAmount - b.budgetAmount);
    for (const row of candidates) {
      if (remaining <= 0) break;
      const amountToApply = Math.min(row.pendingTenderAmount, remaining);
      if (amountToApply <= 0) continue;
      row.tenderStatus = "是";
      row.tenderedAmount = Math.round((row.tenderedAmount + amountToApply) * 100) / 100;
      row.pendingTenderAmount = Math.max(0, Math.round((row.pendingTenderAmount - amountToApply) * 100) / 100);
      row.tenderMatchMethod = row.pendingTenderAmount > 0 ? "区域金额部分扣减" : "区域金额扣减";
      row.tenderRefs.push({ sourceRow: "", project: "未按项目名匹配，按区域招标额度扣减", detail: "", amount: amountToApply });
      remaining -= amountToApply;
      amountFallbackMatched += 1;
      if (row.pendingTenderAmount === 0) usedRows.add(row);
    }
  }

  return {
    bidRows: bids.length,
    bidProjectItems: bids.reduce((a, bid) => a + Math.max(1, bid.packageProjects.length), 0),
    bidAmountTotal: Math.round(bidAmountTotal),
    projectMatched,
    amountFallbackMatched,
    tenderedAmount: Math.round(rows.reduce((a, r) => a + (r.tenderedAmount || 0), 0)),
    pendingTenderAmount: Math.round(rows.reduce((a, r) => a + (r.pendingTenderAmount || 0), 0))
  };
}

const rows = raw.rows
  .filter((r) => r.row > 1)
  .map((r) => {
    const v = r.values;
    const level1 = cleanCode(v[6]);
    const level2 = cleanCode(v[7]);
    const level3 = normalizeLevel3(v[8]);
    const business = classify(level1, level2, level3);
    return {
      source: "official_2026_training_plan",
      row: r.row + 1,
      projectCode: String(v[1] ?? ""),
      company: cleanCode(v[2]),
      projectUnit: cleanCode(v[3]),
      projectLevel: cleanCode(v[4]),
      project: String(v[5] ?? "").trim(),
      customerLevel1: level1,
      customerLevel2: level2,
      customerLevel3: level3,
      content: String(v[9] ?? "").trim(),
      budgetAmount: amount(v[22]),
      currentYearAmount: amount(v[31]),
      nextYearAmount: amount(v[32]),
      department: cleanCode(v[33]),
      implementationUnit: cleanCode(v[34]),
      monthPlan: String(v[35] ?? ""),
      owner: String(v[36] ?? ""),
      inPool: cleanCode(v[63]),
      flowStatus: cleanCode(v[64]),
      business,
      customerType: level1,
      region: regionOf(v[3], v[2], v[5])
    };
  })
  .filter((r) => r.project && r.business !== "other");

const zhejiangResourceProjects = readOptionalJson("data/zhejiang_resource_projects.json")
  .map((item) => ({
    region: "浙江",
    project: item.project,
    detail: item.project,
    quote: "",
    sourceRow: item.row,
    sourceFile: item.source,
    matchMethod: "浙江需求表项目名称匹配"
  }))
  .filter((item) => item.project && !String(item.project).includes("合同签订名称"));
const gansuDemandProjects = readOptionalJson("data/gansu_demand_projects.json")
  .map((item) => ({
    region: "甘肃",
    project: item.project,
    detail: item.project,
    quote: "",
    sourceRow: item.row,
    sourceFile: item.source,
    matchMethod: "甘肃需求表项目名称匹配"
  }))
  .filter((item) => item.project && !String(item.project).includes("项目名称") && !String(item.project).includes("包名称"));
const anhuiDemandProjects = readOptionalJson("data/anhui_demand_projects.json")
  .map((item) => ({
    region: "安徽",
    project: item.project,
    detail: item.project,
    quote: "",
    sourceRow: item.row,
    sourceFile: item.source,
    matchMethod: "安徽需求表项目名称匹配"
  }))
  .filter((item) => item.project && !String(item.project).includes("项目名称") && !String(item.project).includes("包名称"));
const regionalDemandProjects = readOptionalJson("data/regional_demand_projects.json")
  .map((item) => ({
    region: item.region,
    project: item.project,
    detail: item.project,
    quote: "",
    sourceRow: item.row,
    sourceFile: item.source,
    matchMethod: `${item.region}需求表项目名称匹配`
  }))
  .filter((item) => item.region && item.project && !String(item.project).includes("项目名称") && !String(item.project).includes("包名称"));
const bid2026Rows = [
  ...zhejiangResourceProjects,
  ...gansuDemandProjects,
  ...anhuiDemandProjects,
  ...regionalDemandProjects,
  ...(model.opportunities?.bid2026 || [])
];
const tenderSummary = applyTenderMatches(rows, bid2026Rows);
tenderSummary.zhejiangDemandProjectNames = zhejiangResourceProjects.length;
tenderSummary.gansuDemandProjectNames = gansuDemandProjects.length;
tenderSummary.anhuiDemandProjectNames = anhuiDemandProjects.length;
tenderSummary.regionalDemandProjectNames = regionalDemandProjects.length;

const byType = group(rows, (r) => r.business).map((g) => ({
  business: g.key,
  name: businessNames[g.key] || g.key,
  customerType: rows.find((r) => r.business === g.key)?.customerType || "",
  count: g.count,
  amount: Math.round(g.amount),
  currentYearAmount: Math.round(g.currentYearAmount),
  regions: group(rows.filter((r) => r.business === g.key), (r) => r.region).slice(0, 8)
}));

const byRegion = group(rows, (r) => r.region).map((g) => ({
  region: g.key,
  count: g.count,
  amount: Math.round(g.amount),
  currentYearAmount: Math.round(g.currentYearAmount),
  businesses: group(rows.filter((r) => r.region === g.key), (r) => r.business)
}));

model.sourceStatus.planRows = rows.length;
model.sourceStatus.planBudgetAmount = Math.round(rows.reduce((a, r) => a + r.budgetAmount, 0));
model.sourceStatus.tenderMatchSummary = tenderSummary;
model.sourceStatus.legacyXlsNotice = "2026 customer training plan parsed from legacy .xls BIFF8.";
model.opportunityAnalysis.basket = {
  source: "official_2026_training_plan",
  byType,
  byRegion,
  projects: rows,
  dataLimitation: "机会盘子基于 2026 年培训开发计划清单；金额字段使用总费用预算和当年投入。"
};
model.opportunityAnalysis.chain = model.opportunityAnalysis.chain.map((c) =>
  c.name === "2026 training plan" ? { ...c, status: "parsed" } : c
);

const json = JSON.stringify(model, null, 2);
fs.writeFileSync(path.resolve("data/intelligence_model.json"), json);
fs.writeFileSync(modelPath, json);
fs.writeFileSync(path.resolve("app/data-inline.js"), `window.INTELLIGENCE_MODEL = ${json};\n`);
console.log(`augmented model with ${rows.length} plan opportunity rows`);
