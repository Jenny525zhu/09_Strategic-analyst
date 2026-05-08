const level1Labels = {
  职工培训项目: "01※职工培训项目",
  培训开发项目: "02※培训开发项目",
  人才评价项目: "03※人才评价项目"
};

const level2Labels = {
  经营类培训: "01※经营类培训",
  管理类培训: "02※管理类培训",
  技术类培训: "03※技术类培训",
  技能类培训: "04※技能类培训",
  服务类培训: "05※服务类培训",
  送出培训: "06※送出培训",
  送出评价: "01※送出评价",
  人才选拔与考核: "02※人才选拔与考核",
  能力等级评价: "03※能力等级评价",
  竞赛调考: "04※竞赛调考",
  培训资源开发: "01※培训资源开发",
  "培训教学、仿真工具开发维护": "02※培训教学、仿真工具开发维护"
};

const level3Labels = {
  系统内送出培训: "01※系统内送出培训",
  系统外送出培训: "02※系统外送出培训",
  系统内送出评价: "01※系统内送出评价",
  系统外送出评价: "02※系统外送出评价",
  系统外部人才选拔: "01※系统外部人才选拔",
  系统内部人才选拔: "02※系统内部人才选拔",
  人才定期考核: "03※人才定期考核",
  职称评定: "01※职称评定",
  技能等级评价: "02※技能等级评价",
  "职（执）业资格认证": "03※职（执）业资格认证",
  岗位能力评价: "04※岗位能力评价",
  技术技能竞赛: "01※技术技能竞赛",
  知识竞赛: "02※知识竞赛",
  普调考: "03※普调考",
  培训规范标准开发: "01※培训规范标准开发",
  培训课件开发: "02※培训课件开发",
  培训教材开发: "03※培训教材开发",
  培训案例开发: "04※培训案例开发",
  培训题库开发: "05※培训题库开发",
  培训教学工具开发维护: "01※培训教学工具开发维护",
  培训仿真工具开发维护: "02※培训仿真工具开发维护"
};

const level1Order = ["职工培训项目", "培训开发项目", "人才评价项目"];
const monthOptions = Array.from({ length: 12 }, (_, i) => {
  const month = String(i + 1).padStart(2, "0");
  return { value: month, label: `${i + 1}月` };
});

const fmt = new Intl.NumberFormat("zh-CN");
const money = (n) => {
  const v = Number(n || 0);
  if (v >= 100000000) return `${(v / 100000000).toFixed(2)} 亿`;
  if (v >= 10000) return `${(v / 10000).toFixed(1)} 万`;
  return fmt.format(Math.round(v));
};

function byId(id) {
  return document.getElementById(id);
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function cell(value, className = "") {
  return `<td class="${className}">${value ?? ""}</td>`;
}

function renderTable(id, headers, rows) {
  byId(id).innerHTML = `
    <thead><tr>${headers.map((h) => `<th class="${h.num ? "num" : ""}">${h.label}</th>`).join("")}</tr></thead>
    <tbody>${rows.join("")}</tbody>
  `;
}

function fillSelect(id, options, selected = "all") {
  const select = byId(id);
  select.innerHTML = options
    .map((o) => `<option value="${escapeHtml(o.value)}">${escapeHtml(o.label)}</option>`)
    .join("");
  select.value = options.some((o) => o.value === selected) ? selected : "all";
}

function grouped(rows, keyFn) {
  const map = new Map();
  for (const row of rows) {
    const key = keyFn(row) || "未识别";
    if (!map.has(key)) map.set(key, { name: key, count: 0, amount: 0, currentYearAmount: 0 });
    const g = map.get(key);
    g.count += 1;
    g.amount += Number(row.viewAmount ?? row.pendingTenderAmount ?? row.budgetAmount ?? 0);
    g.currentYearAmount += Number(row.currentYearAmount || 0);
  }
  return [...map.values()].sort((a, b) => b.amount - a.amount || b.count - a.count);
}

function sortValues(values, order = []) {
  return [...values].sort((a, b) => {
    const ai = order.indexOf(a);
    const bi = order.indexOf(b);
    if (ai !== -1 || bi !== -1) return (ai === -1 ? 999 : ai) - (bi === -1 ? 999 : bi);
    return a.localeCompare(b, "zh-CN");
  });
}

function displayLevel1(value) {
  return level1Labels[value] || value;
}

function displayLevel2(value) {
  return level2Labels[value] || value;
}

function displayLevel3(value) {
  return level3Labels[value] || value;
}

function uniqueOptions(rows, keyFn, allLabel, displayFn = (v) => v, order = []) {
  const values = sortValues(new Set(rows.map(keyFn).filter(Boolean)), order);
  return [{ value: "all", label: allLabel }, ...values.map((value) => ({ value, label: displayFn(value) }))];
}

function projectMonths(monthPlan) {
  const matches = String(monthPlan || "").match(/\d{2}(?=\()/g) || [];
  return new Set(matches);
}

function selectedFilters() {
  return {
    region: byId("regionFilter").value || "all",
    level1: byId("level1Filter").value || "all",
    level2: byId("level2Filter").value || "all",
    level3: byId("level3Filter").value || "all",
    tender: byId("tenderFilter").value || "all",
    month: byId("monthFilter").value || "all"
  };
}

function applyFilters(rows, filters, except = "") {
  return rows.filter((o) => {
    const regionOk = except === "region" || filters.region === "all" || o.region === filters.region;
    const level1Ok = except === "level1" || filters.level1 === "all" || o.customerLevel1 === filters.level1;
    const level2Ok = except === "level2" || filters.level2 === "all" || o.customerLevel2 === filters.level2;
    const level3Ok = except === "level3" || filters.level3 === "all" || o.customerLevel3 === filters.level3;
    const tenderOk = except === "tender" || filters.tender === "all" || o.tenderStatus === filters.tender;
    const monthOk = except === "month" || filters.month === "all" || projectMonths(o.monthPlan).has(filters.month);
    return regionOk && level1Ok && level2Ok && level3Ok && tenderOk && monthOk;
  });
}

function renderBars(id, rows, labelFn = (v) => v) {
  const top = rows.slice(0, 14);
  const max = Math.max(1, ...top.map((r) => Number(r.amount || 0)));
  byId(id).innerHTML = top
    .map((r) => {
      const width = Math.max(2, (Number(r.amount || 0) / max) * 100);
      return `
        <div class="barRow">
          <div class="barLabel" title="${escapeHtml(labelFn(r.name) || "")}">${escapeHtml(labelFn(r.name) || "未识别")}</div>
          <div class="barTrack"><div class="barFill" style="width:${width}%"></div></div>
          <div class="barValue">${fmt.format(r.count)} 项，${money(r.amount)}</div>
        </div>
      `;
    })
    .join("");
}

function renderRegionSummary(rows) {
  const regions = grouped(rows, (r) => r.region);
  const totalCount = rows.length;
  const totalAmount = rows.reduce((sum, row) => sum + Number(row.viewAmount || 0), 0);
  const max = Math.max(1, ...regions.map((r) => Number(r.amount || 0)));
  byId("regionSummary").innerHTML = `
    <div class="regionSummaryHead">
      <span>区域机会分布</span>
      <strong>${fmt.format(totalCount)} 项 / ${money(totalAmount)}</strong>
    </div>
    <div class="regionSummaryList">
      ${regions
        .map((r) => {
          const width = Math.max(2, (Number(r.amount || 0) / max) * 100);
          return `
            <div class="regionSummaryRow">
              <div class="regionSummaryName" title="${escapeHtml(r.name)}">${escapeHtml(r.name)}</div>
              <div class="regionSummaryTrack"><span style="width:${width}%"></span></div>
              <div class="regionSummaryValue">${fmt.format(r.count)} 项</div>
              <div class="regionSummaryMoney">${money(r.amount)}</div>
            </div>
          `;
        })
        .join("")}
    </div>
  `;
}

function filteredProjects(model) {
  return applyFilters(model.opportunityAnalysis.basket.projects, selectedFilters());
}

function updateMonthVisibility(filters) {
  const showMonth = filters.level1 === "职工培训项目";
  byId("monthFilterWrap").classList.toggle("hidden", !showMonth);
  if (!showMonth) byId("monthFilter").value = "all";
}

function updateCascadingOptions(model, changedId) {
  const allRows = model.opportunityAnalysis.basket.projects;
  const filters = selectedFilters();
  if (changedId === "level1") {
    filters.level2 = "all";
    filters.level3 = "all";
    byId("level2Filter").value = "all";
    byId("level3Filter").value = "all";
  }
  if (changedId === "level2") {
    filters.level3 = "all";
    byId("level3Filter").value = "all";
  }

  fillSelect("regionFilter", uniqueOptions(applyFilters(allRows, filters, "region"), (r) => r.region, "全部区域"), filters.region);
  fillSelect(
    "level1Filter",
    uniqueOptions(applyFilters(allRows, filters, "level1"), (r) => r.customerLevel1, "全部一级分类", displayLevel1, level1Order),
    filters.level1
  );
  fillSelect(
    "level2Filter",
    uniqueOptions(applyFilters(allRows, filters, "level2"), (r) => r.customerLevel2, "全部二级分类", displayLevel2),
    filters.level2
  );
  fillSelect(
    "level3Filter",
    uniqueOptions(applyFilters(allRows, filters, "level3"), (r) => r.customerLevel3, "全部三级分类", displayLevel3),
    filters.level3
  );
  fillSelect("tenderFilter", [
    { value: "all", label: "全部" },
    { value: "是", label: "是" },
    { value: "否", label: "否" }
  ], filters.tender);
  fillSelect("monthFilter", [{ value: "all", label: "全部月份" }, ...monthOptions], filters.month);
  updateMonthVisibility(selectedFilters());
}

function renderView(model) {
  const filters = selectedFilters();
  const projects = filteredProjects(model).map((project) => ({
    ...project,
    viewAmount:
      filters.tender === "是"
        ? Number(project.tenderedAmount || 0)
        : filters.tender === "否"
          ? Number(project.pendingTenderAmount || 0)
          : Number(project.pendingTenderAmount ?? project.budgetAmount ?? 0)
  }));
  const totalAmount = projects.reduce((a, r) => a + Number(r.budgetAmount || 0), 0);
  const tenderedAmount = projects.reduce((a, r) => a + Number(r.tenderedAmount || 0), 0);
  const pendingAmount = projects.reduce((a, r) => a + Number(r.pendingTenderAmount ?? r.budgetAmount ?? 0), 0);
  const currentAmount = projects.reduce((a, r) => a + Number(r.currentYearAmount || 0), 0);
  const regions = new Set(projects.map((p) => p.region).filter(Boolean)).size;
  const selectedAmountLabel = filters.tender === "是" ? "已招标金额" : filters.tender === "否" ? "待招标金额" : "最终机会金额";
  const selectedAmount = projects.reduce((a, r) => a + Number(r.viewAmount || 0), 0);

  byId("metrics").innerHTML = [
    ["机会项目", fmt.format(projects.length)],
    [selectedAmountLabel, money(selectedAmount)],
    ["已招标金额", money(tenderedAmount)],
    ["待招标金额", money(pendingAmount)],
    ["预算金额", money(totalAmount)],
    ["覆盖区域", fmt.format(regions)]
  ]
    .map(([label, value]) => `<div class="metric"><strong>${value}</strong><span>${label}</span></div>`)
    .join("");

  renderRegionSummary(projects);
  renderBars("regionBars", grouped(projects, (r) => r.region));
  renderBars("level1Bars", grouped(projects, (r) => r.customerLevel1), displayLevel1);
  renderBars("level2Bars", grouped(projects, (r) => r.customerLevel2), displayLevel2);
  renderBars("level3Bars", grouped(projects, (r) => r.customerLevel3), displayLevel3);

  renderTable(
    "opportunityTable",
    [
      { label: "序号", num: true },
      { label: "区域" },
      { label: "一级分类" },
      { label: "二级分类" },
      { label: "三级分类" },
      { label: "项目" },
      { label: "项目所属单位" },
      { label: "预算金额", num: true },
      { label: "是否招投标" },
      { label: "已招标金额", num: true },
      { label: "待招标金额", num: true },
      { label: "匹配方式" },
      { label: "当年投入", num: true },
      { label: "月份" },
      { label: "流程状态" }
    ],
    projects.slice(0, 500).map(
      (o, index) => `<tr>
        ${cell(fmt.format(index + 1), "num")}
        ${cell(escapeHtml(o.region))}
        ${cell(`<span class="tag">${escapeHtml(displayLevel1(o.customerLevel1))}</span>`)}
        ${cell(escapeHtml(displayLevel2(o.customerLevel2)))}
        ${cell(escapeHtml(displayLevel3(o.customerLevel3)))}
        ${cell(escapeHtml(o.project))}
        ${cell(escapeHtml(o.projectUnit))}
        ${cell(money(o.budgetAmount), "num")}
        ${cell(escapeHtml(o.tenderStatus || "否"))}
        ${cell(money(o.tenderedAmount), "num")}
        ${cell(money(o.pendingTenderAmount ?? o.budgetAmount), "num")}
        ${cell(escapeHtml(o.tenderMatchMethod || ""))}
        ${cell(money(o.currentYearAmount), "num")}
        ${cell(escapeHtml(o.monthPlan))}
        ${cell(escapeHtml(o.flowStatus))}
      </tr>`
    )
  );
}

async function main() {
  let model = window.INTELLIGENCE_MODEL;
  if (!model) {
    const text = await fetch("./intelligence_model.json").then((r) => r.text());
    model = JSON.parse(text.replace(/^\uFEFF/, ""));
  }

  byId("status").textContent = `数据源：国网2026年下发培训开发计划清单；生成时间：${model.generatedAt}`;
  fillSelect("regionFilter", [{ value: "all", label: "全部区域" }]);
  fillSelect("level1Filter", [{ value: "all", label: "全部一级分类" }]);
  fillSelect("level2Filter", [{ value: "all", label: "全部二级分类" }]);
  fillSelect("level3Filter", [{ value: "all", label: "全部三级分类" }]);
  fillSelect("tenderFilter", [
    { value: "all", label: "全部" },
    { value: "是", label: "是" },
    { value: "否", label: "否" }
  ]);
  fillSelect("monthFilter", [{ value: "all", label: "全部月份" }, ...monthOptions]);
  updateCascadingOptions(model);

  byId("dataLimitation").textContent =
    "说明：清单基于 2026 培训开发计划表解析，并用 2026 年投标信息反馈表按“区域+项目名称/标包内容”匹配；多区域额外结合需求/货物/项目情况表的项目名称、包名称、分包名称、包段名称等列匹配；未匹配项目名称的记录按区域招标额度扣减。表格默认展示筛选后的前 500 条。";

  ["regionFilter", "level1Filter", "level2Filter", "level3Filter", "tenderFilter", "monthFilter"].forEach((id) => {
    byId(id).addEventListener("change", () => {
      updateCascadingOptions(model, id.replace("Filter", ""));
      renderView(model);
    });
  });
  renderView(model);
}

main().catch((err) => {
  byId("status").textContent = err.message;
});
