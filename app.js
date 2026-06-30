const state = {
  catalog: null,
  selectedMetricId: null,
};

const els = {
  metricCount: document.getElementById("metricCount"),
  fieldCount: document.getElementById("fieldCount"),
  mappingCount: document.getElementById("mappingCount"),
  mappingDensity: document.getElementById("mappingDensity"),
  moduleOverview: document.getElementById("moduleOverview"),
  filteredMetricCount: document.getElementById("filteredMetricCount"),
  searchInput: document.getElementById("searchInput"),
  moduleFilter: document.getElementById("moduleFilter"),
  statusFilter: document.getElementById("statusFilter"),
  tableFilter: document.getElementById("tableFilter"),
  metricList: document.getElementById("metricList"),
  detailTitle: document.getElementById("detailTitle"),
  detailTags: document.getElementById("detailTags"),
  detailBody: document.getElementById("detailBody"),
  mappingTableWrap: document.getElementById("mappingTableWrap"),
  lineageWrap: document.getElementById("lineageWrap"),
};

const moduleColors = {
  "经营结果": "#f3e2de",
  "业务规模": "#f5ead2",
  "人力投入": "#dcefe3",
  "成本结构": "#ece7f8",
  "效率产出": "#e2edf8",
  "结构成长": "#eef3dd",
};

async function loadCatalog() {
  state.catalog = window.CATALOG;
  if (!state.catalog) {
    throw new Error("catalog.js 未加载");
  }
  hydrateSummary();
  hydrateFilters();
  bindEvents();
  renderMetricList();
}

function hydrateSummary() {
  const { metricCount, fieldCount, mappingCount } = state.catalog.summary;
  const avgMappings = metricCount ? (mappingCount / metricCount).toFixed(1) : "0.0";

  els.metricCount.textContent = metricCount;
  els.fieldCount.textContent = fieldCount;
  els.mappingCount.textContent = mappingCount;
  els.mappingDensity.textContent = `当前平均每个指标关联 ${avgMappings} 个字段，因此字段数可以小于指标数。`;

  renderModuleOverview();
}

function renderModuleOverview() {
  const orderedModules = ["经营结果", "业务规模", "人力投入", "成本结构", "效率产出", "结构成长"];
  const entries = orderedModules.map((name) => [name, state.catalog.summary.modules[name] || 0]);

  els.moduleOverview.innerHTML = entries
    .map(([name, count]) => `
      <article class="module-card" style="background:${moduleColors[name] || "#ffffff"}">
        <span>一级模块</span>
        <strong>${count}</strong>
        <em>${name}</em>
      </article>
    `)
    .join("");
}

function hydrateFilters() {
  const metrics = state.catalog.metrics;
  const modules = [...new Set(metrics.map((metric) => metric.module))];
  const statuses = [...new Set(metrics.map((metric) => metric.status))];
  const tables = [
    ...new Set(
      state.catalog.fields
        .flatMap((field) => field.source_table.split("/").map((item) => item.trim()))
        .filter(Boolean)
    ),
  ];

  modules.forEach((item) => els.moduleFilter.add(new Option(item, item)));
  statuses.forEach((item) => els.statusFilter.add(new Option(item, item)));
  tables.sort().forEach((item) => els.tableFilter.add(new Option(item, item)));
}

function bindEvents() {
  [els.searchInput, els.moduleFilter, els.statusFilter, els.tableFilter].forEach((el) =>
    el.addEventListener("input", renderMetricList)
  );
}

function normalize(text) {
  return String(text || "").toLowerCase();
}

function getFilteredMetrics() {
  const search = normalize(els.searchInput.value);
  const moduleVal = els.moduleFilter.value;
  const statusVal = els.statusFilter.value;
  const tableVal = els.tableFilter.value;

  return state.catalog.metrics.filter((metric) => {
    if (moduleVal && metric.module !== moduleVal) return false;
    if (statusVal && metric.status !== statusVal) return false;
    if (tableVal) {
      const hasTable = metric.source_tables.split(";").map((item) => item.trim()).includes(tableVal);
      const hasFieldTable = state.catalog.mappings.some(
        (mapping) =>
          mapping.metric_id === metric.metric_id &&
          normalize(mapping.source_table).includes(normalize(tableVal))
      );
      if (!hasTable && !hasFieldTable) return false;
    }
    if (!search) return true;

    const mappingText = state.catalog.mappings
      .filter((mapping) => mapping.metric_id === metric.metric_id)
      .map((mapping) => `${mapping.field_name} ${mapping.field_en_name} ${mapping.source_table} ${mapping.source_column}`)
      .join(" ");

    const blob = normalize([
      metric.metric_name,
      metric.metric_id,
      metric.module,
      metric.submodule,
      metric.definition,
      metric.sql_rule,
      metric.source_tables,
      metric.dimensions,
      mappingText,
    ].join(" "));

    return blob.includes(search);
  });
}

function renderMetricList() {
  const metrics = getFilteredMetrics();
  els.filteredMetricCount.textContent = metrics.length;

  if (!metrics.length) {
    els.metricList.innerHTML = `<div class="empty-state">没有匹配结果，可以换一个关键词或放宽筛选条件。</div>`;
    clearDetail();
    return;
  }

  if (!state.selectedMetricId || !metrics.some((item) => item.metric_id === state.selectedMetricId)) {
    state.selectedMetricId = metrics[0].metric_id;
  }

  els.metricList.innerHTML = metrics
    .map((metric) => {
      const activeClass = metric.metric_id === state.selectedMetricId ? "active" : "";
      return `
        <article class="metric-item ${activeClass}" data-id="${metric.metric_id}">
          <h3>${metric.metric_name}</h3>
          <div class="metric-meta">
            <div>${metric.module} / ${metric.submodule}</div>
            <div>${metric.metric_type} · ${metric.priority} · ${metric.status}</div>
            <div>${metric.grain}</div>
          </div>
        </article>
      `;
    })
    .join("");

  els.metricList.querySelectorAll(".metric-item").forEach((item) => {
    item.addEventListener("click", () => {
      state.selectedMetricId = item.dataset.id;
      renderMetricList();
      renderDetail();
    });
  });

  renderDetail();
}

function clearDetail() {
  els.detailTitle.textContent = "请选择左侧指标";
  els.detailTags.innerHTML = "";
  els.detailBody.className = "detail-grid empty-state";
  els.detailBody.textContent = "选择一个指标后，这里会展示定义、公式、SQL 建议、来源表、建议分析维度以及字段映射。";
  els.mappingTableWrap.innerHTML = "";
  els.lineageWrap.className = "lineage-wrap empty-state";
  els.lineageWrap.textContent = "选择指标后展示字段到指标的血缘链路。";
}

function renderDetail() {
  const metric = state.catalog.metrics.find((item) => item.metric_id === state.selectedMetricId);
  if (!metric) {
    clearDetail();
    return;
  }

  els.detailTitle.textContent = metric.metric_name;
  els.detailTags.innerHTML = [
    metric.module,
    metric.submodule,
    metric.metric_type,
    metric.priority,
    metric.status,
  ]
    .map((tag) => `<span class="tag" style="background:${moduleColors[metric.module] || "#f5ead2"}">${tag}</span>`)
    .join("");

  const blocks = [
    { label: "指标定义", value: metric.definition },
    { label: "业务公式", value: metric.formula },
    { label: "SQL 口径建议", value: metric.sql_rule },
    { label: "来源表", value: metric.source_tables },
    { label: "统计口径", value: `${metric.period} · ${metric.grain}` },
    { label: "建议分析维度", value: metric.dimensions },
    { label: "负责人", value: metric.owner },
    { label: "备注", value: metric.notes || "无" },
  ];

  els.detailBody.className = "detail-grid";
  els.detailBody.innerHTML = blocks
    .map(
      (item, index) => `
        <section class="detail-block ${index >= 6 ? "full" : ""}">
          <p class="detail-label">${item.label}</p>
          <p class="detail-value">${item.value}</p>
        </section>
      `
    )
    .join("");

  renderMappingTable(metric.metric_id);
  renderLineage(metric.metric_id);
}

function renderMappingTable(metricId) {
  const mappings = state.catalog.mappings.filter((item) => item.metric_id === metricId);
  if (!mappings.length) {
    els.mappingTableWrap.innerHTML = `<div class="empty-state">当前指标没有映射字段。</div>`;
    return;
  }

  els.mappingTableWrap.innerHTML = `
    <table>
      <thead>
        <tr>
          <th>字段名称</th>
          <th>英文名</th>
          <th>关系角色</th>
          <th>来源表</th>
          <th>来源列</th>
        </tr>
      </thead>
      <tbody>
        ${mappings
          .map(
            (item) => `
              <tr>
                <td>${item.field_name}</td>
                <td><span class="pill">${item.field_en_name}</span></td>
                <td>${item.relation_role}</td>
                <td>${item.source_table}</td>
                <td>${item.source_column}</td>
              </tr>
            `
          )
          .join("")}
      </tbody>
    </table>
  `;
}

function renderLineage(metricId) {
  const metric = state.catalog.metrics.find((item) => item.metric_id === metricId);
  const mappings = state.catalog.mappings.filter((item) => item.metric_id === metricId);

  if (!metric || !mappings.length) {
    els.lineageWrap.className = "lineage-wrap empty-state";
    els.lineageWrap.textContent = "当前指标没有可展示的血缘关系。";
    return;
  }

  els.lineageWrap.className = "lineage-wrap";
  els.lineageWrap.innerHTML = mappings
    .map(
      (item) => `
        <div class="lineage-row">
          <div class="lineage-box field">
            <strong>${item.source_table}</strong>
            <div>${item.source_column}</div>
          </div>
          <div class="arrow">→</div>
          <div class="lineage-box field">
            <strong>${item.field_name}</strong>
            <div>${item.field_en_name}</div>
          </div>
          <div class="arrow">→</div>
          <div class="lineage-box metric">
            <strong>${metric.metric_name}</strong>
            <div>${item.relation_role}</div>
          </div>
        </div>
      `
    )
    .join("");
}

loadCatalog().catch((error) => {
  console.error(error);
  els.metricList.innerHTML = `<div class="empty-state">加载失败，请先运行 build_catalog.py 生成 data/catalog.js。</div>`;
});
