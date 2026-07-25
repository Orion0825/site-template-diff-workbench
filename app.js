import JSZip from "https://cdn.jsdelivr.net/npm/jszip@3.10.1/+esm";

const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
};

const REGEX = {
  ip: /\b(?:\d{1,3}\.){3}\d{1,3}\b/g,
  host: /\b(?:R\d+[A-Z]-Core|FW\d+[A-Z])\b/gi,
  port: /\b(?:Gi|GigabitEthernet)\d+(?:\/\d+){1,3}\b/gi,
  vlan: /\bvlan\s+[\d, -]+\b/gi,
  roomName: /[\u4e00-\u9fffA-Za-z0-9]+機房/g,
  siteText: /(?:TSB)?[\u4e00-\u9fffA-Za-z0-9]+分行台新證券[\u4e00-\u9fffA-Za-z0-9]+收付處|(?:TSB)?[\u4e00-\u9fffA-Za-z0-9]+分行|台新證券[\u4e00-\u9fffA-Za-z0-9]+收付處|[\u4e00-\u9fffA-Za-z0-9]+收付處/g,
};

const IP_VALUE_PATTERN = String.raw`(?:\d{1,3}\.){3}\d{1,3}(?:\/\d{1,2})?`;
const FIELD_ORDER = [
  "site_name",
  "branch_name",
  "securities_office_name",
  "room_name",
  "core_hostname",
  "firewall_hostname",
  "loopback_ip",
  "primary_wan_ip",
  "primary_wan_peer_ip",
  "secondary_wan_ip",
  "secondary_wan_peer_ip",
  "vlan4_network",
  "vlan21_network",
  "vlan4_ip",
  "vlan21_ip",
  "core_vlan31_ip",
  "core_vlan32_ip",
  "firewall_vlan31_ip",
  "firewall_vlan32_ip",
];

const FIXED_RULES = [
  {
    title: "VLAN 標示",
    body: "模板只保留 VLAN 編號，例如 VLAN 4、VLAN 21、VLAN 31、VLAN 32。",
  },
  {
    title: "機房欄位",
    body: "機房名稱改由站點資料直接填入，例如 room_name，不再從地點文字推測。",
  },
];

const fileInputs = {
  sampleXlsx: document.getElementById("sampleXlsx"),
  customXlsx: document.getElementById("customXlsx"),
  samplePptx: document.getElementById("samplePptx"),
  customPptx: document.getElementById("customPptx"),
};

const state = {
  activeTab: "excel",
  latestResult: null,
  downloadUrls: [],
  editorEntries: [],
};

const analyzeButton = document.getElementById("analyzeButton");
const statusText = document.getElementById("statusText");
const resultsSection = document.getElementById("resultsSection");
const summaryGrid = document.getElementById("summaryGrid");
const candidatePanels = document.getElementById("candidatePanels");
const excelPanel = document.getElementById("excelPanel");
const presentationPanel = document.getElementById("presentationPanel");
const structurePanel = document.getElementById("structurePanel");
const editorTableBody = document.getElementById("editorTableBody");
const siteDataPreview = document.getElementById("siteDataPreview");
const templateMappingPreview = document.getElementById("templateMappingPreview");
const downloadActions = document.getElementById("downloadActions");
const downloadMarkdown = document.getElementById("downloadMarkdown");
const downloadJson = document.getElementById("downloadJson");

Object.values(fileInputs).forEach((input) => input.addEventListener("change", syncFileNames));
analyzeButton.addEventListener("click", handleAnalyze);
document.getElementById("excelTab").addEventListener("click", () => setActiveTab("excel"));
document.getElementById("pptTab").addEventListener("click", () => setActiveTab("presentation"));

syncFileNames();
renderRules();

async function handleAnalyze() {
  const missing = Object.entries(fileInputs).find(([, input]) => !input.files?.[0]);
  if (missing) {
    setStatus("請先完整上傳四份檔案。", "error");
    return;
  }

  analyzeButton.disabled = true;
  setStatus("分析中，正在解析 Excel 與 PowerPoint...", "busy");

  try {
    const [sampleXlsx, customXlsx, samplePptx, customPptx] = await Promise.all([
      fileInputs.sampleXlsx.files[0].arrayBuffer(),
      fileInputs.customXlsx.files[0].arrayBuffer(),
      fileInputs.samplePptx.files[0].arrayBuffer(),
      fileInputs.customPptx.files[0].arrayBuffer(),
    ]);

    const result = await analyzeSiteTemplates({
      sampleXlsx: { file: fileInputs.sampleXlsx.files[0], buffer: sampleXlsx },
      customXlsx: { file: fileInputs.customXlsx.files[0], buffer: customXlsx },
      samplePptx: { file: fileInputs.samplePptx.files[0], buffer: samplePptx },
      customPptx: { file: fileInputs.customPptx.files[0], buffer: customPptx },
    });

    state.latestResult = result;
    renderResult(result);
    setStatus("分析完成，可以下載 Markdown 或 JSON 結果。", "success");
  } catch (error) {
    console.error(error);
    setStatus(`分析失敗：${error.message}`, "error");
  } finally {
    analyzeButton.disabled = false;
  }
}

function renderRules() {
  const introRules = document.querySelector(".rule-stack");
  introRules.innerHTML = "";
  FIXED_RULES.forEach((rule) => {
    const article = document.createElement("article");
    article.className = "rule-block";
    article.innerHTML = `<h3>${escapeHtml(rule.title)}</h3><p>${escapeHtml(rule.body)}</p>`;
    introRules.appendChild(article);
  });
}

function renderResult(result) {
  state.editorEntries = buildEditorEntries(result);
  renderEditor();
  renderSummary(result);
  renderCandidates(result);
  renderDiffPanels(result);
  renderStructure(result);
  renderDownloads();
  resultsSection.classList.remove("hidden");
}

function renderEditor() {
  if (!state.editorEntries.length) {
    editorTableBody.innerHTML = `
      <tr>
        <td colspan="5">
          <p class="empty-state">目前沒有可以整理成模板欄位的差異。</p>
        </td>
      </tr>`;
    renderEditorPreview();
    return;
  }

  editorTableBody.innerHTML = state.editorEntries
    .map(
      (entry, index) => `
        <tr>
          <td>
            <input class="table-input" type="text" value="${escapeAttribute(entry.fieldName)}" data-editor-index="${index}" data-editor-prop="fieldName">
          </td>
          <td>
            <span class="cell-tag">${escapeHtml(entry.category)}</span>
          </td>
          <td>
            <code>${escapeHtml(entry.templateValue)}</code>
          </td>
          <td>
            <input class="table-input" type="text" value="${escapeAttribute(entry.currentValue)}" data-editor-index="${index}" data-editor-prop="currentValue">
          </td>
          <td>
            <div class="count-stack">
              <strong>${entry.count}</strong>
              <span>${escapeHtml(entry.locations.slice(0, 2).join(" / "))}${entry.locations.length > 2 ? " ..." : ""}</span>
            </div>
          </td>
        </tr>`
    )
    .join("");

  editorTableBody.querySelectorAll(".table-input").forEach((input) => {
    input.addEventListener("input", handleEditorInput);
  });

  renderEditorPreview();
}

function renderSummary(result) {
  const metrics = [
    ["Excel 差異", result.excel.differences.length],
    ["PowerPoint 差異", result.presentation.differences.length],
    ["PPT 結構差異", result.presentation.slideMetricDifferences.length],
    ["模板候選類別", countCandidateGroups(result)],
  ];

  summaryGrid.innerHTML = metrics
    .map(
      ([label, value]) => `
        <article class="metric-cell">
          <span>${escapeHtml(label)}</span>
          <strong>${escapeHtml(String(value))}</strong>
        </article>`
    )
    .join("");
}

function renderCandidates(result) {
  const panels = [
    ["Excel SOP", result.excel.candidateValues],
    ["PowerPoint 架構圖", result.presentation.candidateValues],
  ];

  candidatePanels.innerHTML = panels
    .map(
      ([title, groups]) => `
        <section class="candidate-panel">
          <header><h3>${escapeHtml(title)}</h3></header>
          <div class="candidate-list">
            ${Object.entries(groups)
              .map(
                ([key, values]) => `
                  <div class="candidate-row">
                    <div class="candidate-key">${escapeHtml(key)}</div>
                    <div class="chip-wrap">
                      ${(values.length ? values : ["無"])
                        .map((value) => `<span class="chip">${escapeHtml(value)}</span>`)
                        .join("")}
                    </div>
                  </div>`
              )
              .join("")}
          </div>
        </section>`
    )
    .join("");
}

function renderDiffPanels(result) {
  excelPanel.innerHTML = renderDiffTable(result.excel.differences);
  presentationPanel.innerHTML = renderDiffTable(result.presentation.differences);
  setActiveTab(state.activeTab);
}

function renderStructure(result) {
  const slideSummary = renderStructureTable(result.presentation.sample.slideMetrics, result.presentation.customized.slideMetrics);
  const slideDiffs = result.presentation.slideMetricDifferences.length
    ? renderSlideDiffs(result.presentation.slideMetricDifferences)
    : `<p class="empty-state">PowerPoint 文字與物件計數一致。</p>`;

  structurePanel.innerHTML = `
    <div class="structure-summary">
      <section class="structure-card">
        <header><h3>sample 結構</h3></header>
        ${slideSummary.sample}
      </section>
      <section class="structure-card">
        <header><h3>custom 結構</h3></header>
        ${slideSummary.customized}
      </section>
    </div>
    <section class="structure-card">
      <header><h3>結構差異</h3></header>
      <div class="structure-body">${slideDiffs}</div>
    </section>`;
}

function renderDownloads(result) {
  cleanupDownloads();

  const markdown = buildMarkdownReport(state.latestResult, state.editorEntries);
  const json = JSON.stringify(buildEditorExportPayload(), null, 2);

  const markdownUrl = URL.createObjectURL(new Blob([markdown], { type: "text/markdown;charset=utf-8" }));
  const jsonUrl = URL.createObjectURL(new Blob([json], { type: "application/json;charset=utf-8" }));

  state.downloadUrls = [markdownUrl, jsonUrl];

  downloadMarkdown.href = markdownUrl;
  downloadJson.href = jsonUrl;
  downloadActions.classList.remove("hidden");
}

function renderDiffTable(differences) {
  if (!differences.length) {
    return `<p class="empty-state">沒有差異。</p>`;
  }

  return `
    <table class="diff-table">
      <thead>
        <tr>
          <th>位置</th>
          <th>sample</th>
          <th>custom</th>
        </tr>
      </thead>
      <tbody>
        ${differences
          .map(
            (diff) => `
              <tr>
                <td><code>${escapeHtml(diff.location)}</code></td>
                <td><code>${escapeHtml(diff.sample)}</code></td>
                <td><code>${escapeHtml(diff.customized)}</code></td>
              </tr>`
          )
          .join("")}
      </tbody>
    </table>`;
}

function renderStructureTable(sampleMetrics, customMetrics) {
  return {
    sample: buildMetricTable(sampleMetrics),
    customized: buildMetricTable(customMetrics),
  };
}

function buildMetricTable(metrics) {
  return `
    <table class="structure-table">
      <thead>
        <tr>
          <th>Slide</th>
          <th>Text</th>
          <th>Shapes</th>
          <th>Pictures</th>
          <th>Connectors</th>
        </tr>
      </thead>
      <tbody>
        ${metrics
          .map(
            (metric) => `
              <tr>
                <td><code>${metric.slide}</code></td>
                <td><code>${metric.textParagraphs}</code></td>
                <td><code>${metric.shapes}</code></td>
                <td><code>${metric.pictures}</code></td>
                <td><code>${metric.connectors}</code></td>
              </tr>`
          )
          .join("")}
      </tbody>
    </table>`;
}

function renderSlideDiffs(differences) {
  return `
    <table class="structure-table">
      <thead>
        <tr>
          <th>Slide</th>
          <th>欄位</th>
          <th>sample</th>
          <th>custom</th>
        </tr>
      </thead>
      <tbody>
        ${differences
          .flatMap((item) =>
            Object.entries(item.differences).map(
              ([key, values]) => `
                <tr>
                  <td><code>${item.slide}</code></td>
                  <td><code>${escapeHtml(key)}</code></td>
                  <td><code>${escapeHtml(String(values.sample))}</code></td>
                  <td><code>${escapeHtml(String(values.customized))}</code></td>
                </tr>`
            )
          )
          .join("")}
      </tbody>
    </table>`;
}

async function analyzeSiteTemplates(files) {
  const [sampleWorkbook, customWorkbook, samplePresentation, customPresentation] = await Promise.all([
    extractWorkbook(files.sampleXlsx.file.name, files.sampleXlsx.buffer),
    extractWorkbook(files.customXlsx.file.name, files.customXlsx.buffer),
    extractPresentation(files.samplePptx.file.name, files.samplePptx.buffer),
    extractPresentation(files.customPptx.file.name, files.customPptx.buffer),
  ]);

  const excelDifferences = compareRecords(sampleWorkbook.records, customWorkbook.records, ["sheet", "cell"]);
  const presentationDifferences = compareRecords(
    samplePresentation.records,
    customPresentation.records,
    ["slide", "textIndex"]
  );

  return {
    generatedAt: new Date().toISOString(),
    fixedRules: FIXED_RULES,
    inputs: {
      sampleXlsx: files.sampleXlsx.file.name,
      customXlsx: files.customXlsx.file.name,
      samplePptx: files.samplePptx.file.name,
      customPptx: files.customPptx.file.name,
    },
    excel: {
      sample: omitRecords(sampleWorkbook),
      customized: omitRecords(customWorkbook),
      differences: excelDifferences,
      candidateValues: summarizeCandidateValues(excelDifferences),
    },
    presentation: {
      sample: omitRecords(samplePresentation),
      customized: omitRecords(customPresentation),
      differences: presentationDifferences,
      slideMetricDifferences: compareSlideMetrics(samplePresentation.slideMetrics, customPresentation.slideMetrics),
      candidateValues: summarizeCandidateValues(presentationDifferences),
    },
    warnings: [],
  };
}

function buildEditorEntries(result) {
  const rawEntries = [];

  collectEntriesFromDifferences(result.excel.differences, rawEntries);
  collectEntriesFromDifferences(result.presentation.differences, rawEntries);

  const grouped = new Map();
  rawEntries.forEach((entry) => {
    const key = entry.fieldName;
    const existing = grouped.get(key);
    if (existing) {
      existing.count += 1;
      existing.locations.push(entry.location);
      mergeVariant(existing.variants, entry);
      return;
    }
    const variants = [];
    mergeVariant(variants, entry);
    grouped.set(key, {
      id: key,
      fieldName: entry.fieldName,
      category: entry.category,
      count: 1,
      locations: [entry.location],
      variants,
    });
  });

  const deduped = [...grouped.values()].map((entry) => {
    entry.locations = [...new Set(entry.locations)];
    const preferredVariant = selectPreferredVariant(entry.fieldName, entry.variants);
    entry.templateValue = preferredVariant?.templateValue || "";
    entry.currentValue = preferredVariant?.currentValue || "";
    entry.category = normalizeEntryCategory(entry.fieldName, preferredVariant?.category || entry.category);
    entry.variants.sort((left, right) => right.count - left.count || left.templateValue.localeCompare(right.templateValue, "zh-Hant"));
    return entry;
  });

  return deduped.sort(compareEditorEntries);
}

function mergeVariant(variants, entry) {
  const existing = variants.find(
    (variant) => variant.templateValue === entry.templateValue && variant.currentValue === entry.currentValue
  );
  if (existing) {
    existing.count += 1;
    existing.locations.push(entry.location);
    return;
  }
  variants.push({
    category: entry.category,
    templateValue: entry.templateValue,
    currentValue: entry.currentValue,
    count: 1,
    locations: [entry.location],
  });
}

function selectPreferredVariant(fieldName, variants) {
  if (!variants.length) {
    return null;
  }
  const preferredMode = preferredValueMode(fieldName);
  const sorted = [...variants].sort((left, right) => {
    const leftScore = scoreVariant(left, preferredMode);
    const rightScore = scoreVariant(right, preferredMode);
    if (leftScore !== rightScore) {
      return rightScore - leftScore;
    }
    if (left.count !== right.count) {
      return right.count - left.count;
    }
    return left.templateValue.localeCompare(right.templateValue, "zh-Hant");
  });
  return sorted[0];
}

function preferredValueMode(fieldName) {
  if (["primary_wan_peer_ip", "secondary_wan_peer_ip", "vlan4_ip", "vlan21_ip", "firewall_vlan31_ip", "firewall_vlan32_ip"].includes(fieldName)) {
    return "plain";
  }
  if (fieldName.endsWith("_network") || ["loopback_ip", "primary_wan_ip", "secondary_wan_ip", "core_vlan31_ip", "core_vlan32_ip"].includes(fieldName)) {
    return "cidr";
  }
  return "any";
}

function scoreVariant(variant, preferredMode) {
  const hasMask = variant.currentValue.includes("/") || variant.templateValue.includes("/");
  if (preferredMode === "plain") {
    return hasMask ? 1 : 3;
  }
  if (preferredMode === "cidr") {
    return hasMask ? 3 : 1;
  }
  return hasMask ? 2 : 2;
}

function normalizeEntryCategory(fieldName, category) {
  if (/_hostname$/.test(fieldName)) {
    return "device";
  }
  if (/_ip$/.test(fieldName) || /_network$/.test(fieldName)) {
    return "network";
  }
  if (/_name$/.test(fieldName)) {
    return "site";
  }
  return category;
}

function collectEntriesFromDifferences(differences, collector) {
  differences.forEach((diff) => {
    extractReplacementPairs(diff).forEach((pair) => {
      collector.push({
        location: diff.location,
        category: pair.category,
        fieldName: suggestFieldName(pair, diff),
        templateValue: pair.templateValue,
        currentValue: pair.currentValue,
      });
    });
  });
}

function extractReplacementPairs(diff) {
  const structured = extractStructuredPairs(diff);
  const coveredFields = new Set(structured.map((entry) => entry.fieldName));
  const fallback = extractFallbackPairs(diff, coveredFields);
  return dedupePairs([...structured, ...fallback]);
}

function extractStructuredPairs(diff) {
  const sampleEntries = extractStructuredEntries(diff.sample);
  const customEntries = extractStructuredEntries(diff.customized);
  const groupedSample = groupByFieldName(sampleEntries);
  const groupedCustom = groupByFieldName(customEntries);
  const fieldNames = [...new Set([...groupedSample.keys(), ...groupedCustom.keys()])];
  const pairs = [];

  fieldNames.forEach((fieldName) => {
    const sampleMatches = groupedSample.get(fieldName) || [];
    const customMatches = groupedCustom.get(fieldName) || [];
    const length = Math.min(sampleMatches.length, customMatches.length);
    for (let index = 0; index < length; index += 1) {
      const sampleEntry = sampleMatches[index];
      const customEntry = customMatches[index];
      if (!sampleEntry || !customEntry || sampleEntry.value === customEntry.value) {
        continue;
      }
      const refinedFieldName = refineStructuredFieldName(fieldName, diff, sampleEntry.value, customEntry.value);
      pairs.push({
        category: sampleEntry.category,
        fieldName: refinedFieldName,
        templateValue: sampleEntry.value,
        currentValue: customEntry.value,
      });
    }
  });

  return pairs;
}

function refineStructuredFieldName(fieldName, diff, templateValue, currentValue) {
  const context = `${diff.sample}\n${diff.customized}`;
  if (fieldName === "vlan31_ip") {
    if (/管理介面/.test(context) || /^裝機SOP\|[DE]14$/.test(diff.location) || diff.location === "2|61") {
      return "firewall_vlan31_ip";
    }
    if (diff.location === "2|10") {
      return "core_vlan31_ip";
    }
  }
  if (fieldName === "vlan32_ip") {
    if (/管理介面/.test(context) || /^裝機SOP\|[DE]14$/.test(diff.location) || diff.location === "2|64") {
      return "firewall_vlan32_ip";
    }
    if (diff.location === "2|11") {
      return "core_vlan32_ip";
    }
  }
  return fieldName;
}

function extractStructuredEntries(text) {
  const entries = new Map();

  captureStructuredEntry(entries, text, "site", "site_name", [
    /((?:TSB)?[\u4e00-\u9fffA-Za-z0-9]+分行台新證券[\u4e00-\u9fffA-Za-z0-9]+收付處)/i,
  ]);
  captureStructuredEntry(entries, text, "site", "branch_name", [
    /(?:TSB)?([\u4e00-\u9fffA-Za-z0-9]+分行)/i,
  ]);
  captureStructuredEntry(entries, text, "site", "securities_office_name", [
    /(台新證券[\u4e00-\u9fffA-Za-z0-9]+收付處)/i,
  ]);
  captureStructuredEntry(entries, text, "site", "room_name", [new RegExp(`(${REGEX.roomName.source})`, "i")], {
    normalize: (value) => value.replace(/^接/, ""),
  });

  captureStructuredEntry(entries, text, "device", "core_hostname", [/(?:交換器|設備名稱)[：:]\s*(R\d+[A-Z]-Core)\b/i]);
  captureStructuredEntry(entries, text, "device", "firewall_hostname", [/(?:設備名稱|防火牆)[：:\s]+(FW\d+[A-Z])\b/i]);

  captureStructuredEntry(entries, text, "network", "loopback_ip", [new RegExp(`Loopback0(?:-IP)?[：:]\\s*(${IP_VALUE_PATTERN})`, "i")]);
  captureStructuredEntry(entries, text, "network", "primary_wan_ip", [
    new RegExp(`(?:GigabitEthernet1\\/0\\/24|Gi1\\/0\\/24)\\s*IP[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
  ]);
  captureStructuredEntry(entries, text, "network", "secondary_wan_ip", [
    new RegExp(`(?:GigabitEthernet1\\/0\\/23|Gi1\\/0\\/23)\\s*IP[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
  ]);
  captureStructuredEntry(entries, text, "network", "primary_wan_peer_ip", [
    new RegExp(`第一條專線[\\s\\S]{0,140}?區域中心端WAN IP\\s*[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
    new RegExp(`(?:Gi1\\/0\\/24|GigabitEthernet1\\/0\\/24)[\\s\\S]{0,140}?區域中心端WAN IP\\s*[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
  ]);
  captureStructuredEntry(entries, text, "network", "secondary_wan_peer_ip", [
    new RegExp(`第二條專線[\\s\\S]{0,140}?區域中心端WAN IP\\s*[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
    new RegExp(`(?:Gi1\\/0\\/23|GigabitEthernet1\\/0\\/23)[\\s\\S]{0,140}?區域中心端WAN IP\\s*[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
  ]);

  [4, 21, 31, 32].forEach((vlanId) => {
    captureStructuredEntry(entries, text, "network", `vlan${vlanId}_network`, [
      new RegExp(`Vlan\\s*${vlanId}\\s*網段IP[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
    ]);
    captureStructuredEntry(entries, text, "network", `vlan${vlanId}_ip`, [
      new RegExp(`Vlan\\s*${vlanId}(?!\\s*網段IP)(?:\\([^)]*\\))?[：:]\\s*(${IP_VALUE_PATTERN})`, "i"),
      new RegExp(`(?:Ping|ping)[^\\n]*?Vlan\\s*${vlanId}\\s+(${IP_VALUE_PATTERN})`, "i"),
    ]);
  });

  return [...entries.values()];
}

function captureStructuredEntry(entries, text, category, fieldName, patterns, options = {}) {
  for (const pattern of patterns) {
    const match = text.match(pattern);
    const rawValue = match?.[1];
    if (!rawValue) {
      continue;
    }
    const value = options.normalize ? options.normalize(rawValue) : rawValue.replace(/^TSB/, "");
    const candidate = {
      category,
      fieldName,
      value,
    };
    const existing = entries.get(fieldName);
    if (!existing || shouldReplaceStructuredEntry(existing, candidate)) {
      entries.set(fieldName, candidate);
    }
    return;
  }
}

function shouldReplaceStructuredEntry(existing, candidate) {
  const existingHasMask = existing.value.includes("/");
  const candidateHasMask = candidate.value.includes("/");
  if (candidateHasMask !== existingHasMask) {
    return candidateHasMask;
  }
  return candidate.value.length > existing.value.length;
}

function groupByFieldName(entries) {
  const grouped = new Map();
  entries.forEach((entry) => {
    if (!grouped.has(entry.fieldName)) {
      grouped.set(entry.fieldName, []);
    }
    grouped.get(entry.fieldName).push(entry);
  });
  return grouped;
}

function extractFallbackPairs(diff, coveredFields) {
  const entries = [];
  const categories = [
    ["host", REGEX.host],
    ["room_name", REGEX.roomName],
    ["site_text", REGEX.siteText],
  ];

  categories.forEach(([category, regex]) => {
    const sampleMatches = matchOrdered(diff.sample, regex, category);
    const customMatches = matchOrdered(diff.customized, regex, category);
    const length = Math.min(sampleMatches.length, customMatches.length);
    for (let index = 0; index < length; index += 1) {
      const templateValue = sampleMatches[index];
      const currentValue = customMatches[index];
      if (!templateValue || !currentValue || templateValue === currentValue) {
        continue;
      }
      const fieldName = suggestFieldName(
        {
          category,
          templateValue,
          currentValue,
        },
        diff
      );
      if (coveredFields.has(fieldName)) {
        continue;
      }
      entries.push({
        category,
        fieldName,
        templateValue,
        currentValue,
      });
    }
  });

  return entries;
}

function matchOrdered(text, regex, category) {
  const cloned = new RegExp(regex.source, regex.flags);
  return [...text.matchAll(cloned)].map((match) => normalizeCandidate(category, match[0]));
}

function normalizeCandidate(category, value) {
  if (category === "room_name") {
    return value.replace(/^接/, "");
  }
  if (category === "vlan") {
    return value.toLowerCase();
  }
  return value;
}

function dedupePairs(entries) {
  const seen = new Set();
  return entries.filter((entry) => {
    const key = `${entry.category}|${entry.templateValue}|${entry.currentValue}`;
    if (seen.has(key)) {
      return false;
    }
    seen.add(key);
    return true;
  });
}

function suggestFieldName(pair, diff) {
  const context = `${diff.sample}\n${diff.customized}`;
  if (pair.category === "host") {
    if (/^-?FW/i.test(pair.templateValue)) return "firewall_hostname";
    if (/-Core$/i.test(pair.templateValue)) return "core_hostname";
    return "host_name";
  }
  if (pair.category === "room_name") {
    return "room_name";
  }
  if (pair.category === "site_text") {
    if (/分行/.test(pair.templateValue) && /台新證券/.test(pair.templateValue) && /收付處/.test(pair.templateValue)) return "site_name";
    if (/分行/.test(pair.templateValue)) return "branch_name";
    if (/台新證券/.test(pair.templateValue) && /收付處/.test(pair.templateValue)) return "securities_office_name";
    return /收付處/.test(pair.templateValue) ? "office_name" : "site_text_value";
  }
  if (/Loopback0/i.test(context)) return "loopback_ip";
  return "field_value";
}

function compareEditorEntries(left, right) {
  const leftRank = fieldRank(left.fieldName);
  const rightRank = fieldRank(right.fieldName);
  if (leftRank !== rightRank) {
    return leftRank - rightRank;
  }
  return left.fieldName.localeCompare(right.fieldName, "zh-Hant");
}

function fieldRank(fieldName) {
  const baseName = fieldName.replace(/_\d+$/, "");
  const index = FIELD_ORDER.indexOf(baseName);
  return index === -1 ? FIELD_ORDER.length : index;
}

function handleEditorInput(event) {
  const index = Number(event.target.dataset.editorIndex);
  const prop = event.target.dataset.editorProp;
  if (!Number.isFinite(index) || !prop) {
    return;
  }
  state.editorEntries[index][prop] = event.target.value.trim() || event.target.value;
  renderEditorPreview();
  renderDownloads();
}

function renderEditorPreview() {
  const payload = buildEditorExportPayload();
  siteDataPreview.textContent = JSON.stringify(payload.siteData, null, 2);
  templateMappingPreview.textContent = JSON.stringify(payload.templateMappings, null, 2);
}

function buildEditorExportPayload() {
  const siteData = {};
  const templateMappings = [];

  state.editorEntries.forEach((entry) => {
    if (!entry.fieldName) {
      return;
    }
    siteData[entry.fieldName] = entry.currentValue;
    templateMappings.push({
      field: entry.fieldName,
      category: entry.category,
      template: entry.templateValue,
      current: entry.currentValue,
      count: entry.count,
      locations: entry.locations,
      variants: entry.variants.map((variant) => ({
        template: variant.templateValue,
        current: variant.currentValue,
        count: variant.count,
        locations: variant.locations,
      })),
    });
  });

  return {
    generatedAt: state.latestResult?.generatedAt || new Date().toISOString(),
    inputs: state.latestResult?.inputs || {},
    fixedRules: FIXED_RULES,
    siteData,
    templateMappings,
  };
}

async function extractWorkbook(fileName, buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const workbookXml = await getZipText(zip, "xl/workbook.xml");
  const workbookRelsXml = await getZipText(zip, "xl/_rels/workbook.xml.rels");
  const sharedStringsXml = await getZipText(zip, "xl/sharedStrings.xml", true);

  const workbookDoc = parseXml(workbookXml);
  const workbookRelsDoc = parseXml(workbookRelsXml);
  const sharedStrings = sharedStringsXml ? extractSharedStrings(parseXml(sharedStringsXml)) : [];
  const relMap = new Map(
    [...workbookRelsDoc.getElementsByTagNameNS("*", "Relationship")].map((node) => [
      node.getAttribute("Id"),
      node.getAttribute("Target"),
    ])
  );

  const sheets = [];
  const records = [];

  [...workbookDoc.getElementsByTagNameNS("*", "sheet")].forEach((sheetNode) => {
    const name = sheetNode.getAttribute("name") || "Sheet";
    const relationId = sheetNode.getAttributeNS(NS.r, "id") || sheetNode.getAttribute("r:id");
    const target = relMap.get(relationId);
    if (!target) return;
    const worksheetPath = `xl/${target.replace(/^\/+/, "")}`;
    sheets.push({ name, worksheetPath });
  });

  for (const sheet of sheets) {
    const worksheetText = await getZipText(zip, sheet.worksheetPath);
    const worksheetDoc = parseXml(worksheetText);
    const cellNodes = [...worksheetDoc.getElementsByTagNameNS("*", "c")];
    const cells = [];
    for (const cellNode of cellNodes) {
      const value = extractWorksheetCellValue(cellNode, sharedStrings);
      if (!value) continue;
      const cell = cellNode.getAttribute("r") || "";
      const record = { sheet: sheet.name, cell, value };
      records.push(record);
      cells.push(record);
    }
    sheet.maxRow = getDimensionMax(sheet.worksheetPath, worksheetDoc, "row");
    sheet.maxColumn = getDimensionMax(sheet.worksheetPath, worksheetDoc, "column");
    sheet.nonEmptyCells = cells.length;
    sheet.mergedRanges = [...worksheetDoc.getElementsByTagNameNS("*", "mergeCell")].map((node) => node.getAttribute("ref"));
    sheet.cells = cells;
  }

  return {
    path: fileName,
    sheetCount: sheets.length,
    sheets,
    records,
  };
}

async function extractPresentation(fileName, buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const slideEntries = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => slideNumber(a) - slideNumber(b));

  const records = [];
  const slideMetrics = [];

  for (const entry of slideEntries) {
    const xml = await getZipText(zip, entry);
    const doc = parseXml(xml);
    const slide = slideNumber(entry);
    const paragraphs = [...doc.getElementsByTagNameNS(NS.a, "p")]
      .map((paragraph) => collectText(paragraph))
      .map((value) => stringify(value))
      .filter(Boolean);

    paragraphs.forEach((value, index) => {
      records.push({ slide, textIndex: index + 1, value });
    });

    slideMetrics.push({
      slide,
      textParagraphs: doc.getElementsByTagNameNS(NS.a, "t").length,
      shapes: doc.getElementsByTagNameNS(NS.p, "sp").length,
      pictures: doc.getElementsByTagNameNS(NS.p, "pic").length,
      connectors: doc.getElementsByTagNameNS(NS.p, "cxnSp").length,
      groups: doc.getElementsByTagNameNS(NS.p, "grpSp").length,
      graphicFrames: doc.getElementsByTagNameNS(NS.p, "graphicFrame").length,
    });
  }

  return {
    path: fileName,
    slideCount: slideEntries.length,
    slideMetrics,
    records,
  };
}

function extractSharedStrings(doc) {
  return [...doc.getElementsByTagNameNS("*", "si")].map((node) => stringify(collectText(node)));
}

function extractWorksheetCellValue(cellNode, sharedStrings) {
  const type = cellNode.getAttribute("t");
  if (type === "inlineStr") {
    const inline = cellNode.getElementsByTagNameNS("*", "is")[0];
    return inline ? stringify(collectText(inline)) : "";
  }

  const valueNode = cellNode.getElementsByTagNameNS("*", "v")[0];
  if (!valueNode?.textContent) {
    return "";
  }
  const raw = stringify(valueNode.textContent);
  if (!raw) {
    return "";
  }
  if (type === "s") {
    return stringify(sharedStrings[Number(raw)] || "");
  }
  return raw;
}

function compareRecords(sampleRecords, customRecords, keys) {
  const sampleMap = new Map(sampleRecords.map((record) => [recordKey(record, keys), record]));
  const customMap = new Map(customRecords.map((record) => [recordKey(record, keys), record]));
  const locations = [...new Set([...sampleMap.keys(), ...customMap.keys()])].sort(locationSortKey);

  return locations
    .map((location) => {
      const sample = stringify(sampleMap.get(location)?.value || "");
      const customized = stringify(customMap.get(location)?.value || "");
      if (sample === customized) {
        return null;
      }
      return {
        location,
        sample,
        customized,
        candidates: extractCandidates(sample, customized),
      };
    })
    .filter(Boolean);
}

function compareSlideMetrics(sampleMetrics, customMetrics) {
  const sampleMap = new Map(sampleMetrics.map((metric) => [metric.slide, metric]));
  const customMap = new Map(customMetrics.map((metric) => [metric.slide, metric]));

  return [...new Set([...sampleMap.keys(), ...customMap.keys()])]
    .sort((a, b) => a - b)
    .map((slide) => {
      const sample = sampleMap.get(slide) || {};
      const customized = customMap.get(slide) || {};
      const differences = {};
      for (const key of ["textParagraphs", "shapes", "pictures", "connectors", "groups", "graphicFrames"]) {
        if ((sample[key] ?? null) !== (customized[key] ?? null)) {
          differences[key] = {
            sample: sample[key] ?? null,
            customized: customized[key] ?? null,
          };
        }
      }
      return Object.keys(differences).length ? { slide, differences } : null;
    })
    .filter(Boolean);
}

function extractCandidates(sample, customized) {
  const combined = `${sample}\n${customized}`;
  return {
    ip: uniqueMatches(combined, REGEX.ip),
    host: uniqueMatches(combined, REGEX.host),
    port: uniqueMatches(combined, REGEX.port),
    vlan: uniqueMatches(combined, REGEX.vlan).map((value) => value.toLowerCase()),
    roomName: uniqueMatches(combined, REGEX.roomName).map((value) => value.replace(/^接/, "")),
    siteText: uniqueMatches(combined, REGEX.siteText),
  };
}

function summarizeCandidateValues(differences) {
  const summary = {
    ip: new Set(),
    host: new Set(),
    port: new Set(),
    vlan: new Set(),
    roomName: new Set(),
    siteText: new Set(),
  };

  differences.forEach((diff) => {
    Object.entries(diff.candidates).forEach(([key, values]) => {
      values.forEach((value) => summary[key].add(value));
    });
  });

  return {
    ip: sortAlpha([...summary.ip]),
    host: sortAlpha([...summary.host]),
    port: sortAlpha([...summary.port]),
    vlan: sortAlpha([...summary.vlan]),
    room_name: sortAlpha([...summary.roomName]),
    site_text: sortAlpha([...summary.siteText]),
  };
}

function buildMarkdownReport(result, editorEntries = []) {
  const excelDiffs = result.excel.differences;
  const pptDiffs = result.presentation.differences;

  const lines = [
    "# 收付處文件模板差異報告",
    "",
    "## 結論",
    "",
    "- Excel SOP 與 PowerPoint 架構圖都可整理為同一組模板規則與站點變數。",
    "- VLAN 區塊只保留 VLAN 編號，機房名稱由站點資料直接填入。",
    "- 網頁版分析在瀏覽器端完成，適合直接掛到 GitHub Pages。",
    "",
    "## 結構摘要",
    "",
    `- Excel：sample ${result.excel.sample.sheetCount} sheet；custom ${result.excel.customized.sheetCount} sheet；差異儲存格 ${excelDiffs.length} 個。`,
    `- PowerPoint：sample ${result.presentation.sample.slideCount} slides；custom ${result.presentation.customized.slideCount} slides；差異文字段落 ${pptDiffs.length} 個。`,
    `- PowerPoint 結構差異：${result.presentation.slideMetricDifferences.length} 張投影片。`,
    "",
    "## 已確認模板規則",
    "",
    ...result.fixedRules.map((rule) => `- ${rule.title}：${rule.body}`),
    "",
    "## 模板編輯欄位",
    "",
    "| 欄位名 | 類型 | 模板值 | 目前值 | 出現次數 |",
    "| --- | --- | --- | --- | --- |",
    ...editorEntries.map((entry) =>
      markdownRow([
        entry.fieldName,
        entry.category,
        compact(entry.templateValue, 120),
        compact(entry.currentValue, 120),
        String(entry.count),
      ])
    ),
    "",
    "## 站點變數候選",
    "",
    "### Excel",
    "",
    ...Object.entries(result.excel.candidateValues).map(([key, values]) => `- ${key}: ${values.join("、") || "無"}`),
    "",
    "### PowerPoint",
    "",
    ...Object.entries(result.presentation.candidateValues).map(([key, values]) => `- ${key}: ${values.join("、") || "無"}`),
    "",
    "## Excel 差異",
    "",
    "| 位置 | sample | custom |",
    "| --- | --- | --- |",
    ...excelDiffs.map((diff) => markdownRow([diff.location, compact(diff.sample), compact(diff.customized)])),
    "",
    "## PowerPoint 差異",
    "",
    "| 位置 | sample | custom |",
    "| --- | --- | --- |",
    ...pptDiffs.map((diff) => markdownRow([diff.location, compact(diff.sample), compact(diff.customized)])),
    "",
  ];

  return lines.join("\n");
}

function recordKey(record, keys) {
  return keys.map((key) => String(record[key] ?? "")).join("|");
}

function locationSortKey(left, right) {
  const a = parseLocation(left);
  const b = parseLocation(right);
  return compareTuple(a, b);
}

function parseLocation(location) {
  return location.split("|").flatMap((part) => {
    if (/^\d+$/.test(part)) {
      return [Number(part)];
    }
    const cellMatch = /^([A-Z]+)(\d+)$/.exec(part);
    if (cellMatch) {
      return [Number(cellMatch[2]), columnNumber(cellMatch[1])];
    }
    return [part];
  });
}

function compareTuple(left, right) {
  const length = Math.max(left.length, right.length);
  for (let index = 0; index < length; index += 1) {
    const a = left[index];
    const b = right[index];
    if (a === b) continue;
    if (typeof a === "number" && typeof b === "number") {
      return a - b;
    }
    return String(a).localeCompare(String(b), "zh-Hant");
  }
  return 0;
}

function columnNumber(column) {
  return column
    .split("")
    .reduce((total, char) => total * 26 + (char.charCodeAt(0) - 64), 0);
}

function slideNumber(name) {
  const match = /slide(\d+)\.xml$/.exec(name);
  return match ? Number(match[1]) : 0;
}

function omitRecords(payload) {
  const { records, ...rest } = payload;
  return rest;
}

function countCandidateGroups(result) {
  return ["excel", "presentation"]
    .flatMap((scope) => Object.values(result[scope].candidateValues))
    .filter((values) => values.length)
    .length;
}

function stringify(value) {
  return String(value ?? "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
}

function collectText(node) {
  return [...node.getElementsByTagNameNS("*", "t")].map((textNode) => textNode.textContent || "").join("");
}

function parseXml(xmlText) {
  return new DOMParser().parseFromString(xmlText, "application/xml");
}

async function getZipText(zip, path, optional = false) {
  const file = zip.file(path);
  if (!file) {
    if (optional) return "";
    throw new Error(`缺少檔案：${path}`);
  }
  return file.async("text");
}

function uniqueMatches(text, regex) {
  const matches = text.match(regex) || [];
  return sortAlpha([...new Set(matches)]);
}

function sortAlpha(values) {
  return values.sort((a, b) => a.localeCompare(b, "zh-Hant"));
}

function compact(value, limit = 220) {
  const singleLine = stringify(value).replace(/\n/g, " / ");
  return singleLine.length <= limit ? singleLine : `${singleLine.slice(0, limit - 3)}...`;
}

function markdownRow(values) {
  return `| ${values.map((value) => escapePipe(value)).join(" | ")} |`;
}

function escapePipe(value) {
  return String(value).replace(/\|/g, "\\|").replace(/\n/g, "<br>");
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function escapeAttribute(value) {
  return escapeHtml(value).replaceAll("'", "&#39;");
}

function syncFileNames() {
  Object.entries(fileInputs).forEach(([key, input]) => {
    const field = document.querySelector(`[data-file-name-for="${key}"]`);
    field.textContent = input.files?.[0]?.name || "尚未選擇檔案";
  });
}

function setStatus(message, kind) {
  statusText.textContent = message;
  statusText.className = `status-text ${kind}`;
}

function setActiveTab(tabName) {
  state.activeTab = tabName;
  document.getElementById("excelTab").classList.toggle("active", tabName === "excel");
  document.getElementById("pptTab").classList.toggle("active", tabName === "presentation");
  excelPanel.classList.toggle("active", tabName === "excel");
  presentationPanel.classList.toggle("active", tabName === "presentation");
}

function cleanupDownloads() {
  state.downloadUrls.forEach((url) => URL.revokeObjectURL(url));
  state.downloadUrls = [];
}

function getDimensionMax(_sheetPath, worksheetDoc, axis) {
  const dimension = worksheetDoc.getElementsByTagNameNS("*", "dimension")[0]?.getAttribute("ref");
  if (!dimension) {
    return 0;
  }
  const [, end] = dimension.split(":");
  const target = end || dimension;
  const match = /^([A-Z]+)(\d+)$/.exec(target);
  if (!match) {
    return 0;
  }
  return axis === "row" ? Number(match[2]) : columnNumber(match[1]);
}
