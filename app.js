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
  siteText: /TSB[^_\s]*分行|台新證券[^_\s]*收付處|新竹收付處|桃園收付處/g,
};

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
};

const analyzeButton = document.getElementById("analyzeButton");
const statusText = document.getElementById("statusText");
const resultsSection = document.getElementById("resultsSection");
const summaryGrid = document.getElementById("summaryGrid");
const candidatePanels = document.getElementById("candidatePanels");
const excelPanel = document.getElementById("excelPanel");
const presentationPanel = document.getElementById("presentationPanel");
const structurePanel = document.getElementById("structurePanel");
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
  renderSummary(result);
  renderCandidates(result);
  renderDiffPanels(result);
  renderStructure(result);
  renderDownloads(result);
  resultsSection.classList.remove("hidden");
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

  const markdown = buildMarkdownReport(result);
  const json = JSON.stringify(result, null, 2);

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

function buildMarkdownReport(result) {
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
