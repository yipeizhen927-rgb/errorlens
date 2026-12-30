import readExcelFile from "read-excel-file/browser";
import exampleUrl from "./data/crop_experiment.xlsx?url";
const fields = {
  sample_id: "样本编号",
  field: "地块",
  mean_temp_c: "平均气温 (°C)",
  rainfall_mm: "降雨量 (mm)",
  soil_moisture_pct: "土壤湿度 (%)",
  nitrogen_kg_ha: "施氮量 (kg/ha)",
  irrigated: "是否灌溉",
  actual_yield_t_ha: "实际产量 (t/ha)",
  predicted_yield_t_ha: "预测产量 (t/ha)",
};
const actual = "actual_yield_t_ha",
  pred = "predicted_yield_t_ha";
let upload = null;
let workbook = null;
let loadVersion = 0;
const app = document.querySelector("#app"),
  tip = document.querySelector("#tip");
let records = [],
  selected = null,
  rankScroll = 0,
  page = 0;
const esc = (v) =>
  String(v).replace(
    /[&<>"']/g,
    (c) =>
      ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[
        c
      ],
  );
const paths = {
  upload: "M12 16V3m-5 5 5-5 5 5M4 15v4a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-4",
  plot: "M3 4v16h18M6 15l4-5 4 2 6-7",
  grid: "M4 4h16v16H4zM4 10h16M10 10v10",
  arrow: "M4 12h16m-6-6 6 6-6 6",
  link: "m9 15 6-6m-6 2-2 2a3 3 0 0 0 4 4l2-2m-2-6 2-2a3 3 0 0 1 4 4l-2 2",
};
const icon = (k, size = 18) =>
  '<svg aria-hidden="true" width="' +
  size +
  '" height="' +
  size +
  '" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="' +
  paths[k] +
  '"/></svg>';
const signed = (v) => (v > 0 ? "+" : "") + v.toFixed(2);
async function readExperiment(file) {
  const sheets = await readExcelFile(file);
  if (sheets.length !== 1) throw Error("请选择仅含一张实验数据表的工作簿");
  const {sheet, data} = sheets[0];
  const headers = data[0] || [];
  const keys = Object.keys(fields);
  if (headers.length !== keys.length || !keys.every(key => headers.includes(key)))
    throw Error("首行字段需与作物实验示例工作簿一致");
  const samples = [];
  const ids = new Set();
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row.every(value => value == null || value === "")) continue;
    const raw = Object.fromEntries(headers.map((key, j) => [key, row[j]]));
    for (const key of keys) {
      const v = raw[key];
      if (v == null || String(v).trim() === "") throw Error("第 " + (i+1) + " 行缺少" + fields[key]);
      if (!["sample_id", "field", "irrigated"].includes(key) &&
          (!(typeof v === "number" || typeof v === "string") || !Number.isFinite(Number(v))))
        throw Error("第 " + (i+1) + " 行的" + fields[key] + "应为数值");
    }
    const id = String(raw.sample_id);
    if (ids.has(id)) throw Error("样本编号重复 " + id);
    ids.add(id);
    const a = Number(raw[actual]), p = Number(raw[pred]);
    samples.push({id, raw, a, p, err: Math.round((p-a)*1e8)/1e8, line:i+1});
  }
  if (!samples.length) throw Error("工作表中没有样本");
  return {name:file.name, sheet, data, samples};
}
function nav(n) {
  page = n;
  document.body.dataset.page = ["home", "analysis", "verification"][n];
  tip.hidden = true;
  document.querySelector("#context").textContent = [
    "",
    "作物产量 / 误差分析",
    "作物产量 / 样本核验",
  ][n];
}
async function analyze(example = false) {
  if (!upload && !example) { error("请先上传作物实验 Excel 文件。"); return; }
  const version = ++loadVersion;
  const primary = app.querySelector(".primary");
  primary.disabled = true;
  try {
    let file = upload;
    if (example) {
      const response = await fetch(exampleUrl);
      if (!response.ok) throw Error("示例文件读取失败");
      file = new File([await response.blob()], "crop_experiment.xlsx");
    }
    const parsed = await readExperiment(file);
    if (version !== loadVersion) return;
    workbook = parsed;
    records = [...parsed.samples].sort((a,b) => Math.abs(b.err)-Math.abs(a.err) || a.id.localeCompare(b.id));
    selected = null;
    rankScroll = 0;
    rank();
    scrollTo(0,0);
  } catch (e) {
    if (version === loadVersion) error("无法读取实验数据：" + e.message);
  } finally { if(version === loadVersion) primary.disabled = false; }
}
function home() {
  nav(0);
  app.innerHTML = `<section class="landing">
    <h1>从预测偏差，到原始证据。</h1>
    <p class="subtitle">上传实验数据，定位并核验预测异常。</p>
    <div class="uploadbox"><label class="drop">${icon("grid",25)}
      <span class="file-info"><strong>作物实验数据</strong><small class="file">${upload ? esc(upload.name) : "点击或拖入 Excel 文件（.xlsx）"}</small></span>
      <span class="add" aria-hidden="true">+</span><input type="file" accept=".xlsx" aria-label="选择作物实验 Excel 文件">
    </label><p class="error" role="alert"></p>
    <button class="primary">开始分析 ${icon("arrow",17)}</button></div>
    <button class="example">体验示例数据 ${icon("arrow",15)}</button></section>`;
  const drop = app.querySelector(".drop"), input = drop.querySelector("input");
  function replace(file) {
    if (!file) return;
    loadVersion++;
    if (!/\.xlsx$/i.test(file.name)) {
      app.querySelector(".primary").disabled = false;
      error("请选择 .xlsx 格式的作物实验文件。"); return;
    }
    upload = file;
    home();
  }
  input.onchange = () => replace(input.files[0]);
  drop.ondragover = e => {e.preventDefault(); drop.classList.add("over")};
  drop.ondragleave = () => drop.classList.remove("over");
  drop.ondrop = e => {e.preventDefault(); drop.classList.remove("over"); replace(e.dataTransfer.files[0])};
  app.querySelector(".primary").onclick = () => analyze();
  app.querySelector(".example").onclick = () => analyze(true);
}
function error(msg) { app.querySelector(".error").textContent = msg; }
const dl = (pairs) =>
  '<dl class="record">' +
  pairs
    .map(([k, v]) => "<dt>" + esc(k) + "</dt><dd>" + esc(v) + "</dd>")
    .join("") +
  "</dl>";
function preview(r, e, el) {
  tip.innerHTML =
    "<b>" +
    esc(r.id) +
    "</b>" +
    dl([
      ["实际产量", r.a.toFixed(2) + " t/ha"],
      ["预测产量", r.p.toFixed(2) + " t/ha"],
      ["预测误差", signed(r.err) + " t/ha"],
      ...[
        "field",
        "mean_temp_c",
        "rainfall_mm",
        "soil_moisture_pct",
        "irrigated",
      ].map((k) => [fields[k], r.raw[k]]),
    ]);
  tip.hidden = false;
  const rect = el.getBoundingClientRect(),
    x = e.clientX ?? rect.left + 100,
    y = e.clientY ?? rect.top;
  tip.style.left =
    Math.max(4, Math.min(innerWidth - tip.offsetWidth - 8, x + 16)) + "px";
  tip.style.top =
    Math.max(4, Math.min(innerHeight - tip.offsetHeight - 8, y + 14)) + "px";
}
function rank() {
  nav(1);
  const top = records.slice(0, 10);
  const axisMax = Math.ceil(Math.abs(top[0].err) * 2) / 2 || 1;
  app.innerHTML =
    '<div class="backrow"><h1 class="page-title">发现异常</h1><button class="secondary" id="back">← 上传数据</button></div><p class="intro">按绝对误差降序排列，点击样本核验原始记录。</p><section class="panel"><div class="panelhead"><div><h2>预测误差排名</h2><span class="muted">' +
    records.length +
    " 个样本中误差最大的 " +
    top.length +
    ' 个 · t/ha</span></div><span class="legend"><span class="orange">● 高估</span>　<span class="green">● 低估</span></span></div>' +
    `<div class="charthead"><span>排名</span><span>样本</span><div class="axis"><span>−${axisMax}</span><span>0</span><span>+${axisMax}</span></div><span>误差</span></div>` +
    top
      .map(
        (r, i) =>
          '<button class="rankrow ' +
          (selected === r ? "sel" : "") +
          '"><span class="num">' +
          String(i + 1).padStart(2, "0") +
          "</span><b>" +
          esc(r.id) +
          '</b><div class="track"><div class="bar ' +
          (r.err < 0 ? "low" : "") +
          '" style="width:' +
          Math.abs(r.err / axisMax) * 50 +
          '%"></div></div><span class="value">' +
          signed(r.err) +
          "</span></button>",
      )
      .join("") +
    '<p class="muted">误差 = 预测产量 − 实际产量</p></section>';
  document.querySelector("#back").onclick = home;
  document.querySelectorAll(".rankrow").forEach((el, i) => {
    const r = top[i];
    el.onpointermove = (e) => {
      if (e.pointerType !== "touch") preview(r, e, el);
    };
    el.onfocus = () => preview(r, {}, el);
    el.onpointerleave = el.onblur = () => (tip.hidden = true);
    el.onclick = () => {
      rankScroll = scrollY;
      selected = r;
      detail(r);
      scrollTo(0, 0);
    };
  });
}
function sourceLocation(sample) {
  return workbook.name + " · " + workbook.sheet + " · 第 " + sample.line + " 行";
}

function selectPeers(current, features) {
  // Range-normalized Gower distance. Plot identity is a weaker contextual
  // feature than the measured growing conditions and irrigation treatment.
  const ranges = features.map(key => {
    const values = records.map(sample => Number(sample.raw[key]));
    return Math.max(...values) - Math.min(...values);
  });
  const activeCount = ranges.filter(range => range > 0).length;
  const neighbors = [];
  for (const sample of records) {
    if (sample === current) continue;
    let difference = Number(sample.raw.irrigated !== current.raw.irrigated)
      + 0.25 * Number(sample.raw.field !== current.raw.field);
    features.forEach((key, i) => {
      if (ranges[i]) difference += Math.abs(sample.raw[key] - current.raw[key]) / ranges[i];
    });
    const distance = difference / (activeCount + 1.25);
    if (distance <= 0.16) neighbors.push({sample, distance});
  }
  neighbors.sort((a,b) => a.distance - b.distance || a.sample.id.localeCompare(b.sample.id));
  const errors = records.map(sample => Math.abs(sample.err)).sort((a,b) => a-b);
  const quantile = fraction => errors[Math.ceil(fraction * errors.length) - 1];
  const magnitude = Math.abs(current.err);
  const large = Math.max(quantile(.9), magnitude / 2);
  const small = Math.min(quantile(.5), magnitude / 2);
  const supporting = neighbors.filter(({sample}) => sample.err * current.err > 0 && Math.abs(sample.err) >= large);
  // Among sufficiently similar records, prefer the strongest same-direction error.
  supporting.sort((a,b) => Math.abs(b.sample.err) - Math.abs(a.sample.err) || a.distance - b.distance || a.sample.id.localeCompare(b.sample.id));
  const support = supporting[0]?.sample;
  const counter = neighbors.find(({sample}) => sample !== support && Math.abs(sample.err) <= small && Math.abs(sample.err) < magnitude)?.sample;
  return {support, counter};
}
function evidence(r) {
  const half = (k) => {
    const v = records.map((s) => +s.raw[k]).sort((a, b) => a - b);
    return (v[(v.length - 1) >> 1] + v[v.length >> 1]) / 2;
  };
  const features = [
    "rainfall_mm",
    "soil_moisture_pct",
    "mean_temp_c",
    "nitrogen_kg_ha",
  ];
  const score = (k) => {
    const v = records.map((s) => +s.raw[k]);
    return (
      Math.abs(r.raw[k] - half(k)) / (Math.max(...v) - Math.min(...v) || 1)
    );
  };
  const key = features.sort((a, b) => score(b) - score(a))[0],
    name = fields[key],
    mid = half(key),
    dir = Math.sign(+r.raw[key] - mid),
    direction = r.err > 0 ? "高估" : r.err < 0 ? "低估" : "准确预测";
  const {support, counter} = selectPeers(r, features);
  const columns = [r, support, counter];
  const roles = ["当前样本", "支持样本", "对照样本"];
  const describe = (s) =>
    esc(s.id) +
    " 的" +
    name +
    "为 " +
    esc(s.raw[key]) +
    "，预测误差为 " +
    signed(s.err) +
    " t/ha。";
  return (
    '<div class="panel disclosures"><details><summary>AI 原因假设</summary><p class="hyp">' +
    (r.err && dir
      ? "模型可能未充分反映" +
        name.split(" (")[0] +
        (dir > 0 ? "较高" : "较低") +
        "时的产量变化。"
      : "当前样本缺少明确的方向性线索。") +
    '</p><p class="muted">当前样本的' +
    name +
    "为 " +
    esc(r.raw[key]) +
    "，全体样本中位数为 " +
    mid.toFixed(2) +
    "。该差异仅用于提出核验线索，因果关系仍待验证。</p><p><b>支持证据</b>　" +
    (support
      ? describe(support) + "两条记录均出现" + direction + "。"
      : "证据不足：未找到特征足够相似、误差较大且方向一致的支持样本。") +
    "</p><p><b>对照反例</b>　" +
    (counter
      ? describe(counter) + "相近条件下，该样本的绝对误差较小。"
      : "证据不足：未找到特征足够相似且绝对误差较小的对照样本。") +
    '</p></details><details><summary>样本对照</summary><div class="scroll"><table><thead><tr><th>原始字段</th>' +
    columns.map((sample,i) => "<th>" + roles[i] + " · " + (sample ? `<a class="sample-link" href="#original-sheet" data-line="${sample.line}" data-id="${esc(sample.id)}">${esc(sample.id)}</a>` : "证据不足") + "</th>").join("") +
    "</tr></thead><tbody>" +
    [...Object.keys(r.raw).filter(k => k !== "sample_id"), "err"]
      .map(
        (k) =>
          "<tr><td>" +
          esc(fields[k] || (k === "err" ? "预测误差 (t/ha)" : k)) +
          "</td>" +
          columns
            .map(
              (s) =>
                "<td>" +
                esc(!s ? "—" : k === pred ? s.p : k === "err" ? signed(s.err) : s.raw[k]) +
                "</td>",
            )
            .join("") +
          "</tr>",
      )
      .join("") +
    "</tbody></table></div></details></div>"
  );
}
function openSource(link) {
  const line = Number(link.dataset.line);
  const headers = workbook.data[0];
  if (String(workbook.data[line-1]?.[headers.indexOf("sample_id")]) !== link.dataset.id) return;
  const dialog = document.createElement("dialog");
  dialog.id = "original-sheet";
  dialog.setAttribute("aria-labelledby", "source-title");
  dialog.innerHTML = `<div class="viewer-head"><div><h2 id="source-title">${esc(workbook.name)}</h2><span class="muted">${esc(workbook.sheet)} · ${esc(link.dataset.id)} · 第 ${line} 行</span></div><button class="secondary" autofocus>关闭</button></div>
    <div class="sheet-scroll" tabindex="0" aria-label="原始工作表"><table class="sheet-grid"><thead><tr><th></th>${headers.map((_,i)=>"<th>"+String.fromCharCode(65+i)+"</th>").join("")}</tr>
    <tr><th>1</th>${headers.map(h=>"<th>"+esc(h)+"</th>").join("")}</tr></thead><tbody>
    ${workbook.data.slice(1).map((row,i)=>`<tr${i+2 === line ? ' class="target-row"' : ""}><th scope="row">${i+2}</th>${headers.map((_,j)=>"<td>"+esc(row[j] ?? "")+"</td>").join("")}</tr>`).join("")}</tbody></table></div>`;
  const returnY = window.scrollY;
  document.body.append(dialog);
  dialog.querySelector("button").onclick = () => dialog.close();
  dialog.onclose = () => {dialog.remove(); link.focus({preventScroll:true}); window.scrollTo(0,returnY)};
  dialog.showModal();
  const viewport = dialog.querySelector(".sheet-scroll");
  const target = dialog.querySelector(".target-row");
  viewport.scrollTop = target.getBoundingClientRect().top - viewport.getBoundingClientRect().top - (viewport.clientHeight-target.offsetHeight)/2;
}
function detail(r) {
  nav(2);
  const max = Math.max(Math.abs(r.a), Math.abs(r.p), 0.01);
  app.innerHTML =
    '<div class="backrow"><h1 class="page-title">样本 ' +
    esc(r.id) +
    '</h1><button id="back" class="secondary">← 返回误差排名</button></div><p class="intro">实验记录 · ' +
    esc(r.raw.field) +
    " · 来源 " +
    esc(sourceLocation(r)) +
    '</p><div class="panel detailgrid"><section><h2>产量对比</h2>' +
    [
      ["实际产量", r.a],
      ["预测产量", r.p],
    ]
      .map(
        ([label, v], i) =>
          '<div class="compare"><div>' +
          label +
          "<b>" +
          v.toFixed(2) +
          ' t/ha</b></div><div class="track"><div class="bar ' +
          (i ? "" : "low") +
          '" style="width:' +
          (Math.abs(v) / max) * 100 +
          '%"></div></div></div>',
      )
      .join("") +
    "<b>预测误差　" +
    signed(r.err) +
    ' t/ha</b></section><section><h2>原始实验记录</h2>' +
    dl(Object.entries(r.raw).map(([k, v]) => [fields[k] || k, v])) +
    "</section></div>" +
    evidence(r);
  for (const link of app.querySelectorAll(".sample-link")) {
    link.onclick = e => {e.preventDefault(); openSource(link)};
  }
  document.querySelector("#back").onclick = () => {
    rank();
    document.querySelector(".sel")?.focus({ preventScroll: true });
    tip.hidden = true;
    scrollTo(0, rankScroll);
  };

}
window.addEventListener("resize", () => {
  tip.hidden = true;
});
window.addEventListener("scroll", () => (tip.hidden = true));
home();
