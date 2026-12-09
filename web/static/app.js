"use strict";

const $ = (id) => document.getElementById(id);
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const ACCESS_TOKEN_KEY = "ppt-agent.access-token";
const fileMb = (bytes) => `${(bytes / 1024 / 1024).toFixed(1)} MB`;

function setAccessCookie(token = "") {
  const secure = window.location.protocol === "https:" ? "; Secure" : "";
  const value = token ? encodeURIComponent(token) : "";
  document.cookie = `ppt_trial_auth=${value}; Path=/; SameSite=Strict${secure}`;
}

const ROUTES = {
  paper_figure: "原论文高清图",
  native_table_or_chart: "原生表格 / 图表",
  sandbox_chart: "300 DPI 科研图",
  editable_diagram: "原生可编辑图示",
  ai_concept_illustration: "AI 概念插图",
};
const LAYOUTS = {
  cover: "封面",
  toc: "目录",
  two_column: "双栏论证",
  vs_comparison: "正反比较",
  hub_4node: "四节点框架",
  kpi_3donut: "三环 KPI",
  native_table_plus_notes: "原生表格 + 解读",
  chart_with_commentary: "图表 + 解读",
  image_with_commentary: "图像 + 解读",
  three_visual_cards: "三卡视觉",
  numbered_list_4: "四点列表",
  references: "参考文献",
  closing: "致谢尾页",
};
const STATE_ORDER = [
  "INGESTING", "DISTILLING", "PLANNING", "AWAITING_CONFIRMATION",
  "BUILDING", "QC_REFLECTING", "DONE",
];
const DEMO_SLIDES = [
  ["跨模态证据融合：从论文到组会汇报", "封面", "ai_concept_illustration", "cover", "各位老师、同学好，我将围绕跨模态证据融合研究汇报问题背景、方法框架、实验结果和后续计划。"],
  ["汇报路线", "目录", "native_table_or_chart", "toc", "本次汇报分为五个部分：问题定义、研究现状、方法设计、实验验证与结论展望。"],
  ["为什么需要跨模态证据融合", "痛点", "ai_concept_illustration", "image_with_commentary", "单模态模型在多源信息冲突时容易产生不稳定判断，因此需要统一表示与可追溯的证据融合。"],
  ["已有工作的三类局限", "文献", "paper_figure", "three_visual_cards", "已有工作分别受限于模态割裂、解释不足和评估口径不一致，这些问题共同构成本研究的切入点。"],
  ["研究问题与总体假设", "问题", "native_table_or_chart", "vs_comparison", "本页先明确两个研究问题，再说明统一证据空间如何提升准确率与解释一致性。"],
  ["跨模态证据融合框架", "方法", "paper_figure", "hub_4node", "框架由统一编码、证据对齐、冲突校准和解释生成四个模块组成，各模块共享同一数值证据账本。"],
  ["实验设计与数据构成", "实验", "sandbox_chart", "kpi_3donut", "实验覆盖三个公开基准与两个真实业务数据集，评估准确率、召回率和解释一致性。"],
  ["主实验：性能提升", "结果", "sandbox_chart", "chart_with_commentary", "完整模型在三个基准上均稳定优于基线，最显著的提升来自证据冲突更强的跨模态样本。"],
  ["消融实验：关键增益来源", "分析", "sandbox_chart", "chart_with_commentary", "消融结果表明证据对齐贡献最大，冲突校准主要改善低置信样本，解释模块几乎不增加推理成本。"],
  ["导航高亮与章节叙事同步", "体验", "native_table_or_chart", "numbered_list_4", "每条研究结论都对应固定章节，复用图表版式时导航高亮会同步移动到当前章节。"],
  ["局限与后续工作", "讨论", "ai_concept_illustration", "two_column", "当前方法仍受长尾模态质量限制，后续会加入动态置信度校准和更严格的人机一致性评估。"],
  ["感谢聆听 · 敬请批评指正", "致谢", "native_table_or_chart", "closing", "以上是本研究的核心内容，感谢各位老师与同学，下面请批评指正。"],
].map(([title, rationale, visual_route, layout_archetype, notes], index) => ({
  page_number: index + 1,
  title,
  rationale,
  visual_route,
  layout_archetype,
  section_idx: Math.min(4, Math.floor(index * 5 / 12)),
  speaker_notes: notes,
  include: true,
}));

const state = {
  connected: false,
  config: null,
  template: null,
  materials: [],
  demo: false,
  job: null,
  plan: null,
  previews: [],
  currentPage: 4,
  busy: false,
  workflowState: "INGESTING",
  workflowProgress: 14,
};
let deliveryWatchTimer = null;

function showError(message = "") {
  $("form-error").textContent = message;
  $("form-error").hidden = !message;
}

function toast(message) {
  let node = $("app-toast");
  if (!node) {
    node = document.createElement("div");
    node.id = "app-toast";
    node.className = "app-toast";
    node.setAttribute("role", "status");
    document.body.append(node);
  }
  node.textContent = message;
  node.classList.add("is-visible");
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => node.classList.remove("is-visible"), 2400);
}

function setScreen(name, activeStage = name) {
  document.querySelectorAll(".screen").forEach((screen) => {
    const active = screen.id === `screen-${name}`;
    screen.hidden = !active;
    screen.classList.toggle("is-active", active);
  });
  document.querySelectorAll(".stage-tab").forEach((tab) => {
    const active = tab.dataset.screen === activeStage;
    tab.classList.toggle("is-active", active);
    if (active) tab.setAttribute("aria-current", "step");
    else tab.removeAttribute("aria-current");
  });
  window.scrollTo({ top: 0, behavior: "smooth" });
  const heading = document.querySelector(`#screen-${name} h1`);
  if (heading) {
    heading.tabIndex = -1;
    heading.focus({ preventScroll: true });
  }
}

function unlockStage(name) {
  const tab = document.querySelector(`.stage-tab[data-screen="${name}"]`);
  if (tab) {
    tab.disabled = false;
    tab.classList.add("is-unlocked");
  }
}

function renderFiles(list, files, remove) {
  list.replaceChildren();
  list.hidden = files.length === 0;
  files.forEach((file, index) => {
    const item = document.createElement("li");
    const name = document.createElement("span");
    const meta = document.createElement("small");
    const button = document.createElement("button");
    name.textContent = file.name;
    meta.textContent = file.size ? fileMb(file.size) : "示例";
    button.type = "button";
    button.textContent = "×";
    button.setAttribute("aria-label", `移除 ${file.name}`);
    button.addEventListener("click", () => {
      remove(index);
      renderSourceState();
    });
    item.append(name, meta, button);
    list.append(item);
  });
}

function renderSourceState() {
  renderFiles($("template-files"), state.template ? [state.template] : [], () => { state.template = null; });
  renderFiles($("material-files"), state.materials, (index) => state.materials.splice(index, 1));
  const ready = Boolean((state.demo || state.connected) && state.template && state.materials.length && !state.busy);
  $("submit-job").disabled = !ready;
  $("submit-text").textContent = state.busy ? "正在读取论文…" : "分析并生成大纲";
  $("submit-loader").hidden = !state.busy;
  $("template-drop").disabled = state.busy;
  $("materials-drop").disabled = state.busy;
  const modelAvailable = Boolean(state.config?.model_available);
  $("model-mode").disabled = state.busy || !modelAvailable;
  if (!modelAvailable) {
    const localMode = document.querySelector('input[name="mode"][value="local"]');
    if (localMode) localMode.checked = true;
  }
  $("model-label").textContent = state.config?.model_label || "DeepSeek 规划";
  $("skip-qa").disabled = state.busy || !state.config?.vlm_available;
}

function chooseFiles(kind, incoming) {
  const files = Array.from(incoming || []).filter((file) => file && file.size > 0);
  if (!files.length) return;
  if (kind === "template") {
    if (files.length !== 1 || !/\.pptx$/i.test(files[0].name)) {
      showError("请选择一份有效的 .pptx 模板。");
      return;
    }
    state.template = files[0];
    state.demo = false;
  } else {
    for (const file of files) {
      if (!state.materials.some((old) => old.name === file.name && old.size === file.size)) {
        state.materials.push(file);
      }
    }
    state.demo = false;
  }
  showError("");
  renderSourceState();
}

function bindDropzone(kind, button, input) {
  button.addEventListener("click", () => input.click());
  input.addEventListener("change", () => {
    chooseFiles(kind, input.files);
    input.value = "";
  });
  for (const event of ["dragenter", "dragover"]) {
    button.addEventListener(event, (e) => {
      e.preventDefault();
      button.classList.add("is-dragging");
    });
  }
  for (const event of ["dragleave", "drop"]) {
    button.addEventListener(event, (e) => {
      e.preventDefault();
      button.classList.remove("is-dragging");
    });
  }
  button.addEventListener("drop", (e) => chooseFiles(kind, e.dataTransfer.files));
}

async function fetchJson(path, options = {}, allowTokenPrompt = true) {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), options.method === "POST" ? 300000 : 10000);
  const headers = new Headers(options.headers || {});
  const accessToken = sessionStorage.getItem(ACCESS_TOKEN_KEY);
  if (accessToken && path.startsWith("/api/")) {
    headers.set("X-API-Token", accessToken);
    setAccessCookie(accessToken);
  }
  try {
    const response = await fetch(path, {
      cache: "no-store",
      ...options,
      headers,
      signal: controller.signal,
    });
    const data = await response.json().catch(() => ({}));
    if (response.status === 401 && allowTokenPrompt) {
      setAccessCookie("");
      const token = window.prompt("请输入部署时设置的 PPT_TRIAL_AUTH_TOKEN：");
      if (token?.trim()) {
        sessionStorage.setItem(ACCESS_TOKEN_KEY, token.trim());
        setAccessCookie(token.trim());
        return fetchJson(path, options, false);
      }
    }
    if (!response.ok) {
      throw new Error(data.detail || data.error || `请求失败（HTTP ${response.status}）`);
    }
    return data;
  } catch (error) {
    if (error.name === "AbortError") throw new Error("连接生成引擎超时。");
    throw error;
  } finally {
    clearTimeout(timeout);
  }
}

async function fetchBlob(path, allowTokenPrompt = true) {
  const headers = new Headers();
  const accessToken = sessionStorage.getItem(ACCESS_TOKEN_KEY);
  if (accessToken) {
    headers.set("X-API-Token", accessToken);
    setAccessCookie(accessToken);
  }
  const response = await fetch(path, { cache: "no-store", headers });
  if (response.status === 401 && allowTokenPrompt) {
    const token = window.prompt("请输入部署时设置的 PPT_TRIAL_AUTH_TOKEN：");
    if (token?.trim()) {
      sessionStorage.setItem(ACCESS_TOKEN_KEY, token.trim());
      setAccessCookie(token.trim());
      return fetchBlob(path, false);
    }
  }
  if (!response.ok) {
    const text = await response.text();
    let message = `下载失败（HTTP ${response.status}）`;
    try {
      const payload = JSON.parse(text);
      message = payload.detail || payload.error || message;
    } catch {
      if (text.trim()) message = text.trim().slice(0, 180);
    }
    throw new Error(message);
  }
  return response.blob();
}

function stopDeliveryWatch() {
  if (deliveryWatchTimer !== null) {
    clearInterval(deliveryWatchTimer);
    deliveryWatchTimer = null;
  }
}

function markJobUnavailable(message = "任务已过期或服务实例已重启，请重新生成。") {
  stopDeliveryWatch();
  state.previews = [];
  state.busy = true;
  $("delivery-title").textContent = "任务已不可用";
  $("delivery-copy").textContent = message;
  $("quality-copy").textContent = message;
  const qualityHeading = document.querySelector(".quality-head strong");
  if (qualityHeading) qualityHeading.textContent = "无法继续查看";
  const qualityMark = document.querySelector(".quality-head .checkmark");
  if (qualityMark) qualityMark.textContent = "!";
  const qualityCard = document.querySelector(".quality-card");
  if (qualityCard) {
    qualityCard.classList.add("is-failed");
    qualityCard.classList.remove("is-skipped");
  }
  const download = $("download-pptx");
  download.dataset.disabled = "true";
  download.classList.add("is-disabled");
  const image = $("preview-image");
  const demo = $("demo-slide");
  image.hidden = true;
  demo.hidden = false;
  $("preview-title").textContent = "任务已不可用";
  $("preview-copy").textContent = "请返回上一步重新生成，或点击“开始另一份汇报”。";
  document.querySelectorAll(".repaint-bar button, #apply-refine").forEach((button) => {
    button.disabled = true;
  });
  appendLog(`任务不可用：${message}`);
  toast(message);
}

function startDeliveryWatch(jobId) {
  stopDeliveryWatch();
  if (!jobId || state.demo) return;
  deliveryWatchTimer = setInterval(async () => {
    try {
      const job = await fetchJson(`/api/jobs/${jobId}`);
      if (job.status === "failed") {
        markJobUnavailable(job.error || "任务已失败，请重新生成。");
      }
    } catch (error) {
      if (/404|过期|不存在/.test(error.message)) {
        markJobUnavailable(error.message);
      }
    }
  }, 30000);
}

async function downloadGeneratedDeck(event) {
  if (state.demo || !state.connected) return;
  event.preventDefault();
  const download = $("download-pptx");
  if (download.dataset.disabled === "true") {
    toast("当前任务已不可用，请重新生成。");
    return;
  }
  const originalText = download.innerHTML;
  download.classList.add("is-loading");
  download.innerHTML = "<span>↓</span>准备下载…";
  try {
    const blob = await fetchBlob(download.href);
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "PPT-Agent_生成稿.pptx";
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    toast("下载已开始");
  } catch (error) {
    if (/404|过期|不存在/.test(error.message)) {
      markJobUnavailable(error.message);
    } else {
      toast(error.message);
    }
  } finally {
    download.classList.remove("is-loading");
    download.innerHTML = originalText;
  }
}

async function initialize() {
  bindDropzone("template", $("template-drop"), $("template-input"));
  bindDropzone("materials", $("materials-drop"), $("materials-input"));
  $("load-demo").addEventListener("click", loadDemo);
  $("job-form").addEventListener("submit", submitJob);
  $("confirm-outline").addEventListener("click", confirmOutline);
  $("apply-refine").addEventListener("click", applyNaturalRefine);
  $("download-pptx").addEventListener("click", downloadGeneratedDeck);
  $("back-upload").addEventListener("click", () => setScreen("upload"));
  $("new-job").addEventListener("click", resetApp);
  $("prev-slide").addEventListener("click", () => choosePreview(state.currentPage - 1));
  $("next-slide").addEventListener("click", () => choosePreview(state.currentPage + 1));
  $("enable-notes").addEventListener("change", renderOutline);
  document.querySelectorAll(".repaint-bar button").forEach((button) => {
    button.addEventListener("click", () => repaint(button.dataset.action));
  });
  document.querySelectorAll(".stage-tab").forEach((tab) => {
    tab.addEventListener("click", () => {
      if (!tab.disabled) setScreen(tab.dataset.screen);
    });
  });
  try {
    const config = await fetchJson("/api/config");
    state.connected = true;
    state.config = config;
    $("service-status").innerHTML = "<i></i>生成引擎已连接";
    $("service-status").dataset.online = "true";
    try {
      const templates = await fetchJson("/api/templates");
      if (templates.templates?.length) updateTemplateProfile(templates.templates[0]);
    } catch {
      // Template health is optional for first-run workspaces.
    }
  } catch {
    state.demo = true;
    state.config = { model_available: true, vlm_available: true, model_label: "DeepSeek · 演示模式" };
    $("service-status").innerHTML = "<i></i>交互演示模式";
    $("service-status").dataset.online = "demo";
  }
  renderSourceState();
}

function updateTemplateProfile(template) {
  $("profile-title").textContent = `${template.grade || "A"} · ${template.name.replace(/\.[^.]+$/, "")}`;
  $("template-grade").textContent = template.grade || "A";
  $("template-name").textContent = `${template.slide_count} 页 · ${template.profile_version || "V1.0"} 结构档案`;
  $("health-ads").textContent = `${template.ad_slides_removed} 页剔除`;
  $("health-genre").textContent = `${template.genre_slides_skipped} 页跳过`;
  $("health-stock").textContent = `${template.stock_photos_to_replace} 张替换`;
  $("health-nav").textContent = `${template.navigation_items} 项同步`;
  $("profile-score-value").textContent = String(template.score ?? (template.grade === "A" ? 96 : template.grade === "B" ? 88 : 76));
  if (template.warnings?.length) {
    document.querySelector(".profile-note").textContent = template.warnings[0];
  }
}

function loadDemo() {
  state.demo = true;
  state.template = { name: "H160-蓝色渐变左侧导航栏毕业答辩PPT模板.pptx", size: 0 };
  state.materials = [
    { name: "Cross-Modal_Evidence_Fusion.pdf", size: 8.6 * 1024 * 1024 },
    { name: "experiment_metrics.xlsx", size: 460 * 1024 },
    { name: "framework_original.png", size: 2.1 * 1024 * 1024 },
  ];
  showError("");
  renderSourceState();
  toast("已载入 H160 与论文示例资料");
}

async function submitJob(event) {
  event.preventDefault();
  if (state.busy) return;
  if (!state.template || !state.materials.length) {
    showError("请先添加模板和至少一份研究资料。");
    return;
  }
  state.busy = true;
  renderSourceState();
  showError("");
  if (state.demo || !state.connected) {
    await runDemoPreparation();
    return;
  }
  try {
    const data = new FormData();
    data.append("template", state.template);
    state.materials.forEach((file) => data.append("inputs", file));
    data.append("mode", document.querySelector('input[name="mode"]:checked')?.value || "local");
    data.append("skip_qa", String($("skip-qa").checked));
    data.append("pause_for_confirmation", "true");
    const job = await fetchJson("/api/jobs", { method: "POST", body: data });
    state.job = job;
    setScreen("build", "upload");
    appendLog("正在解析模板与上传资料");
    const ready = await pollUntil(job.job_id, new Set(["AWAITING_CONFIRMATION"]));
    state.busy = false;
    state.plan = await fetchJson(`/api/jobs/${ready.job_id}/plan`);
    unlockStage("outline");
    unlockStage("build");
    renderOutline();
    setScreen("outline");
  } catch (error) {
    state.busy = false;
    renderSourceState();
    $("build-stage").textContent = error.message;
    appendLog(`中断：${error.message}`);
    showError(error.message);
    toast(error.message);
  }
}

async function runDemoPreparation() {
  setScreen("build", "upload");
  for (const [stateName, message] of [
    ["INGESTING", "解析 PDF 正文、表格与原始图片"],
    ["DISTILLING", "建立数值账本与论文引用索引"],
    ["PLANNING", "选择四轨视觉并生成逐页讲稿"],
  ]) {
    updateWorkflow(stateName, 32 + STATE_ORDER.indexOf(stateName) * 16);
    $("build-stage").textContent = message;
    appendLog(message);
    await sleep(720);
  }
  state.plan = {
    deck_title: "跨模态证据融合：从论文到组会汇报",
    navigation_labels: ["研究背景", "核心问题", "方法设计", "实验分析", "结论展望"],
    enable_speaker_notes: true,
    slides: structuredClone(DEMO_SLIDES),
  };
  state.busy = false;
  unlockStage("outline");
  unlockStage("build");
  renderOutline();
  setScreen("outline");
}

function renderOutline() {
  if (!state.plan) return;
  const list = $("outline-list");
  list.replaceChildren();
  const enabled = $("enable-notes").checked;
  const included = state.plan.slides.filter((slide) => slide.include !== false);
  $("outline-count").textContent = included.length;
  state.plan.slides.forEach((slide) => {
    const card = document.createElement("article");
    card.className = "outline-card";
    card.dataset.page = slide.page_number;
    if (slide.include === false) card.classList.add("is-excluded");

    const number = document.createElement("div");
    number.className = "outline-number";
    number.textContent = String(slide.page_number).padStart(2, "0");

    const body = document.createElement("div");
    body.className = "outline-body";
    const titleLine = document.createElement("div");
    titleLine.className = "outline-title-line";
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = slide.include !== false;
    checkbox.setAttribute("aria-label", `保留第 ${slide.page_number} 页`);
    checkbox.addEventListener("change", () => {
      slide.include = checkbox.checked;
      renderOutline();
    });
    const title = document.createElement("input");
    title.value = slide.title;
    title.maxLength = 120;
    if (!Object.prototype.hasOwnProperty.call(slide, "_originalTitle")) {
      slide._originalTitle = slide.title;
    }
    title.disabled = slide.title_editable === false;
    title.setAttribute("aria-label", `第 ${slide.page_number} 页标题`);
    title.addEventListener("input", () => { slide.title = title.value; });
    const label = document.createElement("span");
    label.className = "page-kind";
    label.textContent = slide.rationale || `第 ${slide.page_number} 页`;
    titleLine.append(checkbox, title, label);

    const controls = document.createElement("div");
    controls.className = "outline-controls";
    const routeField = document.createElement("label");
    routeField.innerHTML = "<span>视觉路线</span>";
    const route = document.createElement("select");
    Object.entries(ROUTES).forEach(([value, text]) => {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = text;
      option.selected = slide.visual_route === value;
      route.append(option);
    });
    route.addEventListener("change", () => { slide.visual_route = route.value; });
    routeField.append(route);

    const layoutField = document.createElement("label");
    layoutField.innerHTML = "<span>版式原型</span>";
    const layout = document.createElement("select");
    Object.entries(LAYOUTS).forEach(([value, text]) => {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = text;
      option.selected = slide.layout_archetype === value;
      layout.append(option);
    });
    layout.addEventListener("change", () => { slide.layout_archetype = layout.value; });
    layoutField.append(layout);
    controls.append(routeField, layoutField);

    const quick = document.createElement("div");
    quick.className = "outline-quick";
    const note = document.createElement("p");
    note.textContent = enabled && slide.speaker_notes ? `讲稿 · ${slide.speaker_notes}` : "本页不生成讲稿";
    const trim = document.createElement("button");
    trim.type = "button";
    trim.textContent = "精简 25%";
    trim.addEventListener("click", () => trimOutlinePage(slide.page_number, note, trim));
    quick.append(note, trim);
    body.append(titleLine, controls, quick);
    card.append(number, body);
    list.append(card);
  });
}

async function trimOutlinePage(pageNumber, note, button) {
  if (state.demo || !state.connected || !state.job?.job_id) {
    toast("演示模式不会修改真实大纲");
    return;
  }
  button.disabled = true;
  try {
    await fetchJson(`/api/jobs/${state.job.job_id}/repaint`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ page_number: pageNumber, action: "trim_text_25pct" }),
    });
    state.plan = await fetchJson(`/api/jobs/${state.job.job_id}/plan`);
    renderOutline();
    toast(`第 ${pageNumber} 页文案已精简`);
  } catch (error) {
    note.textContent = `精简失败：${error.message}`;
    button.disabled = false;
  }
}

function outlinePayload() {
  return {
    pages: state.plan.slides.map((slide, index) => {
      const page = {
        page_number: slide.page_number || index + 1,
        include: slide.include !== false,
        layout_archetype: slide.layout_archetype,
        visual_route: slide.visual_route,
      };
      if (slide.title !== slide._originalTitle) {
        page.title = (slide.title || "").trim();
      }
      return page;
    }),
    navigation_labels: state.plan.navigation_labels || [],
    enable_speaker_notes: $("enable-notes").checked,
  };
}

async function confirmOutline() {
  if (!state.plan || state.busy) return;
  state.busy = true;
  $("confirm-outline").disabled = true;
  setScreen("build");
  appendLog("人工大纲已确认，开始构建原生 PPTX");
  unlockStage("build");
  if (state.demo || !state.connected) {
    await runDemoBuild();
    return;
  }
  try {
    await fetchJson(`/api/jobs/${state.job.job_id}/confirm`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(outlinePayload()),
    });
    const done = await pollUntil(state.job.job_id, new Set(["DONE"]));
    await showDelivery(done);
  } catch (error) {
    $("build-stage").textContent = error.message;
    appendLog(`中断：${error.message}`);
    toast(error.message);
  } finally {
    state.busy = false;
    $("confirm-outline").disabled = false;
  }
}

async function runDemoBuild() {
  for (const [stateName, message, delay] of [
    ["BUILDING", "克隆母版页面并写入原生槽位", 900],
    ["QC_REFLECTING", "执行代码硬门禁与 Contact Sheet 复核", 1100],
    ["QC_REFLECTING", "发现 1 处文字溢出，已定向重绘修复", 850],
    ["DONE", "出厂检查通过，正在生成预览", 650],
  ]) {
    updateWorkflow(stateName, STATE_ORDER.indexOf(stateName) / (STATE_ORDER.length - 1) * 100);
    $("build-stage").textContent = message;
    appendLog(message);
    await sleep(delay);
  }
  state.busy = false;
  $("confirm-outline").disabled = false;
  await showDelivery({
    status: "completed",
    workflow_state: "DONE",
    previews: [],
  });
}

async function pollUntil(jobId, stopStates) {
  if (typeof EventSource !== "undefined" && !sessionStorage.getItem(ACCESS_TOKEN_KEY)) {
    try {
      return await streamUntil(jobId, stopStates);
    } catch (error) {
      appendLog("实时连接结束，切换到状态轮询");
    }
  }
  let lastState = "";
  for (;;) {
    const job = await fetchJson(`/api/jobs/${jobId}`);
    state.job = job;
    if (job.workflow_state !== lastState) {
      lastState = job.workflow_state;
      updateWorkflow(job.workflow_state);
      $("build-stage").textContent = job.stage || "正在处理…";
      appendLog(job.stage || job.workflow_state);
    }
    if (job.status === "failed") throw new Error(job.error || "生成任务失败。");
    if (stopStates.has(job.workflow_state) || stopStates.has(job.status)) return job;
    await sleep(1100);
  }
}

function streamUntil(jobId, stopStates) {
  return new Promise((resolve, reject) => {
    const source = new EventSource(`/api/jobs/${jobId}/events`);
    let settled = false;
    const finish = (callback, value) => {
      if (settled) return;
      settled = true;
      source.close();
      callback(value);
    };
    source.addEventListener("snapshot", (event) => {
      const job = JSON.parse(event.data);
      state.job = job;
      updateWorkflow(job.workflow_state);
      $("build-stage").textContent = job.stage || "正在处理…";
      appendLog(job.stage || job.workflow_state);
      if (job.status === "failed") {
        finish(reject, new Error(job.error || "生成任务失败。"));
      } else if (stopStates.has(job.workflow_state) || stopStates.has(job.status)) {
        finish(resolve, job);
      }
    });
    source.addEventListener("done", () => {
      if (!settled) finish(reject, new Error("实时连接结束，任务状态不完整。"));
    });
    source.onerror = () => finish(reject, new Error("SSE_CONNECTION_LOST"));
  });
}

function updateWorkflow(current, overrideProgress) {
  const items = document.querySelectorAll("#state-list li");
  if (current === "FAILED") {
    const failedIndex = Math.max(0, STATE_ORDER.indexOf(state.workflowState));
    items.forEach((item) => {
      const index = STATE_ORDER.indexOf(item.dataset.state);
      item.classList.toggle("is-done", index < failedIndex);
      item.classList.toggle("is-current", index === failedIndex);
      item.classList.toggle("is-failed", index === failedIndex);
    });
    $("build-progress").textContent = `${Math.round(overrideProgress ?? state.workflowProgress)}%`;
    return;
  }

  const currentIndex = STATE_ORDER.indexOf(current);
  if (currentIndex < 0) return;
  state.workflowState = current;
  items.forEach((item) => {
    const index = STATE_ORDER.indexOf(item.dataset.state);
    item.classList.toggle("is-done", index < currentIndex || current === "DONE");
    item.classList.toggle("is-current", index === currentIndex && current !== "DONE");
    item.classList.remove("is-failed");
    if (index === currentIndex) item.setAttribute("aria-current", "step");
    else item.removeAttribute("aria-current");
  });
  const calculated = current === "DONE"
    ? 100
    : Math.round((currentIndex + 1) / STATE_ORDER.length * 100);
  state.workflowProgress = Math.round(overrideProgress ?? calculated);
  $("build-progress").textContent = `${state.workflowProgress}%`;
}

function appendLog(message) {
  const log = $("monitor-log");
  const line = document.createElement("p");
  const time = new Date().toLocaleTimeString("zh-CN", { hour12: false });
  line.textContent = `${time}  ${message}`;
  log.prepend(line);
  while (log.children.length > 7) log.lastElementChild.remove();
}

async function showDelivery(job) {
  if (state.connected && !state.demo) {
    try {
      state.plan = await fetchJson(`/api/jobs/${state.job.job_id}/plan`);
    } catch (error) {
      if (/404|过期|不存在/.test(error.message)) {
        markJobUnavailable(error.message);
        return;
      }
    }
  }
  state.previews = Array.isArray(job.previews) ? job.previews : [];
  for (const warning of job.warnings || []) {
    appendLog(`注意：${warning}`);
  }
  state.currentPage = Math.min(state.currentPage, Math.max(0, (state.plan?.slides?.length || 1) - 1));
  const download = $("download-pptx");
  download.hidden = false;
  delete download.dataset.disabled;
  download.classList.remove("is-disabled");
  if (job.download_url) {
    download.href = job.download_url;
    download.removeAttribute("target");
  } else {
    download.href = "/static/demo/ppt-agent-demo.pptx";
    download.download = "PPT-Agent_论文组会汇报_示例.pptx";
  }
  const quality = job.code_quality || { passed: true, errors: [] };
  const qualityFailed = quality.passed === false || job.qa_status === "failed";
  const qualitySkipped = job.qa_status === "skipped";
  $("delivery-title").textContent = qualityFailed
    ? "PPTX 已生成，仍有待复核问题"
    : qualitySkipped
      ? "PPTX 已生成，视觉质检未执行"
      : "汇报稿已通过出厂检查";
  $("delivery-copy").textContent = qualityFailed
    ? "已保留当前最佳版本，请先检查下方问题提示再使用。"
    : qualitySkipped
      ? "本地模式只执行确定性检查，建议人工浏览全部页面。"
      : "可编辑 PPTX 已准备好，建议先播放一遍并核对现场设备字体。";
  const qualityHeading = document.querySelector(".quality-head strong");
  if (qualityHeading) {
    qualityHeading.textContent = qualityFailed
      ? "发现待复核问题"
      : qualitySkipped
        ? "视觉质检未执行"
        : "出厂质检通过";
  }
  const qualityMark = document.querySelector(".quality-head .checkmark");
  if (qualityMark) qualityMark.textContent = qualityFailed ? "!" : qualitySkipped ? "•" : "✓";
  const qualityCard = document.querySelector(".quality-card");
  if (qualityCard) {
    qualityCard.classList.toggle("is-failed", qualityFailed);
    qualityCard.classList.toggle("is-skipped", !qualityFailed && qualitySkipped);
  }
  $("quality-copy").textContent = qualityFailed
    ? `保留最佳版本 · ${quality.errors?.length || 1} 项待复核`
    : qualitySkipped
      ? "确定性检查完成 · 建议人工复核"
      : "代码硬门禁 6/6 · 视觉复核完成";
  const notes = state.plan?.slides?.filter((slide) => slide.speaker_notes?.trim()).length || 0;
  $("notes-ratio").textContent = `${notes} / ${state.plan?.slides?.length || 12}`;
  buildThumbnails();
  choosePreview(state.currentPage);
  unlockStage("delivery");
  setScreen("delivery");
  updateWorkflow("DONE", 100);
  startDeliveryWatch(state.job?.job_id);
}

function buildThumbnails() {
  const strip = $("slide-thumbs");
  strip.replaceChildren();
  const count = state.previews.length || state.plan?.slides?.length || 12;
  for (let index = 0; index < count; index += 1) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "thumb-dot";
    button.textContent = index + 1;
    button.setAttribute("aria-label", `查看第 ${index + 1} 页`);
    button.addEventListener("click", () => choosePreview(index));
    strip.append(button);
  }
}

function choosePreview(index) {
  const count = state.previews.length || state.plan?.slides?.length || 12;
  state.currentPage = Math.max(0, Math.min(index, count - 1));
  document.querySelectorAll(".thumb-dot").forEach((dot, position) => {
    dot.classList.toggle("is-active", position === state.currentPage);
  });
  const image = $("preview-image");
  const demo = $("demo-slide");
  if (state.previews.length) {
    image.onerror = () => markJobUnavailable("预览加载失败，任务可能已过期或鉴权失效，请重新生成。");
    image.src = state.previews[state.currentPage];
    image.hidden = false;
    demo.hidden = true;
  } else {
    image.onerror = null;
    image.hidden = true;
    demo.hidden = false;
    const slide = state.plan?.slides?.[state.currentPage] || DEMO_SLIDES[state.currentPage] || DEMO_SLIDES[0];
    $("preview-title").textContent = slide.title;
    $("preview-copy").textContent = `${ROUTES[slide.visual_route] || "视觉证据"} · ${LAYOUTS[slide.layout_archetype] || "研究汇报"}`;
    $("preview-page").textContent = String(state.currentPage + 1).padStart(2, "0");
    const accent = (slide.section_idx || 0) % 4;
    demo.dataset.accent = String(accent);
  }
  $("page-label").textContent = `${state.currentPage + 1} / ${count}`;
  $("notes-title").textContent = state.plan?.slides?.[state.currentPage]?.title || "本页讲稿";
  const notes = state.plan?.slides?.[state.currentPage]?.speaker_notes
    || "本页先说明研究问题和方法框架，再结合实验证据解释结果，最后交代适用边界与下一步验证方向。";
  $("notes-preview").textContent = notes;
  $("notes-count").textContent = `${notes.length} 字`;
}

async function repaint(action) {
  if (!state.plan?.slides?.length) return;
  const page = state.plan.slides[state.currentPage];
  if (state.demo || !state.connected || !state.job) {
    if (action === "switch_layout") {
      const layouts = Object.keys(LAYOUTS);
      page.layout_archetype = layouts[(layouts.indexOf(page.layout_archetype) + 1) % layouts.length];
    } else if (action === "regenerate_visual") {
      const routes = Object.keys(ROUTES);
      page.visual_route = routes[(routes.indexOf(page.visual_route) + 1) % routes.length];
    }
    choosePreview(state.currentPage);
    toast("已更新当前页预览，确认后可重新构建");
    return;
  }
  const buttons = [...document.querySelectorAll(".repaint-bar button")];
  buttons.forEach((button) => { button.disabled = true; });
  state.busy = true;
  try {
    await fetchJson(`/api/jobs/${state.job.job_id}/repaint`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ page_number: state.currentPage + 1, action }),
    });
    toast("已提交重绘并重新构建");
    const done = await pollUntil(state.job.job_id, new Set(["DONE"]));
    state.previews = done.previews || [];
    await showDelivery(done);
  } catch (error) {
    toast(error.message);
  } finally {
    state.busy = false;
    buttons.forEach((button) => { button.disabled = false; });
  }
}

async function applyNaturalRefine() {
  const input = $("refine-instruction");
  const instruction = input.value.trim();
  if (!instruction || !state.job?.job_id || state.demo) {
    toast("请输入具体的修改要求");
    return;
  }
  const button = $("apply-refine");
  button.disabled = true;
  state.busy = true;
  try {
    await fetchJson(`/api/jobs/${state.job.job_id}/slides/${state.currentPage}/regenerate`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ instruction }),
    });
    toast("正在应用局部修改并重新构建");
    const done = await pollUntil(state.job.job_id, new Set(["DONE"]));
    state.previews = done.previews || state.previews;
    await showDelivery(done);
    input.value = "";
  } catch (error) {
    toast(error.message);
  } finally {
    state.busy = false;
    button.disabled = false;
  }
}

function resetApp() {
  stopDeliveryWatch();
  state.template = null;
  state.materials = [];
  state.job = null;
  state.plan = null;
  state.previews = [];
  state.currentPage = 0;
  state.busy = false;
  state.workflowState = "INGESTING";
  state.workflowProgress = 14;
  const download = $("download-pptx");
  delete download.dataset.disabled;
  download.classList.remove("is-disabled", "is-loading");
  document.querySelectorAll(".stage-tab").forEach((tab, index) => {
    tab.disabled = index !== 0;
    tab.classList.toggle("is-unlocked", index === 0);
  });
  renderSourceState();
  setScreen("upload");
}

initialize();
