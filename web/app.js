"use strict";
const $ = (id) => document.getElementById(id);
const actions = [...document.querySelectorAll("[data-action]")];
const labels = {idle: "Ожидание", running: "В работе", stopping: "Остановка", done: "Готово", error: "Ошибка", cancelled: "Остановлено"};
let state = null;
let pending = false;
let online = false;
let fileSignature = "";
let lastLogs = "";
let actionError = "";

function message(text) {
  $("notice").textContent = text;
  $("notice").hidden = !text;
}
function controls() {
  const busy = state && ["running", "stopping"].includes(state.job.status);
  actions.forEach((button) => { button.disabled = pending || busy || !online; });
  $("options").disabled = pending || busy || !online;
  $("stop").hidden = !busy;
  $("stop").disabled = pending || !online || state?.job.status === "stopping";
}
function size(bytes) {
  if (bytes < 1024) return `${bytes} Б`;
  if (bytes < 1024 ** 2) return `${(bytes / 1024).toFixed(1)} КБ`;
  return `${(bytes / 1024 ** 2).toFixed(1)} МБ`;
}
function renderFiles(files) {
  const signature = JSON.stringify(files);
  if (signature === fileSignature) return;
  fileSignature = signature;
  const list = $("file-list");
  list.replaceChildren();
  if (!files.length) {
    const empty = document.createElement("p");
    empty.className = "empty";
    empty.textContent = "Пока нет результатов. Запустите пробный сбор или проверку цен.";
    list.append(empty);
  }
  files.forEach((file) => {
    const row = document.createElement("div");
    row.className = "file-row";
    const info = document.createElement("div");
    const name = document.createElement("div");
    name.className = "file-name";
    name.textContent = file.name;
    const meta = document.createElement("div");
    meta.className = "file-meta";
    meta.textContent = `${size(file.size)} · ${new Date(file.modified * 1000).toLocaleString("ru-RU")}`;
    info.append(name, meta);
    const link = document.createElement("a");
    link.className = "download";
    link.href = file.url;
    link.textContent = "Скачать";
    link.setAttribute("aria-label", `Скачать ${file.name}`);
    row.append(info, link);
    list.append(row);
  });
}
function render() {
  const job = state.job;
  $("product-count").textContent = state.products.toLocaleString("ru-RU");
  $("job-title").textContent = job.title;
  $("job-stage").textContent = job.stage;
  $("status-badge").textContent = labels[job.status] || job.status;
  $("status-badge").className = `badge ${job.status}`;
  const progress = $("progress");
  if (["running", "stopping"].includes(job.status) && !job.total) progress.removeAttribute("value");
  else progress.value = job.status === "done" ? 100 : (job.total ? Math.min(100, job.done / job.total * 100) : 0);
  $("job-count").textContent = job.total ? `${job.done.toLocaleString("ru-RU")} / ${job.total.toLocaleString("ru-RU")}` : "—";
  const seconds = job.started ? Math.max(0, Math.floor((job.finished || Date.now() / 1000) - job.started)) : 0;
  $("elapsed").textContent = job.started ? `${Math.floor(seconds / 60)} мин ${seconds % 60} сек` : "—";
  const logText = state.logs.join("\n") || "Журнал пока пуст.";
  if (logText !== lastLogs) {
    const log = $("logs");
    const atBottom = log.scrollTop + log.clientHeight >= log.scrollHeight - 40;
    log.textContent = logText;
    if (atBottom) log.scrollTop = log.scrollHeight;
    lastLogs = logText;
  }
  renderFiles(state.files);
  controls();
}
async function poll() {
  try {
    const response = await fetch("/api/status", {cache: "no-store", signal: AbortSignal.timeout(10000)});
    const value = await response.json();
    if (!response.ok) throw new Error(value.error || "Не удалось получить состояние");
    state = value;
    online = true;
    message(actionError);
    render();
  } catch (error) {
    online = false;
    message(`Нет связи с приложением. Проверьте, что окно запуска открыто. ${error.message}`);
    controls();
  }
}
async function post(route, payload) {
  pending = true;
  actionError = "";
  message("");
  controls();
  try {
    const response = await fetch(route, {
      method: "POST", headers: {"Content-Type": "application/json", "X-Local-Parser": "1"},
      body: JSON.stringify(payload), signal: AbortSignal.timeout(10000),
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || "Не удалось выполнить действие");
    await poll();
  } catch (error) {
    actionError = error.message;
    message(actionError);
  } finally {
    pending = false;
    controls();
  }
}
actions.forEach((button) => button.addEventListener("click", () => {
  const limit = $("limit");
  if (!limit.reportValidity()) return;
  post("/api/start", {action: button.dataset.action, workers: Number($("workers").value),
    limit: Number(limit.value), photos: $("photos").checked, new_import: $("new-import").checked});
}));
$("stop").addEventListener("click", () => post("/api/stop", {}));
async function tick() {
  await poll();
  setTimeout(tick, 2000);
}
tick();
