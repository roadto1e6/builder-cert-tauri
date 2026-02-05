const { invoke } = window.__TAURI__.core;
const { listen } = window.__TAURI__.event;
const { open, save } = window.__TAURI__.dialog;

// UI State
let appState = "idle"; // idle | running | paused | blocked | completed
let hasResults = false;

// DOM Elements
const filePathInput = document.getElementById("file-path");
const btnSelectFile = document.getElementById("btn-select-file");
const btnTest = document.getElementById("btn-test");
const btnStart = document.getElementById("btn-start");
const btnPause = document.getElementById("btn-pause");
const btnStop = document.getElementById("btn-stop");
const btnExport = document.getElementById("btn-export");
const btnClearLog = document.getElementById("btn-clear-log");
const concurrencyInput = document.getElementById("concurrency");
const logContent = document.getElementById("log-content");
const statTotal = document.getElementById("stat-total");
const statDone = document.getElementById("stat-done");
const statFound = document.getElementById("stat-found");
const statNotfound = document.getElementById("stat-notfound");
const statSpeed = document.getElementById("stat-speed");
const statusBadge = document.getElementById("status-badge");
const progressBar = document.getElementById("progress-bar");
const progressText = document.getElementById("progress-text");

// Utility: timestamp string
function timeStr() {
  return new Date().toTimeString().slice(0, 8);
}

// Utility: add log entry
function addLog(msg, type = "") {
  const entry = document.createElement("div");
  entry.className = "log-entry" + (type ? ` log-${type}` : "");

  const time = document.createElement("span");
  time.className = "log-time";
  time.textContent = `[${timeStr()}] `;
  entry.appendChild(time);

  entry.appendChild(document.createTextNode(msg));
  logContent.appendChild(entry);
  logContent.scrollTop = logContent.scrollHeight;
}

// Utility: update status badge
function setStatus(text, state) {
  statusBadge.textContent = text;
  statusBadge.className = `status-badge ${state}`;
}

// Utility: update progress bar
function setProgress(done, total) {
  const pct = total > 0 ? (done / total) * 100 : 0;
  const display = pct > 0 && pct < 0.1 ? 0.1 : parseFloat(pct.toFixed(1));
  progressBar.style.width = `${display}%`;
  progressText.textContent = `${display}%`;
}

// Utility: update button states
function updateUI() {
  switch (appState) {
    case "idle":
      btnSelectFile.disabled = false;
      btnTest.disabled = false;
      concurrencyInput.disabled = false;
      btnStart.disabled = statTotal.textContent === "0";
      btnStart.textContent = "开始查询";
      btnStart.className = "btn btn-primary";
      btnPause.disabled = true;
      btnPause.textContent = "暂停";
      btnPause.className = "btn btn-warning";
      btnStop.disabled = true;
      btnExport.disabled = !hasResults;
      setStatus("就绪", "idle");
      break;
    case "running":
      btnSelectFile.disabled = true;
      btnTest.disabled = true;
      concurrencyInput.disabled = true;
      btnStart.disabled = true;
      btnPause.disabled = false;
      btnPause.textContent = "暂停";
      btnPause.className = "btn btn-warning";
      btnStop.disabled = false;
      btnExport.disabled = true;
      setStatus("查询中...", "running");
      break;
    case "paused":
      btnSelectFile.disabled = true;
      btnTest.disabled = false;
      concurrencyInput.disabled = true;
      btnStart.disabled = true;
      btnPause.disabled = false;
      btnPause.textContent = "继续";
      btnPause.className = "btn btn-success";
      btnStop.disabled = false;
      btnExport.disabled = true;
      setStatus("已暂停", "paused");
      break;
    case "blocked":
      btnSelectFile.disabled = true;
      btnTest.disabled = false;
      concurrencyInput.disabled = true;
      btnStart.disabled = true;
      btnPause.disabled = false;
      btnPause.textContent = "继续";
      btnPause.className = "btn btn-success";
      btnStop.disabled = false;
      btnExport.disabled = true;
      setStatus("网络受限", "paused");
      break;
    case "completed":
      btnSelectFile.disabled = false;
      btnTest.disabled = false;
      concurrencyInput.disabled = false;
      btnStart.disabled = statTotal.textContent === "0";
      btnStart.textContent = "开始查询";
      btnStart.className = "btn btn-primary";
      btnPause.disabled = true;
      btnPause.textContent = "暂停";
      btnPause.className = "btn btn-warning";
      btnStop.disabled = true;
      btnExport.disabled = !hasResults;
      setStatus("完成", "completed");
      break;
  }
}

// ============ File Selection ============
btnSelectFile.addEventListener("click", async () => {
  const filePath = await open({
    title: "选择Excel文件",
    filters: [{ name: "Excel", extensions: ["xlsx", "xls"] }],
    multiple: false,
  });

  if (!filePath) return;

  filePathInput.value = filePath;
  addLog("加载文件...", "info");

  try {
    const result = await invoke("load_excel", { path: filePath });
    statTotal.textContent = result.count;
    statDone.textContent = "0";
    statFound.textContent = "0";
    statNotfound.textContent = "0";
    statSpeed.textContent = "0";
    setProgress(0, 0);
    hasResults = false;
    appState = "idle";
    addLog(`${result.message} (${result.file_name})`, "info");
    updateUI();
  } catch (e) {
    addLog(`加载失败: ${e}`, "error");
  }
});

// ============ Test Connection ============
btnTest.addEventListener("click", async () => {
  btnTest.disabled = true;
  btnTest.textContent = "测试中...";
  addLog("测试连接...", "info");

  try {
    const msg = await invoke("test_connection");
    addLog(`测试: ${msg}`, "found");
  } catch (e) {
    addLog(`测试: ${e}`, "error");
  } finally {
    btnTest.disabled = false;
    btnTest.textContent = "测试连接";
  }
});

// ============ Start Query ============
btnStart.addEventListener("click", async () => {
  addLog("开始查询...", "info");
  try {
    const concurrency = Math.max(1, parseInt(concurrencyInput.value) || 4);
    await invoke("start_query", { concurrency });
    appState = "running";
    hasResults = false;
    updateUI();
  } catch (e) {
    addLog(`启动失败: ${e}`, "error");
  }
});

// ============ Pause / Resume ============
btnPause.addEventListener("click", async () => {
  if (appState === "running") {
    try {
      await invoke("pause_query");
      // Don't change state here — wait for backend "query-paused" event
    } catch (e) {
      addLog(`暂停失败: ${e}`, "error");
    }
  } else if (appState === "paused" || appState === "blocked") {
    try {
      await invoke("resume_query");
      appState = "running";
      addLog("继续查询...", "info");
      updateUI();
    } catch (e) {
      addLog(`恢复失败: ${e}`, "error");
    }
  }
});

// ============ Stop ============
btnStop.addEventListener("click", async () => {
  try {
    await invoke("stop_query");
    // Don't change state here — wait for backend "query-stopped" event
  } catch (e) {
    addLog(`停止失败: ${e}`, "error");
  }
});

// ============ Export Results ============
btnExport.addEventListener("click", async () => {
  let defaultPath = "查询结果.xlsx";
  try {
    defaultPath = await invoke("get_output_path");
  } catch (_) {}

  const filePath = await save({
    title: "保存查询结果",
    defaultPath: defaultPath,
    filters: [{ name: "Excel文件", extensions: ["xlsx"] }],
  });

  if (!filePath) return;

  addLog("正在导出...", "info");
  try {
    const msg = await invoke("save_results", { path: filePath });
    addLog(msg, "found");
  } catch (e) {
    addLog(`导出失败: ${e}`, "error");
  }
});

// ============ Clear Log ============
btnClearLog.addEventListener("click", () => {
  logContent.innerHTML = "";
});

// ============ Event Listeners ============

// Progress updates
listen("query-progress", (event) => {
  const p = event.payload;
  statTotal.textContent = p.total;
  statDone.textContent = p.done;
  statFound.textContent = p.found;
  statNotfound.textContent = p.not_found;
  statSpeed.textContent = p.speed.toFixed(0);
  setProgress(p.done, p.total);
});

// Log messages
listen("query-log", (event) => {
  const msg = event.payload;
  const type = msg.includes(" + ") ? "found" : msg.includes(" - ") ? "notfound" : "";
  addLog(msg, type);
});

// Query complete
listen("query-complete", (event) => {
  const data = event.payload;
  appState = "completed";
  hasResults = true;
  addLog(`查询完成! 有数据: ${data.found}, 无数据: ${data.not_found}`, "info");
  if (data.output_file) {
    addLog(`结果已自动保存: ${data.output_file}`, "found");
  }
  updateUI();
});

// Backend confirms pause (after ALL workers finish in-flight requests)
listen("query-paused", () => {
  if (appState === "blocked") return; // auto-block already handled
  appState = "paused";
  addLog("已暂停", "info");
  updateUI();
});

// Backend confirms stop (after in-flight request completes)
listen("query-stopped", () => {
  hasResults = true;
  appState = "idle";
  addLog("已停止", "info");
  updateUI();
});

// Auto-block on consecutive errors
listen("query-blocked", (event) => {
  appState = "blocked";
  addLog(event.payload, "error");
  updateUI();
});

// ============ Init ============
updateUI();
addLog("程序就绪", "info");
