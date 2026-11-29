const API = (window.FREIGHT_API_BASE_URL || "").replace(/\/$/, "");
const state = { month: null, master: null, outputBlob: null, outputName: "Updated_Month_Dump.xlsx" };
const $ = (id) => document.getElementById(id);

function showToast(message) {
  const toast = $("toast"); toast.textContent = message; toast.classList.add("show");
  window.setTimeout(() => toast.classList.remove("show"), 2600);
}
function setVisible(id, visible) { $(id).classList.toggle("hidden", !visible); }
function setReadiness() {
  const ready = Boolean(state.month && state.master);
  $("processBtn").disabled = !ready;
  $("readiness").classList.toggle("ready", ready);
  $("readiness").innerHTML = ready ? '<span class="readiness-dot"></span> Files ready' : '<span class="readiness-dot"></span> Waiting for files';
}
function setFile(kind, file) {
  if (!file) return;
  const extension = file.name.split(".").pop().toLowerCase();
  if (!["xlsx", "xlsm"].includes(extension)) { showToast("Please select an .xlsx or .xlsm Excel file."); return; }
  if (file.size > 25 * 1024 * 1024) { showToast("File exceeds the 25 MB limit."); return; }
  state[kind] = file;
  $(`${kind}Name`).textContent = file.name;
  setVisible(`${kind}Drop`, false);
  setVisible(`${kind}Selected`, true);
  setReadiness(); setVisible("resultPanel", false); setVisible("errorPanel", false);
}
function clearFile(kind) {
  state[kind] = null; $(`${kind}Input`).value = "";
  setVisible(`${kind}Drop`, true); setVisible(`${kind}Selected`, false); setReadiness();
}

async function api(path, options = {}) {
  const response = await fetch(`${API}${path}`, { credentials: "include", ...options });
  let data = {};
  const type = response.headers.get("content-type") || "";
  if (type.includes("application/json")) data = await response.json();
  if (!response.ok) throw new Error(data.detail || `Request failed (${response.status})`);
  return { response, data };
}

async function checkSession() {
  try { await api("/api/me"); showWorkspace(); }
  catch (_) { showLogin(); }
}
function showLogin() { setVisible("loginPanel", true); setVisible("workspace", false); setVisible("logoutBtn", false); }
function showWorkspace() { setVisible("loginPanel", false); setVisible("workspace", true); setVisible("logoutBtn", true); }

$("loginForm").addEventListener("submit", async (event) => {
  event.preventDefault(); $("loginError").textContent = "";
  try {
    await api("/api/login", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ password: $("passwordInput").value }) });
    $("passwordInput").value = ""; showWorkspace(); showToast("Signed in successfully.");
  } catch (error) { $("loginError").textContent = error.message; }
});
$("logoutBtn").addEventListener("click", async () => {
  try { await api("/api/logout", { method: "POST" }); } catch (_) {}
  showLogin(); showToast("You have signed out.");
});

["month", "master"].forEach((kind) => {
  $(`${kind}Input`).addEventListener("change", (event) => setFile(kind, event.target.files[0]));
  const drop = $(`${kind}Drop`);
  ["dragenter", "dragover"].forEach((name) => drop.addEventListener(name, (event) => { event.preventDefault(); drop.classList.add("dragover"); }));
  ["dragleave", "drop"].forEach((name) => drop.addEventListener(name, (event) => { event.preventDefault(); drop.classList.remove("dragover"); }));
  drop.addEventListener("drop", (event) => setFile(kind, event.dataTransfer.files[0]));
});
document.querySelectorAll("[data-remove]").forEach((button) => button.addEventListener("click", () => clearFile(button.dataset.remove)));

$("processBtn").addEventListener("click", async () => {
  if (!state.month || !state.master) return;
  setVisible("errorPanel", false); setVisible("resultPanel", false); setVisible("progressPanel", true);
  $("processBtn").disabled = true; $("progressFill").style.width = "20%";
  $("progressTitle").textContent = "Processing workbooks"; $("progressPercent").textContent = "In progress";
  $("progressMessage").textContent = "Uploading files and validating required columns…";
  const form = new FormData(); form.append("month_dump", state.month); form.append("master_file", state.master);
  let progress = 20;
  const pulse = window.setInterval(() => { progress = Math.min(progress + 7, 88); $("progressFill").style.width = `${progress}%`; }, 850);
  try {
    const { response } = await api("/api/process", { method: "POST", body: form });
    state.outputBlob = await response.blob();
    const monthExt = state.month.name.toLowerCase().endsWith(".xlsm") ? ".xlsm" : ".xlsx";
    state.outputName = `Updated_Month_Dump${monthExt}`;
    $("metricTotal").textContent = response.headers.get("X-Freight-Total") || "—";
    $("metricMatched").textContent = response.headers.get("X-Freight-Matched") || "—";
    $("metricNotFound").textContent = response.headers.get("X-Freight-Not-Found") || "—";
    $("progressFill").style.width = "100%"; $("progressPercent").textContent = "Complete";
    $("progressMessage").textContent = "Your updated workbook has been generated.";
    setVisible("resultPanel", true); showToast("Freight automation completed.");
  } catch (error) {
    setVisible("errorPanel", true); $("errorMessage").textContent = error.message;
    $("progressTitle").textContent = "Processing could not be completed";
    $("progressMessage").textContent = "Review the error details and correct the source files.";
    $("progressFill").style.width = "100%"; $("progressFill").style.background = "#dc2626";
  } finally {
    window.clearInterval(pulse); $("processBtn").disabled = !(state.month && state.master);
  }
});
$("downloadBtn").addEventListener("click", () => {
  if (!state.outputBlob) return;
  const url = URL.createObjectURL(state.outputBlob); const anchor = document.createElement("a");
  anchor.href = url; anchor.download = state.outputName; document.body.appendChild(anchor); anchor.click(); anchor.remove();
  URL.revokeObjectURL(url);
});

checkSession();
