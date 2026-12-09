const state = {
  projects: [],
  activeProjectId: null,
  activePeriodId: null,
  unitRates: [],
  contacts: [],
  assignees: [],
  workTitles: [],
  copySources: [],
  workOrders: [],
  simData: null,
  simItemsDraft: [],
  simDirty: false,
  editingRoId: null,
  editingRateId: null,
  editingContactId: null,
  editingAssigneeId: null,
  editingTitleId: null,
  committees: [],
  committeeCopySources: [],
  committeeFilterProjectId: null,
  editingCommitteeId: null,
  duplicatingCommitteeId: null,
  committeeMembersDraft: [],
  boqDraft: [],
  descManuallyEdited: false,
  resultEndDateManual: false,
  resultPctManual: false,
  currentMinActualPct: 0,
  eventsBound: false,
};

const RESULT_DELIVERED_TEXT = "ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ และจัดส่งให้เจ้าหน้าที่ กทม. เรียบร้อยแล้ว";
const THAI_MONTHS_FULL = [
  "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
  "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"
];

function formatThaiFullDate(isoDate) {
  if (!isoDate) return "[วันสิ้นงวด]";
  const m = String(isoDate).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return isoDate;
  const year = Number(m[1]) + 543;
  const monthIdx = Number(m[2]);
  const day = Number(m[3]);
  const monthName = THAI_MONTHS_FULL[monthIdx] || "";
  if (!monthName || !day) return isoDate;
  return `${day} ${monthName} ${year}`;
}

function parseThaiFullDateToIso(thaiStr) {
  if (!thaiStr) return "";
  const m = String(thaiStr).trim().match(/^(\d{1,2})\s+([^\s]+)\s+(\d{4})$/);
  if (!m) return "";
  const day = Number(m[1]);
  const monthIdx = THAI_MONTHS_FULL.indexOf(m[2].trim());
  const thaiYear = Number(m[3]);
  if (!day || monthIdx <= 0 || !thaiYear) return "";
  const year = thaiYear - 543;
  return `${String(year).padStart(4, "0")}-${String(monthIdx).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

function getPeriodEndDate(periodNo) {
  const proj = state.projects.find((p) => p.id === state.activeProjectId);
  const periods = proj?.periods || [];
  const target = periods.find((p) => Number(p.period_no) === Number(periodNo) && p.end_date);
  if (target) return target.end_date;
  const activeP = periods.find((p) => p.id === state.activePeriodId && p.end_date);
  return activeP ? activeP.end_date : "";
}

function buildAutoDescription(title, projectName) {
  return `${(title || "").trim()}${(projectName || "").trim()}`;
}

function getActivePeriodNo() {
  const proj = state.projects.find((p) => p.id === state.activeProjectId);
  const curP = (proj?.periods || []).find((p) => p.id === state.activePeriodId);
  return curP ? Number(curP.period_no) : 1;
}

const $ = (id) => document.getElementById(id);

function esc(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fmtMoney(n, decimals = 2) {
  const num = Number(n || 0);
  return num.toLocaleString("en-US", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

function toast(msg, type = "ok") {
  const el = document.createElement("div");
  el.className = `toast ${type}`;
  el.textContent = msg;
  $("toastContainer").appendChild(el);
  setTimeout(() => el.remove(), 3500);
}

async function api(url, opts = {}) {
  const res = await fetch(url, {
    headers: { "Content-Type": "application/json", ...(opts.headers || {}) },
    ...opts,
  });
  const text = await res.text();
  let data;
  try {
    data = text ? JSON.parse(text) : {};
  } catch {
    data = { error: text || `Invalid server response (HTTP ${res.status})` };
  }
  if (!res.ok) {
    throw new Error(data.error || `HTTP ${res.status}`);
  }
  return data;
}

function calcBoqItemRaw(qty, price, baseFee, calcType) {
  const q = Number(qty || 0);
  const p = Number(price || 0);
  const b = Number(baseFee || 0);
  if (calcType === "svy_area_tiered") {
    let raw = 0;
    if (q <= 0) raw = 0;
    else if (q <= 5) raw = Math.round(q) * (b > 0 ? b : 7030);
    else if (q <= 20) raw = 30350 + (q - 5) * 4450;
    else if (q <= 50) raw = 97100 + (q - 20) * 3035;
    else if (q <= 100) raw = 188150 + (q - 50) * 1520;
    else raw = 264150 + (q - 100) * 760;
    return Math.round(raw * 100) / 100;
  } else if (calcType === "building_pct") {
    return Math.round(q * (p / 100) * 100) / 100;
  }
  return Math.round((q * p + b) * 100) / 100;
}

function calcBoqItemTotal(qty, price, factor, baseFee, calcType) {
  const f = Number(factor ?? 1.0);
  const raw = calcBoqItemRaw(qty, price, baseFee, calcType);
  return Math.round(raw * f * 100) / 100;
}

function calcDsnDiscount(ihSubtotal, wg, discountType = "pct", discountValue = 0) {
  const sub = Math.max(0, Number(ihSubtotal || 0));
  if (String(wg || "").trim().toUpperCase() !== "DSN") {
    return { net: Math.round(sub * 100) / 100, discountAmt: 0, type: "pct", value: 0 };
  }
  const type = String(discountType || "").trim().toLowerCase() === "amount" ? "amount" : "pct";
  let val = Math.max(0, Number(discountValue || 0));
  let discountAmt = 0;
  if (type === "pct") {
    val = Math.min(100, val);
    discountAmt = Math.round(sub * (val / 100) * 100) / 100;
  } else {
    discountAmt = Math.round(Math.min(sub, val) * 100) / 100;
  }
  const net = Math.round(Math.max(0, sub - discountAmt) * 100) / 100;
  return { net, discountAmt, type, value: val };
}

function syncDsnDiscountInputAttrs() {
  const type = $("fDsnDiscountType")?.value === "amount" ? "amount" : "pct";
  const inp = $("fDsnDiscountValue");
  const unitEl = $("dsnDiscountUnitLabel");
  if (!inp || !unitEl) return;
  if (type === "pct") {
    inp.max = "100";
    inp.step = "1";
    unitEl.textContent = "%";
  } else {
    inp.removeAttribute("max");
    inp.step = "1000";
    unitEl.textContent = "บาท (หักจากยอด Inhouse)";
  }
}

function openModal(id) { $(id).classList.remove("hidden"); }
function closeModal(id) { $(id).classList.add("hidden"); }

document.addEventListener("click", (e) => {
  const closeTarget = e.target.getAttribute("data-close");
  if (closeTarget) closeModal(closeTarget);
  if (e.target.classList.contains("modal-backdrop")) {
    e.target.closest(".modal").classList.add("hidden");
  }
});

// ================= INIT & NAVIGATION =================
function renderDashboardBanner(title, detail, isError = false, showRetry = false) {
  const container = $("dashboardKpis");
  if (!container) return;
  container.innerHTML = `
    <div class="status-banner ${isError ? "err" : ""}">
      <strong>${esc(title)}</strong>
      <div class="muted-text" style="color:inherit">${detail}</div>
      ${showRetry ? `<button type="button" id="btnRetryInit" class="btn btn-primary btn-sm" style="margin-top:6px">ลองโหลดใหม่อีกครั้ง</button>` : ""}
    </div>
  `;
  const retryBtn = $("btnRetryInit");
  if (retryBtn) {
    retryBtn.addEventListener("click", () => {
      initApp().catch((err) => handleInitError(err));
    });
  }
}

function handleInitError(err) {
  console.error(err);
  const msg = err?.message || "เกิดข้อผิดพลาดในการโหลดระบบ";
  renderDashboardBanner(
    "ไม่สามารถเชื่อมต่อเซิร์ฟเวอร์ระบบได้ที่ http://127.0.0.1:8765",
    `รายละเอียด: ${esc(msg)}<br>กรุณาตรวจสอบว่าหน้าต่างโปรแกรม (<code>start_app.bat</code> หรือ <code>python server.py</code>) ยังเปิดทำงานอยู่ แล้วกดปุ่มด้านล่างเพื่อลองใหม่`,
    true,
    true
  );
  toast(msg, "err");
}

async function initApp() {
  bindEvents();
  if (window.location.protocol === "file:") {
    renderDashboardBanner(
      "กรุณาเปิดใช้งานผ่านเว็บเซิร์ฟเวอร์ (ห้ามเปิดไฟล์ index.html โดยตรง)",
      'โปรดดับเบิลคลิกไฟล์ <code>start_app.bat</code> แล้วใช้งานผ่าน <a href="http://127.0.0.1:8765">http://127.0.0.1:8765</a>',
      true,
      false
    );
    return;
  }

  renderDashboardBanner("กำลังเชื่อมต่อและโหลดข้อมูลโครงการ...", "โปรดรอสักครู่", false, false);

  const maxAttempts = 4;
  let lastErr = null;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      await Promise.all([loadUnitRates(), loadContacts(), loadAssignees(), loadWorkTitles()]);
      await loadProjects();
      return;
    } catch (err) {
      lastErr = err;
      if (attempt < maxAttempts) {
        await new Promise((resolve) => setTimeout(resolve, 600));
      }
    }
  }
  throw lastErr;
}

function bindEvents() {
  if (state.eventsBound) return;
  state.eventsBound = true;
  // Tabs
  document.querySelectorAll(".nav-tab").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  });
  document.querySelectorAll(".subtab").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".subtab").forEach((b) => b.classList.remove("active"));
      document.querySelectorAll(".subtab-panel").forEach((p) => p.classList.remove("active"));
      btn.classList.add("active");
      $(`subtab-${btn.dataset.subtab}`).classList.add("active");
    });
  });

  $("projectSelect").addEventListener("change", async (e) => {
    state.activeProjectId = Number(e.target.value);
    await api(`/api/projects/${state.activeProjectId}/activate`, { method: "POST", body: "{}" });
    populatePeriodSelect();
    await refreshActiveTab();
  });

  $("globalPeriodSelect").addEventListener("change", async (e) => {
    state.activePeriodId = Number(e.target.value);
    state.simDirty = false;
    await refreshActiveTab();
  });

  // Work orders filters
  $("roSearchInput").addEventListener("input", renderWorkOrdersTable);
  $("roGroupFilter").addEventListener("change", renderWorkOrdersTable);
  $("roAgencyFilter").addEventListener("change", renderWorkOrdersTable);
  $("roBoqFilter").addEventListener("change", renderWorkOrdersTable);
  $("btnRenumberROs").addEventListener("click", renumberProjectROs);
  $("btnAddRO").addEventListener("click", () => openRoModal(null));
  $("btnSaveRO").addEventListener("click", saveWorkOrder);
  $("btnAddBoqRow").addEventListener("click", () => {
    addBoqDraftRow();
    renderBoqRows();
  });
  $("fWorkGroup").addEventListener("change", onWorkGroupChange);
  $("fManualEst").addEventListener("input", updateBoqFooterTotal);
  $("fDsnDiscountType").addEventListener("change", () => {
    syncDsnDiscountInputAttrs();
    updateBoqFooterTotal();
  });
  $("fDsnDiscountValue").addEventListener("input", updateBoqFooterTotal);
  $("fContactName").addEventListener("input", onContactNameInput);
  $("fContactName").addEventListener("change", onContactNameInput);

  $("fTitleSelect").addEventListener("change", () => {
    if ($("fTitleSelect").value === "__CUSTOM__") {
      $("fTitleCustom").classList.remove("hidden");
      $("fTitleCustom").focus();
    } else {
      $("fTitleCustom").classList.add("hidden");
    }
    syncAutoDescription(false);
  });
  $("fTitleCustom").addEventListener("input", () => syncAutoDescription(false));
  $("fProjectName").addEventListener("input", () => syncAutoDescription(false));
  $("fDescription").addEventListener("input", () => {
    const cur = $("fDescription").value.trim();
    const auto = buildAutoDescription(getEffectiveTitle(), $("fProjectName").value).trim();
    state.descManuallyEdited = Boolean(cur && cur !== auto);
  });
  $("btnSyncDesc").addEventListener("click", () => syncAutoDescription(true));

  $("btnApplyCopyRo").addEventListener("click", async () => {
    const srcId = Number($("fCopyFromRo").value || 0);
    if (!srcId) return toast("กรุณาเลือกใบสั่งงานที่ต้องการคัดลอก", "err");
    try {
      const res = await api(`/api/work-orders/${srcId}`);
      applyCopiedWorkOrderData(res.work_order);
    } catch (err) {
      toast(err.message || "ไม่สามารถดึงข้อมูลใบสั่งงานได้", "err");
    }
  });

  document.querySelectorAll('input[name="fResultMode"]').forEach((r) => {
    r.addEventListener("change", updateResultSummaryUI);
  });
  $("fResultEndDate").addEventListener("focus", () => {
    $("fResultModeProgress").checked = true;
    updateResultSummaryUI();
  });
  $("fResultEndDate").addEventListener("input", () => {
    state.resultEndDateManual = true;
    $("fResultModeProgress").checked = true;
    updateResultSummaryUI();
  });
  $("fResultEndDate").addEventListener("change", () => {
    state.resultEndDateManual = true;
    $("fResultModeProgress").checked = true;
    updateResultSummaryUI();
  });
  $("fResultPct").addEventListener("focus", () => {
    $("fResultModeProgress").checked = true;
    updateResultSummaryUI();
  });
  $("fResultPct").addEventListener("input", () => {
    state.resultPctManual = true;
    $("fResultModeProgress").checked = true;
    updateResultSummaryUI();
  });
  $("fResultPct").addEventListener("change", () => {
    state.resultPctManual = true;
    if (Number($("fResultPct").value || 0) < state.currentMinActualPct) {
      toast(`ความก้าวหน้าไม่สามารถน้อยกว่างวดก่อนหน้า (${state.currentMinActualPct}%) ได้`, "err");
      $("fResultPct").value = state.currentMinActualPct;
    }
    $("fResultModeProgress").checked = true;
    updateResultSummaryUI();
  });
  $("fActualPct").addEventListener("input", () => onActualPctChange(false));
  $("fActualPct").addEventListener("change", () => onActualPctChange(true));
  $("fCreatedPeriod").addEventListener("input", () => {
    if (!state.resultEndDateManual) {
      $("fResultEndDate").value = getPeriodEndDate($("fCreatedPeriod").value);
      updateResultSummaryUI();
    }
  });
  $("fCreatedPeriod").addEventListener("change", () => {
    if (!state.resultEndDateManual) {
      $("fResultEndDate").value = getPeriodEndDate($("fCreatedPeriod").value);
      updateResultSummaryUI();
    }
  });

  // Simulator controls
  $("simFilterSelect").addEventListener("change", renderSimulatorTable);
  $("simSearchInput").addEventListener("input", renderSimulatorTable);
  $("btnSaveClaims").addEventListener("click", saveSimulatorClaims);
  $("btnAutoBalance").addEventListener("click", runAutoBalance);
  $("btnToggleLock").addEventListener("click", togglePeriodLock);

  // Reports
  $("btnDownloadZip").addEventListener("click", () => {
    if (!state.activePeriodId) return;
    window.location.href = `/api/periods/${state.activePeriodId}/export-zip`;
  });
  document.querySelectorAll(".dl-single").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (!state.activePeriodId) return;
      window.location.href = `/api/periods/${state.activePeriodId}/export-file?type=${btn.dataset.type}`;
    });
  });

  // New Project modal
  $("btnNewProject").addEventListener("click", openNewProjectModal);
  $("btnSaveProject").addEventListener("click", saveNewProject);

  // Settings
  $("urGroupFilter").addEventListener("change", renderRatesTable);
  $("urWG").addEventListener("change", () => {
    if (!state.editingRateId) {
      $("urFactor").value = $("urWG").value === "DSN" ? 0.6 : 1.0;
    }
  });
  $("btnAddRate").addEventListener("click", () => openRateModal(null));
  $("btnSaveRate").addEventListener("click", saveUnitRate);
  $("contactSearchInput").addEventListener("input", renderContactsTable);
  $("btnAddContact").addEventListener("click", () => openContactModal(null));
  $("btnSaveContact").addEventListener("click", saveContact);
  $("assigneeSearchInput").addEventListener("input", renderAssigneesTable);
  $("btnAddAssignee").addEventListener("click", () => openAssigneeModal(null));
  $("btnSaveAssignee").addEventListener("click", saveAssignee);
  $("titleSearchInput").addEventListener("input", renderWorkTitlesTable);
  $("btnAddTitle").addEventListener("click", () => openTitleModal(null));
  $("btnSaveTitle").addEventListener("click", saveWorkTitle);
  $("committeeProjectFilter").addEventListener("change", async (e) => {
    state.committeeFilterProjectId = Number(e.target.value || 0);
    await loadCommittees();
  });
  $("btnAddCommittee").addEventListener("click", () => openCommitteeModal(null));
  $("btnAddCommitteeMember").addEventListener("click", () => {
    addCommitteeMemberRow();
    renderCommitteeMembersDraft();
  });
  $("btnPickCommitteeContact").addEventListener("click", pickContactForCommittee);
  $("btnApplyCopyCommittee").addEventListener("click", async () => {
    const srcId = Number($("fCopyFromCommittee").value || 0);
    if (!srcId) return toast("กรุณาเลือกชุดคำสั่งที่ต้องการคัดลอก", "err");
    try {
      const res = await api(`/api/committees/${srcId}`);
      applyCopiedCommitteeData(res.committee);
    } catch (err) {
      toast(err.message || "ไม่สามารถดึงข้อมูลชุดคำสั่งได้", "err");
    }
  });
  $("btnSaveCommittee").addEventListener("click", saveCommitteeOrder);
  $("btnConfirmDupCommittee").addEventListener("click", confirmDuplicateCommittee);
}

async function switchTab(tabName) {
  document.querySelectorAll(".nav-tab").forEach((b) => b.classList.remove("active"));
  document.querySelectorAll(".tab-panel").forEach((p) => p.classList.remove("active"));
  document.querySelector(`.nav-tab[data-tab="${tabName}"]`).classList.add("active");
  $(`tab-${tabName}`).classList.add("active");
  await refreshActiveTab();
}

async function refreshActiveTab() {
  const activeTab = document.querySelector(".nav-tab.active").dataset.tab;
  if (activeTab === "dashboard") await loadDashboard();
  else if (activeTab === "workorders") await loadWorkOrders();
  else if (activeTab === "simulator") await loadSimulator();
  else if (activeTab === "reports") await loadReportPreview();
  else if (activeTab === "settings") {
    renderRatesTable();
    renderContactsTable();
    renderAssigneesTable();
    renderWorkTitlesTable();
    await loadCommittees();
  }
}

// ================= PROJECTS & PERIODS =================
async function loadProjects() {
  const res = await api("/api/projects");
  state.projects = res.projects || [];
  if (!state.projects.length) {
    $("projectSelect").innerHTML = `<option value="">-- ยังไม่มีโครงการ --</option>`;
    $("globalPeriodSelect").innerHTML = `<option value="">-- ไม่มีงวด --</option>`;
    renderDashboardBanner(
      "ยังไม่มีโครงการในระบบ",
      'กดปุ่ม <strong>+ โครงการใหม่</strong> ที่มุมขวาบนเพื่อสร้างโครงการแรก',
      false,
      false
    );
    return;
  }
  const active = state.projects.find((p) => p.is_active) || state.projects[0];
  if (!state.activeProjectId || !state.projects.some((p) => p.id === state.activeProjectId)) {
    state.activeProjectId = active.id;
  }
  $("projectSelect").innerHTML = state.projects
    .map((p) => `<option value="${p.id}" ${p.id === state.activeProjectId ? "selected" : ""}>${esc(p.code)} — ${esc(p.name)}</option>`)
    .join("");
  if (!state.committeeFilterProjectId || !state.projects.some((p) => p.id === state.committeeFilterProjectId)) {
    state.committeeFilterProjectId = state.activeProjectId;
  }
  const cpf = $("committeeProjectFilter");
  if (cpf) {
    cpf.innerHTML = state.projects
      .map((p) => `<option value="${p.id}" ${p.id === state.committeeFilterProjectId ? "selected" : ""}>${esc(p.code)} — ${esc(p.name)}</option>`)
      .join("");
  }
  populatePeriodSelect();
  await refreshActiveTab();
}

function populatePeriodSelect() {
  const proj = state.projects.find((p) => p.id === state.activeProjectId);
  if (!proj) return;
  const periods = proj.periods || [];
  if (!periods.length) return;
  if (!periods.some((p) => p.id === state.activePeriodId)) {
    state.activePeriodId = periods[0].id;
  }
  $("globalPeriodSelect").innerHTML = periods
    .map((p) => `<option value="${p.id}" ${p.id === state.activePeriodId ? "selected" : ""}>งวดที่ ${p.period_no} (${esc(p.month_label)})${p.status === "locked" ? " [ล็อก]" : ""}</option>`)
    .join("");
}

async function openNewProjectModal() {
  $("pCode").value = "";
  $("pName").value = "";
  const sel = $("pCopyCommitteeFrom");
  if (sel) {
    sel.innerHTML = `<option value="">-- ไม่คัดลอก (กำหนดภายหลัง) --</option>`;
    try {
      const res = await api(`/api/committees/copy-sources?project_id=${state.activeProjectId || 0}`);
      const sources = res.sources || [];
      sel.innerHTML += sources.map((s) =>
        `<option value="${s.id}">${esc(s.project_code)} • ${esc(s.order_no || s.order_title)} (${s.member_count} คน)</option>`
      ).join("");
    } catch {
      // Ignore if copy sources fail to load
    }
  }
  openModal("projModal");
}

async function saveNewProject() {
  const code = $("pCode").value.trim();
  const name = $("pName").value.trim();
  if (!code || !name) return toast("กรุณาระบุรหัสและชื่อโครงการ", "err");
  const copyCommitteeId = $("pCopyCommitteeFrom")?.value ? Number($("pCopyCommitteeFrom").value) : null;
  const res = await api("/api/projects", {
    method: "POST",
    body: JSON.stringify({
      code,
      name,
      contract_value: Number($("pContract").value || 25698029.50),
      total_periods: Number($("pPeriods").value || 11),
      copy_committee_from_id: copyCommitteeId,
    }),
  });
  await api(`/api/projects/${res.id}/activate`, { method: "POST", body: "{}" });
  state.activeProjectId = res.id;
  state.committeeFilterProjectId = res.id;
  closeModal("projModal");
  toast("สร้างโครงการใหม่เรียบร้อย");
  await loadProjects();
}

// ================= DASHBOARD =================
async function loadDashboard() {
  if (!state.activeProjectId) return;
  const d = await api(`/api/projects/${state.activeProjectId}/dashboard`);
  const t41 = d.table_4_1;
  const cumVal = t41.total_cum_value;
  const contract = d.project.contract_value;
  const cumContractPct = contract > 0 ? (cumVal / contract) * 100 : 0;

  const activePeriods = d.period_summaries.filter((p) => p.achieved_value > 0);
  const cumContractDue = activePeriods.reduce((acc, p) => acc + p.contract_amount, 0);
  const cumDiff = cumVal - cumContractDue;

  $("dashboardKpis").innerHTML = `
    <div class="kpi-card">
      <div class="kpi-label">มูลค่าผลงานสะสมรวม (ถึงงวดที่ ${d.latest_active_period.period_no})</div>
      <div class="kpi-val">${fmtMoney(cumVal, 0)} บาท</div>
      <div class="kpi-sub pos">คิดเป็น ${cumContractPct.toFixed(2)}% ของสัญญา (${fmtMoney(contract, 0)} บ.)</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">ผลต่างสะสมเทียบยอดเบิกสัญญา</div>
      <div class="kpi-val ${cumDiff >= 0 ? "pos" : "neg"}">${cumDiff >= 0 ? "+" : ""}${fmtMoney(cumDiff, 0)} บาท</div>
      <div class="kpi-sub">ยอดเบิก ${fmtMoney(d.project.monthly_billing, 0)} / เป้า +20%: ${fmtMoney(d.project.monthly_target, 0)} บ./งวด</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">จำนวนใบสั่งงานทั้งหมดในโครงการ</div>
      <div class="kpi-val">${d.total_work_orders} ใบงาน</div>
      <div class="kpi-sub">แล้วเสร็จ ${d.completed_work_orders} • อยู่ระหว่างดำเนินการ/ค้าง ${d.unfinished_count} งาน</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">มูลค่างานงวดล่าสุดที่มีบันทึก (งวด ${d.latest_active_period.period_no})</div>
      <div class="kpi-val">${fmtMoney(t41.total_this_value, 0)} บาท</div>
      <div class="kpi-sub ${t41.total_this_value >= d.project.monthly_billing ? "pos" : "neg"}">
        ${t41.total_this_value >= d.project.monthly_target ? "เกินเป้าหมาย +20% แล้ว" : t41.total_this_value >= d.project.monthly_billing ? "ผ่านยอดเบิกรายเดือน" : "ต่ำกว่ายอดเบิกรายเดือน"}
      </div>
    </div>
  `;

  renderDashboardChart(d.period_summaries, d.project.monthly_billing, d.project.monthly_target);
  renderDashboardGroupBars(t41.rows);
}

function renderDashboardChart(summaries, billingAmt, targetAmt) {
  const maxY = Math.max(
    targetAmt * 1.15,
    ...summaries.map((s) => s.achieved_value || 0),
    3500000
  );
  const w = 680, h = 270, padL = 56, padR = 20, padT = 22, padB = 38;
  const plotW = w - padL - padR;
  const plotH = h - padT - padB;
  const n = summaries.length || 11;
  const colW = plotW / n;
  const barW = Math.min(34, colW * 0.56);

  const yPos = (val) => padT + plotH - (val / maxY) * plotH;

  let gridLines = "";
  for (let i = 0; i <= 4; i++) {
    const v = (maxY / 4) * i;
    const y = yPos(v);
    gridLines += `<line x1="${padL}" y1="${y}" x2="${w - padR}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="3,3" />
      <text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="10.5" fill="#64748b">${(v / 1000000).toFixed(1)}M</text>`;
  }

  let bars = "";
  summaries.forEach((s, idx) => {
    const x = padL + idx * colW + (colW - barW) / 2;
    const val = s.achieved_value || 0;
    const bh = (val / maxY) * plotH;
    const y = padT + plotH - bh;
    const fill = val === 0 ? "#cbd5e1" : val >= targetAmt ? "#10b981" : val >= billingAmt ? "#2563eb" : "#ef4444";
    bars += `<g>
      <rect x="${x}" y="${y}" width="${barW}" height="${Math.max(2, bh)}" rx="4" fill="${fill}">
        <title>งวด ${s.period_no} (${s.month_label}): ${fmtMoney(val, 0)} บาท</title>
      </rect>
      ${val > 0 ? `<text x="${x + barW / 2}" y="${y - 5}" text-anchor="middle" font-size="9.5" font-weight="700" fill="#334155">${(val / 1000000).toFixed(2)}</text>` : ""}
      <text x="${x + barW / 2}" y="${h - 16}" text-anchor="middle" font-size="10.5" font-weight="600" fill="#475569">งวด ${s.period_no}</text>
      <text x="${x + barW / 2}" y="${h - 4}" text-anchor="middle" font-size="9" fill="#94a3b8">${esc(s.month_label)}</text>
    </g>`;
  });

  const yBill = yPos(billingAmt);
  const yTarg = yPos(targetAmt);

  $("dashPeriodChart").innerHTML = `
    <svg viewBox="0 0 ${w} ${h}" style="width:100%;min-width:520px;height:auto;">
      ${gridLines}
      ${bars}
      <line x1="${padL}" y1="${yBill}" x2="${w - padR}" y2="${yBill}" stroke="#f59e0b" stroke-width="2" stroke-dasharray="6,4" />
      <line x1="${padL}" y1="${yTarg}" x2="${w - padR}" y2="${yTarg}" stroke="#10b981" stroke-width="2" stroke-dasharray="4,3" />
    </svg>
  `;
}

function renderDashboardGroupBars(rows) {
  const colors = { DSN: "var(--dsn)", SVY: "var(--svy)", DWG: "var(--dwg)", MMP: "var(--mmp)" };
  $("dashGroupBreakdown").innerHTML = rows.map((r) => `
    <div class="gb-row">
      <div class="gb-head">
        <strong>${esc(r.short_label)}</strong>
        <span>${fmtMoney(r.cum_value, 0)} บ. (${r.cum_pct.toFixed(2)}%)</span>
      </div>
      <div class="gb-track">
        <div class="gb-fill" style="width:${Math.min(100, r.cum_pct)}%; background:${colors[r.work_group] || "#334155"}"></div>
      </div>
    </div>
  `).join("");
}

// ================= WORK ORDERS & BOQ =================
async function loadWorkOrders() {
  if (!state.activeProjectId) return;
  const qs = state.activePeriodId ? `?period_id=${state.activePeriodId}` : "";
  const res = await api(`/api/projects/${state.activeProjectId}/work-orders${qs}`);
  state.workOrders = res.work_orders;
  const agencies = [...new Set(state.workOrders.map((w) => w.agency_code).filter(Boolean))];
  const agSel = $("roAgencyFilter");
  const curAg = agSel.value;
  agSel.innerHTML = `<option value="ALL">ทุกหน่วยงาน</option>` + agencies.map((a) => `<option value="${esc(a)}">${esc(a)}</option>`).join("");
  if (agencies.includes(curAg)) agSel.value = curAg;
  renderWorkOrdersTable();
}

function renderWorkOrdersTable() {
  const q = ($("roSearchInput").value || "").toLowerCase().trim();
  const wg = $("roGroupFilter").value;
  const ag = $("roAgencyFilter").value;
  const boqF = $("roBoqFilter").value;
  const filtered = state.workOrders.filter((w) => {
    const hasBoq = w.boq_items.length > 0 || w.estimated_value > 0;
    if (wg !== "ALL" && w.work_group !== wg) return false;
    if (ag !== "ALL" && w.agency_code !== ag) return false;
    if (boqF === "NO_BOQ" && hasBoq) return false;
    if (boqF === "HAS_BOQ" && !hasBoq) return false;
    if (q) {
      const hay = `${w.ro_code} ${w.description} ${w.project_name} ${w.contact_name} ${w.agency_code}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  if (!filtered.length) {
    $("roTableBody").innerHTML = `<tr><td colspan="8" class="text-center muted-text" style="padding:28px">ยังไม่มีใบสั่งงานที่ตรงเงื่อนไข — กดปุ่ม "+ เปิดใบสั่งงานใหม่ (RO)" เพื่อเริ่มต้น</td></tr>`;
    return;
  }

  $("roTableBody").innerHTML = filtered.map((w) => {
    const hasBoq = w.boq_items.length > 0 || w.estimated_value > 0;
    const boqBadge = w.boq_items.length > 0
      ? `<span class="badge badge-has-boq">มี BOQ (${w.boq_items.length} รายการ)</span>`
      : w.estimated_value > 0
        ? `<span class="badge badge-has-boq">ประเมินเหมาจ่าย</span>`
        : `<span class="badge badge-no-boq">ยังไม่มี BOQ</span>`;
    const discVal = Number(w.discount_value || 0);
    const discBadge = (w.work_group === "DSN" && discVal > 0)
      ? `<span class="badge badge-discount">${w.discount_type === "amount" ? `ลด ${fmtMoney(discVal, 0)} บ.` : `ลด ${Number(discVal.toFixed(2))}%`}</span>`
      : "";
    return `
    <tr class="${hasBoq ? "row-has-boq" : "row-no-boq"}">
      <td><span class="badge badge-${w.work_group}">${esc(w.ro_code)}</span></td>
      <td>งวด ${w.created_period_no}</td>
      <td class="ro-desc-cell">
        <div>${esc(w.description)}</div>
        <div class="ro-title-sub">${boqBadge} ${discBadge} ${w.request_date ? `• สั่ง: ${esc(w.request_date)}` : ""} ${w.assign_to ? `• ทีม: ${esc(w.assign_to)}` : ""}</div>
      </td>
      <td>
        <div>${esc(w.contact_name || "-")}</div>
        <div class="ro-title-sub">${esc(w.agency_code)}</div>
      </td>
      <td class="text-right">${hasBoq ? `<strong>${fmtMoney(w.estimated_value, 2)}</strong>` : `<span class="muted-text">รอประเมิน</span>`}</td>
      <td class="text-center">${w.actual_pct.toFixed(0)}%</td>
      <td class="text-center"><strong class="${w.total_claimed_pct >= 99.99 ? "pos" : "warn"}">${w.total_claimed_pct.toFixed(0)}%</strong></td>
      <td class="text-center">
        <button class="btn btn-sm btn-outline" onclick="openRoModal(${w.id})">แก้ไข</button>
        <button class="btn btn-sm btn-outline" onclick="copyWorkOrder(${w.id})">คัดลอก</button>
        <button class="btn btn-sm btn-danger-ghost" onclick="deleteWorkOrder(${w.id})">ลบ</button>
      </td>
    </tr>
  `;
  }).join("");
}

async function renumberProjectROs() {
  if (!state.activeProjectId) return;
  if (!confirm("จัดเรียงเลขที่ RO ใหม่ทั้งหมด (1, 2, 3...) ตามลำดับวันที่สั่งงาน (Request Date)?")) return;
  const res = await api(`/api/projects/${state.activeProjectId}/renumber-ros`, { method: "POST", body: "{}" });
  toast(`จัดเรียงเลขที่ RO ใหม่ ${res.renumbered} รายการเรียบร้อย`);
  await loadWorkOrders();
}

function addBoqDraftRow(preset = null) {
  const wg = $("fWorkGroup").value;
  const matchingRates = state.unitRates.filter((r) => r.work_group === wg);
  const firstRate = matchingRates[0] || null;
  state.boqDraft.push(preset ? { ...preset } : {
    unit_rate_id: firstRate ? firstRate.id : null,
    item_name: firstRate ? firstRate.item_name : "รายการงาน",
    quantity: 1,
    unit: firstRate ? firstRate.unit : "งาน",
    unit_price: firstRate ? firstRate.unit_price : 0,
    inhouse_factor: firstRate ? firstRate.inhouse_factor : (wg === "DSN" ? 0.6 : 1.0),
    base_fee: firstRate ? firstRate.base_fee : 0,
    calc_type: firstRate ? firstRate.calc_type : "standard",
  });
}

function onWorkGroupChange() {
  const wg = $("fWorkGroup").value;
  const curTitle = getEffectiveTitle();
  populateTitleSelect(curTitle);
  const matchingRates = state.unitRates.filter((r) => r.work_group === wg);
  const firstRate = matchingRates[0] || null;
  state.boqDraft.forEach((row) => {
    if (row.unit_rate_id == null) {
      row.inhouse_factor = wg === "DSN" ? 0.6 : 1.0;
      return;
    }
    const matched = state.unitRates.find((r) => r.id === Number(row.unit_rate_id));
    if (!matched || matched.work_group !== wg) {
      if (firstRate) {
        row.unit_rate_id = firstRate.id;
        row.item_name = firstRate.item_name;
        row.unit = firstRate.unit;
        row.unit_price = firstRate.unit_price;
        row.inhouse_factor = firstRate.inhouse_factor;
        row.base_fee = firstRate.base_fee;
        row.calc_type = firstRate.calc_type;
      } else {
        row.unit_rate_id = null;
        row.calc_type = "standard";
      }
    }
  });
  renderBoqRows();
}

function getEffectiveTitle() {
  const selVal = $("fTitleSelect").value;
  if (selVal === "__CUSTOM__") {
    return ($("fTitleCustom").value || "").trim();
  }
  return (selVal || "").trim();
}

function populateTitleSelect(selectedTitle = "") {
  const sel = $("fTitleSelect");
  const customInp = $("fTitleCustom");
  const wg = $("fWorkGroup").value;
  const curTitle = (selectedTitle || "").trim();

  const primary = state.workTitles.filter((t) => !t.work_group || t.work_group === wg);
  const others = state.workTitles.filter((t) => t.work_group && t.work_group !== wg);

  let html = `<option value="">-- เลือกชื่อเรื่อง --</option>`;
  if (primary.length) {
    html += `<optgroup label="ชื่อเรื่องที่ใช้บ่อย (${esc(wg)})">`;
    html += primary.map((t) => `<option value="${esc(t.title)}">${esc(t.title)}</option>`).join("");
    html += `</optgroup>`;
  }
  if (others.length) {
    html += `<optgroup label="ชื่อเรื่องกลุ่มงานอื่น">`;
    html += others.map((t) => `<option value="${esc(t.title)}">${esc(t.title)} (${esc(t.work_group)})</option>`).join("");
    html += `</optgroup>`;
  }
  html += `<option value="__CUSTOM__">อื่นๆ (พิมพ์กำหนดเอง...)</option>`;
  sel.innerHTML = html;

  const matched = state.workTitles.some((t) => t.title.trim() === curTitle);
  if (curTitle && matched) {
    sel.value = curTitle;
    customInp.value = "";
    customInp.classList.add("hidden");
  } else if (curTitle) {
    sel.value = "__CUSTOM__";
    customInp.value = curTitle;
    customInp.classList.remove("hidden");
  } else {
    sel.value = "";
    customInp.value = "";
    customInp.classList.add("hidden");
  }
}

function syncAutoDescription(force = false) {
  if (!force && state.descManuallyEdited) return;
  $("fDescription").value = buildAutoDescription(getEffectiveTitle(), $("fProjectName").value);
  if (force) state.descManuallyEdited = false;
}

function onActualPctChange(enforceFloor = false) {
  const raw = $("fActualPct").value;
  if (raw === "" && !enforceFloor) return;
  let pct = Number(raw || 0);
  if (pct > 100) {
    pct = 100;
    if (enforceFloor) $("fActualPct").value = 100;
  }
  if (enforceFloor && pct < state.currentMinActualPct) {
    toast(`ความก้าวหน้าไม่สามารถน้อยกว่างวดก่อนหน้า (${state.currentMinActualPct}%) ได้`, "err");
    pct = state.currentMinActualPct;
    $("fActualPct").value = pct;
  }
  if (pct >= 100) {
    $("fResultModeDelivered").checked = true;
    $("fResultPct").value = 100;
  } else {
    $("fResultModeProgress").checked = true;
    $("fResultPct").value = Math.max(pct, state.currentMinActualPct);
  }
  state.resultPctManual = false;
  updateResultSummaryUI();
}

async function loadCopySources() {
  const res = await api(`/api/work-orders/copy-sources?project_id=${state.activeProjectId || ""}`);
  state.copySources = res.sources || [];
  const sel = $("fCopyFromRo");
  if (!state.copySources.length) {
    sel.innerHTML = `<option value="">-- ยังไม่มีใบสั่งงานเดิม --</option>`;
    return;
  }
  const byProj = {};
  const order = [];
  state.copySources.forEach((s) => {
    const key = s.project_code || "อื่นๆ";
    if (!byProj[key]) {
      byProj[key] = [];
      order.push(key);
    }
    byProj[key].push(s);
  });
  let html = `<option value="">-- เลือกใบสั่งงานที่ต้องการคัดลอก --</option>`;
  html += order.map((pcode) => {
    const opts = byProj[pcode].map((s) => {
      const snippet = (s.description || s.project_name || "").slice(0, 60);
      return `<option value="${s.id}">${esc(s.ro_code)} — ${esc(snippet)}</option>`;
    }).join("");
    return `<optgroup label="โครงการ ${esc(pcode)}">${opts}</optgroup>`;
  }).join("");
  sel.innerHTML = html;
}

function applyCopiedWorkOrderData(src) {
  if (!src) return;
  const proj = state.projects.find((p) => p.id === state.activeProjectId);
  const curPeriod = (proj?.periods || []).find((p) => p.id === state.activePeriodId);
  const activePno = curPeriod ? Number(curPeriod.period_no) : 1;

  state.editingRoId = null;
  state.currentMinActualPct = 0;
  state.resultEndDateManual = false;
  state.resultPctManual = false;

  $("roModalTitle").textContent = `เปิดใบสั่งงานใหม่ (คัดลอกจาก ${src.ro_code})`;
  $("fWorkGroup").value = src.work_group || "DSN";
  $("fRoNumber").value = "";
  $("fCreatedPeriod").value = activePno;
  populateTitleSelect(src.title || "");
  $("fProjectName").value = src.project_name || "";
  $("fDescription").value = src.description || "";
  $("fContactName").value = src.contact_name || "";
  $("fAgencyCode").value = src.agency_code || "สวก.";
  populateAssigneeSelect(src.assign_to || "");
  $("fReqDate").value = curPeriod?.start_date || new Date().toISOString().slice(0, 10);
  $("fCompDate").value = "";

  $("fActualPct").min = 0;
  $("fResultPct").min = 0;
  $("actualPctHint").textContent = "";
  $("actualPctHint").className = "muted-text";
  $("fActualPct").value = 100;
  $("fResultModeDelivered").checked = true;
  $("fResultEndDate").value = getPeriodEndDate(activePno);
  $("fResultPct").value = 100;

  const estVal = Number(src.estimated_value || 0);
  const rawStored = Number(src.raw_estimated_value || 0);
  const hasBoqItems = (src.boq_items || []).length > 0;
  if (!hasBoqItems && (src.work_group || "") === "DSN") {
    $("fManualEst").value = rawStored > 0 ? rawStored : (estVal > 0 ? Math.round((estVal / 0.6) * 100) / 100 : 0);
  } else {
    $("fManualEst").value = estVal;
  }
  $("fDsnDiscountType").value = src.discount_type === "amount" ? "amount" : "pct";
  $("fDsnDiscountValue").value = Number(src.discount_value || 0);
  syncDsnDiscountInputAttrs();
  state.boqDraft = (src.boq_items || []).map((b) => ({
    unit_rate_id: b.unit_rate_id ?? null,
    item_name: b.item_name || "รายการงาน",
    quantity: Number(b.quantity || 0),
    unit: b.unit || "",
    unit_price: Number(b.unit_price || 0),
    inhouse_factor: Number(b.inhouse_factor ?? 1.0),
    base_fee: Number(b.base_fee || 0),
    calc_type: b.calc_type || "standard",
  }));

  const autoDesc = buildAutoDescription(src.title || "", src.project_name || "").trim();
  const curDesc = (src.description || "").trim();
  state.descManuallyEdited = Boolean(curDesc && curDesc !== autoDesc);

  updateResultSummaryUI();
  onContactNameInput();
  renderBoqRows();
  toast(`คัดลอกข้อมูลจาก ${src.ro_code} แล้ว — แก้ไขรายละเอียดและกดบันทึกเพื่อเปิดใบงานใหม่`);
}

window.copyWorkOrder = function (roId) {
  const src = state.workOrders.find((x) => x.id === roId);
  if (!src) return;
  openRoModal(null);
  applyCopiedWorkOrderData(src);
};

function buildResultSummaryText() {
  if ($("fResultModeDelivered").checked) {
    return RESULT_DELIVERED_TEXT;
  }
  const endDateIso = $("fResultEndDate").value;
  const thaiDate = formatThaiFullDate(endDateIso);
  const rawPct = $("fResultPct").value;
  const pct = rawPct === "" || rawPct === null || Number.isNaN(Number(rawPct)) ? "0" : String(Number(rawPct));
  return `ถึงวันที่ ${thaiDate} ที่ปรึกษาฯ ดำเนินการแล้วเสร็จ ${pct}%`;
}

function updateResultSummaryUI() {
  const isDelivered = $("fResultModeDelivered").checked;
  $("fResultEndDate").disabled = isDelivered;
  $("fResultPct").disabled = isDelivered;
  const iso = $("fResultEndDate").value;
  $("fResultEndDateThai").textContent = iso ? `(${formatThaiFullDate(iso)})` : "";
  const txt = buildResultSummaryText();
  $("fResultSummary").value = txt;
  $("fResultPreview").textContent = txt;
}

function parseAssignees(value) {
  const items = Array.isArray(value) ? value : String(value || "").split(",");
  const seen = new Set();
  const out = [];
  items.forEach((raw) => {
    const nm = String(raw || "").trim();
    if (nm && !seen.has(nm)) {
      seen.add(nm);
      out.push(nm);
    }
  });
  return out;
}

function getSelectedAssignees() {
  const box = $("fAssignTo");
  if (!box) return "";
  const checked = [...box.querySelectorAll('input[type="checkbox"]:checked')];
  return checked.map((cb) => cb.value.trim()).filter(Boolean).join(", ");
}

window.updateAssigneeSummary = function () {
  const box = $("fAssignTo");
  const sumEl = $("fAssignToSummary");
  if (!box) return;
  const selected = [];
  box.querySelectorAll(".assignee-chip").forEach((chip) => {
    const cb = chip.querySelector('input[type="checkbox"]');
    const isChecked = Boolean(cb?.checked);
    chip.classList.toggle("checked", isChecked);
    if (isChecked && cb.value.trim()) {
      selected.push(cb.value.trim());
    }
  });
  if (sumEl) {
    sumEl.textContent = selected.length
      ? `เลือกแล้ว ${selected.length} คน: ${selected.join(", ")}`
      : "ยังไม่ระบุผู้รับผิดชอบ";
  }
};

function populateAssigneeSelect(selectedValue = "") {
  const box = $("fAssignTo");
  if (!box) return;
  const selectedList = parseAssignees(selectedValue);
  const selectedSet = new Set(selectedList);
  const knownNames = new Set(state.assignees.map((a) => a.name.trim()));

  const chips = state.assignees.map((a) => {
    const nm = a.name.trim();
    const checked = selectedSet.has(nm);
    const label = a.work_group ? `${nm} (${a.work_group})` : nm;
    return `<label class="assignee-chip ${checked ? "checked" : ""}"><input type="checkbox" value="${esc(nm)}" ${checked ? "checked" : ""} onchange="updateAssigneeSummary()" /><span>${esc(label)}</span></label>`;
  });

  selectedList.forEach((nm) => {
    if (!knownNames.has(nm)) {
      chips.push(`<label class="assignee-chip checked"><input type="checkbox" value="${esc(nm)}" checked onchange="updateAssigneeSummary()" /><span>${esc(nm)} (รายชื่อเดิม)</span></label>`);
    }
  });

  box.innerHTML = chips.length
    ? chips.join("")
    : `<span class="muted-text" style="font-size:12px">ยังไม่มีรายชื่อผู้รับผิดชอบ (เพิ่มได้ที่หน้า 5. ตั้งค่า)</span>`;
  updateAssigneeSummary();
}

function onContactNameInput() {
  const val = ($("fContactName").value || "").trim();
  const hint = $("contactHint");
  if (!val) {
    if (hint) {
      hint.textContent = "";
      hint.className = "muted-text";
    }
    return;
  }
  const found = state.contacts.find((c) => c.display_name.trim() === val);
  if (found) {
    if (found.agency_code) $("fAgencyCode").value = found.agency_code;
    if (hint) {
      hint.textContent = `พบในรายชื่อเดิม (${found.agency_code})`;
      hint.className = "pos";
    }
  } else if (hint) {
    hint.textContent = "+ ชื่อใหม่: ระบบจะบันทึกลงฐานข้อมูลรายชื่อให้ทันทีเมื่อกดบันทึก";
    hint.className = "warn";
  }
}

function openRoModal(roId) {
  state.editingRoId = roId;
  state.resultEndDateManual = false;
  state.resultPctManual = false;
  const proj = state.projects.find((p) => p.id === state.activeProjectId);
  const curPeriod = (proj?.periods || []).find((p) => p.id === state.activePeriodId);

  if (roId) {
    $("roCopyBar").classList.add("hidden");
    const w = state.workOrders.find((x) => x.id === roId);
    const minPct = Number(w.min_actual_pct || 0);
    state.currentMinActualPct = minPct;
    $("fActualPct").min = minPct;
    $("fResultPct").min = minPct;
    const hintEl = $("actualPctHint");
    if (minPct > 0) {
      hintEl.textContent = `งวดก่อนหน้าทำไว้แล้ว ${minPct}% (งวดนี้ต้องไม่น้อยกว่า ${minPct}%)`;
      hintEl.className = "warn";
    } else {
      hintEl.textContent = "";
      hintEl.className = "muted-text";
    }

    $("roModalTitle").textContent = `แก้ไขใบสั่งงาน ${w.ro_code}`;
    $("fWorkGroup").value = w.work_group;
    $("fRoNumber").value = w.ro_number;
    $("fCreatedPeriod").value = w.created_period_no;
    populateTitleSelect(w.title || "");
    $("fProjectName").value = w.project_name || "";
    $("fDescription").value = w.description || "";
    $("fContactName").value = w.contact_name || "";
    $("fAgencyCode").value = w.agency_code || "สวก.";
    populateAssigneeSelect(w.assign_to || "");
    $("fReqDate").value = w.request_date || "";
    $("fCompDate").value = w.complete_date || "";
    $("fActualPct").value = Math.max(Number(w.actual_pct || 0), minPct);
    const estVal = Number(w.estimated_value || 0);
    const rawStored = Number(w.raw_estimated_value || 0);
    const hasBoqItems = (w.boq_items || []).length > 0;
    if (!hasBoqItems && w.work_group === "DSN") {
      $("fManualEst").value = rawStored > 0 ? rawStored : (estVal > 0 ? Math.round((estVal / 0.6) * 100) / 100 : 0);
    } else {
      $("fManualEst").value = estVal;
    }
    $("fDsnDiscountType").value = w.discount_type === "amount" ? "amount" : "pct";
    $("fDsnDiscountValue").value = Number(w.discount_value || 0);
    syncDsnDiscountInputAttrs();
    state.boqDraft = (w.boq_items || []).map((b) => ({ ...b }));

    const autoDesc = buildAutoDescription(w.title, w.project_name).trim();
    const curDesc = (w.description || "").trim();
    state.descManuallyEdited = Boolean(curDesc && curDesc !== autoDesc);

    const defEnd = getPeriodEndDate(Math.max(Number(w.created_period_no || 1), getActivePeriodNo()));
    const rawRes = (w.result_summary || "").trim();
    const mProg = rawRes.match(/^ถึงวันที่\s+(.+?)\s+ที่ปรึกษาฯ\s*ดำเนินการแล้วเสร็จ\s+(\d+(?:\.\d+)?)%$/);
    if (rawRes === RESULT_DELIVERED_TEXT) {
      $("fResultModeDelivered").checked = true;
      $("fResultEndDate").value = defEnd;
      $("fResultPct").value = Math.max(Number(w.actual_pct ?? 100), minPct);
    } else if (mProg) {
      $("fResultModeProgress").checked = true;
      $("fResultEndDate").value = parseThaiFullDateToIso(mProg[1]) || defEnd;
      $("fResultPct").value = Math.max(Number(mProg[2]), minPct);
    } else if (Number(w.actual_pct || 0) >= 100) {
      $("fResultModeDelivered").checked = true;
      $("fResultEndDate").value = defEnd;
      $("fResultPct").value = 100;
    } else {
      $("fResultModeProgress").checked = true;
      $("fResultEndDate").value = defEnd;
      $("fResultPct").value = Math.max(Number(w.actual_pct || 0), minPct);
    }
  } else {
    $("roCopyBar").classList.remove("hidden");
    loadCopySources().catch((err) => console.error(err));
    state.currentMinActualPct = 0;
    $("fActualPct").min = 0;
    $("fResultPct").min = 0;
    $("actualPctHint").textContent = "";
    $("actualPctHint").className = "muted-text";

    $("roModalTitle").textContent = "เปิดใบสั่งงานใหม่ (RO)";
    $("fWorkGroup").value = "DSN";
    $("fRoNumber").value = "";
    const defPno = curPeriod ? curPeriod.period_no : 1;
    $("fCreatedPeriod").value = defPno;
    populateTitleSelect("");
    $("fProjectName").value = "";
    $("fDescription").value = "";
    $("fContactName").value = "";
    $("fAgencyCode").value = "สวก.";
    populateAssigneeSelect("");
    $("fReqDate").value = curPeriod?.start_date || new Date().toISOString().slice(0, 10);
    $("fCompDate").value = "";
    $("fActualPct").value = 100;
    $("fManualEst").value = 0;
    $("fDsnDiscountType").value = "pct";
    $("fDsnDiscountValue").value = 0;
    syncDsnDiscountInputAttrs();
    state.boqDraft = [];
    state.descManuallyEdited = false;

    $("fResultModeDelivered").checked = true;
    $("fResultEndDate").value = getPeriodEndDate(defPno);
    $("fResultPct").value = 100;
  }
  updateResultSummaryUI();
  onContactNameInput();
  renderBoqRows();
  openModal("roModal");
}

function renderBoqRows() {
  const wg = $("fWorkGroup").value;
  const ratesForGroup = state.unitRates.filter((r) => r.work_group === wg);
  const badgeEl = $("boqGroupBadge");
  if (badgeEl) {
    badgeEl.textContent = wg;
    badgeEl.className = `badge badge-${wg}`;
  }

  if (!state.boqDraft.length) {
    $("boqRowsBody").innerHTML = `<tr><td colspan="8" class="text-center muted-text" style="padding:14px">ยังไม่มีรายการ BOQ (กดปุ่ม "+ เพิ่มรายการ BOQ" ด้านบน หรือระบุภายหลังได้)</td></tr>`;
    updateBoqFooterTotal();
    return;
  }

  // Group ratesForGroup by category for cleaner optgroups
  const categories = [];
  const byCat = {};
  ratesForGroup.forEach((r) => {
    const cat = r.category || "ทั่วไป";
    if (!byCat[cat]) {
      byCat[cat] = [];
      categories.push(cat);
    }
    byCat[cat].push(r);
  });

  $("boqRowsBody").innerHTML = state.boqDraft.map((row, idx) => {
    const lineRaw = calcBoqItemRaw(row.quantity, row.unit_price, row.base_fee, row.calc_type);
    const lineTot = calcBoqItemTotal(row.quantity, row.unit_price, row.inhouse_factor, row.base_fee, row.calc_type);
    const hasMatchInGroup = row.unit_rate_id != null && ratesForGroup.some((r) => r.id === Number(row.unit_rate_id));
    const customLabel = (!hasMatchInGroup && row.unit_rate_id != null && row.item_name)
      ? `-- ${esc(row.item_name)} (รายการเดิม) --`
      : "-- กำหนดรายการเอง --";
    const rateOpts = categories.map((cat) => {
      const opts = byCat[cat].map((r) =>
        `<option value="${r.id}" ${Number(row.unit_rate_id) === r.id ? "selected" : ""}>${esc(r.item_name)} (${fmtMoney(r.unit_price, 0)}/${esc(r.unit)})</option>`
      ).join("");
      return `<optgroup label="${esc(cat)}">${opts}</optgroup>`;
    }).join("");
    return `
      <tr>
        <td>
          <select class="select" style="width:100%" onchange="onSelectBoqRate(${idx}, this.value)">
            <option value="" ${!hasMatchInGroup ? "selected" : ""}>${customLabel}</option>
            ${rateOpts}
          </select>
        </td>
        <td><input type="number" class="input input-sm" style="width:100%" step="0.01" value="${row.quantity}" oninput="updateBoqField(${idx}, 'quantity', this.value)" /></td>
        <td><input type="text" class="input input-sm" style="width:100%" value="${esc(row.unit)}" oninput="updateBoqField(${idx}, 'unit', this.value)" /></td>
        <td><input type="number" class="input input-sm" style="width:100%" step="0.01" value="${row.unit_price}" oninput="updateBoqField(${idx}, 'unit_price', this.value)" /></td>
        <td class="text-right"><span id="boqLineRaw_${idx}">${fmtMoney(lineRaw, 2)}</span></td>
        <td><input type="number" class="input input-sm" style="width:100%" step="0.05" value="${row.inhouse_factor}" oninput="updateBoqField(${idx}, 'inhouse_factor', this.value)" /></td>
        <td class="text-right"><strong id="boqLineTot_${idx}">${fmtMoney(lineTot, 2)}</strong></td>
        <td class="text-center"><button type="button" class="btn btn-sm btn-danger-ghost" onclick="removeBoqRow(${idx})">&times;</button></td>
      </tr>
    `;
  }).join("");

  updateBoqFooterTotal();
}

window.onSelectBoqRate = function (idx, rateId) {
  const row = state.boqDraft[idx];
  const r = state.unitRates.find((x) => x.id === Number(rateId));
  if (r) {
    row.unit_rate_id = r.id;
    row.item_name = r.item_name;
    row.unit = r.unit;
    row.unit_price = r.unit_price;
    row.inhouse_factor = r.inhouse_factor;
    row.base_fee = r.base_fee;
    row.calc_type = r.calc_type;
  } else {
    row.unit_rate_id = null;
    row.calc_type = "standard";
    row.inhouse_factor = $("fWorkGroup").value === "DSN" ? 0.6 : 1.0;
  }
  renderBoqRows();
};

window.updateBoqField = function (idx, field, val) {
  const row = state.boqDraft[idx];
  row[field] = field === "unit" ? val : Number(val || 0);
  const raw = calcBoqItemRaw(row.quantity, row.unit_price, row.base_fee, row.calc_type);
  const tot = calcBoqItemTotal(row.quantity, row.unit_price, row.inhouse_factor, row.base_fee, row.calc_type);
  const rawEl = $(`boqLineRaw_${idx}`);
  if (rawEl) rawEl.textContent = fmtMoney(raw, 2);
  const el = $(`boqLineTot_${idx}`);
  if (el) el.textContent = fmtMoney(tot, 2);
  updateBoqFooterTotal();
};

window.removeBoqRow = function (idx) {
  state.boqDraft.splice(idx, 1);
  renderBoqRows();
};

function updateBoqFooterTotal() {
  const wg = $("fWorkGroup").value;
  const isDsn = wg === "DSN";
  let rawSum = 0;
  let ihSum = 0;
  state.boqDraft.forEach((row) => {
    rawSum += calcBoqItemRaw(row.quantity, row.unit_price, row.base_fee, row.calc_type);
    ihSum += calcBoqItemTotal(row.quantity, row.unit_price, row.inhouse_factor, row.base_fee, row.calc_type);
  });
  const hasBoq = state.boqDraft.length > 0;
  const rawTotal = hasBoq ? rawSum : Number($("fManualEst").value || 0);
  const ihBefore = hasBoq ? ihSum : (isDsn ? Math.round(rawTotal * 0.6 * 100) / 100 : rawTotal);
  const dType = $("fDsnDiscountType").value === "amount" ? "amount" : "pct";
  const dValRaw = Number($("fDsnDiscountValue").value || 0);
  const disc = calcDsnDiscount(ihBefore, wg, dType, dValRaw);
  const finalVal = disc.net;

  if (isDsn) {
    $("dsnDiscountBar").classList.remove("hidden");
    $("boqManualLabel").textContent = "กรณีไม่มีรายการ BOQ ย่อย กรอกมูลค่างานออกแบบ (100%):";
    $("boqDsnManualBadge").classList.remove("hidden");
    $("boqRawTotalRow").classList.remove("hidden");
    $("boqRawTotalValue").textContent = `${fmtMoney(rawTotal, 2)} บาท`;

    if (disc.discountAmt > 0) {
      $("boqIhBeforeRow").classList.remove("hidden");
      $("boqIhBeforeValue").textContent = `${fmtMoney(ihBefore, 2)} บาท`;
      $("boqDiscountDeductRow").classList.remove("hidden");
      $("boqDiscountLabel").textContent = dType === "pct" ? `${Number(disc.value.toFixed(2))}%` : `${fmtMoney(dValRaw, 2)} บ.`;
      $("boqDiscountDeductValue").textContent = `-${fmtMoney(disc.discountAmt, 2)} บาท`;
      $("dsnDiscountPreview").textContent = `หักออก ${fmtMoney(disc.discountAmt, 2)} บาท`;
      $("boqFinalTotalLabel").textContent = "รวมมูลค่างาน Inhouse สุทธิหลังส่วนลด:";
    } else {
      $("boqIhBeforeRow").classList.add("hidden");
      $("boqDiscountDeductRow").classList.add("hidden");
      $("dsnDiscountPreview").textContent = "";
      $("boqFinalTotalLabel").textContent = "รวมมูลค่างาน Inhouse (คิด 60%):";
    }
  } else {
    $("dsnDiscountBar").classList.add("hidden");
    $("boqManualLabel").textContent = "กรณีไม่มีรายการ BOQ ย่อย กรอกมูลค่าประมาณการเหมาเองได้:";
    $("boqDsnManualBadge").classList.add("hidden");
    $("boqRawTotalRow").classList.add("hidden");
    $("boqIhBeforeRow").classList.add("hidden");
    $("boqDiscountDeductRow").classList.add("hidden");
    $("dsnDiscountPreview").textContent = "";
    $("boqFinalTotalLabel").textContent = "มูลค่างานเต็ม 100%:";
  }
  $("boqTotalValue").textContent = `${fmtMoney(finalVal, 2)} บาท`;
}

async function saveWorkOrder() {
  const desc = $("fDescription").value.trim();
  if (!desc) return toast("กรุณากรอกรายละเอียดงาน", "err");
  const actualPct = Number($("fActualPct").value || 0);
  if (actualPct < 0 || actualPct > 100) {
    return toast("ความก้าวหน้าต้องอยู่ระหว่าง 0% ถึง 100%", "err");
  }
  if (state.editingRoId && actualPct < state.currentMinActualPct) {
    return toast(`ความก้าวหน้าไม่สามารถน้อยกว่างวดก่อนหน้า (${state.currentMinActualPct}%) ได้`, "err");
  }
  if ($("fResultModeProgress").checked && state.editingRoId && Number($("fResultPct").value || 0) < state.currentMinActualPct) {
    return toast(`% ผลการดำเนินงานไม่สามารถน้อยกว่างวดก่อนหน้า (${state.currentMinActualPct}%) ได้`, "err");
  }

  const wgVal = $("fWorkGroup").value;
  const discType = wgVal === "DSN" && $("fDsnDiscountType").value === "amount" ? "amount" : "pct";
  const discVal = wgVal === "DSN" ? Number($("fDsnDiscountValue").value || 0) : 0;
  if (wgVal === "DSN") {
    if (discVal < 0) return toast("ส่วนลดต้องไม่ติดลบ", "err");
    if (discType === "pct" && discVal > 100) return toast("ส่วนลด (%) ต้องอยู่ระหว่าง 0 ถึง 100", "err");
  }

  const rawManual = Number($("fManualEst").value || 0);
  const hasBoq = state.boqDraft.length > 0;
  const estForManual = wgVal === "DSN" ? Math.round(rawManual * 0.6 * 100) / 100 : rawManual;

  const payload = {
    project_id: state.activeProjectId,
    active_period_no: getActivePeriodNo(),
    work_group: wgVal,
    ro_number: $("fRoNumber").value ? Number($("fRoNumber").value) : null,
    created_period_no: Number($("fCreatedPeriod").value || 1),
    title: getEffectiveTitle(),
    project_name: $("fProjectName").value.trim(),
    description: desc,
    contact_name: $("fContactName").value.trim(),
    agency_code: $("fAgencyCode").value,
    assign_to: getSelectedAssignees(),
    request_date: $("fReqDate").value,
    complete_date: $("fCompDate").value,
    actual_pct: actualPct,
    result_summary: buildResultSummaryText(),
    estimated_value: estForManual,
    manual_raw_value: hasBoq ? null : rawManual,
    discount_type: discType,
    discount_value: discVal,
    boq_items: state.boqDraft,
  };

  try {
    let res;
    if (state.editingRoId) {
      res = await api(`/api/work-orders/${state.editingRoId}`, { method: "PUT", body: JSON.stringify(payload) });
      toast(res.contact_added ? "อัปเดตใบสั่งงานและเพิ่มรายชื่อผู้ประสานงานใหม่แล้ว" : "อัปเดตใบสั่งงานเรียบร้อย");
    } else {
      res = await api("/api/work-orders", { method: "POST", body: JSON.stringify(payload) });
      toast(res.contact_added ? "เปิดใบสั่งงานใหม่และเพิ่มรายชื่อผู้ประสานงานใหม่แล้ว" : "เปิดใบสั่งงานใหม่เรียบร้อย");
    }
    if (res.contact_added) {
      await loadContacts();
      renderContactsTable();
    }
    closeModal("roModal");
    await loadWorkOrders();
  } catch (err) {
    toast(err.message || "ไม่สามารถบันทึกใบสั่งงานได้", "err");
  }
}

window.deleteWorkOrder = async function (id) {
  if (!confirm("ยืนยันการลบใบสั่งงานนี้?")) return;
  await api(`/api/work-orders/${id}`, { method: "DELETE" });
  toast("ลบใบสั่งงานเรียบร้อย");
  await loadWorkOrders();
};

// ================= BILLING SIMULATOR =================
async function loadSimulator() {
  if (!state.activePeriodId) return;
  const data = await api(`/api/periods/${state.activePeriodId}/simulator`);
  state.simData = data;
  state.simItemsDraft = data.simulator_items.map((x) => ({ ...x }));
  state.simDirty = false;
  $("autoBalanceTarget").value = Math.round(data.period.target_amount);
  updateSimulatorHeaderAndGauge();
  renderSimulatorTable();
}

function updateSimulatorHeaderAndGauge() {
  const { project, period } = state.simData;
  $("simPeriodHeading").textContent = `${project.code} — งวดที่ ${period.period_no} (${period.month_label})`;
  $("simDateRange").textContent = state.simData.date_range_long;
  const badge = $("simLockBadge");
  if (period.status === "locked") {
    badge.className = "badge badge-locked";
    badge.textContent = "สถานะ: ยืนยันปิดงวดแล้ว (Locked)";
    $("btnToggleLock").textContent = "ปลดล็อกงวด";
  } else {
    badge.className = "badge badge-draft";
    badge.textContent = "สถานะ: ร่าง (กำลังเกลี่ยยอด)";
    $("btnToggleLock").textContent = "ยืนยันปิดงวด";
  }
  $("simDirtyNotice").classList.toggle("hidden", !state.simDirty);

  const billAmt = Number(period.contract_amount);
  const targetAmt = Number(period.target_amount);
  $("simBillAmt").textContent = fmtMoney(billAmt, 2);
  $("simTargetAmt").textContent = fmtMoney(targetAmt, 2);

  const byGrp = { DSN: 0, SVY: 0, DWG: 0, MMP: 0 };
  let totalThis = 0;
  state.simItemsDraft.forEach((it) => {
    const val = it.is_deferred ? 0 : Number(it.claimed_value || 0);
    totalThis += val;
    byGrp[it.work_group] = (byGrp[it.work_group] || 0) + val;
  });

  $("simTotalValue").textContent = `${fmtMoney(totalThis, 2)} บาท`;
  const diffBill = totalThis - billAmt;
  const diffTarget = totalThis - targetAmt;

  const elBill = $("simDiffBill");
  elBill.textContent = `${diffBill >= 0 ? "+" : ""}${fmtMoney(diffBill, 2)} บาท`;
  elBill.className = `gm-sub-val ${diffBill >= 0 ? "pos" : "neg"}`;

  const elTarg = $("simDiffTarget");
  elTarg.textContent = `${diffTarget >= 0 ? "+" : ""}${fmtMoney(diffTarget, 2)} บาท`;
  elTarg.className = `gm-sub-val ${diffTarget >= 0 ? "pos" : "warn"}`;

  const statusEl = $("simStatusMsg");
  if (totalThis >= targetAmt) {
    statusEl.textContent = "เกินเป้าหมาย +20% ของสัญญาแล้ว (ดีมาก)";
    statusEl.className = "gm-sub pos";
  } else if (totalThis >= billAmt) {
    statusEl.textContent = "ครอบคลุมยอดเบิกตามสัญญาแล้ว (กำลังไต่ถึงเป้า +20%)";
    statusEl.className = "gm-sub warn";
  } else {
    statusEl.textContent = `ยังขาดอีก ${fmtMoney(billAmt - totalThis, 0)} บาท ถึงจะครอบคลุมยอดเบิกสัญญา`;
    statusEl.className = "gm-sub neg";
  }

  $("simGroupPills").innerHTML = ["DSN", "SVY", "DWG", "MMP"].map((g) => {
    const pct = totalThis > 0 ? (byGrp[g] / totalThis) * 100 : 0;
    return `<span class="g-pill">${g}: ${fmtMoney(byGrp[g], 0)} (${pct.toFixed(1)}%)</span>`;
  }).join("");

  // Gauge scale max = 1.25 * targetAmt (approx 3.5M)
  const scaleMax = Math.max(targetAmt * 1.25, totalThis * 1.05);
  const fillPct = Math.min(100, (totalThis / scaleMax) * 100);
  const billMarkerPct = Math.min(98, (billAmt / scaleMax) * 100);
  const targMarkerPct = Math.min(98, (targetAmt / scaleMax) * 100);

  const fillEl = $("simGaugeFill");
  fillEl.style.width = `${fillPct}%`;
  fillEl.className = `gauge-fill ${totalThis < billAmt ? "under" : totalThis < targetAmt ? "mid" : ""}`;
  $("markerBill").style.left = `${billMarkerPct}%`;
  $("markerTarget").style.left = `${targMarkerPct}%`;
}

function renderSimulatorTable() {
  const filter = $("simFilterSelect").value;
  const q = ($("simSearchInput").value || "").toLowerCase().trim();
  const locked = state.simData.period.status === "locked";

  const rows = state.simItemsDraft.filter((it) => {
    if (filter === "ADJUSTABLE" && !["DSN", "SVY"].includes(it.work_group)) return false;
    if (filter === "BACKLOG" && it.is_new && !it.is_deferred) return false;
    if (filter === "DEFERRED" && !it.is_deferred) return false;
    if (q) {
      const hay = `${it.ro_code} ${it.description} ${it.agency_code}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  if (!rows.length) {
    $("simTableBody").innerHTML = `<tr><td colspan="9" class="text-center muted-text" style="padding:28px">ไม่มีรายการใบสั่งงานที่ค้างหรือเข้าใหม่ในงวดนี้</td></tr>`;
    return;
  }

  $("simTableBody").innerHTML = rows.map((it) => {
    const maxAllowed = Number(it.remaining_pct || 0);
    const curClaimPct = it.is_deferred ? 0 : Number(it.claimed_pct || 0);
    const curClaimVal = it.is_deferred ? 0 : Number(it.claimed_value || 0);
    const newCum = Math.min(100, Number(it.prev_claimed_pct || 0) + curClaimPct);

    let tagHtml = it.is_new
      ? `<span class="badge badge-new">งานใหม่งวดนี้</span>`
      : `<span class="badge badge-backlog">งานค้างจากงวดก่อน</span>`;
    if (it.estimated_value <= 0) tagHtml += ` <span class="badge badge-no-boq">ยังไม่มี BOQ</span>`;
    if (it.is_deferred) tagHtml += ` <span class="badge badge-defer">ทดไปงวดหน้า</span>`;

    return `
      <tr class="${it.is_deferred ? "row-deferred" : ""}">
        <td><span class="badge badge-${it.work_group}">${esc(it.ro_code)}</span></td>
        <td class="ro-desc-cell">
          <div>${esc(it.description)}</div>
          <div style="margin-top:4px">${tagHtml} <span class="muted-text">• ${esc(it.agency_code)}</span></div>
        </td>
        <td class="text-right">${fmtMoney(it.estimated_value, 2)}</td>
        <td class="text-center">${it.actual_pct.toFixed(0)}%</td>
        <td class="text-center">${it.prev_claimed_pct.toFixed(0)}%</td>
        <td>
          <div class="slider-cell">
            <div class="slider-row">
              <input type="range" min="0" max="${maxAllowed}" step="5" value="${curClaimPct}" ${locked || it.is_deferred ? "disabled" : ""}
                oninput="onSimPctChange(${it.work_order_id}, this.value)" />
              <input type="number" class="input input-sm" min="0" max="${maxAllowed}" step="1" value="${curClaimPct}" ${locked || it.is_deferred ? "disabled" : ""}
                onchange="onSimPctChange(${it.work_order_id}, this.value)" />
              <span>%</span>
            </div>
            <div class="quick-pcts">
              <button type="button" class="qbtn" ${locked ? "disabled" : ""} onclick="onSimPctChange(${it.work_order_id}, 0)">0%</button>
              <button type="button" class="qbtn" ${locked ? "disabled" : ""} onclick="onSimPctChange(${it.work_order_id}, ${Math.min(maxAllowed, curClaimPct + 5)})">+5%</button>
              <button type="button" class="qbtn" ${locked ? "disabled" : ""} onclick="onSimPctChange(${it.work_order_id}, ${Math.min(maxAllowed, 50)})">50%</button>
              <button type="button" class="qbtn" ${locked ? "disabled" : ""} onclick="onSimPctChange(${it.work_order_id}, ${maxAllowed})">เคลมเต็ม (${maxAllowed.toFixed(0)}%)</button>
            </div>
          </div>
        </td>
        <td class="text-right"><strong id="simRowVal_${it.work_order_id}">${fmtMoney(curClaimVal, 2)}</strong></td>
        <td class="text-center"><strong id="simRowCum_${it.work_order_id}" class="${newCum >= 99.99 ? "pos" : "warn"}">${newCum.toFixed(0)}%</strong></td>
        <td class="text-center">
          <label style="cursor:pointer;font-size:12px;display:inline-flex;align-items:center;gap:4px">
            <input type="checkbox" ${it.is_deferred ? "checked" : ""} ${locked ? "disabled" : ""}
              onchange="onSimDeferToggle(${it.work_order_id}, this.checked)" />
            ทดไว้
          </label>
        </td>
      </tr>
    `;
  }).join("");
}

window.onSimPctChange = function (woId, newVal) {
  const it = state.simItemsDraft.find((x) => x.work_order_id === woId);
  if (!it) return;
  const maxAllowed = Number(it.remaining_pct || 0);
  const clamped = Math.max(0, Math.min(maxAllowed, Number(newVal || 0)));
  it.is_deferred = 0;
  it.claimed_pct = Math.round(clamped * 100) / 100;
  it.claimed_value = Math.round(it.estimated_value * (it.claimed_pct / 100) * 100) / 100;
  state.simDirty = true;
  updateSimulatorHeaderAndGauge();
  renderSimulatorTable();
};

window.onSimDeferToggle = function (woId, checked) {
  const it = state.simItemsDraft.find((x) => x.work_order_id === woId);
  if (!it) return;
  it.is_deferred = checked ? 1 : 0;
  if (checked) {
    it.claimed_pct = 0;
    it.claimed_value = 0;
  } else {
    const defPct = it.actual_pct > it.prev_claimed_pct ? Math.min(it.remaining_pct, it.actual_pct - it.prev_claimed_pct) : 0;
    it.claimed_pct = defPct;
    it.claimed_value = Math.round(it.estimated_value * (defPct / 100) * 100) / 100;
  }
  state.simDirty = true;
  updateSimulatorHeaderAndGauge();
  renderSimulatorTable();
};

async function runAutoBalance() {
  if (!state.activePeriodId) return;
  if (state.simData.period.status === "locked") return toast("งวดนี้ถูกล็อกแล้ว กรุณาปลดล็อกก่อน", "err");
  const target = Number($("autoBalanceTarget").value || state.simData.period.target_amount);
  const res = await api(`/api/periods/${state.activePeriodId}/auto-balance`, {
    method: "POST",
    body: JSON.stringify({ target_amount: target, apply: false }),
  });
  // Apply suggested percentages to draft
  const byWo = {};
  res.items.forEach((x) => { byWo[x.work_order_id] = x; });
  state.simItemsDraft.forEach((it) => {
    const sug = byWo[it.work_order_id];
    if (sug) {
      it.claimed_pct = sug.claimed_pct;
      it.claimed_value = sug.claimed_value;
      it.is_deferred = sug.is_deferred;
    }
  });
  state.simDirty = true;
  updateSimulatorHeaderAndGauge();
  renderSimulatorTable();
  toast(`คำนวณเกลี่ยยอดเรียบร้อย (ได้ ${fmtMoney(res.achieved_value, 0)} บาท) — กด "บันทึก" เพื่อยืนยัน`);
}

async function saveSimulatorClaims() {
  if (!state.activePeriodId) return;
  const payload = {
    claims: state.simItemsDraft.map((it) => ({
      work_order_id: it.work_order_id,
      claimed_pct: it.claimed_pct,
      claimed_value: it.claimed_value,
      is_deferred: it.is_deferred,
      note: it.note || "",
    })),
  };
  await api(`/api/periods/${state.activePeriodId}/claims`, { method: "POST", body: JSON.stringify(payload) });
  state.simDirty = false;
  toast("บันทึก % เคลมและมูลค่างานเรียบร้อย (ซิงค์กับรายงานทุกชุดแล้ว)");
  await loadSimulator();
}

async function togglePeriodLock() {
  if (!state.activePeriodId) return;
  if (state.simDirty) {
    await saveSimulatorClaims();
  }
  const res = await api(`/api/periods/${state.activePeriodId}/toggle-lock`, { method: "POST", body: "{}" });
  toast(res.status === "locked" ? "ยืนยันปิดงวดเรียบร้อย" : "ปลดล็อกงวดแล้ว");
  await loadProjects();
}

// ================= REPORT PREVIEW =================
async function loadReportPreview() {
  if (!state.activePeriodId) return;
  const d = await api(`/api/periods/${state.activePeriodId}/report-preview`);
  $("repPeriodTitle").textContent = `${d.project.code} งวดที่ ${d.period.period_no} (${d.period.month_label})`;
  $("repDateRange").textContent = d.date_range_long;

  const t21 = d.table_2_1;
  const t22 = d.table_2_2;
  const t41 = d.table_4_1;
  const t42 = d.table_4_2;
  const cm = d.committee;

  const committeePreviewHtml = cm
    ? `
      <div class="card committee-preview-card">
        <div class="card-header" style="margin-bottom:10px">
          <div>
            <h3>พรีวิว คณะกรรมการตรวจรับพัสดุ (มีผลในงวดที่ ${d.period.period_no})</h3>
            <p class="muted-text" style="margin-top:2px">
              <strong>${esc(cm.order_no || cm.order_title)}</strong>
              ${cm.order_date ? ` • สั่ง ณ วันที่ ${esc(cm.order_date_thai)}` : ""}
              ${cm.order_title ? ` • ${esc(cm.order_title)}` : ""}
              • มีผลตั้งแต่งวดที่ ${cm.effective_from_period}
            </p>
          </div>
          <button type="button" class="btn btn-sm btn-outline" onclick="goToCommitteeSettings(${d.project.id})">จัดการคณะกรรมการตรวจรับ</button>
        </div>
        ${cm.order_subject ? `<p class="muted-text" style="margin-bottom:10px">เรื่อง: ${esc(cm.order_subject)}</p>` : ""}
        <div class="table-scroll">
          <table class="data-table">
            <thead>
              <tr>
                <th style="width:65px" class="text-center">ลำดับ</th>
                <th style="width:240px">ชื่อ - สกุล</th>
                <th>ตำแหน่ง / สังกัด</th>
                <th style="width:180px" class="text-center">ตำแหน่งในคณะกรรมการ</th>
              </tr>
            </thead>
            <tbody>
              ${(cm.members || []).map((m, idx) => {
                const isChair = String(m.role || "").includes("ประธาน");
                const posLine = [m.position_text, m.agency_text && !(m.position_text || "").endsWith(m.agency_text) ? m.agency_text : ""].filter(Boolean).join(" • ");
                return `
                  <tr>
                    <td class="text-center">${idx + 1}</td>
                    <td><strong>${esc(m.full_name)}</strong></td>
                    <td>${esc(posLine || "-")}</td>
                    <td class="text-center"><span class="badge ${isChair ? "badge-chair" : "badge-member"}">${esc(m.role)}</span></td>
                  </tr>
                `;
              }).join("")}
            </tbody>
          </table>
        </div>
      </div>
    `
    : `
      <div class="card committee-preview-card">
        <div class="card-header" style="margin-bottom:4px">
          <div>
            <h3>พรีวิว คณะกรรมการตรวจรับพัสดุ (งวดที่ ${d.period.period_no})</h3>
            <p class="muted-text" style="margin-top:4px">ยังไม่ได้ระบุชุดคำสั่งคณะกรรมการตรวจรับสำหรับโครงการ ${esc(d.project.code)} — สามารถเพิ่มใหม่หรือคัดลอกจากโครงการอื่นได้ทันที</p>
          </div>
          <button type="button" class="btn btn-sm btn-primary" onclick="goToCommitteeSettings(${d.project.id})">+ เพิ่ม/คัดลอกคณะกรรมการตรวจรับ</button>
        </div>
      </div>
    `;

  $("reportPreviewArea").innerHTML = `
    ${committeePreviewHtml}
    <div class="card">
      <h3>พรีวิว ตาราง 2.1: ปริมาณงานแยกตามหน่วยงาน</h3>
      <div class="table-scroll" style="margin-top:10px">
        <table class="data-table">
          <thead><tr><th>หน่วยงาน</th><th class="text-center">ออกแบบ</th><th class="text-center">สำรวจ</th><th class="text-center">เขียนแบบ</th><th class="text-center">จัดการ</th><th class="text-center">รวม</th></tr></thead>
          <tbody>
            ${t21.rows.map((r) => `<tr><td>${esc(r.agency_full_name)}</td><td class="text-center">${r.counts.DSN || "-"}</td><td class="text-center">${r.counts.SVY || "-"}</td><td class="text-center">${r.counts.DWG || "-"}</td><td class="text-center">${r.counts.MMP || "-"}</td><td class="text-center"><strong>${r.total || "-"}</strong></td></tr>`).join("")}
            <tr style="background:#f1f5f9"><td><strong>รวม</strong></td><td class="text-center"><strong>${t21.totals.DSN}</strong></td><td class="text-center"><strong>${t21.totals.SVY}</strong></td><td class="text-center"><strong>${t21.totals.DWG}</strong></td><td class="text-center"><strong>${t21.totals.MMP}</strong></td><td class="text-center"><strong>${t21.grand_total}</strong></td></tr>
          </tbody>
        </table>
      </div>
    </div>

    <div class="card">
      <h3>พรีวิว ตาราง 2.2: เปรียบเทียบงานค้าง &amp; แล้วเสร็จ</h3>
      <div class="table-scroll" style="margin-top:10px">
        <table class="data-table">
          <thead><tr><th>กลุ่มงาน</th><th class="text-center">ทั้งหมด</th><th class="text-center">อยู่ระหว่างดำเนินการ</th><th class="text-center">แล้วเสร็จ</th><th class="text-center">ร้อยละเสร็จ</th></tr></thead>
          <tbody>
            ${t22.rows.map((r) => `<tr><td>${esc(r.label)}</td><td class="text-center">${r.total || "-"}</td><td class="text-center">${r.in_progress || "-"}</td><td class="text-center">${r.done || "-"}</td><td class="text-center">${r.done_pct.toFixed(2)}%</td></tr>`).join("")}
            <tr style="background:#f1f5f9"><td><strong>รวมทั้งหมด</strong></td><td class="text-center"><strong>${t22.grand_total}</strong></td><td class="text-center"><strong>${t22.total_in_progress}</strong></td><td class="text-center"><strong>${t22.total_done}</strong></td><td class="text-center"><strong>${t22.grand_total ? ((t22.total_done / t22.grand_total) * 100).toFixed(2) : "0.00"}%</strong></td></tr>
          </tbody>
        </table>
      </div>
    </div>

    <div class="card">
      <h3>พรีวิว ตาราง 4.1: มูลค่าผลงาน 4 กลุ่มงาน (บทที่ 4)</h3>
      <div class="table-scroll" style="margin-top:10px">
        <table class="data-table">
          <thead><tr><th>กลุ่มงาน</th><th class="text-right">งวดนี้ (บาท)</th><th class="text-right">% งวดนี้</th><th class="text-right">สะสมรวม (บาท)</th><th class="text-right">% สะสม</th></tr></thead>
          <tbody>
            ${t41.rows.map((r) => `<tr><td>${esc(r.short_label)}</td><td class="text-right">${fmtMoney(r.this_value, 0)}</td><td class="text-right">${r.this_pct.toFixed(2)}</td><td class="text-right">${fmtMoney(r.cum_value, 0)}</td><td class="text-right">${r.cum_pct.toFixed(2)}</td></tr>`).join("")}
            <tr style="background:#f1f5f9"><td><strong>รวม</strong></td><td class="text-right"><strong>${fmtMoney(t41.total_this_value, 0)}</strong></td><td class="text-right"><strong>100.00</strong></td><td class="text-right"><strong>${fmtMoney(t41.total_cum_value, 0)}</strong></td><td class="text-right"><strong>100.00</strong></td></tr>
          </tbody>
        </table>
      </div>
    </div>

    <div class="card">
      <h3>พรีวิว บทที่ 3: งานคงค้างดำเนินการงวดถัดไป (${d.unfinished_end.length} รายการ)</h3>
      <div style="margin-top:10px;display:flex;flex-direction:column;gap:8px">
        ${d.unfinished_end.length === 0 ? `<p class="muted-text">- ไม่มีงานคงค้างในงวดนี้ -</p>` : d.unfinished_end.slice(0, 12).map((u) => `
          <div style="padding:8px 10px;border:1px solid var(--border);border-radius:6px;background:#f8fafc">
            <span class="badge badge-${u.work_group}">${esc(u.ro_code)}</span>
            <strong>ดำเนินการแล้วเสร็จ ${u.cum_claimed_pct.toFixed(0)}%</strong>
            <div class="ro-title-sub">${esc(u.description)}</div>
          </div>
        `).join("")}
        ${d.unfinished_end.length > 12 ? `<p class="muted-text">... และอีก ${d.unfinished_end.length - 12} รายการ</p>` : ""}
      </div>
    </div>
  `;
}

// ================= SETTINGS (UNIT RATES & CONTACTS) =================
async function loadUnitRates() {
  const res = await api("/api/unit-rates");
  state.unitRates = res.unit_rates;
}

async function loadContacts() {
  const res = await api("/api/contacts");
  state.contacts = res.contacts;
  $("contactsDatalist").innerHTML = state.contacts.map((c) => `<option value="${esc(c.display_name)}">${esc(c.agency_code)} ${esc(c.sub_agency)}</option>`).join("");
}

async function loadAssignees() {
  const res = await api("/api/assignees");
  state.assignees = res.assignees || [];
}

async function loadWorkTitles() {
  const res = await api("/api/work-titles");
  state.workTitles = res.work_titles || [];
}

function renderRatesTable() {
  const wg = $("urGroupFilter").value;
  const rows = state.unitRates.filter((r) => wg === "ALL" || r.work_group === wg);
  $("ratesTableBody").innerHTML = rows.map((r) => `
    <tr>
      <td><span class="badge badge-${r.work_group}">${r.work_group}</span></td>
      <td>${esc(r.category)}</td>
      <td>${esc(r.item_name)}</td>
      <td>${esc(r.unit)}</td>
      <td class="text-right"><strong>${fmtMoney(r.unit_price, 2)}</strong></td>
      <td class="text-center">${r.inhouse_factor}</td>
      <td>${r.calc_type === "svy_area_tiered" ? "ขั้นบันไดตามไร่" : r.calc_type === "building_pct" ? "% ค่าก่อสร้าง" : "ปกติ"}</td>
      <td class="text-center"><button class="btn btn-sm btn-outline" onclick="openRateModal(${r.id})">แก้ไข</button></td>
    </tr>
  `).join("");
}

window.openRateModal = function (rateId) {
  state.editingRateId = rateId;
  if (rateId) {
    const r = state.unitRates.find((x) => x.id === rateId);
    $("rateModalTitle").textContent = "แก้ไขรายการ Unit Rate";
    $("urWG").value = r.work_group;
    $("urCat").value = r.category;
    $("urName").value = r.item_name;
    $("urUnit").value = r.unit;
    $("urPrice").value = r.unit_price;
    $("urFactor").value = r.inhouse_factor;
    $("urCalcType").value = r.calc_type;
  } else {
    $("rateModalTitle").textContent = "เพิ่มรายการ Unit Rate ใหม่";
    $("urWG").value = "DSN";
    $("urCat").value = "";
    $("urName").value = "";
    $("urUnit").value = "กม.";
    $("urPrice").value = 0;
    $("urFactor").value = 0.6;
    $("urCalcType").value = "standard";
  }
  openModal("rateModal");
};

async function saveUnitRate() {
  const payload = {
    work_group: $("urWG").value,
    category: $("urCat").value.trim() || "ทั่วไป",
    item_name: $("urName").value.trim(),
    unit: $("urUnit").value.trim(),
    unit_price: Number($("urPrice").value || 0),
    inhouse_factor: Number($("urFactor").value || 1.0),
    calc_type: $("urCalcType").value,
  };
  if (!payload.item_name) return toast("กรุณากรอกชื่อรายการ", "err");
  if (state.editingRateId) {
    await api(`/api/unit-rates/${state.editingRateId}`, { method: "PUT", body: JSON.stringify(payload) });
  } else {
    await api("/api/unit-rates", { method: "POST", body: JSON.stringify(payload) });
  }
  closeModal("rateModal");
  await loadUnitRates();
  renderRatesTable();
  toast("บันทึกราคาต่อหน่วยเรียบร้อย");
}

function renderContactsTable() {
  const q = ($("contactSearchInput").value || "").toLowerCase().trim();
  const rows = state.contacts.filter((c) => {
    if (!q) return true;
    return `${c.display_name} ${c.agency_code} ${c.sub_agency} ${c.position}`.toLowerCase().includes(q);
  });
  $("contactsTableBody").innerHTML = rows.map((c) => `
    <tr>
      <td><strong>${esc(c.display_name)}</strong></td>
      <td>${esc(c.agency_code)} (${esc(c.agency_full_name)})</td>
      <td>${esc(c.sub_agency || "-")}</td>
      <td>${esc(c.position || "-")}</td>
      <td class="text-center">
        <button class="btn btn-sm btn-outline" onclick="openContactModal(${c.id})">แก้ไข</button>
        <button class="btn btn-sm btn-outline" onclick="openContactHistory(${c.id})">ประวัติ${c.history_count ? ` (${c.history_count})` : ""}</button>
        <button class="btn btn-sm btn-danger-ghost" onclick="deleteContact(${c.id})">ลบ</button>
      </td>
    </tr>
  `).join("");
}

window.openContactModal = function (contactId) {
  state.editingContactId = contactId;
  if (contactId) {
    const c = state.contacts.find((x) => x.id === contactId);
    $("contactModalTitle").textContent = `แก้ไขผู้ประสานงาน: ${c.display_name}`;
    $("cDisp").value = c.display_name || "";
    $("cAg").value = c.agency_code || "สวก.";
    $("cSub").value = c.sub_agency || "";
    $("cPos").value = c.position || "";
    $("cEffDate").value = new Date().toISOString().slice(0, 10);
    $("cNote").value = "";
  } else {
    $("contactModalTitle").textContent = "เพิ่มรายชื่อผู้ประสานงาน";
    $("cDisp").value = "";
    $("cAg").value = "สวก.";
    $("cSub").value = "";
    $("cPos").value = "";
    $("cEffDate").value = new Date().toISOString().slice(0, 10);
    $("cNote").value = "";
  }
  openModal("contactModal");
};

window.openContactHistory = async function (contactId) {
  const res = await api(`/api/contacts/${contactId}/history`);
  const c = res.contact;
  const hist = res.history || [];
  $("contactHistTitle").textContent = `ประวัติตำแหน่ง/หน่วยงาน: ${c.display_name}`;
  $("contactHistSub").textContent = `ปัจจุบัน: ${c.agency_code} (${c.agency_full_name}) ${c.sub_agency ? `• ${c.sub_agency}` : ""} ${c.position ? `• ตำแหน่ง: ${c.position}` : ""}`;
  if (!hist.length) {
    $("contactHistBody").innerHTML = `<tr><td colspan="6" class="text-center muted-text" style="padding:18px">ยังไม่มีประวัติการเปลี่ยนตำแหน่งหรือย้ายหน่วยงาน</td></tr>`;
  } else {
    $("contactHistBody").innerHTML = hist.map((h) => `
      <tr>
        <td>${esc(h.changed_at || "-")}</td>
        <td>${esc(h.effective_date || "-")}</td>
        <td>${esc(h.agency_code)} (${esc(h.agency_full_name)})</td>
        <td>${esc(h.sub_agency || "-")}</td>
        <td><strong>${esc(h.position || "-")}</strong></td>
        <td>${esc(h.note || "-")}</td>
      </tr>
    `).join("");
  }
  openModal("contactHistoryModal");
};

async function saveContact() {
  const payload = {
    display_name: $("cDisp").value.trim(),
    agency_code: $("cAg").value,
    sub_agency: $("cSub").value.trim(),
    position: $("cPos").value.trim(),
    effective_date: $("cEffDate").value,
    note: $("cNote").value.trim(),
  };
  if (!payload.display_name) return toast("กรุณากรอกชื่อ", "err");
  if (state.editingContactId) {
    const res = await api(`/api/contacts/${state.editingContactId}`, { method: "PUT", body: JSON.stringify(payload) });
    toast(res.history_logged ? "อัปเดตรายชื่อและบันทึกล็อกประวัติตำแหน่งเรียบร้อย" : "อัปเดตรายชื่อเรียบร้อย");
  } else {
    await api("/api/contacts", { method: "POST", body: JSON.stringify(payload) });
    toast("เพิ่มรายชื่อผู้ประสานงานเรียบร้อย");
  }
  closeModal("contactModal");
  await loadContacts();
  renderContactsTable();
}

window.deleteContact = async function (id) {
  if (!confirm("ยืนยันลบรายชื่อนี้?")) return;
  await api(`/api/contacts/${id}`, { method: "DELETE" });
  await loadContacts();
  renderContactsTable();
};

function renderAssigneesTable() {
  const q = ($("assigneeSearchInput").value || "").toLowerCase().trim();
  const rows = state.assignees.filter((a) => {
    if (!q) return true;
    return `${a.name} ${a.work_group} ${a.note}`.toLowerCase().includes(q);
  });
  if (!rows.length) {
    $("assigneesTableBody").innerHTML = `<tr><td colspan="4" class="text-center muted-text" style="padding:20px">ไม่พบรายชื่อผู้รับผิดชอบ</td></tr>`;
    return;
  }
  $("assigneesTableBody").innerHTML = rows.map((a) => `
    <tr>
      <td><strong>${esc(a.name)}</strong></td>
      <td>${a.work_group ? `<span class="badge badge-${esc(a.work_group)}">${esc(a.work_group)}</span>` : `<span class="muted-text">ทุกกลุ่มงาน</span>`}</td>
      <td>${esc(a.note || "-")}</td>
      <td class="text-center">
        <button class="btn btn-sm btn-outline" onclick="openAssigneeModal(${a.id})">แก้ไข</button>
        <button class="btn btn-sm btn-danger-ghost" onclick="deleteAssignee(${a.id})">ลบ</button>
      </td>
    </tr>
  `).join("");
}

window.openAssigneeModal = function (assigneeId) {
  state.editingAssigneeId = assigneeId;
  if (assigneeId) {
    const a = state.assignees.find((x) => x.id === assigneeId);
    $("assigneeModalTitle").textContent = `แก้ไขผู้รับผิดชอบ: ${a.name}`;
    $("aName").value = a.name || "";
    $("aWG").value = a.work_group || "";
    $("aNote").value = a.note || "";
  } else {
    $("assigneeModalTitle").textContent = "เพิ่มผู้รับผิดชอบใหม่";
    $("aName").value = "";
    $("aWG").value = "";
    $("aNote").value = "";
  }
  openModal("assigneeModal");
};

async function saveAssignee() {
  const payload = {
    name: $("aName").value.trim(),
    work_group: $("aWG").value,
    note: $("aNote").value.trim(),
  };
  if (!payload.name) return toast("กรุณากรอกชื่อผู้รับผิดชอบ", "err");
  try {
    if (state.editingAssigneeId) {
      await api(`/api/assignees/${state.editingAssigneeId}`, { method: "PUT", body: JSON.stringify(payload) });
      toast("อัปเดตผู้รับผิดชอบเรียบร้อย");
    } else {
      await api("/api/assignees", { method: "POST", body: JSON.stringify(payload) });
      toast("เพิ่มผู้รับผิดชอบเรียบร้อย");
    }
    closeModal("assigneeModal");
    await loadAssignees();
    renderAssigneesTable();
    await loadWorkOrders();
  } catch (err) {
    toast(err.message || "ไม่สามารถบันทึกข้อมูลได้", "err");
  }
}

window.deleteAssignee = async function (id) {
  if (!confirm("ยืนยันลบรายชื่อผู้รับผิดชอบนี้?")) return;
  await api(`/api/assignees/${id}`, { method: "DELETE" });
  toast("ลบรายชื่อผู้รับผิดชอบเรียบร้อย");
  await loadAssignees();
  renderAssigneesTable();
};

function renderWorkTitlesTable() {
  const q = ($("titleSearchInput").value || "").toLowerCase().trim();
  const rows = state.workTitles.filter((t) => {
    if (!q) return true;
    return `${t.title} ${t.work_group} ${t.note}`.toLowerCase().includes(q);
  });
  if (!rows.length) {
    $("titlesTableBody").innerHTML = `<tr><td colspan="4" class="text-center muted-text" style="padding:20px">ไม่พบชื่อเรื่อง</td></tr>`;
    return;
  }
  $("titlesTableBody").innerHTML = rows.map((t) => `
    <tr>
      <td><strong>${esc(t.title)}</strong></td>
      <td>${t.work_group ? `<span class="badge badge-${esc(t.work_group)}">${esc(t.work_group)}</span>` : `<span class="muted-text">ทุกกลุ่มงาน</span>`}</td>
      <td>${esc(t.note || "-")}</td>
      <td class="text-center">
        <button class="btn btn-sm btn-outline" onclick="openTitleModal(${t.id})">แก้ไข</button>
        <button class="btn btn-sm btn-danger-ghost" onclick="deleteWorkTitle(${t.id})">ลบ</button>
      </td>
    </tr>
  `).join("");
}

window.openTitleModal = function (titleId) {
  state.editingTitleId = titleId;
  if (titleId) {
    const t = state.workTitles.find((x) => x.id === titleId);
    $("titleModalTitle").textContent = "แก้ไขชื่อเรื่อง";
    $("tTitle").value = t.title || "";
    $("tWG").value = t.work_group || "";
    $("tNote").value = t.note || "";
  } else {
    $("titleModalTitle").textContent = "เพิ่มชื่อเรื่องใหม่";
    $("tTitle").value = "";
    $("tWG").value = "";
    $("tNote").value = "";
  }
  openModal("titleModal");
};

async function saveWorkTitle() {
  const payload = {
    title: $("tTitle").value.trim(),
    work_group: $("tWG").value,
    note: $("tNote").value.trim(),
  };
  if (!payload.title) return toast("กรุณากรอกชื่อเรื่อง", "err");
  try {
    if (state.editingTitleId) {
      await api(`/api/work-titles/${state.editingTitleId}`, { method: "PUT", body: JSON.stringify(payload) });
      toast("อัปเดตชื่อเรื่องเรียบร้อย");
    } else {
      await api("/api/work-titles", { method: "POST", body: JSON.stringify(payload) });
      toast("เพิ่มชื่อเรื่องเรียบร้อย");
    }
    closeModal("titleModal");
    await loadWorkTitles();
    renderWorkTitlesTable();
    await loadWorkOrders();
  } catch (err) {
    toast(err.message || "ไม่สามารถบันทึกข้อมูลได้", "err");
  }
}

window.deleteWorkTitle = async function (id) {
  if (!confirm("ยืนยันลบชื่อเรื่องนี้?")) return;
  await api(`/api/work-titles/${id}`, { method: "DELETE" });
  toast("ลบชื่อเรื่องเรียบร้อย");
  await loadWorkTitles();
  renderWorkTitlesTable();
};

// ================= INSPECTION COMMITTEES =================
window.goToCommitteeSettings = async function (projectId) {
  if (projectId) {
    state.committeeFilterProjectId = Number(projectId);
    if ($("committeeProjectFilter")) {
      $("committeeProjectFilter").value = String(state.committeeFilterProjectId);
    }
  }
  await switchTab("settings");
  document.querySelectorAll(".subtab").forEach((b) => b.classList.remove("active"));
  document.querySelectorAll(".subtab-panel").forEach((p) => p.classList.remove("active"));
  document.querySelector('.subtab[data-subtab="committees"]')?.classList.add("active");
  $("subtab-committees")?.classList.add("active");
  await loadCommittees();
};

async function loadCommittees() {
  const pid = Number($("committeeProjectFilter")?.value || state.committeeFilterProjectId || state.activeProjectId || 0);
  if (!pid) {
    state.committees = [];
    renderCommitteesList();
    return;
  }
  state.committeeFilterProjectId = pid;
  const res = await api(`/api/projects/${pid}/committees`);
  state.committees = res.committees || [];
  renderCommitteesList();
}

function computeCommitteeEffectiveRanges(orders) {
  const activeSorted = orders
    .filter((o) => Number(o.is_active) === 1)
    .slice()
    .sort((a, b) => (a.effective_from_period - b.effective_from_period) || (a.id - b.id));
  const ranges = {};
  activeSorted.forEach((o, i) => {
    const startP = Number(o.effective_from_period || 1);
    const next = activeSorted[i + 1];
    if (next && Number(next.effective_from_period) > startP) {
      const endP = Number(next.effective_from_period) - 1;
      ranges[o.id] = endP === startP ? `ใช้กับงวดที่ ${startP}` : `ใช้กับงวดที่ ${startP}–${endP}`;
    } else {
      ranges[o.id] = `ใช้กับงวดที่ ${startP} เป็นต้นไป`;
    }
  });
  return ranges;
}

function renderCommitteesList() {
  const container = $("committeesListContainer");
  if (!container) return;
  const orders = state.committees || [];
  if (!orders.length) {
    container.innerHTML = `
      <div class="card">
        <div class="status-banner" style="box-shadow:none;border:none;padding:18px">
          <strong>ยังไม่มีชุดคำสั่งคณะกรรมการตรวจรับในโครงการนี้</strong>
          <div class="muted-text">กดปุ่ม <strong>+ เพิ่มชุดคำสั่งคณะกรรมการ</strong> ด้านบน เพื่อสร้างใหม่หรือคัดลอกจากโครงการเดิม</div>
        </div>
      </div>
    `;
    return;
  }

  const ranges = computeCommitteeEffectiveRanges(orders);
  container.innerHTML = orders.map((o) => {
    const isActive = Number(o.is_active) === 1;
    const rangeLabel = isActive ? (ranges[o.id] || `มีผลตั้งแต่งวดที่ ${o.effective_from_period}`) : "เก็บถาวร (Inactive)";
    const members = o.members || [];
    return `
      <div class="committee-card ${isActive ? "" : "inactive"}">
        <div class="committee-card-head">
          <div>
            <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">
              <strong style="font-size:15.5px">${esc(o.order_title || o.order_no || "ชุดคำสั่ง")}</strong>
              <span class="badge ${isActive ? "badge-locked" : "badge-defer"}">${esc(rangeLabel)}</span>
              <span class="badge badge-new">${members.length} ท่าน</span>
            </div>
            <div class="muted-text" style="margin-top:4px">
              <strong>${esc(o.order_no || "-")}</strong>
              ${o.order_date ? ` • สั่ง ณ วันที่ ${esc(o.order_date_thai)}` : ""}
            </div>
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap">
            <button type="button" class="btn btn-sm btn-outline" onclick="openCommitteeModal(${o.id})">แก้ไข</button>
            <button type="button" class="btn btn-sm btn-outline" onclick="openDuplicateCommitteeModal(${o.id})">คัดลอกไปชุด/โครงการอื่น</button>
            <button type="button" class="btn btn-sm btn-danger-ghost" onclick="deleteCommitteeOrder(${o.id})">ลบ</button>
          </div>
        </div>
        <div class="committee-meta-grid">
          <div><strong>เรื่อง:</strong> ${esc(o.order_subject || "-")}</div>
          <div><strong>อำนาจและหน้าที่:</strong> ${esc(o.duties || "-")}</div>
          <div><strong>ผู้ลงนาม:</strong> ${esc(o.signer_name || "-")}${o.signer_position ? ` (${esc(o.signer_position)})` : ""}</div>
          ${o.note ? `<div><strong>หมายเหตุ:</strong> ${esc(o.note)}</div>` : ""}
        </div>
        <div class="table-scroll">
          <table class="data-table">
            <thead>
              <tr>
                <th style="width:60px" class="text-center">ลำดับ</th>
                <th style="width:230px">ชื่อ - สกุล</th>
                <th>ตำแหน่งตามคำสั่ง</th>
                <th style="width:230px">สังกัด</th>
                <th style="width:175px" class="text-center">ตำแหน่งในคณะกรรมการ</th>
              </tr>
            </thead>
            <tbody>
              ${members.length ? members.map((m, idx) => {
                const isChair = String(m.role || "").includes("ประธาน");
                return `
                  <tr>
                    <td class="text-center">${idx + 1}</td>
                    <td><strong>${esc(m.full_name)}</strong></td>
                    <td>${esc(m.position_text || "-")}</td>
                    <td>${esc(m.agency_text || "-")}</td>
                    <td class="text-center"><span class="badge ${isChair ? "badge-chair" : "badge-member"}">${esc(m.role)}</span></td>
                  </tr>
                `;
              }).join("") : `<tr><td colspan="5" class="text-center muted-text">ยังไม่มีรายชื่อกรรมการ</td></tr>`}
            </tbody>
          </table>
        </div>
      </div>
    `;
  }).join("");
}

function populateCommitteeProjectSelects() {
  const opts = state.projects.map((p) => `<option value="${p.id}">${esc(p.code)} — ${esc(p.name)}</option>`).join("");
  if ($("cmProjectId")) $("cmProjectId").innerHTML = opts;
  if ($("dupTargetProject")) $("dupTargetProject").innerHTML = opts;
}

window.openCommitteeModal = async function (orderId) {
  state.editingCommitteeId = orderId;
  populateCommitteeProjectSelects();
  const copyBar = $("committeeCopyBar");
  $("cmContactPicker").value = "";

  if (orderId) {
    copyBar.classList.add("hidden");
    const res = await api(`/api/committees/${orderId}`);
    const o = res.committee;
    $("committeeModalTitle").textContent = `แก้ไขชุดคำสั่งคณะกรรมการ: ${o.order_no || o.order_title}`;
    $("cmProjectId").value = String(o.project_id);
    $("cmEffectivePeriod").value = o.effective_from_period || 1;
    $("cmIsActive").value = String(Number(o.is_active) ? 1 : 0);
    $("cmOrderNo").value = o.order_no || "";
    $("cmOrderDate").value = o.order_date || "";
    $("cmOrderTitle").value = o.order_title || "";
    $("cmOrderSubject").value = o.order_subject || "";
    $("cmDuties").value = o.duties || "";
    $("cmSignerName").value = o.signer_name || "";
    $("cmSignerPosition").value = o.signer_position || "";
    $("cmNote").value = o.note || "";
    state.committeeMembersDraft = (o.members || []).map((m) => ({
      contact_id: m.contact_id || null,
      prefix: m.prefix || "",
      first_name: m.first_name || "",
      last_name: m.last_name || "",
      full_name: m.full_name || "",
      position_text: m.position_text || "",
      agency_text: m.agency_text || "",
      role: m.role || "กรรมการ",
      note: m.note || "",
    }));
  } else {
    const pid = Number($("committeeProjectFilter")?.value || state.committeeFilterProjectId || state.activeProjectId || 0);
    $("committeeModalTitle").textContent = "เพิ่มชุดคำสั่งคณะกรรมการตรวจรับ";
    if (pid) $("cmProjectId").value = String(pid);
    $("cmEffectivePeriod").value = 1;
    $("cmIsActive").value = "1";
    $("cmOrderNo").value = "";
    $("cmOrderDate").value = "";
    $("cmOrderTitle").value = "";
    $("cmOrderSubject").value = "แต่งตั้ง คณะกรรมการตรวจรับพัสดุในงานจ้างที่ปรึกษา สำหรับการจ้างที่ปรึกษาเพื่อสำรวจ ออกแบบ ศึกษารายละเอียดเบื้องต้น ประเมินราคาความเหมาะสม และดำเนินการด้านสาธารณูปโภค โดยวิธีคัดเลือก";
    $("cmDuties").value = "ทำการตรวจรับงานจ้างให้เป็นไปตามเงื่อนไขของสัญญาหรือข้อตกลงนั้น และให้รายงานผลการตรวจรับภายใน ๓ วันทำการนับแต่วันตรวจรับเสร็จ";
    $("cmSignerName").value = "";
    $("cmSignerPosition").value = "";
    $("cmNote").value = "";
    state.committeeMembersDraft = [];
    addCommitteeMemberRow({ role: "ประธานกรรมการฯ" });

    try {
      const srcRes = await api(`/api/committees/copy-sources?project_id=${pid}`);
      const sources = srcRes.sources || [];
      if (sources.length) {
        $("fCopyFromCommittee").innerHTML = `<option value="">-- เลือกชุดคำสั่งเดิมเพื่อคัดลอกรายชื่อ --</option>` +
          sources.map((s) => `<option value="${s.id}">${esc(s.project_code)} • ${esc(s.order_no || s.order_title)} (งวด ${s.effective_from_period}, ${s.member_count} ท่าน)</option>`).join("");
        copyBar.classList.remove("hidden");
      } else {
        copyBar.classList.add("hidden");
      }
    } catch {
      copyBar.classList.add("hidden");
    }
  }
  renderCommitteeMembersDraft();
  openModal("committeeModal");
};

function addCommitteeMemberRow(data = {}) {
  state.committeeMembersDraft.push({
    contact_id: data.contact_id || null,
    prefix: data.prefix || "",
    first_name: data.first_name || "",
    last_name: data.last_name || "",
    full_name: data.full_name || "",
    position_text: data.position_text || "",
    agency_text: data.agency_text || "",
    role: data.role || "กรรมการ",
    note: data.note || "",
  });
}

function renderCommitteeMembersDraft() {
  const tbody = $("committeeMembersBody");
  if (!tbody) return;
  const rows = state.committeeMembersDraft;
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="8" class="text-center muted-text" style="padding:14px">ยังไม่มีรายชื่อ — กด "+ เพิ่มแถวกรรมการ" หรือดึงจาก Contacts ด้านบน</td></tr>`;
    return;
  }
  tbody.innerHTML = rows.map((m, idx) => `
    <tr>
      <td class="text-center">
        <div class="order-move-btns">
          <strong>${idx + 1}</strong>
          <button type="button" ${idx === 0 ? "disabled" : ""} onclick="moveCommitteeMember(${idx}, -1)" title="เลื่อนขึ้น">&#9650;</button>
          <button type="button" ${idx === rows.length - 1 ? "disabled" : ""} onclick="moveCommitteeMember(${idx}, 1)" title="เลื่อนลง">&#9660;</button>
        </div>
      </td>
      <td><input type="text" list="committeePrefixList" class="input input-sm" style="width:100%" value="${esc(m.prefix)}" onchange="updateCommitteeMemberField(${idx}, 'prefix', this.value)" /></td>
      <td><input type="text" class="input input-sm" style="width:100%" value="${esc(m.first_name)}" onchange="updateCommitteeMemberField(${idx}, 'first_name', this.value)" /></td>
      <td><input type="text" class="input input-sm" style="width:100%" value="${esc(m.last_name)}" onchange="updateCommitteeMemberField(${idx}, 'last_name', this.value)" /></td>
      <td><input type="text" class="input input-sm" style="width:100%" value="${esc(m.position_text)}" onchange="updateCommitteeMemberField(${idx}, 'position_text', this.value)" /></td>
      <td><input type="text" class="input input-sm" style="width:100%" value="${esc(m.agency_text)}" onchange="updateCommitteeMemberField(${idx}, 'agency_text', this.value)" /></td>
      <td><input type="text" list="committeeRoleList" class="input input-sm" style="width:100%" value="${esc(m.role)}" onchange="updateCommitteeMemberField(${idx}, 'role', this.value)" /></td>
      <td class="text-center"><button type="button" class="btn btn-sm btn-danger-ghost" onclick="removeCommitteeMemberRow(${idx})">&times;</button></td>
    </tr>
  `).join("");
}

window.moveCommitteeMember = function (idx, dir) {
  const target = idx + dir;
  if (target < 0 || target >= state.committeeMembersDraft.length) return;
  const arr = state.committeeMembersDraft;
  [arr[idx], arr[target]] = [arr[target], arr[idx]];
  renderCommitteeMembersDraft();
};

window.updateCommitteeMemberField = function (idx, field, val) {
  const m = state.committeeMembersDraft[idx];
  if (!m) return;
  m[field] = val;
  if (field === "prefix" || field === "first_name" || field === "last_name") {
    const given = `${(m.prefix || "").trim()}${(m.first_name || "").trim()}`.trim();
    const lname = (m.last_name || "").trim();
    m.full_name = given && lname ? `${given} ${lname}` : (given || lname);
  }
};

window.removeCommitteeMemberRow = function (idx) {
  state.committeeMembersDraft.splice(idx, 1);
  renderCommitteeMembersDraft();
};

function pickContactForCommittee() {
  const raw = ($("cmContactPicker").value || "").trim();
  if (!raw) return toast("กรุณาเลือกหรือพิมพ์ชื่อจาก Contacts", "err");
  const c = state.contacts.find((x) => x.display_name.trim() === raw);
  if (!c) return toast("ไม่พบรายชื่อนี้ในฐาน Contacts", "err");
  const pfx = (c.prefix || "").trim();
  const fname = (c.first_name || "").trim();
  const lname = (c.last_name || "").trim();
  const given = `${pfx}${fname}`.trim();
  const fullNm = (given && lname) ? `${given} ${lname}` : c.display_name.trim();
  const agencyTxt = [c.sub_agency, c.agency_full_name].filter(Boolean).join(" ").trim();
  addCommitteeMemberRow({
    contact_id: c.id,
    prefix: pfx,
    first_name: fname,
    last_name: lname,
    full_name: fullNm,
    position_text: c.position || "",
    agency_text: agencyTxt,
    role: "กรรมการ",
  });
  $("cmContactPicker").value = "";
  renderCommitteeMembersDraft();
}

function applyCopiedCommitteeData(o) {
  if (!o) return;
  $("cmOrderNo").value = o.order_no || "";
  $("cmOrderDate").value = o.order_date || "";
  $("cmOrderTitle").value = o.order_title ? `${o.order_title} (สำเนา)` : "";
  $("cmOrderSubject").value = o.order_subject || "";
  $("cmDuties").value = o.duties || "";
  $("cmSignerName").value = o.signer_name || "";
  $("cmSignerPosition").value = o.signer_position || "";
  $("cmNote").value = o.note || "";
  state.committeeMembersDraft = (o.members || []).map((m) => ({
    contact_id: m.contact_id || null,
    prefix: m.prefix || "",
    first_name: m.first_name || "",
    last_name: m.last_name || "",
    full_name: m.full_name || "",
    position_text: m.position_text || "",
    agency_text: m.agency_text || "",
    role: m.role || "กรรมการ",
    note: m.note || "",
  }));
  renderCommitteeMembersDraft();
  toast("ดึงข้อมูลชุดคำสั่งเดิมมาแก้ไขแล้ว");
}

async function saveCommitteeOrder() {
  const projId = Number($("cmProjectId").value || 0);
  if (!projId) return toast("กรุณาเลือกโครงการ", "err");
  const payload = {
    project_id: projId,
    effective_from_period: Number($("cmEffectivePeriod").value || 1),
    is_active: Number($("cmIsActive").value || 1),
    order_no: $("cmOrderNo").value.trim(),
    order_date: $("cmOrderDate").value,
    order_title: $("cmOrderTitle").value.trim(),
    order_subject: $("cmOrderSubject").value.trim(),
    duties: $("cmDuties").value.trim(),
    signer_name: $("cmSignerName").value.trim(),
    signer_position: $("cmSignerPosition").value.trim(),
    note: $("cmNote").value.trim(),
    members: state.committeeMembersDraft,
  };
  if (!payload.order_no && !payload.order_title) {
    return toast("กรุณาระบุเลขที่คำสั่งหรือชื่อชุดคำสั่ง", "err");
  }
  try {
    if (state.editingCommitteeId) {
      await api(`/api/committees/${state.editingCommitteeId}`, { method: "PUT", body: JSON.stringify(payload) });
      toast("อัปเดตชุดคำสั่งคณะกรรมการเรียบร้อย");
    } else {
      await api(`/api/projects/${projId}/committees`, { method: "POST", body: JSON.stringify(payload) });
      toast("บันทึกชุดคำสั่งคณะกรรมการเรียบร้อย");
    }
    state.committeeFilterProjectId = projId;
    if ($("committeeProjectFilter")) $("committeeProjectFilter").value = String(projId);
    closeModal("committeeModal");
    await loadCommittees();
  } catch (err) {
    toast(err.message || "ไม่สามารถบันทึกชุดคำสั่งได้", "err");
  }
}

window.openDuplicateCommitteeModal = function (orderId) {
  const o = state.committees.find((x) => x.id === orderId);
  if (!o) return;
  state.duplicatingCommitteeId = orderId;
  populateCommitteeProjectSelects();
  $("dupTargetProject").value = String(o.project_id);
  $("dupEffectivePeriod").value = o.effective_from_period || 1;
  $("dupOrderNo").value = o.order_no || "";
  $("dupOrderTitle").value = o.order_title ? `${o.order_title} (สำเนา)` : "";
  openModal("committeeDupModal");
};

async function confirmDuplicateCommittee() {
  if (!state.duplicatingCommitteeId) return;
  const targetPid = Number($("dupTargetProject").value || 0);
  if (!targetPid) return toast("กรุณาเลือกโครงการปลายทาง", "err");
  const payload = {
    target_project_id: targetPid,
    effective_from_period: Number($("dupEffectivePeriod").value || 1),
    order_no: $("dupOrderNo").value.trim(),
    order_title: $("dupOrderTitle").value.trim(),
  };
  try {
    await api(`/api/committees/${state.duplicatingCommitteeId}/duplicate`, { method: "POST", body: JSON.stringify(payload) });
    closeModal("committeeDupModal");
    state.committeeFilterProjectId = targetPid;
    if ($("committeeProjectFilter")) $("committeeProjectFilter").value = String(targetPid);
    toast("คัดลอกชุดคำสั่งคณะกรรมการเรียบร้อย");
    await loadCommittees();
  } catch (err) {
    toast(err.message || "ไม่สามารถคัดลอกชุดคำสั่งได้", "err");
  }
}

window.deleteCommitteeOrder = async function (orderId) {
  if (!confirm("ยืนยันลบชุดคำสั่งคณะกรรมการนี้?")) return;
  await api(`/api/committees/${orderId}`, { method: "DELETE" });
  toast("ลบชุดคำสั่งเรียบร้อย");
  await loadCommittees();
};

initApp().catch((err) => handleInitError(err));
