"use strict";

const state = {
  companies: {},
  busyFormat: null,
  nameAliases: {},
  partyAccounts: [],
  exportHistory: [],
  activityLog: [],
  savedStatements: [],
  activeScreen: "dashboard",
  fileName: "",
  fileB64: "",
  fileKey: "",
  previewSeq: 0,
  preview: null,
  activeSheet: "Payment",
  ledgerOverrides: {},
  narrationOverrides: {},
  alreadyEntered: new Set(),
  reconLedgerName: "",
  reconLedgerB64: "",
  reconciliation: null,
  activeReconTab: "exact",
  selectedUnmatchedBank: null,
  selectedUnmatchedBusy: null,
  formatConfirmCallback: null,
  modalSelectedCompany: "",
};

const el = (id) => document.getElementById(id);

const SCREEN_TITLES = {
  dashboard: "Dashboard",
  setup: "Client & Voucher Setup",
  import: "Import Bank Statement",
  transactions: "Transaction Processing",
  reconcile: "Smart Bank Reconciliation",
  export: "Voucher Preview & Export",
  history: "Settings & Export History",
};

function formatINR(num) {
  if (num === null || num === undefined || Number.isNaN(Number(num))) return "-";
  return Number(num).toLocaleString("en-IN", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function escapeHtml(val) {
  return String(val ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function getDeskToken() {
  return document.querySelector('meta[name="desk-token"]')?.getAttribute("content") || "";
}

async function apiJson(url, options = {}) {
  const token = getDeskToken();
  const baseHeaders = { "Content-Type": "application/json" };
  if (token) baseHeaders["X-Desk-Token"] = token;
  const res = await fetch(url, {
    ...options,
    headers: { ...baseHeaders, ...(options.headers || {}) },
  });
  const data = await res.json();
  if (!res.ok) {
    throw new Error(data.error || `Request failed (${res.status})`);
  }
  return data;
}

function showError(msg) {
  if (!msg) {
    el("globalErrorBanner").hidden = true;
    el("globalErrorMessage").textContent = "";
    return;
  }
  el("globalErrorMessage").textContent = msg;
  el("globalErrorBanner").hidden = false;
}

function showSuccess(title, text, buttonsHtml = "") {
  if (!title) {
    el("globalSuccessBanner").hidden = true;
    return;
  }
  el("globalSuccessTitle").textContent = title;
  el("globalSuccessText").textContent = text;
  el("globalSuccessActions").innerHTML = buttonsHtml;
  el("globalSuccessBanner").hidden = false;
}

function setScreen(screen) {
  if (!SCREEN_TITLES[screen]) return;
  state.activeScreen = screen;
  document.querySelectorAll(".screen").forEach((sec) => {
    sec.hidden = sec.id !== `screen-${screen}`;
  });
  document.querySelectorAll(".sidebar-nav .nav-item").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.screen === screen);
  });
  el("topbarScreenTitle").textContent = SCREEN_TITLES[screen];
  if (screen === "dashboard") renderDashboard();
  if (screen === "history") renderHistoryScreen();
}

function toggleTheme() {
  const html = document.documentElement;
  const next = html.getAttribute("data-theme") === "dark" ? "light" : "dark";
  html.setAttribute("data-theme", next);
  try {
    localStorage.setItem("busy_desk_theme", next);
  } catch {
    // ignore
  }
  el("themeToggleLabel").textContent = next === "dark" ? "Light" : "Dark";
  el("themeIconWrap").innerHTML = window.iconSvg(next === "dark" ? "sun" : "moon");
}

function updateSidebarContext() {
  const co = el("companySelect").value;
  const bank = el("bankSelect").value;
  el("sidebarCompanyName").textContent = co || "Not selected";
  el("sidebarBankName").textContent = bank || "Select company & bank";
  if (el("dashContinueImportBtn")) {
    el("dashContinueImportBtn").disabled = !(co && bank);
  }
  if (el("openFormatBtn")) el("openFormatBtn").disabled = !co;
  if (el("setupFormatBtn")) el("setupFormatBtn").disabled = !co;
  if (el("histFormatBtn")) el("histFormatBtn").disabled = !co;
  document.querySelectorAll(".sidebar-nav .nav-item").forEach((btn) => {
    const scr = btn.dataset.screen;
    if (["import", "transactions", "reconcile", "export"].includes(scr)) {
      btn.disabled = !co;
    }
  });
}

function syncCompanyDropdown(preferred) {
  const names = Object.keys(state.companies);
  const optionsHtml =
    '<option value="">-- Select company --</option>' +
    names.map((n) => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join("");
  const select = el("companySelect");
  const dashSelect = el("dashCompanySelect");
  select.innerHTML = optionsHtml;
  if (dashSelect) dashSelect.innerHTML = optionsHtml;

  if (preferred && names.includes(preferred)) {
    select.value = preferred;
  } else {
    select.value = "";
  }
  if (dashSelect) dashSelect.value = select.value;
  onCompanySelected();
}

function onCompanySelected() {
  const name = el("companySelect").value;
  if (el("dashCompanySelect")) el("dashCompanySelect").value = name;
  const cfg = state.companies[name];
  const bankSelect = el("bankSelect");
  const dashBank = el("dashBankSelect");
  if (!cfg) {
    bankSelect.innerHTML = '<option value="">-- Select bank --</option>';
    bankSelect.value = "";
    if (dashBank) {
      dashBank.innerHTML = '<option value="">-- Select bank --</option>';
      dashBank.value = "";
    }
    el("setupMastersSummary").textContent = "Select a company to view imported Busy masters and rules.";
    syncUploadGate();
    updateSidebarContext();
    return;
  }
  const prevBank = bankSelect.value;
  const banks = cfg.banks || [];
  const bankHtml =
    '<option value="">-- Select bank --</option>' +
    banks.map((b) => `<option value="${escapeHtml(b)}">${escapeHtml(b)}</option>`).join("");
  bankSelect.innerHTML = bankHtml;
  if (dashBank) dashBank.innerHTML = bankHtml;

  if (banks.includes(prevBank)) {
    bankSelect.value = prevBank;
  } else if (cfg.default_bank && banks.includes(cfg.default_bank)) {
    bankSelect.value = cfg.default_bank;
  } else {
    bankSelect.value = "";
  }
  if (dashBank) dashBank.value = bankSelect.value;

  el("vchSeriesInput").value = cfg.vch_series || "Main";
  el("useVchNoCheck").checked = cfg.use_vch_no !== false;
  const last = cfg.last_vch_no || {};
  el("lastPayInput").value = last.Payment ?? "0";
  el("lastRecInput").value = last.Receipt ?? "0";
  el("lastConInput").value = last.Contra ?? "0";
  if (cfg.export_mode) el("exportModeSelect").value = cfg.export_mode;
  syncVchInputsDisabled();
  updateMastersDatalist(name);

  const mCount = (cfg.account_masters || []).length;
  const pCount = (cfg.party_accounts || []).length;
  el("setupMastersSummary").textContent = `${mCount} Busy Account Masters imported | ${pCount} Frequent account rules`;
  const activeFmt = getActiveBusyFormat();
  if (el("confirmFormatCheck") && activeFmt) {
    el("confirmFormatCheck").checked = activeFmt.confirm_before_export !== false;
  }
  syncUploadGate();
  updateSidebarContext();
  renderDashboard();
  renderSavedStatements();
}

function getActiveBusyFormat() {
  const co = el("companySelect").value;
  return state.companies[co]?.busy_format || state.busyFormat;
}

function syncVchInputsDisabled() {
  const enabled = el("useVchNoCheck").checked;
  ["lastPayInput", "lastRecInput", "lastConInput"].forEach((id) => {
    el(id).disabled = !enabled;
  });
}

function syncUploadGate() {
  const ready = Boolean(el("companySelect").value && el("bankSelect").value);
  el("statementFile").disabled = !ready;
  el("fileDropLabel").classList.toggle("is-locked", !ready);
  if (!state.fileB64) {
    el("fileNameDisplay").textContent = ready
      ? "Drop bank statement here or click to browse"
      : "Select company and bank in Setup first";
  }
}

function updateMastersDatalist(companyName) {
  const datalist = el("companyMastersDatalist");
  if (!datalist) return;
  const cfg = state.companies[companyName] || {};
  const seen = new Set();
  const list = [];
  const push = (n) => {
    const s = String(n || "").trim();
    if (s && !seen.has(s)) {
      seen.add(s);
      list.push(s);
    }
  };
  (cfg.account_masters || []).forEach(push);
  (cfg.banks || []).forEach(push);
  Object.values(cfg.ledgers || {}).forEach(push);
  datalist.innerHTML = list.map((m) => `<option value="${escapeHtml(m)}"></option>`).join("");
}

async function saveCompanyConfigSeparately() {
  const company = el("companySelect").value;
  if (!company) {
    showError("Select a company profile before saving configuration.");
    return;
  }
  try {
    const res = await apiJson("/api/company-settings", {
      method: "POST",
      body: JSON.stringify({
        company,
        bank: el("bankSelect").value,
        vch_series: el("vchSeriesInput").value.trim() || "Main",
        use_vch_no: el("useVchNoCheck").checked,
        last_vch_no: {
          Payment: el("lastPayInput").value.trim() || "0",
          Receipt: el("lastRecInput").value.trim() || "0",
          Contra: el("lastConInput").value.trim() || "0",
        },
        export_mode: el("exportModeSelect").value,
      }),
    });
    state.companies = res.companies;
    el("setupSaveBadge").hidden = false;
    showSuccess("Configuration saved", `Saved bank, series, and voucher settings for ${company}.`);
  } catch (err) {
    showError(err.message);
  }
}

function collectPayload() {
  return {
    company: el("companySelect").value,
    bank: el("bankSelect").value,
    vch_series: el("vchSeriesInput").value.trim() || "Main",
    use_vch_no: el("useVchNoCheck").checked,
    last_vch_no: {
      Payment: el("lastPayInput").value.trim() || "0",
      Receipt: el("lastRecInput").value.trim() || "0",
      Contra: el("lastConInput").value.trim() || "0",
    },
    save_last_vch: el("saveLastVchCheck").checked,
    from_date: el("fromDateInput").value,
    to_date: el("toDateInput").value,
    export_mode: el("exportModeSelect").value,
    voucher_type: state.activeSheet,
    filename: state.fileName,
    content_b64: state.fileB64,
    busy_format: getActiveBusyFormat(),
    ledger_overrides: state.ledgerOverrides,
    narration_overrides: state.narrationOverrides,
    already_entered_indices: Array.from(state.alreadyEntered),
    pdf_password: el("pdfPasswordInput").value,
    busy_before: el("busyBeforeInput")?.value || null,
  };
}

function resetLoadedStatementState(fileName, fileB64) {
  state.fileName = fileName;
  state.fileB64 = fileB64;
  state.fileKey = `${fileName}:${fileB64.length}:${fileB64.slice(0, 32)}`;
  state.preview = null;
  state.ledgerOverrides = {};
  state.narrationOverrides = {};
  state.alreadyEntered = new Set();
  if (el("fromDateInput")) el("fromDateInput").value = "";
  if (el("toDateInput")) el("toDateInput").value = "";
  if (el("busyBeforeInput")) el("busyBeforeInput").value = "";
  if (el("ackBalanceWarnCheck")) el("ackBalanceWarnCheck").checked = false;
  el("pdfPasswordInput").value = "";
  el("pdfPasswordField").hidden = true;
  el("fileNameDisplay").textContent = fileName;
  showSuccess(null);
}

function handleStatementFile(file) {
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    const result = String(reader.result || "");
    const idx = result.indexOf(",");
    const b64 = idx >= 0 ? result.slice(idx + 1) : "";
    resetLoadedStatementState(file.name, b64);
    runPreview();
  };
  reader.readAsDataURL(file);
}

async function runPreview() {
  if (!state.fileB64) return;
  const seq = ++state.previewSeq;
  const targetFileKey = state.fileKey;
  showError("");
  el("importLoadingNote").hidden = false;
  try {
    const res = await apiJson("/api/preview", {
      method: "POST",
      body: JSON.stringify(collectPayload()),
    });
    if (seq !== state.previewSeq || targetFileKey !== state.fileKey) return;
    state.preview = res.preview;
    state.preview._fileKey = targetFileKey;
    el("pdfPasswordField").hidden = true;
    renderAfterPreview();
  } catch (err) {
    if (seq !== state.previewSeq) return;
    const msg = err.message || "";
    if (msg.includes("PDF_PASSWORD_REQUIRED") || msg.includes("PDF_PASSWORD_INVALID")) {
      el("pdfPasswordField").hidden = false;
      el("pdfPasswordInput").focus();
      showError(msg.replace(/^PDF_PASSWORD_(?:REQUIRED|INVALID):\s*/, ""));
    } else {
      showError(msg);
    }
  } finally {
    if (seq === state.previewSeq) el("importLoadingNote").hidden = true;
  }
}

function renderAfterPreview() {
  const p = state.preview;
  if (!p) return;

  el("gotoTransactionsBtn").disabled = false;
  if (el("saveStatementVaultBtn")) el("saveStatementVaultBtn").disabled = !state.fileB64;
  el("impOpening").textContent = formatINR(p.opening_balance);
  el("impClosing").textContent = formatINR(p.closing_balance);
  el("impDebits").textContent = formatINR(p.total_debit);
  el("impCredits").textContent = formatINR(p.total_credit);
  el("impBalanceMessage").textContent = p.balance_status || "";
  el("fileRangeHelper").textContent = `${p.min_date} to ${p.max_date} (${p.total_parsed} txns)`;

  const badge = el("importVerifyBadge");
  const isPass = (p.balance_status || "").startsWith("[PASS]");
  badge.className = `badge ${isPass ? "badge--success" : "badge--warning"}`;
  badge.textContent = isPass ? "Balance Verified" : "Check Balance";

  const pending = (p.failed_count || 0) + (p.suspense_count || 0);
  const navBadge = el("navPendingBadge");
  navBadge.textContent = String(pending);
  navBadge.hidden = pending === 0;

  renderDashboard();
  renderTransactionsTable();
  renderExportPreview();
}

function renderDashboard() {
  updateSidebarContext();
  el("dashRecentExportsBody").innerHTML =
    state.exportHistory.length === 0
      ? '<tr><td colspan="4" class="muted-cell">No exports recorded yet.</td></tr>'
      : state.exportHistory
          .slice(0, 5)
          .map(
            (e) =>
              `<tr><td>${escapeHtml(e.created_at)}</td><td>${escapeHtml(e.company_name)}</td><td>${escapeHtml(e.source_file)}</td><td class="is-num">${e.exported_count}</td></tr>`
          )
          .join("");
}

function renderTransactionsTable() {
  const p = state.preview;
  if (!p) return;

  el("txnStmtClosing").textContent = formatINR(p.period_closing ?? p.closing_balance);
  el("txnExcludedCount").textContent = String(p.excluded_count || 0);
  el("txnToExportCount").textContent = String(p.exported_count || 0);
  const netSign = (p.net_export_effect || 0) >= 0 ? "+" : "";
  el("txnProjectedClosing").textContent = `${netSign}${formatINR(p.net_export_effect)}`;

  const masterList = state.companies[p.company_name]?.account_masters || [];
  const masterSet = new Set(masterList.map((m) => String(m).trim()));

  const search = (el("txnSearchInput").value || "").trim().toLowerCase();
  const filter = el("txnFilterSelect").value;
  const sort = el("txnSortSelect").value;
  const failedLedger = state.companies[p.company_name]?.ledgers?.failed || "Failed Transactions";
  const suspenseLedger = state.companies[p.company_name]?.ledgers?.suspense || "Suspense";

  let list = [...(p.transactions || [])];
  if (search) {
    list = list.filter((t) =>
      `${t.original_narration} ${t.cleaned_narration} ${t.party} ${t.instrument_no} ${t.suggested_ledger}`
        .toLowerCase()
        .includes(search)
    );
  }
  if (filter === "pending") {
    list = list.filter((t) => t.suggested_ledger === failedLedger || t.suggested_ledger === suspenseLedger);
  } else if (filter === "unmatched") {
    list = list.filter((t) => masterSet.size > 0 && !masterSet.has(t.suggested_ledger));
  } else if (filter === "duplicate") {
    list = list.filter((t) => t.is_duplicate);
  } else if (filter === "excluded") {
    list = list.filter((t) => t.already_entered);
  } else if (filter === "Payment" || filter === "Receipt" || filter === "Contra") {
    list = list.filter((t) => t.vtype === filter);
  }

  if (sort === "date_desc") list.reverse();
  else if (sort === "amount_desc") list.sort((a, b) => (b.debit + b.credit) - (a.debit + a.credit));
  else if (sort === "ledger_asc") list.sort((a, b) => a.suggested_ledger.localeCompare(b.suggested_ledger));

  const unmatchedCount = (p.transactions || []).filter(
    (t) => !t.already_entered && masterSet.size > 0 && !masterSet.has(t.suggested_ledger)
  ).length;
  el("txnMasterWarnBanner").hidden = unmatchedCount === 0;
  if (unmatchedCount > 0) {
    el("txnMasterWarnText").textContent =
      `${unmatchedCount} active transaction(s) use ledger names not found in imported Busy Account Masters — Busy will not import unmatched ledgers unless matched or created in Busy.`;
  }

  if (list.length === 0) {
    el("txnTableBody").innerHTML = '<tr><td colspan="9" class="muted-cell">No transactions match the current filter.</td></tr>';
    return;
  }

  const totalMatching = list.length;
  const renderList = totalMatching > 500 ? list.slice(0, 500) : list;
  const truncateBanner =
    totalMatching > 500
      ? `<tr><td colspan="9" class="muted-cell">Showing first 500 of ${totalMatching} matching transactions — use Search or Filter to narrow results.</td></tr>`
      : "";

  el("txnTableBody").innerHTML =
    truncateBanner +
    renderList
      .map((t) => {
      const currentLedger = t.acc_name ?? t.suggested_ledger;
      const unknown = !t.already_entered && masterSet.size > 0 && !masterSet.has(currentLedger);
      const hasPendingSuggestion =
        !t.already_entered && t.suggested_ledger && t.suggested_ledger !== currentLedger;
      const hasOverride = Object.prototype.hasOwnProperty.call(state.ledgerOverrides, String(t.txn_idx));
      const confPct = t.confidence_score ? ` (${t.confidence_score}%)` : "";
      const confLabel = `${t.confidence_status || t.confidence || "Match"}${confPct}`;
      const badgeTone =
        t.confidence_score >= 85 && !t.ambiguous
          ? "badge--success"
          : t.confidence_score >= 65
          ? "badge--warning"
          : "badge--neutral";

      const statusBadges = [
        t.already_entered
          ? '<span class="badge badge--neutral">Already Entered</span>'
          : `<span class="badge ${badgeTone}">${escapeHtml(confLabel)}</span>`,
        t.already_exported && !t.already_entered
          ? '<span class="badge badge--neutral">Previously Exported</span>'
          : "",
        t.is_duplicate ? '<span class="badge badge--danger">Duplicate?</span>' : "",
      ]
        .filter(Boolean)
        .join(" ");

      const suggestionHint = hasPendingSuggestion
        ? `<div class="helper">Suggested: <strong>${escapeHtml(t.suggested_ledger)}</strong> <button type="button" class="btn btn--ghost btn--sm txn-accept-btn" data-txn-idx="${t.txn_idx}">Accept</button></div>`
        : `<div class="helper">${escapeHtml(t.reason || "")}</div>`;

      return `<tr class="${t.already_entered ? "is-excluded" : ""}" data-txn-idx="${t.txn_idx}">
        <td>
          <input type="checkbox" class="txn-entered-check" data-txn-idx="${t.txn_idx}" ${t.already_entered ? "checked" : ""} title="Mark as already entered in Busy">
        </td>
        <td class="num">${escapeHtml(t.date)}</td>
        <td>
          <div class="narr-orig">${escapeHtml(t.original_narration)}</div>
          <input type="text" class="cell-input txn-narr-input" data-txn-idx="${t.txn_idx}" value="${escapeHtml(t.cleaned_narration)}">
        </td>
        <td class="is-num">${t.debit > 0 ? formatINR(t.debit) : "-"}</td>
        <td class="is-num">${t.credit > 0 ? formatINR(t.credit) : "-"}</td>
        <td>
          <input type="text" class="cell-input txn-ledger-input${unknown ? " is-unknown" : ""}" list="companyMastersDatalist" data-txn-idx="${t.txn_idx}" value="${escapeHtml(currentLedger)}">
          ${unknown ? '<span class="cell-ledger-warn">Not in imported masters — will not import</span>' : ""}
          ${suggestionHint}
        </td>
        <td>
          <div>${escapeHtml(t.vtype)} · ${escapeHtml(t.mode)}</div>
          <div class="helper num">${escapeHtml(t.instrument_no || "-")}</div>
        </td>
        <td>${statusBadges}</td>
        <td>
          <div class="inline-actions">
            <button type="button" class="btn btn--ghost btn--sm txn-save-rule-btn" data-txn-idx="${t.txn_idx}">Save rule</button>
            ${hasOverride ? `<button type="button" class="btn btn--ghost btn--sm txn-reset-btn" data-txn-idx="${t.txn_idx}">Reset</button>` : ""}
            <button type="button" class="btn btn--ghost btn--sm txn-detail-btn" data-txn-idx="${t.txn_idx}">Details</button>
          </div>
        </td>
      </tr>`;
    })
    .join("");
}

function renderExportPreview() {
  const p = state.preview;
  if (!p) return;
  el("statOpening").textContent = formatINR(p.period_opening ?? p.opening_balance);
  el("statClosing").textContent = formatINR(p.period_closing ?? p.closing_balance);
  el("statExcluded").textContent = String(p.excluded_count || 0);
  if (p.expected_busy_closing !== null && p.expected_busy_closing !== undefined) {
    const diffStr = p.busy_closing_diff ? ` (Diff ${formatINR(p.busy_closing_diff)})` : " (Matched)";
    el("statProjectedClosing").textContent = `${formatINR(p.expected_busy_closing)}${diffStr}`;
  } else {
    const netSign = (p.net_export_effect || 0) >= 0 ? "+" : "";
    el("statProjectedClosing").textContent = `Net ${netSign}${formatINR(p.net_export_effect)}`;
  }
  el("statFlags").textContent = `${p.failed_count || 0} / ${p.suspense_count || 0}`;

  const warnParts = [];
  if ((p.balance_breaks_count || 0) > 0) {
    warnParts.push(`${p.balance_breaks_count} running-balance break(s) detected in parsed statement`);
  }
  if ((p.direction_guessed_count || 0) > 0) {
    warnParts.push(`${p.direction_guessed_count} transaction(s) had Debit/Credit direction guessed from text`);
  }
  if (el("balanceWarnBanner") && el("balanceWarnMessage")) {
    el("balanceWarnBanner").hidden = warnParts.length === 0;
    if (warnParts.length > 0) {
      el("balanceWarnMessage").textContent = `${warnParts.join("; ")}. Verify amounts before exporting.`;
    }
  }

  ["Payment", "Receipt", "Contra"].forEach((s) => {
    el(`count${s}`).textContent = String(p.vch_counts?.[s] ?? 0);
  });
  document.querySelectorAll("[data-sheet]").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.sheet === state.activeSheet);
  });

  const cols = p.active_cols || [];
  const rows = p.sheets_data?.[state.activeSheet] || [];
  el("sheetRowNote").textContent = `${p.vch_counts?.[state.activeSheet] ?? 0} vouchers (${rows.length} Busy rows)`;
  el("previewTableHead").innerHTML = cols.map((c) => `<th>${escapeHtml(c.header)}</th>`).join("");

  if (rows.length === 0) {
    el("previewTableBody").innerHTML = `<tr><td colspan="${cols.length}" class="muted-cell">No ${escapeHtml(state.activeSheet)} vouchers to export.</td></tr>`;
    el("masterMismatchBanner").hidden = true;
    return;
  }

  const masterList = state.companies[p.company_name]?.account_masters || [];
  const masterSet = new Set(masterList.map((m) => String(m).trim()));
  let unknownCount = 0;

  el("previewTableBody").innerHTML = rows
    .map((row, idx) => {
      const cells = cols
        .map((c) => {
          let val = row[c.source] ?? "";
          if (idx % 2 === 0 && val === "" && c.default) val = c.default;
          if (["amount_dr", "amount_cr", "amount_dr_main_curr", "amount_cr_main_curr"].includes(c.source)) {
            return `<td class="is-num">${val !== "" ? formatINR(val) : ""}</td>`;
          }
          if (c.source === "acc_name" && row._editable_ledger) {
            const unknown = masterSet.size > 0 && val && !masterSet.has(String(val).trim());
            if (unknown) unknownCount++;
            return `<td>
              <input type="text" class="cell-input preview-ledger-input${unknown ? " is-unknown" : ""}" list="companyMastersDatalist" data-txn-idx="${row._txn_idx}" value="${escapeHtml(val)}">
              ${unknown ? '<span class="cell-ledger-warn">Not in imported masters — will not import</span>' : ""}
            </td>`;
          }
          return `<td>${escapeHtml(val)}</td>`;
        })
        .join("");
      return `<tr>${cells}</tr>`;
    })
    .join("");

  el("masterMismatchBanner").hidden = unknownCount === 0;
  if (unknownCount > 0) {
    el("masterMismatchMessage").textContent =
      `${unknownCount} voucher row(s) use ledger names not found in imported Busy masters — they will not import into Busy unless matched or created in Busy first.`;
  }
}

async function performExport() {
  if (!state.fileB64) {
    showError("Upload a bank statement before exporting.");
    return;
  }
  const p = state.preview;
  if (!p || p._fileKey !== state.fileKey) {
    showError("Preview is updating or out of date. Wait for preview to finish before exporting.");
    return;
  }
  const hasAnomalies = (p.balance_breaks_count || 0) > 0 || (p.direction_guessed_count || 0) > 0;
  if (hasAnomalies && el("ackBalanceWarnCheck") && !el("ackBalanceWarnCheck").checked) {
    showError("Please tick the statement anomaly acknowledgement checkbox before exporting.");
    return;
  }
  const payload = {
    ...collectPayload(),
    total_txns: p?.total_parsed ?? 0,
    opening_balance: p?.opening_balance ?? null,
    closing_balance: p?.closing_balance ?? null,
    projected_closing: p?.expected_busy_closing ?? p?.period_closing ?? null,
  };
  try {
    const res = await apiJson("/api/export", {
      method: "POST",
      body: JSON.stringify(payload),
    });
    if (res.companies) state.companies = res.companies;
    if (res.export_history) state.exportHistory = res.export_history;
    if (res.activity_log) state.activityLog = res.activity_log;
    onCompanySelected();
    const btns = (res.files || [])
      .map((f) => `<button type="button" class="btn btn--secondary btn--sm" data-open-file="${escapeHtml(f.filename)}">Open ${escapeHtml(f.voucher_type)} (${f.count})</button>`)
      .join("");
    showSuccess(
      `Exported ${res.exported_count} vouchers`,
      (res.files || []).map((f) => f.filename).join(" | "),
      btns
    );
    renderDashboard();
  } catch (err) {
    showError(err.message);
  }
}

function renderSavedStatements() {
  const co = el("companySelect").value;
  const list = (state.savedStatements || []).filter((s) => !co || s.company_name === co);
  const body = el("savedStatementsBody");
  if (body) {
    body.innerHTML =
      list.length === 0
        ? '<tr><td colspan="7" class="muted-cell">No saved statements for this company yet.</td></tr>'
        : list
            .map(
              (s) => `<tr>
                <td>
                  <strong>${escapeHtml(s.month_label || s.saved_at)}</strong>
                  ${s.is_partial ? '<span class="badge badge--warning">Partial</span>' : ""}
                </td>
                <td>${escapeHtml(s.bank_ledger || "-")}</td>
                <td>${escapeHtml(s.original_filename)}</td>
                <td class="num">${escapeHtml(s.period_from || "-")} to ${escapeHtml(s.period_to || "-")}</td>
                <td class="is-num">${formatINR(s.opening_balance)}</td>
                <td class="is-num">${formatINR(s.closing_balance)}</td>
                <td>
                  <div class="inline-actions">
                    <button type="button" class="btn btn--ghost btn--sm stmt-load-btn" data-stmt-id="${s.id}">Load</button>
                    <button type="button" class="btn btn--ghost btn--sm stmt-recon-btn" data-stmt-id="${s.id}">Reconcile</button>
                    <button type="button" class="btn btn--ghost btn--sm stmt-open-btn" data-stmt-id="${s.id}">Open</button>
                    <button type="button" class="btn btn--ghost btn--sm stmt-del-btn" data-stmt-id="${s.id}">Delete</button>
                  </div>
                </td>
              </tr>`
            )
            .join("");
  }
  const checksEl = el("reconSavedChecks");
  if (checksEl) {
    checksEl.innerHTML =
      list.length === 0
        ? '<span class="helper">No saved statements for this company — will use currently loaded statement.</span>'
        : list
            .map(
              (s) => `<label class="check">
                <input type="checkbox" class="recon-stmt-check" value="${s.id}">
                <span>${escapeHtml(s.month_label || s.original_filename)} (${escapeHtml(s.bank_ledger || "Bank")})</span>
              </label>`
            )
            .join("");
  }
}

async function checkVaultContinuity() {
  const company = el("companySelect").value;
  if (!company) return;
  try {
    const res = await apiJson("/api/statements/continuity", {
      method: "POST",
      body: JSON.stringify({ company, bank: el("bankSelect").value }),
    });
    const c = res.continuity;
    const banner = el("vaultContinuityBanner");
    const text = el("vaultContinuityText");
    if (!c || !banner || !text) return;
    if (c.status === "warning") {
      banner.className = "alert alert--warning";
      text.textContent = (c.issues || []).map((x) => x.message).join(" || ");
      banner.hidden = false;
    } else if (c.status === "ok") {
      banner.className = "alert alert--success";
      text.textContent = c.summary;
      banner.hidden = false;
    } else {
      banner.hidden = true;
    }
  } catch {
    // ignore
  }
}

async function saveCurrentStatementToVault() {
  const company = el("companySelect").value;
  if (!company || !state.fileB64) {
    return showError("Select a company and load a statement first.");
  }
  const p = state.preview;
  if (!p || p._fileKey !== state.fileKey) {
    return showError("Preview is still loading for this file. Please wait before saving to vault.");
  }
  try {
    const res = await apiJson("/api/statements/save", {
      method: "POST",
      body: JSON.stringify({
        company,
        bank: el("bankSelect").value,
        filename: state.fileName,
        content_b64: state.fileB64,
        period_from: p?.min_date || "",
        period_to: p?.max_date || "",
        txn_count: p?.total_parsed || 0,
        opening_balance: p?.opening_balance ?? null,
        closing_balance: p?.closing_balance ?? null,
      }),
    });
    state.savedStatements = res.saved_statements || [];
    if (res.activity_log) state.activityLog = res.activity_log;
    renderSavedStatements();
    checkVaultContinuity();
    showSuccess("Statement soft copy saved", `Saved "${res.saved?.original_filename || state.fileName}" under ${company}.`);
  } catch (err) {
    showError(err.message);
  }
}

/* Reconciliation */
async function runReconciliation() {
  const checkedIds = Array.from(document.querySelectorAll(".recon-stmt-check:checked")).map((cb) => Number(cb.value));
  if (!state.fileB64 && checkedIds.length === 0) {
    showError("Select at least one saved statement or load a statement in Import Statement first.");
    return;
  }
  if (!state.reconLedgerB64) {
    showError("Upload a Busy bank ledger (.xlsx or .csv) first.");
    return;
  }
  showError("");
  try {
    const res = await apiJson("/api/reconcile", {
      method: "POST",
      body: JSON.stringify({
        company: el("companySelect").value,
        statement_filename: checkedIds.length ? "" : state.fileName,
        statement_b64: checkedIds.length ? "" : state.fileB64,
        saved_statement_ids: checkedIds,
        pdf_password: el("pdfPasswordInput").value,
        ledger_filename: state.reconLedgerName,
        ledger_b64: state.reconLedgerB64,
        date_tolerance_days: el("reconToleranceInput").value === "" ? 3 : Number(el("reconToleranceInput").value),
        orientation: el("reconOrientationSelect")?.value || "opposite",
      }),
    });
    state.reconciliation = res.reconciliation;
    state.selectedUnmatchedBank = null;
    state.selectedUnmatchedBusy = null;
    el("exportReconBtn").disabled = false;
    renderReconciliation();
  } catch (err) {
    showError(err.message);
  }
}

function renderReconciliation() {
  const r = state.reconciliation;
  if (!r) return;
  const s = r.summary;
  el("reconSummaryGrid").hidden = false;
  el("reconExactCount").textContent = String(s.exact_count);
  el("reconProbableCount").textContent = String(s.probable_count);
  el("reconUnmatchedBankCount").textContent = String(s.unmatched_bank_count);
  el("reconUnmatchedBusyCount").textContent = String(s.unmatched_busy_count);

  if (el("reconPeriodStrip")) {
    el("reconPeriodStrip").hidden = false;
    el("reconCoveredPeriod").textContent = `${s.covered_from || "-"} to ${s.covered_to || "-"}`;
    el("reconBusyInPeriod").textContent = `${s.busy_count} of ${s.busy_total_in_file ?? s.busy_count}`;
    el("reconBankDrCr").textContent = `${formatINR(s.bank_total_debit)} / ${formatINR(s.bank_total_credit)}`;
    el("reconBusyDrCr").textContent = `${formatINR(s.busy_total_debit)} / ${formatINR(s.busy_total_credit)}`;
  }

  if (el("reconContinuityBanner") && el("reconContinuityText")) {
    const c = r.continuity;
    if (c && c.status === "warning") {
      el("reconContinuityText").textContent = (c.issues || []).map((x) => x.message).join(" || ");
      el("reconContinuityBanner").hidden = false;
    } else {
      el("reconContinuityBanner").hidden = true;
    }
  }

  document.querySelectorAll("[data-recon-tab]").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.reconTab === state.activeReconTab);
  });
  el("manualPairBtn").hidden =
    state.selectedUnmatchedBank === null || state.selectedUnmatchedBusy === null;

  const tab = state.activeReconTab;
  const head = el("reconTableHead");
  const body = el("reconTableBody");

  if (tab === "exact" || tab === "probable") {
    const list = tab === "exact" ? r.exact_matches : r.probable_matches;
    head.innerHTML =
      "<tr><th>Bank Date</th><th>Busy Date</th><th>Bank Narration</th><th>Busy Particulars</th><th>Vch No</th><th class='is-num'>Bank Dr</th><th class='is-num'>Bank Cr</th><th>Match Reason</th></tr>";
    body.innerHTML =
      list.length === 0
        ? '<tr><td colspan="8" class="muted-cell">No entries in this tab.</td></tr>'
        : list
            .map(
              (m) =>
                `<tr><td class="num">${escapeHtml(m.bank_date)}</td><td class="num">${escapeHtml(m.busy_date)}</td><td>${escapeHtml(m.bank_narration)}</td><td>${escapeHtml(m.busy_particulars)}</td><td class="num">${escapeHtml(m.vch_no)}</td><td class="is-num">${formatINR(m.bank_debit)}</td><td class="is-num">${formatINR(m.bank_credit)}</td><td><span class="badge badge--success">${escapeHtml(m.reason)}</span></td></tr>`
            )
            .join("");
  } else if (tab === "unmatched_bank") {
    head.innerHTML =
      "<tr><th>Select</th><th>Date</th><th>Narration</th><th>Party</th><th>Ref</th><th class='is-num'>Debit</th><th class='is-num'>Credit</th></tr>";
    body.innerHTML =
      r.unmatched_bank.length === 0
        ? '<tr><td colspan="7" class="muted-cell">All bank entries matched!</td></tr>'
        : r.unmatched_bank
            .map(
              (u) =>
                `<tr><td><input type="radio" name="pickBank" value="${u.bank_idx}" ${state.selectedUnmatchedBank === u.bank_idx ? "checked" : ""}></td><td class="num">${escapeHtml(u.date)}</td><td>${escapeHtml(u.narration)}</td><td>${escapeHtml(u.party)}</td><td class="num">${escapeHtml(u.ref)}</td><td class="is-num">${formatINR(u.debit)}</td><td class="is-num">${formatINR(u.credit)}</td></tr>`
            )
            .join("");
  } else {
    head.innerHTML =
      "<tr><th>Select</th><th>Date</th><th>Particulars</th><th>Vch No</th><th class='is-num'>Debit</th><th class='is-num'>Credit</th></tr>";
    body.innerHTML =
      r.unmatched_busy.length === 0
        ? '<tr><td colspan="6" class="muted-cell">All Busy ledger entries matched!</td></tr>'
        : r.unmatched_busy
            .map(
              (u) =>
                `<tr><td><input type="radio" name="pickBusy" value="${u.busy_idx}" ${state.selectedUnmatchedBusy === u.busy_idx ? "checked" : ""}></td><td class="num">${escapeHtml(u.date)}</td><td>${escapeHtml(u.particulars)}</td><td class="num">${escapeHtml(u.vch_no)}</td><td class="is-num">${formatINR(u.debit)}</td><td class="is-num">${formatINR(u.credit)}</td></tr>`
            )
            .join("");
  }
}

function renderHistoryScreen() {
  el("historyExportsBody").innerHTML =
    state.exportHistory.length === 0
      ? '<tr><td colspan="6" class="muted-cell">No exports recorded yet.</td></tr>'
      : state.exportHistory
          .map((e) => {
            const btns = (e.files || [])
              .map((f) => `<button type="button" class="btn btn--ghost btn--sm" data-open-file="${escapeHtml(f.filename)}">${escapeHtml(f.voucher_type)}</button>`)
              .join(" ");
            return `<tr><td>${escapeHtml(e.created_at)}</td><td>${escapeHtml(e.company_name)}</td><td>${escapeHtml(e.source_file)}</td><td class="is-num">${e.exported_count}</td><td class="is-num">${e.excluded_count}</td><td>${btns}</td></tr>`;
          })
          .join("");

  el("historyActivityBody").innerHTML =
    state.activityLog.length === 0
      ? '<tr><td colspan="4" class="muted-cell">No activity recorded yet.</td></tr>'
      : state.activityLog
          .map(
            (a) =>
              `<tr><td>${escapeHtml(a.created_at)}</td><td>${escapeHtml(a.action)}</td><td>${escapeHtml(a.company_name)}</td><td>${escapeHtml(a.details)}</td></tr>`
          )
          .join("");
}

/* Modals (Companies, Busy Format, Frequent Accounts, Aliases) */
function openCompanyDialog() {
  const names = Object.keys(state.companies);
  const current = el("companySelect").value || names[0] || "";
  el("modalCompanySelect").innerHTML = names.map((n) => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join("");
  el("modalCompanySelect").value = current;
  loadModalCompany(current);
  el("companyDialog").showModal();
}

function loadModalCompany(name) {
  state.modalSelectedCompany = name;
  const cfg = state.companies[name];
  if (!cfg) return;
  el("cmpNameInput").value = name;
  el("cmpSeriesInput").value = cfg.vch_series || "Main";
  el("cmpBanksInput").value = (cfg.banks || []).join("\n");
  el("cmpSuspenseInput").value = cfg.ledgers?.suspense || "Suspense";
  el("cmpCashInput").value = cfg.ledgers?.cash || "Cash";
  el("cmpFailedInput").value = cfg.ledgers?.failed || "Failed Transactions";
  el("cmpChargesInput").value = cfg.ledgers?.bank_charges || "Bank Charges";
  el("cmpInterestInput").value = cfg.ledgers?.interest || "Bank Interest";
  el("cmpCashBackInput").value = cfg.ledgers?.cash_back || "Cash Back";
  el("cmpUseVchCheck").checked = cfg.use_vch_no !== false;
  el("cmpLastPayInput").value = cfg.last_vch_no?.Payment ?? "0";
  el("cmpLastRecInput").value = cfg.last_vch_no?.Receipt ?? "0";
  el("cmpLastConInput").value = cfg.last_vch_no?.Contra ?? "0";
  el("cmpEnableGstCheck").checked = Boolean(cfg.enable_gst);
  el("cmpEnableMcCheck").checked = Boolean(cfg.enable_multicurrency);
  el("cmpGstNatureInput").value = cfg.default_gst_nature || "Not Applicable";
  el("cmpCurrencyInput").value = cfg.currency || "Rs.";
  el("cmpConvRateInput").value = cfg.conversion_rate ?? 1;
  el("cmpMastersCount").textContent = `${(cfg.account_masters || []).length} Busy Account Masters imported`;
}

async function saveCompanyForm(e) {
  e.preventDefault();
  const newName = el("cmpNameInput").value.trim();
  const banks = el("cmpBanksInput").value.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
  if (!newName || banks.length === 0) {
    showError("Company name and at least one bank ledger are required.");
    return;
  }
  const prev = state.companies[state.modalSelectedCompany] || {};
  const next = { ...state.companies };
  if (state.modalSelectedCompany && state.modalSelectedCompany !== newName) {
    delete next[state.modalSelectedCompany];
  }
  next[newName] = {
    ...prev,
    banks,
    vch_series: el("cmpSeriesInput").value.trim() || "Main",
    use_vch_no: el("cmpUseVchCheck").checked,
    last_vch_no: {
      Payment: el("cmpLastPayInput").value.trim() || "0",
      Receipt: el("cmpLastRecInput").value.trim() || "0",
      Contra: el("cmpLastConInput").value.trim() || "0",
    },
    enable_gst: el("cmpEnableGstCheck").checked,
    default_gst_nature: el("cmpGstNatureInput").value.trim() || "Not Applicable",
    enable_multicurrency: el("cmpEnableMcCheck").checked,
    currency: el("cmpCurrencyInput").value.trim() || "Rs.",
    conversion_rate: Number(el("cmpConvRateInput").value || 1),
    ledgers: {
      ...(prev.ledgers || {}),
      suspense: el("cmpSuspenseInput").value.trim() || "Suspense",
      cash: el("cmpCashInput").value.trim() || "Cash",
      failed: el("cmpFailedInput").value.trim() || "Failed Transactions",
      bank_charges: el("cmpChargesInput").value.trim() || "Bank Charges",
      bank_interest: el("cmpInterestInput").value.trim() || prev.ledgers?.bank_interest || "Bank Interest",
      interest: el("cmpInterestInput").value.trim() || "Bank Interest",
      cash_back: el("cmpCashBackInput").value.trim() || "Cash Back",
    },
  };
  try {
    const res = await apiJson("/api/companies", { method: "POST", body: JSON.stringify({ companies: next }) });
    state.companies = res.companies;
    syncCompanyDropdown(newName);
    el("companyDialog").close();
    showSuccess("Company saved", `${newName} configuration updated.`);
  } catch (err) {
    showError(err.message);
  }
}

async function importMastersForModalCompany() {
  const file = el("importMastersFile").files[0];
  const company = state.modalSelectedCompany;
  if (!company || !file) {
    showError("Select a company and a Busy List of Accounts file first.");
    return;
  }
  const reader = new FileReader();
  reader.onload = async () => {
    const s = String(reader.result || "");
    const b64 = s.includes(",") ? s.slice(s.indexOf(",") + 1) : "";
    try {
      const res = await apiJson("/api/import-masters", {
        method: "POST",
        body: JSON.stringify({ company, filename: file.name, content_b64: b64 }),
      });
      state.companies = res.companies;
      loadModalCompany(company);
      updateMastersDatalist(company);
      showSuccess("Busy Masters Imported", `Imported ${res.imported_count} account masters for ${company}.`);
    } catch (err) {
      showError(err.message);
    }
  };
  reader.readAsDataURL(file);
}

let workingFormat = null;
function openFormatDialog(onConfirmExport = null) {
  const company = el("companySelect").value;
  if (!company) {
    showError("Select a company first before configuring Busy Voucher Export Format.");
    return;
  }
  state.formatConfirmCallback = onConfirmExport;
  workingFormat = JSON.parse(JSON.stringify(getActiveBusyFormat()));
  if (el("formatCompanyNote")) {
    el("formatCompanyNote").textContent = company
      ? `Saving voucher export configuration for: ${company}`
      : "Saving global default voucher export configuration";
  }
  el("fmtDateSelect").value = workingFormat.date_format || "%d-%m-%Y";
  el("fmtHeaderCheck").checked = Boolean(workingFormat.include_header);
  el("saveFormatBtn").textContent = onConfirmExport ? "Confirm and export" : "Save company format";
  renderFormatRows();
  el("formatDialog").showModal();
}

function renderFormatRows() {
  const sources = [
    ["vch_series", "Vch Series"], ["date", "Date"], ["vch_no", "Voucher No"],
    ["gst_nature", "GST Nature"], ["acc_name", "Account Name"], ["currency", "Currency"],
    ["curr_conversion_rate", "Conv Rate"], ["amount_dr", "Amount Dr"], ["amount_cr", "Amount Cr"],
    ["amount_dr_main_curr", "Dr Main Curr"], ["amount_cr_main_curr", "Cr Main Curr"],
    ["long_narration", "Long Narration"], ["narration", "Narration"], ["instrument_no", "Instrument No"],
  ];
  el("formatColumnsBody").innerHTML = workingFormat.columns
    .map((c, idx) => {
      const letter = String.fromCharCode(65 + idx);
      const opts = sources.map(([v, l]) => `<option value="${v}" ${c.source === v ? "selected" : ""}>${l}</option>`).join("");
      return `<tr>
        <td class="num">${letter}</td>
        <td><input type="checkbox" data-fmt-en="${idx}" ${c.enabled ? "checked" : ""}></td>
        <td><input type="text" class="cell-input" data-fmt-hdr="${idx}" value="${escapeHtml(c.header)}"></td>
        <td><select class="control" data-fmt-src="${idx}">${opts}</select></td>
        <td><input type="text" class="cell-input" data-fmt-def="${idx}" value="${escapeHtml(c.default || "")}"></td>
        <td><button type="button" class="btn btn--ghost btn--sm" data-fmt-up="${idx}">Up</button></td>
      </tr>`;
    })
    .join("");
}

async function saveFormatDialog() {
  workingFormat.date_format = el("fmtDateSelect").value;
  workingFormat.include_header = el("fmtHeaderCheck").checked;
  workingFormat.columns.forEach((c, i) => {
    c.enabled = document.querySelector(`[data-fmt-en="${i}"]`).checked;
    c.header = document.querySelector(`[data-fmt-hdr="${i}"]`).value.trim() || c.header;
    c.source = document.querySelector(`[data-fmt-src="${i}"]`).value;
    c.default = document.querySelector(`[data-fmt-def="${i}"]`).value;
  });
  try {
    const company = el("companySelect").value;
    workingFormat.confirm_before_export = el("confirmFormatCheck").checked;
    const res = await apiJson("/api/busy-format", {
      method: "POST",
      body: JSON.stringify({ company, busy_format: workingFormat }),
    });
    if (res.companies) state.companies = res.companies;
    else state.busyFormat = res.busy_format;
    el("formatDialog").close();
    showSuccess("Export format saved", company ? `Saved Busy export configuration for ${company}.` : "Saved global default export configuration.");
    if (state.formatConfirmCallback) {
      const cb = state.formatConfirmCallback;
      state.formatConfirmCallback = null;
      await cb();
    } else if (state.fileB64) {
      await runPreview();
    }
  } catch (err) {
    showError(err.message);
  }
}

let workingPartyAccounts = [];
function openPartyAccountsDialog() {
  const company = el("companySelect").value;
  if (!company) return showError("Select a company first.");
  el("partyAccountsCompanyNote").textContent = `Rules for ${company}`;
  if (el("paSearchInput")) el("paSearchInput").value = "";
  workingPartyAccounts = JSON.parse(JSON.stringify(state.companies[company]?.party_accounts || []));
  if (workingPartyAccounts.length === 0) {
    workingPartyAccounts.push({ keyword: "", account_name: "", category: "Creditor", match_type: "keyword", exclude_keyword: "", enabled: true });
  }
  renderPartyAccountsRows();
  el("partyAccountsDialog").showModal();
}

function renderPartyAccountsRows() {
  const q = (el("paSearchInput")?.value || "").trim().toLowerCase();
  el("partyAccountsRowsBody").innerHTML = workingPartyAccounts
    .map((r, i) => {
      if (q && !`${r.keyword} ${r.account_name} ${r.match_type || ""}`.toLowerCase().includes(q)) return "";
      const mt = r.match_type || "keyword";
      return `<tr>
        <td><input type="checkbox" data-pa-en="${i}" ${r.enabled !== false ? "checked" : ""}></td>
        <td>
          <select class="control" data-pa-mt="${i}">
            <option value="keyword" ${mt === "keyword" ? "selected" : ""}>Keyword</option>
            <option value="party" ${mt === "party" ? "selected" : ""}>Party</option>
            <option value="exact_narration" ${mt === "exact_narration" ? "selected" : ""}>Exact</option>
          </select>
        </td>
        <td><input type="text" class="cell-input" data-pa-kw="${i}" value="${escapeHtml(r.keyword)}"></td>
        <td><input type="text" class="cell-input" data-pa-ex="${i}" value="${escapeHtml(r.exclude_keyword || "")}"></td>
        <td><input type="text" class="cell-input" list="companyMastersDatalist" data-pa-acc="${i}" value="${escapeHtml(r.account_name)}"></td>
        <td><input type="text" class="cell-input" data-pa-cat="${i}" value="${escapeHtml(r.category || "Creditor")}"></td>
        <td><button type="button" class="btn btn--ghost btn--sm" data-pa-del="${i}">Remove</button></td>
      </tr>`;
    })
    .join("");
}

async function savePartyAccountsDialog() {
  const company = el("companySelect").value;
  const rows = workingPartyAccounts
    .map((orig, i) => {
      const kwEl = document.querySelector(`[data-pa-kw="${i}"]`);
      if (!kwEl) return orig;
      return {
        ...orig,
        enabled: document.querySelector(`[data-pa-en="${i}"]`)?.checked !== false,
        match_type: document.querySelector(`[data-pa-mt="${i}"]`)?.value || "keyword",
        keyword: kwEl.value.trim(),
        exclude_keyword: document.querySelector(`[data-pa-ex="${i}"]`)?.value.trim() || "",
        account_name: document.querySelector(`[data-pa-acc="${i}"]`)?.value.trim() || "",
        category: document.querySelector(`[data-pa-cat="${i}"]`)?.value.trim() || "Creditor",
      };
    })
    .filter((r) => r.keyword && r.account_name);
  try {
    const res = await apiJson("/api/party-accounts", {
      method: "POST",
      body: JSON.stringify({ company, party_accounts: rows }),
    });
    state.companies = res.companies;
    el("partyAccountsDialog").close();
    if (state.fileB64) await runPreview();
  } catch (err) {
    showError(err.message);
  }
}

let workingAliases = [];
function openAliasesDialog() {
  workingAliases = Object.entries(state.nameAliases || {}).map(([key, name]) => ({ key, name }));
  if (workingAliases.length === 0) workingAliases.push({ key: "", name: "" });
  renderAliasesRows();
  el("aliasesDialog").showModal();
}

function renderAliasesRows() {
  el("aliasesRowsBody").innerHTML = workingAliases
    .map(
      (a, i) => `<tr>
        <td><input type="text" class="cell-input" data-al-k="${i}" value="${escapeHtml(a.key)}"></td>
        <td><input type="text" class="cell-input" data-al-v="${i}" value="${escapeHtml(a.name)}"></td>
        <td><button type="button" class="btn btn--ghost btn--sm" data-al-del="${i}">Remove</button></td>
      </tr>`
    )
    .join("");
}

async function saveAliasesDialog() {
  const map = {};
  workingAliases.forEach((_, i) => {
    const k = document.querySelector(`[data-al-k="${i}"]`).value.trim().toUpperCase();
    const v = document.querySelector(`[data-al-v="${i}"]`).value.trim();
    if (k && v) map[k] = v;
  });
  try {
    const res = await apiJson("/api/aliases", { method: "POST", body: JSON.stringify({ name_aliases: map }) });
    state.nameAliases = res.name_aliases;
    el("aliasesDialog").close();
    if (state.fileB64) await runPreview();
  } catch (err) {
    showError(err.message);
  }
}

function wireEvents() {
  window.hydrateDataIcons();

  document.querySelectorAll(".sidebar-nav .nav-item").forEach((btn) => {
    btn.addEventListener("click", () => setScreen(btn.dataset.screen));
  });
  document.addEventListener("click", (e) => {
    const gotoBtn = e.target.closest("[data-goto]");
    if (gotoBtn) setScreen(gotoBtn.dataset.goto);
    const openFileBtn = e.target.closest("[data-open-file]");
    if (openFileBtn) {
      apiJson("/api/open-file", {
        method: "POST",
        body: JSON.stringify({ filename: openFileBtn.dataset.openFile }),
      }).catch((err) => showError(err.message));
    }
  });

  el("themeToggleBtn").addEventListener("click", toggleTheme);
  el("dismissErrorBtn").addEventListener("click", () => showError(""));

  el("companySelect").addEventListener("change", () => {
    el("setupSaveBadge").hidden = true;
    onCompanySelected();
  });
  el("bankSelect").addEventListener("change", () => {
    el("setupSaveBadge").hidden = true;
    if (el("dashBankSelect")) el("dashBankSelect").value = el("bankSelect").value;
    syncUploadGate();
    updateSidebarContext();
  });
  if (el("dashCompanySelect")) {
    el("dashCompanySelect").addEventListener("change", () => {
      el("companySelect").value = el("dashCompanySelect").value;
      el("setupSaveBadge").hidden = true;
      onCompanySelected();
    });
  }
  if (el("dashBankSelect")) {
    el("dashBankSelect").addEventListener("change", () => {
      el("bankSelect").value = el("dashBankSelect").value;
      el("setupSaveBadge").hidden = true;
      syncUploadGate();
      updateSidebarContext();
    });
  }
  if (el("dashAddCompanyBtn")) {
    el("dashAddCompanyBtn").addEventListener("click", openCompanyDialog);
  }
  if (el("dashContinueImportBtn")) {
    el("dashContinueImportBtn").addEventListener("click", () => setScreen("import"));
  }
  el("useVchNoCheck").addEventListener("change", syncVchInputsDisabled);
  el("saveConfigBtn").addEventListener("click", saveCompanyConfigSeparately);

  /* File Upload + Drag-and-Drop */
  el("statementFile").addEventListener("change", (e) => handleStatementFile(e.target.files[0]));
  const drop = el("fileDropLabel");
  ["dragenter", "dragover"].forEach((ev) =>
    drop.addEventListener(ev, (e) => {
      e.preventDefault();
      if (!el("statementFile").disabled) drop.classList.add("is-dragover");
    })
  );
  ["dragleave", "drop"].forEach((ev) =>
    drop.addEventListener(ev, (e) => {
      e.preventDefault();
      drop.classList.remove("is-dragover");
    })
  );
  drop.addEventListener("drop", (e) => {
    if (!el("statementFile").disabled && e.dataTransfer?.files?.[0]) {
      handleStatementFile(e.dataTransfer.files[0]);
    }
  });

  el("unlockPdfBtn").addEventListener("click", runPreview);
  el("previewBtn").addEventListener("click", runPreview);
  if (el("saveStatementVaultBtn")) {
    el("saveStatementVaultBtn").addEventListener("click", saveCurrentStatementToVault);
  }
  if (el("savedStatementsBody")) {
    el("savedStatementsBody").addEventListener("click", async (e) => {
      const loadBtn = e.target.closest(".stmt-load-btn");
      const reconBtn = e.target.closest(".stmt-recon-btn");
      const openBtn = e.target.closest(".stmt-open-btn");
      const delBtn = e.target.closest(".stmt-del-btn");
      try {
        if (loadBtn) {
          const res = await apiJson("/api/statements/load", {
            method: "POST",
            body: JSON.stringify({ id: Number(loadBtn.dataset.stmtId), company: el("companySelect").value }),
          });
          resetLoadedStatementState(res.filename, res.content_b64);
          if (res.statement?.bank_ledger) el("bankSelect").value = res.statement.bank_ledger;
          await runPreview();
          showSuccess("Statement loaded", `Loaded "${res.filename}" from company vault.`);
        } else if (reconBtn) {
          const id = String(reconBtn.dataset.stmtId);
          setScreen("reconcile");
          const cb = document.querySelector(`.recon-stmt-check[value="${id}"]`);
          if (cb) cb.checked = true;
        } else if (openBtn) {
          await apiJson("/api/statements/open", {
            method: "POST",
            body: JSON.stringify({ id: Number(openBtn.dataset.stmtId), company: el("companySelect").value }),
          });
        } else if (delBtn) {
          const res = await apiJson("/api/statements/delete", {
            method: "POST",
            body: JSON.stringify({ id: Number(delBtn.dataset.stmtId), company: el("companySelect").value }),
          });
          state.savedStatements = res.saved_statements || [];
          renderSavedStatements();
        }
      } catch (err) {
        showError(err.message);
      }
    });
  }
  el("clearDatesBtn").addEventListener("click", () => {
    el("fromDateInput").value = "";
    el("toDateInput").value = "";
    if (state.fileB64) runPreview();
  });

  /* Transaction Processing interactions */
  ["txnSearchInput", "txnFilterSelect", "txnSortSelect"].forEach((id) => {
    el(id).addEventListener("input", renderTransactionsTable);
    el(id).addEventListener("change", renderTransactionsTable);
  });

  el("bulkMarkEnteredBtn").addEventListener("click", () => {
    document.querySelectorAll("#txnTableBody .txn-entered-check").forEach((cb) => {
      state.alreadyEntered.add(Number(cb.dataset.txnIdx));
    });
    runPreview();
  });
  el("bulkClearEnteredBtn").addEventListener("click", () => {
    state.alreadyEntered.clear();
    runPreview();
  });

  el("txnTableBody").addEventListener("change", (e) => {
    const cb = e.target.closest(".txn-entered-check");
    if (cb) {
      const idx = Number(cb.dataset.txnIdx);
      if (cb.checked) state.alreadyEntered.add(idx);
      else state.alreadyEntered.delete(idx);
      runPreview();
    }
  });

  el("txnTableBody").addEventListener("input", (e) => {
    const ledgerInp = e.target.closest(".txn-ledger-input");
    if (ledgerInp) {
      const idx = ledgerInp.dataset.txnIdx;
      const val = ledgerInp.value.trim();
      if (val) state.ledgerOverrides[String(idx)] = val;
      else delete state.ledgerOverrides[String(idx)];
      const co = el("companySelect").value;
      const masterSet = new Set((state.companies[co]?.account_masters || []).map((m) => String(m).trim()));
      const isUnknown = masterSet.size > 0 && Boolean(val && !masterSet.has(val));
      ledgerInp.classList.toggle("is-unknown", isUnknown);
      const td = ledgerInp.closest("td");
      if (td) {
        let w = td.querySelector(".cell-ledger-warn");
        if (isUnknown && !w) {
          w = document.createElement("span");
          w.className = "cell-ledger-warn";
          w.textContent = "Not in imported masters — will not import";
          td.appendChild(w);
        } else if (!isUnknown && w) {
          w.remove();
        }
      }
      return;
    }
    const narrInp = e.target.closest(".txn-narr-input");
    if (narrInp) {
      const idx = narrInp.dataset.txnIdx;
      const val = narrInp.value.trim();
      if (val) state.narrationOverrides[String(idx)] = val;
      else delete state.narrationOverrides[String(idx)];
    }
  });

  let pendingSaveTxn = null;
  function openSaveMappingModal(t) {
    pendingSaveTxn = t;
    const currentLedger = state.ledgerOverrides[String(t.txn_idx)] || t.acc_name || t.suggested_ledger;
    el("saveMappingSummary").textContent = `Narration: ${t.original_narration}`;
    el("saveMappingTypeSelect").value = t.party && t.party !== "Unknown Party" ? "party" : "keyword";
    el("saveMappingKeywordInput").value = t.party && t.party !== "Unknown Party" ? t.party : t.original_narration.slice(0, 30);
    el("saveMappingExcludeInput").value = "";
    el("saveMappingLedgerInput").value = currentLedger;
    el("saveMappingDialog").showModal();
  }

  el("saveMappingTypeSelect").addEventListener("change", () => {
    if (!pendingSaveTxn) return;
    const mt = el("saveMappingTypeSelect").value;
    if (mt === "exact_narration") el("saveMappingKeywordInput").value = pendingSaveTxn.original_narration;
    else if (mt === "party") el("saveMappingKeywordInput").value = pendingSaveTxn.party || "";
  });
  el("closeSaveMappingBtn").addEventListener("click", () => el("saveMappingDialog").close());
  el("skipSaveMappingBtn").addEventListener("click", () => el("saveMappingDialog").close());
  el("confirmSaveMappingBtn").addEventListener("click", async () => {
    if (!pendingSaveTxn) return;
    const company = el("companySelect").value;
    const mt = el("saveMappingTypeSelect").value;
    const kw = el("saveMappingKeywordInput").value.trim();
    const ex = el("saveMappingExcludeInput").value.trim();
    const ledger = el("saveMappingLedgerInput").value.trim();
    if (!ledger) return showError("Select a Busy ledger account.");
    try {
      await apiJson("/api/mappings/approve", {
        method: "POST",
        body: JSON.stringify({
          company,
          orig_narration: pendingSaveTxn.original_narration,
          party_name: pendingSaveTxn.party,
          mode: pendingSaveTxn.mode,
          direction: pendingSaveTxn.debit > 0 ? "debit" : "credit",
          busy_ledger: ledger,
          vtype: pendingSaveTxn.vtype,
        }),
      });
      if (mt !== "history_only") {
        const res = await apiJson("/api/party-accounts/add-rule", {
          method: "POST",
          body: JSON.stringify({ company, keyword: kw, account_name: ledger, match_type: mt, exclude_keyword: ex }),
        });
        state.companies = res.companies;
      }
      state.ledgerOverrides[String(pendingSaveTxn.txn_idx)] = ledger;
      el("saveMappingDialog").close();
      showSuccess("Mapping saved", `Approved "${ledger}" for ${company}.`);
      await runPreview();
    } catch (err) {
      showError(err.message);
    }
  });

  el("txnTableBody").addEventListener("click", async (e) => {
    const acceptBtn = e.target.closest(".txn-accept-btn");
    if (acceptBtn) {
      const idx = Number(acceptBtn.dataset.txnIdx);
      const t = (state.preview?.transactions || []).find((x) => x.txn_idx === idx);
      if (!t) return;
      state.ledgerOverrides[String(idx)] = t.suggested_ledger;
      await apiJson("/api/mappings/approve", {
        method: "POST",
        body: JSON.stringify({
          company: el("companySelect").value,
          orig_narration: t.original_narration,
          party_name: t.party,
          mode: t.mode,
          direction: t.debit > 0 ? "debit" : "credit",
          busy_ledger: t.suggested_ledger,
          vtype: t.vtype,
        }),
      }).catch(() => {});
      await runPreview();
      return;
    }
    const resetBtn = e.target.closest(".txn-reset-btn");
    if (resetBtn) {
      delete state.ledgerOverrides[String(resetBtn.dataset.txnIdx)];
      await runPreview();
      return;
    }
    const ruleBtn = e.target.closest(".txn-save-rule-btn");
    if (ruleBtn) {
      const idx = Number(ruleBtn.dataset.txnIdx);
      const t = (state.preview?.transactions || []).find((x) => x.txn_idx === idx);
      if (t) openSaveMappingModal(t);
      return;
    }
    const detailBtn = e.target.closest(".txn-detail-btn");
    if (detailBtn) {
      const idx = Number(detailBtn.dataset.txnIdx);
      const t = (state.preview?.transactions || []).find((x) => x.txn_idx === idx);
      if (!t) return;
      const altsHtml = (t.alternatives || []).length
        ? `<div><strong>Alternative Suggestions:</strong><ul>${t.alternatives
            .map((a) => `<li>${escapeHtml(a.ledger)} — ${a.score}% (${escapeHtml(a.reason)})</li>`)
            .join("")}</ul></div>`
        : "";
      el("txnDetailBody").innerHTML = `
        <div><strong>Date:</strong> ${escapeHtml(t.date)}</div>
        <div><strong>Mode:</strong> ${escapeHtml(t.mode)} | <strong>Ref:</strong> ${escapeHtml(t.instrument_no || "-")}</div>
        <div><strong>Extracted Party:</strong> ${escapeHtml(t.party)}</div>
        <div><strong>Original Bank Narration:</strong><br>${escapeHtml(t.original_narration)}</div>
        <div><strong>Cleaned Busy Narration:</strong><br>${escapeHtml(t.cleaned_narration)}</div>
        <div><strong>Suggestion:</strong> ${escapeHtml(t.suggested_ledger)} (${t.confidence_score || 0}% — ${escapeHtml(t.confidence_status || "")})</div>
        <div><strong>Layer &amp; Reason:</strong> ${escapeHtml(t.layer || "-")} · ${escapeHtml(t.reason)}</div>
        ${altsHtml}
      `;
      el("txnDetailDialog").showModal();
    }
  });
  el("closeTxnDetailBtn").addEventListener("click", () => el("txnDetailDialog").close());

  /* Export Preview & Export */
  document.querySelectorAll("[data-sheet]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeSheet = btn.dataset.sheet;
      renderExportPreview();
    });
  });
  el("previewTableBody").addEventListener("input", (e) => {
    const inp = e.target.closest(".preview-ledger-input");
    if (!inp) return;
    const idx = inp.dataset.txnIdx;
    const val = inp.value.trim();
    if (val) state.ledgerOverrides[String(idx)] = val;
    else delete state.ledgerOverrides[String(idx)];
    const co = el("companySelect").value;
    const masterSet = new Set((state.companies[co]?.account_masters || []).map((m) => String(m).trim()));
    const unknown = masterSet.size > 0 && Boolean(val && !masterSet.has(val));
    inp.classList.toggle("is-unknown", unknown);
  });
  el("exportBtn").addEventListener("click", () => {
    if (!state.fileB64) return showError("Upload a bank statement before exporting.");
    const p = state.preview;
    if (p && ((p.suspense_count || 0) > 0 || (p.failed_count || 0) > 0)) {
      const ok = window.confirm(
        `There are ${p.suspense_count || 0} Suspense and ${p.failed_count || 0} Failed transactions. Proceed with export?`
      );
      if (!ok) return;
    }
    if (el("confirmFormatCheck").checked) openFormatDialog(performExport);
    else performExport();
  });

  /* Reconciliation */
  el("reconLedgerFile").addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const r = new FileReader();
    r.onload = () => {
      const s = String(r.result || "");
      state.reconLedgerName = file.name;
      state.reconLedgerB64 = s.includes(",") ? s.slice(s.indexOf(",") + 1) : "";
      el("reconLedgerFileLabel").textContent = file.name;
    };
    r.readAsDataURL(file);
  });
  if (el("checkContinuityBtn")) {
    el("checkContinuityBtn").addEventListener("click", checkVaultContinuity);
  }
  if (el("reconSelectAllBtn")) {
    el("reconSelectAllBtn").addEventListener("click", () => {
      const checks = Array.from(document.querySelectorAll(".recon-stmt-check"));
      const allChecked = checks.length > 0 && checks.every((c) => c.checked);
      checks.forEach((c) => { c.checked = !allChecked; });
    });
  }
  el("runReconcileBtn").addEventListener("click", runReconciliation);
  document.querySelectorAll("[data-recon-tab]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeReconTab = btn.dataset.reconTab;
      renderReconciliation();
    });
  });
  el("reconTableBody").addEventListener("change", (e) => {
    if (e.target.name === "pickBank") state.selectedUnmatchedBank = Number(e.target.value);
    if (e.target.name === "pickBusy") state.selectedUnmatchedBusy = Number(e.target.value);
    el("manualPairBtn").hidden =
      state.selectedUnmatchedBank === null || state.selectedUnmatchedBusy === null;
  });
  el("manualPairBtn").addEventListener("click", () => {
    const r = state.reconciliation;
    if (!r) return;
    const bi = r.unmatched_bank.findIndex((x) => x.bank_idx === state.selectedUnmatchedBank);
    const li = r.unmatched_busy.findIndex((x) => x.busy_idx === state.selectedUnmatchedBusy);
    if (bi < 0 || li < 0) return;
    const b = r.unmatched_bank.splice(bi, 1)[0];
    const l = r.unmatched_busy.splice(li, 1)[0];
    r.exact_matches.push({
      bank_idx: b.bank_idx,
      busy_idx: l.busy_idx,
      bank_date: b.date,
      busy_date: l.date,
      bank_narration: b.narration,
      busy_particulars: l.particulars,
      vch_no: l.vch_no,
      bank_debit: b.debit,
      bank_credit: b.credit,
      busy_debit: l.debit,
      busy_credit: l.credit,
      reason: "Manual match",
    });
    r.summary.exact_count = r.exact_matches.length;
    r.summary.unmatched_bank_count = r.unmatched_bank.length;
    r.summary.unmatched_busy_count = r.unmatched_busy.length;
    state.selectedUnmatchedBank = null;
    state.selectedUnmatchedBusy = null;
    renderReconciliation();
  });
  el("exportReconBtn").addEventListener("click", async () => {
    if (!state.reconciliation) return;
    try {
      const res = await apiJson("/api/reconcile/export", {
        method: "POST",
        body: JSON.stringify({
          company: el("companySelect").value,
          reconciliation: state.reconciliation,
        }),
      });
      showSuccess("Reconciliation exported", res.filename, `<button type="button" class="btn btn--secondary btn--sm" data-open-file="${escapeHtml(res.filename)}">Open Excel</button>`);
    } catch (err) {
      showError(err.message);
    }
  });

  /* History & Backup */
  el("openExportsFolderBtn").addEventListener("click", () => {
    apiJson("/api/open-exports", { method: "POST" }).catch((err) => showError(err.message));
  });
  el("downloadBackupBtn").addEventListener("click", () => {
    const blob = new Blob(
      [JSON.stringify({ companies: state.companies, busy_format: state.busyFormat, name_aliases: state.nameAliases }, null, 2)],
      { type: "application/json" }
    );
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "busy21_statement_desk_backup.json";
    a.click();
  });

  /* Modals */
  el("openCompaniesBtn").addEventListener("click", openCompanyDialog);
  el("setupManageCompaniesBtn").addEventListener("click", openCompanyDialog);
  el("histManageCompaniesBtn").addEventListener("click", openCompanyDialog);
  el("closeCompanyModalBtn").addEventListener("click", () => el("companyDialog").close());
  el("modalCompanySelect").addEventListener("change", (e) => loadModalCompany(e.target.value));
  el("newCompanyBtn").addEventListener("click", () => {
    state.modalSelectedCompany = "";
    el("companyForm").reset();
    el("cmpSeriesInput").value = "Main";
    el("cmpSuspenseInput").value = "Suspense";
    el("cmpCashInput").value = "Cash";
    el("cmpFailedInput").value = "Failed Transactions";
    el("cmpChargesInput").value = "Bank Charges";
    el("cmpInterestInput").value = "Bank Interest";
    el("cmpCashBackInput").value = "Cash Back";
    el("cmpGstNatureInput").value = "Not Applicable";
    el("cmpCurrencyInput").value = "Rs.";
    el("cmpConvRateInput").value = "1";
    el("cmpMastersCount").textContent = "0 Busy Account Masters imported";
  });
  el("deleteCompanyBtn").addEventListener("click", async () => {
    if (!state.modalSelectedCompany || Object.keys(state.companies).length <= 1) {
      return showError("At least one company profile must remain.");
    }
    if (!window.confirm(`Delete company "${state.modalSelectedCompany}" and its settings?`)) {
      return;
    }
    const next = { ...state.companies };
    delete next[state.modalSelectedCompany];
    const res = await apiJson("/api/companies", { method: "POST", body: JSON.stringify({ companies: next }) });
    state.companies = res.companies;
    syncCompanyDropdown();
    el("companyDialog").close();
  });
  el("companyForm").addEventListener("submit", saveCompanyForm);
  el("importMastersBtn").addEventListener("click", importMastersForModalCompany);

  el("openFormatBtn").addEventListener("click", () => openFormatDialog(null));
  if (el("setupFormatBtn")) el("setupFormatBtn").addEventListener("click", () => openFormatDialog(null));
  el("histFormatBtn").addEventListener("click", () => openFormatDialog(null));
  el("closeFormatModalBtn").addEventListener("click", () => {
    state.formatConfirmCallback = null;
    el("formatDialog").close();
  });
  el("saveFormatBtn").addEventListener("click", saveFormatDialog);
  el("formatColumnsBody").addEventListener("click", (e) => {
    const up = e.target.closest("[data-fmt-up]");
    if (!up) return;
    const i = Number(up.dataset.fmtUp);
    if (i > 0) {
      const [item] = workingFormat.columns.splice(i, 1);
      workingFormat.columns.splice(i - 1, 0, item);
      renderFormatRows();
    }
  });

  el("openPartyAccountsBtn").addEventListener("click", openPartyAccountsDialog);
  if (el("paSearchInput")) el("paSearchInput").addEventListener("input", renderPartyAccountsRows);
  el("closePartyAccountsModalBtn").addEventListener("click", () => el("partyAccountsDialog").close());
  el("addPartyAccountRowBtn").addEventListener("click", () => {
    workingPartyAccounts.push({ keyword: "", account_name: "", category: "Creditor" });
    renderPartyAccountsRows();
  });
  el("partyAccountsRowsBody").addEventListener("click", (e) => {
    const del = e.target.closest("[data-pa-del]");
    if (del) {
      workingPartyAccounts.splice(Number(del.dataset.paDel), 1);
      renderPartyAccountsRows();
    }
  });
  el("savePartyAccountsBtn").addEventListener("click", savePartyAccountsDialog);

  el("openAliasesBtn").addEventListener("click", openAliasesDialog);
  el("closeAliasesModalBtn").addEventListener("click", () => el("aliasesDialog").close());
  el("addAliasRowBtn").addEventListener("click", () => {
    workingAliases.push({ key: "", name: "" });
    renderAliasesRows();
  });
  el("aliasesRowsBody").addEventListener("click", (e) => {
    const del = e.target.closest("[data-al-del]");
    if (del) {
      workingAliases.splice(Number(del.dataset.alDel), 1);
      renderAliasesRows();
    }
  });
  el("saveAliasesBtn").addEventListener("click", saveAliasesDialog);
}

async function init() {
  try {
    const savedTheme = localStorage.getItem("busy_desk_theme");
    if (savedTheme === "dark") {
      document.documentElement.setAttribute("data-theme", "dark");
    }
  } catch {
    // ignore
  }
  wireEvents();
  try {
    const data = await apiJson("/api/state");
    state.companies = data.companies || {};
    state.busyFormat = data.busy_format;
    state.nameAliases = data.name_aliases || {};
    state.partyAccounts = data.party_accounts || [];
    state.exportHistory = data.export_history || [];
    state.activityLog = data.activity_log || [];
    state.savedStatements = data.saved_statements || [];
    el("confirmFormatCheck").checked = state.busyFormat?.confirm_before_export !== false;
    syncCompanyDropdown();
    renderSavedStatements();
    setScreen("dashboard");
  } catch (err) {
    showError(`Unable to connect to local server: ${err.message}`);
  }
}

init();
