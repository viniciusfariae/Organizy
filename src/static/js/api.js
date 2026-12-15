/**
 * Cliente REST + Ponte PyWebView do Organizy (Contas do aparelho sem PIN + F11 tela cheia).
 */

class ApiError extends Error {
  constructor(message, status, code, data = null) {
    super(message);
    this.status = status;
    this.code = code;
    this.data = data;
  }
}

function getApiToken() {
  const meta = document.querySelector('meta[name="organizy-token"]');
  return meta ? meta.getAttribute("content") || "" : "";
}

async function apiRequest(url, options = {}) {
  const fetchOptions = {
    headers: {
      "Content-Type": "application/json",
      "X-Organizy-Token": getApiToken(),
      ...(options.headers || {}),
    },
    ...options,
  };
  const response = await fetch(url, fetchOptions);
  let data = null;
  try {
    data = await response.json();
  } catch {
    data = null;
  }

  if (!response.ok) {
    const msg = (data && data.error) || `Erro na requisição (${response.status})`;
    const code = (data && data.code) || "HTTP_ERROR";
    throw new ApiError(msg, response.status, code, data);
  }
  return data;
}

const API = {
  // Sessão e Contas Microsoft do aparelho (sem PIN)
  getSession(forceRefresh = false) {
    return apiRequest(forceRefresh ? "/api/session?refresh=1" : "/api/session");
  },
  detectAccounts() {
    return apiRequest("/api/accounts/detect");
  },
  openMicrosoftLogin() {
    return apiRequest("/api/accounts/open-microsoft-login", { method: "POST" });
  },
  connectAccount(email) {
    return apiRequest("/api/accounts/connect", {
      method: "POST",
      body: JSON.stringify({ email }),
    });
  },
  switchAccount(user_id) {
    return apiRequest("/api/accounts/switch", {
      method: "POST",
      body: JSON.stringify({ user_id }),
    });
  },
  removeAccount(user_id, delete_data = false, confirmation_text = "") {
    return apiRequest(`/api/accounts/${encodeURIComponent(user_id)}`, {
      method: "DELETE",
      body: JSON.stringify({ delete_data, confirmation_text }),
    });
  },
  signOut() {
    return apiRequest("/api/accounts/signout", { method: "POST" });
  },

  // Planilhas do usuário
  getSheets() {
    return apiRequest("/api/sheets");
  },
  createSheet(name, start_year, start_month) {
    return apiRequest("/api/sheets", {
      method: "POST",
      body: JSON.stringify({ name, start_year, start_month }),
    });
  },
  selectSheet(sheetId) {
    return apiRequest(`/api/sheets/${encodeURIComponent(sheetId)}/select`, {
      method: "POST",
    });
  },
  deleteSheet(sheetId) {
    return apiRequest(`/api/sheets/${encodeURIComponent(sheetId)}`, {
      method: "DELETE",
    });
  },

  // Bootstrap e Dashboards
  bootstrap() {
    return apiRequest("/api/bootstrap");
  },
  getMonthlyDashboard(year, month, card = "Todos") {
    const qs = new URLSearchParams({ year, month, card });
    return apiRequest(`/api/dashboard/monthly?${qs.toString()}`);
  },
  getAnnualDashboard(year, card = "Todos") {
    const qs = new URLSearchParams({ year, card });
    return apiRequest(`/api/dashboard/annual?${qs.toString()}`);
  },

  // Anos da planilha ativa
  getYears() {
    return apiRequest("/api/years");
  },
  addNextYear() {
    return apiRequest("/api/years/add-next", { method: "POST" });
  },
  addSpecificYear(year) {
    return apiRequest("/api/years", {
      method: "POST",
      body: JSON.stringify({ year }),
    });
  },
  removeYear(year) {
    return apiRequest(`/api/years/${year}`, { method: "DELETE" });
  },

  // Sincronização, Lançamentos, Categorias, Cartões e Configurações
  syncExcelFile(excel_file_path) {
    return apiRequest("/api/database/sync-excel", {
      method: "POST",
      body: JSON.stringify({ excel_file_path }),
    });
  },
  createTransaction(payload) {
    return apiRequest("/api/transactions", {
      method: "POST",
      body: JSON.stringify(payload),
    });
  },
  updateTransaction(id, payload) {
    return apiRequest(`/api/transactions/${id}`, {
      method: "PUT",
      body: JSON.stringify(payload),
    });
  },
  toggleTransactionStatus(id) {
    return apiRequest(`/api/transactions/${id}/toggle-status`, {
      method: "PATCH",
    });
  },
  deleteTransaction(id, scope = "single") {
    const qs = new URLSearchParams({ scope });
    return apiRequest(`/api/transactions/${id}?${qs.toString()}`, {
      method: "DELETE",
    });
  },
  // Movimentações entre bancos e dinheiro físico
  getTransfers() {
    return apiRequest("/api/transfers");
  },
  createTransfer(payload) {
    return apiRequest("/api/transfers", {
      method: "POST",
      body: JSON.stringify(payload),
    });
  },
  deleteTransfer(id) {
    return apiRequest(`/api/transfers/${id}`, {
      method: "DELETE",
    });
  },
  // Custos e Receitas Fixas Mensais
  getRecurring() {
    return apiRequest("/api/recurring");
  },
  createRecurring(payload) {
    return apiRequest("/api/recurring", {
      method: "POST",
      body: JSON.stringify(payload),
    });
  },
  updateRecurring(id, payload) {
    return apiRequest(`/api/recurring/${id}`, {
      method: "PUT",
      body: JSON.stringify(payload),
    });
  },
  toggleRecurring(id, ref_year = null, ref_month = null) {
    return apiRequest(`/api/recurring/${id}/toggle`, {
      method: "PATCH",
      body: JSON.stringify({ ref_year, ref_month }),
    });
  },
  deleteRecurring(id, tx_scope = "future", ref_year = null, ref_month = null) {
    const params = { tx_scope };
    if (ref_year) params.ref_year = ref_year;
    if (ref_month) params.ref_month = ref_month;
    const qs = new URLSearchParams(params);
    return apiRequest(`/api/recurring/${id}?${qs.toString()}`, {
      method: "DELETE",
    });
  },
  addCategory(categoria, tipo) {
    return apiRequest("/api/categories", {
      method: "POST",
      body: JSON.stringify({ categoria, tipo }),
    });
  },
  addBank(name, closing_day = null) {
    return apiRequest("/api/banks", {
      method: "POST",
      body: JSON.stringify({ name, closing_day }),
    });
  },
  updateBankClosingDay(bankName, closing_day) {
    return apiRequest(`/api/banks/${encodeURIComponent(bankName)}/closing-day`, {
      method: "PUT",
      body: JSON.stringify({ closing_day }),
    });
  },
  updateBank(oldName, name, closing_day) {
    return apiRequest(`/api/banks/${encodeURIComponent(oldName)}`, {
      method: "PUT",
      body: JSON.stringify({ name, closing_day }),
    });
  },
  getBankUsage(bankName) {
    return apiRequest(`/api/banks/${encodeURIComponent(bankName)}/usage`);
  },
  deleteBank(bankName) {
    return apiRequest(`/api/banks/${encodeURIComponent(bankName)}`, {
      method: "DELETE",
    });
  },
  updateConfig(payload) {
    return apiRequest("/api/config", {
      method: "PUT",
      body: JSON.stringify(payload),
    });
  },
  openSystemPath(kind) {
    return apiRequest("/api/system/open-path", {
      method: "POST",
      body: JSON.stringify({ kind }),
    });
  },
  restoreBackup(filename) {
    return apiRequest("/api/backups/restore", {
      method: "POST",
      body: JSON.stringify({ filename }),
    });
  },
  resolveExcelLock(force_kill = true) {
    return apiRequest("/api/system/resolve-excel-lock", {
      method: "POST",
      body: JSON.stringify({ force_kill }),
    });
  },
  async selectNativeFolder(initialDir = "") {
    if (window.pywebview && window.pywebview.api && window.pywebview.api.select_folder) {
      return await window.pywebview.api.select_folder(initialDir || "");
    }
    return null;
  },
  async selectNativeExcelFile(initialDir = "") {
    if (window.pywebview && window.pywebview.api && window.pywebview.api.select_excel_file) {
      return await window.pywebview.api.select_excel_file(initialDir || "");
    }
    return null;
  },
  async toggleFullscreen() {
    if (window.pywebview && window.pywebview.api && window.pywebview.api.toggle_fullscreen) {
      return await window.pywebview.api.toggle_fullscreen();
    }
    if (!document.fullscreenElement) {
      await document.documentElement.requestFullscreen().catch(() => {});
    } else {
      await document.exitFullscreen().catch(() => {});
    }
    return true;
  },
};
