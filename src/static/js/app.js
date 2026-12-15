/**
 * Controlador principal do Organizy:
 * - Painel de entrada (pula automaticamente quando já conectado)
 * - Contas Microsoft estritamente conectadas no OneDrive deste aparelho (sem PIN)
 * - Remoção de conta em 2 modos (preservando OneDrive OU apagando tudo com "confirmar")
 * - Tecla F11 para entrar/sair do modo tela cheia
 * - Multiplanilhas (máx. 25 chars sem especiais), Configurar Anos e Dashboard otimizado.
 */

(() => {
  const MONTHS_PT = [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
  ];
  const MONTHS_ABBR = [
    "Jan", "Fev", "Mar", "Abr", "Mai", "Jun",
    "Jul", "Ago", "Set", "Out", "Nov", "Dez",
  ];

  const ADD_NEXT_YEAR_VALUE = "__ADD_NEXT_YEAR__";
  const CONFIG_YEARS_VALUE = "__CONFIG_YEARS__";
  const DRAFT_STORAGE_PREFIX = "organizy_tx_draft_v3";
  const LEGACY_DRAFT_KEY = "organizy_tx_draft_v2";
  const SHEET_NAME_REGEX = /^[A-Za-zÀ-ÖØ-öø-ÿ0-9 _-]+$/;

  const BRL = new Intl.NumberFormat("pt-BR", {
    style: "currency",
    currency: "BRL",
  });

  const _initNow = new Date();
  const _initYear = Math.min(2150, Math.max(1990, _initNow.getFullYear()));
  const _initMonth = _initNow.getMonth() + 1;

  const state = {
    session: null,
    serverDate: null,
    activeAccount: null,
    accounts: [],
    availableDeviceToAdd: [],
    sheets: [],
    activeSheet: null,

    activeView: "dashboard", // "dashboard" | "recurring"
    mode: "monthly",
    year: _initYear,
    month: _initMonth,
    startYear: _initYear,
    startMonth: _initMonth,
    availableYears: [_initYear],
    yearsSummary: [],

    cardFilter: "Todos",
    config: null,
    categories: [],
    banks: ["Bradesco", "Nubank"],
    cardClosingDays: {},
    dashboard: null,
    recurringData: null,
    recurringFilter: "Todos",

    editingTx: null,
    deletingTx: null,
    editingRecurring: null,
    deletingRecurring: null,
    editingBankName: null,
    deletingBankName: null,
    removingYear: null,
    removingAccount: null,
    deletingSheet: null,
    restoringBackup: null,
    pendingRetryAction: null,
    quickAddKind: null,
    quickAddContext: "tx",
    initializedSheetId: null,
    busyLocks: new Set(),
  };

  // ------------------------- Utilitários -------------------------
  function fmtBRL(v) {
    return BRL.format(Number(v || 0));
  }

  function fmtPct(v) {
    if (v === null || v === undefined || Number.isNaN(Number(v))) return "—";
    const num = Number(v);
    const sign = num > 0 ? "+" : "";
    return `${sign}${num.toFixed(1)}%`;
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function debounce(fn, delay = 120) {
    let timer = null;
    return (...args) => {
      clearTimeout(timer);
      timer = setTimeout(() => fn(...args), delay);
    };
  }

  async function runWithBusy(lockKey, btnOrId, fn) {
    if (state.busyLocks.has(lockKey)) return;
    state.busyLocks.add(lockKey);
    const btn = typeof btnOrId === "string" ? document.getElementById(btnOrId) : btnOrId;
    const prevDisabled = btn ? btn.disabled : false;
    if (btn) btn.disabled = true;
    try {
      return await fn();
    } finally {
      state.busyLocks.delete(lockKey);
      if (btn && !prevDisabled) btn.disabled = false;
    }
  }

  function getCurrentAppDate() {
    if (state.serverDate && state.serverDate.year && state.serverDate.month) {
      const y = Math.min(2150, Math.max(1990, Number(state.serverDate.year)));
      const m = Math.min(12, Math.max(1, Number(state.serverDate.month)));
      return {
        year: y,
        month: m,
        monthName: MONTHS_PT[m - 1],
        label: `${MONTHS_PT[m - 1]} / ${y}`,
      };
    }
    const now = new Date();
    const y = Math.min(2150, Math.max(1990, now.getFullYear()));
    const m = now.getMonth() + 1;
    return {
      year: y,
      month: m,
      monthName: MONTHS_PT[m - 1],
      label: `${MONTHS_PT[m - 1]} / ${y}`,
    };
  }

  function resetClientSessionState() {
    const cur = getCurrentAppDate();
    state.activeView = "dashboard";
    state.activeAccount = null;
    state.sheets = [];
    state.activeSheet = null;
    state.dashboard = null;
    state.recurringData = null;
    state.recurringFilter = "Todos";
    state.categories = [];
    state.editingBankName = null;
    state.deletingBankName = null;
    state.initializedSheetId = null;
    state.cardFilter = "Todos";
    state.year = cur.year;
    state.month = cur.month;
    state.startYear = cur.year;
    state.startMonth = cur.month;
    state.availableYears = [cur.year];
    if (typeof ChartManager !== "undefined" && ChartManager.destroyAll) {
      ChartManager.destroyAll();
    }
  }

  function getInitials(nameOrEmail) {
    const text = String(nameOrEmail || "U").trim();
    const parts = text.split(/\s+/).filter(Boolean);
    if (parts.length >= 2) return (parts[0][0] + parts[1][0]).toUpperCase();
    return text.slice(0, 2).toUpperCase();
  }

  function showToast(message, type = "info") {
    const container = document.getElementById("toast-container");
    const div = document.createElement("div");
    div.className = `toast toast-${type}`;
    div.textContent = message;
    container.appendChild(div);
    setTimeout(() => {
      div.style.opacity = "0";
      div.style.transition = "opacity 0.25s ease";
      setTimeout(() => div.remove(), 260);
    }, 4200);
  }

  function handleError(err, retryAction = null) {
    if (err && err.code === "EXCEL_LOCKED") {
      state.pendingRetryAction = typeof retryAction === "function" ? retryAction : null;
      document.getElementById("excel-locked-message").textContent = err.message;
      const excelRunning = err.data && typeof err.data.excel_running === "boolean"
        ? err.data.excel_running
        : true;
      const hintEl = document.getElementById("excel-locked-hint");
      const resolveBtn = document.getElementById("btn-resolve-excel-lock");
      const retryOnlyBtn = document.getElementById("btn-retry-only-lock");

      if (excelRunning) {
        hintEl.textContent =
          "Detectamos o Microsoft Excel aberto. O Organizy pode fechar a planilha no Excel (ou encerrar a tarefa travada do Excel) e repetir automaticamente sua operação.";
        resolveBtn.textContent = "🛠️ Fechar Excel e Tentar Novamente";
        retryOnlyBtn.textContent = "🔄 Apenas Tentar Novamente";
      } else {
        hintEl.textContent =
          "O OneDrive ou outro processo do Windows estava sincronizando esta pasta. Clique em Tentar Novamente ou use Forçar Liberação para concluir automaticamente.";
        resolveBtn.textContent = "🛠️ Liberar Arquivos e Tentar Novamente";
        retryOnlyBtn.textContent = "🔄 Aguardar e Tentar Novamente";
      }

      openModal("modal-excel-locked");
      return;
    }
    showToast((err && err.message) || "Ocorreu um erro inesperado.", "error");
  }

  async function executeResolveAndRetry(closeExcel) {
    const resolveBtn = document.getElementById("btn-resolve-excel-lock");
    const retryBtn = document.getElementById("btn-retry-only-lock");
    const actionToRetry = state.pendingRetryAction;

    resolveBtn.disabled = true;
    retryBtn.disabled = true;
    try {
      if (closeExcel) {
        const res = await API.resolveExcelLock(true);
        showToast(res.message || "Bloqueio resolvido!", "info");
      } else {
        await new Promise((r) => setTimeout(r, 700));
      }
      closeModal("modal-excel-locked");
      state.pendingRetryAction = null;
      if (actionToRetry) {
        await actionToRetry();
      }
    } catch (err) {
      handleError(err, actionToRetry);
    } finally {
      resolveBtn.disabled = false;
      retryBtn.disabled = false;
    }
  }

  function openModal(id) {
    document.getElementById(id).classList.remove("hidden");
  }

  function closeModal(id) {
    document.getElementById(id).classList.add("hidden");
  }

  function setSignedValue(elId, value) {
    const el = document.getElementById(elId);
    const num = Number(value || 0);
    el.textContent = fmtBRL(num);
    el.classList.remove("val-positive", "val-negative", "val-neutral");
    if (num > 0.005) el.classList.add("val-positive");
    else if (num < -0.005) el.classList.add("val-negative");
    else el.classList.add("val-neutral");
  }

  function showScreen(screenName) {
    document.getElementById("welcome-screen").classList.toggle("hidden", screenName !== "welcome");
    document.getElementById("account-setup-screen").classList.toggle("hidden", screenName !== "setup");
    document.getElementById("app-shell").classList.toggle("hidden", screenName !== "app");
  }

  // ------------------------- Fluxo de Inicialização & Contas do Aparelho -------------------------
  async function bootApplication() {
    try {
      const session = await API.getSession();
      state.session = session;
      if (session.current_date) state.serverDate = session.current_date;
      state.activeAccount = session.active_account;
      state.accounts = session.accounts || [];
      state.availableDeviceToAdd = session.available_device_accounts_to_add || [];

      if (session.skip_welcome && session.is_authenticated) {
        showScreen("app");
        await enterAuthenticatedApp();
      } else {
        showScreen("welcome");
      }
    } catch (err) {
      handleError(err);
    }
  }

  async function openAccountSetupScreen(forceRefresh = false) {
    showScreen("setup");
    try {
      const session = await API.getSession(Boolean(forceRefresh));
      state.session = session;
      state.accounts = session.accounts || [];
      state.availableDeviceToAdd = session.available_device_accounts_to_add || [];
      renderAccountSetup(session.microsoft_env);
    } catch (err) {
      handleError(err);
    }
  }

  function renderAccountSetup(msEnv) {
    const excelBar = document.getElementById("ms-excel-status");
    if (msEnv && msEnv.excel_installed) {
      excelBar.textContent = "✅ Microsoft Excel detectado — banco de dados Excel pronto para uso.";
    } else {
      excelBar.textContent = "ℹ️ Banco de dados Excel integrado pronto (compatível com Microsoft Excel e Power BI).";
    }

    const detectedBox = document.getElementById("ms-detected-box");
    const listBox = document.getElementById("ms-device-list-box");
    const listEl = document.getElementById("ms-device-accounts-list");
    const noneWarn = document.getElementById("ms-none-warning");
    const backBtn = document.getElementById("btn-back-to-detected");

    const detected = (msEnv && msEnv.detected_accounts) || [];
    const primary = msEnv && msEnv.primary_account;

    if (primary) {
      detectedBox.classList.remove("hidden");
      listBox.classList.add("hidden");
      backBtn.classList.remove("hidden");

      document.getElementById("ms-detected-avatar").textContent = getInitials(primary.display_name || primary.email);
      document.getElementById("ms-detected-name").textContent = primary.display_name || primary.email;
      document.getElementById("ms-detected-email").textContent = primary.email;
      document.getElementById("ms-detected-source").textContent =
        `${primary.source || "OneDrive"} • ${primary.onedrive_root}`;
    } else {
      detectedBox.classList.add("hidden");
      listBox.classList.remove("hidden");
      backBtn.classList.add("hidden");
    }

    if (detected.length > 0) {
      noneWarn.classList.add("hidden");
      listEl.innerHTML = detected
        .map(
          (acc) => `
          <div class="linked-account-row">
            <div class="detected-info">
              <div class="avatar-circle sm">${escapeHtml(getInitials(acc.display_name || acc.email))}</div>
              <div>
                <strong>${escapeHtml(acc.display_name)}</strong>
                <div class="text-muted">${escapeHtml(acc.email)}</div>
                <small class="field-hint">☁️ ${escapeHtml(acc.onedrive_root)}</small>
              </div>
            </div>
            <button type="button" class="btn btn-gold btn-sm" data-connect-device-email="${escapeHtml(acc.email)}">
              Entrar
            </button>
          </div>
        `
        )
        .join("");

      listEl.querySelectorAll("[data-connect-device-email]").forEach((btn) => {
        btn.addEventListener("click", () => handleConnectDeviceEmail(btn.dataset.connectDeviceEmail));
      });
    } else {
      listEl.innerHTML = "";
      noneWarn.classList.remove("hidden");
    }
  }

  async function handleConnectDeviceEmail(email) {
    try {
      clearTxDraft();
      const res = await API.connectAccount(email);
      await afterAccountAuthenticated(res);
    } catch (err) {
      handleError(err);
    }
  }

  async function afterAccountAuthenticated(sessionRes) {
    state.session = sessionRes;
    if (sessionRes.current_date) state.serverDate = sessionRes.current_date;
    state.activeAccount = sessionRes.active_account;
    state.accounts = sessionRes.accounts || [];
    state.availableDeviceToAdd = sessionRes.available_device_accounts_to_add || [];
    state.initializedSheetId = null;

    if (sessionRes.pulled_from_onedrive > 0) {
      showToast(
        `${sessionRes.pulled_from_onedrive} planilha(s) recuperada(s) automaticamente do seu OneDrive!`,
        "success"
      );
    }

    showScreen("app");
    await enterAuthenticatedApp();
  }

  async function enterAuthenticatedApp() {
    await loadBootstrap();
    if (state.sheets.length === 0) {
      openNewSheetModal(true);
    } else {
      await loadDashboard();
    }
  }

  // ------------------------- Criação da 1ª Planilha / Nova Planilha -------------------------
  function validateSheetNameLive() {
    const input = document.getElementById("new-sheet-name");
    const counter = document.getElementById("sheet-name-counter");
    const msg = document.getElementById("sheet-name-validation");
    const submitBtn = document.getElementById("btn-submit-new-sheet");

    const val = input.value;
    const trimmed = val.trim();
    counter.textContent = `${val.length} / 25`;
    counter.classList.toggle("limit", val.length >= 22);

    if (!trimmed) {
      msg.textContent = "Máximo 25 caracteres. Apenas letras, números, espaços, hífen (-) e underline (_).";
      msg.classList.remove("field-error-text");
      submitBtn.disabled = false;
      return true;
    }

    if (val.length > 25) {
      msg.textContent = "Limite máximo de 25 caracteres atingido.";
      msg.classList.add("field-error-text");
      submitBtn.disabled = true;
      return false;
    }

    if (!SHEET_NAME_REGEX.test(trimmed)) {
      msg.textContent = "Caractere especial não permitido! Use apenas letras, números, espaços, '-' ou '_'.";
      msg.classList.add("field-error-text");
      submitBtn.disabled = true;
      return false;
    }

    msg.textContent = `Arquivo que será criado: "${trimmed}.xlsx"`;
    msg.classList.remove("field-error-text");
    submitBtn.disabled = false;
    return true;
  }

  function openNewSheetModal(forcedFirst = false) {
    const cur = getCurrentAppDate();
    const curMonth = String(cur.month);
    const curYear = String(cur.year);

    document.getElementById("modal-new-sheet-title").textContent = forcedFirst
      ? "📑 Configure sua Primeira Planilha no Organizy"
      : "📑 Criar Nova Planilha";
    const nameInput = document.getElementById("new-sheet-name");
    nameInput.value = "";
    nameInput.placeholder = `Ex.: Gastos Pessoais ${curYear}`;
    document.getElementById("new-sheet-start-month").value = curMonth;
    document.getElementById("new-sheet-start-year").value = curYear;

    const dateHintEl = document.getElementById("new-sheet-date-hint");
    if (dateHintEl) {
      dateHintEl.textContent = forcedFirst
        ? `📅 Data de abertura do aplicativo: ${cur.label} — indicada automaticamente como mês e ano iniciais (você pode ajustar se preferir).`
        : `📅 Data atual detectada: ${cur.label} — preenchida automaticamente como sugestão de início.`;
    }

    document.getElementById("btn-close-new-sheet").classList.toggle("hidden", forcedFirst);
    document.getElementById("btn-cancel-new-sheet").classList.toggle("hidden", forcedFirst);
    document.getElementById("btn-first-sheet-import").classList.toggle("hidden", !forcedFirst);

    validateSheetNameLive();
    openModal("modal-new-sheet");
    setTimeout(() => nameInput.focus(), 60);
  }

  async function handleCreateSheetSubmit(e) {
    e.preventDefault();
    if (!validateSheetNameLive()) return;

    const name = document.getElementById("new-sheet-name").value.trim();
    const startMonth = Number(document.getElementById("new-sheet-start-month").value);
    const startYear = Number(document.getElementById("new-sheet-start-year").value);

    await runWithBusy("create-sheet", "btn-submit-new-sheet", async () => {
      try {
        const res = await API.createSheet(name, startYear, startMonth);
        closeModal("modal-new-sheet");
        state.initializedSheetId = null;
        await refreshAll();
        showToast(
          res.onedrive_synced
            ? `Planilha "${res.sheet.name}" criada e sincronizada no seu OneDrive!`
            : `Planilha "${res.sheet.name}" criada com sucesso!`,
          "success"
        );
      } catch (err) {
        handleError(err, () => handleCreateSheetSubmit({ preventDefault() {} }));
      }
    });
  }

  // ------------------------- Seletor de Planilhas (Topo Direito) -------------------------
  function renderSheetSwitcher() {
    const label = document.getElementById("active-sheet-label");
    const listEl = document.getElementById("sheet-dropdown-list");

    label.textContent = state.activeSheet ? state.activeSheet.name : "Sem planilha";

    if (!state.sheets.length) {
      listEl.innerHTML = `<div class="empty-hint">Nenhuma planilha criada ainda.</div>`;
      return;
    }

    const canDelete = state.sheets.length > 1;
    listEl.innerHTML = state.sheets
      .map((s) => {
        const isActive = state.activeSheet && s.sheet_id === state.activeSheet.sheet_id;
        return `
        <div class="sheet-item-row ${isActive ? "active" : ""}">
          <button type="button" class="sheet-item-btn ${isActive ? "active" : ""}" data-select-sheet="${escapeHtml(s.sheet_id)}">
            <div>
              <div>${isActive ? "✓ " : ""}${escapeHtml(s.name)}</div>
              <div class="sheet-item-meta">Início: ${MONTHS_ABBR[s.start_month - 1]}/${s.start_year} • ${s.years.length} ano(s)</div>
            </div>
          </button>
          ${
            canDelete
              ? `<button type="button" class="sheet-del-btn" data-delete-sheet="${escapeHtml(s.sheet_id)}" title="Excluir planilha">🗑️</button>`
              : ""
          }
        </div>
      `;
      })
      .join("");

    listEl.querySelectorAll("[data-select-sheet]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const sid = btn.dataset.selectSheet;
        document.getElementById("sheet-dropdown").classList.add("hidden");
        if (state.activeSheet && sid === state.activeSheet.sheet_id) return;
        try {
          await API.selectSheet(sid);
          state.initializedSheetId = null;
          await refreshAll();
          showToast(`Planilha alterada para "${state.activeSheet.name}".`, "info");
        } catch (err) {
          handleError(err);
        }
      });
    });

    listEl.querySelectorAll("[data-delete-sheet]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        const target = state.sheets.find((s) => s.sheet_id === btn.dataset.deleteSheet);
        if (!target) return;
        document.getElementById("sheet-dropdown").classList.add("hidden");
        state.deletingSheet = target;
        document.getElementById("delete-sheet-warning-text").innerHTML =
          `Deseja realmente excluir a planilha <strong>${escapeHtml(target.name)}</strong> (${escapeHtml(target.filename)}) da sua conta?`;
        openModal("modal-confirm-delete-sheet");
      });
    });
  }

  async function handleConfirmDeleteSheet() {
    if (!state.deletingSheet) return;
    const target = state.deletingSheet;
    await runWithBusy("delete-sheet", "btn-confirm-delete-sheet", async () => {
      try {
        const res = await API.deleteSheet(target.sheet_id);
        state.deletingSheet = null;
        closeModal("modal-confirm-delete-sheet");
        state.initializedSheetId = null;
        await refreshAll();
        showToast(
          `Planilha "${res.deleted_sheet.name}" excluída. Planilha ativa: "${res.active_sheet.name}".`,
          "info"
        );
      } catch (err) {
        handleError(err, () => handleConfirmDeleteSheet());
      }
    });
  }

  // ------------------------- Contas Vinculadas (Sem PIN) & Remoção em 2 Modos -------------------------
  function renderSidebarAccount() {
    const acc = state.activeAccount;
    if (!acc) return;
    document.getElementById("sidebar-account-avatar").textContent = getInitials(acc.display_name || acc.email);
    document.getElementById("sidebar-account-name").textContent = acc.display_name || acc.email;
    document.getElementById("sidebar-account-email").textContent = acc.email;
  }

  function renderLinkedAccountsModal() {
    const listEl = document.getElementById("linked-accounts-list");
    listEl.innerHTML = state.accounts
      .map((acc) => {
        const isActive = acc.is_active;
        return `
        <div class="linked-account-row ${isActive ? "active-acc" : ""}">
          <div class="detected-info">
            <div class="avatar-circle sm">${escapeHtml(getInitials(acc.display_name || acc.email))}</div>
            <div>
              <strong>${escapeHtml(acc.display_name)} ${isActive ? '<span class="badge badge-income">Ativa</span>' : ""}</strong>
              <div class="text-muted">${escapeHtml(acc.email)}</div>
              <small class="field-hint">☁️ ${escapeHtml(acc.onedrive_organizy_dir || acc.onedrive_root || "")}</small>
            </div>
          </div>
          <div class="account-row-actions">
            ${!isActive ? `<button type="button" class="btn btn-primary btn-sm" data-switch-acc="${escapeHtml(acc.user_id)}">Trocar</button>` : ""}
            <button type="button" class="btn btn-ghost btn-sm" data-remove-acc="${escapeHtml(acc.user_id)}" title="Remover conta">Remover</button>
          </div>
        </div>
      `;
      })
      .join("");

    listEl.querySelectorAll("[data-switch-acc]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        try {
          clearTxDraft();
          const res = await API.switchAccount(btn.dataset.switchAcc);
          closeModal("modal-accounts");
          showToast(`Conta alternada para ${res.active_account.email}.`, "success");
          await afterAccountAuthenticated(res);
        } catch (err) {
          handleError(err);
        }
      });
    });

    listEl.querySelectorAll("[data-remove-acc]").forEach((btn) => {
      const acc = state.accounts.find((a) => a.user_id === btn.dataset.removeAcc);
      if (acc) btn.addEventListener("click", () => openRemoveAccountModal(acc));
    });

    // Renderiza outras contas conectadas no OneDrive deste aparelho disponíveis para adicionar
    const availEl = document.getElementById("available-device-accounts-list");
    const noOtherMsg = document.getElementById("no-other-device-account-msg");
    const avail = state.availableDeviceToAdd || [];
    if (avail.length > 0) {
      noOtherMsg.classList.add("hidden");
      availEl.innerHTML = avail
        .map(
          (dacc) => `
          <div class="linked-account-row">
            <div class="detected-info">
              <div class="avatar-circle sm">${escapeHtml(getInitials(dacc.display_name || dacc.email))}</div>
              <div>
                <strong>${escapeHtml(dacc.display_name)}</strong>
                <div class="text-muted">${escapeHtml(dacc.email)}</div>
                <small class="field-hint">☁️ ${escapeHtml(dacc.onedrive_root)}</small>
              </div>
            </div>
            <button type="button" class="btn btn-gold btn-sm" data-add-device-email="${escapeHtml(dacc.email)}">
              Vincular e Entrar
            </button>
          </div>
        `
        )
        .join("");

      availEl.querySelectorAll("[data-add-device-email]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          try {
            clearTxDraft();
            const res = await API.connectAccount(btn.dataset.addDeviceEmail);
            closeModal("modal-accounts");
            showToast(`Conta "${res.connected_account.email}" vinculada e ativada!`, "success");
            await afterAccountAuthenticated(res);
          } catch (err) {
            handleError(err);
          }
        });
      });
    } else {
      availEl.innerHTML = "";
      noOtherMsg.classList.remove("hidden");
    }
  }

  async function openAccountsModal(keepAddSectionOpen = false, forceRefresh = false) {
    try {
      const session = await API.getSession(Boolean(forceRefresh));
      state.accounts = session.accounts || [];
      state.activeAccount = session.active_account;
      state.availableDeviceToAdd = session.available_device_accounts_to_add || [];
      document.getElementById("add-another-account-section").classList.toggle("hidden", !keepAddSectionOpen);
      renderLinkedAccountsModal();
      openModal("modal-accounts");
    } catch (err) {
      handleError(err);
    }
  }

  // Modal de Remoção de Conta (2 opções + digitar "confirmar")
  function syncRemoveAccountModalUI() {
    const modeEl = document.querySelector('input[name="remove-account-mode"]:checked');
    const isDeleteAll = modeEl && modeEl.value === "account_and_data";

    document.getElementById("remove-only-info").classList.toggle("hidden", isDeleteAll);
    document.getElementById("remove-all-confirm-box").classList.toggle("hidden", !isDeleteAll);

    const confirmBtn = document.getElementById("btn-confirm-remove-account");
    const confirmInput = document.getElementById("remove-account-confirm-input");

    if (isDeleteAll) {
      confirmBtn.textContent = "Remover e apagar dados vinculados";
      confirmBtn.disabled = confirmInput.value.trim().toLowerCase() !== "confirmar";
    } else {
      confirmBtn.textContent = "Somente remover conta";
      confirmBtn.disabled = false;
    }
  }

  function openRemoveAccountModal(acc) {
    state.removingAccount = acc;
    document.getElementById("remove-account-summary").innerHTML =
      `Como deseja remover a conta <strong>${escapeHtml(acc.display_name)}</strong> (${escapeHtml(acc.email)})?`;
    const onlyRadio = document.querySelector('input[name="remove-account-mode"][value="account_only"]');
    if (onlyRadio) onlyRadio.checked = true;
    document.getElementById("remove-account-confirm-input").value = "";
    syncRemoveAccountModalUI();
    openModal("modal-remove-account");
  }

  async function handleConfirmRemoveAccount() {
    if (!state.removingAccount) return;
    const removingAcc = state.removingAccount;
    const modeEl = document.querySelector('input[name="remove-account-mode"]:checked');
    const deleteData = Boolean(modeEl && modeEl.value === "account_and_data");
    const confirmText = document.getElementById("remove-account-confirm-input").value.trim();

    await runWithBusy("remove-account", "btn-confirm-remove-account", async () => {
      try {
        const res = await API.removeAccount(removingAcc.user_id, deleteData, confirmText);
        clearTxDraftForUser(removingAcc.user_id);
        state.removingAccount = null;
        closeModal("modal-remove-account");

        const baseRemovalMsg = deleteData
          ? `Conta ${res.removed_email} e todos os dados vinculados foram apagados.`
          : `Conta ${res.removed_email} removida do app (planilhas e backups preservados no OneDrive).`;

        if (!res.active_user_id) {
          showToast(baseRemovalMsg, deleteData ? "info" : "success");
          closeModal("modal-accounts");
          resetClientSessionState();
          state.accounts = res.session.accounts || [];
          state.availableDeviceToAdd = res.session.available_device_accounts_to_add || [];
          showScreen("welcome");
        } else if (res.switched_active && res.session && res.session.active_account) {
          const promotedEmail = res.session.active_account.email;
          showToast(
            `${baseRemovalMsg} A conta ${promotedEmail} agora é a conta principal ativada!`,
            "success"
          );
          closeModal("modal-accounts");
          res.session.pulled_from_onedrive = res.pulled_from_onedrive || 0;
          await afterAccountAuthenticated(res.session);
        } else {
          showToast(baseRemovalMsg, deleteData ? "info" : "success");
          state.activeAccount = res.session.active_account || state.activeAccount;
          state.accounts = res.session.accounts || [];
          state.availableDeviceToAdd = res.session.available_device_accounts_to_add || [];
          renderSidebarAccount();
          renderLinkedAccountsModal();
        }
      } catch (err) {
        handleError(err, () => handleConfirmRemoveAccount());
      }
    });
  }

  // ------------------------- Configurar Anos da Planilha -------------------------
  function renderYearsConfigModal() {
    const listEl = document.getElementById("years-config-list");
    const summary = state.yearsSummary || [];
    const canRemove = summary.length > 1;

    listEl.innerHTML = summary
      .map((item) => {
        const isCurrent = item.year === state.year;
        return `
        <div class="year-config-row ${isCurrent ? "active-year" : ""}">
          <div class="year-row-left">
            <strong style="font-size: 16px;">${item.year}</strong>
            ${isCurrent ? '<span class="badge badge-income">Atual</span>' : ""}
            <span class="field-hint">${item.transactions_count} lançamento(s)</span>
          </div>
          <div class="year-row-actions">
            <button type="button" class="btn btn-secondary btn-sm" data-select-year-btn="${item.year}">
              Selecionar
            </button>
            <button
              type="button"
              class="btn btn-danger btn-sm"
              data-remove-year-btn="${item.year}"
              data-remove-year-count="${item.transactions_count}"
              ${!canRemove ? 'disabled title="A planilha precisa manter pelo menos 1 ano"' : ""}
            >
              🗑️ Remover
            </button>
          </div>
        </div>
      `;
      })
      .join("");

    listEl.querySelectorAll("[data-select-year-btn]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const y = Number(btn.dataset.selectYearBtn);
        state.year = y;
        if (state.year === state.startYear && state.month < state.startMonth) {
          state.month = state.startMonth;
        }
        closeModal("modal-years");
        syncNavigationUI();
        loadDashboard();
      });
    });

    listEl.querySelectorAll("[data-remove-year-btn]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const yr = Number(btn.dataset.removeYearBtn);
        const count = Number(btn.dataset.removeYearCount || 0);
        state.removingYear = yr;
        document.getElementById("remove-year-warning-text").innerHTML =
          count > 0
            ? `Tem certeza que deseja remover o ano <strong>${yr}</strong>? Existem <strong>${count} lançamento(s)</strong> registrados neste ano que serão removidos da planilha.`
            : `Tem certeza que deseja remover o ano <strong>${yr}</strong> desta planilha? (Este ano não possui lançamentos).`;
        openModal("modal-confirm-remove-year");
      });
    });
  }

  async function openYearsConfigModal() {
    try {
      const res = await API.getYears();
      state.yearsSummary = res.years || [];
      state.availableYears = state.yearsSummary.map((i) => i.year);
      document.getElementById("input-specific-year").value = "";
      renderYearsConfigModal();
      openModal("modal-years");
    } catch (err) {
      handleError(err);
    }
  }

  async function handleAddSpecificYear(e) {
    e.preventDefault();
    const yr = Number(document.getElementById("input-specific-year").value);
    if (!yr) return;
    await runWithBusy("add-specific-year", null, async () => {
      try {
        const res = await API.addSpecificYear(yr);
        state.availableYears = res.years;
        state.yearsSummary = res.years_summary || [];
        state.startYear = res.start_year;
        state.startMonth = res.start_month;
        state.year = res.added_year;
        if (state.year === state.startYear && state.month < state.startMonth) {
          state.month = state.startMonth;
        }
        document.getElementById("input-specific-year").value = "";
        renderYearsConfigModal();
        syncNavigationUI();
        await loadDashboard();
        showToast(
          res.already_exists
            ? `O ano ${yr} já estava disponível na planilha e foi selecionado.`
            : `Ano ${yr} adicionado à planilha com sucesso!`,
          "success"
        );
      } catch (err) {
        handleError(err, () => handleAddSpecificYear({ preventDefault() {} }));
      }
    });
  }

  async function handleConfirmRemoveYear() {
    if (!state.removingYear) return;
    const yr = state.removingYear;
    await runWithBusy("remove-year", "btn-confirm-remove-year", async () => {
      try {
        const res = await API.removeYear(yr);
        state.removingYear = null;
        closeModal("modal-confirm-remove-year");
        state.availableYears = res.years;
        state.yearsSummary = res.years_summary || [];
        state.startYear = res.start_year;
        state.startMonth = res.start_month;
        if (!state.availableYears.includes(state.year)) {
          state.year = state.availableYears[0];
          state.month = state.year === state.startYear ? state.startMonth : 1;
        }
        renderYearsConfigModal();
        syncNavigationUI();
        await loadDashboard();
        showToast(
          `Ano ${yr} removido (${res.removed_transactions} lançamento(s) excluído(s)). Saldos recalculados.`,
          "info"
        );
      } catch (err) {
        handleError(err, () => handleConfirmRemoveYear());
      }
    });
  }

  async function handleAddNextYear() {
    await runWithBusy("add-next-year", "btn-next-year", async () => {
      try {
        const res = await API.addNextYear();
        state.availableYears = res.years;
        state.yearsSummary = res.years_summary || [];
        state.year = res.added_year;
        state.month = state.year === state.startYear ? state.startMonth : 1;
        syncNavigationUI();
        await loadDashboard();
        showToast(`Ano ${res.added_year} adicionado à planilha com sucesso!`, "success");
      } catch (err) {
        syncNavigationUI();
        handleError(err, () => handleAddNextYear());
      }
    });
  }

  // ------------------------- Navegação Temporal -------------------------
  function renderYearOptions() {
    const select = document.getElementById("select-year");
    const years = state.availableYears.length ? state.availableYears : [state.year];
    const maxY = Math.max(...years);
    select.innerHTML = "";

    years.forEach((y) => {
      const opt = document.createElement("option");
      opt.value = String(y);
      opt.textContent = String(y);
      if (y === state.year) opt.selected = true;
      select.appendChild(opt);
    });

    const addOpt = document.createElement("option");
    addOpt.value = ADD_NEXT_YEAR_VALUE;
    addOpt.textContent = `＋ Adicionar ano ${maxY + 1} na planilha`;
    select.appendChild(addOpt);

    const cfgOpt = document.createElement("option");
    cfgOpt.value = CONFIG_YEARS_VALUE;
    cfgOpt.textContent = "⚙️ Configurar anos...";
    select.appendChild(cfgOpt);

    const curIdx = years.indexOf(state.year);
    document.getElementById("btn-prev-year").disabled = curIdx <= 0;
  }

  function renderMonthsBar() {
    const bar = document.getElementById("months-bar");
    bar.classList.toggle("hidden", state.mode === "annual");
    bar.innerHTML = "";

    for (let m = 1; m <= 12; m++) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "month-btn";
      btn.textContent = MONTHS_ABBR[m - 1];
      const disabled = state.year === state.startYear && m < state.startMonth;
      btn.disabled = disabled;
      if (disabled) {
        btn.title = `Esta planilha inicia em ${MONTHS_ABBR[state.startMonth - 1]}/${state.startYear}`;
      }
      if (state.mode === "monthly" && state.month === m) {
        btn.classList.add("active");
      }
      btn.addEventListener("click", () => {
        state.mode = "monthly";
        state.month = m;
        syncNavigationUI();
        loadDashboard();
      });
      bar.appendChild(btn);
    }
  }

  function renderCardFilterPills() {
    const container = document.getElementById("card-filter-pills");
    const options = ["Todos", ...state.banks.map((b) => `Cartão ${b}`)];
    container.innerHTML = "";

    options.forEach((opt) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "filter-pill";
      const low = opt.toLowerCase();
      if (low.includes("bradesco")) btn.classList.add("pill-bradesco");
      if (low.includes("nubank")) btn.classList.add("pill-nubank");
      if (state.cardFilter.toLowerCase() === opt.toLowerCase()) {
        btn.classList.add("active");
      }
      btn.textContent = opt;
      btn.addEventListener("click", () => {
        state.cardFilter = opt;
        renderCardFilterPills();
        loadDashboard();
      });
      container.appendChild(btn);
    });
  }

  function syncNavigationUI() {
    const isRecurring = state.activeView === "recurring";
    const isAnnual = !isRecurring && state.mode === "annual";

    document.getElementById("nav-monthly").classList.toggle("active", !isRecurring && !isAnnual);
    document.getElementById("nav-annual").classList.toggle("active", !isRecurring && isAnnual);
    const navRec = document.getElementById("nav-recurring");
    if (navRec) navRec.classList.toggle("active", isRecurring);

    document.getElementById("dashboard-view").classList.toggle("hidden", isRecurring);
    document.getElementById("recurring-view").classList.toggle("hidden", !isRecurring);
    const yearSwitcher = document.querySelector(".year-switcher");
    if (yearSwitcher) yearSwitcher.classList.toggle("hidden", isRecurring);

    document.getElementById("btn-toggle-annual").textContent = isAnnual
      ? "📅 Voltar à Visão Mensal"
      : "📊 Visão Anual Consolidada";

    if (isRecurring) {
      document.getElementById("current-mode-pill").textContent = "Recorrentes";
      document.getElementById("current-period-title").textContent = "Fixos Mensais";
    } else {
      document.getElementById("current-mode-pill").textContent = isAnnual
        ? "Visão Anual Consolidada"
        : "Visão Mensal";
      document.getElementById("current-period-title").textContent = isAnnual
        ? `Ano ${state.year} (Consolidado)`
        : `${MONTHS_PT[state.month - 1]} / ${state.year}`;
    }

    const minIso = `${state.startYear}-${String(state.startMonth).padStart(2, "0")}-01`;
    document.getElementById("tx-data").min = minIso;
    const transferDateEl = document.getElementById("transfer-data");
    if (transferDateEl) transferDateEl.min = minIso;

    renderYearOptions();
    renderMonthsBar();
    renderCardFilterPills();
    renderSheetSwitcher();
    renderSidebarAccount();
  }

  // ------------------------- Renderização do Dashboard -------------------------
  function renderCardClosingBadge(cardSum, isAnnual) {
    const badge = document.getElementById("card-closing-badge");
    badge.className = "card-closing-badge hidden";
    badge.onclick = null;

    if (!cardSum || !cardSum.selected_bank) {
      badge.textContent = "";
      return;
    }

    badge.classList.remove("hidden");
    if (cardSum.closing_day) {
      if (!isAnnual && cardSum.closing_date_br) {
        badge.textContent = `📅 Fechamento: ${cardSum.closing_date_br}`;
        badge.title = `A fatura do cartão ${cardSum.selected_bank} fecha em ${cardSum.closing_date_br}`;
      } else {
        badge.textContent = `📅 Fecha todo dia ${String(cardSum.closing_day).padStart(2, "0")}`;
        badge.title = `Fechamento configurado para o dia ${cardSum.closing_day} de cada mês`;
      }
    } else {
      badge.classList.add("clickable");
      badge.textContent = `📅 Definir fechamento (${cardSum.selected_bank})`;
      badge.title = "Clique para informar o dia de fechamento deste cartão nas Configurações Gerais";
      badge.onclick = () => openSettingsModal();
    }
  }

  function renderDashboard(data) {
    state.dashboard = data;
    const isAnnual = data.mode === "annual";
    const flow = data.flow;
    const avg = data.averages;
    const vars = data.variations;

    setSignedValue("kpi-saldo-anterior", flow.saldo_anterior);
    document.getElementById("kpi-saldo-anterior-sub").textContent = isAnnual
      ? `Saldo trazido de ${data.period.year - 1}`
      : state.year === state.startYear && state.month === state.startMonth
        ? `Início da planilha (${MONTHS_ABBR[state.startMonth - 1]}/${state.startYear})`
        : "Transportado automaticamente do mês anterior";

    document.getElementById("kpi-receitas").textContent = fmtBRL(flow.total_receitas);
    document.getElementById("kpi-receitas-var").textContent = isAnnual
      ? `YoY vs ${data.period.year - 1}: ${fmtPct(vars.yoy_receitas_pct)}`
      : `MoM: ${fmtPct(vars.mom_receitas_pct)} | YoY: ${fmtPct(vars.yoy_receitas_pct)}`;

    document.getElementById("kpi-despesas").textContent = fmtBRL(flow.total_despesas);
    const pagoAll = flow.pago_despesas_all ?? flow.pago_despesas ?? 0;
    const pendAll = flow.pendente_despesas_all ?? flow.pendente_despesas ?? 0;
    const hasCardFilter = state.cardFilter && state.cardFilter.toLowerCase() !== "todos";
    if (hasCardFilter) {
      document.getElementById("kpi-despesas-var").textContent =
        `${data.card_summary.selected_label}: ${fmtBRL(flow.filtered_despesas)} (Pago: ${fmtBRL(flow.pago_despesas)} | Pend.: ${fmtBRL(flow.pendente_despesas)})`;
    } else {
      document.getElementById("kpi-despesas-var").textContent = isAnnual
        ? `YoY vs ${data.period.year - 1}: ${fmtPct(vars.yoy_despesas_pct)} | Pago: ${fmtBRL(pagoAll)} | Pend.: ${fmtBRL(pendAll)}`
        : `MoM: ${fmtPct(vars.mom_despesas_pct)} | Pago: ${fmtBRL(pagoAll)} | Pend.: ${fmtBRL(pendAll)}`;
    }

    document.getElementById("kpi-resultado-title").textContent = isAnnual ? "Resultado do Ano" : "Resultado do Mês";
    setSignedValue("kpi-resultado", flow.resultado_mes);
    document.getElementById("kpi-poupanca").textContent =
      `Taxa de Poupança: ${Number(flow.taxa_poupanca_pct || 0).toFixed(2)}%`;

    document.getElementById("kpi-saldo-final-title").textContent = isAnnual
      ? `Saldo Acumulado Fim de ${data.period.year}`
      : "Saldo Final Transportado";
    setSignedValue("kpi-saldo-final", flow.saldo_final);
    document.getElementById("kpi-saldo-final-sub").textContent =
      Number(flow.saldo_final) >= 0
        ? "Superávit transportado para o próximo período"
        : "Saldo devedor transportado para o próximo período";

    const cardSum = data.card_summary;
    renderCardClosingBadge(cardSum, isAnnual);

    document.getElementById("invoice-highlight-label").textContent = `Fatura — ${cardSum.selected_label}:`;
    document.getElementById("invoice-highlight-value").textContent = fmtBRL(cardSum.selected_total);
    document.getElementById("kpi-card-title").textContent = `Fatura (${cardSum.selected_label})`;
    document.getElementById("kpi-card-total").textContent = fmtBRL(cardSum.selected_total);

    const breakdownPairs = Object.entries(cardSum.by_card || {}).map(
      ([bank, val]) => `${bank}: ${fmtBRL(val)}`
    );
    document.getElementById("kpi-card-breakdown").textContent =
      breakdownPairs.join(" | ") || "Sem gastos em cartão";

    const maior = data.extremes.maior_despesa;
    const menor = data.extremes.menor_despesa;
    if (maior) {
      document.getElementById("ext-maior-valor").textContent = fmtBRL(maior.Valor);
      document.getElementById("ext-maior-meta").textContent =
        `${maior.Descricao} • ${maior.Data} • ${maior.Forma_Pagamento}${maior.Banco_Cartao !== "N/A" ? ` (${maior.Banco_Cartao})` : ""}`;
    } else {
      document.getElementById("ext-maior-valor").textContent = "—";
      document.getElementById("ext-maior-meta").textContent = "Sem despesas no período";
    }

    if (menor) {
      document.getElementById("ext-menor-valor").textContent = fmtBRL(menor.Valor);
      document.getElementById("ext-menor-meta").textContent =
        `${menor.Descricao} • ${menor.Data} • ${menor.Forma_Pagamento}${menor.Banco_Cartao !== "N/A" ? ` (${menor.Banco_Cartao})` : ""}`;
    } else {
      document.getElementById("ext-menor-valor").textContent = "—";
      document.getElementById("ext-menor-meta").textContent = "Sem despesas no período";
    }

    document.getElementById("avg-expense-tx").textContent = fmtBRL(avg.media_gasto_por_lancamento);
    document.getElementById("avg-expense-month").textContent = fmtBRL(avg.media_mensal_gastos_ano);
    document.getElementById("avg-income-tx").textContent = fmtBRL(avg.media_receita_por_lancamento);
    document.getElementById("avg-income-month").textContent = fmtBRL(avg.media_mensal_recebimentos_ano);
    document.getElementById("avg-daily-expense").textContent = fmtBRL(avg.gasto_medio_diario);
    document.getElementById("avg-projected-close").textContent = fmtBRL(avg.projecao_fechamento);

    const projLabel = document.getElementById("proj-label");
    if (isAnnual) {
      projLabel.textContent = `Projeção Anual (${data.period.year})`;
    } else if (data.period.projection_mode === "em_andamento") {
      projLabel.textContent = `Projeção Fechamento (Dia ${data.period.elapsed_days}/${data.period.days_in_month})`;
    } else {
      projLabel.textContent =
        data.period.projection_mode === "futuro" ? "Total Previsto no Mês" : "Total Fechado no Mês";
    }

    renderParetoList(data.pareto);

    const catColorMap = {};
    state.categories.forEach((c) => {
      catColorMap[c.Categoria] = c.Cor_Hex;
    });
    ChartManager.renderIncomeVsExpense("chart-income-expense", data.charts.monthly_income_vs_expense);
    ChartManager.renderCategoriesChart("chart-categories", data.charts.by_category, catColorMap);
    ChartManager.renderPaymentsComparison("chart-payments", data.charts.payment_comparison);
    ChartManager.renderParetoChart("chart-pareto", data.pareto.items || []);

    const annualSec = document.getElementById("annual-breakdown-section");
    if (isAnnual) {
      annualSec.classList.remove("hidden");
      renderAnnualBreakdown(data);
    } else {
      annualSec.classList.add("hidden");
    }

    renderBankBalances(data.bank_balances);
    syncTxFilterOptions(data.transactions || []);
    renderTransactionsTable();
  }

  function getAccountBadgeClass(name) {
    const low = String(name || "").toLowerCase();
    if (!low || low === "n/a") return "badge-na";
    if (low === "físico" || low === "fisico") return "badge-physical";
    if (low.includes("bradesco")) return "badge-bradesco";
    if (low.includes("nubank")) return "badge-nubank";
    return "badge-card-other";
  }

  function renderBankBalances(bankData) {
    const grid = document.getElementById("bank-balances-grid");
    const unassignedEl = document.getElementById("bank-unassigned-chip");
    const toggleHistBtn = document.getElementById("btn-toggle-transfers-history");
    const histCountEl = document.getElementById("transfers-period-count");
    const histListEl = document.getElementById("transfers-history-list");
    const histBox = document.getElementById("transfers-history-box");

    if (!bankData) {
      setSignedValue("bank-total-balance", 0);
      grid.innerHTML = "";
      return;
    }

    setSignedValue("bank-total-balance", bankData.total_balance);

    if (bankData.unassigned_count > 0) {
      unassignedEl.textContent = `Sem conta vinculada: ${fmtBRL(bankData.unassigned_balance)} (${bankData.unassigned_count} item(ns))`;
      unassignedEl.title = "Lançamentos antigos sem banco vinculado. Você pode editá-los na tabela para informar o banco ou Físico.";
      unassignedEl.classList.remove("hidden");
    } else {
      unassignedEl.classList.add("hidden");
    }

    const accounts = bankData.accounts || [];
    grid.innerHTML = accounts
      .map((acc) => {
        const low = acc.name.toLowerCase();
        const cardCls = acc.is_physical
          ? "card-physical"
          : low.includes("bradesco")
            ? "card-bradesco"
            : low.includes("nubank")
              ? "card-nubank"
              : "card-other";
        const valCls = acc.balance > 0.005 ? "val-positive" : acc.balance < -0.005 ? "val-negative" : "val-neutral";
        const icon = acc.is_physical ? "💵 " : "🏦 ";
        const pendTxt =
          Math.abs(Number(acc.pendente_net || 0)) > 0.005
            ? ` • Pend.: ${fmtBRL(acc.pendente_net)}`
            : "";
        return `
        <div class="bank-balance-card ${cardCls}">
          <div class="bank-balance-top">
            <span class="badge ${getAccountBadgeClass(acc.name)}">${icon}${escapeHtml(acc.name)}</span>
          </div>
          <div class="bank-balance-val ${valCls}">${fmtBRL(acc.balance)}</div>
          <div class="bank-balance-sub">Entradas: ${fmtBRL(acc.receitas + acc.transf_in)} • Saídas: ${fmtBRL(acc.despesas + acc.transf_out)}${pendTxt}</div>
        </div>
      `;
      })
      .join("");

    const periodTransfers = bankData.period_transfers || [];
    histCountEl.textContent = String(periodTransfers.length);
    if (periodTransfers.length > 0) {
      toggleHistBtn.classList.remove("hidden");
      histListEl.innerHTML = periodTransfers
        .map(
          (tr) => `
          <div class="transfer-row">
            <div class="transfer-row-left">
              <span class="text-muted">${escapeHtml(tr.Data)}</span>
              <span class="badge ${getAccountBadgeClass(tr.Origem)}">${escapeHtml(tr.Origem)}</span>
              <span>→</span>
              <span class="badge ${getAccountBadgeClass(tr.Destino)}">${escapeHtml(tr.Destino)}</span>
              <span class="text-muted">${escapeHtml(tr.Descricao)}</span>
            </div>
            <div class="transfer-row-right">
              <strong>${fmtBRL(tr.Valor)}</strong>
              <button type="button" class="action-ico-btn del" data-delete-transfer="${tr.ID}" title="Excluir movimentação">🗑️</button>
            </div>
          </div>
        `
        )
        .join("");

      histListEl.querySelectorAll("[data-delete-transfer]").forEach((btn) => {
        btn.addEventListener("click", () => handleDeleteTransfer(Number(btn.dataset.deleteTransfer)));
      });
    } else {
      toggleHistBtn.classList.add("hidden");
      histBox.classList.add("hidden");
      histListEl.innerHTML = "";
    }
  }

  function populateTransferAccountSelect(selectId, selectedValue = "") {
    const sel = document.getElementById(selectId);
    const options = [...state.banks, "Físico"];
    sel.innerHTML = options
      .map((name) => {
        const label = name === "Físico" ? "💵 Físico (Espécie)" : `🏦 ${name}`;
        const isSel = selectedValue && name.toLowerCase() === selectedValue.toLowerCase();
        return `<option value="${escapeHtml(name)}" ${isSel ? "selected" : ""}>${escapeHtml(label)}</option>`;
      })
      .join("");
  }

  function openTransferModal() {
    if (!state.activeSheet) {
      openNewSheetModal(true);
      return;
    }
    const allOpts = [...state.banks, "Físico"];
    if (allOpts.length < 2) {
      showToast("Cadastre pelo menos 1 banco/cartão em Configurações Gerais para movimentar valores entre contas.", "info");
      return;
    }
    const defaultOrig = allOpts[0];
    const defaultDest = allOpts[1];
    populateTransferAccountSelect("transfer-origem", defaultOrig);
    populateTransferAccountSelect("transfer-destino", defaultDest);
    document.getElementById("transfer-valor").value = "";
    document.getElementById("transfer-data").value = defaultDateForCurrentView();
    document.getElementById("transfer-descricao").value = "";
    openModal("modal-transfer");
    setTimeout(() => document.getElementById("transfer-valor").focus(), 50);
  }

  async function handleSaveTransfer(e) {
    e.preventDefault();
    const origem = document.getElementById("transfer-origem").value;
    const destino = document.getElementById("transfer-destino").value;
    if (origem.toLowerCase() === destino.toLowerCase()) {
      showToast("Selecione contas de origem e destino diferentes.", "error");
      return;
    }
    const payload = {
      origem,
      destino,
      valor: Number(document.getElementById("transfer-valor").value),
      data: document.getElementById("transfer-data").value,
      descricao: document.getElementById("transfer-descricao").value.trim(),
    };
    await runWithBusy("save-transfer", "btn-save-transfer", async () => {
      try {
        await API.createTransfer(payload);
        closeModal("modal-transfer");
        showToast(`Movimentação ${origem} → ${destino} (${fmtBRL(payload.valor)}) registrada!`, "success");
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleSaveTransfer({ preventDefault() {} }));
      }
    });
  }

  async function handleDeleteTransfer(transferId) {
    await runWithBusy(`del-tr-${transferId}`, null, async () => {
      try {
        await API.deleteTransfer(transferId);
        showToast("Movimentação excluída e saldos recalculados.", "info");
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleDeleteTransfer(transferId));
      }
    });
  }

  function syncTxFilterOptions(allTxs) {
    const catSel = document.getElementById("tx-filter-category");
    const bankSel = document.getElementById("tx-filter-bank");
    if (!catSel || !bankSel) return;

    const prevCat = catSel.value || "Todos";
    const prevBank = bankSel.value || "Todos";

    const catSet = new Set();
    state.categories.forEach((c) => {
      if (c.Categoria) catSet.add(c.Categoria);
    });
    allTxs.forEach((tx) => {
      if (tx.Categoria) catSet.add(tx.Categoria);
    });
    const sortedCats = Array.from(catSet).sort((a, b) => a.localeCompare(b, "pt-BR"));
    catSel.innerHTML =
      `<option value="Todos">Todas as Categorias</option>` +
      sortedCats.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    catSel.value = sortedCats.includes(prevCat) ? prevCat : "Todos";

    const bankSet = new Set([...state.banks, "Físico"]);
    allTxs.forEach((tx) => {
      if (tx.Banco_Cartao && tx.Banco_Cartao !== "N/A") bankSet.add(tx.Banco_Cartao);
    });
    const bankOpts = Array.from(bankSet).filter((b) => b !== "Físico");
    bankOpts.push("Físico");
    bankSel.innerHTML =
      `<option value="Todos">Todos os Bancos / Contas</option>` +
      bankOpts
        .map((b) => `<option value="${escapeHtml(b)}">${b === "Físico" ? "💵 Físico" : escapeHtml(b)}</option>`)
        .join("") +
      `<option value="N/A">Sem conta (N/A)</option>`;
    bankSel.value =
      prevBank === "Todos" || prevBank === "N/A" || bankOpts.includes(prevBank) ? prevBank : "Todos";
  }

  function renderParetoList(pareto) {
    const listEl = document.getElementById("pareto-list");
    const summaryEl = document.getElementById("pareto-summary-text");
    const items = (pareto && pareto.items) || [];

    if (!items.length) {
      summaryEl.textContent = "Categorias que concentram a maior fatia das despesas.";
      listEl.innerHTML = `<div class="empty-hint">Sem despesas registradas neste recorte.</div>`;
      return;
    }

    const topCats = pareto.top_80_categories || [];
    summaryEl.textContent = `${topCats.length} categoria(s) concentram até ~80% dos gastos: ${topCats.join(", ")}.`;

    listEl.innerHTML = items
      .map(
        (item) => `
      <div class="pareto-row">
        <div class="pareto-row-top">
          <span>
            <strong>${escapeHtml(item.categoria)}</strong>
            ${item.vital_80 ? '<span class="pareto-tag">80/20</span>' : ""}
          </span>
          <span>${fmtBRL(item.valor)} (${item.percentual.toFixed(1)}% • Acum. ${item.acumulado_pct.toFixed(0)}%)</span>
        </div>
        <div class="pareto-bar-bg">
          <div class="pareto-bar-fill ${item.vital_80 ? "vital" : ""}" style="width: ${Math.min(100, item.percentual)}%"></div>
        </div>
      </div>
    `
      )
      .join("");
  }

  function renderAnnualBreakdown(data) {
    const tbody = document.getElementById("annual-breakdown-tbody");
    const rows = data.monthly_breakdown || [];
    tbody.innerHTML = rows
      .map((r) => {
        const resCls = r.Resultado_Do_Mes >= 0 ? "val-positive" : "val-negative";
        const sfCls = r.Saldo_Final_Acumulado >= 0 ? "val-positive" : "val-negative";
        const saCls = r.Saldo_Anterior_Transportado >= 0 ? "val-positive" : "val-negative";
        return `
        <tr class="clickable-row" data-jump-year="${r.Ano}" data-jump-month="${r.Mes_Num}">
          <td><strong>${escapeHtml(r.Mes_Nome)} / ${r.Ano}</strong></td>
          <td class="num ${saCls}">${fmtBRL(r.Saldo_Anterior_Transportado)}</td>
          <td class="num val-positive">${fmtBRL(r.Total_Receitas)}</td>
          <td class="num val-negative">${fmtBRL(r.Total_Despesas)}</td>
          <td class="num ${resCls}"><strong>${fmtBRL(r.Resultado_Do_Mes)}</strong></td>
          <td class="num ${sfCls}"><strong>${fmtBRL(r.Saldo_Final_Acumulado)}</strong></td>
          <td class="num">${Number(r.Taxa_Poupanca_Pct || 0).toFixed(2)}%</td>
        </tr>
      `;
      })
      .join("");

    tbody.querySelectorAll("tr[data-jump-month]").forEach((tr) => {
      tr.addEventListener("click", () => {
        state.year = Number(tr.dataset.jumpYear);
        state.month = Number(tr.dataset.jumpMonth);
        state.mode = "monthly";
        syncNavigationUI();
        loadDashboard();
      });
    });

    const yoyBox = document.getElementById("yoy-comparison-badges");
    const yearly = (data.charts && data.charts.yearly_comparison) || [];
    yoyBox.innerHTML = yearly
      .map(
        (y) => `
        <span class="yoy-chip">
          <strong>${y.ano}:</strong> Média Rec. ${fmtBRL(y.media_mensal_receitas)}/mês | Desp. ${fmtBRL(y.media_mensal_despesas)}/mês
        </span>
      `
      )
      .join("");
  }

  function renderTransactionsTable() {
    const tbody = document.getElementById("transactions-tbody");
    const allTxs = (state.dashboard && state.dashboard.transactions) || [];
    const search = (document.getElementById("tx-search").value || "").trim().toLowerCase();
    const sortBy = (document.getElementById("tx-sort") && document.getElementById("tx-sort").value) || "date_desc";
    const typeFilter = document.getElementById("tx-filter-type").value;
    const catFilter = (document.getElementById("tx-filter-category") && document.getElementById("tx-filter-category").value) || "Todos";
    const payFilter = (document.getElementById("tx-filter-payment") && document.getElementById("tx-filter-payment").value) || "Todos";
    const bankFilter = (document.getElementById("tx-filter-bank") && document.getElementById("tx-filter-bank").value) || "Todos";
    const statusFilter = document.getElementById("tx-filter-status").value;

    const activeCount = [typeFilter, catFilter, payFilter, bankFilter, statusFilter].filter(
      (v) => v && v !== "Todos"
    ).length;
    const badgeEl = document.getElementById("tx-active-filters-badge");
    if (badgeEl) {
      badgeEl.textContent = String(activeCount);
      badgeEl.classList.toggle("hidden", activeCount === 0);
    }

    const sortDateIco = document.getElementById("sort-ico-date");
    const sortValIco = document.getElementById("sort-ico-value");
    if (sortDateIco) sortDateIco.textContent = sortBy === "date_desc" ? "↓" : sortBy === "date_asc" ? "↑" : "";
    if (sortValIco) sortValIco.textContent = sortBy === "value_desc" ? "↓" : sortBy === "value_asc" ? "↑" : "";

    const visible = allTxs.filter((tx) => {
      if (typeFilter !== "Todos" && tx.Tipo !== typeFilter) return false;
      if (catFilter !== "Todos" && tx.Categoria !== catFilter) return false;
      if (payFilter !== "Todos" && tx.Forma_Pagamento !== payFilter) return false;
      if (bankFilter !== "Todos") {
        const txBank = String(tx.Banco_Cartao || "N/A");
        if (bankFilter === "N/A") {
          if (txBank !== "N/A") return false;
        } else if (txBank.toLowerCase() !== bankFilter.toLowerCase()) {
          return false;
        }
      }
      if (statusFilter !== "Todos" && tx.Status !== statusFilter) return false;
      if (search) {
        const hay = `${tx.Descricao} ${tx.Categoria} ${tx.Forma_Pagamento} ${tx.Banco_Cartao}`.toLowerCase();
        if (!hay.includes(search)) return false;
      }
      return true;
    });

    visible.sort((a, b) => {
      if (sortBy === "date_asc") {
        return a.Data_ISO.localeCompare(b.Data_ISO) || a.ID - b.ID;
      }
      if (sortBy === "value_desc") {
        return Number(b.Valor) - Number(a.Valor) || b.Data_ISO.localeCompare(a.Data_ISO) || b.ID - a.ID;
      }
      if (sortBy === "value_asc") {
        return Number(a.Valor) - Number(b.Valor) || b.Data_ISO.localeCompare(a.Data_ISO) || b.ID - a.ID;
      }
      // Padrão: mais recente -> mais antiga
      return b.Data_ISO.localeCompare(a.Data_ISO) || b.ID - a.ID;
    });

    document.getElementById("tx-count-subtitle").textContent =
      `${visible.length} lançamento(s) exibido(s)` +
      (state.cardFilter !== "Todos" ? ` • Filtro ativo: ${state.cardFilter}` : "");

    if (!visible.length) {
      tbody.innerHTML = `
        <tr>
          <td colspan="10" class="empty-hint">
            Nenhum lançamento encontrado para este período/filtro. Clique em <strong>"+ Novo Lançamento"</strong> para começar.
          </td>
        </tr>
      `;
      return;
    }

    tbody.innerHTML = visible
      .map((tx) => {
        const isInc = tx.Tipo === "Receita";
        const bankVal = String(tx.Banco_Cartao || "N/A");
        let bankBadge = `<span class="badge badge-na">N/A</span>`;
        if (bankVal && bankVal !== "N/A") {
          const prefix = bankVal.toLowerCase() === "físico" ? "💵 " : "";
          bankBadge = `<span class="badge ${getAccountBadgeClass(bankVal)}">${prefix}${escapeHtml(bankVal)}</span>`;
        }
        const isPaid = tx.Status === "Pago/Recebido";
        let parcelaHtml = `<span style="color: var(--text-muted)">1/1</span>`;
        if (tx.Parcela === "Fixo") {
          parcelaHtml = `<span class="badge badge-fixed">🔁 Fixo</span>`;
        } else if (tx.Parcela && tx.Parcela !== "1/1") {
          parcelaHtml = `<span class="badge badge-parcela">${escapeHtml(tx.Parcela)}</span>`;
        }

        return `
        <tr>
          <td>${escapeHtml(tx.Data)}</td>
          <td><span class="badge ${isInc ? "badge-income" : "badge-expense"}">${escapeHtml(tx.Tipo)}</span></td>
          <td>${escapeHtml(tx.Categoria)}</td>
          <td><strong>${escapeHtml(tx.Descricao)}</strong></td>
          <td>${escapeHtml(tx.Forma_Pagamento)}</td>
          <td>${bankBadge}</td>
          <td class="center">${parcelaHtml}</td>
          <td class="center">
            <button
              type="button"
              class="status-toggle-btn ${isPaid ? "status-paid" : "status-pending"}"
              data-toggle-id="${tx.ID}"
              title="Clique para alternar entre Pago/Recebido e Pendente"
            >
              ${escapeHtml(tx.Status)}
            </button>
          </td>
          <td class="num ${isInc ? "val-positive" : "val-negative"}"><strong>${fmtBRL(tx.Valor)}</strong></td>
          <td class="center">
            <div class="row-actions">
              <button type="button" class="action-ico-btn" data-edit-id="${tx.ID}" title="Editar">✏️</button>
              <button type="button" class="action-ico-btn del" data-delete-id="${tx.ID}" title="Excluir">🗑️</button>
            </div>
          </td>
        </tr>
      `;
      })
      .join("");

    tbody.querySelectorAll("[data-toggle-id]").forEach((btn) => {
      btn.addEventListener("click", () => handleToggleStatus(Number(btn.dataset.toggleId)));
    });
    tbody.querySelectorAll("[data-edit-id]").forEach((btn) => {
      const tx = visible.find((t) => t.ID === Number(btn.dataset.editId));
      if (tx) btn.addEventListener("click", () => openEditTransactionModal(tx));
    });
    tbody.querySelectorAll("[data-delete-id]").forEach((btn) => {
      const tx = visible.find((t) => t.ID === Number(btn.dataset.deleteId));
      if (tx) btn.addEventListener("click", () => openDeleteModal(tx));
    });
  }

  // ------------------------- Auto-Rascunho Isolado por Conta/Planilha & Formulário -------------------------
  function getDraftStorageKey() {
    const uid = (state.activeAccount && state.activeAccount.user_id) || "anon";
    const sid = (state.activeSheet && state.activeSheet.sheet_id) || "default";
    return `${DRAFT_STORAGE_PREFIX}_${uid}_${sid}`;
  }

  function saveTxDraft() {
    if (state.editingTx || !state.activeAccount) return;
    try {
      localStorage.removeItem(LEGACY_DRAFT_KEY);
      const key = getDraftStorageKey();
      const draft = {
        tipo: document.getElementById("tx-tipo").value,
        data: document.getElementById("tx-data").value,
        valor: document.getElementById("tx-valor").value,
        categoria: document.getElementById("tx-categoria").value,
        descricao: document.getElementById("tx-descricao").value,
        status: document.getElementById("tx-status").value,
        forma_pagamento: document.getElementById("tx-forma-pagamento").value,
        banco_cartao: document.getElementById("tx-banco-cartao").value,
        parcelado: document.getElementById("tx-parcelado").checked,
        num_parcelas: document.getElementById("tx-num-parcelas").value,
        modo_valor: document.getElementById("tx-modo-valor").value,
      };
      if (draft.valor || draft.descricao) {
        localStorage.setItem(key, JSON.stringify(draft));
      } else {
        localStorage.removeItem(key);
      }
    } catch {
      // Ignora
    }
  }

  function loadTxDraft() {
    if (!state.activeAccount) return null;
    try {
      localStorage.removeItem(LEGACY_DRAFT_KEY);
      const raw = localStorage.getItem(getDraftStorageKey());
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  function clearTxDraft() {
    try {
      localStorage.removeItem(LEGACY_DRAFT_KEY);
      if (state.activeAccount) {
        localStorage.removeItem(getDraftStorageKey());
      }
    } catch {
      // Ignora
    }
    const banner = document.getElementById("draft-banner");
    if (banner) banner.classList.add("hidden");
  }

  function clearTxDraftForUser(userId) {
    try {
      localStorage.removeItem(LEGACY_DRAFT_KEY);
      const prefix = `${DRAFT_STORAGE_PREFIX}_${userId}_`;
      const keysToDelete = [];
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (k && k.startsWith(prefix)) keysToDelete.push(k);
      }
      keysToDelete.forEach((k) => localStorage.removeItem(k));
    } catch {
      // Ignora
    }
  }

  function populateCategorySelect(tipo, selectedValue = "", selectId = "tx-categoria") {
    const select = document.getElementById(selectId);
    const filtered = state.categories.filter((c) => c.Tipo === tipo);
    select.innerHTML = "";
    filtered.forEach((c) => {
      const opt = document.createElement("option");
      opt.value = c.Categoria;
      opt.textContent = c.Categoria;
      if (selectedValue && c.Categoria === selectedValue) opt.selected = true;
      select.appendChild(opt);
    });
    if (selectedValue && !filtered.some((c) => c.Categoria === selectedValue)) {
      const extra = document.createElement("option");
      extra.value = selectedValue;
      extra.textContent = selectedValue;
      extra.selected = true;
      select.appendChild(extra);
    }
  }

  function populateBankSelect(selectedValue = "", options = {}) {
    const {
      selectId = "tx-banco-cartao",
      includePhysical = true,
      isCardOnly = false,
      placeholder = "Selecione o banco ou Físico...",
    } = options;
    const select = document.getElementById(selectId);
    const effectivePlaceholder =
      isCardOnly && (!state.banks || state.banks.length === 0)
        ? "Nenhum cartão cadastrado (clique em ＋)"
        : placeholder;
    select.innerHTML = `<option value="">${escapeHtml(effectivePlaceholder)}</option>`;

    state.banks.forEach((b) => {
      const opt = document.createElement("option");
      opt.value = b;
      const cDay = state.cardClosingDays[b];
      opt.textContent = isCardOnly && cDay ? `${b} (fecha dia ${String(cDay).padStart(2, "0")})` : b;
      if (selectedValue && b.toLowerCase() === selectedValue.toLowerCase()) opt.selected = true;
      select.appendChild(opt);
    });

    if (includePhysical && !isCardOnly) {
      const phys = document.createElement("option");
      phys.value = "Físico";
      phys.textContent = "💵 Físico (Espécie)";
      if (selectedValue && selectedValue.toLowerCase() === "físico") phys.selected = true;
      select.appendChild(phys);
    }

    // Preserva o banco histórico caso o usuário edite um lançamento de um cartão já excluído
    const selClean = String(selectedValue || "").trim();
    if (
      selClean &&
      selClean.toLowerCase() !== "n/a" &&
      selClean.toLowerCase() !== "físico" &&
      !state.banks.some((b) => b.toLowerCase() === selClean.toLowerCase())
    ) {
      const legacy = document.createElement("option");
      legacy.value = selClean;
      legacy.textContent = `${selClean} (removido)`;
      legacy.selected = true;
      select.appendChild(legacy);
    }
  }

  function setTransactionTypeUI(tipo, keepSelectedCategory = "") {
    document.getElementById("tx-tipo").value = tipo;
    document.querySelectorAll("[data-tx-type]").forEach((btn) => {
      btn.classList.remove("active-expense", "active-income");
      if (btn.dataset.txType === tipo) {
        btn.classList.add(tipo === "Despesa" ? "active-expense" : "active-income");
      }
    });
    populateCategorySelect(tipo, keepSelectedCategory, "tx-categoria");
    syncPaymentConditionalFields();
  }

  function syncPaymentConditionalFields(preferredBank = null) {
    const tipo = document.getElementById("tx-tipo").value;
    const method = document.getElementById("tx-forma-pagamento").value;
    const isCard = method === "Cartão";
    const isCash = method === "Dinheiro";
    const isIncome = tipo === "Receita";
    const isCreating = !state.editingTx;

    const bankField = document.getElementById("field-banco-cartao");
    const bankLabel = document.getElementById("tx-bank-label");
    const bankSelect = document.getElementById("tx-banco-cartao");
    const instSec = document.getElementById("installment-section");
    const instCheck = document.getElementById("tx-parcelado");
    const instDetails = document.getElementById("installment-details");

    const currentVal = preferredBank !== null ? preferredBank : bankSelect.value;

    // Sempre visível: receitas escolhem o banco ou Físico; despesas escolhem Cartão, Banco (Pix) ou Físico (Dinheiro)
    bankField.classList.remove("hidden");
    if (isIncome) {
      bankLabel.textContent = isCard ? "Banco / Cartão *" : "Banco / Conta de Destino *";
      const defVal = isCash && !currentVal ? "Físico" : currentVal;
      populateBankSelect(defVal, {
        selectId: "tx-banco-cartao",
        includePhysical: !isCard,
        isCardOnly: isCard,
        placeholder: isCard ? "Selecione o banco/cartão..." : "Selecione o banco ou Físico...",
      });
      bankSelect.required = true;
    } else if (isCard) {
      bankLabel.textContent = "Banco / Cartão *";
      populateBankSelect(currentVal === "Físico" ? "" : currentVal, {
        selectId: "tx-banco-cartao",
        includePhysical: false,
        isCardOnly: true,
        placeholder: "Selecione o cartão...",
      });
      bankSelect.required = true;
    } else if (isCash) {
      bankLabel.textContent = "Conta (Físico / Banco)";
      populateBankSelect(currentVal || "Físico", {
        selectId: "tx-banco-cartao",
        includePhysical: true,
        isCardOnly: false,
        placeholder: "Selecione Físico ou banco...",
      });
      bankSelect.required = false;
    } else {
      // Despesa no Pix
      bankLabel.textContent = "Banco / Conta de Origem";
      populateBankSelect(currentVal, {
        selectId: "tx-banco-cartao",
        includePhysical: true,
        isCardOnly: false,
        placeholder: "Opcional — selecione o banco...",
      });
      bankSelect.required = false;
    }

    if (!isCard) {
      instCheck.checked = false;
    }

    instSec.classList.toggle("hidden", !(isCard && isCreating && !isIncome));
    instDetails.classList.toggle("hidden", !(isCard && isCreating && !isIncome && instCheck.checked));
    updateInstallmentPreview();
  }

  function updateInstallmentPreview() {
    const preview = document.getElementById("installment-preview");
    const isChecked = document.getElementById("tx-parcelado").checked;
    if (!isChecked) {
      preview.textContent = "";
      return;
    }
    const n = Math.max(2, Math.min(48, Number(document.getElementById("tx-num-parcelas").value || 2)));
    const val = Number(document.getElementById("tx-valor").value || 0);
    const mode = document.getElementById("tx-modo-valor").value;
    const dateIso = document.getElementById("tx-data").value;

    let dateRangeText = "";
    if (dateIso) {
      const [y, m] = dateIso.split("-").map(Number);
      const totalMonths = y * 12 + (m - 1) + (n - 1);
      const endY = Math.floor(totalMonths / 12);
      const endM = (totalMonths % 12) + 1;
      dateRangeText = ` • Período: ${MONTHS_ABBR[m - 1]}/${y} até ${MONTHS_ABBR[endM - 1]}/${endY}`;
    }

    if (val > 0) {
      if (mode === "total") {
        preview.textContent = `${n}x de ~${fmtBRL(val / n)} (Total: ${fmtBRL(val)})${dateRangeText}`;
      } else {
        preview.textContent = `${n}x de ${fmtBRL(val)} (Total: ${fmtBRL(val * n)})${dateRangeText}`;
      }
    } else {
      preview.textContent = `Serão geradas ${n} parcelas mensais consecutivas${dateRangeText}.`;
    }
  }

  function defaultDateForCurrentView() {
    const y = state.year;
    const m = state.mode === "monthly" ? state.month : (y === state.startYear ? state.startMonth : 1);
    const today = new Date();
    const day = today.getFullYear() === y && today.getMonth() + 1 === m ? today.getDate() : 5;
    return `${y}-${String(m).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
  }

  function resetNewTxFields() {
    document.getElementById("tx-id").value = "";
    document.getElementById("tx-group-id").value = "";
    document.getElementById("tx-data").value = defaultDateForCurrentView();
    document.getElementById("tx-valor").value = "";
    document.getElementById("tx-descricao").value = "";
    document.getElementById("tx-status").value = "Pago/Recebido";
    document.getElementById("tx-forma-pagamento").value = "Pix";
    document.getElementById("tx-parcelado").checked = false;
    document.getElementById("tx-num-parcelas").value = "2";
    document.getElementById("tx-modo-valor").value = "total";
    populateBankSelect("");
    setTransactionTypeUI("Despesa");
    syncPaymentConditionalFields("");
  }

  function openNewTransactionModal() {
    if (!state.activeSheet) {
      openNewSheetModal(true);
      return;
    }
    state.editingTx = null;
    document.getElementById("modal-tx-title").textContent = "Novo Lançamento";
    document.getElementById("btn-save-tx").textContent = "Salvar Lançamento";
    document.getElementById("edit-scope-box").classList.add("hidden");
    resetNewTxFields();

    const draft = loadTxDraft();
    const banner = document.getElementById("draft-banner");
    if (draft && (draft.valor || draft.descricao)) {
      banner.classList.remove("hidden");
      document.getElementById("tx-data").value = draft.data || defaultDateForCurrentView();
      document.getElementById("tx-valor").value = draft.valor || "";
      document.getElementById("tx-descricao").value = draft.descricao || "";
      document.getElementById("tx-status").value = draft.status || "Pago/Recebido";
      document.getElementById("tx-forma-pagamento").value = draft.forma_pagamento || "Pix";
      setTransactionTypeUI(draft.tipo || "Despesa", draft.categoria || "");
      document.getElementById("tx-parcelado").checked = Boolean(draft.parcelado);
      document.getElementById("tx-num-parcelas").value = draft.num_parcelas || "2";
      document.getElementById("tx-modo-valor").value = draft.modo_valor || "total";
      syncPaymentConditionalFields(draft.banco_cartao || "");
    } else {
      banner.classList.add("hidden");
    }
    openModal("modal-transaction");
  }

  function openEditTransactionModal(tx) {
    state.editingTx = tx;
    document.getElementById("draft-banner").classList.add("hidden");
    document.getElementById("modal-tx-title").textContent = `Editar Lançamento #${tx.ID}`;
    document.getElementById("btn-save-tx").textContent = "Salvar Alterações";
    document.getElementById("tx-id").value = String(tx.ID);
    document.getElementById("tx-group-id").value = tx.ID_Grupo_Parcela || "";
    document.getElementById("tx-data").value = tx.Data_ISO;
    document.getElementById("tx-valor").value = String(tx.Valor);
    document.getElementById("tx-descricao").value = tx.Descricao;
    document.getElementById("tx-status").value = tx.Status;
    document.getElementById("tx-forma-pagamento").value = tx.Forma_Pagamento;
    document.getElementById("tx-parcelado").checked = false;

    setTransactionTypeUI(tx.Tipo, tx.Categoria);
    syncPaymentConditionalFields(tx.Banco_Cartao !== "N/A" ? tx.Banco_Cartao : "");

    const hasGroup = Boolean(tx.ID_Grupo_Parcela);
    document.getElementById("edit-scope-box").classList.toggle("hidden", !hasGroup);
    const singleRadio = document.querySelector('input[name="edit-scope"][value="single"]');
    if (singleRadio) singleRadio.checked = true;
    openModal("modal-transaction");
  }

  function openDeleteModal(tx) {
    state.deletingTx = tx;
    const isGroup = Boolean(tx.ID_Grupo_Parcela);
    document.getElementById("delete-summary-text").innerHTML =
      `Confirma a exclusão de <strong>${escapeHtml(tx.Descricao)}</strong> (${fmtBRL(tx.Valor)} em ${escapeHtml(tx.Data)})?`;
    document.getElementById("delete-scope-box").classList.toggle("hidden", !isGroup);
    const singleRadio = document.querySelector('input[name="delete-scope"][value="single"]');
    if (singleRadio) singleRadio.checked = true;
    openModal("modal-delete");
  }

  // ------------------------- Ações CRUD -------------------------
  async function handleSaveTransaction(e) {
    e.preventDefault();
    const tipo = document.getElementById("tx-tipo").value;
    const forma = document.getElementById("tx-forma-pagamento").value;
    const rawBank = document.getElementById("tx-banco-cartao").value;
    const banco = rawBank || (forma === "Dinheiro" ? "Físico" : "N/A");

    if (forma === "Cartão" && (!rawBank || rawBank === "Físico")) {
      showToast("Selecione obrigatoriamente o Banco / Cartão.", "error");
      return;
    }
    if (tipo === "Receita" && !rawBank) {
      showToast("Selecione em qual banco (ou Físico) essa receita está localizada.", "error");
      return;
    }

    const payload = {
      tipo,
      data: document.getElementById("tx-data").value,
      valor: Number(document.getElementById("tx-valor").value),
      categoria: document.getElementById("tx-categoria").value,
      descricao: document.getElementById("tx-descricao").value.trim(),
      forma_pagamento: forma,
      banco_cartao: banco,
      status: document.getElementById("tx-status").value,
    };

    await runWithBusy("save-tx", "btn-save-tx", async () => {
      try {
        if (state.editingTx) {
          const scopeEl = document.querySelector('input[name="edit-scope"]:checked');
          payload.scope = state.editingTx.ID_Grupo_Parcela && scopeEl ? scopeEl.value : "single";
          const res = await API.updateTransaction(state.editingTx.ID, payload);
          closeModal("modal-transaction");
          showToast(`${res.updated_count} lançamento(s) atualizado(s) e sincronizado(s)!`, "success");
        } else {
          const parcelado = forma === "Cartão" && document.getElementById("tx-parcelado").checked;
          payload.parcelado = parcelado;
          if (parcelado) {
            payload.num_parcelas = Number(document.getElementById("tx-num-parcelas").value);
            payload.modo_valor_parcela = document.getElementById("tx-modo-valor").value;
          }
          const res = await API.createTransaction(payload);
          clearTxDraft();
          closeModal("modal-transaction");
          showToast(
            res.created_count > 1
              ? `${res.created_count} parcelas lançadas e espelhadas no OneDrive!`
              : "Lançamento salvo automaticamente e espelhado no OneDrive!",
            "success"
          );
        }
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleSaveTransaction({ preventDefault() {} }));
      }
    });
  }

  async function handleConfirmDelete() {
    if (!state.deletingTx) return;
    const scopeEl = document.querySelector('input[name="delete-scope"]:checked');
    const scope = state.deletingTx.ID_Grupo_Parcela && scopeEl ? scopeEl.value : "single";
    await runWithBusy("delete-tx", "btn-confirm-delete", async () => {
      try {
        const res = await API.deleteTransaction(state.deletingTx.ID, scope);
        state.deletingTx = null;
        closeModal("modal-delete");
        showToast(`${res.deleted_count} lançamento(s) excluído(s) e saldos recalculados.`, "info");
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleConfirmDelete());
      }
    });
  }

  async function handleToggleStatus(txId) {
    try {
      const res = await API.toggleTransactionStatus(txId);
      showToast(`Status alterado para ${res.transaction.Status}.`, "success");
      await loadDashboard();
    } catch (err) {
      handleError(err, () => handleToggleStatus(txId));
    }
  }

  // ------------------------- Configurações Gerais -------------------------
  function getBankBadgeClass(bankName) {
    const low = String(bankName || "").toLowerCase();
    if (low.includes("bradesco")) return "badge-bradesco";
    if (low.includes("nubank")) return "badge-nubank";
    return "badge-card-other";
  }

  function renderSettingsBanksList(banks, closingDays) {
    const container = document.getElementById("settings-banks-list");
    const list = Array.isArray(banks) ? banks : [];

    if (!list.length) {
      container.innerHTML = `
        <div class="banks-empty-state">
          Nenhum cartão cadastrado no momento.<br />
          Você pode usar o app apenas com <strong>Pix / Dinheiro Físico</strong> ou cadastrar um cartão abaixo.
        </div>
      `;
      return;
    }

    container.innerHTML = list
      .map((b) => {
        const cls = getBankBadgeClass(b);
        const cDay = closingDays && closingDays[b] ? closingDays[b] : "";
        const isEditing =
          state.editingBankName && state.editingBankName.toLowerCase() === b.toLowerCase();

        if (isEditing) {
          return `
            <div class="bank-config-item editing" data-bank-edit-row="${escapeHtml(b)}">
              <div class="bank-edit-fields">
                <input
                  type="text"
                  maxlength="40"
                  placeholder="Nome do cartão"
                  value="${escapeHtml(b)}"
                  data-bank-edit-name="${escapeHtml(b)}"
                />
                <input
                  type="number"
                  min="1"
                  max="31"
                  placeholder="Fecha dia"
                  title="Dia do fechamento (1 a 31 — deixe vazio para remover)"
                  value="${cDay}"
                  data-bank-edit-closing="${escapeHtml(b)}"
                />
              </div>
              <div class="bank-edit-actions">
                <span class="bank-edit-hint">Renomear atualiza suas planilhas</span>
                <div class="bank-edit-btns">
                  <button type="button" class="btn btn-ghost btn-xs" data-cancel-edit-bank="${escapeHtml(b)}">Cancelar</button>
                  <button type="button" class="btn btn-primary btn-xs" data-save-edit-bank="${escapeHtml(b)}">Salvar</button>
                </div>
              </div>
            </div>
          `;
        }

        const closingText = cDay
          ? `Fecha dia ${String(cDay).padStart(2, "0")}`
          : "Sem fechamento";
        return `
          <div class="bank-config-item">
            <div class="bank-item-main">
              <span class="badge ${cls}" title="${escapeHtml(b)}">${escapeHtml(b)}</span>
              <span class="bank-closing-tag">${escapeHtml(closingText)}</span>
            </div>
            <div class="bank-item-actions">
              <button
                type="button"
                class="action-ico-btn"
                data-start-edit-bank="${escapeHtml(b)}"
                title="Editar nome ou dia de fechamento"
              >✏️</button>
              <button
                type="button"
                class="action-ico-btn del"
                data-delete-bank="${escapeHtml(b)}"
                title="Excluir cartão"
              >🗑️</button>
            </div>
          </div>
        `;
      })
      .join("");

    // Iniciar edição inline
    container.querySelectorAll("[data-start-edit-bank]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.editingBankName = btn.dataset.startEditBank;
        renderSettingsBanksList(state.banks, state.cardClosingDays);
        const nameInput = container.querySelector(
          `[data-bank-edit-name="${CSS.escape(state.editingBankName)}"]`
        );
        if (nameInput) {
          nameInput.focus();
          nameInput.select();
        }
      });
    });

    // Cancelar edição inline
    container.querySelectorAll("[data-cancel-edit-bank]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.editingBankName = null;
        renderSettingsBanksList(state.banks, state.cardClosingDays);
      });
    });

    // Salvar edição inline (botão ou Enter / Esc)
    container.querySelectorAll("[data-save-edit-bank]").forEach((btn) => {
      const bankName = btn.dataset.saveEditBank;
      const triggerSave = () => {
        const nameInp = container.querySelector(`[data-bank-edit-name="${CSS.escape(bankName)}"]`);
        const dayInp = container.querySelector(`[data-bank-edit-closing="${CSS.escape(bankName)}"]`);
        const newName = nameInp ? nameInp.value.trim() : bankName;
        const rawDay = dayInp ? dayInp.value.trim() : "";
        const dayVal = rawDay === "" ? null : Number(rawDay);
        handleSaveBankEdit(bankName, newName, dayVal);
      };
      btn.addEventListener("click", triggerSave);

      const nameInp = container.querySelector(`[data-bank-edit-name="${CSS.escape(bankName)}"]`);
      const dayInp = container.querySelector(`[data-bank-edit-closing="${CSS.escape(bankName)}"]`);
      [nameInp, dayInp].forEach((inp) => {
        if (!inp) return;
        inp.addEventListener("keydown", (ev) => {
          if (ev.key === "Enter") {
            ev.preventDefault();
            triggerSave();
          } else if (ev.key === "Escape") {
            ev.preventDefault();
            ev.stopPropagation();
            state.editingBankName = null;
            renderSettingsBanksList(state.banks, state.cardClosingDays);
          }
        });
      });
    });

    // Abrir modal de confirmação de exclusão
    container.querySelectorAll("[data-delete-bank]").forEach((btn) => {
      btn.addEventListener("click", () => {
        openDeleteBankModal(btn.dataset.deleteBank);
      });
    });
  }

  async function handleSaveBankEdit(oldName, newName, closingDay) {
    if (!newName) {
      showToast("Informe um nome válido para o cartão.", "error");
      return;
    }
    await runWithBusy("edit-bank", null, async () => {
      try {
        const res = await API.updateBank(oldName, newName, closingDay);
        state.banks = res.banks || [];
        state.cardClosingDays = res.card_closing_days || {};
        state.editingBankName = null;

        if (state.cardFilter.toLowerCase() === `cartão ${oldName}`.toLowerCase()) {
          state.cardFilter = `Cartão ${res.bank}`;
        }

        renderSettingsBanksList(state.banks, state.cardClosingDays);
        renderCardFilterPills();

        const prop = res.propagation || {};
        const totalProp = Number(prop.total_updated || 0);
        if (res.renamed && totalProp > 0) {
          showToast(
            `Cartão atualizado para "${res.bank}" (${totalProp} registro(s) atualizados nas planilhas).`,
            "success"
          );
        } else if (res.renamed) {
          showToast(`Cartão renomeado para "${res.bank}" com sucesso!`, "success");
        } else if (res.closing_day) {
          showToast(
            `Fechamento do cartão "${res.bank}" salvo: dia ${String(res.closing_day).padStart(2, "0")}.`,
            "success"
          );
        } else {
          showToast(`Cartão "${res.bank}" atualizado (sem dia de fechamento).`, "success");
        }

        if (state.activeSheet) {
          await loadDashboard();
          if (state.activeView === "recurring") {
            await loadRecurringView();
          }
        }
      } catch (err) {
        handleError(err, () => handleSaveBankEdit(oldName, newName, closingDay));
      }
    });
  }

  async function openDeleteBankModal(bankName) {
    state.deletingBankName = bankName;
    document.getElementById("delete-bank-summary-text").innerHTML =
      `Deseja realmente excluir o cartão <strong>${escapeHtml(bankName)}</strong> da lista de cartões cadastrados?`;
    const usageBox = document.getElementById("delete-bank-usage-box");
    usageBox.classList.remove("hidden");
    usageBox.innerHTML = `<span class="field-hint">Verificando registros vinculados nas planilhas...</span>`;
    openModal("modal-delete-bank");

    try {
      const usage = await API.getBankUsage(bankName);
      if (state.deletingBankName !== bankName) return;
      if (usage.total > 0) {
        const parts = [];
        if (usage.transactions > 0) parts.push(`<strong>${usage.transactions}</strong> lançamento(s)`);
        if (usage.transfers > 0) parts.push(`<strong>${usage.transfers}</strong> transferência(s)`);
        if (usage.recurring > 0) parts.push(`<strong>${usage.recurring}</strong> item(ns) fixo(s)`);
        const sheetsInfo =
          usage.sheets && usage.sheets.length
            ? ` em <strong>${usage.sheets.map(escapeHtml).join(", ")}</strong>`
            : "";
        usageBox.innerHTML = `
          <div class="scope-title">Vínculos encontrados:</div>
          <div class="field-hint">Este cartão possui ${parts.join(", ")}${sheetsInfo}. Ao excluir, ele sairá dos cadastros e filtros, mas todo o histórico salvo continuará preservado.</div>
        `;
      } else {
        usageBox.innerHTML = `
          <div class="field-hint">Nenhum lançamento, transferência ou item fixo está vinculado a este cartão.</div>
        `;
      }
    } catch {
      usageBox.classList.add("hidden");
    }
  }

  async function handleConfirmDeleteBank() {
    const bankName = state.deletingBankName;
    if (!bankName) return;

    await runWithBusy("delete-bank", "btn-confirm-delete-bank", async () => {
      try {
        const res = await API.deleteBank(bankName);
        state.banks = res.banks || [];
        state.cardClosingDays = res.card_closing_days || {};
        state.deletingBankName = null;
        if (
          state.editingBankName &&
          state.editingBankName.toLowerCase() === bankName.toLowerCase()
        ) {
          state.editingBankName = null;
        }
        if (state.cardFilter.toLowerCase() === `cartão ${bankName}`.toLowerCase()) {
          state.cardFilter = "Todos";
        }

        closeModal("modal-delete-bank");
        renderSettingsBanksList(state.banks, state.cardClosingDays);
        renderCardFilterPills();

        showToast(
          state.banks.length === 0
            ? `Cartão "${res.deleted_bank}" excluído. Você agora está sem cartões cadastrados.`
            : `Cartão "${res.deleted_bank}" excluído com sucesso.`,
          "success"
        );

        if (state.activeSheet) {
          await loadDashboard();
          if (state.activeView === "recurring") {
            await loadRecurringView();
          }
        }
      } catch (err) {
        handleError(err, () => handleConfirmDeleteBank());
      }
    });
  }

  function renderSettingsModal(boot) {
    const cfg = boot.config;
    document.getElementById("cfg-database-dir").value = cfg.database_dir || "";
    document.getElementById("cfg-onedrive-root").value = cfg.onedrive_root || "";
    document.getElementById("cfg-sync-excel-path").value = "";
    document.getElementById("cfg-excel-fullpath").textContent = cfg.excel_path
      ? `Planilha ativa local: ${cfg.excel_path}`
      : "Nenhuma planilha criada ainda.";
    document.getElementById("cfg-onedrive-fullpath").textContent = cfg.onedrive_organizy_dir
      ? `Backup automático em nuvem (planilhas + backups): ${cfg.onedrive_organizy_dir}`
      : "OneDrive vinculado à conta Microsoft ativa.";

    renderSettingsBanksList(cfg.banks || [], cfg.card_closing_days || {});

    const backups = boot.backups || [];
    const bList = document.getElementById("settings-backups-list");
    if (!backups.length) {
      bList.innerHTML = `<div class="field-hint">Nenhum backup gerado ainda (criado automaticamente antes de cada alteração).</div>`;
    } else {
      bList.innerHTML = backups
        .map(
          (b) => `
          <div class="backup-item">
            <span>${escapeHtml(b.modified_at)}</span>
            <span class="backup-item-right">
              <span>${b.size_kb} KB</span>
              <button
                type="button"
                class="btn btn-secondary btn-xs"
                data-restore-backup="${escapeHtml(b.filename)}"
                data-restore-date="${escapeHtml(b.modified_at)}"
                title="Restaurar este backup na planilha ativa"
              >
                Restaurar
              </button>
            </span>
          </div>
        `
        )
        .join("");

      bList.querySelectorAll("[data-restore-backup]").forEach((btn) => {
        btn.addEventListener("click", () => {
          state.restoringBackup = {
            filename: btn.dataset.restoreBackup,
            modified_at: btn.dataset.restoreDate,
          };
          document.getElementById("restore-backup-warning-text").innerHTML =
            `Deseja restaurar o backup de <strong>${escapeHtml(btn.dataset.restoreDate)}</strong> na planilha <strong>${escapeHtml((state.activeSheet && state.activeSheet.name) || "")}</strong>?`;
          openModal("modal-confirm-restore-backup");
        });
      });
    }
  }

  async function openSettingsModal() {
    try {
      state.editingBankName = null;
      const boot = await API.bootstrap();
      renderSettingsModal(boot);
      openModal("modal-settings");
    } catch (err) {
      handleError(err);
    }
  }

  async function pickFolderIntoInput(inputId) {
    const input = document.getElementById(inputId);
    const chosen = await API.selectNativeFolder(input.value);
    if (chosen) {
      input.value = chosen;
    } else if (!window.pywebview) {
      showToast("Digite ou cole o caminho completo da pasta no campo ao lado.", "info");
    }
  }

  async function handleSyncExistingExcel(fromFirstSheet = false) {
    const input = document.getElementById("cfg-sync-excel-path");
    let chosenPath = fromFirstSheet ? "" : (input.value || "").trim();

    if (!chosenPath) {
      const startDir = (state.config && state.config.onedrive_organizy_dir) || (state.config && state.config.database_dir) || "";
      const picked = await API.selectNativeExcelFile(startDir);
      if (picked) {
        chosenPath = picked;
        if (input) input.value = picked;
      } else {
        if (!window.pywebview) {
          showToast("Informe o caminho completo do arquivo .xlsx em Configurações Gerais.", "info");
        }
        return;
      }
    }

    try {
      const res = await API.syncExcelFile(chosenPath);
      if (fromFirstSheet) closeModal("modal-new-sheet");
      state.initializedSheetId = null;
      await refreshAll();
      if (!fromFirstSheet) {
        const boot = await API.bootstrap();
        renderSettingsModal(boot);
      }
      const extraMsg = res.adjusted_earlier_period
        ? ` Período ajustado automaticamente a partir de ${res.start_label}.`
        : "";
      showToast(
        `Planilha "${res.sheet.name}" sincronizada (${res.transactions_count} lançamento(s))!${extraMsg}`,
        "success"
      );
    } catch (err) {
      handleError(err);
    }
  }

  async function handleConfirmRestoreBackup() {
    if (!state.restoringBackup) return;
    const target = state.restoringBackup;
    await runWithBusy("restore-backup", "btn-confirm-restore-backup", async () => {
      try {
        const res = await API.restoreBackup(target.filename);
        state.restoringBackup = null;
        closeModal("modal-confirm-restore-backup");
        state.initializedSheetId = null;
        await refreshAll();
        const boot = await API.bootstrap();
        renderSettingsModal(boot);
        showToast(
          `Backup de ${target.modified_at} restaurado com sucesso (${res.transactions_count} lançamento(s))!`,
          "success"
        );
      } catch (err) {
        handleError(err, () => handleConfirmRestoreBackup());
      }
    });
  }

  async function handleSaveSettings() {
    const database_dir = document.getElementById("cfg-database-dir").value.trim();
    await runWithBusy("save-settings", "btn-save-settings", async () => {
      try {
        await API.updateConfig({ database_dir });
        closeModal("modal-settings");
        showToast("Configurações gerais salvas automaticamente!", "success");
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleSaveSettings());
      }
    });
  }

  // ------------------------- Custos e Receitas Fixas Mensais -------------------------
  async function loadRecurringView() {
    if (!state.activeSheet) return;
    try {
      const data = await API.getRecurring();
      state.recurringData = data;
      const s = data.summary || {};
      document.getElementById("rec-kpi-income").textContent = fmtBRL(s.total_receitas_fixas || 0);
      document.getElementById("rec-kpi-expense").textContent = fmtBRL(s.total_despesas_fixas || 0);
      setSignedValue("rec-kpi-balance", s.balanco_fixo || 0);
      document.getElementById("rec-kpi-count").textContent = String(s.total_count || 0);
      document.getElementById("rec-kpi-count-sub").textContent = `${s.ativos_count || 0} ativo(s)`;
      renderRecurringList();
    } catch (err) {
      handleError(err);
    }
  }

  function renderRecurringList() {
    const listEl = document.getElementById("recurring-list");
    const allItems = (state.recurringData && state.recurringData.items) || [];
    const search = (document.getElementById("rec-search").value || "").trim().toLowerCase();
    const filter = state.recurringFilter || "Todos";

    const visible = allItems.filter((item) => {
      if (filter === "Despesa" && (item.Tipo !== "Despesa" || item.Ativo !== "Sim")) return false;
      if (filter === "Receita" && (item.Tipo !== "Receita" || item.Ativo !== "Sim")) return false;
      if (filter === "Pausados" && item.Ativo === "Sim") return false;
      if (search) {
        const hay = `${item.Titulo} ${item.Descricao} ${item.Categoria} ${item.Banco_Cartao} ${item.Forma_Pagamento}`.toLowerCase();
        if (!hay.includes(search)) return false;
      }
      return true;
    });

    if (!visible.length) {
      listEl.innerHTML = `
        <div class="empty-hint">
          ${
            allItems.length === 0
              ? 'Nenhum custo ou receita fixa cadastrado ainda. Clique em <strong>"+ Novo Custo / Receita Fixa"</strong> para começar.'
              : "Nenhum item fixo corresponde ao filtro/busca atual."
          }
        </div>
      `;
      return;
    }

    listEl.innerHTML = visible
      .map((item) => {
        const isInc = item.Tipo === "Receita";
        const isActive = item.Ativo === "Sim";
        const bankLabel = item.Banco_Cartao === "Físico" ? "💵 Físico" : item.Banco_Cartao;
        return `
        <div class="recurring-item-card ${isActive ? "" : "paused"}">
          <div class="recurring-item-main">
            <div class="recurring-item-top">
              <span class="badge ${isInc ? "badge-income" : "badge-expense"}">${isInc ? "Receita Fixa" : "Custo Fixo"}</span>
              <span class="recurring-item-title">${escapeHtml(item.Titulo)}</span>
              <span class="badge ${isActive ? "badge-fixed" : "badge-paused"}">${isActive ? "Ativo" : "Pausado"}</span>
            </div>
            ${item.Descricao ? `<div class="recurring-item-desc">${escapeHtml(item.Descricao)}</div>` : ""}
            <div class="recurring-item-meta">
              <span>📁 ${escapeHtml(item.Categoria)}</span>
              <span>•</span>
              <span>💳 ${escapeHtml(item.Forma_Pagamento)}</span>
              <span class="badge ${getAccountBadgeClass(item.Banco_Cartao)}">${escapeHtml(bankLabel)}</span>
              <span>•</span>
              <span>📅 Todo dia ${String(item.Dia_Vencimento).padStart(2, "0")} (início: ${escapeHtml(item.Data_Inicio)})</span>
              <span>•</span>
              <span>Status padrão: ${escapeHtml(item.Status_Padrao)}</span>
            </div>
          </div>
          <div class="recurring-item-right">
            <div class="recurring-item-val ${isInc ? "val-positive" : "val-negative"}">${fmtBRL(item.Valor)}/mês</div>
            <div class="row-actions">
              <button type="button" class="action-ico-btn" data-rec-toggle="${item.ID_Fixo}" title="${isActive ? "Pausar repetição" : "Reativar repetição"}">${isActive ? "⏸️" : "▶️"}</button>
              <button type="button" class="action-ico-btn" data-rec-edit="${item.ID_Fixo}" title="Editar serviço/receita">✏️</button>
              <button type="button" class="action-ico-btn del" data-rec-del="${item.ID_Fixo}" title="Excluir item fixo">🗑️</button>
            </div>
          </div>
        </div>
      `;
      })
      .join("");

    listEl.querySelectorAll("[data-rec-edit]").forEach((btn) => {
      const item = allItems.find((i) => i.ID_Fixo === Number(btn.dataset.recEdit));
      if (item) btn.addEventListener("click", () => openRecurringModal(item));
    });
    listEl.querySelectorAll("[data-rec-toggle]").forEach((btn) => {
      const item = allItems.find((i) => i.ID_Fixo === Number(btn.dataset.recToggle));
      if (item) btn.addEventListener("click", () => handleToggleRecurring(item));
    });
    listEl.querySelectorAll("[data-rec-del]").forEach((btn) => {
      const item = allItems.find((i) => i.ID_Fixo === Number(btn.dataset.recDel));
      if (item) btn.addEventListener("click", () => openDeleteRecurringModal(item));
    });
  }

  function setRecurringTypeUI(tipo, keepCategory = "") {
    document.getElementById("rec-tipo").value = tipo;
    document.querySelectorAll("[data-rec-type]").forEach((btn) => {
      btn.classList.remove("active-expense", "active-income");
      if (btn.dataset.recType === tipo) {
        btn.classList.add(tipo === "Despesa" ? "active-expense" : "active-income");
      }
    });
    populateCategorySelect(tipo, keepCategory, "rec-categoria");
    syncRecurringBankField();
  }

  function syncRecurringBankField(preferredBank = null) {
    const method = document.getElementById("rec-forma-pagamento").value;
    const isCard = method === "Cartão";
    const isCash = method === "Dinheiro";
    const sel = document.getElementById("rec-banco-cartao");
    const current = preferredBank !== null ? preferredBank : sel.value;
    const valToUse = isCash && !current ? "Físico" : isCard && current === "Físico" ? "" : current;
    populateBankSelect(valToUse, {
      selectId: "rec-banco-cartao",
      includePhysical: !isCard,
      isCardOnly: isCard,
      placeholder: isCard ? "Selecione o banco/cartão..." : "Selecione o banco ou Físico...",
    });
  }

  function updateRecurringSchedulePreview() {
    const el = document.getElementById("rec-schedule-preview");
    if (!el) return;
    const raw = document.getElementById("rec-data-inicio").value;
    if (!raw || !raw.includes("-")) {
      el.textContent = "🔁 Repetição automática mensal a partir da data selecionada.";
      return;
    }
    const [y, m, d] = raw.split("-").map(Number);
    const dd = String(d).padStart(2, "0");
    const mm = String(m).padStart(2, "0");
    el.textContent = `🔁 Repetição automática: todo dia ${dd} de cada mês a partir de ${MONTHS_ABBR[m - 1]}/${y} (${dd}/${mm}/${y}).`;
  }

  function openRecurringModal(rec = null) {
    if (!state.activeSheet) {
      openNewSheetModal(true);
      return;
    }
    state.editingRecurring = rec;
    const isEdit = Boolean(rec);
    document.getElementById("modal-rec-title").textContent = isEdit
      ? `✏️ Editar Item Fixo: ${rec.Titulo}`
      : "🔁 Novo Custo / Receita Fixa Mensal";
    document.getElementById("btn-save-recurring").textContent = isEdit
      ? "Salvar Alterações"
      : "Salvar Item Fixo";
    document.getElementById("rec-id").value = isEdit ? String(rec.ID_Fixo) : "";
    document.getElementById("rec-titulo").value = isEdit ? rec.Titulo : "";
    document.getElementById("rec-valor").value = isEdit ? String(rec.Valor) : "";
    document.getElementById("rec-data-inicio").value = isEdit ? rec.Data_Inicio_ISO : defaultDateForCurrentView();
    document.getElementById("rec-forma-pagamento").value = isEdit ? rec.Forma_Pagamento : "Pix";
    document.getElementById("rec-status-padrao").value = isEdit ? rec.Status_Padrao : "Pendente";
    document.getElementById("rec-descricao").value = isEdit ? (rec.Descricao || "") : "";

    setRecurringTypeUI(isEdit ? rec.Tipo : "Despesa", isEdit ? rec.Categoria : "");
    syncRecurringBankField(isEdit ? rec.Banco_Cartao : (state.banks[0] || "Físico"));
    updateRecurringSchedulePreview();

    document.getElementById("rec-edit-scope-box").classList.toggle("hidden", !isEdit);
    const curRadio = document.querySelector('input[name="rec-edit-scope"][value="from_current"]');
    if (curRadio) curRadio.checked = true;

    openModal("modal-recurring");
    setTimeout(() => document.getElementById("rec-titulo").focus(), 50);
  }

  async function handleSaveRecurring(e) {
    e.preventDefault();
    const forma = document.getElementById("rec-forma-pagamento").value;
    const banco = document.getElementById("rec-banco-cartao").value;
    if (!banco) {
      showToast("Selecione em qual banco (ou Físico) este item fixo constará.", "error");
      return;
    }
    const cur = getCurrentAppDate();
    const payload = {
      tipo: document.getElementById("rec-tipo").value,
      titulo: document.getElementById("rec-titulo").value.trim(),
      valor: Number(document.getElementById("rec-valor").value),
      categoria: document.getElementById("rec-categoria").value,
      data_inicio: document.getElementById("rec-data-inicio").value,
      forma_pagamento: forma,
      banco_cartao: banco,
      status_padrao: document.getElementById("rec-status-padrao").value,
      descricao: document.getElementById("rec-descricao").value.trim(),
    };

    await runWithBusy("save-recurring", "btn-save-recurring", async () => {
      try {
        if (state.editingRecurring) {
          const scopeEl = document.querySelector('input[name="rec-edit-scope"]:checked');
          payload.apply_scope = scopeEl ? scopeEl.value : "from_current";
          payload.ref_year = cur.year;
          payload.ref_month = cur.month;
          const res = await API.updateRecurring(state.editingRecurring.ID_Fixo, payload);
          state.editingRecurring = null;
          closeModal("modal-recurring");
          showToast(
            `Item fixo "${res.item.Titulo}" atualizado (${res.affected_count} lançamento(s) ajustado(s))!`,
            "success"
          );
        } else {
          const res = await API.createRecurring(payload);
          closeModal("modal-recurring");
          showToast(
            `Item fixo "${res.item.Titulo}" salvo! ${res.generated_count} lançamento(s) mensal(is) gerado(s) automaticamente.`,
            "success"
          );
        }
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleSaveRecurring({ preventDefault() {} }));
      }
    });
  }

  async function handleToggleRecurring(item) {
    const cur = getCurrentAppDate();
    await runWithBusy(`toggle-rec-${item.ID_Fixo}`, null, async () => {
      try {
        const res = await API.toggleRecurring(item.ID_Fixo, cur.year, cur.month);
        const nowActive = res.item.Ativo === "Sim";
        showToast(
          nowActive
            ? `"${res.item.Titulo}" reativado — repetição mensal retomada!`
            : `"${res.item.Titulo}" pausado (lançamentos futuros pendentes removidos).`,
          "info"
        );
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleToggleRecurring(item));
      }
    });
  }

  function openDeleteRecurringModal(item) {
    state.deletingRecurring = item;
    document.getElementById("delete-rec-summary-text").innerHTML =
      `Como deseja excluir o item fixo <strong>${escapeHtml(item.Titulo)}</strong> (${fmtBRL(item.Valor)}/mês)?`;
    const defRadio = document.querySelector('input[name="delete-rec-scope"][value="future"]');
    if (defRadio) defRadio.checked = true;
    openModal("modal-delete-recurring");
  }

  async function handleConfirmDeleteRecurring() {
    if (!state.deletingRecurring) return;
    const item = state.deletingRecurring;
    const scopeEl = document.querySelector('input[name="delete-rec-scope"]:checked');
    const txScope = scopeEl ? scopeEl.value : "future";
    const cur = getCurrentAppDate();

    await runWithBusy("del-recurring", "btn-confirm-delete-recurring", async () => {
      try {
        const res = await API.deleteRecurring(item.ID_Fixo, txScope, cur.year, cur.month);
        state.deletingRecurring = null;
        closeModal("modal-delete-recurring");
        showToast(
          `Item fixo "${item.Titulo}" excluído (${res.removed_transactions} lançamento(s) removido(s)).`,
          "info"
        );
        await refreshAll();
      } catch (err) {
        handleError(err, () => handleConfirmDeleteRecurring());
      }
    });
  }

  // ------------------------- Quick Add (Categoria / Banco) -------------------------
  function openQuickAdd(kind, context = "tx") {
    state.quickAddKind = kind;
    state.quickAddContext = context;
    const input = document.getElementById("quick-add-input");
    const closingField = document.getElementById("quick-add-closing-field");
    const closingInput = document.getElementById("quick-add-closing-input");
    input.value = "";
    closingInput.value = "";

    if (kind === "category") {
      const tipo =
        context === "recurring"
          ? document.getElementById("rec-tipo").value
          : document.getElementById("tx-tipo").value;
      document.getElementById("quick-add-title").textContent = `Nova Categoria (${tipo})`;
      document.getElementById("quick-add-label").textContent = "Nome da Categoria";
      input.placeholder = "Ex.: Academia, Presentes, Bônus...";
      closingField.classList.add("hidden");
    } else {
      document.getElementById("quick-add-title").textContent = "Novo Banco / Cartão";
      document.getElementById("quick-add-label").textContent = "Nome do Banco ou Cartão";
      input.placeholder = "Ex.: Itaú, Inter, Santander...";
      closingField.classList.remove("hidden");
    }
    openModal("modal-quick-add");
    setTimeout(() => input.focus(), 50);
  }

  async function handleQuickAddSubmit(e) {
    e.preventDefault();
    const val = document.getElementById("quick-add-input").value.trim();
    if (!val) return;
    try {
      if (state.quickAddKind === "category") {
        const isRec = state.quickAddContext === "recurring";
        const tipo = isRec ? document.getElementById("rec-tipo").value : document.getElementById("tx-tipo").value;
        const res = await API.addCategory(val, tipo);
        state.categories = res.categories;
        populateCategorySelect(tipo, res.category.Categoria, isRec ? "rec-categoria" : "tx-categoria");
        showToast(`Categoria "${res.category.Categoria}" adicionada!`, "success");
      } else if (state.quickAddKind === "bank") {
        const rawClosing = document.getElementById("quick-add-closing-input").value.trim();
        const closingDay = rawClosing === "" ? null : Number(rawClosing);
        const res = await API.addBank(val, closingDay);
        state.banks = res.banks;
        state.cardClosingDays = res.card_closing_days || {};
        if (state.quickAddContext === "recurring") {
          syncRecurringBankField(res.bank);
        } else {
          syncPaymentConditionalFields(res.bank);
        }
        renderCardFilterPills();
        showToast(`Banco / Cartão "${res.bank}" adicionado!`, "success");
      }
      closeModal("modal-quick-add");
    } catch (err) {
      handleError(err);
    }
  }

  // ------------------------- Carregamento de Dados -------------------------
  async function loadBootstrap() {
    const boot = await API.bootstrap();
    if (boot.current_date) state.serverDate = boot.current_date;
    state.activeAccount = boot.active_account;
    state.accounts = boot.accounts || [];
    state.availableDeviceToAdd = boot.available_device_accounts_to_add || [];
    state.sheets = boot.sheets || [];
    state.activeSheet = boot.active_sheet;
    state.config = boot.config;
    state.categories = boot.categories || [];
    state.banks = Array.isArray(boot.config && boot.config.banks) ? boot.config.banks : [];
    state.cardClosingDays = (boot.config && boot.config.card_closing_days) || {};
    state.yearsSummary = boot.years_summary || [];
    state.availableYears = boot.available_years || [];

    if (state.activeSheet) {
      state.startYear = Number(boot.start_year || state.activeSheet.start_year);
      state.startMonth = Number(boot.start_month || state.activeSheet.start_month);
      if (state.initializedSheetId !== state.activeSheet.sheet_id) {
        state.year = state.startYear;
        state.month = state.startMonth;
        state.mode = "monthly";
        state.cardFilter = "Todos";
        state.initializedSheetId = state.activeSheet.sheet_id;
      } else if (!state.availableYears.includes(state.year)) {
        state.year = state.availableYears[0] || state.startYear;
        state.month = state.year === state.startYear ? state.startMonth : 1;
      }
      document.getElementById("sidebar-db-name").textContent = state.activeSheet.filename;
    } else {
      const cur = getCurrentAppDate();
      state.startYear = cur.year;
      state.startMonth = cur.month;
      state.year = cur.year;
      state.month = cur.month;
      state.availableYears = [cur.year];
      state.mode = "monthly";
      state.cardFilter = "Todos";
      document.getElementById("sidebar-db-name").textContent = "Crie sua 1ª planilha";
    }

    document.getElementById("sidebar-backup-info").textContent =
      `Backups automáticos: ${boot.backups_total || 0} / ${(boot.config && boot.config.max_backups) || 20}`;

    syncNavigationUI();
  }

  async function loadDashboard() {
    if (!state.activeSheet) return;
    try {
      const data =
        state.mode === "annual"
          ? await API.getAnnualDashboard(state.year, state.cardFilter)
          : await API.getMonthlyDashboard(state.year, state.month, state.cardFilter);
      renderDashboard(data);
    } catch (err) {
      handleError(err);
    }
  }

  async function refreshAll() {
    await loadBootstrap();
    if (state.activeSheet) {
      if (state.activeView === "recurring") {
        await loadRecurringView();
      } else {
        await loadDashboard();
      }
    }
  }

  // ------------------------- Bindings de Eventos + Tecla F11 -------------------------
  function bindEvents() {
    // Atalhos globais: F11 -> tela cheia | ESC -> fecha modal aberto (exceto 1ª planilha obrigatória)
    document.addEventListener("keydown", (e) => {
      if (e.key === "F11") {
        e.preventDefault();
        API.toggleFullscreen().catch(() => {});
        return;
      }
      if (e.key === "Escape") {
        const closableOrder = [
          "modal-quick-add",
          "modal-delete-bank",
          "modal-delete-recurring",
          "modal-recurring",
          "modal-transfer",
          "modal-confirm-restore-backup",
          "modal-confirm-delete-sheet",
          "modal-confirm-remove-year",
          "modal-remove-account",
          "modal-excel-locked",
          "modal-delete",
          "modal-transaction",
          "modal-years",
          "modal-settings",
          "modal-accounts",
          "modal-new-sheet",
        ];
        for (const modalId of closableOrder) {
          const el = document.getElementById(modalId);
          if (el && !el.classList.contains("hidden")) {
            if (modalId === "modal-new-sheet" && state.sheets.length === 0) {
              break;
            }
            closeModal(modalId);
            break;
          }
        }
      }
    });

    // Tela de Entrada (Boas-vindas)
    document.getElementById("btn-welcome-start").addEventListener("click", openAccountSetupScreen);

    // Tela de Conta Microsoft (somente contas do aparelho)
    document.getElementById("btn-continue-detected").addEventListener("click", () => {
      const primary = state.session && state.session.microsoft_env && state.session.microsoft_env.primary_account;
      if (primary) handleConnectDeviceEmail(primary.email);
    });

    document.getElementById("btn-choose-other-ms").addEventListener("click", () => {
      document.getElementById("ms-detected-box").classList.add("hidden");
      document.getElementById("ms-device-list-box").classList.remove("hidden");
    });

    document.getElementById("btn-back-to-detected").addEventListener("click", () => {
      document.getElementById("ms-device-list-box").classList.add("hidden");
      document.getElementById("ms-detected-box").classList.remove("hidden");
    });

    document.getElementById("btn-open-ms-win-login").addEventListener("click", async () => {
      await API.openMicrosoftLogin().catch(handleError);
      showToast("Conecte a conta Microsoft no OneDrive do Windows e clique em Verificar contas novamente.", "info");
    });

    document.getElementById("btn-recheck-ms").addEventListener("click", () => openAccountSetupScreen(true));

    // Modal Nova Planilha / Primeira Planilha / Exclusão de Planilha
    document.getElementById("new-sheet-name").addEventListener("input", validateSheetNameLive);
    document.getElementById("form-new-sheet").addEventListener("submit", handleCreateSheetSubmit);
    document.getElementById("btn-first-sheet-import").addEventListener("click", () => handleSyncExistingExcel(true));
    document.getElementById("btn-confirm-delete-sheet").addEventListener("click", handleConfirmDeleteSheet);

    // Seletor de Planilhas no topo direito
    const sheetBtn = document.getElementById("btn-sheet-switcher");
    const sheetDropdown = document.getElementById("sheet-dropdown");
    sheetBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      sheetDropdown.classList.toggle("hidden");
    });
    document.addEventListener("click", (e) => {
      if (!sheetDropdown.contains(e.target) && !sheetBtn.contains(e.target)) {
        sheetDropdown.classList.add("hidden");
      }
    });
    document.getElementById("btn-dropdown-new-sheet").addEventListener("click", () => {
      sheetDropdown.classList.add("hidden");
      openNewSheetModal(false);
    });

    // Contas Vinculadas na Sidebar
    document.getElementById("btn-open-accounts").addEventListener("click", () => openAccountsModal(false));
    document.getElementById("btn-toggle-add-account").addEventListener("click", () => {
      document.getElementById("add-another-account-section").classList.toggle("hidden");
    });
    document.getElementById("btn-cancel-add-account").addEventListener("click", () => {
      document.getElementById("add-another-account-section").classList.add("hidden");
    });
    document.getElementById("btn-modal-open-ms-login").addEventListener("click", async () => {
      await API.openMicrosoftLogin().catch(handleError);
      showToast("Conecte a conta no OneDrive do Windows e clique em Verificar novamente.", "info");
    });
    document.getElementById("btn-modal-recheck-accounts").addEventListener("click", () => openAccountsModal(true, true));

    document.getElementById("btn-signout-account").addEventListener("click", async () => {
      clearTxDraft();
      await API.signOut().catch(handleError);
      closeModal("modal-accounts");
      resetClientSessionState();
      showScreen("welcome");
    });

    // Modal de Remoção de Conta (2 opções + digitar "confirmar")
    document.querySelectorAll('input[name="remove-account-mode"]').forEach((radio) => {
      radio.addEventListener("change", syncRemoveAccountModalUI);
    });
    document.getElementById("remove-account-confirm-input").addEventListener("input", syncRemoveAccountModalUI);
    document.getElementById("btn-confirm-remove-account").addEventListener("click", handleConfirmRemoveAccount);

    // Navegação Temporal, Fixos Mensais & Configurar Anos
    document.getElementById("nav-monthly").addEventListener("click", () => {
      state.activeView = "dashboard";
      state.mode = "monthly";
      if (state.year === state.startYear && state.month < state.startMonth) state.month = state.startMonth;
      syncNavigationUI();
      loadDashboard();
    });

    document.getElementById("nav-annual").addEventListener("click", () => {
      state.activeView = "dashboard";
      state.mode = "annual";
      syncNavigationUI();
      loadDashboard();
    });

    document.getElementById("nav-recurring").addEventListener("click", () => {
      state.activeView = "recurring";
      syncNavigationUI();
      loadRecurringView();
    });

    document.getElementById("btn-toggle-annual").addEventListener("click", () => {
      state.activeView = "dashboard";
      state.mode = state.mode === "annual" ? "monthly" : "annual";
      if (state.mode === "monthly" && state.year === state.startYear && state.month < state.startMonth) {
        state.month = state.startMonth;
      }
      syncNavigationUI();
      loadDashboard();
    });

    document.getElementById("select-year").addEventListener("change", async (e) => {
      if (e.target.value === ADD_NEXT_YEAR_VALUE) {
        await handleAddNextYear();
        return;
      }
      if (e.target.value === CONFIG_YEARS_VALUE) {
        renderYearOptions();
        await openYearsConfigModal();
        return;
      }
      const prevYear = state.year;
      const nextYear = Number(e.target.value);
      state.year = nextYear;
      if (nextYear > prevYear) {
        state.month = nextYear === state.startYear ? state.startMonth : 1;
      } else if (nextYear < prevYear) {
        state.month = 12;
      } else if (state.year === state.startYear && state.month < state.startMonth) {
        state.month = state.startMonth;
      }
      syncNavigationUI();
      loadDashboard();
    });

    document.getElementById("btn-config-years").addEventListener("click", openYearsConfigModal);
    document.getElementById("form-add-specific-year").addEventListener("submit", handleAddSpecificYear);
    document.getElementById("btn-confirm-remove-year").addEventListener("click", handleConfirmRemoveYear);

    document.getElementById("btn-prev-year").addEventListener("click", () => {
      const idx = state.availableYears.indexOf(state.year);
      if (idx > 0) {
        state.year = state.availableYears[idx - 1];
        state.month = 12;
        syncNavigationUI();
        loadDashboard();
      }
    });

    document.getElementById("btn-next-year").addEventListener("click", async () => {
      const idx = state.availableYears.indexOf(state.year);
      if (idx >= 0 && idx < state.availableYears.length - 1) {
        state.year = state.availableYears[idx + 1];
        state.month = state.year === state.startYear ? state.startMonth : 1;
        syncNavigationUI();
        loadDashboard();
      } else {
        await handleAddNextYear();
      }
    });

    // Ações principais
    document.getElementById("btn-new-tx-side").addEventListener("click", openNewTransactionModal);
    document.getElementById("btn-new-tx-top").addEventListener("click", openNewTransactionModal);
    document.getElementById("btn-open-settings").addEventListener("click", openSettingsModal);

    document.querySelectorAll("[data-close-modal]").forEach((btn) => {
      btn.addEventListener("click", () => closeModal(btn.dataset.closeModal));
    });

    // Botões de solução automática no modal de arquivo em uso / Excel aberto
    document.getElementById("btn-resolve-excel-lock").addEventListener("click", () => executeResolveAndRetry(true));
    document.getElementById("btn-retry-only-lock").addEventListener("click", () => executeResolveAndRetry(false));

    // Formulário de lançamento
    document.querySelectorAll("[data-tx-type]").forEach((btn) => {
      btn.addEventListener("click", () => {
        setTransactionTypeUI(btn.dataset.txType);
        saveTxDraft();
      });
    });

    [
      "tx-data", "tx-valor", "tx-categoria", "tx-descricao", "tx-status",
      "tx-forma-pagamento", "tx-banco-cartao", "tx-parcelado", "tx-num-parcelas", "tx-modo-valor",
    ].forEach((id) => {
      const el = document.getElementById(id);
      if (el) {
        el.addEventListener("input", saveTxDraft);
        el.addEventListener("change", saveTxDraft);
      }
    });

    document.getElementById("btn-clear-draft").addEventListener("click", () => {
      clearTxDraft();
      resetNewTxFields();
    });

    document.getElementById("tx-forma-pagamento").addEventListener("change", () => syncPaymentConditionalFields());
    document.getElementById("tx-parcelado").addEventListener("change", () => syncPaymentConditionalFields());
    document.getElementById("tx-num-parcelas").addEventListener("input", updateInstallmentPreview);
    document.getElementById("tx-valor").addEventListener("input", updateInstallmentPreview);
    document.getElementById("tx-modo-valor").addEventListener("change", updateInstallmentPreview);
    document.getElementById("tx-data").addEventListener("change", updateInstallmentPreview);

    document.getElementById("form-transaction").addEventListener("submit", handleSaveTransaction);
    document.getElementById("btn-confirm-delete").addEventListener("click", handleConfirmDelete);

    document.getElementById("btn-quick-add-cat").addEventListener("click", () => openQuickAdd("category", "tx"));
    document.getElementById("btn-quick-add-bank").addEventListener("click", () => openQuickAdd("bank", "tx"));
    document.getElementById("btn-rec-quick-add-cat").addEventListener("click", () => openQuickAdd("category", "recurring"));
    document.getElementById("btn-rec-quick-add-bank").addEventListener("click", () => openQuickAdd("bank", "recurring"));
    document.getElementById("form-quick-add").addEventListener("submit", handleQuickAddSubmit);

    // Movimentações entre Bancos & Dinheiro Físico
    document.getElementById("btn-open-transfer").addEventListener("click", openTransferModal);
    document.getElementById("btn-toggle-transfers-history").addEventListener("click", () => {
      document.getElementById("transfers-history-box").classList.toggle("hidden");
    });
    document.getElementById("btn-swap-transfer").addEventListener("click", () => {
      const o = document.getElementById("transfer-origem");
      const d = document.getElementById("transfer-destino");
      const tmp = o.value;
      o.value = d.value;
      d.value = tmp;
    });
    document.getElementById("form-transfer").addEventListener("submit", handleSaveTransfer);

    // Aba Custos e Receitas Fixas Mensais
    document.getElementById("btn-new-recurring").addEventListener("click", () => openRecurringModal(null));
    document.querySelectorAll("[data-rec-type]").forEach((btn) => {
      btn.addEventListener("click", () => setRecurringTypeUI(btn.dataset.recType));
    });
    document.getElementById("rec-forma-pagamento").addEventListener("change", () => syncRecurringBankField());
    document.getElementById("rec-data-inicio").addEventListener("change", updateRecurringSchedulePreview);
    document.getElementById("rec-data-inicio").addEventListener("input", updateRecurringSchedulePreview);
    document.getElementById("form-recurring").addEventListener("submit", handleSaveRecurring);
    document.getElementById("btn-confirm-delete-recurring").addEventListener("click", handleConfirmDeleteRecurring);
    document.getElementById("rec-search").addEventListener("input", debounce(renderRecurringList, 120));
    document.querySelectorAll("[data-rec-filter]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.recurringFilter = btn.dataset.recFilter;
        document.querySelectorAll("[data-rec-filter]").forEach((b) =>
          b.classList.toggle("active", b.dataset.recFilter === state.recurringFilter)
        );
        renderRecurringList();
      });
    });

    // Filtros e ordenação da tabela de lançamentos
    document.getElementById("tx-search").addEventListener("input", debounce(renderTransactionsTable, 120));
    document.getElementById("tx-sort").addEventListener("change", renderTransactionsTable);
    document.getElementById("btn-toggle-tx-filters").addEventListener("click", () => {
      document.getElementById("tx-advanced-filters").classList.toggle("hidden");
    });
    ["tx-filter-type", "tx-filter-category", "tx-filter-payment", "tx-filter-bank", "tx-filter-status"].forEach((id) => {
      const el = document.getElementById(id);
      if (el) el.addEventListener("change", renderTransactionsTable);
    });
    document.getElementById("btn-clear-tx-filters").addEventListener("click", () => {
      document.getElementById("tx-search").value = "";
      document.getElementById("tx-sort").value = "date_desc";
      document.getElementById("tx-filter-type").value = "Todos";
      document.getElementById("tx-filter-category").value = "Todos";
      document.getElementById("tx-filter-payment").value = "Todos";
      document.getElementById("tx-filter-bank").value = "Todos";
      document.getElementById("tx-filter-status").value = "Todos";
      renderTransactionsTable();
    });
    document.querySelectorAll("th[data-sort-col]").forEach((th) => {
      th.addEventListener("click", () => {
        const sel = document.getElementById("tx-sort");
        if (th.dataset.sortCol === "date") {
          sel.value = sel.value === "date_desc" ? "date_asc" : "date_desc";
        } else if (th.dataset.sortCol === "value") {
          sel.value = sel.value === "value_desc" ? "value_asc" : "value_desc";
        }
        renderTransactionsTable();
      });
    });

    // Configurações Gerais
    document.getElementById("btn-pick-db-dir").addEventListener("click", () => pickFolderIntoInput("cfg-database-dir"));
    document.getElementById("btn-pick-sync-excel").addEventListener("click", () => handleSyncExistingExcel(false));
    document.getElementById("btn-save-settings").addEventListener("click", handleSaveSettings);
    document.getElementById("btn-confirm-restore-backup").addEventListener("click", handleConfirmRestoreBackup);

    document.getElementById("btn-open-db-dir").addEventListener("click", () => API.openSystemPath("database").catch(handleError));
    document.getElementById("btn-open-od-dir").addEventListener("click", () => API.openSystemPath("onedrive").catch(handleError));
    document.getElementById("btn-open-backups-dir").addEventListener("click", () => API.openSystemPath("backups").catch(handleError));
    document.getElementById("btn-open-excel-file").addEventListener("click", () => API.openSystemPath("excel").catch(handleError));

    document.getElementById("btn-confirm-delete-bank").addEventListener("click", handleConfirmDeleteBank);

    const handleAddBankFromSettings = async () => {
      const inp = document.getElementById("new-bank-input");
      const closingInp = document.getElementById("new-bank-closing-input");
      const name = inp.value.trim();
      const rawClosing = closingInp.value.trim();
      const closingDay = rawClosing === "" ? null : Number(rawClosing);
      if (!name) return;
      try {
        const res = await API.addBank(name, closingDay);
        state.banks = res.banks || [];
        state.cardClosingDays = res.card_closing_days || {};
        state.editingBankName = null;
        inp.value = "";
        closingInp.value = "";
        renderSettingsBanksList(state.banks, state.cardClosingDays);
        renderCardFilterPills();
        if (state.activeSheet) await loadDashboard();
        showToast(
          closingDay
            ? `Cartão "${res.bank}" cadastrado (fecha dia ${String(closingDay).padStart(2, "0")})!`
            : `Cartão "${res.bank}" cadastrado com sucesso!`,
          "success"
        );
      } catch (err) {
        handleError(err);
      }
    };

    document.getElementById("btn-add-bank").addEventListener("click", handleAddBankFromSettings);
    ["new-bank-input", "new-bank-closing-input"].forEach((id) => {
      const el = document.getElementById(id);
      if (el) {
        el.addEventListener("keydown", (ev) => {
          if (ev.key === "Enter") {
            ev.preventDefault();
            handleAddBankFromSettings();
          }
        });
      }
    });
  }

  document.addEventListener("DOMContentLoaded", () => {
    bindEvents();
    bootApplication();
  });
})();
