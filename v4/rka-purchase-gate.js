/* global Excel, Office, getSetting, setSetting, saveSettings, verifyAdminPin */
(() => {
  "use strict";

  const COPY_WAIT_MS = 10000;
  const SYNC_WAIT_MS = 120000;
  const PLAN_VALID_MS = 15 * 60 * 1000;
  const ADMIN_VALID_MS = 5 * 60 * 1000;
  const ADMIN_LOG = "hitunganV4.rkaPurchaseOverrides";
  const STOCK_MINIMUM = 4;
  const packages = [
    ["TELKOMSEL", "7GB/5H"], ["SMARTFREN", "UNLI 1GB/7H"], ["AXIS", "5GB/5H"],
    ["AXIS", "5,5GB/3H"], ["AXIS", "6GB/1H"], ["AXIS", "8,5GB/3H"],
    ["TRI", "12GB/7H"], ["AXIS", "5GB/2H"], ["SMARTFREN", "UNLI 2GB/7H"],
    ["TELKOMSEL", "6GB/2H"], ["TRI", "4GB/3H"], ["IM3", "5/2H"],
  ];
  const operators = new Set(["AXIS", "SMARTFREN", "TELKOMSEL", "IM3", "TRI", "XL", "PERDANA"]);
  const watched = new Map(packages.map(([operator, name]) => [itemKey(operator, name), operator + " " + name]));
  const el = id => document.getElementById(id);
  let snapshot, plan, clearance, refreshPending, dialog, actionBusy, message = "";
  let ownsDisabled = false;

  function normalized(value) {
    return String(value ?? "").toUpperCase().replace(/SMARTFRE+N/g, "SMARTFREN")
      .replace(/\s+/g, "").replace(/,/g, ".");
  }

  function itemKey(operator, variant) {
    const category = normalized(operator);
    const label = normalized(variant);
    const name = label.startsWith(category + "/") ? label.slice(category.length + 1) : label;
    return category + "/" + (category === "IM3" && name === "5GB/2H" ? "5/2H" : name);
  }

  const count = value => Number.isSafeInteger(value) && value >= 0;
  const mandatory = view => view.rows.filter(row => row.required);
  const fingerprint = view => JSON.stringify([view.id, mandatory(view).map(row => [row.key, row.stocks])]);
  const normalizeSheetName = value => String(value ?? "").trim().toLowerCase();

  function readRows(grid) {
    const found = new Map();
    let operator = "";
    for (const [index, [name, , , , stock]] of grid.entries()) {
      const label = normalized(name);
      if (operators.has(label)) {
        operator = label;
        continue;
      }
      if (!operator) continue;
      const key = itemKey(operator, name);
      if (!watched.has(key)) continue;
      const blank = stock === "" || stock === null;
      if (!found.has(key)) found.set(key, []);
      found.get(key).push({cell:"E" + (index + 5), stock:blank ? 0 : count(stock) ? stock : null, blank});
    }
    return Array.from(found, ([key, readings]) => {
      const stocks = readings.map(row => row.stock);
      const duplicate = readings.length > 1;
      const stock = duplicate && !stocks.every(value => value === 0) ? null : stocks[0];
      const required = stocks.some(value => count(value) && value <= STOCK_MINIMUM);
      return {key, name:watched.get(key), readings, stocks, stock, required, duplicate};
    })
      .filter(row => row.stock === null || row.required)
      .sort((a, b) => a.key.localeCompare(b.key));
  }

  async function readStock() {
    return Excel.run(async context => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/id,items/name,items/position");
      await context.sync();
      if (!sheets.items.length) throw new Error("Workbook belum memiliki worksheet.");
      const latest = sheets.items.reduce((a,b) => a.position < b.position ? a : b);
      const range = latest.getRange("A5:E75");
      range.load("values");
      await context.sync();
      return {id:String(latest.id), name:latest.name, rows:readRows(range.values)};
    });
  }

  function acceptPlan(value) {
    if (value?.ok !== true || !Array.isArray(value.items)) throw new Error("Daftar belanja RKA tidak lengkap.");
    const items = new Map();
    for (const row of value.items) {
      if (typeof row?.category !== "string" || typeof row.name !== "string") continue;
      const key = itemKey(row.category, row.name);
      if (!watched.has(key)) continue;
      const {qty, stock, target} = row;
      items.set(key, items.has(key) || !count(target) ? null : {qty,stock,target});
    }
    plan = {items, expiresAt:Date.now() + PLAN_VALID_MS};
  }

  function quantity(row) {
    const item = plan?.expiresAt > Date.now() && plan.items.get(row.key);
    if (!item || !count(row.stock)) return null;
    return item.stock === row.stock && count(item.qty) ? item.qty : Math.max(0, item.target - row.stock);
  }

  function matchingClearance(view, target) {
    if (clearance?.fingerprint !== fingerprint(view) || clearance.expiresAt <= Date.now()) return null;
    if (clearance.target && clearance.target !== normalizeSheetName(target)) return null;
    return clearance;
  }

  function render() {
    const panel = el("rkaPurchaseGate");
    const button = el("createButton");
    if (!panel || !button) return;
    const rows = snapshot?.rows ?? [];
    const required = snapshot ? mandatory(snapshot) : [];
    const allowed = snapshot && matchingClearance(snapshot, el("sheetName").value);
    const remaining = allowed ? Math.ceil((allowed.readyAt - Date.now()) / 1000) : 0;
    const blocked = required.length > 0 && (!allowed || remaining > 0);
    const canCopy = required.length > 0 && required.every(row => quantity(row) > 0);
    panel.hidden = !rows.length && !message;
    el("rkaPurchaseRows").replaceChildren(...rows.map(row => {
      const li = document.createElement("li");
      const qty = quantity(row);
      const cells = snapshot.name + "!" + row.readings.map(reading => reading.cell).join(", ");
      const buy = " · Wajib belanja" + (qty > 0 ? " " + qty + " pcs" : " · Jumlah RKA perlu dikonfirmasi");
      if (row.duplicate && row.stock === null) {
        const low = row.readings.filter(reading => count(reading.stock) && reading.stock <= STOCK_MINIMUM);
        li.textContent = row.name + " · Nama paket ganda · " + cells +
          (row.required ? buy + " · " + low.map(reading => reading.cell + " " + reading.stock + " pcs").join(", ") : "");
      } else if (row.stock === null) {
        li.textContent = row.name + " · Stok akhir belum berupa angka bulat ≥ 0 · " + cells;
      } else {
        li.textContent = row.name + " · Stok " + row.stock + " pcs" + buy +
          (row.readings.some(reading => reading.blank) ? " · Sel stok kosong dihitung 0 · " + cells : "");
      }
      return li;
    }));
    el("rkaPurchaseStatus").textContent = remaining > 0 ? "Daftar disalin. Buat Sheet Baru tersedia dalam " + remaining + " detik." :
      allowed ? (allowed.method === "admin" ? "Izin Admin aktif untuk satu pembuatan sheet." : "Buat Sheet Baru sudah tersedia.") :
      message || (blocked ? "Salin daftar belanja RKA atau gunakan Izin Admin untuk melanjutkan." : "");
    const form = el("newDayForm");
    const secured = form.classList.contains("security-disabled");
    el("rkaSyncPurchase").hidden = !required.length;
    el("rkaCopyPurchase").hidden = !required.length;
    el("rkaSyncPurchase").disabled = secured || !required.length;
    el("rkaSyncPurchase").textContent = dialog ? "Hentikan sinkronisasi" : "Sinkron Belanja RKA";
    el("rkaSignIn").hidden = !required.length;
    el("rkaCopyPurchase").disabled = secured || actionBusy || !canCopy || Boolean(allowed);
    el("rkaAdminPurchase").hidden = !required.length;
    el("rkaApprovePurchase").disabled = secured || actionBusy || Boolean(allowed);
    if (blocked && !button.disabled) {
      button.disabled = true;
      ownsDisabled = true;
    } else if (!blocked && ownsDisabled && !secured &&
               !(typeof shiftCreationInProgress !== "undefined" && shiftCreationInProgress) &&
               !(typeof hbShiftPipelineBusy !== "undefined" && hbShiftPipelineBusy) &&
               !(typeof hbPjCreateBusy !== "undefined" && hbPjCreateBusy)) {
      button.disabled = false;
      ownsDisabled = false;
    }
  }

  function refresh() {
    if (!refreshPending) {
      refreshPending = readStock().then(current => {
        if (snapshot && fingerprint(snapshot) !== fingerprint(current)) {
          clearance = null;
          message = "";
        }
        snapshot = current;
        render();
        return current;
      }).finally(() => { refreshPending = null; });
    }
    return refreshPending;
  }

  function showError(error) {
    message = error?.message || String(error);
    render();
  }

  async function checkedClearance(target) {
    // Let any earlier display read finish, then check the live source again.
    if (refreshPending) await refreshPending;
    const view = await refresh();
    if (!mandatory(view).length) return {view, grant:null};
    const grant = matchingClearance(view, target);
    if (!grant || grant.readyAt > Date.now()) {
      throw new Error("Buat Sheet Baru menunggu Salin Belanja dan 10 detik, atau Izin Admin.");
    }
    return {view, grant};
  }

  window.preflightRkaPurchaseClearance = checkedClearance;
  window.requireRkaPurchaseClearance = async target => {
    const {view, grant} = await checkedClearance(target);
    if (!grant) return;
    clearance = null;
    if (grant.method === "admin") {
      const existing = getSetting(ADMIN_LOG);
      const entry = {at:new Date().toISOString(), source:view.name, target:String(target), reason:grant.reason,
        packages:mandatory(view).map(({name,stock,readings}) => ({name,stock,readings}))};
      setSetting(ADMIN_LOG, [...(Array.isArray(existing) ? existing.slice(-99) : []), entry]);
      try {
        await saveSettings();
      } catch (error) {
        setSetting(ADMIN_LOG, existing);
        clearance = grant;
        throw new Error("Izin Admin belum tercatat. Coba buat sheet lagi.");
      }
    }
  };

  async function copyText(text) {
    try {
      await navigator.clipboard.writeText(text);
      return;
    } catch (_) {
      const input = document.createElement("textarea");
      input.value = text;
      input.style.position = "fixed";
      input.style.opacity = "0";
      document.body.appendChild(input);
      try {
        input.select();
        if (!document.execCommand("copy")) throw new Error("Daftar belum tersalin. Coba Salin Belanja lagi.");
      } finally { input.remove(); }
    }
  }

  async function copyPurchase() {
    if (actionBusy || !snapshot) return;
    actionBusy = true;
    render();
    try {
      const initial = snapshot;
      const rows = mandatory(initial).map(row => ({name:row.name, qty:quantity(row)}));
      if (!rows.length || rows.some(row => !(row.qty > 0))) throw new Error("Muat jumlah belanja dari RKA terlebih dahulu.");
      await copyText(["Belanja paket", ...rows.map(row => row.name + " — " + row.qty + " pcs")].join("\n"));
      const copiedAt = Date.now();
      if (refreshPending) await refreshPending;
      const latest = await refresh();
      if (fingerprint(initial) !== fingerprint(latest)) throw new Error("Stok berubah saat menyalin. Salin ulang daftar belanja terbaru.");
      clearance = {method:"copy", fingerprint:fingerprint(latest), readyAt:copiedAt + COPY_WAIT_MS,
        expiresAt:copiedAt + PLAN_VALID_MS};
      message = "";
      setTimeout(render, COPY_WAIT_MS);
    } catch (error) { showError(error); }
    finally { actionBusy = false; render(); }
  }

  async function approvePurchase() {
    if (actionBusy) return;
    const input = el("rkaAdminPin");
    const pin = input.value;
    input.value = "";
    const reason = el("rkaAdminReason").value.trim();
    actionBusy = true;
    render();
    try {
      await verifyAdminPin(pin);
      if (refreshPending) await refreshPending;
      const view = await refresh();
      if (!mandatory(view).length) return;
      const now = Date.now();
      clearance = {method:"admin", fingerprint:fingerprint(view), readyAt:now, expiresAt:now + ADMIN_VALID_MS,
        target:normalizeSheetName(el("sheetName").value), reason};
      el("rkaAdminReason").value = "";
      el("rkaAdminPurchase").open = false;
      message = "";
    } catch (error) { showError(error); }
    finally { actionBusy = false; render(); }
  }

  function endSync(request, status) {
    if (dialog !== request) return;
    dialog = null;
    clearTimeout(request.timer);
    request.popup?.close();
    message = status;
    render();
  }

  function syncPlan() {
    if (dialog) {
      endSync(dialog, "Sinkronisasi dihentikan. Masuk ke RKA lalu coba lagi.");
      return;
    }
    const nonce = crypto.randomUUID();
    const url = new URL("./rka-belanja-dialog.html", location.href);
    url.searchParams.set("nonce", nonce);
    url.searchParams.set("v", "2");
    const request = {popup:null, timer:setTimeout(() => {
      endSync(request, "RKA belum mengirim daftar dalam 2 menit. Buka Masuk ke RKA, lalu coba lagi.");
    }, SYNC_WAIT_MS)};
    dialog = request;
    message = "Buka jendela RKA yang muncul. Jika diminta, masuk ke akun yang punya akses RKA.";
    render();
    Office.context.ui.displayDialogAsync(url.href, {height:55,width:45,displayInIframe:false}, result => {
      if (dialog !== request) {
        if (result.status === Office.AsyncResultStatus.Succeeded) result.value.close();
        return;
      }
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        endSync(request, "Jendela RKA tidak dapat dibuka. Buka Masuk ke RKA, lalu coba lagi.");
        return;
      }
      const popup = result.value;
      request.popup = popup;
      popup.addEventHandler(Office.EventType.DialogMessageReceived, event => {
        // Older hosts provide no origin for same-domain messages.
        if (dialog !== request || (event.origin && event.origin !== location.origin)) return;
        let value;
        try { value = JSON.parse(event.message); }
        catch (_) { return; }
        if (value?.type !== "rka-paket" || value.nonce !== nonce) return;
        try {
          acceptPlan(value.plan);
          endSync(request, "Daftar RKA dimuat. Periksa jumlah sebelum menyalin.");
        } catch (error) { endSync(request, error.message); }
      });
      popup.addEventHandler(Office.EventType.DialogEventReceived, () => {
        request.popup = null;
        endSync(request, "Jendela RKA tertutup sebelum daftar masuk. Buka Masuk ke RKA, lalu coba lagi.");
      });
    });
  }

  Office.onReady(info => {
    if (info.host !== Office.HostType.Excel || !el("rkaPurchaseGate")) return;
    el("menuEmployeeBtn").addEventListener("click", () => refresh().catch(showError));
    el("sheetName").addEventListener("input", render);
    el("rkaCopyPurchase").addEventListener("click", copyPurchase);
    el("rkaSyncPurchase").addEventListener("click", syncPlan);
    el("rkaApprovePurchase").addEventListener("click", approvePurchase);
    el("rkaAdminPin").addEventListener("keydown", event => {
      if (event.key === "Enter") { event.preventDefault(); approvePurchase(); }
    });
    el("rkaAdminReason").addEventListener("keydown", event => {
      if (event.key === "Enter") event.preventDefault();
    });
    setInterval(() => {
      if (el("employeeWorkspace").hidden) return;
      const busy = (typeof hbPjCreateBusy !== "undefined" && hbPjCreateBusy) ||
        (typeof hbShiftPipelineBusy !== "undefined" && hbShiftPipelineBusy);
      if (busy) return;
      if (snapshot && !el("rkaPurchaseGate").hidden && (clearance || ownsDisabled)) render();
    }, 1000);
    setInterval(() => {
      if (el("employeeWorkspace").hidden || actionBusy ||
          (typeof hbPjCreateBusy !== "undefined" && hbPjCreateBusy) ||
          (typeof hbShiftPipelineBusy !== "undefined" && hbShiftPipelineBusy)) return;
      refresh().catch(showError);
    }, 15000);
  });
})();
