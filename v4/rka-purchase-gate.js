/* global Excel, Office, getSetting, setSetting, saveSettings, verifyAdminPin */
(() => {
  "use strict";

  const COPY_WAIT_MS = 10000;
  const RECEIPT_VALID_MS = 15 * 60 * 1000;
  const RKA_ORIGIN = "https://rka-keuangan-statistik.ilhamroni-k.chatgpt.site";
  const RKA_RECEIPT_KEY = {"kty":"EC","x":"7lA4s9JgFjvpjdqmmk2-np8DH6fylp7eWVKO6KTUHOA","y":"ciRJJkoh1JcpYC0gGIXyCwNRHNBSYkonxcWfdGhTdmQ","crv":"P-256"};
  const EXCHANGE_KEY = "hitunganV4.rkaCopyRequest";
  const ADMIN_VALID_MS = 5 * 60 * 1000;
  const ADMIN_LOG = "hitunganV4.rkaPurchaseOverrides";
  const STOCK_MINIMUM = 4;
  const packages = [
    ["TELKOMSEL", "7GB/5H"], ["SMARTFREN", "UNLI 1GB/7H"], ["AXIS", "5GB/5H"],
    // AXIS 5,5GB/3H discontinued from mandatory restock; keep regular inventory intact.
    ["AXIS", "6GB/1H"], ["AXIS", "8,5GB/3H"],
    ["TRI", "12GB/7H"], ["AXIS", "5GB/2H"], ["SMARTFREN", "UNLI 2GB/7H"],
    ["TELKOMSEL", "6GB/2H"], ["TRI", "4GB/3H"], ["IM3", "5/2H"],
  ];
  const operators = new Set(["AXIS", "SMARTFREN", "TELKOMSEL", "IM3", "TRI", "XL", "PERDANA"]);
  const watched = new Map(packages.map(([operator, name]) => [itemKey(operator, name), operator + " " + name]));
  const el = id => document.getElementById(id);
  let snapshot, exchange, clearance, refreshPending, actionBusy, message = "";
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

  function prepareExchange(view) {
    const key = fingerprint(view);
    if (exchange?.fingerprint === key) return exchange;
    try {
      const cached = JSON.parse(sessionStorage.getItem(EXCHANGE_KEY));
      if (cached?.fingerprint === key && /^[a-f0-9-]{36}$/i.test(cached.nonce)) {
        exchange = cached;
        return exchange;
      }
    } catch (_) {}
    exchange = {fingerprint:key, nonce:crypto.randomUUID()};
    try { sessionStorage.setItem(EXCHANGE_KEY,JSON.stringify(exchange)); } catch (_) {}
    return exchange;
  }

  function invalidateExchange() {
    exchange = null;
    try { sessionStorage.removeItem(EXCHANGE_KEY); } catch (_) {}
  }

  function decode(value) {
    return Uint8Array.from(atob(value.replace(/-/g,"+").replace(/_/g,"/")), c => c.charCodeAt(0));
  }

  async function verifyReceipt(code) {
    const token = String(code ?? "").trim();
    if (!/^[-\w]{1,4096}\.[-\w]{86}$/.test(token)) throw new Error("Tempel kode konfirmasi dari halaman Belanja di RKA.");
    const [body, signature] = token.split(".");
    const key = await crypto.subtle.importKey("jwk",RKA_RECEIPT_KEY,{name:"ECDSA",namedCurve:"P-256"},false,["verify"]);
    const valid = await crypto.subtle.verify({name:"ECDSA",hash:"SHA-256"},key,decode(signature),new TextEncoder().encode(body));
    if (!valid) throw new Error("Kode konfirmasi RKA tidak valid.");
    const value = JSON.parse(new TextDecoder().decode(decode(body)));
    const now = Date.now();
    if (value?.kind !== "receipt" || !Number.isSafeInteger(value.at) ||
      value.at > now + 60000 || now - value.at >= RECEIPT_VALID_MS) {
      throw new Error("Kode konfirmasi sudah kedaluwarsa. Salin Belanja lagi di RKA.");
    }
    return value;
  }

  async function acceptReceipt(code) {
    const receipt = await verifyReceipt(code);
    if (refreshPending) await refreshPending;
    const view = await refresh();
    const required = mandatory(view);
    const current = exchange;
    if (!required.length || current?.nonce !== receipt.nonce || current.fingerprint !== fingerprint(view)) {
      throw new Error("Konfirmasi ini untuk stok atau sheet yang berbeda. Buka Belanja di RKA dari panel ini.");
    }
    const items = Array.isArray(receipt.items) ? new Map(receipt.items.map(row=>[row.key,row])) : new Map();
    if (items.size !== required.length || required.some(row => {
      const item = items.get(row.key);
      return !count(row.stock) || item?.stock !== row.stock || !count(item.qty) || item.qty === 0;
    })) throw new Error("Konfirmasi RKA belum mencakup semua paket Wajib Belanja.");
    const readyAt = Math.min(receipt.at,Date.now()) + COPY_WAIT_MS;
    clearance = {method:"copy",fingerprint:current.fingerprint,readyAt,expiresAt:receipt.at + RECEIPT_VALID_MS,items};
    el("rkaReceiptCode").value = "";
    el("rkaReceiptDetails").open = false;
    message = "";
    render();
    setTimeout(render,Math.max(0,readyAt-Date.now()));
    return receipt.nonce;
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
    const canOpen = required.length > 0 && required.every(row => count(row.stock));
    panel.hidden = !rows.length && !message;
    el("rkaPurchaseRows").replaceChildren(...rows.map(row => {
      const li = document.createElement("li");
      const qty = allowed?.items?.get(row.key)?.qty;
      const cells = snapshot.name + "!" + row.readings.map(reading => reading.cell).join(", ");
      const buy = " · Wajib belanja" + (qty > 0 ? " " + qty + " pcs" : "");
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
      message || (blocked ? (canOpen ? "Buka Belanja di RKA, lalu klik Salin Belanja di sana." :
        "Periksa nama paket ganda di worksheet atau gunakan Izin Admin.") : "");
    const form = el("newDayForm");
    const secured = form.classList.contains("security-disabled");
    const link = el("rkaOpenPurchase");
    link.hidden = secured || !canOpen || Boolean(allowed);
    const fallback = el("rkaReceiptDetails");
    fallback.hidden = link.hidden;
    if (!link.hidden) {
      const run = prepareExchange(snapshot);
      const url = new URL("/hitungan-belanja",RKA_ORIGIN);
      url.searchParams.set("excel",run.nonce);
      url.searchParams.set("stok",JSON.stringify(required.map(({key,stock})=>[key,stock])));
      link.href = url.href;
    }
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
          invalidateExchange();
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
    invalidateExchange();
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

  Office.onReady(info => {
    if (info.host !== Office.HostType.Excel || !el("rkaPurchaseGate")) return;
    el("menuEmployeeBtn").addEventListener("click", () => refresh().catch(showError));
    el("sheetName").addEventListener("input", render);
    el("rkaReceiptApply").addEventListener("click", () => acceptReceipt(el("rkaReceiptCode").value).catch(showError));
    window.addEventListener("message", event => {
      if (event.origin !== RKA_ORIGIN || event.data?.type !== "rka-copy-receipt") return;
      return acceptReceipt(event.data.receipt).then(nonce=>{
        event.source?.postMessage({type:"rka-copy-accepted",nonce},RKA_ORIGIN);
      }).catch(showError);
    });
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
