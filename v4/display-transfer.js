"use strict";

// Tambahan untuk V4 yang sudah terpasang.
// Fitur ini BUKAN belanja: jumlah yang diinput dipindahkan dari gudang ke display.
// V2 tetap mengurus alur hari baru dan belanja. Setelah sheet baru selesai dibuat,
// script ini menambahkan jumlah transfer ke kolom F (JUMLAH AWAL display).
// Rumus workbook yang sudah ada kemudian menghitung L = perpindahan dan
// N = stok gudang akhir, sehingga stok gudang berkurang otomatis.

const displayTransferState = {
  open: false,
  sourceSheetName: "",
  items: []
};

let displayTransferWrapped = false;
let hbDisplayRecoveryBusy=false;
let displayTransferSubmitSnapshot=null;
const ROKOK_DISPLAY_INTENT_KEY="hitunganV4.rokokDisplayIntentV1";
let displayWrapTimer = null;
const ROKOK_DISPLAY_AUDIT_KEY="hitunganV4.rokokDisplayTransferAuditV1";
const ROKOK_DISPLAY_AUDIT_MAX=5; // Keep Office document settings small; last five shifts suffice for recovery.

Office.onReady((info) => {
  if (info.host !== Office.HostType.Excel) return;
  bindDisplayTransferUi();
  renderRokokTransferAudit();
  // V6.4.8: the main creation pipeline owns transfer application.
  displayTransferWrapped=true;
  // Recover ONLY an already-journaled, unfinished transfer for the LATEST
  // worksheet. Never create a new sheet or guess quantities from stock.
  setTimeout(()=>resumePendingRokokDisplayTransfer().catch(e=>
    showDisplayTransferMessage("Transfer Rokok belum terpulihkan: "+displayErrorText(e),true)),16000);
});

function bindDisplayTransferUi() {
  const toggle = document.getElementById("displayTransferToggle");
  const body = document.getElementById("displayTransferBody");
  const search = document.getElementById("displayTransferSearch");
  const list = document.getElementById("displayTransferList");

  if (!toggle || !body || !search || !list) return;

  toggle.addEventListener("click", async () => {
    const opening = body.hidden;
    if (opening) {
      body.hidden = false;
      displayTransferState.open = true;
      toggle.textContent = "Tutup";
      try {
        await loadDisplayTransferItems(false);
      } catch (e) {
        showDisplayTransferMessage(displayErrorText(e), true);
      }
    } else {
      // Hiding this panel must NOT delete amounts already entered.
      // Transfers are cleared only after a verified new sheet is created.
      captureDisplayTransferDraftFromDOM();
      body.hidden=true;
      displayTransferState.open=false;
      const count=displayTransferState.items.filter(item=>Number(item.qtyText)>0).length;
      toggle.textContent=count?"Buka ("+count+" terisi)":"Buka";
    }
  });

  search.addEventListener("input",()=>{captureDisplayTransferDraftFromDOM();renderDisplayTransferItems();});
  list.addEventListener("input", onDisplayTransferInput);
  list.addEventListener("change", onDisplayTransferInput);
  const form=document.getElementById("newDayForm");
  if(form)form.addEventListener("submit",event=>{
    captureDisplayTransferDraftFromDOM();
    // CAPTURE PHASE runs before V2's submit handler. V2 may clear/re-render
    // its form before it eventually invokes the async creation wrapper.
    displayTransferSubmitSnapshot={
      targetName:String(document.getElementById("sheetName")?.value||"").trim(),
      sourceSheetName:displayTransferState.sourceSheetName,
      items:displayTransferState.items.map(x=>({...x}))
    };
    const pending=displayTransferSubmitSnapshot.items.some(x=>String(x.qtyText||"").trim()!=="");
    if(pending&&!displayTransferWrapped){
      event.preventDefault();
      event.stopImmediatePropagation();
      showDisplayTransferMessage(
        "Transfer Rokok masih disiapkan oleh add-in. Pembuatan sheet DIBATALKAN supaya input tidak hilang; coba ulang setelah add-in siap.",true);
    }
  },true);
}

async function loadDisplayTransferItems(forceReload) {
  const list = document.getElementById("displayTransferList");
  if (list) list.innerHTML = '<div class="empty-list">Memuat daftar rokok...</div>';

  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const markers = ["A4", "I271", "A177"].map((address) => {
      const r = sheet.getRange(address);
      r.load("values");
      return r;
    });
    const range = sheet.getRange("A178:O238");

    sheet.load("name");
    range.load("values");
    await context.sync();

    if (typeof validateWorkbookTemplate === "function") {
      validateWorkbookTemplate(markers.map((r) => r.values[0][0]));
    }

    if (!forceReload && displayTransferState.sourceSheetName === sheet.name && displayTransferState.items.length) {
      return;
    }

    displayTransferState.sourceSheetName = sheet.name;
    displayTransferState.items = range.values
      .map((values, index) => ({
        row: index + 178,
        name: String(values[0] ?? "").trim(),
        oldCost: displayNumber(values[2]),
        displayEnding: displayNumber(values[6]),
        warehouseEnding: displayNumber(values[13]),
        qtyText: ""
      }))
      // Named cigarette rows may have a blank/zero old price yet contain
      // warehouse stock or a purchase entered in this shift. Never hide them.
      .filter((item) => item.name);
  });

  renderDisplayTransferItems();
  showDisplayTransferMessage(`Sumber stok: ${displayTransferState.sourceSheetName}`, false);
}

function renderDisplayTransferItems() {
  const list = document.getElementById("displayTransferList");
  const search = document.getElementById("displayTransferSearch");
  if (!list || !search) return;

  const query = String(search.value || "").trim().toLowerCase();
  const visible = displayTransferState.items.filter((item) => item.name.toLowerCase().includes(query));
  list.replaceChildren();

  if (!visible.length) {
    const empty = document.createElement("div");
    empty.className = "empty-list";
    empty.textContent = displayTransferState.items.length ? "Rokok tidak ditemukan." : "Belum ada daftar rokok.";
    list.appendChild(empty);
    updateDisplayTransferSummary();
    return;
  }

  visible.forEach((item) => {
    const row = document.createElement("article");
    row.className = "product-row";

    const name = document.createElement("div");
    name.className = "product-name";
    name.textContent = item.name;
    row.appendChild(name);

    const meta = document.createElement("div");
    meta.className = "product-meta";
    meta.textContent = `Display akhir: ${formatDisplayNumber(item.displayEnding)} | Gudang akhir: ${formatDisplayNumber(item.warehouseEnding)}`;
    row.appendChild(meta);

    const fields = document.createElement("div");
    fields.className = "purchase-fields";
    fields.style.gridTemplateColumns = "1fr";

    const label = document.createElement("label");
    label.textContent = "Jumlah dari gudang ke display";

    const input = document.createElement("input");
    input.type = "text";
    input.inputMode = "numeric";
    input.autocomplete = "off";
    input.placeholder = "0";
    input.value = item.qtyText;
    input.dataset.displayRow = String(item.row);
    input.setAttribute("aria-label", `Jumlah ${item.name} dari gudang ke display`);

    label.appendChild(input);
    fields.appendChild(label);
    row.appendChild(fields);
    list.appendChild(row);
  });

  updateDisplayTransferSummary();
}

function onDisplayTransferInput(event) {
  const input = event.target;
  if (!input.matches("input[data-display-row]")) return;

  const row = Number(input.dataset.displayRow);
  const item = displayTransferState.items.find((x) => x.row === row);
  if (!item) return;
  item.qtyText = input.value;
  updateDisplayTransferSummary();
}

function updateDisplayTransferSummary() {
  const summary = document.getElementById("displayTransferSummary");
  if (!summary) return;

  let count = 0;
  let total = 0;
  for (const item of displayTransferState.items) {
    const text = String(item.qtyText || "").trim();
    if (!text || !/^\d+$/.test(text)) continue;
    const qty = Number(text);
    if (qty > 0) {
      count += 1;
      total += qty;
    }
  }
  summary.textContent = count ? `Terisi: ${count} jenis rokok, total ${formatDisplayNumber(total)} ke display` : "Belum ada rokok yang dipindahkan ke display.";
}

function captureDisplayTransferDraftFromDOM(){
  const list=document.getElementById("displayTransferList");
  if(!list||typeof list.querySelectorAll!=="function")return;
  for(const input of list.querySelectorAll('input[data-display-row]')){
    const row=Number(input.dataset.displayRow);
    const item=displayTransferState.items.find(x=>x.row===row);
    if(item)item.qtyText=String(input.value||"");
  }
}

function collectDisplayTransfers(sourceName, purchaseData, targetName) {
  // Use the immutable form-submission snapshot first. Without this, V2
  // can replace/clear inputs before the asynchronous create wrapper runs.
  captureDisplayTransferDraftFromDOM();
  const snapshot=(displayTransferSubmitSnapshot&&
    (!displayTransferSubmitSnapshot.targetName||displayTransferSubmitSnapshot.targetName===String(targetName||"").trim()))
    ?displayTransferSubmitSnapshot:displayTransferState;
  const items=snapshot.items||[];
  if (!items.some(item=>String(item.qtyText||"").trim()!=="")) return [];
  if (!snapshot.sourceSheetName)
    throw new Error("Sumber Tambah Display belum dimuat. Buka daftar rokok lalu ulangi.");
  if (snapshot.sourceSheetName !== sourceName) {
    throw new Error(`Daftar tambah display berasal dari "${snapshot.sourceSheetName}", tetapi sheet aktif sekarang "${sourceName}". Muat ulang daftar Tambah Display.`);
  }

  const transfers = [];
  for (const item of items) {
    const text = String(item.qtyText || "").trim();
    if (!text) continue;
    if (!/^\d+$/.test(text)) {
      throw new Error(`Jumlah tambah display rokok "${item.name}" harus berupa angka bulat.`);
    }

    const qty = Number(text);
    if(!Number.isSafeInteger(qty))
      throw new Error('Jumlah Tambah Display "'+item.name+'" melebihi batas angka aman.');
    if (qty <= 0) continue;

    // Availability is checked against live source N and actual purchase inputs
    // before cloning, never against the cached list shown in the UI.
    transfers.push({ row: item.row, name: item.name, qty });
  }
  return transfers;
}

function readRokokTransferIntent(){
  const raw=typeof getSetting==="function"?getSetting(ROKOK_DISPLAY_INTENT_KEY):null;
  return raw&&typeof raw==="object"&&!Array.isArray(raw)?raw:null;
}
function hbDisplayInt(value,label){
  const n=value===""||value===null?0:value;
  if(typeof n!=="number"||!Number.isSafeInteger(n)||n<0)
    throw new Error(label+" bukan jumlah stok bulat nonnegatif.");
  return n;
}
function hbDisplayPurchaseMap(data){
  const map=new Map();
  const rows=data?.cigarettes||data?.rokok||[];
  if(!Array.isArray(rows))return map;
  for(const x of rows){
    const raw=String(x.qty??x.quantity??x.pcs??x.jumlah??"").trim();
    if(!raw)continue;
    const row=Number(x.row),qty=Number(raw);
    if(!/^\d+$/.test(raw)||!Number.isSafeInteger(qty)||!Number.isInteger(row)||row<178||row>238)
      throw new Error("Jumlah belanja Rokok tidak valid.");
    if(map.has(row))throw new Error("Belanja Rokok baris "+row+" tercatat ganda.");
    map.set(row,qty);
  }
  return map;
}
async function hbDisplaySaveIntent(intent){
  setSetting(ROKOK_DISPLAY_INTENT_KEY,intent);await saveSettings();
  renderRokokTransferAudit();
}
function hbDisplaySameIntent(a,b){
  if(!a||!b||a.target!==b.target||a.source!==b.source||
     !Array.isArray(a.rows)||!Array.isArray(b.rows))return false;
  const signature=rows=>JSON.stringify(rows.map(x=>[x.row,x.name,x.qty]).sort((x,y)=>x[0]-y[0]));
  return signature(a.rows)===signature(b.rows)&&
    (!a.sourceId||!b.sourceId||String(a.sourceId)===String(b.sourceId))&&
    (!a.targetId||!b.targetId||String(a.targetId)===String(b.targetId));
}
// An intent is redundant only if the completed audit proves the identical
// transfer, not merely the same date or total quantity.
function hbDisplayCompletedAudit(intent){
  if(!intent||!Array.isArray(intent.rows)||!intent.rows.length)return null;
  const seen=new Set();
  for(const row of intent.rows){
    if(!Number.isInteger(row.row)||row.row<178||row.row>238||seen.has(row.row)||
       !row.name||!Number.isSafeInteger(row.qty)||row.qty<=0)return null;
    seen.add(row.row);
  }
  const audit=getRokokTransferAudit(intent.target);
  if(!audit||audit.status!=="verified"||!hbDisplaySameIntent(intent,audit))return null;
  for(const item of intent.rows){
    const verified=audit.rows.find(x=>x.row===item.row);
    for(const key of ["before","expected","warehouse","bought"]){
      if(item[key]!==undefined&&verified[key]!==undefined&&item[key]!==verified[key])return null;
    }
  }
  return audit;
}
function hbDisplayCheckHistoricalIdentity(intent,audit,order){
  const index=order.findIndex(s=>s.name===intent.target);
  const target=order[index],source=order[index+1];
  if(index<1||!source||source.name!==intent.source||
     [intent.targetId,audit.targetId].some(id=>id&&String(id)!==String(target.id))||
     [intent.sourceId,audit.sourceId].some(id=>id&&String(id)!==String(source.id)))
    throw new Error("Identitas sheet historis '"+intent.target+"' / sumber tidak cocok dengan jurnal. Tidak ada stok yang diubah.");
}
async function hbDisplayResolveHistoricalIntent(intent,order){
  const audit=hbDisplayCompletedAudit(intent);
  if(!audit)throw new Error("Transfer historis '"+intent.target+"' belum memiliki audit terverifikasi yang identik. Admin perlu memeriksa jurnal; stok tidak diubah otomatis.");
  hbDisplayCheckHistoricalIdentity(intent,audit,order);
  // Settings-only cleanup: never replay, recalculate or unprotect history.
  await clearRokokTransferIntent(intent.target,true);
  return true;
}

async function clearRokokTransferIntent(target,allowVerifiedHistoricalResidue=false){
  const previous=readRokokTransferIntent();
  if(!previous||previous.target!==target)return;
  const audit=getRokokTransferAudit(target);
  if(!audit||audit.status!=="verified"||!hbDisplaySameIntent(previous,audit))
    throw new Error("Jurnal transfer "+target+" belum memiliki bukti verifikasi yang cocok.");
  // Office settings.remove is the supported deletion operation. Saving a
  // null value is not the same as removing a workbook setting.
  const settings=Office.context.document.settings;
  settings.remove(ROKOK_DISPLAY_INTENT_KEY);
  await saveSettings();
  if(typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();
  const remaining=readRokokTransferIntent();
  if(remaining&&hbDisplaySameIntent(previous,remaining)){
    // Some Excel Online clients restore stale document settings. For a
    // historical transfer with identical completed audit, this is redundant
    // metadata, not permission to replay the transfer.
    if(allowVerifiedHistoricalResidue&&hbDisplayCompletedAudit(remaining))return;
    throw new Error("Transfer "+target+" sudah cocok dengan stok, tetapi penghapusan status tertunda belum tersimpan di workbook. Tutup add-in pada perangkat lain lalu ulangi.");
  }
  if(remaining)
    throw new Error("Jurnal transfer berubah dari perangkat lain saat diverifikasi. Tidak ada stok baru yang ditambahkan.");
}
async function hbDisplayPrepareNewShift(target,sourceName,purchaseData,expectedSourceId){
  if(hbDisplayRecoveryBusy)throw new Error("Pemulihan transfer display sedang berlangsung.");
  const rawPrior=readRokokTransferIntent();
  let prior=rawPrior;
  const transfers=collectDisplayTransfers(sourceName,purchaseData,target);
  const purchase=hbDisplayPurchaseMap(purchaseData);
  const prepared=await Excel.run(async ctx=>{
    const ss=ctx.workbook.worksheets,src=ss.getActiveWorksheet();
    ss.load("items/id,items/name,items/position");src.load("id,name");
    const cells=transfers.map(x=>{
      const r=src.getRange("A"+x.row+":N"+x.row);r.load("values");return {x,r};
    });
    await ctx.sync();
    const order=[...ss.items].sort((a,b)=>a.position-b.position);
    if(src.name!==sourceName||String(src.id)!==String(expectedSourceId)||String(order[0]?.id)!==String(src.id))
      throw new Error("Sheet sumber transfer berubah; buka sheet terbaru.");
    if(prior&&ss.items.some(s=>s.name===prior.target)){
      const completed=hbDisplayCompletedAudit(prior);
      if(!completed||prior.target===order[0]?.name)
        throw new Error("V6.4.13: transfer '"+prior.target+"' masih membutuhkan verifikasi.");
      hbDisplayCheckHistoricalIdentity(prior,completed,order);
      prior=null; // Only ignore independently matched, already-completed history.
    }
    if(readRokokTransferAudit().some(x=>x.status==="pending"&&ss.items.some(s=>s.name===x.target)))
      throw new Error("Ada jurnal transfer display PENDING. Periksa/pulihkan sebelum membuat shift baru.");
    if(prior&&!transfers.length)
      throw new Error("Masih ada input display belum digunakan untuk '"+prior.target+"'. Isi kembali jumlahnya sebelum membuat sheet.");
    if(prior&&prior.source!==sourceName)
      throw new Error("Sumber input display tertunda berbeda; perlu pemeriksaan Admin.");
    const rows=cells.map(({x,r})=>{
      const v=r.values[0];
      if(String(v[0]??"").trim()!==x.name)throw new Error("Nama Rokok berubah pada A"+x.row);
      const before=hbDisplayInt(v[6],"G"+x.row+" sebelumnya");
      const warehouse=hbDisplayInt(v[13],"N"+x.row+" sebelumnya");
      const bought=purchase.get(x.row)||0;
      if(!Number.isSafeInteger(before+x.qty)||!Number.isSafeInteger(warehouse+bought)||x.qty>warehouse+bought)
        throw new Error("Stok gudang "+x.name+" tidak cukup/valid: tersedia "+(warehouse+bought)+", diminta "+x.qty);
      return {...x,before,expected:before+x.qty,warehouse,bought};
    });
    return {target,source:sourceName,sourceId:String(src.id),rows,status:"awaiting-sheet",createdAt:Date.now(),build:648};
  });
  if(!prepared.rows.length)return null;
  // Before V2 clones the source, persist the exact previous G/N and input.
  // On retry after a failed clone (no target exists), new explicit input
  // replaces the unused intent, never an existing worksheet's journal.
  await hbDisplaySaveIntent(prepared);
  return prepared;
}
async function hbDisplayAssertLatest(target,source,sourceId,targetId){
  return Excel.run(async ctx=>{
    const ss=ctx.workbook.worksheets;ss.load("items/id,items/name,items/position");
    await ctx.sync();
    const order=[...ss.items].sort((a,b)=>a.position-b.position);
    if(order[0]?.name!==target||order[1]?.name!==source||
       (sourceId&&String(order[1]?.id)!==String(sourceId))||
       (targetId&&String(order[0]?.id)!==String(targetId)))
      throw new Error("Target transfer bukan sheet terbaru dengan sumber yang tepat. Tidak aman mengubah stok.");
    return String(order[0].id);
  });
}
async function hbDisplayFinalizeNewShift(target){
  const intent=readRokokTransferIntent();
  if(intent&&intent.target===target){
    const audit=getRokokTransferAudit(target);
    if(!audit||audit.status!=="verified")throw new Error("Transfer display sheet baru belum terverifikasi.");
    await hbDisplayVerifyRows(audit);
    await clearRokokTransferIntent(target);
    showDisplayTransferMessage(audit.rows.length+" jenis Rokok / "+audit.rows.reduce((s,x)=>s+x.qty,0)+" pcs berhasil masuk display; F, L, N terverifikasi.",false);
  }
  resetDisplayTransferDrafts();renderRokokTransferAudit();
}
// Reconstruct a legacy intent only from its exact recorded transfer quantity
// AND two independently agreeing worksheets, never from a guessed quantity.
function hbDisplayLegacyRow(item,source,target,formulas){
  const row=item.row;
  if(!Number.isInteger(row)||row<178||row>238||!Number.isSafeInteger(item.qty)||item.qty<=0||item.qty%10!==0)
    throw new Error("Jumlah/baris jurnal transfer lama tidak valid: "+row);
  if(!item.name||String(source[0]??"").trim()!==item.name||String(target[0]??"").trim()!==item.name)
    throw new Error("Nama Rokok pada A"+row+" berbeda dengan jurnal lama.");
  const before=hbDisplayInt(source[6],"G"+row+" sumber");
  const warehouse=hbDisplayInt(source[13],"N"+row+" sumber");
  const bought=hbDisplayInt(target[14],"O"+row+" tujuan");
  const expected=before+item.qty;
  if(!Number.isSafeInteger(expected)||!Number.isSafeInteger(warehouse+bought)||item.qty>warehouse+bought)
    throw new Error("Stok tidak cukup untuk jurnal lama "+item.name);
  const plan={row,name:item.name,qty:item.qty,before,expected,warehouse,bought};
  const current=hbDisplayCheckRow(plan,target,formulas,true);
  // Current sheet may already contain sales. Never change its ending display.
  const ending=hbDisplayInt(target[6],"G"+row+" tujuan");
  if(ending>expected)throw new Error("Stok akhir G"+row+" melebihi stok awal yang dapat dibuktikan.");
  if(hbDisplayInt(target[11],"L"+row)!==current-before||
     hbDisplayInt(target[13],"N"+row)!==warehouse+bought-(current-before))
    throw new Error("L/N"+row+" belum konsisten; periksa stok sebelum pemulihan.");
  return plan;
}
async function hbDisplayMigrateLegacyIntent(intent){
  if(!intent||!Array.isArray(intent.rows)||!intent.rows.length)
    throw new Error("Jurnal transfer lama kosong/tidak valid.");
  const targetId=await hbDisplayAssertLatest(intent.target,intent.source,intent.sourceId,null);
  const migrated=await Excel.run(async ctx=>{
    const ss=ctx.workbook.worksheets,source=ss.getItem(intent.source),target=ss.getItem(intent.target);
    source.load("id");target.load("id");
    const seen=new Set();
    const refs=intent.rows.map(item=>{
      if(!Number.isInteger(item.row)||item.row<178||item.row>238||seen.has(item.row))
        throw new Error("Baris jurnal transfer lama tidak valid/duplikat.");
      seen.add(item.row);
      const address="A"+item.row+":O"+item.row;
      const old=source.getRange(address),now=target.getRange(address);
      old.load("values");now.load("values,formulas");
      return {item,old,now};
    });
    target.calculate(true);await ctx.sync();
    if(String(target.id)!==targetId||(intent.sourceId&&String(source.id)!==String(intent.sourceId)))
      throw new Error("Identitas sheet transfer lama berubah.");
    const rows=refs.map(({item,old,now})=>hbDisplayLegacyRow(item,old.values[0],now.values[0],now.formulas[0]));
    return {...intent,sourceId:String(source.id),targetId,rows,build:648,migratedAt:Date.now()};
  });
  // Persist verified baselines before attempting any stock write.
  await hbDisplaySaveIntent(migrated);
  return migrated;
}
async function hbDisplayResolveExistingLatest(){
  const order=await Excel.run(async ctx=>{
    const ws=ctx.workbook.worksheets;ws.load("items/id,items/name,items/position");await ctx.sync();
    return [...ws.items].sort((a,b)=>a.position-b.position).map(s=>({id:String(s.id),name:s.name}));
  });
  const latest=order[0]?.name;
  let intent=readRokokTransferIntent();
  let historicalResolved=false;
  if(intent&&intent.target!==latest&&order.some(s=>s.name===intent.target)){
    historicalResolved=await hbDisplayResolveHistoricalIntent(intent,order);
    intent=readRokokTransferIntent();
    if(intent&&hbDisplayCompletedAudit(intent)&&intent.target!==latest){
      hbDisplayCheckHistoricalIdentity(intent,hbDisplayCompletedAudit(intent),order);
      intent=null;
    }
  }
  const audit=getRokokTransferAudit(latest);
  if(intent?.target===latest){
    if(!audit&&intent.build!==648)intent=await hbDisplayMigrateLegacyIntent(intent);
    await applyDisplayTransfersToNewSheet(latest,intent.rows,intent.source,intent);
    const verified=getRokokTransferAudit(latest);
    if(verified?.status!=="verified")throw new Error("Jurnal display belum terverifikasi.");
    await clearRokokTransferIntent(latest);
  }else if(audit?.status==="pending"){
    await applyDisplayTransfersToNewSheet(latest,audit.rows,audit.source,null);
  }else if(!historicalResolved)return false;
  // Do NOT clear draft UI/snapshot for the next shift here.
  renderRokokTransferAudit();
  return true;
}
// Run in the primary creation pipeline, even if an outer wrapper is
// missing, installed late, or Office refreshed settings after its check.
async function hbDisplayReconcileInMainPipeline(){
  if(hbDisplayRecoveryBusy)throw new Error("Pemulihan display lain sedang berlangsung; input baru tidak diterapkan.");
  hbDisplayRecoveryBusy=true;
  try{
    if(typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();
    const state=await Excel.run(async ctx=>{
      const ss=ctx.workbook.worksheets,active=ss.getActiveWorksheet();
      ss.load("items/id,items/name,items/position");active.load("id,name");
      await ctx.sync();
      const sorted=[...ss.items].sort((a,b)=>a.position-b.position);
      return {activeId:String(active.id),latestId:String(sorted[0]?.id),latest:sorted[0]?.name,
        names:sorted.map(s=>s.name),order:sorted.map(s=>({id:String(s.id),name:s.name}))};
    });
    if(state.activeId!==state.latestId)
      throw new Error("Buka sheet terbaru '"+state.latest+"' sebelum membuat shift baru.");
    const resolved=await hbDisplayResolveExistingLatest();
    const remaining=readRokokTransferIntent();
    if(remaining&&state.names.includes(remaining.target)){
      const completed=hbDisplayCompletedAudit(remaining);
      if(!completed||remaining.target===state.latest)
        throw new Error("Status transfer "+remaining.target+" masih tertunda setelah pemulihan.");
      hbDisplayCheckHistoricalIdentity(remaining,completed,state.order);
    }
    if(resolved)showDisplayTransferMessage("Transfer lama terverifikasi. Input shift berikutnya tetap dipertahankan.",false);
    return resolved;
  }catch(e){
    showDisplayTransferMessage("V6.4.13 — "+displayErrorText(e),true);
    throw new Error("Pemulihan transfer sebelum sheet baru: "+displayErrorText(e));
  }finally{hbDisplayRecoveryBusy=false;}
}

async function hbDisplayRecoverBeforeCreate(){
  if(hbDisplayRecoveryBusy)throw new Error("Pemulihan transfer display masih berlangsung.");
  hbDisplayRecoveryBusy=true;
  let owns=false;
  try{
    if(typeof hbShiftPipelineBusy!=="undefined"){
      if(hbShiftPipelineBusy)throw new Error("Proses shift lain sedang berlangsung.");
      hbShiftPipelineBusy=true;owns=true;
    }
    if(typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();
    return await hbDisplayResolveExistingLatest();
  }finally{if(owns)hbShiftPipelineBusy=false;hbDisplayRecoveryBusy=false;}
}

async function resumePendingRokokDisplayTransfer(attempt=0){
  if(typeof getSetting!=="function"||getSetting("hitunganV4.enabled")!==true)return;
  if(hbDisplayRecoveryBusy)return;
  if((typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)||
     (typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress)||
     (typeof hbPjCreateBusy!=="undefined"&&hbPjCreateBusy)||
     (typeof hbFormulaAuditBusy!=="undefined"&&hbFormulaAuditBusy)||
     (typeof hbHistoricalLockAuditBusy!=="undefined"&&hbHistoricalLockAuditBusy)||
     (typeof minesRecoveryBusy!=="undefined"&&minesRecoveryBusy)||
     (typeof hbMarginColorBusy!=="undefined"&&hbMarginColorBusy)){
    if(attempt<5)setTimeout(()=>resumePendingRokokDisplayTransfer(attempt+1).catch(e=>
      showDisplayTransferMessage("Pemulihan transfer tertunda: "+displayErrorText(e),true)),8000);
    return;
  }
  hbDisplayRecoveryBusy=true;
  let owns=false;
  try{
    if(typeof hbShiftPipelineBusy!=="undefined"){hbShiftPipelineBusy=true;owns=true;}
    if(typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();
    if(await hbDisplayResolveExistingLatest()){
      if(typeof setSecurityStatus==="function")
        setSecurityStatus("TRANSFER ROKOK tertunda terverifikasi. Isian shift berikutnya tetap dipertahankan.",false);
    }
    renderRokokTransferAudit();
  }finally{if(owns)hbShiftPipelineBusy=false;hbDisplayRecoveryBusy=false;}
}

function readRokokTransferAudit(){
  const raw=typeof getSetting==="function"?getSetting(ROKOK_DISPLAY_AUDIT_KEY):null;
  return Array.isArray(raw)?raw.filter(x=>x&&typeof x==="object"):[];
}
async function saveRokokTransferAudit(entry){
  if(typeof setSetting!=="function"||typeof saveSettings!=="function")
    throw new Error("Mesin penyimpanan audit stok belum siap.");
  const all=readRokokTransferAudit().filter(x=>x.target!==entry.target);
  all.push(entry);
  setSetting(ROKOK_DISPLAY_AUDIT_KEY,all.slice(-ROKOK_DISPLAY_AUDIT_MAX));
  await saveSettings();
}
function getRokokTransferAudit(target){
  return readRokokTransferAudit().find(x=>x.target===target)||null;
}
function renderRokokTransferAudit(){
  const el=document.getElementById("rokokTransferAuditStatus");
  if(!el)return;
  const rows=readRokokTransferAudit().slice(-5).reverse();
  const unresolved=readRokokTransferIntent();
  const completed=hbDisplayCompletedAudit(unresolved);
  const note=unresolved
    ?(completed
      ?("AUDIT SELESAI: "+unresolved.target+". Status lama menunggu sinkronisasi; jangan tambahkan stok ulang. ")
      :("BELUM TERVERIFIKASI: "+unresolved.target+" ("+
       (unresolved.rows||[]).reduce((s,r)=>s+Number(r.qty||0),0)+
       " pcs). JANGAN buat sheet duplikat; periksa F atau hubungi Admin. "))
    :"";
  el.style.color=unresolved&&!completed?"#b42318":"#166534";
  el.textContent=note+(rows.length?rows.map(x=>
    x.target+": "+(x.status==="verified"?"TERVERIFIKASI":"PERLU DIPERIKSA")+
    " ("+x.rows.length+" barang, "+x.rows.reduce((s,r)=>s+Number(r.qty||0),0)+" pcs)"
  ).join(" | "):"Belum ada transfer Rokok terverifikasi.");
}
// A target-specific journal is written BEFORE any F-cell changes. If Excel
// rejects a later operation, retry checks baseline vs expected to prevent
// silently applying the same transfer twice.
function hbDisplayCheckRow(item,v,formulas,strict){
  const row=item.row;
  if(String(v[0]??"").trim()!==item.name)throw new Error("Nama Rokok A"+row+" berubah.");
  const current=hbDisplayInt(v[5],"F"+row);
  if(String(formulas[5]??"").startsWith("="))throw new Error("F"+row+" merupakan rumus, tidak boleh ditimpa.");
  if(current!==item.before&&current!==item.expected)
    throw new Error("F"+row+" terbaca "+current+", bukan "+item.before+" atau "+item.expected+". Jangan tambah dua kali.");
  if(strict){
    const k=hbDisplayInt(v[10],"K"+row),m=hbDisplayInt(v[12],"M"+row),o=hbDisplayInt(v[14],"O"+row);
    if(k!==item.before||m!==item.warehouse||o!==item.bought)
      throw new Error("Stok bawaan K/M atau belanja O"+row+" berbeda dari jurnal. Periksa sebelum mengubah F.");
    const normalize=x=>String(x??"").toUpperCase().replace(/\$/g,"").replace(/\s/g,"");
    if(normalize(formulas[11])!=="=F"+row+"-K"+row||
       normalize(formulas[13])!=="=M"+row+"-L"+row+"+O"+row)
      throw new Error("Rumus L/N"+row+" tidak sesuai acuan.");
  }
  return current;
}
async function hbDisplayVerifyRows(plan){
  await hbDisplayAssertLatest(plan.target,plan.source,plan.sourceId,plan.targetId);
  await Excel.run(async ctx=>{
    const sheet=ctx.workbook.worksheets.getItem(plan.target);
    const refs=plan.rows.map(item=>{
      const r=sheet.getRange("A"+item.row+":O"+item.row);r.load("values,formulas");return {item,r};
    });
    sheet.calculate(true);await ctx.sync();
    for(const {item,r} of refs){
      const v=r.values[0];
      const current=hbDisplayCheckRow(item,v,r.formulas[0],plan.build===648);
      if(current!==item.expected)throw new Error("F"+item.row+" belum sesuai jurnal: "+current+" ≠ "+item.expected);
      if(plan.build===648&&(v[11]!==item.qty||v[13]!==item.warehouse+item.bought-item.qty))
        throw new Error("Perpindahan L/N"+item.row+" belum sesuai jumlah transfer.");
    }
  });
}
async function applyDisplayTransfersToNewSheet(sheetName,transfers,sourceName,intent=null){
  if(!Array.isArray(transfers)||!transfers.length)return;
  const pw=requireSecret();
  let planned=getRokokTransferAudit(sheetName);
  if(planned){
    const signature=rows=>JSON.stringify(rows.map(x=>[x.row,x.name,x.qty]).sort((a,b)=>a[0]-b[0]));
    if(planned.source!==sourceName||signature(planned.rows)!==signature(transfers))
      throw new Error("Jurnal transfer sebelumnya berbeda. Jangan menambah dua kali.");
  }
  const targetId=await hbDisplayAssertLatest(sheetName,sourceName,intent?.sourceId||planned?.sourceId,planned?.targetId);
  if(!planned){
    if(intent?.build!==648)throw new Error("Tidak ada patokan stok transfer terverifikasi.");
    planned={...intent,targetId,status:"pending"};
    await saveRokokTransferAudit(planned);
  }
  if(planned.status==="verified"){
    await hbDisplayVerifyRows(planned);return;
  }
  await Excel.run(async ctx=>{
    const sheet=ctx.workbook.worksheets.getItem(sheetName);
    sheet.load("id,protection/protected");
    const marker=sheet.getRange("A1");marker.format.protection.load("locked");
    const refs=planned.rows.map(item=>{
      const r=sheet.getRange("A"+item.row+":O"+item.row);r.load("values,formulas");
      return {item,r};
    });
    await ctx.sync();
    if(String(sheet.id)!==targetId)throw new Error("Identitas sheet tujuan berubah.");
    const writes=refs.filter(({item,r})=>
      hbDisplayCheckRow(item,r.values[0],r.formulas[0],planned.build===648)===item.before&&item.expected!==item.before);
    const protectedBefore=sheet.protection.protected,wasFull=marker.format.protection.locked===true;
    let unlocked=false;
    try{
      if(writes.length&&protectedBefore){unlocked=true;sheet.protection.unprotect(pw);await ctx.sync();}
      for(const {item} of writes)sheet.getRange("F"+item.row).values=[[item.expected]];
      sheet.calculate(true);await ctx.sync();
    }finally{
      if(unlocked){
        // Restore existing protection mode even when the global setting changes.
        if(wasFull)fullLock(sheet,pw);else workingLock(sheet,pw);
        await ctx.sync();
      }
    }
  });
  await hbDisplayVerifyRows(planned);
  planned.status="verified";planned.verifiedAt=Date.now();
  await saveRokokTransferAudit(planned);
  renderRokokTransferAudit();
}
function resetDisplayTransferDrafts() {
  displayTransferSubmitSnapshot=null;
  displayTransferState.open = false;
  displayTransferState.sourceSheetName = "";
  displayTransferState.items = [];

  const body = document.getElementById("displayTransferBody");
  const toggle = document.getElementById("displayTransferToggle");
  const search = document.getElementById("displayTransferSearch");
  const list = document.getElementById("displayTransferList");
  const summary = document.getElementById("displayTransferSummary");
  const message = document.getElementById("displayTransferMessage");

  if (body) body.hidden = true;
  if (toggle) toggle.textContent = "Buka";
  if (search) search.value = "";
  if (list) list.replaceChildren();
  if (summary) summary.textContent = "";
  // Do NOT erase the success message: the panel is collapsed after create,
  // so a separate always-visible audit status remains for employees.
}

function showDisplayTransferMessage(text, isError) {
  const el = document.getElementById("displayTransferMessage");
  if (el){el.textContent = text || "";el.style.color = isError ? "#b42318" : "#5b6472";}
  if(isError){
    const audit=document.getElementById("rokokTransferAuditStatus");
    if(audit){audit.textContent="TRANSFER DISPLAY: "+text;audit.style.color="#b42318";}
  }
}

function displayNumber(value) {
  return typeof value === "number" && Number.isFinite(value) ? value : 0;
}

function formatDisplayNumber(value) {
  return new Intl.NumberFormat("id-ID", { maximumFractionDigits: 2 }).format(displayNumber(value));
}

function displayErrorText(error) {
  if (error && typeof error.message === "string") return error.message;
  return String(error || "Terjadi kesalahan.");
}
