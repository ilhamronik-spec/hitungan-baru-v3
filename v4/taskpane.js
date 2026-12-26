"use strict";

const V2_SCRIPT = "https://hitungan-baru-excel-ilham.bienbachthuatz2.chatgpt.site/taskpane.js";
const CFG = { enabled:"hitunganV4.enabled", pinHash:"hitunganV4.pinHash", secret:"hitunganV4.secret", version:"hitunganV4.version", globalUnlock:"hitunganV4.globalUnlockAll" };
const LEGACY_V3_SECRET_KEY = "hitunganV3.secret";
const WORK_AREA = "A1:AH400";
// The original 400-row work grid was stable in Excel Online. The larger
// A1:AH500 protection *readback* added in V6.3.3 produced Invalid API errors.
const FULL_LOCK_AREA="A1:AH400";
const FULL_LOCK_TAIL_AREA="A401:AH427";
const FULL_LOCK_PROBES=["A1","A12","D75","B178","F178","K238","D275","B400","B427"];
const LOCK_RANGES = [
  "B267","B269","B271:B275","G272:G275","B178:B238","C178:C238","F178:F238","K178:K238","L178:L238","M178:M238","N178:N238","O178:O238",
  "N163","B6:B75","C6:C75","D6:D75","F6:F75","G6:G75","H6:H75","M23","L50","K75","L75","H76:H79","B114:B116",
  "B145:B147","B163:B165","J168:J170","F171:F173","R249:R251","K145:K147","W143:W145","W157:W159","W129:W131","Y178","Y237"
];
let secret = null;
let relockTimer = null;
let v2Loaded = false;
let shiftCreationInProgress = false;
let adminSessionAuthenticated = false;
let adminGlobalUnmaskBusy = false;

// Compatibility with cached taskpane HTML: request the same-origin version
// check even if the older markup did not include it. Failure is non-blocking.
if(!window.hbHostedReleaseCheckInstalled){
  const releaseScript=document.createElement("script");
  releaseScript.src="./release-check.js?v=7";
  document.head.appendChild(releaseScript);
}
loadV2();

function loadV2(){
  const s=document.createElement("script");
  s.src=V2_SCRIPT;
  s.onload=()=>{ v2Loaded=true; installWrappers(); startSecurityUi(); };
  s.onerror=()=>setSecurityStatus("Gagal memuat mesin Hitungan Baru V2 dari hosting lama.",true);
  document.head.appendChild(s);
}

// V6.4.6: reset previous-shift transaction inputs on the new sheet only.
const HB_NEW_SHIFT_CLEAR_RANGES=["K7:K14","K31:K49"];
async function hbClearNewShiftInputs(ctx,sh,expectedName){
  if(sh.name!==expectedName)throw new Error("Reset K dibatalkan: identitas sheet baru tidak cocok.");
  const ranges=HB_NEW_SHIFT_CLEAR_RANGES.map(address=>({address,range:sh.getRange(address)}));
  for(const {range} of ranges)range.clear(Excel.ClearApplyTo.contents);
  await ctx.sync();
  for(const {range} of ranges)range.load("values,formulas");
  await ctx.sync();
  for(const {address,range} of ranges){
    const isBlank=grid=>grid.every(row=>row.every(v=>v===""||v===null));
    if(!isBlank(range.values)||!isBlank(range.formulas))
      throw new Error("Sheet '"+expectedName+"' sudah dibuat tetapi "+address+
        " belum kosong. Jangan buat sheet duplikat; periksa melalui Admin.");
  }
}

function installWrappers(){
  if(typeof createNewDaySheet!=="function") return setSecurityStatus("Fungsi V2 tidak ditemukan.",true);
  const originalCreate=createNewDaySheet;
  createNewDaySheet=async function(person,sheetName,purchaseData){
    if(typeof hbCatalogBusy!=="undefined"&&hbCatalogBusy)throw new Error("Pendaftaran produk masih berjalan.");
    if(window.hbOpening?.adminBusy())throw new Error("Admin sedang memperbarui transaksi/anggaran. Tunggu sampai selesai.");
    if(shiftCreationInProgress)throw new Error("Pembuatan sheet lain masih berlangsung. Tunggu sampai selesai.");
    shiftCreationInProgress=true;
    try{
    // A margin/mines repair might already be running from add-in startup.
    // Wait for that workbook batch to finish before reading formulas or
    // unprotecting the source for the V2 copy. Never launch two write paths.
    for(let attempt=0;attempt<30;attempt++){
      const maintenanceBusy=
        (typeof hbMarginColorBusy!=="undefined"&&hbMarginColorBusy)||
        (typeof hbHistoricalLockAuditBusy!=="undefined"&&hbHistoricalLockAuditBusy)||
        (typeof minesRecoveryBusy!=="undefined"&&minesRecoveryBusy)||
        (typeof adminGlobalUnmaskBusy!=="undefined"&&adminGlobalUnmaskBusy);
      if(!maintenanceBusy)break;
      if(attempt===29){
        throw new Error("Pembuatan sheet BELUM DIMULAI: Excel masih menyelesaikan pemeriksaan warna / penguncian. Tunggu sebentar, lalu coba lagi. Tidak ada sheet baru dibuat.");
      }
      await new Promise(resolve=>setTimeout(resolve,600));
    }
    if(!window.hbOpening||window.hbOpening.BUILD!=="6.4.23")
      throw new Error("Modul transaksi pembukaan belum termuat. Muat ulang add-in.");
    await window.hbOpening.pending();
    // Reconcile a stale display journal at the authoritative entry point,
    // under the existing creation lock, before checking source formulas.
    if(typeof hbDisplayReconcileInMainPipeline!=="function")
      throw new Error("V6.4.12: modul pemulihan display belum termuat.");
    await hbDisplayReconcileInMainPipeline();
    // Validate the SOURCE sheet while it is still locked, before opening
    // workbook structure or letting V2 clone/calculate another shift.
    if(typeof hbVerifySourceFormulas!=="function" ||
       typeof HB_FORMULA_GUARD_BUILD==="undefined"){
      throw new Error("Pembuatan sheet DIBLOKIR: mesin Pengaman Rumus belum termuat. Tutup dan buka ulang add-in.");
    }
    const formulaAudit=await hbVerifySourceFormulas(true);
    const pw=requireSecret();
    let sourceName="",sourceWasFull=false,displayPlan=null,openingEntry=null,openingStaged=false;
    const openingPlan=await window.hbOpening.prepare(formulaAudit,person,sheetName);
    if(typeof hbDisplayPrepareNewShift!=="function"||typeof applyDisplayTransfersToNewSheet!=="function")
      throw new Error("Mesin transfer Display Rokok belum siap. Muat ulang add-in.");
    await requireRkaPurchaseClearance(sheetName);
    // Snapshot and journal the inputs before V2 clones or clears its form.
    displayPlan=await hbDisplayPrepareNewShift(sheetName,formulaAudit.sheetName,purchaseData,formulaAudit.sheetId);
    try{
    await Excel.run(async c=>{
      const wb=c.workbook, src=wb.worksheets.getActiveWorksheet(),sheets=wb.worksheets;
      wb.protection.load("protected");
      src.load("id,name,protection/protected");
      const sourceMarker=src.getRange("A1");
      sourceMarker.format.protection.load("locked");
      sheets.load("items/name");
      await c.sync();
      sourceName=src.name;
      sourceWasFull=Boolean(src.protection.protected&&sourceMarker.format.protection.locked===true);
      if(sheets.items.some(sh=>String(sh.name).trim().toLowerCase()===
          String(sheetName).trim().toLowerCase())){
        throw new Error('Sheet "'+sheetName+'" SUDAH ADA. Jangan buat ulang karena dapat menyebabkan stok dan hitungan ganda. Periksa hasil sheet yang sudah terbuat.');
      }
      if(String(src.id)!==String(formulaAudit.sheetId)){
        throw new Error("PEMBUATAN SHEET DIBLOKIR: sheet aktif '"+src.name+
          "' bukan sheet TERBARU '"+formulaAudit.sheetName+
          "'. Buka tab '"+formulaAudit.sheetName+
          "' (paling kiri), lalu ulangi. Hanya rumus sheet terbaru yang diperiksa.");
      }
      await window.hbOpening.assertSource(c,src,openingPlan);
      await window.hbOpening.stage(openingPlan);
      openingStaged=true;
      if(wb.protection.protected) wb.protection.unprotect(pw);
      if(src.protection.protected) src.protection.unprotect(pw);
      await c.sync();
    });
    }catch(prepareError){
      // If unprotect succeeded but a later Excel synchronization failed,
      // the source must never be left open simply because V2 copy did not run.
      if(sourceName){
        try{await failClosedRecovery(sourceName,sheetName,pw,sourceWasFull);}
        catch(recoveryError){
          throw new Error("Persiapan sheet gagal: "+(prepareError.message||prepareError)+
            "; pemulihan kunci juga gagal: "+(recoveryError.message||recoveryError));
        }
      }
      if(openingStaged){try{await window.hbOpening.cancelUncreated(openingPlan);}catch(_){}}
      throw prepareError;
    }
    try{
      const result=await originalCreate(person,sheetName,purchaseData);
      if(displayPlan)await applyDisplayTransfersToNewSheet(sheetName,displayPlan.rows,displayPlan.source,displayPlan);
      let pricingResult={applied:[],skipped:[],alerts:[]};
      await Excel.run(async c=>{
        const wb=c.workbook, sheets=wb.worksheets, newest=sheets.getActiveWorksheet(), old=sheets.getItem(sourceName);
        wb.protection.load("protected"); newest.load("name,protection/protected"); old.load("protection/protected");
        await c.sync();
        if(newest.name!==sheetName)throw new Error("Sheet baru yang aktif bukan '"+sheetName+"'; harga pending tidak diterapkan untuk menghindari salah sheet.");
        if(newest.protection.protected) newest.protection.unprotect(pw);
        if(old.protection.protected) old.protection.unprotect(pw);
        if(typeof applyNextShiftPricing==="function"){
          pricingResult=await applyNextShiftPricing(c,newest,sourceName,purchaseData);
        }
        // The new sheet may be cloned from a full-locked sheet with ";;;".
        // Restore readable number text and unmask only the current work shift.
        await restoreMinesReadableNumbers(c,newest,true);
        await hbClearNewShiftInputs(c,newest,sheetName);
        // Daily inputs reset first; then one verified write of opening transactions.
        openingEntry=await window.hbOpening.apply(c,newest,openingPlan);
        newest.calculate(true);
        if(isGlobalUnlockMode()){
          // Mode admin persisten: sheet lama dan baru harus tetap terbuka.
          if(!wb.protection.protected) wb.protection.protect(pw);
        }else{
          fullLock(old,pw); workingLock(newest,pw);
          if(!wb.protection.protected) wb.protection.protect(pw);
        }
        await c.sync();
      });
      await window.hbOpening.commit(openingEntry);
      window.hbOpening.clearUi();
      // Register the shift in the primary creation pipeline, rather than relying
      // on a later optional wrapper that might not be installed yet.
      if(typeof registerNewShiftWorkWindow==="function"){
        await registerNewShiftWorkWindow(sheetName);
      }
      // Visual formatting must never turn successful sheet creation into
      // "creation failed". Apply afterwards and offer repair on any error.
      let marginColorWarning="";
      if(typeof hbMarginInstallNewSheet==="function"){
        try { await hbMarginInstallNewSheet(sheetName); }
        catch(e) {
          marginColorWarning=errText(e);
          if(typeof hbMarginQueueRetry==="function")hbMarginQueueRetry(12000);
        }
      }
      // If the outer shift wrapper is installed, keep pending entries intact
      // until the LAST worksheet readback verifies prices after all wrappers.
      // This avoids deleting schedules based on an intermediate Excel state.
      const finalPriceCheckPending=
        typeof shiftCreateWrapped!=="undefined"&&shiftCreateWrapped&&
        typeof verifyAndFinalizeNextShiftPricing==="function";
      if(pricingResult.applied.length && !finalPriceCheckPending &&
         typeof consumeEffectivePrices==="function"){
        await consumeEffectivePrices(pricingResult.applied,sheetName);
      }
      if(!finalPriceCheckPending && !pricingResult.applied.length &&
         typeof getNextShiftPriceChanges==="function" &&
         getNextShiftPriceChanges().length && !pricingResult.skipped.length){
        setSecurityStatus("PERINGATAN: "+getNextShiftPriceChanges().length+
          " harga masih pending sesudah sheet '"+sheetName+
          "' dibuat. Periksa status di Admin > Kelola Harga Jual.",true);
      }else if(marginColorWarning){
        setSecurityStatus("Sheet baru berhasil dibuat, tetapi warna margin belum diterapkan: "+marginColorWarning+". Periksa ulang melalui Menu Admin.",true);
      }else if(pricingResult.skipped.length){
        setSecurityStatus("PERINGATAN HARGA: "+pricingResult.skipped.join(", ")+" belum diterapkan; harga pending tetap tersimpan.",true);
      }else if(pricingResult.alerts.length){
        setSecurityStatus("PERINGATAN MARGIN < Rp1.000: "+pricingResult.alerts.join("; "),true);
      }else setSecurityStatus(
        isGlobalUnlockMode()
          ? "ADMIN BEBAS — hari baru selesai dan semua sheet tetap terbuka sampai dikunci kembali."
          : "AMAN — hari baru selesai, sheet lama full lock, struktur terkunci.",
        false
      );
      return result;
    }catch(err){
      // If cloning failed after the target was added, leave BOTH source
      // and target FULL LOCK, never reopen the historical source.
      try{
        await failClosedRecovery(sourceName,sheetName,pw,sourceWasFull);
      }catch(recoveryErr){
        throw new Error("Pembuatan sheet belum tuntas ("+
          (err.message||String(err))+"). PEMULIHAN PROTEKSI JUGA GAGAL: "+
          (recoveryErr.message||String(recoveryErr))+
          ". Jangan mengedit kedua sheet sampai Admin memeriksa proteksinya.");
      }
      if(openingStaged){try{await window.hbOpening.cancelUncreated(openingPlan);}catch(_){}}
      throw err;
    }
    }finally{
      shiftCreationInProgress=false;
    }
  };

  if(typeof repairActiveStorageFormulas==="function"){
    const originalRepair=repairActiveStorageFormulas;
    repairActiveStorageFormulas=async function(){
      const pw=requireSecret();
      await Excel.run(async c=>{ const sh=c.workbook.worksheets.getActiveWorksheet(); sh.load("protection/protected"); await c.sync(); if(sh.protection.protected) sh.protection.unprotect(pw); await c.sync(); });
      try{ return await originalRepair(); }
      finally{ await Excel.run(async c=>{ const sh=c.workbook.worksheets.getActiveWorksheet(); sh.load("protection/protected"); await c.sync(); if(sh.protection.protected) sh.protection.unprotect(pw); if(!isGlobalUnlockMode()) workingLock(sh,pw); await c.sync(); }); }
    };
  }
}

async function failClosedRecovery(sourceName,newName,pw,sourceWasFull=false){
  if(!sourceName)throw new Error("Identitas sheet sumber tidak tersedia.");
  const recovery=await Excel.run(async c=>{
    const wb=c.workbook,sheets=wb.worksheets;
    wb.protection.load("protected");
    sheets.load("items/id,items/name,items/protection/protected");
    await c.sync();
    const source=sheets.items.find(sh=>sh.name===sourceName);
    const created=sheets.items.find(sh=>sh.name===newName);
    if(!source)throw new Error('Sheet sumber "'+sourceName+'" tidak ditemukan.');
    // Never unprotect unrelated worksheets during error recovery.
    const targets=created?[source,created]:[source];
    for(const sh of targets){
      if(sh.protection.protected){
        sh.protection.unprotect(pw);
        await c.sync();
      }
      // Any already-created shift (even a partial one) becomes FULL LOCK
      // pending Admin review. The old source is NEVER a working sheet again.
      if(created || sourceWasFull)fullLock(sh,pw);
      else workingLock(sh,pw); // No new sheet: restore existing working shift.
    }
    if(!wb.protection.protected)wb.protection.protect(pw);
    await c.sync();
    return {created:Boolean(created),sourceId:source.id,targetId:created&&created.id};
  });
  if(recovery.created){
    await hbAssertFullLock(recovery.sourceId);
    await hbAssertFullLock(recovery.targetId);
    if(typeof setSecurityStatus==="function")
      setSecurityStatus("PEMULIHAN AMAN — sheet sumber dan sheet baru sementara FULL LOCK. Jangan buat duplikat; periksa hasil sheet baru melalui Admin.",true);
  }else if(sourceWasFull)await hbAssertFullLock(recovery.sourceId);
}

function startSecurityUi(){
  Office.onReady(async info=>{
    if(info.host!==Office.HostType.Excel) return;
    by("setupSecurityBtn").addEventListener("click",setupSecurity);
    by("adminUnlockAllSheetsBtn").addEventListener("click",adminUnlockAllSheets);
    by("adminLockAllSheetsBtn").addEventListener("click",adminLockAllSheets);
    by("adminUnlockSheetBtn").addEventListener("click",adminUnlockSheet);
    by("adminWorkingLockBtn").addEventListener("click",adminWorkingLock);
    by("adminFullLockBtn").addEventListener("click",adminFullLock);
    by("adminUnlockStructureBtn").addEventListener("click",adminUnlockStructure);
    by("adminLockStructureBtn").addEventListener("click",adminLockStructure);
    by("adminSyncBtn").addEventListener("click",adminSync);
    by("adminViewMinusBtn").addEventListener("click",adminViewMinus);
    by("adminHideMinusBtn").addEventListener("click",hideMinusPanel);
    setupRoleMenus();
    const enabled=getSetting(CFG.enabled)===true, saved=getSetting(CFG.secret);
    if(enabled&&saved){
      secret=saved;
      // Ask Office to reopen this task pane with this workbook when the
      // existing sideloaded add-in remains registered in the browser.
      // This does NOT sideload missing manifests and NEVER unprotects a sheet.
      configureDocumentAutoShow().catch(()=>{});
      setConfigured(true);
      setFormEnabled(true);
      try{
        if(isGlobalUnlockMode()){
          await restoreGlobalUnlockWindow();
          if(isGlobalUnlockMode()) await ensureAllSheetsUnlocked();
          await enforceStructure();
          setGlobalUnlockUi(isGlobalUnlockMode());
          setSecurityStatus(isGlobalUnlockMode()?"ADMIN BEBAS — sheet terbuka maksimal 1,5 jam.":"AMAN — batas buka semua sheet selesai; proteksi kembali aktif.",false);
        }else{
          setGlobalUnlockUi(false);
          await enforceStructure();
          setSecurityStatus("AMAN — struktur workbook terkunci. Pemeriksaan mines tersedia pada panel Penutup Angka Mines.",false);
        }
      }catch(e){setSecurityStatus(errText(e),true);}
    }
    else{ setConfigured(false); setFormEnabled(false); setGlobalUnlockUi(false); setSecurityStatus("Belum diaktifkan. Buat PIN admin terlebih dahulu.",true); }
  });
}

async function configureDocumentAutoShow(){
  const key="Office.AutoShowTaskpaneWithDocument";
  if(getSetting(key)===true)return;
  setSetting(key,true);
  await saveSettings();
}

async function setupSecurity(){
  const p1=by("setupPin").value,p2=by("setupPin2").value,old=by("oldPassword").value;
  if(!p1||p1.length<8)return setSecurityStatus("PIN admin minimal 8 karakter.",true);
  if(p1!==p2)return setSecurityStatus("PIN admin dan ulangannya tidak sama.",true);
  const legacy=getSetting(LEGACY_V3_SECRET_KEY), oldPw=legacy||old||null, newPw=randomSecret();
  try{
    await Excel.run(async c=>{
      const wb=c.workbook,sheets=wb.worksheets,active=sheets.getActiveWorksheet();
      wb.protection.load("protected"); sheets.load("items/id,items/name,items/position,items/protection/protected"); active.load("id"); await c.sync();
      if(wb.protection.protected){ if(!oldPw)throw new Error("Workbook sudah diproteksi. Isi password proteksi lama."); wb.protection.unprotect(oldPw); }
      for(const sh of sheets.items){ if(sh.protection.protected){ if(!oldPw)throw new Error(`Sheet "${sh.name}" sudah diproteksi. Isi password proteksi lama.`); sh.protection.unprotect(oldPw); } }
      await c.sync();
      const latest=sheets.items.reduce((a,b)=>Number(a.position)<Number(b.position)?a:b);
      for(const sh of sheets.items){if(sh.id===latest.id)workingLock(sh,newPw);else fullLock(sh,newPw);}
      wb.protection.protect(newPw); await c.sync();
    });
    setSetting(CFG.pinHash,await sha256(p1)); setSetting(CFG.secret,newPw); setSetting(CFG.enabled,true); setSetting(CFG.globalUnlock,false); setSetting(CFG.version,"4.3.0"); await saveSettings(); secret=newPw;
    by("setupPin").value="";by("setupPin2").value="";by("oldPassword").value="";setConfigured(true);setFormEnabled(true);setSecurityStatus("AMAN — V4 aktif. Hanya sheet terbaru=kerja; semua sheet lama=FULL LOCK.",false);
  }catch(e){setSecurityStatus(errText(e),true);}
}

function workingLock(sh,pw){
  const w=sh.getRange(WORK_AREA); w.format.protection.locked=false; w.format.protection.formulaHidden=false;
  for(const a of LOCK_RANGES){const r=sh.getRange(a);r.format.protection.locked=true;r.format.protection.formulaHidden=true;}
  // Do not conceal mines from external Excel integrations while a shift is active.
  for(const address of MINES_CELLS){sh.getRange(address).format.protection.formulaHidden=false;}
  sh.protection.protect({selectionMode:Excel.ProtectionSelectionMode.unlocked,allowFormatCells:false,allowFormatColumns:false,allowFormatRows:false,allowInsertColumns:false,allowInsertRows:false,allowDeleteColumns:false,allowDeleteRows:false},pw);
}
const MINES_CELLS = ["D275","D276","G275","J274"];
// Format ";;;" was incorrectly installed by previous builds: it hides the
// formatted TEXT read by external apps such as SmartSDM, not the raw number.
// This readable fallback is applied ONLY to cells already damaged by ";;;".
const MINES_RECOVERY_NUMBER_FORMAT = '"Rp" #,##0;-"Rp" #,##0;"Rp" 0';
function minesHasInvisibleNumberFormat(format){
  return typeof format==="string" && format.replace(/\s/g,"")===";;;";
}
// Only the authenticated "BUKA SEMUA SHEET" flow calls this.
// The worksheet's original numeric values/formulas must never be replaced.
function revealMinusCellsForAdmin(sh){
  for(const address of MINES_CELLS){
    const r=sh.getRange(address);
    r.format.fill.color="#FFFFFF";
    r.format.font.color="#000000";
    r.format.protection.formulaHidden=false;
  }
}
async function revealAllMinusCellsForAdmin(ctx,sheets){
  const cells=[];
  for(const sh of sheets){
    for(const address of MINES_CELLS){
      const cell=sh.getRange(address);
      cell.load("numberFormat");
      cells.push(cell);
    }
  }
  await ctx.sync();
  // Old V4 installations may have added ";;;", which also hides TEXT;
  // fix only those formats so SmartSDM can read them as well.
  for(const cell of cells){
    if(minesHasInvisibleNumberFormat(cell.numberFormat[0][0])){
      cell.numberFormat=[[MINES_RECOVERY_NUMBER_FORMAT]];
    }
  }
  for(const sh of sheets)revealMinusCellsForAdmin(sh);
  await ctx.sync();
}
function maskMinusCells(sh){
  // VISUAL ONLY: Never replace number formats, values or formulas here.
  for(const address of MINES_CELLS){
    const r=sh.getRange(address);
    r.format.fill.color="#000000";
    r.format.font.color="#000000";
    r.format.protection.locked=true;
    r.format.protection.formulaHidden=false;
  }
}
async function restoreMinesReadableNumbers(context,sh,activeSheet=false){
  const ranges=MINES_CELLS.map(address=>{
    const r=sh.getRange(address);
    r.load("numberFormat");
    if(activeSheet)r.format.fill.load("color");
    return r;
  });
  await context.sync();
  let restored=0,shown=0;
  for(const r of ranges){
    if(minesHasInvisibleNumberFormat(r.numberFormat[0][0])){
      r.numberFormat=[[MINES_RECOVERY_NUMBER_FORMAT]];
      restored++;
    }
    if(activeSheet && String(r.format.fill.color||"").toUpperCase()==="#000000"){
      // The new active shift must not inherit the previous closed sheet's mask.
      r.format.fill.clear();
      r.format.font.color="#000000";
      shown++;
    }
  }
  if(restored||shown)await context.sync();
  return {restored,shown};
}
function fullLock(sh,pw){
  // Unlike Working Lock, Full Lock also covers the debtor/transaction rows
  // below 400, which previously could remain writable.
  const w=sh.getRange(FULL_LOCK_AREA);
  w.format.protection.locked=true;
  w.format.protection.formulaHidden=true;
  // Separate smaller write for the debt rows outside the 400-row work grid.
  // Never read protection over the entire 17,000-cell rectangle.
  const tail=sh.getRange(FULL_LOCK_TAIL_AREA);
  tail.format.protection.locked=true;
  tail.format.protection.formulaHidden=true;
  maskMinusCells(sh);
  sh.protection.protect({selectionMode:Excel.ProtectionSelectionMode.none,allowFormatCells:false,allowFormatColumns:false,allowFormatRows:false,allowInsertColumns:false,allowInsertRows:false,allowDeleteColumns:false,allowDeleteRows:false},pw);
}
// Read only representative LOCKED CELL properties. Excel.FormatProtection
// exposes null for mixed-format ranges and Excel Online may reject huge
// protection readbacks. A worksheet must be protected AND each protected
// working region must have locked sentinels. No values/formulas are changed.
async function hbAssertFullLocks(sheetIds){
  const unique=[...new Set((sheetIds||[]).map(String))];
  if(!unique.length)return [];
  return Excel.run(async c=>{
    const probes=unique.map(id=>{
      const sh=c.workbook.worksheets.getItem(id);
      sh.load("id,name,protection/protected");
      const cells=FULL_LOCK_PROBES.map(address=>{
        const cell=sh.getRange(address);
        cell.format.protection.load("locked");
        return {address,cell};
      });
      return {sh,cells};
    });
    await c.sync();
    const failures=[];
    for(const {sh,cells} of probes){
      if(!sh.protection.protected){
        failures.push(sh.name+" (protection OFF)");
        continue;
      }
      const bad=cells.filter(({cell})=>cell.format.protection.locked!==true);
      if(bad.length)failures.push(sh.name+" (sel terbuka: "+
        bad.map(x=>x.address).join(", ")+")");
    }
    if(failures.length)throw new Error("FULL LOCK BELUM TERBUKTI: "+
      failures.join("; ")+". Area wajib A1:AH400 dan A401:AH427.");
    return probes.map(({sh})=>({id:sh.id,name:sh.name}));
  });
}
async function hbAssertFullLock(sheetId){
  const confirmed=await hbAssertFullLocks([sheetId]);
  return confirmed[0];
}

// Reconcile older worksheets already locked before the masking feature existed.
// Never clear or replace source values/formulas; only apply display formatting.
async function maskExistingClosedSheets(){
  if(isGlobalUnlockMode())return;
  const pw=requireSecret();
  const shiftId=String(getSetting("hitunganV4.shiftWorkSheetId")||"");
  const shiftUntil=shiftWorkDeadline();
  const shiftActive=Boolean(shiftId && Number.isFinite(shiftUntil) && Date.now()<shiftUntil);
  await Excel.run(async c=>{
    const sheets=c.workbook.worksheets;
    sheets.load("items/id,items/name,items/protection/protected");
    await c.sync();
    for(const sh of sheets.items){
      if(shiftActive && String(sh.id)===shiftId)continue;
      // Do not change an intentionally unlocked admin correction sheet.
      if(!sh.protection.protected)continue;
      sh.protection.unprotect(pw);
      maskMinusCells(sh);
      fullLock(sh,pw);
    }
    await c.sync();
  });
}

async function enforceStructure(){const pw=requireSecret();await Excel.run(async c=>{const wb=c.workbook;wb.protection.load("protected");await c.sync();if(!wb.protection.protected){wb.protection.protect(pw);await c.sync();}});}
async function checkPin(){if(adminSessionAuthenticated)return;throw new Error("Masuk ke Menu Admin menggunakan PIN terlebih dahulu.");}

async function verifyAdminPin(pin){
  if(!getSetting(CFG.enabled))throw new Error("Pengaman admin belum diaktifkan.");
  if(!pin)throw new Error("Masukkan PIN admin.");
  if(await sha256(pin)!==getSetting(CFG.pinHash))throw new Error("PIN admin salah.");
}

function showRoleMenu(role){
  const choice=by("menuChoice"),employee=by("employeeWorkspace"),gate=by("adminGate"),admin=by("adminWorkspace");
  choice.hidden=role!=="home";
  employee.hidden=role!=="employee";
  gate.hidden=role!=="admin" || adminSessionAuthenticated;
  admin.hidden=role!=="admin" || !adminSessionAuthenticated;
  if(role!=="admin"){
    adminSessionAuthenticated=false;
    gate.hidden=true;
    admin.hidden=true;
    const pin=by("adminGatePin");if(pin)pin.value="";
    const err=by("adminGateStatus");if(err)err.textContent="";
    if(typeof hideMinusPanel==="function")hideMinusPanel();
    if(typeof sellingEditorRows!=="undefined")sellingEditorRows=[];
    const list=by("sellingPriceRows");if(list)list.replaceChildren();
    const debt=by("hbOpeningDebtReport");if(debt)debt.replaceChildren();
    const reportStatus=by("hbOpeningAdminStatus");if(reportStatus)reportStatus.textContent="";
    admin.querySelectorAll("details.hb-admin-menu").forEach(d=>{d.open=false;});
  }
}
function setupRoleMenus(){
  by("menuEmployeeBtn").addEventListener("click",()=>showRoleMenu("employee"));
  by("menuAdminBtn").addEventListener("click",()=>showRoleMenu("admin"));
  by("employeeBackBtn").addEventListener("click",()=>showRoleMenu("home"));
  by("adminLogoutBtn").addEventListener("click",()=>showRoleMenu("home"));
  by("adminGateBackBtn").addEventListener("click",()=>showRoleMenu("home"));
  by("adminGateLoginBtn").addEventListener("click",unlockAdminMenu);
  by("adminGatePin").addEventListener("keydown",e=>{if(e.key==="Enter"){e.preventDefault();unlockAdminMenu();}});
  const admin=by("adminWorkspace");
  // Fallback for older Office webviews without native details[name] grouping.
  const groups=Array.from(admin.querySelectorAll("details.hb-admin-menu"));
  groups.forEach(d=>d.addEventListener("toggle",()=>{
    if(d.open)groups.forEach(other=>{if(other!==d)other.open=false;});
  }));
  showRoleMenu("home");
}
async function unlockAdminMenu(){
  const status=by("adminGateStatus");
  try{
    const pin=by("adminGatePin").value;
    await verifyAdminPin(pin);
    by("adminGatePin").value="";
    adminSessionAuthenticated=true;
    by("adminGate").hidden=true;
    by("adminWorkspace").hidden=false;
    // Start with a compact index. Open only the chosen admin group.
    by("adminWorkspace").querySelectorAll("details.hb-admin-menu").forEach(d=>{d.open=false;});
    by("adminWorkspace").scrollIntoView({block:"start",behavior:"auto"});
    status.textContent="";
    if(typeof loadSellingPriceSheets==="function")await loadSellingPriceSheets();
  }catch(e){
    // A failure loading the optional editor must not leave a partially-open gate.
    if(adminSessionAuthenticated){
      setSellingStatus("Menu admin terbuka, tetapi daftar harga belum dimuat: "+errText(e),true);
    }else status.textContent=errText(e);
  }
}

async function adminUnlockSheet(){try{await checkPin();if(isGlobalUnlockMode())return setSecurityStatus("Semua sheet sudah terbuka dalam mode ADMIN BEBAS.",false);const pw=requireSecret();await Excel.run(async c=>{const sh=c.workbook.worksheets.getActiveWorksheet();sh.load("name,protection/protected");await c.sync();if(sh.protection.protected)sh.protection.unprotect(pw);await c.sync();setSecurityStatus(`ADMIN: sheet "${sh.name}" dibuka.`,false);});}catch(e){setSecurityStatus(errText(e),true);}}
async function adminWorkingLock(){
  try{
    await checkPin();assertGlobalUnlockOff();
    const pw=requireSecret();
    const result=await Excel.run(async c=>{
      const sheets=c.workbook.worksheets,sh=sheets.getActiveWorksheet();
      sh.load("id,name,protection/protected");
      sheets.load("items/id,items/position");
      await c.sync();
      const latest=sheets.items.reduce((a,b)=>
        Number(a.position)<Number(b.position)?a:b);
      if(String(sh.id)!==String(latest.id))
        throw new Error("Sheet lama tidak boleh masuk Working Lock. Hanya sheet TERBARU yang dapat diaktifkan sebagai sheet kerja; gunakan Buka Sheet Aktif untuk koreksi sementara melalui Admin.");
      if(sh.protection.protected){sh.protection.unprotect(pw);await c.sync();}
      workingLock(sh,pw);await c.sync();
      return {id:sh.id,name:sh.name};
    });
    // Admin expressly re-opened a working sheet, so cancel a prior FINAL
    // manual-close marker. This is never done by background audits.
    if(typeof hbClearExplicitCloseShift==="function")
      await hbClearExplicitCloseShift(result.id);
    setSecurityStatus('ADMIN — "'+result.name+
      '" diaktifkan sebagai sheet kerja. Sheet lain tidak dibuka.',false);
  }catch(e){setSecurityStatus(errText(e),true);}
}
async function adminFullLock(){
  try{
    await checkPin();assertGlobalUnlockOff();
    const pw=requireSecret();
    const identity=await Excel.run(async ctx=>{
      const sh=ctx.workbook.worksheets.getActiveWorksheet();
      sh.load("id,name");await ctx.sync();
      return {id:sh.id,name:sh.name};
    });
    if(typeof hbMarkExplicitlyClosedShift!=="function")
      throw new Error("Pengaman tutup shift belum siap. Buka ulang add-in.");
    await hbMarkExplicitlyClosedShift(identity.id,identity.name);
    await Excel.run(async c=>{
      const sh=c.workbook.worksheets.getItem(identity.id);
      sh.load("id,name,protection/protected");
      await c.sync();
      if(sh.protection.protected){sh.protection.unprotect(pw);await c.sync();}
      fullLock(sh,pw);
      await c.sync();
    });
    await hbAssertFullLock(identity.id);
    if(typeof clearShiftWorkWindowState==="function"&&
       String(getSetting("hitunganV4.shiftWorkSheetId")||"")===String(identity.id))
      await clearShiftWorkWindowState();
    setSecurityStatus('FULL LOCK TERVERIFIKASI — sheet "'+identity.name+
      '" seluruh A1:AH500 terkunci. Koreksi otomatis tidak akan membuka kembali sheet ini.',false);
  }catch(e){setSecurityStatus("GAGAL FULL LOCK: "+errText(e),true);}
}
async function adminUnlockStructure(){try{await checkPin();const pw=requireSecret();await Excel.run(async c=>{const wb=c.workbook;wb.protection.load("protected");await c.sync();if(wb.protection.protected)wb.protection.unprotect(pw);await c.sync();});if(relockTimer)clearTimeout(relockTimer);relockTimer=setTimeout(()=>enforceStructure().catch(()=>{}),120000);setSecurityStatus("ADMIN: struktur terbuka maksimal 2 menit. Delete/Rename aktif.",false);}catch(e){setSecurityStatus(errText(e),true);}}
async function adminLockStructure(){try{await checkPin();if(relockTimer)clearTimeout(relockTimer);relockTimer=null;await enforceStructure();setSecurityStatus("Struktur workbook dikunci kembali.",false);}catch(e){setSecurityStatus(errText(e),true);}}
async function adminSync(){
  try{
    await checkPin();assertGlobalUnlockOff();
    const pw=requireSecret();
    const shiftId=String(getSetting("hitunganV4.shiftWorkSheetId")||"");
    const shiftUntil=shiftWorkDeadline();
    const shiftValid=Boolean(shiftId&&Number.isFinite(shiftUntil)&&Date.now()<shiftUntil);
    const current=await Excel.run(async c=>{
      const wb=c.workbook,sheets=wb.worksheets;
      wb.protection.load("protected");
      sheets.load("items/id,items/name,items/position,items/protection/protected");
      await c.sync();
      const newest=sheets.items.reduce((a,b)=>
        Number(a.position)<Number(b.position)?a:b);
      if(wb.protection.protected)wb.protection.unprotect(pw);
      let workName="";
      const closedIds=[];
      for(const sh of sheets.items){
        if(sh.protection.protected)sh.protection.unprotect(pw);
        if(shiftValid&&String(sh.id)===shiftId&&
           String(sh.id)===String(newest.id)&&
           !(typeof hbIsExplicitlyClosedShift==="function"&&hbIsExplicitlyClosedShift(sh.id))){
          workingLock(sh,pw);workName=sh.name;
        }else{
          fullLock(sh,pw);
          closedIds.push(sh.id);
        }
      }
      wb.protection.protect(pw);
      await c.sync();
      return {workName,closedIds};
    });
    await hbAssertFullLocks(current.closedIds);
    setSecurityStatus(current.workName?
      "SINKRON TERVERIFIKASI: '"+current.workName+"' adalah satu-satunya sheet kerja; seluruh sheet lama FULL LOCK.":
      "SINKRON TERVERIFIKASI: seluruh sheet FULL LOCK, tidak ada sheet lama yang boleh diedit.",false);
  }catch(e){setSecurityStatus(errText(e),true);}
}

async function adminUnlockAllSheets(){
  let operationStarted=false;
  try{
    await checkPin();
    const pw=requireSecret();
    setSecurityStatus("ADMIN: membuka sheet dan menampilkan kembali angka mines…",false);
    adminGlobalUnmaskBusy=true;
    operationStarted=true;
    try{
      await Excel.run(async c=>{
        const wb=c.workbook,sheets=wb.worksheets;
        wb.protection.load("protected");
        sheets.load("items/name,items/protection/protected");
        await c.sync();
        for(const sh of sheets.items){
          if(sh.protection.protected)sh.protection.unprotect(pw);
        }
        await c.sync();
        await revealAllMinusCellsForAdmin(c,sheets.items);
        // Keep workbook STRUCTURE protected; only sheet access is opened.
        if(!wb.protection.protected)wb.protection.protect(pw);
        await c.sync();
      });
      setSetting(CFG.globalUnlock,true);
      await saveSettings();
    }finally{
      adminGlobalUnmaskBusy=false;
    }
    await beginGlobalUnlockWindow();
    if(typeof clearAdminSheetAutoLockState==="function"){
      try{await clearAdminSheetAutoLockState();}catch(_){}
    }
    setGlobalUnlockUi(true);
    setSecurityStatus("ADMIN BEBAS — SEMUA SHEET TERBUKA maksimal 1,5 jam. Tidak ada auto-lock sampai admin memilih KUNCI SEMUA KEMBALI.",false);
  }catch(e){
    if(operationStarted){
      // Partial Excel failure must not leave the workbook unlocked indefinitely.
      try{
        await lockAllSheetsCore();
      }catch(relockError){
        setSecurityStatus("GAGAL membuka seluruh sheet DAN mengunci ulang: "+errText(relockError)+
          ". Segera amankan workbook dari perangkat Admin.",true);
        return;
      }
    }
    setSecurityStatus("Gagal membuka seluruh sheet: "+errText(e)+
      ". Penguncian sheet sudah dipulihkan.",true);
  }
}

async function adminLockAllSheets(){
  try{
    await checkPin();
    // A deliberate click on KUNCI SEMUA KEMBALI means ALL worksheets, including
    // the current shift. An automatic 90-minute timeout still keeps a truly
    // active newest shift editable under the original timing rules.
    await lockAllSheetsCore(null,true);
  }catch(e){setSecurityStatus(errText(e),true);}
}

async function lockAllSheetsCore(statusOverride,forceFull=false){
  try{
    const pw=requireSecret();
    const shiftId=String(getSetting("hitunganV4.shiftWorkSheetId")||"");
    const shiftUntil=shiftWorkDeadline();
    const validShift=!forceFull&&Boolean(shiftId&&Number.isFinite(shiftUntil)&&
      shiftUntil>Date.now());
    if(forceFull){
      const latest=await Excel.run(async c=>{
        const ss=c.workbook.worksheets;
        ss.load("items/id,items/name,items/position");await c.sync();
        if(!ss.items.length)throw new Error("Workbook tidak memiliki sheet.");
        const sh=ss.items.reduce((a,b)=>Number(a.position)<Number(b.position)?a:b);
        return {id:sh.id,name:sh.name};
      });
      if(typeof hbMarkExplicitlyClosedShift!=="function")
        throw new Error("Pengaman Full Lock manual belum termuat. Buka ulang add-in.");
      await hbMarkExplicitlyClosedShift(latest.id,latest.name);
    }
    setSecurityStatus("ADMIN: mengunci dan memverifikasi seluruh sheet…",false);
    const result=await Excel.run(async c=>{
      const wb=c.workbook,sheets=wb.worksheets;
      wb.protection.load("protected");
      sheets.load("items/id,items/name,items/position,items/protection/protected");
      await c.sync();
      const newest=sheets.items.reduce((a,b)=>
        Number(a.position)<Number(b.position)?a:b);
      if(wb.protection.protected)wb.protection.unprotect(pw);
      let workingName="";
      const closedIds=[];
      for(const sh of sheets.items){
        if(sh.protection.protected){
          sh.protection.unprotect(pw);
          await c.sync();
        }
        // Never re-open an old sheet on the basis of a stale shift timer.
        const keepWorking=validShift&&String(sh.id)===shiftId&&
          String(sh.id)===String(newest.id)&&
          !(typeof hbIsExplicitlyClosedShift==="function"&&hbIsExplicitlyClosedShift(sh.id));
        if(keepWorking){
          revealMinusCellsForAdmin(sh);
          workingLock(sh,pw);
          workingName=sh.name;
        }else{
          fullLock(sh,pw);
          closedIds.push(sh.id);
        }
      }
      if(!wb.protection.protected)wb.protection.protect(pw);
      await c.sync();
      return {workingName,closedIds};
    });
    await hbAssertFullLocks(result.closedIds);
    // Do not claim completion or clear any timer before readback succeeds.
    setSetting(CFG.globalUnlock,false);
    await saveSettings();
    if(typeof clearGlobalUnlockWindowState==="function")
      await clearGlobalUnlockWindowState();
    if((forceFull||!result.workingName)&&typeof clearShiftWorkWindowState==="function")
      await clearShiftWorkWindowState();
    setGlobalUnlockUi(false);
    setSecurityStatus(statusOverride || (forceFull
      ? "KUNCI SEMUA TERVERIFIKASI — seluruh sheet FULL LOCK, termasuk sheet terbaru. Koreksi otomatis tidak boleh membuka kembali."
      :result.workingName
        ?'MODE NORMAL TERVERIFIKASI — "'+result.workingName+
          '" satu-satunya sheet kerja; sheet lama semuanya FULL LOCK.'
        :"MODE NORMAL TERVERIFIKASI — seluruh sheet FULL LOCK."),
      false);
  }catch(e){
    setSecurityStatus("GAGAL MENGUNCI SEMUA: "+errText(e),true);
    throw e;
  }
}

async function ensureAllSheetsUnlocked(){
  if(!isGlobalUnlockMode()) return;
  const pw=requireSecret();
  await Excel.run(async c=>{
    const sheets=c.workbook.worksheets;
    sheets.load("items/protection/protected");
    await c.sync();
    for(const sh of sheets.items){
      if(sh.protection.protected)sh.protection.unprotect(pw);
    }
    await c.sync();
    await revealAllMinusCellsForAdmin(c,sheets.items);
  });
}

function isGlobalUnlockMode(){
  const v=getSetting(CFG.globalUnlock);
  return v===true||String(v).toLowerCase()==="true";
}

function assertGlobalUnlockOff(){
  if(isGlobalUnlockMode()) throw new Error('Mode BUKA SEMUA SHEET masih aktif. Gunakan tombol "KUNCI SEMUA KEMBALI" untuk mengakhiri mode admin bebas.');
}

function setGlobalUnlockUi(on){
  const open=by("adminUnlockAllSheetsBtn"),close=by("adminLockAllSheetsBtn"),hint=by("globalUnlockHint");
  if(open) open.disabled=Boolean(on);
  if(close) close.disabled=!on;
  ["adminUnlockSheetBtn","adminWorkingLockBtn","adminFullLockBtn","adminSyncBtn"].forEach(id=>{const el=by(id);if(el)el.disabled=Boolean(on);});
  if(hint) hint.textContent=on
    ? "AKTIF: semua sheet terbuka maksimal 1,5 jam, lalu otomatis dikunci. Shift yang masih aktif tetap dapat diisi."
    : "Dengan PIN admin, buka semua sheet maksimal 1,5 jam. Setelahnya sistem mengunci otomatis.";
}

function requireSecret(){const s=secret||getSetting(CFG.secret);if(!s)throw new Error("Pengaman V4 belum diaktifkan.");secret=s;return s;}
function setConfigured(ok){by("securitySetup").hidden=ok;by("adminSecurity").hidden=!ok;}
function setFormEnabled(ok){const f=by("newDayForm");f.classList.toggle("security-disabled",!ok);f.querySelectorAll("input,select,button").forEach(el=>el.disabled=!ok);}
function setSecurityStatus(t,e){const x=by("securityStatus");if(!x)return;x.textContent=t;x.className=e?"security-status error":"security-status ok";}
function by(id){return document.getElementById(id);}
function getSetting(k){return Office.context.document.settings.get(k);}
function setSetting(k,v){Office.context.document.settings.set(k,v);}
function saveSettings(){return new Promise((res,rej)=>Office.context.document.settings.saveAsync(r=>r.status===Office.AsyncResultStatus.Succeeded?res():rej(r.error||new Error("Gagal menyimpan pengaturan."))));}
async function sha256(t){const d=new TextEncoder().encode(t),h=await crypto.subtle.digest("SHA-256",d);return Array.from(new Uint8Array(h)).map(b=>b.toString(16).padStart(2,"0")).join("");}
function randomSecret(){const b=new Uint8Array(24);crypto.getRandomValues(b);return Array.from(b).map(x=>x.toString(16).padStart(2,"0")).join("");}
function errText(e){return e&&e.message?e.message:String(e||"Terjadi kesalahan.");}

let minusPreviewTimer = null;
function hideMinusPanel(){
  const panel=by("minusPreview"), content=by("minusPreviewContent");
  if(minusPreviewTimer){clearTimeout(minusPreviewTimer);minusPreviewTimer=null;}
  if(content) content.replaceChildren();
  if(panel) panel.hidden=true;
}
async function adminViewMinus(){
  try{
    hideMinusPanel();
    await checkPin();
    const data=await Excel.run(async context=>{
      const sh=context.workbook.worksheets.getActiveWorksheet();
      sh.load("name");
      const ranges=MINES_CELLS.map(address=>sh.getRange(address));
      ranges.forEach(r=>r.load("values,text"));
      await context.sync();
      return {name:sh.name, rows:MINES_CELLS.map((address,i)=>({
        address, value:ranges[i].text[0][0],
        raw:ranges[i].values[0][0]
      }))};
    });
    const target=by("minusPreviewContent");
    const heading=document.createElement("strong");
    heading.textContent="Sheet: "+data.name;
    target.appendChild(heading);
    for(const row of data.rows){
      const line=document.createElement("div");
      line.style.padding="5px 0";
      // Read the actual value; previous builds hid formatted text with ';;;'.
      line.textContent=row.address+" : "+(row.raw===null||row.raw===""?"(kosong)":String(row.raw));
      target.appendChild(line);
    }
    by("minusPreview").hidden=false;
    minusPreviewTimer=setTimeout(hideMinusPanel,5*60*1000);
    setSecurityStatus("Nilai mines ditampilkan untuk admin selama maksimal 5 menit. Angka tetap tersembunyi di worksheet.",false);
  }catch(e){hideMinusPanel();setSecurityStatus(errText(e),true);}
}
