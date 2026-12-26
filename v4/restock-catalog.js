"use strict";
/* Admin-only catalog registration in an existing zero-transaction slot.
   Never inserts a row, changes history or posts purchases to the workbook.
   Actual purchases still use the tested V2/V4 purchase journal. */
let hbCatalogBusy=false;
(() => {
  const el=id=>document.getElementById(id),p=window.HbRestockPolicy;
  let view=null;
  function status(t,error=false){el("hbCatalogStatus").textContent=t;el("hbCatalogStatus").style.color=error?"#b42318":"#166534";}
  function busy(){
    return hbCatalogBusy||(typeof hbUcBusy==="function"&&hbUcBusy())||
      (typeof hbPjRecoveryBusy!=="undefined"&&hbPjRecoveryBusy)||
      (typeof shiftAutoLockBusy!=="undefined"&&shiftAutoLockBusy)||
      (typeof hbDisplayRecoveryBusy!=="undefined"&&hbDisplayRecoveryBusy)||
      (typeof minesRecoveryBusy!=="undefined"&&minesRecoveryBusy)||
      (typeof adminGlobalUnmaskBusy!=="undefined"&&adminGlobalUnmaskBusy);
  }
  function candidateRows(v,group){
    const rows=group==="package"?v.packetRows:v.cigRows;
    const watched=window.hbRestockWatched||new Map();
    return rows.filter(r=>p.reusable(r,watched)&&rows.filter(x=>x.key===r.key).length===1);
  }
  function pending(){
    if(typeof hbUcPending==="function"&&hbUcPending())return true;
    if(typeof hbPjRead==="function"&&hbPjRead().some(x=>x.status==="pending"))return true;
    if(typeof readRokokTransferIntent==="function"&&readRokokTransferIntent())return true;
    if(typeof hbPjVariant!=="undefined"&&hbPjVariant.edits.size)return true;
    if(typeof displayTransferState!=="undefined"&&displayTransferState.items?.some(x=>String(x.qtyText||"").trim()&&Number(x.qtyText)!==0))return true;
    return false;
  }
  async function load(){
    if(busy())throw new Error("Tunggu proses workbook selesai.");
    view=await window.hbRestockRefresh();
    const group=el("hbCatalogGroup").value,rows=candidateRows(view,group);
    const select=el("hbCatalogSlot");select.replaceChildren();
    const place=document.createElement("option");place.value="";place.textContent=rows.length?"Pilih slot yang benar-benar kosong":"Tidak ada slot aman";select.appendChild(place);
    for(const r of rows){const option=document.createElement("option");option.value=String(r.row);option.textContent=r.label+" · baris "+r.row;select.appendChild(option);}
    status("Sumber "+view.name+" · "+rows.length+" calon slot kosong. Admin harus memastikan stok fisik 0.");
  }
  function positive(id,label){const raw=el(id).value.trim(),n=Number(raw);if(!/^\d+$/.test(raw)||!Number.isSafeInteger(n)||n<=0)throw new Error(label+" harus bilangan bulat positif.");return n;}
  function checkedInput(){
    if(!view||!el("hbCatalogSlot").value)throw new Error("Pilih slot aman terlebih dahulu.");
    const group=el("hbCatalogGroup").value,row=Number(el("hbCatalogSlot").value),r=candidateRows(view,group).find(x=>x.row===row);
    if(!r)throw new Error("Slot sudah tidak tersedia. Muat ulang.");
    if(!el("hbCatalogConfirm").checked)throw new Error("Admin harus memastikan kondisi slot dan isian.");
    const name=p.safeName(el("hbCatalogName").value);
    if(p.OP.has(name.toUpperCase().replace(/\s+/g,"")))throw new Error("Nama tidak boleh menyerupai judul operator.");
    const key=group==="package"?p.pkgKey(r.operator,name):p.cigKey(name);
    if((group==="package"&&key==="AXIS/5.5GB/3H")||key===r.key)throw new Error("Nama tidak berubah atau varian sengaja dinonaktifkan. Gunakan belanja biasa untuk produk yang sudah ada.");
    const price=positive("hbCatalogPrice","Harga jual"),cost=positive("hbCatalogCost","Harga dasar"),target=positive("hbCatalogTarget","Target stok");
    if(price<cost)throw new Error("Harga jual tidak boleh di bawah harga dasar.");
    if((group==="package"?view.packetRows:view.cigRows).some(x=>x.row!==row&&x.key===key))throw new Error("Produk dengan identitas ini sudah ada. Gunakan menu belanja biasa.");
    return {group,row,r,name,key,price,cost,target,sourceId:view.id,sourceName:view.name};
  }
  async function apply(){
    if(busy())throw new Error("Proses workbook lain masih berlangsung.");
    if(pending())throw new Error("Ada isian/jurnal tertunda. Selesaikan dahulu.");
    const x=checkedInput(),pin=el("hbCatalogPin").value;
    el("hbCatalogPin").value="";
    // Hold a shared creation guard even while PIN verification and readbacks run.
    hbCatalogBusy=true;shiftCreationInProgress=true;el("hbCatalogApply").disabled=true;
    let original=null,pw=null,oldTargets=null,changed=false,metadataTouched=false;
    try{
      await verifyAdminPin(pin);assertGlobalUnlockOff();
      pw=requireSecret();
      if(pending())throw new Error("Ada jurnal atau isian tertunda.");
      if(typeof getNextShiftPriceChanges==="function"&&getNextShiftPriceChanges().some(q=>q.group===(x.group==="package"?"paket":"rokok")&&Number(q.row)===x.row))
        throw new Error("Ada harga pending untuk slot ini. Selesaikan atau batalkan melalui Admin dahulu.");
      // Write only the active/latest WORKING sheet; never unlock a closed or historical sheet.
      await Excel.run(async ctx=>{
        const ss=ctx.workbook.worksheets,sh=ss.getActiveWorksheet();
        ss.load("items/id,items/name,items/position");sh.load("id,name,protection/protected");
        const marker=sh.getRange("A1");marker.format.protection.load("locked");
        const pg=sh.getRange("A5:F75"),cg=sh.getRange("A178:O238"),cell=sh.getRange("A"+x.row+":C"+x.row);
        pg.load("values");cg.load("values");cell.load("values,formulas");await ctx.sync();
        const latest=[...ss.items].sort((a,b)=>a.position-b.position)[0];
        if(String(latest?.id)!==x.sourceId||String(sh.id)!==x.sourceId||sh.name!==x.sourceName)
          throw new Error("Sheet aktif bukan sheet terbaru yang dipilih.");
        if(!sh.protection.protected||marker.format.protection.locked!==false)
          throw new Error("Hanya sheet kerja terkunci V4 yang masih aktif boleh menambah produk. Buka shift melalui Admin dahulu.");
        const rows=x.group==="package"?p.packages(pg.values):p.cigarettes(cg.values);
        const r=rows.find(q=>q.row===x.row);
        if(!r||r.key!==x.r.key||!p.reusable(r,window.hbRestockWatched)||rows.some(q=>q.row!==x.row&&q.key===x.key))
          throw new Error("Nama/stok/transaksi slot telah berubah; tidak ada produk ditimpa.");
        if(cell.formulas[0].some(v=>typeof v==="string"&&v.startsWith("=")))throw new Error("Sel produk berisi rumus; tidak boleh ditimpa.");
        original=[...cell.values[0]];
        const expected=x.group==="package"?[x.name,x.cost,x.price]:[x.name,x.price,x.cost];
        changed=true;
        try{
          sh.protection.unprotect(pw);await ctx.sync();cell.values=[expected];sh.calculate(true);await ctx.sync();
          cell.load("values");await ctx.sync();
          if(JSON.stringify(cell.values[0])!==JSON.stringify(expected))throw new Error("Pencocokan nama/harga produk belum berhasil.");
        }finally{
          sh.protection.load("protected");await ctx.sync();
          if(!sh.protection.protected){workingLock(sh,pw);await ctx.sync();}
          sh.protection.load("protected");await ctx.sync();
          if(!sh.protection.protected)throw new Error("Proteksi sheet belum terverifikasi.");
        }
      });
      oldTargets=getSetting(window.hbRestockTargetKey);
      const target={...window.hbRestockTargets(),[x.group+":"+x.key]:x.target};
      metadataTouched=true;setSetting(window.hbRestockTargetKey,target);await saveSettings();
      try{localStorage.setItem(window.hbRestockTargetKey,JSON.stringify(target));}catch(_){}
    }catch(e){
      // Recover only if the same latest sheet still has the intended new label.
      if(changed&&original&&pw){
        try{
          await Excel.run(async ctx=>{
            const ss=ctx.workbook.worksheets;ss.load("items/id,items/name,items/position");await ctx.sync();
            const newest=[...ss.items].sort((a,b)=>a.position-b.position)[0];
            if(String(newest?.id)!==x.sourceId||newest.name!==x.sourceName)throw new Error("Sheet sumber sudah berubah.");
            const sh=ss.getItem(x.sourceId),r=sh.getRange("A"+x.row+":C"+x.row);
            r.load("values");sh.protection.load("protected");await ctx.sync();
            const expected=x.group==="package"?[x.name,x.cost,x.price]:[x.name,x.price,x.cost];
            if(JSON.stringify(r.values[0])!==JSON.stringify(expected)&&JSON.stringify(r.values[0])!==JSON.stringify(original))
              throw new Error("Nilai berbeda; perlu pemeriksaan Admin.");
            try{if(sh.protection.protected)sh.protection.unprotect(pw);await ctx.sync();r.values=[original];sh.calculate(true);await ctx.sync();r.load("values");await ctx.sync();
              if(JSON.stringify(r.values[0])!==JSON.stringify(original))throw new Error("Nilai semula belum terverifikasi.");
            }finally{sh.protection.load("protected");await ctx.sync();if(!sh.protection.protected){workingLock(sh,pw);await ctx.sync();}sh.protection.load("protected");await ctx.sync();if(!sh.protection.protected)throw new Error("Proteksi pemulihan belum terverifikasi.");}
          });
          if(metadataTouched){if(oldTargets==null)Office.context.document.settings.remove(window.hbRestockTargetKey);else setSetting(window.hbRestockTargetKey,oldTargets);await saveSettings();}
        }catch(recovery){throw new Error(e.message+"; PEMULIHAN perlu Admin: "+recovery.message+" — jangan lanjut hitungan sebelum slot diperiksa.");}
      }
      throw e;
    }finally{shiftCreationInProgress=false;hbCatalogBusy=false;el("hbCatalogApply").disabled=false;}
    status("Produk '"+x.name+"' terdaftar di "+x.sourceName+". Muat ulang daftar, lalu masukkan jumlah/harga pembelian awal seperti biasa (jangan mengisi stok secara manual).");
    el("hbCatalogConfirm").checked=false;
    for(const id of ["hbCatalogName","hbCatalogCost","hbCatalogPrice","hbCatalogTarget"])el(id).value="";
    view=null;el("hbCatalogSlot").replaceChildren();
    await window.hbRestockRefresh();
    // The old V2 UI owns the purchase fields. Reload only after explicit confirmation
    // that there are no unsaved inputs; actual purchase goes through existing journal.
    el("reloadProducts").click();
    if(typeof resetDisplayTransferDrafts==="function")resetDisplayTransferDrafts();
    if(typeof hbPjScheduleInline==="function")hbPjScheduleInline(true);
  }
  Office.onReady(info=>{
    if(info.host!==Office.HostType.Excel||!p||!el("hbCatalogEditor"))return;
    el("hbCatalogReload").addEventListener("click",()=>load().catch(e=>status(e.message,true)));
    el("hbCatalogGroup").addEventListener("change",()=>load().catch(e=>status(e.message,true)));
    el("hbCatalogEditor").addEventListener("toggle",()=>{if(el("hbCatalogEditor").open)load().catch(e=>status(e.message,true));});
    el("hbCatalogApply").addEventListener("click",()=>apply().catch(e=>status(e.message,true)));
    el("newDayForm").addEventListener("submit",e=>{
      if(hbCatalogBusy){e.preventDefault();e.stopImmediatePropagation();status("Tunggu daftar produk selesai disimpan.",true);}
    },true);
    for(const id of ["hbCatalogName","hbCatalogCost","hbCatalogPrice","hbCatalogTarget","hbCatalogPin"]){
      el(id).addEventListener("keydown",e=>{if(e.key==="Enter")e.preventDefault();});
    }
  });
})();
