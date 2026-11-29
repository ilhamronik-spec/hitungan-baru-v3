"use strict";
/* Recover a legacy belanja history ONLY from operator-confirmed original input.
   Inventory differences are used solely to CHECK those manually supplied values.
   Nothing in this module edits worksheet values, formulas, formatting or locks. */
const HB_LEGACY_PURCHASE_BUILD="6.3.14";
const hbLegacyState={candidate:null,rows:[],amounts:new Map(),search:"",busy:false};
const hbLegacyEl=id=>document.getElementById(id);
function hbLegacyStatus(text,error=false){
  const e=hbLegacyEl("legacyPurchaseStatus");
  if(e){e.textContent=text;e.style.color=error?"#b42318":"#334155";}
}
function hbLegacyInt(x){
  if(x===null||x===undefined||x==="")return 0;
  return typeof x==="number"&&Number.isSafeInteger(x)&&x>=0?x:NaN;
}
async function hbLegacyFindCandidate(){
  if(typeof hbPjFindLastPurchase!=="function"||
     typeof buildSellingPriceCatalog!=="function")
    throw new Error("Modul riwayat belanja belum siap. Buka ulang add-in.");
  if(typeof refreshShiftSettingsFromWorkbook==="function")
    await refreshShiftSettingsFromWorkbook();
  return Excel.run(async ctx=>{
    const sheets=ctx.workbook.worksheets;
    sheets.load("items/id,items/name,items/position");
    await ctx.sync();
    const ordered=[...sheets.items].sort((a,b)=>Number(a.position)-Number(b.position));
    if(ordered.length<2)throw new Error("Tidak tersedia sheet shift sebelumnya untuk verifikasi.");
    const existing=hbPjFindLastPurchase(ordered);
    if(existing)throw new Error("Riwayat input belanja '"+existing.targetName+
      "' sudah tersedia. Gunakan menu Koreksi Belanja, bukan pemulihan.");
    // Scan recent sheets for purchase EVIDENCE. This does not supply the
    // original purchase quantities: employees must type those independently.
    const checks=[];
    for(let i=0;i<Math.min(ordered.length-1,20);i++){
      const target=sheets.getItem(ordered[i].id);
      const prior=sheets.getItem(ordered[i+1].id);
      const d=target.getRange("D6:D75");
      const e=prior.getRange("E6:E75");
      const o=target.getRange("O178:O238");
      d.load("values");e.load("values");o.load("values");
      checks.push({target:ordered[i],prior:ordered[i+1],d,e,o});
    }
    await ctx.sync();
    let picked=null;
    for(const chk of checks){
      const packets=chk.d.values.map((r,i)=>{
        const d=hbLegacyInt(r[0]),e=hbLegacyInt(chk.e.values[i][0]);
        return Number.isSafeInteger(d)&&Number.isSafeInteger(e)?d-e:NaN;
      });
      const cigarettes=chk.o.values.map(r=>hbLegacyInt(r[0]));
      if(packets.some(n=>n>0)||cigarettes.some(n=>n>0)){
        picked={target:chk.target,prior:chk.prior,packets,cigarettes};break;
      }
    }
    if(!picked)return null;
    const sh=sheets.getItem(picked.target.id);
    const catalog=sh.getRange("A5:C75");
    const cigarette=sh.getRange("A178:C238");
    catalog.load("values");cigarette.load("values");
    await ctx.sync();
    const rows=[];
    for(const product of buildSellingPriceCatalog(catalog.values,5,"paket")){
      const physical=picked.packets[product.row-6];
      if(!Number.isSafeInteger(physical)||physical<0)
        throw new Error("Stok Paket "+product.displayName+
          " belum konsisten. Tidak aman memulihkan riwayat sebelum Admin memeriksa.");
      rows.push({group:"paket",row:product.row,name:product.name,
        displayName:product.displayName,checkQty:physical});
    }
    for(let i=0;i<cigarette.values.length;i++){
      const name=String(cigarette.values[i][0]??"").trim();
      if(!name)continue;
      const checkQty=picked.cigarettes[i];
      if(!Number.isSafeInteger(checkQty)||checkQty<0)
        throw new Error("Belanja Rokok baris "+(178+i)+
          " tidak valid pada sheet. Minta Admin memeriksa.");
      rows.push({group:"rokok",row:178+i,name,displayName:name,checkQty});
    }
    if(!rows.length)throw new Error("Katalog barang kosong pada sheet kandidat.");
    return {targetId:String(picked.target.id),targetName:picked.target.name,
      sourceId:String(picked.prior.id),sourceName:picked.prior.name,rows};
  });
}
function hbLegacyRender(){
  const list=hbLegacyEl("legacyPurchaseRows");
  if(!list)return;
  list.replaceChildren();
  for(const item of hbLegacyState.rows){
    const labelName=(item.group==="paket"?"PAKET | ":"ROKOK | ")+item.displayName;
    if(!labelName.toLowerCase().includes(hbLegacyState.search))continue;
    const card=document.createElement("div");card.className="purchase-correction-row";
    const heading=document.createElement("div");heading.className="purchase-correction-title";
    heading.textContent=labelName;
    const detail=document.createElement("small");
    detail.textContent="Baris "+item.row+
      " • isi HANYA jumlah yang dahulu benar-benar diketik saat belanja";
    const label=document.createElement("label");
    label.textContent="Jumlah input asli (pcs)";
    const input=document.createElement("input");input.type="number";
    input.min="0";input.step="1";input.inputMode="numeric";
    input.placeholder="Kosong bila tidak dibeli";
    const key=item.group+":"+item.row;
    input.value=hbLegacyState.amounts.get(key)??"";
    input.addEventListener("input",()=>{
      hbLegacyState.amounts.set(key,input.value);
    });
    label.appendChild(input);card.append(heading,detail,label);
    list.appendChild(card);
  }
}
async function hbLegacyLoad(){
  if(hbLegacyState.busy)return;
  hbLegacyStatus("Mencari sheet dengan bukti belanja paling baru...",false);
  try{
    const candidate=await hbLegacyFindCandidate();
    hbLegacyState.candidate=candidate;
    hbLegacyState.rows=candidate?candidate.rows:[];
    hbLegacyState.amounts.clear();
    hbLegacyRender();
    if(!candidate)return hbLegacyStatus(
      "Belum ditemukan sheet dengan bukti stok/belanja untuk direkonstruksi. "+
      "Tidak ada data yang diubah.",true);
    hbLegacyStatus("SHEET YANG DIPERIKSA: "+candidate.targetName+
      " (dibandingkan dengan "+candidate.sourceName+"). "+
      "Isi jumlah ORIGINAL yang diketik saat membuat sheet ini berdasarkan nota/catatan. "+
      "Jangan mengisi angka hasil pengurangan stok. "+
      "Pemulihan hanya menyimpan jurnal, tidak mengubah stok atau balance.",false);
  }catch(e){
    hbLegacyState.candidate=null;hbLegacyState.rows=[];
    hbLegacyRender();hbLegacyStatus(e.message||String(e),true);
  }
}
function hbLegacyUserEntries(){
  const input=[];
  for(const row of hbLegacyState.rows){
    const value=String(hbLegacyState.amounts.get(row.group+":"+row.row)??"").trim();
    if(!value)continue;
    if(!/^\d+$/.test(value)||!Number.isSafeInteger(Number(value)))
      throw new Error("Jumlah asli "+row.displayName+" harus bilangan bulat positif.");
    const qty=Number(value);
    if(qty>0)input.push({group:row.group,row:row.row,name:row.name,
      initialQty:qty,currentQty:qty});
  }
  if(!input.length)throw new Error("Isi minimal satu barang yang benar-benar dibeli.");
  return input;
}
async function hbLegacyCommit(){
  if(hbLegacyState.busy)return;
  let original,candidate;
  try{
    if(!hbLegacyState.candidate)
      throw new Error("Muat dahulu sheet belanja lama.");
    if(!hbLegacyEl("legacyPurchaseConfirm")?.checked)
      throw new Error("Centang pernyataan bahwa jumlah diambil dari input asli.");
    original=hbLegacyUserEntries();
    candidate=hbLegacyState.candidate;
  }catch(e){hbLegacyStatus(e.message||String(e),true);return;}
  hbLegacyState.busy=true;
  const button=hbLegacyEl("legacyPurchaseApply");
  if(button)button.disabled=true;
  try{
    if((typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)||
       (typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress)||
       (typeof hbPcState!=="undefined"&&hbPcState.working))
      throw new Error("Masih ada proses sheet lain. Pemulihan tidak dimulai.");
    hbLegacyStatus("Memeriksa jumlah yang diingat terhadap stok sheet, tanpa mengubah stok...",false);
    const refreshed=await hbLegacyFindCandidate();
    if(!refreshed||refreshed.targetId!==candidate.targetId||
       refreshed.sourceId!==candidate.sourceId)
      throw new Error("Sheet belanja terakhir telah berubah. Muat ulang daftar.");
    const map=new Map(original.map(x=>[x.group+":"+x.row,x.currentQty]));
    const mismatch=refreshed.rows.filter(x=>
      x.checkQty!==(map.get(x.group+":"+x.row)||0));
    if(mismatch.length)throw new Error(
      "ANGKA INPUT TIDAK SESUAI dengan stok yang saat ini tercatat untuk "+
      mismatch.slice(0,6).map(x=>x.displayName).join(", ")+
      (mismatch.length>6?" dan "+(mismatch.length-6)+" barang lainnya":"")+
      ". Angka stok tidak diubah. Periksa nota atau hubungi Admin.");
    // Re-read shared document settings immediately before registering.
    if(typeof refreshShiftSettingsFromWorkbook==="function")
      await refreshShiftSettingsFromWorkbook();
    const history=hbPjRead();
    if(history.some(x=>x.targetName===refreshed.targetName&&x.status!=="cancelled"))
      throw new Error("Jurnal belanja untuk shift ini sudah dibuat perangkat lain.");
    const entry={targetName:refreshed.targetName,targetId:refreshed.targetId,
      sourceName:refreshed.sourceName,sourceId:refreshed.sourceId,
      status:"verified",origin:"manual_verified_reconstruction",
      createdAt:Date.now(),verifiedAt:Date.now(),rows:original,variants:[]};
    await hbPjSave(entry);
    hbLegacyStatus("RIWAYAT MANUAL TERVERIFIKASI untuk '"+entry.targetName+
      "': "+original.length+" jenis belanja berhasil dicatat berdasarkan "+
      "jumlah yang Anda konfirmasi dan hasil cek stok. "+
      "Tidak ada sel Excel yang diubah. Sekarang buka Koreksi Belanja.",false);
    hbLegacyState.candidate=null;hbLegacyState.rows=[];hbLegacyRender();
    if(typeof hbPcLoad==="function")await hbPcLoad();
  }catch(e){hbLegacyStatus("PEMULIHAN DITOLAK: "+(e.message||String(e)),true);}
  finally{hbLegacyState.busy=false;if(button)button.disabled=false;}
}
Office.onReady(info=>{
  if(info.host!==Office.HostType.Excel)return;
  const toggle=hbLegacyEl("legacyPurchaseToggle"),body=hbLegacyEl("legacyPurchaseBody");
  if(toggle&&body)toggle.addEventListener("click",()=>{
    body.hidden=!body.hidden;
    toggle.textContent=body.hidden?"Pulihkan Riwayat Lama":"Tutup Pemulihan";
    if(!body.hidden)hbLegacyLoad();
  });
  hbLegacyEl("legacyPurchaseReload")?.addEventListener("click",hbLegacyLoad);
  hbLegacyEl("legacyPurchaseSearch")?.addEventListener("input",event=>{
    hbLegacyState.search=String(event.target.value||"").trim().toLowerCase();
    hbLegacyRender();
  });
  hbLegacyEl("legacyPurchaseApply")?.addEventListener("click",hbLegacyCommit);
});
