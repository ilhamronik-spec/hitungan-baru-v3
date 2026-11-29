"use strict";
// Original purchase-input journal (NOT inferred from stock balances) and
// staged sub-name/GB changes for purchased packages on the NEXT shift only.
const HB_PJ_BUILD="6.3.13", HB_PJ_KEY="hitunganV4.purchaseInputJournalV1";
const HB_PJ_MAX_ENTRIES=4;
const HB_PJ_MAX_SETTING_CHARS=16000; // avoid Office document-settings overflow
const hbPjVariant={sourceId:"",sourceName:"",rows:[],filter:"",edits:new Map()};
let hbPjWrapped=false,hbPjWrappingTimer=null;
const hbPjEl=id=>document.getElementById(id);
function hbPjStatus(message,error=false){
  const node=hbPjEl("packageVariantStatus");
  if(node){node.textContent=message;node.style.color=error?"#b42318":"#334155";}
}
function hbPjRead(){
  const value=typeof getSetting==="function"?getSetting(HB_PJ_KEY):null;
  return Array.isArray(value)?value.filter(x=>x&&typeof x==="object"):[];
}
async function hbPjSave(entry){
  const all=hbPjRead().filter(x=>x.targetName!==entry.targetName);
  all.push(entry);
  while(all.length>HB_PJ_MAX_ENTRIES ||
        (all.length>1&&JSON.stringify(all).length>HB_PJ_MAX_SETTING_CHARS))
    all.shift();
  if(JSON.stringify(all).length>HB_PJ_MAX_SETTING_CHARS)
    throw new Error("Catatan belanja terlalu besar untuk disimpan aman di pengaturan workbook. "+
      "Tidak ada sheet yang dibuat; hubungi Admin.");
  setSetting(HB_PJ_KEY,all);
  await saveSettings();
}
function hbPjQty(value){
  const raw=String(value??"").trim();
  if(!/^\d+$/.test(raw))return NaN;
  const n=Number(raw);return Number.isSafeInteger(n)?n:NaN;
}
function hbPjPurchases(data){
  if(!data||typeof data!=="object")return [];
  const groups=[
    {group:"paket",items:data.packages||data.packets||data.paket,first:6,last:75},
    {group:"rokok",items:data.cigarettes||data.rokok,first:178,last:238}
  ];
  const unique=new Map();
  for(const g of groups){
    if(!Array.isArray(g.items))continue;
    for(const x of g.items){
      if(!x||typeof x!=="object")continue;
      const row=Number(x.row),raw=x.qty??x.quantity??x.pcs??x.jumlah;
      if(!Number.isInteger(row)||row<g.first||row>g.last)continue;
      if(raw===undefined||raw===null||raw==="")continue;
      const qty=hbPjQty(raw);
      if(!Number.isFinite(qty))throw new Error("Jumlah input belanja "+g.group+" baris "+row+" tidak valid.");
      if(!qty)continue;
      const key=g.group+":"+row;
      if(unique.has(key))throw new Error("Barang "+key+" diinput dua kali. Periksa belanja.");
      unique.set(key,{group:g.group,row,initialQty:qty,currentQty:qty});
    }
  }
  return [...unique.values()].sort((a,b)=>a.row-b.row);
}
function hbPjFindLastPurchase(sortedSheets){
  const history=hbPjRead();
  for(let index=0;index<sortedSheets.length;index++){
    const sh=sortedSheets[index];
    const entry=history.find(x=>
      String(x.targetName||"").toLowerCase()===String(sh.name).toLowerCase()&&
      Array.isArray(x.rows)&&x.rows.length);
    if(!entry)continue;
    if(entry.status!=="verified")
      throw new Error("Riwayat input belanja '"+sh.name+
        "' BELUM TERVERIFIKASI; jangan gunakan selisih stok sebagai riwayat.");
    const previous=sortedSheets[index+1];
    if(!previous||String(previous.name)!==String(entry.sourceName)||
       (entry.targetId&&String(entry.targetId)!==String(sh.id)))
      throw new Error("Identitas/urutan sheet riwayat belanja berubah. Koreksi diblokir.");
    return {...entry,targetId:sh.id,sourceId:previous.id};
  }
  return null;
}
async function hbPjRecordCorrections(plan){
  const prior=hbPjRead().find(x=>String(x.targetId)===String(plan.targetId)||
    x.targetName===plan.targetName);
  if(!prior||prior.status!=="verified")
    throw new Error("Riwayat input belanja asli tidak ditemukan.");
  const next={...prior,rows:prior.rows.map(x=>({...x}))};
  for(const change of plan.rows){
    const original=next.rows.find(x=>x.group===change.group&&x.row===change.row);
    if(original){
      // Idempotent after a crash between the input-journal update and the
      // correction-journal commit. Never apply an adjustment twice.
      if(original.currentQty!==change.oldQty&&original.currentQty!==change.newQty)
        throw new Error("Jumlah di jurnal belanja telah berubah; muat ulang.");
      original.currentQty=change.newQty;
    }else{
      if(change.oldQty!==0)throw new Error("Jumlah lama tidak sesuai jurnal.");
      next.rows.push({group:change.group,row:change.row,name:change.name,
        initialQty:0,currentQty:change.newQty});
    }
  }
  next.editedAt=Date.now();
  await hbPjSave(next);
  return next;
}
function hbPjValidateVariant(raw){
  const x=String(raw??"").replace(/\s+/g," ").trim();
  if(!x||x.length>65||/^[=+\-@]/.test(x)||/[\r\n\x00-\x1f]/.test(x))
    throw new Error("Nama varian harus 1–65 karakter, bukan rumus Excel dan tanpa baris baru.");
  return x;
}
async function hbPjLoadVariants(){
  if(typeof buildSellingPriceCatalog!=="function")
    throw new Error("Katalog Menu Belanja belum tersedia. Muat ulang add-in.");
  const result=await Excel.run(async ctx=>{
    const ss=ctx.workbook.worksheets;
    ss.load("items/id,items/name,items/position");await ctx.sync();
    const latest=ss.items.reduce((a,b)=>Number(a.position)<Number(b.position)?a:b);
    const range=ss.getItem(latest.id).getRange("A5:C75");
    range.load("values");await ctx.sync();
    return {id:latest.id,name:latest.name,
      products:buildSellingPriceCatalog(range.values,5,"paket")};
  });
  hbPjVariant.sourceId=result.id;
  hbPjVariant.sourceName=result.name;
  hbPjVariant.rows=result.products;
  hbPjVariant.edits.clear();
  hbPjRenderVariants();
  hbPjStatus("Katalog paket sheet terbaru '"+result.name+
    "'. Nama operator tetap; subnama baru berlaku hanya di SHEET BARU saat paket dibeli.");
}

function hbPjRenderVariants(){
  const list=hbPjEl("packageVariantRows");if(!list)return;
  list.replaceChildren();
  const q=hbPjVariant.filter.toLowerCase();
  const rows=hbPjVariant.rows.filter(x=>(x.displayName||x.name).toLowerCase().includes(q));
  for(const item of rows){
    const card=document.createElement("div");card.className="purchase-correction-row";
    const title=document.createElement("div");title.className="purchase-correction-title";
    title.textContent=(item.operator?item.operator+" — ":"")+item.name;
    const note=document.createElement("small");
    note.textContent="Baris "+item.row+" • operator tidak berubah • hanya sheet berikutnya";
    const label=document.createElement("label");label.textContent="Nama varian (GB/hari) baru";
    const input=document.createElement("input");
    input.type="text";input.maxLength=65;
    input.value=hbPjVariant.edits.has(item.row)?
      hbPjVariant.edits.get(item.row):item.name;
    input.dataset.row=String(item.row);
    // Capture every keystroke: pressing Enter to create a shift may bypass
    // a delayed blur/change event in the embedded Excel taskpane.
    input.addEventListener("input",()=>{
      if(input.value!==item.name)hbPjVariant.edits.set(item.row,input.value);
      else hbPjVariant.edits.delete(item.row);
    });
    input.addEventListener("change",()=>{
      try{
        const name=hbPjValidateVariant(input.value);
        if(name===item.name)hbPjVariant.edits.delete(item.row);
        else hbPjVariant.edits.set(item.row,name);
        hbPjStatus("Perubahan varian disiapkan: "+hbPjVariant.edits.size+
          " paket. Nama baru akan diterapkan saat paket dibeli pada sheet berikutnya.");
      }catch(e){
        hbPjStatus(e.message,true);
        input.value=item.name;
        hbPjVariant.edits.delete(item.row);
      }
    });
    label.appendChild(input);card.append(title,note,label);list.appendChild(card);
  }
  if(!rows.length){
    const p=document.createElement("p");p.className="security-note";
    p.textContent="Paket tidak ditemukan.";list.appendChild(p);
  }
}
function hbPjEditsForPurchase(sourceName,purchases){
  if(!hbPjVariant.edits.size)return [];
  if(hbPjVariant.sourceName!==sourceName)
    throw new Error("Varian masih berasal dari sheet '"+hbPjVariant.sourceName+
      "'. Muat ulang daftar nama sebelum membuat shift.");
  const purchased=new Set(purchases.filter(x=>x.group==="paket"&&x.currentQty>0).map(x=>x.row));
  const edits=[];
  for(const [row,input] of hbPjVariant.edits){
    const original=hbPjVariant.rows.find(x=>x.row===row);
    if(!original)throw new Error("Baris varian "+row+" tidak ditemukan.");
    const newName=hbPjValidateVariant(input);
    if(!purchased.has(row))
      throw new Error("Nama "+original.displayName+
        " hanya boleh diganti bila jumlah BELANJA paket ini diisi.");
    if(hbPjVariant.rows.some(x=>x.row!==row&&x.operator===original.operator&&
      (hbPjVariant.edits.get(x.row)||x.name).toLowerCase()===newName.toLowerCase()))
      throw new Error("Nama "+newName+" sudah dipakai paket lain dalam operator "+
        original.operator+".");
    edits.push({row,oldName:original.name,newName,operator:original.operator});
  }
  return edits;
}
async function hbPjRecordInput(targetName,purchaseData){
  const rows=hbPjPurchases(purchaseData);
  if(!rows.length&&hbPjVariant.edits.size)
    throw new Error("Ubah nama varian memerlukan input belanja paket pada shift yang sama.");
  if(!rows.length)return null;
  const source=await Excel.run(async ctx=>{
    const sh=ctx.workbook.worksheets.getActiveWorksheet();
    sh.load("id,name");
    const references=rows.map(x=>{
      const cell=sh.getRange("A"+x.row);cell.load("values");
      return {x,cell};
    });
    await ctx.sync();
    return {id:sh.id,name:sh.name,rows:references.map(({x,cell})=>
      ({...x,name:String(cell.values[0][0]??"").trim()}))};
  });
  if(source.rows.some(x=>!x.name))
    throw new Error("Nama barang belanja tidak lengkap pada sheet sumber.");
  const variants=hbPjEditsForPurchase(source.name,rows);
  if(hbPjRead().some(x=>x.targetName===targetName&&x.status!=="cancelled"))
    throw new Error("Catatan input belanja untuk '"+targetName+
      "' sudah ada. Jangan buat sheet duplikat.");
  const entry={targetName,sourceName:source.name,sourceId:source.id,
    createdAt:Date.now(),status:"pending",rows:source.rows,variants};
  await hbPjSave(entry);
  return entry;
}
async function hbPjApplyVariantNames(entry){
  if(!entry?.variants?.length)return;
  const pw=requireSecret();
  await Excel.run(async ctx=>{
    const sh=ctx.workbook.worksheets.getItem(entry.targetName);
    sh.load("id,name,protection/protected");
    const a1=sh.getRange("A1");a1.format.protection.load("locked");
    const cells=entry.variants.map(x=>{
      const r=sh.getRange("A"+x.row);r.load("values");r.load("formulas");
      return {...x,r};
    });
    await ctx.sync();
    for(const x of cells){
      const name=String(x.r.values[0][0]??"").trim();
      if(name!==x.oldName&&name!==x.newName)
        throw new Error("Nama pada sheet baru A"+x.row+
          " berubah. Tidak boleh menimpa identitas paket.");
      if(String(x.r.formulas[0][0]??"").startsWith("="))
        throw new Error("A"+x.row+" merupakan rumus; tidak boleh diganti.");
    }
    const protectedBefore=Boolean(sh.protection.protected);
    const wasFull=protectedBefore&&a1.format.protection.locked===true;
    let unprotected=false;
    try{
      if(protectedBefore){
        unprotected=true;sh.protection.unprotect(pw);await ctx.sync();
      }
      for(const x of cells){
        if(String(x.r.values[0][0]??"").trim()!==x.newName)
          x.r.values=[[x.newName]];
      }
      await ctx.sync();
    }finally{
      if(unprotected){
        if(wasFull)fullLock(sh,pw);else workingLock(sh,pw);
        await ctx.sync();
      }
    }
  });
}
async function hbPjVerifyInput(entry){
  return Excel.run(async ctx=>{
    const current=ctx.workbook.worksheets.getItem(entry.targetName);
    const previous=ctx.workbook.worksheets.getItem(entry.sourceName);
    current.load("id,name");previous.load("id,name");
    const inputs=entry.rows.map(x=>{
      const r=current.getRange((x.group==="paket"?"D":"O")+x.row);
      r.load("values");
      const last=x.group==="paket"?previous.getRange("E"+x.row):null;
      if(last)last.load("values");
      return {x,r,last};
    });
    const names=entry.variants.map(x=>{
      const r=current.getRange("A"+x.row);r.load("values");return {x,r};
    });
    await ctx.sync();
    for(const {x,r,last} of inputs){
      const v=r.values[0][0];
      if(x.group==="rokok"){
        if(Number(v)!==x.currentQty)
          throw new Error("Pembelian Rokok O"+x.row+" tidak sesuai input "+
            x.currentQty+" pcs.");
      }else{
        const rawPrior=last.values[0][0];
        const preceding=rawPrior===""||rawPrior===null?0:rawPrior;
        if(typeof preceding!=="number"||typeof v!=="number"||
           !Number.isFinite(preceding)||v!==preceding+x.currentQty)
          throw new Error("Paket D"+x.row+
            " tidak sesuai jumlah INPUT "+x.currentQty+
            " pcs dan stok sebelumnya. Status belanja tetap PENDING.");
      }
    }
    for(const {x,r} of names){
      if(String(r.values[0][0]??"").trim()!==x.newName)
        throw new Error("Nama varian A"+x.row+" belum berhasil disimpan.");
    }
    return current.id;
  });
}
async function hbPjFinalize(entry){
  await hbPjApplyVariantNames(entry);
  entry.targetId=await hbPjVerifyInput(entry);
  entry.status="verified";entry.verifiedAt=Date.now();
  await hbPjSave(entry);
  hbPjVariant.edits.clear();
  hbPjStatus("TERVERIFIKASI: "+entry.rows.length+
    " jenis belanja asli tercatat untuk '"+entry.targetName+
    "'; "+entry.variants.length+" nama varian baru diterapkan.");
}

async function hbPjCheckPending(){
  const pending=hbPjRead().filter(x=>x.status==="pending");
  for(const entry of pending){
    const exists=await Excel.run(async ctx=>{
      const ss=ctx.workbook.worksheets;ss.load("items/name");
      await ctx.sync();return ss.items.some(x=>x.name===entry.targetName);
    });
    if(!exists){
      entry.status="cancelled";await hbPjSave(entry);continue;
    }
    throw new Error("Sheet '"+entry.targetName+
      "' sudah ada tetapi RIWAYAT INPUT masih PENDING. Jangan membuat shift duplikat; "+
      "minta Admin meninjau sheet tersebut.");
  }
}
function hbPjInstallCreationWrapper(){
  if(hbPjWrappingTimer)clearInterval(hbPjWrappingTimer);
  hbPjWrappingTimer=setInterval(()=>{
    if(hbPjWrapped){clearInterval(hbPjWrappingTimer);return;}
    if(typeof createNewDaySheet!=="function"||
       typeof requireSecret!=="function")return;
    // Install outside the V2, transfer and shift/auto-lock wrappers.
    if(typeof shiftCreateWrapped!=="undefined"&&!shiftCreateWrapped)return;
    if(typeof displayTransferWrapped!=="undefined"&&!displayTransferWrapped)return;
    const original=createNewDaySheet;
    createNewDaySheet=async function(person,name,purchaseData){
      if(typeof hbPcBusy==="function"&&hbPcBusy())
        throw new Error("Koreksi Belanja sedang berlangsung. Tidak boleh membuat shift bersamaan.");
      if(typeof refreshShiftSettingsFromWorkbook==="function")
        await refreshShiftSettingsFromWorkbook();
      await hbPjCheckPending();
      // Saving occurs BEFORE V2 creates/clones any worksheet.
      const entry=await hbPjRecordInput(name,purchaseData);
      let result;
      try{result=await original(person,name,purchaseData);}
      catch(e){
        if(entry)hbPjStatus("RIWAYAT INPUT untuk '"+name+
          "' tersimpan sebagai PENDING: "+(e.message||String(e)),true);
        throw e;
      }
      if(entry){
        try{await hbPjFinalize(entry);}
        catch(e){
          hbPjStatus("Sheet '"+name+
            "' sudah dibuat tetapi riwayat/nama varian BELUM TERVERIFIKASI: "+
            (e.message||String(e)),true);
          throw new Error("Sheet SUDAH ADA, tetapi input belanja belum terverifikasi: "+
            (e.message||String(e))+
            ". JANGAN membuat sheet duplikat. Hubungi Admin.");
        }
      }
      return result;
    };
    hbPjWrapped=true;
    clearInterval(hbPjWrappingTimer);hbPjWrappingTimer=null;
  },350);
}
Office.onReady(info=>{
  if(info.host!==Office.HostType.Excel)return;
  const toggle=hbPjEl("packageVariantToggle"),
    body=hbPjEl("packageVariantBody");
  if(toggle&&body)toggle.addEventListener("click",async()=>{
    body.hidden=!body.hidden;
    toggle.textContent=body.hidden?"Ubah Nama Varian":"Tutup Nama Varian";
    if(!body.hidden){
      try{
        // Collapsing and reopening the editor must not delete staged names.
        if(!hbPjVariant.rows.length)await hbPjLoadVariants();
        else hbPjRenderVariants();
      }catch(e){hbPjStatus(e.message||String(e),true);}
    }
  });
  hbPjEl("packageVariantReload")?.addEventListener("click",async()=>{
    try{await hbPjLoadVariants();}catch(e){hbPjStatus(e.message||String(e),true);}
  });
  hbPjEl("packageVariantSearch")?.addEventListener("input",event=>{
    hbPjVariant.filter=String(event.target.value||"").trim();
    hbPjRenderVariants();
  });
  const form=hbPjEl("newDayForm");
  if(form)form.addEventListener("submit",event=>{
    if(hbPjEl("modeShopping")?.checked&&!hbPjWrapped){
      event.preventDefault();event.stopImmediatePropagation();
      hbPjStatus("Pencatatan input belanja belum siap; pembuatan sheet DIBATALKAN. Muat ulang add-in.",true);
    }
  },true);
  hbPjInstallCreationWrapper();
});
