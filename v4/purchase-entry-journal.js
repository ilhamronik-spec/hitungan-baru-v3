"use strict";
// Original purchase-input journal (NOT inferred from stock balances) and
// staged sub-name/GB changes for purchased packages on the NEXT shift only.
const HB_PJ_BUILD="6.4.11", HB_PJ_KEY="hitunganV4.purchaseInputJournalV1";
const HB_PJ_MAX_ENTRIES=4;
const HB_PJ_MAX_SETTING_CHARS=16000; // avoid Office document-settings overflow
const hbPjVariant={sourceId:"",sourceName:"",rows:[],filter:"",edits:new Map()};
let hbPjWrapped=false,hbPjWrappingTimer=null,hbPjCreateBusy=false;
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
// Read-only history and backup of submitted, blocked inputs. Never turn
// an archived entry into a new purchase automatically.
const HB_PJ_DRAFT_KEY="hitunganV4.blockedPurchaseDraftsV1";
function hbPjDrafts(){
  const raw=getSetting(HB_PJ_DRAFT_KEY);
  return Array.isArray(raw)?raw.filter(x=>x&&Array.isArray(x.rows)):[];
}
function hbPjDraftAmounts(data){
  const result=new Map();
  for(const [group,items] of [["paket",data?.packages||data?.packets||data?.paket],
    ["rokok",data?.cigarettes||data?.rokok]]){
    if(!Array.isArray(items))continue;
    for(const item of items){
      if(!item||typeof item!=="object")continue;
      const keys=group==="paket"?
        ["newCost","basePrice","costPrice","unitCost","cost","buyPrice","hargaDasar","price","harga"]:
        ["totalCost","totalPurchase","purchaseTotal","amount","total","spend","buyTotal","totalPrice","hargaBelanja","hargaTotal"];
      for(const k of keys){
        const raw=String(item[k]??"").trim();
        if(/^\d+$/.test(raw)&&Number.isSafeInteger(Number(raw))&&Number(raw)>0){
          result.set(group+":"+Number(item.row),{amount:Number(raw),kind:group==="paket"?"harga dasar":"total modal belanja"});
          break;
        }
      }
    }
  }
  return result;
}
async function hbPjBackupBlockedInput(target,purchaseData){
  const rows=hbPjPurchases(purchaseData);
  if(!rows.length)return;
  const amounts=hbPjDraftAmounts(purchaseData);
  const source=await Excel.run(async ctx=>{
    const sh=ctx.workbook.worksheets.getActiveWorksheet();
    sh.load("id,name");
    const refs=rows.map(x=>{const r=sh.getRange("A"+x.row);r.load("values");return {x,r};});
    await ctx.sync();
    return {id:String(sh.id),name:sh.name,rows:refs.map(({x,r})=>({
      ...x,name:String(r.values[0][0]??"").trim(),
      ...amounts.get(x.group+":"+x.row)
    }))};
  });
  const entry={targetName:target,sourceName:source.name,sourceId:source.id,
    rows:source.rows,createdAt:Date.now(),status:"draft",
    variants:[...hbPjVariant.edits].map(([row,newName])=>({row,newName}))};
  const list=hbPjDrafts().filter(x=>x.targetName!==target||x.sourceId!==source.id);
  list.push(entry);
  const retained=list.slice(-3);
  if(JSON.stringify(retained).length>15000)throw new Error("Catatan percobaan terlalu besar untuk disimpan.");
  setSetting(HB_PJ_DRAFT_KEY,retained);await saveSettings();
  hbPjRenderHistory();
}
async function hbPjRemoveCommittedDraft(entry){
  if(!entry)return;
  const before=hbPjDrafts();
  const after=before.filter(x=>x.targetName!==entry.targetName||String(x.sourceId)!==String(entry.sourceId));
  if(after.length!==before.length){setSetting(HB_PJ_DRAFT_KEY,after);await saveSettings();}
}
function hbPjRenderHistory(){
  const el=hbPjEl("purchaseInputHistory");
  if(!el)return;
  const history=hbPjRead(),drafts=hbPjDrafts();
  el.replaceChildren();
  const entries=[...history,...drafts.filter(x=>!history.some(y=>
    y.targetName===x.targetName&&String(y.sourceId)===String(x.sourceId)&&y.status==="verified"))]
    .sort((a,b)=>Number(b.createdAt||0)-Number(a.createdAt||0));
  if(!entries.length){
    el.textContent="Belum ada riwayat input yang tersimpan. Isian lama yang belum sempat dicatat tidak dapat dipulihkan dari jurnal.";
    return;
  }
  for(const entry of entries){
    const group=document.createElement("details");
    const label=document.createElement("summary");
    const status=entry.status==="verified"?"TERVERIFIKASI":
      entry.status==="pending"?"PENDING — periksa sheet":
      entry.status==="draft"?"ISIAN TERTUNDA — belum diterapkan dari catatan ini":
      "PERCOBAAN DIBATALKAN — bukan bukti stok masuk";
    label.textContent=entry.targetName+" · "+status+" ("+entry.rows.length+" jenis)";
    group.appendChild(label);
    const text=document.createElement("div");text.style.cssText="white-space:pre-wrap;overflow-wrap:anywhere;font-size:12px;padding:6px 0";
    const variants=new Map((entry.variants||[]).map(x=>[x.row,x.newName]));
    text.textContent="Sumber: "+entry.sourceName+"\n"+entry.rows.map(x=>{
      const qty=x.currentQty??x.initialQty;
      const changed=x.initialQty!==undefined&&x.initialQty!==qty?
        " (input awal "+x.initialQty+" pcs)":"";
      const name=x.group==="paket"&&variants.has(x.row)?x.name+" → "+variants.get(x.row):x.name;
      return (x.group==="paket"?"Paket":"Rokok")+" "+name+" ["+(x.group==="paket"?"D":"O")+x.row+"]: "+
        qty+" pcs"+changed+(x.amount?" | "+x.kind+" Rp"+Number(x.amount).toLocaleString("id-ID"):"");
    }).join("\n");
    group.appendChild(text);el.appendChild(group);
  }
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
// Inline fields in the existing V2 purchase list; don't replace V2's
// qty/cost controls or send renamed strings as purchasing identities.
let hbPjInlineLoading=null,hbPjInlineScheduled=false,hbPjInlineGeneration=0;
function hbPjNormalizeTitle(raw){
  return String(raw??"").normalize("NFKC").toLocaleLowerCase("id-ID")
    .replace(/[‐‑‒–—−]/g,"-").replace(/\s+/g,"").trim();
}
function hbPjMatchInline(title,rows,rowHint){
  const normalized=hbPjNormalizeTitle(title);
  if(!normalized)return null;
  const matches=rows.filter(x=>{
    const names=[x.displayName,x.operator?x.operator+" - "+x.name:x.name,
      x.operator?x.operator+" "+x.name:x.name];
    return names.some(name=>hbPjNormalizeTitle(name)===normalized);
  });
  if(rowHint!==null&&rowHint!==undefined&&rowHint!==""){
    const hinted=matches.filter(x=>x.row===Number(rowHint));
    return hinted.length===1?hinted[0]:null;
  }
  return matches.length===1?matches[0]:null;
}
function hbPjShoppingVisible(){
  return Boolean(hbPjEl("modeShopping")?.checked&&!hbPjEl("shoppingSection")?.hidden);
}
function hbPjPackageTab(){
  const p=hbPjEl("packageTab"),c=hbPjEl("cigaretteTab");
  if(c&&(c.getAttribute("aria-selected")==="true"||c.classList.contains("active")))return false;
  return Boolean(p&&(p.getAttribute("aria-selected")==="true"||p.classList.contains("active")));
}
async function hbPjLoadVariants(){
  if(hbPjInlineLoading)return hbPjInlineLoading;
  if(typeof buildSellingPriceCatalog!=="function")
    throw new Error("Katalog Menu Belanja belum tersedia. Muat ulang add-in.");
  const generation=hbPjInlineGeneration;
  const load=(async()=>{
    const result=await Excel.run(async ctx=>{
      const sh=ctx.workbook.worksheets.getActiveWorksheet();
      sh.load("id,name");
      const range=sh.getRange("A5:C75");
      range.load("values");await ctx.sync();
      return {id:sh.id,name:sh.name,
        products:buildSellingPriceCatalog(range.values,5,"paket")};
    });
    if(generation!==hbPjInlineGeneration)return;
    if(hbPjVariant.sourceId&&hbPjVariant.sourceId!==result.id&&hbPjVariant.edits.size){
      hbPjStatus("Sheet sumber berubah. Kembali ke '"+hbPjVariant.sourceName+
        "' untuk melanjutkan isian nama, atau muat ulang panel untuk membatalkan isian.",true);
      return;
    }
    if(hbPjVariant.sourceId!==result.id)hbPjVariant.edits.clear();
    // Don't carry edits over a changed original product at the same row.
    for(const [row] of hbPjVariant.edits){
      const before=hbPjVariant.rows.find(x=>x.row===row);
      const after=result.products.find(x=>x.row===row);
      if(!before||!after||before.name!==after.name||before.operator!==after.operator){
        throw new Error("Katalog paket berubah pada baris "+row+
          ". Muat ulang panel sebelum membuat sheet baru.");
      }
    }
    hbPjVariant.sourceId=result.id;
    hbPjVariant.sourceName=result.name;
    hbPjVariant.rows=result.products;
    hbPjRenderVariants();
  })();
  hbPjInlineLoading=load;
  try{await load;}finally{
    if(hbPjInlineLoading===load)hbPjInlineLoading=null;
    if(generation!==hbPjInlineGeneration)hbPjScheduleInline(true);
  }
}
function hbPjRenderVariants(){
  const list=hbPjEl("productList");if(!list||!hbPjShoppingVisible())return;
  if(!hbPjPackageTab()){
    list.querySelectorAll(".hb-pj-inline-variant").forEach(x=>x.remove());
    return;
  }
  if(!hbPjVariant.rows.length)return;
  const cards=[...list.querySelectorAll(".product-row")];
  let matched=0,unmatched=0;
  for(const card of cards){
    const heading=card.querySelector(".product-name");
    const item=hbPjMatchInline(heading?.textContent,hbPjVariant.rows,card.dataset.row);
    const old=card.querySelector(".hb-pj-inline-variant");
    if(!item){if(old)old.remove();unmatched++;continue;}
    matched++;
    const identity=hbPjVariant.sourceId+":"+item.row+":"+item.displayName;
    if(old&&old.dataset.identity===identity)continue;
    if(old)old.remove();
    const label=document.createElement("label");
    label.className="hb-pj-inline-variant";
    label.dataset.identity=identity;
    label.style.cssText="display:block;margin:8px 0 6px;font-size:12px;line-height:1.35;font-weight:600";
    label.textContent="Nama varian (ubah jika perlu)";
    const input=document.createElement("input");
    input.type="text";input.maxLength=65;input.autocomplete="off";
    input.setAttribute("aria-label","Nama varian "+item.displayName);
    input.style.cssText="display:block;width:100%;box-sizing:border-box;min-width:0;margin-top:4px";
    input.value=hbPjVariant.edits.get(item.row)??item.name;
    input.defaultValue=item.name;
    // Setting defaultValue can change a pristine input's value in browsers.
    input.value=hbPjVariant.edits.get(item.row)??item.name;
    input.addEventListener("input",()=>{
      if(input.value===item.name)hbPjVariant.edits.delete(item.row);
      else hbPjVariant.edits.set(item.row,input.value);
      input.setCustomValidity("");
      hbPjStatus(hbPjVariant.edits.size?
        hbPjVariant.edits.size+" nama paket diubah; berlaku saat paket tersebut dibeli.":
        "Nama varian boleh dibiarkan seperti semula.");
    });
    input.addEventListener("change",()=>{
      try{
        const value=hbPjValidateVariant(input.value);
        input.value=value;input.setCustomValidity("");
        if(value===item.name)hbPjVariant.edits.delete(item.row);
        else hbPjVariant.edits.set(item.row,value);
      }catch(e){input.setCustomValidity(e.message);hbPjStatus(e.message,true);}
    });
    // Enter inside a rename field must not accidentally submit a new shift.
    input.addEventListener("keydown",e=>{if(e.key==="Enter"){e.preventDefault();input.blur();}});
    label.appendChild(input);
    const meta=card.querySelector(".product-meta");
    const fields=card.querySelector(".purchase-fields");
    if(fields&&fields.parentElement===card)card.insertBefore(label,fields);
    else if(meta)meta.insertAdjacentElement("afterend",label);
    else card.appendChild(label);
  }
  if(unmatched)hbPjStatus("Nama varian tersedia pada "+matched+
    " paket; "+unmatched+" baris belum cocok dengan katalog. Muat ulang daftar barang.",true);
}
function hbPjScheduleInline(reload=false){
  if(reload)hbPjInlineGeneration++;
  if(hbPjInlineScheduled)return;
  hbPjInlineScheduled=true;
  setTimeout(async()=>{
    hbPjInlineScheduled=false;
    if(!hbPjShoppingVisible()||!hbPjPackageTab())return;
    try{
      if(!hbPjVariant.rows.length||reload)await hbPjLoadVariants();
      else hbPjRenderVariants();
    }catch(e){hbPjStatus(e.message||String(e),true);}
  },0);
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
  if(hbPjVariant.edits.size&&String(source.id)!==String(hbPjVariant.sourceId))
    throw new Error("Sheet sumber tidak sama dengan isian nama paket. Muat ulang panel.");
  const variants=hbPjEditsForPurchase(source.name,rows);
  for(const change of variants){
    const actual=source.rows.find(x=>x.group==="paket"&&x.row===change.row);
    if(!actual||actual.name!==change.oldName)
      throw new Error("Nama asli paket pada baris "+change.row+" berubah. Muat ulang daftar.");
  }
  if(hbPjRead().some(x=>x.targetName===targetName&&x.status!=="cancelled"))
    throw new Error("Catatan input belanja untuk '"+targetName+
      "' sudah ada. Jangan buat sheet duplikat.");
  const amounts=hbPjDraftAmounts(purchaseData);
  const entry={targetName,sourceName:source.name,sourceId:source.id,
    createdAt:Date.now(),status:"pending",rows:source.rows.map(x=>({...x,...amounts.get(x.group+":"+x.row)})),variants};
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
// Read-only verification of the saved purchase intent. Never add stock,
// overwrite prices, or use inferred quantities to mark an intent verified.
function hbPjReadStock(raw){
  if(raw===""||raw===null)return 0;
  return typeof raw==="number"&&Number.isSafeInteger(raw)&&raw>=0?raw:NaN;
}
function hbPjCompareSavedRows(rows){
  const errors=[];
  for(const {item:x,currentName,previousName,actual,previous,expectedName} of rows){
    const cell=(x.group==="paket"?"D":"O")+x.row;
    if(previousName!==x.name||currentName!==expectedName)
      errors.push("A"+x.row+" "+x.name+": nama sumber/tujuan berbeda; seharusnya '"+x.name+"' → '"+expectedName+"', terbaca '"+previousName+"' → '"+currentName+"'.");
    const opening=x.group==="paket"?hbPjReadStock(previous):0;
    const quantity=hbPjReadStock(x.currentQty);
    const value=hbPjReadStock(actual);
    const expected=opening+quantity;
    if(!Number.isSafeInteger(expected)||!Number.isSafeInteger(value)||value!==expected)
      errors.push(cell+" "+expectedName+": jurnal "+String(x.currentQty)+" pcs"+
        (x.group==="paket"?", stok akhir sebelumnya "+String(previous===null||previous===""?0:previous)+" pcs":"")+
        ", seharusnya "+(Number.isFinite(expected)?expected:"tidak valid")+
        ", terbaca "+String(actual===null||actual===""?0:actual)+
        (Number.isFinite(expected)&&Number.isFinite(value)?" (beda "+(value-expected)+" pcs)":"")+".");
  }
  return errors;
}
async function hbPjInspectInput(entry){
  if(!Array.isArray(entry.rows)||!entry.rows.length)throw new Error("Jurnal belanja kosong/rusak; perlu pemeriksaan Admin.");
  const variants=Array.isArray(entry.variants)?entry.variants:[];
  const seen=new Set();
  for(const x of entry.rows){
    const validGroup=x.group==="paket"||x.group==="rokok";
    const key=x.group+":"+x.row;
    if(!validGroup||!Number.isInteger(x.row)||(x.group==="paket"?(x.row<6||x.row>75):(x.row<178||x.row>238))||
      seen.has(key)||typeof x.name!=="string"||!x.name.trim()||
      typeof x.currentQty!=="number"||!Number.isSafeInteger(x.currentQty)||x.currentQty<0)
      throw new Error("Baris jurnal belanja tidak valid; perlu pemeriksaan Admin.");
    seen.add(key);
  }
  const byRow=new Map();
  for(const x of variants){
    if(!seen.has("paket:"+x.row)||byRow.has(x.row)||
      !entry.rows.some(r=>r.group==="paket"&&r.row===x.row&&r.name===x.oldName))
      throw new Error("Identitas perubahan nama dalam jurnal tidak cocok.");
    byRow.set(x.row,hbPjValidateVariant(x.newName));
  }
  return Excel.run(async ctx=>{
    const ss=ctx.workbook.worksheets;
    ss.load("items/id,items/name,items/position");await ctx.sync();
    const order=[...ss.items].sort((a,b)=>a.position-b.position);
    const index=order.findIndex(x=>x.name===entry.targetName);
    if(index<0)return {exists:false};
    const target=order[index],source=order[index+1];
    if(!source||source.name!==entry.sourceName||
       (entry.sourceId&&String(source.id)!==String(entry.sourceId))||
       (entry.targetId&&String(target.id)!==String(entry.targetId)))
      throw new Error("Identitas/urutan sheet "+entry.targetName+" dan "+entry.sourceName+" berubah; perlu pemeriksaan Admin.");
    const current=ss.getItem(target.id),previous=ss.getItem(source.id);
    const inputs=entry.rows.map(x=>{
      const r=current.getRange((x.group==="paket"?"D":"O")+x.row);
      const last=x.group==="paket"?previous.getRange("E"+x.row):null;
      const currName=current.getRange("A"+x.row),prevName=previous.getRange("A"+x.row);
      for(const cell of [r,last,currName,prevName])if(cell)cell.load("values");
      return {x,r,last,currName,prevName};
    });
    await ctx.sync();
    const rows=inputs.map(({x,r,last,currName,prevName})=>({
      item:x,actual:r.values[0][0],previous:last?last.values[0][0]:0,
      currentName:String(currName.values[0][0]??"").trim(),
      previousName:String(prevName.values[0][0]??"").trim(),
      expectedName:x.group==="paket"?(byRow.get(x.row)??x.name):x.name
    }));
    return {exists:true,targetId:String(target.id),errors:hbPjCompareSavedRows(rows)};
  });
}
async function hbPjVerifyInput(entry){
  const check=await hbPjInspectInput(entry);
  if(!check.exists)throw new Error("Sheet "+entry.targetName+" tidak ditemukan.");
  if(check.errors.length)throw new Error(check.errors.join("\n"));
  return check.targetId;
}
async function hbPjFinalize(entry){
  await hbPjApplyVariantNames(entry);
  entry.targetId=await hbPjVerifyInput(entry);
  entry.status="verified";entry.verifiedAt=Date.now();
  await hbPjSave(entry);
  try{await hbPjRemoveCommittedDraft(entry);}catch(_){}
  hbPjRenderHistory();
  hbPjVariant.edits.clear();
  hbPjVariant.rows=[];hbPjVariant.sourceId="";hbPjVariant.sourceName="";
  hbPjEl("productList")?.querySelectorAll(".hb-pj-inline-variant").forEach(x=>x.remove());
  hbPjStatus("TERVERIFIKASI: "+entry.rows.length+
    " jenis belanja asli tercatat untuk '"+entry.targetName+
    "'; "+entry.variants.length+" nama varian baru diterapkan.");
}

function hbPjRecoveryStatus(message,error=false){
  const node=hbPjEl("purchaseJournalRecoveryStatus");
  if(node){node.hidden=!message;node.textContent=message;node.style.color=error?"#b42318":"#166534";}
}
let hbPjRecoveryBusy=false;
async function hbPjCheckPending(){
  if(hbPjRecoveryBusy)throw new Error("Verifikasi ulang jurnal belanja masih berlangsung.");
  hbPjRecoveryBusy=true;
  const restored=[];
  try{
    const pending=hbPjRead().filter(x=>x.status==="pending");
    for(const entry of pending){
      const check=await hbPjInspectInput(entry);
      if(!check.exists){
        // No target sheet exists, so the saved intent was never committed
        // to a sheet of that identity. Do not reuse its purchase quantities.
        await hbPjSave({...entry,status:"cancelled",cancelledAt:Date.now()});
        continue;
      }
      if(check.errors.length){
        const details="BELANJA '"+entry.targetName+"' belum cocok dengan jurnal:\n"+
          check.errors.join("\n")+"\nPeriksa sel di atas dengan nota asli. Tidak ada stok, harga atau nama yang diubah.";
        throw new Error(details);
      }
      // Refresh and compare the still-pending record before saving status.
      if(typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();
      const latest=hbPjRead().find(x=>x.targetName===entry.targetName);
      if(!latest)throw new Error("Jurnal "+entry.targetName+" berubah saat diverifikasi.");
      if(latest.status==="verified"){restored.push(entry.targetName);continue;}
      if(latest.status!=="pending"||JSON.stringify(latest)!==JSON.stringify(entry))
        throw new Error("Isi jurnal "+entry.targetName+" berubah. Periksa ulang.");
      await hbPjSave({...latest,targetId:check.targetId,status:"verified",verifiedAt:Date.now(),recoveredAt:Date.now()});
      restored.push(entry.targetName);
    }
    const msg=restored.length?"Jurnal belanja terverifikasi ulang: "+restored.join(", ")+". Tidak ada stok yang ditambah atau diubah.": "Tidak ada jurnal belanja tertunda.";
    hbPjRecoveryStatus(msg,false);
    hbPjRenderHistory();
    return restored;
  }catch(e){
    hbPjRecoveryStatus(e.message||String(e),true);
    throw e;
  }finally{hbPjRecoveryBusy=false;}
}
async function hbPjRecheckPendingFromUi(){
  if(typeof getSetting!=="function"||getSetting("hitunganV4.enabled")!==true)return;
  if(hbPjCreateBusy||hbPjRecoveryBusy)return;
  // Do not perform concurrent settings writes with correction/shift jobs.
  await hbPjWaitForWorkbook();
  if(hbPjCreateBusy||hbPjRecoveryBusy)return;
  if(typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();
  if(hbPjCreateBusy||hbPjRecoveryBusy)return;
  return hbPjCheckPending();
}
// Only a real purchase correction is a correction conflict. Background
// audits get a bounded opportunity to complete before the strict preflight.
async function hbPjWaitForWorkbook(){
  for(let i=0;i<40;i++){
    if(typeof hbUcState!=="undefined"&&hbUcState.busy)
      throw new Error("Koreksi Belanja benar-benar sedang menyimpan. Tunggu sampai selesai.");
    if((typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)||
       (typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress))
      throw new Error("Proses pembuatan shift atau hitung ulang balance lain masih berlangsung.");
    const busy=(typeof hbFormulaAuditBusy!=="undefined"&&hbFormulaAuditBusy)||
      (typeof hbHistoricalLockAuditBusy!=="undefined"&&hbHistoricalLockAuditBusy)||
      (typeof hbMarginColorBusy!=="undefined"&&hbMarginColorBusy)||
      (typeof minesRecoveryBusy!=="undefined"&&minesRecoveryBusy)||
      (typeof adminGlobalUnmaskBusy!=="undefined"&&adminGlobalUnmaskBusy)||
      (typeof shiftAutoLockBusy!=="undefined"&&shiftAutoLockBusy);
    if(!busy)return;
    if(i===0&&typeof setSecurityStatus==="function")
      setSecurityStatus("Menunggu pemeriksaan atau proteksi workbook selesai sebelum validasi sheet baru...",false);
    await new Promise(resolve=>setTimeout(resolve,500));
  }
  throw new Error("Pemeriksaan/proteksi workbook belum selesai. Tidak ada sheet baru dibuat. Coba lagi setelah pemeriksaan selesai.");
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
      if(typeof hbCatalogBusy!=="undefined"&&hbCatalogBusy)throw new Error("Pendaftaran produk masih berjalan.");
      if(hbPjCreateBusy||hbPjRecoveryBusy)throw new Error("Pembuatan shift atau verifikasi jurnal belanja masih berlangsung.");
      hbPjCreateBusy=true;
      try{
      await hbPjWaitForWorkbook();
      if(typeof refreshShiftSettingsFromWorkbook==="function")
        await refreshShiftSettingsFromWorkbook();
      if(typeof hbUcPending==="function"&&hbUcPending())
        throw new Error("Ada koreksi belanja yang belum terverifikasi. Admin perlu memeriksa Koreksi Belanja sebelum shift baru.");
      if(typeof hbUcAssertNoLegacyPending==="function")hbUcAssertNoLegacyPending();
      try{
        if(typeof hbDisplayRecoverBeforeCreate==="function")await hbDisplayRecoverBeforeCreate();
        await hbPjCheckPending();
      }catch(e){
        // Keep exact submitted input if the earlier shift blocks creation.
        try{await hbPjBackupBlockedInput(name,purchaseData);}
        catch(backupError){throw new Error((e.message||String(e))+"\nCadangan isian baru juga belum tersimpan: "+(backupError.message||String(backupError)));}
        throw e;
      }
      await hbPjWaitForWorkbook();
      await preflightRkaPurchaseClearance(name);
      // Save submitted quantities even if a later formula/display guard fails.
      await hbPjBackupBlockedInput(name,purchaseData);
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
      if(typeof hbDisplayFinalizeNewShift!=="function")
        throw new Error("Sheet sudah dibuat, tetapi verifikasi transfer Display belum siap. Jangan buat sheet duplikat.");
      await hbDisplayFinalizeNewShift(name);
      // This is the outermost successful creation path: prices, display,
      // opening transactions and purchase records are already verified.
      try{if(typeof window!=="undefined"&&window.hbPaneLifecycle)window.hbPaneLifecycle.afterCreated(name);}catch(_){}
      return result;
      }finally{hbPjCreateBusy=false;}
    };
    hbPjWrapped=true;
    clearInterval(hbPjWrappingTimer);hbPjWrappingTimer=null;
  },350);
}
Office.onReady(info=>{
  if(info.host!==Office.HostType.Excel)return;
  const list=hbPjEl("productList"),shopping=hbPjEl("shoppingSection");
  const hist=hbPjEl("purchaseInputHistoryDetails");
  if(hist)hist.addEventListener("toggle",async()=>{
    if(!hist.open)return;
    try{
      if(!hbPjCreateBusy&&!hbPjRecoveryBusy&&!(typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)&&
         typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();
      hbPjRenderHistory();
    }catch(e){hbPjStatus("Riwayat belum dapat dibaca: "+(e.message||String(e)),true);}
  });
  if(list&&shopping){
    const watch=new MutationObserver(()=>hbPjScheduleInline());
    watch.observe(list,{childList:true,subtree:true});
    watch.observe(shopping,{attributes:true,attributeFilter:["hidden"]});
    for(const id of ["packageTab","cigaretteTab"]){
      const tab=hbPjEl(id);
      if(tab)watch.observe(tab,{attributes:true,attributeFilter:["class","aria-selected"]});
    }
    hbPjEl("modeShopping")?.addEventListener("change",()=>hbPjScheduleInline(true));
    hbPjEl("reloadProducts")?.addEventListener("click",()=>hbPjScheduleInline(true));
    // Re-read on a real worksheet change; preserve unsaved names for the
    // original worksheet, and verify source identity before writing.
    Excel.run(async ctx=>{
      ctx.workbook.worksheets.onActivated.add(()=>hbPjScheduleInline(true));
      await ctx.sync();
    }).catch(()=>{});
    hbPjScheduleInline(true);
  }
  const form=hbPjEl("newDayForm");
  if(form)form.addEventListener("submit",event=>{
    if(hbPjEl("modeShopping")?.checked&&!hbPjWrapped){
      event.preventDefault();event.stopImmediatePropagation();
      hbPjStatus("Pencatatan input belanja belum siap; pembuatan sheet DIBATALKAN. Muat ulang add-in.",true);
    }
  },true);
  hbPjInstallCreationWrapper();
});
