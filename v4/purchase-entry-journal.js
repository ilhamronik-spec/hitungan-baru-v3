"use strict";
// Original purchase-input journal (NOT inferred from stock balances) and
// staged sub-name/GB changes for purchased packages on the NEXT shift only.
const HB_PJ_BUILD="6.3.12", HB_PJ_KEY="hitunganV4.purchaseInputJournalV1";
const HB_PJ_MAX_ENTRIES=10;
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
  setSetting(HB_PJ_KEY,all.slice(-HB_PJ_MAX_ENTRIES));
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
      if(original.currentQty!==change.oldQty)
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
