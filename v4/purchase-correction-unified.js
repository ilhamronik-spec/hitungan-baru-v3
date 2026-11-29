"use strict";
/* Unified, independent Koreksi Belanja v6.4.0
 * Inferred purchase numbers are DISPLAY ESTIMATES from D-E (paket) or O
 * (rokok); NEVER claim they are archived original purchase inputs.
 * All current catalog items show. Blank quantity = no purchase.
 * Validates entire stock chain and prices before transactional corrections.
 * Never edits formulas, sells, warehouses outside proven descendant chains.
 */
const HB_UC_BUILD="6.4.0";
const HB_UC_LOG="hitunganV4.unifiedPurchaseCorrectionV1";
const HB_UC_MAX_SHEETS=180;
const hbUcState={data:null,filter:"",busy:false};
const hbUcEl=id=>document.getElementById(id);
const hbUcNumber=x=>x===null||x===undefined||x===""?0:
  typeof x==="number"&&Number.isSafeInteger(x)?x:NaN;
const hbUcInt=x=>typeof x==="number"&&Number.isSafeInteger(x)&&x>=0;
const hbUcRp=n=>"Rp"+new Intl.NumberFormat("id-ID").format(n);
function hbUcMessage(text,error=false){
  const el=hbUcEl("purchaseCorrectionStatus");
  if(el){el.textContent=text;el.style.color=error?"#b42318":"#334155";}
}
function hbUcSaved(){
  const a=typeof getSetting==="function"?getSetting(HB_UC_LOG):null;
  return Array.isArray(a)?a.filter(x=>x&&typeof x==="object"):[];
}
async function hbUcWriteLog(entry){
  const log=hbUcSaved().filter(x=>x.id!==entry.id);
  log.push(entry.status==="pending"?entry:{
    id:entry.id,status:entry.status,targetId:entry.targetId,
    targetName:entry.targetName,at:entry.at,verifiedAt:entry.verifiedAt,
    summary:entry.changes.map(x=>({group:x.group,row:x.row,
      oldQty:x.oldQty,newQty:x.newQty,oldCost:x.oldCost,newCost:x.newCost,
      oldName:x.oldName,newName:x.newName})),
    count:entry.cells.length
  });
  setSetting(HB_UC_LOG,log.slice(-3));
  await saveSettings();
}
function hbUcSafeLabel(value){
  const name=String(value??"").trim().replace(/\s+/g," ");
  if(!name||name.length>65||/^[=+\-@]/.test(name)||/[\x00-\x1f]/.test(name))
    throw new Error("Nama varian harus 1–65 karakter, bukan rumus Excel.");
  return name;
}
function hbUcCost(value,who){
  const x=String(value??"").trim();
  if(!/^\d+$/.test(x)||!Number.isSafeInteger(Number(x))||Number(x)<0)
    throw new Error("Harga dasar "+who+" harus rupiah bulat (minimal 0).");
  return Number(x);
}
function hbUcQty(value,who){
  const x=String(value??"").trim();
  if(x==="")return 0;
  if(!/^\d+$/.test(x)||!Number.isSafeInteger(Number(x)))
    throw new Error("Jumlah belanja "+who+" harus bilangan bulat mulai 0.");
  return Number(x);
}
function hbUcKeys(items){return items.map(x=>x.group+":"+x.row);}
function hbUcCatalog(data){
  if(typeof buildSellingPriceCatalog!=="function")
    throw new Error("Katalog nama operator belum siap. Muat ulang add-in.");
  const packets=new Map(buildSellingPriceCatalog(data.cat,5,"paket")
    .map(x=>[x.row,x]));
  const result=[];
  for(let i=0;i<70;i++){
    const row=i+6,product=packets.get(row);
    if(!product)continue;
    const p=data.packet[i],old=data.previousPacket[i];
    const name=String(p[0]??"").trim();
    if(name!==String(product.name).trim())
      throw new Error("Nama Paket baris "+row+" tidak cocok katalog.");
    const opening=hbUcNumber(p[3]),ending=hbUcNumber(p[4]),
      previous=hbUcNumber(old[4]),cost=hbUcNumber(p[1]),
      previousCost=hbUcNumber(old[1]);
    if(![opening,ending,previous,cost,previousCost].every(hbUcInt))
      throw new Error("Stok/harga Paket baris "+row+" tidak dapat diperiksa.");
    const inferred=opening-previous;
    if(inferred<0)throw new Error("Stok awal "+product.displayName+
      " lebih kecil dari stok akhir shift sebelumnya. Perlu Admin.");
    result.push({group:"paket",row,name,operator:product.operator,
      displayName:product.displayName,opening,ending,previous,
      cost,previousCost,oldQty:inferred,
      qtyText:inferred>0?String(inferred):"",
      costText:String(cost),nameText:name});
  }
  for(let i=0;i<61;i++){
    const row=178+i,r=data.cigarette[i],pr=data.previousCigarette[i],
      name=String(r[0]??"").trim();
    if(!name)continue;
    const qty=hbUcNumber(r[14]),cost=hbUcNumber(r[2]),
      priorCost=hbUcNumber(pr[2]),
      warehouseEnd=hbUcNumber(r[13]);
    if(![qty,cost,priorCost,warehouseEnd].every(hbUcInt))
      throw new Error("Harga dasar/stok Rokok baris "+row+" tidak valid.");
    result.push({group:"rokok",row,name,displayName:name,
      oldQty:qty,qtyText:qty>0?String(qty):"",
      cost,previousCost:priorCost,costText:String(cost),
      warehouseEnd,nameText:name});
  }
  return result;
}
async function hbUcInspect(){
  return Excel.run(async ctx=>{
    const collection=ctx.workbook.worksheets;
    collection.load("items/id,items/name,items/position");
    await ctx.sync();
    const order=[...collection.items].sort((a,b)=>a.position-b.position);
    if(order.length<2)throw new Error("Perlu setidaknya dua sheet shift untuk koreksi belanja.");
    if(order.length>HB_UC_MAX_SHEETS)
      throw new Error("Terlalu banyak shift; perlu rekonsiliasi Admin.");
    const candidates=[];
    for(let i=0;i<order.length-1;i++){
      const sh=collection.getItem(order[i].id),old=collection.getItem(order[i+1].id);
      const d=sh.getRange("D6:D75"),e=old.getRange("E6:E75"),
        o=sh.getRange("O178:O238");
      d.load("values");e.load("values");o.load("values");
      candidates.push({sh:order[i],previous:order[i+1],d,e,o});
    }
    await ctx.sync();
    const found=candidates.find(x=>
      x.d.values.some((r,i)=>Number.isSafeInteger(hbUcNumber(r[0]))&&
        Number.isSafeInteger(hbUcNumber(x.e.values[i][0]))&&
        hbUcNumber(r[0])-hbUcNumber(x.e.values[i][0])>0)||
      x.o.values.some(r=>hbUcNumber(r[0])>0));
    if(!found)return null;
    const target=collection.getItem(found.sh.id),old=collection.getItem(found.previous.id);
    const packet=target.getRange("A6:F75"),prior=old.getRange("A6:F75"),
      cig=target.getRange("A178:O238"),priorCig=old.getRange("A178:O238"),
      cat=target.getRange("A5:C75");
    for(const r of [packet,prior,cig,priorCig,cat])r.load("values");
    packet.load("formulas");cig.load("formulas");
    await ctx.sync();
    const items=hbUcCatalog({packet:packet.values,previousPacket:prior.values,
      cigarette:cig.values,previousCigarette:priorCig.values,cat:cat.values});
    // This interface NEVER changes formula-based purchasing cells.
    for(const item of items){
      const formula=item.group==="paket"?
        packet.formulas[item.row-6][3]:cig.formulas[item.row-178][14];
      if(typeof formula==="string"&&formula.startsWith("="))
        throw new Error("Sel belanja "+item.row+
          " merupakan rumus; koreksi otomatis tidak dapat dilanjutkan.");
    }
    return {targetId:String(found.sh.id),targetName:found.sh.name,
      previousId:String(found.previous.id),previousName:found.previous.name,
      newerIds:order.slice(0,order.findIndex(x=>x.id===found.sh.id)).map(x=>String(x.id)),
      items};
  });
}
function hbUcRender(){
  const list=hbUcEl("purchaseCorrectionRows");
  if(!list)return;
  list.replaceChildren();
  const data=hbUcState.data;
  if(!data)return;
  const query=hbUcState.filter.toLowerCase();
  let visible=0;
  for(const item of data.items){
    if(query&&!item.displayName.toLowerCase().includes(query))continue;
    visible++;
    const card=document.createElement("div");
    card.className="purchase-correction-row";
    const heading=document.createElement("div");
    heading.className="purchase-correction-title";
    heading.textContent=(item.group==="paket"?"PAKET":"ROKOK")+
      " | "+item.displayName;
    card.appendChild(heading);
    const meta=document.createElement("small");
    meta.textContent="Baris "+item.row+" • harga dasar sebelum belanja: "+
      hbUcRp(item.previousCost)+" • estimasi belanja: "+
      (item.oldQty?item.oldQty+" pcs":"kosong")+
      " (dari stok, bukan nota input asli)";
    card.appendChild(meta);
    const makeInput=(labelName,value,onInput,kind)=>{
      const label=document.createElement("label");
      label.textContent=labelName;
      const input=document.createElement("input");
      input.type=kind;input.value=value;
      if(kind==="number"){input.min="0";input.step="1";input.inputMode="numeric";}
      if(kind==="text")input.maxLength=65;
      if(kind==="number"&&labelName.includes("pcs"))
        input.placeholder="Kosong jika tidak dibeli";
      input.addEventListener("input",()=>{
        onInput(input.value);
        if(labelName.includes("pcs")&&input.value.trim()===""&&item.oldQty>0){
          // Cancelling an incorrectly assigned purchase restores the
          // pre-purchase base cost, including when another product is selected.
          item.costText=String(item.previousCost);
          const costControl=card.querySelector('[data-field="cost"]');
          if(costControl)costControl.value=item.costText;
        }
        hbUcPreview();
      });
      input.dataset.field=kind==="text"?"name":
        labelName.includes("pcs")?"qty":"cost";
      label.appendChild(input);card.appendChild(label);
    };
    makeInput("Jumlah belanja yang benar (pcs)",item.qtyText,v=>item.qtyText=v,"number");
    makeInput("Harga dasar per pcs (Rp)",item.costText,v=>item.costText=v,"number");
    if(item.group==="paket")makeInput("Subnama varian paket (GB/hari)",
      item.nameText,v=>item.nameText=v,"text");
    list.appendChild(card);
  }
  if(!visible){
    const text=document.createElement("p");
    text.textContent="Barang tidak ditemukan. Cari nama operator atau ukuran paket.";
    list.appendChild(text);
  }
  hbUcPreview();
}
function hbUcChanges(){
  if(!hbUcState.data)return [];
  const changes=[];
  for(const item of hbUcState.data.items){
    const qty=hbUcQty(item.qtyText,item.displayName);
    let cost=hbUcCost(item.costText,item.displayName);
    const name=item.group==="paket"?hbUcSafeLabel(item.nameText):item.name;
    if(item.oldQty>0&&qty===0){
      // Mandatory restore to original cost on a mistakenly bought item.
      cost=item.previousCost;
    }
    const changed=qty!==item.oldQty||cost!==item.cost||name!==item.name;
    if(changed)changes.push({group:item.group,row:item.row,
      oldName:item.name,newName:name,operator:item.operator,
      displayName:item.displayName,oldQty:item.oldQty,newQty:qty,delta:qty-item.oldQty,
      oldCost:item.cost,newCost:cost,previousCost:item.previousCost,
      oldOpening:item.opening,oldEnding:item.ending,previousEnding:item.previous,
      oldWarehouseEnd:item.warehouseEnd});
  }
  // Two variants cannot become the same name within the same operator.
  const names=new Map(hbUcState.data.items
    .filter(x=>x.group==="paket").map(x=>[x.row,x.nameText.trim().toLowerCase()]));
  for(const item of hbUcState.data.items.filter(x=>x.group==="paket")){
    const key=(item.operator||"")+"::"+names.get(item.row);
    if([...hbUcState.data.items].filter(x=>x.group==="paket"&&
      x.operator===item.operator&&names.get(x.row)===names.get(item.row)).length>1)
      throw new Error("Dua varian "+item.operator+" mempunyai nama sama. Periksa subnama.");
  }
  return changes;
}
function hbUcPreview(){
  const el=hbUcEl("purchaseCorrectionPreview");if(!el)return;
  try{
    const changes=hbUcChanges();
    el.textContent=changes.length
      ?changes.length+" barang dikoreksi: "+changes.slice(0,8).map(x=>
        x.displayName+" ["+x.oldQty+"→"+x.newQty+" pcs; "+
        hbUcRp(x.oldCost)+"→"+hbUcRp(x.newCost)+
        (x.oldName!==x.newName?"; "+x.oldName+"→"+x.newName:"")+"]").join("; ")+
        (changes.length>8?"; dan "+(changes.length-8)+" lainnya":"")+
        ". Stok, harga dasar, dan rumus balance diverifikasi bersama."
      :"Belum ada koreksi.";
  }catch(e){el.textContent="PERIKSA INPUT: "+(e.message||String(e));}
}
function hbUcPending(){
  return hbUcSaved().find(x=>x.status==="pending")||null;
}
async function hbUcRecover(){
  const pending=hbUcPending();
  if(!pending)return null;
  const reads=await Excel.run(async ctx=>{
    const values=pending.cells.map(x=>{
      const r=ctx.workbook.worksheets.getItem(x.sheetId).getRange(x.address);
      r.load("values");
      return {x,r};
    });
    await ctx.sync();
    return values.map(({x,r})=>({x,value:r.values[0][0]}));
  });
  const allNew=reads.every(({x,value})=>value===x.after);
  const allOld=reads.every(({x,value})=>value===x.before);
  if(allNew){
    pending.status="verified";pending.verifiedAt=Date.now();
    await hbUcWriteLog(pending);
    return "Koreksi sebelumnya sudah tersimpan dan terverifikasi.";
  }
  if(allOld){
    pending.status="cancelled";
    await hbUcWriteLog(pending);
    return "Koreksi belum tertulis; catatan percobaan dibatalkan.";
  }
  throw new Error("Ada koreksi SEBAGIAN TERSIMPAN pada "+pending.targetName+
    ". Jangan ulangi. Admin perlu memeriksa jurnal dan sheet.");
}
async function hbUcLoad(){
  if(hbUcState.busy)return;
  hbUcMessage("Mencari sheet BELANJA TERAKHIR dari selisih stok...",false);
  try{
    if(getSetting("hitunganV4.enabled")!==true)
      throw new Error("Pengaman workbook belum aktif.");
    if(typeof refreshShiftSettingsFromWorkbook==="function")
      await refreshShiftSettingsFromWorkbook();
    await hbUcRecover();
    hbUcState.data=await hbUcInspect();
    if(!hbUcState.data){
      hbUcMessage("Belum terdeteksi sheet dengan pembelian Paket/Rokok. "+
        "Tidak ada stok yang diubah.",true);
      hbUcRender();return;
    }
    hbUcRender();
    hbUcMessage("SHEET BELANJA TERAKHIR: "+hbUcState.data.targetName+
      ". Semua Paket/Rokok ditampilkan. Jumlah awal ditaksir dari selisih "+
      "stok (Paket) atau kolom O (Rokok), bukan riwayat nota. "+
      "Untuk pembelian salah-varian: kosongkan pcs varian salah, "+
      "isi pcs/harga varian benar; harga varian salah dipulihkan dari shift sebelumnya.");
  }catch(e){hbUcState.data=null;hbUcRender();hbUcMessage(e.message||String(e),true);}
}
function hbUcBusy(){
  return hbUcState.busy||
    (typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)||
    (typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress)||
    (typeof hbFormulaAuditBusy!=="undefined"&&hbFormulaAuditBusy)||
    (typeof hbHistoricalLockAuditBusy!=="undefined"&&hbHistoricalLockAuditBusy)||
    (typeof hbMarginColorBusy!=="undefined"&&hbMarginColorBusy);
}
function hbPcBusy(){return hbUcBusy();}
// Safe read-only chain snapshot to validate both row identity and carries.
async function hbUcReadChain(order,changed){
  return Excel.run(async ctx=>{
    const records=[];
    for(const id of order){
      const sh=ctx.workbook.worksheets.getItem(id);
      const items=changed.map(item=>{
        const a=sh.getRange("A"+item.row),b=sh.getRange(
          (item.group==="paket"?"B":"C")+item.row),
          x=sh.getRange((item.group==="paket"?"D":"M")+item.row),
          y=sh.getRange((item.group==="paket"?"E":"N")+item.row);
        a.load("values");b.load("values");x.load("values");
        y.load("values");y.load("formulas");x.load("formulas");
        return {item,a,b,x,y};
      });
      records.push({id,items});
    }
    await ctx.sync();
    return records.map(x=>({id:x.id,items:x.items.map(p=>({
      group:p.item.group,row:p.item.row,name:String(p.a.values[0][0]??"").trim(),
      cost:hbUcNumber(p.b.values[0][0]),
      start:hbUcNumber(p.x.values[0][0]),end:hbUcNumber(p.y.values[0][0]),
      endFormula:p.y.formulas[0][0],startFormula:p.x.formulas[0][0]
    }))}));
  });
}
function hbUcAddCell(cells,id,address,before,after){
  if(before===after)return;
  if((typeof before!=="string"&&!hbUcInt(before))||
     (typeof after!=="string"&&!hbUcInt(after)))
    throw new Error("Nilai koreksi tidak valid "+address+".");
  const key=id+":"+address;
  if(cells.some(x=>x.sheetId+":"+x.address===key))
    throw new Error("Duplikat sel koreksi: "+key);
  cells.push({sheetId:id,address,before,after});
}
