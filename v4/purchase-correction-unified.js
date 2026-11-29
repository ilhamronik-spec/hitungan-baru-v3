"use strict";
/* Unified, independent Koreksi Belanja v6.4.0
 * Inferred purchase numbers are DISPLAY ESTIMATES from D-E (paket) or O
 * (rokok); NEVER claim they are archived original purchase inputs.
 * All current catalog items show. Blank quantity = no purchase.
 * Validates entire stock chain and prices before transactional corrections.
 * Never edits formulas, sells, warehouses outside proven descendant chains.
 */
const HB_UC_BUILD="6.4.7";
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
  const retained=log.slice(-3);
  if(JSON.stringify(retained).length>15500)
    throw new Error("Rincian koreksi terlalu besar untuk jurnal workbook. "+
      "Batalkan atau lakukan per barang.");
  setSetting(HB_UC_LOG,retained);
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
    const makeInput=(labelName,value,onInput,field)=>{
      const label=document.createElement("label");
      label.textContent=labelName;
      const input=document.createElement("input");
      input.type=field==="name"?"text":"number";
      input.value=value;
      if(field!=="name"){input.min="0";input.step="1";input.inputMode="numeric";}
      if(field==="name")input.maxLength=65;
      if(field==="qty")input.placeholder="Kosong jika tidak dibeli";
      input.addEventListener("input",()=>{
        onInput(input.value);
        if(field==="qty"&&
           (input.value.trim()===""||Number(input.value)===0)&&item.oldQty>0){
          // Cancelling an incorrectly assigned purchase restores the
          // pre-purchase base cost, including when another product is selected.
          item.costText=String(item.previousCost);
          const costControl=card.querySelector('[data-field="cost"]');
          if(costControl)costControl.value=item.costText;
        }
        hbUcPreview();
      });
      input.dataset.field=field;
      label.appendChild(input);card.appendChild(label);
    };
    makeInput("Jumlah belanja yang benar (pcs)",item.qtyText,v=>item.qtyText=v,"qty");
    makeInput("Harga dasar per pcs (Rp)",item.costText,v=>item.costText=v,"cost");
    if(item.group==="paket")makeInput("Subnama varian paket (GB/hari)",
      item.nameText,v=>item.nameText=v,"name");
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
      if(item.previousCost<=0)
        throw new Error("Harga dasar sebelum belanja untuk "+item.displayName+
          " tidak tersedia. Koreksi pembatalan perlu pemeriksaan Admin.");
      cost=item.previousCost;
    }
    if(qty>0&&cost<=0)
      throw new Error("Harga dasar "+item.displayName+
        " harus lebih dari Rp0 ketika ada pembelian.");
    const changed=qty!==item.oldQty||cost!==item.cost||name!==item.name;
    if(changed)changes.push({group:item.group,row:item.row,
      oldName:item.name,newName:name,operator:item.operator,
      displayName:item.displayName,oldQty:item.oldQty,newQty:qty,delta:qty-item.oldQty,
      oldCost:item.cost,newCost:cost,previousCost:item.previousCost,
      oldOpening:item.opening,oldEnding:item.ending,previousEnding:item.previous,
      oldWarehouseEnd:item.warehouseEnd});
  }
  // Reject newly introduced duplicate subnames; leave any existing
  // legitimate duplicate in a historical workbook untouched.
  const packages=hbUcState.data.items.filter(x=>x.group==="paket");
  for(const item of packages.filter(x=>x.nameText!==x.name)){
    const name=item.nameText.trim().toLowerCase();
    if(packages.some(other=>other.row!==item.row&&
      other.operator===item.operator&&other.nameText.trim().toLowerCase()===name))
      throw new Error("Subnama "+item.operator+" "+item.nameText+
        " sudah ada pada varian lain.");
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
function hbUcLegacyPending(){
  const old=typeof getSetting==="function"
    ?getSetting("hitunganV4.purchaseCorrectionHistoryV1"):null;
  return Array.isArray(old)?old.find(x=>x&&x.status==="pending"):null;
}
function hbUcAssertNoLegacyPending(){
  const record=hbUcLegacyPending();
  if(record)throw new Error("Ada koreksi belanja VERSI LAMA yang masih PENDING pada "+
    (record.targetName||"sheet sebelumnya")+
    ". Jangan lakukan koreksi baru sebelum Admin meninjau hasil lama.");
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
    await hbUcVerify(pending); // balance/protection must also be valid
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
    hbUcAssertNoLegacyPending();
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
    (typeof hbPjCreateBusy!=="undefined"&&hbPjCreateBusy)||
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
      // Verify operator identity for each Paket row; the GB subname may
      // change legitimately but the row must not be moved to another operator.
      const catalog=changed.some(x=>x.group==="paket")
        ?sh.getRange("A5:C75"):null;
      if(catalog)catalog.load("values");
      const items=changed.map(item=>{
        const a=sh.getRange("A"+item.row),b=sh.getRange(
          (item.group==="paket"?"B":"C")+item.row),
          x=sh.getRange((item.group==="paket"?"D":"M")+item.row),
          y=sh.getRange((item.group==="paket"?"E":"N")+item.row);
        const purchase=item.group==="rokok"?sh.getRange("O"+item.row):null;
        const sales=item.group==="paket"?sh.getRange("F"+item.row):null;
        a.load("values");b.load("values");x.load("values");
        y.load("values");y.load("formulas");x.load("formulas");
        if(purchase)purchase.load("values");
        if(sales){sales.load("formulas");sales.load("values");}
        return {item,a,b,x,y,purchase,sales};
      });
      records.push({id,items,catalog});
    }
    await ctx.sync();
    return records.map(x=>{
      const operators=x.catalog?new Map(buildSellingPriceCatalog(
        x.catalog.values,5,"paket").map(product=>[product.row,product.operator])):new Map();
      return {id:x.id,items:x.items.map(p=>({
      group:p.item.group,row:p.item.row,name:String(p.a.values[0][0]??"").trim(),
      cost:hbUcNumber(p.b.values[0][0]),
      start:hbUcNumber(p.x.values[0][0]),end:hbUcNumber(p.y.values[0][0]),
      endFormula:p.y.formulas[0][0],startFormula:p.x.formulas[0][0],
      purchase:p.purchase?hbUcNumber(p.purchase.values[0][0]):0,
      salesFormula:p.sales?p.sales.formulas[0][0]:null,
      sales:p.sales?hbUcNumber(p.sales.values[0][0]):0,
      operator:p.item.group==="paket"?operators.get(p.item.row):null
    }))};
    });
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

async function hbUcPlan(changes,expectedId){
  const data=await hbUcInspect();
  if(!data||String(data.targetId)!==String(expectedId))
    throw new Error("Sheet belanja terakhir berubah. Muat ulang koreksi.");
  const byKey=new Map(data.items.map(x=>[x.group+":"+x.row,x]));
  const cells=[],order=[data.targetId,...data.newerIds.slice().reverse()];
  const chain=await hbUcReadChain(order,changes);
  for(const change of changes){
    const actual=byKey.get(change.group+":"+change.row);
    if(!actual||actual.name!==change.oldName||
      actual.oldQty!==change.oldQty||actual.cost!==change.oldCost||
      actual.previousCost!==change.previousCost)
      throw new Error("Barang "+change.displayName+
        " berubah sejak dibuka. Muat ulang Koreksi Belanja.");
    const delta=change.delta,addrStart=change.group==="paket"?"D":"M",
      addrEnd=change.group==="paket"?"E":"N",
      addrCost=change.group==="paket"?"B":"C";
    const start=chain[0].items.find(x=>x.row===change.row&&x.group===change.group);
    if(!start||start.name!==change.oldName||start.cost!==change.oldCost||
       (change.group==="paket"&&start.operator!==change.operator))
      throw new Error("Nama/operator/harga dasar di baris "+change.row+
        " berubah. Koreksi dibatalkan.");
    if(change.group==="paket"){
      if(start.start!==actual.opening||start.end!==actual.ending||
         actual.opening-actual.previous!==actual.oldQty)
        throw new Error("Stok Paket "+change.displayName+
          " berbeda dari selisih sebelumnya. Koreksi dihentikan.");
      if(delta!==0){
        if(!String(start.salesFormula||"").startsWith("=")||
           start.sales!==start.start-start.end)
          throw new Error("Rumus penjualan F"+change.row+
            " tidak konsisten; perbaiki dahulu melalui Admin.");
        if(typeof start.endFormula==="string"&&start.endFormula.startsWith("="))
          throw new Error("Stok akhir E"+change.row+
            " berupa rumus; tidak boleh ditimpa.");
        if(start.start+delta<0||start.end+delta<0)
          throw new Error("Belanja yang dibatalkan melebihi stok Paket "+change.displayName+
            ". Tidak aman mengurangi stok; periksa penjualan.");
        // D=stok awal, E=stok akhir are BOTH inputs; F=D-E (sales) is formula.
        // Adjust D and E equally to preserve real employee sales.
        hbUcAddCell(cells,data.targetId,"D"+change.row,start.start,start.start+delta);
        hbUcAddCell(cells,data.targetId,"E"+change.row,start.end,start.end+delta);
      }
    }else{
      if(start.end!==actual.warehouseEnd)
        throw new Error("Stok gudang Rokok "+change.displayName+" berubah.");
      if(delta!==0){
        if(!String(start.endFormula||"").startsWith("="))
          throw new Error("Rumus stok gudang N"+change.row+" tidak ada.");
        if(start.end+delta<0)
          throw new Error("Stok Rokok "+change.displayName+" menjadi minus.");
        hbUcAddCell(cells,data.targetId,"O"+change.row,actual.oldQty,change.newQty);
      }
    }
    if(change.newCost!==change.oldCost)
      hbUcAddCell(cells,data.targetId,addrCost+change.row,
        change.oldCost,change.newCost);
    if(change.newName!==change.oldName){
      if(change.group!=="paket")
        throw new Error("Nama Rokok tidak dapat diubah lewat Koreksi Belanja.");
      hbUcAddCell(cells,data.targetId,"A"+change.row,change.oldName,change.newName);
    }
    let propagateCost=change.newCost!==change.oldCost;
    let propagateName=change.newName!==change.oldName;
    for(let j=1;j<chain.length;j++){
      const older=chain[j-1].items.find(x=>x.group===change.group&&x.row===change.row);
      const newer=chain[j].items.find(x=>x.group===change.group&&x.row===change.row);
      if(!older||!newer)throw new Error("Baris "+change.row+" tidak ditemukan antarshift.");
      if(change.group==="paket"&&
         (older.operator!==change.operator||newer.operator!==change.operator))
        throw new Error("Operator Paket pada baris "+change.row+
          " berubah antarshift; koreksi stok ditolak.");
      if(change.group==="rokok"&&newer.name!==older.name)
        throw new Error("Nama Rokok pada baris "+change.row+
          " berubah antarshift; koreksi gudang ditolak.");
      if(delta!==0){
        // The later sheet may have its OWN purchases. Preserve them by
        // adding only our delta, provided the old stock carry is nonnegative.
        const otherPurchases=newer.start-older.end;
        // Paket D can include a later purchase; Rokok purchases are
        // recorded in O, so M MUST exactly equal the previous N.
        if(!hbUcInt(otherPurchases)||
           (change.group==="rokok"&&otherPurchases!==0))
          throw new Error("Rantai stok "+change.displayName+
            " tidak sesuai di shift lanjutan; tidak ada data diubah.");
        if(typeof newer.startFormula==="string"&&newer.startFormula.startsWith("="))
          throw new Error("Stok awal shift lanjutan "+change.row+" berupa rumus.");
        if(change.group==="paket"){
          if(!String(newer.salesFormula||"").startsWith("=")||
             newer.sales!==newer.start-newer.end)
            throw new Error("Rumus penjualan Paket F"+change.row+
              " pada shift lanjutan tidak cocok.");
          if(typeof newer.endFormula==="string"&&newer.endFormula.startsWith("="))
            throw new Error("E"+change.row+" adalah rumus, tidak boleh ditimpa.");
        }else if(!String(newer.endFormula||"").startsWith("="))
          throw new Error("Rumus gudang N"+change.row+" pada shift lanjutan hilang.");
        if(newer.start+delta<0||newer.end+delta<0)
          throw new Error("Stok pada shift lanjutan akan minus: "+change.displayName);
        hbUcAddCell(cells,chain[j].id,addrStart+change.row,
          newer.start,newer.start+delta);
        if(change.group==="paket")
          hbUcAddCell(cells,chain[j].id,"E"+change.row,
            newer.end,newer.end+delta);
      }
      if(propagateCost){
        const laterHasOwnPurchase=change.group==="paket"
          ?newer.start-older.end>0:newer.purchase>0;
        // Stop cost propagation once a later purchase or explicit changed
        // cost occurred. Never overwrite a newer independent purchase price.
        if(laterHasOwnPurchase||newer.cost!==older.cost)propagateCost=false;
        else hbUcAddCell(cells,chain[j].id,addrCost+change.row,
          newer.cost,change.newCost);
      }
      if(propagateName){
        if(newer.name!==older.name)propagateName=false;
        else hbUcAddCell(cells,chain[j].id,"A"+change.row,
          newer.name,change.newName);
      }
    }
  }
  if(cells.length>120)
    throw new Error("Koreksi melibatkan terlalu banyak sel lintas shift. "+
      "Bagi koreksi per barang agar jurnal pengaman tidak melebihi batas.");
  if(!cells.length)throw new Error("Tidak ada nilai yang berubah.");
  const affected=[...new Set(cells.map(x=>x.sheetId))];
  // Check all required formulas BEFORE any write, including for price-only
  // corrections. Balance must not silently stop recalculating.
  await Excel.run(async ctx=>{
    const reads=[];
    for(const id of affected){
      const sh=ctx.workbook.worksheets.getItem(id);
      for(const address of ["G275","D275"]){
        const r=sh.getRange(address);r.load("formulas");reads.push({id,address,r});
      }
    }
    await ctx.sync();
    for(const {id,address,r} of reads)
      if(!String(r.formulas[0][0]||"").startsWith("="))
        throw new Error("Rumus balance "+address+" hilang di salah satu sheet. "+
          "Koreksi tidak dilakukan agar keuangan tetap konsisten.");
  });
  return {id:"hbuc-"+data.targetId+"-"+Date.now(),
    targetId:data.targetId,targetName:data.targetName,
    previousId:data.previousId,newerIds:data.newerIds,
    cells,changes,at:Date.now(),status:"pending"};
}
async function hbUcApply(plan){
  const password=requireSecret();
  return Excel.run(async ctx=>{
    const list=ctx.workbook.worksheets;
    list.load("items/id,items/position");
    await ctx.sync();
    const sorted=[...list.items].sort((a,b)=>a.position-b.position);
    const index=sorted.findIndex(x=>String(x.id)===plan.targetId);
    if(index<0||!sorted[index+1]||String(sorted[index+1].id)!==plan.previousId||
       JSON.stringify(sorted.slice(0,index).map(x=>String(x.id)))!==
       JSON.stringify(plan.newerIds))
      throw new Error("Susunan shift berubah. Koreksi tidak diterapkan.");
    const targets=[...new Set(plan.cells.map(x=>x.sheetId))].map(id=>{
      const sh=list.getItem(id);
      sh.load("name,protection/protected");
      const flag=sh.getRange("A1");flag.format.protection.load("locked");
      const cells=plan.cells.filter(x=>x.sheetId===id).map(x=>{
        const r=sh.getRange(x.address);
        r.load("values");r.load("formulas");
        return {...x,r};
      });
      return {id,sh,flag,cells,unprotected:false};
    });
    await ctx.sync();
    for(const group of targets){
      if(!group.sh.protection.protected)
        throw new Error("Sheet "+group.sh.name+" sedang terbuka. "+
          "Admin perlu menguncinya sebelum koreksi otomatis.");
      for(const item of group.cells){
        if(item.r.values[0][0]!==item.before)
          throw new Error("Isi sel "+group.sh.name+"!"+item.address+
            " sudah berubah. Muat ulang koreksi.");
        if(typeof item.r.formulas[0][0]==="string"&&
           item.r.formulas[0][0].startsWith("="))
          throw new Error("Sel "+item.address+" merupakan rumus dan tidak boleh ditimpa.");
      }
    }
    let failure=null;
    try{
      for(const group of targets){
        group.unprotected=true;
        group.sh.protection.unprotect(password);
      }
      await ctx.sync();
      for(const group of targets)
        for(const item of group.cells)item.r.values=[[item.after]];
      await ctx.sync();
      for(const group of targets)group.sh.calculate(true);
      await ctx.sync();
    }catch(e){failure=e;}
    finally{
      for(const group of targets){
        if(!group.unprotected)continue;
        try{
          const full=group.flag.format.protection.locked===true;
          group.sh.protection.protect({
            selectionMode:full?Excel.ProtectionSelectionMode.none:
              Excel.ProtectionSelectionMode.unlocked,
            allowFormatCells:false,allowFormatColumns:false,
            allowFormatRows:false,allowInsertColumns:false,allowInsertRows:false,
            allowDeleteColumns:false,allowDeleteRows:false
          },password);
          await ctx.sync();
        }catch(e){
          throw new Error("PROTEKSI GAGAL DIPULIHKAN pada "+group.sh.name+
            ". Jangan lanjutkan transaksi; hubungi Admin. "+
            (e.message||String(e)));
        }
      }
    }
    if(failure)throw failure;
  });
}
async function hbUcVerify(plan){
  return Excel.run(async ctx=>{
    const changed=plan.cells.map(x=>{
      const r=ctx.workbook.worksheets.getItem(x.sheetId).getRange(x.address);
      r.load("values");return {...x,r};
    });
    const balance=[...new Set(plan.cells.map(x=>x.sheetId))].map(id=>{
      const sh=ctx.workbook.worksheets.getItem(id);
      sh.load("name,protection/protected");
      const g=sh.getRange("G275"),d=sh.getRange("D275");
      g.load("values");g.load("formulas");
      d.load("values");d.load("formulas");
      return {sh,g,d};
    });
    await ctx.sync();
    for(const x of changed)
      if(x.r.values[0][0]!==x.after)
        throw new Error("Koreksi stok/harga/nama belum tersimpan di "+
          x.address+". Jangan mengulangi sebelum pemeriksaan.");
    for(const {sh,g,d} of balance){
      if(!sh.protection.protected)
        throw new Error("Proteksi sheet "+sh.name+" belum kembali.");
      if(!String(g.formulas[0][0]||"").startsWith("=")||
         !String(d.formulas[0][0]||"").startsWith("=")||
         !Number.isFinite(g.values[0][0])||
         !Number.isFinite(d.values[0][0]))
        throw new Error("Rumus atau hasil balance pada "+sh.name+" belum sesuai.");
    }
    return {changed:changed.length,sheets:balance.length};
  });
}
async function hbUcSubmit(){
  if(hbUcBusy())return hbUcMessage("Masih ada proses lain; koreksi tidak dimulai.",true);
  if(!hbUcState.data)return hbUcMessage("Buka dahulu Koreksi Belanja.",true);
  if(!hbUcEl("purchaseCorrectionConfirm")?.checked)
    return hbUcMessage("Centang konfirmasi koreksi terlebih dahulu.",true);
  let changes;
  try{changes=hbUcChanges();}catch(e){return hbUcMessage(e.message||String(e),true);}
  if(!changes.length)return hbUcMessage("Tidak ada yang dikoreksi.",true);
  hbUcState.busy=true;
  const button=hbUcEl("purchaseCorrectionApply");if(button)button.disabled=true;
  let ownPipeline=false;
  try{
    if(typeof refreshShiftSettingsFromWorkbook==="function")
      await refreshShiftSettingsFromWorkbook();
    await hbUcRecover();
    hbUcAssertNoLegacyPending();
    if(hbUcPending())throw new Error("Masih ada koreksi sebelumnya yang belum terverifikasi.");
    const plan=await hbUcPlan(changes,hbUcState.data.targetId);
    if(typeof hbShiftPipelineBusy!=="undefined"){
      if(hbShiftPipelineBusy)throw new Error("Sedang membuat shift baru.");
      hbShiftPipelineBusy=true;ownPipeline=true;
    }
    await hbUcWriteLog(plan);
    hbUcMessage("Menyimpan stok, harga dasar, dan nama varian; memverifikasi balance...");
    await hbUcApply(plan);
    await hbUcVerify(plan);
    plan.status="verified";plan.verifiedAt=Date.now();
    await hbUcWriteLog(plan);
    hbUcEl("purchaseCorrectionConfirm").checked=false;
    hbUcState.data=await hbUcInspect();
    hbUcRender();
    hbUcMessage("KOREKSI TERVERIFIKASI: "+changes.length+
      " barang, "+plan.cells.length+" sel, pada "+[...new Set(plan.cells.map(x=>x.sheetId))].length+
      " shift. Koreksi harga dasar dan stok telah disimpan; balance dihitung ulang.");
  }catch(e){
    hbUcMessage("KOREKSI BELUM SELESAI: "+(e.message||String(e))+
      ". Jangan kirim ulang sebelum diperiksa.",true);
  }finally{
    if(ownPipeline)hbShiftPipelineBusy=false;
    hbUcState.busy=false;
    if(button)button.disabled=false;
  }
}
Office.onReady(info=>{
  if(info.host!==Office.HostType.Excel)return;
  const toggle=hbUcEl("purchaseCorrectionToggle"),
    body=hbUcEl("purchaseCorrectionBody");
  if(toggle&&body)toggle.addEventListener("click",async()=>{
    body.hidden=!body.hidden;
    toggle.textContent=body.hidden?"Buka Koreksi":"Tutup Koreksi";
    if(!body.hidden)await hbUcLoad();
  });
  hbUcEl("purchaseCorrectionReload")?.addEventListener("click",hbUcLoad);
  hbUcEl("purchaseCorrectionApply")?.addEventListener("click",hbUcSubmit);
  hbUcEl("purchaseCorrectionSearch")?.addEventListener("input",event=>{
    hbUcState.filter=String(event.target.value||"").trim();
    hbUcRender();
  });
});
