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
  const policy=window.HbRestockPolicy;
  const DIRECT_KEY="hitunganV4.directRestockClearanceV1";
  const HISTORY_KEY="hitunganV4.cigaretteZeroHistoryV1";
  const SALES_KEY="hitunganV4.cigaretteDaySalesV1";
  const TARGET_KEY="hitunganV4.restockManualTargetsV1";
  let direct={},history={},sales={},salesInfo={targets:{},validDays:0,last:null},historySource="",historyAt=0,historyPending=null;
  try{direct=JSON.parse(sessionStorage.getItem(DIRECT_KEY)||"{}")||{};}catch(_){}
  // The dedicated Konter Anisa add-in retains explicit dated observations locally
  // and in the workbook at successful copy. Live workbook days replace cached ones.
  function loadHistory(){
    let local={},saved={};
    try{local=JSON.parse(localStorage.getItem(HISTORY_KEY)||"{}")||{};}catch(_){}
    try{saved=getSetting(HISTORY_KEY)||{};}catch(_){}
    return {...policy.seed,...local,...saved,...history};
  }
  function loadSales(){
    let local={},saved={};
    try{local=JSON.parse(localStorage.getItem(SALES_KEY)||"{}")||{};}catch(_){}
    try{saved=getSetting(SALES_KEY)||{};}catch(_){}
    return {...local,...saved,...sales};
  }
  function todayJakarta(){
    const parts=new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Jakarta",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(new Date());
    const get=k=>parts.find(x=>x.type===k)?.value;
    return get("year")+"-"+get("month")+"-"+get("day");
  }
  function readTargets(){
    let local={},saved={};
    try{local=JSON.parse(localStorage.getItem(TARGET_KEY)||"{}")||{};}catch(_){}
    try{saved=getSetting(TARGET_KEY)||{};}catch(_){}
    return {...local,...saved};
  }
  function scope(view){return String(view.id)+"|"+view.name;}
  function directGrant(group,view){const g=direct[group];return g?.scope===scope(view)&&g.trigger===(group==="package"?fingerprint(view):cigaretteFingerprint(view))&&Number.isSafeInteger(g.readyAt)?g:null;}
  function persistDirect(){try{sessionStorage.setItem(DIRECT_KEY,JSON.stringify(direct));}catch(_){}}
  const cigaretteMandatory=view=>view?.cigRequired||[];
  const cigaretteFingerprint=view=>JSON.stringify(cigaretteMandatory(view).map(r=>[r.key,r.stock,r.row]));
  const isBusy=()=> (typeof hbPjCreateBusy!=="undefined"&&hbPjCreateBusy)||
    (typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)||
    (typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress)||
    (typeof hbCatalogBusy!=="undefined"&&hbCatalogBusy);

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
    if(!policy)throw new Error("Modul rekomendasi belanja belum siap.");
    return Excel.run(async context => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/id,items/name,items/position");
      await context.sync();
      if (!sheets.items.length) throw new Error("Workbook belum memiliki worksheet.");
      const order=[...sheets.items].sort((a,b)=>a.position-b.position);
      const latest=order[0];
      const range = latest.getRange("A5:F75"), cig=latest.getRange("A178:O238");
      range.load("values");cig.load("values");
      await context.sync();
      const packetRows=policy.packages(range.values),cigRows=policy.cigarettes(cig.values);
      return {id:String(latest.id),name:latest.name,rows:readRows(range.values),packetRows,cigRows,
        cigRequired:policy.cigRequired(cigRows),anchor:policy.isoDate(latest.name),
        order:order.map(x=>({id:String(x.id),name:x.name}))};
    });
  }
  // Scan only closed calendar days, in small batches, at most once per source/5 min.
  // Unrecognized, incomplete or blank days are not evidence of inactivity.
  async function refreshHistory(view,force=false){
    if(!view.anchor)return;
    if(historyPending)return historyPending;
    if(!force&&historySource===scope(view)&&Date.now()-historyAt<300000)return;
    const work=async()=>{
      const anchor=view.anchor,first=policy.daysBefore(anchor,30),today=todayJakarta();
      const latestClosed=anchor<today;
      const result=loadHistory(),salesResult=loadSales();
      const days=new Map();
      for(const item of view.order){
        const date=policy.isoDate(item.name);
        if(!date||date>anchor||date>=today||(date===anchor&&!latestClosed))continue;
        // Re-read recent days; also collect older available days not yet cached.
        if(date<first&&(date<"2026-12-01"||Object.prototype.hasOwnProperty.call(salesResult,date)))continue;
        if(!days.has(date))days.set(date,[]);
        days.get(date).push(item);
      }
      // Require one full-day tab OR a matched siang+malam pair, never duplicate/partial shifts.
      const complete=[...days].filter(([,items])=>{
        if(items.length===1)return !/(siang|malam|pagi)\s*$/i.test(items[0].name);
        return items.length===2&&items.some(x=>/siang\s*$/i.test(x.name))&&items.some(x=>/malam\s*$/i.test(x.name));
      });
      for(const [date] of days){delete result[date];delete salesResult[date];} // never reuse data for an incomplete live day
      for(let i=0;i<complete.length;i+=8){
        const batch=complete.slice(i,i+8);
        const observed=await Excel.run(async ctx=>{
          const refs=batch.map(([date,items])=>({date,refs:items.map(item=>{
            const sheet=ctx.workbook.worksheets.getItem(item.id);
            const r=sheet.getRange("A178:O238");r.load("values");sheet.load("id,name");
            return {item,sheet,r};
          })}));
          await ctx.sync();
          return refs.map(({date,refs})=>{
            let zeros=null;const shiftRows=[];
            for(const {item,sheet,r} of refs){
              if(String(sheet.id)!==item.id||sheet.name!==item.name)throw new Error("Riwayat sheet berubah.");
              const rows=policy.cigarettes(r.values);shiftRows.push(rows);
              const z=new Set(policy.zeroProof(rows));
              zeros=zeros===null?z:new Set([...zeros].filter(k=>z.has(k)));
            }
            return [date,[...(zeros||[])],policy.saleDay(shiftRows)];
          });
        });
        for(const [date,keys,daySales] of observed){
          result[date]=keys;if(date>="2026-12-01")salesResult[date]=daySales;
        }
      }
      history=Object.fromEntries(Object.entries(result).filter(([date,keys])=>date>=first&&date<anchor&&Array.isArray(keys)));
      sales=Object.fromEntries(Object.entries(salesResult).filter(([date,rows])=>date>="2026-12-01"&&date<=anchor&&date<today&&rows&&typeof rows==="object"));
      salesInfo=policy.salesTargets(sales);
      historySource=scope(view);historyAt=Date.now();
      try{localStorage.setItem(HISTORY_KEY,JSON.stringify(history));localStorage.setItem(SALES_KEY,JSON.stringify(sales));}catch(_){}
    };
    historyPending=work().catch(()=>{history={};salesInfo={targets:{},validDays:0,last:null};historySource="";historyAt=0;}).finally(()=>{historyPending=null;});
    return historyPending;
  }
  function plans(view){
    const known=readTargets();
    // If history has not been validated for this source, do not eliminate any product.
    const proof=historySource===scope(view)?history:{};
    return {
      package:policy.plan("package",view.packetRows,mandatory(view),{},view.anchor,known),
      cigarette:policy.plan("cigarette",view.cigRows,cigaretteMandatory(view),proof,view.anchor,known,historySource===scope(view)?salesInfo.targets:{})
    };
  }
  function showPlan(group,p,forced){
    const pkg=group==="package", target=el(pkg?"hbPackagePlanText":"hbCigarettePlanText");
    const details=el(pkg?"hbPackagePlan":"hbCigarettePlan");
    const copy=el(pkg?"hbCopyPackages":"hbCopyCigarettes");
    if(!target||!copy||!details)return;
    if(forced)details.open=true;
    const lines=p.items.map(x=>(x.forced?"WAJIB · ":"")+x.label+": "+x.qty+" pcs  (target "+(x.need??"manual")+"; stok "+x.stock+")");
    if(!lines.length)lines.push("Tidak ada rekomendasi belanja berdasarkan target yang tersedia.");
    if(p.excluded.length)lines.push("Tidak termasuk: "+p.excluded.join(", "));
    if(p.unknown.length)lines.push("Perlu pemeriksaan/target manual: "+p.unknown.map(x=>x.name+" ("+x.reason+")").join("; "));
    const grant=snapshot&&directGrant(group,snapshot);
    if(grant)lines.push(grant.readyAt>Date.now()?"Salinan berhasil — tunggu "+Math.ceil((grant.readyAt-Date.now())/1000)+" detik.":"Salinan sudah tercatat untuk shift ini.");
    if(!pkg){
      const info=historySource===scope(snapshot||{})?salesInfo:null;
      lines.unshift(historyPending?"Menghitung penjualan otomatis…":info?.validDays?
        "Otomatis · acuan Agustus–November + "+info.validDays+" hari penjualan terbaru (s.d. "+info.last+").":
        "Acuan historis s.d. 3 Desember; penjualan terbaru belum tervalidasi.");
    }
    target.textContent=lines.join("\n");
    copy.disabled=actionBusy||isBusy()||Boolean(historyPending)||!p.items.length||!p.complete||el("newDayForm").classList.contains("security-disabled");
  }
  function packageAllowed(view,target){
    const d=directGrant("package",view);
    const legacy=matchingClearance(view,target);
    return legacy?.method==="admin"?legacy:d||legacy;
  }
  function cigaretteAllowed(view,target){
    const d=directGrant("cigarette",view);
    const legacy=matchingClearance(view,target);
    return legacy?.method==="admin"&&legacy.cigFingerprint===cigaretteFingerprint(view)?legacy:d;
  }
  function planFingerprint(view,group,p){
    return JSON.stringify([scope(view),group,p.items.map(x=>[x.key,x.qty,x.stock]),group==="package"?fingerprint(view):cigaretteFingerprint(view)]);
  }
  async function writeClipboard(text){
    if(navigator.clipboard?.writeText){
      try{await navigator.clipboard.writeText(text);return;}catch(_){}
    }
    const box=document.createElement("textarea");box.value=text;box.style.position="fixed";box.style.opacity="0";
    document.body.appendChild(box);box.select();let ok=false;
    try{ok=document.execCommand("copy");}finally{box.remove();}
    if(!ok)throw new Error("Clipboard gagal. Beri izin salin di browser/Excel, lalu coba lagi; blokir belum dibuka.");
  }
  async function copyLocal(group){
    if(actionBusy||isBusy()||!snapshot)return;
    if(historyPending)throw new Error("Tunggu pemeriksaan riwayat selesai.");
    const view=snapshot,p=plans(view)[group];
    if(!p.complete||!p.items.length)throw new Error("Daftar tidak lengkap atau stok tidak valid. Periksa data / gunakan Izin Admin.");
    const sig=planFingerprint(view,group,p);
    actionBusy=true;
    try{
      // Clipboard runs before asynchronous worksheet I/O, during the actual click.
      await writeClipboard(policy.copyText(group,p.items));
      const copiedAt=Date.now();
      if(refreshPending)await refreshPending;
      const latest=await refresh();
      if(sig!==planFingerprint(latest,group,plans(latest)[group]))throw new Error("Stok/daftar berubah ketika disalin. Salin ulang daftar terbaru.");
      direct[group]={scope:scope(latest),trigger:group==="package"?fingerprint(latest):cigaretteFingerprint(latest),readyAt:copiedAt+COPY_WAIT_MS};
      persistDirect();
      message="";
      // Only persist independently validated historical proofs; failure of optional
      // persistence cannot turn a successful clipboard into a lost shift.
      if(historySource===scope(latest)&&Object.keys(history).length){
        try{setSetting(HISTORY_KEY,history);if(Object.keys(sales).length)setSetting(SALES_KEY,sales);await saveSettings();}catch(_){}
      }
      setTimeout(render,Math.max(0,copiedAt+COPY_WAIT_MS-Date.now()));
    }finally{actionBusy=false;render();}
  }
  window.hbRestockSnapshot=()=>snapshot;
  window.hbRestockRefresh=(forceHistory=false)=>refresh(forceHistory);
  window.hbRestockWatched=watched;
  window.hbRestockTargets=readTargets;
  window.hbRestockTargetKey=TARGET_KEY;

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
    if(clearance.method==="admin"&&clearance.cigFingerprint!==cigaretteFingerprint(view))return null;
    return clearance;
  }

  function render() {
    const panel=el("rkaPurchaseGate"),button=el("createButton");
    if(!panel||!button)return;
    panel.hidden=false;
    const form=el("newDayForm"),secured=form.classList.contains("security-disabled");
    const rows=snapshot?.rows??[],required=snapshot?mandatory(snapshot):[],cig=cigaretteMandatory(snapshot);
    const pkgAllowed=snapshot&&packageAllowed(snapshot,el("sheetName").value);
    const cigAllowed=snapshot&&cigaretteAllowed(snapshot,el("sheetName").value);
    const remaining=g=>g?Math.max(0,Math.ceil((g.readyAt-Date.now())/1000)):0;
    const packageBlocked=required.length>0&&(!pkgAllowed||remaining(pkgAllowed)>0);
    const cigaretteBlocked=cig.length>0&&(!cigAllowed||remaining(cigAllowed)>0);
    const blocked=packageBlocked||cigaretteBlocked;
    const canOpen=required.length>0&&required.every(row=>count(row.stock));
    el("hbRestockLoading").textContent=snapshot?"Sheet sumber: "+snapshot.name+" · Target rokok 1 Agu–3 Des; paket 5+1 (1–27 Nov); stok dibaca langsung.":"Memeriksa stok terbaru...";
    if(snapshot){
      const p=plans(snapshot);
      showPlan("package",p.package,packageBlocked);
      showPlan("cigarette",p.cigarette,cigaretteBlocked);
    }
    el("rkaPurchaseRows").replaceChildren(...[...rows.map(row=>({...row,kind:"Paket"})),...cig.map(row=>({...row,kind:"Rokok"}))].map(row=>{
      const li=document.createElement("li");
      const cells=row.readings?.length?" · "+snapshot.name+"!"+row.readings.map(x=>x.cell).join(", "):"";
      li.textContent=row.kind+" · "+row.name+" · "+(row.stock===null?(row.error||"Stok/nama belum valid"):row.stock+" pcs")+
        (row.required?" · Wajib belanja":"")+cells;
      return li;
    }));
    const maxWait=Math.max(required.length?remaining(pkgAllowed):0,cig.length?remaining(cigAllowed):0);
    el("rkaPurchaseStatus").textContent=message||
      (blocked?(maxWait?"Daftar disalin. Tunggu "+maxWait+" detik; "+(packageBlocked&&!pkgAllowed?"paket belum disalin. ":"")+(cigaretteBlocked&&!cigAllowed?"rokok belum disalin.":""):
        "Buat Sheet Baru diblokir: "+[packageBlocked?"Salin Belanja Paket":"",cigaretteBlocked?"Salin Belanja Rokok":""].filter(Boolean).join(" dan ")+", atau Izin Admin."):
        (snapshot?"Pemeriksaan belanja selesai. Validasi rumus/proteksi tetap berlaku.":""));
    const link=el("rkaOpenPurchase");
    link.hidden=secured||!canOpen||Boolean(pkgAllowed);
    el("rkaReceiptDetails").hidden=link.hidden;
    if(!link.hidden){
      const run=prepareExchange(snapshot),url=new URL("/hitungan-belanja",RKA_ORIGIN);
      url.searchParams.set("excel",run.nonce);
      url.searchParams.set("stok",JSON.stringify(required.map(({key,stock})=>[key,stock])));
      link.href=url.href;
    }
    el("rkaAdminPurchase").hidden=!blocked;
    el("rkaApprovePurchase").disabled=secured||actionBusy||isBusy();
    if(blocked&&!button.disabled){button.disabled=true;ownsDisabled=true;}
    else if(!blocked&&ownsDisabled&&!secured&&!isBusy()&&!actionBusy){button.disabled=false;ownsDisabled=false;}
  }
  function refresh(forceHistory=false) {
    if(!refreshPending){
      refreshPending=readStock().then(async current=>{
        if(snapshot&&fingerprint(snapshot)!==fingerprint(current)){
          invalidateExchange();clearance=null;message="";
        }else if(snapshot&&clearance?.method==="admin"&&cigaretteFingerprint(snapshot)!==cigaretteFingerprint(current)){
          clearance=null;message="";
        }
        snapshot=current;render();
        if(!isBusy()||forceHistory){
          await refreshHistory(current,forceHistory);
        }
        render();return current;
      }).finally(()=>{refreshPending=null;});
    }
    return refreshPending;
  }

  function showError(error) {
    message = error?.message || String(error);
    render();
  }

  async function checkedClearance(target) {
    if(refreshPending)await refreshPending;
    const view=await refresh(),p=mandatory(view),c=cigaretteMandatory(view);
    const pkg=packageAllowed(view,target),cig=cigaretteAllowed(view,target);
    const blocked=[];
    if(p.length&&(!pkg||pkg.readyAt>Date.now()))blocked.push("paket");
    if(c.length&&(!cig||cig.readyAt>Date.now()))blocked.push("rokok");
    if(blocked.length)throw new Error("Buat Sheet Baru menunggu Salin Belanja "+blocked.join(" dan ")+" dan 10 detik, atau Izin Admin.");
    const legacy=matchingClearance(view,target);
    // Direct grants remain scoped to the same source shift until the sheet changes,
    // even if a later validation fails. Original signed RKA/admin grants stay one-use.
    return {view,grant:legacy&&(p.length&&pkg===legacy||c.length&&cig===legacy)?legacy:null};
  }
  window.preflightRkaPurchaseClearance=checkedClearance;
  window.requireRkaPurchaseClearance=async target=>{
    const {view,grant}=await checkedClearance(target);
    if(!grant)return;
    clearance=null;invalidateExchange();
    if(grant.method==="admin"){
      const existing=getSetting(ADMIN_LOG);
      const entry={at:new Date().toISOString(),source:view.name,target:String(target),reason:grant.reason,
        packages:mandatory(view).map(({name,stock,readings})=>({name,stock,readings})),
        cigarettes:cigaretteMandatory(view).map(({name,stock,readings})=>({name,stock,readings}))};
      setSetting(ADMIN_LOG,[...(Array.isArray(existing)?existing.slice(-99):[]),entry]);
      try{await saveSettings();}
      catch(error){setSetting(ADMIN_LOG,existing);clearance=grant;throw new Error("Izin Admin belum tercatat. Coba buat sheet lagi.");}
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
      if (!mandatory(view).length&&!cigaretteMandatory(view).length) return;
      if(!normalizeSheetName(el("sheetName").value))throw new Error("Masukkan nama sheet tujuan sebelum meminta Izin Admin.");
      if(!reason)throw new Error("Isi alasan Izin Admin, misalnya stok distributor kosong.");
      const now = Date.now();
      clearance = {method:"admin", fingerprint:fingerprint(view), readyAt:now, expiresAt:now + ADMIN_VALID_MS,
        target:normalizeSheetName(el("sheetName").value),cigFingerprint:cigaretteFingerprint(view),reason};
      el("rkaAdminReason").value = "";
      el("rkaAdminPurchase").open = false;
      message = "";
    } catch (error) { showError(error); }
    finally { actionBusy = false; render(); }
  }

  Office.onReady(info => {
    if (info.host !== Office.HostType.Excel || !el("rkaPurchaseGate")) return;
    el("menuEmployeeBtn").addEventListener("click", () => refresh().catch(showError));
    el("hbRestockReload").addEventListener("click",()=>refresh(true).catch(showError));
    el("hbCopyPackages").addEventListener("click",()=>copyLocal("package").catch(showError));
    el("hbCopyCigarettes").addEventListener("click",()=>copyLocal("cigarette").catch(showError));
    el("hbCopyPackages").disabled=true;el("hbCopyCigarettes").disabled=true;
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
      if (snapshot && !el("rkaPurchaseGate").hidden && (clearance || ownsDisabled || Object.values(direct).some(x=>x.scope===scope(snapshot)&&x.readyAt>Date.now()-2000))) render();
    }, 1000);
    setInterval(() => {
      if (el("employeeWorkspace").hidden || actionBusy || isBusy() ||
          (typeof hbPjCreateBusy !== "undefined" && hbPjCreateBusy) ||
          (typeof hbShiftPipelineBusy !== "undefined" && hbShiftPipelineBusy)) return;
      refresh().catch(showError);
    }, 15000);
  });
})();
