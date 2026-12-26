"use strict";
const assert=require("node:assert/strict"),{test}=require("node:test"),fs=require("node:fs"),vm=require("node:vm"),path=require("node:path");
const P=require("../v4/restock-policy");
const script=n=>fs.readFileSync(path.join(__dirname,"../v4",n),"utf8");
const cigRow=(name,d=0,n=0)=>{let a=Array(15).fill(0);a[0]=name;a[1]=10000;a[2]=9000;a[6]=d;a[13]=n;return a;};
const names=["Slava","Hasta","Marlong","Titan Biru","Novem","Surya Kecil"];
test("enam prioritas: ambang 10 dan target historis",()=>{
 let rows=P.cigarettes(names.map(n=>cigRow(n,0,10)));assert.equal(P.cigRequired(rows).length,0);
 assert.deepEqual(rows.map(r=>P.target("cigarette",r.key,{})),[71,57,42,27,17,14]);
 rows=P.cigarettes(names.map(n=>cigRow(n,100,9)));
 assert.equal(P.cigRequired(rows).length,6);
 assert(P.plan("cigarette",rows,P.cigRequired(rows),{},"2026-12-26").items.every(r=>r.qty===10));
});
test("seluruh rokok aktif diperhitungkan, pembulatan ke atas dan stok total",()=>{
 const rows=P.cigarettes([...names.map(n=>cigRow(n,7,9)),cigRow("Luffman",0,1),cigRow("Produk baru",1,1)]);
 const plan=P.plan("cigarette",rows,P.cigRequired(rows),{},"2026-12-26",{"cigarette:produkbaru":23});
 assert.equal(plan.items.find(x=>x.key==="slava").qty,60);
 assert.equal(plan.items.find(x=>x.key==="luffman").qty,10);
 assert.equal(plan.items.find(x=>x.key==="produkbaru").qty,30);
 assert(plan.complete);assert(plan.items.every(x=>x.qty%10===0));
});
test("tidak menebak stok kosong, duplikat atau hilangnya prioritas",()=>{
 let rows=P.cigarettes(names.slice(1).map(n=>cigRow(n,0,10)));assert.equal(P.cigRequired(rows)[0].stock,null);
 rows=P.cigarettes(names.map(n=>cigRow(n,0,n==="Slava"?null:10)));assert.equal(P.cigRequired(rows)[0].stock,null);
 assert.equal(P.plan("cigarette",rows,P.cigRequired(rows),{},"2026-12-26").complete,false);
});
test("30 hari eksplisit, hari hilang/blank, transaksi dan prioritas",()=>{
 const x=P.cigarettes([cigRow("Luffman"),cigRow("Slava")]),anchor="2026-12-26",h={};
 for(let i=1;i<=30;i++)h[P.daysBefore(anchor,i)]=P.zeroProof(x);
 assert(P.inactive("luffman",h,anchor,x[0]));assert(!P.inactive("slava",h,anchor,x[1]));
 delete h["2026-12-01"];assert(!P.inactive("luffman",h,anchor,x[0]));
 h["2026-12-01"]=["luffman"];assert(!P.inactive("luffman",h,anchor,P.cigarettes([cigRow("Luffman",1,0)])[0]));
 assert.deepEqual(P.zeroProof(P.cigarettes([cigRow("Luffman",null,0)])),[]);
 assert.equal(P.isoDate("3 Desembersiang",new Date("2026-12-26")), "2026-12-03");
});
test("paket dihentikan dikecualikan, target 5+1, slot admin aman",()=>{
 const rows=P.packages([["AXIS"],["5,5GB/3H",1,2,0,0,0],["6GB/1H",1,2,0,2,0],["11GB/7H",1,2,0,0,0]]);
 const plan=P.plan("package",rows,[{key:"AXIS/6GB/1H",stock:2}],{},"2026-12-26");
 assert.equal(plan.items[0].qty,20);assert.equal(plan.excluded.length,1);assert(plan.complete);
 assert(!P.reusable(rows[1],new Map([["AXIS/6GB/1H",1]])));assert(P.reusable(rows[2],new Map()));
 assert.throws(()=>P.safeName("=1+1"));assert(!P.reusable(P.cigarettes([cigRow("Slava")])[0],new Map()));
});
function runtime(){
 let now=Date.parse("2026-12-26T03:00:00Z"),copyOK=true,clipboard="",id="first",title="26 desember malam";
 const pkg=[["AXIS"],["5,5GB/3H",1,2,0,0,0],["6GB/1H",1,2,0,4,0],["5GB/2H",1,2,0,10,0],["5GB/5H",1,2,0,10,0],["8,5GB/3H",1,2,0,10,0],["TELKOMSEL"],["7GB/5H",1,2,0,10,0],["6GB/2H",1,2,0,10,0],["SMARTFREN"],["UNLI 1GB/7H",1,2,0,10,0],["UNLI 2GB/7H",1,2,0,10,0],["TRI"],["12GB/7H",1,2,0,10,0],["4GB/3H",1,2,0,10,0],["IM3"],["5/2H",1,2,0,10,0]];
 const cig=names.map(n=>cigRow(n,0,n==="Slava"?9:10));
 const elems=new Map(),settings=new Map(),storage=()=>{let m=new Map;return {getItem:k=>m.get(k)??null,setItem:(k,v)=>m.set(k,v),removeItem:k=>m.delete(k)};};
 class E{constructor(){this.hidden=false;this.disabled=false;this.value="";this.style={};this.children=[];this.classList={contains:()=>false};this.listeners={};this.textContent="";}
 addEventListener(k,f){this.listeners[k]=f;}replaceChildren(...x){this.children=x;}appendChild(x){this.children.push(x);}select(){}remove(){}click(){return this.listeners.click?.({preventDefault(){}});}}
 const el=k=>{if(!elems.has(k))elems.set(k,new E);return elems.get(k);};
 el("sheetName").value="27 desember";
 const sheet={get id(){return id},get name(){return title},position:0,load(){},getRange(a){return {values:a==="A5:F75"?pkg:cig,load(){}};}};
 const c={console,URL,Intl,Date:class extends Date{constructor(...a){super(...(a.length?a:[now]));}static now(){return now;}},
  document:{getElementById:el,createElement:()=>new E,body:new E,execCommand:()=>copyOK},navigator:{clipboard:{writeText:async x=>{if(!copyOK)throw Error("denied");clipboard=x;}}},
  crypto:require("node:crypto").webcrypto,sessionStorage:storage(),localStorage:storage(),
  Excel:{run:async fn=>fn({workbook:{worksheets:{items:[sheet],load(){},getItem:()=>sheet}},sync:async()=>{}})},
  Office:{HostType:{Excel:"Excel"},onReady:fn=>fn({host:"Excel"})},setInterval:()=>0,setTimeout:()=>0,
  getSetting:k=>settings.get(k),setSetting:(k,v)=>settings.set(k,v),saveSettings:async()=>{},verifyAdminPin:async x=>{if(x!=="correct")throw Error("PIN salah");},addEventListener(){}};
 c.window=c;vm.createContext(c);vm.runInContext(script("restock-policy.js"),c);vm.runInContext(script("rka-purchase-gate.js"),c);
 return {c,el,pkg,cig,settings,advance:n=>now+=n,clipboard:()=>clipboard,failCopy:()=>copyOK=false,next:()=>{id="second";title="27 desember siang";}};
}
test("dua kategori harus disalin, countdown persis 10 detik, shift baru wajib cek ulang",async()=>{
 const r=runtime();await r.c.hbRestockRefresh();assert(r.el("createButton").disabled);
 await assert.rejects(r.c.preflightRkaPurchaseClearance("27 desember"),/paket dan rokok/);
 await r.el("hbCopyPackages").click();assert.match(r.clipboard(),/BELANJA PAKET/);
 await assert.rejects(r.c.preflightRkaPurchaseClearance("27 desember"),/paket dan rokok/);
 r.advance(10000);await assert.rejects(r.c.preflightRkaPurchaseClearance("27 desember"),/rokok/);
 await r.el("hbCopyCigarettes").click();assert.match(r.clipboard(),/Slava : 70 pcs/);
 r.advance(9999);await assert.rejects(r.c.preflightRkaPurchaseClearance("27 desember"),/rokok/);
 r.advance(1);await r.c.requireRkaPurchaseClearance("27 desember");assert(!r.el("createButton").disabled);
 await r.c.requireRkaPurchaseClearance("27 desember");r.next();await assert.rejects(r.c.preflightRkaPurchaseClearance("28 desember"),/paket dan rokok/);
});
test("PIN admin salah tetap blokir; PIN benar bypass langsung, alasan dicatat, hanya satu sheet",async()=>{
 const r=runtime();await r.c.hbRestockRefresh();await r.el("hbCopyPackages").click();
 r.el("rkaAdminReason").value="Stok distributor kosong";r.el("rkaAdminPin").value="wrong";
 await r.el("rkaApprovePurchase").click();await assert.rejects(r.c.preflightRkaPurchaseClearance("27 desember"));
 r.el("rkaAdminPin").value="correct";await r.el("rkaApprovePurchase").click();
 await assert.rejects(r.c.preflightRkaPurchaseClearance("28 desember"));
 await r.c.requireRkaPurchaseClearance("27 desember");
 const log=r.settings.get("hitunganV4.rkaPurchaseOverrides");assert.equal(log[0].reason,"Stok distributor kosong");
 assert.equal(log[0].packages.length,1);assert.equal(log[0].cigarettes.length,1);
 await assert.rejects(r.c.preflightRkaPurchaseClearance("27 desember"));
});
test("clipboard gagal atau stok berubah setelah salin tidak membuka blokir",async()=>{
 const r=runtime();await r.c.hbRestockRefresh();r.failCopy();await r.el("hbCopyPackages").click();r.advance(10000);
 await assert.rejects(r.c.preflightRkaPurchaseClearance("27 desember"),/paket/);
 const s=runtime();await s.c.hbRestockRefresh();await s.el("hbCopyPackages").click();s.advance(10000);s.pkg[2][4]=3;
 await assert.rejects(s.c.preflightRkaPurchaseClearance("27 desember"),/paket/);
});
test("AXIS 5,5GB/3H tidak memicu & ambang paket 4",async()=>{
 const r=runtime();r.pkg[2][4]=5;r.cig[0][13]=10;await r.c.hbRestockRefresh();
 await r.c.requireRkaPurchaseClearance("27 desember");assert(!r.el("createButton").disabled);
});
test("katalog admin: hanya A:C, proteksi kembali, target disimpan, PIN salah tidak menulis",async()=>{
 const grid=[["AXIS"],["11GB/7H",8000,10000,0,0,0]],cig=[cigRow("Slava",0,10)];
 const rows=P.packages(grid),values=[grid[1].slice(0,3)];let locked=true,applied=[],settings=new Map(),saveFail=false;
 class E{constructor(){this.value="";this.checked=false;this.disabled=false;this.style={};this.children=[];this.listeners={};}addEventListener(k,f){this.listeners[k]=f;}replaceChildren(){this.children=[];}appendChild(x){this.children.push(x);}click(){return this.listeners.click?.({preventDefault(){}});}}
 let els=new Map;const el=k=>{if(!els.has(k))els.set(k,new E);return els.get(k);};
 const cell={get values(){return values;},set values(x){applied.push(x[0]);values[0]=x[0];grid[1].splice(0,3,...x[0]);},get formulas(){return values;},load(){}};
 const sh={id:"1",name:"26 desember",position:0,load(){},protection:{get protected(){return locked;},load(){},unprotect(){locked=false;}},calculate(){},getRange(a){if(a==="A1")return {format:{protection:{locked:false,load(){}}}};if(a==="A5:F75")return {values:grid,load(){}};if(a==="A178:O238")return{values:cig,load(){}};assert.equal(a,"A6:C6");return cell;}};
 const c={console,window:null,document:{getElementById:el,createElement:()=>new E},Office:{HostType:{Excel:"Excel"},onReady:f=>f({host:"Excel"}),context:{document:{settings:{remove:k=>settings.delete(k)}}}},Excel:{run:f=>f({workbook:{worksheets:{items:[sh],load(){},getItem:()=>sh,getActiveWorksheet:()=>sh}},sync:async()=>{}})},localStorage:{setItem(){}},shiftCreationInProgress:false,
 verifyAdminPin:async x=>{if(x!=="correct")throw Error("PIN salah");},assertGlobalUnlockOff(){},requireSecret:()=>"secret",workingLock(){locked=true;},getSetting:k=>settings.get(k),setSetting:(k,v)=>settings.set(k,v),saveSettings:async()=>{if(saveFail){saveFail=false;throw Error("settings failure");}},hbRestockRefresh:async()=>({id:"1",name:sh.name,packetRows:P.packages(grid),cigRows:P.cigarettes(cig)}),hbRestockWatched:new Map(),hbRestockTargetKey:"target",hbRestockTargets:()=>settings.get("target")||{},HbRestockPolicy:P};
 c.window=c;vm.createContext(c);vm.runInContext(script("restock-catalog.js"),c);
 const fill=async(pin,name)=>{el("hbCatalogGroup").value="package";await el("hbCatalogReload").click();el("hbCatalogSlot").value="6";el("hbCatalogConfirm").checked=true;el("hbCatalogName").value=name;el("hbCatalogCost").value="9000";el("hbCatalogPrice").value="11000";el("hbCatalogTarget").value="7";el("hbCatalogPin").value=pin;await el("hbCatalogApply").click();};
 await fill("wrong","Varian Baru");assert.equal(applied.length,0);assert(locked);
 await fill("correct","Varian Baru");assert.deepEqual(JSON.parse(JSON.stringify(values)),[["Varian Baru",9000,11000]]);assert.equal(settings.get("target")["package:AXIS/VARIANBARU"],7);assert(locked);
 saveFail=true;await fill("correct","Varian Lain");assert.deepEqual(JSON.parse(JSON.stringify(values)),[["Varian Baru",9000,11000]]);assert.equal(settings.get("target")["package:AXIS/VARIANLAIN"],undefined);assert(locked);
});

test("sales demand uses exact August–November totals plus completed live dates, without double-counting December",()=>{
 const slava=cigRow("Slava");slava[7]=308;
 const d=P.saleDay([P.cigarettes([slava])]);
 assert.equal(d.slava,308);
 const live={};
 for(let i=1;i<=25;i++)live["2026-12-"+String(i).padStart(2,"0")]={slava:i===1?308:0,hasta:i===1?212:0};
 live["2026-11-30"]={slava:10000};
 const info=P.salesTargets(live);
 assert.equal(info.validDays,25);assert.equal(info.last,"2026-12-25");
 assert.equal(info.targets.slava,Math.ceil((1220+308)*7/147));
 assert.equal(info.targets.hasta,Math.ceil((973+212)*7/147));
 const rows=P.cigarettes([cigRow("Slava",5,8),cigRow("Hasta",0,10)]);
 const plan=P.plan("cigarette",rows,P.cigRequired(rows),{},"2026-12-25",{},info.targets);
 assert.equal(plan.items.find(x=>x.key==="slava").need,73);
 assert.equal(plan.items.find(x=>x.key==="slava").qty,60);
 assert.equal(P.target("cigarette","slava",{"cigarette:slava":40},info.targets),40);
});
test("sales aggregation rejects missing, negative and duplicate product entries across paired shifts",()=>{
 const row=(n,q)=>{const r=cigRow(n);r[7]=q;return r;};
 const a=P.cigarettes([row("Slava",8),row("Hasta",0),row("Marlong",4),row("Novem",2),row("Novem",1)]);
 const b=P.cigarettes([row("Slava",10),row("Hasta",0),row("Marlong",-1)]);
 assert.deepEqual(P.saleDay([a,b]),{slava:18,hasta:0});
 assert.deepEqual(P.salesTargets({}).targets,{});
});
test("admin index keeps existing controls, hides all panels initially, removes sales diagnostic",()=>{
 const html=script("taskpane.html"),admin=html.split('<section id="adminWorkspace"')[1].split('<section id="employeeWorkspace"')[0];
 assert.equal((admin.match(/name="hb-admin"/g)||[]).length,5);
 assert(!/\bopen(?:\s|>)/.test(admin));
 for(const id of ["hbOpeningReportBtn","hbOpeningBudgetSave","hbOpeningRecoverBtn","adminUnlockAllSheetsBtn","adminLockAllSheetsBtn","sellingPriceRows","marginColorRefreshBtn","repairMinusMasksBtn"]){
   assert.equal((html.match(new RegExp('id="'+id+'"','g'))||[]).length,1);
   assert(admin.includes('id="'+id+'"'));
 }
 assert(!html.includes("hbSalesRead"));assert(!html.includes("restock-sales-export.js"));
});
