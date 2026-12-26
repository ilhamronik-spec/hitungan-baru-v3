"use strict";
const {test}=require("node:test"),assert=require("node:assert/strict"),fs=require("node:fs"),vm=require("node:vm");
const a=require("../v4/opening-transactions.js");
const now=new Date("2026-12-26T10:30:00Z");
const empty=(n,c)=>Array.from({length:n},()=>Array(c).fill(""));
function source(){
  const debts=empty(150,2);debts[0]=["ABANG",410000];debts[1]=["EGI",15000];debts[2]=["egI",9000];debts[3]=["RFDA",25000];debts[5]=["legacy credit",-5000];
  const ops=empty(121,2);ops[0]=["minyak",10000];ops[1]=["[2026-12] Minyak & Transportasi - Bensin",40000];ops[2]=["[2026-11] Minyak & Transportasi - Lama",100000];
  return {id:"src",name:"25 desember malam",debts,ops,staff:[...a.EMPLOYEES.map(n=>[n,"",""]),["","",""]],debtAdjacent:empty(150,1),formulas:{debts:empty(150,2),ops:empty(121,2)}};
}
const draft=(o={})=>({sourceId:"src",oil:"0",outsiders:[],employees:[],payments:[],ops:[],...o});
const plan=(d,s=source(),target="26 desember siang",budgets={})=>a.preparePlan(s,d,target,"pathur",budgets,now);
test("mandatory: only name, sheet name and oil; explicitly typed 0 accepted; no dummy zero liabilities",()=>{
  assert.throws(()=>plan(draft({oil:""})),/Belanja minyak belum diisi/);
  assert.throws(()=>a.preparePlan(source(),draft(),"26 desember","",{},now),/pemegang shift/);
  assert.throws(()=>a.preparePlan(source(),draft(),"","pathur",{},now),/Nama sheet/);
  const p=plan(draft());assert.equal(p.desired.oil[0][0],0);
  assert.deepEqual(p.desired.debts,source().debts);
  assert.deepEqual(p.desired.ops,source().ops);
  assert.deepEqual(p.desired.outs,empty(8,3));
  assert.deepEqual(p.desired.payments,empty(19,2));
});
test("outsider + employee debts are entered in daily and nearest empty ledger rows, no historical renaming",()=>{
  const p=plan(draft({outsiders:[{name:"Andi",amount:"150000"}],employees:["","12000","","9000","","8000"]}));
  assert.deepEqual(p.desired.outs[0],["Andi","",150000]);
  assert.equal(p.desired.staff[1][0],"PATHUR");assert.equal(p.desired.staff[1][2],12000);
  assert.equal(p.desired.staff[5][0],"IBU");assert.equal(p.desired.staff[5][2],8000);
  assert.deepEqual(p.desired.debts[4],["Andi",150000]);
  assert.deepEqual(p.desired.debts[6],["PATHUR",12000]);
  assert.deepEqual(p.desired.debts[7],["EGI",9000]);
  assert.deepEqual(p.desired.debts[8],["IBU",8000]);assert.deepEqual(p.desired.debts[3],["RFDA",25000]);
});
test("partial payment only reduces selected row; duplicates still distinguish by row",()=>{
  const p=plan(draft({payments:[{row:"280",name:"egI",balance:9000,amount:"5000"}]}));
  assert.deepEqual(p.desired.debts[2],["egI",4000]);assert.deepEqual(p.desired.debts[1],["EGI",15000]);
  assert.deepEqual(p.desired.payments[0],["egI",5000]);
  assert.deepEqual(p.desired.debts[4],["",""]);
});
test("full payment removes selected entry, compacts all remaining rows; preserves negative legacy and new debt",()=>{
  const p=plan(draft({payments:[{row:"278",name:"ABANG",balance:410000,amount:"410000"}],outsiders:[{name:"Andi",amount:"10000"}]}));
  assert.deepEqual(p.desired.debts.slice(0,5),[["EGI",15000],["egI",9000],["RFDA",25000],["legacy credit",-5000],["Andi",10000]]);
  assert.deepEqual(p.desired.payments[0],["ABANG",410000]);
});
test("reject stale source, stale balance, overpayment including two payments to same row, formula injections",()=>{
  const good={row:"278",name:"ABANG",balance:410000,amount:"400000"};
  assert.throws(()=>plan(draft({sourceId:"old",payments:[good]})),/Piutang terpilih berubah/);
  assert.throws(()=>plan(draft({payments:[{...good,balance:100000}]})),/Piutang terpilih berubah/);
  assert.throws(()=>plan(draft({payments:[good,{...good,amount:"11000"}]})),/melebihi sisa/);
  assert.throws(()=>plan(draft({outsiders:[{name:"=1+1",amount:"100"}]})),/teks yang valid/);
  const s=source();s.staff[1][0]="RFDA";
  assert.throws(()=>plan(draft({employees:["","10000"]}),s),/K17 harus bernama PATHUR/);
});
test("no compaction if column C occupied; capacity and formula preservation fail closed",()=>{
  const s=source();s.debtAdjacent[0][0]="metadata";
  assert.throws(()=>plan(draft({payments:[{row:"278",name:"ABANG",balance:410000,amount:"410000"}]}),s),/Kolom C/);
  const s2=source();s2.formulas.debts[0][1]="=1+2";
  assert.throws(()=>plan(draft({outsiders:[{name:"X",amount:"10"}]}),s2),/terdapat rumus/);
  const s3=source();s3.debts=Array.from({length:150},(_,i)=>["nama "+i,1000]);
  assert.throws(()=>plan(draft({outsiders:[{name:"X",amount:"10"}]}),s3),/Tabel piutang.*penuh/);
});
test("6 categories, 2.35m budget, legacy excluded and month rollover; tagged rows only once",()=>{
  assert.equal(a.CATEGORIES.reduce((x,y)=>x+y.budget,0),2350000);
  const p=plan(draft({ops:[{category:"transport",detail:"Motor",amount:"100000"}]}));
  const r=p.budget.rows.find(x=>x.id==="transport");assert.equal(r.used,40000);assert.equal(r.after,140000);assert.equal(r.remaining,10000);
  assert.equal(p.budget.legacy,10000);assert.equal(p.budget.exceeded.length,0);
  assert.deepEqual(p.desired.ops[3],["[2026-12] Minyak & Transportasi - Motor",100000]);
  const ex=plan(draft({ops:[{category:"transport",detail:"Motor",amount:"110001"}]}));
  assert.equal(ex.budget.exceeded[0].remaining,-1);
  const jan=plan(draft({ops:[{category:"transport",detail:"Motor",amount:"100000"}]}),source(),"1 januari siang");
  assert.equal(jan.period,"2027-01");assert.equal(jan.budget.rows[0].used,0);assert.deepEqual(jan.desired.ops[0],source().ops[0]);
  const override=plan(draft({ops:[{category:"repair",detail:"Ban",amount:"1000"}]}),source(),"26 desember siang",{"2026-12":{repair:500}});
  assert.equal(override.budget.exceeded[0].id,"repair");assert.equal(a.period("31 februari",now),null);
});
test("admin report newest ledger groups exact case-insensitive names, sorted by net total",()=>{
  const r=a.debtReport(source().debts);
  assert.equal(r.net,454000);assert.equal(r.positiveTotal,459000);assert.equal(r.negativeTotal,-5000);
  assert.deepEqual(r.people.map(p=>[p.name,p.total]),[["ABANG",410000],["RFDA",25000],["EGI",24000],["legacy credit",-5000]]);
  assert.equal(r.people.find(p=>p.name==="EGI").items.length,2);
});
function snapshot(p, s=source()){
  const values={debts:s.debts,ops:s.ops,staff:s.staff,outs:empty(8,3),payments:empty(19,2),oil:[[123000]]};
  const formulas=Object.fromEntries(Object.entries(values).map(([k,v])=>[k,v.map(r=>r.slice())]));
  return {values:JSON.parse(JSON.stringify(values)),formulas};
}
test("new sheet patch writes only allowed cells, resets M/L old shift, force J279 to typed 0; reject mismatch or formulas",()=>{
  const p=plan(draft({employees:["","10000"],payments:[{row:"278",name:"ABANG",balance:410000,amount:"1000"}]}));
  const snap=snapshot(p);snap.values.outs[0]=["old","pj",100];snap.values.staff[3][2]=19000;snap.values.payments[5]=["old",5000];
  const cs=a.changesFor(p,snap),m=new Map(cs.map(c=>[c.address,c.after]));
  assert.equal(m.get("J279"),0);assert.equal(m.get("M17"),10000);assert.equal(m.get("M19"),"");
  assert.equal(m.get("K7"),"");assert.equal(m.get("M7"),"");assert.equal(m.get("K36"),"");assert.equal(m.get("L36"),"");
  assert.equal(m.get("B278"),409000);assert.equal(m.get("K31"),"ABANG");assert.equal(m.get("L31"),1000);
  assert(!m.has("K17"));assert(!m.has("K21"));assert(!m.has("G400"));
  const bad=snapshot(p);bad.values.debts[0][1]=1;
  assert.throws(()=>a.changesFor(p,bad),/berbeda dari sumber/);
  const formula=snapshot(p);formula.formulas.oil[0][0]="=SUM(A1:A2)";
  assert.throws(()=>a.changesFor(p,formula),/mengandung rumus/);
});
function mockRuntime(p,s=source()){
  const settings={},window={},cells=new Map(),getCol=s=>[...s].reduce((v,c)=>v*26+c.charCodeAt(0)-64,0)-1;
  const letter=n=>{let t="";for(n++;n;n=Math.floor((n-1)/26))t=String.fromCharCode(65+(n-1)%26)+t;return t;};
  function gridAddresses(range){const [l,r=l]=range.split(":"),m=l.match(/([A-Z]+)(\d+)/),n=r.match(/([A-Z]+)(\d+)/);return Array.from({length:+n[2]-+m[2]+1},(_,i)=>Array.from({length:getCol(n[1])-getCol(m[1])+1},(_,j)=>letter(getCol(m[1])+j)+(+m[2]+i)));}
  const init=snapshot(p,s).values;
  for(const [key,v] of Object.entries(init))gridAddresses(a.RANGES[key]).forEach((row,i)=>row.forEach((addr,j)=>cells.set(addr,v[i][j])));
  let writes=0,fail=false;
  const target={id:"new",name:p.targetName,position:0,load(){},getRange(range){const addresses=gridAddresses(range);return {load(){},get values(){return addresses.map(row=>row.map(addr=>cells.get(addr)??""));},get formulas(){return this.values;},set values(v){addresses.forEach((row,i)=>row.forEach((addr,j)=>{writes++;if(fail&&writes===2)throw Error("network error");cells.set(addr,v[i][j]);}));}}}};
  const sheets={items:[target,{id:"src",name:"25 desember malam",position:1}],load(){},getItem:id=>{assert.equal(id,"new");return target;}};
  const c={workbook:{worksheets:sheets},sync:async()=>{}};
  const context=vm.createContext({window,Office:{onReady(){},HostType:{Excel:"Excel"}},Excel:{run:async f=>f(c)},getSetting:k=>settings[k],setSetting:(k,v)=>settings[k]=v,saveSettings:async()=>{}});
  vm.runInContext(fs.readFileSync(require("node:path").join(__dirname,"../v4/opening-transactions.js"),"utf8"),context);
  return {opening:window.hbOpening,c,target,settings,cells,fail:()=>{fail=true;},writes:()=>writes};
}
test("Office mock journal applied once, verifies readback, then clears pending; recovery verifies already applied without writing twice",async()=>{
  const p=plan(draft({outsiders:[{name:"Andi",amount:"10000"}]}));
  const m=mockRuntime(p);
  await m.opening.stage(p);
  const entry=await m.opening.apply(m.c,m.target,p);assert.equal(m.cells.get("A282"),"Andi");assert.equal(m.cells.get("J279"),0);
  assert(entry.changes.length>0);const writes=m.writes();
  await m.opening.pending();assert.equal(m.writes(),writes);assert.equal(m.settings["hitunganV4.openingTransactionPendingV1"],null);
  assert.equal(m.settings["hitunganV4.openingTransactionHistoryV1"].length,1);
});
test("Office mock interruption after write keeps pending; next creation blocked rather than duplicating",async()=>{
  const p=plan(draft({outsiders:[{name:"Andi",amount:"10000"}]})),m=mockRuntime(p);
  await m.opening.stage(p);m.fail();await assert.rejects(m.opening.apply(m.c,m.target,p),/network error/);
  assert(m.settings["hitunganV4.openingTransactionPendingV1"]);
  await assert.rejects(m.opening.pending(),/belum tuntas/);
  await assert.rejects(m.opening.stage(p),/jurnal pembukaan belum/);
});
test("budget bypass scoped to exact source, target, amounts and five-minute grant; normal shift not blocked by older spending",()=>{
  const d=draft({ops:[{category:"transport",detail:"Motor",amount:"110001"}]});
  const p=plan(d);assert.throws(()=>a.enforceBudget(p,null,100),/Minta PIN Admin/);
  const g={reason:"Keperluan mendesak",expires:200,fingerprint:a.fingerprint(p)};
  assert.equal(a.enforceBudget(p,g,100).reason,g.reason);
  assert.throws(()=>a.enforceBudget(p,g,201),/Minta PIN Admin/);
  assert.throws(()=>a.enforceBudget(plan(d,source(),"26 desember malam"),g,100),/Minta PIN Admin/);
  assert.throws(()=>a.enforceBudget(plan(draft({ops:[{...d.ops[0],amount:"120000"}]})),g,100),/Minta PIN Admin/);
  assert.equal(a.enforceBudget(plan(draft()),null,100),null);
});
test("search piutang: nama sebagian tanpa beda kapital, nominal Rp dengan/tanpa titik, gabungan, dan baris tetap unik",()=>{
  const rows=a.debtRows(source().debts);
  assert.deepEqual(a.searchDebtRows(rows,"eGi").map(x=>x.row),[279,280]);
  assert.deepEqual(a.searchDebtRows(rows,"Rp 15.000").map(x=>x.row),[279]);
  assert.deepEqual(a.searchDebtRows(rows,"15000").map(x=>x.row),[279]);
  assert.deepEqual(a.searchDebtRows(rows,"egi 9.000").map(x=>x.row),[280]);
  assert.deepEqual(a.searchDebtRows(rows,"#280").map(x=>x.row),[280]);
  assert.deepEqual(a.searchDebtRows(rows,"").map(x=>x.row),[278,279,280,281]);
  assert.deepEqual(a.searchDebtRows(rows,"tidak ditemukan"),[]);
  const duplicates=[{row:278,name:"ABNG",amount:5000},{row:279,name:"abng",amount:5000}];
  assert.deepEqual(a.searchDebtRows(duplicates,"abng 5.000").map(x=>x.row),[278,279]);
});
