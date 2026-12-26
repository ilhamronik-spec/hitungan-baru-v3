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
  assert.deepEqual(r.people.map(p=>[p.name,p.total]),[["ABG",410000],["RFDA",25000],["EGI",24000],["legacy credit",-5000]]);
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
test("admin debts: employees and public separated, former RFDA never transferred to PATHUR, exact spelling only",()=>{
 const grid=[["EGI",15000],["egi",9000],["EGIK",20000],["ABG",80000],["abng",100000],["PATHUR",12000],["RFDA",25000],["IBU",5000],["SFA",1000],["FTRY",3000],["Andi",7000],["EGI",-1000],["",2000],["  ",-3000],["New staff",6000]];
 const r=a.debtReport(grid,[["New staff","",""]]);
 assert.deepEqual(r.employee.people.map(p=>p.name),["ABG","RFDA","EGI","PATHUR","New staff","IBU","FTRY","SFA"]);
 assert.deepEqual(r.public.people.map(p=>p.name),["EGIK","Andi"]);
 assert.equal(r.employee.people.find(p=>p.name==="ABG").total,180000);
 assert.equal(r.employee.people.find(p=>p.name==="RFDA").former,true);
 assert.equal(r.employee.people.find(p=>p.name==="PATHUR").total,12000);
 assert.equal(r.employee.people.find(p=>p.name==="EGI").total,23000);
 assert.equal(r.employee.positiveTotal+r.public.positiveTotal+r.unmatchedPositive,r.positiveTotal);
 assert.equal(r.employee.negativeTotal+r.public.negativeTotal+r.unmatchedNegative,r.negativeTotal);
 assert.equal(r.employee.net+r.public.net+r.unmatched,r.net);
 assert.equal(r.unmatchedPositive,2000);assert.equal(r.unmatchedNegative,-3000);
 assert.deepEqual(a.debtReport([]).employee.people,[]);
});
test("payment search uses intrinsically sized grid rows and nonshrinking buttons",()=>{
 const css=fs.readFileSync(require("node:path").join(__dirname,"../v4/taskpane.css"),"utf8");
 assert.match(css,/\.hb-debt-search-results\s*\{[^}]*grid-auto-rows:\s*max-content/);
 assert.match(css,/\.hb-debt-option\s*\{[^}]*flex:\s*0 0 auto;[^}]*min-height:\s*48px !important/);
});
test("confirmed aliases merge only in report, ABG/Ilham, PATHUR/FATHUR, IBU/MAMAK, not RFDA or ambiguous BPK FATHUR",()=>{
 const r=a.debtReport([["ibu",10],["MAMAK",20],["Pathur",15],["bg pathur",25],["BG FATHUR",40],["bng fhtur",5],["RFDA",12],["BG",10],["abg ham",20],["bg ilham",30],["ilham",40],["abng",50],["BPK FATHUR",90]]);
 const byName=Object.fromEntries(r.employee.people.map(p=>[p.name,p.total]));
 assert.deepEqual(byName,{ABG:150,PATHUR:85,IBU:30,RFDA:12});
 assert.deepEqual(r.public.people.map(p=>p.name),["BPK FATHUR"]);
 assert.equal(r.employee.people.find(p=>p.name==="IBU").items[1].name,"MAMAK");
});
test("monthly report reads each shift independently, rejects overlapping daily tabs and preserves old RFDA; current outstanding not double counted",()=>{
 const list=["30 november","1 desember","2 desember siang","2 desember malam","3 desember","3 desember siang","4 desember siang","25 desember malam","1 januari"].map((name,i)=>({id:String(i),name}));
 const selection=a.monthlyStaffSheets(list,"2026-12",now);
 assert.equal(selection.selected.length,5);assert.equal(selection.days,4);assert.equal(selection.issues.length,2);
 const records=selection.selected.map((item,i)=>({item,grid:[[i===0?"RFDA":"PATHUR","",100],["EGI","",50],["MAMAK","",25],["ABG","",0],["SFA","",""],["FTRY","",""],["","",""]]}));
 const m=a.monthlyStaffReport(records,selection,"2026-12");
 assert.equal(m.total,875);assert.equal(m.people.find(p=>p.key==="RFDA").total,100);assert.equal(m.people.find(p=>p.key==="PATHUR").total,400);
 const ledger=a.debtReport([["patur",50],["ibu",30],["RFDA",12],["Orang lain",90]],[],m);
 assert.equal(ledger.employee.net,92);assert.equal(ledger.net,182);
 assert.equal(ledger.employee.people.find(p=>p.name==="PATHUR").monthly.total,400);
 assert.equal(ledger.employee.people.find(p=>p.name==="EGI").total,0);
});
test("30 November anchor and proven mislabelled 3 November siang read as 3 December; RISET copy excluded",()=>{
 const names=["3 desember malam","3 november siang","2 desember malam","2 desember siang","1 DESEMBER","30 november (RISET)","30 november"];
 const items=names.map((name,position)=>({name,id:String(position),position}));
 const selection=a.monthlyStaffSheets(items,"2026-12",now,true,"2026-12-03");
 assert.equal(selection.start,"2026-11-30");assert.equal(selection.selected.length,6);assert.equal(selection.days,4);
 assert.equal(selection.issues.length,0);assert.equal(selection.corrections.length,1);
 assert.equal(selection.selected.find(x=>x.name==="3 november siang").date,"2026-12-03");
 assert(!selection.selected.some(x=>x.name.includes("RISET")));
 const amounts={"3 desember malam":15000,"3 november siang":89000,"2 desember malam":20000,"2 desember siang":19000,"1 DESEMBER":30500,"30 november":52500};
 const records=selection.selected.map(item=>({item,grid:[["SFA","",""],["RFDA","",""],["FTRY","",""],["EGI","",amounts[item.name]],["","",""],["","",""],["","",""]]}));
 const m=a.monthlyStaffReport(records,selection,"2026-12");
 const egi=m.people.find(p=>p.key==="EGI");
 assert.equal(egi.total,226000);assert.deepEqual(egi.days.map(d=>d.total),[52500,30500,39000,104000]);assert.equal(egi.days[3].shifts.length,2);
});
test("no date correction without two matching chronological anchors and no accidental inclusion of earlier November",()=>{
 const items=["3 desember malam","3 november siang","1 desember","28 november","30 november"].map((name,position)=>({name,position,id:String(position)}));
 const sel=a.monthlyStaffSheets(items,"2026-12",now,true,"2026-12-03");
 assert.equal(sel.corrections.length,0);assert(!sel.selected.some(x=>x.name==="3 november siang"||x.name==="28 november"));
 assert(sel.issues.some(x=>x.includes("2026-12-02")));
});
test("EGI primary actual daily sum, ABG/IBU/PATHUR primary ledger only, distinct pathur RFDA; no forced benchmark",()=>{
 const monthly={month:"2026-12",start:"2026-11-30",through:"2026-12-25",names:["EGI","ABG","IBU","SFA","RFDA","PATHUR"],issues:[],people:[
 {key:"EGI",total:1183000,items:[],days:[]},{key:"ABG",total:10000,items:[],days:[]},{key:"IBU",total:5000,items:[],days:[]},
 {key:"SFA",total:30000,items:[],days:[]},{key:"RFDA",total:1000,items:[],days:[]},{key:"PATHUR",total:45000,items:[],days:[]}]};
 const ledger=a.debtReport([["egi",100000],["ilham",400000],["mamak",200000],["pathur",5000],["RFDA",9000],["Orang umum",10000]],[],monthly);
 const report=a.staffPrimaryReport(ledger.employee,monthly);
 const values=Object.fromEntries(report.people.map(p=>[p.key,p.primary]));
 assert.deepEqual(values,{EGI:1183000,ABG:400000,IBU:200000,PATHUR:5000,SFA:30000,RFDA:1000,FTRY:null});
 assert.equal(report.total,1819000);assert.equal(report.dailyTotal,1214000);assert.equal(report.ledgerTotal,605000);
 assert.equal(a.egiCheck(monthly,"2026-12-25").difference,0);
 monthly.people[0].total=1100000;
 assert.equal(a.egiCheck(monthly,"2026-12-25").difference,-83000);
 assert.equal(a.egiCheck(monthly,"2026-12-26"),null);
 assert.equal(a.staffPrimaryReport(ledger.employee,null).total,null);
});

test("PATHUR aliases BNG FHTUR and BG FTHUR appear in primary outstanding, never add duplicated daily debt; ABG ledger descriptions reconcile",()=>{
 const monthly={names:["PATHUR","EGI"],issues:[],people:[{key:"PATHUR",total:20000,items:[],days:[]},{key:"EGI",total:9000,items:[],days:[]}]};
 const rows=[["bng fhtur",160000],["bg fthur",7000],["PATHUR",20000],["BPK FATHUR",10000],["RFDA",5000],["abng pkaet",3000],["abng byr hutang",-1000],["ILHAM",5000]];
 const r=a.debtReport(rows,[],monthly);
 const p=a.staffPrimaryReport(r.employee,monthly).people.find(p=>p.key==="PATHUR");
 assert.equal(p.primary,187000);assert.equal(p.primarySource,"ledger");assert.equal(p.monthly.total,20000);
 assert.deepEqual(p.items.map(x=>x.name),["bng fhtur","bg fthur","PATHUR"]);
 assert.deepEqual(r.public.people.map(p=>p.name),["BPK FATHUR"]);
 assert.equal(r.employee.people.find(p=>p.key==="ABG").total,7000);
 assert.equal(r.employee.people.find(p=>p.key==="RFDA").total,5000);
 assert.equal(r.employee.people.find(p=>p.key==="FTRY").total,0);
});
