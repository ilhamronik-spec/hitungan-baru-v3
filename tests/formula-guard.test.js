"use strict";
const assert=require("node:assert/strict"),{test}=require("node:test");
const vm=require("node:vm"),fs=require("node:fs");
const code=fs.readFileSync(require("node:path").join(__dirname,"../v4/formula-guard.js"),"utf8");
function harness(){
  const timers=new Map(),ready=[],settings={},ctx=vm.createContext({
    Office:{onReady:f=>ready.push(f),HostType:{Excel:"Excel"}},console,
    getSetting:k=>k==="hitunganV4.enabled"?true:settings[k],
    setSetting:(k,v)=>settings[k]=v,saveSettings:async()=>{},
    setTimeout:(f,ms)=>{const id=Symbol();timers.set(id,{f,ms});return id;},
    clearTimeout:id=>timers.delete(id)
  });
  vm.runInContext(code,ctx);
  return {ctx,timers,settings,run:x=>vm.runInContext(x,ctx)};
}
function plain(x){return JSON.parse(JSON.stringify(x));}
test("minus Paket/Rokok sebaris termasuk batas range; nol/positif bukan anomali",()=>{
  const h=harness();
  for(const [cat,row,addr,input] of [["PAKET",6,"F6","E6"],["PAKET",75,"F75","E75"],["ROKOK",178,"H178","G178"],["ROKOK",238,"H238","G238"]]){
    const item=h.run(`hbNegativeSoldIssue("${cat}",${row},-2)`);
    assert.equal(item.address,addr);assert.equal(item.correction,input);
    assert.deepEqual(plain(h.run(`hbCorrectionTargets([{address:"${addr}",kind:"NEGATIVE_SOLD",soldIssue:hbNegativeSoldIssue("${cat}",${row},-2)}])`)),[input]);
  }
  assert.equal(h.run('hbNegativeSoldIssue("PAKET",6,0)'),null);
  assert.equal(h.run('hbNegativeSoldIssue("ROKOK",178,1)'),null);
});
test("scan sheet terbaru tetap memeriksa rumus asli, stok, margin, minus terjual; preflight diblokir",async()=>{
  const h=harness(),ref=new Map(h.run("Array.from(HB_FORMULA_REFERENCE)")),values={},badFormulas={};
  function col(n){let s="";for(n++;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;}
  function idx(s){return [...s].reduce((a,b)=>a*26+b.charCodeAt(0)-64,0)-1;}
  function grid(range,f){const [a,b=a]=range.split(":"),m=a.match(/([A-Z]+)(\d+)/),n=b.match(/([A-Z]+)(\d+)/);
    return Array.from({length:+n[2]-+m[2]+1},(_,r)=>Array.from({length:idx(n[1])-idx(m[1])+1},(_,c)=>f(col(idx(m[1])+c)+(+m[2]+r))));}
  const sheet={id:"latest",name:"25 desember malam",load(){},getRange(r){return {load(){},get formulas(){return grid(r,a=>badFormulas[a]??ref.get(a)??"");},get values(){return grid(r,a=>values[a]??0);}};}};
  h.ctx.Excel={run:async f=>f({workbook:{worksheets:{items:[{id:"old",position:1},{id:"latest",position:0}],load(){},getItem:id=>{assert.equal(id,"latest");return sheet;}}},sync:async()=>{}})};
  values.F6=-2;values.H238=-1;values.L228=0;badFormulas.H238="=-1";
  let r=await h.run("hbScanLatestSheetFormulas()");
  assert.deepEqual(plain(r.issues.map(i=>i.address)),["H238","F6"]);assert.equal(r.soldCheckCount,131);
  assert.equal(r.issues[0].soldIssue.actual,-1);assert.equal(r.issues[0].expected,"=F238-G238");
  h.run("hbPaintFormulaIssues=async()=>{};hbSyncCorrectionOnlyAccess=async()=>{};hbRenderFormulaSummary=()=>{};hbShowFormulaNote=()=>{}");
  await assert.rejects(h.run("hbVerifySourceFormulas(true)"),/PEMBUATAN SHEET DIBLOKIR.*jumlah terjual minus/s);
  values.F6=0;values.H238=0;delete badFormulas.H238;
  r=await h.run("hbVerifySourceFormulas(true)");assert.equal(r.issues.length,0);
});
test("scheduler: koreksi ketika Excel sibuk diulang, bukan diabaikan; poll tidak menimpa edit",async()=>{
  const h=harness();
  h.run("var shiftCreationInProgress=true;var auditCalls=0;hbVerifySourceFormulas=async()=>{auditCalls++};hbRequestFormulaAudit(2400,false)");
  assert.equal(h.timers.size,1);
  const fire=async()=>{const [id,t]=h.timers.entries().next().value;h.timers.delete(id);t.f();await new Promise(setImmediate);};
  await fire();assert.equal(h.run("auditCalls"),0);assert.equal(h.timers.size,1);assert.equal([...h.timers.values()][0].ms,3000);
  h.run("shiftCreationInProgress=false");await fire();assert.equal(h.run("auditCalls"),1);assert.equal([...h.timers.values()][0].ms,30000);
  h.run("hbRequestFormulaAudit(2400,false);hbRequestFormulaAudit(30000,true)");
  assert.equal([...h.timers.values()][0].ms,2400);await fire();assert.equal(h.run("auditCalls"),2);
});
test("poll hasil yang sama tidak mengecat ulang; koreksi mengubah signature dan memicu pemulihan",async()=>{
  const h=harness();
  h.run(`var issues=[{address:"L228",kind:"L_MULTIPLE_10",actual:3}];
    var painted=0;var lastIssues=-1;
    hbScanLatestSheetFormulas=async()=>({sheetId:"latest",sheetName:"25 desember malam",issues});
    hbPaintFormulaIssues=async r=>{painted++;lastIssues=r.issues.length};
    hbWatchLatestFormulaCorrections=async()=>{};
    hbSyncCorrectionOnlyAccess=async()=>{};
    hbRenderFormulaSummary=()=>{};hbShowFormulaNote=()=>{};
  `);
  await h.run("hbVerifySourceFormulas(false)");assert.equal(h.run("painted"),1);
  await h.run("hbVerifySourceFormulas(false,{skipUnchanged:true})");assert.equal(h.run("painted"),1);
  h.run("issues=[]");await h.run("hbVerifySourceFormulas(false,{skipUnchanged:true})");
  assert.equal(h.run("painted"),2);assert.equal(h.run("lastIssues"),0);
});
test("pemulihan warna L228 hanya sesudah validasi dan tetap menjaga warna yang masih bermasalah",async()=>{
  const h=harness(),jkey="hitunganV4.formulaGuardColorJournalV1";
  h.settings[jkey]={latest:{name:"25 desember malam",cells:{L228:{fill:"#ABCDEF",font:"#123456"},L229:{fill:null,font:"#000000"}}}};
  const cell=()=>{const fill={color:"#000000",load(){},clear(){this.color=null;}},font={color:"#FF3030",load(){}};return {format:{fill,font}}};
  const cells={L228:cell(),L229:cell()};
  const sh={load(){},protection:{protected:false},getRange:a=>cells[a]||{format:{protection:{locked:false,load(){}}}}};
  h.ctx.Excel={run:async f=>f({workbook:{worksheets:{getItem:()=>sh}},sync:async()=>{}})};
  h.run('HB_FORMULA_VISUAL_SWEPT.add("latest")');
  await h.run('hbPaintFormulaIssues({sheetId:"latest",sheetName:"25 desember malam",issues:[{address:"L229"}]})');
  assert.equal(cells.L228.format.fill.color,"#ABCDEF");assert.equal(cells.L228.format.font.color,"#123456");
  assert.equal(cells.L229.format.fill.color,"#000000");assert.equal(cells.L229.format.font.color,"#FF3030");
  assert.equal(h.settings[jkey].latest.cells.L228,undefined);
});
