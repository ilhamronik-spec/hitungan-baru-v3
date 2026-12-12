import assert from "node:assert/strict";
import {readFileSync} from "node:fs";
import test from "node:test";
import vm from "node:vm";
import {generateKeyPairSync, sign} from "node:crypto";

const source = name => readFileSync(new URL("../v4/" + name, import.meta.url), "utf8");
const stockRow = (name, stock) => [name, "", "", "", stock];
const keys = generateKeyPairSync("ec",{namedCurve:"prime256v1"});
const testPublicKey = JSON.stringify(keys.publicKey.export({format:"jwk"}));
const rkaOrigin = "https://rka-keuangan-statistik.ilhamroni-k.chatgpt.site";

function purchasePanel() {
  let time = 1700000000000;
  let rows = [stockRow("IM3"), stockRow("5GB/2H", 5)];
  let appReady, ack;
  const elements = new Map();
  const settings = new Map();
  const handlers = new Map();
  const storage = new Map();
  function element(id) {
    if (!elements.has(id)) {
      elements.set(id, {value:"", style:{}, classList:{contains:()=>false}, addEventListener:(name, fn)=>{
        handlers.set(id + "/" + name, fn);
      }, replaceChildren(...children){this.children=children;}, select(){}, remove(){}});
    }
    return elements.get(id);
  }
  const context = vm.createContext({
    window:{addEventListener:(name,fn)=>handlers.set("window/"+name,fn)}, URL, crypto, atob, TextEncoder, TextDecoder,
    sessionStorage:{getItem:k=>storage.get(k),setItem:(k,v)=>storage.set(k,v),removeItem:k=>storage.delete(k)},
    Date:class extends Date { static now(){return time;} },
    document:{getElementById:element,createElement:()=>element(Symbol()),body:{appendChild(){}},execCommand:()=>false},
    setTimeout:()=>1, setInterval:()=>1,
    Excel:{run:fn=>fn({workbook:{worksheets:{load(){},items:[
      {id:"older",position:1}, {id:"latest",name:"Shift 1",position:0,getRange(address){
        assert.equal(address,"A5:E75");
        return {values:rows,load(){}};
      }},
    ]}},sync:async()=>{}})},
    Office:{HostType:{Excel:"excel"},onReady:fn=>{appReady=fn;}},
    verifyAdminPin:async pin=>{if(pin!=="test-pin")throw new Error("PIN admin salah.");},
    getSetting:key=>settings.get(key),
    setSetting:(key,value)=>settings.set(key,value),
    saveSettings:async()=>{},
  });
  vm.runInContext(source("rka-purchase-gate.js").replace(/const RKA_RECEIPT_KEY = [^;]+;/,
    "const RKA_RECEIPT_KEY = " + testPublicKey + ";"), context);
  appReady({host:"excel"});
  const click = id => handlers.get(id + "/click")();
  const open = () => new URL(element("rkaOpenPurchase").href);
  function makeReceipt(changes={}) {
    const request=open();
    assert.equal(request.origin,rkaOrigin);
    assert.equal(request.pathname,"/hitungan-belanja");
    const items = JSON.parse(request.searchParams.get("stok")).map(([key,stock])=>({key,stock,qty:12}));
    const data = {kind:"receipt",nonce:request.searchParams.get("excel"),at:time,items,...changes};
    const body = Buffer.from(JSON.stringify(data)).toString("base64url");
    const signature = sign("sha256",Buffer.from(body),{key:keys.privateKey,dsaEncoding:"ieee-p1363"}).toString("base64url");
    return body+"."+signature;
  }
  return {
    context,element,click,settings, setRows:newRows=>{rows=newRows;},
    advance:ms=>{time+=ms;}, open, makeReceipt,
    apply:code=>{element("rkaReceiptCode").value=code;return click("rkaReceiptApply");},
    receive:(receipt,origin=rkaOrigin)=>handlers.get("window/message")({
      origin,data:{type:"rka-copy-receipt",receipt},source:{postMessage(msg){ack=msg;}},
    }),
    ack:()=>ack,
  };
}

test("blank closing stock counts as zero and uses an RKA target even when its last stock is unknown", async () => {
  const panel = purchasePanel();
  panel.setRows([stockRow("AXIS"),stockRow("5GB/5H",""),stockRow("5,5GB/3H","x"),
    stockRow("8,5GB/3H",12),stockRow("8.5 GB/3H",12)]);
  await panel.click("menuEmployeeBtn");
  const text = panel.element("rkaPurchaseRows").children.map(row => row.textContent).join("\n");
  assert.match(text,/Stok 0 pcs · Wajib belanja.*Sel stok kosong dihitung 0 · Shift 1!E6/);
  assert.match(text,/Stok akhir belum berupa angka bulat ≥ 0 · Shift 1!E7/);
  assert.match(text,/Nama paket ganda · Shift 1!E8, E9/);
  await assert.rejects(panel.context.window.preflightRkaPurchaseClearance("Shift 2"),/10 detik/);
  assert.deepEqual(JSON.parse(panel.open().searchParams.get("stok")),[["AXIS/5GB/5H",0]]);
  await panel.apply(panel.makeReceipt());
  assert.match(panel.element("rkaPurchaseRows").children[1].textContent,/Wajib belanja 12 pcs/);
  panel.advance(10000);
  await panel.context.window.preflightRkaPurchaseClearance("Shift 2");
});

test("a blank cell in a duplicate name still blocks creation if another row has stock", async () => {
  const panel = purchasePanel();
  panel.setRows([stockRow("AXIS"),stockRow("8,5GB/3H",""),stockRow("8.5 GB/3H",12)]);
  await panel.click("menuEmployeeBtn");
  const text = panel.element("rkaPurchaseRows").children[0].textContent;
  assert.match(text,/Nama paket ganda.*Wajib belanja.*E6 0 pcs/);
  await assert.rejects(panel.context.window.preflightRkaPurchaseClearance("Shift 2"),/10 detik/);
});

test("Excel requires a valid receipt for this sheet and stock and accepts pasted fallback", async () => {
  const panel = purchasePanel();
  panel.setRows([stockRow("IM3"),stockRow("5/2H",4)]);
  await panel.click("menuEmployeeBtn");
  const code=panel.makeReceipt();
  await panel.apply("Belanja paket dari daftar biasa");
  assert.match(panel.element("rkaPurchaseStatus").textContent,/Tempel kode konfirmasi/);
  await panel.apply(panel.makeReceipt({nonce:"beda"}));
  assert.match(panel.element("rkaPurchaseStatus").textContent,/berbeda/);
  await panel.apply(panel.makeReceipt({kind:"offer"}));
  assert.match(panel.element("rkaPurchaseStatus").textContent,/kedaluwarsa/);
  panel.setRows([stockRow("IM3"),stockRow("5/2H",2)]);
  await panel.apply(code);
  assert.match(panel.element("rkaPurchaseStatus").textContent,/berbeda/);
  assert.equal(panel.element("createButton").disabled,true);
  const newCode=panel.makeReceipt();
  panel.advance(10000);
  await panel.apply(newCode);
  await panel.context.window.preflightRkaPurchaseClearance("Shift 2");
});

test("4 pcs gates creation until 10 seconds after the signed website confirmation; 5 pcs is clear", async () => {
  const panel = purchasePanel();
  const {preflightRkaPurchaseClearance:preflight,requireRkaPurchaseClearance:consume} = panel.context.window;
  await panel.click("menuEmployeeBtn");
  assert.equal(panel.element("rkaPurchaseGate").hidden,true);
  await preflight("Shift 2");
  panel.setRows([stockRow("IM3"),stockRow("5/2H",4)]);
  await assert.rejects(preflight("Shift 2"),/10 detik/);
  assert.match(panel.element("rkaPurchaseRows").children[0].textContent,/4 pcs.*Wajib belanja/);
  assert.equal(panel.element("createButton").disabled,true);
  const code=panel.makeReceipt();
  await panel.receive(code,"https://app.example");
  await assert.rejects(preflight("Shift 2"),/10 detik/);
  await panel.receive(code);
  assert.equal(panel.ack()?.type,"rka-copy-accepted");
  panel.advance(9999);
  await assert.rejects(preflight("Shift 2"),/10 detik/);
  panel.advance(1);
  await consume("Shift 2");
  await assert.rejects(preflight("Shift 3"),/10 detik/);
});

test("admin permission checks the PIN, binds to current stock and is recorded once", async () => {
  const panel = purchasePanel();
  const {preflightRkaPurchaseClearance:preflight,requireRkaPurchaseClearance:consume} = panel.context.window;
  panel.setRows([stockRow("SMARTFREEN"),stockRow("UNLI 1GB/7H",0)]);
  panel.element("sheetName").value="Shift 2";
  panel.element("rkaAdminReason").value="Agen kosong";
  panel.element("rkaAdminPin").value="incorrect";
  await panel.click("rkaApprovePurchase");
  assert.equal(panel.element("rkaAdminPin").value,"");
  await assert.rejects(preflight("Shift 2"),/Izin Admin/);
  panel.element("rkaAdminPin").value="test-pin";
  await panel.click("rkaApprovePurchase");
  await assert.rejects(preflight("Lainnya"),/Izin Admin/);
  panel.setRows([stockRow("SMARTFREN"),stockRow("UNLI 1GB/7H",1)]);
  await assert.rejects(preflight("Shift 2"),/Izin Admin/);
  panel.element("rkaAdminPin").value="test-pin";
  panel.element("rkaAdminReason").value="Agen kosong";
  await panel.click("rkaApprovePurchase");
  await consume("Shift 2");
  const audit = panel.settings.get("hitunganV4.rkaPurchaseOverrides");
  assert.equal(audit.length,1);
  assert.equal(audit[0].reason,"Agen kosong");
  assert.equal(audit[0].packages[0].stock,1);
  assert.doesNotMatch(JSON.stringify(audit),/test-pin/);
  await assert.rejects(preflight("Shift 2"),/Izin Admin/);
});

function idleTimer() {
  const start=1700000000000;
  let now=start, lastStatus, locked=false;
  const settings=new Map([
    ["hitunganV4.shiftWorkSheetId","shift"],
    ["hitunganV4.shiftWorkSheetName","Shift 1"],
    ["hitunganV4.shiftWorkUntil",start + 150 * 60000],
    ["hitunganV4.shiftLastActivityAt",start],
  ]);
  const handlers=new Map();
  const event = name => ({add(fn){handlers.set(name,fn);return {}; }});
  const sheet={name:"Shift 1",load(){},protection:{protected:false},
    onSelectionChanged:event("selection"),onChanged:event("change")};
  const context=vm.createContext({
    Date:class extends Date { static now(){return now;} },setTimeout:()=>1,clearTimeout(){},
    Office:{onReady(){},context:{document:{settings:{remove:key=>settings.delete(key)}}}},
    document:{getElementById:()=>null},
    getSetting:key=>settings.get(key),setSetting:(key,value)=>settings.set(key,value),saveSettings:async()=>{},
    setSecurityStatus:message=>{lastStatus=message;},requireSecret:()=>"test-secret",
    Excel:{run:fn=>fn({workbook:{worksheets:{getItem:()=>sheet},protection:{load(){},protected:true}},sync:async()=>{}})},
    fullLock:()=>{locked=true;},hbAssertFullLock:async()=>assert.ok(locked),
  });
  vm.runInContext(source("auto-lock.js"),context);
  return {start,settings,handlers,context,advance:ms=>{now+=ms;},locked:()=>locked,status:()=>lastStatus};
}

test("two hours idle invokes verified Full Lock, even after the timer is restored", async () => {
  const timer=idleTimer();
  timer.advance(120 * 60000);
  await timer.context.restoreShiftWorkWindow();
  assert.equal(timer.locked(),true);
  assert.match(timer.status(),/2 jam tanpa aktivitas/);
  assert.equal(timer.settings.has("hitunganV4.shiftWorkSheetId"),false);
});

test("worksheet activity extends idle time while preserving the 2.5-hour shift limit", async () => {
  const timer=idleTimer();
  await timer.context.restoreShiftWorkWindow();
  timer.advance(25 * 60000);
  timer.handlers.get("change")({changeType:"RangeEdited"});
  assert.equal(timer.context.shiftWorkDeadline(),timer.start + 145 * 60000);
  assert.equal(timer.settings.get("hitunganV4.shiftLastActivityAt"),timer.start + 25 * 60000);
  timer.advance(15 * 60000);
  timer.handlers.get("selection")();
  assert.equal(timer.context.shiftWorkDeadline(),timer.start + 150 * 60000);
  timer.advance(109 * 60000);
  await timer.context.expireShiftWorkWindow();
  assert.equal(timer.locked(),false);
  timer.advance(60000);
  await timer.context.expireShiftWorkWindow();
  assert.equal(timer.locked(),true);
  assert.match(timer.status(),/batas shift 2,5 jam/);
});
