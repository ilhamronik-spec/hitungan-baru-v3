/* Baseline: 61 cigarette variants, 1 Aug–3 Dec 2026 (125 days); package target 5+1 from verified 1–27 Nov 2026 analysis. */
const HB_RESTOCK_CIG_TARGETS = {"hasta":57,"sempurnab":11,"slava":71,"lm":7,"suryakecil":14,"rastabluberi":0,"harummanis":5,"novem":17,"djisamsohitam":2,"suryabesar":13,"aspro":0,"a.o":1,"savero":3,"sempurnak":2,"rasta":4,"tunggal":1,"titan":11,"konser":0,"sempurnaakretek":1,"sempurnaa2+":0,"wezz":3,"twizz":0,"evo":4,"luffman":10,"clasmid":7,"sempurnaprima":3,"sempurnahijau":0,"duff":0,"abs":3,"dijamsukretek234":1,"malborokecil":4,"essedoublechange":3,"chiff":0,"l.aice":0,"malborobesar":10,"novemmanggo":3,"laboldhitam":1,"essemerah":0,"gudanggarammerah":0,"sempurnazetta":0,"twizzbiru":0,"kinggaret":0,"titanbiru":27,"honeypop":0,"slavaklik":10,"rastamangga":0,"aspro12":1,"asprobold":0,"sempurna89edition":0,"sempurnamin":1,"malboro16":1,"sempurnaprimakertas":0,"malborovista":0,"sempurnaevolution":0,"oris":2,"marlong":42,"essegicarpurple":0,"sempurnatropizal":0,"sempurnaroyal":0,"slavasemangka":11,"slavaiceblast":0};
const HB_RESTOCK_PACKAGE_TARGETS = {"AXIS/6GB/1H":22,"AXIS/5GB/2H":17,"AXIS/5GB/5H":28,"AXIS/5.5GB/3H":0,"AXIS/6GB/5H":8,"AXIS/8.5GB/3H":35,"AXIS/16GB/5H":5,"AXIS/12.5/3H":9,"AXIS/10GB/7H":5,"AXIS/24GB/5H":2,"AXIS/5GB/15H":2,"AXIS/11GB/7H":0,"AXIS/24GB/15H":0,"SMARTFREN/1GB/3H":9,"SMARTFREN/2GB/3H":0,"SMARTFREN/3GB/5H":6,"SMARTFREN/4GB/7H":2,"SMARTFREN/4GB/14H":3,"SMARTFREN/4GB/3H":10,"SMARTFREN/UNLI1GB/7H":32,"SMARTFREN/UNLI2GB/7H":17,"SMARTFREN/UNLI3GB/7H":0,"SMARTFREN/UNLI700MB/28H":2,"SMARTFREN/UNLI2GB/28H":3,"TELKOMSEL/1.5GB/3H":3,"TELKOMSEL/6GB/2H":15,"TELKOMSEL/2GB/3H":0,"TELKOMSEL/2GB/5H":0,"TELKOMSEL/7GB/3H":4,"TELKOMSEL/7GB/5H":75,"TELKOMSEL/9GB/5H":2,"TELKOMSEL/9GB/7H":12,"TELKOMSEL/4GB/5H":0,"IM3/1.5GB/1H":4,"IM3/5/2H":9,"IM3/2.5GB/5H":3,"IM3/3.5GB/5H":2,"IM3/5GB/5H":4,"IM3/7GB/7H":9,"IM3/3GB/30H":0,"IM3/7GB/30H":0,"TRI/6GB/2H":9,"TRI/5GB1HRI":4,"TRI/4GB/3H":14,"TRI/12GB/7H":16,"TRI/3GB/30H":null,"XL/2.5GB":2,"XL/3.5GB":0,"XL/5.5GB":0,"XL/9GB":0,"PERDANA/TELS0":0,"PERDANA/TELS4":3,"PERDANA/AXIS0":0,"PERDANA/AXIS3GB":2,"PERDANA/IM33GB":0,"PERDANA/TRI3GB":0,"PERDANA/XL1GB":0,"PERDANA/SMARTFREN12GB":0,"PERDANA/SMARTFREN3GB":2};
const HB_RESTOCK_ZERO_SEED = {};
/* Pure policy + read-only catalog. No worksheet write; stock formulas are authoritative. */
(() => {
  "use strict";
  const PRIORITY = new Set(["slava","hasta","marlong","titanbiru","novem","suryakecil"]);
  const OP = new Set(["AXIS","SMARTFREN","TELKOMSEL","IM3","TRI","XL","PERDANA"]);
  const MONTHS = ["januari","februari","maret","april","mei","juni","juli","agustus","september","oktober","november","desember"];
  const count = n => typeof n === "number" && Number.isSafeInteger(n) && n >= 0;
  const blank = n => n === "" || n === null || n === undefined;
  const stock = n => count(n) ? n : blank(n) ? 0 : null;
  const cigKey = n => String(n ?? "").normalize("NFKC").toLowerCase().replace(/\s+/g,"");
  const norm = n => String(n ?? "").normalize("NFKC").toUpperCase().replace(/SMARTFRE+N/g,"SMARTFREN").replace(/\s+/g,"").replace(/,/g,".");
  function pkgKey(op,name) {
    const category=norm(op),raw=norm(name);
    const variant=raw.startsWith(category+"/") ? raw.slice(category.length+1) : raw;
    return category+"/"+(category==="IM3"&&variant==="5GB/2H"?"5/2H":variant);
  }
  function packages(grid) {
    let op="";
    const rows=[];
    for(const [i,v] of grid.entries()){
      const name=String(v[0]??"").trim(), label=norm(name);
      if(OP.has(label)){op=label;continue;}
      if(!op||!name)continue;
      const key=pkgKey(op,name);
      rows.push({group:"package",row:i+5,name,operator:op,key,label:op+" "+name,stock:stock(v[4]),blank:blank(v[4]),v});
    }
    return rows;
  }
  function cigarettes(grid) {
    return grid.flatMap((v,i)=>{
      const name=String(v[0]??"").trim();if(!name)return [];
      const key=cigKey(name),display=stock(v[6]),warehouse=stock(v[13]);
      return [{group:"cigarette",row:i+178,key,name,label:name,display,warehouse,warehouseBlank:blank(v[13]),displayBlank:blank(v[6]),
        stock:display===null||warehouse===null?null:display+warehouse,v}];
    });
  }
  function cigRequired(rows) {
    return [...PRIORITY].flatMap(key=>{
      const matches=rows.filter(r=>r.key===key);
      if(matches.length!==1)return [{key,name:key,stock:null,required:true,readings:[],error:matches.length?"Nama ganda":"Nama prioritas tidak ditemukan"}];
      const r=matches[0];
      if(r.warehouse===null||r.warehouseBlank)return [{...r,name:r.label,stock:null,required:true,readings:[{cell:"N"+r.row}],error:"Stok gudang belum valid"}];
      return r.warehouse<10?[{...r,name:r.label,stock:r.warehouse,required:true,readings:[{cell:"N"+r.row}]}]:[];
    });
  }
  function isoDate(name, reference=new Date()){
    // Never silently treat a shift with an unrecognized name as a calendar day.
    const m=String(name??"").trim().toLowerCase().match(/^(\d{1,2})\s*([a-z]+)(?:\s+(20\d\d))?(?:\s*(siang|malam|pagi))?$/);
    if(!m)return null;
    let month=MONTHS.indexOf(m[2])+1,day=Number(m[1]);
    // Some old tabs omit whitespace before the shift suffix.
    if(!month){const base=m[2].replace(/(siang|malam|pagi)$/,"");month=MONTHS.indexOf(base)+1;}
    if(!month)return null;
    const parts=new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Jakarta",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(reference);
    const get=t=>Number(parts.find(x=>x.type===t)?.value);
    const y=m[3]?Number(m[3]):get("year")-(month>get("month")?1:0);
    const date=new Date(Date.UTC(y,month-1,day));
    if(date.getUTCMonth()!==month-1||date.getUTCDate()!==day)return null;
    return date.toISOString().slice(0,10);
  }
  function daysBefore(date,n) {
    const d=new Date(date+"T00:00:00Z");d.setUTCDate(d.getUTCDate()-n);return d.toISOString().slice(0,10);
  }
  function zeroProof(rows){
    // Blank cells are not evidence of zero stock; sales/purchases/transfer must also be explicit zero.
    return [...new Set(rows.filter(r=>r.v[6]===0&&r.v[13]===0&&r.v[7]===0&&r.v[14]===0&&r.v[11]===0).map(r=>r.key))]
      .filter(key=>rows.filter(r=>r.key===key).length===1).sort();
  }
  function inactive(key,history,anchor,current){
    if(PRIORITY.has(key)||!anchor||!current||current.displayBlank||current.warehouseBlank||current.display!==0||current.warehouse!==0||
       current.v[7]!==0||current.v[14]!==0||current.v[11]!==0)return false;
    for(let n=1;n<=30;n++){
      const day=daysBefore(anchor,n);
      if(!Array.isArray(history[day])||!history[day].includes(key))return false;
    }
    return true;
  }
  function ceil10(n){return n>0?Math.ceil(n/10)*10:0;}
  function target(group,key,manual){
    const custom=manual?.[group+":"+key];
    if(count(custom))return custom;
    if(group==="cigarette")return Object.prototype.hasOwnProperty.call(HB_RESTOCK_CIG_TARGETS,key)?HB_RESTOCK_CIG_TARGETS[key]:null;
    return Object.prototype.hasOwnProperty.call(HB_RESTOCK_PACKAGE_TARGETS,key)?HB_RESTOCK_PACKAGE_TARGETS[key]:null;
  }
  function plan(group,rows,required,history,anchor,manual={}){
    const mandatory=new Set(required.map(r=>r.key)),items=[],unknown=[],excluded=[];
    const unique=new Map();
    for(const r of rows){if(!unique.has(r.key))unique.set(r.key,[]);unique.get(r.key).push(r);}
    for(const [key,matches] of unique){
      if(matches.length!==1){unknown.push({name:matches[0].label,reason:"Nama ganda — periksa"});continue;}
      const r=matches[0],forced=mandatory.has(key);
      if(group==="package"&&key==="AXIS/5.5GB/3H"){excluded.push(r.label);continue;}
      if(group==="cigarette"&&inactive(key,history,anchor,r)){excluded.push(r.label);continue;}
      const need=target(group,key,manual);
      if(group==="package"&&r.blank&&!forced){unknown.push({name:r.label,reason:"Stok akhir belum terisi"});continue;}
      if(r.stock===null){unknown.push({name:r.label,reason:"Stok tidak valid"});continue;}
      if(need===null&&!forced){unknown.push({name:r.label,reason:"Target belum ada; isi manual"});continue;}
      let qty=group==="cigarette"?ceil10(Math.max(0,(need??0)-r.stock)):Math.max(0,(need??0)-r.stock);
      if(forced)qty=Math.max(group==="cigarette"?10:1,qty);
      if(qty>0)items.push({...r,need,qty,forced});
    }
    return {items,unknown,excluded,complete:required.every(r=>count(r.stock)&&items.some(x=>x.key===r.key&&x.qty>0))};
  }
  function copyText(group,items){return (group==="cigarette"?"BELANJA ROKOK":"BELANJA PAKET")+"\n"+items.map(r=>r.label+" : "+r.qty+" pcs").join("\n");}
  const zeroOrBlank=x=>x===0||blank(x);
  // Named, zero-activity row only; never separators/headers or protected priority keys.
  function reusable(r,watched){
    if(r.group==="cigarette")return !PRIORITY.has(r.key)&&[5,6,7,8,9,10,11,12,13,14].every(i=>zeroOrBlank(r.v[i]));
    return !watched.has(r.key)&&[3,4,5].every(i=>zeroOrBlank(r.v[i]));
  }
  function safeName(raw){const str=String(raw??"").trim().replace(/\s+/g," ");if(!str||str.length>65||/^[=+\-@]/.test(str)||/[\x00-\x1f]/.test(raw))throw new Error("Nama produk tidak valid.");return str;}
  const api={PRIORITY,OP,count,blank,stock,cigKey,pkgKey,packages,cigarettes,cigRequired,isoDate,daysBefore,zeroProof,inactive,target,plan,copyText,reusable,safeName,seed:HB_RESTOCK_ZERO_SEED};
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  if(typeof window!=="undefined")window.HbRestockPolicy=api;
})();
