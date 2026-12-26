"use strict";
/* V6.4.22 — transactional opening inputs. Only the newly created sheet is
 * written. Source sheet is read-only. Do not change formulas or old records. */
(function(){
const BUILD="6.4.28", KEY="hitunganV4.openingTransactionPendingV1", HISTORY="hitunganV4.openingTransactionHistoryV1", BUDGET="hitunganV4.openingBudgetsV1";
const EMPLOYEES=["SFA","PATHUR","FTRY","EGI","ABG","IBU"];
// Former employees retain their own identity and outstanding balances.
const FORMER_EMPLOYEES=["RFDA"];
const CATEGORIES=[
  {id:"transport",name:"Minyak & Transportasi",budget:150000},
  {id:"repair",name:"Perbaikan",budget:250000},
  {id:"clean",name:"Kebersihan",budget:100000},
  {id:"tools",name:"Belanja Alat",budget:200000},
  {id:"charity",name:"Sedekah",budget:800000},
  {id:"utilities",name:"Listrik & WiFi",budget:850000}
];
const RANGES={debts:"A278:B427",ops:"F279:G399",outs:"K7:M14",staff:"K16:M22",payments:"K31:L49",oil:"J279",debtAdjacent:"C278:C427"};
const blank=v=>v===null||v===undefined||v==="";
const norm=v=>blank(v)?"":v;
const eq=(a,b)=>JSON.stringify(a.map(r=>r.map(norm)))===JSON.stringify(b.map(r=>r.map(norm)));
const clone=v=>JSON.parse(JSON.stringify(v));
const clean=v=>String(v??"").trim().replace(/\s+/g," ");
const nname=v=>clean(v).toLocaleUpperCase("id-ID");
// Report-only alias mapping; cell contents and individual payment identities remain unchanged.
const ALIAS=new Map();
const aliasKey=v=>nname(v).replace(/[\s.\-_]+/g,"");
function addAliases(canonical,names){for(const n of names)ALIAS.set(aliasKey(n),canonical);}
addAliases("IBU",["IBU","MAMAK"]);
const titles=["BG","ABG","ABNG","ABANG","BANG","BNG"];
const pathurNames=["PATHUR","PATUR","FATHUR","FATUR","FHTUR","FTHUR","PTHUR","PATHR","FATHR"];
addAliases("PATHUR",[...pathurNames,...titles.flatMap(t=>pathurNames.map(n=>t+n))]);
addAliases("ABG",[...titles,"ILHAM","ILHM","ILHAMM","ILHAm",...titles.flatMap(t=>["ILHAM","ILHM","ILHAMM","HAM"].map(n=>t+n))]);
// Existing ledger descriptions verified in the latest workbook. Map only exact
// descriptions; never apply an unrestricted prefix match to other debtors.
addAliases("ABG",["ABNG BYR HUTANG","ABNG PKAET","ABNG PAKET"]);
const debtName=v=>ALIAS.get(aliasKey(v))||nname(v);
const isFormula=v=>typeof v==="string"&&v.startsWith("=");
const pureText=(v,label)=>{
  const s=clean(v);
  if(!s||s.length>150||/^[=+\-@]/.test(s))throw Error(label+" wajib teks yang valid (maks. 150 karakter).");
  return s;
};
function amount(v,label,allowZero=false){
  if(blank(v)||String(v).trim()==="")throw Error(label+" belum diisi.");
  if(typeof v!=="number"&&!/^\d+$/.test(String(v).trim()))throw Error(label+" harus rupiah bulat tanpa tanda.");
  const n=Number(v);
  if(!Number.isSafeInteger(n)||n<0||(!allowZero&&n===0))throw Error(label+" harus "+(allowZero?"0 atau positif.":"lebih dari 0."));
  return n;
}
const rupiah=n=>"Rp"+Number(n).toLocaleString("id-ID");
const moneyValid=v=>typeof v==="number"&&Number.isFinite(v);
const positive=v=>moneyValid(v)&&v>0;
function assertGrid(grid,rows,cols,label){
  if(!Array.isArray(grid)||grid.length!==rows||grid.some(r=>!Array.isArray(r)||r.length!==cols))
    throw Error("Data "+label+" belum terbaca lengkap.");
}
const MONTHS=["januari","februari","maret","april","mei","juni","juli","agustus","september","oktober","november","desember"];
function period(name,now=new Date()){
  const s=clean(name).toLowerCase();
  const m=s.match(/^(\d{1,2})\s*(januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember)(?:\s*(20\d{2}))?(?:\s*(?:siang|malam|pagi|sore))?(?:\s*(20\d{2}))?$/);
  if(!m) return null;
  const month=MONTHS.indexOf(m[2])+1;
  const d=Number(m[1]);
  const current=Object.fromEntries(new Intl.DateTimeFormat("en-GB",{timeZone:"Asia/Jakarta",year:"numeric",month:"numeric"}).formatToParts(now).map(x=>[x.type,x.value]));
  let year=Number(m[3]||m[4]||current.year);
  if(!m[3]&&!m[4]){const delta=month-Number(current.month);if(delta>6)year--;if(delta< -6)year++;}
  if(d<1||d>new Date(Date.UTC(year,month,0)).getUTCDate())return null;
  return year+"-"+String(month).padStart(2,"0");
}
function tagged(periodKey,id,detail){
  const cat=CATEGORIES.find(x=>x.id===id);
  if(!cat||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(periodKey))throw Error("Kategori atau bulan operasional tidak valid.");
  return "["+periodKey+"] "+cat.name+" - "+detail;
}
function parseTag(text){
  const m=String(text??"").match(/^\[(20\d{2}-(?:0[1-9]|1[0-2]))\] (.+?) - (.+)$/);
  if(!m)return null;
  const cat=CATEGORIES.find(x=>x.name===m[2]);return cat?{period:m[1],id:cat.id,detail:m[3]}:null;
}
function budgetValues(raw,key){
  const result={};
  for(const c of CATEGORIES){
    const n=raw?.[key]?.[c.id];
    result[c.id]=Number.isSafeInteger(n)&&n>=0?n:c.budget;
  }
  return result;
}
function budgetSummary(ops,key,budgets,added=[]){
  const used=Object.fromEntries(CATEGORIES.map(c=>[c.id,0]));
  const proposed={...used};let legacy=0,otherMonths=0;
  for(const [label,value] of ops){
    if(blank(label)&&blank(value))continue;
    const t=parseTag(label);
    if(!t){if(moneyValid(value))legacy+=value;continue;}
    if(!moneyValid(value)||value<0)throw Error("Operasional berkategori memiliki nominal tidak valid: "+label);
    if(t.period===key)used[t.id]+=value;else otherMonths+=value;
  }
  for(const item of added){
    if(!Object.hasOwn(proposed,item.category))throw Error("Kategori operasional wajib dipilih.");
    proposed[item.category]+=item.amount;
  }
  const rows=CATEGORIES.map(c=>({...c,budget:budgets[c.id],used:used[c.id],newAmount:proposed[c.id],after:used[c.id]+proposed[c.id],remaining:budgets[c.id]-used[c.id]-proposed[c.id]}));
  return {rows,legacy,otherMonths,exceeded:rows.filter(r=>r.newAmount>0&&r.after>r.budget)};
}
function emptyPair(list){return list.findIndex(row=>row.every(blank));}
function appendPair(list,pair,label){
  const i=emptyPair(list);if(i<0)throw Error("Tabel "+label+" penuh. Hubungi Admin. Tidak ada sheet baru dibuat.");
  list[i]=pair;return i;
}
function debtRows(grid){
  return grid.flatMap((r,i)=>positive(r[1])&&!blank(r[0])?[{row:278+i,name:String(r[0]),amount:r[1]}]:[]);
}
// Search individual receivables, never aggregate/deduplicate matching names.
// Numeric search accepts Excel/WA style amounts, e.g. 15.000 or 15000.
function searchDebtRows(rows,query){
  const terms=clean(query).toLocaleLowerCase("id-ID").split(/\s+/).filter(t=>t&&t!=="rp");
  if(!terms.length)return rows.slice();
  return rows.filter(item=>terms.every(term=>{
    if(/^#\d+$/.test(term))return String(item.row)===term.slice(1);
    const money=term.replace(/^rp\.?/,"").replace(/[.,]/g,"");
    if(/^\d+$/.test(money))return String(item.amount).includes(money);
    return clean(item.name).toLocaleLowerCase("id-ID").includes(term);
  }));
}
function debtReport(grid,staff=[],monthly=null){
  const active=new Set([...EMPLOYEES,...staff.map(r=>r?.[0]).filter(v=>!blank(v)),...(monthly?.names||[])].map(debtName));
  const former=new Set(FORMER_EMPLOYEES.map(debtName));
  for(const key of former)active.delete(key);
  const map=new Map();let net=0,positiveTotal=0,negativeTotal=0,unmatched=0,unmatchedPositive=0,unmatchedNegative=0;
  grid.forEach(([name,value],i)=>{
    if(!moneyValid(value))return;
    net+=value;if(value<0)negativeTotal+=value;
    if(value>0)positiveTotal+=value;
    if(!clean(name)){unmatched+=value;if(value>0)unmatchedPositive+=value;else if(value<0)unmatchedNegative+=value;return;}
    if(value===0)return;
    const key=debtName(name),employee=active.has(key)||former.has(key);
    const row=map.get(key)||{key,name:ALIAS.has(aliasKey(name))?key:clean(name),total:0,positive:0,negative:0,items:[],category:employee?"employee":"public",former:former.has(key)};
    row.total+=value;if(value>0)row.positive+=value;else row.negative+=value;
    row.items.push({row:278+i,name:String(name),amount:value});map.set(key,row);
  });
  if(monthly)for(const entry of monthly.people){
    const p=map.get(entry.key)||{key:entry.key,name:entry.key,total:0,positive:0,negative:0,items:[],category:"employee",former:former.has(entry.key)};
    p.monthly=entry;map.set(entry.key,p);
  }
  // Display every current and former employee even if both sources are empty.
  if(monthly)for(const key of new Set([...active,...former])){
    if(!map.has(key))map.set(key,{key,name:key,total:0,positive:0,negative:0,items:[],category:"employee",former:former.has(key)});
  }
  const people=[...map.values()].sort((a,b)=>b.total-a.total||a.name.localeCompare(b.name,"id"));
  const group=category=>{
    const entries=people.filter(p=>p.category===category);
    return {people:entries,net:entries.reduce((sum,p)=>sum+p.total,0),positiveTotal:entries.reduce((sum,p)=>sum+p.positive,0),negativeTotal:entries.reduce((sum,p)=>sum+p.negative,0)};
  };
  return {net,positiveTotal,negativeTotal,unmatched,unmatchedPositive,unmatchedNegative,people,employee:group("employee"),public:group("public")};
}
// Monthly daily debt record uses M16:M22 from each distinct shift. These amounts
// describe new debt recorded during the month; do not add them to the current ledger.
const isoShift=(name,now)=>{
  const month=period(name,now);if(!month)return null;
  const day=Number(clean(name).match(/^\d{1,2}/)?.[0]);
  const shift=clean(name).toLowerCase().match(/(siang|malam|pagi|sore)(?:\s*20\d{2})?$/)?.[1]||"harian";
  return {date:month+"-"+String(day).padStart(2,"0"),day,shift};
};
function priorDate(date){const d=new Date(date+"T00:00:00Z");d.setUTCDate(d.getUTCDate()-1);return d.toISOString().slice(0,10);}
function monthlyStaffSheets(items,month,now=new Date(),includePrev=false,throughDate=null){
  const first=month+"-01",start=includePrev?priorDate(first):first,byDay=new Map(),issues=[],corrections=[];
  const positioned=items.every(x=>Number.isFinite(x.position));
  const ordered=(positioned?[...items].sort((a,b)=>a.position-b.position):items).map(item=>({item,parsed:isoShift(item.name,now)}));
  for(let i=0;i<ordered.length;i++){
    const {item,parsed}=ordered[i];if(!parsed)continue;
    let effective=parsed.date;
    // A wrong month in a siang/malam label can be resolved only with both
    // immediate chronological anchors and the counterpart shift on the same day.
    // Example: 3 Des malam > 3 Nov siang > 2 Des malam. Never rename the tab.
    if(positioned&&i>0&&i+1<ordered.length){
      const prev=ordered[i-1].parsed,next=ordered[i+1].parsed;
      if(prev&&next&&prev.date>=next.date&&(parsed.date>prev.date||parsed.date<next.date)){
        const samePrev=parsed.shift==="siang"&&prev.shift==="malam"&&prev.day===parsed.day&&priorDate(prev.date)===next.date;
        const sameNext=parsed.shift==="malam"&&next.shift==="siang"&&next.day===parsed.day&&priorDate(prev.date)===next.date;
        const inferred=samePrev?prev.date:sameNext?next.date:null;
        if(inferred&&inferred>=start&&inferred.slice(0,7)===month){
          effective=inferred;corrections.push(item.name+" → "+effective+" "+parsed.shift+" (urutan sheet)");
        }
      }
    }
    if(effective<start||effective>=(month+"-32")||(throughDate&&effective>throughDate))continue;
    const arr=byDay.get(effective)||[];
    arr.push({...item,day:parsed.day,date:effective,shift:parsed.shift,originalDate:parsed.date});byDay.set(effective,arr);
  }
  const selected=[];
  for(const [date,rows] of byDay){
    const shifts=rows.map(r=>r.shift);
    if(new Set(shifts).size!==shifts.length||(shifts.length>1&&shifts.includes("harian"))){
      issues.push(date+": sheet harian/shift ganda, tidak dijumlahkan.");continue;
    }
    selected.push(...rows);
  }
  const shiftOrder={pagi:0,siang:1,sore:2,malam:3,harian:0};
  selected.sort((a,b)=>a.date.localeCompare(b.date)||(shiftOrder[a.shift]??0)-(shiftOrder[b.shift]??0)||a.name.localeCompare(b.name,"id"));
  const days=new Set(selected.map(r=>r.date)),through=throughDate||selected.at(-1)?.date||null;
  if(through&&through>=start){
    const missing=[];for(let d=new Date(start+"T00:00:00Z");d.toISOString().slice(0,10)<=through;d.setUTCDate(d.getUTCDate()+1)){
      const day=d.toISOString().slice(0,10);if(!days.has(day))missing.push(day);
    }
    if(missing.length)issues.push("Tanggal tanpa sheet tervalidasi: "+missing.join(", "));
  }
  return {selected,issues,corrections,days:days.size,start,through};
}
function monthlyStaffReport(records,coverage,month){
  const entries=new Map(),names=new Set(),issues=[...coverage.issues];let total=0,positiveTotal=0,negativeTotal=0;
  for(const {item,grid} of records){
    if(!Array.isArray(grid)||grid.length!==7||grid.some(r=>!Array.isArray(r)||r.length!==3)){issues.push(item.name+": K16:M22 belum lengkap.");continue;}
    const seen=new Set(),duplicates=new Set();
    for(const [name] of grid){if(!clean(name))continue;const key=debtName(name);if(seen.has(key))duplicates.add(key);seen.add(key);}
    for(let i=0;i<grid.length;i++){
      const [name,,value]=grid[i];
      if(!clean(name)){if(!blank(value)&&value!==0)issues.push(item.name+"!M"+(16+i)+": nominal tanpa nama.");continue;}
      const key=debtName(name);names.add(key);
      if(duplicates.has(key)){issues.push(item.name+"!K"+(16+i)+": nama ganda, tidak dijumlahkan.");continue;}
      if(!blank(value)&&!moneyValid(value)){issues.push(item.name+"!M"+(16+i)+": nominal tidak valid.");continue;}
      const n=blank(value)?0:value;
      const entry=entries.get(key)||{key,total:0,positive:0,negative:0,items:[],days:[]};
      entry.total+=n;total+=n;
      if(n>0){entry.positive+=n;positiveTotal+=n;}else if(n<0){entry.negative+=n;negativeTotal+=n;}
      const day=item.date||isoShift(item.name,new Date())?.date;
      const detail={sheet:item.name,date:day,shift:item.shift||"harian",row:16+i,name:clean(name),amount:n};
      if(n!==0)entry.items.push(detail);
      let daily=entry.days.find(d=>d.date===day);
      if(!daily){daily={date:day,total:0,shifts:[]};entry.days.push(daily);}
      daily.total+=n;daily.shifts.push(detail);entries.set(key,entry);
    }
  }
  return {month,start:coverage.start,through:coverage.through,people:[...entries.values()].sort((a,b)=>b.total-a.total||a.key.localeCompare(b.key,"id")),names:[...names],total,positiveTotal,negativeTotal,issues,corrections:coverage.corrections||[],days:coverage.days,sheets:records.length};
}
// Confirmed exceptions: ABG/Ilham, IBU and PATHUR show outstanding from A:B.
// All other staff show accumulated daily loans from K:M. Never sum both bases
// for one person. This mixed management recap is not the workbook A:B total.
const LEDGER_STAFF=new Set(["ABG","IBU","PATHUR"]);
function staffPrimaryReport(group,monthly){
  const people=group.people.map(p=>{
    const ledger=LEDGER_STAFF.has(p.key);
    const primary=ledger?p.total:monthly&&p.monthly?p.monthly.total:null;
    return {...p,primary,primarySource:ledger?"ledger":"daily"};
  }).sort((a,b)=>(b.primary??-Infinity)-(a.primary??-Infinity)||a.name.localeCompare(b.name,"id"));
  const daily=people.filter(p=>p.primarySource==="daily"),ledger=people.filter(p=>p.primarySource==="ledger");
  const dailyTotal=monthly?daily.reduce((sum,p)=>sum+(p.primary??0),0):null;
  const ledgerTotal=ledger.reduce((sum,p)=>sum+p.primary,0);
  return {people,dailyTotal,ledgerTotal,total:dailyTotal===null?null:dailyTotal+ledgerTotal,partial:!monthly||!!monthly.issues.length};
}
function egiCheck(monthly,sourceDate){
  if(!monthly||monthly.start!=="2026-11-30"||sourceDate!=="2026-12-25")return null;
  const egi=monthly.people.find(p=>p.key==="EGI");if(!egi)return null;
  return {actual:egi.total,expected:1183000,difference:egi.total-1183000,complete:!monthly.issues.length};
}
function preparePlan(source,draft,target,person,rawBudget,now=new Date()){
  if(!clean(person))throw Error("Nama pemegang shift wajib dipilih.");
  if(!clean(target))throw Error("Nama sheet baru wajib diisi.");
  const oil=amount(draft.oil,"Belanja minyak",true);
  assertGrid(source.debts,150,2,"piutang A278:B427");assertGrid(source.ops,121,2,"operasional F279:G399");
  assertGrid(source.staff,7,3,"nama karyawan K16:M22");
  const outsiders=(draft.outsiders||[]).filter(x=>!blank(x.name)||!blank(x.amount)).map(x=>({name:pureText(x.name,"Nama hutang orang lain"),amount:amount(x.amount,"Nominal hutang orang lain")}));
  if(outsiders.length>8)throw Error("Hutang orang lain maksimal 8 transaksi (K7:M14).");
  const employees=EMPLOYEES.flatMap((name,i)=>{
    const v=draft.employees?.[i];if(blank(v)||String(v).trim()==="")return [];
    const n=amount(v,"Hutang "+name,true);if(!n)return [];
    if(nname(source.staff[i][0])!==name)throw Error("K"+(16+i)+" harus bernama "+name+". Periksa nama pada sheet terbaru sebelum mengisi hutang karyawan.");
    return [{name:String(source.staff[i][0]),amount:n,index:i}];
  });
  const payments=(draft.payments||[]).filter(x=>!blank(x.row)||!blank(x.amount)).map(x=>{
    const row=Number(x.row),i=row-278,original=source.debts[i];
    if(String(draft.sourceId)!==String(source.id)||!Number.isInteger(row)||!original||!positive(original[1])||
      String(original[0])!==String(x.name)||original[1]!==x.balance)
      throw Error("Piutang terpilih berubah atau berasal dari sheet lain. Muat ulang daftar piutang dan pilih kembali.");
    return {row,name:String(original[0]),amount:amount(x.amount,"Pembayaran "+original[0])};
  });
  if(payments.length>19)throw Error("Pembayaran maksimal 19 transaksi per shift (K31:L49).");
  const ops=(draft.ops||[]).filter(x=>!blank(x.category)||!blank(x.detail)||!blank(x.amount)).map(x=>{
    if(!CATEGORIES.some(c=>c.id===x.category))throw Error("Pilih kategori operasional.");
    return {category:x.category,detail:pureText(x.detail,"Detail operasional"),amount:amount(x.amount,"Nominal operasional")};
  });
  const key=period(target,now);
  if(ops.length&&!key)throw Error("Untuk operasional, nama sheet harus tanggal dan bulan Indonesia (contoh: 26 desember malam).");
  const budget=budgetSummary(source.ops,key,budgetValues(rawBudget,key),ops);
  const debtAfter=clone(source.debts),opAfter=clone(source.ops);
  const totalPaid=new Map();
  for(const p of payments){
    totalPaid.set(p.row,(totalPaid.get(p.row)||0)+p.amount);
    if(totalPaid.get(p.row)>source.debts[p.row-278][1])throw Error("Pembayaran "+p.name+" melebihi sisa piutang di A"+p.row+".");
  }
  let compact=false;
  for(const [row,paid] of totalPaid){
    const i=row-278,v=debtAfter[i][1]-paid;
    if(v===0){debtAfter[i]=["",""];compact=true;}
    else debtAfter[i][1]=v;
  }
  if(compact){
    if(source.debtAdjacent?.some(r=>r.some(v=>!blank(v))))throw Error("Kolom C278:C427 berisi data terkait. Kompaksi piutang dibatalkan agar data tidak bergeser; hubungi Admin.");
    const remaining=debtAfter.filter(r=>!r.every(blank));
    while(remaining.length<150)remaining.push(["",""]);
    debtAfter.splice(0,150,...remaining);
  }
  for(const x of [...outsiders,...employees])appendPair(debtAfter,[x.name,x.amount],"piutang A278:B427");
  for(const x of ops)appendPair(opAfter,[tagged(key,x.category,x.detail),x.amount],"operasional F279:G399");
  const outDaily=Array.from({length:8},(_,i)=>outsiders[i]?[outsiders[i].name,"",outsiders[i].amount]:["","",""]);
  const payDaily=Array.from({length:19},(_,i)=>payments[i]?[payments[i].name,payments[i].amount]:["",""]);
  // Preserve employee names and PJ columns; only their daily M amounts reset.
  const staffDaily=source.staff.map((r,i)=>[r[0],r[1],employees.find(x=>x.index===i)?.amount??""]);
  const changedDebt=!eq(debtAfter,source.debts),changedOps=!eq(opAfter,source.ops);
  if(changedDebt&&source.formulas?.debts?.some(r=>r.some(isFormula)))throw Error("Piutang bawah terdapat rumus; perubahan dihentikan agar rumus tetap utuh.");
  if(changedOps&&source.formulas?.ops?.some(r=>r.some(isFormula)))throw Error("Operasional bawah terdapat rumus; perubahan dihentikan agar rumus tetap utuh.");
  // A no-transaction shift still carries both ledgers without recalculating them.
  const desired={outs:outDaily,staff:staffDaily,payments:payDaily,oil:[[oil]],debts:debtAfter,ops:opAfter};
  return {build:BUILD,sourceId:String(source.id),sourceName:source.name,targetName:String(target),person:clean(person),
    createdAt:Date.now(),period:key,desired,sourceDebts:source.debts,sourceOps:source.ops,
    sourceStaff:source.staff.map(r=>r[0]),ledgerFormula:{debts:Boolean(source.formulas?.debts?.some(r=>r.some(isFormula))),ops:Boolean(source.formulas?.ops?.some(r=>r.some(isFormula)))},budget,summary:{oil,outsiders,employees,payments,ops}};
}
function colLetter(n){let s="";for(n++;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;}
function firstCell(range){const m=range.match(/^([A-Z]+)(\d+)/);return {c:[...m[1]].reduce((v,x)=>v*26+x.charCodeAt(0)-64,0)-1,r:Number(m[2])};}
function changesFor(plan,snapshot){
  const changes=[];
  for(const [key,after] of Object.entries(plan.desired)){
    const before=snapshot.values[key],formulas=snapshot.formulas[key];
    assertGrid(before,after.length,after[0].length,RANGES[key]);
    if((key==="debts"||key==="ops")){
      const source=key==="debts"?plan.sourceDebts:plan.sourceOps;
      const alreadyFinal=eq(before,after),cleanCarry=eq(before,source);
      if(!alreadyFinal&&plan.ledgerFormula?.[key])throw Error("Tabel "+RANGES[key]+" mengandung rumus sumber; nilai tidak disalin menggantikan rumus.");
      if(!alreadyFinal&&!cleanCarry&&!before.every(r=>r.every(blank)))throw Error("Isi "+RANGES[key]+" pada sheet baru berbeda dari sumber; tidak ditimpa otomatis.");
    }
    const pos=firstCell(RANGES[key]);
    for(let r=0;r<after.length;r++)for(let c=0;c<after[r].length;c++){
      if(key==="staff"&&c!==2){
        if(c===0&&norm(before[r][c])!==norm(after[r][c]))throw Error("Urutan nama karyawan di sheet baru berubah. Tidak ada nama yang ditimpa.");
        continue;
      }
      if(norm(before[r][c])===norm(after[r][c]))continue;
      const address=colLetter(pos.c+c)+(pos.r+r);
      if(isFormula(formulas[r][c]))throw Error("Sel "+address+" mengandung rumus. Tidak boleh ditimpa.");
      const v=after[r][c];
      if(typeof v==="string"&&/^[=+\-@]/.test(v))throw Error("Teks berisiko menjadi rumus di "+address+". Hubungi Admin.");
      changes.push({address,before:norm(before[r][c]),after:norm(v)});
    }
  }
  return changes;
}
function fingerprint(plan){
  return JSON.stringify([plan.sourceId,plan.targetName,plan.period,plan.summary,plan.budget.rows.map(r=>[r.id,r.budget,r.used,r.newAmount])]);
}
function enforceBudget(plan,grant,now=Date.now()){
  if(!plan.budget.exceeded.length)return null;
  if(!grant||grant.expires<now||grant.fingerprint!==fingerprint(plan)||!clean(grant.reason))
    throw Error("Anggaran operasional melebihi pagu: "+plan.budget.exceeded.map(r=>r.name+" "+rupiah(-r.remaining)).join("; ")+". Minta PIN Admin.");
  return {reason:grant.reason,at:now};
}
const api={fingerprint,enforceBudget,BUILD,EMPLOYEES,CATEGORIES,RANGES,period,tagged,parseTag,budgetValues,budgetSummary,debtRows,searchDebtRows,debtName,debtReport,monthlyStaffSheets,monthlyStaffReport,staffPrimaryReport,egiCheck,preparePlan,changesFor,amount,eq};
if(typeof module!=="undefined"&&module.exports){module.exports=api;return;}
if(typeof window==="undefined")return;
const el=id=>document.getElementById(id);
let current=null,loading=false,approval=null,adminBusy=false,refreshTimer=null;
const status=(message,error=false)=>{const e=el("hbOpeningStatus");if(e){e.textContent=message;e.style.color=error?"#b42318":"#334155";}};
const adminStatus=(message,error=false)=>{const e=el("hbOpeningAdminStatus");if(e){e.textContent=message;e.style.color=error?"#b42318":"#334155";}};
const busy=()=>adminBusy||(typeof hbFormulaAuditBusy!=="undefined"&&hbFormulaAuditBusy)||(typeof hbHistoricalLockAuditBusy!=="undefined"&&hbHistoricalLockAuditBusy)||(typeof hbMarginColorBusy!=="undefined"&&hbMarginColorBusy)||(typeof minesRecoveryBusy!=="undefined"&&minesRecoveryBusy)||(typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress)||(typeof hbPjCreateBusy!=="undefined"&&hbPjCreateBusy)||(typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy);
const make=(tag,text)=>{const e=document.createElement(tag);if(text!==undefined)e.textContent=text;return e;};
async function refreshSettings(){if(typeof refreshShiftSettingsFromWorkbook==="function")await refreshShiftSettingsFromWorkbook();}
async function snapshotSheet(ctx,sh,keys=Object.keys(RANGES)){
  const reads=keys.map(key=>({key,r:sh.getRange(RANGES[key])}));
  reads.forEach(({r})=>r.load("values,formulas"));
  await ctx.sync();
  return {values:Object.fromEntries(reads.map(({key,r})=>[key,r.values.map(row=>row.map(norm))])),formulas:Object.fromEntries(reads.map(({key,r})=>[key,r.formulas]))};
}
async function sourceLatest(expectedId){
  return Excel.run(async ctx=>{
    const sheets=ctx.workbook.worksheets;sheets.load("items/id,items/name,items/position");await ctx.sync();
    if(!sheets.items.length)throw Error("Workbook tidak memiliki sheet.");
    const latest=sheets.items.reduce((a,b)=>Number(a.position)<Number(b.position)?a:b);
    if(expectedId&&String(latest.id)!==String(expectedId))throw Error("Sheet sumber berubah. Buka sheet terbaru dan ulangi.");
    const s=await snapshotSheet(ctx,sheets.getItem(latest.id),["debts","ops","staff","debtAdjacent"]);
    return {id:String(latest.id),name:latest.name,...s.values,formulas:s.formulas};
  });
}
function input(type,placeholder){const e=make("input");e.type=type;e.placeholder=placeholder;if(type==="number"){e.min="0";e.step="1";e.inputMode="numeric";}return e;}
function line(container,fields){
  const row=make("div");row.className="security-card hb-opening-entry";row.style.padding="8px";row.style.margin="6px 0";
  fields.forEach(([label,e])=>{const l=make("label",label);l.append(e);row.append(l);});
  const remove=make("button","Hapus baris");remove.type="button";remove.className="secondary-button";remove.addEventListener("click",()=>{row.remove();invalidate();renderBudget();});
  row.append(remove);container.append(row);return row;
}
function addOutside(){
  const c=el("hbOpeningOuts");if(c.children.length>=8){status("Maksimal 8 hutang orang lain.",true);return;}
  const name=input("text","Nama"),val=input("number","Nominal (Rp)");name.dataset.field="name";val.dataset.field="amount";line(c,[["Nama",name],["Nominal",val]]);
}
function addPay(){
  if(!current){status("Muat daftar piutang dahulu.",true);refreshUi();return;}
  const c=el("hbOpeningPayments");if(c.children.length>=19){status("Maksimal 19 pembayaran.",true);return;}
  const available=debtRows(current.debts);
  if(!available.length){status("Tidak ada piutang aktif untuk dibayar.");return;}
  const search=input("search","Cari nama atau nominal (mis. EGI / 15.000)");
  search.autocomplete="off";search.setAttribute("aria-label","Cari nama atau nominal piutang");
  // Keep the existing internal select contract for collect(), stale-source
  // validation, and full payment. The employee only sees inline search results.
  const select=make("select");select.dataset.field="row";select.hidden=true;select.style.display="none";
  const empty=make("option","");empty.value="";select.append(empty);
  const value=input("number","Jumlah pembayaran");value.dataset.field="amount";
  const row=line(c,[["Cari piutang",search],["Pembayaran",value]]);
  const choices=make("div");choices.className="hb-debt-search-results";
  choices.setAttribute("role","group");choices.setAttribute("aria-label","Hasil pencarian piutang");
  const resultCount=make("p");resultCount.className="security-note";resultCount.setAttribute("aria-live","polite");
  const selected=make("div","Belum memilih piutang");selected.className="hb-debt-selected";
  selected.setAttribute("aria-live","polite");
  const amountLabel=row.children[1];
  row.insertBefore(resultCount,amountLabel);row.insertBefore(choices,amountLabel);
  row.insertBefore(selected,amountLabel);row.insertBefore(select,amountLabel);
  const full=make("button","Bayar lunas");full.type="button";full.className="secondary-button";full.disabled=true;
  full.addEventListener("click",()=>{const opt=select.selectedOptions[0];if(opt?.dataset.balance){value.value=opt.dataset.balance;invalidate();}});
  row.insertBefore(full,row.lastElementChild);
  const render=()=>{
    const matches=searchDebtRows(available,search.value);
    choices.replaceChildren();
    resultCount.textContent=matches.length+" piutang ditemukan"+(matches.length&&!search.value?" • ketik untuk menyaring":"");
    if(!matches.length){choices.append(make("p","Tidak ditemukan. Coba nama atau nominal lain."));return;}
    for(const item of matches){
      const btn=make("button");btn.type="button";btn.className="hb-debt-option";
      btn.setAttribute("aria-pressed",String(select.value===String(item.row)));
      const name=make("strong",item.name);
      const details=make("span",rupiah(item.amount)+" · baris "+item.row);
      btn.append(name,details);
      btn.addEventListener("click",()=>{
        const changed=select.value!==String(item.row);
        const opt=make("option",item.name+" — "+rupiah(item.amount)+" (baris "+item.row+")");
        opt.value=String(item.row);opt.dataset.name=item.name;opt.dataset.balance=String(item.amount);
        select.replaceChildren(opt);select.value=opt.value;
        if(changed)value.value=""; // Never carry a payment amount to a different debt.
        selected.replaceChildren(make("strong","Dipilih: "+item.name),make("span",rupiah(item.amount)+" · baris "+item.row));
        selected.classList.add("is-selected");full.disabled=false;invalidate();
        choices.hidden=true;resultCount.textContent="Piutang dipilih. Ketik lagi untuk mengganti.";
        value.focus();
      });
      choices.append(btn);
    }
  };
  const show=()=>{choices.hidden=false;render();};
  search.addEventListener("input",show);search.addEventListener("focus",show);
  search.addEventListener("keydown",event=>{
    if(event.key!=="Enter")return;
    event.preventDefault();
    const matches=searchDebtRows(available,search.value);
    // Enter only selects an unambiguous single result; no implicit submission.
    if(matches.length===1)choices.querySelector("button")?.click();
  });
  show();search.focus();
}

function addOp(){
  const c=el("hbOpeningOps");if(c.children.length>=121)return;
  const select=make("select");select.dataset.field="category";const o=make("option","Pilih kategori");o.value="";select.append(o);
  CATEGORIES.forEach(cat=>{const opt=make("option",cat.name);opt.value=cat.id;select.append(opt);});
  const detail=input("text","Detail pengeluaran"),value=input("number","Nominal (Rp)");detail.dataset.field="detail";value.dataset.field="amount";
  line(c,[["Kategori",select],["Detail",detail],["Nominal",value]]);
}
function staffUi(){
  const c=el("hbOpeningStaff");if(c.children.length)return;
  EMPLOYEES.forEach((name,i)=>{const label=make("label",name);const v=input("number","Opsional");v.dataset.staff=String(i);label.append(v);c.append(label);});
}
function collect(){
  const vals=(id,fields)=>Array.from(el(id).children,row=>Object.fromEntries(fields.map(k=>[k,row.querySelector("[data-field="+k+"]")?.value??""])));
  const payments=Array.from(el("hbOpeningPayments").children,row=>{
    const select=row.querySelector("[data-field=row]"),o=select.selectedOptions[0];
    return {row:select.value,name:o?.dataset.name,balance:o?.dataset.balance?Number(o.dataset.balance):null,amount:row.querySelector("[data-field=amount]").value};
  });
  return {sourceId:current?.id,oil:el("hbOpeningOil").value,outsiders:vals("hbOpeningOuts",["name","amount"]),
    employees:Array.from(el("hbOpeningStaff").querySelectorAll("[data-staff]"),e=>e.value),
    payments,ops:vals("hbOpeningOps",["category","detail","amount"])};
}
function invalidate(){approval=null;if(el("hbOpeningApproval"))el("hbOpeningApproval").textContent="";}
function readSubmittedOps(){
  return collect().ops.filter(x=>x.category&&/^\d+$/.test(x.amount)&&Number(x.amount)>0).map(x=>({category:x.category,amount:Number(x.amount)}));
}
function renderBudget(){
  const node=el("hbOpeningBudget");if(!node||!current)return;
  try{
    const key=period(el("sheetName").value)||period(current.name);
    if(!key){node.textContent="Isi nama sheet bertanggal untuk melihat anggaran.";return;}
    const summary=budgetSummary(current.ops,key,budgetValues(getSetting(BUDGET),key),readSubmittedOps());node.replaceChildren();
    node.append(make("p","Anggaran "+key+" (mulai versi 6.4.22)."));
    for(const r of summary.rows){const p=make("p",r.name+": "+rupiah(r.used)+" / "+rupiah(r.budget)+" • sisa "+rupiah(r.remaining));p.style.color=r.after>r.budget?"#b42318":r.after>=r.budget*.8?"#9a6700":"#14743d";node.append(p);}
    if(summary.legacy)node.append(make("p","Riwayat sebelum versi baru (di luar pagu): "+rupiah(summary.legacy)));
    if(summary.exceeded.length)node.append(make("p","Melebihi pagu: "+summary.exceeded.map(r=>r.name).join(", ")+". Perlu PIN Admin."));
  }catch(e){node.textContent=e.message;}
}
async function refreshUi(){
  if(loading)return;
  if(busy()){
    status("Excel sedang memeriksa workbook. Data piutang dan anggaran akan dimuat setelah selesai.");
    if(!refreshTimer)refreshTimer=setTimeout(()=>{refreshTimer=null;if(!el("employeeWorkspace")?.hidden)refreshUi();},3000);
    return;
  }
  loading=true;
  try{
    await refreshSettings();const next=await sourceLatest();
    const hasSelected=Array.from(el("hbOpeningPayments").querySelectorAll("select")).some(s=>s.value);
    if(hasSelected&&current&&(!eq(current.debts,next.debts)||current.id!==next.id)){
      status("Piutang berubah. Hapus baris pembayaran lama, lalu pilih transaksi terbaru.",true);
      return;
    }
    current=next;invalidate();renderBudget();
    status("Data dari "+current.name+". Piutang aktif: "+debtRows(current.debts).length+".");
    if(!hasSelected){el("hbOpeningPayments").replaceChildren();}
  }catch(e){status(e.message||String(e),true);}
  finally{loading=false;}
}

async function approve(){
  const pin=el("hbOpeningPin").value,reason=clean(el("hbOpeningReason").value);el("hbOpeningPin").value="";
  try{
    if(!reason)throw Error("Isi alasan kelebihan anggaran.");
    await verifyAdminPin(pin);await refreshSettings();
    const source=await sourceLatest(),plan=preparePlan(source,collect(),el("sheetName").value,el("person").value,getSetting(BUDGET));
    if(!plan.budget.exceeded.length)throw Error("Tidak ada kategori melebihi pagu.");
    approval={fingerprint:fingerprint(plan),reason,expires:Date.now()+5*60*1000};
    el("hbOpeningApproval").textContent="Izin satu sheet tercatat. Berlaku 5 menit, hanya untuk isian ini.";
  }catch(e){status(e.message||String(e),true);}
}
async function prepare(expected,person,target){
  if(!el("hbOpeningOil"))throw Error("Modul pembukaan belum aktif; muat ulang add-in.");
  const source=await sourceLatest(expected.sheetId);
  const plan=preparePlan(source,collect(),target,person,getSetting(BUDGET));
  const override=enforceBudget(plan,approval);
  if(override)plan.adminOverride=override;
  return plan;
}
async function writeSetting(key,value){
  const previous=getSetting(key);setSetting(key,value);
  try{await saveSettings();}catch(e){setSetting(key,previous??null);throw e;}
}
async function assertSource(ctx,sh,plan){
  const snap=await snapshotSheet(ctx,sh,["debts","ops","staff","debtAdjacent"]);
  if(!eq(snap.values.debts,plan.sourceDebts)||!eq(snap.values.ops,plan.sourceOps)||
     JSON.stringify(snap.values.staff.map(r=>r[0]))!==JSON.stringify(plan.sourceStaff))
    throw Error("Data piutang/operasional/nama karyawan berubah sebelum penyalinan. Muat ulang dan coba lagi.");
}
async function stage(plan){
  await refreshSettings();
  if(getSetting(KEY))throw Error("Ada jurnal pembukaan belum diselesaikan. Periksa menu Admin.");
  const entry={...plan,status:"pending"};
  if(JSON.stringify(entry).length>42000)throw Error("Jurnal pembukaan terlalu besar untuk dicatat aman. Hubungi Admin.");
  await writeSetting(KEY,entry);
}
async function apply(ctx,sh,plan){
  sh.load("id,name");await ctx.sync();if(sh.name!==plan.targetName)throw Error("Sheet tujuan pembukaan berbeda.");
  const snap=await snapshotSheet(ctx,sh,["debts","ops","outs","staff","payments","oil"]);
  const changes=changesFor(plan,snap);
  const entry={...plan,targetId:String(sh.id),changes,status:"applying"};
  if(JSON.stringify(entry).length>62000)throw Error("Jurnal pemulihan terlalu besar; tidak menulis transaksi.");
  await writeSetting(KEY,entry);
  for(const c of changes)sh.getRange(c.address).values=[[c.after]];
  await ctx.sync();
  await verifyChanges(ctx,sh,changes);
  const final=await snapshotSheet(ctx,sh,["debts","ops","outs","staff","payments","oil"]);
  for(const [key,wanted] of Object.entries(plan.desired)){
    const actual=final.values[key];
    const ok=key==="staff"?actual.every((row,i)=>norm(row[0])===norm(wanted[i][0])&&norm(row[2])===norm(wanted[i][2])):eq(actual,wanted);
    if(!ok)throw Error("Readback transaksi tidak cocok pada "+RANGES[key]+". Jangan buat sheet duplikat.");
  }
  return entry;
}
async function verifyChanges(ctx,sh,changes){
  const refs=changes.map(c=>({c,r:sh.getRange(c.address)}));refs.forEach(({r})=>r.load("values,formulas"));await ctx.sync();
  const bad=refs.filter(({c,r})=>norm(r.values[0][0])!==norm(c.after)||isFormula(r.formulas[0][0]));
  if(bad.length)throw Error("Transaksi pembukaan belum terverifikasi: "+bad.slice(0,8).map(x=>x.c.address).join(", "));
}
async function commit(entry){
  const raw=getSetting(HISTORY),all=Array.isArray(raw)?raw:[];
  const history=all.filter(e=>e.targetName!==entry.targetName);
  history.push({targetName:entry.targetName,targetId:entry.targetId,period:entry.period,at:Date.now(),summary:entry.summary,adminOverride:entry.adminOverride||null});
  await writeSetting(HISTORY,history.slice(-12));
  await writeSetting(KEY,null);approval=null;
}
async function pending(auto=true){
  const entry=getSetting(KEY);if(!entry)return null;
  const state=await Excel.run(async ctx=>{
    const sheets=ctx.workbook.worksheets;sheets.load("items/id,items/name,items/position");await ctx.sync();
    const latest=sheets.items.reduce((a,b)=>Number(a.position)<Number(b.position)?a:b);
    const target=sheets.items.find(s=>s.name===entry.targetName);
    if(!target)return {exists:false,sourceLatest:String(latest.id)===entry.sourceId};
    if(entry.targetId&&String(target.id)!==entry.targetId)throw Error("Identitas sheet jurnal pembukaan berbeda.");
    if(String(latest.id)!==String(target.id))throw Error("Sheet transaksi pending bukan sheet terbaru; tidak dilakukan pemulihan otomatis.");
    if(!entry.changes)return {exists:true,verified:false};
    try{await verifyChanges(ctx,sheets.getItem(target.id),entry.changes);return {exists:true,verified:true};}
    catch(e){return {exists:true,verified:false,error:e.message};}
  });
  if(!state.exists&&state.sourceLatest){
    if(Date.now()-entry.createdAt>5*60*1000){await writeSetting(KEY,null);return null;}
    throw Error("Jurnal pembukaan belum memiliki sheet tujuan. Tunggu proses perangkat lain selesai (maksimal lima menit), lalu periksa kembali.");
  }
  if(state.verified){await commit(entry);return null;}
  if(auto)throw Error("Transaksi pembukaan sheet "+entry.targetName+" belum tuntas. Admin > Rekap Piutang & Anggaran > Pulihkan Transaksi. Jangan membuat sheet duplikat.");
  return entry;
}
async function cancelUncreated(plan){
  await refreshSettings();
  const stored=getSetting(KEY);
  if(!stored||stored.sourceId!==plan.sourceId||stored.targetName!==plan.targetName||stored.createdAt!==plan.createdAt)return;
  const absent=await Excel.run(async ctx=>{
    const sheets=ctx.workbook.worksheets;sheets.load("items/id,items/name,items/position");await ctx.sync();
    const latest=sheets.items.reduce((a,b)=>Number(a.position)<Number(b.position)?a:b);
    return String(latest.id)===plan.sourceId&&!sheets.items.some(s=>s.name===plan.targetName);
  });
  if(absent)await writeSetting(KEY,null);
}
async function recover(){
  if(busy())throw Error("Workbook sedang diproses.");
  await checkPin();if(busy())throw Error("Workbook sedang diproses.");adminBusy=true;
  if(typeof hbShiftPipelineBusy!=="undefined")hbShiftPipelineBusy=true;
  try{
    await refreshSettings();const entry=await pending(false);
    if(!entry){adminStatus("Tidak ada transaksi pembukaan tertunda.");return;}
    const recovered=await Excel.run(async ctx=>{
      const sheets=ctx.workbook.worksheets;sheets.load("items/id,items/name,items/position");
      await ctx.sync();
      const target=sheets.items.find(s=>s.name===entry.targetName),latest=sheets.items.reduce((a,b)=>Number(a.position)<Number(b.position)?a:b);
      if(!target||String(target.id)!==String(latest.id)||entry.targetId&&String(target.id)!==entry.targetId)throw Error("Target jurnal tidak cocok dengan sheet terbaru.");
      const sh=sheets.getItem(target.id);sh.load("id,name,protection/protected");const marker=sh.getRange("A1");marker.format.protection.load("locked");await ctx.sync();
      let changes=entry.changes;
      if(!changes){const snap=await snapshotSheet(ctx,sh,["debts","ops","outs","staff","payments","oil"]);changes=changesFor(entry,snap);}
      const refs=changes.map(c=>({c,r:sh.getRange(c.address)}));refs.forEach(({r})=>r.load("values,formulas"));await ctx.sync();
      for(const {c,r} of refs)if(isFormula(r.formulas[0][0])||![norm(c.before),norm(c.after)].includes(norm(r.values[0][0])))throw Error("Sel "+c.address+" berubah sejak jurnal dibuat. Tidak ditimpa; periksa manual.");
      const next={...entry,targetId:String(sh.id),changes,status:"applying"};await writeSetting(KEY,next);
      const wasProtected=sh.protection.protected,wasFull=marker.format.protection.locked===true,pw=wasProtected?requireSecret():null;
      if(wasProtected){sh.protection.unprotect(pw);await ctx.sync();}
      try{
        for(const {c,r} of refs)if(norm(r.values[0][0])!==norm(c.after))r.values=[[c.after]];
        await ctx.sync();await verifyChanges(ctx,sh,changes);sh.calculate(true);await ctx.sync();
      }finally{if(wasProtected){if(wasFull)fullLock(sh,pw);else workingLock(sh,pw);await ctx.sync();}}
      return next;
    });
    await commit(recovered);adminStatus("Transaksi pembukaan "+recovered.targetName+" terverifikasi. Tidak ada pencatatan ganda.");
  }finally{adminBusy=false;if(typeof hbShiftPipelineBusy!=="undefined")hbShiftPipelineBusy=false;}
}
function clearUi(){
  el("hbOpeningOil").value="";el("hbOpeningOuts").replaceChildren();el("hbOpeningPayments").replaceChildren();el("hbOpeningOps").replaceChildren();
  el("hbOpeningStaff").querySelectorAll("input").forEach(x=>x.value="");current=null;invalidate();
  status("Transaksi pembukaan telah tersimpan dan diverifikasi.");el("hbOpeningBudget").replaceChildren();
}
function currentMonthJakarta(){
  const parts=new Intl.DateTimeFormat("en-GB",{timeZone:"Asia/Jakarta",year:"numeric",month:"2-digit"}).formatToParts(new Date());
  return parts.find(x=>x.type==="year").value+"-"+parts.find(x=>x.type==="month").value;
}
async function readMonthlyStaff(month,expectedId,sourceDate){
  const getList=()=>Excel.run(async ctx=>{
    const sheets=ctx.workbook.worksheets;sheets.load("items/id,items/name,items/position");await ctx.sync();
    return sheets.items.map(sh=>({id:String(sh.id),name:sh.name,position:sh.position}));
  });
  const list=await getList(),latest=list.reduce((a,b)=>a.position<b.position?a:b);
  if(latest.id!==String(expectedId))throw Error("Sheet terbaru berubah; muat ulang rekap.");
  const coverage=monthlyStaffSheets(list,month,new Date(),month==="2026-12",sourceDate),records=[];
  for(let i=0;i<coverage.selected.length;i+=8){
    const batch=coverage.selected.slice(i,i+8);
    records.push(...await Excel.run(async ctx=>{
      const refs=batch.map(item=>{
        const sh=ctx.workbook.worksheets.getItem(item.id),range=sh.getRange(RANGES.staff);
        sh.load("id,name");range.load("values");return {item,sh,range};
      });
      await ctx.sync();
      return refs.map(({item,sh,range})=>{
        if(String(sh.id)!==item.id||sh.name!==item.name)throw Error("Identitas sheet riwayat berubah.");
        return {item,grid:range.values};
      });
    }));
  }
  const after=await getList(),fp=rows=>JSON.stringify(rows.map(x=>[x.id,x.name,x.position]).sort((a,b)=>String(a[0]).localeCompare(String(b[0]))));
  if(fp(list)!==fp(after))throw Error("Daftar sheet berubah selama pembacaan, muat ulang rekap.");
  return monthlyStaffReport(records,coverage,month);
}
function debtGroupFrame(label,totalText,countText){
  const section=make("details");section.className="hb-debt-group";section.setAttribute("name","hb-debt-report-group");
  const summary=make("summary");
  const title=make("span",label);title.className="hb-debt-group-name";
  const total=make("strong",totalText);total.className="hb-debt-group-total";
  const count=make("small",countText);count.className="hb-debt-group-count";
  summary.append(title,total,count);section.append(summary);
  const body=make("div");body.className="hb-debt-group-body";section.append(body);
  return {section,body};
}
function ledgerLines(person,node){
  if(!person.items.length){node.append(make("p","Tidak ada saldo pada tabel bawah."));return;}
  person.items.forEach(x=>node.append(make("p","A"+x.row+" • "+x.name+" • "+rupiah(x.amount))));
}
function renderDebtGroup(label,group){
  const {section,body}=debtGroupFrame(label,rupiah(group.positiveTotal),group.people.length+" nama · saldo A:B");
  if(group.negativeTotal)body.append(make("p","Saldo bersih "+rupiah(group.net)+" · koreksi lama "+rupiah(group.negativeTotal)));
  if(!group.people.length)body.append(make("p","Tidak ada piutang."));
  for(const p of group.people){
    const d=make("details");d.className="hb-debt-person";
    d.append(make("summary",p.name+" — "+rupiah(p.total)+" ("+p.items.length+" transaksi)"));ledgerLines(p,d);body.append(d);
  }
  return section;
}
function dateLabel(iso){
  if(!iso)return "Tanggal belum diketahui";
  const [y,m,d]=iso.split("-").map(Number);return d+" "+MONTHS[m-1]+" "+y;
}
function renderStaffGroup(group,monthly,sourceDate){
  const recap=staffPrimaryReport(group,monthly);
  const {section,body}=debtGroupFrame("Rekap hutang karyawan",recap.total===null?"Belum lengkap":rupiah(recap.total),recap.people.length+" nama · "+(recap.partial?"data belum lengkap":"harian + pengecualian"));
  const note=make("div");note.className="hb-debt-monthly";
  if(monthly){
    note.append(make("strong",dateLabel(monthly.start)+" – "+dateLabel(monthly.through)),make("p",monthly.sheets+" sheet · "+monthly.days+" hari terbaca."));
    note.append(make("p","Karyawan harian K:M: "+rupiah(recap.dailyTotal)+" · ABG/IBU/PATHUR saldo A:B: "+rupiah(recap.ledgerTotal)));
    if(monthly.corrections.length||monthly.issues.length){
      const issues=make("details");issues.append(make("summary","Cek cakupan & nama sheet ("+(monthly.corrections.length+monthly.issues.length)+")"));
      monthly.corrections.forEach(x=>issues.append(make("p","Pencocokan: "+x)));monthly.issues.forEach(x=>issues.append(make("p","Periksa: "+x)));note.append(issues);
    }
  }else note.append(make("p","Riwayat harian gagal dibaca; jangan gunakan total karyawan sebagai angka final."));
  body.append(note);
  for(const p of recap.people){
    const d=make("details");d.className="hb-debt-person";
    const caption=p.name+(p.former?" (mantan karyawan)":"")+" — "+(p.primary===null?"Belum ada catatan":rupiah(p.primary));
    d.append(make("summary",caption));
    if(p.primarySource==="ledger"){
      d.append(make("p","Sumber: saldo piutang bawah A:B (sesuai pengecualian)."));ledgerLines(p,d);
      const history=make("details");history.className="hb-debt-history";
      history.append(make("summary",p.monthly?"Rekap harian pembanding (tidak dijumlahkan): "+rupiah(p.monthly.total):"Rekap harian pembanding: belum ada catatan"));
      if(p.monthly)for(const day of p.monthly.days){
        const line=make("details");line.className="hb-debt-history";
        line.append(make("summary",dateLabel(day.date)+" — "+rupiah(day.total)));
        for(const x of day.shifts)line.append(make("p",x.sheet+" · M"+x.row+" · "+rupiah(x.amount)));
        history.append(line);
      }
      d.append(history);
    }else{
      d.append(make("p","Sumber: hutang harian K16:M22, dijumlahkan per tanggal."));
      if(p.key==="EGI"){
        const check=egiCheck(monthly,sourceDate);
        if(check){
          const msg=check.difference===0?"Patokan EGI Rp1.183.000: cocok.":"Patokan EGI Rp1.183.000; selisih "+rupiah(check.difference)+".";
          const badge=make("p",msg+(check.complete?"":" Cakupan belum lengkap."));badge.className=check.difference===0&&check.complete?"hb-debt-check-pass":"hb-debt-check-warn";d.append(badge);
        }
      }
      if(!p.monthly)d.append(make("p","Belum ada catatan harian yang dapat dipastikan."));
      else for(const day of p.monthly.days){
        const line=make("details");line.className="hb-debt-history";
        line.append(make("summary",dateLabel(day.date)+" — "+rupiah(day.total)));
        for(const x of day.shifts)line.append(make("p",x.sheet+" · M"+x.row+" · "+rupiah(x.amount)));
        d.append(line);
      }
      {
        const comparison=make("details");comparison.className="hb-debt-history";
        comparison.append(make("summary","Saldo A:B pembanding (tidak dijumlahkan): "+rupiah(p.total)));
        ledgerLines(p,comparison);d.append(comparison);
      }
    }
    body.append(d);
  }
  return section;
}
async function report(){
  const button=el("hbOpeningReportBtn"),node=el("hbOpeningDebtReport");
  await checkPin();if(button.disabled)return;
  button.disabled=true;const label=button.textContent;button.textContent="Membaca piutang & riwayat...";
  try {
    await refreshSettings();const source=await sourceLatest();
    let monthly=null,historyError=null;
    const sourceDate=isoShift(source.name)?.date||null;
    const reportMonth=sourceDate?.slice(0,7)||currentMonthJakarta();
    try{monthly=await readMonthlyStaff(reportMonth,source.id,sourceDate);}catch(e){historyError=e.message||String(e);}
    await checkPin();
    // Recheck source after batched historical reading. A new shift must never be
    // combined with old outstanding balances.
    const latest=await sourceLatest(source.id),r=debtReport(latest.debts,latest.staff,monthly);
    await checkPin();
    node.replaceChildren(make("p","Sheet terbaru: "+latest.name));
    if(historyError)node.append(make("p","Riwayat hutang karyawan bulan ini belum terbaca: "+historyError));
    node.append(renderStaffGroup(r.employee,monthly,sourceDate),renderDebtGroup("Piutang orang umum",r.public));
    const reconciliation=make("details");reconciliation.className="hb-debt-history";
    reconciliation.append(make("summary","Pencocokan saldo seluruh tabel A:B"),make("p","Total positif: "+rupiah(r.positiveTotal)+" · saldo bersih: "+rupiah(r.net)+" · negatif lama: "+rupiah(r.negativeTotal)));
    node.append(reconciliation);
    if(r.unmatchedPositive||r.unmatchedNegative)node.append(make("p","Tanpa nama (belum dikategorikan): "+rupiah(r.unmatchedPositive)+" positif; "+rupiah(r.unmatchedNegative)+" negatif."));
  }finally{button.disabled=false;button.textContent=label;}
}
function budgetEditor(){
  const month=el("hbOpeningBudgetMonth").value;if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(month))return;
  const raw=budgetValues(getSetting(BUDGET),month),node=el("hbOpeningBudgetEdit");node.replaceChildren();
  CATEGORIES.forEach(c=>{const l=make("label",c.name);const i=input("number","Pagu");i.dataset.category=c.id;i.value=raw[c.id];l.append(i);node.append(l);});
}
async function saveBudget(){
  if(busy())throw Error("Workbook sedang diproses.");
  await checkPin();if(busy())throw Error("Workbook sedang diproses.");adminBusy=true;
  if(typeof hbShiftPipelineBusy!=="undefined")hbShiftPipelineBusy=true;
  try{
    await refreshSettings();const month=el("hbOpeningBudgetMonth").value;
    if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(month))throw Error("Bulan tidak valid.");
    const inputs=Array.from(el("hbOpeningBudgetEdit").querySelectorAll("input"));
    if(inputs.length!==CATEGORIES.length)throw Error("Muat pagu bulan yang dipilih dahulu.");
    const values=Object.fromEntries(inputs.map(i=>[i.dataset.category,amount(i.value,i.dataset.category,true)]));
    const all=getSetting(BUDGET)||{};await writeSetting(BUDGET,{...all,[month]:values});invalidate();adminStatus("Pagu "+month+" tersimpan.");
  }finally{adminBusy=false;if(typeof hbShiftPipelineBusy!=="undefined")hbShiftPipelineBusy=false;}
}
function init(){
  if(!el("hbOpeningOil"))return;staffUi();
  el("hbOpeningAddOut").addEventListener("click",addOutside);el("hbOpeningAddPay").addEventListener("click",addPay);el("hbOpeningAddOp").addEventListener("click",addOp);
  el("hbOpeningRefresh").addEventListener("click",refreshUi);el("menuEmployeeBtn").addEventListener("click",refreshUi);
  el("hbOpeningPanel").addEventListener("input",()=>{invalidate();renderBudget();});el("sheetName").addEventListener("input",()=>{invalidate();renderBudget();});
  el("person").addEventListener("change",invalidate);
  el("hbOpeningApprove").addEventListener("click",approve);
  const guard=e=>{try{amount(el("hbOpeningOil").value,"Belanja minyak",true);if(!clean(el("person").value)||!clean(el("sheetName").value))throw Error("Nama pemegang shift dan nama sheet wajib diisi.");}
    catch(err){e.preventDefault();e.stopImmediatePropagation();status(err.message,true);if(el("status"))el("status").textContent=err.message;}};
  el("newDayForm").addEventListener("submit",guard,true);
  // Button click is also guarded if the V2 host starts creation from a click handler.
  el("createButton").addEventListener("click",guard,true);
  el("hbOpeningReportBtn").addEventListener("click",()=>report().catch(e=>adminStatus(e.message,true)));
  el("hbOpeningRecoverBtn").addEventListener("click",()=>recover().catch(e=>adminStatus(e.message,true)));
  el("hbOpeningBudgetMonth").value=period("1 "+MONTHS[Number(new Intl.DateTimeFormat("en",{timeZone:"Asia/Jakarta",month:"numeric"}).format(new Date()))-1])||"";
  el("hbOpeningBudgetMonth").addEventListener("change",()=>{try{budgetEditor();}catch(e){adminStatus(e.message,true);}});
  el("hbOpeningBudgetLoad").addEventListener("click",()=>Promise.resolve().then(refreshSettings).then(budgetEditor).catch(e=>adminStatus(e.message,true)));
  el("hbOpeningBudgetSave").addEventListener("click",()=>saveBudget().catch(e=>adminStatus(e.message,true)));
}
window.hbOpening={...api,prepare,assertSource,stage,apply,commit,pending,cancelUncreated,clearUi,adminBusy:()=>adminBusy};
Office.onReady(info=>{if(info.host===Office.HostType.Excel)init();});
})();
