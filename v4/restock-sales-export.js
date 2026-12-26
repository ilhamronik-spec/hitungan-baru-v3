/* Admin-only, read-only sales reconciliation; no network, workbook writes,
 * protection changes, active-sheet changes, price data or credential export. */
"use strict";
(() => {
  const CUT_START="2026-12-01",CUT_END="2026-12-25";
  const normalize=s=>String(s??"").normalize("NFKC").trim().toLowerCase().replace(/\s+/g,"");
  function parseSheet(name){
    const m=String(name??"").trim().toLowerCase().match(/^(\d{1,2})\s*desember(?:\s+2026)?(?:\s*(siang|malam|pagi))?$/);
    if(!m)return null;
    const day=Number(m[1]);if(day<1||day>31)return null;
    return {date:"2026-12-"+String(day).padStart(2,"0"),shift:m[2]||"harian"};
  }
  function selectSheets(list,start=CUT_START,end=CUT_END){
    const selected=[],byDay=new Map(),issues=[];
    for(const sh of list){
      const d=parseSheet(sh.name);
      if(!d||d.date<start||d.date>end)continue;
      const item={id:String(sh.id),name:sh.name,...d};
      selected.push(item);if(!byDay.has(d.date))byDay.set(d.date,[]);byDay.get(d.date).push(item);
    }
    for(let ms=Date.parse(start+"T00:00:00Z");ms<=Date.parse(end+"T00:00:00Z");ms+=86400000){
      const d=new Date(ms).toISOString().slice(0,10),items=byDay.get(d)||[],shifts=items.map(x=>x.shift).sort().join(",");
      if(!items.length)issues.push(d+": sheet tidak ditemukan");
      else if(shifts!=="harian"&&shifts!=="malam,siang")issues.push(d+": susunan shift belum lengkap atau ganda ("+shifts+")");
    }
    selected.sort((a,b)=>a.date.localeCompare(b.date)||a.shift.localeCompare(b.shift));
    return {selected,issues,days:byDay.size};
  }
  function tally(records,coverage,start=CUT_START,end=CUT_END){
    const totals=new Map(),issues=[...coverage.issues],negatives=[],checks=[];
    for(const {item,grid} of records){
      const seen=new Set();let total=0,count=0;
      if(!Array.isArray(grid)||grid.length!==61){issues.push(item.name+": rentang A178:H238 tidak lengkap");continue;}
      for(let i=0;i<grid.length;i++){
        const row=grid[i],label=String(row[0]??"").trim(),key=normalize(label),qty=row[7];
        if(!key){
          if(qty!==""&&qty!==null&&qty!==undefined&&qty!==0)issues.push(item.name+"!H"+(178+i)+": penjualan tanpa nama");
          continue;
        }
        if(seen.has(key)){issues.push(item.name+"!A"+(178+i)+": nama ganda "+label);continue;}
        seen.add(key);
        if(!Number.isSafeInteger(qty)){issues.push(item.name+"!H"+(178+i)+": penjualan kosong/tidak valid ("+label+")");continue;}
        if(qty<0)negatives.push([item.name,178+i,label,qty]);
        let previous=totals.get(key);
        if(!previous){previous={name:label,qty:0};totals.set(key,previous);}
        previous.qty+=qty;total+=qty;count++;
      }
      if(count!==61)issues.push(item.name+": hanya "+count+" dari 61 baris produk valid");
      checks.push([item.name,total,count]);
    }
    const sales=[...totals.entries()].sort((a,b)=>b[1].qty-a[1].qty||a[0].localeCompare(b[0])).map(([key,v])=>[key,v.name,v.qty]);
    const total=sales.reduce((a,r)=>a+r[2],0),checkTotal=checks.reduce((a,r)=>a+r[1],0);
    if(total!==checkTotal)issues.push("Total per produk dan per sheet tidak cocok.");
    if(checks.length!==coverage.selected.length)issues.push("Jumlah sheet terbaca tidak sesuai daftar.");
    return {schema:"HB-CIG-SALES-DEC-V1",start,end,days:coverage.days,sheets:checks.length,products:sales.length,total,valid:issues.length===0,issues,negatives,checks,sales};
  }
  async function readWorkbook(Excel,progress=()=>{}){
    const list=await Excel.run(async ctx=>{
      const s=ctx.workbook.worksheets;s.load("items/id,items/name");await ctx.sync();
      return s.items.map(x=>({id:String(x.id),name:x.name}));
    });
    const coverage=selectSheets(list);const records=[];
    if(!coverage.selected.length)throw new Error("Sheet Desember 2026 tidak ditemukan dalam workbook ini.");
    const fingerprint=arr=>JSON.stringify(arr.map(s=>[s.id,s.name]).sort((a,b)=>a[0].localeCompare(b[0])));
    for(let i=0;i<coverage.selected.length;i+=6){
      progress("Membaca sheet "+(i+1)+"–"+Math.min(i+6,coverage.selected.length)+" dari "+coverage.selected.length+"…");
      const batch=coverage.selected.slice(i,i+6);
      const result=await Excel.run(async ctx=>{
        const refs=batch.map(item=>{
          const sh=ctx.workbook.worksheets.getItem(item.id);
          sh.load("id,name");const range=sh.getRange("A178:H238");range.load("values");return {item,sh,range};
        });
        await ctx.sync();
        return refs.map(({item,sh,range})=>{
          if(String(sh.id)!==item.id||sh.name!==item.name)throw new Error("Identitas sheet berubah ketika dibaca: "+item.name);
          return {item,grid:range.values};
        });
      });
      records.push(...result);
    }
    const after=await Excel.run(async ctx=>{
      const s=ctx.workbook.worksheets;s.load("items/id,items/name");await ctx.sync();return s.items.map(x=>({id:String(x.id),name:x.name}));
    });
    if(fingerprint(selectSheets(after).selected)!==fingerprint(coverage.selected))
      throw new Error("Daftar sheet dalam periode berubah. Jalankan ulang rekap.");
    return tally(records,coverage);
  }
  if(typeof module!=="undefined"&&module.exports)module.exports={parseSheet,selectSheets,tally,readWorkbook};
  if(typeof window==="undefined"||typeof Office==="undefined")return;
  Office.onReady(info=>{
    if(info.host!==Office.HostType.Excel)return;
    const read=document.getElementById("hbSalesRead"),copy=document.getElementById("hbSalesCopy"),box=document.getElementById("hbSalesData"),status=document.getElementById("hbSalesStatus"),summary=document.getElementById("hbSalesSummary");
    if(!read||!copy||!box||!status||!summary)return;
    let busy=false,stamp=0;
    const clear=()=>{stamp++;box.value="";box.hidden=true;copy.disabled=true;summary.textContent="";status.textContent="Siap membaca kolom H setiap sheet."};
    document.getElementById("adminLogoutBtn")?.addEventListener("click",clear);
    read.addEventListener("click",async()=>{
      if(busy)return;busy=true;read.disabled=true;copy.disabled=true;box.hidden=true;box.value="";summary.textContent="";
      const token=++stamp;
      try{
        await checkPin();
        const result=await readWorkbook(Excel,msg=>{if(token===stamp)status.textContent=msg;});
        await checkPin();if(token!==stamp)return;
        box.value=JSON.stringify(result);box.hidden=false;copy.disabled=false;
        summary.textContent=result.sales.slice(0,6).map((r,i)=>(i+1)+". "+r[1]+": "+r[2]+" pcs").join("\n");
        status.textContent=result.days+" hari · "+result.sheets+" sheet · "+result.products+" produk · "+result.total+" pcs. "+
          (result.valid?"Pencocokan lengkap. Salin rekap dan tempel ke chat.":"Ada "+result.issues.length+" catatan data; salin rekap untuk diperiksa, belum boleh digunakan sebagai target final.")+
          (result.negatives.length?" "+result.negatives.length+" baris penjualan negatif dicatat untuk audit.":"");
      }catch(e){if(token===stamp)status.textContent="Rekap gagal: "+(e?.message||String(e));}
      finally{busy=false;read.disabled=false;}
    });
    copy.addEventListener("click",async()=>{
      try{
        await checkPin();if(!box.value)return;
        let ok=false;
        if(navigator.clipboard?.writeText)try{await navigator.clipboard.writeText(box.value);ok=true;}catch(_){}
        if(!ok){box.focus();box.select();try{ok=document.execCommand("copy");}catch(_){}}
        status.textContent=ok?"Rekap berhasil disalin. Tempelkan ke chat ini (Ctrl+V).":"Blok teks rekap sudah dipilih. Tekan Ctrl+C, lalu tempel ke chat.";
      }catch(e){status.textContent=e?.message||String(e);}
    });
  });
})();
