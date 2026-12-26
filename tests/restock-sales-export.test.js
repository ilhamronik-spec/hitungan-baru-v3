"use strict";
const assert=require("node:assert/strict"),{test}=require("node:test");
const {parseSheet,selectSheets,tally,readWorkbook}=require("../v4/restock-sales-export");
const fullGrid=(qty=0)=>Array.from({length:61},(_,i)=>["Produk "+(i+1),0,0,0,0,0,0,i===0?qty:0]);
const shifts=[1,4,5,8,11,12,14,15,19,22,24];
const makeSheets=()=>{
 const list=[];
 for(let i=1;i<=25;i++){
  if(shifts.includes(i))list.push({id:"d"+i,name:i+" Desember",grid:fullGrid(2)});
  else for(let shift of ["siang","malam"])list.push({id:"d"+i+shift,name:i+" Desember"+(i===3?"":" ")+shift,grid:fullGrid(1)});
 }
 list.push({id:"nov",name:"30 November",grid:fullGrid(999)});
 list.push({id:"future",name:"26 Desember",grid:fullGrid(999)});
 return list;
};
test("membaca tepat 25 hari kalender dan 39 sheet, tanpa November/tanggal 26",()=>{
 const data=makeSheets(),c=selectSheets(data);
 assert.equal(c.selected.length,39);assert.equal(c.days,25);assert.deepEqual(c.issues,[]);
 assert.deepEqual(parseSheet("3 Desembersiang"),{date:"2026-12-03",shift:"siang"});
 const r=tally(c.selected.map(item=>({item,grid:data.find(s=>s.id===item.id).grid})),c);
 assert.equal(r.total,50);assert.equal(r.products,61);assert.equal(r.sheets,39);assert.equal(r.valid,true);
 assert.equal(r.sales[0][2],50);
});
test("hari kurang atau shift ganda dideteksi; tidak menganggap nol",()=>{
 const list=makeSheets().filter(s=>s.id!=="d23malam");list.push({id:"dup",name:"24 DESEMBER SIANG",grid:fullGrid(9)});
 const c=selectSheets(list);assert.equal(c.issues.length,2);
 assert(c.issues.some(x=>x.includes("2026-12-23")));assert(c.issues.some(x=>x.includes("2026-12-24")));
});
test("nama sama, stok jual kosong atau salah format tidak diloloskan; koreksi negatif dicatat",()=>{
 const data=makeSheets(),c=selectSheets(data);data[0].grid[0][7]=-2;data[0].grid[1][7]="";data[0].grid[3][0]=data[0].grid[2][0];
 const result=tally(c.selected.map(item=>({item,grid:data.find(s=>s.id===item.id).grid})),c);
 assert.equal(result.valid,false);assert.equal(result.negatives.length,1);assert(result.issues.some(x=>x.includes("nama ganda")));assert(result.issues.some(x=>x.includes("kosong/tidak valid")));
});
test("Office mock read-only: semua pembacaan terbatas A178:H238, batch dan identitas diverifikasi",async()=>{
 const data=makeSheets(),ranges=[],progress=[];
 const items=data.map(x=>({id:x.id,name:x.name}));
 let runs=0;
 const Excel={run:async f=>{runs++;return f({workbook:{worksheets:{items,load(){},getItem(id){const x=data.find(s=>s.id===id);return {id:x.id,name:x.name,load(){},getRange(range){assert.equal(range,"A178:H238");ranges.push(id);return {load(){},values:x.grid};}}}}},sync:async()=>{}});}};
 const r=await readWorkbook(Excel,x=>progress.push(x));
 assert.equal(r.valid,true);assert.equal(ranges.length,39);assert.equal(runs,9);assert.equal(progress.length,7);
 assert(!ranges.includes("nov")&&!ranges.includes("future"));assert.equal(r.total,50);
});
test("perubahan daftar sheet setelah scan membatalkan rekap",async()=>{
 const data=makeSheets();let calls=0;
 const Excel={run:async f=>{calls++;const items=calls===9?data.filter(s=>s.id!=="d25malam"):data;return f({workbook:{worksheets:{items,load(){},getItem(id){const x=data.find(s=>s.id===id);return {...x,load(){},getRange(){return {load(){},values:x.grid};}}}}},sync:async()=>{}});}};
 await assert.rejects(readWorkbook(Excel),/Daftar sheet.*berubah/);
});
