"use strict";
/* Task-pane UI only: never modifies sheet data, protection or journals.
 * Office Web supports 350–500 px. No manifest change required for setWidth.
 * Closing a non-shared-runtime pane may unload timers, so closeContainer is
 * opt-in only. Prefer Office.addin.hide(), which preserves shared runtime. */
(function(){
const AUTO_CLOSE_NON_SHARED=false;
function expandPane(office){
  try{
    if(typeof office?.extensionLifeCycle?.taskpane?.setWidth!=="function")return false;
    if(office.context?.requirements?.isSetSupported&&
       !office.context.requirements.isSetSupported("TaskPaneApi","1.1"))return false;
    office.extensionLifeCycle.taskpane.setWidth(500);return true;
  }catch(_){return false;}
}
async function finishPane(office,allowClose=AUTO_CLOSE_NON_SHARED){
  try{
    if(typeof office?.addin?.hide==="function"){
      // A host without a shared runtime may reject or never settle.
      let timeout;
      try{
        await Promise.race([Promise.resolve(office.addin.hide()),new Promise((_,reject)=>{timeout=setTimeout(()=>reject(Error("hide timeout")),2000);})]);
        return "hidden";
      }finally{clearTimeout(timeout);}
    }
  }catch(_){}
  if(allowClose){
    try{
      if(typeof office?.context?.ui?.closeContainer==="function"){
        office.context.ui.closeContainer();return "closed";
      }
    }catch(_){}
  }
  // Keep runtime running, and give the worksheet back more space.
  try{if(typeof office?.extensionLifeCycle?.taskpane?.setWidth==="function")
    office.extensionLifeCycle.taskpane.setWidth(350);}catch(_){}
  return "retained";
}
if(typeof module!=="undefined"&&module.exports){module.exports={expandPane,finishPane,AUTO_CLOSE_NON_SHARED};return;}
if(typeof window==="undefined")return;
let closeTimer=null;
function pipelineBusy(){
  return (typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress)||
    (typeof hbPjCreateBusy!=="undefined"&&hbPjCreateBusy)||
    (typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)||
    (typeof hbFormulaAuditBusy!=="undefined"&&hbFormulaAuditBusy)||
    (typeof hbHistoricalLockAuditBusy!=="undefined"&&hbHistoricalLockAuditBusy)||
    (typeof hbMarginColorBusy!=="undefined"&&hbMarginColorBusy)||
    (typeof minesRecoveryBusy!=="undefined"&&minesRecoveryBusy);
}
function afterCreated(name){
  if(closeTimer)clearTimeout(closeTimer);
  let attempts=0;
  async function run(){
    closeTimer=null;
    // Never close while a write/verification is still running.
    if(pipelineBusy()){if(++attempts<10)closeTimer=setTimeout(run,1500);return;}
    if(document.getElementById("securityStatus")?.classList.contains("error"))return;
    try{
      // Ensure the latest successful sheet is still selected and registered.
      const active=await Excel.run(async c=>{const sh=c.workbook.worksheets.getActiveWorksheet();sh.load("id,name");await c.sync();return {id:String(sh.id),name:sh.name};});
      if(active.name!==name||String(getSetting("hitunganV4.shiftWorkSheetId"))!==active.id||
         String(getSetting("hitunganV4.shiftWorkSheetName"))!==String(name)||pipelineBusy())return;
      const outcome=await finishPane(Office);
      if(outcome==="retained"&&typeof setSecurityStatus==="function")
        setSecurityStatus("Sheet berhasil. Panel tetap terbuka agar timer penguncian tetap berjalan; Excel tidak mendukung penyembunyian runtime ini.",false);
    }catch(_){/* UI failures must not fail the successfully created shift. */}
  }
  closeTimer=setTimeout(run,1500);
}
window.hbPaneLifecycle={afterCreated,expand:()=>expandPane(Office)};
Office.onReady(info=>{
  if(info.host!==Office.HostType.Excel)return;
  expandPane(Office);
  // On every intentional menu entry, restore the maximum supported web width.
  for(const id of ["menuEmployeeBtn","menuAdminBtn"])document.getElementById(id)?.addEventListener("click",()=>{if(closeTimer){clearTimeout(closeTimer);closeTimer=null;}expandPane(Office);});
});
})();
