/* Fixed manifest URL compatibility. Only checks the static hosted build;
 * never touches workbook data or Office credentials. No automatic navigation
 * after Excel has initialized, to avoid losing drafts. */
"use strict";
(() => {
  const FALLBACK_BUILD="6.4.22";
  function version(value){
    const m=String(value??"").match(/^\d+\.\d+\.\d+$/);
    return m?m[0].split(".").map(Number):null;
  }
  function newer(a,b){
    const x=version(a),y=version(b);if(!x||!y)return false;
    for(let i=0;i<3;i++)if(x[i]!==y[i])return x[i]>y[i];
    return false;
  }
  function refreshUrl(href,build,now=Date.now()){
    if(!version(build))throw Error("Versi tidak valid");
    const u=new URL(href);
    // Retain manifest query parameters and Office host initialization fragment.
    u.searchParams.set("hbRelease",build);
    u.searchParams.set("hbFresh",String(now));
    return u.href;
  }
  if(typeof module!=="undefined"&&module.exports)module.exports={newer,refreshUrl};
  if(typeof window==="undefined"||typeof document==="undefined")return;
  if(window.hbHostedReleaseCheckInstalled)return;
  window.hbHostedReleaseCheckInstalled=true;
  const h=document.querySelector(".header h1");if(!h)return;
  const current=(h.textContent.match(/\d+\.\d+\.\d+/)||[])[0];
  const wrap=document.createElement("section"),status=document.createElement("p"),btn=document.createElement("button");
  wrap.className="security-card";wrap.hidden=true;
  status.className="security-note";status.setAttribute("role","status");
  btn.type="button";btn.className="secondary-button";btn.textContent="MUAT VERSI TERBARU";
  wrap.append(status,btn);h.closest(".header").after(wrap);
  let expected=FALLBACK_BUILD;
  const show=()=>{
    if(!newer(expected,current))return;
    status.textContent="Versi terbaru "+expected+" tersedia. Panel ini masih "+current+
      ". Selesaikan isian yang belum disimpan sebelum memuat ulang.";
    wrap.hidden=false;
  };
  const busy=()=> (typeof shiftCreationInProgress!=="undefined"&&shiftCreationInProgress)||
    (typeof hbPjCreateBusy!=="undefined"&&hbPjCreateBusy)||
    (typeof hbShiftPipelineBusy!=="undefined"&&hbShiftPipelineBusy)||
    (typeof hbUcBusy==="function"&&hbUcBusy())||
    (typeof hbCatalogBusy!=="undefined"&&hbCatalogBusy);
  btn.addEventListener("click",()=>{
    if(busy()){status.textContent="Tunggu proses workbook selesai, lalu muat ulang.";return;}
    // User intentionally reloads the pane; do not bypass any Excel validation.
    if(!window.confirm("Muat versi terbaru? Pastikan semua isian belanja/transfer sudah disimpan."))return;
    window.location.replace(refreshUrl(window.location.href,expected));
  });
  show(); // catches a cached 6.4.19 HTML if fresh JS has loaded
  const check=async()=>{
    try{
      const url=new URL("./release-info.json",window.location.href);
      url.searchParams.set("t",String(Date.now()));
      const response=await fetch(url.href,{cache:"no-store",credentials:"omit"});
      if(!response.ok)return;
      const data=await response.json();
      if(version(data.version)&&newer(data.version,expected))expected=data.version;
      show();
    }catch(_){/* existing version remains fully usable during hosting failure */}
  };
  check();
})();
