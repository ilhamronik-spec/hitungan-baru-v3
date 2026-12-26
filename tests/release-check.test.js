"use strict";
const assert=require("node:assert/strict"),{test}=require("node:test");
const {newer,refreshUrl}=require("../v4/release-check");
test("compare versions numerically and reject malformed metadata",()=>{
 assert(newer("6.4.20","6.4.19"));assert(newer("6.10.0","6.9.99"));
 assert(!newer("6.4.19","6.4.20"));assert(!newer("6.4.20","6.4.20"));
 assert(!newer("evil","6.4.19"));
});
test("refresh preserves fixed manifest origin, path, existing query and Office fragment",()=>{
 const input="https://ilhamronik-spec.github.io/hitungan-baru-v3/v4/taskpane.html?v=4.1.0&_host_Info=Excel#abc";
 const output=new URL(refreshUrl(input,"6.4.20",123));
 assert.equal(output.origin,new URL(input).origin);assert.equal(output.pathname,new URL(input).pathname);
 assert.equal(output.searchParams.get("v"),"4.1.0");assert.equal(output.searchParams.get("_host_Info"),"Excel");
 assert.equal(output.searchParams.get("hbRelease"),"6.4.20");assert.equal(output.searchParams.get("hbFresh"),"123");assert.equal(output.hash,"#abc");
 assert.throws(()=>refreshUrl(input,"bad"));
});
