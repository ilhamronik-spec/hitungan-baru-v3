"use strict";
const {test}=require("node:test"),assert=require("node:assert/strict");
const {expandPane,finishPane}=require("../v4/taskpane-lifecycle");
test("Excel web opens at supported maximum 500px; unsupported host is nonblocking",()=>{
  const widths=[],o={extensionLifeCycle:{taskpane:{setWidth:w=>widths.push(w)}},context:{requirements:{isSetSupported:(set,version)=>set==="TaskPaneApi"&&version==="1.1"}}};
  assert.equal(expandPane(o),true);assert.deepEqual(widths,[500]);
  assert.equal(expandPane({}),false);assert.equal(expandPane({...o,context:{requirements:{isSetSupported:()=>false}}}),false);
});
test("shared runtime hide succeeds without closing container or shrinking",async()=>{
  let hidden=0,closed=0;
  const o={addin:{hide:async()=>{hidden++}},context:{ui:{closeContainer:()=>closed++}}};
  assert.equal(await finishPane(o), "hidden");assert.equal(hidden,1);assert.equal(closed,0);
});
test("if hide rejects and no consent for terminating runtime, keep pane at 350px",async()=>{
  let closed=0;const widths=[];
  const o={addin:{hide:async()=>{throw Error("No shared runtime");}},context:{ui:{closeContainer:()=>closed++}},extensionLifeCycle:{taskpane:{setWidth:w=>widths.push(w)}}};
  assert.equal(await finishPane(o,false),"retained");assert.equal(closed,0);assert.deepEqual(widths,[350]);
});
test("explicitly authorized fallback closes container only after safe hide failure",async()=>{
  let closed=0,hideAttempts=0;
  const o={addin:{hide:async()=>{hideAttempts++;throw Error("No shared runtime");}},context:{ui:{closeContainer:()=>closed++}}};
  assert.equal(await finishPane(o,true),"closed");assert.equal(hideAttempts,1);assert.equal(closed,1);
});
