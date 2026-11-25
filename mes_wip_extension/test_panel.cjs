const assert = require('assert');
const fs = require('fs');
const vm = require('vm');

async function main() {
  const stored = {wipSnapshot:{totals:{'A-1':8,'B-2':3},filename:'sample.xlsx',capturedAt:'now',read:2},wipPanelOpen:true};
  const elements = {};
  function element() { return {style:{},hidden:false,clientHeight:120,children:[],files:[],append(...items){this.children.push(...items)},replaceChildren(){this.children=[]}}; }
  const shadow = {set innerHTML(value){},querySelector(selector){return elements[selector] ||= element()}};
  let parts = ['A-1'];
  const grid = {querySelectorAll(selector){return selector === '.dx-header-row' ? [{querySelectorAll:()=>[{innerText:'품번'}]}] : parts.map(part => ({querySelectorAll:()=>[{innerText:part}]}));}};
  const top = {matches:()=>false,querySelectorAll:()=>[grid],contains:()=>true};
  let observer, scheduled;
  const document = {body:element(),getElementById:id=>id === 'gridContainerTop' ? top : null,createElement:()=>{const e=element();e.attachShadow=()=>shadow;return e},addEventListener(){}};
  const context = {document,location:{pathname:'/Rep/Rep1712'},window:{addEventListener(){}},
    normalizePart:value=>String(value??'').trim().toUpperCase().replace(/\s+/g,''),
    chrome:{storage:{local:{get:async()=>({...stored}),set:async value=>Object.assign(stored,value),remove:async key=>delete stored[key]},onChanged:{addListener(){}}}},
    MutationObserver:class {constructor(fn){observer=fn} observe(){}},
    requestAnimationFrame:fn=>fn(),setTimeout:fn=>(scheduled=fn,1),clearTimeout(){},confirm:()=>true};
  vm.createContext(context);
  vm.runInContext(fs.readFileSync(__dirname+'/panel.js','utf8'),context);
  await new Promise(resolve=>setImmediate(resolve));
  assert.equal(elements['.pane'].hidden,false);
  assert.equal(elements['.list'].children[0].children[1].textContent,'8');
  parts=['B-2']; observer([{target:top}]); scheduled();
  assert.equal(elements['.list'].children[0].children[1].textContent,'3');
  elements['.close'].onclick(); assert.equal(stored.wipPanelOpen,false);
  elements['.open'].onclick(); assert.equal(stored.wipPanelOpen,true);
  elements['.close'].onclick(); assert.equal(elements['.pane'].hidden,true); assert.equal(stored.wipPanelOpen,false);
  assert.equal(stored.wipSnapshot.filename,'sample.xlsx');
  console.log('panel restore, toggle and grid refresh ok');
}
main().catch(error=>{console.error(error);process.exitCode=1});
