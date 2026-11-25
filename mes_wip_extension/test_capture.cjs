const assert = require('assert');
const fs = require('fs');
const vm = require('vm');
const ExcelJS = require('../attendance-app/node_modules/exceljs');
const {parseWipWorksheet} = require('./wip.js');
async function main(){
  const wb = new ExcelJS.Workbook(), sheet=wb.addWorksheet('재고');
  sheet.addRow(['품번','LOT유형','전산수량']);
  sheet.addRow(['A-1','재공',1200]);sheet.addRow(['A-1','재공상태',3]);
  sheet.addRow(['A-1','재고',5]);sheet.addRow(['B-2','재공상태',2]);
  let result=parseWipWorksheet(sheet);assert.equal(result.read,3);assert.equal(result.totals['A-1'],1203);assert.equal(result.totals['B-2'],2);
  sheet.addRow(['C-1','재공상태','오류']);assert.throws(()=>parseWipWorksheet(sheet));
  const items=[{part:'A-1',kind:'재공',qty:3},{part:'A-1',kind:'재공상태',qty:5},{part:'B',kind:'재고',qty:7}];
  let total=3;
  const dataSource={isLoaded:()=>true,items:()=>items,totalCount:()=>total};
  const grid={getDataSource:()=>dataSource,getVisibleColumns:()=>[{caption:'품번',dataField:'part'},{caption:'LOT유형',dataField:'kind'},{caption:'전산수량',dataField:'qty'}]};
  const jq=()=>({dxDataGrid:()=>grid});jq.fn={dxDataGrid:true};
  const handlers={};
  const context={location:{pathname:'/Inv/Inv1101'},window:{jQuery:jq},document:{getElementById:(id)=>id==='gridContainerNormalTab1'?{}:(handlers[id]||={})},chrome:{},console};
  vm.createContext(context);vm.runInContext(fs.readFileSync(__dirname+'/popup.js','utf8'),context);
  const direct=context.readLoadedWip();assert.equal(direct.read,2);assert.equal(direct.totals['A-1'],8);
  total=20;assert.ok(context.readLoadedWip().error);
  context.location.pathname='/Rep/Rep1712';assert.ok(context.readLoadedWip().error);
  let rowsNow=['A-1'], observerCallback, scheduled, storedBody;
  const rowObj=part=>({querySelectorAll:()=>[{innerText:part}]});
  const bomGrid={querySelectorAll:selector=>selector==='.dx-header-row'?[{querySelectorAll:()=>[{innerText:'품번'}]}]:rowsNow.map(rowObj)};
  const top={matches:()=>false,querySelectorAll:()=>[bomGrid],addEventListener:()=>{},removeEventListener:()=>{}};
  function element(tag){return {tag,style:{},children:[],append(...nodes){this.children.push(...nodes)},replaceChildren(){this.children=[]},remove(){this.removed=true}}}
  const dom={getElementById:id=>id==='gridContainerTop'?top:(handlers[id]||null),createElement:tag=>{const e=element(tag);if(tag==='tbody')storedBody=e;return e},body:element('body')};
  const screen={location:{pathname:'/Rep/Rep1712'},window:{},document:dom,chrome:{},console,
    MutationObserver:class{constructor(fn){observerCallback=fn}observe(){}disconnect(){}},
    setTimeout:fn=>(scheduled=fn,1),clearTimeout:()=>{}};
  screen.globalThis=screen;
  vm.createContext(screen);vm.runInContext(fs.readFileSync(__dirname+'/popup.js','utf8'),screen);
  const displayed=screen.displayVisible({totals:{'A-1':8,'B-2':3},filename:'sample.xlsx',capturedAt:'now',read:2});
  assert.equal(displayed.matches,1);assert.equal(storedBody.children[0].children[0].textContent,'A-1');
  rowsNow=['B-2'];observerCallback();scheduled();assert.equal(storedBody.children[0].children[0].textContent,'B-2');
  screen.window.__mesWipCleanup();
  if(process.env.WIP_TEST_FILE){
    const actual=new ExcelJS.Workbook();await actual.xlsx.readFile(process.env.WIP_TEST_FILE);
    result=parseWipWorksheet(actual.worksheets[0]);
    console.log(`real workbook: ${result.read} wip rows, ${Object.keys(result.totals).length} parts`);
  }
  console.log('wip aggregation ok');
}
main().catch(error=>{console.error(error);process.exitCode=1});
