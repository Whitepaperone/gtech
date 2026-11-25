const status = document.getElementById('status');
const SITE = 'https://ms.oliveware.co.kr';
async function tab(){
  const [current] = await chrome.tabs.query({active:true,currentWindow:true});
  if(!current?.id || !current.url || new URL(current.url).origin !== SITE) throw Error('MES 화면을 열고 그 탭에서 실행하세요.');
  return current;
}
async function execute(func,args=[],world='ISOLATED'){
  const current=await tab();
  const result=await chrome.scripting.executeScript({target:{tabId:current.id},func,args,world});
  if(!result?.[0]?.result) throw Error('화면에서 데이터를 읽지 못했습니다.');
  return result[0].result;
}
function readLoadedWip(){
  if(location.pathname.toLowerCase()!=='/inv/inv1101')return {error:'재고실사조정 화면에서 조회한 후 실행하세요.'};
  try{
    const el=document.getElementById('gridContainerNormalTab1');
    if(!el||!window.jQuery||!window.jQuery.fn.dxDataGrid)return {error:'재고 표의 데이터에 접근할 수 없습니다. 엑셀 방법을 이용하세요.'};
    const grid=window.jQuery(el).dxDataGrid('instance');
    if(!grid)return {error:'조회된 재고 표를 찾지 못했습니다.'};
    const ds=grid.getDataSource();
    if(!ds||!ds.isLoaded())return {error:'표 조회가 아직 끝나지 않았습니다.'};
    const items=ds.items(),total=ds.totalCount();
    if(!Array.isArray(items)||!Number.isInteger(total)||total<0||items.length!==total)return {error:`전체 행이 브라우저에 있는지 확인할 수 없습니다 (읽힌 행 ${Array.isArray(items)?items.length:'?'}, 전체 ${total}). 엑셀 방법을 이용하세요.`};
    if(!items.length)return {error:'조회된 행이 없습니다. 조회 조건을 확인하세요.'};
    const clean=s=>String(s??'').replace(/\s+/g,'').toUpperCase();
    const columns=grid.getVisibleColumns().filter(c=>c&&c.dataField);
    function field(names){const matches=columns.filter(c=>names.includes(clean(c.caption))||names.includes(clean(c.dataField)));if(matches.length!==1)throw Error(`${names[0]} 열을 정확히 찾지 못했습니다. 열 표시 설정을 확인하세요.`);return matches[0].dataField}
    const part=field(['품번']),kind=field(['LOT유형','로트유형']),quantity=field(['전산수량']);
    function value(obj,path){return path.split('.').reduce((v,key)=>v==null?undefined:v[key],obj)}
    const totals=Object.create(null);let read=0;
    for(const row of items){
      if(!row||typeof row!=='object'||Array.isArray(row))throw Error('표 데이터 형식이 예상과 달라 읽기를 중단했습니다.');
      const t=clean(value(row,kind));if(!['재공','재공상태'].includes(t))continue;
      const key=clean(value(row,part)),raw=value(row,quantity);
      if(!key||raw===null||raw===undefined||typeof raw==='boolean'||typeof raw==='object')throw Error('재공 행의 품번 또는 수량을 확인할 수 없습니다.');
      const text=String(raw).trim().replace(/,/g,''),n=Number(text);
      if(!text||!Number.isFinite(n))throw Error('재공 행에서 숫자가 아닌 수량이 발견되었습니다.');
      totals[key]=(totals[key]||0)+n;read++;
    }
    return {totals,read,total};
  }catch(e){return {error:e.message||'MES 데이터에 접근할 수 없습니다. 엑셀 방법을 이용하세요.'}}
}
function displayVisible(snapshot){
  const clean=s=>String(s??'').replace(/\s+/g,'').toUpperCase();
  if(location.pathname.toLowerCase()!=='/rep/rep1712')return {error:'BOM기준재고현황 화면에서 실행하세요.'};
  const top=document.getElementById('gridContainerTop');
  if(!top)return {error:'BOM 품목별 재고현황 표를 찾지 못했습니다.'};
  function visibleParts(){
    const grids=top.matches('.dx-datagrid')?[top]:[...top.querySelectorAll('.dx-datagrid')];
    const choices=[];
    for(const grid of grids){
      const headers=[...grid.querySelectorAll('.dx-header-row')].map(row=>[...row.querySelectorAll('td,th')]);
      const target=headers.find(cells=>cells.some(c=>clean(c.innerText||c.textContent)==='품번'));
      if(!target)continue;
      const index=target.findIndex(c=>clean(c.innerText||c.textContent)==='품번');
      const parts=[...grid.querySelectorAll('.dx-data-row')].map(row=>[...row.querySelectorAll(':scope > td')][index]?.innerText?.trim()).filter(Boolean);
      if(parts.length)choices.push(parts);
    }
    return choices.length===1?[...new Set(choices[0])]:[];
  }
  const initialParts=visibleParts();
  if(!initialParts.length)return {error:'BOM 화면에서 품번이 표시된 표를 찾지 못했습니다. 조회 후 다시 시도하세요.'};
  if(window.__mesWipCleanup)window.__mesWipCleanup();
  document.getElementById('codex-wip-overlay')?.remove();
  const box=document.createElement('aside');box.id='codex-wip-overlay';
  Object.assign(box.style,{position:'fixed',right:'16px',top:'80px',zIndex:'2147483647',width:'330px',maxHeight:'70vh',overflow:'auto',background:'white',color:'#173a31',border:'1px solid #a5c5b4',borderRadius:'10px',padding:'14px',boxShadow:'0 8px 28px #0003',font:'13px sans-serif'});
  const title=document.createElement('strong');title.textContent='품번별 재공 (BOM 화면에 보인 행)';box.append(title);
  const close=document.createElement('button');close.textContent='닫기';close.style.cssText='float:right;cursor:pointer';box.append(close);
  const note=document.createElement('p');box.append(note);
  const table=document.createElement('table');table.style.cssText='width:100%;text-align:left;border-collapse:collapse';
  const head=document.createElement('tr');for(const text of ['품번','재공수량']){const th=document.createElement('th');th.textContent=text;head.append(th)}table.append(head);
  const body=document.createElement('tbody');table.append(body);box.append(table);document.body.append(box);
  let current=snapshot, timer=null;
  function render(){
    const parts=visibleParts();body.replaceChildren();
    note.textContent=`재공 출처: ${current.filename} · 읽은 시각: ${current.capturedAt} · 재공 ${current.read}행. 화면 품번 ${parts.length}개. 확인 안 됨은 0이 아닙니다.`;
    for(const part of parts){const key=clean(part),has=Object.hasOwn(current.totals,key),row=document.createElement('tr');for(const text of [part,has?String(current.totals[key]):'확인 안 됨']){const cell=document.createElement('td');cell.textContent=text;cell.style.cssText='padding:5px;border-top:1px solid #e4eee8';row.append(cell)}body.append(row)}
  }
  function schedule(){if(timer!==null)clearTimeout(timer);timer=setTimeout(()=>{timer=null;render()},100)}
  const observer=new MutationObserver(schedule);observer.observe(top,{subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:['class','style']});
  top.addEventListener('scroll',schedule,true);
  function changed(changes,area){if(area!=='local'||!changes.wipSnapshot)return;if(!changes.wipSnapshot.newValue){cleanup();return}current=changes.wipSnapshot.newValue;render()}
  if(globalThis.chrome?.storage?.onChanged)chrome.storage.onChanged.addListener(changed);
  function cleanup(){observer.disconnect();top.removeEventListener('scroll',schedule,true);if(timer!==null)clearTimeout(timer);if(globalThis.chrome?.storage?.onChanged)chrome.storage.onChanged.removeListener(changed);box.remove();delete window.__mesWipCleanup}
  close.onclick=cleanup;window.__mesWipCleanup=cleanup;render();
  return {count:initialParts.length,matches:initialParts.filter(part=>Object.hasOwn(snapshot.totals,clean(part))).length};
}
document.getElementById('capture').onclick=async()=>{
  status.textContent='엑셀 파일을 읽는 중…';
  try{const file=document.getElementById('wip-file').files[0];if(!file)throw Error('재고실사조정에서 내려받은 엑셀 파일을 선택하세요.');if(file.size>30*1024*1024)throw Error('엑셀 파일은 30MB 이하여야 합니다.');const workbook=new ExcelJS.Workbook();await workbook.xlsx.load(await file.arrayBuffer());if(!workbook.worksheets.length)throw Error('시트가 없습니다.');const result=parseWipWorksheet(workbook.worksheets[0]);const snapshot={...result,filename:file.name,capturedAt:new Date().toLocaleString('ko-KR')};await chrome.storage.local.set({wipSnapshot:snapshot});status.textContent=`재공 ${result.read}행, ${Object.keys(result.totals).length}개 품번을 읽었습니다. 파일의 MES 조회 조건을 확인하세요.`}catch(e){status.textContent=e.message}
};
document.getElementById('capture-live').onclick=async()=>{
  status.textContent='MES 조회 결과의 전체 건수를 확인하고 있습니다…';
  try{const result=await execute(readLoadedWip,[],'MAIN');if(result.error)throw Error(result.error);const snapshot={...result,filename:'MES 조회 결과',capturedAt:new Date().toLocaleString('ko-KR')};await chrome.storage.local.set({wipSnapshot:snapshot});status.textContent=`조회 ${result.total}행 중 재공 ${result.read}행, ${Object.keys(result.totals).length}개 품번을 읽었습니다. MES 조회 조건을 확인하세요.`}catch(e){status.textContent=e.message}
};
document.getElementById('display').onclick=async()=>{
  try{const {wipSnapshot}=await chrome.storage.local.get('wipSnapshot');if(!wipSnapshot)throw Error('먼저 재고실사조정에서 재공을 읽어주세요.');const result=await execute(displayVisible,[wipSnapshot]);if(result.error)throw Error(result.error);status.textContent=`BOM 화면의 ${result.count}개 품번 중 ${result.matches}개가 일치합니다.`}catch(e){status.textContent=e.message}
};
document.getElementById('clear').onclick=async()=>{await chrome.storage.local.remove('wipSnapshot');status.textContent='저장된 재공 데이터를 지웠습니다.'};
