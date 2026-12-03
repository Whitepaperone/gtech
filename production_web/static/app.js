const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
document.querySelector('.nav[data-page="calendar"]').insertAdjacentHTML('beforebegin','<button class="nav" data-page="actuals">▥ <span>생산실적 보관</span></button>');
document.querySelector('.nav[data-page="calendar"]').insertAdjacentHTML('beforebegin','<button class="nav" data-page="compare">⇄ <span>작업지시 비교</span></button>');
document.querySelector('main footer').insertAdjacentHTML('beforebegin',`<section id="compare" class="page" hidden><div class="intro"><span class="eyebrow">WORK ORDER REVIEW</span><h2>생산계획과 MES 작지 비교</h2><p>두 파일을 비교해 검토 항목과 처리 상태를 기록합니다.</p></div><article class="card"><div class="plan-filters"><div class="field"><label>생산계획 엑셀</label><input id="compare-plan" type="file" accept=".xlsx,.xlsm"></div><div class="field"><label>MES 작업지시 엑셀</label><input id="compare-mes" type="file" accept=".xlsx,.xlsm"></div><div class="field"><label>미달 기준일</label><input id="compare-date" type="date"></div></div><button id="compare-run" class="primary compact">비교하고 결과 저장</button> <button id="compare-latest" class="secondary">최근 비교 불러오기</button><p id="compare-message" class="message" aria-live="polite"></p><p>MES 파일의 Sheet 시트와 필수 열을 사용합니다. 종료 작지와 CORE부품은 기존 규칙대로 제외합니다. 날짜 변경·삭제 확정은 담당자가 MES에서 직접 확인하세요.</p></article><article id="compare-results" class="card results" hidden><h3>비교 결과</h3><p id="compare-info"></p><div class="plan-filters"><div class="field"><label>품번 검색</label><input id="compare-search"></div><div class="field"><label>판정</label><select id="compare-filter"><option value="issues">불일치·확인 필요</option><option value="all">전체</option></select></div><div class="field"><label>처리 상태</label><select id="compare-status-filter"><option value="all">전체</option><option>확인 전</option><option>처리 완료</option><option>보류</option></select></div></div><p id="compare-count"></p><div class="table-wrap"><table><thead><tr><th>날짜</th><th>품번</th><th>작업반</th><th>계획</th><th>작지</th><th>MES실적</th><th>판정</th><th>상세</th><th>처리 상태</th><th>메모</th><th></th></tr></thead><tbody id="compare-body"></tbody></table></div></article></section>`);
$('#compare-results').insertAdjacentHTML('beforebegin', `<article class="card results"><h3>시트 기준 예상 미달</h3><p>1일 시작 미달 + 기준일 전날까지의 시트 계획 − 시트 실적입니다. 빈 계획·실적 셀은 0으로 계산하며 미달 시작값이 비어 있으면 계산하지 않습니다.</p><p>MES 작지와 차이가 있으면 확인 대상으로 표시합니다. 공용 품번의 차이를 완성품별로 자동 배분하지 않습니다.</p><div class="shortage-controls"><div class="field"><label for="shortage-date">시작 미달 기준일</label><input type="date" id="shortage-date"></div><div class="field"><label for="shortage-kind">시트</label><select id="shortage-kind"><option>CORE</option><option>TANK</option><option>완성</option></select></div><div class="field"><label for="shortage-search">품번 검색</label><input id="shortage-search"></div><button type="button" id="shortage-load" class="secondary">예상 미달 조회</button></div><p id="shortage-message" class="message" aria-live="polite"></p><p id="shortage-info"></p><div class="table-wrap"><table><thead><tr><th>원본 행</th><th>CORE</th><th>TANK</th><th>완성</th><th>공정</th><th>1일 시작 미달</th><th>계획 합계</th><th>시트 실적 합계</th><th>예상 시작 미달</th><th>시트 미달</th><th>차이</th><th>MES 작지 확인</th></tr></thead><tbody id="shortage-body"></tbody></table></div><p id="shortage-count"></p></article>`);
document.querySelector('#compare-results thead th:nth-child(7)').insertAdjacentHTML('beforebegin','<th>검토 후보</th>');
document.querySelector('#compare-results thead tr').innerHTML='<th>날짜</th><th>품번</th><th>작업반</th><th>계획</th><th>작지</th><th>MES 실적</th><th>기준일 미달</th><th>검토 후보</th><th>판정</th><th>신규 작지 담기</th><th>목록 제외</th>';
document.querySelector('#compare-status-filter').closest('.field').hidden=true;
document.querySelector('#actual-file').closest('.field').insertAdjacentHTML('beforebegin','<p id="actual-latest"></p>');
document.querySelectorAll('.nav').forEach(button=>button.addEventListener('click',()=>{
  try{sessionStorage.setItem('production-active-page',button.dataset.page)}catch{}
  document.querySelectorAll('.nav').forEach(b=>b.classList.toggle('active',b===button));
  document.querySelectorAll('.page').forEach(p=>p.hidden=p.id!==button.dataset.page);
  if(button.dataset.page==='calendar') loadCalendar();
  if(button.dataset.page==='actuals') loadActuals();
}));
$('#file').addEventListener('change',e=>{$('#filename').textContent=e.target.files[0]?.name || '엑셀 파일 선택';$('#results').hidden=true});
let workbook=null;
$('#generate').addEventListener('click',async()=>{
  const file=$('#file').files[0], msg=$('#order-message');
  if(!file){msg.textContent='먼저 구매발주 엑셀 파일을 선택하세요.';return}
  const form=new FormData();form.append('file',file);form.append('prefix',$('#prefix').value);
  const button=$('#generate');button.disabled=true;msg.textContent='파일을 처리하고 있습니다…';$('#results').hidden=true;workbook=null;
  try{const response=await fetch('/api/work-orders',{method:'POST',body:form});const data=await response.json();if(!response.ok)throw Error(data.detail || '변환하지 못했습니다.');
    workbook=data.workbook;const skipped=Object.entries(data.skipped).map(([k,v])=>`${k} ${v}행`).join(', ');
    $('#summary').textContent=`반영 ${data.matched}행 · 결과 ${data.rows.length}건`+(skipped?` · 제외: ${skipped}`:'');
    $('#result-body').innerHTML=data.rows.map(r=>`<tr><td>${esc(r.kind)}</td><td>${esc(r.part)}</td><td>${esc(r.team)}</td><td>${esc(r.date)}</td><td>${esc(r.quantity)}</td></tr>`).join('');
    $('#results').hidden=false;msg.textContent='';
  }catch(e){msg.textContent=e.message}finally{button.disabled=false}
});
$('#download').addEventListener('click',()=>{if(!workbook)return;const bytes=Uint8Array.from(atob(workbook),c=>c.charCodeAt(0));const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));const a=document.createElement('a');a.href=url;a.download='CORE_work_orders.xlsx';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000)});
const chosen=new Set();
function showChosen(){const box=$('#chosen');box.innerHTML=chosen.size?[...chosen].sort().map(d=>`<button type="button" data-date="${esc(d)}">${esc(d)} ×</button>`).join(''):'<small>선택한 날짜가 없습니다.</small>'}
$('#chosen').addEventListener('click',e=>{if(e.target.dataset.date){chosen.delete(e.target.dataset.date);showChosen()}});
$('#add-date').addEventListener('click',()=>{if($('#calendar-date').value){chosen.add($('#calendar-date').value);showChosen()}});
async function loadCalendar(){try{const res=await fetch('/api/calendar');if(!res.ok)throw Error('달력을 불러오지 못했습니다.');const rows=await res.json();$('#count').textContent=`${rows.length}건`;$('#calendar-body').innerHTML=rows.length?rows.map(r=>`<tr><td>${esc(r.date)}</td><td>${r.working?'근무일':'휴일'}</td><td>${esc(r.note || '—')}</td><td><button data-date="${esc(r.date)}">삭제</button></td></tr>`).join(''):'<tr><td colspan="4">등록된 예외가 없습니다.</td></tr>'}catch(e){$('#calendar-message').textContent=e.message}}
$('#save-calendar').addEventListener('click',async()=>{const msg=$('#calendar-message');if(!chosen.size){msg.textContent='날짜를 하나 이상 추가하세요.';return}try{const res=await fetch('/api/calendar',{method:'PUT',headers:{'Content-Type':'application/json'},body:JSON.stringify({dates:[...chosen],working:$('#kind').value==='working',note:$('#note').value})});if(!res.ok)throw Error('저장하지 못했습니다.');const data=await res.json();chosen.clear();showChosen();msg.textContent=`${data.count}개 날짜를 저장했습니다.`;await loadCalendar()}catch(e){msg.textContent=e.message}});
$('#calendar-body').addEventListener('click',async e=>{const day=e.target.dataset.date;if(!day||!confirm(`${day} 예외를 삭제하시겠어요? 기본 근무일 규칙이 적용됩니다.`))return;try{const res=await fetch(`/api/calendar/${day}`,{method:'DELETE'});if(!res.ok)throw Error('삭제하지 못했습니다.');await loadCalendar()}catch(e){$('#calendar-message').textContent=e.message}});

let planData=null;
let sharedPlanFile=null;
let sharedPlanRequest=0;
$('#plan-file').closest('.plan-input').insertAdjacentHTML('afterend','<p class="shared-plan-label">공통 생산계획 파일을 선택해 주세요.</p>');
$('#compare-plan').closest('.field').insertAdjacentHTML('afterend','<p class="shared-plan-label">공통 생산계획 파일을 선택해 주세요.</p>');
document.querySelectorAll('.shared-plan-label').forEach(el=>el.insertAdjacentHTML('afterend','<div class="field"><label>저장된 공통 생산계획</label><select class="shared-plan-select"><option value="">등록된 공통 계획 없음</option></select></div>'));
function showSharedPlan(){document.querySelectorAll('.shared-plan-label').forEach(el=>{el.textContent=sharedPlanFile?`사용 중: ${sharedPlanFile.filename} · 공통계획 #${sharedPlanFile.id}`:'생산계획 엑셀을 선택하면 공통 계획으로 DB에 등록됩니다.'})}
function activateSharedPlan(plan){sharedPlanFile=plan;for(const key of Object.keys(planCache))delete planCache[key];planData=null;shortageResult=null;$('#shortage-body').innerHTML='';$('#shortage-count').textContent='';$('#shortage-info').textContent='';$('#shortage-message').textContent='';$('#plan-results').hidden=true;$('#plan-save').disabled=true;document.querySelectorAll('.shared-plan-select').forEach(select=>select.value=plan?String(plan.id):'');showSharedPlan();try{sessionStorage.setItem('shared-plan-id',plan?String(plan.id):'')}catch{}}
async function loadSharedPlans(preferred){const res=await fetch('/api/shared-plans'),plans=await res.json();if(!res.ok)throw Error(plans.detail||'저장된 공통 계획을 불러오지 못했습니다.');document.querySelectorAll('.shared-plan-select').forEach(select=>{select.innerHTML='<option value="">공통 계획 선택</option>'+plans.map(plan=>`<option value="${plan.id}">${esc(plan.filename)} · #${plan.id} · ${esc(plan.created_at)} (DB 기록)</option>`).join('')});let wanted=preferred;try{if(!wanted)wanted=Number(sessionStorage.getItem('shared-plan-id'))}catch{}const chosen=plans.find(plan=>plan.id===wanted)||plans[0]||null;activateSharedPlan(chosen);return plans}
document.querySelectorAll('.shared-plan-select').forEach(select=>select.addEventListener('change',async()=>{const id=Number(select.value);if(!id){activateSharedPlan(null);return}try{await loadSharedPlans(id)}catch(e){$('#plan-message').textContent=e.message;$('#compare-message').textContent=e.message}}));
document.querySelector('.nav[data-page="core-plan"] span').textContent='생산계획 조회';
$('#core-plan h2').textContent='생산계획 조회';
$('#core-plan .intro p').textContent='생산계획 파일에서 선택한 공정의 계획·실적·미달을 읽어옵니다. 원본 파일은 수정하지 않습니다.';
$('#plan-results h3').textContent='공정별 생산계획';
$('#plan-file').closest('.plan-input').insertAdjacentHTML('beforebegin','<div class="field"><label for="plan-sheet">생산계획 시트</label><select id="plan-sheet"><option value="CORE">CORE</option><option value="TANK">TANK</option><option value="완성">완성</option></select></div>');
$('#plan-sheet').closest('.field').hidden=true;
$('#plan-file').closest('.plan-input').insertAdjacentHTML('beforebegin','<div class="plan-tabs" role="tablist" aria-label="생산계획 공정"><button type="button" class="secondary active" data-plan-tab="CORE">CORE</button> <button type="button" class="secondary" data-plan-tab="TANK">TANK</button> <button type="button" class="secondary" data-plan-tab="완성">완성</button></div>');
const planCache = {};
document.querySelectorAll('[data-plan-tab]').forEach(tab=>tab.addEventListener('click',()=>{
  const kind=tab.dataset.planTab; $('#plan-sheet').value=kind;
  document.querySelectorAll('[data-plan-tab]').forEach(x=>x.classList.toggle('active',x===tab));
  if(planCache[kind]){planData=planCache[kind];$('#plan-summary').textContent=`${planData.sheet} · 품번을 누르면 BOM을 조회합니다.`;$('#plan-settings').textContent='상세 설정은 이 공정을 다시 불러오면 표시됩니다.';$('#plan-results').hidden=false;$('#plan-save').disabled=false;renderPlan()}
  else if(sharedPlanFile) $('#plan-load').click();
  else {planData=null;$('#plan-results').hidden=true;$('#plan-save').disabled=true;$('#plan-message').textContent='파일을 선택한 후 계획 불러오기를 누르세요.'}
}));
$('#plan-load').insertAdjacentHTML('afterend',' <button id="plan-save" class="secondary" disabled>이 계획을 DB에 저장</button> <button id="plan-latest" class="secondary">저장된 계획 불러오기</button>');
$('#plan-save').hidden=true;$('#plan-latest').hidden=true;
async function setSharedPlan(file, source){if(!file)return;const request=++sharedPlanRequest,form=new FormData();form.append('file',file);$('#plan-message').textContent='공통 생산계획을 읽고 DB에 등록하고 있습니다…';$('#compare-message').textContent='공통 생산계획을 읽고 DB에 등록하고 있습니다…';$('#plan-load').disabled=true;$('#compare-run').disabled=true;try{const res=await fetch('/api/shared-plans',{method:'POST',body:form}),data=await res.json();if(!res.ok)throw Error(data.detail||'공통 계획을 등록하지 못했습니다.');if(request!==sharedPlanRequest)return;await loadSharedPlans(data.id);const other=source==='plan'?$('#compare-plan'):$('#plan-file');other.value='';$('#plan-message').textContent='공통 계획을 저장했습니다. 원하는 공정을 불러오세요.';$('#compare-message').textContent='저장된 공통 계획으로 작업지시를 비교합니다.'}catch(e){if(request===sharedPlanRequest){$('#plan-message').textContent=e.message;$('#compare-message').textContent=e.message}}finally{if(request===sharedPlanRequest){(source==='plan'?$('#plan-file'):$('#compare-plan')).value='';$('#plan-load').disabled=false;$('#compare-run').disabled=false}}}
$('#plan-file').addEventListener('change',e=>setSharedPlan(e.target.files[0],'plan'));
$('#compare-plan').addEventListener('change',e=>setSharedPlan(e.target.files[0],'compare'));
$('#plan-search').closest('.field').insertAdjacentHTML('afterend', '<div class="field"><label for="plan-kind">조회 구분</label><select id="plan-kind"><option value="계획">계획</option><option value="실적">실적</option><option value="미달">미달</option></select></div>');
function renderPlan(){
  if(!planData)return;
  const query=$('#plan-search').value.trim().toLowerCase(), from=$('#plan-from').value, to=$('#plan-to').value, kind=$('#plan-kind').value;
  if(from && to && from>to){$('#plan-count').textContent='시작일이 종료일보다 늦습니다.';$('#plan-head').innerHTML='';$('#plan-body').innerHTML='';return}
  const dates=planData.dates[kind].filter(d=>(!from||d>=from)&&(!to||d<=to));
  const rows=planData.rows.filter(r=>[r.core,r.tank,r.finish,r.model,r.customer,r.process].some(v=>String(v||'').toLowerCase().includes(query)) && dates.some(d=>Object.hasOwn(r.values[kind],d)));
  $('#plan-head').innerHTML=`<tr><th>원본 행</th><th>모델</th><th>CORE품번</th><th>TANK품번</th><th>완성품번</th><th>고객사 품번</th><th>공정</th>${dates.map(d=>`<th>${esc(d)}</th>`).join('')}</tr>`;
  const partButton = part => part ? `<button type="button" class="bom-link" data-part="${esc(part)}" title="이 품번의 BOM 조회">${esc(part)}</button>` : '—';
  $('#plan-body').innerHTML=rows.map(r=>`<tr><td>${esc(r.source_row)}</td><td>${esc(r.model)}</td><td>${partButton(r.core)}</td><td>${partButton(r.tank)}</td><td>${partButton(r.finish)}</td><td>${esc(r.customer)}</td><td>${esc(r.process)}</td>${dates.map(d=>`<td>${Object.hasOwn(r.values[kind],d)?esc(r.values[kind][d]):'—'}</td>`).join('')}</tr>`).join('');
  $('#plan-count').textContent=`${kind} · ${rows.length}행 · ${dates.length}일 표시${dates.length ? '' : ' (해당 구분의 날짜 열이 없습니다)'}`;
}
['plan-search','plan-from','plan-to','plan-kind'].forEach(id=>document.getElementById(id).addEventListener('input',renderPlan));
$('#plan-load').addEventListener('click',async()=>{
  const file=sharedPlanFile, msg=$('#plan-message'), button=$('#plan-load');
  if(!file){msg.textContent='저장된 공통 생산계획을 선택하거나 파일을 등록하세요.';return}
  const selectedKind=$('#plan-sheet').value;button.disabled=true;msg.textContent=`${selectedKind} 시트를 읽고 있습니다…`;$('#plan-results').hidden=true;planData=null;
  try{const res=await fetch(`/api/shared-plans/${file.id}/view?plan_kind=${encodeURIComponent(selectedKind)}`);const data=await res.json();if(!res.ok)throw Error(data.detail||'계획을 불러오지 못했습니다.');
    if(sharedPlanFile!==file)return;planCache[selectedKind]=data;if($('#plan-sheet').value!==selectedKind)return;planData=data;$('#plan-search').value='';$('#plan-from').value='';$('#plan-to').value='';$('#plan-kind').value='계획';$('#plan-summary').textContent=`${data.sheet} · 읽기 ${data.load_seconds}초 · 추출 ${data.extract_seconds}초 · 품번을 누르면 BOM을 조회합니다.`;
    const s=data.settings, c=s.columns, label=k=>`${c[k]||'미발견'}${s.overrides.includes(k)?' (설정)':' (자동)'}`;
    $('#plan-settings').textContent=`설정: ${s.source} | 날짜 헤더 ${s.header_date_row}행 · 구분 ${s.header_kind_row}행 · 데이터 ${s.data_start_row}행부터 | CORE ${label('core_part_col')} · TANK ${label('tank_part_col')} · 완성 ${label('finish_part_col')}`;
    renderPlan();$('#plan-results').hidden=false;$('#plan-save').disabled=false;msg.textContent=`공통 계획 #${file.id}을 DB에서 불러왔습니다.`;
  }catch(e){msg.textContent=e.message}finally{button.disabled=false;if($('#plan-sheet').value!==selectedKind && !planCache[$('#plan-sheet').value]) $('#plan-load').click()}
});
$('#plan-save').addEventListener('click',async()=>{
  const file=sharedPlanFile,msg=$('#plan-message');if(!file)return;
  const form=new FormData();form.append('file',file);form.append('save','true');form.append('plan_kind',$('#plan-sheet').value);$('#plan-save').disabled=true;msg.textContent='계획을 DB에 저장하고 있습니다…';
  try{const res=await fetch('/api/core-plan',{method:'POST',body:form}),data=await res.json();if(!res.ok)throw Error(data.detail||'저장하지 못했습니다.');planData=data;renderPlan();msg.textContent=`계획 버전 ${data.version.id} 저장 완료 · ${data.version.filename}`}
  catch(e){msg.textContent=e.message;$('#plan-save').disabled=false}
});
$('#plan-latest').addEventListener('click',async()=>{
  const msg=$('#plan-message');try{const res=await fetch(`/api/core-plan/latest?plan_kind=${encodeURIComponent($('#plan-sheet').value)}`),data=await res.json();if(!res.ok)throw Error(data.detail||'계획을 불러오지 못했습니다.');
    planData=data;$('#plan-search').value='';$('#plan-from').value='';$('#plan-to').value='';$('#plan-kind').value='계획';$('#plan-summary').textContent=`DB 기준 계획 ${data.version.filename} · 버전 ${data.version.id} · 품번을 누르면 BOM을 조회합니다.`;
    const s=data.settings,c=s.columns,label=k=>`${c[k]||'미발견'}${s.overrides.includes(k)?' (설정)':' (자동)'}`;
    $('#plan-settings').textContent=`설정: ${s.source} | 날짜 헤더 ${s.header_date_row}행 · 구분 ${s.header_kind_row}행 · 데이터 ${s.data_start_row}행부터 | CORE ${label('core_part_col')} · TANK ${label('tank_part_col')} · 완성 ${label('finish_part_col')}`;
    renderPlan();$('#plan-results').hidden=false;$('#plan-save').disabled=true;msg.textContent='DB 저장본 미리보기입니다. 작업지시 비교는 공통 생산계획 파일을 사용합니다.';
  }catch(e){msg.textContent=e.message}
});

let bomParts=[];
$('#bom-form').addEventListener('submit',async e=>{
  e.preventDefault();const query=$('#bom-query').value.trim(), msg=$('#bom-message');
  $('#bom-results').hidden=true;$('#bom-search-results').innerHTML='';bomParts=[];
  if(!query){msg.textContent='검색할 품번을 입력하세요.';return}
  msg.textContent='BOM 품번을 검색하고 있습니다…';
  try{const response=await fetch(`/api/bom/search?q=${encodeURIComponent(query)}`), data=await response.json();if(!response.ok)throw Error(data.detail||'검색하지 못했습니다.');
    bomParts=data.parts;$('#bom-search-results').innerHTML=data.parts.map((part,i)=>`<button type="button" data-index="${i}">${esc(part)} <span>→</span></button>`).join('');
    msg.textContent=data.total?`${data.total}개 검색됨${data.total>100?' · 상위 100개 표시':''}. 품번을 선택하세요.`:'일치하는 BOM 모품번이 없습니다.';
  }catch(err){msg.textContent=err.message}
});
async function showBom(part){
  const msg=$('#bom-message');if(!part)return;
  msg.textContent='BOM 구성을 불러오고 있습니다…';$('#bom-results').hidden=true;
  try{const res=await fetch(`/api/bom/tree?part=${encodeURIComponent(part)}`),data=await res.json();if(!res.ok)throw Error(data.detail||'조회하지 못했습니다.');
    const rows=[];function walk(nodes,depth){for(const node of nodes){rows.push(`<tr><td style="padding-left:${Math.min(depth,20)*18+9}px">${depth?'↳ ':''}${esc(node.part)}</td><td>${esc(node.quantity)}</td><td>${esc(node.route)}</td><td>${esc(node.issue)}</td><td>${esc(node.note)}</td></tr>`);walk(node.children||[],depth+1)}}walk(data.tree,0);
    $('#bom-title').textContent=data.part;$('#bom-source').textContent=`조회 DB: ${data.source}`;$('#bom-body').innerHTML=rows.join('')||'<tr><td colspan="5">구성 부품이 없습니다.</td></tr>';$('#bom-results').hidden=false;msg.textContent='';
  }catch(err){msg.textContent=err.message}
}
$('#bom-search-results').addEventListener('click',e=>{
  const button=e.target.closest('button[data-index]');if(!button)return;
  showBom(bomParts[Number(button.dataset.index)]);
});
$('#plan-body').addEventListener('click',e=>{
  const button=e.target.closest('button[data-part]');if(!button)return;
  const part=button.dataset.part;
  document.querySelector('.nav[data-page="bom"]').click();
  $('#bom-query').value=part;
  $('#bom-search-results').innerHTML='';
  showBom(part);
});

async function loadActuals(){
  try{const [response, latestResponse]=await Promise.all([fetch('/api/actuals'),fetch('/api/actuals/latest-date')]);if(!response.ok||!latestResponse.ok)throw Error('저장된 실적을 불러오지 못했습니다.');const rows=await response.json(), latest=await latestResponse.json();
    $('#actual-latest').textContent=latest.date?`마지막 저장 생산일: ${latest.date} · 재조회한 기간도 갱신할 수 있습니다.`:'아직 저장된 실적이 없습니다.';
    $('#actual-title').textContent='저장된 실적 (최근 1,000건)';
    $('#actual-body').innerHTML=rows.map(r=>`<tr><td>${esc(r.date)}</td><td>${esc(r.part)}</td><td>${esc(r.process)} · ${esc(r.workcenter)} · ${esc(r.team)}</td><td>${esc(r.quantity)}</td><td>${esc(r.filename)} · ${esc(r.row)}행</td></tr>`).join('')||'<tr><td colspan="5">저장된 실적이 없습니다.</td></tr>';
    const summaryResponse=await fetch('/api/actuals/summary');if(!summaryResponse.ok)throw Error('집계 실적을 불러오지 못했습니다.');
    const summaryRows=await summaryResponse.json();$('#actual-summary-info').textContent='현재 저장된 집계 · 최근 최대 1,000건';
    $('#actual-summary-body').innerHTML=summaryRows.map(r=>`<tr><td>${esc(r.date)}</td><td>${esc(r.part)}</td><td>${esc(r.process)}</td><td>${esc(r.workcenter)}</td><td>${esc(r.quantity)}</td><td>${esc(r.count)}</td><td>저장됨</td></tr>`).join('')||'<tr><td colspan="7">저장된 실적이 없습니다.</td></tr>';$('#actual-summary-panel').hidden=false;
  }catch(e){$('#actual-message').textContent=e.message}
}
$('#actual-title').closest('article').insertAdjacentHTML('afterend','<article class="card results" id="actual-summary-panel" hidden><h3>생산일·품번별 정리</h3><p id="actual-summary-info"></p><p>같은 생산일·품번·공정·작업장끼리 합산합니다. 기존 정리 코드의 제외 대상은 표시만 하며 원본을 보존합니다.</p><div class="table-wrap"><table><thead><tr><th>생산일</th><th>품번</th><th>공정</th><th>작업장</th><th>합계</th><th>원본 행 수</th><th>정리 기준</th></tr></thead><tbody id="actual-summary-body"></tbody></table></div></article><article class="card results" id="allocation-panel" hidden><h3>CORE조립 배분 추천</h3><p id="allocation-info"></p><p>동일 CORE 품번을 미달 우선, 이후 생산일 전후 2일의 가까운 계획 순으로 추천합니다. 확인 후 제외할 항목의 체크를 해제하세요.</p><div class="table-wrap"><table><thead><tr><th>적용</th><th>실적 원본 행</th><th>생산일</th><th>CORE품번</th><th>완성품번</th><th>계획 원본 행</th><th>기준</th><th>기준일</th><th>수량</th></tr></thead><tbody id="allocation-body"></tbody></table></div><p>미달은 생산일 이전 또는 당일의 가장 최근 값을 사용합니다. 계획 시트에 이미 포함된 실적과 실제 미달을 꼭 비교하세요. 다른 작업장은 배분하지 않습니다.</p></article>');
$('#allocation-panel').insertAdjacentHTML('afterend','<article class="card results"><h3>확정된 배분 내역 (최근 1,000건)</h3><div class="table-wrap"><table><thead><tr><th>생산일</th><th>품번</th><th>실적 행</th><th>계획 행</th><th>기준</th><th>기준일</th><th>수량</th><th>계획 버전</th></tr></thead><tbody id="allocation-history-body"></tbody></table></div></article>');
$('#allocation-history-body').closest('article').hidden=true;
$('#actuals .guide').hidden=true;
$('#actual-summary-panel').insertAdjacentHTML('afterend','<article class="card results" id="actual-changes-panel" hidden><h3>기존 실적과 변경 비교</h3><p>지정한 조회 기간 전체를 새 파일로 갱신합니다. 새 파일에 없는 기존 항목은 현재 실적에서 제외됩니다.</p><div class="table-wrap"><table><thead><tr><th>생산일</th><th>품번</th><th>공정</th><th>작업장</th><th>기존</th><th>새 파일</th><th>증감</th></tr></thead><tbody id="actual-changes-body"></tbody></table></div></article>');
$('#actual-file').closest('.field').insertAdjacentHTML('afterend','<div class="field"><label for="actual-start">MES 조회 시작일</label><input type="date" id="actual-start"></div><div class="field"><label for="actual-end">MES 조회 종료일</label><input type="date" id="actual-end"><small>MES에서 실적 파일을 내려받을 때 선택한 전체 조회 기간을 입력하세요.</small></div>');
let actualPreview=null;
$('#actual-date').closest('.field').hidden=true;
['actual-file','actual-start','actual-end'].forEach(id=>document.getElementById(id).addEventListener('change',()=>{$('#actual-save').disabled=true;actualPreview=null;$('#allocation-panel').hidden=true;$('#actual-summary-panel').hidden=true;$('#actual-changes-panel').hidden=true}));
$('#actual-preview').addEventListener('click',async()=>{
  const file=$('#actual-file').files[0], start=$('#actual-start').value, end=$('#actual-end').value, msg=$('#actual-message');$('#actual-save').disabled=true;
  if(!file||!start||!end){msg.textContent='생산실적현황 파일과 MES 조회 시작일·종료일을 입력하세요.';return}
  const form=new FormData();form.append('file',file);form.append('scope_start',start);form.append('scope_end',end);msg.textContent='파일과 기존 실적을 비교하고 있습니다…';
  try{const response=await fetch('/api/actuals/preview',{method:'POST',body:form});const data=await response.json();if(!response.ok)throw Error(data.detail||'실적을 읽지 못했습니다.');
    $('#actual-title').textContent=`저장 전 미리보기 · ${data.rows.length}행`;
    $('#actual-body').innerHTML=data.rows.map(r=>`<tr><td>${esc(r.date)}</td><td>${esc(r.part)}</td><td>${esc(r.process)} · ${esc(r.workcenter)} · ${esc(r.team)}</td><td>${esc(r.quantity)}</td><td>${esc(file.name)} · ${esc(r.row)}행</td></tr>`).join('');
    $('#actual-summary-info').textContent=`원본 ${data.rows.length}행 → ${data.summary.length}건`;
    $('#actual-summary-body').innerHTML=data.summary.map(r=>`<tr><td>${esc(r.date)}</td><td>${esc(r.part)}</td><td>${esc(r.process)}</td><td>${esc(r.workcenter)}</td><td>${esc(r.quantity)}</td><td>${r.source_rows.length}</td><td>${r.excluded?'기존 코드 제외 대상':'포함'}</td></tr>`).join('');
    $('#actual-summary-panel').hidden=false;
    $('#actual-changes-body').innerHTML=data.changes.map(r=>`<tr><td>${esc(r.date)}</td><td>${esc(r.part)}</td><td>${esc(r.process)}</td><td>${esc(r.workcenter)}</td><td>${esc(r.before)}</td><td>${esc(r.after)}</td><td>${esc(r.difference)}</td></tr>`).join('')||'<tr><td colspan="7">수량 차이가 없습니다.</td></tr>';
    $('#actual-changes-panel').hidden=false;
    actualPreview=data;
    $('#actual-save').disabled=false;msg.textContent=`조회 기간 ${data.scope_start} ~ ${data.scope_end} · 기존 실적 ${data.replaced.rows}행이 새 파일 기준으로 대체됩니다. 결과를 확인하세요.`;
  }catch(e){msg.textContent=e.message}
});
$('#actual-save').addEventListener('click',async()=>{
  const file=$('#actual-file').files[0],msg=$('#actual-message');if(!file||!actualPreview)return;
  if(!confirm(`${actualPreview.scope_start} ~ ${actualPreview.scope_end} 기간의 기존 실적 ${actualPreview.replaced.rows}행을 새 파일로 대체하고, 실적 ${actualPreview.rows.length}행을 저장할까요?`))return;
  const form=new FormData();form.append('file',file);form.append('file_hash',actualPreview.file_hash);form.append('plan_id','0');form.append('allocations','[]');form.append('selected','[]');form.append('scope_start',actualPreview.scope_start);form.append('scope_end',actualPreview.scope_end);form.append('replaced',JSON.stringify(actualPreview.replaced));$('#actual-save').disabled=true;
  try{const response=await fetch('/api/actuals',{method:'POST',body:form});const data=await response.json();if(!response.ok)throw Error(data.detail||'저장하지 못했습니다.');actualPreview=null;$('#actual-changes-panel').hidden=true;await loadActuals();msg.textContent=`실적 ${data.count}행을 저장했습니다.`}
  catch(e){msg.textContent=e.message}
});

let comparisonData=null;
let comparisonBasket=new Set();
$('#compare-status-filter').closest('.field').insertAdjacentHTML('afterend',`<div class="field"><label for="compare-from">시작일</label><input type="date" id="compare-from"></div><div class="field"><label for="compare-to">종료일</label><input type="date" id="compare-to"></div><div class="field"><label>정렬</label><div class="plan-tabs"><button type="button" class="secondary active" data-compare-sort="date" aria-pressed="true">날짜순</button><button type="button" class="secondary" data-compare-sort="part" aria-pressed="false">품번순</button></div><select id="compare-sort" hidden aria-label="정렬"><option value="date">날짜순</option><option value="part">품번순</option></select></div>`);
$('#compare-filter').insertAdjacentHTML('beforeend','<option value="new">담기 가능한 신규 작지만</option>');
$('#compare-count').insertAdjacentHTML('afterend','<p><button id="compare-export" class="primary compact">담은 신규 작지 엑셀 다운로드</button> <button id="compare-clear" class="secondary">담은 항목 비우기</button> <span id="compare-basket-count"></span></p><p>담기는 현재 비교 결과에서 작지가 없고 실적이 없는 항목만 가능합니다. 계획이 바뀌었을 수 있으므로 업로드 전 MES에서 다시 확인하세요. 담은 항목은 현재 브라우저에 보관됩니다.</p>');
$('#compare-count').insertAdjacentHTML('beforebegin','<p>회색 행은 확인 후 제외한 항목입니다. 같은 행에서 복원할 수 있으며 신규 작지에는 담기지 않습니다. <label><input type="checkbox" id="compare-show-excluded" checked> 제외 항목 표시</label></p>');
$('#compare-results').insertAdjacentHTML('afterend','<article class="card results" id="comparison-exclusions-panel" hidden><h3>확인 후 제외한 항목</h3><p>비교 내용이 변경되면 자동으로 다시 표시됩니다. 목록에 남은 이전 제외 기록도 복원할 수 있습니다.</p><div class="table-wrap"><table><thead><tr><th>날짜</th><th>품번</th><th>작업반</th><th>계획</th><th>작지</th><th>MES 실적</th><th>미달</th><th>판정</th><th>제외 시각</th><th>복원</th></tr></thead><tbody id="comparison-exclusions-body"></tbody></table></div></article>');
$('#compare-count').insertAdjacentHTML('beforebegin','<p><button type="button" class="secondary" id="comparison-exclusions-toggle">제외 목록 보기</button></p>');
$('#compare-status-filter').closest('.field').insertAdjacentHTML('beforebegin', `<div class="field"><label>작업반별</label><details class="comparison-multi" id="compare-process"><summary>전체 작업반</summary><div></div></details></div><div class="field"><label>판정별</label><details class="comparison-multi" id="compare-judgment"><summary>전체 판정</summary><div></div></details></div><div class="field"><label>품번별</label><details class="comparison-multi" id="compare-part"><summary>전체 품번</summary><div></div></details></div>`);
// Move the filters into the corresponding column headers, preserving their listeners.
for(const [id,index] of [['compare-part',2],['compare-process',3],['compare-judgment',9]]){const details=document.getElementById(id),wrapper=details.parentElement,th=document.querySelector(`#compare-results thead th:nth-child(${index})`);th.append(' ',details);wrapper.remove()}
const compareInputs=$('#compare-plan').closest('.plan-filters');compareInputs.classList.add('comparison-inputs');
const planInput=$('#compare-plan').closest('.field'),sharedPlanLabel=compareInputs.querySelector('.shared-plan-label');planInput.append(sharedPlanLabel);
const dateRow=document.createElement('div');dateRow.className='comparison-date-row';const baseField=$('#compare-date').closest('.field'),fromField=$('#compare-from').closest('.field'),endField=$('#compare-to').closest('.field');baseField.before(dateRow);dateRow.append(baseField,fromField,endField);
const oldFilters=$('#compare-search').closest('.plan-filters');
const toolbar=document.createElement('div'),searchGroup=document.createElement('div'),actionGroup=document.createElement('div');
toolbar.className='comparison-toolbar';searchGroup.className='comparison-search-group';actionGroup.className='comparison-action-group';
oldFilters.before(toolbar);toolbar.append(searchGroup,actionGroup);
searchGroup.append($('#compare-search').closest('.field'),$('#compare-filter').closest('.field'));
const sorting=$('#compare-sort').closest('.field');sorting.classList.add('comparison-sort');
const exclusionButton=$('#comparison-exclusions-toggle'),exclusionWrap=exclusionButton.parentElement,exportButton=$('#compare-export'),basketWrap=exportButton.parentElement,actionRow=document.createElement('div');
actionRow.className='comparison-action-row';actionRow.append(exclusionButton,$('#compare-clear'),$('#compare-basket-count'));
actionGroup.append(sorting,actionRow,exportButton);
exclusionWrap.remove();basketWrap.remove();oldFilters.remove();
$('#compare-results .table-wrap').before($('#compare-count'));
$('#compare-info').insertAdjacentHTML('afterend', `<div id="compare-summary" class="comparison-summary" aria-label="작업지시 검토 요약"></div><p class="comparison-help">요약은 전체 비교 결과 기준입니다. 항목을 누르면 다른 검색 조건을 초기화하고 해당 항목을 표시합니다.</p><section id="compare-flow" class="comparison-flow" hidden aria-live="polite"></section>`);
let summarySelection='';
const summaryLabels={new:'신규 작지 후보',quantity:'수량 변경 검토',date:'날짜·삭제 검토',actual:'실적 수동 확인',match:'일치',excluded:'확인 후 제외',other:'그 외 확인'};
function comparisonCategory(item){const r=item.data,j=String(r['판정']||'');if(item.excluded)return 'excluded';if(j.startsWith('작업지시일치'))return 'match';if(j==='MES실적있음_수동확인'||Number(r['MES실적수량'])>0)return 'actual';if(eligible(item))return 'new';if(['작업지시부족','작업지시과다'].includes(j))return 'quantity';if(['작업지시잔존','해당날짜_계획없는데작업지시있음'].includes(j))return 'date';return 'other'}
function renderSummary(){const counts=Object.fromEntries(Object.keys(summaryLabels).map(k=>[k,0]));comparisonData.items.forEach(item=>counts[comparisonCategory(item)]++);$('#compare-summary').innerHTML=Object.entries(summaryLabels).map(([key,label])=>`<button type="button" data-summary="${key}" class="comparison-summary-card ${summarySelection===key?'active':''}" aria-pressed="${summarySelection===key}"><span>${label}</span><strong>${counts[key]}건</strong></button>`).join('')}
$('#compare-summary').addEventListener('click',event=>{const button=event.target.closest('[data-summary]');if(!button)return;summarySelection=summarySelection===button.dataset.summary?'':button.dataset.summary;$('#compare-search').value='';$('#compare-from').value='';$('#compare-to').value='';$('#compare-filter').value='all';$('#compare-show-excluded').checked=true;for(const id of ['compare-process','compare-judgment','compare-part']){const el=document.getElementById(id);el.querySelectorAll('input:checked').forEach(input=>input.checked=false);el.classList.remove('has-selection');el.querySelector('summary').textContent=({'compare-process':'전체 작업반','compare-judgment':'전체 판정','compare-part':'전체 품번'})[id]}comparisonRender()});
function showPartFlow(part){
  const panel=$('#compare-flow'),rows=comparisonData.items.filter(item=>String(item.data['품번']||'')===part).sort((a,b)=>String(a.data['날짜']||'').localeCompare(String(b.data['날짜']||''))),base=comparisonData.run.base_date;
  if(!rows.length)return;
  const first=rows[0].data,past=rows.filter(item=>{const day=String(item.data['날짜']||'').slice(0,10);return day&&day<base&&(Number(item.data['작업지시수량'])!==0||Number(item.data['MES실적수량'])!==0)}),orders=past.reduce((sum,item)=>sum+Number(item.data['작업지시수량']||0),0),actuals=past.reduce((sum,item)=>sum+Number(item.data['MES실적수량']||0),0),shortage=Number(first['미달수량']||0),known=first['기준일미달있음'];
  const shortageText=known===undefined?'기존 비교 결과에는 기준일 미달 존재 여부가 저장되지 않았습니다. 다시 비교해 주세요.':known?`기준일 미달 ${shortage} / 작지 ${orders} − 실적 ${actuals} = 잔량 ${orders-actuals} (${Math.abs(orders-actuals-shortage)<1e-9?'수량 일치':'수량 불일치'})`:'기준일의 미달 데이터가 없어 잔량과 일치 여부를 판정할 수 없습니다.';
  const range=first['MES파일최초일']===undefined?'기존 비교 결과에는 MES 파일 날짜 범위가 저장되지 않았습니다.':first['MES파일최초일']?`MES 추출 데이터 날짜: ${first['MES파일최초일']} ~ ${first['MES파일최종일']} (조회 기간 전체를 보장하지 않습니다.)`:'MES 추출 데이터에 날짜가 없습니다.';
  panel.innerHTML=`<div class="comparison-flow-heading"><h4>${esc(part)} · 계획과 작업지시 흐름</h4><button type="button" class="secondary" id="compare-flow-close">닫기</button></div><p>${esc(shortageText)}</p><p class="comparison-help">기준일 전날까지의 업로드된 MES 데이터 전체를 품번별로 합산합니다. 표시 여부와 무관하게 제외된 행도 포함됩니다. 이 수량 비교는 개별 행의 최종 판정 조건과 다를 수 있습니다.</p><p class="comparison-help">${esc(range)}</p><details><summary>잔량 계산에 포함된 날짜 ${past.length}건 보기</summary><div class="comparison-flow-table"><table><thead><tr><th>날짜</th><th>작지</th><th>MES 실적</th><th>잔량</th></tr></thead><tbody>${past.map(item=>{const r=item.data;return `<tr><td>${esc(String(r['날짜']).slice(0,10))}</td><td>${esc(r['작업지시수량'])}</td><td>${esc(r['MES실적수량'])}</td><td>${esc(Number(r['작업지시수량']||0)-Number(r['MES실적수량']||0))}</td></tr>`}).join('')||'<tr><td colspan="4">포함된 작지·실적이 없습니다.</td></tr>'}</tbody></table></div></details><h5>전체 날짜 흐름</h5><p class="comparison-help">화면의 기간·판정 필터와 관계없이 이 비교 결과에 있는 전체 날짜를 표시합니다.</p><div class="comparison-flow-table"><table><thead><tr><th>날짜</th><th>작업반</th><th>계획</th><th>작지</th><th>MES 실적</th><th>판정</th><th>제외</th></tr></thead><tbody>${rows.map(item=>{const r=item.data;return `<tr class="${item.excluded?'comparison-excluded':''}"><td>${esc(String(r['날짜']||'').slice(0,10))}</td><td>${esc(teamName(r))}</td><td>${esc(r['계획수량'])}</td><td>${esc(r['작업지시수량'])}</td><td>${esc(r['MES실적수량'])}</td><td>${esc(r['판정'])}</td><td>${item.excluded?'제외됨':'—'}</td></tr>`}).join('')}</tbody></table></div>`;panel.hidden=false;panel.scrollIntoView({behavior:'smooth',block:'nearest'});
}
$('#compare-flow').addEventListener('click',event=>{if(event.target.closest('#compare-flow-close'))$('#compare-flow').hidden=true});
$('#compare-body').addEventListener('click',event=>{const button=event.target.closest('.comparison-part-flow');if(button)showPartFlow(button.dataset.part)});
function teamName(row){return String(row['작업반명']||'').trim()||'작업반 미지정'}
function populateCompareFilters(){for(const [id,key,label] of [['compare-process','작업반명','작업반'],['compare-judgment','판정','판정'],['compare-part','품번','품번']]){const el=document.getElementById(id),values=[...new Set(comparisonData.items.map(item=>key==='작업반명'?teamName(item.data):String(item.data[key]||'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'ko',{numeric:true}));el.classList.remove('has-selection');el.querySelector('summary').textContent=`전체 ${label}`;el.querySelector('div').innerHTML=`<button type="button" class="compare-filter-reset">전체 보기</button>`+values.map(value=>`<label><input type="checkbox" value="${esc(value)}"> ${esc(value)}</label>`).join('')}}
function selectedFilter(id){return new Set([...document.querySelectorAll(`#${id} input:checked`)].map(input=>input.value))}
for(const id of ['compare-process','compare-judgment','compare-part']){const el=document.getElementById(id);el.addEventListener('change',()=>{const selected=selectedFilter(id);el.querySelector('summary').textContent=selected.size?`${selected.size}개 선택`:'전체 보기';el.classList.toggle('has-selection',selected.size>0);if(id==='compare-judgment'&&selected.size)$('#compare-filter').value='all';comparisonRender()});el.addEventListener('click',e=>{if(!e.target.closest('.compare-filter-reset'))return;el.querySelectorAll('input:checked').forEach(input=>input.checked=false);el.classList.remove('has-selection');el.querySelector('summary').textContent='전체 보기';comparisonRender()});el.addEventListener('toggle',()=>{if(!el.open)return;document.querySelectorAll('.comparison-multi[open]').forEach(other=>{if(other!==el)other.open=false});const popup=el.querySelector('div'),rect=el.getBoundingClientRect();popup.style.left=`${Math.max(8,Math.min(rect.left,window.innerWidth-248))}px`;popup.style.top=`${Math.min(rect.bottom+4,window.innerHeight-80)}px`;popup.style.maxHeight=`${Math.max(60,Math.min(250,window.innerHeight-rect.bottom-12))}px`})}
document.addEventListener('click',event=>{document.querySelectorAll('.comparison-multi[open]').forEach(filter=>{if(!filter.contains(event.target))filter.open=false})});
document.addEventListener('keydown',event=>{if(event.key==='Escape')document.querySelectorAll('.comparison-multi[open]').forEach(filter=>filter.open=false)});
document.querySelector('#compare-results .table-wrap').addEventListener('scroll',()=>document.querySelectorAll('.comparison-multi[open]').forEach(el=>el.open=false));
function saveBasket(){if(comparisonData)localStorage.setItem(`comparison-basket-${comparisonData.run.id}`,JSON.stringify([...comparisonBasket]))}
function eligible(item){const r=item.data;return !item.excluded && r['판정']==='작업지시없음' && r['작업장반확인']===true && Number(r['작업지시수량'])===0 && Number(r['MES실적수량'])===0 && Number(r['계획수량'])>0}
function basketReason(item){const r=item.data;if(r['판정']!=='작업지시없음')return '신규 아님';if(r['작업장반확인']===undefined)return '다시 비교 필요';if(r['작업장반확인']!==true)return '작업장·작업반 확인';if(Number(r['MES실적수량'])!==0)return '실적 확인';if(Number(r['작업지시수량'])!==0)return '기존 작지 확인';return '계획수량 확인'}
const todayLocal=new Date();$('#compare-date').value=`${todayLocal.getFullYear()}-${String(todayLocal.getMonth()+1).padStart(2,'0')}-${String(todayLocal.getDate()).padStart(2,'0')}`;
$('#shortage-date').value=$('#compare-date').value;
let shortageResult=null;
function renderShortages(){if(!shortageResult)return;const q=$('#shortage-search').value.trim().toUpperCase(),rows=shortageResult.rows.filter(r=>[r.core,r.tank,r.finish,r.process].some(v=>String(v||'').toUpperCase().includes(q))),num=v=>v===null||v===undefined?'확인 필요':esc(v);$('#shortage-count').textContent=`${rows.length}행 검색 · 처음 300행 표시`;$('#shortage-body').innerHTML=rows.slice(0,300).map(r=>{let mes='비교 결과 없음';if(r.mes_differences){mes=r.mes_differences.length?`<details><summary>차이 ${r.mes_differences.length}일 · 확인</summary>${r.mes_differences.map(x=>`<div>${esc(x.date)} 계획 ${esc(x.plan)} / 작지 ${esc(x.order)}</div>`).join('')}</details>`:'차이 없음 · 파일 기간 확인'}return `<tr><td>${esc(r.source_row)}</td><td>${esc(r.core)}</td><td>${esc(r.tank)}</td><td>${r.finish?esc(r.finish):'품번 확인'}</td><td>${esc(r.process)}</td><td>${num(r.baseline)}</td><td>${num(r.planned)}</td><td>${num(r.actual)}</td><td>${num(r.estimated)}</td><td>${num(r.sheet_shortage)}</td><td>${num(r.difference)}</td><td>${mes}</td></tr>`}).join('')||'<tr><td colspan="12">표시할 항목이 없습니다.</td></tr>'}
$('#shortage-search').addEventListener('input',renderShortages);
for(const id of ['shortage-date','shortage-kind'])document.getElementById(id).addEventListener('change',()=>{shortageResult=null;$('#shortage-body').innerHTML='';$('#shortage-count').textContent='';$('#shortage-info').textContent='';$('#shortage-message').textContent='조건을 바꿨습니다. 예상 미달을 다시 조회해 주세요.'});
$('#shortage-load').addEventListener('click',async()=>{const file=sharedPlanFile,day=$('#shortage-date').value,kind=$('#shortage-kind').value,msg=$('#shortage-message'),button=$('#shortage-load');if(!file||!day){msg.textContent='공통 생산계획과 기준일을 선택해 주세요.';return}button.disabled=true;msg.textContent='시트의 미달과 작업지시 차이를 계산하고 있습니다…';try{const res=await fetch(`/api/shared-plans/${file.id}/shortages?target_date=${encodeURIComponent(day)}&plan_kind=${encodeURIComponent(kind)}`),data=await res.json();if(sharedPlanFile!==file||$('#shortage-date').value!==day||$('#shortage-kind').value!==kind)return;if(!res.ok)throw Error(data.detail||'미달을 계산하지 못했습니다.');shortageResult=data;$('#shortage-info').textContent=`${kind} · ${data.start_date} 시작 미달 기준 · ${day} 전날까지 반영 · `+(data.mes_run?`작지 비교 #${data.mes_run.id} (${data.mes_run.file}, 기준일 ${data.mes_run.base_date}). MES 파일의 조회 기간을 확인하세요.`:'같은 공통계획으로 작업지시 비교를 실행하면 MES 차이를 함께 볼 수 있습니다.');msg.textContent=data.missing_dates.length?`계획 또는 실적 열이 없는 날짜: ${data.missing_dates.join(', ')}. 예상 미달은 계산하지 않았습니다.`:'시트에 입력된 계획·실적을 기준으로 한 참고값입니다. 실제 작지 및 실적 마감 여부를 확인하세요.';renderShortages()}catch(error){shortageResult=null;$('#shortage-body').innerHTML='';$('#shortage-count').textContent='';$('#shortage-info').textContent='';msg.textContent=error.message}finally{button.disabled=false}});
function comparisonRender(){
  if(!comparisonData)return;
  $('#compare-flow').hidden=true;
  renderSummary();
  const query=$('#compare-search').value.trim().toUpperCase(), filter=$('#compare-filter').value, process=selectedFilter('compare-process'), judgment=selectedFilter('compare-judgment'), part=selectedFilter('compare-part');
  const from=$('#compare-from').value,to=$('#compare-to').value,sort=$('#compare-sort').value;
  if(from && to && from>to){$('#compare-count').textContent='시작일이 종료일보다 늦습니다.';$('#compare-body').innerHTML='';return}
  const list=comparisonData.items.filter(item=>{const r=item.data,day=String(r['날짜']||'').slice(0,10);return (!summarySelection||comparisonCategory(item)===summarySelection)&&($('#compare-show-excluded').checked||!item.excluded)&&(!from||day>=from)&&(!to||day<=to)&&String(r['품번']||'').toUpperCase().includes(query)&&(!process.size||process.has(teamName(r)))&&(!judgment.size||judgment.has(String(r['판정']||'').trim()))&&(!part.size||part.has(String(r['품번']||'').trim())) && (filter==='all'||(filter==='new'?eligible(item):!String(r['판정']||'').startsWith('작업지시일치')))});
  list.sort((a,b)=>{const ap=String(a.data['품번']||''),bp=String(b.data['품번']||''),ad=String(a.data['날짜']||''),bd=String(b.data['날짜']||'');return sort==='part'?ap.localeCompare(bp,'ko',{numeric:true})||ad.localeCompare(bd):ad.localeCompare(bd)||ap.localeCompare(bp,'ko',{numeric:true})});
  $('#compare-count').textContent=`${list.length}건 검색 · 제외 ${list.filter(item=>item.excluded).length}건 포함 · 처음 300건 표시`;
  $('#compare-basket-count').textContent=`${comparisonBasket.size}건 담김`;
  $('#compare-body').innerHTML=list.slice(0,300).map(item=>{const r=item.data;let candidate='확인';const judgment=String(r['판정']||'');if(Number(r['MES실적수량'])>0&&!judgment.startsWith('작업지시일치'))candidate='실적 있어 수동 확인';else if(judgment==='작업지시없음')candidate=eligible({...item,excluded:false})?'신규 검토':'작업장·작업반 확인';else if(['작업지시부족','작업지시과다'].includes(judgment))candidate='수량 변경 검토';else if(['작업지시잔존','해당날짜_계획없는데작업지시있음'].includes(judgment))candidate='날짜·삭제 검토';else if(judgment.startsWith('작업지시일치'))candidate='일치';return `<tr data-item="${item.id}" class="${item.excluded ? 'comparison-excluded' : ''}"><td>${esc(String(r['날짜']||'').slice(0,10))}</td><td><button type="button" class="comparison-part-flow" data-part="${esc(r['품번'])}" title="품번별 흐름과 미달 계산 보기">${esc(r['품번'])}</button></td><td>${esc(teamName(r))}</td><td>${esc(r['계획수량'])}</td><td>${esc(r['작업지시수량'])}</td><td>${esc(r['MES실적수량'])}</td><td>${esc(r['미달수량'])}</td><td>${esc(candidate)}</td><td>${esc(r['판정'])}</td><td>${item.excluded?'제외됨':eligible(item)?`<button class="secondary compare-basket-toggle">${comparisonBasket.has(item.id)?'담기 취소':'담기'}</button>`:esc(basketReason(item))}</td><td>${item.excluded?'<button class="secondary comparison-inline-restore">복원</button>':'<button class="secondary comparison-exclude">확인 후 제외</button>'}</td></tr>`}).join('')||'<tr><td colspan="11">표시할 항목이 없습니다.</td></tr>';
}
async function comparisonLoad(){const res=await fetch('/api/comparisons/latest'),data=await res.json();if(!res.ok)throw Error(data.detail||'결과를 불러오지 못했습니다.');comparisonData=data;summarySelection='';populateCompareFilters();try{comparisonBasket=new Set(JSON.parse(localStorage.getItem(`comparison-basket-${data.run.id}`)||'[]'))}catch{comparisonBasket=new Set()}const allowed=new Set(data.items.filter(item=>!item.excluded&&eligible(item)).map(item=>item.id));comparisonBasket=new Set([...comparisonBasket].filter(id=>allowed.has(id)));saveBasket();$('#compare-info').textContent=`비교 ${data.run.id} · 미달 기준일 ${data.run.base_date} (품번별 값) · 계획 ${data.run.plan_file} · MES ${data.run.mes_file}`;$('#compare-results').hidden=false;comparisonRender()}
$('#compare-latest').addEventListener('click',async()=>{try{await comparisonLoad();$('#compare-message').textContent='';}catch(e){$('#compare-message').textContent=e.message}});
['compare-search','compare-filter','compare-from','compare-to','compare-sort','compare-show-excluded'].forEach(id=>document.getElementById(id).addEventListener('input',comparisonRender));
document.querySelectorAll('[data-compare-sort]').forEach(button=>button.addEventListener('click',()=>{ $('#compare-sort').value=button.dataset.compareSort;document.querySelectorAll('[data-compare-sort]').forEach(b=>{const active=b===button;b.classList.toggle('active',active);b.setAttribute('aria-pressed',String(active))});comparisonRender() }));
$('#compare-body').addEventListener('click',e=>{const button=e.target.closest('.compare-basket-toggle');if(!button)return;const id=Number(button.closest('tr').dataset.item),item=comparisonData.items.find(x=>x.id===id);if(!item||!eligible(item))return;if(comparisonBasket.has(id))comparisonBasket.delete(id);else comparisonBasket.add(id);saveBasket();comparisonRender()});
$('#compare-body').addEventListener('click',async e=>{const button=e.target.closest('.comparison-exclude');if(!button)return;const id=Number(button.closest('tr').dataset.item),item=comparisonData.items.find(x=>x.id===id);button.disabled=true;try{const res=await fetch(`/api/comparisons/items/${id}/exclude`,{method:'PUT'});if(!res.ok)throw Error('제외하지 못했습니다.');const result=await res.json();comparisonData.items.filter(x=>x.fingerprint===result.fingerprint).forEach(x=>{x.excluded=true;comparisonBasket.delete(x.id)});saveBasket();comparisonRender();if(!$('#comparison-exclusions-panel').hidden)await loadExclusions()}catch(error){$('#compare-message').textContent=error.message;button.disabled=false}});
$('#compare-body').addEventListener('click',async e=>{const button=e.target.closest('.comparison-inline-restore');if(!button)return;const id=Number(button.closest('tr').dataset.item);button.disabled=true;try{const res=await fetch(`/api/comparisons/items/${id}/exclusion`,{method:'DELETE'});if(!res.ok)throw Error('복원하지 못했습니다.');const result=await res.json();comparisonData.items.filter(x=>x.fingerprint===result.fingerprint).forEach(x=>x.excluded=false);comparisonRender();if(!$('#comparison-exclusions-panel').hidden)await loadExclusions()}catch(error){$('#compare-message').textContent=error.message;button.disabled=false}});
async function loadExclusions(){const res=await fetch('/api/comparisons/exclusions');if(!res.ok)throw Error('제외 목록을 불러오지 못했습니다.');const rows=await res.json();$('#comparison-exclusions-body').innerHTML=rows.map(({fingerprint,data:r,created_at})=>`<tr><td>${esc(String(r['날짜']||'').slice(0,10))}</td><td>${esc(r['품번'])}</td><td>${esc(teamName(r))}</td><td>${esc(r['계획수량'])}</td><td>${esc(r['작업지시수량'])}</td><td>${esc(r['MES실적수량'])}</td><td>${esc(r['미달수량'])}</td><td>${esc(r['판정'])}</td><td>${esc(created_at)} (DB 기록)</td><td><button class="secondary comparison-restore" data-fingerprint="${esc(fingerprint)}">복원</button></td></tr>`).join('')||'<tr><td colspan="10">제외한 항목이 없습니다.</td></tr>'}
$('#comparison-exclusions-toggle').addEventListener('click',async()=>{const panel=$('#comparison-exclusions-panel');if(!panel.hidden){panel.hidden=true;$('#comparison-exclusions-toggle').textContent='제외 목록 보기';return}try{await loadExclusions();panel.hidden=false;$('#comparison-exclusions-toggle').textContent='제외 목록 닫기'}catch(error){$('#compare-message').textContent=error.message}});
$('#comparison-exclusions-body').addEventListener('click',async e=>{const button=e.target.closest('.comparison-restore');if(!button)return;button.disabled=true;try{const res=await fetch(`/api/comparisons/exclusions/${button.dataset.fingerprint}`,{method:'DELETE'});if(!res.ok)throw Error('복원하지 못했습니다.');await comparisonLoad();await loadExclusions()}catch(error){$('#compare-message').textContent=error.message;button.disabled=false}});
$('#compare-clear').addEventListener('click',()=>{comparisonBasket.clear();saveBasket();comparisonRender()});
$('#compare-export').addEventListener('click',async()=>{if(!comparisonBasket.size){$('#compare-message').textContent='먼저 신규 작업지시를 담아주세요.';return}try{const res=await fetch('/api/comparisons/export',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({run_id:comparisonData.run.id,item_ids:[...comparisonBasket]})});if(!res.ok){const data=await res.json();throw Error(data.detail||'엑셀을 만들지 못했습니다.')}const url=URL.createObjectURL(await res.blob()),a=document.createElement('a');a.href=url;a.download='신규_작업지시.xlsx';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000)}catch(e){$('#compare-message').textContent=e.message}});
$('#compare-run').addEventListener('click',async()=>{const plan=sharedPlanFile,mes=$('#compare-mes').files[0],day=$('#compare-date').value,msg=$('#compare-message'),button=$('#compare-run');if(!plan||!mes||!day){msg.textContent='저장된 공통 생산계획, MES 작업지시 파일과 미달 기준일을 선택하세요.';return}const form=new FormData();form.append('plan_id',plan.id);form.append('mes_file',mes);form.append('base_date',day);button.disabled=true;msg.textContent='저장된 계획과 파일을 비교하고 있습니다…';try{const res=await fetch('/api/comparisons',{method:'POST',body:form}),data=await res.json();if(!res.ok)throw Error(data.detail||'비교하지 못했습니다.');await comparisonLoad();msg.textContent=`비교 ${data.count}건을 저장했습니다.`}catch(e){msg.textContent=e.message}finally{button.disabled=false}});
loadSharedPlans().catch(e=>{$('#plan-message').textContent=e.message;$('#compare-message').textContent=e.message});
try{const activePage=sessionStorage.getItem('production-active-page');if(activePage){const button=[...document.querySelectorAll('.nav')].find(el=>el.dataset.page===activePage);if(button)button.click()}}catch{}
