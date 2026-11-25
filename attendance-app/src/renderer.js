// 화면 버튼의 동작입니다. 파일 읽기/저장은 preload를 통해 main.js에 요청합니다.
const $=id=>document.getElementById(id);
let selected=false;
function status(text,error=false){ $('status').textContent=text; $('status').classList.toggle('error',error); }
function busy(active){ document.querySelectorAll('button,input').forEach(el=>el.disabled=active); $('save').disabled=active||!selected; }
async function call(action){
  busy(true);
  try{ const reply=await action(); if(!reply.ok) throw new Error(reply.error); return reply.value; }
  catch(error){ status(error.message,true); return undefined; }
  finally{ busy(false); }
}
window.attendance.initial().then(info=>{ if(info.teamsPath){$('teams').textContent=info.teamsPath;$('teams').title=info.teamsPath;} });
$('choose-source').addEventListener('click',async()=>{
  status('근태 원본을 확인하고 있습니다.');
  const value=await call(()=>window.attendance.chooseSource());
  if(value){
    selected=true; $('source').textContent=value.source;$('source').title=value.source;
    $('start').value=value.start;$('end').value=value.end;
    $('summary').textContent=`직원 ${value.employees}명 · 근태 기록 ${value.records}건`;
    status('기간을 확인하고 엑셀로 저장해주세요.');$('save').disabled=false;
  }else if(value===null){status('파일 선택을 취소했습니다.');}
});
$('choose-teams').addEventListener('click',async()=>{
  const value=await call(()=>window.attendance.chooseTeams());
  if(value){$('teams').textContent=value;$('teams').title=value;status('작업반별 시트로 출력합니다.');}
});
$('clear-teams').addEventListener('click',async()=>{
  const reply=await window.attendance.clearTeams();
  if(reply.ok){$('teams').textContent='직원별 시트로 출력합니다.';$('teams').title='';status('직원별 시트로 출력합니다.');}
  else status(reply.error,true);
});
$('save').addEventListener('click',async()=>{
  $('progress').value=0;
  const result=await call(()=>window.attendance.save({start:$('start').value,end:$('end').value}));
  if(result) status(`${result.employeeCount}명 · ${result.sheetCount}개 시트 저장 완료${result.warningCount?` · 비고 확인 ${result.warningCount}건`:''}`);
  else if(result===null) status('저장을 취소했습니다.');
});
window.attendance.onProgress(message=>{ $('progress').value=message.percent;status(`${message.text} ${message.percent}%`); });
