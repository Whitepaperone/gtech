const test=require('node:test');
const assert=require('node:assert/strict');
const {calculate,halfHours,truncate,parseTeams,prepare,suggestPeriod}=require('../src/core');
const base={'근무일자':'2026-09-28','이름':'홍길동','사원번호':'A1','근무스케줄':'평일','출근판정':'정상출근','퇴근판정':'정상퇴근','출근시간':'08:30','퇴근시간':'17:30'};
test('연장 1분 허용 후 30분 단위 버림',()=>assert.deepEqual([28,29,58,59].map(halfHours),[0,.5,.5,1]));
test('10:38 지각은 128/60을 둘째 자리에서 버림',()=>{
  assert.equal(calculate({...base,'출근시간':'10:38'}).deduction,2.13);
  assert.equal(calculate({...base,'출근시간':'10:38','퇴근시간':'15:30'}).deduction,4.13);
  assert.equal(truncate(2.139),2.13);assert.equal(truncate(1.15),1.15);
});
test('조퇴 점심 제외 및 외출 합산',()=>{
  assert.equal(calculate({...base,'퇴근시간':'12:00'}).deduction,4.5);
  assert.equal(calculate({...base,'퇴근시간':'13:00'}).deduction,4);
  assert.equal(calculate({...base,'출근시간':'10:38','외출시간':'00:30'}).deduction,2.63);
});
test('휴일근무는 연장, 22시 이후는 야간에 별도 표시',()=>{
  const holiday={...base,'근무스케줄':'휴일','출근판정':'휴일근무','퇴근판정':'휴일근무'};
  assert.equal(calculate(holiday).overtime,8);
  const result=calculate({...holiday,'퇴근시간':'22:30'});
  assert.equal(result.overtime,12);assert.equal(result.night,.5);
});
test('출근 누락은 퇴근 기록으로 확인 가능한 연장만 표시',()=>{
  const late=calculate({...base,'출근시간':'','퇴근시간':'18:29'});
  assert.equal(late.overtime,.5);assert.equal(late.deduction,null);assert.match(late.warnings.join(''),/출근 기록 누락/);
  assert.equal(calculate({...base,'출근시간':''}).overtime,null);
  assert.equal(calculate({...base,'퇴근시간':''}).overtime,null);
});
test('작업반 미등록 경고 없이 미지정으로 분류, 비고 판정 제외',()=>{
  const result=prepare([{...base,'퇴근판정':'조퇴 / 연장근무 / 휴일'}],'2026-09-28','2026-09-28',parseTeams('가공반:다른사람'));
  assert.equal(result.sheets[0].name,'미지정');assert.equal(result.sheets[0].rows[0][5],'');assert.equal(result.warningCount,0);
  assert.throws(()=>parseTeams('조립반:홍길동\n가공반:홍길동'),/중복/);
});
test('원본 누락과 중복, 파일명 기간',()=>{
  const result=prepare([base],'2026-09-28','2026-09-29');
  assert.equal(result.warningCount,1);assert.equal(result.sheets[0].rows[1][2],null);
  assert.throws(()=>prepare([base,base],'2026-09-28','2026-09-29'),/중복/);
  assert.deepEqual(suggestPeriod([base],'9월25일~10월24일 (홍길동).xlsx'),{start:'2026-09-25',end:'2026-10-24'});
});
