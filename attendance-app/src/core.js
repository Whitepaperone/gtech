// 엑셀이나 화면에 의존하지 않는 계산 코드입니다. npm test로 규칙을 검사합니다.
const rules = require('./rules');
const text = value => String(value ?? '').trim();
const overlap = (a, b, lo, hi) => Math.max(0, Math.min(b, hi) - Math.max(a, lo));
const halfHours = minutes => Math.floor((minutes + rules.tolerance + 1e-7) / rules.overtimeUnit) * rules.overtimeUnit / 60;
// 부동소수점 계산 오차만 보정하고 셋째 자리부터 버립니다.
const truncate = value => Math.trunc((value + Number.EPSILON * Math.max(1, Math.abs(value)) * 4) * 100) / 100;

function clock(value) {
  if (value === null || value === undefined || value === '') return null;
  if (value instanceof Date) return value.getUTCHours()*60 + value.getUTCMinutes() + value.getUTCSeconds()/60;
  if (typeof value === 'number') return ((value % 1) + 1) % 1 * 1440;
  const match = text(value).match(/(?:^|[ T])(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!match) throw new Error('시간 형식 오류');
  const [hour, minute, second] = [Number(match[1]), Number(match[2]), Number(match[3] || 0)];
  if (hour > 23 || minute > 59 || second > 59) throw new Error('시간 범위 오류');
  return hour*60 + minute + second/60;
}

function isHoliday(record) {
  return text(record['근무스케줄']) !== '평일' || ['출근판정','퇴근판정'].some(field => /휴일(출근|퇴근|근무)/.test(text(record[field]).replace(/\s/g,'')));
}

function calculate(record) {
  const result = { overtime: null, night: null, deduction: null, warnings: [], status: '' };
  const holiday = isHoliday(record);
  let start = null, end = null;
  for (const field of ['출근시간','퇴근시간']) {
    try {
      const value = clock(record[field]);
      if (field === '출근시간') start = value; else end = value;
    } catch { result.warnings.push(`${field} 형식 오류`); }
  }
  if (text(record['출근판정']).includes('결근')) {
    result.status = '결근';
    if (start !== null || end !== null) result.warnings.push('결근 판정과 출퇴근 기록 불일치');
  } else if (start === null && end === null && holiday && text(record['출근판정']) === '휴일') {
    result.status = '휴일';
  } else if (start === null || end === null) {
    result.status = '확인 필요';
    if (start === null) result.warnings.push('출근 기록 누락');
    if (end === null) result.warnings.push('퇴근 기록 누락');
    if (start === null && end !== null && !result.warnings.some(w => w.includes('형식 오류'))) {
      const overtime = halfHours(overlap(rules.overtimeStart,end,rules.overtimeStart,rules.nightStart));
      const night = truncate(Math.max(0,end-rules.nightStart)/60);
      if (overtime > 0) result.overtime = overtime;
      if (night > 0) result.night = night;
    }
  } else if (end < start) {
    result.status = '확인 필요';
    result.warnings.push('퇴근이 출근보다 빠름: 익일 퇴근 여부 확인');
  } else {
    const effective = Math.max(start,rules.start);
    const normal = overlap(effective,end,rules.start,rules.end) - overlap(effective,end,rules.lunchStart,rules.lunchEnd);
    const overtime = overlap(effective,end,rules.overtimeStart,rules.nightStart);
    result.overtime = halfHours(overtime + (holiday ? normal : 0));
    result.night = truncate(Math.max(0,end-Math.max(effective,rules.nightStart))/60);
    const late = holiday ? 0 : Math.max(0,start-rules.start);
    const early = holiday ? 0 : overlap(end,rules.end,rules.start,rules.end) - overlap(end,rules.end,rules.lunchStart,rules.lunchEnd);
    let outing = 0;
    if (text(record['외출시간'])) {
      try {
        outing = text(record['외출시간']).includes(':') ? clock(record['외출시간']) : Number(record['외출시간']);
        if (!Number.isFinite(outing) || outing < 0) throw new Error();
      } catch { outing = null; result.warnings.push('외출시간 형식 확인 필요'); }
    }
    result.deduction = outing === null ? null : truncate((late+early+outing)/60);
    result.status = holiday ? '휴일근무' : [late ? '지각' : '', early ? '조퇴' : ''].filter(Boolean).join('/') || '정상';
  }
  return result;
}

const excludedNotes = new Set(['평일','정상출근','정상퇴근','휴일','휴일출근','휴일퇴근','휴일근무','연장근무','연장퇴근','연장','조퇴']);
function cleanNote(value) {
  return text(value).split(/[/,;·]/).map(s=>s.trim()).filter(s=>s && !excludedNotes.has(s.replace(/\s/g,''))).join(' / ');
}

function dateKey(value) {
  if (value instanceof Date) return value.toISOString().slice(0,10);
  const key = text(value).slice(0,10).replace(/[./]/g,'-');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(key) || new Date(key+'T00:00:00Z').toISOString().slice(0,10) !== key) throw new Error(`날짜 형식 확인: ${value}`);
  return key;
}
function dates(start,end) {
  start=dateKey(start); end=dateKey(end);
  if (start>end) throw new Error('종료일은 시작일 이후여야 합니다.');
  if ((Date.parse(end)-Date.parse(start))/86400000>366) throw new Error('확인 기간은 최대 1년으로 선택해주세요.');
  const output=[];
  for(let t=Date.parse(start);t<=Date.parse(end);t+=86400000) output.push(new Date(t).toISOString().slice(0,10));
  return output;
}

function parseTeams(input) {
  const mapping = new Map();
  input.replace(/^\uFEFF/,'').split(/\r?\n/).forEach((raw,index)=>{
    const line=raw.trim();
    if (!line || line.startsWith('#')) return;
    const separator=line.search(/[:：]/);
    if(separator<0) throw new Error(`작업반 설정 ${index+1}행: 작업반명:이름 형식으로 입력해주세요.`);
    const team=line.slice(0,separator).trim();
    if(!team || team.length>31 || /[\\/?*\[\]:]/.test(team) || /^'|'$/.test(team)) throw new Error(`작업반 설정 ${index+1}행: 사용할 수 없는 시트명입니다.`);
    const members=line.slice(separator+1).split(/[,，]/).map(s=>s.trim()).filter(Boolean);
    if(!members.length) throw new Error(`작업반 설정 ${index+1}행: 작업자 이름이 없습니다.`);
    for(const name of members) {
      if(mapping.has(name)) throw new Error(`작업반 설정 중복 이름: ${name}`);
      mapping.set(name,team);
    }
  });
  if(!mapping.size) throw new Error('작업반 설정에 등록된 작업자가 없습니다.');
  return mapping;
}

function prepare(records,start,end,teams=null) {
  const allDays=dates(start,end);
  const employees=new Map();
  for(const record of records) {
    const day=dateKey(record['근무일자']);
    if(day<start || day>end) continue;
    const name=text(record['이름']), id=text(record['사원번호']);
    if(!name) throw new Error(`${day}: 직원 이름이 없습니다.`);
    const key=JSON.stringify([id,name]);
    if(!employees.has(key)) employees.set(key,{name,id,records:new Map()});
    const employee=employees.get(key);
    if(employee.records.has(day)) throw new Error(`중복 근태: ${name} ${day}`);
    employee.records.set(day,record);
  }
  if(!employees.size) throw new Error('기간 내 직원 데이터가 없습니다.');
  const names=[...employees.values()].map(e=>e.name);
  if(teams && new Set(names).size!==names.length) throw new Error('동명이인이 있습니다. 이름 기반 작업반 설정을 적용할 수 없습니다.');
  const sheets=new Map();
  let warningCount=0;
  for(const employee of employees.values()) {
    const holidays=[];
    const rows=allDays.map(day=>{
      const record=employee.records.get(day);
      if(!record) { warningCount++; return [day,employee.name,null,null,null,'원본 데이터 없음']; }
      const result=calculate(record);
      const schedule=text(record['근무스케줄']);
      if(schedule && schedule!=='평일' && !/연차|휴가|반차|병가/.test(schedule)) holidays.push(day);
      const notes=[...new Set(['출근판정','퇴근판정','수정 사유','사용자정의 1'].map(k=>cleanNote(record[k])).filter(Boolean))];
      if(/연차|휴가|반차|병가/.test(schedule) && !notes.includes(schedule)) notes.push(schedule);
      if(result.warnings.length) { notes.unshift('확인 필요: '+result.warnings.join('; ')); warningCount++; }
      return [day,employee.name,result.overtime,result.night,result.deduction,notes.join(' / ')];
    });
    const sheetName=teams ? teams.get(employee.name)||'미지정' : `${employee.name}_${employee.id || sheets.size+1}`;
    if(!sheets.has(sheetName)) sheets.set(sheetName,{name:sheetName,rows:[],holidays:[],members:[]});
    const sheet=sheets.get(sheetName);
    sheet.members.push(employee.name); sheet.rows.push(...rows); sheet.holidays.push(...holidays);
  }
  return {start,end,sheets:[...sheets.values()],employeeCount:employees.size,warningCount};
}

function suggestPeriod(records,filename) {
  const sorted=records.map(r=>dateKey(r['근무일자'])).sort();
  if(!sorted.length) throw new Error('근태 데이터가 없습니다.');
  let start=sorted[0],end=sorted.at(-1);
  const m=filename.match(/(\d{1,2})월\s*(\d{1,2})일\s*[~～-]\s*(\d{1,2})월\s*(\d{1,2})일/);
  if(m) {
    const [,sm,sd,em,ed]=m.map(Number), year=Number(start.slice(0,4));
    const a=`${year}-${String(sm).padStart(2,'0')}-${String(sd).padStart(2,'0')}`;
    const b=`${year+(em<sm || em===sm && ed<sd ? 1:0)}-${String(em).padStart(2,'0')}-${String(ed).padStart(2,'0')}`;
    try { dates(a,b); if(a<=start && end<=b) { start=a;end=b; } } catch { /* 잘못된 파일명은 실제 날짜로 판단 */ }
  }
  return {start,end};
}
module.exports={clock,halfHours,truncate,calculate,cleanNote,dateKey,dates,parseTeams,prepare,suggestPeriod};
