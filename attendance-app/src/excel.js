// 원본 읽기와 출력 표 모양을 수정하는 파일입니다. 계산은 core.js에 있습니다.
const ExcelJS = require('exceljs');
const fs = require('node:fs/promises');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const { dates, dateKey, suggestPeriod, prepare, parseTeams } = require('./core');
const rules = require('./rules');

function valueOf(cell) {
  const value=cell.value;
  if(value && typeof value==='object' && !(value instanceof Date)) {
    if('result' in value) return value.result;
    if(value.richText) return value.richText.map(part=>part.text).join('');
    return value.text ?? '';
  }
  return value ?? '';
}

async function readRecords(filename) {
  const workbook=new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filename);
  const records=[];
  const required=['근무일자','근무스케줄','출근시간','퇴근시간','출근판정','퇴근판정','이름'];
  for(const sheet of workbook.worksheets) {
    let headers=null;
    sheet.eachRow(row=>{
      if(!headers) {
        const found=new Map();
        row.eachCell((cell,col)=>{ const text=String(valueOf(cell)).trim(); if(text) found.set(text,col); });
        if(!found.has('근무일자')) return;
        for(const name of required) if(!found.has(name)) throw new Error(`${sheet.name}: 필수 헤더 누락 (${name})`);
        headers=found;
        return;
      }
      const record=Object.fromEntries([...headers].map(([name,col])=>[name,valueOf(row.getCell(col))]));
      if(!record['근무일자']) return;
      if(typeof record['근무일자']==='number') {
        const epoch=workbook.properties.date1904 ? Date.UTC(1904,0,1) : Date.UTC(1899,11,30);
        record['근무일자']=new Date(epoch+Math.floor(record['근무일자'])*86400000);
      }
      record['근무일자']=dateKey(record['근무일자']);
      records.push(record);
    });
  }
  if(!records.length) throw new Error('근태 데이터가 없습니다. 원본 파일을 확인해주세요.');
  return records;
}

async function readTeams(filename) {
  const bytes=await fs.readFile(filename);
  let text;
  try { text=new TextDecoder('utf-8',{fatal:true}).decode(bytes); }
  catch { text=new TextDecoder('euc-kr').decode(bytes); }
  return parseTeams(text);
}

const thin={style:'thin',color:{argb:'FFCBD2DA'}};
const thick={style:'medium',color:{argb:'FF253342'}};
const border=()=>({top:{...thin},bottom:{...thin},left:{...thin},right:{...thin}});
const colName=number=>{ let out=''; for(;number;number=Math.floor((number-1)/26)) out=String.fromCharCode(65+(number-1)%26)+out; return out; };

function makeWorkbook(data) {
  const workbook=new ExcelJS.Workbook();
  workbook.creator='AttendanceApp';
  workbook.calcProperties.fullCalcOnLoad=true;
  const allDays=dates(data.start,data.end);
  const used=new Set();
  for(const source of data.sheets) {
    const base=source.name.replace(/[\\/?*\[\]:]/g,'_').slice(0,31);
    let name=base, count=1;
    while(used.has(name.toLowerCase())) name=base.slice(0,26)+'_'+(++count);
    used.add(name.toLowerCase());
    const sheet=workbook.addWorksheet(name,{views:[{showGridLines:false,state:'frozen',xSplit:1,ySplit:7}],properties:{tabColor:{argb:'FF284B63'}}});
    const people=new Map();
    for(const row of source.rows) {
      if(!people.has(row[1])) people.set(row[1],new Map());
      people.get(row[1]).set(row[0],row);
    }
    const last=7+allDays.length, total=last+1, endCol=1+4*people.size;
    sheet.getCell('A2').value='월간 근태 확인표';
    sheet.getCell('A2').font={name:'맑은 고딕',size:15,bold:true};
    sheet.getCell('A3').value=`${data.start} ~ ${data.end}   ${source.name}`;
    sheet.getCell('A4').value='단위: 시간. 지각·외출·조퇴는 합산, 야간은 22시 이후. 합계는 표시된 시간만 포함합니다.';
    sheet.getCell('A5').value='각자 날짜별 시간과 월 합계를 확인한 뒤 아래 확인란에 서명해주세요.';
    sheet.getColumn(1).width=12;
    const holidays=new Set(source.holidays);
    allDays.forEach((day,i)=>{
      sheet.getCell(i+8,1).value=new Date(day+'T00:00:00Z');
      sheet.getCell(i+8,1).numFmt='mm-dd';
      sheet.getRow(i+8).height=16;
    });
    sheet.getCell(total,1).value='월 합계';
    sheet.getCell(total+1,1).value='직원 확인';
    let offset=0;
    for(const [person,records] of people) {
      const firstCol=2+offset*4;
      sheet.getCell(6,firstCol).value=person;
      ['연장','야간','지각·외출·조퇴','비고'].forEach((title,j)=>{
        sheet.getCell(7,firstCol+j).value=title;
        sheet.getColumn(firstCol+j).width=[7,7,12,19][j];
      });
      allDays.forEach((day,i)=>{
        const values=records.get(day)?.slice(2) || [null,null,null,'원본 데이터 없음'];
        values.forEach((value,j)=>{
          const cell=sheet.getCell(i+8,firstCol+j);
          cell.value=value;
          cell.alignment={vertical:'middle',horizontal:j===3?'left':'right',wrapText:j===3};
          if(j<3) cell.numFmt='0.00;-0.00;;';
        });
      });
      for(let j=0;j<3;j++) {
        const col=colName(firstCol+j);
        // 캐시도 표시된 0.01시간 단위로 합산합니다. Excel에서 편집하면 SUM 수식이 재계산됩니다.
        const cents=allDays.reduce((sum,day)=>sum+Math.round((records.get(day)?.[2+j] || 0)*100),0);
        sheet.getCell(total,firstCol+j).value={formula:`SUM(${col}8:${col}${last})`,result:cents/100};
        sheet.getCell(total,firstCol+j).numFmt='0.00';
      }
      const warnings=allDays.filter(day=>!records.has(day) || /확인 필요|원본 데이터 없음/.test(records.get(day)[5])).length;
      sheet.getCell(total,firstCol+3).value=warnings;
      sheet.getCell(total,firstCol+3).numFmt='"확인 필요 "0"일"';
      sheet.getCell(total+1,firstCol).value='확인 서명:';
      const noteCol=colName(firstCol+3);
      sheet.addConditionalFormatting({ref:`${noteCol}8:${noteCol}${last}`,rules:[{type:'expression',formulae:[`OR(ISNUMBER(SEARCH("확인 필요",${noteCol}8)),ISNUMBER(SEARCH("원본 데이터 없음",${noteCol}8)))`],style:{font:{color:{argb:'FFA61B1B'},bold:true}}}]});
      offset++;
    }
    for(let row=6;row<=total+1;row++) for(let col=1;col<=endCol;col++) {
      const cell=sheet.getCell(row,col);
      cell.font={name:'맑은 고딕',size:9,color:{argb:'FF253342'},bold:[6,7,total].includes(row)};
      cell.border=border();
      if([6,7,total,total+1].includes(row)||col===1) cell.alignment={horizontal:'center',vertical:'middle',wrapText:true};
      if(row>=8 && row<=last) {
        const day=allDays[row-8], week=new Date(day+'T00:00:00Z').getUTCDay();
        if(week===0||week===6||holidays.has(day)) cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFEAF0F6'}};
      }
    }
    sheet.mergeCells('A6:A7'); sheet.getCell('A6').value='날짜';
    for(let i=0;i<people.size;i++) {
      const a=2+i*4,b=a+3;
      sheet.mergeCells(6,a,6,b);
      sheet.mergeCells(total+1,a,total+1,b);
      for(let row=6;row<=total+1;row++) {
        for(const [col,edge] of [[a,'left'],[b,'right']]) {
          const cell=sheet.getCell(row,col);
          cell.border={...cell.border,[edge]:{...thick}};
        }
      }
    }
    for(const [row,height] of [[6,23],[7,27],[total,23],[total+1,26]]) sheet.getRow(row).height=height;
    sheet.pageSetup={paperSize:9,orientation:'landscape',scale:85,fitToPage:false,
      printArea:`A1:${colName(endCol)}${total+1}`,printTitlesRow:'1:7',printTitlesColumn:'A:A',
      margins:{left:.2,right:.2,top:.25,bottom:.25,header:.1,footer:.1}};
    // ExcelJS에는 열 페이지 나눔 API가 없으므로 아래 저장 단계에서 OOXML에 삽입합니다.
    sheet._attendancePageBreaks=[];
    for(let i=rules.peoplePerPage;i<people.size;i+=rules.peoplePerPage) sheet._attendancePageBreaks.push(1+i*4);
  }
  return workbook;
}

async function inspectSource(source) {
  const records=await readRecords(source);
  return {...suggestPeriod(records,path.basename(source)),records:records.length,employees:new Set(records.map(r=>JSON.stringify([r['사원번호'],r['이름']]))).size};
}

async function saveReport({source,start,end,destination,teamsPath},progress=()=>{}) {
  if(path.resolve(source).toLowerCase()===path.resolve(destination).toLowerCase()) throw new Error('원본과 다른 저장 파일을 선택해주세요.');
  if(teamsPath && path.resolve(teamsPath).toLowerCase()===path.resolve(destination).toLowerCase()) throw new Error('작업반 설정 파일과 다른 저장 파일을 선택해주세요.');
  progress(10,'근태 원본을 읽고 있습니다.');
  const records=await readRecords(source);
  const teams=teamsPath ? await readTeams(teamsPath) : null;
  progress(35,'직원별 근무시간을 계산하고 있습니다.');
  const data=prepare(records,start,end,teams);
  progress(60,'월간 근태 확인표를 만들고 있습니다.');
  const workbook=makeWorkbook(data);
  await fs.mkdir(path.dirname(destination),{recursive:true});
  const staging=path.join(path.dirname(destination),`.attendance-${randomUUID()}.xlsx`);
  try {
    await workbook.xlsx.writeFile(staging);
    // 지원되지 않는 열 페이지 나눔만 표준 XLSX XML에 추가합니다.
    const JSZip=require('jszip');
    const zip=await JSZip.loadAsync(await fs.readFile(staging));
    for(const [index,sheet] of workbook.worksheets.entries()) {
      const breaks=sheet._attendancePageBreaks;
      if(!breaks.length) continue;
      const entry=`xl/worksheets/sheet${index+1}.xml`;
      const xml=await zip.file(entry).async('string');
      const tag=`<colBreaks count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.map(id=>`<brk id="${id}" min="0" max="1048575" man="1"/>`).join('')}</colBreaks>`;
      const anchor=xml.includes('<drawing ') ? '<drawing ' : xml.includes('<extLst') ? '<extLst' : '</worksheet>';
      zip.file(entry,xml.replace(anchor,tag+anchor));
    }
    await fs.writeFile(staging,await zip.generateAsync({type:'nodebuffer',compression:'DEFLATE'}));
    progress(90,'저장 파일을 검증하고 있습니다.');
    const check=new ExcelJS.Workbook(); await check.xlsx.readFile(staging);
    if(check.worksheets.length!==data.sheets.length) throw new Error('엑셀 저장 검증에 실패했습니다.');
    await fs.rename(staging,destination);
  } finally { await fs.rm(staging,{force:true}); }
  progress(100,'저장 완료');
  return {employeeCount:data.employeeCount,warningCount:data.warningCount,sheetCount:data.sheets.length,destination};
}
module.exports={readRecords,readTeams,makeWorkbook,inspectSource,saveReport};
