const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs/promises');
const os=require('node:os');
const path=require('node:path');
const ExcelJS=require('exceljs');
const {makeWorkbook,saveReport,readRecords}=require('../src/excel');
const {prepare,parseTeams}=require('../src/core');
test('표시된 값 월 합계·가로 열·전체 테두리·직원 경계·주말 색상',async()=>{
  const base={'근무일자':'2026-09-28','이름':'홍길동','사원번호':'A1','근무스케줄':'평일','출근판정':'지각','퇴근판정':'정상퇴근','출근시간':'10:38','퇴근시간':'17:30'};
  const records=[base,{...base,'근무일자':'2026-09-29'},{...base,'이름':'김철수','사원번호':'A2'}];
  const data=prepare(records,'2026-09-28','2026-09-29',parseTeams('조립반:홍길동,김철수'));
  const workbook=makeWorkbook(data);
  const bytes=await workbook.xlsx.writeBuffer();
  const reopened=new ExcelJS.Workbook();await reopened.xlsx.load(bytes);
  const sheet=reopened.worksheets[0];
  assert.equal(sheet.getCell('B6').value,'홍길동');assert.equal(sheet.getCell('F6').value,'김철수');
  assert.equal(sheet.getCell('D8').value,2.13);assert.equal(sheet.getCell('D10').value.result,4.26);
  assert.equal(sheet.getCell('E8').border.right.style,'medium');assert.equal(sheet.getCell('F8').border.left.style,'medium');
  assert.equal(sheet.getCell('C8').border.left.style,'thin');assert.equal(sheet.getCell('E6').border.right.style,'medium');
});
test('원본 저장 보호 및 실제 파일 읽기/저장',async()=>{
  const dir=await fs.mkdtemp(path.join(os.tmpdir(),'attendance-test-'));
  try{
    const source=path.join(dir,'input.xlsx'),destination=path.join(dir,'output.xlsx');
    const w=new ExcelJS.Workbook(),s=w.addWorksheet('원본');
    s.addRow(['근무일자','이름','사원번호','근무스케줄','출근시간','퇴근시간','출근판정','퇴근판정']);
    s.addRow(['2026-09-28','홍길동','A1','평일','10:38','17:30','지각','정상퇴근']);
    await w.xlsx.writeFile(source);
    assert.equal((await readRecords(source)).length,1);
    await assert.rejects(saveReport({source,destination:source,start:'2026-09-28',end:'2026-09-28'}),/원본/);
    const result=await saveReport({source,destination,start:'2026-09-28',end:'2026-09-29'});
    assert.equal(result.warningCount,1);assert.equal(result.employeeCount,1);
    const check=new ExcelJS.Workbook();await check.xlsx.readFile(destination);
    assert.equal(check.worksheets[0].getCell('D8').value,2.13);
  }finally{await fs.rm(dir,{recursive:true,force:true});}
});
