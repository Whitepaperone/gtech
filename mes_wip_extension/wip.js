'use strict';
function normalizePart(value){return String(value??'').trim().toUpperCase().replace(/\s+/g,'')}
function parseWipWorksheet(sheet){
  const normalizeHeader = value => String(value??'').replace(/\s+/g,'').toUpperCase();
  const header=sheet.getRow(1);const columns={};
  header.eachCell({includeEmpty:false},(cell,index)=>{
    const name=normalizeHeader(cell.text);
    if(['품번','LOT유형','로트유형','전산수량'].includes(name)){
      const key=name==='로트유형'?'LOT유형':name;
      if(columns[key])throw Error(`중복된 열: ${key}`);
      columns[key]=index;
    }
  });
  for(const name of ['품번','LOT유형','전산수량'])if(!columns[name])throw Error(`첫 행에 ${name} 열이 없습니다.`);
  const totals=Object.create(null);let read=0;
  sheet.eachRow((row,index)=>{
    if(index===1)return;
    const type=normalizeHeader(row.getCell(columns['LOT유형']).text);
    if(!['재공','재공상태'].includes(type))return;
    const part=normalizePart(row.getCell(columns['품번']).text),cell=row.getCell(columns['전산수량']);
    const raw=cell.value;
    if(!part || raw===null || raw===undefined || typeof raw==='object' || typeof raw==='boolean')throw Error(`${index}행의 품번 또는 전산수량을 확인하세요.`);
    const text=String(raw).trim().replace(/,/g,'');const number=Number(text);
    if(!text||!Number.isFinite(number))throw Error(`${index}행 전산수량을 숫자로 읽을 수 없습니다.`);
    totals[part]=(totals[part]||0)+number;read++;
  });
  return {totals,read};
}
if(typeof module!=='undefined')module.exports={parseWipWorksheet,normalizePart};
