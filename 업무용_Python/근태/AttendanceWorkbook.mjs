import fs from 'node:fs/promises';
import {pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
import path from 'node:path';
import os from 'node:os';
const dependencies = process.env.CODEX_SPREADSHEET_NODE_MODULES || path.join(os.homedir(), '.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules');
const require = createRequire(path.join(dependencies, '..', 'package.json'));
const {Workbook, SpreadsheetFile} = await import(pathToFileURL(require.resolve('@oai/artifact-tool')).href);
const [inputPath, outputPath, previewPath] = process.argv.slice(2);
if (!inputPath || !outputPath) throw new Error('사용법: node AttendanceWorkbook.mjs input.json output.xlsx [preview.png]');
const data = JSON.parse(await fs.readFile(inputPath, 'utf8'));
const wb = Workbook.create();
for (const [index, employee] of data.sheets.entries()) {
  const name = `${employee.name}_${employee.employeeId || index + 1}`.replace(/[\\/?*\[\]:]/g, '_').slice(0,31);
  const s = wb.worksheets.add(name);
  s.showGridLines = false;
  s.tabColor = '#284B63';
  const last = 7 + employee.rows.length;
  s.getRange(`A1:F${last+2}`).format.font = {name:'Arial',size:11,color:'#253342'};
  s.getRange(`A1:F${last+2}`).format.verticalAlignment = 'center';
  s.getRange('A2').values = [['근태 확인표']];
  s.getRange('A2').format.font = {size:16,bold:true};
  s.getRange('A3').values = [[`${data.start} ~ ${data.end}`]];
  s.getRange('A4').values = [[`직원: ${employee.name} (${employee.employeeId})`]];
  s.getRange('A5').values = [['단위: 시간. 야간은 22시 이후 근무입니다.']];
  s.getRange('A6').values = [['조퇴시간은 조퇴 당일 인정 근무시간입니다. 비고에 확인·수정 내용을 적어주세요.']];
  s.getRange('A7:F7').values = [['날짜','직원 이름','연장시간','야간시간','조퇴시간','비고']];
  s.getRange('A7:F7').format = {fill:'#284B63',font:{bold:true,color:'#FFFFFF'},horizontalAlignment:'center',rowHeight:30};
  const rows = employee.rows.map(r => [new Date(`${r[0]}T00:00:00Z`), ...r.slice(1)]);
  s.getRange(`A8:F${last}`).values = rows;
  s.getRange(`A8:A${last}`).setNumberFormat('yyyy-mm-dd');
  s.getRange(`C8:E${last}`).setNumberFormat('0.00');
  s.getRange(`C8:E${last}`).format.horizontalAlignment = 'right';
  s.getRange(`A8:F${last}`).format.rowHeight = 25;
  for (let r = 8; r <= last; r++) {
    if (r % 2 === 0) s.getRange(`A${r}:E${r}`).format.fill = '#F2F5F8';
  }
  s.getRange(`F8:F${last}`).format.fill = '#FFF8E6';
  s.getRange(`F8:F${last}`).conditionalFormats.add('containsText',{text:'확인 필요',format:{fill:'#FCE4E4',font:{color:'#A61B1B',bold:true}}});
  s.getRange(`F8:F${last}`).conditionalFormats.add('containsText',{text:'원본 데이터 없음',format:{font:{color:'#9C6500'}}});
  for (const [col,width] of [['A',16],['B',14],['C',12],['D',12],['E',12],['F',55]]) s.getRange(`${col}1:${col}${last+2}`).format.columnWidth=width;
  s.getRange(`F8:F${last}`).format.wrapText = true;
  s.freezePanes.freezeRows(7);
}
wb.recalculate();
console.log((await wb.inspect({kind:'region',sheetId:wb.worksheets.getItemAt(0).name,range:'A7:F15',maxChars:2200,tableMaxRows:9,tableMaxCols:6})).ndjson);
if (previewPath) {
  const preview = await wb.render({sheetName:wb.worksheets.getItemAt(0).name,range:'A1:F18',scale:1.5,format:'png'});
  await fs.writeFile(previewPath,new Uint8Array(await preview.arrayBuffer()));
}
const output = await SpreadsheetFile.exportXlsx(wb);
await output.save(outputPath);
console.log('직원_근태확인표.xlsx 저장 완료');
process.exitCode = 0;
