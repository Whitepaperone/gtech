// 파일 대화상자와 앱 실행을 담당합니다. 계산은 core.js, 표 모양은 excel.js를 수정하세요.
const {app,BrowserWindow,ipcMain,dialog}=require('electron');
const {Worker}=require('node:worker_threads');
const path=require('node:path');
const fs=require('node:fs/promises');
let window,source=null,teamsPath=null,busy=false;

function runJob(job) {
  return new Promise((resolve,reject)=>{
    const worker=new Worker(path.join(__dirname,'worker.js'),{workerData:job});
    let settled=false;
    worker.on('message',message=>{
      if(message.type==='progress') window?.webContents.send('progress',message);
      else if(message.type==='done') { settled=true; resolve(message.result); }
      else if(message.type==='error') { settled=true; reject(new Error(message.message)); }
    });
    worker.on('error',reject);
    worker.on('exit',code=>{ if(!settled) reject(new Error(`처리 작업이 종료됐습니다 (${code}).`)); });
  });
}
const guarded=fn=>async(...args)=>{ try { return {ok:true,value:await fn(...args)}; } catch(error) { return {ok:false,error:error.message}; } };

async function loadDefaultTeams() {
  const beside=process.env.PORTABLE_EXECUTABLE_DIR || (app.isPackaged?path.dirname(app.getPath('exe')):path.join(__dirname,'..'));
  let remembered;
  try {
    const settings=JSON.parse(await fs.readFile(path.join(app.getPath('userData'),'settings.json'),'utf8'));
    if(settings.teamsPath===null) return;
    remembered=settings.teamsPath;
  } catch {}
  for(const candidate of [remembered,path.join(beside,'작업반설정.txt')].filter(Boolean)) {
    try { await require('./excel').readTeams(candidate); teamsPath=candidate; break; } catch {}
  }
}

app.whenReady().then(async()=>{
  // 배포 EXE도 GUI 없이 저장 동작을 점검할 수 있습니다.
  const testIndex=process.argv.indexOf('--self-test');
  if(testIndex>=0) {
    const [input,output]=process.argv.slice(testIndex+1);
    try {
      const excel=require('./excel'), period=await excel.inspectSource(input);
      const result=await excel.saveReport({source:input,destination:output,start:period.start,end:period.end});
      await fs.writeFile(output+'.json',JSON.stringify({ok:true,...result})); app.exit(0);
    } catch(error) { if(output) await fs.writeFile(output+'.json',JSON.stringify({ok:false,error:error.message})); app.exit(1); }
    return;
  }
  await loadDefaultTeams();
  window=new BrowserWindow({width:920,height:760,minWidth:800,minHeight:680,autoHideMenuBar:true,
    webPreferences:{preload:path.join(__dirname,'preload.js'),contextIsolation:true,nodeIntegration:false,sandbox:true}});
  window.webContents.setWindowOpenHandler(()=>({action:'deny'}));
  window.webContents.on('will-navigate',event=>event.preventDefault());
  window.on('close',event=>{ if(busy) event.preventDefault(); });
  await window.loadFile(path.join(__dirname,'index.html'));
});
app.on('window-all-closed',()=>app.quit());

ipcMain.handle('initial',()=>({teamsPath}));
ipcMain.handle('choose-source',guarded(async()=>{
  if(busy) throw new Error('저장이 끝난 뒤 다시 선택해주세요.');
  const chosen=await dialog.showOpenDialog(window,{title:'근태 원본 엑셀 선택',properties:['openFile'],filters:[{name:'Excel 통합 문서',extensions:['xlsx','xlsm']}]});
  if(chosen.canceled) return null;
  const candidate=chosen.filePaths[0];
  const info=await runJob({action:'inspect',source:candidate}); source=candidate;
  return {source,...info};
}));
ipcMain.handle('choose-teams',guarded(async()=>{
  if(busy) throw new Error('저장이 끝난 뒤 다시 선택해주세요.');
  const chosen=await dialog.showOpenDialog(window,{title:'작업반 설정 선택',properties:['openFile'],filters:[{name:'작업반 설정',extensions:['txt']}]});
  if(chosen.canceled) return null;
  await require('./excel').readTeams(chosen.filePaths[0]);
  teamsPath=chosen.filePaths[0];
  await fs.mkdir(app.getPath('userData'),{recursive:true});
  await fs.writeFile(path.join(app.getPath('userData'),'settings.json'),JSON.stringify({teamsPath}));
  return teamsPath;
}));
ipcMain.handle('clear-teams',guarded(async()=>{
  if(busy) throw new Error('저장이 끝난 뒤 다시 선택해주세요.');
  teamsPath=null;
  await fs.mkdir(app.getPath('userData'),{recursive:true});
  await fs.writeFile(path.join(app.getPath('userData'),'settings.json'),JSON.stringify({teamsPath:null}));
}));
ipcMain.handle('save',guarded(async(_event,period)=>{
  if(busy) throw new Error('이미 저장 중입니다.');
  if(!source) throw new Error('근태 원본 파일을 먼저 선택해주세요.');
  require('./core').dates(period.start,period.end);
  const timestamp=new Date().toISOString().replace(/[:.]/g,'-');
  const chosen=await dialog.showSaveDialog(window,{title:'근태 확인표 저장',defaultPath:path.join(path.dirname(source),`${path.parse(source).name}_직원근태확인표_${timestamp}.xlsx`),filters:[{name:'Excel 통합 문서',extensions:['xlsx']}]});
  if(chosen.canceled) return null;
  busy=true;
  try {
    const result=await runJob({action:'save',options:{source,teamsPath,...period,destination:chosen.filePath}});
    await dialog.showMessageBox(window,{type:result.warningCount?'warning':'info',title:'저장 완료',message:`${result.employeeCount}명 근태 확인표 저장 완료`,detail:`${result.destination}\n${result.warningCount?`비고 확인 필요: ${result.warningCount}건`:''}`});
    return result;
  } finally { busy=false; }
}));
