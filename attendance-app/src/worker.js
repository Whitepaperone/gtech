const {parentPort,workerData}=require('node:worker_threads');
const excel=require('./excel');
(async()=>{
  try {
    const result=workerData.action==='inspect'
      ? await excel.inspectSource(workerData.source)
      : await excel.saveReport(workerData.options,(percent,text)=>parentPort.postMessage({type:'progress',percent,text}));
    parentPort.postMessage({type:'done',result});
  } catch(error) { parentPort.postMessage({type:'error',message:error.message}); }
})();
