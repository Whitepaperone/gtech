const {inspectSource,saveReport}=require('../src/excel');
const path=require('node:path');
(async()=>{
  const [source,destination]=process.argv.slice(2);
  if(!source||!destination) throw new Error('사용법: node scripts/smoke.js 원본.xlsx 결과.xlsx');
  const period=await inspectSource(path.resolve(source));
  const result=await saveReport({source:path.resolve(source),destination:path.resolve(destination),start:period.start,end:period.end},(percent,text)=>console.log(`${percent}% ${text}`));
  console.log(JSON.stringify(result,null,2));
})().catch(error=>{console.error(error.message);process.exitCode=1;});
