// 일부 AI 코딩 도구의 Node 실행 환경에서도 앱 창으로 실행되게 합니다.
const {spawn}=require('node:child_process');
const path=require('node:path');
const env={...process.env};
delete env.ELECTRON_RUN_AS_NODE;
const child=spawn(require('electron'),[path.join(__dirname,'..')],{stdio:'inherit',env,windowsHide:true});
child.on('error',error=>{console.error(error.message);process.exitCode=1;});
child.on('exit',code=>{process.exitCode=code ?? 1;});
