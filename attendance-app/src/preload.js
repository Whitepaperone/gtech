const {contextBridge,ipcRenderer}=require('electron');
contextBridge.exposeInMainWorld('attendance',{
  initial:()=>ipcRenderer.invoke('initial'),
  chooseSource:()=>ipcRenderer.invoke('choose-source'),
  chooseTeams:()=>ipcRenderer.invoke('choose-teams'),
  clearTeams:()=>ipcRenderer.invoke('clear-teams'),
  save:period=>ipcRenderer.invoke('save',period),
  onProgress:callback=>{ ipcRenderer.on('progress',(_event,message)=>callback(message)); },
});
