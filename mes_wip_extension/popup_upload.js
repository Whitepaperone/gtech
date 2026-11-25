'use strict';
const saved = document.getElementById('saved');
const status = document.getElementById('status');
function showSnapshot(snapshot) {
  saved.textContent = snapshot ? `저장된 파일: ${snapshot.filename}\n읽은 시각: ${snapshot.capturedAt}\n재공 ${snapshot.read}행` : '저장된 재공이 없습니다.';
  saved.style.whiteSpace = 'pre-wrap';
}
chrome.storage.local.get('wipSnapshot').then(value => showSnapshot(value.wipSnapshot));
chrome.storage.onChanged.addListener((changes, area) => {
  if (area === 'local' && changes.wipSnapshot) showSnapshot(changes.wipSnapshot.newValue);
});
document.getElementById('load').onclick = async () => {
  try {
    const file = document.getElementById('file').files[0];
    if (!file) throw Error('재고실사 엑셀 파일을 선택하세요.');
    if (file.size > 30 * 1024 * 1024) throw Error('엑셀 파일은 30MB 이하여야 합니다.');
    status.textContent = '엑셀을 읽는 중입니다…';
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await file.arrayBuffer());
    if (!workbook.worksheets.length) throw Error('시트가 없습니다.');
    const result = parseWipWorksheet(workbook.worksheets[0]);
    if (!result.read) throw Error('재공 행이 없습니다. 엑셀의 조회 조건을 확인하세요.');
    const snapshot = {...result, filename:file.name, capturedAt:new Date().toLocaleString('ko-KR')};
    await chrome.storage.local.set({wipSnapshot:snapshot});
    showSnapshot(snapshot);
    status.textContent = `재공 ${result.read}행, ${Object.keys(result.totals).length}개 품번을 저장했습니다.`;
  } catch (error) { status.textContent = `${error.message} 기존 저장값은 유지됩니다.`; }
};
document.getElementById('clear').onclick = async () => {
  if (!confirm('저장된 재공 엑셀 집계값을 지우시겠습니까?')) return;
  await chrome.storage.local.remove('wipSnapshot');
  showSnapshot(null); status.textContent = '저장된 재공을 지웠습니다.';
};
