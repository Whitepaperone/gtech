'use strict';
(() => {
  if (window.__mesWipPanel || location.pathname.toLowerCase() !== '/rep/rep1712') return;
  window.__mesWipPanel = true;
  const old = document.getElementById('codex-wip-overlay');
  if (old) old.remove();

  const host = document.createElement('div');
  host.id = 'mes-wip-panel-host';
  host.style.cssText = 'position:fixed;right:12px;top:70px;z-index:2147483647;font-family:Arial,sans-serif';
  const shadow = host.attachShadow({mode:'open'});
  shadow.innerHTML = `<style>
    * { box-sizing:border-box } button, input { font:inherit } button { cursor:pointer }
    .open { border:0;border-radius:8px;padding:10px 14px;background:#176b55;color:white;font-weight:bold;box-shadow:0 3px 12px #0003 }
    .pane { width:min(420px,calc(100vw - 24px));height:min(680px,calc(100vh - 82px));min-height:250px;background:white;color:#183b31;border:1px solid #abc9bc;border-radius:10px;box-shadow:0 8px 28px #0003;display:flex;flex-direction:column;overflow:hidden;font-size:13px }
    [hidden] { display:none !important }
    header { flex:none;display:flex;align-items:center;justify-content:space-between;padding:12px 14px;background:#edf7f2;border-bottom:1px solid #d3e6dc }
    header strong { font-size:15px } .controls { flex:none;padding:10px 14px;border-bottom:1px solid #d3e6dc }
    .meta,.status,.hint { margin:5px 0;overflow-wrap:anywhere;line-height:1.4 }.meta {color:#46675b}.status {color:#175a48}.hint {color:#6c746f}
    input { display:block;max-width:100%;margin:7px 0 } .buttons {display:flex;gap:6px;flex-wrap:wrap} button.small {border:1px solid #aec8bb;background:#fff;color:#173a31;border-radius:5px;padding:5px 9px}
    .heading { flex:none;display:flex;justify-content:space-between;align-items:center;padding:8px 14px 3px }
    .list { flex:1;min-height:0;overflow:hidden;display:grid;grid-template-columns:repeat(2,minmax(0,1fr));grid-auto-rows:30px;align-content:start;padding:0 10px }
    .item {display:flex;justify-content:space-between;gap:4px;align-items:center;padding:4px;border-top:1px solid #edf1ef;white-space:nowrap;overflow:hidden}.part {overflow:hidden;text-overflow:ellipsis}.qty {flex:none;font-weight:bold}
    .footer {flex:none;padding:5px 14px 9px;color:#687b71;min-height:27px}
  </style>
  <button class="open" type="button">재공 열기</button>
  <section class="pane" hidden aria-label="재공 확인">
    <header><strong>품번별 재공 확인</strong><button class="small close" type="button">닫기 ✕</button></header>
    <div class="controls">
      <p class="meta"></p>
      <p class="hint">엑셀 갱신은 확장 프로그램 아이콘에서 할 수 있습니다. 품번이 없으면 0이 아닌 ‘확인 안 됨’으로 표시합니다.</p>
    </div>
    <div class="heading"><strong>현재 BOM 화면의 품번</strong><span class="count"></span></div>
    <div class="list"></div><div class="footer"></div>
  </section>`;
  document.body.append(host);
  const $ = selector => shadow.querySelector(selector);
  const pane = $('.pane'), opener = $('.open'), list = $('.list');
  let snapshot = null, timer;
  function setOpen(open, save = true) {
    pane.hidden = !open; opener.hidden = open;
    if (save) {
      try {
        chrome.storage.local.set({wipPanelOpen:open}).catch(() => {
          opener.textContent = '페이지 새로고침 필요';
          $('.meta').textContent = '확장 프로그램이 다시 시작되었습니다. BOM 페이지를 새로고침해 주세요.';
        });
      } catch (error) {
        opener.textContent = '페이지 새로고침 필요';
        if (open) {
          $('.meta').textContent = '확장 프로그램이 다시 시작되었습니다. BOM 페이지를 새로고침해 주세요.';
          return;
        }
      }
    }
    if (open) requestAnimationFrame(render);
  }
  opener.onclick = () => setOpen(true);
  $('.close').onclick = () => setOpen(false);
  function visibleParts() {
    const top = document.getElementById('gridContainerTop');
    if (!top) return [];
    const grids = top.matches('.dx-datagrid') ? [top] : [...top.querySelectorAll('.dx-datagrid')];
    const choices = [];
    for (const grid of grids) {
      const headers = [...grid.querySelectorAll('.dx-header-row')].map(row => [...row.querySelectorAll('td,th')]);
      const target = headers.find(cells => cells.some(cell => normalizePart(cell.innerText || cell.textContent) === '품번'));
      if (!target) continue;
      const index = target.findIndex(cell => normalizePart(cell.innerText || cell.textContent) === '품번');
      const parts = [...grid.querySelectorAll('.dx-data-row')].map(row => {
        const cells = [...row.querySelectorAll(':scope > td')];
        return cells.length === target.length ? cells[index]?.innerText?.trim() : '';
      }).filter(Boolean);
      if (parts.length) choices.push(parts);
    }
    return choices.length === 1 ? [...new Set(choices[0])] : [];
  }
  function render() {
    $('.meta').textContent = snapshot ? `저장된 파일: ${snapshot.filename} · 읽은 시각: ${snapshot.capturedAt} · 재공 ${snapshot.read}행` : '저장된 재공이 없습니다. 엑셀을 선택해 읽어주세요.';
    if (pane.hidden) return;
    const parts = visibleParts();
    $('.count').textContent = `${parts.length}개`;
    list.replaceChildren();
    const capacity = Math.max(0, Math.floor(list.clientHeight / 30) * 2);
    for (const part of parts.slice(0, capacity)) {
      const key = normalizePart(part), has = snapshot?.totals && Object.hasOwn(snapshot.totals, key);
      const item = document.createElement('div'), name = document.createElement('span'), qty = document.createElement('span');
      item.className = 'item'; name.className = 'part'; qty.className = 'qty';
      name.textContent = part; name.title = part;
      qty.textContent = has ? String(snapshot.totals[key]) : '확인 안 됨';
      item.append(name, qty); list.append(item);
    }
    const omitted = Math.max(0, parts.length - capacity);
    $('.footer').textContent = omitted ? `공간 부족으로 ${omitted}개 생략됨. BOM 표를 스크롤하면 다시 표시됩니다.` : (!parts.length ? 'BOM 표를 조회하면 현재 표시된 품번을 보여줍니다.' : 'BOM 표를 스크롤하면 목록이 따라 바뀝니다.');
  }
  function schedule() { clearTimeout(timer); timer = setTimeout(render, 100); }
  document.addEventListener('scroll', event => {
    const top = document.getElementById('gridContainerTop');
    if (top && (event.target === document || top.contains(event.target))) schedule();
  }, true);
  window.addEventListener('resize', schedule);
  new MutationObserver(records => {
    const top = document.getElementById('gridContainerTop');
    if (records.some(record => record.target === document.body || (top && top.contains(record.target)))) schedule();
  }).observe(document.body, {subtree:true, childList:true, characterData:true});
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === 'local' && changes.wipSnapshot) { snapshot = changes.wipSnapshot.newValue || null; render(); }
  });
  chrome.storage.local.get(['wipSnapshot','wipPanelOpen']).then(saved => {
    snapshot = saved.wipSnapshot || null; setOpen(saved.wipPanelOpen === true, false); render();
  });
})();
