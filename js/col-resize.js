/*
 * 表格欄寬可以用滑鼠拖曳調整（Hao 2026-12-22：太多欄位擠在一起、一直換行很難讀）
 *
 * 用法（使用者）：把滑鼠移到表頭兩欄之間的分隔線，游標變成 ↔ 就可以左右拖。
 *   - 調過的寬度會記在這台電腦的瀏覽器（localStorage 'pl-colw'），下次打開還是一樣。
 *   - 在分隔線上「雙擊」：這張表的欄寬全部還原成自動。
 *   - 表格變得比畫面寬時，表格下方可以左右捲動。
 *
 * 做法（程式）：零件、產品、衝突、ECN 四張主表的表頭每次重畫（例如點標題排序）後，
 *   在每個欄位標題右邊加一條看不見的「把手」。開始拖的那一刻，把整張表改成固定欄寬
 *   （table-layout: fixed），之後每欄就照設定的寬度顯示，不再由內容自動決定。
 *   app.js 不用改：這支程式自己盯著表頭有沒有重畫（MutationObserver）。
 */
(function () {
  'use strict';

  const TABLES = ['thParts', 'thProds', 'thConfs', 'thEcn'];   // 表頭（<thead>）的 id
  const KEY = 'pl-colw';
  const MIN_W = 40;

  const load = () => { try { return JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) { return {}; } };
  const save = all => { try { localStorage.setItem(KEY, JSON.stringify(all)); } catch (e) { /* 存不了就只有這次有效 */ } };

  // 欄位的代號：有 data-k 就用它（零件表），否則用原本第幾欄（data-ci，col-order.js 記的；欄位換過順序也認得）
  const colKey = (th, i) => th.dataset.k || th.dataset.ci || String(i);
  // 隱藏的欄位（col-order.js 加的 colhide）不算
  const headCells = thead => [...thead.querySelectorAll('tr:first-child > th')].filter(th => !th.classList.contains('colhide'));

  // 把整張表改成固定欄寬，寬度＝存過的值，沒存過的用現在畫面上的寬度
  function freeze(thead, saved) {
    const table = thead.closest('table');
    const ths = headCells(thead);
    // 沒存過的欄（例如之後新增的欄位、或表格還藏在別的分頁裡量不到寬度）給個預設寬度
    const widths = ths.map((th, i) => saved[colKey(th, i)] || th.getBoundingClientRect().width || 90);
    ths.forEach((th, i) => { th.style.width = Math.round(widths[i]) + 'px'; });
    table.style.tableLayout = 'fixed';
    table.style.width = Math.round(widths.reduce((a, b) => a + b, 0)) + 'px';
    table.classList.add('colfixed');
  }

  function unfreeze(thead) {
    const table = thead.closest('table');
    headCells(thead).forEach(th => { th.style.width = ''; });
    table.style.tableLayout = '';
    table.style.width = '';
    table.classList.remove('colfixed');
  }

  let justDragged = false;   // 拖完放開滑鼠時，不要順便觸發「點標題排序」

  function attach(thead) {
    const id = thead.id;
    const ths = headCells(thead);
    if (!ths.length) return;
    const all = load();
    const saved = all[id] || {};
    if (Object.keys(saved).length) freeze(thead, saved);

    ths.forEach((th, i) => {
      if (th.querySelector('.colgrip')) return;
      const grip = document.createElement('span');
      grip.className = 'colgrip';
      grip.title = '拖曳調整欄寬；雙擊還原這張表的欄寬';
      th.appendChild(grip);

      grip.addEventListener('mousedown', e => {
        e.preventDefault(); e.stopPropagation();
        const cur = load()[id] || {};
        if (!thead.closest('table').classList.contains('colfixed')) freeze(thead, cur);
        const startX = e.clientX, startW = th.getBoundingClientRect().width;
        const table = thead.closest('table');
        document.body.classList.add('colresizing');
        const move = ev => {
          const w = Math.max(MIN_W, Math.round(startW + ev.clientX - startX));
          th.style.width = w + 'px';
          table.style.width = Math.round(headCells(thead).reduce((a, h) => a + parseFloat(h.style.width || h.getBoundingClientRect().width), 0)) + 'px';
        };
        const up = () => {
          document.removeEventListener('mousemove', move);
          document.removeEventListener('mouseup', up);
          document.body.classList.remove('colresizing');
          const store = load();
          store[id] = store[id] || {};   // 保留隱藏欄位原本的寬度
          headCells(thead).forEach((h, j) => { store[id][colKey(h, j)] = Math.round(parseFloat(h.style.width)); });
          save(store);
          justDragged = true;
          setTimeout(() => { justDragged = false; }, 0);
        };
        document.addEventListener('mousemove', move);
        document.addEventListener('mouseup', up);
      });

      grip.addEventListener('click', e => e.stopPropagation());
      grip.addEventListener('dblclick', e => {
        e.preventDefault(); e.stopPropagation();
        const store = load(); delete store[id]; save(store);
        unfreeze(thead);
      });
    });
  }

  function start() {
    // 拖完放開時吞掉那一下 click（否則會被當成「點標題排序」）
    document.addEventListener('click', e => { if (justDragged && e.target.closest('th')) { e.stopPropagation(); e.preventDefault(); } }, true);
    TABLES.forEach(id => {
      const thead = document.getElementById(id);
      if (!thead) return;
      attach(thead);
      new MutationObserver(() => attach(thead)).observe(thead, { childList: true });
      // 欄位換順序或隱藏後，固定欄寬的表要重算總寬度
      thead.addEventListener('colorder:changed', () => {
        if (thead.closest('table').classList.contains('colfixed')) freeze(thead, load()[id] || {});
      });
    });
  }

  start();
})();
