/*
 * 表格欄位可以拖曳換順序（Hao 2026-12-23：截圖給 CM 時，只想露出需要的欄位。
 *   把要給廠商看的欄位全部拉到同一邊，只截那一塊；價格、未出貨台數等不必讓廠商看到）
 *
 * 用法（使用者）：
 *   - 換順序：按住欄位標題（文字的地方），拖到另一欄的左邊或右邊放開。
 *   - 表格右上方「↺ 還原欄位順序」：這張表的欄位回到原本的順序。
 *   - 順序記在這台電腦的瀏覽器（localStorage 'pl-colorder'），下次打開還是一樣。
 *   - 只影響畫面；匯出 Excel 還是原本的欄位順序。
 *
 * 做法（程式）：app.js 照原本的順序畫表格，這支程式等它畫完（MutationObserver），
 *   再把每一列的格子照使用者設定的順序重新排。
 *   每一欄第一次出現時，記下它原本是第幾欄（data-ci），之後不管怎麼排都認得出來。
 *   要在 col-resize.js 之前載入：欄寬程式用 data-ci 認欄位。
 *   （Hao 先不要「隱藏欄位」；程式裡保留了 hidden 設定和 colhide 樣式，之後要加選單很快）
 */
(function () {
  'use strict';

  const TABLES = ['thParts', 'thProds', 'thConfs', 'thEcn'];   // 表頭（<thead>）的 id；表身是同一個 <table> 的 <tbody>
  const KEY = 'pl-colorder';

  const load = () => { try { return JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) { return {}; } };
  const save = all => { try { localStorage.setItem(KEY, JSON.stringify(all)); } catch (e) { /* 存不了就只有這次有效 */ } };
  const getCfg = id => Object.assign({ order: [], hidden: [] }, load()[id] || {});   // hidden 目前沒有介面可以設定
  const setCfg = (id, cfg) => { const all = load(); all[id] = cfg; save(all); };

  // 欄位的代號：有 data-k 就用它（零件表），否則用原本第幾欄
  const keyOf = th => th.dataset.k || th.dataset.ci;
  const headRow = thead => thead.querySelector('tr');
  const label = th => th.textContent.replace(/\s*[▲▼]\s*$/, '').trim();

  // 一列格子：第一次看到時記下原本的位置
  function stamp(tr) {
    [...tr.children].forEach((c, i) => { if (c.dataset.ci === undefined) c.dataset.ci = String(i); });
  }

  // 照設定排出「原本第幾欄」的順序：存過的排前面，沒存過的（新欄位）照原本順序接在後面
  function orderedCis(thead, cfg) {
    const ths = [...headRow(thead).children].sort((a, b) => a.dataset.ci - b.dataset.ci);
    const byKey = new Map(ths.map(th => [keyOf(th), th.dataset.ci]));
    const out = cfg.order.filter(k => byKey.has(k)).map(k => byKey.get(k));
    ths.forEach(th => { if (!out.includes(th.dataset.ci)) out.push(th.dataset.ci); });
    const hidden = new Set(cfg.hidden.filter(k => byKey.has(k)).map(k => byKey.get(k)));
    return { out, hidden };
  }

  function arrangeRow(tr, n, plan) {
    if (tr.children.length !== n) return;          // 例如「沒有符合條件」那種跨整列的格子，不動
    stamp(tr);
    const cells = new Map([...tr.children].map(c => [c.dataset.ci, c]));
    plan.out.forEach(ci => { const c = cells.get(ci); if (c) { tr.appendChild(c); c.classList.toggle('colhide', plan.hidden.has(ci)); } });
  }

  function apply(thead) {
    const tr = headRow(thead);
    if (!tr) return;
    stamp(tr);
    const plan = orderedCis(thead, getCfg(thead.id));
    const n = tr.children.length;
    arrangeRow(tr, n, plan);
    const tbody = thead.parentElement.querySelector('tbody');
    if (tbody) [...tbody.rows].forEach(r => arrangeRow(r, n, plan));
    thead.dispatchEvent(new CustomEvent('colorder:changed'));   // 讓欄寬程式重算整張表的寬度
  }

  // ---- 拖曳換順序 ----------------------------------------------------
  let dragKey = null;

  function wireDrag(thead) {
    if (!headRow(thead)) return;   // 資料還沒載入，表頭是空的
    [...headRow(thead).children].forEach(th => {
      if (th.dataset.dragWired) return;
      th.dataset.dragWired = '1';
      th.draggable = true;
      th.addEventListener('dragstart', e => {
        if (e.target.closest('.colgrip')) { e.preventDefault(); return; }   // 拉的是欄寬把手，不是換順序
        dragKey = keyOf(th);
        e.dataTransfer.effectAllowed = 'move';
        try { e.dataTransfer.setData('text/plain', dragKey); } catch (err) { /* 舊瀏覽器 */ }
        th.classList.add('coldragging');
      });
      th.addEventListener('dragend', () => { dragKey = null; clearMarks(thead); th.classList.remove('coldragging'); });
      th.addEventListener('dragover', e => {
        if (dragKey === null) return;
        e.preventDefault();
        const after = e.clientX > th.getBoundingClientRect().left + th.offsetWidth / 2;
        clearMarks(thead);
        th.classList.add(after ? 'coldrop-after' : 'coldrop-before');
      });
      th.addEventListener('drop', e => {
        if (dragKey === null) return;
        e.preventDefault();
        const target = keyOf(th);
        const after = th.classList.contains('coldrop-after');
        clearMarks(thead);
        if (target === dragKey) return;
        const cfg = getCfg(thead.id);
        const plan = orderedCis(thead, cfg);
        const ciToKey = new Map([...headRow(thead).children].map(h => [h.dataset.ci, keyOf(h)]));
        const keys = plan.out.map(ci => ciToKey.get(ci)).filter(k => k !== dragKey);
        keys.splice(keys.indexOf(target) + (after ? 1 : 0), 0, dragKey);
        cfg.order = keys;
        setCfg(thead.id, cfg);
        apply(thead);
      });
    });
  }
  const clearMarks = thead => thead.querySelectorAll('.coldrop-before,.coldrop-after')
    .forEach(th => th.classList.remove('coldrop-before', 'coldrop-after'));

  // ---- 表格右上方「↺ 還原欄位順序」 ---------------------------------
  function addReset(thead) {
    const wrap = thead.closest('.tblwrap');
    if (!wrap || (wrap.previousElementSibling && wrap.previousElementSibling.classList.contains('coltools'))) return;
    const bar = document.createElement('div');
    bar.className = 'coltools';
    bar.innerHTML = '<span class="small">欄位順序：按住表頭拖曳</span><button type="button" class="sec colreset">↺ 還原欄位順序</button>';
    wrap.parentElement.insertBefore(bar, wrap);
    bar.querySelector('button').onclick = () => {
      const all = load(); delete all[thead.id]; save(all);
      apply(thead);
    };
  }

  function start() {
    TABLES.forEach(id => {
      const thead = document.getElementById(id);
      if (!thead) return;
      const tbody = thead.parentElement.querySelector('tbody');
      addReset(thead);
      const redo = () => { apply(thead); wireDrag(thead); };
      redo();
      new MutationObserver(redo).observe(thead, { childList: true });
      if (tbody) new MutationObserver(() => apply(thead)).observe(tbody, { childList: true });
    });
  }

  start();
})();
