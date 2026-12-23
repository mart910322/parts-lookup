/*
 * 畫面邏輯：篩選、五個分頁（零件／產品／衝突／ECN／說明）、細節側欄、匯出 Excel。
 * 資料從 PartsDataSource.load() 拿（見 data-source.js），這裡不管資料從哪來。
 *
 * 閱讀順序建議：
 *   1. start()          開頭：拿資料、整理、畫畫面
 *   2. filterParts()    篩選條件怎麼套用
 *   3. renderParts()    零件表格怎麼畫
 *   4. showPart()       點一列後的細節側欄
 *   5. exportExcel()    匯出
 */
(function () {
  'use strict';

  // ---------- 小工具 ----------
  const $ = id => document.getElementById(id);
  const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const fmt = v => (v === null || v === undefined || v === '') ? '' : (typeof v === 'number' ? (+v.toFixed(4)).toLocaleString() : String(v));
  const uniq = a => [...new Set(a.filter(x => x !== null && x !== undefined && x !== ''))].sort((x, y) => String(x).localeCompare(String(y)));
  const KEY_CATS_TEXT = 'IC／電晶體／MOSFET／二極體（含 TVS/ESD）';

  // ---------- 全域狀態 ----------
  let D;                 // 原始資料（資料契約的形狀）
  let PROD = {};         // project code → 產品
  let CONF = {};         // conflict_id → 衝突
  let BY_MPN = {};       // mpn_key → [零件]（跨 CM 對照用）
  let ECNC = {};         // ECN 變更 id → 變更（一列＝一筆料號變更）
  let BY_ECN = {};       // ECN 編號 → [變更]（同一份 ECN 的全部 WAS/IS 列）
  let PART_BY_ID = {};   // 零件 id → 零件
  let curParts = [], curProds = [], curConfs = [], curEcn = [];
  let page = 1;
  const PAGE_SIZE = 100;
  let sortKey = 'demand', sortDir = -1;   // 預設：未出貨需求大的排前面（Order List 決定優先順序）
  let currentTab = 'parts';

  // =====================================================================
  // 1. 開頭
  // =====================================================================
  function start() {
    setupTheme();   // 還沒有資料（選檔畫面）時也能切換深淺色
    PartsDataSource.load().then(data => {
      D = data;
      $('app').style.display = '';
      prepare();
      buildStatus();
      buildFilterOptions();
      bindEvents();
      buildHelp();
      refresh();
    }).catch(err => {
      $('app').style.display = 'none';
      $('loadError').style.display = 'block';
      $('loadError').textContent = err.message;
    });
  }

  // 資料進來後先做一些「查表」準備，之後篩選才快
  function prepare() {
    D.products.forEach(p => { PROD[p.code] = p; });
    D.conflicts.forEach(c => { CONF[c.conflict_id] = c; });
    D.ecn = D.ecn || [];   // 舊資料檔沒有 ECN → 當成空的
    D.ecn.forEach(c => {
      ECNC[c.id] = c; (BY_ECN[c.ecn] = BY_ECN[c.ecn] || []).push(c);
      c._kw = [c.ecn, c.pn, c.desc, c.reason, c.file, ...c.products.map(x => x.code)].join(' ').toUpperCase();
    });
    D.parts.forEach(p => {
      PART_BY_ID[p.id] = p;
      p.ecn_ids = p.ecn_ids || [];
      p._ecns = uniq(p.ecn_ids.map(id => (ECNC[id] || {}).ecn));   // 這顆料被哪幾份 ECN 動過（只算同產品）
      // 這顆料用在的產品裡，有幾個有未出貨訂單、需求合計多少
      p._active = p.uses.filter(u => (PROD[u.project] || {}).has_unshipped);
      p._demand = p._active.reduce((a, u) => a + (PROD[u.project].unshipped_qty || 0), 0);
      p._projects = p.uses.map(u => u.project);
      p._brands = uniq(p._projects.map(c => (PROD[c] || {}).brand));
      p._prices = uniq(p.uses.map(u => u.unit_price_usd).filter(v => typeof v === 'number'));
      p._life = lifecycleOf(p);
      p._kw = [p.cm_pn, p.name, p.description, p.mpn, p.manufacturer, p.category,
        ...p.uses.map(u => (u.description_sm || '') + ' ' + (u.description_quote || ''))].join(' ').toUpperCase();
      if (p.mpn_key) (BY_MPN[p.mpn_key] = BY_MPN[p.mpn_key] || []).push(p);
    });
  }

  // 生命週期風險：只有關鍵料才在檢查範圍內。網路查詢結果來自 staging/web_lifecycle.csv（step7 從快取填入）
  // 狀態：Active／NRND／Last Time Buy／EOL／需確認／查無資料／不查；空白＝未查詢。查無資料、未查詢都不等於沒風險
  function lifecycleOf(p) {
    if (!p.is_key) return { text: '—', cls: '', tip: '不在檢查範圍（只檢查 ' + KEY_CATS_TEXT + '）', rank: 0 };
    const w = p.mpn_key ? D.lifecycle[p.mpn_key] : null;
    if (w && w.status) {
      const s = w.status;
      const src = (w.checked_at ? '查詢日期 ' + w.checked_at : '') + (w.source_name ? '｜來源 ' + w.source_name : '') +
        (w.note ? '｜' + w.note : '');
      if (/EOL|NRND|PCN|LAST/i.test(s)) return { text: s, cls: 'b-bad', tip: src, rank: 4 };
      if (s === '需確認') return { text: s, cls: 'b-warn', tip: src, rank: 3 };
      if (s === 'Active') return { text: s, cls: 'b-ok', tip: src, rank: 1 };
      if (s === '查無資料') return { text: s, cls: 'b-warn', tip: '查過但公開網站找不到，不代表沒有風險。' + src, rank: 2 };
      if (s === '不查') return { text: '不查', cls: 'b-gry', tip: w.note || '', rank: 1 };
      return { text: s, cls: 'b-gry', tip: src, rank: 1 };
    }
    if (!p.mpn) return { text: '無 MPN', cls: 'b-gry', tip: '拆不出 MPN，無法上網查。可在 mpn_review.csv 補正確 MPN', rank: 1 };
    return { text: '未查詢', cls: 'b-gry', tip: 'Not Verified：還沒輪到上網查（依未出貨需求排序，分批查）。未查詢 ≠ 沒有風險', rank: 1 };
  }

  // 網頁版本：每次推新的網頁殼到 GitHub 就加一號，並在下面記一行（Hao 2026-12-17：要知道自己在看哪一版）
  //   v0.1 2026-12-10 第一版原型
  //   v0.2 2026-12-16 GitHub 殼＋選資料檔、ECN 分頁
  //   v0.3 2026-12-17 ECN 新料 EOL 欄、機構／非關鍵料「只列不比對」、顯示網頁版本
  //   v0.4 2026-12-17 網頁圖示（懂製程）
  //   v0.7 2026-12-21 一鍵切中／英文（js/i18n.js）
  //   v0.8 2026-12-22 表格欄寬可以拖曳調整（js/col-resize.js）
//   v0.9 2026-12-23 表格欄位可以拖曳換順序（js/col-order.js）
  const APP_VERSION = 'v0.9', APP_DATE = '2026-12-23';
  function buildStatus() {
    if ($('appVer')) $('appVer').textContent = `網頁 ${APP_VERSION}（${APP_DATE}）`;
    const m = D.meta || {};
    const src = PartsDataSource.info() || {};
    const day = iso => (iso || '').replace('T', ' ').slice(0, 16);
    $('dataStatus').innerHTML =
      `資料狀態：<span class="badge b-warn">${esc(m.data_status || '未知')}</span><br>` +
      `網頁 <b>${APP_VERSION}</b>（${APP_DATE}）· 資料檔：<b>${esc(src.fileName || '')}</b>` +
      (m.packed_at ? `（打包於 ${esc(day(m.packed_at))}）` : '') + '<br>' +
      (src.kind === 'picked' ? `<span style="opacity:.75">${src.saved === false
        ? '這個瀏覽器存不了資料（可能是無痕模式），下次要再選一次'
        : '已記在這個瀏覽器，下次自動載入'}</span><br>` : '') +
      `<button class="themebtn" id="btnPick" title="選另一個資料檔（例如 SharePoint 上更新的版本）">換資料</button> ` +
      (src.kind === 'picked' ? `<button class="themebtn" id="btnClear" title="刪掉存在這個瀏覽器裡的資料">清除</button>` : '');
    $('btnPick').onclick = PartsDataSource.pickNew;
    if ($('btnClear')) $('btnClear').onclick = PartsDataSource.clear;
  }

  // =====================================================================
  // 下拉選單：CM → 品牌 → 產品 連動
  // =====================================================================
  function fillSelect(id, items, allText) {
    const s = $(id), old = s.value;
    s.innerHTML = `<option value="">${allText || '全部'}</option>` +
      items.map(it => typeof it === 'string' ? `<option>${esc(it)}</option>` : `<option value="${esc(it.v)}">${esc(it.t)}</option>`).join('');
    if ([...s.options].some(o => o.value === old)) s.value = old;
  }

  function buildFilterOptions() {
    fillSelect('fCm', uniq(D.parts.map(p => p.cm)));
    fillSelect('fCat', uniq(D.parts.map(p => p.category)));
    cascade();
    fillSelect('fConfType', uniq(D.conflicts.map(c => c.conflict_type)));
  }

  function cascade() {
    const cm = $('fCm').value;
    let prods = D.products.filter(p => !cm || p.cm === cm);
    fillSelect('fBrand', uniq(prods.map(p => p.brand)));
    const br = $('fBrand').value;
    if (br) prods = prods.filter(p => p.brand === br);
    // 產品選單只列「有零件資料」的產品（有 SM 或報價單），其他產品在「產品」分頁看
    const withParts = new Set(D.parts.flatMap(p => p._projects));
    fillSelect('fProj', prods.filter(p => withParts.has(p.code)).sort((a, b) => a.code.localeCompare(b.code))
      .map(p => ({ v: p.code, t: p.code + (p.name ? ' – ' + p.name : '') + (p.has_unshipped ? '' : '（無未出貨）') })));
  }

  function F() {
    return {
      cm: $('fCm').value, brand: $('fBrand').value, proj: $('fProj').value, cat: $('fCat').value,
      scope: $('fScope').value, kw: $('fKw').value.trim().toUpperCase().split(/\s+/).filter(Boolean),
      order: $('fOrder').checked, key: $('fKey').checked, conf: $('fConf').checked, shared: $('fShared').checked,
      ecn: $('fEcn').checked, gap: $('fGap').checked,
    };
  }

  // =====================================================================
  // 2. 篩選
  // =====================================================================
  function filterParts() {
    const f = F();
    curParts = D.parts.filter(p => {
      if (f.cm && p.cm !== f.cm) return false;
      if (f.brand && !p._brands.includes(f.brand)) return false;
      if (f.proj && !p._projects.includes(f.proj)) return false;
      if (f.cat && p.category !== f.cat) return false;
      if (f.scope && !p.levels.includes(f.scope)) return false;
      // Order List 篩選：只看「至少用在一個有未出貨訂單的產品」的料。
      // 若已經指定了某個產品，就以那個產品為準（使用者明確要看它）。
      if (f.order && !f.proj && p._active.length === 0) return false;
      if (f.key && !p.is_key) return false;
      if (f.conf && p.conflict_ids.length === 0) return false;
      if (f.ecn && p._ecns.length === 0) return false;
      if (f.gap && !gapOf(p)) return false;
      if (f.shared && p.uses.length < 2) return false;
      if (f.kw.length && !f.kw.every(k => p._kw.includes(k))) return false;
      return true;
    });
    sortParts();
    page = 1;
  }

  // 每個欄位「排序時用的值」
  const SORT_VAL = {
    cm: p => p.cm, cm_pn: p => p.cm_pn, desc: p => p.name || p.description, category: p => p.category,
    mpn: p => p.mpn, maker: p => p.manufacturer, level: p => p.levels, used: p => p.uses.length,
    demand: p => p._demand, qty: p => qtyFor(p), price: p => priceFor(p),
    llt: p => (p.llt && typeof p.llt.weeks === 'number' ? p.llt.weeks : null), life: p => p._life.rank,
    conf: p => p.conflict_ids.length * 100 + p._ecns.length,
  };

  function sortParts() {
    const get = SORT_VAL[sortKey];
    curParts.sort((a, b) => {
      let x = get(a), y = get(b);
      if (x === y) return a.cm_pn.localeCompare(b.cm_pn);
      if (x === null || x === '' || x === undefined) return 1;
      if (y === null || y === '' || y === undefined) return -1;
      return (typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y))) * sortDir;
    });
    // 關鍵字完全等於料號或 MPN 的排最前面
    const kw = F().kw;
    if (kw.length === 1) {
      const exact = p => p.cm_pn.toUpperCase() === kw[0] || (p.mpn || '').toUpperCase() === kw[0];
      curParts.sort((a, b) => exact(b) - exact(a));
    }
  }

  // 選了某個產品時，數量／單價顯示該產品的；沒選就顯示「各產品的值」
  function useFor(p) { const proj = $('fProj').value; return proj ? p.uses.find(u => u.project === proj) : null; }
  function qtyFor(p) {
    const u = useFor(p);
    if (u) return u.qty;
    return p.uses.length === 1 ? p.uses[0].qty : null;
  }
  function priceFor(p) {
    const u = useFor(p);
    if (u) return u.unit_price_usd;
    return p._prices.length ? p._prices[0] : null;
  }

  function filterProducts() {
    const f = F(), hasSm = $('fHasSm').checked;
    curProds = D.products.filter(p => {
      if (f.cm && p.cm !== f.cm) return false;
      if (f.brand && p.brand !== f.brand) return false;
      if (f.proj && p.code !== f.proj) return false;
      if (f.order && !f.proj && !p.has_unshipped) return false;
      if (hasSm && !p.has_sm) return false;
      if (f.kw.length) {
        const t = (p.code + ' ' + p.name + ' ' + p.brand + ' ' + p.sm_file).toUpperCase();
        if (!f.kw.every(k => t.includes(k))) return false;
      }
      return true;
    }).sort((a, b) => (b.has_sm - a.has_sm) || (b.unshipped_qty - a.unshipped_qty) || a.code.localeCompare(b.code));
  }

  function filterConflicts() {
    const f = F(), t = $('fConfType').value;
    curConfs = D.conflicts.filter(c => {
      if (f.cm && c.cm !== f.cm) return false;
      if (f.brand && (PROD[c.project_code] || {}).brand !== f.brand) return false;
      if (f.proj && c.project_code !== f.proj) return false;
      if (f.order && !f.proj && !(PROD[c.project_code] || {}).has_unshipped) return false;
      if (t && c.conflict_type !== t) return false;
      if (f.kw.length) {
        const s = [c.item, c.value_a, c.value_b, c.project_code, c.hint].join(' ').toUpperCase();
        if (!f.kw.every(k => s.includes(k))) return false;
      }
      return true;
    });
  }

  function refresh() {
    filterParts(); filterProducts(); filterConflicts(); filterEcn();
    $('nParts').textContent = curParts.length.toLocaleString();
    $('nProds').textContent = curProds.length.toLocaleString();
    $('nConfs').textContent = curConfs.length.toLocaleString();
    $('nEcn').textContent = curEcn.length.toLocaleString();
    renderKpis(); renderPartsBanner(); renderPartsHead(); renderParts(); renderProducts(); renderConflicts(); renderEcn();
  }

  // =====================================================================
  // 上方數字卡
  // =====================================================================
  function renderKpis() {
    const ps = curParts;
    const cards = [
      [ps.length, '零件（CM 料號）', ''],
      [ps.filter(p => p.is_key).length, '關鍵料', 'info'],
      [ps.filter(p => p.conflict_ids.length).length, '有 ⚠ 衝突的料', 'bad'],
      [ps.filter(p => p._ecns.length).length, 'ECN 改過的料', 'warn'],
      [ps.filter(p => p.uses.length >= 2).length, '跨產品共用料', 'ok'],
      [new Set(ps.flatMap(p => p._projects)).size, '涉及產品數', 'gry'],
      [ps.filter(p => p.is_key && p._life.cls === 'b-bad').length, '關鍵料 EOL／NRND', 'bad'],
      [ps.filter(p => p.is_key && p._life.text === '需確認').length, '關鍵料 生命週期需確認', 'warn'],
      [ps.filter(p => p.is_key && p._life.text === '未查詢').length, '關鍵料 EOL／NRND 未查詢', 'warn'],
    ];
    $('kpis').innerHTML = cards.map(([v, l, k]) => `<div class="kpi ${k}"><div class="v">${v.toLocaleString()}</div><div class="l">${l}</div></div>`).join('');
  }

  // 選了某個產品時，上方顯示這個產品的狀況（例如「此 SM 未找到電子 BoM」）
  function renderPartsBanner() {
    const b = $('partsBanner'), proj = $('fProj').value;
    if (!proj || !PROD[proj]) { b.style.display = 'none'; return; }
    const p = PROD[proj];
    const msgs = [];
    msgs.push(`<b class="mono">${esc(p.code)}</b> ${esc(p.name)} · ${esc(p.brand)} · CM：${esc(p.cm || '未知')}`);
    msgs.push(p.has_unshipped ? `<span class="badge b-info">未出貨 ${fmt(p.unshipped_qty)} 台</span>` : '<span class="badge b-gry">目前無未出貨訂單</span>');
    if (p.manual_status) msgs.push(`<span class="badge b-warn">${esc(p.manual_status)}</span>`);
    if (p.ebom_status && !p.ebom_status.startsWith('已讀到')) msgs.push(`<span class="badge b-warn">${esc(p.ebom_status)}</span>（下面只有 L1 料）`);
    else if (p.ebom_status) msgs.push(`<span class="small">電子 BoM：${esc(p.ebom_status)}</span>`);
    msgs.push(`<span class="small">SM：${esc(p.sm_file || '沒有')} ｜ 報價單：${esc(p.quote_file || '沒有')}</span>`);
    b.innerHTML = msgs.join(' &nbsp; ');
    b.style.display = '';
  }

  // =====================================================================
  // 3. 零件表格
  // =====================================================================
  const PART_COLS = [
    ['cm', 'CM'], ['cm_pn', 'CM 料號'], ['desc', '品名／描述'], ['category', '料別'], ['mpn', 'MPN（信心）'],
    ['maker', '製造商'], ['level', '層級'], ['used', '用在產品'], ["demand", "使用產品未出貨台數"], ['qty', '用量'],
    ['price', 'L1 單價 USD'], ['llt', 'LLT 交期'], ['life', 'EOL／NRND'], ['conf', '衝突／ECN'],
  ];

  function renderPartsHead() {
    $('thParts').innerHTML = '<tr>' + PART_COLS.map(([k, l]) =>
      `<th class="sortable" data-k="${k}">${l}${sortKey === k ? (sortDir > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('') + '</tr>';
    document.querySelectorAll('#thParts th').forEach(th => th.onclick = () => {
      const k = th.dataset.k;
      sortDir = sortKey === k ? -sortDir : (k === 'demand' || k === 'used' || k === 'conf' || k === 'life' ? -1 : 1);
      sortKey = k;
      sortParts(); page = 1; renderPartsHead(); renderParts();
    });
  }

  function confBadge(level) { return { '高': 'b-ok', '中': 'b-info', '低': 'b-warn', '無': 'b-bad' }[level] || 'b-gry'; }

  // 交期差距：網路（DigiKey 原廠標準交期）和 CM LLT 表差幾週以上就標出來。
  // 門檻預設 4 週（同 BoM Health Check），使用者可在篩選區改，記在這台電腦的瀏覽器。
  const GAP_DEFAULT = 4;
  function gapWeeks() {
    const v = parseFloat($('fGapWeeks').value);
    return isFinite(v) && v > 0 ? v : GAP_DEFAULT;
  }
  function gapOf(p) {
    const w = p.mpn_key ? D.lifecycle[p.mpn_key] : null;
    const a = p.llt ? p.llt.weeks : null, b = w ? parseFloat(w.web_lead_time_weeks) : NaN;
    if (typeof a !== 'number' || !isFinite(b)) return null;
    const d = b - a;
    if (Math.abs(d) < gapWeeks()) return null;
    return { diff: d, llt: a, web: b,
      text: (d > 0 ? '網路交期較長' : '網路交期較短') + `（網路 ${b} 週 vs LLT ${a} 週，差 ${Math.abs(d)} 週）` };
  }

  function lltText(llt) {
    if (!llt) return '';
    const parts = [];
    if (typeof llt.weeks === 'number') parts.push((llt.at_least ? '≥ ' : '') + llt.weeks + ' 週');
    if (llt.allocation) parts.push('<span class="badge b-warn">配額</span>');
    if (llt.eol) parts.push('<span class="badge b-bad">LLT 表寫 EOL</span>');
    return parts.join(' ');
  }

  function usedCell(p) {
    const codes = p.uses.map(u => {
      const pr = PROD[u.project] || {};
      return `<span class="${pr.has_unshipped ? '' : 'off'}" title="${pr.has_unshipped ? '未出貨 ' + fmt(pr.unshipped_qty) + ' 台' : '無未出貨訂單'}">${esc(u.project)}</span>`;
    });
    const shown = codes.slice(0, 6).join('') + (codes.length > 6 ? `<span class="small">…等 ${codes.length} 個</span>` : '');
    return `<div class="codes"><b>${p.uses.length}</b>：${shown}</div>`;
  }

  function renderParts() {
    const n = curParts.length, pages = Math.max(1, Math.ceil(n / PAGE_SIZE));
    page = Math.min(page, pages);
    const slice = curParts.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);
    $('tbParts').innerHTML = slice.length ? slice.map((p, i) => {
      const price = priceFor(p);
      const priceTxt = useFor(p) || p._prices.length <= 1 ? fmt(price) : fmt(p._prices[0]) + ' ～ ' + fmt(p._prices[p._prices.length - 1]);
      const q = qtyFor(p);
      return `<tr data-i="${(page - 1) * PAGE_SIZE + i}" class="${p._active.length ? '' : 'dim'}">
        <td>${esc(p.cm)}</td>
        <td class="mono"><b>${esc(p.cm_pn)}</b></td>
        <td>${esc(p.name)}${p.description && p.description !== p.name ? `<div class="small">${esc(p.description.slice(0, 90))}</div>` : ''}</td>
        <td>${esc(p.category)}${p.is_key ? ' <span class="badge b-info">關鍵</span>' : ''}</td>
        <td class="mono">${esc(p.mpn)}${p.mpn ? ` <span class="badge ${confBadge(p.mpn_confidence)}">${esc(p.mpn_confidence)}</span>` : (p.is_key ? '<span class="badge b-bad">無</span>' : '')}</td>
        <td>${esc(p.manufacturer)}</td>
        <td style="white-space:nowrap">${esc(p.levels)}</td>
        <td>${usedCell(p)}</td>
        <td class="num">${p._demand ? fmt(p._demand) : '<span class="small">無訂單</span>'}</td>
        <td class="num">${q === null || q === undefined ? (p.uses.length > 1 ? '<span class="small">見細節</span>' : '') : fmt(q)}</td>
        <td class="num">${priceTxt}</td>
        <td>${lltText(p.llt)}${(g => g ? ` <span class="badge b-warn" title="${esc(g.text)}">差 ${Math.abs(g.diff)} 週</span>` : '')(gapOf(p))}</td>
        <td><span class="badge ${p._life.cls}" title="${esc(p._life.tip)}">${esc(p._life.text)}</span></td>
        <td>${p.conflict_ids.length ? `<span class="badge b-bad conf" title="點開看細節">⚠ 衝突${p.conflict_ids.length > 1 ? ' ×' + p.conflict_ids.length : ''}</span>` : ''}${lltMpnBadge(p)}${ecnBadge(p)}</td>
      </tr>`;
    }).join('') : `<tr><td colspan="${PART_COLS.length}" class="empty">沒有符合條件的料${$('fOrder').checked ? '。（目前只看有未出貨訂單的產品，可以取消勾選「Order List 篩選」再找一次）' : ''}</td></tr>`;
    $('pager').innerHTML = `共 ${n.toLocaleString()} 筆 · 第 ${page}/${pages} 頁 <button class="sec" id="pv">‹ 上一頁</button><button class="sec" id="nx">下一頁 ›</button>`;
    $('pv').onclick = () => { if (page > 1) { page--; renderParts(); } };
    $('nx').onclick = () => { if (page < pages) { page++; renderParts(); } };
    document.querySelectorAll('#tbParts tr[data-i]').forEach(tr => tr.onclick = () => showPart(curParts[+tr.dataset.i]));
  }

  // =====================================================================
  // 產品／衝突／ECN 分頁：點欄位標題排序（和零件分頁一樣；2026-12-18 Hao 要求）
  // 沒點過就用原本的預設順序；點一次排、再點一次反過來；空白一律排最後
  // =====================================================================
  const TSORT = { prods: { i: -1, dir: 1 }, confs: { i: -1, dir: 1 }, ecn: { i: -1, dir: 1 } };
  const plain = h => String(h == null ? '' : h).replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
  const numOrStr = v => { if (typeof v === 'number') return v; const t = plain(v); const n = Number(t.replace(/,/g, '')); return t !== '' && !isNaN(n) ? n : t; };
  function tableSort(arr, getters, st) {
    if (st.i < 0 || !getters[st.i]) return;
    const g = getters[st.i];
    const vals = new Map(arr.map(r => [r, numOrStr(g(r))]));
    arr.sort((a, b) => {
      const x = vals.get(a), y = vals.get(b);
      if (x === y) return 0;
      if (x === '') return 1;
      if (y === '') return -1;
      return (typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true })) * st.dir;
    });
  }
  function sortHead(theadId, cols, getters, st, arr, rerender) {
    $(theadId).innerHTML = '<tr>' + cols.map((c, i) =>
      `<th class="sortable" data-i="${i}" title="點一下排序，再點一下反過來">${c}${st.i === i ? (st.dir > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('') + '</tr>';
    document.querySelectorAll('#' + theadId + ' th').forEach(th => th.onclick = () => {
      const i = +th.dataset.i;
      if (st.i === i) st.dir = -st.dir;
      else { st.i = i; const first = arr().map(r => numOrStr(getters[i](r))).find(v => v !== ''); st.dir = typeof first === 'number' ? -1 : 1; }
      rerender();
    });
  }
  const PROD_GET = [p => p.code, p => p.name, p => p.brand, p => p.cm, p => p.manual_status, p => p.unshipped_qty || '', p => p.po_count_12m || '',
    p => p.last_po_date, p => p.sm_file, p => p.sm_date, p => p.quote_file, p => p.l1_count, p => p.key_part_count, p => p.ebom_status,
    p => p.conflict_count || '', p => p.parse_notes];
  const CONF_GET = [c => c.conflict_id, c => c.project_code, c => c.cm, c => c.conflict_type, c => c.item, c => c.value_a,
    c => c.source_a, c => c.value_b, c => c.source_b, c => c.hint];
  const ECN_GET = [c => c.ecn, c => c.date, c => c.products.map(x => x.code).join(' '), c => secText(c.section), c => c.qty, c => c.pn,
    c => c.desc, c => newPartLife(c), c => linkCell(c), c => c.reason, c => c.file];

  // =====================================================================
  // 產品表格
  // =====================================================================
  function renderProducts() {
    const cols = ['Project', '產品名', '品牌', 'CM', '狀態', '未出貨台數', '近 12 月 PO', '最近 PO', 'Service Manual', 'SM 日期', 'L1 報價單', 'L1 料數', '關鍵料', '電子 BoM', '⚠ 衝突', '備註'];
    tableSort(curProds, PROD_GET, TSORT.prods);
    sortHead('thProds', cols, PROD_GET, TSORT.prods, () => curProds, renderProducts);
    $('tbProds').innerHTML = curProds.length ? curProds.map(p => `<tr data-p="${esc(p.code)}" class="${p.has_unshipped ? '' : 'dim'}">
      <td class="mono"><b>${esc(p.code)}</b></td><td>${esc(p.name)}</td><td>${esc(p.brand)}</td>
      <td>${esc(p.cm)}${p.cm_status && p.cm_status !== '單一' ? `<div class="small">${esc(p.cm_status)}</div>` : ''}</td>
      <td>${p.manual_status ? `<span class="badge b-warn" title="${esc(p.manual_note)}">${esc(p.manual_status)}</span>` : ''}</td>
      <td class="num">${p.unshipped_qty ? fmt(p.unshipped_qty) : ''}</td><td class="num">${p.po_count_12m || ''}</td><td>${esc(p.last_po_date)}</td>
      <td class="small">${p.sm_file ? esc(p.sm_file) : '<span class="badge b-gry">沒有 SM</span>'}${p.sm_source_code && p.sm_source_code !== p.code ? `<div>借用 ${esc(p.sm_source_code)} 的 SM</div>` : ''}</td>
      <td>${esc(p.sm_date)}</td><td class="small">${esc(p.quote_file)}</td>
      <td class="num">${fmt(p.l1_count)}</td><td class="num">${fmt(p.key_part_count)}</td>
      <td>${!p.ebom_status ? '' : p.ebom_status.startsWith('已讀到') ? `<span class="small">${esc(p.ebom_status)}</span>` : `<span class="badge b-warn">${esc(p.ebom_status)}</span>`}</td>
      <td class="num">${p.conflict_count ? `<span class="badge b-bad">⚠ ${p.conflict_count}</span>` : ''}</td>
      <td class="small">${esc(p.parse_notes)}</td></tr>`).join('')
      : `<tr><td colspan="${cols.length}" class="empty">沒有符合條件的產品</td></tr>`;
    document.querySelectorAll('#tbProds tr[data-p]').forEach(tr => tr.onclick = () => {
      $('fCm').value = ''; $('fBrand').value = ''; cascade();
      if (![...$('fProj').options].some(o => o.value === tr.dataset.p)) {
        alertBox(`${tr.dataset.p} 沒有零件資料（沒有 Service Manual／L1 報價單）。`);
        return;
      }
      $('fProj').value = tr.dataset.p; switchTab('parts'); refresh();
    });
  }

  // 不用瀏覽器的 alert()（會卡住頁面），改在畫面上方顯示一段提示
  function alertBox(msg) {
    const b = document.createElement('div');
    b.className = 'banner warn';
    b.textContent = msg;
    $('viewProds').prepend(b);
    setTimeout(() => b.remove(), 4000);
  }

  // =====================================================================
  // ECN（步驟 8）：SM 料旁的標記、ECN 分頁
  // =====================================================================
  // ECN 標記（2026-12-17 斷貨風險方向）：主標記看「ECN 有沒有換掉這顆關鍵料」；SM 沒跟上只當灰色備註
  // SM vs LLT 的 MPN 不同，但已人工確認只是寫法不同（config/mpn_confirmed.csv，Hao 逐顆確認）→ 灰色備註。沒確認的仍是紅色衝突
  function lltMpnBadge(p) {
    const n = p.llt_mpn_note;
    if (!n) return '';
    return ` <span class="badge b-gry" title="已人工確認${n.by ? '（' + esc(n.by) + '）' : ''}：MPN = ${esc(n.confirmed)}&#10;SM：${esc(n.sm)}（${esc(n.sm_file)}）&#10;LLT：${esc(n.llt)}（${esc(n.llt_file)}）">已確認：只是寫法不同</span>`;
  }
  function ecnBadge(p) {
    if (!p._ecns.length) return '';
    const notes = [];
    if (p.ecn_missing && p.ecn_missing.length) notes.push(` <span class="badge b-gry" title="ECN 新換上的料，在這個產品的 SM 裡找不到：${esc(p.ecn_missing.join('、'))}。只是備註：SM 沒跟上，不影響斷貨風險判斷">備註：SM 未含 ECN 新料 ×${p.ecn_missing.length}</span>`);
    if (p.ecn_rev) notes.push(` <span class="badge b-gry" title="${esc(p.ecn_rev)}。只是備註：SM 版本比 ECN 舊">備註：SM 版本較舊（${esc(p.ecn_rev.replace(/^版本：/, '').replace(/（.*$/, ''))}）</span>`);
    if (p.ecn_superseded && p.ecn_superseded.length) return ` <span class="badge b-gry" title="ECN 已把這顆料換掉（${esc(p.ecn_superseded.join('、'))}）。CM 實際在買的是新料；這顆料停產不一定有影響">已被 ECN 取代（${esc(p.ecn_superseded[0].replace(/（.*$/, ''))}）</span>` + notes.join('');
    const first = ECNC[p.ecn_ids[0]] || {};
    // 主標記只給「ECN 真的換到這顆料」的情況；只是 SM 沒跟上（掛在板子上的備註）就不給主標記
    const real = p.ecn_ids.some(id => { const l = ((ECNC[id] || {}).links || []).find(x => x.part_id === p.id && x.same_project); return l && !/^(SM 找不到|版本)/.test(l.match); });
    const main = !real ? '' :
      ` <span class="badge b-warn" title="ECN 換過這顆關鍵料（或加了替代料）。點開看 WAS/IS">⚠ ECN 已變更（${esc(first.ecn)}${first.date ? ', ' + esc(first.date) : ''}）${p._ecns.length > 1 ? ' 等 ' + p._ecns.length + ' 份' : ''}</span>`;
    return main + notes.join('');
  }
  const LIFE_CLS = s => ({ 'Active': 'b-ok', 'NRND': 'b-bad', 'Last Time Buy': 'b-bad', 'EOL': 'b-bad', '需確認': 'b-warn', '查無資料': 'b-warn' }[s] || 'b-gry');
  function newPartLife(c) {
    const w = c.new_part_life;
    if (!w) return '';
    if (!w.status) return '<span class="badge b-gry" title="ECN 新換上的料還沒上網查">未查詢</span>';
    return `<span class="badge ${LIFE_CLS(w.status)}" title="${esc(w.note || '')}${w.checked_at ? '（查詢日 ' + esc(w.checked_at) + '）' : ''}">${esc(w.status)}${w.weeks ? ' · ' + esc(w.weeks) + ' 週' : ''}</span>`;
  }
  const ECN_SEC = { WAS: '原本 WAS', IS: '改為 IS', IS_OR: '改為 IS（或）', DELETE: '刪除 DELETE', REMOVE: '刪除 REMOVE', ADD: '新增 ADD', ADD_OR: '新增（或）', CHANGE: '變更' };
  const secText = s => ECN_SEC[s] || (s ? s.replace('_OR', '（或）') : '（未標）');
  const secCls = s => /^(DELETE|REMOVE|WAS)/.test(s) ? 'b-bad' : /^(ADD|IS)/.test(s) ? 'b-ok' : 'b-gry';
  function prodTags(c) {
    return c.products.map(x => `<span class="mono">${esc(x.code)}</span>${x.has_sm ? '' : ' <span class="badge b-gry" title="不是錯誤：這個型號的 SM 還沒放進系統，放進來後重跑就會自動比對">此型號尚無 SM</span>'}`).join('、') || '<span class="small">（ECN 沒寫型號代碼）</span>';
  }
  function linkCell(c) {
    if (c.key_part === false) return `<span class="badge b-gry" title="只有關鍵料（IC、MOSFET、晶振、模組等）的換料會去對 SM、掛 ⚠">只列不比對 · ${esc(c.kind || '非關鍵料')}</span>`;
    if (!c.links.length) return '<span class="small">沒對到</span>';
    const same = c.links.filter(l => l.same_project), other = c.links.length - same.length;
    return (same.length ? `<span class="badge b-warn">同產品 ${same.length}</span> ` : '') +
      (other ? `<span class="small" title="其他產品也有這顆料，但不在這份 ECN 的影響型號裡，所以不標 ⚠">其他產品 ${other}</span>` : '');
  }
  function filterEcn() {
    const kw = $('fEcnKw').value.trim().toUpperCase().split(/\s+/).filter(Boolean);
    const onlyLinked = $('fEcnLinked').checked, proj = $('fProj').value;
    curEcn = D.ecn.filter(c => {
      if (proj && !c.products.some(x => x.code === proj)) return false;
      if (onlyLinked && !c.links.length) return false;
      if (kw.length && !kw.every(k => c._kw.includes(k))) return false;
      return true;
    }).sort((a, b) => (b.date || '').localeCompare(a.date || '') || a.ecn.localeCompare(b.ecn) || a.id.localeCompare(b.id));
  }
  const ECN_MAX = 500;
  function renderEcn() {
    const cols = ['ECN', '日期', '影響型號', '類型', '數量', '料號', '描述', '新料 EOL／交期', '對到系統裡的料', '變更原因', '來源 PDF'];
    tableSort(curEcn, ECN_GET, TSORT.ecn);
    sortHead('thEcn', cols, ECN_GET, TSORT.ecn, () => curEcn, renderEcn);
    const rows = curEcn.slice(0, ECN_MAX);
    $('tbEcn').innerHTML = rows.length ? rows.map((c, i) => `<tr data-i="${i}">
      <td class="mono"><b>${esc(c.ecn)}</b></td><td style="white-space:nowrap">${esc(c.date)}</td><td>${prodTags(c)}</td>
      <td><span class="badge ${secCls(c.section)}">${esc(secText(c.section))}</span></td><td class="num">${esc(c.qty)}</td>
      <td class="mono">${esc(c.pn)}</td><td class="small">${esc(c.desc)}</td><td>${newPartLife(c)}</td>
      <td>${linkCell(c)}</td><td class="small">${esc((c.reason || '').slice(0, 120))}</td><td class="small">${esc(c.file)}</td></tr>`).join('')
      : `<tr><td colspan="${cols.length}" class="empty">沒有符合條件的 ECN 變更${D.ecn.length ? '' : '（這份資料檔沒有 ECN 資料）'}</td></tr>`;
    $('ecnNote').textContent = curEcn.length > ECN_MAX ? `共 ${curEcn.length} 筆，畫面只顯示前 ${ECN_MAX} 筆；請加關鍵字縮小範圍，或匯出 Excel 看全部。` : '';
    document.querySelectorAll('#tbEcn tr[data-i]').forEach(tr => tr.onclick = () => showEcn(rows[+tr.dataset.i]));
  }
  // 一份 ECN 的全部變更列（WAS/IS 一起看才看得懂）
  function ecnBox(ecn, highlight) {
    const rows = BY_ECN[ecn] || [], c0 = rows[0] || {};
    return `<div class="ebox"><div class="t">⚠ ECN ${esc(ecn)} <span class="small">${esc(c0.date)} · ${esc(c0.file)}</span></div>
      <div class="small" style="margin-bottom:4px">影響型號：${c0.products ? prodTags(c0) : ''}</div>
      <table><thead><tr><th>類型</th><th>數量</th><th>料號</th><th>描述</th></tr></thead><tbody>
      ${rows.map(c => `<tr class="${highlight.has(c.id) ? 'hl' : ''}"><td><span class="badge ${secCls(c.section)}">${esc(secText(c.section))}</span></td><td>${esc(c.qty)}</td>
        <td class="mono">${esc(c.pn)}</td><td class="small">${esc(c.desc)} ${newPartLife(c)}</td></tr>`).join('')}</tbody></table>
      ${c0.reason ? `<div class="hint">變更原因：${esc(c0.reason)}</div>` : ''}
      <div class="hint">SM 的資料沒有被改動。請對照 SM 日期（${'${sm}'}）判斷 SM 是否已更新；用詞像「替代料」不一定只是加料，請看 WAS/IS 全文。</div></div>`;
  }
  function showEcn(c) {
    const linked = c.links.map(l => ({ l, p: PART_BY_ID[l.part_id] })).filter(x => x.p);
    $('dTitle').textContent = 'ECN ' + c.ecn;
    $('dBody').innerHTML = ecnBox(c.ecn, new Set([c.id])).replace('${sm}', 'SM 檔名見下方各產品') +
      `<h2>這一列對到系統裡的料：${linked.length ? linked.length + ' 筆' : '沒有'}</h2>` +
      (linked.length ? `<div class="tblwrap" style="max-height:none;border-radius:6px"><table class="click"><thead><tr><th>Project</th><th>同產品？</th><th>CM</th><th>CM 料號</th><th>描述</th><th>怎麼對到的</th><th>SM 檔</th></tr></thead>
        <tbody class="click">${linked.map((x, i) => { const u = x.p.uses.find(u => u.project === x.l.project) || {}; const pr = PROD[x.l.project] || {};
          return `<tr data-k="${i}"><td class="mono"><b>${esc(x.l.project)}</b></td><td>${x.l.same_project ? '<span class="badge b-warn">是，已標 ⚠</span>' : '<span class="small">否（不標）</span>'}</td>
          <td>${esc(x.p.cm)}</td><td class="mono">${esc(x.p.cm_pn)}</td><td class="small">${esc((x.p.description || '').slice(0, 80))}</td><td class="small">${esc(x.l.match)}</td>
          <td class="small">${esc(u.sm_file || pr.sm_file || '')}${pr.sm_date ? '（' + esc(pr.sm_date) + '）' : ''}</td></tr>`; }).join('')}</tbody></table></div>` :
        '<div class="small">可能是：這個型號的 SM 還沒放進系統、料號寫法不同、或這列不是料號（例如 PCB 檔名、韌體檔）。</div>');
    document.querySelectorAll('#dBody tr[data-k]').forEach(tr => tr.onclick = () => showPart(linked[+tr.dataset.k].p));
    $('drawer').classList.add('open'); $('mask').classList.add('on'); $('dBody').scrollTop = 0;
  }

  // =====================================================================
  // 衝突表格
  // =====================================================================
  function renderConflicts() {
    const cols = ['ID', 'Project', 'CM', '種類', '料號／項目', '一邊寫的', '來源（日期）', '另一邊寫的', '來源（日期）', '提示（僅供參考）'];
    tableSort(curConfs, CONF_GET, TSORT.confs);
    sortHead('thConfs', cols, CONF_GET, TSORT.confs, () => curConfs, renderConflicts);
    $('tbConfs').innerHTML = curConfs.length ? curConfs.map((c, i) => `<tr data-i="${i}">
      <td class="mono small">${esc(c.conflict_id)}</td><td class="mono">${esc(c.project_code)}</td><td>${esc(c.cm)}</td>
      <td><span class="badge b-bad">${esc(c.conflict_type)}</span></td><td class="mono">${esc(c.item)}</td>
      <td><span class="small">${esc(c.value_a_label)}：</span>${esc(c.value_a)}</td><td class="small">${esc(c.source_a)}${c.date_a ? '（' + esc(c.date_a) + '）' : ''}</td>
      <td>${c.value_b_label ? `<span class="small">${esc(c.value_b_label)}：</span>${esc(c.value_b)}` : ''}</td><td class="small">${esc(c.source_b)}${c.date_b ? '（' + esc(c.date_b) + '）' : ''}</td>
      <td class="small">${esc(c.hint)}</td></tr>`).join('')
      : `<tr><td colspan="${cols.length}" class="empty">沒有符合條件的衝突</td></tr>`;
    document.querySelectorAll('#tbConfs tr[data-i]').forEach(tr => tr.onclick = () => {
      const c = curConfs[+tr.dataset.i];
      const p = D.parts.find(x => x.id === c.part_id);
      if (p) showPart(p);
    });
  }

  // =====================================================================
  // 4. 細節側欄（點一個料）
  // =====================================================================
  function conflictBox(c) {
    const date = d => d ? `（${esc(d)}）` : '';
    return `<div class="cbox"><div class="t">⚠ 衝突：${esc(c.conflict_type)} <span class="small mono">${esc(c.conflict_id)} · ${esc(c.project_code)}</span></div>
      <table>
        <tr><td class="small">${esc(c.value_a_label)}</td><td><b>${esc(c.value_a)}</b></td><td class="small">${esc(c.source_a)}${date(c.date_a)}</td></tr>
        ${c.value_b_label ? `<tr><td class="small">${esc(c.value_b_label)}</td><td><b>${esc(c.value_b)}</b></td><td class="small">${esc(c.source_b)}${date(c.date_b)}</td></tr>` : ''}
      </table>
      ${c.hint ? `<div class="hint">提示（僅供參考，系統不判斷哪邊正確）：${esc(c.hint)}</div>` : ''}</div>`;
  }

  function showPart(p) {
    const life = p._life;
    const w = p.mpn_key ? D.lifecycle[p.mpn_key] : null;
    const kv = [
      ['CM／CM 料號', `${esc(p.cm)} · <span class="mono"><b>${esc(p.cm_pn)}</b></span> <span class="small">（CM 料號只在同一家 CM 內有意義）</span>`],
      ['品名', esc(p.name)],
      ['描述', esc(p.description)],
      ['料別', esc(p.category) + (p.is_key ? ' <span class="badge b-info">關鍵料</span>' : '')],
      ['MPN', p.mpn ? `<span class="mono">${esc(p.mpn)}</span> <span class="badge ${confBadge(p.mpn_confidence)}">信心：${esc(p.mpn_confidence)}</span>${p.mpn_note ? ` <span class="small">${esc(p.mpn_note)}</span>` : ''}${p.llt_mpn_note ? `<div class="small"><span class="badge b-gry">已確認：只是寫法不同</span> SM 寫「${esc(p.llt_mpn_note.sm)}」、LLT 寫「${esc(p.llt_mpn_note.llt)}」（${esc(p.llt_mpn_note.llt_file)}）${p.llt_mpn_note.by ? '，確認：' + esc(p.llt_mpn_note.by) : ''}</div>` : ''}` : (p.is_key ? '<span class="badge b-bad">拆不出 MPN</span>' : '–')],
      ['製造商', esc(p.manufacturer) || '–'],
      ['LLT 交期（CM 回報）', p.llt ? lltText(p.llt) + ` <span class="small">${esc(p.llt.source)}</span>` : '–'],
      ['EOL／NRND（網路查詢）', `<span class="badge ${life.cls}">${esc(life.text)}</span> <span class="small">${esc(life.tip)}</span>` +
        (w && w.evidence_url ? `<div class="small">依據：<a href="${esc(w.evidence_url)}" target="_blank" rel="noopener">${esc(w.source_name || '來源')}</a>${w.lookup_confidence ? '（對應信心：' + esc(w.lookup_confidence) + '）' : ''}${w.manufacturer_found ? '｜查到的原廠：' + esc(w.manufacturer_found) : ''}</div>` : '') +
        (w && w.priority_rank ? `<div class="small">網路查詢排序：第 ${w.priority_rank} 順位（依使用產品的未出貨台數）</div>` : '')],
      ['網路交期（DigiKey 原廠標準交期）', w && w.web_lead_time_weeks != null && w.web_lead_time_weeks !== '' ? `${esc(w.web_lead_time_weeks)} 週` +
        (gapOf(p) ? ` <span class="badge b-warn">${esc(gapOf(p).text)}</span>` : '') + ' <span class="small">不是 CM 實際下單交期</span>' : '–'],
      ['Running Change 郵件', '<button disabled title="第一版之後才做">搜尋相關郵件（尚未開放）</button>'],
    ];
    const others = p.mpn_key ? (BY_MPN[p.mpn_key] || []).filter(x => x !== p) : [];
    const confs = p.conflict_ids.map(id => CONF[id]).filter(Boolean);

    const useRows = p.uses.slice().sort((a, b) => ((PROD[b.project] || {}).unshipped_qty || 0) - ((PROD[a.project] || {}).unshipped_qty || 0)).map(u => {
      const pr = PROD[u.project] || {};
      const notes = [];
      if (u.qty_sm !== undefined && u.qty_quote !== undefined && u.qty_sm !== null && u.qty_quote !== null && u.qty_sm !== u.qty_quote) notes.push(`SM ${fmt(u.qty_sm)} / 報價單 ${fmt(u.qty_quote)}`);
      if (u.level.startsWith('L1') && !u.in_quote) notes.push('報價單沒有');
      if (u.level.startsWith('L1') && !u.in_sm) notes.push('SM 沒有');
      if (u.odd_qty) notes.push('數量有小數，照原文');
      if (u.regional_power_part) notes.push('區域電源料，不比對');
      if (u.description_quote && u.description_sm && u.description_quote !== u.description_sm) notes.push('報價單描述：' + u.description_quote);
      return `<tr class="${pr.has_unshipped ? '' : 'dim'}">
        <td class="mono"><b>${esc(u.project)}</b></td><td>${esc(pr.name)}</td><td>${esc(pr.brand)}</td>
        <td style="white-space:nowrap">${esc(u.level)}</td><td class="num">${fmt(u.qty)} <span class="small">${esc(u.unit)}</span></td>
        <td class="num">${fmt(u.unit_price_usd)}</td>
        <td class="mono small">${esc(u.l1_parents.join(' '))}</td>
        <td class="num">${pr.has_unshipped ? fmt(pr.unshipped_qty) : '<span class="small">無</span>'}</td>
        <td class="small">${esc(u.sm_file)}${u.page ? ' p.' + esc(u.page) : ''}${u.quote_file ? '<br>' + esc(u.quote_file) : ''}</td>
        <td class="small">${esc(notes.join('；'))}</td></tr>`;
    }).join('');

    $('dTitle').textContent = p.cm + ' · ' + p.cm_pn;
    $('dBody').innerHTML = `
      <div class="kv">${kv.map(([k, v]) => `<div>${k}</div><div>${v || '–'}</div>`).join('')}</div>
      ${confs.length ? `<h2>⚠ 衝突（${confs.length}）</h2>` + confs.map(conflictBox).join('') : ''}
      ${p._ecns.length ? `<h2>⚠ ECN 已變更（${p._ecns.length} 份）</h2>` + p._ecns.map(e => ecnBox(e, new Set(p.ecn_ids)).replace('${sm}',
        esc(uniq(p.uses.map(u => (PROD[u.project] || {}).sm_date ? u.project + ' SM ' + PROD[u.project].sm_date : '')).join('、') || '無'))).join('') : ''}
      <h2>Where-used：用在 ${p.uses.length} 個產品</h2>
      <div class="small" style="margin-bottom:6px">灰色＝該產品目前沒有未出貨訂單（仍列出，只是排在後面）。原始檔連結：之後接 SharePoint 時補上，現在先顯示檔名。</div>
      <div class="tblwrap" style="max-height:none;border-radius:6px"><table>
        <thead><tr><th>Project</th><th>產品名</th><th>品牌</th><th>層級</th><th>用量</th><th>L1 單價 USD</th><th>掛在哪個 L1 料</th><th>未出貨台數</th><th>來源檔</th><th>備註</th></tr></thead>
        <tbody>${useRows}</tbody></table></div>
      ${p.mpn_key ? `<h2>同一顆 MPN 的其他料號（跨 CM）：${others.length ? others.length + ' 筆' : '沒有'}</h2>
        ${others.length ? `<div class="tblwrap" style="max-height:none;border-radius:6px"><table class="click">
          <thead><tr><th>CM</th><th>CM 料號</th><th>MPN（信心）</th><th>描述</th><th>用在產品</th></tr></thead>
          <tbody class="click">${others.map((o, i) => `<tr data-o="${i}"><td>${esc(o.cm)}</td><td class="mono">${esc(o.cm_pn)}</td>
            <td class="mono">${esc(o.mpn)} <span class="badge ${confBadge(o.mpn_confidence)}">${esc(o.mpn_confidence)}</span></td>
            <td class="small">${esc(o.description.slice(0, 80))}</td><td class="mono">${esc(o._projects.join(' '))}</td></tr>`).join('')}</tbody></table></div>` : ''}` : ''}
    `;
    document.querySelectorAll('#dBody tr[data-o]').forEach(tr => tr.onclick = () => showPart(others[+tr.dataset.o]));
    $('drawer').classList.add('open'); $('mask').classList.add('on');
    $('dBody').scrollTop = 0;
  }
  function closeDrawer() { $('drawer').classList.remove('open'); $('mask').classList.remove('on'); }

  // =====================================================================
  // 5. 匯出 Excel（依目前分頁＋篩選條件）
  // =====================================================================
  function conditionSheet() {
    const f = F(), m = D.meta || {};
    const rows = [
      ['匯出時間', new Date().toLocaleString()], ['資料狀態', m.data_status], ['資料來源', m.data_source],
      ['中轉資料產生時間', m.staging_generated_at],
      ['CM', f.cm || '全部'], ['品牌', f.brand || '全部'], ['產品', f.proj || '全部'], ['料別', f.cat || '全部'],
      ['範圍', f.scope || '全部'], ['關鍵字', f.kw.join(' ')],
      ['只看有未出貨訂單的產品（Order List 篩選）', f.order ? '是' : '否'], ['只看關鍵料', f.key ? '是' : '否'],
      ['只看有衝突', f.conf ? '是' : '否'], ['只看 ECN 改過的料', f.ecn ? '是' : '否'], ['交期差距門檻（週）', gapWeeks()], ['只看交期差距大的料', f.gap ? '是' : '否'], ['只看共用料', f.shared ? '是' : '否'],
      ['說明', 'EOL／NRND「未查詢」＝還沒輪到上網查；「查無資料」＝公開網站找不到；兩者都不代表沒有風險。衝突只列出差異和來源，不判斷哪邊正確。'],
    ];
    return { name: '篩選條件', columns: ['項目', '內容'], rows };
  }

  const CONF_COLS = ['ID', 'Project', 'CM', '種類', '料號／項目', 'A 欄名', 'A 值', 'A 來源檔', 'A 日期', 'B 欄名', 'B 值', 'B 來源檔', 'B 日期', '提示'];
  const confRow = c => [c.conflict_id, c.project_code, c.cm, c.conflict_type, c.item, c.value_a_label, c.value_a, c.source_a, c.date_a,
    c.value_b_label, c.value_b, c.source_b, c.date_b, c.hint];
  const llt = p => !p.llt ? ['', '', ''] : [p.llt.weeks ?? '', (p.llt.at_least ? '至少' : '') + (p.llt.allocation ? ' 配額' : ''), p.llt.eol ? 'EOL' : ''];

  function exportExcel() {
    const today = new Date().toISOString().slice(0, 10);
    let sheets;
    if (currentTab === 'prods') {
      sheets = [{
        name: '產品', columns: ['Project', '產品名', '品牌', 'CM', 'CM 判斷', '人工狀態', '未出貨台數', '近12月PO', '最近PO', 'Service Manual', 'SM 日期', '借用 SM', 'L1 報價單', '報價單日期', 'L1 料數', '關鍵料數', '電子 BoM', '衝突數', '備註'],
        rows: curProds.map(p => [p.code, p.name, p.brand, p.cm, p.cm_status, p.manual_status, p.unshipped_qty, p.po_count_12m, p.last_po_date, p.sm_file, p.sm_date,
          p.sm_source_code !== p.code ? p.sm_source_code : '', p.quote_file, p.quote_date, p.l1_count, p.key_part_count, p.ebom_status, p.conflict_count, p.parse_notes]),
      }];
    } else if (currentTab === 'ecn') {
      sheets = [{ name: 'ECN 變更', columns: ['ECN', '日期', '影響型號', '尚無 SM 的型號', '類型', '數量', '料號', '描述', '料件類別', '同產品對到的料', '其他產品對到的料', '變更原因', '來源 PDF'],
        rows: curEcn.map(c => [c.ecn, c.date, c.products.map(x => x.code).join(' '), c.products.filter(x => !x.has_sm).map(x => x.code).join(' '), secText(c.section), c.qty, c.pn, c.desc, c.kind || '',
          c.links.filter(l => l.same_project).map(l => l.project + ':' + l.part_id).join(' '), c.links.filter(l => !l.same_project).map(l => l.project + ':' + l.part_id).join(' '), c.reason, c.file]) }];
    } else if (currentTab === 'confs') {
      sheets = [{ name: '衝突', columns: CONF_COLS, rows: curConfs.map(confRow) }];
    } else {
      // 零件：一張「零件」總表＋一張「Where-used」明細＋一張「衝突」
      const ids = new Set(curParts.flatMap(p => p.conflict_ids));
      const proj = $('fProj').value;
      // 選了某個產品時，也帶上這個產品「沒對到料號」的衝突（例如整個產品的數值怪異彙總）
      const extra = proj ? D.conflicts.filter(c => c.project_code === proj && !c.part_id) : [];
      sheets = [
        {
          name: '零件', columns: ['CM', 'CM 料號', '品名', '描述', '料別', '關鍵料', 'MPN', 'MPN 信心', '製造商', '層級', '用在幾個產品', '用在產品',
            '未出貨需求合計', '用量' + (proj ? '（' + proj + '）' : ''), 'L1 單價 USD' + (proj ? '（' + proj + '）' : '（最低）'), 'LLT 交期(週)', 'LLT 備註', 'LLT EOL', '網路交期(週)', '交期差距', 'EOL／NRND', '衝突', 'ECN 已變更'],
          rows: curParts.map(p => [p.cm, p.cm_pn, p.name, p.description, p.category, p.is_key ? 'Y' : '', p.mpn, p.mpn_confidence, p.manufacturer, p.levels,
            p.uses.length, p._projects.join(' '), p._demand, qtyFor(p), priceFor(p), ...llt(p), (w => w && w.web_lead_time_weeks !== '' && w.web_lead_time_weeks != null ? w.web_lead_time_weeks : '')(p.mpn_key ? D.lifecycle[p.mpn_key] : null), (gapOf(p) || {}).text || '', p.is_key ? p._life.text : '',
            p.conflict_ids.length ? '⚠ 衝突 ×' + p.conflict_ids.length : '', p._ecns.join(' ')]),
        },
        {
          name: 'Where-used', columns: ['CM', 'CM 料號', '品名', 'MPN', 'Project', '產品名', '品牌', '層級', '用量', '單位', 'L1 單價 USD', '掛在哪個 L1 料', '未出貨台數', 'SM 檔', 'SM 頁', '報價單'],
          rows: curParts.flatMap(p => p.uses.filter(u => !proj || u.project === proj).map(u => {
            const pr = PROD[u.project] || {};
            return [p.cm, p.cm_pn, p.name, p.mpn, u.project, pr.name, pr.brand, u.level, u.qty, u.unit, u.unit_price_usd, u.l1_parents.join(' '),
              pr.unshipped_qty || 0, u.sm_file, u.page, u.quote_file];
          })),
        },
        { name: '衝突', columns: CONF_COLS, rows: D.conflicts.filter(c => ids.has(c.conflict_id)).concat(extra).map(confRow) },
      ];
    }
    sheets.push(conditionSheet());
    XlsxExport.download(`parts_lookup_${currentTab === 'prods' ? 'products' : currentTab === 'confs' ? 'conflicts' : currentTab === 'ecn' ? 'ecn' : 'parts'}_${today}.xlsx`, sheets);
  }

  // =====================================================================
  // 說明分頁
  // =====================================================================
  function buildHelp() {
    const m = D.meta || {};
    $('helpBody').innerHTML = `
      <h3>這是什麼</h3>
      第一版原型（v0.1），資料是 <b>${esc(m.data_source)}</b>，產生時間 ${esc(m.staging_generated_at)}。不是正式資料。
      <h3>零件（Part-centric）</h3>
      一列＝一個 <b>CM 料號</b>（同一家 CM 內唯一）。點一列看：用在哪些產品、各產品用量與 L1 單價、衝突細節、同一顆 MPN 在其他 CM 的料號。<br>
      層級：<b>L1</b>＝Service Team 買的組件層級（有價格）；<b>電子料</b>＝SM 裡 L1 以下的零件（通常沒價格）。
      <h3>Order List 篩選（預設開）</h3>
      只列出「至少用在一個有未出貨訂單的產品」的料，需求大的排前面。<b>只是篩選，資料沒刪</b>：取消勾選就看得到全部。灰色字＝該產品目前沒有未出貨訂單。<br>
      指定某個產品時，不管有沒有訂單都會列出那個產品的料。
      <h3>MPN 信心</h3>
      <span class="badge b-ok">高</span> 描述和料號一致，或和 LLT 表一致 ·
      <span class="badge b-info">中</span> 只有描述有 / 很短可能少後綴 ·
      <span class="badge b-warn">低</span> 料號和描述矛盾 · <span class="badge b-bad">無</span> 找不到。MPN 是跨 CM 比對和上網查的鑰匙。
      <h3>EOL／NRND</h3>
      只檢查關鍵料（${KEY_CATS_TEXT}）。網路查詢依未出貨需求分批進行：<span class="badge b-ok">Active</span> 原廠／DigiKey 顯示量產中；<span class="badge b-bad">NRND／EOL</span> 停產風險；<span class="badge b-warn">需確認</span> 同名料號狀態不一，BoM 沒寫後綴或製造商；<span class="badge b-warn">查無資料</span> 公開網站找不到；<span class="badge b-gry">未查詢</span> 還沒輪到。查無資料、未查詢<b>都不代表沒有風險</b>。
      「LLT 交期」是 CM 的 LLT 表寫的（目前只有部分 CM 有 LLT 表）。
      <h3>⚠ 衝突</h3>
      兩份文件寫的不一樣（SM vs 報價單、SM vs LLT 表…）。系統列出兩邊的值、來源檔和日期，附一句提示，<b>不判斷哪邊正確</b>。
      <h3>⚠ ECN 已變更</h3>
      ECN（工程變更通知）改過、而且就是改在這個產品上的料，會標 <span class="badge b-warn">⚠ ECN 已變更（ECN 編號, 日期）</span>。點開看同一份 ECN 的完整 WAS/IS（原本／改為、刪除／新增），被對到的那列會反白。
      <b>SM 的資料不會被改</b>：請對照 SM 日期自己判斷 SM 是否已更新。「替代料」等用詞不一定只是加料，請看全文。<br>
      <span class="badge b-gry">備註：SM 版本較舊</span>＝ECN 已把某塊 PCB 改成新版（例 RevH），但 SM 裡同一塊板還寫舊版（例 RevG）。只有 SM 描述裡有寫 Rev 的才比得到。
      <span class="badge b-gry">備註：SM 未含 ECN 新料</span>＝ECN 新增／改為的料，在該產品 SM 裡找不到（掛在 ECN 提到的那塊板上；完整清單見 staging/ecn_missing.csv）。
      機構／製程類 ECN、只改數值沒寫料號的列不收錄。<b>2026-12-17 起只看關鍵料的換料</b>（IC、MOSFET、晶振、模組、二極體等；被動元件不列）。ECN 新換上的料直接查 EOL／交期（ECN 分頁「新料 EOL／交期」欄）；被 ECN 刪掉的舊料標 <span class="badge b-gry">已被 ECN 取代</span>。SM 沒跟上只當灰色備註。<br>
      「ECN」分頁可以用料號或型號查全部 ECN（2020 年以後、硬體相關）。型號旁標 <span class="badge b-gry">此型號尚無 SM</span> 不是錯誤，是那個型號的 SM 還沒放進系統；之後放進來重跑就會自動比對。
      ECN 資料範圍與限制見 docs/08（2020 年以前、韌體、軟體、包材、說明書、標籤類的 ECN 不在裡面）。
      <h3>電子 BoM</h3>
      逐份 SM 判斷：有讀到就列出；沒有就標 <span class="badge b-warn">此 SM 未找到電子 BoM</span>（在「產品」分頁和選了產品時的上方提示）。
      <h3>匯出 Excel</h3>
      匯出目前分頁、目前篩選後的結果。零件分頁會一起匯出「Where-used」明細、「衝突」和「篩選條件」。
      <h3>還沒做</h3>
      EOL／NRND 網路查詢 · Running Change 郵件搜尋（按鈕先放著） · SharePoint 原始檔連結 · 正式資料更新狀態（Up to Date／Update Failed／Latest BOM Unverified）。`;
  }

  // =====================================================================
  // 分頁切換與事件
  // =====================================================================
  function switchTab(t) {
    currentTab = t;
    document.querySelectorAll('.tab').forEach(x => x.classList.toggle('on', x.dataset.t === t));
    $('viewParts').style.display = t === 'parts' ? '' : 'none';
    $('viewProds').style.display = t === 'prods' ? '' : 'none';
    $('viewConfs').style.display = t === 'confs' ? '' : 'none';
    $('viewEcn').style.display = t === 'ecn' ? '' : 'none';
    $('viewHelp').style.display = t === 'help' ? '' : 'none';
    $('btnXlsx').disabled = t === 'help';
  }

  function setupTheme() {
    // 深淺色切換（實際換色寫在 css/style.css 的 [data-theme=dark]）
    const themeLabel = () => { $('btnTheme').textContent = document.documentElement.dataset.theme === 'dark' ? '☀ 淺色' : '☾ 深色'; };
    themeLabel();
    $('btnTheme').onclick = () => {
      const t = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
      document.documentElement.dataset.theme = t;
      try { localStorage.setItem('pl-theme', t); } catch (e) { /* 存不了就只換這次 */ }
      themeLabel();
    };
  }

  function bindEvents() {
    ['fCm', 'fBrand'].forEach(id => $(id).onchange = () => { cascade(); refresh(); });
    ['fProj', 'fCat', 'fScope', 'fOrder', 'fKey', 'fConf', 'fEcn', 'fGap', 'fShared', 'fHasSm', 'fConfType', 'fEcnLinked'].forEach(id => $(id).onchange = refresh);
    // 交期差距門檻：上次填的值記在瀏覽器裡
    try { const g = localStorage.getItem('pl-gap-weeks'); if (g) $('fGapWeeks').value = g; } catch (e) { /* 存不了就用預設 */ }
    $('fGapWeeks').onchange = () => {
      if (!(parseFloat($('fGapWeeks').value) > 0)) $('fGapWeeks').value = GAP_DEFAULT;
      try { localStorage.setItem('pl-gap-weeks', $('fGapWeeks').value); } catch (e) { /* 略過 */ }
      refresh();
    };
    let timer;
    $('fKw').oninput = () => { clearTimeout(timer); timer = setTimeout(refresh, 250); };
    $('fEcnKw').oninput = () => { clearTimeout(timer); timer = setTimeout(() => { filterEcn(); $('nEcn').textContent = curEcn.length.toLocaleString(); renderEcn(); }, 250); };
    $('btnReset').onclick = () => {
      ['fCm', 'fBrand', 'fProj', 'fCat', 'fScope', 'fKw', 'fConfType', 'fEcnKw'].forEach(id => $(id).value = '');
      $('fOrder').checked = true;
      ['fKey', 'fConf', 'fEcn', 'fGap', 'fShared', 'fHasSm', 'fEcnLinked'].forEach(id => $(id).checked = false);
      sortKey = 'demand'; sortDir = -1;
      cascade(); refresh();
    };
    $('btnXlsx').onclick = exportExcel;
    $('mask').onclick = closeDrawer; $('dClose').onclick = closeDrawer;
    document.addEventListener('keydown', e => { if (e.key === 'Escape') closeDrawer(); });
    document.querySelectorAll('.tab').forEach(t => t.onclick = () => switchTab(t.dataset.t));
  }

  start();
})();
