/*
 * 資料來源（Data Source）——網頁「從哪裡拿資料」只寫在這個檔。
 *
 * 網頁本身（index.html／css／js）是「空殼」：裡面沒有任何零件資料或價格，可以放到 GitHub。
 * 資料檔（例如 Dec_parts_data.js，含價格）放在公司 SharePoint，由使用者自己下載、自己選。
 *
 * 拿資料的順序：
 *   1. 使用者剛剛／上次「選擇資料」選過的檔案 → 存在「這台電腦、這個瀏覽器」裡（IndexedDB），
 *      下次打開自動載入，不用再選。資料「不會」上傳到任何地方（沒有伺服器可以收）。
 *   2. 本機開發用：如果 webapp/data/parts_data.js 存在（雙擊 index.html 的用法），就用它。
 *      在 GitHub 上沒有這個檔，這一步會自動跳過。
 *   3. 都沒有 → 顯示「選擇資料」畫面，等使用者選檔。
 *
 * 之後如果改成向 SharePoint List／Copilot agent 要資料，也只改這個檔，
 * 讓 load() 回傳「同樣形狀」的資料即可（見 docs/06_網頁資料契約_v0.1.md），app.js 不用動。
 *
 * load() 回傳 Promise（「之後才會拿到的資料」），因為選檔、讀檔都需要等待。
 */
(function () {
  'use strict';

  const SUPPORTED_CONTRACT = '0.1';
  const DB_NAME = 'parts-lookup', STORE = 'data', KEY = 'current';
  const PREF_KEY = 'pl-data-pref';   // 'picked' = 使用者選過檔案，優先用選的那份
  const $ = id => document.getElementById(id);

  let info = null;   // 目前資料的來源資訊：{ kind, fileName, fileDate, loadedAt }，給畫面顯示用

  // ---------- 瀏覽器內的小資料庫（IndexedDB）：只存在這台電腦、這個瀏覽器 ----------
  function openDb() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) { reject(new Error('這個瀏覽器不支援 IndexedDB')); return; }
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  function dbDo(mode, fn) {
    return openDb().then(db => new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, mode);
      const req = fn(tx.objectStore(STORE));
      tx.oncomplete = () => { db.close(); resolve(req && req.result); };
      tx.onerror = tx.onabort = () => { db.close(); reject(tx.error); };
    }));
  }
  const saveRecord = rec => dbDo('readwrite', s => s.put(rec, KEY));
  const readRecord = () => dbDo('readonly', s => s.get(KEY)).catch(() => null);
  const deleteRecord = () => dbDo('readwrite', s => s.delete(KEY)).catch(() => null);

  const getPref = () => { try { return localStorage.getItem(PREF_KEY); } catch (e) { return null; } };
  const setPref = v => { try { v ? localStorage.setItem(PREF_KEY, v) : localStorage.removeItem(PREF_KEY); } catch (e) { /* 存不了就算了 */ } };

  // ---------- 讀使用者選的檔案 ----------
  // 檔案內容是「window.PARTS_LOOKUP_DATA = {...};」（.js）或純 {...}（.json）。
  // 只把大括號裡的部分當「資料」解析（JSON.parse），不會當程式執行，比較安全。
  function parseText(text) {
    const a = text.indexOf('{'), b = text.lastIndexOf('}');
    if (a < 0 || b < a) throw new Error('這個檔案裡找不到資料（應該是 Parts Lookup 的資料檔，例如 parts_data.js）。');
    let d;
    try { d = JSON.parse(text.slice(a, b + 1)); }
    catch (e) { throw new Error('資料檔格式看不懂，可能檔案不完整或選錯檔。（' + e.message + '）'); }
    check(d);
    return d;
  }
  function check(d) {
    if (!d || !d.meta || !Array.isArray(d.products) || !Array.isArray(d.parts)) {
      throw new Error('這不是 Parts Lookup 的資料檔（缺少 meta／products／parts）。');
    }
    d.conflicts = d.conflicts || [];
    d.lifecycle = d.lifecycle || {};
    if (d.meta.contract_version !== SUPPORTED_CONTRACT) {
      console.warn('資料契約版本不同：', d.meta.contract_version, '（網頁支援', SUPPORTED_CONTRACT, '）');
    }
  }
  function readFile(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => { try { resolve(parseText(r.result)); } catch (e) { reject(e); } };
      r.onerror = () => reject(new Error('讀不到這個檔案。'));
      r.readAsText(file, 'utf-8');
    });
  }

  // 選好檔案 → 檢查 → 存進瀏覽器 → 回傳資料
  function useFile(file) {
    return readFile(file).then(d => {
      const rec = {
        data: d, fileName: file.name,
        fileDate: file.lastModified ? new Date(file.lastModified).toISOString() : '',
        loadedAt: new Date().toISOString(),
      };
      return saveRecord(rec)
        .then(() => { setPref('picked'); rec.saved = true; return rec; })
        .catch(() => { rec.saved = false; return rec; });   // 存不了（例如無痕模式）：這次照用，下次要再選
    });
  }

  // ---------- 「選擇資料」畫面 ----------
  function showGate(message) {
    $('app').style.display = 'none';
    $('dataGate').style.display = 'block';
    $('gateMsg').textContent = message || '';
    $('gateMsg').style.display = message ? 'block' : 'none';
  }
  function hideGate() { $('dataGate').style.display = 'none'; $('app').style.display = ''; }

  function waitForFile() {
    return new Promise(resolve => {
      const input = $('gateFile'), drop = $('gateDrop');
      const take = file => {
        if (!file) return;
        $('gateMsg').style.display = 'none';
        $('gateBusy').style.display = 'block';
        useFile(file).then(rec => { $('gateBusy').style.display = 'none'; hideGate(); resolve(rec); })
          .catch(e => { $('gateBusy').style.display = 'none'; showGate(e.message); input.value = ''; });
      };
      $('gateBtn').onclick = () => input.click();
      input.onchange = () => take(input.files[0]);
      // 也可以把檔案直接拖進虛線框
      drop.ondragover = e => { e.preventDefault(); drop.classList.add('over'); };
      drop.ondragleave = () => drop.classList.remove('over');
      drop.ondrop = e => { e.preventDefault(); drop.classList.remove('over'); take(e.dataTransfer.files[0]); };
    });
  }

  // ---------- 主流程 ----------
  function load() {
    const local = window.PARTS_LOOKUP_DATA;
    return readRecord().then(rec => {
      // 1. 選過的檔案（有本機 data/ 檔時，只有「使用者明確選過」才優先）
      if (rec && rec.data && (!local || getPref() === 'picked')) {
        try { check(rec.data); } catch (e) { return deleteRecord().then(() => load()); }
        info = { kind: 'picked', fileName: rec.fileName, fileDate: rec.fileDate, loadedAt: rec.loadedAt, saved: true };
        return rec.data;
      }
      // 2. 本機開發用的 data/parts_data.js
      if (local) {
        check(local);
        info = { kind: 'local', fileName: 'data/parts_data.js（本機資料夾）' };
        return local;
      }
      // 3. 等使用者選檔
      showGate('');
      return waitForFile().then(r => {
        info = { kind: 'picked', fileName: r.fileName, fileDate: r.fileDate, loadedAt: r.loadedAt, saved: r.saved };
        return r.data;
      });
    });
  }

  // 換資料：選新檔 → 存好 → 重新整理頁面
  function pickNew() {
    const input = document.createElement('input');
    input.type = 'file'; input.accept = '.js,.json';
    input.onchange = () => {
      const f = input.files[0];
      if (!f) return;
      useFile(f).then(() => location.reload()).catch(e => alert(window.I18N ? I18N.tr(e.message) : e.message));
    };
    input.click();
  }

  // 清除：把存在這個瀏覽器裡的資料刪掉（SharePoint 上的檔案不受影響）
  function clear() {
    const q = '要把存在「這台電腦這個瀏覽器」裡的資料清掉嗎？\n（SharePoint 上的檔案不會受影響，之後再選一次就好）';
    if (!confirm(window.I18N ? I18N.tr(q) : q)) return;
    deleteRecord().then(() => { setPref(null); location.reload(); });
  }

  window.PartsDataSource = { load, pickNew, clear, info: () => info };
})();
