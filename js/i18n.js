/*
 * 中／英切換（i18n = internationalization 的縮寫）
 *
 * 做法：畫面照原本用中文畫出來；切到英文時，這支程式把畫面上的中文字「換成英文」。
 *   - 換的規則全部寫在下面的對照表（DICT、DATA_DICT、RULES），要改翻譯只改這個檔。
 *   - app.js 畫面重畫時（篩選、換頁、開側欄），會自動再換一次（MutationObserver：瀏覽器的「畫面有變動就通知我」功能）。
 *   - 切回中文時，把每段字還原成原本的中文（原文存在每段字身上）。
 *   - 資料檔裡「原文就是中文」的東西（例如某些 CM 寫的品名「贴片电感」、ECN 原文）不翻，照原樣顯示。
 *   - 選擇會記在這台電腦的瀏覽器裡（localStorage 'pl-lang'），下次打開還是同一種。
 *   - 匯出 Excel 也跟著目前語言（xlsx-export.js 會呼叫 I18N.tr）。
 *
 * 新增畫面文字時：在 DICT 加一行「'中文': 'English'」。沒加的話，英文模式會留中文（不會壞掉）。
 */
(function () {
  'use strict';

  const LANG_KEY = 'pl-lang';
  const CJK = /[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]/;

  // ---------- 1. 畫面固定文字（整段完全相同才換；也會拿來換「長字串裡的一小段」） ----------
  const DICT = {
    // 標題、頁首
    'Parts Lookup – 零件查詢（原型 v0.1）': 'Parts Lookup',
    'Parts Lookup – 零件查詢': 'Parts Lookup',
    '台北 MM · 來源：Service Manual ＋ L1 報價單 ＋ CM LLT 表 ＋ Order List ＋ ECN ·': 'Taipei MM · Sources: Service Manual + L1 quote + CM LLT sheet + Order List + ECN ·',
    '網頁程式的版本（和資料檔是分開的）': 'Web app version (separate from the data file)',
    '切換深色／淺色': 'Switch dark / light',
    '☀ 淺色': '☀ Light',
    '☾ 深色': '☾ Dark',
    '網頁': 'Web',
    '資料狀態：': 'Data status: ',
    '）· 資料檔：': ') · Data file: ',
    '· 資料檔：': '· Data file: ',
    '（打包於': '(packed ',
    '換資料': 'Change data',
    '清除': 'Clear',
    '選另一個資料檔（例如 SharePoint 上更新的版本）': 'Pick another data file (e.g. a newer one from SharePoint)',
    '刪掉存在這個瀏覽器裡的資料': 'Delete the data saved in this browser',
    '已記在這個瀏覽器，下次自動載入': 'Saved in this browser; loads automatically next time',
    '這個瀏覽器存不了資料（可能是無痕模式），下次要再選一次': 'This browser cannot save data (private mode?); pick the file again next time',
    'data/parts_data.js（本機資料夾）': 'data/parts_data.js (local folder)',
    '樣本資料': 'Sample data',
    '樣本資料（samples/ → staging/）': 'Sample data (samples/ → staging/)',
    '未知': 'Unknown',

    // 選資料檔畫面
    '請選擇資料檔': 'Please choose a data file',
    '這個網頁本身不含任何零件資料。請先從公司 SharePoint 下載最新的資料檔（例如': 'This page contains no parts data by itself. First download the latest data file from the company SharePoint (e.g.',
    '），再在這裡選它。': '), then choose it here.',
    '選擇資料檔…': 'Choose data file…',
    '或把檔案直接拖進這個框': 'or drag the file into this box',
    '讀取中…（檔案約 3 MB，幾秒鐘）': 'Reading… (about 3 MB, a few seconds)',
    '資料': 'The data is',   // 只在整段完全相同時換（見 EXACT_ONLY）
    '只在你這台電腦的瀏覽器裡讀取': 'read only in the browser on this computer',
    '，不會上傳到任何地方（這個網頁沒有伺服器可以收資料）。': ' and is never uploaded anywhere (this page has no server to receive it).',
    '選過一次後會記在這個瀏覽器裡，下次打開會自動載入，不用再選。換電腦或換瀏覽器要再選一次。': 'Once chosen, it is remembered by this browser and loads automatically next time. On another computer or browser, choose it again.',
    '資料有更新時，右上角按「換資料」選新檔；按「清除」可刪掉存在瀏覽器裡的資料。': 'When the data is updated, click "Change data" (top right) to pick the new file; "Clear" deletes the data saved in the browser.',
    '這個瀏覽器不支援 IndexedDB': 'This browser does not support IndexedDB',
    '這個檔案裡找不到資料（應該是 Parts Lookup 的資料檔，例如 parts_data.js）。': 'No data found in this file (it should be a Parts Lookup data file, e.g. parts_data.js).',
    '資料檔格式看不懂，可能檔案不完整或選錯檔。（': 'Cannot read this data file; it may be incomplete or the wrong file. (',
    '這不是 Parts Lookup 的資料檔（缺少 meta／products／parts）。': 'This is not a Parts Lookup data file (missing meta / products / parts).',
    '讀不到這個檔案。': 'Cannot read this file.',
    '要把存在「這台電腦這個瀏覽器」裡的資料清掉嗎？\n（SharePoint 上的檔案不會受影響，之後再選一次就好）':
      'Clear the data saved in this browser on this computer?\n(The file on SharePoint is not affected; just choose it again later.)',

    // 篩選區
    '品牌 Brand': 'Brand',
    '產品 Project Code': 'Project Code',
    '料別 Category': 'Category',
    '範圍 Scope': 'Scope',
    '全部（L1 ＋ 電子料）': 'All (L1 + components)',
    '只看 L1（Service Team 買的層級）': 'L1 only (the level Service Team buys)',
    '只看電子料（L1 以下）': 'Components only (below L1)',
    '關鍵字：CM 料號／MPN／描述／製造商（空白分隔＝同時符合）': 'Keyword: CM P/N / MPN / description / maker (space = match all)',
    '例：STM32F401、BAT54、ICSTM32、Main board、ISSI': 'e.g. STM32F401, BAT54, ICSTM32, Main board, ISSI',
    '依 Order List：只列出「用在至少一個有未出貨訂單的產品」的料。這只是篩選，資料沒有刪掉；取消勾選就看得到全部。':
      'From the Order List: only show parts used in at least one product with unshipped orders. This is just a filter; nothing is deleted. Untick to see everything.',
    '只看有未出貨訂單的產品（Order List 篩選）': 'Only products with unshipped orders (Order List filter)',
    '只看關鍵料（IC／電晶體／MOSFET／二極體）': 'Key parts only (IC / transistor / MOSFET / diode)',
    '只看有 ⚠ 衝突': 'Only ⚠ conflicts',
    'ECN 改過、而且改在這個產品上的料（SM 可能還沒更新）': 'Parts changed by an ECN on this product (the SM may not be updated yet)',
    '只看 ECN 改過的料': 'Only parts changed by ECN',
    '網路交期（DigiKey 原廠標準交期）和 CM LLT 表差這麼多週以上，就在 LLT 交期旁標「差 N 週」。預設 4 週，同 BoM Health Check':
      'If the web lead time (DigiKey factory standard) differs from the CM LLT sheet by at least this many weeks, the LLT column shows "Δ N wk". Default 4 weeks, same as BoM Health Check.',
    '只看交期差距 ≥': 'Only lead-time gap ≥',
    '週': 'wk',
    '只看跨產品共用料（≥ 2 個產品）': 'Only parts shared by ≥ 2 products',
    '清除條件': 'Reset filters',
    '匯出 Excel（目前結果）': 'Export Excel (current results)',
    '全部': 'All',
    '（無未出貨）': ' (no unshipped orders)',

    // 分頁
    '零件 Parts': 'Parts',
    '產品 Products': 'Products',
    '⚠ 衝突 Conflicts': '⚠ Conflicts',
    '說明': 'Help',
    '只看有 Service Manual 的產品': 'Only products with a Service Manual',
    '點一列 → 看這個產品的零件': 'Click a row → see this product\'s parts',
    '種類': 'Type',
    '衝突＝兩份文件寫的不一樣。系統只列出差異和來源，不判斷哪邊對。點一列 → 看該料號細節':
      'Conflict = two documents say different things. The system only lists the difference and sources; it does not decide which is right. Click a row → part details',
    '料號、ECN 編號、型號或描述（空白分隔＝同時符合）': 'P/N, ECN no., model or description (space = match all)',
    '只看對到系統裡的料': 'Only rows matched to parts in the system',
    '一列＝ECN 裡的一筆料號變更。上方選了「產品」時只列那個型號的 ECN。點一列 → 看整份 ECN 的 WAS/IS':
      'One row = one part change in an ECN. If a Product is selected above, only that model\'s ECNs are listed. Click a row → the whole ECN WAS/IS',
    '關閉': 'Close',

    // 數字卡
    '零件（CM 料號）': 'Parts (CM P/N)',
    '關鍵料': 'Key parts',
    '有 ⚠ 衝突的料': 'Parts with ⚠ conflict',
    'ECN 改過的料': 'Parts changed by ECN',
    '跨產品共用料': 'Shared across products',
    '涉及產品數': 'Products involved',
    '關鍵料 EOL／NRND': 'Key parts EOL / NRND',
    '關鍵料 生命週期需確認': 'Key parts lifecycle to confirm',
    '關鍵料 EOL／NRND 未查詢': 'Key parts EOL / NRND not checked',

    // 產品提示列
    '· CM：': '· CM: ',
    '未出貨': 'Unshipped',
    '目前無未出貨訂單': 'No unshipped orders now',
    '（下面只有 L1 料）': '(only L1 parts below)',
    '電子 BoM：': 'Component BoM: ',
    'SM：': 'SM: ',
    '｜ 報價單：': '| Quote: ',

    // 零件表
    'CM 料號': 'CM P/N',
    '品名／描述': 'Name / description',
    '料別': 'Category',
    'MPN（信心）': 'MPN (confidence)',
    '製造商': 'Maker',
    '層級': 'Level',
    '用在產品': 'Used in',
    '使用產品未出貨台數': 'Unshipped qty of using products',
    '用量': 'Qty',
    'L1 單價 USD': 'L1 unit price USD',
    'LLT 交期': 'LLT lead time',
    'EOL／NRND': 'EOL / NRND',
    '衝突／ECN': 'Conflict / ECN',
    '關鍵': 'Key',
    '見細節': 'see details',
    '無訂單': 'no orders',
    '配額': 'Allocation',
    'LLT 表寫 EOL': 'LLT sheet says EOL',
    '網路交期較長': 'Web lead time longer',
    '網路交期較短': 'Web lead time shorter',
    '沒有符合條件的料': 'No matching parts',
    '。（目前只看有未出貨訂單的產品，可以取消勾選「Order List 篩選」再找一次）': '. (Only products with unshipped orders are shown; untick "Order List filter" and try again.)',
    '‹ 上一頁': '‹ Prev',
    '下一頁 ›': 'Next ›',
    '…等': '… ',

    // 生命週期
    '需確認': 'To confirm',
    '查無資料': 'No data found',
    '不查': 'Not checked (skipped)',
    '無 MPN': 'No MPN',
    '未查詢': 'Not checked yet',
    '通用料（多家）': 'Generic (multi-source)',
    '不在檢查範圍（只檢查': 'Out of scope (only checks ',
    'IC／電晶體／MOSFET／二極體（含 TVS/ESD）': 'IC / transistor / MOSFET / diode (incl. TVS/ESD)',
    '查詢日期': 'Checked on',
    '｜來源': ' | Source',
    '查過但公開網站找不到，不代表沒有風險。': 'Checked, but not found on public websites. That does not mean no risk.',
    '拆不出 MPN，無法上網查。可在 mpn_review.csv 補正確 MPN': 'No MPN could be parsed, so it cannot be looked up. Add the correct MPN in mpn_review.csv',
    'Not Verified：還沒輪到上網查（依未出貨需求排序，分批查）。未查詢 ≠ 沒有風險': 'Not Verified: not looked up yet (checked in batches by unshipped demand). Not checked ≠ no risk',

    // 產品表
    '產品名': 'Product name',
    '品牌': 'Brand',
    '狀態': 'Status',
    '未出貨台數': 'Unshipped qty',
    '近 12 月 PO': 'POs (12 mo)',
    '最近 PO': 'Last PO',
    'SM 日期': 'SM date',
    'L1 報價單': 'L1 quote',
    'L1 料數': 'L1 parts',
    '電子 BoM': 'Component BoM',
    '⚠ 衝突': '⚠ Conflict',
    '備註': 'Notes',
    '沒有符合條件的產品': 'No matching products',
    '沒有零件資料（沒有 Service Manual／L1 報價單）。': 'has no parts data (no Service Manual / L1 quote).',
    '沒有 SM': 'No SM',
    '借用': 'Uses',
    '的 SM': '\'s SM',
    '單一': 'Single',
    '暫停': 'Paused',

    // 衝突表
    '料號／項目': 'P/N / item',
    '一邊寫的': 'One side says',
    '來源（日期）': 'Source (date)',
    '另一邊寫的': 'Other side says',
    '提示（僅供參考）': 'Hint (for reference only)',
    '沒有符合條件的衝突': 'No matching conflicts',
    '⚠ 衝突：': '⚠ Conflict: ',
    '提示（僅供參考，系統不判斷哪邊正確）：': 'Hint (for reference only; the system does not decide which is right): ',

    // ECN
    '已確認：只是寫法不同': 'Confirmed: just written differently',
    '備註：SM 未含 ECN 新料 ×': 'Note: SM lacks ECN new part ×',
    '備註：SM 未含 ECN 新料': 'Note: SM lacks ECN new part',
    '備註：SM 版本較舊（': 'Note: SM revision older (',
    '備註：SM 版本較舊': 'Note: SM revision older',
    '已被 ECN 取代（': 'Replaced by ECN (',
    '已被 ECN 取代': 'Replaced by ECN',
    '⚠ ECN 已變更（': '⚠ Changed by ECN (',
    '⚠ ECN 已變更': '⚠ Changed by ECN',
    'ECN 已變更': 'Changed by ECN',
    '原本 WAS': 'WAS',
    '改為 IS': 'IS',
    '改為 IS（或）': 'IS (or)',
    '刪除 DELETE': 'DELETE',
    '刪除 REMOVE': 'REMOVE',
    '新增 ADD': 'ADD',
    '新增（或）': 'ADD (or)',
    '變更': 'Change',
    '（或）': ' (or)',
    '（未標）': '(not marked)',
    '（ECN 沒寫型號代碼）': '(ECN gives no model code)',
    '只列不比對 ·': 'Listed, not compared ·',
    '只列不比對': 'Listed, not compared',
    '沒對到': 'Not matched',
    '同產品': 'Same product',
    '其他產品': 'Other products',
    '日期': 'Date',
    '影響型號': 'Models affected',
    '類型': 'Type',
    '數量': 'Qty',
    '料號': 'P/N',
    '描述': 'Description',
    '新料 EOL／交期': 'New part EOL / lead time',
    '對到系統裡的料': 'Matched parts in system',
    '變更原因': 'Reason for change',
    '來源 PDF': 'Source PDF',
    '沒有符合條件的 ECN 變更': 'No matching ECN changes',
    '筆，畫面只顯示前': 'rows; only the first',
    '筆；請加關鍵字縮小範圍，或匯出 Excel 看全部。': 'are shown. Add keywords to narrow down, or export Excel to see all.',
    '影響型號：': 'Models affected: ',
    'SM 的資料沒有被改動。請對照 SM 日期（': 'SM data is not changed. Compare with the SM date (',
    '）判斷 SM 是否已更新；用詞像「替代料」不一定只是加料，請看 WAS/IS 全文。': ') to judge whether the SM is updated; words like "alternate part" do not always mean an added part, so read the full WAS/IS.',
    'SM 檔名見下方各產品': 'SM file names: see each product below',
    '這一列對到系統裡的料：': 'Parts in the system matched by this row: ',
    '同產品？': 'Same product?',
    '怎麼對到的': 'How matched',
    'SM 檔': 'SM file',
    '是，已標 ⚠': 'Yes, marked ⚠',
    '否（不標）': 'No (not marked)',
    '可能是：這個型號的 SM 還沒放進系統、料號寫法不同、或這列不是料號（例如 PCB 檔名、韌體檔）。':
      'Possible reasons: this model\'s SM is not in the system yet, the P/N is written differently, or this row is not a P/N (e.g. a PCB file name or firmware file).',
    '此型號尚無 SM': 'No SM for this model yet',
    '此型號尚無 SM：': 'No SM for this model yet: ',

    // 細節側欄
    'CM／CM 料號': 'CM / CM P/N',
    '（CM 料號只在同一家 CM 內有意義）': '(a CM P/N is only meaningful within the same CM)',
    '品名': 'Name',
    '信心：': 'Confidence: ',
    '，確認：': ', confirmed: ',
    '拆不出 MPN': 'No MPN parsed',
    'LLT 交期（CM 回報）': 'LLT lead time (from CM)',
    'EOL／NRND（網路查詢）': 'EOL / NRND (web lookup)',
    '依據：': 'Evidence: ',
    '網路查詢排序：第': 'Web lookup priority: #',
    '順位（依使用產品的未出貨台數）': ' (by unshipped qty of using products)',
    '網路交期（DigiKey 原廠標準交期）': 'Web lead time (DigiKey factory standard)',
    '不是 CM 實際下單交期': 'not the CM\'s actual ordering lead time',
    'Running Change 郵件': 'Running Change emails',
    '搜尋相關郵件（尚未開放）': 'Search related emails (not available yet)',
    '第一版之後才做': 'Planned after the first version',
    '/ 報價單': '/ quote',
    '報價單沒有': 'Not in quote',
    'SM 沒有': 'Not in SM',
    '數量有小數，照原文': 'Decimal qty, shown as written',
    '區域電源料，不比對': 'Regional power part, not compared',
    '報價單描述：': 'Quote description: ',
    'Where-used：用在': 'Where-used: used in',
    '個產品': 'products',
    '灰色＝該產品目前沒有未出貨訂單（仍列出，只是排在後面）。原始檔連結：之後接 SharePoint 時補上，現在先顯示檔名。':
      'Grey = that product has no unshipped orders now (still listed, just sorted lower). Source file links will be added when SharePoint is connected; file names for now.',
    '掛在哪個 L1 料': 'On which L1 part',
    '來源檔': 'Source file',
    '同一顆 MPN 的其他料號（跨 CM）：': 'Other P/Ns with the same MPN (across CMs): ',
    '沒有': 'None',
    '無': 'None',
    '高': 'High',
    '中': 'Med',
    '低': 'Low',

    // 匯出 Excel
    '匯出時間': 'Exported at',
    '資料狀態': 'Data status',
    '資料來源': 'Data source',
    '中轉資料產生時間': 'Staging data generated at',
    '產品': 'Product',
    '範圍': 'Scope',
    '關鍵字': 'Keyword',
    '是': 'Yes',
    '否': 'No',
    '只看關鍵料': 'Key parts only',
    '只看有衝突': 'Conflicts only',
    '交期差距門檻（週）': 'Lead-time gap threshold (wk)',
    '只看交期差距大的料': 'Large lead-time gap only',
    '只看共用料': 'Shared parts only',
    'EOL／NRND「未查詢」＝還沒輪到上網查；「查無資料」＝公開網站找不到；兩者都不代表沒有風險。衝突只列出差異和來源，不判斷哪邊正確。':
      'EOL/NRND "Not checked yet" = not looked up yet; "No data found" = not found on public websites; neither means no risk. Conflicts only list differences and sources; the system does not decide which is right.',
    '篩選條件': 'Filters',
    '項目': 'Item',
    '內容': 'Value',
    'A 欄名': 'A label', 'A 值': 'A value', 'A 來源檔': 'A source file', 'A 日期': 'A date',
    'B 欄名': 'B label', 'B 值': 'B value', 'B 來源檔': 'B source file', 'B 日期': 'B date',
    '提示': 'Hint',
    '至少': 'at least',
    'CM 判斷': 'CM basis',
    '人工狀態': 'Manual status',
    '近12月PO': 'POs (12 mo)',
    '最近PO': 'Last PO',
    '借用 SM': 'Borrowed SM',
    '報價單日期': 'Quote date',
    '關鍵料數': 'Key parts',
    '衝突數': 'Conflicts',
    'ECN 變更': 'ECN changes',
    '尚無 SM 的型號': 'Models without SM',
    '料件類別': 'Part class',
    '同產品對到的料': 'Matched parts (same product)',
    '其他產品對到的料': 'Matched parts (other products)',
    '衝突': 'Conflicts',
    '零件': 'Parts',
    'MPN 信心': 'MPN confidence',
    '用在幾個產品': 'No. of products',
    '未出貨需求合計': 'Total unshipped demand',
    '（最低）': ' (lowest)',
    'LLT 交期(週)': 'LLT lead time (wk)',
    'LLT 備註': 'LLT note',
    '網路交期(週)': 'Web lead time (wk)',
    '交期差距': 'Lead-time gap',
    '⚠ 衝突 ×': '⚠ Conflict ×',
    '單位': 'Unit',
    'SM 頁': 'SM page',
    '報價單': 'Quote',

    // 說明分頁
    '這是什麼': 'What is this',
    '第一版原型（v0.1），資料是': 'Prototype. Data: ',
    '，產生時間': ', generated ',
    '。不是正式資料。': '. Not official data.',
    '零件（Part-centric）': 'Parts (part-centric)',
    '一列＝一個': 'One row = one ',
    '（同一家 CM 內唯一）。點一列看：用在哪些產品、各產品用量與 L1 單價、衝突細節、同一顆 MPN 在其他 CM 的料號。':
      ' (unique within one CM). Click a row to see: which products use it, qty and L1 price per product, conflict details, and the same MPN\'s P/Ns at other CMs.',
    '層級：': 'Level: ',
    '＝Service Team 買的組件層級（有價格）；': ' = the assembly level Service Team buys (priced); ',
    '電子料': 'Component',
    'L1＋電子料': 'L1 + component',
    '＝SM 裡 L1 以下的零件（通常沒價格）。': ' = parts below L1 in the SM (usually no price).',
    'Order List 篩選（預設開）': 'Order List filter (on by default)',
    '只列出「至少用在一個有未出貨訂單的產品」的料，需求大的排前面。': 'Shows only parts used in at least one product with unshipped orders; higher demand first. ',
    '只是篩選，資料沒刪': 'It is only a filter; no data is deleted',
    '：取消勾選就看得到全部。灰色字＝該產品目前沒有未出貨訂單。': ': untick to see everything. Grey text = that product has no unshipped orders now.',
    '指定某個產品時，不管有沒有訂單都會列出那個產品的料。': 'When a product is selected, all its parts are listed whether or not it has orders.',
    'MPN 信心': 'MPN confidence',
    '描述和料號一致，或和 LLT 表一致 ·': 'description matches P/N, or matches the LLT sheet ·',
    '只有描述有 / 很短可能少後綴 ·': 'only in description / short, may lack suffix ·',
    '料號和描述矛盾 ·': 'P/N and description disagree ·',
    '找不到。MPN 是跨 CM 比對和上網查的鑰匙。': 'not found. The MPN is the key for cross-CM matching and web lookup.',
    '只檢查關鍵料（': 'Only key parts are checked (',
    '）。網路查詢依未出貨需求分批進行：': '). Web lookups run in batches by unshipped demand: ',
    '原廠／DigiKey 顯示量產中；': 'maker / DigiKey shows in production; ',
    'NRND／EOL': 'NRND / EOL',
    '停產風險；': 'discontinuation risk; ',
    '同名料號狀態不一，BoM 沒寫後綴或製造商；': 'same-name parts differ in status and the BoM lacks suffix or maker; ',
    '公開網站找不到；': 'not found on public websites; ',
    '還沒輪到。查無資料、未查詢': 'not looked up yet. "No data found" and "Not checked yet" ',
    '都不代表沒有風險': 'do not mean no risk',
    '「LLT 交期」是 CM 的 LLT 表寫的（目前只有部分 CM 有 LLT 表）。': '"LLT lead time" comes from the CM\'s LLT sheet (only some CMs have one).',
    '兩份文件寫的不一樣（SM vs 報價單、SM vs LLT 表…）。系統列出兩邊的值、來源檔和日期，附一句提示，':
      'Two documents say different things (SM vs quote, SM vs LLT sheet…). The system lists both values, source files and dates with a short hint, and ',
    '不判斷哪邊正確': 'does not decide which is right',
    'ECN（工程變更通知）改過、而且就是改在這個產品上的料，會標': 'Parts changed by an ECN (engineering change notice) on this very product are marked ',
    '⚠ ECN 已變更（ECN 編號, 日期）': '⚠ Changed by ECN (ECN no., date)',
    '。點開看同一份 ECN 的完整 WAS/IS（原本／改為、刪除／新增），被對到的那列會反白。': '. Open it to see the whole ECN WAS/IS (was/is, delete/add); the matched row is highlighted.',
    'SM 的資料不會被改': 'SM data is never changed',
    '：請對照 SM 日期自己判斷 SM 是否已更新。「替代料」等用詞不一定只是加料，請看全文。': ': compare with the SM date to judge whether the SM is updated. Words like "alternate part" do not always mean an added part; read the full text.',
    '＝ECN 已把某塊 PCB 改成新版（例 RevH），但 SM 裡同一塊板還寫舊版（例 RevG）。只有 SM 描述裡有寫 Rev 的才比得到。':
      ' = the ECN moved a PCB to a new revision (e.g. RevH) but the SM still lists the old one (e.g. RevG). Only works when the SM description gives a Rev.',
    '＝ECN 新增／改為的料，在該產品 SM 裡找不到（掛在 ECN 提到的那塊板上；完整清單見 staging/ecn_missing.csv）。':
      ' = a part added/changed by the ECN is not in that product\'s SM (shown on the board the ECN mentions; full list in staging/ecn_missing.csv). ',
    '機構／製程類 ECN、只改數值沒寫料號的列不收錄。': 'Mechanical/process ECNs and rows that change only values without a P/N are not included.',
    '2026-12-17 起只看關鍵料的換料': 'Since 2026-12-17 only key-part changes are tracked',
    '（IC、MOSFET、晶振、模組、二極體等；被動元件不列）。ECN 新換上的料直接查 EOL／交期（ECN 分頁「新料 EOL／交期」欄）；被 ECN 刪掉的舊料標':
      ' (IC, MOSFET, crystal, module, diode etc.; passives not listed). New parts from ECNs are checked for EOL / lead time (ECN tab, "New part EOL / lead time"); old parts removed by an ECN are marked ',
    '。SM 沒跟上只當灰色備註。': '. An SM that has not caught up is only a grey note.',
    '「ECN」分頁可以用料號或型號查全部 ECN（2020 年以後、硬體相關）。型號旁標': 'The "ECN" tab searches all ECNs (2020 onward, hardware) by P/N or model. Models marked ',
    '不是錯誤，是那個型號的 SM 還沒放進系統；之後放進來重跑就會自動比對。': ' are not an error: that model\'s SM is not in the system yet; it will be compared automatically once added. ',
    'ECN 資料範圍與限制見 docs/08（2020 年以前、韌體、軟體、包材、說明書、標籤類的 ECN 不在裡面）。': 'ECN scope and limits: see docs/08 (ECNs before 2020, firmware, software, packaging, manuals and labels are not included).',
    '逐份 SM 判斷：有讀到就列出；沒有就標': 'Decided per SM: listed if found; otherwise marked ',
    '此 SM 未找到電子 BoM': 'No component BoM found in this SM',
    '（在「產品」分頁和選了產品時的上方提示）。': ' (in the Products tab and in the banner when a product is selected).',
    '匯出 Excel': 'Export Excel',
    '匯出目前分頁、目前篩選後的結果。零件分頁會一起匯出「Where-used」明細、「衝突」和「篩選條件」。': 'Exports the current tab with current filters. The Parts tab also exports "Where-used", "Conflicts" and "Filters" sheets.',
    '還沒做': 'Not done yet',
    'EOL／NRND 網路查詢 · Running Change 郵件搜尋（按鈕先放著） · SharePoint 原始檔連結 · 正式資料更新狀態（Up to Date／Update Failed／Latest BOM Unverified）。':
      'Running Change email search (button is a placeholder) · SharePoint source file links · official data update status (Up to Date / Update Failed / Latest BOM Unverified).',
    // 第二批（實際畫面掃出來的）
    '欄位順序：按住表頭拖曳': 'Column order: drag a header',
  '↺ 還原欄位順序': '↺ Reset column order',
  '拖曳調整欄寬；雙擊還原這張表的欄寬': 'Drag to resize the column; double-click to reset this table\'s widths',
    '點一下排序，再點一下反過來': 'Click to sort; click again to reverse',
    '不是錯誤：這個型號的 SM 還沒放進系統，放進來後重跑就會自動比對': 'Not an error: this model\'s SM is not in the system yet; it will be compared automatically once added',
    '只有關鍵料（IC、MOSFET、晶振、模組等）的換料會去對 SM、掛 ⚠': 'Only key-part changes (IC, MOSFET, crystal, module etc.) are matched to the SM and marked ⚠',
    '其他產品也有這顆料，但不在這份 ECN 的影響型號裡，所以不標 ⚠': 'Other products also use this part but are not among this ECN\'s affected models, so they are not marked ⚠',
    'ECN 新換上的料還沒上網查': 'The new part from the ECN has not been looked up yet',
    'ECN 換過這顆關鍵料（或加了替代料）。點開看 WAS/IS': 'An ECN changed this key part (or added an alternate). Open to see WAS/IS',
    'ECN 新換上的料，在這個產品的 SM 裡找不到：': 'New parts from the ECN not found in this product\'s SM: ',
    '只是備註：SM 沒跟上，不影響斷貨風險判斷': 'Note only: the SM has not caught up; this does not affect the supply-risk call',
    'ECN 已把這顆料換掉（': 'An ECN has replaced this part (',
    '）。CM 實際在買的是新料；這顆料停產不一定有影響': '). The CM actually buys the new part; this part being discontinued may not matter',
    'CM 實際在買的是新料；這顆料停產不一定有影響': 'The CM actually buys the new part; this part being discontinued may not matter',
    '查到的原廠：': 'Maker found: ',
    '報價單：': 'Quote: ',
    '無未出貨訂單': 'No unshipped orders',
    '點開看細節': 'Click for details',
    '數量有小數，照原文顯示': 'Decimal qty, shown as written',
    '明細看 ebom_parts.csv 的 odd_qty 欄': 'details in the odd_qty column of ebom_parts.csv',
    '請擔當 MM 向 CM 確認': 'responsible MM please confirm with CM',
    'TI 官網＋DigiKey': 'TI website + DigiKey',
    '頁面未顯示原廠交期': 'page shows no factory lead time',
    'DigiKey 目前缺貨可預訂': 'out of stock at DigiKey, can be backordered',
  };

  // ---------- 2. 資料檔裡固定會出現的中文（程式產生的狀態、種類、提示） ----------
  const DATA_DICT = {
    // 料別
    'L1（未分類）': 'L1 (unclassified)', '其他': 'Other', '電阻': 'Resistor', '電容': 'Capacitor', '連接器': 'Connector',
    '開關/按鍵': 'Switch/key', 'PCB': 'PCB', '電感/磁珠': 'Inductor/bead', '二極體': 'Diode', 'LED': 'LED',
    '二極體(TVS/ESD)': 'Diode (TVS/ESD)', '電晶體': 'Transistor', 'MOSFET': 'MOSFET', '石英/振盪器': 'Crystal/oscillator', 'IC': 'IC',
    // 衝突種類與欄名
    '只在 SM 有': 'Only in SM', '只在報價單有': 'Only in quote', '數量不同': 'Qty differs', '數值怪異': 'Odd value',
    'MPN 不一致（SM vs LLT）': 'MPN mismatch (SM vs LLT)', 'CM 不只一家': 'More than one CM',
    'SM 數量': 'SM qty', 'SM 數量（例）': 'SM qty (example)', '報價單數量': 'Quote qty', '報價單 數量': 'Quote qty',
    'SM 拆出的 MPN': 'MPN parsed from SM', 'LLT 表 MPN': 'LLT sheet MPN',
    '（沒有這個料號）': '(no such P/N)',
    // 衝突提示（長的先換）
    '報價單較新，可能SM還沒更新': 'Quote is newer; the SM may not be updated yet',
    'SM較新，可能報價單還沒更新': 'SM is newer; the quote may not be updated yet',
    '也可能是不單獨報價的耗材、標籤': 'may also be a consumable or label not quoted separately',
    '品名相同的 SM 料號：': 'SM P/N with the same name: ',
    '，可能是換料號': ', possibly a P/N change',
    '數量有小數，照原文顯示；請擔當 MM 向 CM 確認': 'Decimal qty, shown as written; responsible MM please confirm with CM',
    '同一個 CM 料號，兩份文件寫的 MPN 不同；請確認哪個正確': 'Same CM P/N but the two documents give different MPNs; please confirm which is right',
    // ECN
    '非關鍵料': 'Non-key part', '機構／製程：': 'Mechanical/process: ', 'CM 料號相同': 'Same CM P/N', 'MPN 相同': 'Same MPN',
    '料號出現在 SM 料號／描述裡': 'P/N appears in SM P/N / description', 'SM 找不到 ECN 新料：': 'ECN new part not in SM: ',
    '人工補登': 'added manually',
    // 生命週期備註（常見的幾種）
    '通用料：多家生產同名料號，BoM 沒寫製造商和完整後綴，查了也對不到單一原廠，所以沒有上網查；通用料供應風險通常低':
      'Generic part: several makers produce this P/N and the BoM gives no maker or full suffix, so it was not looked up; supply risk for generic parts is usually low',
    'Star-wing（大陸品牌）料號，DigiKey 查不到，公開通路無生命週期資料；請向 CM 或原廠確認':
      'Star-wing (China brand) part, not on DigiKey; no public lifecycle data. Please confirm with the CM or maker',
    '字串不像完整的原廠料號（可能是簡寫或截斷），沒有上網查；請到 mpn_review.csv 補正確 MPN':
      'Does not look like a full maker P/N (abbreviated or truncated), not looked up; add the correct MPN in mpn_review.csv',
    'MPN 信心低，不查（請到 mpn_review.csv 確認正確 MPN）': 'Low MPN confidence, not looked up (confirm the MPN in mpn_review.csv)',
    '字串和 CM 料號相同，可能是 CM 內部編號（不送外部網站；請確認原廠料號）': 'Same as the CM P/N, probably a CM internal code (not sent to external sites; please confirm the maker P/N)',
    '字串含產品代碼，不像零件料號（不送外部網站）': 'Contains a product code, not a part number (not sent to external sites)',
    '看起來是規格，不是料號': 'Looks like a spec, not a P/N',
    '料號太短，查了無法確定是同一顆': 'P/N too short to be sure it is the same part',
    '未查詢（已排入待查清單）': 'Not checked yet (queued)',
    // MPN 備註
    'LLT 表 MPN 相同': 'same MPN in LLT sheet',
    'MPN 很短，可能是通用料號（如 BAT54）或少寫後綴': 'short MPN, may be generic (e.g. BAT54) or missing a suffix',
    '描述沒有 MPN，只從 P/N 推出': 'no MPN in description, derived from P/N only',
    '描述裡有多個候選：': 'several candidates in description: ',
    // 產品
    'L1 以 Spare Part List 為準': 'L1 follows the Spare Part List',
    '提醒：': 'Note: ',
    '單一': 'Single',
  };

  // ---------- 3. 有數字夾在中間的句子（用「樣式」比對） ----------
  const RULES = [
    [/網路交期較(長|短)（網路 ([\d.]+) 週 vs LLT ([\d.]+) 週(?:，差 ([\d.]+) 週)?）/g,
      (m, d, a, b, g) => `Web lead time ${d === '長' ? 'longer' : 'shorter'} (web ${a} wk vs LLT ${b} wk${g ? `, Δ ${g} wk` : ''})`],
    [/^網頁 (v[\d.]+)/, 'Web $1'],
    [/網路查詢排序：第 (\d+) 順位（依使用產品的未出貨台數）/g, 'Web lookup priority #$1 (by unshipped qty of using products)'],
    [/（對應信心：(高|中|低|無)）/g, (m, c) => '(match confidence: ' + { '高': 'High', '中': 'Med', '低': 'Low', '無': 'None' }[c] + ')'],
    [/信心：(高|中|低|無)/g, (m, c) => 'Confidence: ' + { '高': 'High', '中': 'Med', '低': 'Low', '無': 'None' }[c]],
    [/：沒有$/g, '：none'],
    [/）\s*等 (\d+) 份/g, ') and $1 ECNs in total'],
    [/（(\d+) 份）/g, '($1 ECNs)'],
    [/（查詢日 ([\d-]+)）/g, '(checked $1)'],
    [/^(同產品|其他產品) (\d+)$/, (m, a, n) => (a === '同產品' ? 'Same product ' : 'Other products ') + n],
    [/^共 ([\d,]+) 筆，畫面只顯示前 ([\d,]+) 筆；請加關鍵字縮小範圍，或匯出 Excel 看全部。$/, '$1 rows; only the first $2 are shown. Add keywords to narrow down, or export Excel to see all.'],
    [/^暫停（/, 'Paused ('],
    [/借用 (\S+?) 的 SM/g, 'Uses $1\'s SM'],
    [/已讀到（(\d+) 列電子料）/g, 'Read ($1 component rows)'],
    [/，借用 (\S+?) 的 SM/g, ', uses $1\'s SM'],
    [/去除完全重複的列 (\d+) 列/g, 'Removed $1 exact duplicate row(s)'],
    [/第 (\d+) 頁開始的 BoM 和第 (\d+) 頁的一模一樣，整份重複，已略過/g, 'BoM from page $1 is identical to page $2; duplicate skipped'],
    [/L1 以下 (\d+) 列/g, '$1 rows below L1'],
    [/共 ([\d,]+) 筆 · 第 (\d+)\/(\d+) 頁/g, '$1 rows · page $2/$3'],
    [/共 ([\d,]+) 筆/g, '$1 rows'],
    [/差 ([\d.]+) 週/g, 'Δ $1 wk'],
    [/([\d.]+) 週/g, '$1 wk'],
    [/未出貨 ([\d,]+) 台/g, 'Unshipped $1 units'],
    [/([\d,]+) 台/g, '$1 units'],
    [/…等 (\d+) 個/g, '… $1 total'],
    [/用在 (\d+) 個產品/g, 'used in $1 products'],
    [/第 (\d+) 順位/g, '#$1'],
    [/(\d+) 筆/g, '$1 rows'],
  ];

  // 全形標點 → 半形（最後才做，只在已經翻過的字串上）
  const PUNCT = [['（', ' ('], ['）', ')'], ['：', ': '], ['；', '; '], ['，', ', '], ['、', ', '], ['｜', ' | '],
    ['／', ' / '], ['＝', ' = '], ['＋', ' + '], ['～', ' ~ '], ['。', '. '], ['「', '"'], ['」', '"'], ['？', '?']];

  // ---------- 翻譯一段字 ----------
  const ALL = Object.assign({}, DATA_DICT, DICT);
  // 太短、太常見的字只在「整段完全相同」時換，避免把長句子裡的一小段換錯
  const EXACT_ONLY = new Set(['資料', '網頁', '全部', '產品', '是', '否', '衝突', '零件', '借用', '沒有', '種類', '日期', '類型',
    '數量', '料號', '描述', '品名', '提示', '狀態', '品牌', '範圍', '關鍵字', '層級', '用量', '料別', '變更', '備註', '清除', '單位',
    '報價單', '說明', '週', '關鍵', '中', '高', '低', '無', '其他', '單一', '暫停', '未出貨', '同產品', '至少', '的 SM', '項目', '內容']);
  const keys = Object.keys(ALL).filter(k => k.length >= 2 && !EXACT_ONLY.has(k)).sort((a, b) => b.length - a.length);
  const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const KEY_RE = new RegExp(keys.map(esc).join('|'), 'g');

  let lang = 'zh';
  try { lang = localStorage.getItem(LANG_KEY) === 'en' ? 'en' : 'zh'; } catch (e) { /* 用預設 */ }

  const hasCjk = t => CJK.test(t.replace(/[（）：；，、｜／＝＋～。「」？]/g, ''));
  function punct(t) {
    PUNCT.forEach(([a, b]) => { t = t.split(a).join(b); });
    return t.replace(/ {2,}/g, ' ').replace(/\( /g, '(').replace(/ \)/g, ')').replace(/ ([,.;:])/g, '$1').replace(/^ +/, '');   // 句尾空白保留（後面可能接粗體字）
  }
  function exact(t) { return Object.prototype.hasOwnProperty.call(ALL, t) ? ALL[t] : null; }

  function toEnglish(text) {
    if (!text || !CJK.test(text)) return text;
    const lead = text.match(/^\s*/)[0], tail = text.match(/\s*$/)[0], core = text.trim();
    if (exact(core) !== null) return lead + exact(core) + tail;
    let s = core;
    RULES.forEach(([re, to]) => { s = s.replace(re, to); });
    if (exact(s) !== null) return lead + exact(s) + tail;
    const whole = s.replace(KEY_RE, k => ALL[k]);
    if (!hasCjk(whole)) return lead + punct(whole) + tail;
    // 還有中文：多半是資料原文（例如查詢備註、CM 寫的中文品名）。
    // 一小段一小段處理：整段翻得完的才換成英文，翻不完的留中文原文，免得變成中英夾雜的怪句子。
    const out = s.split(/(｜|；|。|\n| · )/).map((seg, i) => {
      if (i % 2) return seg;                       // 分隔符號本身
      const t = seg.trim();
      if (!t || !CJK.test(t)) return seg;
      if (exact(t) !== null) return ' ' + exact(t) + ' ';
      const e = t.replace(KEY_RE, k => ALL[k]);
      return hasCjk(e) ? seg : ' ' + punct(e) + ' ';
    }).join('').replace(/ {2,}/g, ' ').trim();
    return lead + out + tail;
  }
  // 給 JS 用（匯出 Excel、alert）：英文模式才翻
  function tr(text) { return lang === 'en' && typeof text === 'string' ? toEnglish(text) : text; }

  // ---------- 換畫面上的字 ----------
  const SKIP_TAGS = { SCRIPT: 1, STYLE: 1, TEXTAREA: 1, CODE: 1 };
  const ATTRS = ['title', 'placeholder'];

  function skipped(el) {
    for (let e = el; e; e = e.parentElement) {
      if (SKIP_TAGS[e.tagName] || (e.hasAttribute && e.hasAttribute('data-no-i18n'))) return true;
    }
    return false;
  }

  function doText(node) {
    const v = node.nodeValue;
    if (lang === 'en') {
      if (node.__en === v || !CJK.test(v)) return;
      if (node.parentElement && skipped(node.parentElement)) return;
      node.__zh = v;
      const out = toEnglish(v);
      // <option> 沒有寫 value 時，value 就是顯示的字；先把中文存成 value，篩選才不會壞
      const p = node.parentElement;
      if (p && p.tagName === 'OPTION' && !p.hasAttribute('value')) p.setAttribute('value', v);
      node.__en = out;
      if (out !== v) node.nodeValue = out;
    } else if (node.__zh !== undefined && node.__en === v) {
      node.nodeValue = node.__zh;
      node.__en = undefined;
    }
  }

  function doAttrs(el) {
    if (skipped(el)) return;
    el.__zhAttr = el.__zhAttr || {};
    el.__enAttr = el.__enAttr || {};
    ATTRS.forEach(a => {
      const v = el.getAttribute(a);
      if (v === null) return;
      if (lang === 'en') {
        if (el.__enAttr[a] === v || !CJK.test(v)) return;
        el.__zhAttr[a] = v;
        const out = toEnglish(v);
        el.__enAttr[a] = out;
        el.setAttribute(a, out);
      } else if (el.__zhAttr[a] !== undefined && el.__enAttr[a] === v) {
        el.setAttribute(a, el.__zhAttr[a]);
        el.__enAttr[a] = undefined;
      }
    });
  }

  function walk(root) {
    if (!root) return;
    if (root.nodeType === 3) { doText(root); return; }
    if (root.nodeType !== 1) return;
    if (SKIP_TAGS[root.tagName]) return;
    doAttrs(root);
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    let n;
    while ((n = tw.nextNode())) {
      if (n.nodeType === 3) doText(n);
      else doAttrs(n);
    }
  }

  // 畫面有變動（重畫表格、開側欄…）就把新的字也換掉
  const obs = new MutationObserver(list => {
    if (lang !== 'en') return;
    list.forEach(m => {
      if (m.type === 'characterData') doText(m.target);
      else if (m.type === 'attributes') doAttrs(m.target);
      else m.addedNodes.forEach(walk);
    });
  });

  function apply() {
    document.documentElement.lang = lang === 'en' ? 'en' : 'zh-Hant';
    walk(document.documentElement);
    const b = document.getElementById('btnLang');
    if (b) b.textContent = lang === 'en' ? '中文' : 'English';
  }

  function setLang(l) {
    lang = l === 'en' ? 'en' : 'zh';
    try { localStorage.setItem(LANG_KEY, lang); } catch (e) { /* 存不了就只換這次 */ }
    apply();
  }

  function start() {
    const b = document.getElementById('btnLang');
    if (b) b.onclick = () => setLang(lang === 'en' ? 'zh' : 'en');
    obs.observe(document.documentElement, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ATTRS });
    apply();
  }

  window.I18N = { tr, setLang, lang: () => lang, _toEnglish: toEnglish };
  // 這支程式放在 <body> 最後面載入，上面的畫面已經在了，直接開始（避免先閃一下中文）
  start();
})();
