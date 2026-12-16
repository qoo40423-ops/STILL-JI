/** STILL JI V8.5.2｜正式環境候選（由已驗收 V8.4.1 衍生）
 * 只能部署至獨立「正式」Apps Script 專案，勿覆蓋 TEST 專案。
 * 先執行 productionPreflightReadOnly()，通過後才部署。
 * 設定 PROD_SPREADSHEET_ID、STILLJI_ENV=PROD；正式推播開關請另行核對。
 * 請勿將 Token、銀行帳號、個資貼入程式或 GitHub。
 */
const PROD_EXPECTED_SPREADSHEET_ID_ = "1F_iO3anYU0V9FpryvVn1LfmEFO4HSox9JFk5gsmtgzo";
const PROD_EXPECTED_SPREADSHEET_NAME_ = 'STILL JI｜正式訂單管理';
function productionSpreadsheet_() {
  if (cfg_('STILLJI_ENV') !== 'PROD') throw new Error('安全停止：STILLJI_ENV 必須為 PROD');
  const id=cfg_('PROD_SPREADSHEET_ID');
  if(id !== PROD_EXPECTED_SPREADSHEET_ID_) throw new Error('安全停止：正式試算表 ID 不符');
  const testId=cfg_('TEST_SPREADSHEET_ID');
  if(!testId) throw new Error('安全停止：必須設定 TEST_SPREADSHEET_ID 以確認環境隔離');
  if(id===testId) throw new Error('安全停止：正式與 TEST 指向同一試算表');
  if(testId !== '1wtGzPPY3ylO2b296SU9XdiHIVfntYJ-ec-mB6ojTL48') throw new Error('安全停止：TEST 試算表 ID 與本次確認的環境不符');
  const ss=SpreadsheetApp.openById(id);
  if(ss.getId()!==PROD_EXPECTED_SPREADSHEET_ID_ || ss.getName()!==PROD_EXPECTED_SPREADSHEET_NAME_)
    throw new Error('安全停止：正式試算表名稱或 ID 不符');
  return ss;
}
function productionPreflightReadOnly() {
  const ss=productionSpreadsheet_();
  const required=[['現場自取',HEADERS],['宅配到府',HEADERS],['訂單商品明細',DETAIL_HEADERS]];
  required.forEach(pair=>{
    const sh=ss.getSheetByName(pair[0]);
    if(!sh) throw new Error('缺少工作表：'+pair[0]);
    const h=sh.getRange(1,1,1,pair[1].length).getDisplayValues()[0];
    if(JSON.stringify(h)!==JSON.stringify(pair[1])) throw new Error('標題不符：'+pair[0]);
  });
  const p=ss.getSheetByName(PAY_SHEET_NAME_);
  if(!p)throw new Error('缺少「付款管理」工作表：請先將正式副本的「TEST付款管理」重新命名');
  const h=p.getRange(1,1,1,PAY_HEADERS_.length).getDisplayValues()[0];
  if(JSON.stringify(h)!==JSON.stringify(PAY_HEADERS_))throw new Error('付款管理表標題不符');
  const existing = ['現場自取','宅配到府','訂單商品明細',PAY_SHEET_NAME_].map(name=>{
    const sh=ss.getSheetByName(name);
    return {name:name,rows:Math.max(0,sh.getLastRow()-1)};
  });
  Logger.log('正式資料表現有資料列數（不含標題）：'+existing.map(x=>x.name+'='+x.rows).join('、'));
  if(existing.some(x=>x.rows>0)) throw new Error('安全停止：正式表仍有舊資料列，請先備份並確認清理，再重新預檢；本函式不會刪除資料');
  // 本版不要求 外部訊息 Login，且不發送 Messaging API 訂單通知。
  Logger.log('PASS｜正式試算表 ID、名稱及四張工作表標題已通過唯讀檢查');
  Logger.log('提醒：本檢查不會驗證銀行實際入帳或公開權限');
}
const TEST_SHEETS = ['現場自取','宅配到府'];
const HEADERS = ['訂單編號','訂單類型','姓名','手機號碼','配送地址','預訂日期','時段','6入數量','12入數量','15入數量','應付總金額','發票與統編資訊','訂單狀態','成立時間','備註','快遞單號','老婆餅盒數','太陽餅盒數','土鳳梨酥盒數'];
const BUNDLE_SHEET_NAME_ = '訂單箱裝組合';
const BUNDLE_HEADERS_ = ['訂單編號','訂單類型','預訂日期','商品','每組盒數','組數','合計盒數'];
const DETAIL_HEADERS = ['訂單編號','訂單類型','預訂日期','商品','規格','每盒入數','盒數','單價','小計','計入產能','製作數量'];
const PRODUCTS = {
  '蛋黃酥': {'6':300,'12':600,'15':750},
  '老婆餅': {'12':400}, '太陽餅': {'12':400}, '土鳳梨酥': {'12':460}
};
function cfg_(key) { return PropertiesService.getScriptProperties().getProperty(key) || ''; }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function fail_(message) { throw new Error(message); }
function nonnegInt_(n, label) {
  if (!Number.isSafeInteger(Number(n)) || Number(n) < 0) fail_(label+'必須是非負整數');
  return Number(n);
}
function parseLegacyEgg_(spec) {
  const out = {b6:0,b12:0,b15:0};
  String(spec||'').split('、').forEach(part => {
    // 新品項名稱不應誤算成蛋黃酥
    if (/老婆餅|太陽餅|鳳梨酥/.test(part)) return;
    const m = part.match(/[×xX]\s*(\d+)\s*(?:盒|組|個)/);
    const qty = m ? Number(m[1]) : 1;
    if (/6\s*入/.test(part)) {
      const group = part.match(/(4|10|15)\s*盒組/);
      out.b6 += qty * (group ? Number(group[1]) : 1);
    } else if (/12\s*入/.test(part)) out.b12 += qty;
    else if (/15\s*入/.test(part)) out.b15 += qty;
  });
  return out;
}
function normalizedItems_(data) {
  if (Array.isArray(data.items) && data.items.length) {
    return data.items.map((raw, idx) => {
      const name = String(raw.product||'').trim();
      const size = nonnegInt_(raw.size, '規格');
      const qty = nonnegInt_(raw.quantity, '盒數');
      if (!PRODUCTS[name] || PRODUCTS[name][String(size)] === undefined || qty < 1) fail_('第 '+(idx+1)+' 項商品規格不正確');
      const unitPrice = PRODUCTS[name][String(size)];
      return {product:name,size:size,quantity:qty,unitPrice:unitPrice,subtotal:qty*unitPrice};
    });
  }
  // 舊版蛋黃酥 productSpec 相容：不在此猜測舊組合折扣及運費
  const spec = String(data.productSpec||'');
  if (/老婆餅|太陽餅|鳳梨酥/.test(spec)) fail_('新糕點必須使用 items 結構傳送，不能只傳 productSpec');
  const egg = parseLegacyEgg_(spec);
  if (!egg.b6 && !egg.b12 && !egg.b15) fail_('訂單沒有有效商品');
  return [6,12,15].filter(size => egg['b'+size]).map(size => ({product:'蛋黃酥',size:size,quantity:egg['b'+size],unitPrice:PRODUCTS['蛋黃酥'][String(size)],subtotal:egg['b'+size]*PRODUCTS['蛋黃酥'][String(size)]}));
}
function parcelRate_(n, capacity, cheapMax) {
  const full = Math.floor(n/capacity), rem = n%capacity;
  return {fee:full*210+(rem===0?0:rem<=cheapMax?170:210), parcels:full+(rem?1:0)};
}
function generalFreight_(items) {
  const pastry = items.filter(x => x.product==='老婆餅'||x.product==='太陽餅').reduce((s,x)=>s+x.quantity,0);
  const pineapple = items.filter(x => x.product==='土鳳梨酥').reduce((s,x)=>s+x.quantity,0);
  if (!pastry && !pineapple) return {fee:0,parcels:0};
  if (pastry && pineapple) {
    const total = pastry+pineapple;
    if (total>10 || pastry>8) fail_('一般糕點混裝超過已確認級距，需人工確認運費');
    return {fee:210,parcels:1};
  }
  return pastry ? parcelRate_(pastry,8,1) : parcelRate_(pineapple,10,2);
}
/** 已確認的蛋黃酥免運門檻（僅限蛋黃酥本身）。
 * 12入 >=7盒、15入 >=5盒；6入只確認10盒組及15盒組免運。
 * 6入4盒特價及跨規格組合價仍需依原前端人工核對。
 */
function eggFreeShipping_(eggItems) {
  const count = size => eggItems.filter(x=>x.size===size).reduce((s,x)=>s+x.quantity,0);
  const b6=count(6), b12=count(12), b15=count(15);
  return b12>=7 || b15>=5 || b6===10 || b6===15;
}
/** 12入與15入可混裝，每件最多10盒；免運時含宜花東加價一併免除。
 * 6入舊組合仍交人工核對，不在此推定其裝箱或折扣。
 */
function eggFreight_(eggItems, remote) {
  const count = size => eggItems.filter(x=>x.size===size).reduce((s,x)=>s+x.quantity,0);
  const b6=count(6), b12=count(12), b15=count(15);
  if (!b6 && !b12 && !b15) return {fee:0,remoteFee:0,parcels:0,free:false,needsReview:false};
  const free=eggFreeShipping_(eggItems);
  if (b6) return {fee:0,remoteFee:0,parcels:0,free:free,needsReview:true};
  const boxes=b12+b15;
  const parcels=Math.ceil(boxes/10);
  if (free) return {fee:0,remoteFee:0,parcels:parcels,free:true,needsReview:false};
  // 未免運時，12入與15入合計不會超過10盒（各自門檻7與5盒）。
  const fee=boxes<=2?170:210;
  return {fee:fee,remoteFee:remote?parcels*10:0,parcels:parcels,free:false,needsReview:false};
}
function getSheet_(ss,name,headers) {
  let sheet=ss.getSheetByName(name);
  if (!sheet) { sheet=ss.insertSheet(name); sheet.appendRow(headers); }
  else if (sheet.getLastRow()===0) sheet.appendRow(headers);
  // TEST v5.1: A～P 為舊有欄位（P 是手動快遞單號），只新增 Q～S。
  if (headers===HEADERS) {
    if (sheet.getMaxColumns()<19)
      sheet.insertColumnsAfter(sheet.getMaxColumns(),19-sheet.getMaxColumns());
    const names=['老婆餅盒數','太陽餅盒數','土鳳梨酥盒數'];
    // 先檢查所有目標欄，確認沒有無標題的舊資料，才寫入標題。
    for (let j=0;j<3;j++) {
      const col=17+j;
      const title=String(sheet.getRange(1,col).getDisplayValue()).trim();
      if (title && title!==names[j]) fail_('TEST 主表第 '+col+' 欄已有其他欄名，停止寫入');
      if (!title && sheet.getLastRow()>1) {
        const values=sheet.getRange(2,col,sheet.getLastRow()-1,1).getDisplayValues();
        if (values.some(r=>r[0]!=='')) fail_('TEST 主表第 '+col+' 欄已有無標題資料，請先人工確認');
      }
    }
    for (let j=0;j<3;j++) {
      const cell=sheet.getRange(1,17+j);
      if (!cell.getDisplayValue()) cell.setValue(names[j]);
    }
  }
  return sheet;
}
function exists_(ss,id) {
  return TEST_SHEETS.some(name=>{
    const s=ss.getSheetByName(name);
    return s && s.getLastRow()>1 && s.getRange(2,1,s.getLastRow()-1,1).getDisplayValues().some(r=>r[0]===id);
  });
}

/** 雙11候選報價：4盒、10盒、15盒組合；依明確箱裝組合計算。
 * 只做候選報價，店家仍需核定金額與運費。不得單憑19盒推斷是4+15組。
 */
function double11Quote_(mode, items, now, eggBundles) {
  const dateTW=Utilities.formatDate(now || new Date(),'Asia/Taipei','yyyy-MM-dd');
  if(dateTW<'2026-11-04'||dateTW>'2026-11-11'||mode!=='宅配到府'||!Array.isArray(items)||items.length!==1)return null;
  const item=items[0];
  if(item.product!=='蛋黃酥'||Number(item.size)!==6)return null;
  const count=Number(item.quantity);
  let code=null,total=null;
  if(Array.isArray(eggBundles)&&eggBundles.length){
    const valid=eggBundles.every(x=>[4,10,15].includes(Number(x.boxesPerBundle))&&Number.isSafeInteger(Number(x.quantity))&&Number(x.quantity)>0);
    const sizes=eggBundles.map(x=>Number(x.boxesPerBundle));
    if(!valid||new Set(sizes).size!==sizes.length||
       eggBundles.reduce((a,x)=>a+Number(x.boxesPerBundle)*Number(x.quantity),0)!==count)return null;
    total=eggBundles.reduce((a,x)=>a+({4:1250,10:2900,15:4300}[Number(x.boxesPerBundle)])*Number(x.quantity),0);
    code='DOUBLE11_EGG6_BUNDLES';
  } else if([4,10,15].includes(count)){
    // 舊送單格式相容；19盒必須帶明確的組合明細才可享合併優惠。
    code='DOUBLE11_EGG6_'+count;
    total=({4:1250,10:2900,15:4300})[count];
  }
  if(total===null)return null;
  return {code:code,quotedTotal:total,paymentDeadlineTW:'2026-11-11 23:59',approved:false,requiresManualReview:true};
}

/** 只測試純邏輯，不讀寫試算表、不發 外部訊息。 */
function testDouble11QuoteOnce() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testDouble11QuoteOnce');
  const date = s => new Date(s + 'T12:00:00+08:00');
  const item = (n, product='蛋黃酥', size=6) =>
    [{product:product,size:size,quantity:n}];
  const cases = [
    ['4盒符合', '宅配到府', item(4), '2026-11-11', 1250],
    ['10盒符合', '宅配到府', item(10), '2026-11-04', 2900],
    ['15盒符合', '宅配到府', item(15), '2026-11-04', 4300],
    ['活動前不符合', '宅配到府', item(4), '2026-11-03', null],
    ['活動後不符合', '宅配到府', item(4), '2026-11-12', null],
    ['自取不符合', '現場自取', item(4), '2026-11-11', null],
    ['5盒不符合', '宅配到府', item(5), '2026-11-11', null],
    ['其他規格不符合', '宅配到府', item(4,'蛋黃酥',12), '2026-11-11', null],
    ['其他商品不符合', '宅配到府', item(4,'老婆餅',12), '2026-11-11', null],
    ['混合品項不符合', '宅配到府', [...item(4),...item(1,'老婆餅',12)], '2026-11-11', null]
  ];
  cases.forEach(([label, mode, items, day, expected]) => {
    const result = double11Quote_(mode, items, date(day));
    if ((result ? result.quotedTotal : null) !== expected)
      throw new Error('FAIL｜'+label);
    if (result && (result.approved !== false || !result.requiresManualReview))
      throw new Error('FAIL｜不得自動核准：'+label);
  });
  const combo=double11Quote_('宅配到府',item(19),date('2026-11-04'),[{boxesPerBundle:4,quantity:1},{boxesPerBundle:15,quantity:1}]);
  if(!combo||combo.quotedTotal!==5550||combo.approved!==false)throw new Error('FAIL｜雙11 4+15合併報價');
  if(double11Quote_('宅配到府',item(19),date('2026-11-04'))!==null)throw new Error('FAIL｜不得只憑19盒套優惠');
  Logger.log('PASS｜雙11報價資格 11/11（含4+15合併）；未寫入訂單、未發送 外部訊息');
}

/** 訂單通知與 外部訊息 登入均已停用；保留客服 外部訊息 連結（前端）。 */

/** V8.4 TEST：公開送單經 外部訊息 驗證、後端核價後成立；僅寫 TEST。 */
/** 聯絡電話正規化：手機或台灣市話，可含分機；不修改既有訂單。 */
function normalizeContactPhone_(value) {
  const raw=String(value==null?'':value).trim()
    .replace(/[０-９]/g,c=>String(c.charCodeAt(0)-65296))
    .replace(/＃/g,'#').replace(/[（）]/g,c=>c==='（'?'(':')')
    .replace(/[－–—]/g,'-');
  const compact=raw.replace(/\s+/g,'');
  const m=compact.match(/^(.*?)(?:(?:#|分機|轉|ext\.?)(\d{1,6}))?$/i);
  if(!m)return null;
  const main=m[1].replace(/[-()]/g,'');
  const ext=m[2]||'';
  // 手機不可帶分機；市話支援常見 02、03～08、089、082、0826 等區碼。
  if(/^09\d{8}$/.test(main) && !ext)return main;
  if(!/^0\d{8,9}$/.test(main) || /^09/.test(main))return null;
  const prefixOk=/^02\d{8}$/.test(main)||/^0[3-8]\d{7,8}$/.test(main);
  if(!prefixOk)return null;
  return main+(ext?'#'+ext:'');
}

function doPost(e) {
  let lock = null;
  try {
    if (!e || !e.postData || !e.postData.contents) fail_('請由 STILL JI 訂購網站呼叫');
    const data = JSON.parse(e.postData.contents);
    if (!data || typeof data !== 'object' || Array.isArray(data)) fail_('訂單格式不正確');
    if (data.action === 'reportTransfer') return sjReportTransfer_(data);
    if (data.action || data.status || data.confirmed) fail_('公開介面不接受管理操作');
    const spreadsheetId = cfg_('PROD_SPREADSHEET_ID');
    if (!spreadsheetId) fail_('找不到 PROD_SPREADSHEET_ID');
    // 不再要求 外部訊息 Login；不信任前端傳入的身分資訊。
    const mode = String(data.mode || '').trim();
    if (!TEST_SHEETS.includes(mode)) fail_('訂購方式不正確');
    const id = String(data.orderId || '').trim();
    if (!/^ORD[A-Za-z0-9_-]{5,40}$/.test(id)) fail_('訂單編號格式不正確');
    const name = String(data.name || '').trim();
    const phone = normalizeContactPhone_(data.phone);
    if (!name || name.length > 80) fail_('姓名不正確');
    if (!phone) fail_('聯絡電話格式不正確，請輸入手機或市話（可含分機）');
    const date = String(data.date || '').trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) fail_('日期格式不正確');
    const dateObj = new Date(date + 'T12:00:00+08:00');
    if (isNaN(dateObj.getTime()) || Utilities.formatDate(dateObj, 'Asia/Taipei', 'yyyy-MM-dd') !== date)
      fail_('日期不是有效日曆日期');
    // 日期限制必須在後端同步檢查，不能只相信前端日期選擇器。
    const todayTW = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
    const yearMonth = todayTW.slice(0,7);
    const [year,month] = yearMonth.split('-').map(Number);
    const nextMonth = Utilities.formatDate(new Date(Date.UTC(year,month,1)), 'UTC', 'yyyy-MM');
    if (date < todayTW || (date.slice(0,7)!==yearMonth && date.slice(0,7)!==nextMonth))
      fail_('僅開放當月及下個月的未來日期');
    const address = mode === '宅配到府' ? String(data.address || '').trim() : '現場自取';
    if (mode === '宅配到府' && (!address || address.length > 250)) fail_('宅配地址不正確');
    if (mode === '宅配到府' && /澎湖|金門|連江|馬祖/.test(address.replace(/\s/g,'')))
      fail_('目前僅提供台灣本島宅配');
    const timeSlot = String(data.timeSlot || '').trim();
    const invoice = String(data.invoiceInfo || '個人電子發票').trim();
    if (timeSlot.length > 80 || invoice.length > 250) fail_('時段或發票資訊過長');
    const items = normalizedItems_(data);
    if (items.length > 30 || items.some(x => x.quantity > 1000 || !Number.isSafeInteger(x.subtotal)))
      fail_('商品數量超過可受理範圍');
    const egg = items.filter(x => x.product === '蛋黃酥');
    const pickupPieces = egg.reduce((sum,x) => sum + x.size * x.quantity, 0);
    if (mode === '現場自取' && pickupPieces > 0 && pickupPieces < 12)
      fail_('現場自取的蛋黃酥須滿12顆');
    // 正式核價由後端完成，完全忽略前端 totalPrice / bagFee。
    const bagQuantity=nonnegInt_(data.bagQuantity || 0,'提袋數量');
    const quote=v82PriceOrder_(mode,items,data.eggBundles,bagQuantity,address,new Date());
    if (quote.total<=0) fail_('訂單金額不正確');
    const eggCount={b6:0,b12:0,b15:0};
    egg.forEach(x=>eggCount['b'+x.size]+=x.quantity);
    const generalCount={'老婆餅':0,'太陽餅':0,'土鳳梨酥':0};
    items.forEach(x=>{if(Object.prototype.hasOwnProperty.call(generalCount,x.product))generalCount[x.product]+=x.quantity;});
    const safeText=value=>/^[=+\-@]/.test(String(value))?"'"+value:value;
    const requiresPrepayment=mode==='宅配到府'||cfg_('STILLJI_PICKUP_PREPAY_ENABLED')==='true';
    const createdAt=new Date();
    const deadline=requiresPrepayment?paymentDeadline_(createdAt,quote.promoApplied):'';
    // Preserve the exact customer-selected bundle breakdown; never infer from total boxes.
    const bundleRows=[];
    if(mode==='宅配到府' && eggCount.b6>0){
      const groups=Array.isArray(data.eggBundles)?data.eggBundles:[];
      for(const g of groups){
        const boxes=nonnegInt_(g.boxesPerBundle,'箱裝每組盒數');
        const qty=nonnegInt_(g.quantity,'箱裝組數');
        if(![4,10,15].includes(boxes)||qty<1)fail_('箱裝組合格式錯誤');
        bundleRows.push([id,mode,date,'蛋黃酥 6入',boxes,qty,boxes*qty]);
      }
    }
    const bundleSummary=bundleRows.map(r=>r[4]+'盒組×'+r[5]+'組').join(' ＋ ');
    const note='系統自動核價｜'+(bundleSummary?'箱裝組合：'+bundleSummary+'；':'')+quote.breakdown+'；'+(requiresPrepayment?'待銀行入帳核對':'淡季自取：現場付款');
    // 預付款訂單沒有完整銀行資料就安全停止，避免訂單成立卻無法付款。
    const bankName=cfg_('STILLJI_BANK_NAME');
    const bankCode=cfg_('STILLJI_BANK_CODE');
    const bankAccount=cfg_('STILLJI_BANK_ACCOUNT');
    if(requiresPrepayment&&(!bankName||!/^\d{3}$/.test(bankCode)||!/^\d{6,20}$/.test(bankAccount)))
      fail_('收款銀行資料尚未設定完整，請聯繫店家');
    const ss = productionSpreadsheet_();
    lock = LockService.getScriptLock();
    lock.waitLock(20000);
    const sheet = ss.getSheetByName(mode);
    const details = ss.getSheetByName('訂單商品明細');
    if (!sheet || !details) fail_('缺少正式訂單工作表');
    const h = sheet.getRange(1,1,1,HEADERS.length).getDisplayValues()[0];
    const dh = details.getRange(1,1,1,DETAIL_HEADERS.length).getDisplayValues()[0];
    if (JSON.stringify(h) !== JSON.stringify(HEADERS) || JSON.stringify(dh) !== JSON.stringify(DETAIL_HEADERS))
      fail_('工作表標題與程式版本不符，停止寫入');
    if (exists_(ss,id)) fail_('訂單編號重複，請勿重複送單');
    if (details.getLastRow()>1 && details.getRange(2,1,details.getLastRow()-1,1).getDisplayValues().some(r=>r[0]===id))
      fail_('偵測到未完成的訂單明細，請聯繫店家人工查核，勿重新送單');
    let bundleSheet=ss.getSheetByName(BUNDLE_SHEET_NAME_);
    if(!bundleSheet){
      bundleSheet=ss.insertSheet(BUNDLE_SHEET_NAME_);
      bundleSheet.getRange(1,1,1,BUNDLE_HEADERS_.length).setValues([BUNDLE_HEADERS_]);
      bundleSheet.setFrozenRows(1);
    }
    if(JSON.stringify(bundleSheet.getRange(1,1,1,BUNDLE_HEADERS_.length).getDisplayValues()[0])!==JSON.stringify(BUNDLE_HEADERS_))
      fail_('箱裝組合工作表標題不符，停止寫入');
    if(bundleSheet.getLastRow()>1 && bundleSheet.getRange(2,1,bundleSheet.getLastRow()-1,1).getDisplayValues().some(r=>r[0]===id))
      fail_('箱裝組合已有相同訂單編號，請人工確認');
    const ledger=paymentLedger_(ss,false);
    if(paymentFindLedger_(ledger,id)) fail_('付款紀錄編號重複');
    const mainRow = sheet.getLastRow() + 1;
    const main = [id,mode,safeText(name),"'"+phone,safeText(address),date,safeText(timeSlot),
      eggCount.b6,eggCount.b12,eggCount.b15,quote.total,safeText(invoice),
      'CONFIRMED',createdAt,note,'',generalCount['老婆餅'],generalCount['太陽餅'],generalCount['土鳳梨酥']];
    const rows = items.map(x => [id,mode,date,x.product,x.size+'入',x.size,x.quantity,x.unitPrice,x.subtotal,0,x.size*x.quantity]);
    const ledgerRow=ledger.getLastRow()+1;
    try {
      sheet.getRange(mainRow,1,1,HEADERS.length).setValues([main]);
      details.getRange(details.getLastRow()+1,1,rows.length,DETAIL_HEADERS.length).setValues(rows);
      if(bundleRows.length)bundleSheet.getRange(bundleSheet.getLastRow()+1,1,bundleRows.length,BUNDLE_HEADERS_.length).setValues(bundleRows);
      ledger.getRange(ledgerRow,1,1,PAY_HEADERS_.length).setValues([[
        id,mode,quote.total,createdAt,deadline,requiresPrepayment?'UNPAID':'PAY_ON_PICKUP','','',note
      ]]);
      SpreadsheetApp.flush();
    } catch(writeError) {
      // 若部分寫入成功，禁止當作正常訂單；留下可查核的明確紀錄。
      Logger.log('訂單多表寫入失敗，需核對訂單編號 '+id+'：'+writeError.message);
      throw new Error('訂單寫入未完成，請提供訂單編號聯繫店家，勿重複提交');
    }
    lock.releaseLock(); lock = null;
    // 無第三方登入、無外部訊息 API、無任何顧客推播。
    Logger.log('訂單成立（無外部訊息推播）：'+id);
    return json_({status:'success',orderId:id,orderStatus:'CONFIRMED',
      total:quote.total,
      message:'訂單已成立，請保存訂單編號，並依頁面顯示資訊完成付款；款項仍以店家核帳為準。'});

  } catch (err) {
    const reason = String((err && err.message) || '未知錯誤');
    Logger.log('正式送單失敗：' + reason);
    // 診斷紀錄僅記錄錯誤原因，不記錄訂單內容。
    try {
      const ss = productionSpreadsheet_();
      let logSheet = ss.getSheetByName('系統錯誤紀錄');
      if (!logSheet) {
        logSheet = ss.insertSheet('系統錯誤紀錄');
        logSheet.getRange(1, 1, 1, 3).setValues([['時間', '類型', '原因']]);
        logSheet.setFrozenRows(1);
      }
      logSheet.appendRow([new Date(), '訂單送出失敗', reason]);
    } catch (logError) {
      Logger.log('診斷紀錄寫入失敗（不影響原始錯誤回傳）');
    }
    return json_({status:'error',message:reason});
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (_) {} }
  }
}

/** TEST v4: read-only confirmation endpoint. Does not reveal personal data.
 * JSONP is needed because a locally opened HTML file cannot read GAS POST no-cors responses.
 * Require both exact order ID and phone; return only existence, never order contents.
 */
function doGet(e) {
  const p=(e&&e.parameter)||{};
  const callback=String(p.callback||'');
  const id=String(p.orderId||'').trim();
  const phone=normalizeContactPhone_(p.phone);
  if (p.action === 'checkTransferReport') return sjCheckTransferReport_(p, callback);
  let result={status:'ok',found:false};
  try {
    if (/^ORD[A-Za-z0-9_-]{5,40}$/.test(id) && phone) {
      const ss=productionSpreadsheet_();
      let order=null;
      for (const name of TEST_SHEETS) {
        const sheet=ss.getSheetByName(name);
        if (!sheet || sheet.getLastRow()<2) continue;
        const rows=sheet.getRange(2,1,sheet.getLastRow()-1,Math.max(HEADERS.length,19)).getDisplayValues();
        const match=rows.find(row=>row[0]===id && normalizeContactPhone_(row[3])===phone);
        if(match){
          order={orderId:id,mode:name,date:match[5],timeSlot:match[6],orderStatus:match[12],trackingNumber:name==='宅配到府'?String(match[15]||'').trim():'',total:match[12]==='CONFIRMED'?match[10]:null,message:match[12]==='CONFIRMED'?'訂單已成立':'訂購需求已收到，尚未成立，請勿轉帳'};
          break;
        }
      }
      if(order){
        const sheet=ss.getSheetByName('訂單商品明細');
        const items=[];
        if(sheet && sheet.getLastRow()>1){
          const rows=sheet.getRange(2,1,sheet.getLastRow()-1,9).getDisplayValues();
          rows.forEach(row=>{
            if(row[0]===id && row[1]===order.mode){
              items.push({product:row[3],spec:row[4],quantity:row[6],unitPrice:row[7],subtotal:row[8]});
            }
          });
        }
        const bundles=[];
        const bundleSheet=ss.getSheetByName(BUNDLE_SHEET_NAME_);
        if(bundleSheet && bundleSheet.getLastRow()>1){
          bundleSheet.getRange(2,1,bundleSheet.getLastRow()-1,BUNDLE_HEADERS_.length).getDisplayValues().forEach(row=>{
            if(row[0]===id && row[1]===order.mode)bundles.push({product:row[3],boxesPerBundle:Number(row[4]),quantity:Number(row[5]),totalBoxes:Number(row[6])});
          });
        }
        result={status:'ok',found:true,order:order,items:items,bundles:bundles};
      }
    }
  } catch(err){
    Logger.log('正式查單失敗：'+err.message);
    result={status:'error',found:false,message:'查詢暫時無法使用，請稍後再試'};
  }
  if (/^[A-Za-z_$][A-Za-z0-9_$]{0,70}$/.test(callback)) {
    return ContentService.createTextOutput(callback+'('+JSON.stringify(result)+');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(result);
}

// 已移除舊版 外部訊息 Messaging API 推播及其測試函式。

/** TEST v6: 四分頁的師父產能總表。B2 選單日、B18 選14天起始日。 */
/** TEST 產能同步：只有 CONFIRMED 才計入；先完整驗證，後批次寫入。 */
function refreshStats_(ss) {
  if (!ss || ss.getName() !== PROD_EXPECTED_SPREADSHEET_NAME_ || ss.getId() !== PROD_EXPECTED_SPREADSHEET_ID_ || cfg_('STILLJI_ENV')!=='PROD')
    throw new Error('產能同步安全停止：只允許指定 TEST');
  const detail = ss.getSheetByName('訂單商品明細');
  const board = ss.getSheetByName('每日產能總表');
  if (!board || !detail) throw new Error('缺少商品明細或每日產能總表');
  const statuses = new Map();
  TEST_SHEETS.forEach(mode => {
    const sheet = ss.getSheetByName(mode);
    if (!sheet || sheet.getRange(1,1).getDisplayValue() !== '訂單編號' ||
        sheet.getRange(1,13).getDisplayValue() !== '訂單狀態') throw new Error('主表欄位不正確：'+mode);
    if (sheet.getLastRow() < 2) return;
    sheet.getRange(2,1,sheet.getLastRow()-1,13).getDisplayValues().forEach(row => {
      const id = String(row[0]).trim();
      if (!id || statuses.has(id)) throw new Error('主表存在空白或重複訂單編號');
      statuses.set(id,cleanCapacityFlag_(row[12]));
    });
  });
  if (detail.getRange(1,10).getDisplayValue() !== '計入產能' ||
      detail.getRange(1,11).getDisplayValue() !== '製作數量') throw new Error('明細產能欄位不符');
  if (detail.getLastRow() < 2) { Logger.log('TEST 產能同步：沒有商品明細'); return; }
  const rows = detail.getRange(2,1,detail.getLastRow()-1,7).getValues();
  const output = rows.map(row => {
    const id = String(row[0]).trim();
    if (!statuses.has(id)) throw new Error('明細找不到主單');
    const size = Number(row[5]), quantity = Number(row[6]);
    if (!Number.isSafeInteger(size) || size <= 0 || !Number.isSafeInteger(quantity) ||
        quantity <= 0 || !Number.isSafeInteger(size*quantity)) throw new Error('明細製作數量不正確');
    return [statuses.get(id),size*quantity];
  });
  detail.getRange(2,10,output.length,2).setValues(output);
  SpreadsheetApp.flush();
  Logger.log('TEST 產能同步完成：'+output.length+'筆明細');
}

/* 舊測試功能 ensureV6Dashboard_ 已移除，避免誤操作。 */
function refreshTESTv6(){
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：refreshTESTv6');
  const ss=productionSpreadsheet_();
  if(ss.getName()!=='TEST')throw new Error('安全停止：目標試算表名稱不是 TEST');
  const lock=LockService.getScriptLock();
  lock.waitLock(20000);
  try { refreshStats_(ss); } finally { lock.releaseLock(); }
  Logger.log('TEST v6 已依 CONFIRMED 狀態同步產能。');
}
/** 預覽，不會清除資料。 */
function previewTESTv6Reset(){
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：previewTESTv6Reset');
  const ss=SpreadsheetApp.openById(cfg_('PROD_SPREADSHEET_ID'));
  Logger.log('目標試算表：'+ss.getName()+'；ID：'+ss.getId());
  Logger.log('現有分頁：'+ss.getSheets().map(s=>s.getName()+'('+s.getLastRow()+'列)').join('、'));
  Logger.log('清空會永久移除 TEST 舊訂單，請確認已有備份。正式環境不應操作。');
}
/** 危險：僅清空名為 TEST 的測試試算表；須先在 Script Properties 手動授權。 */
/* 舊測試功能 resetTESTv6 已移除，避免誤操作。 */
function testConfiguration() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testConfiguration');
  const id=cfg_('PROD_SPREADSHEET_ID');
  if(!id)throw new Error('請先設定 PROD_SPREADSHEET_ID');
  Logger.log('測試試算表可存取：'+SpreadsheetApp.openById(id).getName());
  Logger.log('此版本不使用第三方登入、訊息 Token 或推播。');
}


function testSpreadsheetConnection() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testSpreadsheetConnection');
  const id = PropertiesService.getScriptProperties()
    .getProperty('SPREADSHEET_ID');

  if (!id) {
    throw new Error('尚未設定 SPREADSHEET_ID');
  }

  const ss = SpreadsheetApp.openById(id);

  Logger.log('連線成功！');
  Logger.log('試算表名稱：' + ss.getName());
  Logger.log('工作表：' + ss.getSheets().map(s => s.getName()).join('、'));
}


/* 舊測試功能 testMultiProductOrder 已移除，避免誤操作。 */


/* 舊測試功能 testHualienFreight 已移除，避免誤操作。 */

/** 測試：花蓮蛋黃酥12入7盒免運＋老婆餅5盒／太陽餅4盒另收運費400。
 * 會在 TEST 試算表新增一筆資料；不會傳 外部訊息（除非開啟 TEST_NOTIFY_外部訊息）。
 */
/* 舊測試功能 testEggFreePlusGeneral 已移除，避免誤操作。 */

/** 安全單元測試：不寫試算表、不發外部訊息。 */
function testEggFreightRules() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testEggFreightRules');
  const egg=(size,quantity)=>({product:'蛋黃酥',size:size,quantity:quantity});
  const cases=[
    {label:'12入3盒＋15入2盒，花蓮',items:[egg(12,3),egg(15,2)],remote:true,fee:210,remoteFee:10,parcels:1},
    {label:'12入2盒，花蓮',items:[egg(12,2)],remote:true,fee:170,remoteFee:10,parcels:1},
    {label:'15入3盒，花蓮',items:[egg(15,3)],remote:true,fee:210,remoteFee:10,parcels:1},
    {label:'12入7盒，花蓮免運',items:[egg(12,7)],remote:true,fee:0,remoteFee:0,parcels:1},
    {label:'15入5盒，花蓮免運',items:[egg(15,5)],remote:true,fee:0,remoteFee:0,parcels:1},
    {label:'12入6盒＋15入4盒，花蓮',items:[egg(12,6),egg(15,4)],remote:true,fee:210,remoteFee:10,parcels:1},
    {label:'12入7盒＋15入5盒，花蓮',items:[egg(12,7),egg(15,5)],remote:true,fee:0,remoteFee:0,parcels:2}
  ];
  cases.forEach(c=>{
    const r=eggFreight_(c.items,c.remote);
    if (r.fee!==c.fee||r.remoteFee!==c.remoteFee||r.parcels!==c.parcels)
      throw new Error(c.label+' 計算錯誤：'+JSON.stringify(r));
    Logger.log('通過：'+c.label+'｜基本運費$'+r.fee+'、偏遠費$'+r.remoteFee+'、'+r.parcels+'件');
  });
  const general=generalFreight_([{product:'老婆餅',quantity:5},{product:'太陽餅',quantity:4}]);
  if(general.fee!==380||general.parcels!==2)throw new Error('一般糕點9盒拆箱測試失敗');
  Logger.log('通過：一般糕點9盒｜基本運費$380、花蓮偏遠費$20');
  Logger.log('全部安全單元測試通過；沒有寫入訂單，也沒有發送外部訊息');
}

/** 整合測試：會寫入TEST試算表，預設不發外部訊息。 */
/* 舊測試功能 testEggMixedNonFreeOrder 已移除，避免誤操作。 */

/** TEST v5：將既有測試訂單的其他糕點盒數回填至主表 Q～S 欄；不動原有 A～P 欄。 */
/* 舊測試功能 backfillGeneralCounts_TEST_v5 已移除，避免誤操作。 */

function testDuplicateOrderReadOnly() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testDuplicateOrderReadOnly');
  const ss = SpreadsheetApp.openById(
    PropertiesService.getScriptProperties()
      .getProperty('TEST_SPREADSHEET_ID')
  );

  const sheet = ss.getSheetByName('宅配到府');
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log('目前沒有宅配測試訂單');
    return;
  }

  const id = sheet.getRange(lastRow, 1).getDisplayValue();

  Logger.log('測試訂單編號：' + id);
  Logger.log('是否找到重複編號：' + exists_(ss, id));
}


/* 舊測試功能 testDuplicatePostIntegration 已移除，避免誤操作。 */

/** 一次整合驗收：寫入一筆 TEST 待確認訂單；需先將 TEST_NOTIFY_外部訊息 設為 false。 */
/* 舊測試功能 testPendingIntegrationOnce 已移除，避免誤操作。 */



/* =========================================================
 * 店家內部付款管理：TEST ONLY
 * 禁止在 doPost/doGet 呼叫這些函式；僅 Apps Script 編輯者可執行。
 * 訂單狀態：PENDING_REVIEW -> CONFIRMED -> CANCELLED（逾期未付款）
 * 已付款記在獨立「TEST付款管理」表，不另改訂單狀態。
 * ========================================================= */
const PAY_SHEET_NAME_ = '付款管理';
const PAY_HEADERS_ = ['訂單編號','訂單類型','核定金額','成立時間','付款期限','付款狀態','帳號末五碼','核對時間','管理備註'];

function paymentTestSheet_() {
  const id=cfg_('PROD_SPREADSHEET_ID');
  if(!id) throw new Error('未設定 PROD_SPREADSHEET_ID');
  const ss=productionSpreadsheet_();
  return ss;
}
function paymentLedger_(ss, create) {
  let sheet=ss.getSheetByName(PAY_SHEET_NAME_);
  if(!sheet && create) {
    sheet=ss.insertSheet(PAY_SHEET_NAME_);
    sheet.getRange(1,1,1,PAY_HEADERS_.length).setValues([PAY_HEADERS_]);
    sheet.setFrozenRows(1);
  }
  if(!sheet) throw new Error('付款管理表尚未建立');
  const headers=sheet.getRange(1,1,1,PAY_HEADERS_.length).getDisplayValues()[0];
  if(JSON.stringify(headers)!==JSON.stringify(PAY_HEADERS_))
    throw new Error('付款管理表標題不符，停止寫入');
  return sheet;
}
function paymentFindOrder_(ss,id) {
  if(!/^ORD[A-Za-z0-9_-]{5,40}$/.test(id)) throw new Error('訂單編號格式不正確');
  const found=[];
  TEST_SHEETS.forEach(mode=>{
    const sh=ss.getSheetByName(mode);
    if(!sh || sh.getRange(1,13).getDisplayValue()!=='訂單狀態') throw new Error('訂單表結構錯誤');
    if(sh.getLastRow()<2) return;
    sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues().forEach((row,i)=>{
      if(row[0]===id) found.push({sheet:sh,row:i+2,mode:mode});
    });
  });
  if(found.length!==1) throw new Error('訂單不存在或重複，停止操作');
  return found[0];
}
function paymentFindLedger_(sheet,id) {
  if(sheet.getLastRow()<2) return null;
  const matches=[];
  sheet.getRange(2,1,sheet.getLastRow()-1,1).getDisplayValues().forEach((r,i)=>{
    if(r[0]===id)matches.push(i+2);
  });
  if(matches.length>1)throw new Error('付款管理表訂單重複');
  return matches.length?matches[0]:null;
}
function paymentDeadline_(confirmedAt, promo) {
  const threeDays=new Date(confirmedAt.getTime()+72*3600000);
  const promoCutoff=new Date('2026-11-11T23:59:59+08:00');
  return promo && promoCutoff<threeDays ? promoCutoff : threeDays;
}
function paymentIsPromo_(orderRow) {
  return String(orderRow[14]||'').indexOf('雙11候選方案=')>=0;
}
function paymentRequireTestMode_() {
  // 正式無外部訊息版不讀取舊通知開關；舊測試管理函式仍由各自的停用保護阻擋。
}
function paymentLocked_(fn) {
  const lock=LockService.getScriptLock();
  lock.waitLock(20000);
  try{return fn();}finally{lock.releaseLock();}
}

/** 店家確認後才呼叫：金額由店家輸入，不接受顧客前端報價。
 * 範例（請先改成真實 TEST 訂單編號）：adminConfirmTestOrder_('ORDxxxxx',1250)
 * 特別提醒：優惠資格及偏遠運費需由店家人工核對。
 */
function adminConfirmTestOrder_(id, approvedTotal) {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：adminConfirmTestOrder_');
  paymentRequireTestMode_();
  if(!Number.isSafeInteger(approvedTotal)||approvedTotal<=0)
    throw new Error('核定金額須為正整數');
  return paymentLocked_(()=>{
    const ss=paymentTestSheet_();
    const order=paymentFindOrder_(ss,id);
    const row=order.sheet.getRange(order.row,1,1,HEADERS.length).getValues()[0];
    if(row[12]!=='PENDING_REVIEW') throw new Error('只允許確認待審訂單');
    const ledger=paymentLedger_(ss,false);
    if(paymentFindLedger_(ledger,id))throw new Error('已存在付款管理紀錄');
    const confirmedAt=new Date();
    const promo=paymentIsPromo_(row);
    const requiresPrepayment=(order.mode==='宅配到府'||(order.mode==='現場自取'&&cfg_('STILLJI_PICKUP_PREPAY_ENABLED')==='true'));
    const deadline=requiresPrepayment?paymentDeadline_(confirmedAt,promo):'';
    if(promo && confirmedAt.getTime()>new Date('2026-11-11T23:59:59+08:00').getTime())
      throw new Error('雙11活動已截止，不可確認優惠訂單');
    // 先寫入付款紀錄，再將訂單轉為成立；若訂單寫入失敗，刪除新增的紀錄。
    const newRow=ledger.getLastRow()+1;
    ledger.getRange(newRow,1,1,PAY_HEADERS_.length).setValues([[
      id,order.mode,approvedTotal,confirmedAt,deadline,requiresPrepayment?'UNPAID':'PAY_ON_PICKUP','','',
      !requiresPrepayment?'淡季自取：現場付款':(promo?'雙11方案：請確認付款截止日期':'需預付款：成立後72小時內付款')
    ]]);
    try {
      order.sheet.getRange(order.row,11).setValue(approvedTotal);
      order.sheet.getRange(order.row,13,1,2).setValues([['CONFIRMED',confirmedAt]]);
      refreshStats_(ss);
      SpreadsheetApp.flush();
    } catch(err) {
      // 失敗回復，保留詳細記錄以便人工檢查。
      try {
        order.sheet.getRange(order.row,11).setValue('');
        order.sheet.getRange(order.row,13,1,2).setValues([['PENDING_REVIEW','']]);
        ledger.getRange(newRow,1,1,PAY_HEADERS_.length).clearContent();
        refreshStats_(ss);
      }catch(rollback){Logger.log('⚠ 回滾失敗，請人工核對：'+rollback.message);}
      throw err;
    }
    Logger.log('TEST 訂單已確認：'+id+'；'+(requiresPrepayment?('付款期限（台灣時間）：'+Utilities.formatDate(deadline,'Asia/Taipei','yyyy-MM-dd HH:mm')):'現場自取免預付')); 
    return {id:id,approvedTotal:approvedTotal,deadline:deadline};
  });
}

/** 人工對帳完成後，由管理員登記已付款；末五碼只作對帳輔助，不代表已付款。 */
function adminMarkTestPaid_(id,lastFive) {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：adminMarkTestPaid_');
  paymentRequireTestMode_();
  if(!/^\d{5}$/.test(String(lastFive)))throw new Error('末五碼必須是5位數字');
  return paymentLocked_(()=>{
    const ss=paymentTestSheet_(),order=paymentFindOrder_(ss,id);
    if(order.sheet.getRange(order.row,13).getDisplayValue()!=='CONFIRMED')
      throw new Error('只有已成立訂單可以登記付款');
    const ledger=paymentLedger_(ss,false),r=paymentFindLedger_(ledger,id);
    if(!r)throw new Error('找不到付款管理紀錄');
    if(order.mode!=='宅配到府')throw new Error('淡季自取免預付，請使用現場收款流程');
    const current=ledger.getRange(r,6).getDisplayValue();
    if(current!=='UNPAID')throw new Error('付款狀態不是 UNPAID，停止操作');
    // 只允許銀行已確認入帳後呼叫；不會因末五碼吻合而自動標記。
    ledger.getRange(r,7).setNumberFormat('@');
    ledger.getRange(r,6,1,3).setValues([['PAID',String(lastFive),new Date()]]);
    Logger.log('TEST 已人工核對付款：'+id);
  });
}

/** 只取消超過付款期限的 CONFIRMED + UNPAID 訂單。 */
function adminExpireTestUnpaid_() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：adminExpireTestUnpaid_');
  paymentRequireTestMode_();
  return paymentLocked_(()=>{
    const ss=paymentTestSheet_(),ledger=paymentLedger_(ss,false);
    const count=ledger.getLastRow()-1;
    if(count<=0){Logger.log('TEST 沒有待檢查付款紀錄');return;}
    const rows=ledger.getRange(2,1,count,PAY_HEADERS_.length).getValues();
    const now=new Date(),expired=[];
    // 全部預檢通過才寫入；發現資料異常時停止，不猜測。
    rows.forEach((r,i)=>{
      if(r[5]!=='UNPAID')return;
      if(r[1]!=='宅配到府'&&r[1]!=='現場自取')throw new Error('付款類型不正確：'+r[0]); // 只處理有 UNPAID 紀錄的預付款訂單
      if(!(r[4] instanceof Date)||isNaN(r[4].getTime()))
        throw new Error('付款期限不是有效日期：'+r[0]);
      if(now<=r[4])return;
      const order=paymentFindOrder_(ss,String(r[0]));
      if(order.mode!==r[1])throw new Error('付款類型不一致：'+r[0]);
      const status=order.sheet.getRange(order.row,13).getDisplayValue();
      if(status!=='CONFIRMED')throw new Error('逾期訂單狀態不一致：'+r[0]);
      expired.push({order:order,ledgerRow:i+2,id:r[0]});
    });
    expired.forEach(x=>{
      x.order.sheet.getRange(x.order.row,13).setValue('CANCELLED');
      ledger.getRange(x.ledgerRow,6).setValue('EXPIRED');
    });
    if(expired.length)refreshStats_(ss);
    Logger.log('TEST 逾期未付款取消：'+expired.length+' 筆');
  });
}

/** 單次測試：不讀寫試算表、不通知。 */
function testPaymentRulesOnce() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testPaymentRulesOnce');
  const base=new Date('2026-11-04T12:00:00+08:00');
  const ordinary=paymentDeadline_(base,false);
  const promo=paymentDeadline_(new Date('2026-11-11T12:00:00+08:00'),true);
  const expectedOrd=new Date('2026-11-07T12:00:00+08:00').getTime();
  const expectedPromo=new Date('2026-11-11T23:59:59+08:00').getTime();
  if(ordinary.getTime()!==expectedOrd)throw new Error('FAIL｜一般訂單72小時');
  if(promo.getTime()!==expectedPromo)throw new Error('FAIL｜雙11付款截止');
  if(paymentDeadline_(base,true).getTime()!==expectedOrd)
    throw new Error('FAIL｜優惠訂單仍須遵守較早的72小時期限');
  Logger.log('PASS｜付款期限 3/3；未讀寫試算表、未發 外部訊息');
}


/** 一鍵驗收前檢查：只讀取 TEST，不新增、不取消、不發 外部訊息。 */
function testPaymentIntegrationPreflightOnce() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testPaymentIntegrationPreflightOnce');
  paymentRequireTestMode_();
  const ss=paymentTestSheet_();
  const checks=[];
  function check(label,ok){if(!ok)throw new Error('FAIL｜'+label);checks.push(label);}
  TEST_SHEETS.forEach(mode=>{
    const sh=ss.getSheetByName(mode);
    check(mode+' 主表存在',!!sh);
    const headers=sh.getRange(1,1,1,HEADERS.length).getDisplayValues()[0];
    check(mode+' 主表標題一致',JSON.stringify(headers)===JSON.stringify(HEADERS));
  });
  const detail=ss.getSheetByName('訂單商品明細');
  check('商品明細存在',!!detail);
  check('商品明細標題一致',JSON.stringify(detail.getRange(1,1,1,DETAIL_HEADERS.length).getDisplayValues()[0])===JSON.stringify(DETAIL_HEADERS));
  check('每日產能總表存在',!!ss.getSheetByName('每日產能總表'));
  const ledger=ss.getSheetByName(PAY_SHEET_NAME_);
  if(ledger){
    check('付款管理表標題一致',JSON.stringify(ledger.getRange(1,1,1,PAY_HEADERS_.length).getDisplayValues()[0])===JSON.stringify(PAY_HEADERS_));
  } else Logger.log('提醒｜付款管理表尚未建立；第一筆管理確認時才會建立');
  const a=paymentDeadline_(new Date('2026-11-04T12:00:00+08:00'),false);
  check('一般付款72小時',a.getTime()===new Date('2026-11-07T12:00:00+08:00').getTime());
  const b=paymentDeadline_(new Date('2026-11-11T12:00:00+08:00'),true);
  check('雙11期限截止',b.getTime()===new Date('2026-11-11T23:59:59+08:00').getTime());
  Logger.log('PASS｜付款管理整合前檢查 '+checks.length+'/'+checks.length+'；僅讀取 TEST；未新增/修改訂單；未發 外部訊息');
}

/** 只預覽逾期候選，不修改資料。用來避免誤取消。 */
function previewTestUnpaidExpiryOnce() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：previewTestUnpaidExpiryOnce');
  paymentRequireTestMode_();
  const ss=paymentTestSheet_();
  const sh=ss.getSheetByName(PAY_SHEET_NAME_);
  if(!sh){Logger.log('付款管理表尚未建立，無逾期候選');return;}
  paymentLedger_(ss,false);
  const count=sh.getLastRow()-1;
  if(count<1){Logger.log('付款管理表尚無資料');return;}
  const rows=sh.getRange(2,1,count,PAY_HEADERS_.length).getValues();
  let due=0;
  rows.forEach(r=>{
    if(r[5]!=='UNPAID')return;
    const deadline=r[4];
    if(!(deadline instanceof Date)||isNaN(deadline.getTime()))throw new Error('付款期限無效：'+r[0]);
    if(new Date()<=deadline)return;
    const order=paymentFindOrder_(ss,String(r[0]));
    if(order.sheet.getRange(order.row,13).getDisplayValue()!=='CONFIRMED')
      throw new Error('付款狀態不一致：'+r[0]);
    due++;
    Logger.log('待人工核對逾期候選｜'+r[0]+'｜期限：'+Utilities.formatDate(deadline,'Asia/Taipei','yyyy-MM-dd HH:mm'));
  });
  Logger.log('預覽完成：'+due+' 筆候選；未取消任何訂單。請先核對銀行入帳再決定是否執行取消。');
}

/** 僅列出宅配逾期候選，不會修改任何資料。 */
function previewTestDeliveryOverdueOnce() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：previewTestDeliveryOverdueOnce');
  paymentRequireTestMode_();
  const ss=paymentTestSheet_(),sheet=paymentLedger_(ss,false);
  const n=sheet.getLastRow()-1;
  if(n<=0){Logger.log('宅配逾期候選：0筆');return;}
  const rows=sheet.getRange(2,1,n,PAY_HEADERS_.length).getValues();
  const now=new Date(),ids=[];
  rows.forEach(r=>{
    if(r[1]!=='宅配到府'||r[5]!=='UNPAID')return;
    if(!(r[4] instanceof Date)||isNaN(r[4].getTime()))throw new Error('付款期限資料錯誤：'+r[0]);
    if(now<=r[4])return;
    const order=paymentFindOrder_(ss,String(r[0]));
    if(order.mode!=='宅配到府'||order.sheet.getRange(order.row,13).getDisplayValue()!=='CONFIRMED')
      throw new Error('狀態不一致，停止預覽：'+r[0]);
    ids.push(r[0]);
  });
  Logger.log('宅配逾期候選：'+ids.length+'筆'+(ids.length?'｜'+ids.join(', '):''));
  Logger.log('僅預覽，不取消訂單、不發 外部訊息');
}

/** 單檔獨立版：不依賴舊專案 S61。 */
function cleanCapacityFlag_(status) {
  if(status==='CONFIRMED')return 1;
  if(['PENDING_REVIEW','CANCELLED','REJECTED'].includes(status))return 0;
  throw new Error('未知訂單狀態，不得推定產能：'+status);
}


/** 一次完成宅配 TEST 寫入驗收；建立兩筆合成訂單，不觸碰既有訂單。
 * 注意：模擬 PAID 僅供測試，並非實際銀行入帳；不執行取消、不通知客人。
 */
function testDeliveryEndToEndOnce() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：testDeliveryEndToEndOnce');
  paymentRequireTestMode_();
  const ss=paymentTestSheet_();
  const ids=[];
  const date=Utilities.formatDate(new Date(Date.now()+86400000),'Asia/Taipei','yyyy-MM-dd');
  function create(label) {
    const id='ORDCLEAN'+label+Date.now()+Math.floor(Math.random()*10000);
    const order={orderId:id,mode:'宅配到府',name:'TEST宅配整合測試',phone:'0912345678',
      address:'彰化縣彰化市測試路1號',date:date,timeSlot:'下午',
      items:[{product:'蛋黃酥',size:12,quantity:1}],bagFee:0,invoiceInfo:'個人電子發票'};
    const result=JSON.parse(doPost({postData:{contents:JSON.stringify(order)}}).getContent());
    if(result.status!=='success'||result.orderStatus!=='PENDING_REVIEW')
      throw new Error('FAIL｜TEST宅配送單：'+JSON.stringify(result));
    ids.push(id);
    return id;
  }
  // 只用合成資料；不會更動既有付款或訂單。
  const paidId=create('PAID');
  const unpaidId=create('UNPAID');
  [paidId,unpaidId].forEach(id=>adminConfirmTestOrder_(id,770)); // 測試核定價：600+170運費
  const ledger=paymentLedger_(ss,false);
  function getLedger(id){
    const r=paymentFindLedger_(ledger,id);
    if(!r)throw new Error('FAIL｜缺少付款紀錄：'+id);
    return {r:r,v:ledger.getRange(r,1,1,PAY_HEADERS_.length).getValues()[0]};
  }
  const paid=getLedger(paidId),unpaid=getLedger(unpaidId);
  if(paid.v[5]!=='UNPAID'||unpaid.v[5]!=='UNPAID'||
     !(paid.v[4] instanceof Date)||!(unpaid.v[4] instanceof Date))
    throw new Error('FAIL｜宅配付款期限或待付款狀態');
  // 直接標記合成 TEST 訂單，不呼叫要求銀行已入帳的正式管理操作。
  ledger.getRange(paid.r,7).setNumberFormat('@');
  ledger.getRange(paid.r,6,1,3).setValues([['PAID','00000',new Date()]]);
  SpreadsheetApp.flush();
  const afterPaid=getLedger(paidId).v, afterUnpaid=getLedger(unpaidId).v;
  if(afterPaid[5]!=='PAID'||String(afterPaid[6])!=='00000'||afterUnpaid[5]!=='UNPAID')
    throw new Error('FAIL｜模擬付款紀錄或末五碼格式');
  const checkOrder=id=>{
    const o=paymentFindOrder_(ss,id);
    const r=o.sheet.getRange(o.row,1,1,HEADERS.length).getValues()[0];
    if(o.mode!=='宅配到府'||r[12]!=='CONFIRMED'||Number(r[10])!==770)
      throw new Error('FAIL｜訂單狀態或金額：'+id);
  };
  checkOrder(paidId);checkOrder(unpaidId);
  const details=ss.getSheetByName('訂單商品明細').getDataRange().getValues();
  [paidId,unpaidId].forEach(id=>{
    const matches=details.filter((r,i)=>i>0&&String(r[0])===id);
    if(matches.length!==1||Number(matches[0][9])!==1||Number(matches[0][10])!==12)
      throw new Error('FAIL｜產能明細：'+id);
  });
  const eligible=(row,now)=>row[1]==='宅配到府'&&row[5]==='UNPAID'&&
    row[4] instanceof Date&&now>row[4];
  const future=new Date(Date.now()+96*3600000);
  if(eligible(afterPaid,future)||!eligible(afterUnpaid,future))
    throw new Error('FAIL｜已付款防誤取消或未付款逾期候選');
  Logger.log('PASS｜CLEAN TEST 宅配一鍵驗收：送單2筆、核定770、產能各12顆、模擬PAID末五碼00000、UNPAID逾期候選、防誤取消');
  Logger.log('模擬已付款：'+paidId+'；未付款：'+unpaidId);
  Logger.log('僅TEST合成資料；未執行實際取消；未發外部訊息；未驗證銀行入帳');
}

/** V8.1 唯讀設定檢查，不建立訂單、不發送通知。 */
function v81CheckPickupPaymentMode() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：v81CheckPickupPaymentMode');
  const value=cfg_('STILLJI_PICKUP_PREPAY_ENABLED');
  if(value!=='' && value!=='true' && value!=='false') throw new Error('自取預付款開關只能是 true 或 false');
  Logger.log('自取付款模式：'+(value==='true'?'旺季：須預付款':'淡季：現場付款'));
  Logger.log('宅配付款模式：全年須預付款');
  Logger.log('此版本仍為 TEST 待確認訂單，尚未啟用自動核價或正式匯款通知');
}


/** V8.2 後端獨立核價引擎。只信任品項/數量/組合，不信任前端金額。 */
function v82PriceOrder_(mode,items,bundles,bagQuantity,address,now) {
  const qty = (p,s) => items.filter(x=>x.product===p&&Number(x.size)===s).reduce((a,x)=>a+x.quantity,0);
  const remote = /宜蘭|花蓮|台東|臺東/.test(String(address||''));
  const b6=qty('蛋黃酥',6), b12=qty('蛋黃酥',12), b15=qty('蛋黃酥',15);
  const wife=qty('老婆餅',12),sun=qty('太陽餅',12),pine=qty('土鳳梨酥',12);
  const bagQty=nonnegInt_(bagQuantity,'提袋數量');
  if(bagQty>1000) fail_('提袋數量過多');
  const bagFee=bagQty*20;
  const promoDay=Utilities.formatDate(now||new Date(),'Asia/Taipei','yyyy-MM-dd');
  const isPromo=mode==='宅配到府'&&promoDay>='2026-11-04'&&promoDay<='2026-11-11';
  let egg6Price=0,egg6Parcels=0,egg6Remote=0,promoApplied=false;
  const groups=Array.isArray(bundles)?bundles:[];
  if(mode==='宅配到府' && b6>0) {
    if(!groups.length) fail_('宅配6入請提供明確的4／10／15盒組合');
    const sums=groups.reduce((a,g)=>a+nonnegInt_(g.boxesPerBundle,'6入組合規格')*nonnegInt_(g.quantity,'6入組數'),0);
    if(sums!==b6) fail_('6入組合與商品數量不一致');
    const counts={4:0,10:0,15:0};
    groups.forEach(g=>{const n=Number(g.boxesPerBundle);if(![4,10,15].includes(n))fail_('6入組合只能選4／10／15盒');counts[n]+=nonnegInt_(g.quantity,'6入組數');});
    // 雙11優惠不限組數；優惠組合與其他商品可共存。
    const promo4=isPromo?counts[4]:0;
    const promo10=isPromo?counts[10]:0;
    const promo15=isPromo?counts[15]:0;
    promoApplied=!!(promo4||promo10||promo15);
    egg6Price=promo4*1250+(counts[4]-promo4)*1350+
      promo10*2900+(counts[10]-promo10)*3000+
      promo15*4300+(counts[15]-promo15)*4500;
    egg6Parcels=counts[4]+counts[10]+counts[15];
    // 6入組合均為含運方案，達免運門檻時宜花東每箱10元偏遠費也免除。
    egg6Remote=0;
  } else if(mode==='現場自取') egg6Price=b6*300;
  else if(groups.length) fail_('沒有6入商品卻有6入組合');
  const eggRegular=b12*600+b15*750;
  let regularFreight=0,regularParcels=0,regularRemote=0;
  if(mode==='宅配到府'&&(b12+b15)) {
    regularParcels=Math.ceil((b12+b15)/10);
    if(!(b12>=7||b15>=5)) {
      regularFreight=(b12+b15)<=2?170:210;
      regularRemote=remote?regularParcels*10:0;
    }
  }
  let generalFreight=0,generalParcels=0,generalRemote=0;
  if(mode==='宅配到府'&&(wife+sun+pine)) {
    const pastry=wife+sun;
    if(pastry&&pine) {
      // 每箱最多10盒、老婆餅+太陽餅最多8盒；所有混裝箱每件210。
      // 以滿足容量的最少箱數計費（不跨蛋黃酥併箱）。
      generalParcels=Math.max(Math.ceil(pastry/8),Math.ceil((pastry+pine)/10));
      generalFreight=generalParcels*210;
    } else {
      const rate=pastry?parcelRate_(pastry,8,1):parcelRate_(pine,10,2);
      generalParcels=rate.parcels;generalFreight=rate.fee;
    }
    generalRemote=remote?generalParcels*10:0;
  }
  const productsTotal=egg6Price+eggRegular+wife*400+sun*400+pine*460;
  const freight=regularFreight+regularRemote+generalFreight+generalRemote+egg6Remote;
  const total=productsTotal+freight+bagFee;
  if(!Number.isSafeInteger(total)||total<0)fail_('計價超出可接受範圍');
  return {total,productsTotal,freight,bagFee,promoApplied,
    parcels:egg6Parcels+regularParcels+generalParcels,
    breakdown:'6入組合 '+egg6Price+'；12/15入 '+eggRegular+'；一般糕點 '+(wife*400+sun*400+pine*460)+'；運費 '+freight+'；提袋 '+bagFee};
}
function v82TestPricing() {
  throw new Error('此為正式版，已停用舊 TEST 管理與測試函式：v82TestPricing');
  const i=(p,s,q)=>({product:p,size:s,quantity:q,unitPrice:PRODUCTS[p][String(s)],subtotal:PRODUCTS[p][String(s)]*q});
  const test=(label,items,bundles,bag,address,day,expected)=>{
    const x=v82PriceOrder_('宅配到府',items,bundles,bag,address,new Date(day+'T12:00:00+08:00'));
    if(x.total!==expected)throw new Error(label+'：預期'+expected+'，實際'+x.total);
    Logger.log('PASS '+label+'：'+x.total);
  };
  test('雙11 4盒',[i('蛋黃酥',6,4)],[{boxesPerBundle:4,quantity:1}],0,'彰化','2026-11-04',1250);
  test('雙11 10盒',[i('蛋黃酥',6,10)],[{boxesPerBundle:10,quantity:1}],0,'彰化','2026-11-04',2900);
  test('雙11 15盒',[i('蛋黃酥',6,15)],[{boxesPerBundle:15,quantity:1}],0,'彰化','2026-11-04',4300);
  test('非活動10盒',[i('蛋黃酥',6,10)],[{boxesPerBundle:10,quantity:1}],0,'彰化','2026-11-12',3000);
  test('非活動15盒',[i('蛋黃酥',6,15)],[{boxesPerBundle:15,quantity:1}],0,'彰化','2026-11-12',4500);
  test('雙11三組合',[i('蛋黃酥',6,29)],[{boxesPerBundle:4,quantity:1},{boxesPerBundle:10,quantity:1},{boxesPerBundle:15,quantity:1}],0,'彰化','2026-11-04',8450);
  test('雙11 4+15',[i('蛋黃酥',6,19)],[{boxesPerBundle:4,quantity:1},{boxesPerBundle:15,quantity:1}],0,'彰化','2026-11-04',5550);
  test('雙11 4+15+老婆餅',[i('蛋黃酥',6,19),i('老婆餅',12,1)],[{boxesPerBundle:4,quantity:1},{boxesPerBundle:15,quantity:1}],0,'彰化','2026-11-04',6120);
  test('非活動4盒',[i('蛋黃酥',6,4)],[{boxesPerBundle:4,quantity:1}],0,'彰化','2026-11-12',1350);
  test('12入+15入分箱',[i('蛋黃酥',12,1),i('蛋黃酥',15,1)],[],0,'彰化','2026-11-12',1520);
  test('糕點混裝11盒',[i('老婆餅',12,8),i('土鳳梨酥',12,3)],[],0,'彰化','2026-11-12',5000);
  test('雙11 4盒組兩組',[i('蛋黃酥',6,8)],[{boxesPerBundle:4,quantity:2}],0,'彰化','2026-11-04',2500);
  test('雙11 15盒組兩組',[i('蛋黃酥',6,30)],[{boxesPerBundle:15,quantity:2}],0,'彰化','2026-11-04',8600);
  test('雙11 4盒組兩組+15盒組兩組',[i('蛋黃酥',6,38)],[{boxesPerBundle:4,quantity:2},{boxesPerBundle:15,quantity:2}],0,'花蓮','2026-11-04',11100);
  test('雙11花蓮4盒免偏遠費',[i('蛋黃酥',6,4)],[{boxesPerBundle:4,quantity:1}],0,'花蓮','2026-11-04',1250);
  test('非活動花蓮4盒免偏遠費',[i('蛋黃酥',6,4)],[{boxesPerBundle:4,quantity:1}],0,'花蓮','2026-11-12',1350);
  test('提袋2個',[i('蛋黃酥',6,4)],[{boxesPerBundle:4,quantity:1}],2,'彰化','2026-11-12',1390);
  Logger.log('V8.2 核價測試完成；不寫試算表、不發 外部訊息');
}


function diagnoseProdOrder() {
  const checks = {
    spreadsheetId: !!cfg_('PROD_SPREADSHEET_ID'),
    bankName: !!cfg_('STILLJI_BANK_NAME'),
    bankCode: /^\d{3}$/.test(cfg_('STILLJI_BANK_CODE') || ''),
    bankAccount: /^\d{6,20}$/.test(cfg_('STILLJI_BANK_ACCOUNT') || '')
  };

  try {
    const ss = productionSpreadsheet_();
    checks.spreadsheetAccessible = !!ss;
    checks.pickupSheet = !!ss.getSheetByName('現場自取');
    checks.deliverySheet = !!ss.getSheetByName('宅配到府');
    checks.detailsSheet = !!ss.getSheetByName('訂單商品明細');
  } catch (err) {
    checks.spreadsheetAccessible = false;
    checks.spreadsheetError = String(err.message);
  }

  Logger.log(JSON.stringify(checks, null, 2));
}

/** 雙11新價格唯讀核價驗證：不讀寫試算表、不發外部訊息、不建立訂單。 */
function verifyDouble11PricesReadOnly() {
  const item = n => [{product:'蛋黃酥',size:6,quantity:n}];
  const bundle = (n,q=1) => [{boxesPerBundle:n,quantity:q}];
  const check = (label, n, bundles, date, expected) => {
    const result=v82PriceOrder_('宅配到府',item(n),bundles,0,'彰化',
      new Date(date+'T12:00:00+08:00'));
    if(result.total!==expected)throw new Error('FAIL｜'+label+' 預期 '+expected+'，實際 '+result.total);
    Logger.log('PASS｜'+label+'：NT$'+result.total);
  };
  check('雙11 4盒',4,bundle(4),'2026-11-05',1250);
  check('雙11 10盒',10,bundle(10),'2026-11-05',2900);
  check('雙11 15盒',15,bundle(15),'2026-11-05',4300);
  check('雙11 三種各一組',29,[...bundle(4),...bundle(10),...bundle(15)],'2026-11-05',8450);
  check('雙11 10盒兩組',20,bundle(10,2),'2026-11-05',5800);
  check('11/11仍享優惠',15,bundle(15),'2026-11-11',4300);
  check('11/12 4盒原價',4,bundle(4),'2026-11-12',1350);
  check('11/12 10盒原價',10,bundle(10),'2026-11-12',3000);
  check('11/12 15盒原價',15,bundle(15),'2026-11-12',4500);
  Logger.log('PASS｜雙11新價格與恢復原價測試完成；沒有任何資料寫入或外部訊息推播');
}


/**
 * 正式環境：手動同步每日產能
 * 不修改訂單狀態、付款資料或快遞單號。
 */
function refreshProductionCapacity() {
  const ss = productionSpreadsheet_();

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    refreshStats_(ss);
    Logger.log('PASS｜正式產能同步完成');
  } finally {
    lock.releaseLock();
  }
}


/* ============================================================
 * 匯款回報 V1：客戶自行回報，不代表銀行已入帳。
 * 不改主訂單狀態、付款管理狀態或產能。
 * POST: {action:'reportTransfer',orderId,phone,lastFive,transferDate,reportId}
 * GET:  ?action=checkTransferReport&orderId=...&phone=...&reportId=...&callback=...
 * ============================================================ */
const SJ_TRANSFER_SHEET_ = '匯款回報紀錄';
const SJ_TRANSFER_HEADERS_ = ['回報識別碼','訂單編號','訂單類型','匯款後五碼','匯款日期','回報時間','處理狀態'];

function sjTransferSheet_(ss, create) {
  let sh = ss.getSheetByName(SJ_TRANSFER_SHEET_);
  if (!sh && create) {
    sh = ss.insertSheet(SJ_TRANSFER_SHEET_);
    sh.getRange(1,1,1,SJ_TRANSFER_HEADERS_.length).setValues([SJ_TRANSFER_HEADERS_]);
    sh.setFrozenRows(1);
    sh.getRange('D:D').setNumberFormat('@');
  }
  if (!sh) return null;
  const headers = sh.getRange(1,1,1,SJ_TRANSFER_HEADERS_.length).getDisplayValues()[0];
  if (JSON.stringify(headers)!==JSON.stringify(SJ_TRANSFER_HEADERS_))
    throw new Error('匯款回報表標題不符，停止寫入');
  return sh;
}

function sjVerifyTransferOrder_(ss, id, phone) {
  const order = paymentFindOrder_(ss,id);
  if (order.mode !== '宅配到府') throw new Error('目前僅開放宅配訂單線上回報');
  const values = order.sheet.getRange(order.row,1,1,13).getDisplayValues()[0];
  if (normalizeContactPhone_(values[3]) !== phone) throw new Error('訂單編號或電話不正確');
  if (values[12] !== 'CONFIRMED') throw new Error('訂單目前無法回報匯款，請聯絡客服');
  const ledger = paymentLedger_(ss,false);
  const ledgerRow = paymentFindLedger_(ledger,id);
  if (!ledgerRow) throw new Error('找不到付款管理資料');
  const payStatus = ledger.getRange(ledgerRow,6).getDisplayValue();
  if (payStatus !== 'UNPAID') throw new Error('此訂單付款狀態已變更，請聯絡客服確認');
  return order;
}

function sjReportTransfer_(data) {
  const id = String(data.orderId||'').trim();
  const phone = normalizeContactPhone_(data.phone);
  const lastFive = String(data.lastFive||'').trim();
  const transferDate = String(data.transferDate||'').trim();
  const reportId = String(data.reportId||'').trim();
  if (!/^ORD[A-Za-z0-9_-]{5,40}$/.test(id) || !phone)
    return json_({status:'error',message:'訂單編號或電話格式不正確'});
  if (!/^\d{5}$/.test(lastFive))
    return json_({status:'error',message:'匯款後五碼必須是5位數字'});
  if (!/^\d{4}-\d{2}-\d{2}$/.test(transferDate))
    return json_({status:'error',message:'匯款日期格式不正確'});
  const parsed = new Date(transferDate+'T12:00:00+08:00');
  const today = Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd');
  if (isNaN(parsed.getTime()) ||
      Utilities.formatDate(parsed,'Asia/Taipei','yyyy-MM-dd')!==transferDate ||
      transferDate>today)
    return json_({status:'error',message:'匯款日期不正確'});
  if (!/^[a-f0-9-]{36}$/i.test(reportId))
    return json_({status:'error',message:'回報識別碼不正確'});

  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    lock.waitLock(20000);
    locked = true;
    const ss = productionSpreadsheet_();

    // 先驗證訂單編號與電話；不因為已核帳就拒絕查詢先前的成功回報。
    const order = paymentFindOrder_(ss,id);
    if (order.mode !== '宅配到府' ||
        normalizeContactPhone_(order.sheet.getRange(order.row,4).getDisplayValue()) !== phone)
      throw new Error('訂單編號或電話不正確');

    const sh = sjTransferSheet_(ss,false);
    let previous = null;
    if (sh && sh.getLastRow()>1) {
      const rows = sh.getRange(2,1,sh.getLastRow()-1,5).getDisplayValues();
      const matchingId = rows.filter(r=>String(r[0])===reportId);
      if (matchingId.some(r=>String(r[1])!==id))
        throw new Error('回報識別碼衝突');
      const sameOrder = rows.filter(r=>String(r[1])===id);
      if (sameOrder.length>1)
        throw new Error('此訂單已有多筆回報，請人工確認');
      previous = sameOrder[0] || null;
      if (previous) {
        const savedLastFive = String(previous[3]).replace(/^'/,'');
        if (String(previous[0])===reportId &&
            savedLastFive===lastFive &&
            String(previous[4])===transferDate) {
          return json_({status:'success',saved:true,reportId:reportId,alreadySaved:true});
        }
        return json_({status:'error',code:'ALREADY_REPORTED',
          message:'此訂單已有匯款回報紀錄，請聯絡店家確認，勿重複提交'});
      }
    }

    // 只有尚未核帳、有效的已成立訂單可以新增回報。
    sjVerifyTransferOrder_(ss,id,phone);
    const target = sh || sjTransferSheet_(ss,true);
    target.appendRow([reportId,id,order.mode,"'"+lastFive,transferDate,new Date(),'待人工核帳']);
    SpreadsheetApp.flush();
    return json_({status:'success',saved:true,reportId:reportId,alreadySaved:false});
  } catch (err) {
    Logger.log('匯款回報失敗：'+String(err.message));
    return json_({status:'error',message:'匯款回報未完成，請稍後以相同資料重試或聯絡店家。'});
  } finally {
    if (locked) { try {lock.releaseLock();} catch (_) {} }
  }
}

function sjCheckTransferReport_(p,callback) {
  const id = String(p.orderId||'').trim();
  const phone = normalizeContactPhone_(p.phone);
  const reportId = String(p.reportId||'').trim();
  let result = {status:'ok',saved:false};
  try {
    if (/^ORD[A-Za-z0-9_-]{5,40}$/.test(id) && phone && /^[a-f0-9-]{36}$/i.test(reportId)) {
      const ss = productionSpreadsheet_();
      const order = paymentFindOrder_(ss,id);
      const storedPhone = normalizeContactPhone_(order.sheet.getRange(order.row,4).getDisplayValue());
      if (storedPhone === phone) {
        const sh = sjTransferSheet_(ss,false);
        if (sh && sh.getLastRow()>1) {
          result.saved = sh.getRange(2,1,sh.getLastRow()-1,2).getDisplayValues()
            .some(r=>r[0]===reportId && r[1]===id);
        }
      }
    }
  } catch (err) { result={status:'error',saved:false}; }
  if (/^[A-Za-z_$][A-Za-z0-9_$]{0,70}$/.test(callback))
    return ContentService.createTextOutput(callback+'('+JSON.stringify(result)+');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  return json_(result);
}


/* =========================================================
 * STILL JI 管理選單｜PAID 資料唯讀檢查
 * 只讀取正式「付款管理」；不建立工作表、不修改訂單或付款狀態。
 * ========================================================= */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('STILL JI 管理')
    .addItem('匯入台企銀 TXT', 'sjbr_showUploadDialog')
    .addItem('正式環境連線檢查（唯讀）', 'sjbr_testPreflight')
    .addItem('PAID 資料檢查（唯讀）', 'sjbr_showPaidAudit')
    .addToUi();
}

function sjPaidAuditReadOnly() {
  const ss = productionSpreadsheet_();
  const sheet = paymentLedger_(ss, false);
  const lastRow = sheet.getLastRow();
  const rows = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, PAY_HEADERS_.length).getValues()
    : [];
  const paid = [];
  rows.forEach((r, i) => {
    if (String(r[5] || '').trim().toUpperCase() !== 'PAID') return;
    const orderId = String(r[0] || '').trim();
    const amount = Number(r[2]);
    const createdAt = r[3];
    const checkedAt = r[7];
    const issues = [];
    if (!orderId) issues.push('缺少訂單編號');
    if (!String(r[1] || '').trim()) issues.push('缺少訂單類型');
    if (r[2] === '' || r[2] == null || !Number.isFinite(amount) || amount <= 0) issues.push('核定金額空白或無效');
    if (!(createdAt instanceof Date) || isNaN(createdAt.getTime())) issues.push('成立時間空白或格式無效');
    if (!checkedAt) issues.push('核對時間空白');
    paid.push({
      row: i + 2,
      orderId: orderId,
      orderType: String(r[1] || ''),
      amount: Number.isFinite(amount) ? amount : null,
      createdAt: createdAt instanceof Date
        ? Utilities.formatDate(createdAt, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
        : String(createdAt || ''),
      checkedAt: checkedAt instanceof Date
        ? Utilities.formatDate(checkedAt, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
        : String(checkedAt || ''),
      issues: issues
    });
  });
  const idCounts = {};
  paid.forEach(x => { if (x.orderId) idCounts[x.orderId] = (idCounts[x.orderId] || 0) + 1; });
  paid.forEach(x => {
    if (x.orderId && idCounts[x.orderId] > 1) x.issues.push('PAID 訂單編號重複（' + idCounts[x.orderId] + ' 筆）');
  });
  const issueCount = paid.filter(x => x.issues.length).length;
  const detail = paid.map(x =>
    '第 ' + x.row + ' 列｜' + (x.orderId || '無訂單編號') +
    '｜' + (x.orderType || '無類型') +
    '｜' + (x.amount == null ? '金額無效' : x.amount.toLocaleString('zh-TW') + ' 元') +
    '｜' + (x.issues.length ? '需留意：' + x.issues.join('、') : '欄位正常')
  );
  const report = [
    'PAID 唯讀檢查完成',
    '正式試算表：' + ss.getName(),
    'PAID 總筆數：' + paid.length,
    '欄位檢查正常：' + (paid.length - issueCount),
    '需留意：' + issueCount,
    '',
    '逐筆結果：',
    detail.length ? detail.join('\n') : '目前沒有 PAID 記錄。',
    '',
    '本次僅讀取付款管理，沒有修改或新增任何資料。'
  ].join('\n');
  Logger.log(report);
  SpreadsheetApp.getUi().alert('PAID 資料檢查（唯讀）', report.slice(0, 9000), SpreadsheetApp.getUi().ButtonSet.OK);
  return {paidCount: paid.length, issueCount: issueCount, records: paid};
}


/* ===== STILL JI V8.6｜整合台企銀核帳模組（正式環境） ===== */
const SJBR_BANK_SHEET_ = '銀行入帳匯入';
const SJBR_BANK_HEADERS_ = ['交易指紋','交易日期','交易時間','摘要','收入金額','餘額','票據號碼末四碼','收付行','匯入時間'];
const SJBR_MATCH_SHEET_ = '銀行核帳候選';
const SJBR_MATCH_HEADERS_ = ['交易指紋','交易日期','交易時間','收入金額','候選訂單編號','訂單類型','核定金額','訂單成立時間','比對結果','人工核帳狀態','人工核帳時間'];
const SJBR_AUDIT_SHEET_ = '銀行核帳紀錄';
const SJBR_AUDIT_HEADERS_ = ['操作時間','操作','交易指紋','訂單編號','金額','結果','操作帳號'];

function sjbr_prodSpreadsheet_() {
  // 統一使用主程式的正式環境保護，不另開硬編碼連線。
  const ss = productionSpreadsheet_();
  const ledger = paymentLedger_(ss, false);
  const actual = ledger.getRange(1, 1, 1, PAY_HEADERS_.length).getDisplayValues()[0];
  if (JSON.stringify(actual) !== JSON.stringify(PAY_HEADERS_)) {
    throw new Error('安全停止：「付款管理」欄位與正式主程式不符；未進行任何寫入');
  }
  return ss;
}

function sjbr_ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  } else {
    const actual = sh.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
    if (JSON.stringify(actual) !== JSON.stringify(headers)) {
      throw new Error('安全停止：工作表「' + name + '」標題不符');
    }
  }
  return sh;
}

function sjbr_showUploadDialog() {
  sjbr_prodSpreadsheet_();
  const html = HtmlService.createHtmlOutputFromFile('BankReconcileUpload')
    .setWidth(760).setHeight(680);
  SpreadsheetApp.getUi().showModalDialog(html, '台企銀帳戶明細匯入｜正式');
}

function sjbr_testPreflight() {
  const ss = sjbr_prodSpreadsheet_();
  const ledger = ss.getSheetByName(PAY_SHEET_NAME_);
  const unpaid = ledger.getLastRow() > 1
    ? ledger.getRange(2, 1, ledger.getLastRow() - 1, PAY_HEADERS_.length).getValues().filter(r => String(r[5]) === 'UNPAID').length
    : 0;
  const msg = '正式環境連線檢查通過。\n付款管理待付款筆數：' + unpaid +
    '\n已連線正式試算表；本檢查不會修改付款資料。';
  Logger.log(msg);
  SpreadsheetApp.getUi().alert(msg);
  return {ok:true, unpaid:unpaid};
}

/** 解析台企銀固定欄位 TXT。日期民國年；僅接受可明確定位於「收入金額」欄的金額。 */
function sjbr_parseBankTxt_(txt) {
  if (typeof txt !== 'string' || !txt.trim()) throw new Error('TXT 內容是空的');
  if (txt.length > 2000000) throw new Error('TXT 超過 2MB，請分批匯入');
  const lines = txt.replace(/^\uFEFF/, '').split(/\r?\n/);
  const header = lines.find(x => x.indexOf('支出金額') >= 0 && x.indexOf('收入金額') >= 0 && x.indexOf('餘額') >= 0);
  if (!header) throw new Error('找不到台企銀欄位標題（支出金額／收入金額／餘額），停止解析');
  const incomeCol = header.indexOf('收入金額');
  const balanceCol = header.indexOf('餘額');
  if (incomeCol < 0 || balanceCol <= incomeCol) throw new Error('收入／餘額欄位位置異常，停止解析');

  const rows = [];
  const bad = [];
  let ignoredExpense = 0;
  lines.forEach((line, index) => {
    const trimmed = line.trim();
    if (!trimmed || !/^\d{2,3}\/\d{1,2}\/\d{1,2}\s/.test(trimmed)) return;
    const tokens = [];
    const re = /\S+/g;
    let m;
    while ((m = re.exec(line)) !== null) tokens.push({v:m[0], start:m.index});
    try {
      const dateToken = tokens[0].v;
      const timeToken = tokens[tokens.length - 1].v;
      const bankToken = tokens[tokens.length - 2].v;
      if (!/^\d{2}:\d{2}:\d{2}$/.test(timeToken)) throw new Error('交易時間格式不符');
      if (!/^\d{3}$/.test(bankToken)) throw new Error('收付行欄位格式不符');
      const refIndex = tokens.map(t => t.v).lastIndexOf(tokens.slice(0, -2).reverse().find(t => /^\d{12,20}$/.test(t.v))?.v);
      if (refIndex < 0) throw new Error('找不到票據號碼欄位');
      const money = tokens.slice(1, refIndex).filter(t => /^\d{1,3}(?:,\d{3})*\.\d{2}$/.test(t.v));
      if (money.length < 2) throw new Error('金額欄位不足，無法確認收入與餘額');
      const income = money.find(t => t.start >= incomeCol && t.start < balanceCol);
      const balance = money[money.length - 1];
      if (!income) {
        const debit = money.some(t => t.start < incomeCol) && money[money.length - 1].start >= balanceCol;
        if (debit) { ignoredExpense++; return; }
        throw new Error('無法依欄位位置確認收入金額；此筆略過以避免把支出誤認為收入');
      }
      if (income === balance) throw new Error('收入金額與餘額欄位無法區分');
      const dateParts = dateToken.split('/').map(Number);
      if (dateParts.length !== 3 || dateParts[0] < 100 || dateParts[1] < 1 || dateParts[1] > 12 || dateParts[2] < 1 || dateParts[2] > 31) {
        throw new Error('民國日期格式不正確');
      }
      const date = new Date(dateParts[0] + 1911, dateParts[1] - 1, dateParts[2], 12, 0, 0);
      if (isNaN(date.getTime())) throw new Error('日期無效');
      const summary = tokens.slice(1, money.length ? tokens.indexOf(money[0]) : refIndex).map(t => t.v).join(' ');
      const ticket = tokens[refIndex].v;
      const amount = Number(income.v.replace(/,/g, ''));
      const balanceValue = Number(balance.v.replace(/,/g, ''));
      if (!Number.isFinite(amount) || amount <= 0 || !Number.isFinite(balanceValue)) throw new Error('金額數值無效');
      const dateText = Utilities.formatDate(date, 'Asia/Taipei', 'yyyy-MM-dd');
      const fpSource = [dateText, timeToken, summary, amount.toFixed(2), balanceValue.toFixed(2), ticket, bankToken].join('|');
      const fingerprint = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, fpSource, Utilities.Charset.UTF_8)
        .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
      rows.push({
        fingerprint:fingerprint, date:date, dateText:dateText, time:timeToken,
        summary:summary, income:amount, balance:balanceValue,
        ticketLast4:ticket.slice(-4), bank:bankToken, sourceLine:index + 1
      });
    } catch (err) {
      bad.push('第 ' + (index + 1) + ' 行：' + err.message);
    }
  });
  if (!rows.length) throw new Error('沒有成功解析任何入帳交易。' + (bad.length ? '\n' + bad.join('\n') : ''));
  return {rows:rows, bad:bad, ignoredExpense:ignoredExpense, totalTransactionLines:rows.length + bad.length + ignoredExpense};
}

function sjbr_dayNumber_(value) {
  let d = value;
  if (!(d instanceof Date) || isNaN(d.getTime())) {
    if (typeof d === 'string') {
      const m = d.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
      if (m) d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12);
      else return null;
    } else return null;
  }
  const y = Number(Utilities.formatDate(d, 'Asia/Taipei', 'yyyy'));
  const mo = Number(Utilities.formatDate(d, 'Asia/Taipei', 'MM'));
  const day = Number(Utilities.formatDate(d, 'Asia/Taipei', 'dd'));
  return Math.floor(Date.UTC(y, mo - 1, day) / 86400000);
}

function sjbr_getMatches_(ss, transactions) {
  const ledger = ss.getSheetByName(PAY_SHEET_NAME_);
  const n = Math.max(0, ledger.getLastRow() - 1);
  const entries = n ? ledger.getRange(2, 1, n, PAY_HEADERS_.length).getValues() : [];
  return transactions.map(tx => {
    const candidates = [];
    entries.forEach((r, i) => {
      if (String(r[5]) !== 'UNPAID') return;
      const approved = Number(r[2]);
      const createdDay = sjbr_dayNumber_(r[3]);
      const txDay = sjbr_dayNumber_(tx.date);
      if (!Number.isFinite(approved) || createdDay === null || txDay === null) return;
      if (Math.round(approved * 100) !== Math.round(tx.income * 100)) return;
      const delta = Math.abs(txDay - createdDay);
      if (delta > 3) return;
      candidates.push({
        ledgerRow:i + 2, orderId:String(r[0]), orderType:String(r[1]),
        approved:approved, createdAt:(r[3] instanceof Date)
          ? Utilities.formatDate(r[3], 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
          : String(r[3]), dayDiff:delta
      });
    });
    return {transaction:tx, candidates:candidates};
  });
}

function sjbr_previewBankTxt(txt) {
  const ss = sjbr_prodSpreadsheet_();
  const parsed = sjbr_parseBankTxt_(txt);
  const matches = sjbr_getMatches_(ss, parsed.rows);
  const bank = ss.getSheetByName(SJBR_BANK_SHEET_);
  const existing = new Set();
  if (bank && bank.getLastRow() > 1) {
    bank.getRange(2, 1, bank.getLastRow() - 1, 1).getDisplayValues().forEach(r => existing.add(r[0]));
  }
  const result = matches.map(x => ({
    fingerprint:x.transaction.fingerprint,
    date:x.transaction.dateText, time:x.transaction.time, amount:x.transaction.income,
    summary:x.transaction.summary, duplicate:existing.has(x.transaction.fingerprint),
    candidates:x.candidates.map(c => ({orderId:c.orderId, orderType:c.orderType, approved:c.approved, createdAt:c.createdAt, dayDiff:c.dayDiff}))
  }));
  return {transactions:result, bad:parsed.bad, parsedCount:parsed.rows.length,
    candidatePairs:result.reduce((a,x)=>a+x.candidates.length,0),
    duplicateCount:result.filter(x=>x.duplicate).length, ignoredExpense:parsed.ignoredExpense};
}

function sjbr_importBankTxt(txt) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = sjbr_prodSpreadsheet_();
    const parsed = sjbr_parseBankTxt_(txt);
    const bank = sjbr_ensureSheet_(ss, SJBR_BANK_SHEET_, SJBR_BANK_HEADERS_);
    const matchSheet = sjbr_ensureSheet_(ss, SJBR_MATCH_SHEET_, SJBR_MATCH_HEADERS_);
    const audit = sjbr_ensureSheet_(ss, SJBR_AUDIT_SHEET_, SJBR_AUDIT_HEADERS_);
    const existing = new Set();
    if (bank.getLastRow() > 1) bank.getRange(2, 1, bank.getLastRow() - 1, 1).getDisplayValues().forEach(r => existing.add(r[0]));
    const matchSets = sjbr_getMatches_(ss, parsed.rows);
    const now = new Date();
    let imported = 0, skipped = 0, candidateCount = 0;
    matchSets.forEach(set => {
      const tx = set.transaction;
      if (existing.has(tx.fingerprint)) { skipped++; return; }
      bank.appendRow([tx.fingerprint, tx.date, tx.time, tx.summary, tx.income, tx.balance, tx.ticketLast4, tx.bank, now]);
      existing.add(tx.fingerprint);
      imported++;
      if (!set.candidates.length) {
        matchSheet.appendRow([tx.fingerprint, tx.date, tx.time, tx.income, '', '', '', '', '無符合訂單', '無候選', '']);
      } else {
        set.candidates.forEach(c => {
          matchSheet.appendRow([tx.fingerprint, tx.date, tx.time, tx.income, c.orderId, c.orderType, c.approved, c.createdAt, '金額相同且日期在±3天內', '待人工核對', '']);
          candidateCount++;
        });
      }
      audit.appendRow([now, '匯入銀行入帳', tx.fingerprint, '', tx.income, '已匯入；未變更任何訂單付款狀態', Session.getActiveUser().getEmail() || '']);
    });
    SpreadsheetApp.flush();
    return {ok:true, imported:imported, skipped:skipped, candidatePairs:candidateCount, ignoredExpense:parsed.ignoredExpense, bad:parsed.bad};
  } finally {
    lock.releaseLock();
  }
}

/** 僅在管理員逐筆點擊確認後執行；不接受僅憑候選比對自動付款。 */
function sjbr_confirmBankPayment(fingerprint, orderId) {
  if (!/^[a-f0-9]{64}$/.test(String(fingerprint))) throw new Error('交易識別碼格式錯誤');
  if (!/^ORD[A-Za-z0-9_-]{5,40}$/.test(String(orderId))) throw new Error('訂單編號格式錯誤');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = sjbr_prodSpreadsheet_();
    const ledger = ss.getSheetByName(PAY_SHEET_NAME_);
    const bank = ss.getSheetByName(SJBR_BANK_SHEET_);
    const matches = ss.getSheetByName(SJBR_MATCH_SHEET_);
    const audit = sjbr_ensureSheet_(ss, SJBR_AUDIT_SHEET_, SJBR_AUDIT_HEADERS_);
    if (!bank || !matches) throw new Error('找不到已匯入的銀行交易或候選紀錄');
    const bankRows = bank.getLastRow() > 1 ? bank.getRange(2,1,bank.getLastRow()-1,SJBR_BANK_HEADERS_.length).getValues() : [];
    const tx = bankRows.find(r => String(r[0]) === fingerprint);
    if (!tx) throw new Error('找不到這筆銀行入帳');
    const matchRows = matches.getLastRow() > 1 ? matches.getRange(2,1,matches.getLastRow()-1,SJBR_MATCH_HEADERS_.length).getValues() : [];
    const candidate = matchRows.find(r => String(r[0]) === fingerprint && String(r[4]) === orderId);
    if (!candidate || String(candidate[9]) !== '待人工核對') throw new Error('找不到待人工核對的交易與訂單配對，或此配對已處理');
    if (Math.round(Number(candidate[3]) * 100) !== Math.round(Number(candidate[6]) * 100)) throw new Error('金額不再相符，停止確認');
    const txDay = sjbr_dayNumber_(candidate[1]);
    const orderDay = sjbr_dayNumber_(candidate[7]);
    if (txDay === null || orderDay === null || Math.abs(txDay - orderDay) > 3) throw new Error('交易日期已不符合±3天規則，停止確認');
    const ledgerRows = ledger.getLastRow() > 1 ? ledger.getRange(2,1,ledger.getLastRow()-1,PAY_HEADERS_.length).getValues() : [];
    const orderMatches = [];
    ledgerRows.forEach((r,i) => { if (String(r[0]) === orderId) orderMatches.push(i + 2); });
    if (orderMatches.length !== 1) throw new Error('付款管理中找不到唯一訂單，停止確認');
    const ledgerRow = orderMatches[0];
    const row = ledger.getRange(ledgerRow,1,1,PAY_HEADERS_.length).getValues()[0];
    if (String(row[5]) !== 'UNPAID') throw new Error('訂單目前不是 UNPAID；可能已付款或已過期，停止確認');
    const prior = audit.getLastRow() > 1 ? audit.getRange(2,1,audit.getLastRow()-1,SJBR_AUDIT_HEADERS_.length).getValues() : [];
    if (prior.some(r => String(r[2]) === fingerprint && String(r[1]) === '人工確認已入帳')) throw new Error('這筆銀行交易已被使用，禁止重複核帳');
    if (prior.some(r => String(r[3]) === orderId && String(r[1]) === '人工確認已入帳')) throw new Error('這筆訂單已有人工入帳紀錄，禁止重複核帳');
    const now = new Date();
    ledger.getRange(ledgerRow,6).setValue('PAID');
    ledger.getRange(ledgerRow,8).setValue(now);
    matches.getRange(matchRows.findIndex(r => String(r[0]) === fingerprint && String(r[4]) === orderId) + 2,10,1,2)
      .setValues([['人工確認已入帳',now]]);
    audit.appendRow([now,'人工確認已入帳',fingerprint,orderId,Number(tx[4]),'管理員逐筆確認；已更新付款管理為 PAID',Session.getActiveUser().getEmail() || '']);
    SpreadsheetApp.flush();
    return {ok:true, orderId:orderId, status:'PAID'};
  } finally {
    lock.releaseLock();
  }
}


/**
 * PAID 資料唯讀檢查：只讀取「付款管理」，不寫入任何工作表或修改付款狀態。
 * 檢查 PAID 筆數、重複訂單編號、欄位缺漏及金額／日期格式。
 */
function sjbr_checkPaidRecordsReadOnly() {
  const ss = sjbr_prodSpreadsheet_();
  const ledger = ss.getSheetByName(PAY_SHEET_NAME_);
  const lastRow = ledger.getLastRow();
  const values = lastRow > 1
    ? ledger.getRange(2, 1, lastRow - 1, PAY_HEADERS_.length).getValues()
    : [];
  const paid = [];
  values.forEach((r, i) => {
    if (String(r[5]).trim().toUpperCase() !== 'PAID') return;
    const amount = Number(r[2]);
    const createdDay = sjbr_dayNumber_(r[3]);
    const issues = [];
    const orderId = String(r[0] == null ? '' : r[0]).trim();
    if (!orderId) issues.push('缺少訂單編號');
    if (!String(r[1] == null ? '' : r[1]).trim()) issues.push('缺少訂單類型');
    if (r[2] === '' || r[2] == null || !Number.isFinite(amount) || amount <= 0) issues.push('核定金額空白或無效');
    if (createdDay === null) issues.push('成立時間空白或格式無效');
    if (!r[7]) issues.push('核對時間空白');
    paid.push({
      row: i + 2,
      orderId: orderId,
      orderType: String(r[1] == null ? '' : r[1]),
      amount: Number.isFinite(amount) ? amount : null,
      createdAt: r[3] instanceof Date
        ? Utilities.formatDate(r[3], 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
        : String(r[3] == null ? '' : r[3]),
      deadline: r[4] instanceof Date
        ? Utilities.formatDate(r[4], 'Asia/Taipei', 'yyyy-MM-dd')
        : String(r[4] == null ? '' : r[4]),
      lastFive: String(r[6] == null ? '' : r[6]),
      checkedAt: r[7] instanceof Date
        ? Utilities.formatDate(r[7], 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
        : String(r[7] == null ? '' : r[7]),
      note: String(r[8] == null ? '' : r[8]),
      issues: issues
    });
  });

  const counts = {};
  paid.forEach(x => {
    if (x.orderId) counts[x.orderId] = (counts[x.orderId] || 0) + 1;
  });
  paid.forEach(x => {
    if (x.orderId && counts[x.orderId] > 1) x.issues.push('PAID 訂單編號重複（' + counts[x.orderId] + ' 筆）');
  });

  const issueCount = paid.filter(x => x.issues.length).length;
  return {
    ok: true,
    spreadsheetName: ss.getName(),
    checkedAt: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'),
    paidCount: paid.length,
    issueCount: issueCount,
    cleanCount: paid.length - issueCount,
    records: paid
  };
}

function sjbr_showPaidAudit() {
  sjbr_prodSpreadsheet_();
  const html = HtmlService.createHtmlOutputFromFile('PaidAudit')
    .setWidth(980).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, 'PAID 已付款資料唯讀檢查');
}
