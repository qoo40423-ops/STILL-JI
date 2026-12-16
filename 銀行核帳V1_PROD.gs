/**
 * STILL JI｜台企銀 TXT 核帳模組 V1（PROD）
 * 獨立模組；不呼叫 productionSpreadsheet_、doPost、doGet。
 * 固定只連線至 STILL JI 正式試算表。
 * 匯入與比對不會自動改付款狀態；只有管理員在畫面逐筆點選確認才會標記 PAID。
 */
const SJBR_PROD_SPREADSHEET_ID_ = '1F_iO3anYU0V9FpryvVn1LfmEFO4HSox9JFk5gsmtgzo';
const SJBR_PROD_SPREADSHEET_NAME_ = 'STILL JI｜正式訂單管理';
const SJBR_PAYMENT_SHEET_ = '付款管理';
const SJBR_PAYMENT_HEADERS_ = ['訂單編號','訂單類型','核定金額','成立時間','付款期限','付款狀態','帳號末五碼','核對時間','管理備註'];
const SJBR_BANK_SHEET_ = '銀行入帳匯入';
const SJBR_BANK_HEADERS_ = ['交易指紋','交易日期','交易時間','摘要','收入金額','餘額','票據號碼末四碼','收付行','匯入時間'];
const SJBR_MATCH_SHEET_ = '銀行核帳候選';
const SJBR_MATCH_HEADERS_ = ['交易指紋','交易日期','交易時間','收入金額','候選訂單編號','訂單類型','核定金額','訂單成立時間','比對結果','人工核帳狀態','人工核帳時間'];
const SJBR_AUDIT_SHEET_ = '銀行核帳紀錄';
const SJBR_AUDIT_HEADERS_ = ['操作時間','操作','交易指紋','訂單編號','金額','結果','操作帳號'];

/**
 * 避免與主程式既有 onOpen() 撞名。
 * 安裝一次可建立獨立的開啟試算表選單觸發器。
 */
function sjbr_onOpen(e) {
  SpreadsheetApp.getUi().createMenu('銀行核帳（正式）')
    .addItem('匯入台企銀 TXT', 'sjbr_showUploadDialog')
    .addItem('檢查正式環境＋PAID 訂單', 'sjbr_testPreflight')
    .addToUi();
}

function sjbr_installOpenTrigger() {
  const ss = SpreadsheetApp.openById(SJBR_PROD_SPREADSHEET_ID_);
  const triggers = ScriptApp.getProjectTriggers();
  const exists = triggers.some(t =>
    t.getHandlerFunction() === 'sjbr_onOpen' &&
    t.getEventType() === ScriptApp.EventType.ON_OPEN
  );
  if (!exists) {
    ScriptApp.newTrigger('sjbr_onOpen').forSpreadsheet(ss).onOpen().create();
  }
  Logger.log('銀行核帳選單觸發器已設定。請重新整理正式試算表。');
  return {ok:true, triggerExists:true, spreadsheetName:ss.getName(), spreadsheetId:ss.getId()};
}

function sjbr_prodSpreadsheet_() {
  const ss = SpreadsheetApp.openById(SJBR_PROD_SPREADSHEET_ID_);
  if (ss.getId() !== SJBR_PROD_SPREADSHEET_ID_) throw new Error('安全停止：正式試算表 ID 不符');
  if (ss.getName() !== SJBR_PROD_SPREADSHEET_NAME_) throw new Error('安全停止：正式試算表名稱不符；未進行任何寫入');
  if (ss.getSheetByName('現場自取') === null || ss.getSheetByName('宅配到府') === null) {
    throw new Error('安全停止：找不到正式訂單工作表；未進行任何寫入');
  }
  const ledger = ss.getSheetByName(SJBR_PAYMENT_SHEET_);
  if (!ledger) throw new Error('安全停止：正式試算表缺少「付款管理」工作表；請確認正式資料；不會自動建立付款管理表');
  const actual = ledger.getRange(1, 1, 1, SJBR_PAYMENT_HEADERS_.length).getDisplayValues()[0];
  if (JSON.stringify(actual) !== JSON.stringify(SJBR_PAYMENT_HEADERS_)) {
    throw new Error('安全停止：「付款管理」欄位與預期不符；未進行任何寫入');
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
  const ledger = ss.getSheetByName(SJBR_PAYMENT_SHEET_);
  const unpaid = ledger.getLastRow() > 1
    ? ledger.getRange(2, 1, ledger.getLastRow() - 1, SJBR_PAYMENT_HEADERS_.length).getValues().filter(r => String(r[5]) === 'UNPAID').length
    : 0;
  const paidAudit = sjbr_checkPaidRecordsReadOnly();
  const msg = '正式環境連線檢查通過。\\n付款管理待付款筆數：' + unpaid +
    '\\nPAID 訂單：' + paidAudit.paidCount + ' 筆；異常：' + paidAudit.issueCount + ' 筆。' +
    '\\n已連線正式試算表；本檢查不會修改付款資料。';
  Logger.log(msg);
  SpreadsheetApp.getUi().alert(msg);
  return {ok:true, unpaid:unpaid, paidAudit:paidAudit};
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
      if (isNaN(date.getTime()) ||
          date.getFullYear() !== dateParts[0] + 1911 ||
          date.getMonth() !== dateParts[1] - 1 ||
          date.getDate() !== dateParts[2]) {
        throw new Error('日期無效');
      }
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
        ticketLast4:ticket.slice(-4), accountLast5:ticket.slice(-5), bank:bankToken, sourceLine:index + 1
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

function sjbr_checkedAtKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, 'Asia/Taipei', 'MM/dd-HH:mm');
  }
  const s = String(value == null ? '' : value).trim();
  const m = s.match(/^(\\d{1,2})\\/(\\d{1,2})[- ](\\d{1,2}):(\\d{2})$/);
  return m ? ('0' + Number(m[1])).slice(-2) + '/' + ('0' + Number(m[2])).slice(-2) + '-' +
    ('0' + Number(m[3])).slice(-2) + ':' + m[4] : '';
}

function sjbr_getMatches_(ss, transactions) {
  const ledger = ss.getSheetByName(SJBR_PAYMENT_SHEET_);
  const n = Math.max(0, ledger.getLastRow() - 1);
  const entries = n ? ledger.getRange(2, 1, n, SJBR_PAYMENT_HEADERS_.length).getValues() : [];
  return transactions.map(tx => {
    const candidates = [];
    const paidMatches = [];
    const txDay = sjbr_dayNumber_(tx.date);
    const txCheckedAt = sjbr_checkedAtKey_(tx.date instanceof Date
      ? new Date(tx.date.getFullYear(), tx.date.getMonth(), tx.date.getDate(), Number(String(tx.time).slice(0,2)), Number(String(tx.time).slice(3,5)))
      : '');
    const txDateTimeKey = Utilities.formatDate(tx.date, 'Asia/Taipei', 'MM/dd') + '-' + String(tx.time).slice(0,5);
    entries.forEach((r, i) => {
      const status = String(r[5] == null ? '' : r[5]).trim().toUpperCase();
      const approved = Number(r[2]);
      if (!Number.isFinite(approved) || Math.round(approved * 100) !== Math.round(tx.income * 100)) return;
      if (status === 'PAID') {
        const accountLast5 = String(r[6] == null ? '' : r[6]).replace(/\\D/g, '').slice(-5);
        const checkedAt = sjbr_checkedAtKey_(r[7]);
        if (accountLast5 && accountLast5 === String(tx.accountLast5 || '') && checkedAt && checkedAt === txDateTimeKey) {
          paidMatches.push({
            ledgerRow:i + 2, orderId:String(r[0]), orderType:String(r[1]),
            approved:approved, accountLast5:accountLast5, checkedAt:checkedAt,
            status:'PAID'
          });
        }
        return;
      }
      if (status !== 'UNPAID') return;
      const createdDay = sjbr_dayNumber_(r[3]);
      if (createdDay === null || txDay === null) return;
      const delta = Math.abs(txDay - createdDay);
      if (delta > 3) return;
      candidates.push({
        ledgerRow:i + 2, orderId:String(r[0]), orderType:String(r[1]),
        approved:approved, createdAt:(r[3] instanceof Date)
          ? Utilities.formatDate(r[3], 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss')
          : String(r[3]), dayDiff:delta
      });
    });
    return {transaction:tx, candidates:candidates, paidMatches:paidMatches};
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
    candidates:x.candidates.map(c => ({orderId:c.orderId, orderType:c.orderType, approved:c.approved, createdAt:c.createdAt, dayDiff:c.dayDiff})),
    paidMatches:x.paidMatches.map(p => ({orderId:p.orderId, orderType:p.orderType, approved:p.approved, accountLast5:p.accountLast5, checkedAt:p.checkedAt, status:p.status}))
  }));
  const paidAudit = sjbr_checkPaidRecordsReadOnly();
  return {transactions:result, paidAudit:paidAudit, bad:parsed.bad, parsedCount:parsed.rows.length,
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
    const ledger = ss.getSheetByName(SJBR_PAYMENT_SHEET_);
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
    const ledgerRows = ledger.getLastRow() > 1 ? ledger.getRange(2,1,ledger.getLastRow()-1,SJBR_PAYMENT_HEADERS_.length).getValues() : [];
    const orderMatches = [];
    ledgerRows.forEach((r,i) => { if (String(r[0]) === orderId) orderMatches.push(i + 2); });
    if (orderMatches.length !== 1) throw new Error('付款管理中找不到唯一訂單，停止確認');
    const ledgerRow = orderMatches[0];
    const row = ledger.getRange(ledgerRow,1,1,SJBR_PAYMENT_HEADERS_.length).getValues()[0];
    if (String(row[5]) !== 'UNPAID') throw new Error('訂單目前不是 UNPAID；可能已付款或已過期，停止確認');
    const liveAmount = Number(row[2]);
    const liveOrderDay = sjbr_dayNumber_(row[3]);
    const liveTxAmount = Number(tx[4]);
    if (!Number.isFinite(liveAmount) || !Number.isFinite(liveTxAmount) ||
        Math.round(liveAmount * 100) !== Math.round(liveTxAmount * 100)) {
      throw new Error('付款管理目前核定金額與銀行入帳金額不符，停止確認');
    }
    if (liveOrderDay === null || txDay === null || Math.abs(txDay - liveOrderDay) > 3) {
      throw new Error('付款管理目前成立日期與銀行交易日期不符合±3天規則，停止確認');
    }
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
 * 核帳同步檢查 PAID：唯讀檢查付款管理所有 PAID 訂單。
 * 只回報異常，不修改任何付款資料。
 */
function sjbr_checkPaidRecordsReadOnly() {
  const ss = sjbr_prodSpreadsheet_();
  const ledger = ss.getSheetByName(SJBR_PAYMENT_SHEET_);
  const lastRow = ledger.getLastRow();
  const values = lastRow > 1
    ? ledger.getRange(2, 1, lastRow - 1, SJBR_PAYMENT_HEADERS_.length).getValues()
    : [];
  const paid = [];
  values.forEach((r, i) => {
    if (String(r[5] == null ? '' : r[5]).trim().toUpperCase() !== 'PAID') return;
    const orderId = String(r[0] == null ? '' : r[0]).trim();
    const amount = Number(r[2]);
    const createdDay = sjbr_dayNumber_(r[3]);
    const issues = [];
    if (!orderId) issues.push('缺少訂單編號');
    if (!String(r[1] == null ? '' : r[1]).trim()) issues.push('缺少訂單類型');
    if (r[2] === '' || r[2] == null || !Number.isFinite(amount) || amount <= 0) issues.push('核定金額空白或無效');
    if (createdDay === null) issues.push('成立時間空白或格式無效');
    if (!r[7]) issues.push('核對時間空白');
    paid.push({
      row:i + 2, orderId:orderId,
      orderType:String(r[1] == null ? '' : r[1]),
      amount:Number.isFinite(amount) ? amount : null,
      createdAt:r[3] instanceof Date ? Utilities.formatDate(r[3], 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss') : String(r[3] == null ? '' : r[3]),
      checkedAt:r[7] instanceof Date ? Utilities.formatDate(r[7], 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss') : String(r[7] == null ? '' : r[7]),
      issues:issues
    });
  });
  const counts = {};
  paid.forEach(x => { if (x.orderId) counts[x.orderId] = (counts[x.orderId] || 0) + 1; });
  paid.forEach(x => { if (x.orderId && counts[x.orderId] > 1) x.issues.push('PAID 訂單編號重複（' + counts[x.orderId] + ' 筆）'); });
  const issueCount = paid.filter(x => x.issues.length).length;
  return {
    checkedAt:Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'),
    paidCount:paid.length, issueCount:issueCount, cleanCount:paid.length - issueCount,
    records:paid
  };
}
