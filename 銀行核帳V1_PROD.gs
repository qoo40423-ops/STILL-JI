/**
 * STILL JI｜台企銀 TXT 核帳模組 V1（PROD）
 * 獨立模組；不呼叫 productionSpreadsheet_、doPost、doGet。
 * 固定只連線至 STILL JI 正式試算表。
 * 本模組僅供人工查帳預覽；只讀正式付款資料，不寫入銀行紀錄、不修改付款狀態。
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
    .addItem('台企銀 TXT 人工查帳', 'sjbr_showUploadDialog')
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
  SpreadsheetApp.getUi().showModalDialog(html, '台企銀帳戶明細人工查帳｜唯讀');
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
      // 帳號欄可能是純數字，也可能是「2371陳桂英１２」這種人工查帳格式。
      // 先定位帳號欄開頭四碼，避免把姓名及尾端人工註記算進帳號。
      const refIndex = tokens.map(t => t.v).lastIndexOf(tokens.slice(0, -2).reverse().find(t => /^\d{12,20}$/.test(t.v))?.v);
      const accountIndex = tokens.findIndex((t, i) =>
        i > 0 && i < tokens.length - 2 && /^\d{4}/.test(t.v) &&
        !/^\d{1,3}(?:,\d{3})*\.\d{2}$/.test(t.v)
      );
      if (refIndex < 0 && accountIndex < 0) throw new Error('找不到帳號／票據號碼欄位');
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
      const ticket = refIndex >= 0 ? tokens[refIndex].v : tokens[accountIndex].v;
      // 「資料內容」位於票據號碼之後、收付行之前；只取該欄，不把「跨行轉」摘要當備註。
      const memo = refIndex >= 0
        ? tokens.slice(refIndex + 1, tokens.length - 2).map(t => t.v).join(' ').trim()
        : '';
      const accountToken = accountIndex >= 0 ? tokens[accountIndex].v : ticket;
      // 純數字帳號（例如 0057589502051600）取末四碼；
      // 人工註記格式（例如 2371陳桂英１２）取開頭四碼，忽略姓名與後綴註記。
      const accountLast4 = /^\d+$/.test(String(accountToken))
        ? String(accountToken).slice(-4)
        : ((String(accountToken).match(/^\d{4}/) || [])[0] || '');
      const amount = Number(income.v.replace(/,/g, ''));
      const balanceValue = Number(balance.v.replace(/,/g, ''));
      if (!Number.isFinite(amount) || amount <= 0 || !Number.isFinite(balanceValue)) throw new Error('金額數值無效');
      const dateText = Utilities.formatDate(date, 'Asia/Taipei', 'yyyy-MM-dd');
      const fpSource = [dateText, timeToken, summary, memo, amount.toFixed(2), balanceValue.toFixed(2), ticket, bankToken].join('|');
      const fingerprint = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, fpSource, Utilities.Charset.UTF_8)
        .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
      rows.push({
        fingerprint:fingerprint, date:date, dateText:dateText, time:timeToken,
        summary:summary, memo:memo, income:amount, balance:balanceValue,
        ticketLast4:accountLast4, accountLast4:accountLast4, bank:bankToken, sourceLine:index + 1
      });
    } catch (err) {
      bad.push('第 ' + (index + 1) + ' 行：' + err.message + '｜原始資料：' + trimmed);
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
  const m = s.match(/^(\d{1,2})\/(\d{1,2})[- ](\d{1,2}):(\d{2})$/);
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
    const txDateKey = Utilities.formatDate(tx.date, 'Asia/Taipei', 'MM/dd');
    entries.forEach((r, i) => {
      const status = String(r[5] == null ? '' : r[5]).trim().toUpperCase();
      const approved = Number(r[2]);
      if (!Number.isFinite(approved) || Math.round(approved * 100) !== Math.round(tx.income * 100)) return;
      if (status === 'PAID') {
        const accountLast4 = String(r[6] == null ? '' : r[6]).replace(/\D/g, '').slice(-4);
        const checkedAt = sjbr_checkedAtKey_(r[7]);
        if (accountLast4 && accountLast4 === String(tx.accountLast4 || '') && checkedAt && checkedAt.slice(0, 5) === txDateKey) {
          paidMatches.push({
            ledgerRow:i + 2, orderId:String(r[0]), orderType:String(r[1]),
            approved:approved, accountLast4:accountLast4, checkedAt:checkedAt,
            status:'PAID'
          });
        }
        return;
      }
      if (status !== 'UNPAID') return;
      const createdDay = sjbr_dayNumber_(r[3]);
      if (createdDay === null || txDay === null) return;
      const delta = Math.abs(txDay - createdDay);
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
    memo:x.transaction.memo, duplicate:existing.has(x.transaction.fingerprint),
    candidates:x.candidates.map(c => ({orderId:c.orderId, orderType:c.orderType, approved:c.approved, createdAt:c.createdAt, dayDiff:c.dayDiff})),
    paidMatches:x.paidMatches.map(p => ({orderId:p.orderId, orderType:p.orderType, approved:p.approved, accountLast4:p.accountLast4, checkedAt:p.checkedAt, status:p.status}))
  }));
  const paidAudit = sjbr_checkPaidRecordsReadOnly();
  return {transactions:result, paidAudit:paidAudit, bad:parsed.bad, parsedCount:parsed.rows.length,
    candidatePairs:result.reduce((a,x)=>a+x.candidates.length,0),
    duplicateCount:result.filter(x=>x.duplicate).length, ignoredExpense:parsed.ignoredExpense};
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
