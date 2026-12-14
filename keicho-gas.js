// ============================================================
// 自然のめぐみ 経理GAS — keicho-gas.js
// スプレッドシート「経理アプリ用」の Apps Script（keicho.gs）に貼り付けて、
// 「デプロイを管理 → 新しいバージョン」でデプロイし直す
// ============================================================

const SS_ID = '1cPnrxvStujauFkNbNLC6UEUn7jZ8Z74yF_1DjfxE5nA';

// ヨガ売上を仕訳帳に入れ始める日（これより前は エアレジ で管理していたため入れない）
const YOGA_JOURNAL_FROM = '2027-01-01';

const JOURNAL_HEADERS = ['日付','借方科目','借方金額','貸方科目','貸方金額','摘要'];

// 支払方法 → 売上の借方科目（売上シートの古い英語コードにも対応）
const SALES_DEBIT_MAP = {
  '現金':'現金', 'cash':'現金',
  'PayPay':'現金', 'paypay':'現金',
  '振込':'普通預金', 'transfer':'普通預金',
  'その他':'現金', 'other':'現金',
};
const PAYMENT_LABEL = { 'cash':'現金', 'paypay':'PayPay', 'transfer':'振込', 'other':'その他' };

function doGet(e) {
  return handleRequest(e);
}
function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const p = e.parameter || {};
  const action = p.action || (e.postData ? JSON.parse(e.postData.contents).action : '');
  let result;
  try {
    if (action === 'addEnglish')  result = addEnglish(e);
    else if (action === 'addYogaSale') result = addYogaSale(e);
    else if (action === 'addExpense') result = addExpense(e);
    else if (action === 'getSummary') result = getSummary(e);
    else if (action === 'getEntries') result = getEntries(e);
    else if (action === 'getAnnualReport') result = getAnnualReport(e);
    else if (action === 'writeAnnualSheets') result = writeAnnualSheets(e);
    else if (action === 'writeGeneralLedger') result = writeGeneralLedger(e);
    else if (action === 'syncToJournal') result = syncToJournal(e);
    else result = { ok: false, error: 'unknown action' };
  } catch(err) {
    result = { ok: false, error: err.toString() };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#e8f0eb');
  }
  return sh;
}

// 日付セル（Date でも文字列でも）を 'yyyy-MM-dd' にする
function ymd(v) {
  return v instanceof Date
    ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : String(v || '').slice(0, 10);
}

function paymentLabel(v) {
  const s = String(v || '').trim();
  return PAYMENT_LABEL[s] || s;
}

// ── 売上の入力 ─────────────────────────────────────────────
// アプリから入れる売上はすべて現金（現金／売上高）。振込はゆうちょCSVから別に入れる

function addYogaSale(e) {
  const d = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.openById(SS_ID);
  const item = d.item || d.desc || '';
  const payment = d.payment || '現金';
  const sh = getOrCreateSheet(ss, '売上', ['日付','メンバーID','名前','内容','金額','お預かり','おつり','支払い方法']);
  // 列: 日付/メンバーID/名前/内容/金額/お預かり/おつり/支払い方法
  sh.appendRow([d.date, '', d.name || '', item, d.amount, '', '', payment]);

  const jsh = getOrCreateSheet(ss, '仕訳帳', JOURNAL_HEADERS);
  jsh.appendRow([d.date, SALES_DEBIT_MAP[payment] || '現金', d.amount, '売上高', d.amount,
    'ヨガ売上 ' + item + (d.name ? ' ' + d.name : '')]);
  return { ok: true };
}

function addEnglish(e) {
  const d = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.openById(SS_ID);
  const sh = getOrCreateSheet(ss, '英語売上', ['日付','内容','金額','受取方法','登録日時','名前']);
  // F列に「名前」の見出しが無ければ足す
  if (!sh.getRange(1, 6).getValue()) sh.getRange(1, 6).setValue('名前');
  const payment = d.payment || '現金';
  sh.appendRow([d.date, d.desc, d.amount, payment, new Date().toLocaleString('ja-JP'), d.name || '']);

  // 仕訳帳シートにも追記
  const jsh = getOrCreateSheet(ss, '仕訳帳', JOURNAL_HEADERS);
  jsh.appendRow([d.date, SALES_DEBIT_MAP[payment] || '現金', d.amount, '売上高', d.amount,
    '英語売上 ' + (d.desc || '') + (d.name ? ' ' + d.name : '')]);
  return { ok: true };
}

function addExpense(e) {
  const d = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.openById(SS_ID);
  const sh = getOrCreateSheet(ss, '経費', ['日付','科目','品目','金額','支払方法','備考','登録日時']);
  sh.appendRow([d.date, d.category, d.item || '', d.amount, d.payment || '現金', d.desc || '', new Date().toLocaleString('ja-JP')]);

  // 仕訳帳シートにも追記
  const jsh = getOrCreateSheet(ss, '仕訳帳', JOURNAL_HEADERS);
  jsh.appendRow([d.date, d.debit || d.category, d.amount, d.credit || '現金', d.amount, (d.category || '') + (d.item ? ' ' + d.item : '') + (d.desc ? ' ' + d.desc : '')]);
  return { ok: true };
}

// ── 読み込み ───────────────────────────────────────────────

function getSummary(e) {
  const ym = e.parameter.ym; // "2025-04" 形式
  const ss = SpreadsheetApp.openById(SS_ID);

  // ヨガ売上（列: 日付/メンバーID/名前/内容/金額/…）
  const yogaSh = ss.getSheetByName('売上');
  let yogaTotal = 0;
  if (yogaSh && yogaSh.getLastRow() > 1) {
    const rows = yogaSh.getRange(2, 1, yogaSh.getLastRow()-1, yogaSh.getLastColumn()).getValues();
    rows.forEach(r => {
      if (ymd(r[0]).slice(0, 7) === ym) yogaTotal += parseFloat(r[4]) || 0;
    });
  }

  // 英語売上
  const engSh = ss.getSheetByName('英語売上');
  let engTotal = 0;
  const engItems = [];
  if (engSh && engSh.getLastRow() > 1) {
    const rows = engSh.getRange(2, 1, engSh.getLastRow()-1, 5).getValues();
    rows.forEach(r => {
      if (ymd(r[0]).slice(0, 7) === ym) {
        const amt = parseFloat(r[2]) || 0;
        engTotal += amt;
        engItems.push({ date: ymd(r[0]), desc: r[1], amount: amt, payment: r[3] });
      }
    });
  }

  // 経費（列: 日付/科目/品目/金額/支払方法/備考）
  const expSh = ss.getSheetByName('経費');
  let expTotal = 0;
  const expItems = [];
  if (expSh && expSh.getLastRow() > 1) {
    const rows = expSh.getRange(2, 1, expSh.getLastRow()-1, 6).getValues();
    rows.forEach(r => {
      if (ymd(r[0]).slice(0, 7) === ym) {
        const amt = parseFloat(r[3]) || 0;
        expTotal += amt;
        expItems.push({ date: ymd(r[0]), category: r[1], item: r[2], amount: amt, payment: r[4], desc: r[5] });
      }
    });
  }

  const incomeTotal = yogaTotal + engTotal;
  return {
    ok: true,
    ym,
    yoga: yogaTotal,
    english: engTotal,
    income: incomeTotal,
    expense: expTotal,
    profit: incomeTotal - expTotal,
    engItems,
    expItems
  };
}

function getEntries(e) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const result = { ok: true, yoga: [], english: [], expense: [] };

  // ヨガ売上（列: 日付/メンバーID/名前/内容/金額/お預かり/おつり/支払い方法）
  const yogaSh = ss.getSheetByName('売上');
  if (yogaSh && yogaSh.getLastRow() > 1) {
    const rows = yogaSh.getRange(2, 1, yogaSh.getLastRow()-1, 8).getValues();
    rows.forEach((r, i) => {
      result.yoga.push({ row: i+2, date: ymd(r[0]), name: r[2], desc: r[3], amount: r[4], payment: paymentLabel(r[7]) });
    });
  }

  const engSh = ss.getSheetByName('英語売上');
  if (engSh && engSh.getLastRow() > 1) {
    const rows = engSh.getRange(2, 1, engSh.getLastRow()-1, 6).getValues();
    rows.forEach((r, i) => {
      result.english.push({ row: i+2, date: ymd(r[0]), desc: r[1], amount: r[2], payment: r[3], name: r[5] });
    });
  }

  const expSh = ss.getSheetByName('経費');
  if (expSh && expSh.getLastRow() > 1) {
    const rows = expSh.getRange(2, 1, expSh.getLastRow()-1, 6).getValues();
    rows.forEach((r, i) => {
      result.expense.push({ row: i+2, date: ymd(r[0]), category: r[1], item: r[2], amount: r[3], payment: r[4], desc: r[5] });
    });
  }

  return result;
}

// ヨガ（内容別）・英語（内容別）・経費（科目別）× 月 の集計
function buildAnnualData(ss, year) {
  const yogaByClass = {}, engByDesc = {}, expByCat = {};
  const add = (map, key, mm, amt) => {
    if (!map[key]) map[key] = {};
    map[key][mm] = (map[key][mm] || 0) + amt;
  };
  const eachRowOfYear = (sheetName, cols, fn) => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow()-1, cols).getValues().forEach(r => {
      const ds = ymd(r[0]);
      if (ds.slice(0, 4) !== String(year)) return;
      fn(r, ds.slice(5, 7));
    });
  };

  // 売上: D列=内容, E列=金額
  eachRowOfYear('売上', 5, (r, mm) => add(yogaByClass, String(r[3] || 'ヨガ').trim(), mm, parseFloat(r[4]) || 0));
  // 英語売上: B列=内容, C列=金額
  eachRowOfYear('英語売上', 3, (r, mm) => add(engByDesc, String(r[1] || 'その他').trim(), mm, parseFloat(r[2]) || 0));
  // 経費: B列=科目, D列=金額
  eachRowOfYear('経費', 4, (r, mm) => add(expByCat, String(r[1] || '雑費').trim(), mm, parseFloat(r[3]) || 0));

  return { yogaByClass, engByDesc, expByCat };
}

function getAnnualReport(e) {
  const year = parseInt(e.parameter.year) || new Date().getFullYear();
  const ss = SpreadsheetApp.openById(SS_ID);
  const d = buildAnnualData(ss, year);
  return { ok: true, year, yogaByClass: d.yogaByClass, engByDesc: d.engByDesc, expByCat: d.expByCat };
}

function writeAnnualSheets(e) {
  const year = parseInt(e.parameter.year) || new Date().getFullYear();
  const ss = SpreadsheetApp.openById(SS_ID);
  const months = ['01','02','03','04','05','06','07','08','09','10','11','12'];
  const mLabels = ['1月','2月','3月','4月','5月','6月','7月','8月','9月','10月','11月','12月'];

  const { yogaByClass, engByDesc, expByCat } = buildAnnualData(ss, year);

  // シート書き出しヘルパー
  function writeSheet(sheetName, rowMap, rowLabel) {
    const existing = ss.getSheetByName(sheetName);
    if (existing) ss.deleteSheet(existing);
    const sh = ss.insertSheet(sheetName);

    const header = [rowLabel, ...mLabels, '年間合計'];
    sh.appendRow(header);

    const keys = Object.keys(rowMap);
    const monthTotals = new Array(12).fill(0);
    keys.forEach(key => {
      const row = [key];
      months.forEach((mm, i) => {
        const v = rowMap[key][mm] || 0;
        row.push(v);
        monthTotals[i] += v;
      });
      row.push(row.slice(1).reduce((s,v)=>s+v,0));
      sh.appendRow(row);
    });

    // 合計行
    const totalRow = ['合計', ...monthTotals, monthTotals.reduce((s,v)=>s+v,0)];
    sh.appendRow(totalRow);

    // 書式設定
    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    sh.getRange(1,1,1,lastCol).setFontWeight('bold').setBackground('#e8f0eb');
    sh.getRange(lastRow,1,1,lastCol).setFontWeight('bold').setBackground('#f6f5f0');
    sh.getRange(1,lastCol,lastRow,1).setFontWeight('bold');
    if (lastRow > 1) sh.getRange(2,2,lastRow-1,lastCol-1).setNumberFormat('¥#,##0');
    sh.setColumnWidth(1, 160);
    for (let c = 2; c <= lastCol; c++) sh.setColumnWidth(c, 72);
    sh.setFrozenRows(1);
    sh.setFrozenColumns(1);
  }

  writeSheet(year + '_ヨガ売上集計', yogaByClass, '内容');
  writeSheet(year + '_英語売上集計', engByDesc, '内容');
  writeSheet(year + '_経費集計', expByCat, '科目');

  return { ok: true, year };
}

function writeGeneralLedger(e) {
  const year = parseInt(e.parameter.year) || new Date().getFullYear();
  const ss = SpreadsheetApp.openById(SS_ID);
  const sheetName = year + '_総勘定元帳';

  // 仕訳帳から該当年のデータを取得
  const jsh = ss.getSheetByName('仕訳帳');
  if (!jsh || jsh.getLastRow() < 2) return { ok: false, error: '仕訳帳にデータがありません' };

  const rows = jsh.getRange(2, 1, jsh.getLastRow()-1, 6).getValues();
  const yearRows = rows.filter(r => ymd(r[0]).slice(0, 4) === String(year));

  // 科目一覧を収集（借方・貸方両方）
  const accounts = new Set();
  yearRows.forEach(r => {
    if (r[1]) accounts.add(String(r[1]));
    if (r[3]) accounts.add(String(r[3]));
  });

  // 既存シートを削除して再作成
  const existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);
  const sh = ss.insertSheet(sheetName);

  let currentRow = 1;

  Array.from(accounts).sort().forEach(account => {
    // 科目ヘッダー
    sh.getRange(currentRow, 1, 1, 5).merge()
      .setValue('【' + account + '】')
      .setFontWeight('bold')
      .setBackground('#e8f0eb')
      .setFontSize(11);
    currentRow++;

    // 列ヘッダー
    sh.getRange(currentRow, 1, 1, 5).setValues([['日付', '摘要', '借方金額', '貸方金額', '残高']])
      .setFontWeight('bold').setBackground('#f6f5f0');
    currentRow++;

    // この科目に関係する仕訳を抽出
    let balance = 0;
    const relRows = yearRows.filter(r => String(r[1]) === account || String(r[3]) === account);
    relRows.sort((a, b) => ymd(a[0]).localeCompare(ymd(b[0])));

    relRows.forEach(r => {
      const date = ymd(r[0]);
      const memo = r[5] || '';
      const isDebit = String(r[1]) === account;
      const debitAmt = isDebit ? (parseFloat(r[2]) || 0) : 0;
      const creditAmt = !isDebit ? (parseFloat(r[4]) || 0) : 0;
      balance += debitAmt - creditAmt;

      sh.getRange(currentRow, 1, 1, 5).setValues([[date, memo, debitAmt || '', creditAmt || '', balance]]);
      if (debitAmt) sh.getRange(currentRow, 3).setNumberFormat('¥#,##0');
      if (creditAmt) sh.getRange(currentRow, 4).setNumberFormat('¥#,##0');
      sh.getRange(currentRow, 5).setNumberFormat('¥#,##0');
      currentRow++;
    });

    // 合計行
    const totalDebit = relRows.reduce((s, r) => s + (String(r[1]) === account ? parseFloat(r[2]) || 0 : 0), 0);
    const totalCredit = relRows.reduce((s, r) => s + (String(r[3]) === account ? parseFloat(r[4]) || 0 : 0), 0);
    sh.getRange(currentRow, 1, 1, 5).setValues([['合計', '', totalDebit, totalCredit, '']])
      .setFontWeight('bold').setBackground('#f6f5f0');
    sh.getRange(currentRow, 3, 1, 2).setNumberFormat('¥#,##0');
    currentRow += 2; // 空行を挟む
  });

  // 列幅調整
  sh.setColumnWidth(1, 100);
  sh.setColumnWidth(2, 240);
  sh.setColumnWidth(3, 90);
  sh.setColumnWidth(4, 90);
  sh.setColumnWidth(5, 90);

  return { ok: true, year };
}

// 仕訳帳を 経費・英語売上・ヨガ売上（YOGA_JOURNAL_FROM 以降）から作り直す
function syncToJournal(e) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const expSh = ss.getSheetByName('経費');
  if (!expSh || expSh.getLastRow() < 2) return { ok: false, error: '経費シートにデータがありません' };

  const jsh = getOrCreateSheet(ss, '仕訳帳', JOURNAL_HEADERS);
  const out = [];

  // 経費（列順: 日付,科目,品目,金額,支払方法,備考,登録日時）
  const creditMap = { '現金':'現金', 'PayPay':'現金', 'クレカ':'未払費用', '振込':'普通預金' };
  expSh.getRange(2, 1, expSh.getLastRow()-1, 7).getValues().forEach(r => {
    const date = ymd(r[0]);
    const category = String(r[1] || '').trim();
    const item = String(r[2] || '').trim();
    const amount = parseFloat(r[3]) || 0;
    const payment = String(r[4] || '現金').trim();
    const memo = String(r[5] || '').trim();
    if (!date || !category || amount <= 0) return;
    const credit = creditMap[payment] || '現金';
    out.push([date, category, amount, credit, amount, category + (item ? ' ' + item : '') + (memo ? ' ' + memo : '')]);
  });

  // 英語売上（列: 日付,内容,金額,受取方法,登録日時,名前）
  const engSh = ss.getSheetByName('英語売上');
  if (engSh && engSh.getLastRow() > 1) {
    engSh.getRange(2, 1, engSh.getLastRow()-1, 6).getValues().forEach(r => {
      const date = ymd(r[0]);
      const desc = String(r[1] || '').trim();
      const amount = parseFloat(r[2]) || 0;
      const payment = String(r[3] || '現金').trim();
      const name = String(r[5] || '').trim();
      if (!date || amount <= 0) return;
      out.push([date, SALES_DEBIT_MAP[payment] || '現金', amount, '売上高', amount, '英語売上 ' + desc + (name ? ' ' + name : '')]);
    });
  }

  // ヨガ売上（列: 日付,メンバーID,名前,内容,金額,お預かり,おつり,支払い方法）
  const yogaSh = ss.getSheetByName('売上');
  if (yogaSh && yogaSh.getLastRow() > 1) {
    yogaSh.getRange(2, 1, yogaSh.getLastRow()-1, 8).getValues().forEach(r => {
      const date = ymd(r[0]);
      const name = String(r[2] || '').trim();
      const desc = String(r[3] || '').trim();
      const amount = parseFloat(r[4]) || 0;
      const payment = String(r[7] || '現金').trim();
      if (!date || date < YOGA_JOURNAL_FROM || amount <= 0) return;
      out.push([date, SALES_DEBIT_MAP[payment] || '現金', amount, '売上高', amount, 'ヨガ売上 ' + desc + (name ? ' ' + name : '')]);
    });
  }

  // 日付順にして、仕訳帳を書き直す
  out.sort((a, b) => a[0].localeCompare(b[0]));
  if (jsh.getLastRow() > 1) jsh.getRange(2, 1, jsh.getLastRow() - 1, 6).clearContent();
  if (out.length) jsh.getRange(2, 1, out.length, 6).setValues(out);

  return { ok: true, count: out.length };
}
