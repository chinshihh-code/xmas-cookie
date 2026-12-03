/**
 * 聖誕節糖霜餅乾罐 團購 — Google Apps Script 後端
 *
 * 用法：
 * 1. 開一個新的 Google 試算表 → 擴充功能 → Apps Script，把這整份貼上、儲存。
 * 2. 上方函式選「setup」→ 執行（第一次會要求授權）。會自動建立「訂單」「設定」兩個分頁。
 * 3. 到「設定」分頁填銀行、帳號、戶名、官方 LINE 連結。
 * 4. （LINE 通知）專案設定 → 指令碼屬性，新增 LINE_TOKEN、LINE_USER_ID，再執行 testLine 測試。
 * 5. 部署 → 新增部署作業 → 網頁應用程式；執行身分「我」，存取權「所有人」→ 複製網址。
 */

const ORDER_SHEET = '訂單';
const SETTING_SHEET = '設定';
const TZ = 'Asia/Taipei';

const HEADERS = ['訂單編號', '下單時間', '姓名', '手機', 'LINE暱稱', '數量', '單價', '運費', '總金額',
  '交貨方式', '超商別', '門市名稱', '門市店號', '收件人', '收件人手機', '收件地址', '備註', '預計出貨日',
  '付款狀態', '帳號後五碼', '匯款金額', '匯款時間', '回報時間', '訂單狀態', '管理備註'];
const C = {};
HEADERS.forEach((h, i) => C[h] = i);

const RULES = {
  shipFee: 60, cvsMax: 19, postMin: 20, workDays: 5,
  deadline: { pickup: '2026-12-24', cvs: '2026-12-21', post: '2026-12-21' },
  holidays: ['2026-12-25', '2027-01-01']
};
const METHOD_NAME = { pickup: '自取', cvs: '超商寄送', post: '郵局寄送' };
const PAY = ['未付款', '已回報匯款', '已確認收款'];
const STATUS = ['備貨中', '已出貨', '已取貨', '已取消'];

/* ================= 初始化 ================= */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  const sh = ss.getSheetByName(ORDER_SHEET) || ss.insertSheet(ORDER_SHEET, 0);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#9e2a2b').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const n = sh.getMaxRows() - 1;
  ['訂單編號', '手機', '門市店號', '收件人手機', '帳號後五碼', '下單時間', '預計出貨日', '匯款時間', '回報時間']
    .forEach(h => sh.getRange(2, C[h] + 1, n, 1).setNumberFormat('@'));
  sh.getRange(2, C['付款狀態'] + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(PAY, true).build());
  sh.getRange(2, C['訂單狀態'] + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build());
  // 付款狀態上色
  const payCol = sh.getRange(2, C['付款狀態'] + 1, n, 1);
  const stCol = sh.getRange(2, C['訂單狀態'] + 1, n, 1);
  const rule = (range, text, bg) => SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(text).setBackground(bg).setRanges([range]).build();
  sh.setConditionalFormatRules([
    rule(payCol, '未付款', '#fde4e1'), rule(payCol, '已回報匯款', '#fff1cc'), rule(payCol, '已確認收款', '#dff0e3'),
    rule(stCol, '已出貨', '#e3edf7'), rule(stCol, '已取貨', '#e3edf7'), rule(stCol, '已取消', '#eeeeee')
  ]);

  let st = ss.getSheetByName(SETTING_SHEET);
  if (!st) {
    st = ss.insertSheet(SETTING_SHEET);
    const qCol = colLetter(C['數量'] + 1), sCol = colLetter(C['訂單狀態'] + 1);
    st.getRange(1, 1, 12, 3).setValues([
      ['項目', '內容', '說明'],
      ['開放訂購', '是', '改成「否」就會停止接單'],
      ['總量', 80, '限量罐數，可隨時修改（例如加開改成 100）'],
      ['單價', 380, '每罐價格'],
      ['銀行名稱', '', '例：台灣銀行'],
      ['銀行代碼', '', '例：004'],
      ['帳號', '', '訂購人下單後才會在網頁上看到'],
      ['戶名', '', ''],
      ['官方LINE連結', '', '例：https://lin.ee/xxxxxx（可留空）'],
      ['已訂購罐數', `=SUMIFS(${ORDER_SHEET}!${qCol}:${qCol},${ORDER_SHEET}!${sCol}:${sCol},"<>已取消")`, '自動計算，不含已取消'],
      ['剩餘罐數', '=B3-B10', '自動計算'],
      ['已收款金額', `=SUMIFS(${ORDER_SHEET}!${colLetter(C['總金額'] + 1)}:${colLetter(C['總金額'] + 1)},${ORDER_SHEET}!${colLetter(C['付款狀態'] + 1)}:${colLetter(C['付款狀態'] + 1)},"已確認收款")`, '自動計算']
    ]);
    st.getRange('A1:C1').setFontWeight('bold').setBackground('#24513f').setFontColor('#ffffff');
    st.getRange('B2:B9').setBackground('#fff8e1');
    st.getRange('B6:B7').setNumberFormat('@');
    st.getRange('B2').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['是', '否'], true).build());
    st.setColumnWidth(1, 120); st.setColumnWidth(2, 260); st.setColumnWidth(3, 320);
  }
  ss.toast('設定完成！請到「設定」分頁填寫匯款資料。');
}

/* ================= 網頁入口 ================= */
function doGet(e) {
  try {
    const a = (e && e.parameter && e.parameter.action) || 'stock';
    if (a === 'stock') return out(getStatus());
    if (a === 'query') return out(queryOrders(e.parameter.phone));
    return out({ ok: false, msg: '未知的動作' });
  } catch (err) { return out({ ok: false, msg: '系統錯誤：' + (err.message || err) }); }
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'order') return out(createOrder(d));
    if (d.action === 'report') return out(reportPayment(d));
    return out({ ok: false, msg: '未知的動作' });
  } catch (err) { return out({ ok: false, msg: '系統錯誤：' + (err.message || err) }); }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ================= 狀態 ================= */
function getStatus() {
  const s = getSettings();
  const total = Number(s['總量']) || 80;
  const today = todayStr(), ship = addWorkDays(today, RULES.workDays), options = {};
  Object.keys(RULES.deadline).forEach(m => {
    const lo = lastOrderDay(RULES.deadline[m]);
    options[m] = { available: today <= lo, lastOrder: lo, shipDate: ship };
  });
  return {
    ok: true, open: s['開放訂購'] !== '否', price: Number(s['單價']) || 380,
    total: total, remaining: Math.max(0, total - soldQty()), lineUrl: s['官方LINE連結'] || '', options: options
  };
}

/* ================= 下單 ================= */
function createOrder(d) {
  const qty = parseInt(d.qty, 10);
  const m = d.method;
  const phone = cleanPhone(d.phone), rPhone = cleanPhone(d.rPhone);
  const t = v => safe(String(v || '').trim().slice(0, 200));

  if (!(qty >= 1)) return fail('數量至少 1 罐');
  if (!METHOD_NAME[m]) return fail('請選擇交貨方式');
  if (m === 'cvs' && qty > RULES.cvsMax) return fail('超商寄送最多 ' + RULES.cvsMax + ' 罐');
  if (m === 'post' && qty < RULES.postMin) return fail('郵局寄送需 ' + RULES.postMin + ' 罐以上');
  if (!t(d.name)) return fail('請填寫姓名');
  if (!/^09\d{8}$/.test(phone)) return fail('手機格式不正確');
  if (!t(d.recipient)) return fail('請填寫收件人姓名');
  if (!/^09\d{8}$/.test(rPhone)) return fail('收件人手機格式不正確');
  if (m === 'cvs') {
    if (['7-11', '全家'].indexOf(d.cvsChain) < 0) return fail('請選擇超商');
    if (!t(d.cvsStore)) return fail('請填寫門市名稱');
    if (!/^\d{5,6}$/.test(t(d.cvsCode))) return fail('門市店號格式不正確');
  }
  if (m === 'post' && t(d.address).length < 6) return fail('請填寫完整收件地址');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = getSettings();
    if (s['開放訂購'] === '否') return fail('目前已暫停接單，謝謝你的支持 🎄');
    const total = Number(s['總量']) || 80, price = Number(s['單價']) || 380;
    const remain = total - soldQty();
    if (remain <= 0) return fail('已經全部售完了，謝謝大家 🎄');
    if (qty > remain) return fail('只剩 ' + remain + ' 罐，請調整數量');

    const sh = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET);
    const id = nextId(sh);
    const fee = m === 'cvs' ? RULES.shipFee : 0;
    const sum = qty * price + fee;
    const today = todayStr();
    const late = today > lastOrderDay(RULES.deadline[m]);
    const ship = addWorkDays(today, RULES.workDays);

    const row = new Array(HEADERS.length).fill('');
    row[C['訂單編號']] = id;
    row[C['下單時間']] = nowStr();
    row[C['姓名']] = t(d.name);
    row[C['手機']] = phone;
    row[C['LINE暱稱']] = t(d.lineName);
    row[C['數量']] = qty;
    row[C['單價']] = price;
    row[C['運費']] = fee;
    row[C['總金額']] = sum;
    row[C['交貨方式']] = METHOD_NAME[m];
    row[C['超商別']] = m === 'cvs' ? d.cvsChain : '';
    row[C['門市名稱']] = m === 'cvs' ? t(d.cvsStore) : '';
    row[C['門市店號']] = m === 'cvs' ? t(d.cvsCode) : '';
    row[C['收件人']] = t(d.recipient);
    row[C['收件人手機']] = rPhone;
    row[C['收件地址']] = m === 'post' ? t(d.address) : '';
    row[C['備註']] = t(d.note);
    row[C['預計出貨日']] = late ? '逾期下單，需確認' : ship;
    row[C['付款狀態']] = '未付款';
    row[C['訂單狀態']] = '備貨中';
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();

    notifyLine(
      '🎄 新訂單 ' + id + '\n' +
      '訂購人：' + t(d.name) + '（' + phone + '）' + (t(d.lineName) ? '\nLINE：' + t(d.lineName) : '') + '\n' +
      '數量：' + qty + ' 罐｜' + METHOD_NAME[m] + (m === 'cvs' ? '（' + d.cvsChain + ' ' + t(d.cvsStore) + '）' : '') + '\n' +
      '應付：' + sum + ' 元' + (late ? '\n⚠️ 已過最晚下單日，需確認出貨日' : '') +
      (t(d.note) ? '\n備註：' + t(d.note) : '') + '\n剩餘：' + (remain - qty) + ' 罐'
    );

    return {
      ok: true,
      order: { id: id, qty: qty, fee: fee, total: sum, method: m, shipDate: ship, late: late },
      bank: { bank: s['銀行名稱'] || '', code: String(s['銀行代碼'] || ''), account: String(s['帳號'] || ''), name: s['戶名'] || '' }
    };
  } finally { lock.releaseLock(); }
}

/* ================= 回報匯款 ================= */
function reportPayment(d) {
  const id = String(d.id || '').trim().toUpperCase();
  const phone = cleanPhone(d.phone);
  const last5 = String(d.last5 || '').trim();
  const amount = Number(d.amount);
  if (!/^XC-\d{3,}$/.test(id)) return fail('訂單編號格式不正確');
  if (!/^\d{5}$/.test(last5)) return fail('帳號後五碼需為 5 位數字');
  if (!(amount > 0)) return fail('請填寫匯款金額');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][C['訂單編號']]).trim().toUpperCase() !== id) continue;
      if (cleanPhone(data[i][C['手機']]) !== phone) return fail('手機號碼和訂單不符');
      if (data[i][C['訂單狀態']] === '已取消') return fail('這筆訂單已取消，請私訊確認');
      if (data[i][C['付款狀態']] === '已確認收款') return { ok: true, msg: '這筆訂單已經確認收款囉，謝謝你！' };
      const r = i + 1;
      sh.getRange(r, C['付款狀態'] + 1).setValue('已回報匯款');
      sh.getRange(r, C['帳號後五碼'] + 1, 1, 4).setValues([[last5, amount, String(d.time || '').slice(0, 20), nowStr()]]);
      const due = Number(data[i][C['總金額']]);
      notifyLine('💰 匯款回報 ' + id + '\n' + data[i][C['姓名']] + '｜後五碼 ' + last5 + '\n金額 ' + amount + ' 元' +
        (amount !== due ? '（⚠️ 應付 ' + due + ' 元）' : '') + '\n時間 ' + (d.time || ''));
      return { ok: true, msg: '已收到你的匯款回報，確認入帳後會更新訂單狀態 🎄' };
    }
    return fail('找不到這個訂單編號');
  } finally { lock.releaseLock(); }
}

/* ================= 查詢 ================= */
function queryOrders(phoneIn) {
  const phone = cleanPhone(phoneIn);
  if (!/^09\d{8}$/.test(phone)) return fail('手機格式不正確');
  const data = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET).getDataRange().getValues();
  const list = [];
  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    if (cleanPhone(r[C['手機']]) !== phone) continue;
    let method = r[C['交貨方式']];
    if (method === '超商寄送') method += '（' + r[C['超商別']] + ' ' + r[C['門市名稱']] + '）';
    const ship = String(r[C['預計出貨日']]);
    list.push({
      id: r[C['訂單編號']], time: String(r[C['下單時間']]), qty: r[C['數量']], total: r[C['總金額']],
      method: method, shipDate: /^\d{4}-\d{2}-\d{2}$/.test(ship) ? ship : '', shipNote: ship,
      pay: r[C['付款狀態']] || '未付款', status: r[C['訂單狀態']] || '備貨中'
    });
  }
  return { ok: true, orders: list };
}

/* ================= LINE 通知（Messaging API 推播給自己） ================= */
function notifyLine(text) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('LINE_TOKEN'), to = p.getProperty('LINE_USER_ID');
  if (!token || !to) return;
  try {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: text.slice(0, 4900) }] })
    });
  } catch (e) { console.log('LINE 通知失敗：' + e); }
}

/** 設定好 LINE_TOKEN、LINE_USER_ID 後，執行這個測試 */
function testLine() {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('LINE_TOKEN'), to = p.getProperty('LINE_USER_ID');
  if (!token || !to) throw new Error('請先在「專案設定 → 指令碼屬性」新增 LINE_TOKEN 和 LINE_USER_ID');
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: '🎄 團購通知測試成功！' }] })
  });
  console.log(res.getResponseCode() + ' ' + res.getContentText());
}

/* ================= 工具 ================= */
function fail(msg) { return { ok: false, msg: msg }; }

/** 避免使用者輸入被當成試算表公式 */
function safe(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }

function nextId(sh) {
  let max = 0;
  if (sh.getLastRow() > 1) sh.getRange(2, C['訂單編號'] + 1, sh.getLastRow() - 1, 1).getValues()
    .forEach(r => { const m = String(r[0]).match(/XC-(\d+)/); if (m) max = Math.max(max, Number(m[1])); });
  return 'XC-' + ('00' + (max + 1)).slice(-3);
}

function getSettings() {
  const st = SpreadsheetApp.getActive().getSheetByName(SETTING_SHEET);
  const o = {};
  if (!st) return o;
  st.getRange(1, 1, st.getLastRow(), 2).getValues().forEach(r => { if (r[0]) o[String(r[0]).trim()] = typeof r[1] === 'string' ? r[1].trim() : r[1]; });
  return o;
}

function soldQty() {
  const data = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET).getDataRange().getValues();
  let n = 0;
  for (let i = 1; i < data.length; i++) if (data[i][C['訂單狀態']] !== '已取消') n += Number(data[i][C['數量']]) || 0;
  return n;
}

function cleanPhone(v) {
  let s = String(v || '').replace(/\D/g, '');
  if (s.length === 9 && s[0] === '9') s = '0' + s;
  return s;
}

function colLetter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function todayStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function nowStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function parseD(s) { const p = s.split('-').map(Number); return new Date(Date.UTC(p[0], p[1] - 1, p[2])); }
function fmtD(d) { return d.toISOString().slice(0, 10); }
function addWorkDays(s, n) {
  const d = parseD(s); let c = 0;
  while (c < n) { d.setUTCDate(d.getUTCDate() + 1); const w = d.getUTCDay(); if (w !== 0 && w !== 6 && RULES.holidays.indexOf(fmtD(d)) < 0) c++; }
  return fmtD(d);
}
function lastOrderDay(deadline) {
  const d = parseD(deadline);
  while (addWorkDays(fmtD(d), RULES.workDays) > deadline) d.setUTCDate(d.getUTCDate() - 1);
  return fmtD(d);
}
