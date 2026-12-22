// 將本檔貼進訂單試算表綁定的 Apps Script 專案，先手動執行 setupOrders。
const HEADERS = [
  '下單時間', '訂單編號', '取餐方式', '門市', '姓名', '電話', '宅配地址',
  '餐點明細', '商品小計', '運費', '總金額', '處理狀態'
];
const STORES = ['永康旗艦店', '信義店', '民生店'];
const METHODS = { dine: '內用', pickup: '外帶', ship: '宅配' };
const ORDER_STATES = ['待確認', '已確認', '準備中', '已出餐', '已寄出', '已完成', '已取消', '測試'];
// 以伺服器價目表計算新臺幣金額。調價時請同步更新網頁。
const MENU = {
  p1: ['招牌鮮肉鍋貼', 80], p2: ['韭菜鮮肉鍋貼', 85], p3: ['韓式泡菜鍋貼', 95],
  d1: ['高麗菜水餃', 80], d2: ['鮮蝦水餃', 110], d3: ['紅油抄手', 90],
  s1: ['招牌酸辣湯', 45], s2: ['蘿蔔貢丸湯', 50], s3: ['炭焙烏龍茶', 35],
  a1: ['涼拌小黃瓜', 40], a2: ['滷味雙拼', 55], a3: ['椒香木耳', 40],
  g1: ['招牌鍋貼家庭盒', 480], g2: ['雙味團圓禮盒', 880]
};

function hasHeaders_(sheet) {
  const row = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  return HEADERS.every((name, i) => row[i] === name);
}

// 只有在編輯器內執行時才取得目前的試算表。網頁應用程式以已記錄的 ID 開啟。
function setupOrders() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('請從訂單試算表的「擴充功能」開啟 Apps Script。');
  const sheet = book.getSheetByName('訂單') || book.insertSheet('訂單');
  if (!sheet.getLastRow()) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold')
      .setBackground('#46291c').setFontColor('#fffaf2');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 170);
    sheet.setColumnWidth(2, 205);
    sheet.setColumnWidth(6, 135);
    sheet.setColumnWidths(7, 2, 260);
    sheet.setColumnWidth(12, 115);
    sheet.getRange('G2:H').setWrap(true);
    const states = SpreadsheetApp.newDataValidation()
      .requireValueInList(ORDER_STATES, true).setAllowInvalid(false).build();
    sheet.getRange('L2:L').setDataValidation(states);
  } else if (!hasHeaders_(sheet)) {
    throw new Error('「訂單」分頁已有不同欄位，請先保留原資料並將該分頁改名。');
  }
  PropertiesService.getScriptProperties().setProperties({
    ORDER_BOOK: book.getId(), ORDER_SHEET: String(sheet.getSheetId())
  });
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

function orderSheet_() {
  const settings = PropertiesService.getScriptProperties().getProperties();
  if (!settings.ORDER_BOOK || !settings.ORDER_SHEET) throw new Error('請先執行 setupOrders');
  const sheet = SpreadsheetApp.openById(settings.ORDER_BOOK).getSheetByName('訂單');
  if (!sheet || String(sheet.getSheetId()) !== settings.ORDER_SHEET || !hasHeaders_(sheet)) {
    throw new Error('訂單分頁設定異常');
  }
  return sheet;
}

// 檢查實際分頁和表頭，但不公開試算表位置、權限或訂單內容。
function doGet() {
  const status = { service: 'jianrizi-orders', version: 1, ok: false };
  try {
    orderSheet_();
    status.ok = true;
  } catch (_) {
    // 授權過期、分頁被移除或欄名不符時，停止收單。
  }
  return json_(status);
}

function isText_(value, limit) {
  return typeof value === 'string' && value.length <= limit && value.trim() !== '' &&
    !/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069]/.test(value);
}

function isSafeCell_(value, limit) {
  // 阻擋可被試算表或匯出的 CSV 解讀為公式的開頭。
  return isText_(value, limit) && !/^[=+@'\-＝＋＠－]/.test(value.trim());
}

function validateOrder_(data) {
  if (!data || typeof data.orderId !== 'string' || !/^JZ-[0-9A-F]{16}$/.test(data.orderId) ||
      data.website !== '' || !Object.keys(METHODS).includes(data.method)) return null;
  const ship = data.method === 'ship';
  if (ship ? data.store !== '' : !STORES.includes(data.store)) return null;

  const c = data.customer;
  if (!c || !isSafeCell_(c.name, 40) || !isText_(c.phone, 22) ||
      (ship && !isSafeCell_(c.address, 140))) return null;
  const phone = c.phone.replace(/[ ()-]/g, '');
  if (!/^\+?[0-9]{8,15}$/.test(phone)) return null;

  if (!Array.isArray(data.items) || !data.items.length || data.items.length > Object.keys(MENU).length) return null;
  const quantities = new Map();
  for (const item of data.items) {
    if (!item || typeof item.id !== 'string' || !Object.prototype.hasOwnProperty.call(MENU, item.id) ||
        quantities.has(item.id) || !Number.isInteger(item.qty) || item.qty < 1 || item.qty > 99) return null;
    quantities.set(item.id, item.qty);
  }
  // 固定品項順序，避免重新排列購物車被視為不同訂單。
  let subtotal = 0;
  const lines = [];
  for (const id of Object.keys(MENU)) {
    if (!quantities.has(id)) continue;
    const [name, price] = MENU[id];
    const qty = quantities.get(id);
    subtotal += price * qty;
    lines.push(name + ' × ' + qty + '（單價 ' + price + '）');
  }
  const fee = ship && subtotal < 1200 ? 150 : 0;
  const total = subtotal + fee;
  if (data.total !== total) return null;
  return [
    data.orderId, METHODS[data.method], data.store, c.name.trim(), phone,
    ship ? c.address.trim() : '', lines.join('\n'), subtotal, fee, total
  ];
}

function recordOrder_(fields, test) {
  const sheet = orderSheet_();
  const last = sheet.getLastRow();
  const match = last > 1 && sheet.getRange(2, 2, last - 1, 1).createTextFinder(fields[0])
    .matchEntireCell(true).matchCase(true).useRegularExpression(false).findNext();
  const row = match ? match.getRow() : last + 1;
  if (!match) {
    if (row > sheet.getMaxRows()) sheet.insertRowAfter(last);
    // 預先指定文字格式，避免電話中的 0 或國碼消失。
    sheet.getRange(row, 2, 1, 7).setNumberFormat('@');
    sheet.getRange(row, 1, 1, HEADERS.length).setValues([[new Date(), ...fields, test ? '測試' : '待確認']]);
    SpreadsheetApp.flush();
  }
  // 寫入後讀回核對。重試不新增第二列，也不覆蓋店員更新的處理狀態。
  const saved = sheet.getRange(row, 2, 1, fields.length).getValues()[0];
  if (!fields.every((value, i) => value === saved[i])) {
    return { ok: false, message: '訂單資料不一致，請先聯絡門市確認。' };
  }
  return { ok: true, orderId: fields[0], total: fields[fields.length - 1], test: !!test };
}

function doPost(e) {
  const invalid = { ok: false, message: '請檢查聯絡資訊、取餐方式、品項與金額。' };
  const post = e && e.postData;
  if (!post || typeof post.contents !== 'string' || post.contents.length > 8192 ||
      e.contentLength > 8192 || !/^text\/plain(?:;|$)/i.test(post.type || '')) return json_(invalid);
  let fields, test;
  try {
    const data = JSON.parse(post.contents);
    fields = validateOrder_(data);
    test = data.test === true;
    if (data.test !== undefined && typeof data.test !== 'boolean') return json_(invalid);
    // 測試工具使用固定的虛構聯絡人，不能把一般顧客的資料列為測試單。
    const sample = fields && fields[3] === '串接測試' && fields[4] === '0000000000';
    if (fields && test !== sample) return json_(invalid);
  } catch (_) {
    return json_(invalid);
  }
  if (!fields) return json_(invalid);
  try {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return json_({ ok: false, message: '系統忙碌，請稍後重試。' });
    try {
      return json_(recordOrder_(fields, test));
    } finally {
      lock.releaseLock();
    }
  } catch (_) {
    // 錯誤細節可能包含試算表資訊，不回傳也不記錄請求內容。
    return json_({ ok: false, message: '暫時無法確認訂單，請稍後重試或聯絡門市。' });
  }
}
