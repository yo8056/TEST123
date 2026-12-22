// 將本檔貼進訂單試算表綁定的 Apps Script 專案，先手動執行 setupOrders。
const HEADERS = [
  '下單時間', '訂單編號', '取餐方式', '門市', '姓名', '電話', '宅配地址',
  '餐點明細', '商品小計', '運費', '總金額', '處理狀態'
];
const STORES = ['永康旗艦店', '信義店', '民生店'];
const METHODS = { dine: '內用', pickup: '外帶', ship: '宅配' };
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
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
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

// 健康檢查只顯示是否已設定，不公開試算表或任何訂單內容。
function doGet() {
  return json_({ ok: Boolean(PropertiesService.getScriptProperties().getProperty('ORDER_BOOK')) });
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

function recordOrder_(fields) {
  const settings = PropertiesService.getScriptProperties().getProperties();
  const sheet = SpreadsheetApp.openById(settings.ORDER_BOOK).getSheetByName('訂單');
  if (!sheet || String(sheet.getSheetId()) !== settings.ORDER_SHEET || !hasHeaders_(sheet)) {
    throw new Error('訂單分頁設定異常');
  }
  const last = sheet.getLastRow();
  const match = last > 1 && sheet.getRange(2, 2, last - 1, 1).createTextFinder(fields[0])
    .matchEntireCell(true).matchCase(true).useRegularExpression(false).findNext();
  if (match) {
    // 網路重試不新增第二筆。只核對訂單欄位，略過下單時間與門市更新的狀態。
    const saved = sheet.getRange(match.getRow(), 2, 1, fields.length).getValues()[0];
    if (!fields.every((value, i) => value === saved[i])) {
      return { ok: false, message: '訂單資料不一致，請先聯絡門市確認。' };
    }
  } else {
    const row = last + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowAfter(last);
    // 預先指定文字格式，避免電話中的 0 或國碼消失。
    sheet.getRange(row, 2, 1, 7).setNumberFormat('@');
    sheet.getRange(row, 1, 1, HEADERS.length).setValues([[new Date(), ...fields, '待確認']]);
    SpreadsheetApp.flush();
  }
  return { ok: true, orderId: fields[0], total: fields[fields.length - 1] };
}

function doPost(e) {
  const invalid = { ok: false, message: '請檢查聯絡資訊、取餐方式、品項與金額。' };
  const post = e && e.postData;
  if (!post || typeof post.contents !== 'string' || post.contents.length > 8192 ||
      e.contentLength > 8192 || !/^text\/plain(?:;|$)/i.test(post.type || '')) return json_(invalid);
  let fields;
  try {
    fields = validateOrder_(JSON.parse(post.contents));
  } catch (_) {
    return json_(invalid);
  }
  if (!fields) return json_(invalid);
  try {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return json_({ ok: false, message: '系統忙碌，請稍後重試。' });
    try {
      return json_(recordOrder_(fields));
    } finally {
      lock.releaseLock();
    }
  } catch (_) {
    // 錯誤細節可能包含試算表資訊，不回傳也不記錄請求內容。
    return json_({ ok: false, message: '暫時無法確認訂單，請稍後重試或聯絡門市。' });
  }
}
