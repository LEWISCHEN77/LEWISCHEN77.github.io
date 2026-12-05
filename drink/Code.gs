/**
 * ============================================================
 * 揪團訂飲料系統（老師 / 學生分流版）— Google Apps Script (GAS) 後端
 * ============================================================
 * 特色：
 * - 老師訂單與學生訂單完全分開紀錄於不同工作表（「老師訂單」與「學生訂單」）
 * - 老師菜單可自由客製容量、甜度、冰塊、加料與備註
 * - 學生只能從後台設定的「學生固定選項」點餐，後端強制驗證品項、價格、甜冰與杯數上限
 *
 * 部署步驟：
 * 1. 建立一個新的 Google 試算表 (Google Sheets)
 * 2. 點選上方選單「擴充功能」→「Apps Script」
 * 3. 將此檔案完整貼入編輯器中並儲存
 * 4. 點選右上角「部署」→「新增部署作業」
 *    - 類型選擇：「網頁應用程式」
 *    - 執行身分：「我 (您的帳號)」
 *    - 誰可以存取：「所有人」
 * 5. 點選「部署」並授權，複製「網頁應用程式網址 (.../exec)」貼入 admin.html 即可！
 */

const SPREADSHEET_ID = '';

const SHEET_NAMES = {
  SETTINGS: '系統設定',
  TEACHER_MENU: '老師品項',
  TOPPINGS: '加料選項',
  STUDENT_MENU: '學生固定選項',
  TEACHER_ORDERS: '老師訂單',
  STUDENT_ORDERS: '學生訂單',
};

const DEFAULT_SETTINGS = {
  groupTitle: '校園下午茶揪團訂飲料',
  storeName: '茶韻手作茶飲',
  storePhone: '02-2345-6789',
  deadline: '今日 14:30 收單',
  teacherAnnouncement: '老師您好！全菜單皆可自由客製甜度、冰塊與加料，送出後可於即時名單查看。',
  studentAnnouncement: '同學請注意：請先點選年級、班級與座號，再挑選老師指定的固定飲品送出喔！',
  teacherIsOpen: 'true',
  studentIsOpen: 'true',
  sweetnessOptions: '正常糖,少糖,半糖,微糖,二分糖,一分糖,無糖',
  iceOptions: '正常冰,少冰,微冰,去冰,完全去冰,常溫,溫,熱',
  // 學生點餐專屬規則
  studentMaxCups: '1',
  studentAllowCustomSugarIce: 'false',
  studentSweetnessOptions: '微糖,無糖',
  studentIceOptions: '微冰,去冰',
  studentAllowNote: 'false',
  studentClassList: '',
  adminPin: '1234',
};

const DEFAULT_TEACHER_MENU = [
  ['d01', '高山四季春青茶', '原茶系列', 35, 40, '南投名間高山春茶，清香回甘不苦澀', '推薦', 'both', 'custom', true, 1],
  ['d02', '熟成錫蘭紅茶', '原茶系列', 35, 40, '斯里蘭卡莊園紅茶，尾韻帶淡雅果香', '', 'both', 'custom', true, 2],
  ['d03', '炭焙鐵觀音', '原茶系列', 40, 45, '中重焙火韻味醇厚，茶香濃郁持久', '', 'both', 'custom', true, 3],
  ['d04', '琥珀珍珠鮮奶茶', '鮮奶拿鐵', 60, 70, '小農鮮乳搭配手炒黑糖慢熬波霸珍珠', '熱門', 'both', 'custom', true, 4],
  ['d05', '焙茶拿鐵', '鮮奶拿鐵', 65, 75, '日本靜岡深焙茶粉融合香醇鮮奶', '新品', 'both', 'custom', true, 5],
  ['d06', '觀音拿鐵', '鮮奶拿鐵', 55, 65, '炭焙茶韻與絲滑鮮乳的經典平衡', '', 'both', 'custom', true, 6],
  ['d07', '鮮榨柳橙綠茶', '水果特調', 60, 70, '每日現榨台灣柳丁汁，酸甜清爽解膩', '熱門', 'ice_only', 'custom', true, 7],
  ['d08', '翡翠檸檬青', '水果特調', 55, 65, '屏東九如新鮮檸檬搭清香青茶', '', 'ice_only', 'custom', true, 8],
  ['d09', '黑糖薑母鮮奶', '暖心特調', 65, '', '老薑慢熬黑糖漿，微辣暖胃（僅中杯熱飲）', '', 'hot_only', 'fixed', true, 9],
];

const DEFAULT_TOPPINGS = [
  ['t01', '黑糖波霸珍珠', 10, true],
  ['t02', '手工白玉珍珠', 10, true],
  ['t03', 'Q彈椰果', 10, true],
  ['t04', '嫩仙草凍', 10, true],
  ['t05', '統一布丁', 15, true],
  ['t06', '海鹽芝士奶蓋', 20, true],
];

// 學生只能從這裡設定的固定選項點餐
const DEFAULT_STUDENT_MENU = [
  ['s01', '古早味冬瓜茶', 'M', 30, '微糖', '去冰', '無咖啡因，清爽甘甜', true, 1],
  ['s02', '養樂多綠茶', 'M', 45, '微糖', '去冰', '酸甜乳酸多多搭配清香綠茶', true, 2],
  ['s03', '熟成錫蘭紅茶', 'M', 35, '半糖', '去冰', '經典原茶微甜不苦澀', true, 3],
  ['s04', '鮮奶茶', 'M', 50, '微糖', '去冰', '香醇鮮奶調和紅茶', true, 4],
  ['s05', '蜂蜜檸檬', 'M', 45, '微糖', '去冰', '無咖啡因，天然蜂蜜加新鮮檸檬', true, 5],
];

// ============================================================
// HTTP 進入點 (GET / POST)
// ============================================================

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = params.action || 'getTeacherData';

    if (action === 'ping') {
      const ss = getSpreadsheet_();
      ensureSheetsInitialized_(ss);
      return jsonResponse_({
        ok: true,
        message: 'GAS 連線成功',
        spreadsheetName: ss.getName(),
        timestamp: new Date().toISOString(),
      });
    }

    if (action === 'getTeacherData' || action === 'getPublicData') {
      const data = readRolePublicData_('teacher');
      return jsonResponse_({ ok: true, data: data });
    }

    if (action === 'getStudentData') {
      const data = readRolePublicData_('student');
      return jsonResponse_({ ok: true, data: data });
    }

    if (action === 'getPortalData') {
      const ss = getSpreadsheet_();
      ensureSheetsInitialized_(ss);
      const settings = readSettingsObj_(ss, false);
      return jsonResponse_({
        ok: true,
        data: {
          groupTitle: settings.groupTitle,
          storeName: settings.storeName,
          deadline: settings.deadline,
          teacherIsOpen: settings.teacherIsOpen,
          studentIsOpen: settings.studentIsOpen,
        },
      });
    }

    if (action === 'getAdminData') {
      const pin = String(params.pin || '');
      verifyPinOrThrow_(pin);
      const data = readAdminData_();
      return jsonResponse_({ ok: true, data: data });
    }

    return jsonResponse_({ ok: false, error: '未知的操作類型：' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return jsonResponse_({ ok: false, error: '系統忙碌中，請稍後再試一次。' });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: '缺少請求內容' });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;

    if (action === 'submitTeacherOrder' || action === 'submitOrder') {
      const saved = handleSubmitTeacherOrder_(payload);
      return jsonResponse_({ ok: true, orders: saved });
    }

    if (action === 'submitStudentOrder') {
      const saved = handleSubmitStudentOrder_(payload);
      return jsonResponse_({ ok: true, orders: saved });
    }

    if (action === 'verifyPin') {
      verifyPinOrThrow_(String(payload.pin || ''));
      return jsonResponse_({ ok: true });
    }

    // 以下為後台管理操作，皆須驗證 PIN
    verifyPinOrThrow_(String(payload.pin || ''));

    if (action === 'saveTeacherMenu' || action === 'saveMenu') {
      handleSaveTeacherMenu_(payload.menu || []);
      return jsonResponse_({ ok: true, data: readAdminData_() });
    }

    if (action === 'saveStudentMenu') {
      handleSaveStudentMenu_(payload.studentMenu || []);
      return jsonResponse_({ ok: true, data: readAdminData_() });
    }

    if (action === 'saveToppings') {
      handleSaveToppings_(payload.toppings || []);
      return jsonResponse_({ ok: true, data: readAdminData_() });
    }

    if (action === 'saveSettings') {
      handleSaveSettings_(payload.settings || {});
      return jsonResponse_({ ok: true, data: readAdminData_() });
    }

    if (action === 'toggleOpen') {
      const role = payload.role === 'student' ? 'student' : 'teacher';
      const patch = role === 'student'
        ? { studentIsOpen: Boolean(payload.isOpen) }
        : { teacherIsOpen: Boolean(payload.isOpen) };
      handleSaveSettings_(patch);
      return jsonResponse_({ ok: true, data: readAdminData_() });
    }

    if (action === 'togglePaid') {
      const role = payload.role === 'student' ? 'student' : 'teacher';
      const ids = payload.orderIds || (payload.orderId ? [payload.orderId] : []);
      handleTogglePaid_(role, ids, Boolean(payload.paid));
      return jsonResponse_({ ok: true, data: readAdminData_() });
    }

    if (action === 'deleteOrder') {
      const role = payload.role === 'student' ? 'student' : 'teacher';
      handleDeleteOrder_(role, String(payload.orderId || ''));
      return jsonResponse_({ ok: true, data: readAdminData_() });
    }

    if (action === 'clearOrders') {
      const role = payload.role === 'student' ? 'student' : (payload.role === 'all' ? 'all' : 'teacher');
      const archiveNames = handleClearOrders_(role, Boolean(payload.archive));
      return jsonResponse_({ ok: true, archiveNames: archiveNames, data: readAdminData_() });
    }

    return jsonResponse_({ ok: false, error: '未知的操作類型：' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// 試算表初始化與讀取
// ============================================================

function getSpreadsheet_() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('找不到綁定的 Google 試算表，請從試算表建立 Apps Script 或填入 SPREADSHEET_ID。');
  }
  return active;
}

function initHeader_(sheet, rows, bgHex) {
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground(bgHex || '#f3ece4');
  sheet.setFrozenRows(1);
}

function ensureSheetsInitialized_(ss) {
  // 1. 系統設定
  if (!ss.getSheetByName(SHEET_NAMES.SETTINGS)) {
    const s = ss.insertSheet(SHEET_NAMES.SETTINGS);
    const rows = [['key', 'value']];
    Object.keys(DEFAULT_SETTINGS).forEach(function (k) { rows.push([k, DEFAULT_SETTINGS[k]]); });
    initHeader_(s, rows, '#f3ece4');
  }

  // 2. 老師品項
  if (!ss.getSheetByName(SHEET_NAMES.TEACHER_MENU)) {
    const s = ss.insertSheet(SHEET_NAMES.TEACHER_MENU);
    const header = [['id', 'name', 'category', 'priceM', 'priceL', 'description', 'tag', 'tempLimit', 'sugarLimit', 'available', 'sortOrder']];
    initHeader_(s, header.concat(DEFAULT_TEACHER_MENU), '#f9ebe4');
  }

  // 3. 加料選項
  if (!ss.getSheetByName(SHEET_NAMES.TOPPINGS)) {
    const s = ss.insertSheet(SHEET_NAMES.TOPPINGS);
    const header = [['id', 'name', 'price', 'available']];
    initHeader_(s, header.concat(DEFAULT_TOPPINGS), '#f9ebe4');
  }

  // 4. 學生固定選項
  if (!ss.getSheetByName(SHEET_NAMES.STUDENT_MENU)) {
    const s = ss.insertSheet(SHEET_NAMES.STUDENT_MENU);
    const header = [['id', 'name', 'size', 'price', 'fixedSugar', 'fixedIce', 'description', 'available', 'sortOrder']];
    initHeader_(s, header.concat(DEFAULT_STUDENT_MENU), '#e6f1eb');
  }

  // 5. 老師訂單
  if (!ss.getSheetByName(SHEET_NAMES.TEACHER_ORDERS)) {
    const s = ss.insertSheet(SHEET_NAMES.TEACHER_ORDERS);
    const header = [[
      'id', 'timestamp', 'orderer', 'department', 'drinkId', 'drinkName',
      'size', 'sugar', 'ice', 'toppingsJson', 'toppingsText',
      'qty', 'unitPrice', 'subtotal', 'note', 'paid'
    ]];
    initHeader_(s, header, '#f9ebe4');
  }

  // 6. 學生訂單
  if (!ss.getSheetByName(SHEET_NAMES.STUDENT_ORDERS)) {
    const s = ss.insertSheet(SHEET_NAMES.STUDENT_ORDERS);
    const header = [[
      'id', 'timestamp', 'className', 'seatNo', 'orderer', 'optionId',
      'drinkName', 'size', 'sugar', 'ice', 'qty', 'unitPrice', 'subtotal', 'note', 'paid'
    ]];
    initHeader_(s, header, '#e6f1eb');
  }
}

function readSettingsMap_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  const values = sheet.getDataRange().getValues();
  const map = Object.assign({}, DEFAULT_SETTINGS);
  for (let i = 1; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    if (key) {
      map[key] = values[i][1] === undefined || values[i][1] === null ? '' : String(values[i][1]);
    }
  }
  return map;
}

function readSettingsObj_(ss, includeSecrets) {
  const m = readSettingsMap_(ss);
  const obj = {
    groupTitle: m.groupTitle || '',
    storeName: m.storeName || '',
    storePhone: m.storePhone || '',
    deadline: m.deadline || '',
    teacherAnnouncement: m.teacherAnnouncement || '',
    studentAnnouncement: m.studentAnnouncement || '',
    teacherIsOpen: toBool_(m.teacherIsOpen, true),
    studentIsOpen: toBool_(m.studentIsOpen, true),
    sweetnessOptions: splitCsv_(m.sweetnessOptions),
    iceOptions: splitCsv_(m.iceOptions),
    studentMaxCups: Math.max(0, Number(m.studentMaxCups || 1)),
    studentAllowCustomSugarIce: toBool_(m.studentAllowCustomSugarIce, false),
    studentSweetnessOptions: splitCsv_(m.studentSweetnessOptions),
    studentIceOptions: splitCsv_(m.studentIceOptions),
    studentAllowNote: toBool_(m.studentAllowNote, false),
    studentClassList: splitCsv_(m.studentClassList),
  };
  if (includeSecrets) {
    obj.adminPin = m.adminPin || '';
  }
  return obj;
}

function verifyPinOrThrow_(inputPin) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const settings = readSettingsMap_(ss);
  const actualPin = String(settings.adminPin || '').trim();
  if (actualPin !== '' && String(inputPin || '').trim() !== actualPin) {
    throw new Error('管理密碼錯誤，請重新輸入。');
  }
}

function readTeacherMenu_(ss) {
  const values = ss.getSheetByName(SHEET_NAMES.TEACHER_MENU).getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[1]) continue;
    list.push({
      id: String(r[0] || ('d' + i)),
      name: String(r[1]),
      category: String(r[2] || '精選飲品'),
      priceM: r[3] === '' || r[3] === null ? null : Number(r[3]),
      priceL: r[4] === '' || r[4] === null ? null : Number(r[4]),
      description: String(r[5] || ''),
      tag: String(r[6] || ''),
      tempLimit: String(r[7] || 'both'),
      sugarLimit: String(r[8] || 'custom'),
      available: toBool_(r[9], true),
      sortOrder: Number(r[10] || i),
    });
  }
  list.sort(function (a, b) { return a.sortOrder - b.sortOrder; });
  return list;
}

function readToppings_(ss) {
  const values = ss.getSheetByName(SHEET_NAMES.TOPPINGS).getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[1]) continue;
    list.push({
      id: String(r[0] || ('t' + i)),
      name: String(r[1]),
      price: Number(r[2] || 0),
      available: toBool_(r[3], true),
    });
  }
  return list;
}

function readStudentMenu_(ss) {
  const values = ss.getSheetByName(SHEET_NAMES.STUDENT_MENU).getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[1]) continue;
    list.push({
      id: String(r[0] || ('s' + i)),
      name: String(r[1]),
      size: String(r[2] || 'M'),
      price: Number(r[3] || 0),
      fixedSugar: String(r[4] || '微糖'),
      fixedIce: String(r[5] || '去冰'),
      description: String(r[6] || ''),
      available: toBool_(r[7], true),
      sortOrder: Number(r[8] || i),
    });
  }
  list.sort(function (a, b) { return a.sortOrder - b.sortOrder; });
  return list;
}

function readTeacherOrders_(ss) {
  const values = ss.getSheetByName(SHEET_NAMES.TEACHER_ORDERS).getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0] && !r[2]) continue;
    let toppings = [];
    try { toppings = r[9] ? JSON.parse(String(r[9])) : []; } catch (e) { toppings = []; }
    list.push({
      id: String(r[0]),
      role: 'teacher',
      timestamp: r[1] instanceof Date ? r[1].toISOString() : String(r[1] || ''),
      orderer: String(r[2] || ''),
      department: String(r[3] || ''),
      drinkId: String(r[4] || ''),
      drinkName: String(r[5] || ''),
      size: String(r[6] || ''),
      sugar: String(r[7] || ''),
      ice: String(r[8] || ''),
      toppings: toppings,
      toppingsText: String(r[10] || ''),
      qty: Number(r[11] || 1),
      unitPrice: Number(r[12] || 0),
      subtotal: Number(r[13] || 0),
      note: String(r[14] || ''),
      paid: toBool_(r[15], false),
    });
  }
  return list;
}

function readStudentOrders_(ss) {
  const values = ss.getSheetByName(SHEET_NAMES.STUDENT_ORDERS).getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0] && !r[4]) continue;
    list.push({
      id: String(r[0]),
      role: 'student',
      timestamp: r[1] instanceof Date ? r[1].toISOString() : String(r[1] || ''),
      className: String(r[2] || ''),
      seatNo: String(r[3] || ''),
      orderer: String(r[4] || ''),
      optionId: String(r[5] || ''),
      drinkName: String(r[6] || ''),
      size: String(r[7] || ''),
      sugar: String(r[8] || ''),
      ice: String(r[9] || ''),
      toppings: [],
      toppingsText: '',
      qty: Number(r[10] || 1),
      unitPrice: Number(r[11] || 0),
      subtotal: Number(r[12] || 0),
      note: String(r[13] || ''),
      paid: toBool_(r[14], false),
    });
  }
  return list;
}

function readRolePublicData_(role) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const settings = readSettingsObj_(ss, false);

  if (role === 'student') {
    return {
      role: 'student',
      settings: settings,
      studentMenu: readStudentMenu_(ss),
      orders: readStudentOrders_(ss),
      updatedAt: new Date().toISOString(),
    };
  }

  return {
    role: 'teacher',
    settings: settings,
    menu: readTeacherMenu_(ss),
    toppings: readToppings_(ss),
    orders: readTeacherOrders_(ss),
    updatedAt: new Date().toISOString(),
  };
}

function readAdminData_() {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  return {
    settings: readSettingsObj_(ss, true),
    teacherMenu: readTeacherMenu_(ss),
    toppings: readToppings_(ss),
    studentMenu: readStudentMenu_(ss),
    teacherOrders: readTeacherOrders_(ss),
    studentOrders: readStudentOrders_(ss),
    updatedAt: new Date().toISOString(),
  };
}

// ============================================================
// 訂單寫入（老師 / 學生完全分離 + 學生端嚴格驗證）
// ============================================================

function handleSubmitTeacherOrder_(payload) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const settings = readSettingsObj_(ss, false);
  if (!settings.teacherIsOpen) {
    throw new Error('老師點餐目前已經收單，無法新增訂單。');
  }

  const orderer = String(payload.orderer || '').trim();
  const department = String(payload.department || '').trim();
  const items = payload.items || [];
  if (!orderer) throw new Error('請填寫老師姓名');
  if (!Array.isArray(items) || items.length === 0) throw new Error('購物車內沒有飲料品項');

  const sheet = ss.getSheetByName(SHEET_NAMES.TEACHER_ORDERS);
  const nowIso = new Date().toISOString();
  const newRows = [];
  const saved = [];

  items.forEach(function (item, idx) {
    const id = 'tord_' + Date.now() + '_' + idx + '_' + Math.floor(Math.random() * 1000);
    const toppings = Array.isArray(item.toppings) ? item.toppings : [];
    const toppingsText = toppings.map(function (t) { return t.name; }).join('、');
    const qty = Math.max(1, Number(item.qty || 1));
    const unitPrice = Math.max(0, Number(item.unitPrice || 0));
    const subtotal = unitPrice * qty;

    const rec = {
      id: id,
      role: 'teacher',
      timestamp: nowIso,
      orderer: orderer,
      department: department,
      drinkId: String(item.drinkId || ''),
      drinkName: String(item.drinkName || ''),
      size: String(item.size || ''),
      sugar: String(item.sugar || ''),
      ice: String(item.ice || ''),
      toppings: toppings,
      toppingsText: toppingsText,
      qty: qty,
      unitPrice: unitPrice,
      subtotal: subtotal,
      note: String(item.note || '').trim(),
      paid: false,
    };
    saved.push(rec);
    newRows.push([
      rec.id, rec.timestamp, rec.orderer, rec.department, rec.drinkId, rec.drinkName,
      rec.size, rec.sugar, rec.ice, JSON.stringify(rec.toppings), rec.toppingsText,
      rec.qty, rec.unitPrice, rec.subtotal, rec.note, rec.paid,
    ]);
  });

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
  return saved;
}

function handleSubmitStudentOrder_(payload) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const settings = readSettingsObj_(ss, false);
  if (!settings.studentIsOpen) {
    throw new Error('學生點餐目前已經收單，無法送出喔！');
  }

  const className = String(payload.className || '').trim();
  const seatNo = String(payload.seatNo || '').trim();
  const rawOrderer = String(payload.orderer || '').trim();
  const orderer = rawOrderer || (className + (seatNo ? ' ' + seatNo + '號' : ''));
  const items = payload.items || [];

  if (!className) throw new Error('請點選年級與班級');
  if (!seatNo) throw new Error('請點選座號');
  if (!Array.isArray(items) || items.length === 0) throw new Error('請先選擇想喝的飲料');

  // 後端強制驗證學生固定品項與規則
  const allowedOptions = readStudentMenu_(ss).filter(function (o) { return o.available !== false; });
  const optionMap = {};
  allowedOptions.forEach(function (o) { optionMap[o.id] = o; });

  const totalCups = items.reduce(function (s, i) { return s + Math.max(1, Number(i.qty || 1)); }, 0);
  if (settings.studentMaxCups > 0 && totalCups > settings.studentMaxCups) {
    throw new Error('每位同學限點 ' + settings.studentMaxCups + ' 杯喔！');
  }

  const sheet = ss.getSheetByName(SHEET_NAMES.STUDENT_ORDERS);
  const nowIso = new Date().toISOString();
  const newRows = [];
  const saved = [];

  items.forEach(function (item, idx) {
    const opt = optionMap[String(item.optionId || '')];
    if (!opt) {
      throw new Error('所選品項不在老師開放的學生固定選項內，請重新整理頁面。');
    }

    let finalSugar = opt.fixedSugar;
    let finalIce = opt.fixedIce;

    if (settings.studentAllowCustomSugarIce) {
      const reqSugar = String(item.sugar || '').trim();
      const reqIce = String(item.ice || '').trim();
      if (settings.studentSweetnessOptions.indexOf(reqSugar) !== -1) finalSugar = reqSugar;
      if (settings.studentIceOptions.indexOf(reqIce) !== -1) finalIce = reqIce;
    }

    const qty = Math.max(1, Number(item.qty || 1));
    const unitPrice = Number(opt.price || 0);
    const subtotal = unitPrice * qty;
    const finalNote = settings.studentAllowNote ? String(item.note || '').trim().slice(0, 60) : '';

    const rec = {
      id: 'sord_' + Date.now() + '_' + idx + '_' + Math.floor(Math.random() * 1000),
      role: 'student',
      timestamp: nowIso,
      className: className,
      seatNo: seatNo,
      orderer: orderer,
      optionId: opt.id,
      drinkName: opt.name,
      size: opt.size,
      sugar: finalSugar,
      ice: finalIce,
      toppings: [],
      toppingsText: '',
      qty: qty,
      unitPrice: unitPrice,
      subtotal: subtotal,
      note: finalNote,
      paid: false,
    };

    saved.push(rec);
    newRows.push([
      rec.id, rec.timestamp, rec.className, rec.seatNo, rec.orderer, rec.optionId,
      rec.drinkName, rec.size, rec.sugar, rec.ice, rec.qty, rec.unitPrice, rec.subtotal, rec.note, rec.paid,
    ]);
  });

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
  return saved;
}

// ============================================================
// 後台資料寫入處理
// ============================================================

function handleSaveTeacherMenu_(menuList) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const sheet = ss.getSheetByName(SHEET_NAMES.TEACHER_MENU);
  const header = [['id', 'name', 'category', 'priceM', 'priceL', 'description', 'tag', 'tempLimit', 'sugarLimit', 'available', 'sortOrder']];
  const rows = header.concat(menuList.map(function (item, idx) {
    return [
      String(item.id || ('d_' + Date.now() + '_' + idx)),
      String(item.name || '').trim(),
      String(item.category || '精選飲品').trim(),
      item.priceM === null || item.priceM === '' || item.priceM === undefined ? '' : Number(item.priceM),
      item.priceL === null || item.priceL === '' || item.priceL === undefined ? '' : Number(item.priceL),
      String(item.description || '').trim(),
      String(item.tag || '').trim(),
      String(item.tempLimit || 'both'),
      String(item.sugarLimit || 'custom'),
      item.available !== false,
      idx + 1,
    ];
  }));
  sheet.clearContents();
  initHeader_(sheet, rows, '#f9ebe4');
}

function handleSaveStudentMenu_(list) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const sheet = ss.getSheetByName(SHEET_NAMES.STUDENT_MENU);
  const header = [['id', 'name', 'size', 'price', 'fixedSugar', 'fixedIce', 'description', 'available', 'sortOrder']];
  const rows = header.concat(list.map(function (item, idx) {
    return [
      String(item.id || ('s_' + Date.now() + '_' + idx)),
      String(item.name || '').trim(),
      String(item.size || 'M').trim(),
      Number(item.price || 0),
      String(item.fixedSugar || '微糖').trim(),
      String(item.fixedIce || '去冰').trim(),
      String(item.description || '').trim(),
      item.available !== false,
      idx + 1,
    ];
  }));
  sheet.clearContents();
  initHeader_(sheet, rows, '#e6f1eb');
}

function handleSaveToppings_(toppingsList) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const sheet = ss.getSheetByName(SHEET_NAMES.TOPPINGS);
  const header = [['id', 'name', 'price', 'available']];
  const rows = header.concat(toppingsList.map(function (item, idx) {
    return [
      String(item.id || ('t_' + Date.now() + '_' + idx)),
      String(item.name || '').trim(),
      Number(item.price || 0),
      item.available !== false,
    ];
  }));
  sheet.clearContents();
  initHeader_(sheet, rows, '#f9ebe4');
}

function handleSaveSettings_(newSettings) {
  const ss = getSpreadsheet_();
  ensureSheetsInitialized_(ss);
  const current = readSettingsMap_(ss);

  function pickStr(key) {
    if (newSettings[key] === undefined) return current[key];
    if (Array.isArray(newSettings[key])) return newSettings[key].join(',');
    return String(newSettings[key]);
  }

  function pickBoolStr(key) {
    if (newSettings[key] === undefined) return current[key];
    return String(Boolean(newSettings[key]));
  }

  const merged = {
    groupTitle: pickStr('groupTitle'),
    storeName: pickStr('storeName'),
    storePhone: pickStr('storePhone'),
    deadline: pickStr('deadline'),
    teacherAnnouncement: pickStr('teacherAnnouncement'),
    studentAnnouncement: pickStr('studentAnnouncement'),
    teacherIsOpen: pickBoolStr('teacherIsOpen'),
    studentIsOpen: pickBoolStr('studentIsOpen'),
    sweetnessOptions: pickStr('sweetnessOptions'),
    iceOptions: pickStr('iceOptions'),
    studentMaxCups: newSettings.studentMaxCups !== undefined ? String(Math.max(0, Number(newSettings.studentMaxCups))) : current.studentMaxCups,
    studentAllowCustomSugarIce: pickBoolStr('studentAllowCustomSugarIce'),
    studentSweetnessOptions: pickStr('studentSweetnessOptions'),
    studentIceOptions: pickStr('studentIceOptions'),
    studentAllowNote: pickBoolStr('studentAllowNote'),
    studentClassList: pickStr('studentClassList'),
    adminPin: newSettings.adminPin !== undefined && String(newSettings.adminPin).trim() !== ''
      ? String(newSettings.adminPin).trim()
      : current.adminPin,
  };

  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  const rows = [['key', 'value']];
  Object.keys(merged).forEach(function (k) { rows.push([k, merged[k]]); });
  sheet.clearContents();
  initHeader_(sheet, rows, '#f3ece4');
}

function handleTogglePaid_(role, orderIds, paid) {
  const ss = getSpreadsheet_();
  const sheetName = role === 'student' ? SHEET_NAMES.STUDENT_ORDERS : SHEET_NAMES.TEACHER_ORDERS;
  const paidCol = role === 'student' ? 15 : 16;
  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  const targetSet = {};
  orderIds.forEach(function (id) { targetSet[String(id)] = true; });

  for (let i = 1; i < values.length; i++) {
    if (targetSet[String(values[i][0])]) {
      sheet.getRange(i + 1, paidCol).setValue(Boolean(paid));
    }
  }
}

function handleDeleteOrder_(role, orderId) {
  const ss = getSpreadsheet_();
  const sheetName = role === 'student' ? SHEET_NAMES.STUDENT_ORDERS : SHEET_NAMES.TEACHER_ORDERS;
  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(orderId)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
}

function handleClearOrders_(role, shouldArchive) {
  const ss = getSpreadsheet_();
  const targets = role === 'all'
    ? [{ name: SHEET_NAMES.TEACHER_ORDERS, prefix: '歷史老師訂單_' }, { name: SHEET_NAMES.STUDENT_ORDERS, prefix: '歷史學生訂單_' }]
    : (role === 'student'
      ? [{ name: SHEET_NAMES.STUDENT_ORDERS, prefix: '歷史學生訂單_' }]
      : [{ name: SHEET_NAMES.TEACHER_ORDERS, prefix: '歷史老師訂單_' }]);

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyyMMdd_HHmm');
  const archives = [];

  targets.forEach(function (t) {
    const sheet = ss.getSheetByName(t.name);
    const lastRow = sheet.getLastRow();
    if (shouldArchive && lastRow > 1) {
      const archiveName = t.prefix + stamp;
      const copy = sheet.copyTo(ss);
      copy.setName(archiveName);
      archives.push(archiveName);
    }
    if (lastRow > 1) {
      sheet.deleteRows(2, lastRow - 1);
    }
  });

  return archives;
}

// ============================================================
// 工具函式
// ============================================================

function splitCsv_(str) {
  return String(str || '')
    .split(/[,，、]/)
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s.length > 0; });
}

function toBool_(val, fallback) {
  if (val === true || val === false) return val;
  if (val === '' || val === null || val === undefined) return fallback;
  const s = String(val).toLowerCase().trim();
  if (s === 'true' || s === '1' || s === 'yes') return true;
  if (s === 'false' || s === '0' || s === 'no') return false;
  return fallback;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
