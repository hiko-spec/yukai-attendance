const SPREADSHEET_ID =
  '1r3urr0Rb3GXv0KXxxFyVV39cfoFe2las8o7QVRFsBJY';

const LINE_CHANNEL_ID = '2012178266';
const TIMEZONE = 'Asia/Taipei';

const STORE_LAT = 25.04122156674944;
const STORE_LNG = 121.57751510909493;
const MAX_DISTANCE_METERS = 100;
const MAX_ACCURACY_METERS = 100;

const TABLES = [
  {name: '加班申請', headers: [
    '申請ID', '申請時間', 'LINE使用者ID', '員工姓名', '加班類型',
    '加班時段', '休息分鐘', '申請加班分鐘', '申請原因', '審核狀態',
    '審核人LINE使用者ID', '審核人姓名', '審核時間', '審核備註', '時段資料JSON'
  ]},
  {name: '補打卡申請', headers: [
    '申請ID', '申請時間', 'LINE使用者ID', '員工姓名',
    '補打卡日期時間', '打卡類型', '申請原因', '審核狀態',
    '審核人LINE使用者ID', '審核人姓名', '審核時間', '審核備註', '補登紀錄ID'
  ]},
  {
    name: '員工名單',
    headers: [
      'LINE使用者ID', '員工姓名', '啟用狀態', '角色'
    ]
  },
  {
    name: '打卡紀錄',
    headers: [
      '紀錄ID', '打卡時間', 'LINE使用者ID',
      '員工姓名', '打卡類型', '緯度', '經度',
      '定位誤差公尺', '距離店舖公尺', '紀錄來源', '補打卡申請ID'
    ]
  },
  {
    name: '管理操作紀錄',
    headers: [
      '操作時間', '管理員LINE使用者ID', '管理員姓名',
      '操作', '對象LINE使用者ID', '原狀態', '新狀態'
    ]
  }
];

function doGet() {
  return json_({
    ok: true,
    message: '定位打卡、補打卡與加班審核後端已啟用',
    version: '1.6-draft'
  });
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw || raw.length > 60000) {
      throw new Error('請求內容不正確。');
    }

    const input = JSON.parse(raw);
    const actions = [
      'me', 'punch', 'adminEmployees',
      'adminSetStatus', 'adminRecords', 'submitCorrection',
      'myCorrections', 'adminCorrections', 'adminReviewCorrection',
      'submitOvertime', 'myOvertimes', 'adminOvertimes', 'adminReviewOvertime',
      'compMy','compAdmin','compCredit','compLeave','compReview','compCancel','compSettle',
      'wfView','wfAdmin','wfImport','wfRosterSave','wfRosterPublish','wfCalculate','wfPayrollSave','wfPayrollPublish'
    ];

    if (!actions.includes(input.action)) {
      throw new Error('不支援的操作。');
    }

    const identity = verifyLine_(input.idToken);
    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
      throw new Error('系統忙碌，請稍後重試。');
    }

    try {
      return json_(dispatch_(input, identity));
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return json_({
      ok: false,
      message: error.message || '處理失敗，請稍後再試。'
    });
  }
}

function verifyLine_(idToken) {
  if (typeof idToken !== 'string' || !idToken) {
    throw new Error('登入已失效，請關閉後重新登入。');
  }

  const response = UrlFetchApp.fetch(
    'https://api.line.me/oauth2/v2.1/verify',
    {
      method: 'post',
      payload: {
        id_token: idToken,
        client_id: LINE_CHANNEL_ID
      },
      muteHttpExceptions: true
    }
  );

  if (response.getResponseCode() !== 200) {
    throw new Error('LINE 身分驗證失敗，請重新登入。');
  }

  const identity = JSON.parse(response.getContentText());
  if (!identity.sub) {
    throw new Error('無法確認 LINE 使用者。');
  }
  return identity;
}

function dispatch_(input, identity) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const employees = requireSheet_(ss, '員工名單');
  const records = requireSheet_(ss, '打卡紀錄');
  const rows = employees.getDataRange().getValues();

  const matches = [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === identity.sub) {
      matches.push({ row: i + 1, values: rows[i] });
    }
  }

  if (matches.length > 1) {
    throw new Error('員工名單有重複帳號，請確認。');
  }

  if (matches.length === 0) {
    if (input.action !== 'me') {
      throw new Error('帳號尚未登記，請重新開啟打卡頁面。');
    }

    employees.appendRow([
      identity.sub,
      safeText_(identity.name || '請填寫員工姓名'),
      '待審核',
      '員工'
    ]);
    SpreadsheetApp.flush();

    return {
      ok: true,
      enabled: false,
      isAdmin: false,
      message: '帳號已登記，請通知管理員確認姓名並開通。'
    };
  }

  const member = matches[0];
  const values = member.values;
  const enabled = String(values[2]).trim() === '啟用';
  const name = String(values[1]).trim();
  const isAdmin =
    enabled && String(values[3]).trim() === '管理員';

  if (!enabled) {
    return {
      ok: input.action === 'me',
      enabled: false,
      isAdmin: false,
      message: '帳號尚未啟用，請聯絡管理員。'
    };
  }

  if (!name) {
    throw new Error('員工姓名尚未設定。');
  }

  if (input.action === 'me') {
    return {
      ok: true,
      enabled: true,
      isAdmin: isAdmin,
      name: name,
      userId: identity.sub,
      today: Utilities.formatDate(
        new Date(), TIMEZONE, 'yyyy-MM-dd'
      ),
      message: '帳號已啟用，請在店舖附近定位打卡。',
      locationRequired: true,
      correctionEnabled: true,
      overtimeEnabled: true,
      compEnabled: !!ss.getSheetByName('補休事件')
    };
  }

  if (input.action.indexOf('wf') === 0) return wfDispatch_(input, identity.sub, name, isAdmin, ss);

  if (input.action.indexOf('comp') === 0) return compDispatch_(input, identity.sub, name, isAdmin, ss);

  if (input.action === 'punch') {
    return punch_(input, identity.sub, name, records);
  }

  if (input.action === 'submitOvertime') {
    return submitOvertime_(input, identity.sub, name, ss);
  }
  if (input.action === 'myOvertimes') {
    return listOvertimes_(ss, identity.sub);
  }

  if (input.action === 'submitCorrection') {
    return submitCorrection_(input, identity.sub, name, ss);
  }
  if (input.action === 'myCorrections') {
    return listCorrections_(ss, identity.sub);
  }

  // 所有管理操作都必須通過後端權限檢查。
  if (!isAdmin) {
    throw new Error('你沒有管理員權限。');
  }

  if (input.action === 'adminOvertimes') {
    return listOvertimes_(ss, null);
  }
  if (input.action === 'adminReviewOvertime') {
    return reviewOvertime_(input, identity.sub, name, ss);
  }

  if (input.action === 'adminCorrections') {
    return listCorrections_(ss, null);
  }
  if (input.action === 'adminReviewCorrection') {
    return reviewCorrection_(input, identity.sub, name, ss);
  }

  if (input.action === 'adminEmployees') {
    const list = rows.slice(1)
      .filter(function (r) { return String(r[0]).trim(); })
      .map(function (r) {
        return {
          userId: String(r[0]),
          name: String(r[1]),
          status: String(r[2]),
          role: String(r[3])
        };
      });

    return {
      ok: true,
      employees: list
    };
  }

  if (input.action === 'adminSetStatus') {
    return setStatus_(
      input, identity.sub, name, employees, rows, ss
    );
  }

  if (input.action === 'adminRecords') {
    return readRecords_(input, records);
  }

  throw new Error('不支援的操作。');
}

function setStatus_(input, actorId, actorName, sheet, rows, ss) {
  const targetId = input.userId;
  const nextStatus = input.status;

  if (typeof targetId !== 'string' || !targetId) {
    throw new Error('請選擇員工。');
  }

  if (!['啟用', '停用'].includes(nextStatus)) {
    throw new Error('狀態不正確。');
  }

  if (targetId === actorId) {
    throw new Error('不能在管理畫面修改自己的啟用狀態。');
  }

  const matches = [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === targetId) {
      matches.push(i);
    }
  }

  if (matches.length !== 1) {
    throw new Error('找不到唯一的員工帳號，請確認員工名單。');
  }

  const index = matches[0];
  const target = rows[index];
  const currentStatus = String(target[2]).trim();

  // 此版本的管理畫面不修改其他管理員。
  if (String(target[3]).trim() === '管理員') {
    throw new Error('管理員帳號請由試算表直接管理。');
  }

  if (!String(target[1]).trim()) {
    throw new Error('請先在試算表填寫員工姓名。');
  }

  if (currentStatus === nextStatus) {
    return {
      ok: true,
      message: '此員工已是「' + nextStatus + '」。'
    };
  }

  const audit = requireSheet_(ss, '管理操作紀錄');

  sheet.getRange(index + 1, 3).setValue(nextStatus);
  SpreadsheetApp.flush();

  audit.appendRow([
    new Date(),
    actorId,
    safeText_(actorName),
    '變更員工狀態',
    targetId,
    safeText_(currentStatus),
    nextStatus
  ]);
  SpreadsheetApp.flush();

  return {
    ok: true,
    message: '已將 ' + String(target[1]) +
      ' 設為「' + nextStatus + '」。'
  };
}

function readRecords_(input, sheet) {
  const date = input.date;
  if (typeof date !== 'string' ||
      !/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    throw new Error('請選擇查詢日期。');
  }

  const parsed = new Date(date + 'T00:00:00+08:00');
  if (!Number.isFinite(parsed.getTime()) ||
      Utilities.formatDate(parsed, TIMEZONE, 'yyyy-MM-dd') !== date) {
    throw new Error('日期不正確。');
  }

  if (input.userId != null && typeof input.userId !== 'string') {
    throw new Error('員工條件不正確。');
  }

  const result = [];
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[1]) continue;

    const time = new Date(r[1]);
    if (!Number.isFinite(time.getTime())) continue;

    if (Utilities.formatDate(time, TIMEZONE, 'yyyy-MM-dd') !== date) {
      continue;
    }

    if (input.userId && String(r[2]) !== input.userId) {
      continue;
    }

    result.push({
      id: String(r[0]),
      userId: String(r[2]),
      name: String(r[3]),
      type: String(r[4]),
      time: Utilities.formatDate(
        time, TIMEZONE, 'yyyy/MM/dd HH:mm:ss'
      ),
      timestamp: time.getTime(),
      accuracy: typeof r[7] === 'number' ? r[7] : null,
      distance: typeof r[8] === 'number' ? r[8] : null,
      source: String(r[9] || '原始打卡'),
      correctionId: String(r[10] || '')
    });
  }

  if (result.length > 1000) {
    throw new Error('資料超過1000筆，請指定員工縮小查詢範圍。');
  }

  result.sort(function (a, b) {
    return a.timestamp - b.timestamp;
  });

  return {
    ok: true,
    date: date,
    records: result
  };
}

function punch_(input, userId, name, sheet) {
  const types = ['上班', '下班', '休息開始', '休息結束'];

  if (!types.includes(input.type)) {
    throw new Error('打卡類型不正確。');
  }

  if (typeof input.requestId !== 'string' ||
      !/^[a-f0-9-]{36}$/i.test(input.requestId)) {
    throw new Error('打卡編號不正確，請重新開啟網頁。');
  }

  const rows = sheet.getDataRange().getValues();
  const existing = rows.slice(1).find(function (r) {
    return String(r[0]) === input.requestId;
  });

  if (existing) {
    if (String(existing[2]) !== userId ||
        String(existing[4]) !== input.type) {
      throw new Error('打卡編號衝突，請重新開啟網頁。');
    }
    return punchResult_(
      existing[1], input.type, name, existing[8]
    );
  }

  const position = checkLocation_(input.location);
  const now = new Date();

  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][2]) !== userId) continue;
    const previous = new Date(rows[i][1]).getTime();

    if (String(rows[i][4]) === input.type &&
        Number.isFinite(previous) &&
        now.getTime() - previous < 30000) {
      throw new Error('30秒內已有相同打卡，請勿重複操作。');
    }
    break;
  }

  sheet.appendRow([
    input.requestId,
    now,
    userId,
    safeText_(name),
    input.type,
    position.lat,
    position.lng,
    Math.round(position.accuracy),
    Math.round(position.distance),
    '定位打卡',
    ''
  ]);
  SpreadsheetApp.flush();

  return punchResult_(
    now, input.type, name, Math.round(position.distance)
  );
}

function checkLocation_(position) {
  if (!position || typeof position !== 'object') {
    throw new Error('未收到定位，請使用新版畫面並允許定位。');
  }

  const lat = position.lat;
  const lng = position.lng;
  const accuracy = position.accuracy;

  if (typeof lat !== 'number' ||
      typeof lng !== 'number' ||
      typeof accuracy !== 'number' ||
      !Number.isFinite(lat) ||
      !Number.isFinite(lng) ||
      !Number.isFinite(accuracy) ||
      lat < -90 || lat > 90 ||
      lng < -180 || lng > 180 ||
      accuracy < 0) {
    throw new Error('定位資料不正確，請重新定位。');
  }

  if (accuracy > MAX_ACCURACY_METERS) {
    throw new Error(
      '定位誤差約 ' + Math.round(accuracy) +
      ' 公尺，請移至店門口或窗邊重新定位。'
    );
  }

  const distance = distanceMeters_(
    STORE_LAT, STORE_LNG, lat, lng
  );

  if (distance > MAX_DISTANCE_METERS) {
    throw new Error(
      '距離店舖約 ' + Math.round(distance) +
      ' 公尺，超出允許的100公尺範圍。'
    );
  }

  return {
    lat: lat,
    lng: lng,
    accuracy: accuracy,
    distance: distance
  };
}

function distanceMeters_(lat1, lng1, lat2, lng2) {
  const rad = Math.PI / 180;
  const dLat = (lat2 - lat1) * rad;
  const dLng = (lng2 - lng1) * rad;

  const a =
    Math.sin(dLat / 2) ** 2 +
    Math.cos(lat1 * rad) *
    Math.cos(lat2 * rad) *
    Math.sin(dLng / 2) ** 2;

  return 6371000 * 2 * Math.atan2(
    Math.sqrt(Math.min(1, a)),
    Math.sqrt(Math.max(0, 1 - a))
  );
}

function punchResult_(time, type, name, distance) {
  return {
    ok: true,
    enabled: true,
    name: name,
    message: type + '打卡成功',
    time: Utilities.formatDate(
      new Date(time), TIMEZONE, 'yyyy/MM/dd HH:mm:ss'
    ),
    distance: distance
  };
}

function requireSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) {
    throw new Error('找不到「' + name + '」，請執行 setupSpreadsheet。');
  }
  return sheet;
}

function safeText_(value) {
  const text = String(value);
  return /^[=+\-@\t\r\n]/.test(text) ? "'" + text : text;
}

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function setupSpreadsheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // 先檢查所有欄位，避免覆蓋不同用途的資料。
  TABLES.forEach(function (table) {
    const sheet = ss.getSheetByName(table.name);
    if (!sheet) return;

    const columnCount = Math.min(
      sheet.getMaxColumns(), table.headers.length
    );
    const values = sheet.getRange(
      1, 1, Math.max(1, sheet.getLastRow()), columnCount
    ).getValues();

    for (let i = 0; i < columnCount; i++) {
      const heading = values[0][i];
      const hasData = values.some(function (r) {
        return r[i] !== '';
      });

      if ((heading !== '' &&
           String(heading) !== table.headers[i]) ||
          (heading === '' && hasData)) {
        throw new Error(
          table.name + ' 第 ' + (i + 1) +
          ' 欄已有不同內容，請先確認，不要刪除資料。'
        );
      }
    }
  });

  ss.setSpreadsheetTimeZone(TIMEZONE);

  TABLES.forEach(function (table) {
    const sheet =
      ss.getSheetByName(table.name) ||
      ss.insertSheet(table.name);

    if (sheet.getMaxColumns() < table.headers.length) {
      sheet.insertColumnsAfter(
        sheet.getMaxColumns(),
        table.headers.length - sheet.getMaxColumns()
      );
    }

    sheet.getRange(1, 1, 1, table.headers.length)
      .setValues([table.headers])
      .setFontWeight('bold')
      .setBackground('#d9ead3');

    sheet.setFrozenRows(1);

    if (table.name === '打卡紀錄') {
      sheet.getRange('B:B')
        .setNumberFormat('yyyy/mm/dd hh:mm:ss');
    }

    if (table.name === '加班申請') {
      [2, 13].forEach(function (column) {
        sheet.getRange(2, column, sheet.getMaxRows() - 1, 1)
          .setNumberFormat('yyyy/mm/dd hh:mm:ss');
      });
    }

    if (table.name === '補打卡申請') {
      [2, 5, 11].forEach(function (column) {
        sheet.getRange(2, column, sheet.getMaxRows() - 1, 1)
          .setNumberFormat('yyyy/mm/dd hh:mm:ss');
      });
    }

    if (table.name === '管理操作紀錄') {
      sheet.getRange('A:A')
        .setNumberFormat('yyyy/mm/dd hh:mm:ss');
    }
  });

  console.log('1.4 加班申請後端設定完成，既有資料已保留。');
}

// 補打卡 API：所有操作沿用 doPost 的 LINE 驗證與 script lock。
// 前端必須保留同一 requestId 重試，不能在不確定結果時換編號。
function correctionSchema_(ss) {
  ['補打卡申請', '打卡紀錄'].forEach(function (name) {
    const table = TABLES.find(function (t) { return t.name === name; });
    const sheet = requireSheet_(ss, name);
    if (sheet.getMaxColumns() < table.headers.length) {
      throw new Error('請先執行新版 setupSpreadsheet。');
    }
    const headings = sheet.getRange(1, 1, 1, table.headers.length).getValues()[0];
    if (headings.some(function (v, i) { return v !== table.headers[i]; })) {
      throw new Error(name + ' 欄位不符，請先執行新版 setupSpreadsheet。');
    }
  });
}

function correctionTime_(value) {
  // 員工表單傳送台北時間 YYYY-MM-DDTHH:mm，不採用手機時區推算。
  if (typeof value !== 'string' ||
      !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(value)) {
    throw new Error('請填寫完整補打卡日期與時間。');
  }
  const time = new Date(value + ':00+08:00');
  if (!Number.isFinite(time.getTime()) ||
      Utilities.formatDate(time, TIMEZONE, "yyyy-MM-dd'T'HH:mm") !== value) {
    throw new Error('補打卡時間不正確。');
  }
  if (time.getTime() > Date.now()) {
    throw new Error('不能申請未來的補打卡時間。');
  }
  return time;
}

function correctionText_(value, label, required) {
  if (typeof value !== 'string' || value.length > 500) {
    throw new Error(label + '請填寫500字以內。');
  }
  const text = value.trim();
  if (required && !text) throw new Error('請填寫' + label + '。');
  return safeText_(text);
}

function correctionView_(r) {
  function format(value) {
    if (!value) return '';
    const d = new Date(value);
    return Number.isFinite(d.getTime()) ?
      Utilities.formatDate(d, TIMEZONE, 'yyyy/MM/dd HH:mm:ss') : '';
  }
  return {
    id: String(r[0]), submittedAt: format(r[1]), userId: String(r[2]),
    name: String(r[3]), punchTime: format(r[4]), type: String(r[5]),
    reason: String(r[6]), status: String(r[7]), reviewerName: String(r[9] || ''),
    reviewedAt: format(r[10]), reviewNote: String(r[11] || ''),
    recordId: String(r[12] || '')
  };
}

function submitCorrection_(input, userId, name, ss) {
  correctionSchema_(ss);
  if (typeof input.requestId !== 'string' ||
      !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(input.requestId)) {
    throw new Error('申請編號不正確，請重新開啟頁面。');
  }
  if (!['上班', '下班', '休息開始', '休息結束'].includes(input.type)) {
    throw new Error('補打卡類型不正確。');
  }
  const sheet = requireSheet_(ss, '補打卡申請');
  const rows = sheet.getDataRange().getValues();
  const existing = rows.slice(1).filter(function (r) { return r[0] === input.requestId; });
  if (existing.length) {
    if (existing.length !== 1 || String(existing[0][2]) !== userId ||
        String(existing[0][5]) !== input.type ||
        Utilities.formatDate(new Date(existing[0][4]), TIMEZONE, "yyyy-MM-dd'T'HH:mm") !== input.punchTime ||
        String(existing[0][6]) !== correctionText_(input.reason, '申請原因', true)) {
      throw new Error('申請編號已使用且內容不同，請確認我的申請。');
    }
    return {ok: true, message: '這筆申請已收到，請勿重複送出。',
      correction: correctionView_(existing[0])};
  }
  const time = correctionTime_(input.punchTime);
  const reason = correctionText_(input.reason, '申請原因', true);
  const duplicate = rows.slice(1).some(function (r) {
    return String(r[2]) === userId && String(r[5]) === input.type &&
      new Date(r[4]).getTime() === time.getTime() &&
      ['待審核', '核准處理中', '已核准'].includes(String(r[7]));
  });
  if (duplicate) throw new Error('相同時間與類型已有申請，請查看我的申請。');
  const row = [input.requestId, new Date(), userId, safeText_(name), time,
    input.type, reason, '待審核', '', '', '', '', ''];
  sheet.appendRow(row);
  SpreadsheetApp.flush();
  return {ok: true, message: '補打卡申請已送出，等待管理員審核。',
    correction: correctionView_(row)};
}

function listCorrections_(ss, userId) {
  correctionSchema_(ss);
  const rows = requireSheet_(ss, '補打卡申請').getDataRange().getValues();
  const list = rows.slice(1).filter(function (r) {
    return r[0] && (userId === null || String(r[2]) === userId);
  }).map(correctionView_).reverse();
  // 管理員優先看待處理，避免被較新的已完成申請擠出列表。
  if (userId === null) {
    list.sort(function (a, b) {
      function priority(v) {
        return ['待審核', '核准處理中'].includes(v.status) ? 0 : 1;
      }
      return priority(a) - priority(b);
    });
  }
  // 最近200筆供列表顯示；不刪除較舊資料。
  return {ok: true, corrections: list.slice(0, 200), total: list.length,
    truncated: list.length > 200};
}

function reviewCorrection_(input, actorId, actorName, ss) {
  correctionSchema_(ss);
  if (typeof input.correctionId !== 'string' ||
      !['approve', 'reject'].includes(input.decision)) {
    throw new Error('審核內容不正確。');
  }
  const note = correctionText_(input.note == null ? '' : input.note,
    '審核備註', input.decision === 'reject');
  const sheet = requireSheet_(ss, '補打卡申請');
  const rows = sheet.getDataRange().getValues();
  const matches = [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === input.correctionId) matches.push(i);
  }
  if (matches.length !== 1) throw new Error('找不到唯一申請，請確認。');
  const index = matches[0];
  const r = rows[index];
  if (String(r[2]) === actorId) {
    throw new Error('不能審核自己的申請，請由另一位管理員審核。');
  }
  const desired = input.decision === 'approve' ? '已核准' : '已退回';
  const status = String(r[7]);
  if (status === desired) {
    return {ok: true, message: '這筆申請已完成相同審核，未重複處理。',
      correction: correctionView_(r)};
  }
  if (status !== '待審核' && status !== '核准處理中') {
    throw new Error('這筆申請已審核，不能再次變更。');
  }
  if (status === '核准處理中' &&
      (input.decision !== 'approve' || String(r[8]) !== actorId || String(r[11]) !== note)) {
    throw new Error('這筆正在恢復核准流程，請由原審核人使用相同備註重試核准。');
  }
  if (input.decision === 'reject') {
    sheet.getRange(index + 1, 8, 1, 6)
      .setValues([['已退回', actorId, safeText_(actorName), new Date(), note, '']]);
    SpreadsheetApp.flush();
    r.splice(7, 6, '已退回', actorId, safeText_(actorName), new Date(), note, '');
    return {ok: true, message: '申請已退回，員工可查看審核備註。', correction: correctionView_(r)};
  }
  const time = new Date(r[4]);
  if (!Number.isFinite(time.getTime()) || time.getTime() > Date.now() ||
      !['上班', '下班', '休息開始', '休息結束'].includes(String(r[5]))) {
    throw new Error('申請的打卡時間或類型不正確，請確認。');
  }
  const records = requireSheet_(ss, '打卡紀錄');
  const recordId = 'correction:' + String(r[0]);
  const recordRows = records.getDataRange().getValues();
  const saved = recordRows.slice(1).filter(function (v) { return String(v[0]) === recordId; });
  if (saved.length > 1) throw new Error('補登紀錄編號重複，請管理員檢查資料。');
  if (saved.length && (String(saved[0][2]) !== String(r[2]) ||
      new Date(saved[0][1]).getTime() !== time.getTime() ||
      String(saved[0][4]) !== String(r[5]) || String(saved[0][10]) !== String(r[0]))) {
    throw new Error('既有補登內容與申請不符，請管理員檢查資料。');
  }
  if (!saved.length) {
    // 同一分鐘同類型已有打卡時不額外補一筆，以免日後工時重複計算。
    const duplicate = recordRows.slice(1).some(function (v) {
      return String(v[2]) === String(r[2]) && String(v[4]) === String(r[5]) &&
        Math.floor(new Date(v[1]).getTime() / 60000) === Math.floor(time.getTime() / 60000);
    });
    if (duplicate) throw new Error('該分鐘已有相同類型打卡，請先查看原紀錄。');
  }
  // 先留下可恢復的決定，再以固定紀錄ID補登；網路中斷重試不會重複新增。
  if (status === '待審核') {
    sheet.getRange(index + 1, 8, 1, 6).setValues([[
      '核准處理中', actorId, safeText_(actorName), new Date(), note, recordId
    ]]);
    SpreadsheetApp.flush();
  }
  if (!saved.length) {
    records.appendRow([recordId, time, String(r[2]), safeText_(String(r[3])),
      String(r[5]), '', '', '', '', '補登', String(r[0])]);
    SpreadsheetApp.flush();
  }
  sheet.getRange(index + 1, 8).setValue('已核准');
  SpreadsheetApp.flush();
  const updated = sheet.getRange(index + 1, 1, 1, 13).getValues()[0];
  return {ok: true, message: '已核准並新增補登紀錄，原始打卡已保留。',
    correction: correctionView_(updated)};
}


// 加班申請與實際打卡分開保存；本版不判定班表、法定日別或薪資。
function overtimeSheet_(ss) {
  const sheet = requireSheet_(ss, '加班申請');
  const table = TABLES.find(function (t) { return t.name === '加班申請'; });
  if (sheet.getMaxColumns() < table.headers.length ||
      sheet.getRange(1, 1, 1, table.headers.length).getValues()[0].some(function (v, i) {
        return v !== table.headers[i];
      })) throw new Error('加班申請欄位不符，請先執行新版 setupSpreadsheet。');
  return sheet;
}

function overtimeTime_(value) {
  if (typeof value !== 'string' ||
      !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(value)) {
    throw new Error('加班時段請填寫完整日期與時間。');
  }
  const d = new Date(value + ':00+08:00');
  if (!Number.isFinite(d.getTime()) ||
      Utilities.formatDate(d, TIMEZONE, "yyyy-MM-dd'T'HH:mm") !== value) {
    throw new Error('加班日期或時間不正確。');
  }
  return d.getTime();
}

function overtimeSegments_(input) {
  // 每份申請為24小時內的1～8段；跨多天請分次申請。
  if (!Array.isArray(input) || input.length < 1 || input.length > 8) {
    throw new Error('每份申請請填寫1至8個加班時段。');
  }
  const list = input.map(function (item) {
    if (!item || typeof item !== 'object') throw new Error('加班時段不正確。');
    const startMs = overtimeTime_(item.start);
    const endMs = overtimeTime_(item.end);
    const duration = (endMs - startMs) / 60000;
    if (duration <= 0) throw new Error('加班結束時間必須晚於開始時間。');
    if (!Number.isInteger(item.breakMinutes) || item.breakMinutes < 0 ||
        item.breakMinutes >= duration) {
      throw new Error('各時段的休息分鐘須為非負整數，且小於該時段總分鐘。');
    }
    return {start: item.start, end: item.end, breakMinutes: item.breakMinutes,
      startMs: startMs, endMs: endMs, minutes: duration - item.breakMinutes};
  }).sort(function (a, b) { return a.startMs - b.startMs; });
  if (list[list.length - 1].endMs - list[0].startMs > 86400000) {
    throw new Error('一份申請的時段須在24小時內，跨多天請分次申請。');
  }
  for (let i = 1; i < list.length; i++) {
    if (list[i].startMs < list[i - 1].endMs) throw new Error('申請內的加班時段不能重疊。');
  }
  const segments = list.map(function (v) {
    return {start: v.start, end: v.end, breakMinutes: v.breakMinutes};
  });
  return {segments: segments, encoded: JSON.stringify(segments), parsed: list,
    breakMinutes: list.reduce(function (a, v) { return a + v.breakMinutes; }, 0),
    minutes: list.reduce(function (a, v) { return a + v.minutes; }, 0),
    summary: list.map(function (v) {
      return v.start.replace('T', ' ') + ' ～ ' + v.end.replace('T', ' ') +
        '（休息' + v.breakMinutes + '分鐘）';
    }).join('；')};
}

function noOvertimeOverlap_(rows, userId, normalized, ignoreId) {
  rows.slice(1).forEach(function (r) {
    if (!r[0] || String(r[2]) !== userId || String(r[0]) === ignoreId ||
        !['待審核', '已核准'].includes(String(r[9]))) return;
    let old;
    try { old = overtimeSegments_(JSON.parse(String(r[14]))); }
    catch (_) { throw new Error('此員工的既有加班時段資料異常，請管理員確認試算表。'); }
    const overlaps = normalized.parsed.some(function (a) {
      return old.parsed.some(function (b) { return a.startMs < b.endMs && b.startMs < a.endMs; });
    });
    if (overlaps) throw new Error('此時段與既有待審核或已核准的加班申請重疊，請先查看申請紀錄。');
  });
}

function overtimeView_(r) {
  function format(value) {
    if (!value) return '';
    const d = new Date(value);
    return Number.isFinite(d.getTime()) ? Utilities.formatDate(d, TIMEZONE, 'yyyy/MM/dd HH:mm:ss') : '';
  }
  let segments = [];
  try { segments = JSON.parse(String(r[14])); } catch (_) {}
  return {id: String(r[0]), submittedAt: format(r[1]), userId: String(r[2]),
    name: String(r[3]), kind: String(r[4]), summary: String(r[5]),
    breakMinutes: Number(r[6]), minutes: Number(r[7]), reason: String(r[8]),
    status: String(r[9]), reviewerName: String(r[11] || ''),
    reviewedAt: format(r[12]), reviewNote: String(r[13] || ''), segments: segments};
}

function submitOvertime_(input, userId, name, ss) {
  const sheet = overtimeSheet_(ss);
  if (typeof input.requestId !== 'string' ||
      !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(input.requestId)) {
    throw new Error('申請編號不正確，請重新開啟頁面。');
  }
  if (!['當日延長工作', '排休日工作'].includes(input.kind)) {
    throw new Error('請選擇加班類型。');
  }
  const normalized = overtimeSegments_(input.segments);
  const reason = correctionText_(input.reason, '申請原因', true);
  const rows = sheet.getDataRange().getValues();
  const old = rows.slice(1).filter(function (r) { return String(r[0]) === input.requestId; });
  if (old.length) {
    if (old.length !== 1 || String(old[0][2]) !== userId || String(old[0][4]) !== input.kind ||
        String(old[0][14]) !== normalized.encoded ||
        (String(old[0][8]) !== reason && safeText_(String(old[0][8])) !== reason)) {
      throw new Error('申請編號已使用且內容不同，請查看我的加班申請。');
    }
    return {ok: true, message: '此筆加班申請已收到，未重複新增。', overtime: overtimeView_(old[0])};
  }
  noOvertimeOverlap_(rows, userId, normalized, '');
  const row = [input.requestId, new Date(), userId, safeText_(name), input.kind,
    normalized.summary, normalized.breakMinutes, normalized.minutes, reason,
    '待審核', '', '', '', '', normalized.encoded];
  sheet.appendRow(row);
  SpreadsheetApp.flush();
  return {ok: true, message: '加班申請已送出，等待管理員審核；實際出勤仍需打卡。',
    overtime: overtimeView_(row)};
}

function listOvertimes_(ss, userId) {
  const rows = overtimeSheet_(ss).getDataRange().getValues();
  const list = rows.slice(1).filter(function (r) {
    return r[0] && (userId === null || String(r[2]) === userId);
  }).map(overtimeView_).reverse();
  if (userId === null) list.sort(function (a, b) {
    return Number(a.status !== '待審核') - Number(b.status !== '待審核');
  });
  return {ok: true, overtimes: list.slice(0, 200), total: list.length, truncated: list.length > 200};
}

function reviewOvertime_(input, actorId, actorName, ss) {
  const sheet = overtimeSheet_(ss);
  if (typeof input.overtimeId !== 'string' || !['approve', 'reject'].includes(input.decision)) {
    throw new Error('加班審核內容不正確。');
  }
  const note = correctionText_(input.note == null ? '' : input.note,
    '審核備註', input.decision === 'reject');
  const rows = sheet.getDataRange().getValues();
  const matches = [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === input.overtimeId) matches.push(i);
  }
  if (matches.length !== 1) throw new Error('找不到唯一的加班申請，請確認。');
  const index = matches[0];
  const row = rows[index];
  if (String(row[2]) === actorId) throw new Error('不能審核自己的加班申請，請由另一位管理員審核。');
  const status = input.decision === 'approve' ? '已核准' : '已退回';
  if (String(row[9]) === status) {
    return {ok: true, message: '這筆加班申請已完成相同審核，未重複處理。', overtime: overtimeView_(row)};
  }
  if (String(row[9]) !== '待審核') throw new Error('這筆加班申請已審核，不能再次變更。');
  if (input.decision === 'approve') {
    let normalized;
    try { normalized = overtimeSegments_(JSON.parse(String(row[14]))); }
    catch (_) { throw new Error('加班時段資料異常，請確認試算表。'); }
    if (normalized.minutes !== row[7] || normalized.breakMinutes !== row[6] ||
        normalized.summary !== String(row[5]) ||
        !['當日延長工作', '排休日工作'].includes(String(row[4]))) {
      throw new Error('申請時數與時段資料不符，請先確認。');
    }
    noOvertimeOverlap_(rows, String(row[2]), normalized, String(row[0]));
  }
  const decision = [status, actorId, safeText_(actorName), new Date(), note];
  // 狀態與審核資訊一次寫入相鄰五欄；不新增任何打卡紀錄。
  sheet.getRange(index + 1, 10, 1, 5).setValues([decision]);
  SpreadsheetApp.flush();
  row.splice(9, 5, ...decision);
  return {ok: true, message: input.decision === 'approve' ?
    '加班申請已核准；實際出勤仍需打卡，本版不會自動計算薪資。' : '加班申請已退回。',
    overtime: overtimeView_(row)};
}

// 補休採單一追加事件表。核准、扣抵與重試均由 doPost 的 script lock 保護。
const COMP_HEADERS = ['事件ID','時間','員工LINE使用者ID','員工姓名','事件類型','資料JSON','操作者LINE使用者ID','操作者姓名'];
function compDate_(s) {
  if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error('請填寫完整補休期限及特休年度末日。');
  overtimeTime_(s+'T00:00'); return s;
}
function compUuid_(s) {
  if (typeof s !== 'string' || !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(s)) throw new Error('申請編號不正確。');return s;
}
function compLoad_(ss) {
  const sheet=requireSheet_(ss,'補休事件');const rows=sheet.getDataRange().getValues();
  if(COMP_HEADERS.some((v,i)=>rows[0][i]!==v))throw new Error('補休事件欄位不符，請執行 setupCompTime。');
  const events=rows.slice(1).filter(r=>r[0]).map(r=>{
    let d;try{d=JSON.parse(r[5]);}catch(_){throw new Error('補休紀錄資料異常，請管理員確認。');}
    return {id:String(r[0]),at:new Date(r[1]).getTime(),uid:String(r[2]),name:String(r[3]),type:String(r[4]),d,actor:String(r[6]),actorName:String(r[7])};
  });
  if(new Set(events.map(e=>e.id)).size!==events.length)throw new Error('補休事件編號重複，請管理員確認。');
  return {sheet,events};
}
function setupCompTime(){
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const ss=SpreadsheetApp.openById(SPREADSHEET_ID);let s=ss.getSheetByName('補休事件');
    if(s){compLoad_(ss);return;}
    s=ss.insertSheet('補休事件');s.getRange(1,1,1,COMP_HEADERS.length).setValues([COMP_HEADERS]).setFontWeight('bold').setBackground('#d9ead3');s.setFrozenRows(1);
    s.getRange('B:B').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  }finally{lock.releaseLock();}
}
function compState_(events){
  const requests=events.filter(e=>['CREDIT','LEAVE'].includes(e.type)).map(e=>({...e,status:'待審核',decision:null,cancelled:false}));
  const map={};requests.forEach(r=>map[r.id]=r);
  events.filter(e=>e.type==='DECISION').forEach(e=>{const r=map[e.d.requestId];if(!r||r.decision)throw new Error('補休審核紀錄異常。');r.status=e.d.approve?'已核准':'已退回';r.decision=e;});
  events.filter(e=>e.type==='CANCEL').forEach(e=>{const r=map[e.d.requestId];if(!r||r.type!=='LEAVE'||r.cancelled)throw new Error('補休取消紀錄異常。');r.cancelled=true;r.status='已取消';});
  return requests;
}
function compGrants_(events,uid){
  const rs=compState_(events);return rs.filter(r=>r.uid===uid&&r.type==='CREDIT'&&r.status==='已核准').map(r=>{
    const used=rs.filter(v=>v.type==='LEAVE'&&v.status==='已核准').reduce((a,v)=>a+(v.decision.d.allocations||[]).filter(x=>x.creditId===r.id).reduce((b,x)=>b+x.minutes,0),0);
    const paid=events.filter(e=>e.type==='SETTLE'&&e.d.creditId===r.id).reduce((a,e)=>a+e.d.minutes,0);
    if(used+paid>r.d.minutes)throw new Error('補休餘額異常。');
    return {...r,used,paid,remaining:r.d.minutes-used-paid};
  }).sort((a,b)=>a.d.workStart-b.d.workStart||a.id.localeCompare(b.id));
}
function compAllocate_(grants,minutes,start,end,now){
  let need=minutes;const allocations=[];
  grants.forEach(g=>{
    // 加班發生後才可補休；使用日與核准日均不得超過期限。
    if(g.d.workEnd>start||end>g.d.expiresMs||now>g.d.expiresMs||!need)return;
    const n=Math.min(need,g.remaining);if(n>0){allocations.push({creditId:g.id,overtimeId:g.d.overtimeId,minutes:n});need-=n;}
  });
  if(need)throw new Error('該時段可用補休不足，或補休已到期。');return allocations;
}
function compReserved_(events,uid,ignore,now){
  const grants=compGrants_(events,uid).map(g=>({...g}));
  compState_(events).filter(r=>r.uid===uid&&r.type==='LEAVE'&&r.status==='待審核'&&r.id!==ignore)
    .sort((a,b)=>a.at-b.at||a.id.localeCompare(b.id)).forEach(r=>{
      // 已開始的待審申請不再佔用可用額度，主管必須於開始前核准。
      if(r.d.startMs<=now)return;
      const alloc=compAllocate_(grants,r.d.minutes,r.d.startMs,r.d.endMs,now);
      alloc.forEach(x=>{grants.find(g=>g.id===x.creditId).remaining-=x.minutes;});
    });return grants;
}
function compUniqueOT_(ss,id,uid){
  const rows=overtimeSheet_(ss).getDataRange().getValues().slice(1).filter(r=>String(r[0])===id&&String(r[2])===uid);
  if(rows.length!==1||rows[0][9]!=='已核准')throw new Error('須選擇本人已核准的加班申請。');
  const r=rows[0],norm=overtimeSegments_(JSON.parse(String(r[14])));
  if(norm.minutes!==Number(r[7])||norm.parsed[norm.parsed.length-1].endMs>Date.now())throw new Error('須先完成加班並核對實際出勤。');
  return norm;
}
function compAppend_(load,event){
  const old=load.events.find(e=>e.id===event.id);
  if(old){if(old.uid!==event.uid||old.type!==event.type||old.actor!==event.actor||JSON.stringify(old.d)!==JSON.stringify(event.d))throw new Error('編號已存在且內容不同。');return {ok:true,message:'已處理同一筆操作，未重複扣抵。'};}
  load.sheet.appendRow([event.id,new Date(),event.uid,safeText_(event.name),event.type,JSON.stringify(event.d),event.actor,safeText_(event.actorName)]);SpreadsheetApp.flush();
  return {ok:true,message:'已儲存補休紀錄。'};
}
function compDispatch_(input,uid,name,isAdmin,ss){
  const load=compLoad_(ss),ev=load.events,now=Date.now(),rs=compState_(ev);
  if(input.action==='compMy'||input.action==='compAdmin'){
    if(input.action==='compAdmin'&&!isAdmin)throw new Error('沒有管理員權限。');
    const admin=input.action==='compAdmin';const list=rs.filter(r=>admin||r.uid===uid);
    const users=Array.from(new Set(list.map(r=>r.uid)));const grants=users.flatMap(u=>compGrants_(ev,u));
    const visible=grants.map(g=>({id:g.id,uid:g.uid,name:g.name,overtimeId:g.d.overtimeId,minutes:g.d.minutes,used:g.used,paid:g.paid,remaining:g.remaining,expiry:g.d.expiry,expired:g.d.expiresMs<now}));
    const reserved=compReserved_(ev,uid,'',now);
    const available=reserved.filter(g=>g.d.expiresMs>=now).reduce((n,g)=>n+g.remaining,0);
    return {ok:true,availableMinutes:available,requests:list.map(r=>({id:r.id,uid:r.uid,name:r.name,type:r.type,status:r.status,data:r.d,reviewNote:r.decision?r.decision.d.note:''})),grants:visible};
  }
  const id=compUuid_(input.requestId);
  // 請求結果不明時先核對相同輸入，允許在審核或期限變更後安全重試。
  const existing=ev.find(e=>e.id===id);
  if(existing){
    const signature=compSignature_(input);
    if(existing.actor!==uid||existing.d.signature!==signature)throw new Error('操作編號已使用且內容不同。');
    return {ok:true,message:'同一筆操作已完成，未重複處理。'};
  }
  const event={id,uid,name,actor:uid,actorName:name,type:'',d:{signature:compSignature_(input)}};
  if(input.action==='compCredit'){
    if(input.consent!==true)throw new Error('請本人確認自願選擇補休及期限。');
    const norm=compUniqueOT_(ss,input.overtimeId,uid);
    if(rs.some(r=>r.type==='CREDIT'&&r.d.overtimeId===input.overtimeId&&r.status!=='已退回'))throw new Error('此筆加班已申請轉補休，不能重複轉入。');
    const expiry=compDate_(input.expiry),yearEnd=compDate_(input.yearEnd);
    const end=norm.parsed[norm.parsed.length-1].endMs,yearEndMs=overtimeTime_(yearEnd+'T23:59')+59999;
    const expiresMs=overtimeTime_(expiry+'T23:59')+59999;
    const workMonth=Utilities.formatDate(new Date(end),TIMEZONE,'yyyy-MM');
    if(norm.parsed.some(s=>s.start.slice(0,7)!==workMonth||s.end.slice(0,7)!==workMonth))throw new Error('跨月份加班請拆開申請與核對，不能整筆轉入同月補休。');
    if(workMonth<'2027-01')throw new Error('本補休制度自2027年1月起適用。');
    const monthEnd=workMonth+'-'+String(wfDays_(workMonth)).padStart(2,'0');
    if(expiry!==(monthEnd<yearEnd?monthEnd:yearEnd))throw new Error('本店補休於加班當月底到期，且不得晚於適用特休年度末日。');
    if(expiresMs<now||expiresMs>yearEndMs||yearEndMs<end||yearEndMs-end>367*86400000)throw new Error('補休期限不得超過適用特休年度末日；請核對年度設定。');
    event.type='CREDIT';Object.assign(event.d,{overtimeId:input.overtimeId,minutes:norm.minutes,workStart:norm.parsed[0].startMs,workEnd:end,expiry,yearEnd,expiresMs,consent:true});
  }else if(input.action==='compLeave'){
    if(!['延長中間休息','提早下班'].includes(input.kind))throw new Error('請選擇補休方式。');
    const startMs=overtimeTime_(input.start),endMs=overtimeTime_(input.end),minutes=(endMs-startMs)/60000;
    if(startMs<=now||minutes<=0||minutes>480||input.start.slice(0,10)!==input.end.slice(0,10))throw new Error('請在補休開始前申請同一天1至480分鐘的補休。');
    if(input.extraOnly!==true)throw new Error('請確認申請時段不含原本休息時間。');
    const reason=correctionText_(input.reason,'補休原因',true);
    if(rs.some(r=>r.uid===uid&&r.type==='LEAVE'&&['待審核','已核准'].includes(r.status)&&startMs<r.d.endMs&&r.d.startMs<endMs))throw new Error('與既有補休申請重疊。');
    compAllocate_(compReserved_(ev,uid,'',now),minutes,startMs,endMs,now);
    event.type='LEAVE';Object.assign(event.d,{kind:input.kind,start:input.start,end:input.end,startMs,endMs,minutes,reason,extraOnly:true});
  }else if(input.action==='compReview'){
    if(!isAdmin)throw new Error('沒有管理員權限。');
    const r=rs.find(r=>r.id===input.targetId);if(!r||r.status!=='待審核')throw new Error('找不到待審核申請。');
    if(r.uid===uid)throw new Error('不能審核自己的申請。');
    if(typeof input.approve!=='boolean')throw new Error('審核決定不正確。');
    const note=correctionText_(input.note||'','審核備註',true);let allocations=[];
    if(input.approve){
      if(r.type==='CREDIT'){
        const norm=compUniqueOT_(ss,r.d.overtimeId,r.uid);
        if(norm.minutes!==r.d.minutes||r.d.expiresMs<now)throw new Error('時數已變更或期限已過，請退回重申請。');
        if(input.verified!==true || !['平日延長工作','休息日'].includes(input.dayType))throw new Error('須核對實際出勤、法定日別、特休年度及未付加班費；國定假日及例假不轉入本額度。');
      }else{
        if(r.d.startMs<=now)throw new Error('補休已開始，請退回並保留實際出勤，勿事後自動沖抵。');
        if(input.verified!==true)throw new Error('請確認時段在原排定工作時間內，且不含原休息或其他假別。');
        allocations=compAllocate_(compReserved_(ev,r.uid,r.id,now),r.d.minutes,r.d.startMs,r.d.endMs,now);
      }
    }
    event.uid=r.uid;event.name=r.name;event.type='DECISION';Object.assign(event.d,{requestId:r.id,approve:input.approve,note,allocations,dayType:input.dayType||'',verified:input.verified===true});
  }else if(input.action==='compCancel'){
    const r=rs.find(r=>r.id===input.targetId);
    if(!r||r.type!=='LEAVE'||!['待審核','已核准'].includes(r.status))throw new Error('找不到可取消的補休申請。');
    if(r.uid!==uid&&!isAdmin)throw new Error('沒有權限取消。');
    if(r.status==='已核准'&&(!isAdmin||r.uid===uid||r.d.startMs<=now))throw new Error('已核准補休僅能由其他管理員於開始前取消；已開始者須另行核對薪資與實休。');
    event.uid=r.uid;event.name=r.name;event.type='CANCEL';Object.assign(event.d,{requestId:r.id,reason:correctionText_(input.reason,'取消原因',true)});
  }else if(input.action==='compSettle'){
    if(!isAdmin||input.verified!==true)throw new Error('須管理員確認實際結清後登記。');
    const g=rs.find(r=>r.id===input.creditId&&r.type==='CREDIT'&&r.status==='已核准');
    if(!g||g.uid===uid)throw new Error('找不到可由你登記結清的額度。');
    if(!['到期','離職'].includes(input.reason))throw new Error('請選擇到期或離職結清。');
    if(input.reason==='離職'&&rs.some(r=>r.uid===g.uid&&r.type==='LEAVE'&&r.status==='已核准'&&r.d.endMs>now))throw new Error('離職結清前，請先取消尚未使用的已核准補休。');
    if(input.reason!=='離職'&&g.d.expiresMs>=now)throw new Error('僅可於到期或離職結清。');
    const remaining=compGrants_(ev,g.uid).find(r=>r.id===g.id).remaining;
    const reserved=compReserved_(ev,g.uid,'',now).find(r=>r.id===g.id).remaining;
    if(remaining<=0||remaining!==reserved)throw new Error('尚有待審補休或已無待結清時數。');
    // 到期結清保留原加班編號供薪資依原日別、級距計算，不按一般時薪乘餘額。
    event.uid=g.uid;event.name=g.name;event.type='SETTLE';Object.assign(event.d,{creditId:g.id,overtimeId:g.d.overtimeId,minutes:remaining,reason:input.reason,reference:correctionText_(input.reference,'薪資結清依據',true)});
  }else throw new Error('不支援的補休操作。');
  return compAppend_(load,event);
}

function compSignature_(input){const copy={};Object.keys(input).filter(k=>k!=='idToken').sort().forEach(k=>copy[k]=input[k]);return JSON.stringify(copy);}

// v1.6：所有入口均經原有 LINE 驗證、啟用名單與 ScriptLock。
const WF_HEADERS=['事件ID','建立時間','管理員ID','種類','月份','資料JSON'];
const WF_ROSTER_ID='1N_jXwpBkhyhlvoN-4IUEWxHdOFtfx4n9GQ49LeXqsRU';
const WF_CYCLE_START='2027-01-01';
function wfCycle_(date){
 if(typeof date!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('週期查詢日期不正確。');
 const start=Date.parse(WF_CYCLE_START+'T00:00:00Z'),day=Date.parse(date+'T00:00:00Z');
 if(!Number.isFinite(day)||new Date(day).toISOString().slice(0,10)!==date)throw Error('週期查詢日期不正確。');
 const index=Math.floor((day-start)/86400000/28),from=start+index*28*86400000;
 return {number:index+1,start:new Date(from).toISOString().slice(0,10),end:new Date(from+27*86400000).toISOString().slice(0,10),configuredStart:WF_CYCLE_START,beforeStart:day<start};
}
const WF_ORDER=['Kiwi','Connie','Jeremy','Marco','Daji','Haku','Hiko'];
const WF_ALIASES={'齊偉':'Kiwi','李妤柔':'Connie','李哲寬':'Jeremy','區皓然':'Marco','詹喆安':'Daji','大吉':'Daji','王柏元':'Haku','陳彥穎':'Hiko','陳彦穎':'Hiko','Hauku':'Haku'};
function setupWorkforce(){
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{const ss=SpreadsheetApp.openById(SPREADSHEET_ID);let s=ss.getSheetByName('人事事件');
 if(!s){s=ss.insertSheet('人事事件');s.getRange(1,1,1,WF_HEADERS.length).setValues([WF_HEADERS]);s.setFrozenRows(1);s.getRange('E:E').setNumberFormat('@');}
 wfLoad_(ss);
 }finally{lock.releaseLock();}
 setupCompTime();
}
function wfMonth_(v){if(typeof v!=='string'||!/^20\d\d-(0[1-9]|1[0-2])$/.test(v))throw Error('月份格式不正確。');return v;}
function wfAlias_(s){s=String(s).trim();return WF_ALIASES[s]||WF_ORDER.find(n=>n.toLowerCase()===s.toLowerCase())||s;}
function wfDays_(m){return new Date(Number(m.slice(0,4)),Number(m.slice(5)),0).getDate();}
function wfNum_(v,label){if(typeof v!=='number'||!Number.isFinite(v)||v<0||v>10000000)throw Error(label+'必須為非負金額。');return v;}
function wfLoad_(ss){const s=requireSheet_(ss,'人事事件'),r=s.getDataRange().getValues();
 if(WF_HEADERS.some((h,i)=>r[0][i]!==h))throw Error('人事事件欄位不符。');
 const events=r.slice(1).filter(r=>r[0]).map(r=>({id:String(r[0]),actor:String(r[2]),kind:String(r[3]),month:String(r[4]),data:JSON.parse(String(r[5]))}));
 if(new Set(events.map(e=>e.id)).size!==events.length)throw Error('人事事件ID重複。');return {s,events};}
function wfLatest_(ev,kind,month){return ev.filter(e=>e.kind===kind&&e.month===month).slice(-1)[0]||null;}
function wfVersion_(ev,kind,month){const e=wfLatest_(ev,kind,month);return e?e.id:'';}
function wfEmployees_(ss){return requireSheet_(ss,'員工名單').getDataRange().getValues().slice(1).filter(r=>r[0]&&r[2]==='啟用').map(r=>({uid:String(r[0]),name:wfAlias_(r[1])}));}
function wfSchedule_(input,employees){
 const month=wfMonth_(input.month),days=wfDays_(month),list=input.schedule;
 if(!Array.isArray(list)||list.length!==days)throw Error('班表須包含當月每一天。');
 const members=employees.filter(e=>WF_ORDER.includes(e.name));
 if(members.length!==7||new Set(members.map(e=>e.name)).size!==7)throw Error('啟用員工須唯一對應七位班表人員，請先確認員工名單。');
 return list.map((r,i)=>{
  const date=month+'-'+String(i+1).padStart(2,'0');if(r.date!==date)throw Error('班表日期不連續。');
  const staff=WF_ORDER.map(name=>{
   const x=(r.staff||[]).find(e=>e.name===name);if(!x||!['早班','晚班','休','生日假','事假'].includes(x.shift))throw Error('班別有空白或無法辨認。');
   if(!['未分類','工作日','休息日','例假','國定假日','有薪假','事假'].includes(x.dayType))throw Error('法定日別不正確。');
   return {uid:members.find(e=>e.name===name).uid,name,shift:x.shift,dayType:x.dayType};
  });return {date,staff};
 });
}
function wfImport_(month){
 const [y,m]=month.split('-').map(Number),book=SpreadsheetApp.openById(WF_ROSTER_ID),tab=book.getSheetByName(y+'年'+m+'月班表');
 if(!tab)throw Error('找不到指定月份的 Google 班表分頁。');
 const r=tab.getRange(8,1,wfDays_(month)+1,9).getDisplayValues(),heads=r[0].slice(2).map(wfAlias_);
 if(new Set(heads).size!==7||WF_ORDER.some(n=>!heads.includes(n)))throw Error('來源班表人名欄位不符。');
 return r.slice(1).map((row,i)=>{
 if(row[0]!==m+'/'+(i+1))throw Error('來源日期順序不符。');
 return {date:month+'-'+String(i+1).padStart(2,'0'),staff:WF_ORDER.map(name=>({name,shift:row[heads.indexOf(name)+2],dayType:'未分類'}))};
 });
}
function wfOTPay_(minutes,kind,base){
 if(!Number.isInteger(minutes)||minutes<0)throw Error('加班分鐘不正確。');const h=base/240;
 if(kind==='工作日'){
  if(minutes>240)throw Error('平日超過四小時，須人工核對特殊情形。');
  return h*(Math.min(minutes,120)*4/3+Math.max(0,minutes-120)*5/3)/60;
 }
 if(kind==='休息日'){
  if(minutes>720)throw Error('休息日超過十二小時，須人工核對。');
  return h*(Math.min(minutes,120)*4/3+Math.max(0,Math.min(minutes-120,360))*5/3+Math.max(0,minutes-480)*8/3)/60;
 }
 throw Error('加班日別須由主管確認；國定假日、例假另以有依據的調整項目處理。');
}
function wfPayroll_(input,ss,ev){
 const month=wfMonth_(input.month),otMonth=wfMonth_(input.otMonth),employees=wfEmployees_(ss);
 const prev=new Date(month+'-01T12:00:00+08:00');prev.setUTCMonth(prev.getUTCMonth()-1);
 if(otMonth!==prev.toISOString().slice(0,7))throw Error('本版加班與獎金於次月發放，所屬月份須為前一月。');
 if(input.verified!==true)throw Error('請先核對班表日別、實際出勤、補休及薪資設定。');
 const schedule=wfLatest_(ev,'班表發布',otMonth);if(!schedule)throw Error('加班月份尚未發布班表，無法確認日別。');
 const overtime=overtimeSheet_(ss).getDataRange().getValues().slice(1).filter(r=>r[0]&&String(r[9])==='已核准');
 const comp=compLoad_(ss).events,states=compState_(comp);let issues=[];
 const staff=(input.profiles||[]).map(p=>{
  const employee=employees.find(e=>e.uid===p.uid);if(!employee)throw Error('找不到啟用員工。');
  ['fixed','otBase','labor','health','tax','supplement','pension','bonus','paidFixed'].forEach(k=>wfNum_(p[k],k));
  if(p.paidFixed>p.fixed)throw Error('本月固定應發不得大於約定固定月薪。');
  const daily={},sourceIds=[];
  overtime.filter(r=>String(r[2])===p.uid).forEach(r=>{
   const norm=overtimeSegments_(JSON.parse(String(r[14])));
   const segments=norm.parsed.filter(s=>s.start.slice(0,7)===otMonth||s.end.slice(0,7)===otMonth);
   if(!segments.length)return;
   if(norm.parsed.some(s=>s.start.slice(0,10)!==s.end.slice(0,10))||norm.minutes!==Number(r[7])){issues.push(employee.name+'：加班 '+r[0]+' 跨日或時數不一致，須另行核對。');return;}
   sourceIds.push(String(r[0]));
   const credit=states.find(c=>c.type==='CREDIT'&&c.d.overtimeId===String(r[0])&&c.status!=='已退回');
   if(credit){
    if(credit.status==='待審核'){issues.push(employee.name+'：轉補休尚待審核 '+r[0]);return;}
    const g=compGrants_(comp,p.uid).find(g=>g.id===credit.id);
    // 已結清紀錄避免再次付款；尚未到期額度留在補休帳。
    if(g&&g.remaining>0&&g.d.expiresMs<Date.now())issues.push(employee.name+'：補休到期餘額 '+g.remaining+' 分鐘，須依原工資標準另列結清金額並登記。');
    return;
   }
   segments.filter(s=>s.start.slice(0,7)===otMonth).forEach(s=>{
    const date=s.start.slice(0,10);daily[date]=(daily[date]||0)+s.minutes;
   });
  });
  let otExact=0;const otLines=[];
  const special=(p.specialPayments||[]).map(x=>{
   if(typeof x.date!=='string'||!new RegExp('^'+otMonth+'-\\d{2}$').test(x.date)||!x.reason||typeof x.reason!=='string'||x.reason.length>200)throw Error('特殊日工資須填日期及計算依據。');
   wfNum_(x.amount,'特殊日工資');return x;
  });
  if(new Set(special.map(x=>x.date)).size!==special.length)throw Error('特殊日日期重複。');
  Object.keys(daily).sort().forEach(date=>{
   const day=schedule.data.schedule.find(r=>r.date===date),entry=day&&day.staff.find(e=>e.uid===p.uid);
   const manual=special.find(x=>x.date===date);
   if(manual){otExact+=manual.amount;otLines.push({date,dayType:'人工核對：'+manual.reason,minutes:daily[date],amount:manual.amount});return;}
   try{const amount=Math.ceil(wfOTPay_(daily[date],entry?entry.dayType:'未分類',p.otBase)-1e-9);otExact+=amount;otLines.push({date,dayType:entry.dayType,minutes:daily[date],amount});}catch(e){issues.push(employee.name+' '+date+'：'+e.message);}
  });
  schedule.data.schedule.forEach(day=>{
   const entry=day.staff.find(e=>e.uid===p.uid);
   if(entry&&['國定假日','例假'].includes(entry.dayType)&&['早班','晚班'].includes(entry.shift)&&!special.some(x=>x.date===day.date))issues.push(employee.name+' '+day.date+'：'+entry.dayType+'排班出勤，請核對實際出勤後填入特殊日追加工資與依據。');
  });
  special.filter(x=>!Object.prototype.hasOwnProperty.call(daily,x.date)).forEach(x=>{otExact+=x.amount;otLines.push({date:x.date,dayType:'人工核對：'+x.reason,minutes:0,amount:x.amount});});
  const adjustments=(p.adjustments||[]).map(x=>{
   if(!x.reason||typeof x.reason!=='string'||x.reason.length>200||typeof x.amount!=='number'||!Number.isFinite(x.amount)||Math.abs(x.amount)>10000000)throw Error('調整項目須有原因及有效金額。');return {reason:x.reason,amount:x.amount};
  });
  const ot=Math.round(otExact),adjustment=adjustments.reduce((v,x)=>v+x.amount,0),deductions=p.labor+p.health+p.tax+p.supplement+p.pension;
  return {uid:p.uid,name:employee.name,month,otMonth,fixed:p.fixed,paidFixed:p.paidFixed,bonus:p.bonus,ot,otLines,sourceIds,adjustments,labor:p.labor,health:p.health,tax:p.tax,supplement:p.supplement,pension:p.pension,gross:p.paidFixed+p.bonus+ot+adjustment,deductions,net:p.paidFixed+p.bonus+ot+adjustment-deductions};
 });
 if(staff.length!==7||new Set(staff.map(s=>s.uid)).size!==7)throw Error('請提供七位員工的唯一薪資設定。');
 return {staff,issues,sourceScheduleId:schedule.id,compEventCount:comp.length,otMonth};
}
function wfDispatch_(input,uid,name,isAdmin,ss){
 const month=wfMonth_(input.month),load=wfLoad_(ss),ev=load.events;
 if(input.action==='wfView'){
  const schedule=wfLatest_(ev,'班表發布',month),salary=wfLatest_(ev,'薪資發布',month);
  return {ok:true,cycle:wfCycle_(month+'-01'),schedule:schedule?schedule.data.schedule:[],payslip:salary?salary.data.staff.find(p=>p.uid===uid)||null:null};
 }
 if(!isAdmin)throw Error('只有管理員可進行此操作。');
 const employees=wfEmployees_(ss);
 if(input.action==='wfAdmin')return {ok:true,employees,roster:wfLatest_(ev,'班表草稿',month),published:wfLatest_(ev,'班表發布',month),payroll:wfLatest_(ev,'薪資草稿',month),salary:wfLatest_(ev,'薪資發布',month)};
 if(input.action==='wfImport')return {ok:true,schedule:wfImport_(month)};
 if(input.action==='wfCalculate')return {ok:true,result:wfPayroll_(input,ss,ev)};
 const id=compUuid_(input.requestId),signature=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,compSignature_(input))),old=ev.find(e=>e.id===id);
 if(old){if(old.actor!==uid||old.data.signature!==signature)throw Error('操作編號重複且內容不符。');return {ok:true,message:'同一筆操作已完成。'};}
 let kind,data;
 if(input.action==='wfRosterSave'){
  if(input.baseVersion!==wfVersion_(ev,'班表草稿',month))throw Error('班表已被更新，請重新讀取。');
  kind='班表草稿';data={schedule:wfSchedule_(input,employees)};
 }else if(input.action==='wfRosterPublish'){
  const draft=wfLatest_(ev,'班表草稿',month);if(!draft||draft.id!==input.baseVersion)throw Error('草稿已變更，請重新讀取。');
  kind='班表發布';data={schedule:draft.data.schedule,draftId:draft.id};
 }else if(input.action==='wfPayrollSave'){
  if(input.baseVersion!==wfVersion_(ev,'薪資草稿',month))throw Error('薪資草稿已更新，請重新讀取。');
  kind='薪資草稿';data={profiles:input.profiles,result:wfPayroll_(input,ss,ev),otMonth:input.otMonth};
 }else if(input.action==='wfPayrollPublish'){
  const draft=wfLatest_(ev,'薪資草稿',month);if(!draft||draft.id!==input.baseVersion)throw Error('薪資草稿已更新。');
  const result=wfPayroll_({month,otMonth:draft.data.otMonth,profiles:draft.data.profiles,verified:input.verified},ss,ev);
  if(result.issues.length)throw Error('尚有待核對事項，不能發布薪資。');
  if(JSON.stringify(result)!==JSON.stringify(draft.data.result))throw Error('加班或補休資料已有變更，請重新試算並儲存。');
  kind='薪資發布';data={staff:result.staff,draftId:draft.id};
 }else throw Error('不支援的操作。');
 data.signature=signature;
 const encoded=JSON.stringify(data);if(encoded.length>45000)throw Error('資料超過儲存上限，請縮短調整說明。');
 load.s.appendRow([id,new Date(),uid,kind,month,encoded]);SpreadsheetApp.flush();
 return {ok:true,message:kind+'已儲存。',version:id};
}
