function doGet(e) {
  const callback = e.parameter.callback;
  const action = e.parameter.action;
  const inputId = (e.parameter.id || '').trim();
  const inputPass = (e.parameter.pass || '').trim();

  // 1. ログイン処理（権限に応じて超極秘ヘッダーの返却を制御）
  if (action === 'login') {
    return handleLogin(inputId, inputPass, callback);
  }

  // 2. サーバー側検索処理（都度認証 & 管理者のみ超極秘情報の結合を許可）
  if (action === 'search') {
    const criteriaJson = e.parameter.criteria || '[]';
    const fieldsJson = e.parameter.fields || '[]';
    return handleSearch(inputId, inputPass, criteriaJson, fieldsJson, callback);
  }

  // 3. CSV出力ログ記録処理
  if (action === 'log_csv') {
    const count = e.parameter.count || '0';
    const condition = e.parameter.condition || '';
    return handleLogCsv(inputId, inputPass, count, condition, callback);
  }

  return buildResponse({ success: false, message: '不正なアクションです。' }, callback);
}

/**
 * 教員認証共通関数（共通ユーザーマスターで認証し、生徒情報権限を取得）
 * 生徒情報権限が admin / user 以外（空欄含む）のユーザーは認証失敗として扱う
 */
const MASTER_SPREADSHEET_ID = '13JBfr-KKv5CIDzYJ0TfyL_OkPjNspNqlf90FMXQbpTA';

function authenticateTeacher(userId, userPass) {
  if (!userId || !userPass) return null;

  const masterSheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID).getSheetByName('ユーザーマスター');
  if (!masterSheet) return null;

  const masterData = masterSheet.getDataRange().getValues();
  if (masterData.length <= 1) return null;

  for (let i = 1; i < masterData.length; i++) {
    const row = masterData[i];
    const rowId = String(row[0]).trim();
    const rowPass = String(row[1]).trim();

    if (rowId === userId && rowPass === userPass) {
      const roleVal = row[5] !== undefined ? String(row[5]).trim() : '';
      if (roleVal !== 'admin' && roleVal !== 'user') return null;
      return {
        teacher: {
          id: rowId,
          name: String(row[2]).trim() || '教員',
          role: roleVal
        },
        rowIndex: i + 1
      };
    }
  }
  return null;
}

/**
 * ログインハンドラ
 */
function handleLogin(userId, userPass, callback) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('アクセスログ');
  const studentSheet = ss.getSheets()[0];
  const secretSheet = ss.getSheetByName('秘密情報');
  const topSecretSheet = ss.getSheetByName('超極秘情報');

  if (!logSheet || !studentSheet) {
    return buildResponse({ success: false, message: 'シート構成が不正です。「アクセスログ」を確認してください。' }, callback);
  }

  const auth = authenticateTeacher(userId, userPass);
  if (!auth) {
    return buildResponse({ success: false, message: 'IDまたはパスワードが正しくありません。' }, callback);
  }

  const isAdmin = (auth.teacher.role === 'admin');
  const nowFormatted = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
  const loginDetail = isAdmin ? '認証成功（権限：admin）' : '認証成功';
  logSheet.appendRow([nowFormatted, 'ログイン', auth.teacher.id, auth.teacher.name, loginDetail, '-']);

  // シート1（基本情報）の見出し取得
  const headerData = studentSheet.getRange(1, 1, 1, studentSheet.getLastColumn()).getValues();
  let baseHeaders = [];
  if (headerData.length > 0) {
    baseHeaders = headerData[0].map(h => String(h).trim()).filter(h => h !== '');
  }

  // 秘密情報シートの見出し取得（全教員対象）
  let secretHeaders = [];
  if (secretSheet && secretSheet.getLastColumn() > 1) {
    const secretHeaderData = secretSheet.getRange(1, 1, 1, secretSheet.getLastColumn()).getValues();
    if (secretHeaderData.length > 0) {
      secretHeaders = secretHeaderData[0]
        .map(h => String(h).trim())
        .filter(h => h !== '' && h !== 'st番号' && !baseHeaders.includes(h));
    }
  }

  // 超極秘情報シートの見出し取得（管理者のみ送信）
  let topSecretHeaders = [];
  if (isAdmin && topSecretSheet && topSecretSheet.getLastColumn() > 1) {
    const topSecretHeaderData = topSecretSheet.getRange(1, 1, 1, topSecretSheet.getLastColumn()).getValues();
    if (topSecretHeaderData.length > 0) {
      topSecretHeaders = topSecretHeaderData[0]
        .map(h => String(h).trim())
        .filter(h => h !== '' && h !== 'st番号' && !baseHeaders.includes(h) && !secretHeaders.includes(h));
    }
  }

  const allHeaders = baseHeaders.concat(secretHeaders).concat(topSecretHeaders);

  return buildResponse({
    success: true,
    teacher: auth.teacher,
    headers: allHeaders,
    baseHeaders: baseHeaders,
    secretHeaders: secretHeaders,
    topSecretHeaders: topSecretHeaders
  }, callback);
}

/**
 * サーバー側検索ハンドラ
 */
function handleSearch(userId, userPass, criteriaJson, fieldsJson, callback) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('アクセスログ');
  const studentSheet = ss.getSheets()[0];
  const secretSheet = ss.getSheetByName('秘密情報');
  const topSecretSheet = ss.getSheetByName('超極秘情報');

  if (!logSheet || !studentSheet) {
    return buildResponse({ success: false, message: 'シート構成が不正です。' }, callback);
  }

  const auth = authenticateTeacher(userId, userPass);
  if (!auth) {
    return buildResponse({ success: false, message: '認証に失敗しました。再ログインしてください。' }, callback);
  }

  const isAdmin = (auth.teacher.role === 'admin');

  let criteria = [];
  let selectedFields = [];
  try {
    criteria = JSON.parse(criteriaJson);
    selectedFields = JSON.parse(fieldsJson);
  } catch (e) {
    return buildResponse({ success: false, message: '検索パラメータが不正です。' }, callback);
  }

  const studentData = studentSheet.getDataRange().getValues();
  if (studentData.length <= 1) {
    return buildResponse({ success: true, rows: [], totalCount: 0 }, callback);
  }

  const baseHeaders = studentData[0].map(h => String(h).trim());
  const baseHeaderIndexMap = {};
  baseHeaders.forEach((h, idx) => {
    baseHeaderIndexMap[h] = idx;
  });

  const stNumColIdx = baseHeaderIndexMap['st番号'];

  // 秘密情報マップ構築
  const secretMap = buildJoinMap(secretSheet, criteria, selectedFields, stNumColIdx);

  // 超極秘情報マップ構築（管理者のみ許可）
  const topSecretMap = isAdmin ? buildJoinMap(topSecretSheet, criteria, selectedFields, stNumColIdx) : null;

  const criteriaText = criteria.map(c => `${c.field}: ${c.value}`).join(' / ') || '条件なし';

  const matchedRows = [];
  for (let i = 1; i < studentData.length; i++) {
    const row = studentData[i];
    if (row.every(cell => cell === '' || cell === null)) continue;

    const currentStNum = stNumColIdx !== undefined ? String(row[stNumColIdx]).trim() : '';
    const secretRowObj = (secretMap && currentStNum) ? (secretMap[currentStNum] || {}) : {};
    const topSecretRowObj = (topSecretMap && currentStNum) ? (topSecretMap[currentStNum] || {}) : {};

    // AND条件・部分一致判定
    const isMatch = criteria.every(crit => {
      let rawVal = '';
      if (baseHeaderIndexMap[crit.field] !== undefined) {
        rawVal = row[baseHeaderIndexMap[crit.field]];
      } else if (secretRowObj[crit.field] !== undefined) {
        rawVal = secretRowObj[crit.field];
      } else if (isAdmin && topSecretRowObj[crit.field] !== undefined) {
        rawVal = topSecretRowObj[crit.field];
      } else {
        return false;
      }
      const valStr = formatSearchValue(crit.field, rawVal).toLowerCase();
      return valStr.includes(String(crit.value).toLowerCase());
    });

    if (isMatch) {
      const rowObj = {};
      selectedFields.forEach(f => {
        if (baseHeaderIndexMap[f] !== undefined) {
          rowObj[f] = row[baseHeaderIndexMap[f]] !== undefined ? row[baseHeaderIndexMap[f]] : '';
        } else if (secretRowObj[f] !== undefined) {
          rowObj[f] = secretRowObj[f];
        } else if (isAdmin && topSecretRowObj[f] !== undefined) {
          rowObj[f] = topSecretRowObj[f];
        } else {
          rowObj[f] = '';
        }
      });
      matchedRows.push(rowObj);
    }
  }

  const nowFormatted = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
  logSheet.appendRow([nowFormatted, '生徒検索', auth.teacher.id, auth.teacher.name, criteriaText, '-']);

  return buildResponse({
    success: true,
    rows: matchedRows,
    totalCount: matchedRows.length
  }, callback);
}

/**
 * 外部シート（秘密情報／超極秘情報）をst番号キーでマップ化する共通ヘルパー
 */
function buildJoinMap(targetSheet, criteria, selectedFields, stNumColIdx) {
  if (!targetSheet || targetSheet.getLastColumn() <= 0 || stNumColIdx === undefined) return null;

  const sData = targetSheet.getDataRange().getValues();
  if (sData.length <= 1) return null;

  const sHeaders = sData[0].map(h => String(h).trim());
  const requestedAll = selectedFields.concat(criteria.map(c => c.field));
  const needsJoin = requestedAll.some(f => sHeaders.includes(f) && f !== 'st番号');
  if (!needsJoin) return null;

  const sKeyIdx = sHeaders.indexOf('st番号');
  if (sKeyIdx === -1) return null;

  const map = {};
  for (let k = 1; k < sData.length; k++) {
    const sRow = sData[k];
    const keyVal = String(sRow[sKeyIdx]).trim();
    if (!keyVal) continue;
    const obj = {};
    for (let c = 0; c < sHeaders.length; c++) {
      if (c !== sKeyIdx) {
        obj[sHeaders[c]] = sRow[c] !== undefined ? sRow[c] : '';
      }
    }
    map[keyVal] = obj;
  }
  return map;
}

/**
 * CSV出力ログ記録ハンドラ
 */
function handleLogCsv(userId, userPass, count, condition, callback) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('アクセスログ');

  if (!logSheet) {
    return buildResponse({ success: false, message: 'シート構成が不正です。' }, callback);
  }

  const auth = authenticateTeacher(userId, userPass);
  if (!auth) {
    return buildResponse({ success: false, message: '認証に失敗しました。' }, callback);
  }

  const nowFormatted = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
  const countText = `${count}件出力`;
  logSheet.appendRow([nowFormatted, 'CSV出力', auth.teacher.id, auth.teacher.name, condition || '条件なし', countText]);

  return buildResponse({ success: true }, callback);
}

function formatSearchValue(fieldName, val) {
  if (val === undefined || val === null || val === '') return '';
  if (fieldName.includes('生年月日') || fieldName.includes('日付') || fieldName.includes('日')) {
    if (!isNaN(val) && Number(val) > 30000 && Number(val) < 60000) {
      const excelEpoch = new Date(1899, 11, 30);
      const jsDate = new Date(excelEpoch.getTime() + Number(val) * 24 * 60 * 60 * 1000);
      const y = jsDate.getFullYear();
      const m = String(jsDate.getMonth() + 1).padStart(2, '0');
      const d = String(jsDate.getDate()).padStart(2, '0');
      return `${y}/${m}/${d}`;
    }
    const parsedDate = new Date(val);
    if (!isNaN(parsedDate.getTime()) && String(val).length > 7 && !/^\d+$/.test(String(val))) {
      const y = parsedDate.getFullYear();
      const m = String(parsedDate.getMonth() + 1).padStart(2, '0');
      const d = String(parsedDate.getDate()).padStart(2, '0');
      return `${y}/${m}/${d}`;
    }
  }
  return String(val).trim();
}

function buildResponse(obj, callback) {
  const jsonStr = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + jsonStr + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  } else {
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }
}