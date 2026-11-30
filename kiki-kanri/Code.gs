// ============================================================
// ビューフィールド 貸出管理アプリ — バックエンド
// ============================================================

const VERSION  = 'v1.16.2';
const SHEET_ID      = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
const AUTH_SHEET_ID = PropertiesService.getScriptProperties().getProperty('AUTH_SHEET_ID');
// SHEET_ID / AUTH_SHEET_ID / LINEWORKS_WEBHOOK はスクリプトプロパティで管理
const APP_NAME           = 'lending';
const CACHE_TTL_SESSION  = 60; // 権限剥奪・ログアウトを最大1分で反映
const ss = SpreadsheetApp.openById(SHEET_ID);

// ─── セッション検証 ──────────────────────────────────────────
// beaufield-auth の sessions シートでトークンを照合する
// CacheService で 15 分間キャッシュしてシート読み込みを削減
// 戻り値: { valid: true, user_id, role } または { valid: false }
function validateSession(token) {
  if (!token) return { valid: false };

  const cache    = CacheService.getScriptCache();
  // v2: アプリ権限を含む結果だけをキャッシュする。旧キャッシュはキーを分けて無効化する。
  const cacheKey = 'sess_lending_v2_' + token.slice(-32);
  const cached   = cache.get(cacheKey);
  if (cached !== null) {
    try { return JSON.parse(cached); } catch(e) {}
  }

  try {
    const authSs = SpreadsheetApp.openById(AUTH_SHEET_ID);
    const sh     = authSs.getSheetByName('sessions');
    if (!sh) return { valid: false };

    const data = sh.getDataRange().getValues();
    const now  = Date.now();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === token) {
        if (Number(data[i][2]) < now) return { valid: false };

        const userId = String(data[i][1]);
        const users = authSs.getSheetByName('users').getDataRange().getValues();
        const userRow = users.find(function(row, idx) {
          return idx > 0 && String(row[0]) === userId;
        });
        if (!userRow || !(userRow[3] === true || userRow[3] === 'TRUE')) {
          return { valid: false };
        }

        const roles = authSs.getSheetByName('user_app_roles').getDataRange().getValues();
        let role = '';
        for (let j = 1; j < roles.length; j++) {
          if (String(roles[j][0]) === userId && String(roles[j][1]) === APP_NAME) {
            role = String(roles[j][2] || '');
            break;
          }
        }
        if (!role || role === 'none') return { valid: false };

        const isAdmin = userRow[5] === true || userRow[5] === 'TRUE';
        const r = {
          valid: true,
          user_id: userId,
          name: String(userRow[1] || userId),
          role: role,
          is_admin: isAdmin
        };
        cache.put(cacheKey, JSON.stringify(r), CACHE_TTL_SESSION);
        return r;
      }
    }
  } catch(e) {
    Logger.log('validateSession error: ' + e);
    // Google側の一時障害を「ログイン切れ」と区別して返す（画面は入力を残して再試行を案内する）。
    return { valid: false, error: 'AUTH_UNAVAILABLE' };
  }

  // Google側の一時障害を「無効なセッション」として負キャッシュしない。
  return { valid: false };
}

// ─── レスポンスヘルパー ─────────────────────────────────────
function _respond(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── エントリーポイント（POST） ───────────────────────────────
function doPost(e) {
  try {
    const action = e.parameter.action;
    const data   = JSON.parse(e.parameter.data);
    const token  = e.parameter.session_token || '';

    // ログイン入口はポータルに統一し、貸出管理APIは全操作でセッションと明示ロールを必須にする。
    const auth = validateSession(token);
    if (!auth.valid) {
      return _respond({ status: 'error', error: auth.error === 'AUTH_UNAVAILABLE' ? 'AUTH_UNAVAILABLE' : 'SESSION_INVALID' });
    }
      // uploadImage は貸出登録（営業が使う）からも呼ばれるため管理者限定にしない。
      // 代わりに uploadImage 側で MIME・サイズ・実体を検証する。
      // v1.14.0: 新しい商品の追加（registerDevice）は営業にも許可する。既存行は変更せず、
      // 印刷済みで未使用のラベルにだけ紐付ける。既存商品の編集・廃棄・ラベル発行は管理者のまま。
      const adminActions = [
        'saveDevice', 'saveDeviceStatus', 'getDeviceStatusResult', 'saveSalesRep', 'deleteSalesRep',
        'saveMaker', 'deleteMaker', 'issueLabel', 'getLabelIssuance',
        'updatePrintStatus', 'assignLabel'
      ];
      const role = String(auth.role || '').toLowerCase();
      const canAdmin = auth.is_admin === true || ['admin', 'manager'].includes(role);
      // 営業が新規商品登録の途中で新しいメーカーを追加する場合だけ、メーカーの「新規追加」を許可する。
      const salesAddsMaker = action === 'saveMaker' && data && !data.id;
      if (adminActions.includes(action) && !canAdmin && !salesAddsMaker) {
        return _respond({ status: 'error', error: 'FORBIDDEN' });
      }

      // 操作者名はクライアント入力を信用せず、検証済みセッションから確定する。
      const actorName = auth.name || auth.user_id;
      if (action === 'saveLoan' && data) data.registeredBy = actorName;
      if (action === 'saveLoanTransaction' && data && data.loan) data.loan.registeredBy = actorName;

    let result;
    if      (action === 'saveDevice')          result = saveDevice(data);
    else if (action === 'saveDeviceStatus')    result = saveDeviceStatus(data, auth);
    else if (action === 'getDeviceStatusResult') result = processDeviceStatus_(data, auth, true);
    else if (action === 'getAllData')          result = getAllData(canAdmin);
    else if (action === 'saveLoan')            result = saveLoan(data);
    else if (action === 'registerDevice')      result = registerDevice(data);
    else if (action === 'saveLoanTransaction') result = finishLoanNotification_(saveLoanTransaction(data, auth));
    else if (action === 'checkLoanNotification') result = processLoanNotification_(data);
    else if (action === 'saveSalesRep')        result = saveSalesRep(data);
    else if (action === 'deleteSalesRep')      result = deleteSalesRep(data.id);
    else if (action === 'uploadImage')         result = uploadImage(data);
    else if (action === 'saveMaker')           result = saveMaker(data);
    else if (action === 'deleteMaker')         result = deleteMaker(data.id);
    else if (action === 'issueLabel')          result = issueLabel(data);
    else if (action === 'getLabelIssuance')    result = getLabelIssuance(data);
    else if (action === 'updatePrintStatus')   result = updatePrintStatus(data);
    else if (action === 'assignLabel')         result = assignLabel(data);
    else if (action === 'extendDueDate')       result = finishLoanNotification_(extendDueDate(data, auth));
    else if (action === 'notify')              result = notify(data);
    else result = { error: 'Unknown action: ' + action };

    return _respond({ status: 'ok', result });
  } catch(err) {
    Logger.log('doPost error: ' + err);
    return _respond({ status: 'error', error: 'INTERNAL_ERROR' });
  }
}

// ─── エントリーポイント（GET） ───────────────────────────────
function doGet(e) {
  return _respond({ status: 'error', error: 'USE_POST' });
}

// ─── 全データ取得（起動時に呼ばれる） ────────────────────────
function getAllData(canAdmin) {
  // 照会で確定済みの履歴を返したときは、機器もその書き込み以降の状態を読む。
  const history  = getSheet('LoanLog');
  const loans    = history.filter(row => !isDeviceStatusRecord_(row.type));
  const deviceStatusHistory = canAdmin ? history.filter(row => isDeviceStatusRecord_(row.type)) : [];
  const devices  = getSheet('DeviceMaster');
  const reps     = getSheet('SalesRep');
  const makers   = getSheet('MakerMaster');
  const labels   = getSheet('LabelPool');
  const lastIssued = canAdmin ? labels.reduce((latest, label) => {
    if (!label.issueRequestId || labelNumber_(label.labelId) <= labelNumber_(latest?.labelId)) return latest;
    return label;
  }, null) : null;
  const lastLabelIssue = lastIssued ? labelIssueSummary_(labels.filter(l => l.issueRequestId === lastIssued.issueRequestId)) : null;
  labels.forEach(label => { delete label.issueRequestId; });
  reps.forEach(rep => { delete rep.createRequestId; });
  const lastChangeIds = new Map();
  history.forEach(row => {
    if (isDeviceStateChange_(String(row.type).trim())) lastChangeIds.set(String(row.deviceId), String(row.id ?? ''));
  });
  devices.forEach(device => { device.statusRevision = lastChangeIds.get(String(device.id)) || ''; });
  return { devices, loans, salesReps: reps, makers, labels, lastLabelIssue, deviceStatusHistory,
    protectedDeviceWrites: true, verifiedDeviceEdits: true };
}

// ─── 汎用シート取得（ヘッダー付き配列をオブジェクト配列に変換） ─
// ヘッダー名はトリムして使用（余分なスペースによるキー不一致を防止）
// Date オブジェクトは YYYY-MM-DD 文字列に変換（日本時間基準）
function getSheet(name) {
  return sheetRecords_(ss.getSheetByName(name).getDataRange().getValues());
}

function sheetRecords_(data) {
  if (data.length <= 1) return [];
  const headers = data[0].map(h => String(h).trim());
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      const val = row[i];
      obj[h] = val instanceof Date
        ? Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy-MM-dd')
        : val;
    });
    return obj;
  });
}

// ─── 商品登録トランザクション（機器とラベルを一緒に保存） ───────
function registerDevice(data) {
  const input = data && data.device;
  const labelId = String(data && data.labelId || '').trim().toUpperCase();
  const name = String(input && input.name || '').trim();
  if (!input || !labelId || !name || String(input.labelId || '').trim().toUpperCase() !== labelId) {
    return { success: false, error: 'INVALID_REQUEST' };
  }

  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return { success: false, error: 'BUSY' }; }
  try {
    const devSheet = ss.getSheetByName('DeviceMaster');
    const labelSheet = ss.getSheetByName('LabelPool');
    const devRows = devSheet.getDataRange().getValues();
    const labelRows = labelSheet.getDataRange().getValues();
    const devHeaders = devRows[0].map(h => String(h).trim());
    const labelHeaders = labelRows[0].map(h => String(h).trim());
    const fields = ['name', 'type', 'maker', 'notes', 'makerReturnDueDate', 'imageUrl', 'imageUrl2', 'imageUrl3'];
    if (!['id', 'labelId', 'name', 'type', 'status'].every(h => devHeaders.includes(h)) ||
        !['labelId', 'status', 'assignedAt', 'deviceId'].every(h => labelHeaders.includes(h)) ||
        fields.some(h => input[h] && !devHeaders.includes(h))) {
      return { success: false, error: 'SCHEMA_MISMATCH' };
    }
    const devIdCol = devHeaders.indexOf('id');
    const deviceLabelCol = devHeaders.indexOf('labelId');
    const labelIdCol = labelHeaders.indexOf('labelId');
    const statusCol = labelHeaders.indexOf('status');
    const assignedDeviceCol = labelHeaders.indexOf('deviceId');
    const labelIndex = labelRows.findIndex((row, i) => i > 0 && String(row[labelIdCol]).trim().toUpperCase() === labelId);
    const existingRow = devRows.find((row, i) => i > 0 && String(row[deviceLabelCol]).trim().toUpperCase() === labelId);
    const label = labelRows[labelIndex];
    if (existingRow && label && label[statusCol] === '割当済' && String(label[assignedDeviceCol]) === String(existingRow[devIdCol])) {
      // 応答が途切れた場合、同じラベルと入力内容なら保存済みの行を返す。
      const device = {};
      devHeaders.forEach((h, i) => {
        const value = existingRow[i];
        device[h] = value instanceof Date ? Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd') : value;
      });
      if (fields.every(h => String(device[h] || '') === String(input[h] || ''))) {
        return { success: true, replayed: true, device: device };
      }
    }
    if (existingRow || !label || label[statusCol] !== '印刷済' || label[assignedDeviceCol]) {
      return { success: false, error: 'LABEL_UNAVAILABLE' };
    }

    const ids = new Set(devRows.slice(1).map(row => String(row[devIdCol])));
    let id = Date.now();
    while (ids.has(String(id))) id++;
    const date = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    const device = Object.assign({}, input, { id: id, name: name, labelId: labelId, status: '社内', createdAt: date, updatedAt: date });
    const assignments = { status: '割当済', assignedAt: date, deviceId: id };
    const requests = Object.keys(assignments).map(function(field) {
      const col = labelHeaders.indexOf(field);
      return {updateCells: {range: {sheetId: labelSheet.getSheetId(), startRowIndex: labelIndex,
        endRowIndex: labelIndex + 1, startColumnIndex: col, endColumnIndex: col + 1},
        rows: [{values: [lendingCell_(assignments[field])]}], fields: 'userEnteredValue'}};
    });
    requests.push({appendCells: {sheetId: devSheet.getSheetId(),
      rows: [{values: devHeaders.map(h => lendingCell_(device[h]))}], fields: 'userEnteredValue'}});
    if (!applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
    return { success: true, device: device };
  } finally { lock.releaseLock(); }
}

// ─── 貸出・返却・期限延長のトランザクション ─
// フロントエンドから1回のリクエストで完結させ、通信往復を削減する
function saveLoanTransaction(data, auth) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return {success: false, error: 'BUSY'}; }
  try {
    if (!data || !data.device || !data.loan || !auth || !auth.valid) return {success: false, error: 'INVALID_REQUEST'};
    const devSheet = ss.getSheetByName('DeviceMaster');
    const devRows = devSheet.getDataRange().getValues();
    const devHeaders = devRows[0].map(function(v) { return String(v).trim(); });
    const idCol = devHeaders.indexOf('id');
    const index = devRows.findIndex(function(row, i) { return i > 0 && String(row[idCol]) === String(data.device.id); });
    if (idCol < 0 || index < 1 || String(data.loan.deviceId) !== String(data.device.id)) return {success: false, error: 'NOT_FOUND'};
    const device = {};
    devHeaders.forEach(function(h, i) {
      const v = devRows[index][i];
      device[h] = v instanceof Date ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd') : v;
    });
    const loanSheet = ss.getSheetByName('LoanLog');
    const loanRows = loanSheet.getDataRange().getValues();
    const loanHeaders = loanRows[0].map(function(v) { return String(v).trim(); });
    if (!loanHeaders.includes('id') || !loanHeaders.includes('deviceId') || !loanHeaders.includes('type')) return {success: false, error: 'SCHEMA_MISMATCH'};
    const lastChange = lastDeviceRecord_(loanRows, loanHeaders, device.id, isDeviceStateChange_);
    device.statusRevision = String(lastChange?.[loanHeaders.indexOf('id')] ?? '');
    const type = data.loan.type;
    const previousDueDate = String(data.loan.oldDueDate || '').trim().replace(/\//g, '-');
    const requested = Object.assign({}, data.loan);
    const rid = String(data.requestId || '').trim();
    if (rid && !/^[A-Za-z0-9-]{8,100}$/.test(rid)) return {success: false, error: 'INVALID_REQUEST'};
    if (type === '延長') {
      if (!rid || !lendingDate_(requested.returnDueDate)) return {success: false, error: 'INVALID_REQUEST'};
      if (!['date', 'loanTo', 'returnDueDate', 'notes'].every(h => loanHeaders.includes(h))) return {success: false, error: 'SCHEMA_MISMATCH'};
      requested.notes = previousDueDate ? '変更前: ' + previousDueDate : '新規設定';
    }
    if (rid) {
      const oldRow = loanRows.find(function(row, i) { return i > 0 && String(row[loanHeaders.indexOf('id')]) === rid; });
      if (oldRow) {
        const fields = ['deviceId','type','loanTo','date','returnDueDate','notes'];
        if (type !== '延長') fields.push('salesRep');
        if (type === '貸出' && loanHeaders.includes('imageUrl')) fields.push('imageUrl');
        const same = fields.every(function(field) {
          const col = loanHeaders.indexOf(field);
          if (col < 0) return requested[field] == null || requested[field] === '';
          const value = oldRow[col] instanceof Date ? Utilities.formatDate(oldRow[col], 'Asia/Tokyo', 'yyyy-MM-dd') : oldRow[col];
          const requestedValue = field === 'imageUrl' ? requested.imageUrl || data.device.imageUrl : requested[field];
          return String(value == null ? '' : value) === String(requestedValue == null ? '' : requestedValue);
        });
        if (!same) return {success: false, error: 'REQUEST_CONFLICT'};
        const oldLoan = {}; loanHeaders.forEach(function(h, i) { oldLoan[h] = oldRow[i]; });
        return {success: true, replayed: true, device: device, loan: oldLoan};
      }
    }
    const loan = Object.assign({}, requested, {id: rid || Utilities.getUuid(),
      deviceId: device.id, labelId: device.labelId, deviceName: device.name, registeredBy: auth.name || auth.user_id});
    if (!['貸出','返却','延長'].includes(type) || !lendingDate_(loan.date)) return {success: false, error: 'INVALID_REQUEST'};
    const changes = {updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd')};
    const requests = [];
    if (type === '貸出') {
      if (String(device.status || '').trim() !== '社内') return {success: false, error: 'STATE_CONFLICT'};
      if (!String(loan.loanTo || '').trim() || !String(loan.salesRep || '').trim() ||
          (loan.returnDueDate && !lendingDate_(loan.returnDueDate))) return {success: false, error: 'INVALID_REQUEST'};
      changes.status = '貸出中'; changes.loanTo = String(loan.loanTo).trim(); changes.salesRep = String(loan.salesRep).trim();
      changes.loanDate = loan.date; changes.returnDueDate = loan.returnDueDate || '';
      loan.loanTo = changes.loanTo; loan.salesRep = changes.salesRep;
      loan.imageUrl = String(requested.imageUrl || data.device.imageUrl || '');
      if (loan.imageUrl && !/^https:\/\//i.test(loan.imageUrl)) return {success: false, error: 'INVALID_REQUEST'};
    } else if (type === '返却') {
      // 確定済みの旧リクエストは上の履歴照合で返す。新規の返却は対象貸出を指定する。
      if (typeof requested.expectedLoanId !== 'string' || typeof requested.expectedLoanDate !== 'string') {
        return {success: false, error: 'RETURN_SCREEN_OUTDATED'};
      }
      if (String(device.status || '').trim() !== '貸出中' || String(loan.loanTo || '') !== String(device.loanTo || '')) return {success: false, error: 'STATE_CONFLICT'};
      if (!matchesCurrentLoan_(loanRows, loanHeaders, device, requested)) return {success: false, error: 'STATE_CONFLICT'};
      const loanDate = String(device.loanDate || '').trim().replace(/\//g, '-');
      if (lendingDate_(loanDate) && loan.date < loanDate) return {success: false, error: 'RETURN_BEFORE_LOAN'};
      changes.status = '社内'; changes.returnDate = loan.date;
      changes.loanTo = ''; changes.returnDueDate = ''; changes.salesRep = '';
    } else {
      // 確認中に別の延長や貸出の入れ替えがあれば、古い予定日を上書きしない。
      const currentDueDate = String(device.returnDueDate || '').trim().replace(/\//g, '-');
      if (String(device.status || '').trim() !== '貸出中' ||
          String(loan.loanTo || '') !== String(device.loanTo || '') || previousDueDate !== currentDueDate) {
        return {success: false, error: 'STATE_CONFLICT'};
      }
      if (requested.expectedLoanId !== undefined && !matchesCurrentLoan_(loanRows, loanHeaders, device, requested)) {
        return {success: false, error: 'STATE_CONFLICT'};
      }
      if (loan.returnDueDate === currentDueDate) return {success: false, error: 'DATE_UNCHANGED'};
      changes.returnDueDate = loan.returnDueDate;
      loan.loanTo = device.loanTo;
      loan.salesRep = device.salesRep;
      delete loan.oldDueDate;
    }
    delete loan.expectedLoanId;
    delete loan.expectedLoanDate;
    // データ保存と通知待ちを一括で確定する。通知処理は機器の書込みロックを解放してから行う。
    loan.notificationState = 'PENDING';
    const newColumns = type === '貸出' && loan.imageUrl ? ['imageUrl', 'notificationState'] : ['notificationState'];
    addRecordColumns_(loanSheet, loanHeaders, newColumns, requests);
    // 機器名・メーカー・分類・ラベル等のマスター項目は、クライアントから受け取っても変更しない。
    requests.push(...Object.keys(changes).map(function(field) {
      const col = devHeaders.indexOf(field);
      if (col < 0) throw new Error('SCHEMA_MISMATCH');
      return {updateCells: {range: {sheetId: devSheet.getSheetId(), startRowIndex: index,
        endRowIndex: index + 1, startColumnIndex: col, endColumnIndex: col + 1},
        rows: [{values: [lendingCell_(changes[field])]}], fields: 'userEnteredValue'}};
    }));
    requests.push({appendCells: {sheetId: loanSheet.getSheetId(),
      rows: [{values: loanHeaders.map(function(h) { return lendingCell_(loan[h]); })}], fields: 'userEnteredValue'}});
    // マスターの貸出項目と履歴を、一つのSheets API batchUpdateで原子的に確定する。
    // API・権限が未設定なら更新は行われない。配備前に隔離シートで接続条件を確認する。
    if (!applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
    const savedDevice = Object.assign({}, device, changes);
    if (type !== '延長') savedDevice.statusRevision = loan.id;
    return {success: true, device: savedDevice, loan: loan};
  } finally { lock.releaseLock(); }
}

function lastDeviceRecord_(rows, headers, deviceId, includesType) {
  const deviceCol = headers.indexOf('deviceId');
  const typeCol = headers.indexOf('type');
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][deviceCol]) === String(deviceId) && includesType(String(rows[i][typeCol]).trim())) return rows[i];
  }
  return null;
}

function matchesCurrentLoan_(rows, headers, device, request) {
  const last = lastDeviceRecord_(rows, headers, device.id, type => type === '貸出' || type === '返却');
  return String(last?.[headers.indexOf('id')] ?? '') === String(request.expectedLoanId) &&
    String(request.expectedLoanDate) === String(device.loanDate || '');
}

// 既存の列を保ち、追加の列名とデータを同じ Sheets API リクエストで確定する。
function addRecordColumns_(sheet, headers, fields, requests) {
  const missing = fields.filter(field => !headers.includes(field));
  if (!missing.length) return;
  const columnIndex = headers.length;
  const sheetId = sheet.getSheetId();
  const maxColumns = sheet.getMaxColumns();
  if (maxColumns < columnIndex + missing.length) {
    requests.push({appendDimension: {sheetId, dimension: 'COLUMNS', length: columnIndex + missing.length - maxColumns}});
  }
  requests.push({updateCells: {start: {sheetId, rowIndex: 0, columnIndex},
    rows: [{values: missing.map(lendingCell_)}], fields: 'userEnteredValue'}});
  headers.push(...missing);
}

function applyLendingBatch_(requests) {
  const response = UrlFetchApp.fetch('https://sheets.googleapis.com/v4/spreadsheets/' + SHEET_ID + ':batchUpdate', {
    method: 'post', contentType: 'application/json',
    headers: {Authorization: 'Bearer ' + ScriptApp.getOAuthToken()},
    payload: JSON.stringify({requests: requests}), muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  if (status !== 200) Logger.log('貸出管理 Sheets batchUpdate HTTP ' + status);
  return status === 200;
}

// ─── 商品マスタ保存 ──────────────────────────────────────────
// v1.14.0: 既存行は「シートの最新値」を土台に、操作ごとに許可した項目だけを書き換える。
// 画面に古いデータが残っていても、貸出中の状態・貸出先・営業担当・日付を巻き戻さない。
//   _op = 'edit'        … 商品名・区分・メーカー・備考・メーカー返却期限・画像だけ
// 状態の変更は履歴を同時に保存する saveDeviceStatus が担当する。
const DEVICE_EDIT_FIELDS_ = ['name', 'type', 'maker', 'notes', 'makerReturnDueDate', 'imageUrl', 'imageUrl2', 'imageUrl3'];
const DEVICE_STATUS_MOVES_ = {
  dispose: {from: '社内', to: '廃棄', type: '廃棄', fields: ['disposalDate', 'disposeNotes', 'disposalBy']},
  makerReturn: {from: '社内', to: 'メーカー返却済', type: 'メーカー返却', fields: ['makerReturnDate', 'makerReturnNotes', 'makerReturnBy']},
  restoreDisposal: {from: '廃棄', to: '社内', type: '廃棄取消', fields: ['disposalDate', 'disposeNotes', 'disposalBy']},
  restoreMaker: {from: 'メーカー返却済', to: '社内', type: 'メーカー返却取消', fields: ['makerReturnDate', 'makerReturnNotes', 'makerReturnBy']}
};

function isDeviceStatusRecord_(type) {
  return Object.values(DEVICE_STATUS_MOVES_).some(move => move.type === type);
}

function isDeviceStateChange_(type) {
  return type === '貸出' || type === '返却' || isDeviceStatusRecord_(type);
}

function saveDeviceStatus(input, auth) {
  return processDeviceStatus_(input, auth, false);
}

function processDeviceStatus_(input, auth, checkOnly) {
  const move = input && Object.prototype.hasOwnProperty.call(DEVICE_STATUS_MOVES_, input.op) && DEVICE_STATUS_MOVES_[input.op];
  if (!move || !input.id || typeof input.expectedRevision !== 'string' || !validRequestId_(input.requestId)) {
    return {success: false, error: 'INVALID_REQUEST'};
  }
  const requestId = input.requestId;
  const restoring = move.to === '社内';
  const date = String(input.date || '');
  const operator = String(restoring ? auth.name || auth.user_id : input.operator || '').trim();
  const notes = restoring ? '' : String(input.notes || '').trim();
  if (!operator || !lendingDate_(date)) return {success: false, error: 'INVALID_REQUEST'};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return {success: false, error: 'BUSY'}; }
  try {
    const logSheet = ss.getSheetByName('LoanLog');
    const logRows = logSheet.getDataRange().getValues();
    const logHeaders = logRows[0].map(h => String(h).trim());
    if (!['id', 'deviceId', 'labelId', 'deviceName', 'type', 'date', 'notes', 'registeredBy'].every(h => logHeaders.includes(h))) {
      return {success: false, error: 'SCHEMA_MISMATCH'};
    }
    const idCol = logHeaders.indexOf('id');
    const previousRow = logRows.find((row, i) => i > 0 && String(row[idCol]) === requestId);
    const sheet = ss.getSheetByName('DeviceMaster');
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0].map(h => String(h).trim());
    if (!['id', 'status', 'updatedAt'].every(h => headers.includes(h))) {
      return {success: false, error: 'SCHEMA_MISMATCH'};
    }
    const rowIndex = rows.findIndex((row, i) => i > 0 && String(row[headers.indexOf('id')]) === String(input.id));
    if (rowIndex < 1) return {success: false, error: 'NOT_FOUND'};
    const device = sheetRecords_([headers, rows[rowIndex]])[0];
    const latest = lastDeviceRecord_(logRows, logHeaders, device.id, isDeviceStateChange_);
    device.statusRevision = String(latest?.[idCol] ?? '');
    if (previousRow) {
      const record = sheetRecords_([logHeaders, previousRow])[0];
      if (String(record.deviceId) !== String(input.id) || record.type !== move.type || record.date !== date ||
          record.notes !== notes || (!restoring && record.registeredBy !== operator)) {
        return {success: false, error: 'REQUEST_CONFLICT'};
      }
      return {success: true, device, record};
    }
    const canRetry = String(device.status || '').trim() === move.from && device.statusRevision === input.expectedRevision &&
      (input.op !== 'makerReturn' || String(device.type || '').trim() === 'メーカー借入');
    // 書込みと同じロックで元のIDと機器を照合し、読み取りだけで再試行の可否を返す。
    if (checkOnly) return {success: true, device, record: null, canRetry};
    if (!canRetry) return {success: false, error: 'STATE_CONFLICT'};
    const [dateField, notesField, operatorField] = move.fields;
    const changes = {status: move.to, updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'),
      [dateField]: restoring ? '' : date, [notesField]: notes, [operatorField]: restoring ? '' : operator};
    const record = {id: requestId, deviceId: device.id, labelId: device.labelId, deviceName: device.name,
      type: move.type, date, notes, registeredBy: operator};
    const requests = [];
    addRecordColumns_(sheet, headers, move.fields, requests);
    requests.push(...Object.keys(changes).map(field => ({updateCells: {
      start: {sheetId: sheet.getSheetId(), rowIndex, columnIndex: headers.indexOf(field)},
      rows: [{values: [lendingCell_(changes[field])]}], fields: 'userEnteredValue'}})));
    requests.push({appendCells: {sheetId: logSheet.getSheetId(),
      rows: [{values: logHeaders.map(key => lendingCell_(record[key]))}], fields: 'userEnteredValue'}});
    if (!applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
    return {success: true, device: Object.assign(device, changes, {statusRevision: requestId}), record};
  } finally { lock.releaseLock(); }
}

function saveDevice(input) {
  if (!input || typeof input !== 'object') return {success: false, error: 'INVALID_REQUEST'};
  if (input._op && input._op !== 'edit') return {success: false, error: 'DEVICE_STATUS_SCREEN_OUTDATED'};
  if (input._op !== 'edit' || !input.expected || typeof input.expected !== 'object' || Array.isArray(input.expected)) {
    return {success: false, error: 'DEVICE_EDIT_SCREEN_OUTDATED'};
  }
  if (!input.id) return {success: false, error: 'INVALID_REQUEST'};
  const owns = (object, key) => Object.prototype.hasOwnProperty.call(object, key);
  const fields = DEVICE_EDIT_FIELDS_.filter(field => owns(input, field));
  if (fields.some(field => !owns(input.expected, field) || typeof input.expected[field] !== 'string' ||
      (input[field] != null && typeof input[field] !== 'string'))) return {success: false, error: 'INVALID_REQUEST'};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return {success: false, error: 'BUSY'}; }
  try {
    const sheet = ss.getSheetByName('DeviceMaster');
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0].map(h => String(h).trim());
    if (!['id', 'updatedAt', ...fields].every(field => headers.includes(field))) {
      return {success: false, error: 'SCHEMA_MISMATCH'};
    }
    const index = rows.findIndex((row, i) => i > 0 && String(row[headers.indexOf('id')]) === String(input.id));
    if (index < 1) return {success: false, error: 'NOT_FOUND'};
    const device = sheetRecords_([headers, rows[index]])[0];
    const changes = {};
    const conflicts = [];
    fields.forEach(field => {
      const current = editableDeviceValue_(field, device[field]);
      const desired = editableDeviceValue_(field, input[field]);
      // 応答断後の再送も、すでに同じ値なら変更済みとして扱う。
      if (current === desired) return;
      if (current !== editableDeviceValue_(field, input.expected[field])) conflicts.push(field);
      else changes[field] = desired;
    });
    if (conflicts.length) return {success: false, error: 'DEVICE_EDIT_CONFLICT', conflicts};
    if (Object.keys(changes).length) {
      changes.updatedAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
      const requests = Object.keys(changes).map(field => cellUpdate_(sheet.getSheetId(), index, headers.indexOf(field), changes[field]));
      if (!applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
    }
    return {success: true, device: Object.assign(device, changes)};
  } finally { lock.releaseLock(); }
}

function editableDeviceValue_(field, value) {
  const text = String(value ?? '');
  if (field === 'makerReturnDueDate') return text.trim().split('T')[0].replace(/\//g, '-');
  return field === 'type' ? text.trim() : text;
}

function cellUpdate_(sheetId, rowIndex, columnIndex, value) {
  return {updateCells: {start: {sheetId, rowIndex, columnIndex},
    rows: [{values: [lendingCell_(value)]}], fields: 'userEnteredValue'}};
}

// ─── 貸出ログ保存 ────────────────────────────────────────────
// LINE WORKS通知はここでは送信せず、通知文言だけ組み立てて返す。
// フロントから応答後に notify アクションで後追い送信することで、登録応答を高速化する。
function saveLoan(loan) {
  // 旧画面の貸出履歴APIから、状態変更を伴わない管理者操作の履歴は追加できない。
  if (!loan || isDeviceStatusRecord_(String(loan.type || '').trim())) return {success: false, error: 'INVALID_REQUEST'};
  const sheet = ss.getSheetByName('LoanLog');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  if (!loan.id) loan.id = Date.now();
  const rowData = headers.map(h => h !== 'notificationState' && loan[h] !== undefined ? loan[h] : '');
  sheet.appendRow(rowData);

  let notifyText = null;

  // 貸出登録の通知文言
  if (loan.type === '貸出') {
    const due = loan.returnDueDate || '未設定';
    notifyText = [
      '【貸出登録】',
      '商品ID: ' + (loan.labelId || ''),
      '商品名: ' + (loan.deviceName || ''),
      '貸出先: ' + (loan.loanTo || ''),
      '返却予定日: ' + due,
      '営業担当: ' + (loan.salesRep || ''),
      '操作者: ' + (loan.registeredBy || '')
    ].join('\n');
  }

  // 返却登録の通知文言
  if (loan.type === '返却') {
    notifyText = [
      '【返却登録】',
      '商品ID: ' + (loan.labelId || ''),
      '商品名: ' + (loan.deviceName || ''),
      '返却日: ' + (loan.date || ''),
      '操作者: ' + (loan.registeredBy || '')
    ].join('\n');
  }

  return { success: true, loan, notifyText };
}

// ─── 営業担当マスタ保存 ──────────────────────────────────────
function saveSalesRep(rep) {
  return saveMasterRecord_('SalesRep', rep);
}

// 同じ担当者名はあり得るため、氏名ではなく追加時のリクエストIDで再送を照合する。
function saveMasterRecord_(sheetName, input) {
  if (!input || typeof input !== 'object') return {success: false, error: 'INVALID_REQUEST'};
  const isMaker = sheetName === 'MakerMaster';
  const resultKey = isMaker ? 'maker' : 'rep';
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return {success: false, error: 'BUSY'}; }
  try {
    const sheet = ss.getSheetByName(sheetName);
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0].map(h => String(h).trim());
    const flags = isMaker ? ['active'] : ['active', 'isSales'];
    if (!['id', 'name', ...flags].every(h => headers.includes(h))) return {success: false, error: 'SCHEMA_MISMATCH'};
    const ids = headers.indexOf('id');
    const names = headers.indexOf('name');
    const requestCol = headers.indexOf('createRequestId');
    const name = String(input.name || '').trim();
    const requestId = String(input.requestId || '');
    const requests = [];
    if (input.id) {
      const index = rows.findIndex((row, i) => i > 0 && String(row[ids]) === String(input.id));
      if (index < 1) return {success: false, error: 'NOT_FOUND'};
      const result = sheetRecords_([headers, rows[index]])[0];
      flags.forEach(flag => {
        if (typeof input[flag] !== 'boolean' || input[flag] === result[flag]) return;
        result[flag] = input[flag];
        requests.push({updateCells: {start: {sheetId: sheet.getSheetId(), rowIndex: index, columnIndex: headers.indexOf(flag)},
          rows: [{values: [lendingCell_(input[flag])]}], fields: 'userEnteredValue'}});
      });
      if (requests.length && !applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
      delete result.createRequestId;
      return {success: true, [resultKey]: result};
    }
    if (!name || name.length > 100 || (requestId && !validRequestId_(requestId))) return {success: false, error: 'INVALID_REQUEST'};
    const existing = rows.find((row, i) => i > 0 && (isMaker ?
      String(row[names]).trim() === name : requestId && requestCol >= 0 && String(row[requestCol]) === requestId));
    if (existing) {
      const record = sheetRecords_([headers, existing])[0];
      if (String(record.name).trim() !== name) return {success: false, error: 'REQUEST_CONFLICT'};
      delete record.createRequestId;
      return {success: true, [resultKey]: record, existing: true};
    }
    const used = new Set(rows.slice(1).map(row => String(row[ids])));
    let id = Date.now();
    while (used.has(String(id))) id++;
    const record = {id, name, active: true};
    if (!isMaker) {
      record.isSales = false;
      if (requestId) addRecordColumns_(sheet, headers, ['createRequestId'], requests);
    }
    requests.push({appendCells: {sheetId: sheet.getSheetId(),
      rows: [{values: headers.map(h => lendingCell_(h === 'createRequestId' ? requestId : record[h]))}],
      fields: 'userEnteredValue'}});
    if (!applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
    return {success: true, [resultKey]: record, existing: false};
  } finally { lock.releaseLock(); }
}

function deleteSalesRep(id) {
  return deleteMasterRecord_('SalesRep', id);
}

function deleteMasterRecord_(sheetName, id) {
  if (!id) return {success: false, error: 'INVALID_REQUEST'};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return {success: false, error: 'BUSY'}; }
  try {
    const sheet = ss.getSheetByName(sheetName);
    const rows = sheet.getDataRange().getValues();
    const column = rows[0].findIndex(header => String(header).trim() === 'id');
    if (column < 0) return {success: false, error: 'SCHEMA_MISMATCH'};
    const index = rows.findIndex((row, i) => i > 0 && String(row[column]) === String(id));
    if (index > 0) {
      sheet.deleteRow(index + 1);
      SpreadsheetApp.flush();
    }
    return {success: true};
  } finally { lock.releaseLock(); }
}

// ─── 画像アップロード（Google Drive） ───────────────────────
// 貸出登録（営業）からも呼ばれるため管理者限定にしない。その代わり、
// 受け取ったデータが本当に画像か・大きすぎないかをここで必ず確かめる。
const UPLOAD_MAX_BYTES = 8 * 1024 * 1024; // 原本8MB（スマホ写真は通常2〜5MB）
const UPLOAD_MIME_EXT = {
  'image/jpeg': '.jpg',
  'image/jpg' : '.jpg',
  'image/png' : '.png',
  'image/webp': '.webp',
  'image/gif' : '.gif',
  'image/heic': '.heic',
  'image/heif': '.heif'
};

function uploadImage(data) {
  if (!data || typeof data.base64 !== 'string' || !data.base64) {
    return { success: false, error: 'INVALID_IMAGE' };
  }

  // 申告MIMEは許可リストで絞る（charset等が付く場合に備えて先頭だけ見る）
  const mimeType = String(data.mimeType || '').toLowerCase().split(';')[0].trim();
  const ext = UPLOAD_MIME_EXT[mimeType];
  if (!ext) return { success: false, error: 'UNSUPPORTED_IMAGE_TYPE' };

  let bytes;
  try { bytes = Utilities.base64Decode(data.base64); }
  catch (e) { return { success: false, error: 'INVALID_IMAGE' }; }
  if (!bytes || !bytes.length) return { success: false, error: 'INVALID_IMAGE' };
  if (bytes.length > UPLOAD_MAX_BYTES) return { success: false, error: 'IMAGE_TOO_LARGE' };

  // 申告MIMEは詐称できるので、先頭バイトが実際に画像であることも確かめる
  if (!isImageBytes_(bytes)) return { success: false, error: 'INVALID_IMAGE' };

  // ファイル名はクライアント入力を使わず、サーバー側で組み立てる
  const fileName = 'loan_'
    + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss') + '_'
    + Utilities.getUuid().slice(0, 8) + ext;

  const folder = getOrCreateFolder('貸出管理_画像');
  const file = folder.createFile(Utilities.newBlob(bytes, mimeType, fileName));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const imageUrl = 'https://drive.google.com/uc?export=view&id=' + file.getId();
  return { success: true, imageUrl };
}

// 先頭バイトのシグネチャで画像かどうかを判定する
// base64Decode は符号付きバイトを返すため、比較前に & 0xff で符号を落とす
function isImageBytes_(b) {
  const at = function(i) { return b.length > i ? (b[i] & 0xff) : -1; };
  // JPEG: FF D8 FF
  if (at(0) === 0xff && at(1) === 0xd8 && at(2) === 0xff) return true;
  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (at(0) === 0x89 && at(1) === 0x50 && at(2) === 0x4e && at(3) === 0x47 &&
      at(4) === 0x0d && at(5) === 0x0a && at(6) === 0x1a && at(7) === 0x0a) return true;
  // GIF: 'GIF8'
  if (at(0) === 0x47 && at(1) === 0x49 && at(2) === 0x46 && at(3) === 0x38) return true;
  // WebP: 'RIFF' + 4バイト長 + 'WEBP'
  if (at(0) === 0x52 && at(1) === 0x49 && at(2) === 0x46 && at(3) === 0x46 &&
      at(8) === 0x57 && at(9) === 0x45 && at(10) === 0x42 && at(11) === 0x50) return true;
  // HEIC / HEIF: 5〜8バイト目が 'ftyp'
  if (at(4) === 0x66 && at(5) === 0x74 && at(6) === 0x79 && at(7) === 0x70) return true;
  return false;
}

function getOrCreateFolder(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}

// ─── メーカーマスタ保存 ──────────────────────────────────────
function saveMaker(maker) {
  return saveMasterRecord_('MakerMaster', maker);
}

function deleteMaker(id) {
  return deleteMasterRecord_('MakerMaster', id);
}

// ============================================================
// ─── LabelPool（ラベル管理）────────────────────────────────
// ============================================================

const LABEL_POOL_FIELDS_ = ['id', 'labelId', 'status', 'issuedAt', 'printedAt', 'assignedAt', 'deviceId'];
const LABEL_ISSUE_MAX_ = 200;

function labelNumber_(labelId) {
  const match = /^BF-(\d+)$/.exec(String(labelId || '').trim().toUpperCase());
  return match ? Number(match[1]) : 0;
}

function labelIssueSummary_(labels) {
  const ordered = labels.slice().sort((a, b) => labelNumber_(a.labelId) - labelNumber_(b.labelId));
  return {
    issued: ordered.length,
    startLabelId: ordered[0].labelId,
    endLabelId: ordered[ordered.length - 1].labelId,
    issuedAt: ordered[0].issuedAt
  };
}

function validLabelIssue_(data) {
  return data && typeof data.requestId === 'string' && /^[A-Za-z0-9-]{8,100}$/.test(data.requestId) &&
    Number.isInteger(data.count) && data.count >= 1 && data.count <= LABEL_ISSUE_MAX_;
}

function labelIssueResult_(labels, requestId) {
  const records = labels.map(label => {
    const record = {};
    LABEL_POOL_FIELDS_.forEach(field => { record[field] = label[field]; });
    return record;
  });
  return Object.assign({success: true, found: true, requestId, labels: records}, labelIssueSummary_(records));
}

function getLabelIssuance(data) {
  if (!validLabelIssue_(data)) return {success: false, error: 'INVALID_REQUEST'};
  return findLabelIssuance_(getSheet('LabelPool'), data);
}

function findLabelIssuance_(records, data) {
  const labels = records.filter(label => label.issueRequestId === data.requestId);
  if (!labels.length) return {success: true, found: false};
  if (labels.length !== data.count) return {success: false, error: 'LABEL_ISSUE_CONFLICT'};
  return labelIssueResult_(labels, data.requestId);
}

function issueLabel(data) {
  if (!data?.requestId) return {success: false, error: 'LABEL_SCREEN_OUTDATED'};
  if (!validLabelIssue_(data)) return {success: false, error: 'INVALID_REQUEST'};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return {success: false, error: 'BUSY'}; }
  try {
    const sheet = ss.getSheetByName('LabelPool');
    const rows = sheet.getDataRange().getValues();
    // 同じ発行IDをロック内で照合し、応答が途切れた場合は確定済みの番号を返す。
    const previous = findLabelIssuance_(sheetRecords_(rows), data);
    if (!previous.success || previous.found) return previous;

    const oldHeaders = rows[0].map(h => String(h).trim());
    const blank = rows.length === 1 && oldHeaders.every(h => !h);
    if (!blank && !LABEL_POOL_FIELDS_.every(h => oldHeaders.includes(h))) return {success: false, error: 'SCHEMA_MISMATCH'};
    const headers = blank ? LABEL_POOL_FIELDS_.slice() : oldHeaders.slice();
    const addIssueColumn = !headers.includes('issueRequestId');
    if (addIssueColumn) headers.push('issueRequestId');
    const numberCol = headers.indexOf('labelId');
    const idCol = headers.indexOf('id');
    const existing = rows.slice(1);
    const maxNumber = existing.reduce((max, row) => Math.max(max, labelNumber_(row[numberCol])), 0);
    if (!Number.isSafeInteger(maxNumber + data.count)) return {success: false, error: 'LABEL_NUMBER_LIMIT'};
    const usedIds = new Set(existing.map(row => String(row[idCol])));
    const date = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    const labels = [];
    let id = Date.now();
    for (let i = 1; i <= data.count; i++) {
      while (usedIds.has(String(id))) id++;
      labels.push({id: id++, labelId: 'BF-' + String(maxNumber + i).padStart(5, '0'), status: '未印刷',
        issuedAt: date, printedAt: '', assignedAt: '', deviceId: ''});
    }

    const sheetId = sheet.getSheetId();
    const requests = [];
    // 既存の列はそのまま使い、発行IDの列は初回発行と同じ一括更新で追加する。
    if (addIssueColumn) {
      const maxColumns = sheet.getMaxColumns();
      if (maxColumns < headers.length) {
        requests.push({appendDimension: {sheetId, dimension: 'COLUMNS', length: headers.length - maxColumns}});
      }
      const startColumnIndex = blank ? 0 : oldHeaders.length;
      requests.push({updateCells: {start: {sheetId, rowIndex: 0, columnIndex: startColumnIndex},
        rows: [{values: headers.slice(startColumnIndex).map(lendingCell_)}], fields: 'userEnteredValue'}});
    }
    requests.push({appendCells: {sheetId, rows: labels.map(label => ({values: headers.map(h =>
      lendingCell_(h === 'issueRequestId' ? data.requestId : label[h]))})), fields: 'userEnteredValue'}});
    if (!applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
    return labelIssueResult_(labels, data.requestId);
  } finally { lock.releaseLock(); }
}

// CSVの番号一覧だけを更新する。旧画面の一括印刷済み操作は受け付けない。
function updatePrintStatus(data) {
  const ids = data?.csvLabelIds;
  if (!Array.isArray(ids) || !ids.length) return {success: false, error: 'LABEL_EXPORT_REQUIRED'};
  const targets = new Set(ids);
  if (targets.size !== ids.length || ids.some(id => typeof id !== 'string' || !/^BF-\d+$/.test(id))) {
    return {success: false, error: 'INVALID_REQUEST'};
  }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return {success: false, error: 'BUSY'}; }
  try {
    const sheet = ss.getSheetByName('LabelPool');
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0].map(h => String(h).trim());
    const labelCol = headers.indexOf('labelId');
    const statusCol = headers.indexOf('status');
    const printedCol = headers.indexOf('printedAt');
    if ([labelCol, statusCol, printedCol].includes(-1)) return {success: false, error: 'SCHEMA_MISMATCH'};
    const seen = new Set();
    const labels = [];
    const changes = [];
    const date = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    for (let i = 1; i < rows.length; i++) {
      const labelId = String(rows[i][labelCol] || '').trim().toUpperCase();
      if (!targets.has(labelId)) continue;
      const status = String(rows[i][statusCol] || '').trim();
      if (seen.has(labelId) || !['未印刷', '印刷済', '割当済'].includes(status)) {
        return {success: false, error: 'LABEL_PRINT_CONFLICT'};
      }
      seen.add(labelId);
      if (status === '未印刷') {
        changes.push(i);
        labels.push({labelId, status: '印刷済', printedAt: date});
      } else {
        labels.push({labelId, status});
      }
    }
    if (seen.size !== targets.size) return {success: false, error: 'LABEL_PRINT_CONFLICT'};
    if (changes.length) {
      const sheetId = sheet.getSheetId();
      const groups = [];
      // 連続した対象行をまとめ、対象外の行・列には触らない。
      changes.forEach(i => {
        const last = groups[groups.length - 1];
        if (!last || last.end !== i) groups.push({start: i, end: i + 1});
        else last.end++;
      });
      const requests = groups.reduce((out, group) => {
        [[statusCol, '印刷済'], [printedCol, date]].forEach(([columnIndex, value]) => {
          out.push({updateCells: {start: {sheetId, rowIndex: group.start, columnIndex},
            rows: Array.from({length: group.end - group.start}, () => ({values: [lendingCell_(value)]})),
            fields: 'userEnteredValue'}});
        });
        return out;
      }, []);
      if (!applyLendingBatch_(requests)) return {success: false, error: 'WRITE_FAILED'};
    }
    return {success: true, updated: changes.length, alreadyProcessed: labels.length - changes.length, labels};
  } finally { lock.releaseLock(); }
}

// ラベル割当済みにする
// data: { labelId: 'BF-00001', deviceId: 機器ID }
// 商品登録成功後に呼ばれ、ラベルのstatusを「印刷済」→「割当済」に更新する
function assignLabel(data) {
  const sheet = ss.getSheetByName('LabelPool');
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const labelIdCol  = headers.indexOf('labelId');
  const statusCol   = headers.indexOf('status');
  const assignedCol = headers.indexOf('assignedAt');
  const deviceIdCol = headers.indexOf('deviceId');

  const today = new Date().toISOString().split('T')[0];

  for (let i = 1; i < rows.length; i++) {
    if (rows[i][labelIdCol] === data.labelId) {
      sheet.getRange(i + 1, statusCol + 1).setValue('割当済');
      sheet.getRange(i + 1, assignedCol + 1).setValue(today);
      if (data.deviceId) {
        sheet.getRange(i + 1, deviceIdCol + 1).setValue(data.deviceId);
      }
      return { success: true, labelId: data.labelId };
    }
  }

  // 対象ラベルが見つからない場合はエラーを返す
  return { success: false, error: 'ラベルが見つかりません: ' + data.labelId };
}

// ─── 返却予定日延長 ──────────────────────────────────────────
// 公開済みの旧画面を開いたままでも、履歴と予定日を同時に更新する。
function extendDueDate(data, auth) {
  if (!data) return {success: false, error: 'INVALID_REQUEST'};
  return saveLoanTransaction({
    requestId: Utilities.getUuid(),
    device: {id: data.deviceId},
    loan: {
      deviceId: data.deviceId,
      type: '延長',
      loanTo: data.loanTo || '',
      date: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'),
      oldDueDate: data.oldDueDate || '',
      returnDueDate: data.newDueDate
    }
  }, auth);
}

// ─── 貸出履歴を使った LINE WORKS 通知 ──────────────────────
function finishLoanNotification_(result) {
  if (!result?.success || result.loan?.notificationState !== 'PENDING') return result;
  try {
    const loan = result.loan;
    const notification = processLoanNotification_({requestId: loan.id, deviceId: loan.deviceId});
    if (notification.success) loan.notificationState = notification.state;
  } catch (e) {
    // 通知処理の失敗で、確定済みの貸出を保存エラーにしない。
    Logger.log('貸出通知の結果を取得できませんでした');
  }
  return result;
}

function processLoanNotification_(input) {
  if (!input?.deviceId || !validRequestId_(input.requestId)) return {success:false, error:'INVALID_REQUEST'};
  const lockedUpdate = function(update) {
    const lock = LockService.getScriptLock();
    try { lock.waitLock(10000); } catch (e) { return {success:false, error:'BUSY'}; }
    try {
      const sheet = ss.getSheetByName('LoanLog');
      const rows = sheet.getDataRange().getValues();
      const headers = rows[0].map(h => String(h).trim());
      const idCol = headers.indexOf('id');
      const deviceCol = headers.indexOf('deviceId');
      const row = rows.findIndex((values, i) => i > 0 && String(values[idCol]) === input.requestId &&
        String(values[deviceCol]) === String(input.deviceId));
      if (row < 1) return {success:false, error:'NOT_FOUND'};
      const loan = sheetRecords_([headers, rows[row]])[0];
      if (!['貸出', '返却', '延長'].includes(loan.type)) return {success:false, error:'NOT_FOUND'};
      const column = headers.indexOf('notificationState');
      return update(loan, function(state) {
        sheet.getRange(row + 1, column + 1).setValue(state);
        SpreadsheetApp.flush();
      });
    } finally { lock.releaseLock(); }
  };
  const claimed = lockedUpdate(function(loan, setState) {
    const state = loan.notificationState || '';
    if (state !== 'PENDING' && !(state === 'FAILED' && input.retry === true)) return {success:true, state};
    // 送信前に担当を確定する。別の端末から同時に照会しても送信は一度だけ。
    setState('SENDING');
    return {success:true, state:'SENDING', loan};
  });
  if (!claimed.loan) return claimed;

  const loan = claimed.loan;
  const before = /^変更前: (\d{4}-\d{2}-\d{2})$/.exec(String(loan.notes || ''))?.[1] || '';
  const state = sendLineWorksMessage(lendingNotice_(loan, before));
  // 応答が確認できない場合や実行中に停止した場合は、重複防止のため自動再送しない。
  return lockedUpdate(function(current, setState) {
    if (current.notificationState !== 'SENDING') return {success:true, state:current.notificationState || ''};
    setState(state);
    return {success:true, state};
  });
}

// 旧貸出履歴APIを使う画面の通知。現在の貸出・返却・延長では上のID付き処理を使う。
function notify(data) {
  const text = data && String(data.text || '');
  if (!text) return { success: false };
  const allowedPrefixes = ['【貸出登録】', '【返却登録】', '【返却期限延長】'];
  if (text.length > 2000 || !allowedPrefixes.some(function(prefix) { return text.indexOf(prefix) === 0; })) {
    throw new Error('通知内容が許可されていません');
  }
  sendLineWorksMessage(text);
  return { success: true };
}

// ─── LINE WORKS通知 ────────────────────────────────────────
function sendLineWorksMessage(text) {
  try {
    const webhookUrl = PropertiesService.getScriptProperties().getProperty('LINEWORKS_WEBHOOK');
    if (!webhookUrl) { Logger.log('LINEWORKS_WEBHOOKが未設定です'); return 'FAILED'; }
    const response = UrlFetchApp.fetch(webhookUrl, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ body: { text: text } }),
      muteHttpExceptions: true,
      followRedirects: false,
    });
    const code = response.getResponseCode();
    // Incoming Webhook の200は受付成功。400と429はリクエストが拒否された場合に返る。
    if (code === 200) return 'SENT';
    Logger.log('LINE WORKS通知 HTTP ' + code);
    return [400, 429].includes(code) ? 'FAILED' : 'UNKNOWN';
  } catch(e) {
    Logger.log('LINE WORKS通知の応答を確認できませんでした');
    return 'UNKNOWN';
  }
}

// ─── 週次レポート（毎週火曜9:00にトリガー登録） ─────────────
// ① 返却期限超過 ② 7日以内に期限 ③ 返却期限未設定 ④ メーカー返却期限超過 をLINE WORKSに通知する
function sendWeeklyReport() {
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const limitDate = new Date();
  limitDate.setDate(limitDate.getDate() + 7);
  const limitStr = Utilities.formatDate(limitDate, 'Asia/Tokyo', 'yyyy-MM-dd');

  // DeviceMasterを取得し、各フィールドを正規化する
  // - status: 余分なスペースを除去（手動編集で混入しやすい）
  // - returnDueDate / makerReturnDueDate: DateオブジェクトはYYYY-MM-DD変換、スラッシュ区切りはハイフンに統一
  //   （'2026/03/01' < '2026-04-21' が文字コード順でfalseになるため比較が狂う）
  const devices = getSheet('DeviceMaster').map(function(d) {
    if (d.status !== undefined) d.status = String(d.status).trim();
    if (d.returnDueDate instanceof Date) {
      d.returnDueDate = Utilities.formatDate(d.returnDueDate, 'Asia/Tokyo', 'yyyy-MM-dd');
    } else if (d.returnDueDate) {
      d.returnDueDate = String(d.returnDueDate).trim().replace(/\//g, '-');
    }
    if (d.makerReturnDueDate instanceof Date) {
      d.makerReturnDueDate = Utilities.formatDate(d.makerReturnDueDate, 'Asia/Tokyo', 'yyyy-MM-dd');
    } else if (d.makerReturnDueDate) {
      d.makerReturnDueDate = String(d.makerReturnDueDate).trim().replace(/\//g, '-');
    }
    return d;
  });

  // ① 期限超過（返却期限が今日より前）
  const overdue = devices.filter(function(d) {
    return d.status === '貸出中' && d.returnDueDate && d.returnDueDate < todayStr;
  }).sort(function(a, b) { return a.returnDueDate.localeCompare(b.returnDueDate); });

  // ② 7日以内に期限（今日〜7日以内）
  const soon = devices.filter(function(d) {
    return d.status === '貸出中' && d.returnDueDate && d.returnDueDate >= todayStr && d.returnDueDate <= limitStr;
  }).sort(function(a, b) { return a.returnDueDate.localeCompare(b.returnDueDate); });

  // ③ 返却期限未設定
  const noDate = devices.filter(function(d) {
    return d.status === '貸出中' && !d.returnDueDate;
  });

  // ④ メーカー返却期限超過（メーカー借入商品で、廃棄・返却済以外）
  const makerOverdue = devices.filter(function(d) {
    return d.type === 'メーカー借入'
      && d.makerReturnDueDate
      && d.makerReturnDueDate < todayStr
      && d.status !== '廃棄'
      && d.status !== 'メーカー返却済';
  }).sort(function(a, b) { return a.makerReturnDueDate.localeCompare(b.makerReturnDueDate); });

  // すべて該当なしなら簡易通知
  if (overdue.length === 0 && soon.length === 0 && noDate.length === 0 && makerOverdue.length === 0) {
    sendLineWorksMessage('【週次レポート】要確認の貸出商品はありません。');
    return;
  }

  var msg = '【週次レポート】貸出状況確認（' + todayStr + '）';

  if (overdue.length > 0) {
    msg += '\n\n■ 返却期限超過（' + overdue.length + '件）';
    overdue.forEach(function(d, i) {
      msg += '\n' + (i + 1) + '. [' + (d.labelId || d.id) + '] ' + d.name;
      msg += '\n　貸出先: ' + (d.loanTo || '未設定') + ' / 期限: ' + d.returnDueDate;
      if (d.salesRep) msg += ' / ' + d.salesRep;
    });
  }

  if (soon.length > 0) {
    msg += '\n\n■ もうすぐ期限・7日以内（' + soon.length + '件）';
    soon.forEach(function(d, i) {
      msg += '\n' + (i + 1) + '. [' + (d.labelId || d.id) + '] ' + d.name;
      msg += '\n　貸出先: ' + (d.loanTo || '未設定') + ' / 期限: ' + d.returnDueDate;
      if (d.salesRep) msg += ' / ' + d.salesRep;
    });
  }

  if (noDate.length > 0) {
    msg += '\n\n■ 返却期限未設定（' + noDate.length + '件）';
    noDate.forEach(function(d, i) {
      msg += '\n' + (i + 1) + '. [' + (d.labelId || d.id) + '] ' + d.name;
      msg += '\n　貸出先: ' + (d.loanTo || '未設定');
      if (d.salesRep) msg += ' / ' + d.salesRep;
    });
  }

  if (makerOverdue.length > 0) {
    msg += '\n\n■ メーカー返却期限超過（' + makerOverdue.length + '件）';
    makerOverdue.forEach(function(d, i) {
      msg += '\n' + (i + 1) + '. [' + (d.labelId || d.id) + '] ' + d.name;
      msg += '\n　期限: ' + d.makerReturnDueDate;
      if (d.salesRep) msg += ' / ' + d.salesRep;
    });
  }

  sendLineWorksMessage(msg);
}

// ─── beaufield-auth 認証 ────────────────────────────────────
// v1.13.0: ログイン・ユーザー一覧・PIN変更の処理を削除した。
// 貸出管理はポータルでログインした通行証（bf_session）を validateSession で確認するだけで、
// beaufield-auth の users / sessions シートへは書き込まない。PIN変更はポータルで行う。

// ─── テスト用関数（GASエディタから手動実行） ────────────────
function testNotify() {
  sendLineWorksMessage('【テスト】LINE WORKS通知の動作確認です。');
}


function validRequestId_(value) {
  return typeof value === 'string' && /^[A-Za-z0-9-]{8,100}$/.test(value);
}

function lendingDate_(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(value || ''))) return false;
  const date = new Date(value + 'T00:00:00Z');
  return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === value;
}
function lendingCell_(value) {
  if (typeof value === 'number' && Number.isFinite(value)) return {userEnteredValue: {numberValue: value}};
  if (typeof value === 'boolean') return {userEnteredValue: {boolValue: value}};
  // stringValueを明示し、数式らしい入力も文字として保存する。
  return {userEnteredValue: {stringValue: String(value == null ? '' : value)}};
}
function lendingNotice_(loan, previousDueDate) {
  if (loan.type === '貸出') return ['【貸出登録】','商品ID: ' + (loan.labelId || ''),
    '商品名: ' + (loan.deviceName || ''),'貸出先: ' + (loan.loanTo || ''),
    '返却予定日: ' + (loan.returnDueDate || '未設定'),'営業担当: ' + (loan.salesRep || ''),
    '操作者: ' + (loan.registeredBy || '')].join('\n');
  if (loan.type === '延長') return ['【返却期限延長】','商品ID: ' + (loan.labelId || ''),
    '商品名: ' + (loan.deviceName || ''),'貸出先: ' + (loan.loanTo || ''),
    '変更前: ' + (previousDueDate || '未設定'),'変更後: ' + loan.returnDueDate,
    '操作者: ' + (loan.registeredBy || '')].join('\n');
  return ['【返却登録】','商品ID: ' + (loan.labelId || ''),'商品名: ' + (loan.deviceName || ''),
    '返却日: ' + loan.date,'操作者: ' + (loan.registeredBy || '')].join('\n');
}
