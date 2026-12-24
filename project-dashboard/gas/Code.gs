/**
 * プロジェクト管理ダッシュボード — バックエンドAPI
 *
 * 構成: GitHub Pages（index.html）+ この GAS WebApp + スプレッドシートDB
 * 認証: beaufield-auth 共通セッション（sessions シート照合・is_admin 必須）
 * 同期: dashboard_sync.py が SYNC_TOKEN 付きで POST してくる（読み取り専用ビュー方針。
 *       アプリ側から編集できるのは priority / manual_ball / memo のみ）
 *
 * スクリプトプロパティ（必須・コードに直書きしない）:
 *   DB_SHEET_ID   … ダッシュボードDBスプレッドシートのID
 *   AUTH_SHEET_ID … beaufield-auth スプレッドシートのID
 *   SYNC_TOKEN    … 同期スクリプト用の共有シークレット（ランダム長文字列）
 */

const VERSION = 'v1.15.0';
const APP_NAME = 'project-dashboard';
const CACHE_TTL_SESSION = 60; // 権限変更・ログアウトを最大1分で反映
let _requestMetric = null;

function safeMetricField_(value, maxLength) {
  const text = String(value || '');
  return text.length <= (maxLength || 80) && /^[A-Za-z0-9_-]*$/.test(text) ? text : '';
}

// プロパティ取得（未設定なら明示的にエラー）
function prop_(key) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (!v) throw new Error('スクリプトプロパティ未設定: ' + key);
  return v;
}

// projects シートの列定義（追加時は末尾に足すこと。initDb と upsert の両方が参照する）
const COLS = [
  'id', 'name', 'category', 'status_label', 'ball', 'last_update',
  'summary', 'next_actions', 'relations', 'source', 'path', 'parse_ok',
  'synced_at', 'active',
  // ↓手動管理列（同期で上書きしない）
  'priority', 'manual_ball', 'memo', 'effort',
  // ↓同期列（原本は manual_ops.json → dashboard_sync.py。シート末尾に追加＝v1.4.0）
  'manual_ops',
  // ↓同期列（原本は各プロジェクトの _handoff.md「## 次の一手」→ dashboard_sync.py。シート末尾に追加＝v1.5.0）
  'next_action_short',
  // ↓同期列（同じく「## 次の一手」の全文。short はカード表示用に1段落・40字へ詰めてあるので、
  //   タップ展開時に見せる原文をこちらに持つ。シート末尾に追加＝v1.11.0）
  'next_action_full'
];
const MANUAL_COLS = ['priority', 'manual_ball', 'memo', 'effort'];

// assets シートの列定義（v1.6.0）。「発火待ち資産」＝Takashiが自分で起動しないと動かない
// スキル・エージェント・.bat・手動スクリプトのカタログ。原本は SKILL.md や .bat 自身で、
// 収集は asset_scan.py が行う。projects とは別シートにする（資産に ball も status_label も無く、
// 混ぜると matchesTab() の判定と件数バッジが壊れるため）。
// evidence … 最終使用日の出どころ: 'transcript'（起動ログあり・0回なら未使用と断言できる）
//             / 'log'（実行ログのmtime） / 'none'（取得手段が無い＝「記録なし」。未使用と偽らない）
const ASSET_COLS = [
  'id', 'name', 'kind', 'category', 'path', 'trigger', 'summary',
  'last_used', 'use_count', 'evidence', 'synced_at', 'active',
  // ↓手動管理列（同期で上書きしない）
  'memo', 'disposition'
];
const MANUAL_ASSET_COLS = ['memo', 'disposition'];

// jobs シートの列定義（v1.7.0）。「自動ジョブ監視」＝タスクスケジューラ/GitHub Actionsで
// 動くはずの自動ジョブについて、動いたかどうか（L1/L2）ではなく成果物の中身が想定通りか
// （L3=結果検証）を dashboard_sync.py 側（job_scan.py）が各ジョブのログ/実行履歴を直接読んで
// 判定した結果を保持する。projects/assets とも別シート・別モデル。
// last_status … ログ内容から機械的に判定した 'ok'/'error'/'unknown'。
//   タスクスケジューラの「成功」表示は一切参照しない（過去に信用できないと判明したため）
// checks … JSON配列 [{key,label,value,status,note}]。status は 'ok'/'warn'/'fail'。
//   実行時点の値をしきい値と比較して job_scan.py 側で確定させた結果（時刻に依存しないため）
// expected_interval_hours/grace_hours … 「遅延・停止」判定用のしきい値。この2つを使った
//   現在時刻依存の判定（動いてからどれだけ経ったか）は index.html 側で描画時に計算する
const JOB_COLS = [
  'id', 'name', 'category', 'schedule_label',
  'expected_interval_hours', 'grace_hours',
  'last_run_at', 'last_status', 'last_message', 'checks',
  'synced_at', 'active',
  // ↓手動管理列（同期で上書きしない）
  'memo', 'disposition'
];
const MANUAL_JOB_COLS = ['memo', 'disposition'];

// signals シート（v1.14.0・刷新計画v2 P1/P2）。原本は各 _handoff.md 先頭の状態ブロック（申告の有無・
// 止まっている理由）と、dashboard_sync.py（activity_scan.py）が数えた直近8週の週ごとの作業日数。
// projects に列を足さないのは、projects が列の完全一致を検査しており、列追加はマイグレーションとの
// 順序事故（v1.5.0）を起こすため。別シートなら初回同期で自動生成され、その手順自体が要らない。
// activity_from … activity[0] の週の月曜日。以降7日刻み
const SIGNAL_COLS = ['id', 'declared', 'blocker', 'block_issue', 'activity', 'activity_from', 'synced_at', 'active'];
// history シート（v1.14.0）。日本時間で1日1組の状態の控え（同じ日の再同期は上書き）。
// 画面の「昨日から変わったこと」「今週完了」の材料。行は id ではなく 日付+id で一意
const HISTORY_COLS = ['date', 'id', 'status_label', 'ball', 'next_action_short', 'declared', 'generated_at', 'synced_at'];
const HISTORY_DAYS_RETURNED = 8;

// ============================================================
// 初期化（GASエディタから一度だけ手動実行する）
// ============================================================
function initDb() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  if (!ss.getSheetByName('projects')) {
    const sh = ss.insertSheet('projects');
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  if (!ss.getSheetByName('sync_log')) {
    const sh = ss.insertSheet('sync_log');
    sh.getRange(1, 1, 1, 4).setValues([['synced_at', 'project_count', 'device', 'note']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  Logger.log('initDb 完了');
}

// ============================================================
// マイグレーション（v1.2.0・GASエディタから一度だけ手動実行する）
// 既存の projects シートに effort 列（工数感 S/M/L/XL）を末尾追加する
// ============================================================
function migrateAddEffortColumn() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  const sh = ss.getSheetByName('projects');
  const lastCol = sh.getLastColumn();
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('effort') >= 0) {
    Logger.log('effort列は既に存在します（列' + (header.indexOf('effort') + 1) + '）。何もしません');
    return;
  }
  sh.getRange(1, lastCol + 1).setValue('effort');
  Logger.log('effort列を追加しました（列' + (lastCol + 1) + '）');
}

// ============================================================
// マイグレーション（v1.4.0・GASエディタから一度だけ手動実行する）
// 既存の projects シートに manual_ops 列（手動運用バッジの説明文）を末尾追加する
// ============================================================
function migrateAddManualOpsColumn() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  const sh = ss.getSheetByName('projects');
  const lastCol = sh.getLastColumn();
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('manual_ops') >= 0) {
    Logger.log('manual_ops列は既に存在します（列' + (header.indexOf('manual_ops') + 1) + '）。何もしません');
    return;
  }
  sh.getRange(1, lastCol + 1).setValue('manual_ops');
  Logger.log('manual_ops列を追加しました（列' + (lastCol + 1) + '）');
}

// ============================================================
// マイグレーション（v1.5.0・GASエディタから一度だけ手動実行する）
// 既存の projects シートに next_action_short 列（「次の一手」1行表示）を末尾追加する
// ============================================================
function migrateAddNextActionShortColumn() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  const sh = ss.getSheetByName('projects');
  const lastCol = sh.getLastColumn();
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('next_action_short') >= 0) {
    Logger.log('next_action_short列は既に存在します（列' + (header.indexOf('next_action_short') + 1) + '）。何もしません');
    return;
  }
  sh.getRange(1, lastCol + 1).setValue('next_action_short');
  Logger.log('next_action_short列を追加しました（列' + (lastCol + 1) + '）');
}

// ============================================================
// マイグレーション（v1.11.0・GASエディタから一度だけ手動実行する）
// 既存の projects シートに next_action_full 列（「次の一手」の全文）を末尾追加する
// ⚠ syncProjects_ は COLS の並び順で位置指定書き込みをするため、
//    このマイグレーションを先に流してから新しいコードをデプロイすること
// ============================================================
function migrateAddNextActionFullColumn() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  const sh = ss.getSheetByName('projects');
  const lastCol = sh.getLastColumn();
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('next_action_full') >= 0) {
    Logger.log('next_action_full列は既に存在します（列' + (header.indexOf('next_action_full') + 1) + '）。何もしません');
    return;
  }
  sh.getRange(1, lastCol + 1).setValue('next_action_full');
  Logger.log('next_action_full列を追加しました（列' + (lastCol + 1) + '）');
}

// ============================================================
// セッション検証（beaufield-auth sessions シート照合・60秒成功キャッシュ）
// ============================================================
function validateSession(token) {
  if (!token) return { valid: false };

  const cache = CacheService.getScriptCache();
  // v3: 旧版が一時障害をvalid:falseとして保存した負キャッシュを引き継がない。
  const cacheKey = 'sess_project_v3_' + token.slice(-32);
  const cached = cache.get(cacheKey);
  if (cached !== null) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  try {
    const ss = SpreadsheetApp.openById(prop_('AUTH_SHEET_ID'));
    const sh = ss.getSheetByName('sessions');
    if (!sh) return { valid: false, transient: true };

    const data = sh.getDataRange().getValues();
    const now = Date.now();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === token) {
        if (Number(data[i][2]) < now) {
          sh.deleteRow(i + 1);
          const r = { valid: false };
          cache.put(cacheKey, JSON.stringify(r), 60);
          return r;
        }
        const userId = String(data[i][1]);
        const users = ss.getSheetByName('users').getDataRange().getValues();
        let userRow = null;
        for (let j = 1; j < users.length; j++) {
          if (String(users[j][0]) === userId) { userRow = users[j]; break; }
        }
        if (!userRow || !(userRow[3] === true || userRow[3] === 'TRUE')) return { valid: false };

        const roles = ss.getSheetByName('user_app_roles').getDataRange().getValues();
        let role = '';
        for (let j = 1; j < roles.length; j++) {
          if (String(roles[j][0]) === userId && String(roles[j][1]) === APP_NAME) {
            role = String(roles[j][2] || '').trim().toLowerCase();
            break;
          }
        }
        if (!role || role === 'none') return { valid: false };

        const r = {
          valid: true,
          user_id: userId,
          name: String(userRow[1] || userId),
          is_admin: userRow[5] === true || userRow[5] === 'TRUE',
          role: role
        };
        cache.put(cacheKey, JSON.stringify(r), CACHE_TTL_SESSION);
        return r;
      }
    }
  } catch (e) {
    Logger.log('セッション検証エラー: ' + e);
    // 一時障害は負キャッシュへ入れない。次の要求で必ず再検証する。
    return { valid: false, transient: true };
  }
  const r = { valid: false };
  cache.put(cacheKey, JSON.stringify(r), 60);
  return r;
}

// users シートの F: is_admin を確認（このアプリは管理者専用）
function isAdmin_(authSs, userId) {
  const users = authSs.getSheetByName('users').getDataRange().getValues();
  for (let i = 1; i < users.length; i++) {
    if (String(users[i][0]) === userId) return users[i][5] === true;
  }
  return false;
}

// 認証必須アクションの共通ガード。失敗時はエラーレスポンス、成功時は null を返す
function authGuard_(token) {
  const auth = validateSession(token);
  if (!auth.valid) {
    if (auth.transient) {
      return jsonResponse({ success: false, error: 'AUTH_UNAVAILABLE', message: '認証サービスへ接続できませんでした。少し待って再取得してください。' });
    }
    return jsonResponse({ success: false, error: 'SESSION_INVALID', message: '認証が必要です。ポータルからログインし直してください。' });
  }
  if (!auth.is_admin) {
    return jsonResponse({ success: false, error: 'FORBIDDEN', message: 'このアプリは管理者専用です。' });
  }
  return null;
}

// ============================================================
// エントリーポイント（GET）: 疎通確認のみ
// v1.10.0: データ取得はPOSTへ移設（GETだとURL・アクセスログにsession_tokenが残るため）
// ============================================================
function doGet(e) {
  const p = (e && e.parameter) ? e.parameter : {};
  try {
    switch (p.action || '') {
      case 'data':
        return jsonResponse({ success: false, error: 'USE_POST' });
      case 'version':
        return jsonResponse({ success: true, version: VERSION });
      default:
        return jsonResponse({ success: false, error: '不明なアクション' });
    }
  } catch (err) {
    Logger.log('doGet error: ' + err);
    return jsonResponse({ success: false, error: 'INTERNAL_ERROR' });
  }
}

// ============================================================
// エントリーポイント（POST）: 同期・メタ更新
// ============================================================
function doPost(e) {
  _requestMetric = { app: 'project-dashboard', action: '', startedAt: Date.now(), operationId: '', attemptId: '' };
  let p = {};
  try {
    if (e && e.postData && e.postData.contents) p = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse({ success: false, error: 'BAD_JSON' });
  }
  _requestMetric = {
    app: 'project-dashboard', action: safeMetricField_(p.action, 60), startedAt: Date.now(),
    operationId: safeMetricField_(p.operation_id, 80), attemptId: safeMetricField_(p.attempt_id, 80)
  };

  try {
    switch (p.action || '') {
      case 'sync': {
        // 同期スクリプト専用（セッションではなく共有トークンで認証）
        if (String(p.token || '') !== prop_('SYNC_TOKEN')) {
          return jsonResponse({ success: false, error: 'SYNC_TOKEN_INVALID' });
        }
        return jsonResponse(syncProjects_(p));
      }
      case 'syncAssets': {
        if (String(p.token || '') !== prop_('SYNC_TOKEN')) {
          return jsonResponse({ success: false, error: 'SYNC_TOKEN_INVALID' });
        }
        return jsonResponse(syncAssets_(p));
      }
      case 'syncJobs': {
        if (String(p.token || '') !== prop_('SYNC_TOKEN')) {
          return jsonResponse({ success: false, error: 'SYNC_TOKEN_INVALID' });
        }
        return jsonResponse(syncJobs_(p));
      }
      case 'syncSignals':
      case 'syncHistory': {
        if (String(p.token || '') !== prop_('SYNC_TOKEN')) {
          return jsonResponse({ success: false, error: 'SYNC_TOKEN_INVALID' });
        }
        return jsonResponse(p.action === 'syncSignals' ? syncSignals_(p) : syncHistory_(p));
      }
      case 'reportJobHealth': {
        // 既存の同期認証を使い、通知先・本文をHTTP入力から指定させない。
        if (String(p.token || '') !== prop_('SYNC_TOKEN')) {
          return jsonResponse({ success: false, error: 'SYNC_TOKEN_INVALID' });
        }
        return jsonResponse(reportJobHealth_(p));
      }
      case 'getHandoffCheckStatus':
      case 'reportHandoffCheck': {
        if (String(p.token || '') !== prop_('SYNC_TOKEN')) {
          return jsonResponse({ success: false, error: 'SYNC_TOKEN_INVALID' });
        }
        return jsonResponse(p.action === 'getHandoffCheckStatus' ? getHandoffCheckStatus_() : reportHandoffCheck_(p));
      }
      case 'updateMeta': {
        const guard = authGuard_(p.session_token || '');
        if (guard) return guard;
        return jsonResponse(updateMeta_(p));
      }
      case 'reorderPriorities': {
        const guard = authGuard_(p.session_token || '');
        if (guard) return guard;
        return jsonResponse(reorderPriorities_(p));
      }
      case 'data': {
        const guard = authGuard_(p.session_token || '');
        if (guard) return guard;
        return jsonResponse(getData_());
      }
      default:
        return jsonResponse({ success: false, error: '不明なアクション' });
    }
  } catch (err) {
    Logger.log('doPost error: ' + err);
    return jsonResponse({ success: false, error: 'INTERNAL_ERROR' });
  }
}

// ============================================================
// 同期: 全プロジェクトを upsert（手動管理列は保持）
// ============================================================
// 旧クライアント互換の安全化。原本revisionの新旧証明は別段階で扱う。
function syncProjects_(p) {
  return syncDataset_(p, 'projects', COLS, MANUAL_COLS, ['next_actions', 'relations']);
}

function syncAssets_(p) {
  return syncDataset_(p, 'assets', ASSET_COLS, MANUAL_ASSET_COLS, []);
}

function syncJobs_(p) {
  return syncDataset_(p, 'jobs', JOB_COLS, MANUAL_JOB_COLS, ['checks']);
}

function syncSignals_(p, testContext) {
  return syncDataset_(p, 'signals', SIGNAL_COLS, [], ['activity'], testContext);
}

// Sheetsは 'yyyy-MM-dd' や日時の文字列を日付型に変える。読み戻しは両方の形を受ける
function dayKey_(value) {
  if (value && typeof value.getTime === 'function') return Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd');
  return String(value || '').slice(0, 10);
}

function cellTime_(value) {
  if (value && typeof value.getTime === 'function') return value.getTime();
  return syncTimestamp_(String(value || ''));
}

function syncHistory_(p, testContext) {
  const incoming = p.history;
  if (!Array.isArray(incoming) || !incoming.length) return {success: false, error: 'EMPTY_DATASET'};
  if (incoming.length > 1000) return {success: false, error: 'DATASET_TOO_LARGE'};
  const ids = new Set();
  for (const item of incoming) {
    if (!item || typeof item.id !== 'string' || !item.id.trim() || ids.has(item.id)) {
      return {success: false, error: 'INVALID_OR_DUPLICATE_ID'};
    }
    ids.add(item.id);
  }
  const timestamp = syncTimestamp_(p.generated_at);
  if (!Number.isFinite(timestamp) || timestamp > Date.now() + 300000) {
    return {success: false, error: 'INVALID_GENERATED_AT'};
  }
  const date = Utilities.formatDate(new Date(timestamp), 'Asia/Tokyo', 'yyyy-MM-dd');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = testContext ? testContext.spreadsheet : SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
    let sh = ss.getSheetByName('history');
    if (!sh) {
      sh = ss.insertSheet('history');
      sh.getRange(1, 1, 1, HISTORY_COLS.length).setValues([HISTORY_COLS]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    const data = sh.getDataRange().getValues();
    if (JSON.stringify(data[0]) !== JSON.stringify(HISTORY_COLS)) return {success: false, error: 'SHEET_SCHEMA_MISMATCH'};
    const col = name => HISTORY_COLS.indexOf(name);
    const sameDay = new Map();
    for (let i = 1; i < data.length; i++) {
      if (dayKey_(data[i][col('date')]) !== date) continue;
      // 同じ日の控えは最新の同期で上書きする。古い送信が後から届いても戻さない
      if (cellTime_(data[i][col('generated_at')]) > timestamp) return {success: false, error: 'STALE_SYNC'};
      sameDay.set(String(data[i][col('id')]), i + 1);
    }
    const now = new Date();
    const rowOf = item => HISTORY_COLS.map(c => {
      if (c === 'date') return date;
      if (c === 'declared') return item.declared === true;
      if (c === 'generated_at') return p.generated_at;
      if (c === 'synced_at') return now;
      return literalCell_(item[c] == null ? '' : String(item[c]).slice(0, 200));
    });
    const appends = [], updates = [];
    incoming.forEach(item => {
      const row = sameDay.get(item.id);
      if (row) updates.push({row: row, values: rowOf(item)});
      else appends.push(rowOf(item));
    });
    // 連続する行はまとめて1回で書く（同じ日の再同期は前回分が連続して並んでいる）
    updates.sort((a, b) => a.row - b.row);
    for (let i = 0; i < updates.length;) {
      let j = i + 1;
      while (j < updates.length && updates[j].row === updates[j - 1].row + 1) j++;
      sh.getRange(updates[i].row, 1, j - i, HISTORY_COLS.length).setValues(updates.slice(i, j).map(u => u.values));
      i = j;
    }
    if (appends.length) sh.getRange(data.length + 1, 1, appends.length, HISTORY_COLS.length).setValues(appends);
    SpreadsheetApp.flush();
    return {success: true, date: date, upserted: incoming.length, new_count: appends.length};
  } finally {
    lock.releaseLock();
  }
}

function syncTimestamp_(value) {
  // 既存送信者のオフセット無し時刻は従来の日本時間として明示的に解釈。
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,6})?(Z|[+-]\d{2}:\d{2})?$/.test(value)) return NaN;
  const parts = value.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})/).slice(1).map(Number);
  const [year, month, day, hour, minute, second] = parts;
  if (month < 1 || month > 12 || day < 1 || day > new Date(Date.UTC(year, month, 0)).getUTCDate() ||
      hour > 23 || minute > 59 || second > 59) return NaN;
  const normalized = /(Z|[+-]\d{2}:\d{2})$/.test(value) ? value : value + '+09:00';
  return Date.parse(normalized);
}

// GAS setValues/setValueは先頭の=を数式として扱う。文字列を明示的にエスケープする。
function literalCell_(value) {
  if (typeof value === 'string') {
    // エスケープ用の先頭文字を含め、保存する文字列を5万文字以内にする。
    const storedLength = value.length + (/^[\s\uFEFF]*[=+@'\-]/.test(value) ? 1 : 0);
    if (storedLength > 50000) throw new Error('CELL_TOO_LONG');
    return /^[\s\uFEFF]*[=+@'\-]/.test(value) ? "'" + value : value;
  }
  if (value == null) return '';
  if (typeof value === 'boolean' || value instanceof Date || (typeof value === 'number' && Number.isFinite(value))) return value;
  throw new Error('INVALID_CELL_TYPE');
}

function syncDataset_(p, dataset, columns, manualColumns, jsonColumns, testContext) {
  const incoming = p[dataset];
  if (!Array.isArray(incoming) || !incoming.length) return {success: false, error: 'EMPTY_DATASET'};
  if (incoming.length > 1000) return {success: false, error: 'DATASET_TOO_LARGE'};
  const ids = new Set();
  for (const item of incoming) {
    if (!item || typeof item.id !== 'string' || !item.id.trim() || ids.has(item.id)) {
      return {success: false, error: 'INVALID_OR_DUPLICATE_ID'};
    }
    ids.add(item.id);
    if (jsonColumns.some(column => item[column] != null && !Array.isArray(item[column]))) {
      return {success: false, error: 'INVALID_ARRAY_FIELD'};
    }
  }
  const timestamp = syncTimestamp_(p.generated_at);
  if (!Number.isFinite(timestamp) || timestamp > Date.now() + 300000) {
    return {success: false, error: 'INVALID_GENERATED_AT'};
  }
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    JSON.stringify(incoming), Utilities.Charset.UTF_8).map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // 検証時のみ別DBとメモリ内の順序状態を渡せる。HTTP入力からは渡さない。
    const props = testContext ? testContext.properties : PropertiesService.getScriptProperties();
    const key = 'SYNC_ORDER_' + dataset;
    const raw = props.getProperty(key);
    const previous = raw ? JSON.parse(raw) : null;
    if (previous) {
      if (!Number.isFinite(previous.timestamp) || typeof previous.digest !== 'string' ||
          typeof previous.committed !== 'boolean') return {success: false, error: 'SYNC_STATE_INVALID'};
      if (timestamp < previous.timestamp) return {success: false, error: 'STALE_SYNC'};
      if (timestamp === previous.timestamp) {
        if (digest !== previous.digest) return {success: false, error: 'SYNC_CONFLICT'};
        if (previous.committed) return {success: true, duplicate: true, upserted: incoming.length};
      }
    }
    const ss = testContext ? testContext.spreadsheet : SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
    let sh = ss.getSheetByName(dataset);
    if (!sh && dataset !== 'projects') {
      sh = ss.insertSheet(dataset);
      sh.getRange(1, 1, 1, columns.length).setValues([columns]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    if (!sh) return {success: false, error: 'SHEET_MISSING'};
    const data = sh.getDataRange().getValues();
    if (JSON.stringify(data[0]) !== JSON.stringify(columns)) {
      return {success: false, error: 'SHEET_SCHEMA_MISMATCH'};
    }
    const idColumn = columns.indexOf('id');
    const existing = new Map();
    for (let i = 1; i < data.length; i++) {
      const id = String(data[i][idColumn]);
      if (!id || existing.has(id)) return {success: false, error: 'EXISTING_ID_INVALID'};
      existing.set(id, i);
    }
    // 初回適用時にも既存データより古い送信を通さない。
    // 旧版には順序状態がないため、最後のサーバー受信時刻を保守的な下限にする。
    if (!previous) {
      const syncColumn = columns.indexOf('synced_at');
      const latestReceived = data.slice(1).reduce((latest, row) => {
        const value = row[syncColumn];
        const time = value instanceof Date ? value.getTime() : Date.parse(value);
        return Number.isFinite(time) ? Math.max(latest, time) : latest;
      }, 0);
      if (timestamp < latestReceived) return {success: false, error: 'STALE_SYNC_INITIAL'};
    }
    const now = new Date();
    let newCount = 0;
    const updates = [];
    const newRows = [];
    incoming.forEach(item => {
      const rowIndex = existing.get(item.id);
      const old = rowIndex === undefined ? null : data[rowIndex];
      const row = columns.map((column, index) => {
        // 空に戻した手動値も保持。新規行だけ初期値を使用する。
        if (manualColumns.indexOf(column) >= 0 && old) return old[index];
        if (jsonColumns.indexOf(column) >= 0) return JSON.stringify(item[column] || []);
        if (column === 'synced_at') return now;
        if (column === 'active') return true;
        if (column === 'parse_ok') return item.parse_ok !== false;
        return item[column] == null ? '' : item[column];
      });
      // セル検査は順序予約やデータ書込より前。手動列は既存行には書き戻さない。
      const safe = row.map((value, index) => old && manualColumns.indexOf(columns[index]) >= 0 ? value : literalCell_(value));
      if (rowIndex === undefined) { newRows.push(safe); newCount++; }
      else updates.push({row: rowIndex + 1, values: safe});
    });
    // 欠測と廃止を分離。欠けた行・手動値・既存activeはそのまま保持する。
    // 書込み前に順序を予約。失敗時は同一時刻・同一内容の再送を許可する。
    const state = {timestamp: timestamp, digest: digest, committed: false};
    props.setProperty(key, JSON.stringify(state));
    // 連続する行をまとめ、手動列を避けたままSheetsへの往復を減らす。
    // 欠測行はグループの境界として扱い、書き戻さない。
    updates.sort((a, b) => a.row - b.row);
    const groups = [];
    updates.forEach(update => {
      const group = groups[groups.length - 1];
      if (group && group[group.length - 1].row + 1 === update.row) group.push(update);
      else groups.push([update]);
    });
    groups.forEach(group => {
      let start = 0;
      while (start < columns.length) {
        if (manualColumns.indexOf(columns[start]) >= 0) { start++; continue; }
        let end = start + 1;
        while (end < columns.length && manualColumns.indexOf(columns[end]) < 0) end++;
        sh.getRange(group[0].row, start + 1, group.length, end - start)
          .setValues(group.map(update => update.values.slice(start, end)));
        start = end;
      }
    });
    if (newRows.length) sh.getRange(data.length + 1, 1, newRows.length, columns.length).setValues(newRows);
    SpreadsheetApp.flush();
    state.committed = true;
    props.setProperty(key, JSON.stringify(state));
    // 監査ログ失敗をデータ同期の失敗と混同しない。応答に明示する。
    let logWarning = false;
    if (dataset === 'projects') {
      try { ss.getSheetByName('sync_log').appendRow([now, incoming.length, literalCell_(p.device || ''), p.generated_at]); }
      catch (err) { logWarning = true; }
    }
    return {success: true, upserted: incoming.length, new_count: newCount,
      retained_missing: Array.from(existing.keys()).filter(id => !ids.has(id)).length,
      log_warning: logWarning};
  } finally {
    lock.releaseLock();
  }
}


// assets シートを取得する。無ければ見出し付きで作る。
// ⚠️ ここで作りきることが重要。列追加（migrateAddXxxColumn 系）は「コード反映・デプロイの前に
//    マイグレーションを実行しないと見出し行が空になる」順序事故を v1.5.0 で起こしている。
//    新規シートは同期時に自動生成すれば、その手順自体が不要になり事故が構造的に起きない。
function assetsSheet_() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  let sh = ss.getSheetByName('assets');
  if (!sh) {
    sh = ss.insertSheet('assets');
    sh.getRange(1, 1, 1, ASSET_COLS.length).setValues([ASSET_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ============================================================
// 同期: 自動ジョブ監視結果を upsert（手動管理列は保持）— v1.7.0
// syncAssets_() と同じ作法。jobs シートが無ければ自動で作る（下記 jobsSheet_ 参照）
// ============================================================
// jobs シートを取得する。無ければ見出し付きで作る（assetsSheet_ と同じパターン）。
function jobsSheet_() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  let sh = ss.getSheetByName('jobs');
  if (!sh) {
    sh = ss.insertSheet('jobs');
    sh.getRange(1, 1, 1, JOB_COLS.length).setValues([JOB_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ============================================================
// メタ更新: 手動管理列のみ変更可（読み取り専用ビュー方針の担保）
// projects は priority / manual_ball / memo / effort、assets は memo / disposition
// ============================================================
function updateMeta_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return updateMetaLocked_(p);
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}

function updateMetaLocked_(p) {
  const id = String(p.id || '');
  if (!id) return { success: false, error: 'idが必要です' };

  // 資産（id が "skill:xxx" 等）は assets シート側を更新する
  if (p.target === 'asset') return updateAssetMeta_(p, id);
  // 自動ジョブは jobs シート側を更新する
  if (p.target === 'job') return updateJobMeta_(p, id);

  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  const sh = ss.getSheetByName('projects');
  const data = sh.getDataRange().getValues();
  const header = data[0];
  const colIdx = {};
  header.forEach((h, i) => colIdx[h] = i);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colIdx['id']]) === id) {
      MANUAL_COLS.forEach(c => {
        if (p[c] !== undefined) sh.getRange(i + 1, colIdx[c] + 1).setValue(literalCell_(p[c]));
      });
      return { success: true };
    }
  }
  return { success: false, error: 'プロジェクトが見つかりません: ' + id };
}

function updateAssetMeta_(p, id) {
  const sh = assetsSheet_();
  const data = sh.getDataRange().getValues();
  const header = data[0];
  const colIdx = {};
  header.forEach((h, i) => colIdx[h] = i);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colIdx['id']]) === id) {
      MANUAL_ASSET_COLS.forEach(c => {
        if (p[c] !== undefined) sh.getRange(i + 1, colIdx[c] + 1).setValue(literalCell_(p[c]));
      });
      return { success: true };
    }
  }
  return { success: false, error: '資産が見つかりません: ' + id };
}

function updateJobMeta_(p, id) {
  const sh = jobsSheet_();
  const data = sh.getDataRange().getValues();
  const header = data[0];
  const colIdx = {};
  header.forEach((h, i) => colIdx[h] = i);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colIdx['id']]) === id) {
      MANUAL_JOB_COLS.forEach(c => {
        if (p[c] !== undefined) sh.getRange(i + 1, colIdx[c] + 1).setValue(literalCell_(p[c]));
      });
      return { success: true };
    }
  }
  return { success: false, error: 'ジョブが見つかりません: ' + id };
}

// ============================================================
// 優先度の一括並び替え（PC側のドラッグ&ドロップ操作から呼ばれる）
// updates: [{id, priority}, ...]（priority列のみ更新。他のmanual列には触れない）
// ============================================================
function reorderPriorities_(p) {
  const updates = p.updates || [];
  if (!updates.length) return { success: false, error: '更新対象がありません' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
    const sh = ss.getSheetByName('projects');
    const data = sh.getDataRange().getValues();
    const header = data[0];
    const idCol = header.indexOf('id');
    const priCol = header.indexOf('priority');

    const idToRow = {};
    for (let i = 1; i < data.length; i++) idToRow[String(data[i][idCol])] = i + 1;

    let updated = 0;
    updates.forEach(u => {
      const row = idToRow[String(u.id)];
      if (row) { sh.getRange(row, priCol + 1).setValue(literalCell_(u.priority)); updated++; }
    });

    return { success: true, updated: updated };
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}

// ============================================================
// データ取得: active な全プロジェクト
// ============================================================
function getData_() {
  const ss = SpreadsheetApp.openById(prop_('DB_SHEET_ID'));
  const sh = ss.getSheetByName('projects');
  const data = sh.getDataRange().getValues();
  const header = data[0];

  const projects = [];
  let lastSync = null;
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    header.forEach((h, j) => {
      let v = data[i][j];
      if (h === 'next_actions' || h === 'relations') {
        try { v = JSON.parse(v || '[]'); } catch (e) { v = []; }
      }
      if (v instanceof Date) v = v.toISOString();
      obj[h] = v;
    });
    if (obj.active === true) projects.push(obj);
    if (obj.synced_at && (!lastSync || obj.synced_at > lastSync)) lastSync = obj.synced_at;
  }
  attachSignals_(ss, projects);
  // 資産・自動ジョブは同じレスポンスに載せる（往復とセッション検証を増やさないため）
  return { success: true, version: VERSION, synced_at: lastSync,
           projects: projects, assets: getAssets_(ss), jobs: getJobs_(ss), history: getHistory_(ss) };
}

// 各プロジェクトに申告の有無・止まっている理由・活動量を付ける。signals が無い（P1前）なら未申告扱い
function attachSignals_(ss, projects) {
  const sh = ss.getSheetByName('signals');
  const byId = {};
  if (sh) {
    const data = sh.getDataRange().getValues();
    const header = data[0];
    for (let i = 1; i < data.length; i++) {
      const row = {};
      header.forEach((h, j) => { row[h] = data[i][j]; });
      if (row.active === true) byId[String(row.id)] = row;
    }
  }
  projects.forEach(p => {
    const s = byId[p.id];
    let activity = [];
    if (s) { try { activity = JSON.parse(s.activity || '[]'); } catch (e) { activity = []; } }
    p.declared = !!s && s.declared === true;
    p.blocker = s ? String(s.blocker || '') : '';
    p.block_issue = s ? String(s.block_issue || '') : '';
    p.activity = Array.isArray(activity) ? activity : [];
    p.activity_from = s && s.activity_from ? dayKey_(s.activity_from) : '';
  });
}

// 直近 HISTORY_DAYS_RETURNED 日分の状態の控え。画面は前日と比べて「変わったこと」を出す
function getHistory_(ss) {
  const sh = ss.getSheetByName('history');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const col = name => data[0].indexOf(name);
  const days = Array.from(new Set(data.slice(1).map(r => dayKey_(r[col('date')])))).sort();
  const keep = new Set(days.slice(-HISTORY_DAYS_RETURNED));
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const date = dayKey_(data[i][col('date')]);
    if (!keep.has(date)) continue;
    out.push({ date: date, id: String(data[i][col('id')]), status_label: String(data[i][col('status_label')] || ''),
               ball: String(data[i][col('ball')] || ''), declared: data[i][col('declared')] === true });
  }
  return out;
}

// active な全資産。初回同期前は assets シートが存在しないので、その場合は空配列を返す
// （GET でシートを作らない）
function getAssets_(ss) {
  const sh = ss.getSheetByName('assets');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const header = data[0];

  const assets = [];
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    header.forEach((h, j) => {
      let v = data[i][j];
      if (v instanceof Date) {
        // last_used は "2026-07-15" 文字列で書き込むがシートが日付型に自動変換する。
        // フロントは日付部分だけを期待しているので YYYY-MM-DD に戻す
        v = (h === 'last_used')
          ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd')
          : v.toISOString();
      }
      obj[h] = v;
    });
    if (obj.active === true) assets.push(obj);
  }
  return assets;
}

// active な全自動ジョブ。初回同期前は jobs シートが存在しないので、その場合は空配列を返す
// （GET でシートを作らない。getAssets_ と同じパターン）
function getJobs_(ss) {
  const sh = ss.getSheetByName('jobs');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const header = data[0];

  const jobs = [];
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    header.forEach((h, j) => {
      let v = data[i][j];
      if (h === 'checks') {
        try { v = JSON.parse(v || '[]'); } catch (e) { v = []; }
      }
      if (v instanceof Date) v = v.toISOString();
      obj[h] = v;
    });
    if (obj.active === true) jobs.push(obj);
  }
  return jobs;
}

// ============================================================
// 共通: JSONレスポンス
// ============================================================
function jsonResponse(obj) {
  if (_requestMetric) {
    const metric = _requestMetric;
    _requestMetric = null;
    try {
      console.log(JSON.stringify({
        message: 'gas_action', app: metric.app, version: VERSION, action: metric.action,
        operationId: metric.operationId, attemptId: metric.attemptId, phase: 'complete',
        elapsedMs: Date.now() - metric.startedAt,
        outcome: obj && obj.success === true ? 'success' : 'failure',
        error: obj && obj.error ? safeMetricField_(obj.error, 80) : ''
      }));
    } catch (_) {}
  }
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 自動ジョブの失敗通知。IDと理由は固定し、自由文・顧客データは受け付けない。
const JOB_ALERT_NAMES = Object.freeze({
  'project-dashboard-sync': 'ダッシュボード同期',
  'sales-db-import': '売上DB日次取り込み',
  'order-app-weekly-analysis': '発注提案の週次需要分析',
  'bmall-calendar-update': 'Bモール営業日カレンダー更新',
  'powerbi-tokuisaki-refresh': 'Power BI 得意先(EDIT)の自動更新'
});

// エディタから本人が実行する初回の認可・個人宛1通の設定テスト専用。
function testPrivateJobAlert() {
  const endpoint = PropertiesService.getScriptProperties().getProperty('JOB_ALERT_PRIVATE_WEBHOOK');
  if (!endpoint || !/^https:\/\/webhook\.worksmobile\.com\//.test(endpoint)) {
    throw new Error('PRIVATE_ALERT_NOT_CONFIGURED');
  }
  let response;
  try {
    response = UrlFetchApp.fetch(endpoint, {method: 'post', contentType: 'application/json',
      payload: JSON.stringify({body: {text: '【設定テスト】自動処理の失敗通知です。\nこれは通知先の確認であり、業務処理の障害ではありません。\n正常時は通知せず、対象' + Object.keys(JOB_ALERT_NAMES).length + 'ジョブの失敗を検出した場合だけ通知します。'}}),
      muteHttpExceptions: true, followRedirects: false});
  } catch (err) { throw new Error('ALERT_DELIVERY_UNKNOWN'); }
  if (response.getResponseCode() < 200 || response.getResponseCode() >= 300) {
    throw new Error('ALERT_REJECTED');
  }
  Logger.log('個人向けの設定テスト通知を受け付けました。端末への到達は本人が確認してください。');
}

function reportJobHealth_(p) {
  const observedAt = syncTimestamp_(p.observed_at);
  const now = Date.now();
  if (!Number.isFinite(observedAt) || observedAt > now + 300000 || observedAt < now - 86400000 ||
      !Array.isArray(p.jobs) || !p.jobs.length || p.jobs.length > Object.keys(JOB_ALERT_NAMES).length) {
    return {success: false, error: 'INVALID_JOB_REPORT'};
  }
  const seen = new Set();
  for (const job of p.jobs) {
    if (!job || !Object.prototype.hasOwnProperty.call(JOB_ALERT_NAMES, job.id) || seen.has(job.id) ||
        !['ok', 'failed', 'unknown'].includes(job.state) ||
        !['execution', 'result'].includes(job.kind) ||
        (job.run_at !== '' && !Number.isFinite(syncTimestamp_(job.run_at)))) {
      return {success: false, error: 'INVALID_JOB_REPORT'};
    }
    seen.add(job.id);
  }
  const props = PropertiesService.getScriptProperties();
  const endpoint = props.getProperty('JOB_ALERT_PRIVATE_WEBHOOK');
  // 送信先の任意指定や、全体用通知設定へのフォールバックは禁止。
  if (!endpoint || !/^https:\/\/webhook\.worksmobile\.com\//.test(endpoint)) {
    return {success: false, error: 'PRIVATE_ALERT_NOT_CONFIGURED'};
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return {success: false, error: 'ALERT_BUSY'};
  let sent = 0, suppressed = 0, unknown = 0;
  try {
    for (const job of p.jobs) {
      const key = 'JOB_ALERT_STATE_' + job.id;
      const previous = JSON.parse(props.getProperty(key) || '{}');
      if (previous.observedAt > observedAt) { suppressed++; continue; }
      if (job.state === 'unknown') { unknown++; continue; }
      if (job.state === 'ok') {
        props.setProperty(key, JSON.stringify({observedAt: observedAt, state: 'ok'}));
        continue;
      }
      const event = job.run_at + ':' + job.kind;
      if (previous.state === 'failed' && previous.event === event && previous.delivery !== 'rejected') { suppressed++; continue; }
      // 送信前に記録する。応答不明でも同じ失敗を盲目的に再送しない。
      props.setProperty(key, JSON.stringify({observedAt: observedAt, state: 'failed',
        event: event, delivery: 'attempting'}));
      const runText = job.run_at ? Utilities.formatDate(new Date(syncTimestamp_(job.run_at)),
        'Asia/Tokyo', 'yyyy/MM/dd HH:mm') : '日時不明';
      const text = '【自動処理の失敗通知】\n' + JOB_ALERT_NAMES[job.id] + '\n' +
        (job.kind === 'result' ? '結果の検証で異常を検出しました。' : '処理の失敗を検出しました。') +
        '\n実行: ' + runText + '（日本時間）\nログまたはプロジェクトダッシュボードを確認してください。';
      try {
        const response = UrlFetchApp.fetch(endpoint, {method: 'post', contentType: 'application/json',
          payload: JSON.stringify({body: {text: text}}), muteHttpExceptions: true, followRedirects: false});
        const code = response.getResponseCode();
        if (code < 200 || code >= 300) {
          props.setProperty(key, JSON.stringify({observedAt: observedAt, state: 'failed',
            event: event, delivery: 'rejected'}));
          return {success: false, error: 'ALERT_REJECTED', sent: sent};
        }
        props.setProperty(key, JSON.stringify({observedAt: observedAt, state: 'failed',
          event: event, delivery: 'accepted'}));
        sent++;
      } catch (err) {
        props.setProperty(key, JSON.stringify({observedAt: observedAt, state: 'failed',
          event: event, delivery: 'unknown'}));
        return {success: false, error: 'ALERT_DELIVERY_UNKNOWN', sent: sent};
      }
    }
    return {success: true, sent: sent, suppressed: suppressed, unknown: unknown};
  } finally { lock.releaseLock(); }
}

// 週1回の引き継ぎ確認。送信先は既存の本人用設定に固定する。
function handoffWeek_(now) {
  const shifted = new Date(now + 9 * 3600000 - (6 * 60 + 10) * 60000);
  const days = (shifted.getUTCDay() + 5) % 7; // 火曜6:10を週の開始とする。
  shifted.setUTCDate(shifted.getUTCDate() - days);
  const week = shifted.toISOString().slice(0, 10);
  const next = new Date(Date.parse(week + 'T06:10:00+09:00') + 7 * 86400000);
  return {week_id: week, next_due_jst: new Date(next.getTime() + 9 * 3600000).toISOString().slice(0, 16).replace('T', ' ')};
}

function getHandoffCheckStatus_() {
  const props = PropertiesService.getScriptProperties();
  const state = JSON.parse(props.getProperty('HANDOFF_WEEK_STATE') || '{}');
  const period = handoffWeek_(Date.now());
  return {success: true, initialized: !!state.initialized, week_id: period.week_id,
    due: !state.initialized || state.week_id !== period.week_id || state.delivery === 'rejected',
    next_due_jst: period.next_due_jst, delivery: state.delivery || 'none'};
}

function reportHandoffCheck_(p) {
  const now = Date.now();
  const period = handoffWeek_(now);
  const observed = syncTimestamp_(p.observed_at);
  if (!Number.isFinite(observed) || observed > now + 300000 || observed < now - 3600000 ||
      p.week_id !== period.week_id || !Number.isInteger(p.documents) || p.documents < 1 || p.documents > 500 ||
      p.read_errors !== 0 || !Array.isArray(p.items) || p.items.length > 50 ||
      !Number.isInteger(p.format_review) || p.format_review < 0 || p.format_review > p.documents) {
    return {success: false, error: 'INVALID_HANDOFF_REPORT'};
  }
  const ids = new Set();
  for (const item of p.items) {
    if (!item || !/^[a-f0-9]{64}$/.test(item.id) || ids.has(item.id) ||
        !['dated_action', 'owner_wait'].includes(item.kind) ||
        !/^\d{4}-\d{2}-\d{2}$/.test(item.date) ||
        typeof item.project !== 'string' || !item.project || item.project.length > 60 ||
        typeof item.text !== 'string' || !item.text || item.text.length > 160 ||
        /[\x00-\x1f\x7f]|https?:|webhook|token[=:]/i.test(item.project + item.text)) {
      return {success: false, error: 'INVALID_HANDOFF_REPORT'};
    }
    ids.add(item.id);
  }
  const props = PropertiesService.getScriptProperties();
  const endpoint = props.getProperty('JOB_ALERT_PRIVATE_WEBHOOK');
  if (!endpoint || !/^https:\/\/webhook\.worksmobile\.com\//.test(endpoint)) {
    return {success: false, error: 'PRIVATE_ALERT_NOT_CONFIGURED'};
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return {success: false, error: 'ALERT_BUSY'};
  try {
    const state = JSON.parse(props.getProperty('HANDOFF_WEEK_STATE') || '{}');
    if (state.initialized && state.week_id === period.week_id && state.delivery !== 'rejected') {
      return {success: true, sent: 0, new_items: 0, mode: 'already_checked', delivery: state.delivery};
    }
    const saved = props.getProperties();
    const keys = Object.keys(saved).filter(key => key.indexOf('HANDOFF_SEEN_') === 0);
    const fresh = p.items.filter(item => !saved['HANDOFF_SEEN_' + item.id]);
    // 履歴は消さない。容量上限では黙って古い案件を再通知せず停止する。
    if (keys.length + fresh.length > 512) return {success: false, error: 'HANDOFF_HISTORY_FULL'};
    const stamp = new Date(now).toISOString();
    const nextState = {initialized: true, week_id: period.week_id, checked_at: stamp,
      documents: p.documents, format_review: p.format_review, new_items: fresh.length, delivery: 'none'};
    const additions = {};
    fresh.forEach(item => additions['HANDOFF_SEEN_' + item.id] = stamp);
    if (!state.initialized) {
      // 既に本人へ説明した項目は初期記録に登録し、開始通知で送り直さない。
      if (fresh.length) props.setProperties(additions, false);
      props.setProperty('HANDOFF_WEEK_STATE', JSON.stringify(nextState));
      return {success: true, sent: 0, new_items: 0, baseline_items: p.items.length, mode: 'baseline'};
    }
    if (!fresh.length) {
      props.setProperty('HANDOFF_WEEK_STATE', JSON.stringify(nextState));
      return {success: true, sent: 0, new_items: 0, mode: 'quiet'};
    }
    let message = '【週1回・引き継ぎの確認】新しい確認候補 ' + fresh.length + '件\n';
    message += '記録上の確認候補です。未完了や障害の断定ではありません。\n';
    fresh.slice(0, 5).forEach(item => {
      message += '\n・' + item.project + '（' + (item.kind === 'dated_action' ? '予定日経過 ' + item.date : '本人確認待ち') + '）\n' + item.text + '\n';
    });
    if (fresh.length > 5) message += '\nほか' + (fresh.length - 5) + '件。';
    message += '\n詳細: ai-batch/out/handoff-weekly/ の最新レポート。\n同じ内容の再通知はしません。';
    // 先に記録し、応答不明でも同じ通知を盲目的に再送しない。
    props.setProperties(additions, false);
    nextState.delivery = 'attempting';
    props.setProperty('HANDOFF_WEEK_STATE', JSON.stringify(nextState));
    let response;
    try {
      response = UrlFetchApp.fetch(endpoint, {method: 'post', contentType: 'application/json',
        payload: JSON.stringify({body: {text: message}}), muteHttpExceptions: true, followRedirects: false});
    } catch (_) {
      nextState.delivery = 'unknown';
      props.setProperty('HANDOFF_WEEK_STATE', JSON.stringify(nextState));
      return {success: false, error: 'ALERT_DELIVERY_UNKNOWN'};
    }
    const code = response.getResponseCode();
    if (code < 200 || code >= 300) {
      // 明示的な拒否だけは次の通常起動で再確認できるようにする。
      Object.keys(additions).forEach(key => props.deleteProperty(key));
      nextState.delivery = 'rejected';
      props.setProperty('HANDOFF_WEEK_STATE', JSON.stringify(nextState));
      return {success: false, error: 'ALERT_REJECTED'};
    }
    nextState.delivery = 'accepted';
    props.setProperty('HANDOFF_WEEK_STATE', JSON.stringify(nextState));
    return {success: true, sent: 1, new_items: fresh.length, mode: 'notified', delivery: 'accepted'};
  } finally { lock.releaseLock(); }
}
