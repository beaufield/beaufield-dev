// ============================================================
// Beaufield 発注アプリ - Google Apps Script バックエンド
// ============================================================
// [重要] コードにIDを直書きしない。以下の手順でスクリプトプロパティに設定すること。
//
// GASエディタ → 「プロジェクトの設定」→「スクリプトプロパティ」→「プロパティを追加」
//   SPREADSHEET_ID    : 発注管理データのスプレッドシートID
//   AUTH_SHEET_ID     : beaufield-auth スプレッドシートID（共通）
//   REORDER_API_KEY   : 発注点・発注提案更新用APIキー（Pythonスクリプトと共有）
//   LINEWORKS_WEBHOOK : LINE WORKS Incoming Webhook URL（任意・発注提案の通知用）
//
// 発注先マスターの拡張列（シートに直接入力・空欄なら既定値7日）:
//   F列 = リードタイム(日)   発注してから入荷するまでの日数
//   G列 = 発注サイクル(日)   そのメーカーへ発注する間隔（週1なら7）
//   J列 = 最低発注金額(税抜) これ未満だと発注できないメーカーの下限額。空欄=チェックしない
//   K列 = 最低金額の対象外   商品名にこのキーワードを含む商品は J列の集計に入れない（カンマ区切り）
//   ※ J・K は表示専用のチェック（v1.37.0）。下回っていても発注操作は止めない。
//     まとめ発注グループ所属商品は別の発注単位ルールで動くため自動的に対象外になる
//
// ============================================================

// スクリプトプロパティから機密値を取得（コードへの直書き禁止）
const _PROPS          = PropertiesService.getScriptProperties();
const SPREADSHEET_ID  = _PROPS.getProperty('SPREADSHEET_ID');
const AUTH_SHEET_ID   = _PROPS.getProperty('AUTH_SHEET_ID');
const UPDATE_SECRET   = _PROPS.getProperty('UPDATE_SECRET');   // 商品マスター更新用（Power Automate連携）
const DB_URL          = _PROPS.getProperty('DB_URL');          // §8: SupabaseプロジェクトURL（例 https://xxxx.supabase.co）
const DB_SECRET_KEY   = _PROPS.getProperty('DB_SECRET_KEY');   // §8: service_role相当のsecret key（apikeyヘッダーにのみ使う）
const VERSION         = 'v1.42.2';
const APP_NAME        = 'order-app';
const CACHE_TTL_SESSION = 60; // 権限変更・ログアウトを最大1分で反映
let _requestMetric = null;

function safeMetricField_(value, maxLength) {
  const text = String(value || '');
  return text.length <= (maxLength || 80) && /^[A-Za-z0-9_-]*$/.test(text) ? text : '';
}
const PROP_STUCK_NOTIFY_DAYS = 14; // 提案滞留の通知・「要対応」表示の閾値（日）。Phase M, v1.31.0〜

// Google Drive上の商品マスターCSVファイル名
// ※ 同名ファイルが複数ある場合はファイルIDで指定（下記コメント参照）
const PRODUCT_CSV_NAME = '商品.CSV';

// ファイルIDで直接指定する場合はこちらを使う（より確実）
// Google DriveでファイルをID確認後に設定: setProductFileId() を実行
const PRODUCT_FILE_ID_KEY = 'PRODUCT_FILE_ID'; // ScriptPropertiesのキー名

// シート名定数
const SHEET_HISTORY   = '発注履歴';
const SHEET_ITEMS     = '発注明細';
const SHEET_SUPPLIERS = '発注先マスター';
const SHEET_PRODUCTS  = '商品マスター';
const SHEET_REORDER   = '発注点マスター';
const SHEET_PROPOSALS = '発注提案';       // analyze_demand.py が週次で書き込む発注提案リスト
const SHEET_PROPOSAL_EXCL = '提案除外設定'; // 発注提案の対象外にする商品（カタログ等のノイズ除外用）
const SHEET_EXCESS     = '過剰在庫';       // analyze_demand.py が週次で書き込む過剰在庫リスト
const SHEET_EXCESS_ACK = '過剰在庫確認済み'; // 持ちすぎを承知の上で確認済みにした商品（意図的なまとめ仕入等）
const SHEET_KPI_HISTORY = '在庫KPI履歴';    // analyze_demand.py が実行日ごとに1行追記（同日再実行は上書き）
const SHEET_EOL         = '終売商品設定';   // 在庫はあるが再発注できない商品（キャンペーン終了等）。提案除外設定とは別枠
const SHEET_LOT_OVERRIDE = '最低発注数設定';  // 過去発注実績からの自動推定より優先する手動の最低発注数設定
const SHEET_DEAD        = '死蔵在庫';       // analyze_demand.py が毎回全面書き換えする死蔵在庫リスト（Phase E, v1.10.0〜）
const SHEET_DEAD_ACK    = '死蔵在庫確認済み'; // 死蔵と承知の上で確認済みにした商品（季節品・サンプル等）
const SHEET_RECEIVED    = '入荷済み記録';    // 入荷待ちを手動で「✓入荷済み」にした発注（Phase F, v1.24.0〜）
const SHEET_RECEIPT_AUTO = '入荷実績（自動）'; // analyze_demand.pyが仕入データと突合して入荷確認できた発注（Phase G, v1.25.0〜）
const SHEET_POSTING_LAG  = '計上ラグ（自動）'; // 仕入先ごとの「仕入日→仕入入力日」の実績中央値（Phase G, v1.25.0〜）
const SHEET_ORDER_GROUPS = '発注グループ設定'; // 系列合計が一定本数の倍数でしか発注できないメーカーの設定（Phase J, v1.27.0〜）
const SHEET_GROUP_STATUS = '発注グループ状況'; // analyze_demand.py がグループ別の発注時期判定を毎回全面書き換え（Phase J, v1.27.0〜）
const SHEET_PROP_STUCK   = '提案滞留';       // 「いつから不足しているか」を持つ滞留トラッキング（Phase M, v1.31.0〜）

// 入荷待ち判定パラメータ（Phase F, v1.24.0〜）
// 提案の抑制（on_order加算）はリードタイムまでで変更しない。入荷待ちリストへの表示だけ
// 予定日超過後もPENDING_GRACE_DAYS日は残し、「遅延」として警告する（§3.4参照）
const PENDING_GRACE_DAYS = 14;

// 発注先マスターの拡張列（F=リードタイム(日), G=発注サイクル(日)）
// 未入力の場合のフォールバック値。analyze_demand.py の計算に使う
const DEFAULT_LEAD_TIME_DAYS  = 7;
const DEFAULT_ORDER_CYCLE_DAYS = 7;

// メーカー発注書テンプレート定義（Drive配信用）
// スクリプトプロパティ ORDER_TEMPLATE_FOLDER_ID に Drive フォルダIDを設定すること
const ORDER_TEMPLATES = {
  'grandex':           '54.pdf',
  'chiyoda':           '48.pdf',
  'alpenrose':         '57.pdf',
  'pacific_v1':        '58-v1.pdf',
  'pacific_v2':        '58-v2.pdf',
  'sato_ox_v1':        '94-ox-v1.pdf',
  'melos':             '2.pdf',
  'melos_2025':        'メロス発注書2025年価格改定後.pdf',
  'adelans':           '82.pdf',
  'rhythm':            'リズム注文書2023冬～.pdf',
  'hokkaido_natural':  '北海道ナチュラルバイオ.pdf'
};

// ============================================================
// セッション検証
// beaufield-auth の sessions シートでトークンを照合する
// CacheService で 15 分間キャッシュしてシート読み込みを削減する
// （ログアウト即時反映が必要な運用ではない前提。他アプリと同一パターン）
// 戻り値: { valid: true, user_id } または { valid: false }
// ============================================================
// appName省略時は従来どおり APP_NAME('order-app') の権限を見る。
// stock-report（v1.35.0〜）のように order-app の権限を持たないユーザーにも
// 別のアプリとして権限を分けたい場合は、第2引数にその app_name を渡す。
// キャッシュキーもapp_nameごとに分けるため、双方の判定結果が混ざることはない。
function validateSession(token, appName) {
  appName = appName || APP_NAME;
  if (!token) return { valid: false };

  const cache    = CacheService.getScriptCache();
  const cacheKey = appName === APP_NAME
    ? 'sess_order_v2_' + token.slice(-32)
    : 'sess_' + appName + '_v1_' + token.slice(-32);
  const cached   = cache.get(cacheKey);
  if (cached !== null) {
    // §8 G1: expiresAt を持つ新形式のキャッシュだけを有効とする。
    // 期限の無い旧形式のキャッシュ（expiresAtが無い/数値でない）は無効としてシートを読み直す
    try {
      const c = JSON.parse(cached);
      if (typeof c.expiresAt === 'number' && c.expiresAt > Date.now()) return c;
    } catch(e) {}
  }

  try {
    const ss   = SpreadsheetApp.openById(AUTH_SHEET_ID);
    const sh   = ss.getSheetByName('sessions');
    // シート取得失敗は「セッション無効」ではなく一時障害。負キャッシュしない
    // （Google側の一時的な応答不良でも起こりうるため。負キャッシュすると
    //  有効なトークンがTTLの間ブロックされ続けてしまう）
    if (!sh) return { valid: false, transient: true };

    const data = sh.getDataRange().getValues();
    const now  = Date.now();

    for (let i = 1; i < data.length; i++) {
      const rowToken   = String(data[i][0]);
      const rowUserId  = String(data[i][1]);
      const rowExpires = Number(data[i][2]);

      if (rowToken === token) {
        if (rowExpires < now) {
          // 期限切れ → 拒否するだけ（v1.41.5〜行は削除しない）。
          // ロックなしの deleteRow は、同時に走るポータルのログイン時の掃除と行番号がずれて
          // 別の人の有効な行を消しうる。期限切れ行の掃除はポータルの _saveSession に任せる
          const r = { valid: false };
          cache.put(cacheKey, JSON.stringify(r), 60);
          return r;
        }
        const usersSh = ss.getSheetByName('users');
        const rolesSh = ss.getSheetByName('user_app_roles');
        if (!usersSh || !rolesSh) return { valid: false, transient: true };

        const users = usersSh.getDataRange().getValues();
        let userRow = null;
        for (let j = 1; j < users.length; j++) {
          if (String(users[j][0]) === rowUserId) { userRow = users[j]; break; }
        }
        if (!userRow || !(userRow[3] === true || userRow[3] === 'TRUE')) {
          return { valid: false };
        }

        const roles = rolesSh.getDataRange().getValues();
        let role = '';
        for (let j = 1; j < roles.length; j++) {
          if (String(roles[j][0]) === rowUserId && String(roles[j][1]) === appName) {
            role = String(roles[j][2] || '').trim().toLowerCase();
            break;
          }
        }
        if (!role || role === 'none') return { valid: false };

        const r = {
          valid: true,
          user_id: rowUserId,
          name: String(userRow[1] || rowUserId),
          is_admin: userRow[5] === true || userRow[5] === 'TRUE',
          role: role,
          expiresAt: rowExpires // §8 G1: issueDbToken がJWTのexpの上限に使う（元セッションより長くしない）
        };
        cache.put(cacheKey, JSON.stringify(r), CACHE_TTL_SESSION);
        return r;
      }
    }
  } catch(e) {
    // 認証シートを読めなかった＝一時障害。ここも負キャッシュしない（上記と同じ理由）
    Logger.log('セッション検証エラー: ' + e);
    return { valid: false, transient: true };
  }
  // ここに到達＝シートは読めたがトークンが見つからなかった＝本物の無効
  const r = { valid: false };
  cache.put(cacheKey, JSON.stringify(r), 60);
  return r;
}

// ============================================================
// §8 G2: Supabase用の通行証（JWT）を発行する
// ============================================================
const DB_JWT_TTL_SEC = 8 * 60 * 60; // 8時間（§17既定値。元セッション期限が先ならそちら）

// GAS・Python・試験スクリプトで同じ式を使う（Supabase移行_設計プラン.md §8 G2）
function uuidFromUserId_(userId) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'beaufield-user:' + userId, Utilities.Charset.UTF_8)
            .slice(0, 16).map(x => (x + 256) % 256);
  b[6] = (b[6] & 0x0f) | 0x50;               // version 5 風
  b[8] = (b[8] & 0x3f) | 0x80;               // variant
  const h = b.map(x => x.toString(16).padStart(2, '0')).join('');
  return h.slice(0,8)+'-'+h.slice(8,12)+'-'+h.slice(12,16)+'-'+h.slice(16,20)+'-'+h.slice(20);
}
function b64url_(bytesOrString) {
  return Utilities.base64EncodeWebSafe(bytesOrString).replace(/=+$/, '');
}
// スクリプトプロパティの入力欄は1行しか入力できないため、PEM形式の秘密鍵を貼り付けると
// 内部の改行が失われることがある。改行の有無にかかわらず正しいPEM形式に組み直す
function _normalizePemKey_(raw) {
  if (!raw) return raw;
  const m = raw.match(/-----BEGIN ([A-Z ]+)-----/);
  const label = m ? m[1] : 'PRIVATE KEY';
  const body = raw
    .replace(/-----BEGIN [A-Z ]+-----/, '')
    .replace(/-----END [A-Z ]+-----/, '')
    .replace(/[\r\n\s]/g, '');
  const lines = [];
  for (let i = 0; i < body.length; i += 64) lines.push(body.slice(i, i + 64));
  return '-----BEGIN ' + label + '-----\n' + lines.join('\n') + '\n-----END ' + label + '-----\n';
}
// auth = validateSession() の戻り値（expiresAt必須）。app は 'order-app'・'stock-report'・'stocktake'
// stocktake のときだけ、棚卸しの役割（user/admin）を app_role として載せる（棚卸しアプリ 仕様書 §4.2）
function issueDbJwt_(auth, app, sessionExpiresAt) {
  const now = Math.floor(Date.now() / 1000);
  const exp = Math.min(Math.floor(sessionExpiresAt / 1000), now + (app === 'yoyaku-kanri' ? 300 : DB_JWT_TTL_SEC));
  // 問屋商品マスター（wholesale）は別の Supabase プロジェクトなので、専用の鍵で署名する。
  // 鍵が未設定なら発行しない（発注アプリの鍵で代わりに署名しない）
  const ws = app === 'wholesale';
  const kid = _PROPS.getProperty(ws ? 'WS_JWT_KID' : 'DB_JWT_KID');
  const pemRaw = _PROPS.getProperty(ws ? 'WS_JWT_PRIVATE_KEY' : 'DB_JWT_PRIVATE_KEY');
  if (ws && (!kid || !pemRaw)) throw new Error('WHOLESALE_KEY_MISSING');
  const header  = { alg: 'RS256', typ: 'JWT', kid: kid };
  const payload = { iss: 'beaufield-order-gas', aud: 'authenticated', role: 'authenticated',
                    sub: uuidFromUserId_(auth.user_id), app: app, user_id: auth.user_id, iat: now, exp: exp };
  if (app === 'stocktake' || app === 'yoyaku-kanri' || ws) payload.app_role = auth.role;
  if (ws) payload.name = auth.name; // 問屋商品マスターの画面と操作の記録に出す表示名
  // b64url_ は日本語を「?」にするため、英数字だけの書き方（\\uXXXX）に直してから渡す（日本語がなければ何も変わらない）
  const body = JSON.stringify(payload).replace(/[^\x00-\x7f]/g, c => '\\u' + c.charCodeAt(0).toString(16).padStart(4, '0'));
  const input = b64url_(JSON.stringify(header)) + '.' + b64url_(body);
  const pem = _normalizePemKey_(pemRaw);
  const sig = Utilities.computeRsaSha256Signature(input, pem);
  return { token: input + '.' + b64url_(sig), exp: exp };
}

// ============================================================
// §3-5 G7: 試験用GASでだけ意味を持つ検査。DB関連の関数の先頭で呼ぶ
// ============================================================
function assertTestEnv_() {
  const env = _PROPS.getProperty('ENV');
  if (env !== 'test' && env !== 'prod') {
    throw new Error('ENV スクリプトプロパティが test/prod のどちらでもありません（現在の値: ' + env + '）。停止します。');
  }
  if (env === 'test') {
    const prodSpreadsheetGuard = _PROPS.getProperty('PROD_SPREADSHEET_ID_GUARD');
    const prodAuthGuard        = _PROPS.getProperty('PROD_AUTH_SHEET_ID_GUARD');
    if (prodSpreadsheetGuard && SPREADSHEET_ID === prodSpreadsheetGuard) {
      throw new Error('試験用GASのSPREADSHEET_IDが本番と同じです。停止します。');
    }
    if (prodAuthGuard && AUTH_SHEET_ID === prodAuthGuard) {
      throw new Error('試験用GASのAUTH_SHEET_IDが本番と同じです。停止します。');
    }
    if (_PROPS.getProperty('LINEWORKS_WEBHOOK')) {
      throw new Error('試験用GASにLINEWORKS_WEBHOOKが設定されています。全社員への誤通知を防ぐため停止します。');
    }
  }
}

// ============================================================
// §8: Supabase の管理用（service_role）RPCを呼ぶ共通関数
// ============================================================
function callDbAdmin_(name, p) {
  const res = UrlFetchApp.fetch(DB_URL + '/rest/v1/rpc/' + name, {
    method: 'post',
    contentType: 'application/json',
    headers: { apikey: DB_SECRET_KEY }, // secret keyはapikeyにだけ入れる（JWTではないのでAuthorizationには入れない）
    payload: JSON.stringify({ p: p }),
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code !== 200) {
    Logger.log('callDbAdmin_ ' + name + ' HTTP ' + code + ': ' + res.getContentText().slice(0, 200));
    return { success: false, error: 'DB_HTTP_' + code, detail: res.getContentText().slice(0, 300) };
  }
  return JSON.parse(res.getContentText());
}

// ============================================================
// §8 G3: 同期トリガー（5分おき）— 利用者・設定をSupabaseへ反映する
// ============================================================
function syncToDb_() {
  assertTestEnv_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return; // 前回の同期がまだ動いている
  try {
    const generation = Date.now(); // 読み取りを始める直前の時刻。users・configで同じ値を使う

    // ---- users・user_app_roles ----
    let users;
    try {
      const authSs   = SpreadsheetApp.openById(AUTH_SHEET_ID);
      const usersSh  = authSs.getSheetByName('users');
      const rolesSh  = authSs.getSheetByName('user_app_roles');
      if (!usersSh || !rolesSh) throw new Error('users/user_app_rolesシートが見つかりません');

      const rolesByUser = {}; // user_id -> { 'order-app': role, 'stock-report': role }
      rolesSh.getDataRange().getValues().slice(1).forEach(r => {
        const uid = String(r[0] || '').trim();
        const app = String(r[1] || '').trim();
        const role = String(r[2] || '').trim().toLowerCase();
        if (!uid || !app) return;
        if (!rolesByUser[uid]) rolesByUser[uid] = {};
        rolesByUser[uid][app] = role;
      });

      users = usersSh.getDataRange().getValues().slice(1)
        .filter(r => String(r[0] || '').trim() !== '')
        .map(r => {
          const userId = String(r[0]).trim();
          const roles = rolesByUser[userId] || {};
          return {
            userId:    userId,
            userUuid:  uuidFromUserId_(userId),
            name:      String(r[1] || '').trim(),
            active:    r[3] === true || r[3] === 'TRUE',
            isAdmin:   r[5] === true || r[5] === 'TRUE',
            orderRole: roles['order-app'] || 'none',
            stockRole: roles['stock-report'] || 'none'
          };
        });
      if (users.length === 0) throw new Error('usersが0行です');
    } catch (e) {
      Logger.log('syncToDb_ users読み取り失敗のため送信を中止: ' + e);
      users = null;
    }
    if (users) {
      const r = callDbAdmin_('sync_users', { generation: generation, users: users });
      if (!r || r.success !== true) Logger.log('sync_users失敗: ' + JSON.stringify(r));
    }

    // ---- 発注グループ設定・発注先マスターのリード/サイクル ----
    let orderGroups, supplierLeadCycle;
    try {
      orderGroups = readOrderGroups_().map(g => Object.assign({}, g, { sheetRow: 0 }));
      const suppData = getSheet(SHEET_SUPPLIERS).getDataRange().getValues();
      supplierLeadCycle = suppData.slice(1)
        .filter(r => r[0] !== '' && r[0] !== null)
        .map(r => ({
          code: String(r[0]).trim(),
          leadTimeDays: parseFloat(r[5]) > 0 ? parseFloat(r[5]) : null,
          orderCycleDays: parseFloat(r[6]) > 0 ? parseFloat(r[6]) : null
        }));
    } catch (e) {
      Logger.log('syncToDb_ 設定読み取り失敗のため送信を中止: ' + e);
      orderGroups = null;
    }
    if (orderGroups) {
      const r = callDbAdmin_('sync_config', { generation: generation, orderGroups: orderGroups, supplierLeadCycle: supplierLeadCycle });
      if (!r || r.success !== true) Logger.log('sync_config失敗: ' + JSON.stringify(r));
    }
  } catch (e) {
    Logger.log('syncToDb_ 失敗: ' + e);
  } finally {
    lock.releaseLock();
    try { ykMaintenance_(); } catch(e) { Logger.log('予約の追加定期処理が失敗'); }
  }
}

// エディタで1回実行するトリガー作成関数（既存の同名トリガーは消してから作る）
function setDbSyncTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncToDb_')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncToDb_').timeBased().everyMinutes(5).create();
}

// ============================================================
// 仕入先のDB→Sheets同期（15分おき）。旧画面専用の写しは終了。
// リードタイム・発注サイクルの入力元シートとの対応を保つため、このトリガーは維持する。
// ============================================================
function setDbSheetCopyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'copyChangesToSheets_')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('copyChangesToSheets_').timeBased().everyMinutes(15).create();
}

// ============================================================
// §13-3: 影運用（S2）の毎晩の取り込み。トリガーは毎日 2:00〜3:00 に migrateToDbNightly_ を1回動かす
// 切替（S3）の手順2でこのトリガーを削除する。念のため writer が shadow でない間は何もしない
// ============================================================
function setDbMigrateTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'migrateToDbNightly_')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('migrateToDbNightly_').timeBased().everyDays(1).atHour(2).create();
}
function deleteDbMigrateTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'migrateToDbNightly_')
    .forEach(t => ScriptApp.deleteTrigger(t));
}
function migrateToDbNightly_() {
  assertTestEnv_();
  const w = callDbAdmin_('get_writer', {});
  if (!w || w.success !== true || w.writer !== 'shadow') {
    Logger.log('migrateToDbNightly_ スキップ: writer=' + (w && w.writer) + '（shadow のときだけ取り込む）');
    return;
  }
  const r = migrateToDb();
  Logger.log('migrateToDbNightly_ success=' + (r && r.success) + ' mismatch=' + JSON.stringify(r && r.mismatch) + ' elapsedMs=' + (r && r.elapsedMs));
}

// 単一キー(商品コード)の設定/確認済みシートへ current を反映する共通ヘルパー。
// headerRow: [キー列名, 名前列, 中間列（理由/ロット/数量など・null可）, 担当者列, 日時列]
// midKey: current内の中間列に対応するキー名（'reason'|'lot'|null）
function upsertOrDeleteSimpleSheetRow_(ss, sheetName, headerRow, code, current, midKey, byKey) {
  let sh = ss.getSheetByName(sheetName);
  if (!current || current.active !== true) {
    if (!sh || sh.getLastRow() < 2) return;
    deleteExactRows_(sh, 1, code);
    return;
  }
  if (!sh) { sh = ss.insertSheet(sheetName); sh.appendRow(headerRow); }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  const mid = midKey ? (current[midKey] != null ? current[midKey] : '') : undefined;
  const row = mid !== undefined
    ? [code, current.name || '', mid, current[byKey] || '', now]
    : [code, current.name || '', current[byKey] || '', now];
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  let found = -1;
  for (let i = 0; i < rows.length; i++) { if (String(rows[i][0]).trim() === code) { found = i + 2; break; } }
  if (found !== -1) sh.getRange(found, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function copyChangesToSheets_() {
  assertTestEnv_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return; // 前回の写しがまだ動いている
  try {
    const seqProp = 'DB_SHEET_COPY_SEQ';
    let afterSeq = parseInt(_PROPS.getProperty(seqProp), 10);
    if (!(afterSeq >= 0)) afterSeq = 0;

    const res = callDbAdmin_('get_changes_since', { afterSeq: afterSeq, limit: 200 });
    if (!res || res.success !== true) { Logger.log('copyChangesToSheets_ get_changes_since失敗: ' + JSON.stringify(res)); return; }
    const allChanges = res.changes || [];
    if (allChanges.length === 0) return;
    if (!_PROPS.getProperty('LEGACY_SHEET_COPY_FINAL_SEQ')) {
      _PROPS.setProperty('LEGACY_SHEET_COPY_FINAL_SEQ', String(afterSeq));
    }
    // 旧画面の履歴・明細・受領・設定の写しは終了。仕入先はリード/サイクル同期のため残す。
    // change_log自体は削除しない。必要時は旧版とコピー位置を照合して再構築する。
    const changes = allChanges.filter(ch => ch.kind === 'supplier');
    if (changes.length === 0) {
      _PROPS.setProperty(seqProp, String(res.lastSeq));
      return;
    }

    changes.forEach(function(ch) {
      const cur = ch.current;
      if (ch.kind === 'supplier') {
        const sh = getSheet(SHEET_SUPPLIERS);
        const code = ch.entityKey;
        const data = sh.getDataRange().getValues();
        let found = -1;
        for (let i = 1; i < data.length; i++) { if (String(data[i][0]).trim() === code) { found = i + 1; break; } }
        if (!cur || cur.active !== true) {
          if (found !== -1) sh.deleteRow(found);
        } else {
          const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
          if (found !== -1) {
            // F・G(リードタイム・サイクル)はシート直接入力の列なのでここでは触らない
            sh.getRange(found, 1, 1, 5).setValues([[code, cur.name || '', cur.fax || '', now, cur.outputMethods || '']]);
            sh.getRange(found, 8, 1, 1).setValue(cur.note || '');
            sh.getRange(found, 9, 1, 1).setNumberFormat('@').setValue(cur.deadline || '');
            sh.getRange(found, 10, 1, 1).setValue(cur.minOrderAmount || 0);
            sh.getRange(found, 11, 1, 1).setNumberFormat('@').setValue(cur.minOrderExcludes || '');
          } else {
            sh.appendRow([code, cur.name || '', cur.fax || '', now, cur.outputMethods || '', '', '', cur.note || '', '', cur.minOrderAmount || 0, cur.minOrderExcludes || '']);
            const newRow = sh.getLastRow();
            sh.getRange(newRow, 9, 1, 1).setNumberFormat('@').setValue(cur.deadline || '');
            sh.getRange(newRow, 11, 1, 1).setNumberFormat('@').setValue(cur.minOrderExcludes || '');
          }
        }
      }
      // config・import・writer は写しの対象外（§12-2）
    });

    SpreadsheetApp.flush();
    _PROPS.setProperty(seqProp, String(res.lastSeq));
  } catch (e) {
    Logger.log('copyChangesToSheets_ 失敗（次回同じseqからやり直し）: ' + e);
  } finally {
    lock.releaseLock();
    try { ykBackup_(); } catch(e) { Logger.log('予約の追加定期処理が失敗'); }
  }
}

// ============================================================
// §8 G6: 旧書き込みの停止（LEGACY_WRITER）
// ============================================================
// 'open'（未設定含む）ならtrue、'closed'ならfalse
function isLegacyWriterOpen_() {
  return _PROPS.getProperty('LEGACY_WRITER') !== 'closed';
}
function legacyWriterClosedResponse_() {
  return { success: false, error: 'MOVED_TO_DB', message: '新しい発注アプリに移行しました。画面を再読み込みしてください' };
}
// エディタで実行。どちらもスクリプトロックを取ってからプロパティを書く
// （ロックが取れた時点で、実行中だった旧書き込みはすべて終わっている）
function closeLegacyWriter() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    _PROPS.setProperty('LEGACY_WRITER', 'closed');
    Logger.log('LEGACY_WRITER を closed にしました: ' + new Date());
  } finally {
    lock.releaseLock();
  }
}
function openLegacyWriter() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    _PROPS.setProperty('LEGACY_WRITER', 'open');
    Logger.log('LEGACY_WRITER を open にしました: ' + new Date());
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// §8 G8: 切り戻し用 - 提案シートへ「今効いている設定」を当て直す（エディタで実行）
// ============================================================
function reapplyEffectiveToProposals_(analysisId) {
  assertTestEnv_();
  const writerRes = callDbAdmin_('get_writer', {});
  if (!writerRes || writerRes.writer !== 'closed') {
    throw new Error('writerがclosedではないため停止します（現在値: ' + (writerRes && writerRes.writer) + '）');
  }
  const exp = callDbAdmin_('get_analysis_export', { analysisId: analysisId });
  if (!exp || exp.success !== true) {
    throw new Error('get_analysis_exportに失敗しました: ' + JSON.stringify(exp));
  }
  const hiddenCodes = (exp.effective && exp.effective.hiddenCodes) || [];
  const lotByCode = (exp.effective && exp.effective.lotByCode) || {};

  const ss = getSS();
  const prSh = ss.getSheetByName(SHEET_PROPOSALS);
  let deletedRows = 0, lotRows = 0;
  if (prSh && prSh.getLastRow() > 1) {
    // 1回読んで、隠す商品の行番号を求め、後ろから削除する（商品ごとにシート全体を読み直さない。
    // 旧実装は隠す商品・ロット設定ごとに全体を読み直し、数百回で6分の実行時間を超えた）
    const hidden = {};
    hiddenCodes.forEach(function(c) { hidden[String(c).trim()] = true; });
    const codes = prSh.getRange(2, 1, prSh.getLastRow() - 1, 1).getValues();
    for (let i = codes.length - 1; i >= 0; i--) {
      if (hidden[String(codes[i][0]).trim()]) { prSh.deleteRow(i + 2); deletedRows++; }
    }
    // 提案数量(I)・最低発注数(J)・提案金額(R)を、今効いているロットで当て直す（applyLotToProposal_ と同じ計算。列ごとに1回で書く）
    if (prSh.getLastRow() > 1 && Object.keys(lotByCode).length > 0) {
      const n = prSh.getLastRow() - 1;
      const data = prSh.getRange(2, 1, n, 21).getValues();
      const ij = [];
      const rr = [];
      data.forEach(function(row) {
        let qty = row[8], lotVal = row[9], amount = row[17];
        const lot = Number(lotByCode[String(row[0]).trim()]);
        if (lot > 0) {
          lotRows++;
          lotVal = lot;
          if (String(row[20] || '').trim() === '') {   // U列=グループID があるときは J列(最低発注数)だけ更新
            const stock = parseFloat(row[5]) || 0, onOrder = parseFloat(row[6]) || 0, recommended = parseFloat(row[7]) || 0;
            const unitCost = parseFloat(row[16]) || 0;
            const shortage = recommended - (stock + onOrder);
            qty = shortage > 0 ? Math.ceil(shortage / lot) * lot : 0;
            amount = Math.round(unitCost * qty);
          }
        }
        ij.push([qty, lotVal]);
        rr.push([amount]);
      });
      prSh.getRange(2, 9, n, 2).setValues(ij);
      prSh.getRange(2, 18, n, 1).setValues(rr);
    }
  }
  Logger.log('reapplyEffectiveToProposals_ 完了: hiddenRowsDeleted=' + deletedRows + ' lotRowsApplied=' + lotRows);
  return { hiddenCodes: hiddenCodes.length, lotCodes: Object.keys(lotByCode).length, deletedRows: deletedRows, lotRows: lotRows };
}

// ============================================================
// §13-2: 旧シート→DBの取り込み migrateToDb()（S2の毎晩2:00・S3の最終取り込み）
// staging に全件を送り、import_finish が1トランザクションで範囲ごと置換する。同じデータなら何度実行しても同じ結果
// ============================================================
const MIGRATE_BATCH_ROWS = 500;

function migrateCellStr_(v, fmt) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', fmt || 'yyyy-MM-dd HH:mm:ss');
  return String(v === null || v === undefined ? '' : v).trim();
}
function migrateDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  const m = String(v || '').match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
// 登録日時。読めなければ null（DBでは発注日の0時として扱う）
function migrateTimestamp_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ss") + '+09:00';
  const m = String(v || '').match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (!m) return null;
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) + 'T' + ('0' + m[4]).slice(-2) + ':' + m[5] + ':' + (m[6] || '00') + '+09:00';
}
function migrateList_(v) {
  return String(v || '').split(',').map(function(x) { return x.trim(); }).filter(Boolean);
}

function migrateToDb() {
  assertTestEnv_();
  const started = Date.now();
  const ss = getSS();
  const read = function(name) {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  };
  const str = migrateCellStr_;

  // ---- 発注履歴（saveState が '' か 'COMPLETE' の行だけ。getOrders と同じ判定） ----
  const orders = [];
  const included = {};
  const seenRequestIds = {};
  const report = { skippedPending: 0, skippedNoDate: 0, duplicateRequestIds: [], duplicateOrderNos: [] };
  read(SHEET_HISTORY).forEach(function(r, i) {
    const orderNo = str(r[0]);
    if (!orderNo) return;
    const state = str(r[13]);
    if (state !== '' && state !== 'COMPLETE') { report.skippedPending++; return; }
    const date = migrateDate_(r[1]);
    if (!date) { report.skippedNoDate++; return; }
    if (included[orderNo]) { report.duplicateOrderNos.push(orderNo); return; }
    let requestId = str(r[10]);
    const requestHash = str(r[11]);
    // 過去データで同じ requestId が2行ある場合、2行目以降は照会の対象から外す（DBの一意制約で取り込み全体が止まるのを防ぐ）
    if (requestId && seenRequestIds[requestId]) { report.duplicateRequestIds.push(orderNo); requestId = ''; }
    if (requestId) seenRequestIds[requestId] = true;
    included[orderNo] = true;
    orders.push({
      key: orderNo, order_no: orderNo, order_date: date,
      supplier_code: str(r[2]), supplier_name: str(r[3]), fax: str(r[4]), staff: str(r[5]),
      item_count: Number(r[6]) || 0, output_type: str(r[7]),
      created_at: migrateTimestamp_(r[8]), created_by: str(r[9]),
      request_id: requestId || ('legacy-' + orderNo),
      request_hash: requestId && requestHash ? requestHash : 'legacy',
      request_hash_kind: requestId && requestHash ? 'gas-v1' : 'legacy-none',
      revision_base_order_no: str(r[12]), sheet_row: i + 2
    });
  });

  // ---- 発注明細（取り込む発注の明細だけ。シートでの並び順が lineNo。JAN・コードが数値型セルだったかを送る） ----
  const items = [];
  const lineNo = {};
  read(SHEET_ITEMS).forEach(function(r) {
    const orderNo = str(r[0]);
    if (!included[orderNo]) return;
    lineNo[orderNo] = (lineNo[orderNo] || 0) + 1;
    items.push({
      key: orderNo + '#' + lineNo[orderNo], orderNo: orderNo, lineNo: lineNo[orderNo],
      jan: str(r[1]), code: str(r[2]), name: str(r[3]),
      qty: (typeof r[4] === 'number') ? r[4] : str(r[4]), unit: str(r[5]), memo: str(r[6]),
      isHandwritten: r[7] === true || str(r[7]).toUpperCase() === 'TRUE',
      janNumeric: typeof r[1] === 'number', codeNumeric: typeof r[2] === 'number'
    });
  });

  // ---- 設定・受領・発注先 ----
  const codeRows = function(name) { return read(name).filter(function(r) { return str(r[0]); }); };
  const setting = function(r) { return { key: str(r[0]), code: str(r[0]), name: str(r[1]), reason: str(r[2]), addedBy: str(r[3]) }; };
  const ack = function(r) { return { key: str(r[0]), code: str(r[0]), name: str(r[1]), reason: str(r[2]), ackedBy: str(r[3]) }; };
  const kinds = {
    order: orders,
    order_item: items,
    proposal_exclusion: codeRows(SHEET_PROPOSAL_EXCL).map(setting),
    eol_flag: codeRows(SHEET_EOL).map(setting),
    lot_override: codeRows(SHEET_LOT_OVERRIDE).map(function(r) {
      return { key: str(r[0]), code: str(r[0]), name: str(r[1]), lot: Math.max(1, parseInt(r[2], 10) || 1), addedBy: str(r[3]) };
    }),
    excess_ack: codeRows(SHEET_EXCESS_ACK).map(ack),
    dead_ack: codeRows(SHEET_DEAD_ACK).map(ack),
    received_mark: read(SHEET_RECEIVED).filter(function(r) { return str(r[0]) && str(r[1]); }).map(function(r) {
      return { key: str(r[0]) + '|' + str(r[1]), orderNo: str(r[0]), code: str(r[1]), name: str(r[2]),
        qty: (typeof r[3] === 'number') ? r[3] : str(r[3]), ackedBy: str(r[4]) };
    }),
    supplier: read(SHEET_SUPPLIERS).map(function(r, i) { return { r: r, row: i + 2 }; })
      .filter(function(x) { return str(x.r[0]); }).map(function(x) {
        const r = x.r;
        return { key: str(r[0]), code: str(r[0]), name: str(r[1]), fax: str(r[2]), outputMethods: migrateList_(r[4]),
          note: str(r[7]), deadline: cellToStr(r[8], 'HH:mm').trim(),
          minOrderAmount: parseFloat(String(r[9] || '').replace(/[,，¥\s]/g, '')) || 0,
          minOrderExcludes: migrateList_(r[10]), sheetRow: x.row };
      })
  };
  // 同じキーが2行あると staging で1行に畳まれ件数が合わなくなるので、先に1行へ寄せる（後の行を採用）
  const expected = {};
  Object.keys(kinds).forEach(function(kind) {
    const byKey = {};
    kinds[kind].forEach(function(row) { byKey[row.key] = row; });
    const dup = kinds[kind].length - Object.keys(byKey).length;
    if (dup > 0) report['duplicateKeys_' + kind] = dup;
    kinds[kind] = Object.keys(byKey).map(function(k) { return byKey[k]; });
    expected[kind] = kinds[kind].length;
  });

  const batchId = 'migrate-' + Utilities.getUuid();
  const begin = callDbAdmin_('import_begin', { batchId: batchId });
  if (!begin || begin.success !== true) {
    Logger.log('migrateToDb import_begin 失敗: ' + JSON.stringify(begin));
    return { success: false, step: 'import_begin', detail: begin };
  }
  const kindList = Object.keys(kinds);
  for (let k = 0; k < kindList.length; k++) {
    const kind = kindList[k];
    const rows = kinds[kind];
    for (let i = 0; i < rows.length; i += MIGRATE_BATCH_ROWS) {
      const put = callDbAdmin_('import_put', { batchId: batchId, kind: kind, rows: rows.slice(i, i + MIGRATE_BATCH_ROWS) });
      if (!put || put.success !== true) {
        Logger.log('migrateToDb import_put 失敗: ' + kind + ' ' + i + ' ' + JSON.stringify(put));
        return { success: false, step: 'import_put', kind: kind, at: i, detail: put };
      }
    }
  }
  const fin = callDbAdmin_('import_finish', { batchId: batchId, expected: expected });
  if (!fin || fin.success !== true) {
    Logger.log('migrateToDb import_finish 失敗: ' + JSON.stringify(fin));
    return { success: false, step: 'import_finish', detail: fin, expected: expected };
  }

  // §13-2 手順4: DB側の件数とシート側の件数を並べてログに出す
  const counts = callDbAdmin_('get_counts', {});
  const compare = counts && counts.success ? {
    orders: [expected.order, counts.orders], orderItems: [expected.order_item, counts.orderItems],
    proposalExclusions: [expected.proposal_exclusion, counts.proposalExclusions],
    eolFlags: [expected.eol_flag, counts.eolFlags], lotOverrides: [expected.lot_override, counts.lotOverrides],
    suppliers: [expected.supplier, counts.suppliers]
  } : null;
  const mismatch = compare ? Object.keys(compare).filter(function(k) { return compare[k][0] !== compare[k][1]; }) : ['get_counts'];
  const result = { success: mismatch.length === 0, batchId: batchId, expected: expected, finish: fin.counts,
    compare: compare, mismatch: mismatch, report: report, elapsedMs: Date.now() - started };
  Logger.log('migrateToDb: ' + JSON.stringify(result));
  return result;
}

// ============================================================
// §13-4 手順7 / §13-5 手順4: verifyDbAgainstSheets_() — シートとDBの内容照合（読み取りのみ）
// 差が1件でもあれば success:false。切替・切り戻しはこの結果がOKでなければ進めない
// ============================================================
function verifyDbAgainstSheets_() {
  assertTestEnv_();
  const str = function(v) { return String(v === null || v === undefined ? '' : v).trim(); };
  const num = function(v) { const n = (typeof v === 'number') ? v : parseFloat(String(v).replace(/,/g, '')); return isFinite(n) ? n : 0; };
  const diffs = [];
  const note = function(kind, key, field, sheetVal, dbVal) {
    if (diffs.length < 50) diffs.push({ kind: kind, key: key, field: field, sheet: sheetVal, db: dbVal });
  };
  let diffTotal = 0;
  const diff = function(kind, key, field, a, b) { diffTotal++; note(kind, key, field, a, b); };

  // ---- 発注（シートは saveState が '' か COMPLETE の行だけ。migrateToDb と同じ判定） ----
  const histSh = getSheet(SHEET_HISTORY);
  const itemsSh = getSheet(SHEET_ITEMS);
  const hist = histSh.getLastRow() < 2 ? [] : histSh.getRange(2, 1, histSh.getLastRow() - 1, 14).getValues();
  const itemRows = itemsSh.getLastRow() < 2 ? [] : itemsSh.getRange(2, 1, itemsSh.getLastRow() - 1, 9).getValues();
  const sheetItems = {};
  itemRows.forEach(function(r) {
    const no = str(r[0]);
    if (!no) return;
    (sheetItems[no] = sheetItems[no] || []).push({ jan: str(r[1]), code: str(r[2]), name: str(r[3]), qty: num(r[4]),
      unit: str(r[5]), memo: str(r[6]), isHandwritten: r[7] === true || str(r[7]).toUpperCase() === 'TRUE' });
  });
  const sheetOrders = {};
  hist.forEach(function(r) {
    const no = str(r[0]);
    const state = str(r[13]);
    if (!no || (state !== '' && state !== 'COMPLETE')) return;
    sheetOrders[no] = { date: (r[1] instanceof Date) ? Utilities.formatDate(r[1], 'Asia/Tokyo', 'yyyy-MM-dd') : migrateDate_(r[1]),
      supplierCode: str(r[2]), staff: str(r[5]), itemCount: num(r[6]), requestId: str(r[10]) || ('legacy-' + no), fax: str(r[4]),
      revisionBaseOrderNo: str(r[12]) };
  });

  const dbOrders = {};
  let after = '';
  for (let guard = 0; guard < 200; guard++) {
    const res = callDbAdmin_('get_verify_export', { kind: 'orders', after: after, limit: 300 });
    if (!res || res.success !== true) return { success: false, step: 'get_verify_export(orders)', detail: res };
    const list = res.orders || [];
    list.forEach(function(o) { dbOrders[o.orderNo] = o; });
    if (list.length < 300) break;
    after = list[list.length - 1].orderNo;
  }

  const sheetNos = Object.keys(sheetOrders), dbNos = Object.keys(dbOrders);
  sheetNos.forEach(function(no) { if (!dbOrders[no]) diff('order', no, 'missingInDb', true, false); });
  dbNos.forEach(function(no) { if (!sheetOrders[no]) diff('order', no, 'missingInSheet', false, true); });
  let itemsCompared = 0;
  sheetNos.forEach(function(no) {
    const s = sheetOrders[no], d = dbOrders[no];
    if (!d) return;
    if (s.date !== d.date) diff('order', no, 'date', s.date, d.date);
    if (s.supplierCode !== d.supplierCode) diff('order', no, 'supplierCode', s.supplierCode, d.supplierCode);
    if (s.staff !== d.staff) diff('order', no, 'staff', s.staff, d.staff);
    if (s.itemCount !== d.itemCount) diff('order', no, 'itemCount', s.itemCount, d.itemCount);
    if (s.requestId !== d.requestId) diff('order', no, 'requestId', s.requestId, d.requestId);
    if (s.fax !== d.fax) diff('order', no, 'fax', s.fax, d.fax);
    const si = sheetItems[no] || [], di = d.items || [];
    if (si.length !== di.length) { diff('order', no, 'itemLines', si.length, di.length); return; }
    for (let i = 0; i < si.length; i++) {
      itemsCompared++;
      ['code', 'unit', 'memo', 'jan', 'name'].forEach(function(f) {
        if (si[i][f] !== str(di[i][f])) diff('item', no + '#' + (i + 1), f, si[i][f], str(di[i][f]));
      });
      if (si[i].qty !== num(di[i].qty)) diff('item', no + '#' + (i + 1), 'qty', si[i].qty, num(di[i].qty));
      if (si[i].isHandwritten !== (di[i].isHandwritten === true)) diff('item', no + '#' + (i + 1), 'isHandwritten', si[i].isHandwritten, di[i].isHandwritten);
    }
  });

  // ---- 設定・受領・発注先（集合として一致するか） ----
  const set = callDbAdmin_('get_verify_export', { kind: 'settings' });
  if (!set || set.success !== true) return { success: false, step: 'get_verify_export(settings)', detail: set };
  const ss = getSS();
  const col = function(name, c) {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(c, 1)).getValues().map(function(r) { return r; });
  };
  const codes = function(name) { return col(name, 1).map(function(r) { return str(r[0]); }).filter(Boolean).sort(); };
  const cmpList = function(kind, sheetList, dbList) {
    const a = sheetList.slice().sort(), b = (dbList || []).slice().sort();
    const sa = {}, sb = {};
    a.forEach(function(x) { sa[x] = true; }); b.forEach(function(x) { sb[x] = true; });
    Object.keys(sa).forEach(function(x) { if (!sb[x]) diff(kind, x, 'missingInDb', true, false); });
    Object.keys(sb).forEach(function(x) { if (!sa[x]) diff(kind, x, 'missingInSheet', false, true); });
  };
  cmpList('proposal_exclusion', codes(SHEET_PROPOSAL_EXCL), set.proposalExclusions);
  cmpList('eol_flag', codes(SHEET_EOL), set.eolFlags);
  cmpList('excess_ack', codes(SHEET_EXCESS_ACK), set.excessAcks);
  cmpList('dead_ack', codes(SHEET_DEAD_ACK), set.deadAcks);
  cmpList('received_mark', col(SHEET_RECEIVED, 2).filter(function(r) { return str(r[0]) && str(r[1]); })
    .map(function(r) { return str(r[0]) + '|' + str(r[1]); }), set.receivedMarks);
  const lotSheet = {};
  col(SHEET_LOT_OVERRIDE, 3).forEach(function(r) { if (str(r[0])) lotSheet[str(r[0])] = Math.max(1, parseInt(r[2], 10) || 1); });
  const lotDb = set.lotOverrides || {};
  Object.keys(lotSheet).forEach(function(c) { if (lotDb[c] === undefined) diff('lot_override', c, 'missingInDb', lotSheet[c], null); else if (Number(lotDb[c]) !== lotSheet[c]) diff('lot_override', c, 'lot', lotSheet[c], lotDb[c]); });
  Object.keys(lotDb).forEach(function(c) { if (lotSheet[c] === undefined) diff('lot_override', c, 'missingInSheet', null, lotDb[c]); });

  const supSheet = {};
  col(SHEET_SUPPLIERS, 11).forEach(function(r) {
    if (!str(r[0])) return;
    supSheet[str(r[0])] = { name: str(r[1]), fax: str(r[2]), outputMethods: migrateList_(r[4]).join(','), note: str(r[7]),
      deadline: cellToStr(r[8], 'HH:mm').trim(), minOrderAmount: parseFloat(String(r[9] || '').replace(/[,，¥\s]/g, '')) || 0,
      minOrderExcludes: migrateList_(r[10]).join(',') };
  });
  const supDb = {};
  (set.suppliers || []).forEach(function(s) { supDb[s.code] = s; });
  Object.keys(supSheet).forEach(function(c) {
    const a = supSheet[c], b = supDb[c];
    if (!b) { diff('supplier', c, 'missingInDb', true, false); return; }
    ['name', 'fax', 'outputMethods', 'note', 'deadline', 'minOrderExcludes'].forEach(function(f) { if (a[f] !== str(b[f])) diff('supplier', c, f, a[f], b[f]); });
    if (a.minOrderAmount !== num(b.minOrderAmount)) diff('supplier', c, 'minOrderAmount', a.minOrderAmount, b.minOrderAmount);
  });
  Object.keys(supDb).forEach(function(c) { if (!supSheet[c]) diff('supplier', c, 'missingInSheet', false, true); });

  const result = { success: diffTotal === 0, diffTotal: diffTotal, diffs: diffs,
    counts: { sheetOrders: sheetNos.length, dbOrders: dbNos.length, itemsCompared: itemsCompared, suppliers: Object.keys(supSheet).length } };
  Logger.log('verifyDbAgainstSheets_: ' + JSON.stringify(result));
  return result;
}

// ============================================================
// エントリーポイント（GET）
// ============================================================
function doGet(e) {
  return jsonResponse({ success: false, error: 'USE_POST' });
}

// ============================================================
// エントリーポイント（POST）
// application/x-www-form-urlencoded または application/json を受け付ける
// ============================================================
function doPost(e) {
  // JSON ボディを優先して解析（Power AutomateからのPOST対応）
  let p = {};
  let action = '';
  if (e && e.postData && e.postData.contents) {
    try {
      const body = JSON.parse(e.postData.contents);
      p = body;
      action = body.action || '';
    } catch(ex) {
      // JSON解析失敗 → form-encodedとして処理
    }
  }
  // form-encoded フォールバック
  if (!action && e && e.parameter) {
    p = e.parameter;
    action = p.action || '';
  }
  _requestMetric = {
    app: 'order-app', action: safeMetricField_(action, 60), startedAt: Date.now(),
    operationId: safeMetricField_(p.operation_id, 80), attemptId: safeMetricField_(p.attempt_id, 80)
  };

  // updateProductMaster: シークレットキー認証（Power Automate用・セッション不要）
  if (action === 'updateProductMaster') {
    // v1.41.5: 商品マスターはDriveからの毎朝の取り込み（updateProductMasterFromDrive）が正規経路。
    // 合言葉だけで全商品を置き換えられる旧入口は既定で閉じる。再開が必要なときは
    // スクリプトプロパティ PRODUCT_MASTER_HTTP_ENABLED=true（デプロイ不要・すぐ効く）
    if (_PROPS.getProperty('PRODUCT_MASTER_HTTP_ENABLED') !== 'true') {
      return jsonResponse({ success: false, error: 'DISABLED' });
    }
    if (!UPDATE_SECRET || p.secret !== UPDATE_SECRET) {
      return jsonResponse({ success: false, error: 'UNAUTHORIZED' });
    }
    try {
      return jsonResponse(updateProductMaster(p.data || ''));
    } catch(err) {
      Logger.log('updateProductMaster error: ' + err);
      return jsonResponse({ success: false, error: 'INTERNAL_ERROR' });
    }
  }

  // APIキー認証アクション（Pythonスクリプト用・セッション不要）
  const API_KEY_ACTIONS = ['updateReorderPoints', 'getReorderConfig', 'updateOrderProposals', 'updateProposalExplanations', 'updateReceiptMatches', 'testNotify', 'getProposalsForCompare'];
  if (API_KEY_ACTIONS.indexOf(action) !== -1) {
    const apiKey = p.api_key || '';
    if (!apiKey || apiKey !== _PROPS.getProperty('REORDER_API_KEY')) {
      return jsonResponse({ success: false, error: 'UNAUTHORIZED' });
    }
    try {
      switch (action) {
        case 'updateReorderPoints':        return jsonResponse(updateReorderPoints(p.products || []));
        case 'getReorderConfig':           return jsonResponse(getReorderConfig());
        case 'updateOrderProposals':       return jsonResponse(updateOrderProposals(p));
        case 'updateProposalExplanations': return jsonResponse(updateProposalExplanations(p));
        case 'updateReceiptMatches':       return jsonResponse(updateReceiptMatches(p));
        case 'testNotify':                 return jsonResponse(testNotify());
        case 'getProposalsForCompare':     return jsonResponse(getProposalsForCompare_());
      }
    } catch(err) {
      Logger.log(action + ' error: ' + err);
      return jsonResponse({ success: false, error: 'INTERNAL_ERROR' });
    }
  }

  // getStockReport: stock-report専用のセッション検証（app_name='stock-report'）。
  // order-appの利用権限を持たないユーザーでも死蔵在庫・過剰在庫だけは見られるように、
  // 通常のセッション検証（下記・app_name='order-app'固定）とは別扱いにする（v1.35.0〜）
  if (action === 'getStockReport') {
    const srToken = p.session_token || '';
    const srAuth = validateSession(srToken, 'stock-report');
    if (!srAuth.valid) {
      if (srAuth.transient) {
        return jsonResponse({ success: false, error: 'AUTH_UNAVAILABLE', message: '認証確認に失敗しました。もう一度お試しください。' });
      }
      return jsonResponse({ success: false, error: 'SESSION_INVALID', message: '認証が必要です。ポータルからログインし直してください。' });
    }
    try {
      return jsonResponse(getStockReportData());
    } catch(err) {
      Logger.log('getStockReport error: ' + err);
      return jsonResponse({ success: false, error: 'INTERNAL_ERROR' });
    }
  }

  // issueDbToken: Supabase用の通行証(JWT)を発行する（§8 G2）。
  // app_name が order-app・stock-report・stocktake のいずれでもありうるため、
  // getStockReport と同じ位置（固定 'order-app' 検証より前）で特別扱いする
  if (action === 'issueDbToken') {
    const DB_TOKEN_APPS = ['order-app', 'stock-report', 'stocktake', 'yoyaku-kanri', 'wholesale'];
    const dbApp = DB_TOKEN_APPS.indexOf(p.app) !== -1 ? p.app : 'order-app';
    if (dbApp === 'yoyaku-kanri' && !ykEnabled_('YOYAKU_DB_ENABLED')) return jsonResponse({ success: false, error: 'YOYAKU_DISABLED' });
    const dbAuth = dbApp === 'yoyaku-kanri' ? ykFreshAuth_(p.session_token || '') : validateSession(p.session_token || '', dbApp);
    if (!dbAuth.valid) {
      if (dbAuth.transient) {
        return jsonResponse({ success: false, error: 'AUTH_UNAVAILABLE', message: '認証確認に失敗しました。もう一度お試しください。' });
      }
      return jsonResponse({ success: false, error: 'SESSION_INVALID', message: '認証が必要です。ポータルからログインし直してください。' });
    }
    // 棚卸しは user/admin 以外の役割（旧語彙など）には発行しない
    if (dbApp === 'stocktake' && dbAuth.role !== 'user' && dbAuth.role !== 'admin') {
      return jsonResponse({ success: false, error: 'SESSION_INVALID', message: '棚卸しの権限がありません。' });
    }
    // expiresAt（G1でキャッシュ/シートから持たせた値）が数値でなければ発行しない
    if (typeof dbAuth.expiresAt !== 'number') {
      return jsonResponse({ success: false, error: 'AUTH_UNAVAILABLE', message: '認証確認に失敗しました。もう一度お試しください。' });
    }
    try {
      const issued = issueDbJwt_(dbAuth, dbApp, dbAuth.expiresAt);
      return jsonResponse({
        success: true, token: issued.token, exp: issued.exp,
        userUuid: uuidFromUserId_(dbAuth.user_id), userId: dbAuth.user_id
      });
    } catch(err) {
      Logger.log('issueDbToken error: ' + err);
      return jsonResponse({ success: false, error: 'INTERNAL_ERROR' });
    }
  }

  // 通常のセッション検証
  const token = p.session_token || '';
  const auth = validateSession(token);
  if (!auth.valid) {
    // 認証シートを一時的に読めなかっただけの場合はSESSION_INVALIDにしない。
    // クライアント側はこれを見てログアウトさせず、リトライ対象として扱う
    if (auth.transient) {
      return jsonResponse({ success: false, error: 'AUTH_UNAVAILABLE', message: '認証確認に失敗しました。もう一度お試しください。' });
    }
    return jsonResponse({ success: false, error: 'SESSION_INVALID', message: '認証が必要です。ポータルからログインし直してください。' });
  }

  try {
    switch (action) {
      case 'saveOrder':    return jsonResponse(saveOrder(p, auth.user_id));
      case 'checkOrderByRequestId': return jsonResponse(checkOrderByRequestId(p, auth.user_id));
      case 'deleteOrder':  return jsonResponse(deleteOrder(p, auth.user_id));
      case 'saveSupplier': return jsonResponse(saveSupplier(p, auth.user_id));
      case 'saveProposalExclusion': return jsonResponse(saveProposalExclusion(p, auth.user_id));
      case 'saveExcessAck': return jsonResponse(saveExcessAck(p, auth.user_id));
      case 'saveDeadAck': return jsonResponse(saveDeadAck(p, auth.user_id));
      case 'saveReceived': return jsonResponse(saveReceived(p, auth.user_id));
      case 'saveEolFlag': return jsonResponse(saveEolFlag(p, auth.user_id));
      case 'saveLotOverride': return jsonResponse(saveLotOverride(p, auth.user_id));
      case 'getMasters':        return jsonResponse(getMasters());
      case 'getProductMaster':  return jsonResponse(getProductMaster());
      case 'getOrders':         return jsonResponse(getOrders(p.supplierCode || ''));
      case 'getOrderDetail':    return jsonResponse(getOrderDetail(p.orderNo));
      case 'getOrderTemplate':  return jsonResponse(getOrderTemplate(p.makerKey || ''));
      case 'getOrderProposals': return jsonResponse(getOrderProposals());
      default:             return jsonResponse({ success: false, error: '不明なアクション: ' + action });
    }
  } catch(err) {
    Logger.log('doPost error: ' + err);
    return jsonResponse({ success: false, error: 'INTERNAL_ERROR' });
  }
}

// ============================================================
// ヘルパー: JSONレスポンス生成
// ============================================================
function jsonResponse(data) {
  if (_requestMetric) {
    const metric = _requestMetric;
    _requestMetric = null;
    try {
      console.log(JSON.stringify({
        message: 'gas_action', app: metric.app, version: VERSION, action: metric.action,
        operationId: metric.operationId, attemptId: metric.attemptId, phase: 'complete',
        elapsedMs: Date.now() - metric.startedAt,
        outcome: data && data.success === true ? 'success' : 'failure',
        error: data && data.error ? safeMetricField_(data.error, 80) : ''
      }));
    } catch (_) {}
  }
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// ヘルパー: シート取得
// SpreadsheetApp.openById() は1リクエスト内で複数回呼ぶとオーバーヘッドになるため
// 実行コンテキスト内でキャッシュして使い回す
// ============================================================
let _ssCache = null;
function getSS() {
  if (!_ssCache) _ssCache = SpreadsheetApp.openById(SPREADSHEET_ID);
  return _ssCache;
}
function getSheet(name) {
  const sh = getSS().getSheetByName(name);
  if (!sh) throw new Error('シートが見つかりません: ' + name);
  return sh;
}

// ============================================================
// ヘルパー: 末尾限定読み込み（パフォーマンス改善_設計プラン.md 対策1）
//
// 発注履歴・発注明細は追記のみ（削除は稀）で、A列（発注No。YYYYMMDD-NNN形式）が
// 日付を含むため、行の物理的な並び順＝時系列の昇順になっている。アプリが実際に
// 使うのは常に「直近」のデータのため、シート全件ではなく末尾から必要な分だけを
// 読むことで、データが何年蓄積しても速度が変わらないようにする。
//
// 取りこぼしを防ぐため、必ず「十分読めたか」を確認しながら段階的に遡る。
// 十分と判定できないままシート先頭に達したら、結果的に全件を返す（＝従来と同じ動作を保証）。
// ============================================================

// A列の値だけを頼りに、「A列が key 以下になる行」まで遡った開始行番号を返す。
// 1セルずつの軽い読み取りで探索するため、対象範囲が広くても低コスト。
// （発注No・日付キーのように昇順に並んでいる列に対してのみ使えること）
function findTailStartRow_(sheet, key) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  let chunk = 300;
  while (true) {
    const startRow = Math.max(2, lastRow - chunk + 1);
    if (startRow === 2) return 2;
    const firstVal = String(sheet.getRange(startRow, 1).getValue() || '').trim();
    if (firstVal <= key) return startRow;
    chunk *= 4; // 見つかるまで大きく倍加し、往復回数（＝実行時間）を抑える
  }
}

// A列の値が orderNo と一致する行を末尾から探して読み取る（1発注分の明細取得等に使用）。
// 戻り値: { startRow, rows }（rows はヘッダーを含まない・シート上の並び順のまま）
function readRowsForKey_(sheet, key, numCols) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { startRow: 2, rows: [] };
  const startRow = findTailStartRow_(sheet, key);
  const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, numCols).getValues();
  return { startRow, rows };
}

// A列が指定した値と完全一致する行だけを、シート上の順序を保って読む。
// 発注日順・発注No順の物理配置を前提にしない。連続行はまとめて取得して往復を抑える。
function readRowsForValues_(sheet, values, numCols) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const wanted = values instanceof Set
    ? new Set(Array.from(values, v => String(v || '').trim()))
    : new Set((values || []).map(v => String(v || '').trim()));
  wanted.delete('');
  if (wanted.size === 0) return [];

  const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const rowNumbers = [];
  keys.forEach((r, i) => {
    if (wanted.has(String(r[0] || '').trim())) rowNumbers.push(i + 2);
  });
  if (rowNumbers.length === 0) return [];

  const groups = [];
  let start = rowNumbers[0], previous = rowNumbers[0];
  for (let i = 1; i < rowNumbers.length; i++) {
    if (rowNumbers[i] === previous + 1) {
      previous = rowNumbers[i];
      continue;
    }
    groups.push([start, previous]);
    start = previous = rowNumbers[i];
  }
  groups.push([start, previous]);

  const rows = [];
  groups.forEach(g => {
    const block = sheet.getRange(g[0], 1, g[1] - g[0] + 1, numCols).getValues();
    block.forEach(r => rows.push(r));
  });
  return rows;
}

// 末尾から段階的に広げて読み込み、isEnough(rows) が true になった時点（＝もう遡らなくて
// 良いと呼び出し元が判断できた時点）で打ち切る。count系の判定（「直近20件揃った」等）向け。
function readTailRowsUntil_(sheet, numCols, isEnough, initialChunk) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  let chunk = initialChunk || 300;
  while (true) {
    const startRow = Math.max(2, lastRow - chunk + 1);
    const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, numCols).getValues();
    if (startRow === 2 || isEnough(rows)) return rows;
    chunk *= 4;
  }
}

// ============================================================
// ヘルパー: セル値を安全に文字列化
// スプレッドシートが日付・日時型として認識したセルは getValues() で
// Dateオブジェクトとして返ってくる。そのまま String() すると
// "Thu Mar 26 2026 00:00:00 GMT+0900..." のGMT形式になってしまうため、
// Utilities.formatDate() を使って明示的にフォーマットする。
//
// fmt: 省略時は 'yyyy/MM/dd HH:mm'（日時用）
//       日付のみの場合は 'yyyy/MM/dd' を指定すること
// ============================================================
function cellToStr(val, fmt) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Tokyo', fmt || 'yyyy/MM/dd HH:mm');
  }
  return String(val || '');
}

// ============================================================
// GET: マスターデータ一括取得
// レスポンス: { success: true, suppliers: [...] }
// ============================================================
function getMasters() {
  const suppSheet  = getSheet(SHEET_SUPPLIERS);

  const suppData  = suppSheet.getDataRange().getValues();
  const suppliers = suppData.slice(1)
    .filter(r => r[0] !== '' && r[0] !== null)
    .map(r => ({
      code:          String(r[0]).trim(),
      name:          String(r[1]).trim(),
      fax:           String(r[2] || '').trim(),
      // 発注方法: カンマ区切り文字列 → 配列。空欄は空配列（アプリ側で全ボタン表示）
      // 'Web' = 仕入先独自サイトで発注する仕入先（このアプリからは出力しない・在庫/数量確認用途）
      outputMethods: String(r[4] || '').trim()
                       .split(',')
                       .map(s => s.trim())
                       .filter(Boolean),
      // 備考: 最低発注金額等。発注入力画面の上部に常時表示する
      note:          String(r[7] || '').trim(),
      // 発注限時刻: 'HH:mm'形式。全発注先で必須に近い項目のため備考と別枠で管理
      // スプレッドシートが'11:00'等の文字列を時刻として自動認識しDateオブジェクト化することがあるため
      // cellToStrで両方のケースに対応する（生文字列ならそのまま、Dateなら'HH:mm'に整形）
      deadline:      cellToStr(r[8], 'HH:mm').trim(),
      // 最低発注金額チェック（J/K列・シート直接入力。v1.37.0）
      // 0/空欄ならチェックしない。除外キーワードは商品名に含むものを集計から外す
      minOrderAmount:   parseFloat(String(r[9] || '').replace(/[,，¥\s]/g, '')) || 0,
      minOrderExcludes: String(r[10] || '').trim()
                          .split(',').map(s => s.trim()).filter(Boolean)
    }));

  return { success: true, suppliers };
}

// ============================================================
// GET: 商品マスター取得
// Google Sheetsの「商品マスター」シートから読み込んで返す
// 「発注点マスター」シートのデータをJOINして reorderPoint フィールドを付与する
// レスポンス: { success: true, products: [...], updatedAt: '...' }
// ============================================================
function getProductMaster() {
  const ss = getSS();
  const sh = ss.getSheetByName(SHEET_PRODUCTS);
  if (!sh || sh.getLastRow() === 0) {
    return { success: true, products: [], updatedAt: '' };
  }

  const data    = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());

  const colMap = {
    code:            findColIdxGAS(headers, 'コード'),
    name:            findColIdxGAS(headers, '商品名'),
    kana:            findColIdxGAS(headers, 'かな'),
    unit:            findColIdxGAS(headers, '単位名'),
    supplierCD:      findColIdxGAS(headers, '仕入先CD'),
    supplierName:    findColIdxGAS(headers, '仕入先名'),
    makerCode:       findColIdxGAS(headers, '相手商品CD'),
    jan:             findColIdxGAS(headers, 'JANCD'),
    purchasePrice:   findColIdxGAS(headers, '仕入単価'),
    discontinued:    findColIdxGAS(headers, '廃番'),
    stockManagement: findColIdxGAS(headers, '在庫有無'),
    lastSaleDate:    findColIdxGAS(headers, '最終売上日'),
    stock:           findColIdxGAS(headers, '在庫数'),
    shelfMain:       findColIdxGAS(headers, '棚番１(本)'),
    shelfSub:        findColIdxGAS(headers, '棚番１(枝)')
  };

  const products = [];
  for (let i = 1; i < data.length; i++) {
    const r    = data[i];
    const name = colMap.name !== -1 ? String(r[colMap.name] || '').trim() : '';
    if (!name) continue;
    // 棚番: 「本」（英字の棚区画）＋「枝」（棚内の位置番号）を連結。
    // 「本」が未入力（空欄）の商品は棚番未設定として扱う（「枝」だけ入っていても既定値000のため無視）
    const shelfMainRaw = colMap.shelfMain !== -1 ? String(r[colMap.shelfMain] || '').trim() : '';
    const shelfSubRaw  = colMap.shelfSub  !== -1 ? String(r[colMap.shelfSub]  || '').trim() : '';
    const shelfNo       = shelfMainRaw ? (shelfMainRaw + shelfSubRaw) : '';
    products.push({
      code:            colMap.code !== -1            ? String(r[colMap.code]            || '').trim()                                        : '',
      name:            name,
      kana:            colMap.kana !== -1            ? String(r[colMap.kana]            || '').trim()                                        : '',
      unit:            colMap.unit !== -1            ? String(r[colMap.unit]            || '').trim()                                        : '',
      supplierCD:      colMap.supplierCD !== -1      ? String(r[colMap.supplierCD]      || '').trim()                                        : '',
      supplierName:    colMap.supplierName !== -1    ? String(r[colMap.supplierName]    || '').trim()                                        : '',
      makerCode:       colMap.makerCode !== -1       ? String(r[colMap.makerCode]       || '').trim()                                        : '',
      jan:             colMap.jan !== -1             ? String(r[colMap.jan]             || '').trim()                                        : '',
      purchasePrice:   colMap.purchasePrice !== -1   ? (parseFloat(String(r[colMap.purchasePrice] || '0').replace(/,/g, '')) || 0)          : 0,
      discontinued:    colMap.discontinued !== -1    ? String(r[colMap.discontinued]    || '').trim()                                        : '',
      stockManagement: colMap.stockManagement !== -1 ? String(r[colMap.stockManagement] || '').trim()                                        : '',
      lastSaleDate:    colMap.lastSaleDate !== -1    ? String(r[colMap.lastSaleDate]    || '').trim()                                        : '',
      stock:           colMap.stock !== -1           ? String(r[colMap.stock]           || '').trim()                                        : '',
      shelfNo:         shelfNo,
      reorderPoint:    null,
      reorderUpdatedAt: ''
    });
  }

  // 発注点マスターをJOIN
  try {
    const rsh = ss.getSheetByName(SHEET_REORDER);
    if (rsh && rsh.getLastRow() > 1) {
      const rdata = rsh.getDataRange().getValues();
      // ヘッダー: [0]=商品コード [1]=適正在庫（需要分析ベース） [2]=更新日時
      const reorderMap = {};
      // 更新日時は全商品で同じことが多い。今回の取得内だけ変換結果を再利用する。
      // Date以外の値は従来どおり扱い、次回取得には持ち越さない。
      const reorderDateCache = new Map();
      const reorderDateString = value => {
        if (!(value instanceof Date)) return cellToStr(value, 'yyyy/MM/dd');
        const key = value.getTime();
        if (!reorderDateCache.has(key)) reorderDateCache.set(key, cellToStr(value, 'yyyy/MM/dd'));
        return reorderDateCache.get(key);
      };
      for (let i = 1; i < rdata.length; i++) {
        const code = String(rdata[i][0] || '').trim();
        if (code) {
          reorderMap[code] = {
            reorderPoint:     parseFloat(rdata[i][1]) || 0,
            reorderUpdatedAt: reorderDateString(rdata[i][2])
          };
        }
      }
      products.forEach(p => {
        if (p.code && reorderMap[p.code]) {
          p.reorderPoint     = reorderMap[p.code].reorderPoint;
          p.reorderUpdatedAt = reorderMap[p.code].reorderUpdatedAt;
        }
      });
    }
  } catch(e) {
    Logger.log('発注点マスター読込エラー（無視）: ' + e);
  }

  const updatedAt = PropertiesService.getScriptProperties().getProperty('PM_UPDATED_AT') || '';
  return { success: true, products, updatedAt };
}

// ============================================================
// POST: 発注点マスター（適正在庫）更新（Pythonスクリプトからの自動実行用）
// v1.21.0〜: analyze_demand.py（需要分析）が全分析対象商品の適正在庫を送信する。
//           旧calc_reorder_point.py（6ヶ月月平均のみ）は基準統一のため使用停止。
// APIキー認証のみ（セッション不要）
// リクエスト: { action: 'updateReorderPoints', api_key: '...', products: [{code, reorderPoint, updatedAt}] }
// レスポンス: { success: true, count: N }
// ============================================================
function updateReorderPoints(products) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_REORDER);
  if (!sh) sh = ss.insertSheet(SHEET_REORDER);

  sh.clearContents();
  sh.getRange(1, 1, 1, 3).setValues([['商品コード', '適正在庫', '更新日時']]);

  if (!products || products.length === 0) {
    return { success: true, count: 0 };
  }

  const rows = products.map(p => [
    String(p.code       || '').trim(),
    parseFloat(p.reorderPoint) || 0,
    String(p.updatedAt  || '')
  ]);
  sh.getRange(2, 1, rows.length, 3).setValues(rows);

  Logger.log('✅ 発注点マスター更新完了: ' + rows.length + '件');
  return { success: true, count: rows.length };
}

// ============================================================
// タイマートリガー: Google Driveから商品マスターCSVを読み込んでSheets更新
// GASエディタのトリガー設定、または setDailyTrigger() で毎朝6時に自動実行される
// ============================================================
function updateProductMasterFromDrive() {
  let file = null;

  // まずScriptPropertiesにファイルIDが保存されていればそちらを優先
  const savedId = PropertiesService.getScriptProperties().getProperty(PRODUCT_FILE_ID_KEY);
  if (savedId) {
    try {
      file = DriveApp.getFileById(savedId);
    } catch(e) {
      Logger.log('保存済みファイルID無効。名前検索にフォールバック: ' + e);
    }
  }

  // ファイルIDがなければファイル名で検索（更新日時が最新のものを使用）
  if (!file) {
    const files = DriveApp.getFilesByName(PRODUCT_CSV_NAME);
    let latest = null;
    while (files.hasNext()) {
      const f = files.next();
      if (!latest || f.getLastUpdated() > latest.getLastUpdated()) latest = f;
    }
    if (!latest) throw new Error('Google Driveに「' + PRODUCT_CSV_NAME + '」が見つかりません');
    file = latest;
    // 次回以降はファイルIDで直接取得するよう保存
    PropertiesService.getScriptProperties().setProperty(PRODUCT_FILE_ID_KEY, file.getId());
  }

  const csvText = file.getBlob().getDataAsString('Shift-JIS');
  const rows    = parseCSVText(csvText);
  if (rows.length < 2) throw new Error('CSVが空か1行のみです');
  // 24時間はBモール在庫同期（MASTER_STALE）と同じ基準
  const ageHours = (Date.now() - file.getLastUpdated().getTime()) / 3600000;
  if (ageHours > 24) throw new Error('商品.CSVが' + Math.round(ageHours) + '時間更新されていません。取り込みを中止しました');

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_PRODUCTS);
  const before = sh ? sh.getLastRow() : 0;
  if (before > 100 && rows.length < before * 0.95) {
    throw new Error('商品.CSVの行数が急に減っています（' + before + '行→' + rows.length + '行）。取り込みを中止しました');
  }
  if (!sh) sh = ss.insertSheet(SHEET_PRODUCTS);

  sh.clearContents();
  // 大量データは一括書き込みで高速化
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);

  const updatedAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  PropertiesService.getScriptProperties().setProperty('PM_UPDATED_AT', updatedAt);
  Logger.log('✅ 商品マスター更新完了: ' + (rows.length - 1) + '件 (' + updatedAt + ')');

  // シート書き込みは残したうえで、DB取込の失敗はトリガーの失敗として知らせる
  const ingested = ingestProductRowsToDb_(rows);
  if (!ingested || !ingested.ok) throw new Error('商品マスターのDB取込に失敗しました: ' + (ingested && ingested.step));
  return ingested;
}

// §8 G4: getProductMasterと完全に同じ列の読み方でDB送信用の行を作る（共通化）
// rows は parseCSVText の戻り値（[0]=ヘッダー行）
function buildProductRowsForDb_(rows) {
  const headers = rows[0].map(h => String(h).trim());
  const colMap = {
    code:            findColIdxGAS(headers, 'コード'),
    name:            findColIdxGAS(headers, '商品名'),
    kana:            findColIdxGAS(headers, 'かな'),
    unit:            findColIdxGAS(headers, '単位名'),
    supplierCD:      findColIdxGAS(headers, '仕入先CD'),
    supplierName:    findColIdxGAS(headers, '仕入先名'),
    makerCode:       findColIdxGAS(headers, '相手商品CD'),
    jan:             findColIdxGAS(headers, 'JANCD'),
    purchasePrice:   findColIdxGAS(headers, '仕入単価'),
    discontinued:    findColIdxGAS(headers, '廃番'),
    stockManagement: findColIdxGAS(headers, '在庫有無'),
    lastSaleDate:    findColIdxGAS(headers, '最終売上日'),
    stock:           findColIdxGAS(headers, '在庫数'),
    shelfMain:       findColIdxGAS(headers, '棚番１(本)'),
    shelfSub:        findColIdxGAS(headers, '棚番１(枝)')
  };
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r    = rows[i];
    const name = colMap.name !== -1 ? String(r[colMap.name] || '').trim() : '';
    if (!name) continue;
    const shelfMainRaw = colMap.shelfMain !== -1 ? String(r[colMap.shelfMain] || '').trim() : '';
    const shelfSubRaw  = colMap.shelfSub  !== -1 ? String(r[colMap.shelfSub]  || '').trim() : '';
    const shelfNo      = shelfMainRaw ? (shelfMainRaw + shelfSubRaw) : '';
    out.push({
      code:            colMap.code !== -1            ? String(r[colMap.code]            || '').trim() : '',
      name:            name,
      kana:            colMap.kana !== -1            ? String(r[colMap.kana]            || '').trim() : '',
      unit:            colMap.unit !== -1            ? String(r[colMap.unit]            || '').trim() : '',
      supplierCd:      colMap.supplierCD !== -1      ? String(r[colMap.supplierCD]      || '').trim() : '',
      supplierName:    colMap.supplierName !== -1    ? String(r[colMap.supplierName]    || '').trim() : '',
      makerCode:       colMap.makerCode !== -1       ? String(r[colMap.makerCode]       || '').trim() : '',
      jan:             colMap.jan !== -1             ? String(r[colMap.jan]             || '').trim() : '',
      purchasePrice:   colMap.purchasePrice !== -1   ? (parseFloat(String(r[colMap.purchasePrice] || '0').replace(/,/g, '')) || 0) : 0,
      discontinued:    colMap.discontinued !== -1    ? String(r[colMap.discontinued]    || '').trim() : '',
      stockManagement: colMap.stockManagement !== -1 ? String(r[colMap.stockManagement] || '').trim() : '',
      lastSaleDate:    colMap.lastSaleDate !== -1    ? String(r[colMap.lastSaleDate]    || '').trim() : '',
      stock:           colMap.stock !== -1           ? String(r[colMap.stock]           || '').trim() : '',
      shelfNo:         shelfNo
    });
  }
  return out;
}

// §8 G4: staging方式でSupabaseへ商品マスターを取り込む。失敗しても例外は投げない
// （画面は前の版を使い続ける。building のまま残っても翌日のbeginで failed になる）
function ingestProductRowsToDb_(csvRows) {
  try {
    assertTestEnv_();
    const dbRows = buildProductRowsForDb_(csvRows);
    const begin = callDbAdmin_('begin_product_ingest', { source: 'drive' });
    if (!begin || begin.success !== true) { Logger.log('ingestProductRowsToDb_ begin失敗: ' + JSON.stringify(begin)); return { ok: false, step: 'begin', detail: begin }; }
    const version = begin.version;
    for (let i = 0; i < dbRows.length; i += 1000) {
      const batch = dbRows.slice(i, i + 1000);
      const put = callDbAdmin_('put_products', { version: version, rows: batch });
      if (!put || put.success !== true) { Logger.log('ingestProductRowsToDb_ put失敗(' + i + '件目〜): ' + JSON.stringify(put)); return { ok: false, step: 'put@' + i, detail: put }; }
    }
    const fin = callDbAdmin_('finish_product_ingest', { version: version, expectedCount: dbRows.length });
    if (!fin || fin.success !== true) { Logger.log('ingestProductRowsToDb_ finish失敗: ' + JSON.stringify(fin)); return { ok: false, step: 'finish', detail: fin }; }
    Logger.log('ingestProductRowsToDb_ 完了: version=' + version + ' published=' + fin.published + ' count=' + dbRows.length);
    return { ok: true, version: version, published: fin.published, count: dbRows.length };
  } catch (e) {
    Logger.log('ingestProductRowsToDb_ 失敗: ' + e);
    return { ok: false, step: 'exception', detail: String(e).slice(0, 300) };
  }
}

// ============================================================
// 毎朝6時の自動トリガーを設定する（GASエディタから【1回だけ】手動実行）
// 既存の同名トリガーがあれば先に削除してから再登録する
// ============================================================
function setDailyTrigger() {
  // 既存トリガーを削除（重複防止）
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'updateProductMasterFromDrive') {
      ScriptApp.deleteTrigger(t);
    }
  });
  // 毎朝6時（日本時間）に登録
  ScriptApp.newTrigger('updateProductMasterFromDrive')
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .inTimezone('Asia/Tokyo')
    .create();
  Logger.log('✅ 毎朝6時トリガーを設定しました');
}

// ============================================================
// POST: 商品マスターCSVをSheets更新（base64経由・旧Power Automate用）
// ※ Google Drive直接読み込みに移行したため通常は使わない
// ============================================================
function updateProductMaster(base64Data) {
  if (!base64Data) return { success: false, error: 'dataが空です' };

  const bytes   = Utilities.base64Decode(base64Data);
  const blob    = Utilities.newBlob(bytes, 'text/plain', 'products.csv');
  const csvText = blob.getDataAsString('Shift-JIS');

  const rows = parseCSVText(csvText);
  if (rows.length < 2) return { success: false, error: 'CSVが空か1行のみです' };

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_PRODUCTS);
  if (!sh) sh = ss.insertSheet(SHEET_PRODUCTS);

  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);

  const updatedAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  PropertiesService.getScriptProperties().setProperty('PM_UPDATED_AT', updatedAt);

  ingestProductRowsToDb_(rows); // §8 G4: Drive経由と同じ取り込み処理に揃える

  return { success: true, rows: rows.length - 1, updatedAt };
}

// ============================================================
// ヘルパー: CSVテキストを行×列の2次元配列に変換
// ============================================================
function parseCSVText(text) {
  const rows = [];
  const lines = text.split('\n');
  lines.forEach(line => {
    const clean = line.replace(/\r/g, '');
    if (clean.trim() === '') return;
    rows.push(splitCSVLineGAS(clean));
  });
  return rows;
}

function splitCSVLineGAS(line) {
  const result = []; let cur = '', inQ = false;
  for (const ch of line) {
    if (ch === '"') { inQ = !inQ; }
    else if (ch === ',' && !inQ) { result.push(cur); cur = ''; }
    else { cur += ch; }
  }
  result.push(cur);
  return result;
}

function findColIdxGAS(headers, name) {
  for (let i = 0; i < headers.length; i++) {
    if (headers[i] === name || headers[i].indexOf(name) !== -1) return i;
  }
  return -1;
}

// ============================================================
// GET: 発注履歴取得（直近20件・新しい順）
//      supplierCode を指定するとそのメーカーの直近20件を返す
//      + 取得した20件の明細から商品ごとの最新注文情報（productHistory）を返す
// レスポンス: { success: true, orders: [...], productHistory: {...} }
// ============================================================
function getOrders(filterSupplierCode) {
  filterSupplierCode = String(filterSupplierCode || '').trim();

  const sh = getSheet(SHEET_HISTORY);
  const matchesFilter = r => {
    const state = String(r[13] || '').trim();
    const visible = state === '' || state === 'COMPLETE'; // 移行前行は表示、保存途中は隠す
    return visible && r[0] !== '' && r[0] !== null &&
      (!filterSupplierCode || String(r[2] || '').trim() === filterSupplierCode);
  };

  // N列saveStateまで読み、PENDINGを通常履歴へ露出させない。
  // 「マッチする行が20件揃うまで」だけ末尾から遡って読む（対策1）
  const histRows = readTailRowsUntil_(sh, 14, rows => {
    let n = 0;
    for (const r of rows) { if (matchesFilter(r)) { n++; if (n >= 20) return true; } }
    return false;
  });

  if (histRows.length === 0) return { success: true, orders: [], productHistory: {} };

  // メーカー指定がある場合は先にフィルターしてから直近20件を取得する
  const orders = histRows
    .filter(matchesFilter)
    .map(r => ({
      orderNo:      String(r[0] || ''),
      // r[1] は発注日。スプレッドシートが日付型として認識するため cellToStr で変換
      date:         cellToStr(r[1], 'yyyy/MM/dd'),
      supplierCode: String(r[2] || ''),
      supplierName: String(r[3] || ''),
      fax:          String(r[4] || ''),
      staff:        String(r[5] || ''),
      itemCount:    r[6] || 0,
      outputType:   String(r[7] || ''),
      // r[8] は登録日時。同じく cellToStr で変換（デフォルト: 日時フォーマット）
      createdAt:    cellToStr(r[8])
    }))
    .reverse()
    .slice(0, 20);

  if (orders.length === 0) return { success: true, orders: [], productHistory: {} };

  // 直近20件の発注明細から商品ごとの最新注文情報を構築
  // 追加のAPI通信なし（発注明細シートをここで一括読込）
  const orderNos     = new Set(orders.map(o => o.orderNo));
  const orderDateMap = {};
  orders.forEach(o => { orderDateMap[o.orderNo] = o.date; });
  const itemsSh   = getSheet(SHEET_ITEMS);
  const itemsData = readRowsForValues_(itemsSh, orderNos, 6); // jan/code/qty/unit までの6列で足りる
  const productHistory = {}; // キー: 商品コードまたはJANコード → { date, qty, unit }

  itemsData.forEach(r => {
    const orderNo = String(r[0] || '').trim();
    if (!orderNos.has(orderNo)) return; // 直近20件以外はスキップ

    const jan  = String(r[1] || '').trim();
    const code = String(r[2] || '').trim();
    const qty  = r[4] || 0;
    const unit = String(r[5] || '').trim();
    const date = orderDateMap[orderNo] || '';

    // 商品コードとJANコードの両方をキーとして登録（より新しい日付で上書き）
    [code, jan].filter(Boolean).forEach(key => {
      if (!productHistory[key] || date > productHistory[key].date) {
        productHistory[key] = { date, qty, unit };
      }
    });
  });

  return { success: true, orders, productHistory };
}

// ============================================================
// GET: 発注明細取得
// レスポンス: { success: true, items: [...] }
// ============================================================
function getOrderDetail(orderNo) {
  if (!orderNo) return { success: false, error: 'orderNoが未指定です' };
  const target = String(orderNo).trim();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) {
    return { success: false, error: 'ORDER_BUSY', message: '発注データを更新中です。少し待って再取得してください。' };
  }
  try {
    const histSh = getSheet(SHEET_HISTORY);
    const parentRows = findExactRows_(histSh, 1, target);
    if (parentRows.length !== 1) {
      return { success: false, error: parentRows.length ? 'ORDER_HISTORY_CONFLICT' : 'ORDER_NOT_FOUND' };
    }
    const parent = histSh.getRange(parentRows[0], 1, 1, 14).getValues()[0];
    const state = String(parent[13] || '').trim();
    if (state !== '' && state !== 'COMPLETE') {
      return { success: false, error: 'ORDER_NOT_COMPLETE', message: '発注の保存が完了していません。' };
    }

    const itemsSh = getSheet(SHEET_ITEMS);
    const data = readRowsForValues_(itemsSh, new Set([target]), 8);
    const expectedCount = Number(parent[6]) || 0;
    if (data.length !== expectedCount) {
      return { success: false, error: 'ORDER_ITEM_COUNT_MISMATCH', expectedCount, actualCount: data.length };
    }

    const items = data.map(r => ({
        jan:           String(r[1] || ''),
        code:          String(r[2] || ''),
        name:          String(r[3] || ''),
        qty:           r[4] || 0,
        unit:          String(r[5] || ''),
        memo:          String(r[6] || ''),
        isHandwritten: r[7] === 'TRUE'
      }));
    return { success: true, items };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// POST: 発注保存
// user_id: validateSession() から取得した実際のユーザーID（改ざん不可）
// ============================================================
const ORDER_HISTORY_HEADERS = ['発注No','発注日','発注先コード','発注先名','FAX番号','担当者','品目数','出力方法','登録日時','user_id','requestId','requestHash','revisionBaseOrderNo','saveState'];

function ensureOrderHistorySchema_(histSh) {
  const current = histSh.getRange(1, 1, 1, ORDER_HISTORY_HEADERS.length).getValues()[0];
  let differs = false;
  for (let i = 0; i < ORDER_HISTORY_HEADERS.length; i++) {
    if (String(current[i] || '') !== ORDER_HISTORY_HEADERS[i]) { differs = true; break; }
  }
  if (differs) histSh.getRange(1, 1, 1, ORDER_HISTORY_HEADERS.length).setValues([ORDER_HISTORY_HEADERS]);
}

function findExactRows_(sheet, column, value) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  return sheet.getRange(2, column, lastRow - 1, 1)
    .createTextFinder(String(value))
    .matchEntireCell(true)
    .matchCase(true)
    .useRegularExpression(false)
    .findAll()
    .map(r => r.getRow())
    .sort((a, b) => a - b);
}

function normalizeOrderItem_(item) {
  const qty = Number(item && item.qty);
  return {
    janCode: String(item && item.janCode || '').trim(),
    code: String(item && item.code || '').trim(),
    name: String(item && item.name || ''),
    qty: Number.isFinite(qty) ? qty : 0,
    unit: String(item && item.unit || ''),
    memo: String(item && item.memo || ''),
    isHandwritten: item && (item.isHandwritten === true || String(item.isHandwritten).toUpperCase() === 'TRUE')
  };
}

function canonicalOrderPayload_(p, user_id, items) {
  return JSON.stringify([
    'order-v1', String(user_id || ''), String(p.date || '').trim(),
    String(p.supplierCode || '').trim(), String(p.supplierName || '').trim(),
    String(p.fax || '').trim(), String(p.staff || '').trim(), String(p.outputType || '').trim(),
    String(p.revisionBaseOrderNo || '').trim(),
    items.map(item => [item.janCode, item.code, item.name, item.qty, item.unit, item.memo, item.isHandwritten])
  ]);
}

function sha256Hex_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function deleteExactRows_(sheet, column, value) {
  const rows = findExactRows_(sheet, column, value);
  for (let i = rows.length - 1; i >= 0; i--) sheet.deleteRow(rows[i]);
  return rows.length;
}

function replaceAndVerifyOrderItems_(itemsSh, orderNo, items, now) {
  deleteExactRows_(itemsSh, 1, orderNo);
  if (items.length > 0) {
    const rows = items.map(item => [
      orderNo, item.janCode, item.code, item.name, item.qty, item.unit, item.memo,
      item.isHandwritten ? 'TRUE' : 'FALSE', now
    ]);
    const startRow = itemsSh.getLastRow() + 1;
    // 自動数値変換で先頭ゼロのJANが欠落しないよう、文字列列だけを先にプレーンテキストへ固定する。
    // 数量(E列)・手書きフラグ(H列)・登録日時(I列)の書式は変更しない。
    itemsSh.getRange(startRow, 2, rows.length, 3).setNumberFormat('@');
    itemsSh.getRange(startRow, 6, rows.length, 2).setNumberFormat('@');
    itemsSh.getRange(startRow, 1, rows.length, 9).setValues(rows);
  }
  SpreadsheetApp.flush();
  const itemRows = findExactRows_(itemsSh, 1, orderNo);
  if (itemRows.length !== items.length) throw new Error('ITEM_WRITE_COUNT_MISMATCH');
  for (let i = 1; i < itemRows.length; i++) {
    if (itemRows[i] !== itemRows[0] + i) throw new Error('ITEM_WRITE_ROWS_NOT_CONTIGUOUS');
  }
  const values = items.length ? itemsSh.getRange(itemRows[0], 2, items.length, 7).getValues() : [];
  const actual = values.map(r => normalizeOrderItem_({
    janCode: r[0], code: r[1], name: r[2], qty: r[3], unit: r[4], memo: r[5], isHandwritten: r[6]
  }));
  if (JSON.stringify(actual) !== JSON.stringify(items)) throw new Error('ITEM_WRITE_CONTENT_MISMATCH');
}

function deleteOrderUnlocked_(orderNo, histSh, itemsSh) {
  const histRows = findExactRows_(histSh, 1, orderNo);
  // 通常の履歴取得が削除途中を完成済みとして読まないよう、先にPENDINGへ戻す。
  histRows.forEach(row => histSh.getRange(row, 14).setValue('PENDING'));
  const deletedItems = deleteExactRows_(itemsSh, 1, orderNo);
  for (let i = histRows.length - 1; i >= 0; i--) histSh.deleteRow(histRows[i]);
  return { deletedHist: histRows.length, deletedItems };
}

function saveOrder(p, user_id) {
  const requestId = String(p.requestId || '').trim();
  if (!requestId) return { success: false, error: 'REQUEST_ID_REQUIRED', message: 'requestIdが必要です' };
  if (!/^[A-Za-z0-9-]{8,100}$/.test(requestId)) {
    return { success: false, error: 'REQUEST_ID_INVALID', message: 'requestIdの形式が不正です' };
  }

  let rawItems;
  try { rawItems = JSON.parse(p.items || '[]'); }
  catch(e) { return { success: false, error: 'ITEMS_INVALID', message: '明細JSONを読み取れません' }; }
  if (!Array.isArray(rawItems) || rawItems.length === 0 || rawItems.length > 500) {
    return { success: false, error: 'ITEMS_INVALID', message: '明細は1〜500件で指定してください' };
  }
  const items = rawItems.map(normalizeOrderItem_);
  const date = String(p.date || '').trim();
  const supplierCode = String(p.supplierCode || '').trim();
  const supplierName = String(p.supplierName || '').trim();
  const fax = String(p.fax || '').trim();
  const staff = String(p.staff || '').trim();
  const outputType = String(p.outputType || '').trim();
  const revisionBaseOrderNo = String(p.revisionBaseOrderNo || '').trim();
  if (!date || !supplierCode || !supplierName || !staff) {
    return { success: false, error: 'REQUIRED_FIELDS_MISSING', message: '必須項目が不足しています' };
  }
  // 発注日の妥当性チェック（v1.34.0）。採番はA列全件を確認するが、
  // 誤入力や極端な日付の発注Noを作らないため、業務上の許容範囲は引き続き制限する。
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    return { success: false, error: 'DATE_INVALID', message: '発注日の形式が不正です' };
  }
  const todayKey = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const minKey = Utilities.formatDate(new Date(Date.now() - 30 * 86400000), 'Asia/Tokyo', 'yyyy-MM-dd');
  const maxKey = Utilities.formatDate(new Date(Date.now() +  7 * 86400000), 'Asia/Tokyo', 'yyyy-MM-dd');
  if (date < minKey || date > maxKey) {
    return { success: false, error: 'DATE_OUT_OF_RANGE', message: '発注日が許容範囲外です' };
  }

  const requestHash = sha256Hex_(canonicalOrderPayload_(p, user_id, items));
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }

  try {
    const histSh = getSheet(SHEET_HISTORY);
    const itemsSh = getSheet(SHEET_ITEMS);
    ensureOrderHistorySchema_(histSh);
    const matches = findExactRows_(histSh, 11, requestId);
    if (matches.length > 1) {
      return { success: false, error: 'REQUEST_ID_CONFLICT', message: '同じrequestIdの履歴が複数あります' };
    }

    let histRow;
    let orderNo;
    if (matches.length === 1) {
      histRow = matches[0];
      const existing = histSh.getRange(histRow, 1, 1, 14).getValues()[0];
      orderNo = String(existing[0] || '').trim();
      const existingUser = String(existing[9] || '').trim();
      const existingHash = String(existing[11] || '').trim();
      const existingState = String(existing[13] || '').trim();
      if (existingUser && existingUser !== String(user_id || '').trim()) {
        return { success: false, error: 'REQUEST_ID_CONFLICT', message: 'requestIdの利用者が一致しません' };
      }
      if (existingHash && existingHash !== requestHash) {
        return { success: false, error: 'REQUEST_ID_CONFLICT', message: '同じrequestIdに異なる内容が送信されました' };
      }
      if (existingState === 'COMPLETE' && existingHash === requestHash) {
        // 旧GASへ切戻した後も新HTMLが保存結果を照合できるよう、応答に送信IDと品目数を含める。
        return { success: true, orderNo, requestId, itemCount: Number(existing[6]), alreadyComplete: true };
      }
      // 移行前行またはPENDINGは、存在確認だけで済ませず同じorderNoへ全明細を書き直す。
      // §8 G6: 確定済み再送の判定の「後」で確認する（確定済みの発注は閉じた後も前回の結果を返す）
      if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
    } else {
      // §8 G6: 新規保存はここで確認する
      if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
      orderNo = generateOrderNo(date);
      if (!orderNo || revisionBaseOrderNo === orderNo) {
        return { success: false, error: 'ORDER_STATE_INVALID', message: '発注Noまたは修正元の状態が不正です' };
      }
      // 空行を先にappendせず、次のsetValues 1回でPENDING行を作る。
      histRow = histSh.getLastRow() + 1;
    }
    if (!orderNo || revisionBaseOrderNo === orderNo) {
      return { success: false, error: 'ORDER_STATE_INVALID', message: '発注Noまたは修正元の状態が不正です' };
    }

    const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
    histSh.getRange(histRow, 1, 1, 14).setValues([[
      orderNo, date, supplierCode, supplierName, fax, staff, items.length, outputType,
      now, user_id, requestId, requestHash, revisionBaseOrderNo, 'PENDING'
    ]]);
    replaceAndVerifyOrderItems_(itemsSh, orderNo, items, now);
    if (revisionBaseOrderNo) deleteOrderUnlocked_(revisionBaseOrderNo, histSh, itemsSh);
    // 修正元行の削除で行番号が詰まるため、requestIdから現在行を取り直して完了にする。
    const finalRows = findExactRows_(histSh, 11, requestId);
    if (finalRows.length !== 1) throw new Error('REQUEST_ROW_LOST_DURING_SAVE');
    histSh.getRange(finalRows[0], 14).setValue('COMPLETE');
    SpreadsheetApp.flush();
    return { success: true, orderNo, requestId, itemCount: items.length };
  } finally {
    lock.releaseLock();
  }
}

function checkOrderByRequestId(p, user_id) {
  const requestId = String(p.requestId || '').trim();
  if (!requestId) return { success: false, state: 'UNKNOWN', error: 'REQUEST_ID_REQUIRED' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return { success: true, state: 'UNKNOWN', reason: 'BUSY' };
  try {
    const histSh = getSheet(SHEET_HISTORY);
    ensureOrderHistorySchema_(histSh);
    const matches = findExactRows_(histSh, 11, requestId);
    if (matches.length === 0) return { success: true, state: 'NOT_FOUND_NOW' };
    if (matches.length > 1) return { success: true, state: 'CONFLICT' };
    const row = histSh.getRange(matches[0], 1, 1, 14).getValues()[0];
    const owner = String(row[9] || '').trim();
    if (owner && owner !== String(user_id || '').trim()) {
      return { success: false, state: 'UNKNOWN', error: 'FORBIDDEN' };
    }
    const state = String(row[13] || '').trim();
    return {
      success: true,
      state: state === 'COMPLETE' ? 'COMPLETE' : 'PARTIAL',
      orderNo: String(row[0] || '').trim(),
      requestId: String(row[10] || '').trim(),
      itemCount: Number(row[6])
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// POST: 発注履歴削除（管理者のみ）
// 発注履歴シートと発注明細シートから該当orderNoの行を物理削除する
// ============================================================
function deleteOrder(p, user_id) {
  const orderNo = String(p.orderNo || '').trim();
  if (!orderNo) return { success: false, error: '発注Noが未指定です' };

  // 管理者チェック
  if (!getIsAdmin(user_id)) {
    return { success: false, error: '削除は管理者のみ実行できます' };
  }

  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
    if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_(); // §8 G6: ロック取得の直後に確認する
    const histSh = getSheet(SHEET_HISTORY);
    const itemsSh = getSheet(SHEET_ITEMS);
    ensureOrderHistorySchema_(histSh);
    const result = deleteOrderUnlocked_(orderNo, histSh, itemsSh);
    if (result.deletedHist === 0) return { success: true, notFound: true, deletedItems: result.deletedItems };
    return { success: true, deletedItems: result.deletedItems };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// ヘルパー: ユーザーが管理者かどうかを確認
// beaufield-auth の users シートの列F（is_admin）を参照する
// ============================================================
function getIsAdmin(user_id) {
  try {
    const ss = SpreadsheetApp.openById(AUTH_SHEET_ID);
    const sh = ss.getSheetByName('users');
    if (!sh) return false;
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(user_id).trim()) {
        // 列F（index 5）が TRUE または 'TRUE' の場合に管理者と判定
        return data[i][5] === true || String(data[i][5]).toUpperCase() === 'TRUE';
      }
    }
  } catch(e) {
    Logger.log('管理者チェックエラー: ' + e);
  }
  return false;
}

// 発注No採番（YYYYMMDD-NNN）
function generateOrderNo(dateStr) {
  const dateKey = String(dateStr || '').replace(/-/g, '');
  if (!/^\d{8}$/.test(dateKey)) return '';
  const sh = getSheet(SHEET_HISTORY);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return dateKey + '-001';
  // 過去日付の追記で物理順が崩れるため、当日を含めA列全件から最大連番を求める。
  // 呼出元saveOrderのScriptLock内で実行されるので、採番と保存の原子性は維持される。
  const rows = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxSeq = 0;
  rows.forEach(r => {
    const no = String(r[0] || '');
    if (no.startsWith(dateKey + '-')) {
      const seq = parseInt(no.split('-')[1]) || 0;
      if (seq > maxSeq) maxSeq = seq;
    }
  });
  return dateKey + '-' + String(maxSeq + 1).padStart(3, '0');
}

// ============================================================
// POST: 発注先マスター操作
// ============================================================
function saveSupplier(p, user_id) {
  if (!getIsAdmin(user_id)) return { success: false, error: 'FORBIDDEN', message: '管理者権限が必要です' };
  const lock = LockService.getScriptLock(); // §8 G6: 今までロックなしだったため新規に取る
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
  if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
  const mode          = p.mode          || '';
  const code          = String(p.code          || '').trim();
  const name          = String(p.name          || '').trim();
  const fax           = String(p.fax           || '').trim();
  const outputMethods = String(p.outputMethods || '').trim(); // カンマ区切り文字列で受け取る
  const deadline      = String(p.deadline      || '').trim(); // 発注限時刻('HH:mm')
  const note          = String(p.note          || '').trim(); // 送料無料条件等のフリーメモ
  // 最低発注金額チェック（v1.37.0・表示専用）。空欄・0はチェックしない
  const minOrderAmount   = parseFloat(String(p.minOrderAmount || '').replace(/[,，¥\s]/g, '')) || 0;
  const minOrderExcludes = String(p.minOrderExcludes || '').trim();

  if (!code) return { success: false, error: 'コードが未入力です' };

  const sh   = getSheet(SHEET_SUPPLIERS);
  const data = sh.getDataRange().getValues();
  const now  = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');

  // 列: A=コード B=発注先名 C=FAX D=登録日時 E=発注方法 F=リードタイム(日) G=発注サイクル(日)
  //     H=備考 I=発注限時刻 J=最低発注金額(税抜) K=最低金額の対象外キーワード
  // F・G はシート直接入力のみ（このフォームからは触らない）
  // I列(発注限時刻)は'11:00'等の文字列を書き込むと、スプレッドシートが時刻として自動認識し
  // Dateシリアル値に変換してしまう（読み戻すと'Sat Dec 30 1899...'のような値になる不具合の原因）。
  // これを防ぐため、書き込み前にセルの表示形式を強制的にプレーンテキスト('@')にしておく
  if (mode === 'add') {
    const exists = data.slice(1).some(r => String(r[0]).trim() === code);
    if (exists) return { success: false, error: 'コード「' + code + '」はすでに登録されています' };
    sh.appendRow([code, name, fax, now, outputMethods, '', '', note, '', minOrderAmount, minOrderExcludes]);
    const newRow = sh.getLastRow();
    sh.getRange(newRow, 9, 1, 1).setNumberFormat('@').setValue(deadline);
    sh.getRange(newRow, 11, 1, 1).setNumberFormat('@').setValue(minOrderExcludes);
    return { success: true };
  } else if (mode === 'update') {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.getRange(i + 1, 1, 1, 5).setValues([[code, name, fax, now, outputMethods]]);
        sh.getRange(i + 1, 8, 1, 1).setValue(note);
        sh.getRange(i + 1, 9, 1, 1).setNumberFormat('@').setValue(deadline);
        sh.getRange(i + 1, 10, 1, 1).setValue(minOrderAmount);
        sh.getRange(i + 1, 11, 1, 1).setNumberFormat('@').setValue(minOrderExcludes);
        return { success: true };
      }
    }
    return { success: false, error: 'コード「' + code + '」が見つかりません' };
  } else if (mode === 'delete') {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, error: 'コード「' + code + '」が見つかりません' };
  } else {
    return { success: false, error: '不明なmode: ' + mode };
  }
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// 発注提案機能（analyze_demand.py 連携）
// ============================================================
// フロー:
//   1. analyze_demand.py が getReorderConfig で設定取得
//      （発注先別リードタイム・除外商品・終売商品・過去発注からのロット推定材料）
//   2. 売上データを分析して updateOrderProposals で「発注提案」「過剰在庫」「死蔵在庫」
//      「在庫KPI履歴」シートを更新。提案・過剰在庫・死蔵在庫があれば
//      LINEWORKS_WEBHOOK（スクリプトプロパティ・任意）へ通知
//   3. アプリは getOrderProposals で提案・過剰在庫・死蔵在庫・経営KPI（直近2回分）を表示
//   4. ノイズ商品は saveProposalExclusion で除外登録（以後提案されない）
//   5. 持ちすぎを承知の上の商品は saveExcessAck で確認済み登録（次回分析後もリストから消える）
//   6. 在庫はあるが再発注できない商品（キャンペーン終了等）は saveEolFlag で終売登録
//      （除外設定とは別枠。以後提案されない）
//   7. ロット（最低注文数）が明確な商品は saveLotOverride で手動設定（自動推定より優先）
//   8. Claude Code が updateProposalExplanations でAI説明を追記（任意）
//   9. 死蔵と承知の上の商品は saveDeadAck で確認済み登録（次回分析後もリストから消える）
//  10. 入荷待ち（buildPendingOrders）はGAS内でリアルタイム集計。入荷確認できた発注は
//      saveReceived で登録すると recentOrders・入荷待ちリストの両方から即座に外れる
//  11. analyze_demand.py が仕入データ明細表.CSV と発注明細を突き合わせ、入荷確認できた発注を
//      updateReceiptMatches で「入荷実績（自動）」へ書き戻す（Phase G, v1.25.0〜）。
//      これにより手動✓なしで入荷待ちが自動消し込みされる（実測 3,039行→112行）。
//      あわせて仕入先別の「計上ラグ」も書き戻し、入荷待ちの遅延判定に使う
// ============================================================

// 発注提案シートの列定義（updateOrderProposals / getOrderProposals で共有）
// 区分列は v1.26.0 で追加。'提案'=通常の発注提案 / '参考'=自動条件では提案対象外だが
// 在庫が推奨在庫を下回っている商品（アプリではチェックOFF・グレー表示で金額合計に入れない）
// グループID・配分枠は v1.27.0（Phase J）で追加。まとめ発注グループに属する商品の行に入る
// 直近90日実需要は v1.31.0（Phase M）で追加。アプリの「要対応」表示の掲載判定に使う
// 得意先数・上位1社シェア・上位1社名は v1.36.0（対策3）で追加。「需要が1社に依存していないか」を
// 提案の場で見えるようにする表示専用の列で、推奨在庫・提案数量の計算には一切使っていない
const PROPOSAL_HEADERS = ['商品コード','商品名','仕入先コード','仕入先名','パターン',
                          '現在庫','発注済','推奨在庫','提案数量','最低発注数','月平均',
                          '注文P95','最大注文','根拠メモ','AI説明','分析日時','仕入単価','提案金額','ABCランク',
                          '区分','グループID','配分枠','直近90日実需要',
                          '得意先数','上位1社シェア','上位1社名'];

// 提案滞留シートの列定義（updateOrderProposals / getOrderProposals で共有。Phase M, v1.31.0〜）
// 「いつから不足しているか」を持つ。発注提案シートは毎回全面書き換えなので、この情報だけは
// 別シートで前回との差分を追跡する必要がある（詳細: 発注提案精度改善_設計プラン.md M-1）
const PROP_STUCK_HEADERS = ['商品コード','商品名','初回不足日','最終確認日','直近在庫','直近不足数','区分'];

// 過剰在庫シートの列定義（updateOrderProposals / getOrderProposals で共有）
const EXCESS_HEADERS = ['商品コード','商品名','仕入先コード','仕入先名','現在庫','推奨在庫',
                        '過剰数量','仕入単価','過剰金額','在庫月数','ABCランク','パターン','分析日時'];

// 在庫KPI履歴シートの列定義（updateOrderProposals / getOrderProposals で共有）
const KPI_HEADERS = ['日付','在庫金額','月次売上原価','回転日数','過剰在庫額','過剰件数',
                     '提案額','提案件数','年間保有コスト概算','死蔵在庫額','死蔵件数'];

// 死蔵在庫シートの列定義（updateOrderProposals / getOrderProposals で共有。Phase E, v1.10.0〜）
const DEAD_HEADERS = ['商品コード','商品名','仕入先コード','仕入先名','現在庫','仕入単価',
                      '在庫金額','最終売上日','経過月数','区分','理由','分析日時'];

// 入荷済み記録シートの列定義（saveReceived / buildPendingOrders で共有。Phase F, v1.24.0〜）
const RECEIVED_HEADERS = ['発注No','商品コード','商品名','数量','確認者','確認日時'];

// 入荷実績（自動）シートの列定義（updateReceiptMatches / getReceivedKeys で共有。Phase G, v1.25.0〜）
// analyze_demand.py が仕入データ明細表.CSV と発注明細を突き合わせた結果を毎日全面書き換えする。
// 判定='入荷済み' … 仕入計上を確認できた（＝商品マスターの在庫数にも反映済み）
// 判定='打ち切り' … 発注から30日超えても仕入計上されない（欠品・キャンセル扱い。再提案される）
// どちらも入荷待ちリストからは除外する
const RECEIPT_AUTO_HEADERS = ['発注No','商品コード','判定','発注日','発注数量','分析日時'];

// 計上ラグ（自動）シートの列定義（Phase G, v1.25.0〜）
// 仕入日→仕入入力日の実績中央値。納品書の到着待ちで仕入入力が遅れる日数は仕入先ごとに
// 大きく異なる（実測: デミ2日 / 千代田化学7日 / ナプラ10日）ため、入荷待ちの遅延判定に使う
const POSTING_LAG_HEADERS = ['仕入先コード','計上ラグ日数','分析日時'];

// 計上ラグの実績が無い仕入先に使う既定値（analyze_demand.py の DEFAULT_POSTING_LAG_DAYS と揃える）
const DEFAULT_POSTING_LAG_DAYS = 6;

// ============================================================
// まとめ発注グループ（Phase J, v1.27.0〜。設計原本: まとめ発注グループ_設計プラン.md）
//
// 一部のメーカーは「系列合計が○本の倍数」でないと発注できない（1商品あたりも○本単位）。
// 商品単位の提案だけでは発注書が作れないため、系列でまとめて発注時期を判定し、
// 発注単位ぴったりになる組み合わせを analyze_demand.py が自動で組む。
//
// 対象メーカー・発注単位・所属判定ルールは「発注グループ設定」シート側で管理する
// （下の ORDER_GROUP_DEFAULTS は初回アクセス時の投入値。以後はシートが正）。
// 仕様と実データの検証内容は まとめ発注グループ_設計プラン.md 参照
// ============================================================
// N列「系列単位の種類」・O列「商品別発注単位」は v1.37.0 で追加（ケース単位のグループ対応）。
//   系列単位の種類 = 空欄/'本' … 従来どおり。発注単位（系列）は本数、全商品が同じ本数単位
//   系列単位の種類 = 'ケース'  … 発注単位（系列）は「何ケース」。1ケースの入数は商品ごとに違うので
//                                商品別発注単位（例 `1kg:10,300g:30`）で指定する。
//                                この種類では、商品別発注単位のどれかに名前が一致することが
//                                グループ所属の条件にもなる（同じシリーズの別サイズを自然に外せる）
// P列「サイズ別の偶数単位」・Q列「ロット上限」は v1.39.0 で追加（ナプラ リラベール対応）。
//   サイズ別の偶数単位 = `280:2,1000:2,4000:2` … 商品名にそのパターンを含む商品どうしの合計ブロック数
//                        （ケース単位ならケース数）を、その数の倍数にする。空欄＝この制約なし
//   ロット上限         = 1 … 発注単位の何倍まで組んでよいか。1なら「2ロットにする」を出さない。空欄＝上限なし
const ORDER_GROUP_HEADERS = ['グループID','グループ名','仕入先コード','発注単位（系列）','発注単位（商品）',
                             '名前に含む','名前に含まない','個別除外コード',
                             'トリガー割合(%)','必須枠日数','積み上げ上限日数','最低月需要','有効',
                             '系列単位の種類','商品別発注単位','サイズ別の偶数単位','ロット上限'];

// 初回アクセス時に投入する既定グループ（2026-07-30 時点の運用設定・CREAMS は 2026-09-15 / HSD 3件は 2026-09-16 / RELABEL は 2026-09-17 追加）
// ⚠️ 「名前に含む」のグラム表記は analyze_demand.py 側で全角ｇを半角gに正規化してから判定する。
//   商品名に全角ｇを使っているものが実際にあり、半角だけで判定すると取りこぼす。
//   カタカナも半角→全角に正規化されるので、商品名が半角カナ（ｸﾘｰﾑｽﾞｸﾘｰﾑ）でも全角で書いてよい
const ORDER_GROUP_DEFAULTS = [
  ['MILFY',       'ミルフィシリーズ',        '48', 120, 6, 'ミルフィ,120g',    'オキシ,OX', '', 50, 7, 60, 0.5, true, '本', '', '', ''],
  ['WAKAN18',     '和漢彩染 十八番',        '54',  72, 6, '十八番,120g',      'LUC',       '', 50, 7, 60, 0.5, true, '本', '', '', ''],
  ['WAKAN18_LUC', '和漢彩染 十八番 LUC',    '54',  72, 6, '十八番,120g,LUC',  '',          '', 50, 7, 60, 0.5, true, '本', '', '', ''],
  // ODP クリームズクリーム: 300g・1kgを合わせて6ケース単位（300g=1ケース30個 / 1kg=1ケース10個）。
  // 100gは別枠（仕入先の最低発注金額ルール側で扱う）なので商品別発注単位に書かず自動的に外す
  ['CREAMS',      'クリームズクリーム(300g/1kg)', '47', 6, 0, 'クリームズクリーム', '',      '', 50, 7, 60, 0.5, true, 'ケース', '1kg:10,300g:30', '', ''],
  // ODP HSD.（ヘアミルク／ヘアミスト）: サイズごとに別々の系列で、それぞれ7ケース単位（v1.38.0）。
  // 1ケースの入数は 150ml（ボトル・詰替）＝30本 / 業務用1L＝10本。ヘアミルクとヘアミストを
  // 合わせて7ケースにする（同じサイズなら中身の配分は自由）。仕入実績で確認済み（設計プラン Phase P）
  ['HSD150',      'HSD ミルク/ミスト 150ml',     '47', 7, 0, 'HSD.,ボトル150ml', '',          '', 50, 7, 60, 0.5, true, 'ケース', 'ボトル150ml:30', '', ''],
  ['HSD150R',     'HSD ミルク/ミスト 詰替150ml', '47', 7, 0, 'HSD.,詰替150ml',   '',          '', 50, 7, 60, 0.5, true, 'ケース', '詰替150ml:30', '', ''],
  ['HSD1L',       'HSD ミルク/ミスト 業務用1L',  '47', 7, 0, 'HSD.,業務用1L',    '',          '', 50, 7, 60, 0.5, true, 'ケース', '業務用1L:10', '', ''],
  // ナプラ リラベール CMC シャンプー／ヘアマスク（v1.39.0）: リラベールだけで合計10ケースちょうど。
  // 1ケースの入数は 280ml/280g＝36個 / 1000ml/1000g＝12個 / 4000ml/4000g＝4個。
  // さらに同じサイズのシャンプー＋マスクの合計が偶数ケースであること（例: 1000が6ケース＋4000が4ケース）。
  // 20ケース（2ロット）の運用は無いのでロット上限1。仕入実績で確認済み（設計プラン Phase Q）
  ['RELABEL',     'リラベール シャンプー/マスク', '67', 10, 0, 'リラベール',     '',          '', 50, 7, 60, 0.5, true, 'ケース',
   '280ml:36,280g:36,1000ml:12,1000g:12,4000ml:4,4000g:4', '280:2,1000:2,4000:2', 1]
];

// 発注グループ状況シートの列定義（updateOrderProposals / getOrderProposals で共有）
// analyze_demand.py が毎回全面書き換えする。1グループ1行
// 単位名・提案個数は v1.37.0 で追加（ケース単位のグループ対応）。
// 不足合計・トリガー閾値・提案本数は「単位名」の単位で入る（本単位なら本数・ケース単位ならケース数）。
// 提案個数だけは常に実数量（発注書に載る個数）
const GROUP_STATUS_HEADERS = ['グループID','グループ名','仕入先コード','仕入先名','発注単位（系列）','発注単位（商品）',
                              '商品数','月需要','系列在庫','系列発注済','系列適正在庫','不足合計','トリガー閾値',
                              '発注時期','提案本数','ロット数','系列在庫日数','発注時期までの目安日数','分析日時',
                              '単位名','提案個数'];

// 発注グループ設定シートを取得（無ければ既定グループ入りで作成する）
// 既にあるシートには、後から増えた列と既定グループだけを追記する（v1.37.0）。
// ⚠️ 既存行の内容は絶対に書き換えない。このシートは運用で手編集する原本なので、
//   既定値で上書きすると調整済みのトリガー割合などが黙って消える
function ensureOrderGroupSheet_() {
  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_ORDER_GROUPS);
  if (sh) return migrateOrderGroupSheet_(sh);
  sh = ss.insertSheet(SHEET_ORDER_GROUPS);
  sh.getRange(1, 1, 1, ORDER_GROUP_HEADERS.length).setValues([ORDER_GROUP_HEADERS]);
  // 仕入先コード・名前パターンは「48」「120g」等が数値・日付に化けないようテキスト固定にする
  // （v1.20.0 で発注限時刻の '11:00' がDateシリアル値に変換された事案と同種の予防）。
  // ⚠️ 書式は値を書く「前」に設定する。後から '@' にしても、書き込み時に変換済みの値は戻らない
  //   （`280:2` のような「数字:数字」は時刻・経過時間として読まれうる。v1.39.0）
  setOrderGroupTextFormat_(sh, 2, ORDER_GROUP_DEFAULTS.length);
  sh.getRange(2, 1, ORDER_GROUP_DEFAULTS.length, ORDER_GROUP_HEADERS.length)
    .setValues(ORDER_GROUP_DEFAULTS);
  sh.setFrozenRows(1);
  Logger.log('✅ 発注グループ設定シートを既定値で作成しました');
  return sh;
}

// 発注グループ設定のうち文字列として扱う列をテキスト書式にする（v1.39.0で共通化）
// C=仕入先コード / F〜H=名前パターン・除外コード / N〜P=系列単位の種類・商品別発注単位・サイズ別の偶数単位
function setOrderGroupTextFormat_(sh, startRow, numRows) {
  if (numRows <= 0) return;
  sh.getRange(startRow, 3,  numRows, 1).setNumberFormat('@');
  sh.getRange(startRow, 6,  numRows, 3).setNumberFormat('@');
  sh.getRange(startRow, 14, numRows, 3).setNumberFormat('@');
}

// 既存の発注グループ設定シートに、後から増えた列と既定グループだけを足す（v1.37.0）
// 既存行の値は一切触らない。追記だけなので何度実行しても同じ結果になる
function migrateOrderGroupSheet_(sh) {
  const lastCol = Math.max(1, sh.getLastColumn());
  const header  = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
  if (header.length < ORDER_GROUP_HEADERS.length) {
    const add = ORDER_GROUP_HEADERS.slice(header.length);
    sh.getRange(1, header.length + 1, 1, add.length).setValues([add]);
    // 既存行の新列は空欄のまま＝「本」扱い（readOrderGroups_ の既定値）なので挙動は変わらない
    if (sh.getLastRow() > 1) {
      sh.getRange(2, header.length + 1, sh.getLastRow() - 1, add.length).setNumberFormat('@');
    }
    Logger.log('✅ 発注グループ設定シートに列を追加しました: ' + add.join(' / '));
  }
  if (sh.getLastRow() < 2) return sh;
  const existing = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .map(r => String(r[0] || '').trim());
  const missing = ORDER_GROUP_DEFAULTS.filter(d => existing.indexOf(String(d[0])) === -1);
  if (missing.length > 0) {
    const start = sh.getLastRow() + 1;
    setOrderGroupTextFormat_(sh, start, missing.length);   // 値より先に書式（ensureOrderGroupSheet_ 参照）
    sh.getRange(start, 1, missing.length, ORDER_GROUP_HEADERS.length).setValues(missing);
    Logger.log('✅ 発注グループ設定シートに既定グループを追加しました: '
               + missing.map(d => d[0]).join(' / '));
  }
  return sh;
}

// 発注グループ設定を読み出す（getReorderConfig から Python へ返す）
function readOrderGroups_() {
  const sh = ensureOrderGroupSheet_();
  if (sh.getLastRow() < 2) return [];
  const csv = s => String(s == null ? '' : s).split(',').map(x => x.trim()).filter(Boolean);
  const num = (v, d) => (parseFloat(v) > 0 ? parseFloat(v) : d);
  return sh.getDataRange().getValues().slice(1)
    .filter(r => String(r[0] || '').trim() !== '')
    .filter(r => r[12] !== false && String(r[12]).toUpperCase() !== 'FALSE')
    .map(r => ({
      groupId:      String(r[0]).trim(),
      groupName:    String(r[1] || '').trim(),
      supplierCode: String(r[2] || '').trim(),
      groupUnit:    num(r[3], 0),          // 系列の発注単位（120本 / 72本 / 6ケース）
      itemUnit:     num(r[4], 6),          // 1商品の発注単位（6本。ケース単位のグループでは未使用）
      nameIncludes: csv(r[5]),
      nameExcludes: csv(r[6]),
      excludeCodes: csv(r[7]),
      triggerPct:   num(r[8], 50),
      mustDays:     num(r[9], 7),
      capDays:      num(r[10], 60),
      minMean:      parseFloat(r[11]) >= 0 ? parseFloat(r[11]) : 0.5,
      // 列が無い旧シートは空欄＝'本'（従来どおりの挙動）
      unitKind:     String(r[13] || '').trim() || '本',
      itemUnits:    csv(r[14]),            // ['1kg:10','300g:30']
      // v1.39.0: サイズ別の偶数単位（['280:2','1000:2']）とロット上限（0＝上限なし）。
      // 列が無い旧シート・空欄は制約なし＝従来どおりの挙動
      subUnits:     csv(r[15]),
      maxLots:      parseInt(r[16], 10) > 0 ? parseInt(r[16], 10) : 0
    }))
    .filter(g => g.groupUnit > 0 && g.nameIncludes.length > 0)
    .filter(g => (g.unitKind === 'ケース' ? g.itemUnits.length > 0 : g.itemUnit > 0));
}

// POST(APIキー): 分析に必要な設定を返す
// レスポンス: { success, suppliers: [{code,name,leadTimeDays,orderCycleDays}],
//              exclusions: [商品コード], lotStats: {code: {orderCount,minQty,gcdQty}} }
function getReorderConfig() {
  // 発注先マスター（F列=リードタイム(日), G列=発注サイクル(日)。未入力はnull→Python側で既定値）
  const suppData = getSheet(SHEET_SUPPLIERS).getDataRange().getValues();
  const suppliers = suppData.slice(1)
    .filter(r => r[0] !== '' && r[0] !== null)
    .map(r => ({
      code:           String(r[0]).trim(),
      name:           String(r[1]).trim(),
      leadTimeDays:   parseFloat(r[5]) > 0 ? parseFloat(r[5]) : null,
      orderCycleDays: parseFloat(r[6]) > 0 ? parseFloat(r[6]) : null
    }));

  // 提案除外設定（シート未作成なら空）
  let exclusions = [];
  const exSh = getSS().getSheetByName(SHEET_PROPOSAL_EXCL);
  if (exSh && exSh.getLastRow() > 1) {
    exclusions = exSh.getDataRange().getValues().slice(1)
      .map(r => String(r[0]).trim()).filter(Boolean);
  }

  // 終売商品設定（シート未作成なら空。提案除外設定とは別枠で管理）
  let eolCodes = [];
  const eolSh = getSS().getSheetByName(SHEET_EOL);
  if (eolSh && eolSh.getLastRow() > 1) {
    eolCodes = eolSh.getDataRange().getValues().slice(1)
      .map(r => String(r[0]).trim()).filter(Boolean);
  }

  // 手動ロット設定（シート未作成なら空。過去発注実績からの自動推定より優先して使う）
  let lotOverrides = {};
  const lotSh = getSS().getSheetByName(SHEET_LOT_OVERRIDE);
  if (lotSh && lotSh.getLastRow() > 1) {
    lotSh.getDataRange().getValues().slice(1).forEach(r => {
      const code = String(r[0] || '').trim();
      const lot  = parseInt(r[2], 10);
      if (code && lot > 0) lotOverrides[code] = lot;
    });
  }

  // 過去の発注明細から商品別のロット推定材料を集計
  // gcdQty: 全発注数量の最大公約数（ケース単位の推定に使う）
  // あわせて直近90日の発注（発注済み・未入荷の可能性がある分）も商品別に返す
  // （Phase F, v1.24.0〜: 60日→90日に延長。長めのリードタイムの仕入先でも取りこぼさないため）
  // 発注日は発注No（YYYYMMDD-NNN）の先頭8桁から取得
  // 手動で「✓入荷済み」登録済みの発注（発注No+商品コード）は在庫に反映済みとみなし、
  // ここで除外する（在庫と二重加算しないため）。
  // ⚠️ 自動判定分（入荷実績（自動））は**ここでは除外しない**（getReceivedKeys の第1引数=false）。
  //   recentOrders は analyze_demand.py が突合の入力として使うため、自動判定済みの発注を
  //   ここで落とすと翌日の突合対象から消え、「入荷実績（自動）」を再生成できなくなる
  //   （毎回全面書き換えのため、消えた発注が翌日また未入荷に戻って発振する）
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 90);
  const cutoffStr = Utilities.formatDate(cutoff, 'Asia/Tokyo', 'yyyyMMdd');
  const receivedKeys = getReceivedKeys(false);

  const itemsData = getSheet(SHEET_ITEMS).getDataRange().getValues();
  const lotStats = {};
  const recentOrders = {};
  itemsData.slice(1).forEach(r => {
    const orderNo = String(r[0] || '').trim();
    const code = String(r[2] || '').trim();
    const qty  = Math.round(parseFloat(r[4]) || 0);
    if (!code || qty <= 0) return;
    if (!lotStats[code]) lotStats[code] = { orderCount: 0, minQty: qty, gcdQty: 0 };
    const s = lotStats[code];
    s.orderCount++;
    if (qty < s.minQty) s.minQty = qty;
    s.gcdQty = gcdInt(s.gcdQty, qty);

    const orderDateKey = orderNo.split('-')[0];  // 発注No先頭のYYYYMMDD
    if (orderDateKey.length === 8 && orderDateKey >= cutoffStr && !receivedKeys.has(orderNo + '|' + code)) {
      if (!recentOrders[code]) recentOrders[code] = [];
      // orderNo は Phase G(v1.25.0)で追加。analyze_demand.py が発注明細行ごとの
      // 入荷判定結果を「入荷実績（自動）」へ書き戻すためのキーとして使う
      recentOrders[code].push({ orderNo, date: orderDateKey, qty });
    }
  });

  // まとめ発注グループ設定（Phase J, v1.27.0〜。シート未作成なら既定3グループで自動作成）
  // 所属商品の判定は商品名で行うため Python 側（商品.CSVを持っている）で実施する。
  // ここでは設定を返すだけにして、判定ロジックを1箇所（analyze_demand.py）に集約する
  const orderGroups = readOrderGroups_();

  return {
    success: true,
    suppliers,
    exclusions,
    eolCodes,
    lotStats,
    lotOverrides,
    recentOrders,
    orderGroups,
    defaults: { leadTimeDays: DEFAULT_LEAD_TIME_DAYS, orderCycleDays: DEFAULT_ORDER_CYCLE_DAYS }
  };
}

function gcdInt(a, b) {
  a = Math.abs(a); b = Math.abs(b);
  while (b) { const t = b; b = a % b; a = t; }
  return a;
}

// 入荷確認済みの発注を (発注No + '|' + 商品コード) のSetで返す
// getReorderConfig（recentOrders除外）と buildPendingOrders（入荷待ちリスト除外）の両方で使う
//
// v1.25.0(Phase G)〜: 手動の「✓入荷済み」に加えて、analyze_demand.py が仕入データと
// 突き合わせて自動判定した「入荷実績（自動）」も合わせて除外対象にする。
// 自動判定が大半を処理し、手動✓は自動で拾えないケースのオーバーライドとして残る。
//
// ⚠️ getReorderConfig から呼ぶ場合は includeAuto=false にすること。
//   recentOrders は analyze_demand.py が突合の入力として使うため、ここで自動判定分を
//   先に除外してしまうと、突合対象から消えて「入荷実績（自動）」を再生成できなくなる
//   （＝一度入荷済みになった発注が翌日以降リストから永久に落ちる）。
function getReceivedKeys(includeAuto) {
  const keys = new Set();
  const ss = getSS();

  const sh = ss.getSheetByName(SHEET_RECEIVED);
  if (sh && sh.getLastRow() > 1) {
    sh.getDataRange().getValues().slice(1).forEach(r => {
      const orderNo = String(r[0] || '').trim();
      const code    = String(r[1] || '').trim();
      if (orderNo && code) keys.add(orderNo + '|' + code);
    });
  }

  if (includeAuto) {
    const autoSh = ss.getSheetByName(SHEET_RECEIPT_AUTO);
    if (autoSh && autoSh.getLastRow() > 1) {
      autoSh.getDataRange().getValues().slice(1).forEach(r => {
        const orderNo = String(r[0] || '').trim();
        const code    = String(r[1] || '').trim();
        if (orderNo && code) keys.add(orderNo + '|' + code);
      });
    }
  }
  return keys;
}

// 仕入先コード → 計上ラグ日数（「計上ラグ（自動）」シート。未登録は既定値）
function getPostingLagByCode() {
  const map = {};
  const sh = getSS().getSheetByName(SHEET_POSTING_LAG);
  if (sh && sh.getLastRow() > 1) {
    sh.getDataRange().getValues().slice(1).forEach(r => {
      const code = String(r[0] || '').trim();
      const lag  = parseFloat(r[1]);
      if (code && lag >= 0) map[code] = lag;
    });
  }
  return map;
}

// カレンダー日付(y,m,d)をUTC起点の通し日数(epoch day)に変換する。
// タイムゾーン・DST（日本には無いが念のため）の影響を受けずに日数差分を計算するため、
// Dateオブジェクトの時刻部分ではなく整数の「日数」だけで加減算する
function ymdToEpochDay(y, m, d) {
  return Math.floor(Date.UTC(y, m - 1, d) / 86400000);
}
function epochDayToDateStr(epochDay) {
  return Utilities.formatDate(new Date(epochDay * 86400000), 'Asia/Tokyo', 'yyyy-MM-dd');
}

// 入荷待ちリストを組み立てる（Phase F, v1.24.0〜 / Phase G, v1.25.0で判定根拠を変更）。
// GAS内でリアルタイム集計するため、アプリから発注した直後にgetOrderProposalsを呼べば即座に反映される。
//
// 対象: 発注明細（アプリ経由の発注のみ・電話/FAX等は対象外）のうち、
//   「✓入荷済み」（手動）にも「入荷実績（自動）」にも入っていない行。
//
// v1.25.0(Phase G)の変更点:
//   1. 除外判定に analyze_demand.py の突合結果（入荷実績（自動））を加えた。
//      これにより仕入計上を確認できた発注は手動✓なしで自動的にリストから消える
//      （実測: 3,039行 → 112行）
//   2. 遅延判定を「発注日+リードタイム」から「発注日+リードタイム+計上ラグ」に変更した。
//      納品書の到着待ちで仕入入力が数日遅れるのは正常な状態であり、これを遅延として
//      表示すると実質すべてが「予定日超過」になってリストとして機能しないため
//      （実測: 千代田化学は計上ラグ7日・リードタイム1日）
//
// ⚠️ ここでの「遅延」はあくまで警告表示用で、提案そのものは止めない（Phase Fからの原則）
function buildPendingOrders() {
  const ss = getSS();
  const itemsSh = ss.getSheetByName(SHEET_ITEMS);
  if (!itemsSh || itemsSh.getLastRow() < 2) return [];

  // 発注先コード → リードタイム（発注先マスターF列。未入力は既定値）
  // ※ 発注先マスターは数十行程度で増え続けないシートなので全件読みのままでよい
  const suppData = getSheet(SHEET_SUPPLIERS).getDataRange().getValues();
  const leadTimeByCode = {};
  suppData.slice(1).forEach(r => {
    const code = String(r[0] || '').trim();
    if (code) leadTimeByCode[code] = parseFloat(r[5]) > 0 ? parseFloat(r[5]) : DEFAULT_LEAD_TIME_DAYS;
  });

  // 手動✓と自動突合の両方を除外対象にする（Phase G）
  const receivedKeys = getReceivedKeys(true);
  const postingLagByCode = getPostingLagByCode();

  // 発注明細・発注履歴は「入荷待ちとして意味を持つ期間」だけに絞って読む（対策1）。
  // 猶予期限（graceDeadline）を過ぎた発注はどのみち対象外になるので、
  // 「最大リードタイム＋最大計上ラグ＋猶予日数」より前の発注は読む必要が無い
  const leadTimeValues = Object.values(leadTimeByCode);
  const maxLeadTime    = leadTimeValues.length > 0 ? Math.max(DEFAULT_LEAD_TIME_DAYS, ...leadTimeValues) : DEFAULT_LEAD_TIME_DAYS;
  const lagValues      = Object.values(postingLagByCode);
  const maxPostingLag  = lagValues.length > 0 ? Math.max(DEFAULT_POSTING_LAG_DAYS, ...lagValues) : DEFAULT_POSTING_LAG_DAYS;
  const scanWindowDays = Math.ceil(maxLeadTime) + Math.ceil(maxPostingLag) + PENDING_GRACE_DAYS + 5; // +5日は安全マージン
  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - scanWindowDays);
  const cutoffKey = Utilities.formatDate(cutoffDate, 'Asia/Tokyo', 'yyyyMMdd');

  // 発注Noの物理順に依存せず、A列全件から対象期間の番号を先に特定する。
  const itemLastRow = itemsSh.getLastRow();
  const candidateOrderNos = new Set();
  if (itemLastRow > 1) {
    itemsSh.getRange(2, 1, itemLastRow - 1, 1).getValues().forEach(r => {
      const orderNo = String(r[0] || '').trim();
      const dateKey = orderNo.split('-')[0];
      if (/^\d{8}$/.test(dateKey) && dateKey >= cutoffKey) candidateOrderNos.add(orderNo);
    });
  }
  // 発注No/JAN/コード/商品名/数量の5列で足りる
  const itemsData = readRowsForValues_(itemsSh, candidateOrderNos, 5);

  // 発注No → 仕入先情報（発注履歴シートから。PENDINGは入荷待ち集計へ含めない）
  const histSh = ss.getSheetByName(SHEET_HISTORY);
  const supplierByOrderNo = {};
  if (histSh && histSh.getLastRow() > 1) {
    readRowsForValues_(histSh, candidateOrderNos, 14).forEach(r => {
      const orderNo = String(r[0] || '').trim();
      const state = String(r[13] || '').trim();
      if (orderNo && (state === '' || state === 'COMPLETE')) {
        // registeredAt（I列=登録日時）は提案タブが「分析より後の発注か」を判定するのに使う（v1.39.25）。
        // ⚠️ 返さないと画面は全発注を「分析より後」とみなし、未入荷の注文がある商品を提案から全部隠す
        //    （2026-09-24 版62への切り戻しでこの項目が消え、ミルフィ等18商品が消えていた）
        supplierByOrderNo[orderNo] = { code: String(r[2] || '').trim(), name: String(r[3] || ''),
                                       registeredAt: cellToStr(r[8]) };
      }
    });
  }

  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const todayParts = todayStr.split('-').map(Number);
  const todayEpochDay = ymdToEpochDay(todayParts[0], todayParts[1], todayParts[2]);

  const candidates = [];
  itemsData.forEach(r => {
    const orderNo = String(r[0] || '').trim();
    const code    = String(r[2] || '').trim();
    const name    = String(r[3] || '');
    const qty     = Math.round(parseFloat(r[4]) || 0);
    if (!orderNo || !code || qty <= 0) return;
    if (receivedKeys.has(orderNo + '|' + code)) return;

    const dateKey = orderNo.split('-')[0]; // 発注No先頭のYYYYMMDD
    if (dateKey.length !== 8) return;
    const y = parseInt(dateKey.slice(0, 4), 10), m = parseInt(dateKey.slice(4, 6), 10), d = parseInt(dateKey.slice(6, 8), 10);
    const orderEpochDay = ymdToEpochDay(y, m, d);

    if (!supplierByOrderNo[orderNo]) return; // PENDINGや履歴削除済みの明細は集計しない
    const supp = supplierByOrderNo[orderNo];
    const leadTimeDays = leadTimeByCode[supp.code] || DEFAULT_LEAD_TIME_DAYS;
    // 物理的な到着予定日（従来どおり）
    const expectedEpochDay = orderEpochDay + Math.round(leadTimeDays);
    // 仕入計上まで見込んだ日（納品書の到着待ち分を上乗せ）。遅延判定はこちらを基準にする
    const postingLagDays = postingLagByCode[supp.code] !== undefined
      ? postingLagByCode[supp.code] : DEFAULT_POSTING_LAG_DAYS;
    const postingDueEpochDay = expectedEpochDay + Math.round(postingLagDays);
    const graceDeadlineEpochDay = postingDueEpochDay + PENDING_GRACE_DAYS;
    if (graceDeadlineEpochDay < todayEpochDay) return; // 猶予期間も過ぎたら自動的に対象外

    const overdueDays = todayEpochDay - postingDueEpochDay;
    candidates.push({
      code, name,
      supplierName: supp.name,
      orderNo,
      orderDate: dateKey.slice(0, 4) + '-' + dateKey.slice(4, 6) + '-' + dateKey.slice(6, 8),
      registeredAt: supp.registeredAt,
      qty,
      leadTimeDays,
      postingLagDays,
      expectedDate: epochDayToDateStr(expectedEpochDay),
      postingDueDate: epochDayToDateStr(postingDueEpochDay),
      elapsedDays: todayEpochDay - orderEpochDay,
      overdueDays,
      isDelayed: overdueDays > 0
    });
  });

  if (candidates.length === 0) return [];

  // 仕入単価を商品マスターから引く（対象コードのみに絞って走査）。
  // 商品マスターは9,000件超×約20列あるが、必要なのは「コード」「仕入単価」の2列だけなので、
  // その2列だけを読み込む（対策2）。ヘッダー行だけ先に読んで列位置を特定してから読む
  const codeSet = new Set(candidates.map(c => c.code));
  const unitCostByCode = {};
  const prodSh = ss.getSheetByName(SHEET_PRODUCTS);
  if (prodSh && prodSh.getLastRow() > 1) {
    const prodLastRow = prodSh.getLastRow();
    const headers = prodSh.getRange(1, 1, 1, prodSh.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const colCode = findColIdxGAS(headers, 'コード');
    const colCost = findColIdxGAS(headers, '仕入単価');
    if (colCode !== -1 && colCost !== -1) {
      const codeCol = prodSh.getRange(2, colCode + 1, prodLastRow - 1, 1).getValues();
      const costCol = prodSh.getRange(2, colCost + 1, prodLastRow - 1, 1).getValues();
      for (let i = 0; i < codeCol.length; i++) {
        const code = String(codeCol[i][0] || '').trim();
        if (codeSet.has(code) && !(code in unitCostByCode)) {
          unitCostByCode[code] = parseFloat(String(costCol[i][0] || '0').replace(/,/g, '')) || 0;
        }
      }
    }
  }

  candidates.forEach(c => {
    c.unitCost = unitCostByCode[c.code] || 0;
    c.amount = Math.round(c.unitCost * c.qty);
  });

  // 遅延を最上位、その中で発注日の古い順
  candidates.sort((a, b) => {
    if (a.isDelayed !== b.isDelayed) return a.isDelayed ? -1 : 1;
    return a.orderDate < b.orderDate ? -1 : (a.orderDate > b.orderDate ? 1 : 0);
  });

  return candidates;
}

// 金額を「◯◯.◯万円」表記にする（LINE WORKS通知用）
function formatManYen(yen) {
  return (yen / 10000).toFixed(1) + '万円';
}

// 'YYYY-MM-DD' 文字列同士の日数差（UTC正午基準で計算しタイムゾーンの影響を避ける）
function daysBetweenIso_(fromIso, toIso) {
  const toMs = s => new Date(s + 'T12:00:00Z').getTime();
  return Math.round((toMs(toIso) - toMs(fromIso)) / 86400000);
}

// 提案滞留の更新（Phase M, v1.31.0。設計原本: 発注提案精度改善_設計プラン.md M-1）。
// 「発注提案」シートは毎回全面書き換えなので前回との差分が消える。ここだけ別シートで
// 「いつから不足しているか」を追跡する。滞留日数は「今日−初回不足日」の日数差で持つ
// （連続実行回数ではない）ため、分析バッチが飛んだ日があってもズレない。
// まとめ発注グループ所属商品（groupId有り）は「発注グループ状況」シートで発注時期を
// 別管理しているため対象外（refOnly=trueが「まだ発注時期でない」正常な待機状態であり、
// 個別商品の「見落とし」とは意味が異なるため）
function updateProposalStuckTracking_(ss, proposals, analyzedAt) {
  const today = (String(analyzedAt || '').match(/^\d{4}-\d{2}-\d{2}/) || [])[0]
                || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');

  // 今回時点で「不足」している商品（推奨在庫 − 在庫 − 発注済 > 0）を code をキーに集約
  const shortNow = {};
  proposals.forEach(x => {
    if (x.groupId) return;
    const code = String(x.code || '').trim();
    if (!code) return;
    const stock = parseFloat(x.stock) || 0;
    const onOrder = parseFloat(x.onOrder) || 0;
    const recommended = parseFloat(x.recommended) || 0;
    const shortQty = recommended - stock - onOrder;
    if (shortQty <= 0) return;
    shortNow[code] = {
      name: String(x.name || ''), stock: stock, shortQty: shortQty,
      kubun: x.refOnly ? '参考' : '提案',
    };
  });

  let sh = ss.getSheetByName(SHEET_PROP_STUCK);
  if (!sh) sh = ss.insertSheet(SHEET_PROP_STUCK);

  const prevShortSince = {};
  if (sh.getLastRow() > 1) {
    sh.getDataRange().getValues().slice(1).forEach(r => {
      const code = String(r[0] || '').trim();
      if (code) prevShortSince[code] = String(r[2] || '');
    });
  }

  const entries = Object.keys(shortNow).map(code => {
    const s = shortNow[code];
    const shortSince = prevShortSince[code] || today;   // 既存レコードがあれば初回不足日を据え置き
    return { code: code, name: s.name, shortSince: shortSince, stock: s.stock,
             shortQty: s.shortQty, kubun: s.kubun, stuckDays: daysBetweenIso_(shortSince, today) };
  });

  sh.clearContents();
  sh.getRange(1, 1, 1, PROP_STUCK_HEADERS.length).setValues([PROP_STUCK_HEADERS]);
  if (entries.length > 0) {
    const rows = entries.map(e => [e.code, e.name, e.shortSince, today, e.stock, e.shortQty, e.kubun]);
    sh.getRange(2, 1, rows.length, PROP_STUCK_HEADERS.length).setValues(rows);
  }
  return entries;   // 通知（updateOrderProposals）で滞留日数の集計に使う
}

// POST(APIキー): 発注提案・過剰在庫・死蔵在庫シートを全面書き換え、在庫KPI履歴に1行記録
// リクエスト: { proposals: [{code,name,supplierCode,supplierName,pattern,stock,recommended,
//              proposedQty,lot,meanMonthly,p95Order,maxOrder,note,refOnly}],
//              ※ refOnly=true は「自動条件では提案対象外だが在庫が推奨在庫を下回った」参考行。
//                 シートの区分列に'参考'と書き、KPI・LINE WORKS通知の件数/金額からは除外する
//              excess: [{code,name,supplierCode,supplierName,stock,recommended,excessQty,
//              unitCost,excessAmount,monthsOfStock,abcRank,pattern}],
//              dead: [{code,name,supplierCode,supplierName,stock,unitCost,deadAmount,
//              lastSaleDate,monthsSinceLastSale,tier,reason}],
//              kpi: {date,stockValue,monthlyCogs,turnoverDays,excessAmount,excessCount,
//              proposalAmount,proposalCount,holdingCostAnnual,deadAmount,deadCount}, analyzedAt }
function updateOrderProposals(p) {
  const proposals  = p.proposals || [];
  const excess     = p.excess || [];
  const dead       = p.dead || [];
  const kpi        = p.kpi || null;
  const analyzedAt = String(p.analyzedAt || '');

  const ss = getSS();

  // 提案滞留の更新（Phase M, v1.31.0）。「発注提案」シートを上書きする前に、
  // 今回の proposals から不足状態を判定して前回との差分を取る必要がある
  const stuckEntries = updateProposalStuckTracking_(ss, proposals, analyzedAt);

  const groupStatus = p.groupStatus || [];
  if (p.notificationOnly !== true) {
  let sh = ss.getSheetByName(SHEET_PROPOSALS);
  if (!sh) sh = ss.insertSheet(SHEET_PROPOSALS);

  sh.clearContents();
  sh.getRange(1, 1, 1, PROPOSAL_HEADERS.length).setValues([PROPOSAL_HEADERS]);

  if (proposals.length > 0) {
    const rows = proposals.map(x => [
      String(x.code         || '').trim(),
      String(x.name         || ''),
      String(x.supplierCode || ''),
      String(x.supplierName || ''),
      String(x.pattern      || ''),
      parseFloat(x.stock)       || 0,
      parseFloat(x.onOrder)     || 0,
      parseFloat(x.recommended) || 0,
      parseFloat(x.proposedQty) || 0,
      parseFloat(x.lot)         || 1,
      parseFloat(x.meanMonthly) || 0,
      parseFloat(x.p95Order)    || 0,
      parseFloat(x.maxOrder)    || 0,
      String(x.note || ''),
      '',           // AI説明（updateProposalExplanations で追記）
      analyzedAt,
      parseFloat(x.unitCost) || 0,
      parseFloat(x.amount)   || 0,
      String(x.abcRank || ''),
      x.refOnly ? '参考' : '提案',
      String(x.groupId   || ''),
      String(x.allocTier || ''),
      parseFloat(x.recentDemandMonthly) || 0,
      parseFloat(x.custCount) || 0,
      parseFloat(x.top1Share) || 0,
      String(x.top1Cust || '')
    ]);
    sh.getRange(2, 1, rows.length, PROPOSAL_HEADERS.length).setValues(rows);
  }

  // 発注グループ状況シート（全面書き換え。Phase J, v1.27.0〜）
  let gsSh = ss.getSheetByName(SHEET_GROUP_STATUS);
  if (!gsSh) gsSh = ss.insertSheet(SHEET_GROUP_STATUS);
  gsSh.clearContents();
  gsSh.getRange(1, 1, 1, GROUP_STATUS_HEADERS.length).setValues([GROUP_STATUS_HEADERS]);
  if (groupStatus.length > 0) {
    const gsRows = groupStatus.map(x => [
      String(x.groupId      || ''),
      String(x.groupName    || ''),
      String(x.supplierCode || ''),
      String(x.supplierName || ''),
      parseFloat(x.groupUnit)   || 0,
      parseFloat(x.itemUnit)    || 0,
      parseFloat(x.itemCount)   || 0,
      parseFloat(x.meanMonthly) || 0,
      parseFloat(x.stock)       || 0,
      parseFloat(x.onOrder)     || 0,
      parseFloat(x.recommended) || 0,
      parseFloat(x.shortage)    || 0,
      parseFloat(x.threshold)   || 0,
      x.due ? 'TRUE' : 'FALSE',
      parseFloat(x.proposedQty) || 0,
      parseFloat(x.lots)        || 0,
      parseFloat(x.coverDays)   || 0,
      x.daysUntilDue === null || x.daysUntilDue === undefined ? '' : parseFloat(x.daysUntilDue),
      analyzedAt,
      String(x.unitLabel || '本'),
      parseFloat(x.proposedPieces) || 0
    ]);
    gsSh.getRange(2, 1, gsRows.length, GROUP_STATUS_HEADERS.length).setValues(gsRows);
  }

  // 過剰在庫シート（全面書き換え）
  let exSh = ss.getSheetByName(SHEET_EXCESS);
  if (!exSh) exSh = ss.insertSheet(SHEET_EXCESS);
  exSh.clearContents();
  exSh.getRange(1, 1, 1, EXCESS_HEADERS.length).setValues([EXCESS_HEADERS]);
  if (excess.length > 0) {
    const exRows = excess.map(x => [
      String(x.code         || '').trim(),
      String(x.name         || ''),
      String(x.supplierCode || ''),
      String(x.supplierName || ''),
      parseFloat(x.stock)         || 0,
      parseFloat(x.recommended)   || 0,
      parseFloat(x.excessQty)     || 0,
      parseFloat(x.unitCost)      || 0,
      parseFloat(x.excessAmount)  || 0,
      parseFloat(x.monthsOfStock) || 0,
      String(x.abcRank || ''),
      String(x.pattern || ''),
      analyzedAt
    ]);
    exSh.getRange(2, 1, exRows.length, EXCESS_HEADERS.length).setValues(exRows);
  }

  // 死蔵在庫シート（全面書き換え。Phase E, v1.10.0〜）
  let deadSh = ss.getSheetByName(SHEET_DEAD);
  if (!deadSh) deadSh = ss.insertSheet(SHEET_DEAD);
  deadSh.clearContents();
  deadSh.getRange(1, 1, 1, DEAD_HEADERS.length).setValues([DEAD_HEADERS]);
  if (dead.length > 0) {
    const deadRows = dead.map(x => [
      String(x.code         || '').trim(),
      String(x.name         || ''),
      String(x.supplierCode || ''),
      String(x.supplierName || ''),
      parseFloat(x.stock)     || 0,
      parseFloat(x.unitCost)  || 0,
      parseFloat(x.deadAmount) || 0,
      String(x.lastSaleDate || ''),
      x.monthsSinceLastSale === null || x.monthsSinceLastSale === undefined ? '' : parseFloat(x.monthsSinceLastSale),
      String(x.tier   || ''),
      String(x.reason || ''),
      analyzedAt
    ]);
    deadSh.getRange(2, 1, deadRows.length, DEAD_HEADERS.length).setValues(deadRows);
  }

  }

  // 在庫KPI履歴（実行日単位でappend。同日の再実行はその行を上書き）
  upsertKpiHistory(kpi);

  // LINE WORKS通知（LINEWORKS_WEBHOOK 未設定なら何もしない）
  // 参考表示（refOnly）は発注提案そのものではないため、件数・金額とも通知には含めない（v1.26.0）
  const realProposals = proposals.filter(x => !x.refOnly);
  const refCount = proposals.length - realProposals.length;
  if (realProposals.length > 0) {
    const bySupplier = {};
    realProposals.forEach(x => {
      const key = String(x.supplierName || '不明');
      bySupplier[key] = (bySupplier[key] || 0) + 1;
    });
    const lines = Object.keys(bySupplier)
      .sort((a, b) => bySupplier[b] - bySupplier[a])
      .slice(0, 8)
      .map(name => '・' + name + ': ' + bySupplier[name] + '件');
    const more = Object.keys(bySupplier).length > 8 ? '\n…ほか' + (Object.keys(bySupplier).length - 8) + '社' : '';
    const totalAmount = realProposals.reduce((s, x) => s + (parseFloat(x.amount) || 0), 0);
    const excessAmount = excess.reduce((s, x) => s + (parseFloat(x.excessAmount) || 0), 0);
    const excessLine = excess.length > 0
      ? ('\n⚠️ 持ちすぎ在庫: ' + excess.length + '件・過剰' + formatManYen(excessAmount))
      : '';
    const deadAmount = dead.reduce((s, x) => s + (parseFloat(x.deadAmount) || 0), 0);
    const deadLine = dead.length > 0
      ? ('\n🧹 死蔵在庫: ' + dead.length + '件・' + formatManYen(deadAmount))
      : '';
    const refLine = refCount > 0
      ? ('\n📎 参考: 提案対象外だが在庫が推奨を下回った商品 ' + refCount + '件（提案タブにグレー表示）')
      : '';
    // まとめ発注グループ（Phase J）: 発注時期になったグループだけ通知に出す。
    // まだ時期でないグループは参考表示扱いなので通知しない（件数・金額にも入らない）
    const dueGroups = groupStatus.filter(x => x.due);
    const groupLine = dueGroups.length > 0
      ? ('\n📦 まとめ発注: ' + dueGroups.map(x => {
          const label = String(x.unitLabel || '本');
          const qty   = parseFloat(x.proposedQty) || 0;
          const pcs   = parseFloat(x.proposedPieces) || 0;
          const pcsNote = (label !== '本' && pcs > 0) ? pcs + '個・' : '';
          return x.groupName + ' ' + qty + label
            + '（' + pcsNote + (parseFloat(x.groupUnit) || 0) + label + '単位）';
        }).join(' / '))
      : '';
    // 提案滞留（Phase M, v1.31.0）: 何度も分析が回っているのに手つかずの提案を知らせる。
    // 同じ提案が出続けていても件数だけ見ると「今日もN件」としか分からないため、
    // 「減っていない」ことに気づけるよう滞留件数・欠品中件数を別枠で出す
    const stuckLong = stuckEntries.filter(e => e.stuckDays >= PROP_STUCK_NOTIFY_DAYS);
    const stuckOut = stuckLong.filter(e => e.stock <= 0).length;
    const stuckLine = stuckLong.length > 0
      ? ('\n⏳ ' + PROP_STUCK_NOTIFY_DAYS + '日以上未処理の提案: ' + stuckLong.length + '件（うち欠品中 ' + stuckOut + '件）')
      : '';
    notifyLineWorks(
      '📋 発注提案の分析が完了しました（' + analyzedAt + '）\n' +
      '提案: ' + realProposals.length + '件・合計' + formatManYen(totalAmount) + '\n' + lines.join('\n') + more +
      excessLine + deadLine + groupLine + refLine + stuckLine + '\n' +
      '発注アプリの「発注提案」タブで確認してください。'
    );
  }

  Logger.log('✅ 発注提案更新完了: ' + realProposals.length + '件（参考 ' + refCount + '件）/ 過剰在庫 '
             + excess.length + '件 / 死蔵在庫 ' + dead.length + '件 / 発注グループ '
             + groupStatus.length + '件（うち発注時期 ' + groupStatus.filter(x => x.due).length + '件）');
  return { success: true, legacySheetsUpdated: p.notificationOnly !== true, count: realProposals.length, refCount: refCount,
           excessCount: excess.length, deadCount: dead.length,
           groupCount: groupStatus.length };
}

// POST(APIキー): 発注×仕入の突合結果を書き込む（Phase G, v1.25.0〜）
// analyze_demand.py が毎日、仕入データ明細表.CSV と発注明細を突き合わせた結果を送る。
// 「入荷実績（自動）」「計上ラグ（自動）」の2シートを全面書き換えする。
//
// リクエスト: {
//   matches: [{orderNo, code, status:'入荷済み'|'打ち切り', orderDate, qty}],
//   postingLags: {仕入先コード: ラグ日数},
//   analyzedAt
// }
//
// ⚠️ matches は「入荷待ちから除外すべき発注明細行」のみを送ること（未入荷の行は送らない）。
//   このシートは getReceivedKeys(true) の除外リストとしてそのまま使われる
function updateReceiptMatches(p) {
  const matches     = p.matches || [];
  const postingLags = p.postingLags || {};
  const analyzedAt  = String(p.analyzedAt || '');

  const ss = getSS();

  // ---- 入荷実績（自動）: 全面書き換え ----
  let sh = ss.getSheetByName(SHEET_RECEIPT_AUTO);
  if (!sh) sh = ss.insertSheet(SHEET_RECEIPT_AUTO);
  sh.clearContents();
  sh.getRange(1, 1, 1, RECEIPT_AUTO_HEADERS.length).setValues([RECEIPT_AUTO_HEADERS]);
  if (matches.length > 0) {
    const rows = matches.map(x => [
      String(x.orderNo   || '').trim(),
      String(x.code      || '').trim(),
      String(x.status    || ''),
      String(x.orderDate || ''),
      parseFloat(x.qty) || 0,
      analyzedAt
    ]);
    sh.getRange(2, 1, rows.length, RECEIPT_AUTO_HEADERS.length).setValues(rows);
  }

  // ---- 計上ラグ（自動）: 全面書き換え ----
  let lagSh = ss.getSheetByName(SHEET_POSTING_LAG);
  if (!lagSh) lagSh = ss.insertSheet(SHEET_POSTING_LAG);
  lagSh.clearContents();
  lagSh.getRange(1, 1, 1, POSTING_LAG_HEADERS.length).setValues([POSTING_LAG_HEADERS]);
  const lagCodes = Object.keys(postingLags);
  if (lagCodes.length > 0) {
    const lagRows = lagCodes.map(code => [
      String(code),
      parseFloat(postingLags[code]) || 0,
      analyzedAt
    ]);
    lagSh.getRange(2, 1, lagRows.length, POSTING_LAG_HEADERS.length).setValues(lagRows);
  }

  Logger.log('✅ 入荷突合結果を更新: 除外対象' + matches.length + '行 / 計上ラグ' + lagCodes.length + '社');
  return { success: true, count: matches.length, lagCount: lagCodes.length };
}

// 在庫KPI履歴シートへの記録（日付が一致する行があれば上書き、無ければ追記）
// kpi: {date,stockValue,monthlyCogs,turnoverDays,excessAmount,excessCount,proposalAmount,proposalCount,holdingCostAnnual,deadAmount,deadCount}
function upsertKpiHistory(kpi) {
  if (!kpi) return;
  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_KPI_HISTORY);
  if (!sh) sh = ss.insertSheet(SHEET_KPI_HISTORY);
  // ヘッダーは毎回上書き（v1.10.0で列追加した際、既存シートのヘッダーが古いまま残るのを防ぐ）
  sh.getRange(1, 1, 1, KPI_HEADERS.length).setValues([KPI_HEADERS]);
  const dateStr = String(kpi.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'));
  const row = [
    dateStr,
    parseFloat(kpi.stockValue)        || 0,
    parseFloat(kpi.monthlyCogs)       || 0,
    parseFloat(kpi.turnoverDays)      || 0,
    parseFloat(kpi.excessAmount)      || 0,
    parseFloat(kpi.excessCount)       || 0,
    parseFloat(kpi.proposalAmount)    || 0,
    parseFloat(kpi.proposalCount)     || 0,
    parseFloat(kpi.holdingCostAnnual) || 0,
    parseFloat(kpi.deadAmount)        || 0,
    parseFloat(kpi.deadCount)         || 0
  ];

  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    const dates = sh.getRange(2, 1, lastRow - 1, 1).getValues().map(r => cellToStr(r[0], 'yyyy-MM-dd'));
    const idx = dates.indexOf(dateStr);
    if (idx !== -1) {
      sh.getRange(idx + 2, 1, 1, KPI_HEADERS.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
}

// POST(APIキー): AI説明の追記（Claude Code から実行）
// リクエスト: { explanations: [{code, text}] }
function updateProposalExplanations(p) {
  const explanations = p.explanations || [];
  if (explanations.length === 0) return { success: true, count: 0 };

  const sh = getSS().getSheetByName(SHEET_PROPOSALS);
  if (!sh || sh.getLastRow() < 2) return { success: false, error: '発注提案シートが空です' };

  const data = sh.getDataRange().getValues();
  const colAi = PROPOSAL_HEADERS.indexOf('AI説明');  // 0-based
  const map = {};
  explanations.forEach(x => { map[String(x.code || '').trim()] = String(x.text || ''); });

  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const code = String(data[i][0]).trim();
    if (map[code] !== undefined) {
      sh.getRange(i + 1, colAi + 1).setValue(map[code]);
      count++;
    }
  }
  return { success: true, count };
}

// GET(セッション): 発注提案の取得（アプリの発注提案タブ用）
// 過剰在庫（確認済みを除いたリスト・確認済みの詳細一覧・分析日時）をまとめて読む。
// getOrderProposals・getStockReportData の両方から呼ばれる共通処理（v1.35.0〜）
function _readExcessData_(ss) {
  let excessAcks = [];
  const ackSh = ss.getSheetByName(SHEET_EXCESS_ACK);
  if (ackSh && ackSh.getLastRow() > 1) {
    excessAcks = ackSh.getDataRange().getValues().slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:    String(r[0]).trim(),
        name:    String(r[1] || ''),
        reason:  String(r[2] || ''),
        ackedBy: String(r[3] || ''),
        ackedAt: cellToStr(r[4], 'yyyy-MM-dd HH:mm')
      }));
  }
  const ackedCodes = new Set(excessAcks.map(x => x.code));

  let excess = [];
  let analyzedAt = '';
  const excSh = ss.getSheetByName(SHEET_EXCESS);
  if (excSh && excSh.getLastRow() > 1) {
    const data = excSh.getDataRange().getValues();
    excess = data.slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:          String(r[0]).trim(),
        name:          String(r[1] || ''),
        supplierCode:  String(r[2] || '').trim(),
        supplierName:  String(r[3] || ''),
        stock:         parseFloat(r[4]) || 0,
        recommended:   parseFloat(r[5]) || 0,
        excessQty:     parseFloat(r[6]) || 0,
        unitCost:      parseFloat(r[7]) || 0,
        excessAmount:  parseFloat(r[8]) || 0,
        monthsOfStock: parseFloat(r[9]) || 0,
        abcRank:       String(r[10] || ''),
        pattern:       String(r[11] || '')
      }))
      .filter(x => !ackedCodes.has(x.code));
    // EXCESS_HEADERS末尾（idx 12）= 分析日時
    analyzedAt = cellToStr(data[1][12], 'yyyy-MM-dd HH:mm');
  }
  return { excess, excessAcks, analyzedAt };
}

// 死蔵在庫（確認済みを除いたリスト・確認済みの詳細一覧・分析日時）をまとめて読む。
// getOrderProposals・getStockReportData の両方から呼ばれる共通処理（v1.35.0〜）
function _readDeadData_(ss) {
  let deadAcks = [];
  const deadAckSh = ss.getSheetByName(SHEET_DEAD_ACK);
  if (deadAckSh && deadAckSh.getLastRow() > 1) {
    deadAcks = deadAckSh.getDataRange().getValues().slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:    String(r[0]).trim(),
        name:    String(r[1] || ''),
        reason:  String(r[2] || ''),
        ackedBy: String(r[3] || ''),
        ackedAt: cellToStr(r[4], 'yyyy-MM-dd HH:mm')
      }));
  }
  const deadAckedCodes = new Set(deadAcks.map(x => x.code));

  let dead = [];
  let analyzedAt = '';
  const deadSh2 = ss.getSheetByName(SHEET_DEAD);
  if (deadSh2 && deadSh2.getLastRow() > 1) {
    const data = deadSh2.getDataRange().getValues();
    dead = data.slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:                 String(r[0]).trim(),
        name:                 String(r[1] || ''),
        supplierCode:         String(r[2] || '').trim(),
        supplierName:         String(r[3] || ''),
        stock:                parseFloat(r[4]) || 0,
        unitCost:             parseFloat(r[5]) || 0,
        deadAmount:           parseFloat(r[6]) || 0,
        lastSaleDate:         cellToStr(r[7], 'yyyy-MM-dd'),
        monthsSinceLastSale:  r[8] === '' ? null : (parseFloat(r[8]) || 0),
        tier:                 String(r[9] || ''),
        reason:               String(r[10] || '')
      }))
      .filter(x => !deadAckedCodes.has(x.code));
    // DEAD_HEADERS末尾（idx 11）= 分析日時
    analyzedAt = cellToStr(data[1][11], 'yyyy-MM-dd HH:mm');
  }
  return { dead, deadAcks, analyzedAt };
}

// stock-report専用の軽量エンドポイント（v1.35.0〜）。過剰在庫・死蔵在庫のみを返す。
// order-appの利用権限を持たないユーザーでも見られるよう、getOrderProposalsとは別に
// 発注提案本体・入荷待ち等には一切触れず、必要なシートだけを読む
function getStockReportData() {
  const ss = getSS();
  const excessData = _readExcessData_(ss);
  const deadData = _readDeadData_(ss);
  // 過剰在庫・死蔵在庫は同じ日次バッチが同時に書き込むため通常は同じ値になる。
  // 念のため片方が空でも読めるようフォールバックする
  const analyzedAt = excessData.analyzedAt || deadData.analyzedAt;
  return { success: true, dead: deadData.dead, excess: excessData.excess, analyzedAt };
}

function getOrderProposals() {
  const ss = getSS();
  const sh = ss.getSheetByName(SHEET_PROPOSALS);
  let proposals = [];
  let analyzedAt = '';
  if (sh && sh.getLastRow() > 1) {
    const data = sh.getDataRange().getValues();
    proposals = data.slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:         String(r[0]).trim(),
        name:         String(r[1] || ''),
        supplierCode: String(r[2] || '').trim(),
        supplierName: String(r[3] || ''),
        pattern:      String(r[4] || ''),
        stock:        parseFloat(r[5])  || 0,
        onOrder:      parseFloat(r[6])  || 0,
        recommended:  parseFloat(r[7])  || 0,
        proposedQty:  parseFloat(r[8])  || 0,
        lot:          parseFloat(r[9])  || 1,
        meanMonthly:  parseFloat(r[10]) || 0,
        p95Order:     parseFloat(r[11]) || 0,
        maxOrder:     parseFloat(r[12]) || 0,
        note:         String(r[13] || ''),
        aiNote:       String(r[14] || ''),
        unitCost:     parseFloat(r[16]) || 0,
        amount:       parseFloat(r[17]) || 0,
        abcRank:      String(r[18] || ''),
        // 区分列（v1.26.0〜）。列が無い旧データは空文字→false＝通常の提案として扱う
        refOnly:      String(r[19] || '').trim() === '参考',
        // まとめ発注グループ（v1.27.0〜）。列が無い旧データは空文字＝グループ外の通常商品
        groupId:      String(r[20] || '').trim(),
        allocTier:    String(r[21] || '').trim(),
        // 直近90日実需要（v1.31.0〜）。列が無い旧データは0（アプリの「要対応」判定で使う）
        recentDemandMonthly: parseFloat(r[22]) || 0,
        // 得意先集中度（v1.36.0〜・対策3）。列が無い旧データは0＝バッジを出さない
        custCount: parseFloat(r[23]) || 0,
        top1Share: parseFloat(r[24]) || 0,
        top1Cust:  String(r[25] || '')
      }));
    analyzedAt = cellToStr(data[1][15], 'yyyy-MM-dd HH:mm');
  }

  // 提案滞留（Phase M, v1.31.0）: 「いつから不足しているか」を各提案行にマージする。
  // 発注提案シートには持たせず別シートで追跡しているため、ここで突き合わせる
  const stuckByCode = {};
  const stuckSh = ss.getSheetByName(SHEET_PROP_STUCK);
  if (stuckSh && stuckSh.getLastRow() > 1) {
    const todayIso = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    stuckSh.getDataRange().getValues().slice(1).forEach(r => {
      const code = String(r[0] || '').trim();
      const shortSince = String(r[2] || '');
      if (!code || !shortSince) return;
      stuckByCode[code] = {
        shortSince: shortSince,
        stuckDays: Math.max(0, daysBetweenIso_(shortSince, todayIso)),
      };
    });
  }
  proposals.forEach(x => {
    const s = stuckByCode[x.code];
    x.shortSince = s ? s.shortSince : '';
    x.stuckDays  = s ? s.stuckDays  : 0;
  });

  // 除外リスト（除外管理UIでの表示・解除用）
  let exclusions = [];
  const exSh = ss.getSheetByName(SHEET_PROPOSAL_EXCL);
  if (exSh && exSh.getLastRow() > 1) {
    exclusions = exSh.getDataRange().getValues().slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:   String(r[0]).trim(),
        name:   String(r[1] || ''),
        reason: String(r[2] || ''),
        addedBy: String(r[3] || ''),
        addedAt: cellToStr(r[4], 'yyyy-MM-dd HH:mm')
      }));
  }

  // 終売商品リスト（終売管理UIでの表示・解除用。除外リストとは別枠）
  let eol = [];
  const eolSh2 = ss.getSheetByName(SHEET_EOL);
  if (eolSh2 && eolSh2.getLastRow() > 1) {
    eol = eolSh2.getDataRange().getValues().slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:   String(r[0]).trim(),
        name:   String(r[1] || ''),
        reason: String(r[2] || ''),
        addedBy: String(r[3] || ''),
        addedAt: cellToStr(r[4], 'yyyy-MM-dd HH:mm')
      }));
  }

  // 過剰在庫リスト・確認済み一覧（v1.35.0〜 _readExcessData_ に共通化。getStockReportDataと共用）
  const excessData = _readExcessData_(ss);
  const excessAcks = excessData.excessAcks;
  const excess = excessData.excess;

  // 経営KPI（直近2回分＝今週・先週）
  let kpi = null;
  const kpiSh = ss.getSheetByName(SHEET_KPI_HISTORY);
  if (kpiSh && kpiSh.getLastRow() > 1) {
    const kpiLastRow = kpiSh.getLastRow();
    const n = Math.min(2, kpiLastRow - 1);
    const kpiData = kpiSh.getRange(kpiLastRow - n + 1, 1, n, KPI_HEADERS.length).getValues();
    const kpiRows = kpiData.map(r => ({
      date:              cellToStr(r[0], 'yyyy-MM-dd'),
      stockValue:        parseFloat(r[1]) || 0,
      monthlyCogs:       parseFloat(r[2]) || 0,
      turnoverDays:      parseFloat(r[3]) || 0,
      excessAmount:      parseFloat(r[4]) || 0,
      excessCount:       parseFloat(r[5]) || 0,
      proposalAmount:    parseFloat(r[6]) || 0,
      proposalCount:     parseFloat(r[7]) || 0,
      holdingCostAnnual: parseFloat(r[8]) || 0,
      deadAmount:        parseFloat(r[9]) || 0,
      deadCount:         parseFloat(r[10]) || 0
    }));
    kpi = { current: kpiRows[kpiRows.length - 1], previous: kpiRows.length > 1 ? kpiRows[0] : null };
  }

  // 死蔵在庫リスト・確認済み一覧（v1.35.0〜 _readDeadData_ に共通化。getStockReportDataと共用）
  const deadData = _readDeadData_(ss);
  const deadAcks = deadData.deadAcks;
  const dead = deadData.dead;

  // 手動ロット設定リスト（ロット管理UIでの表示・解除用）
  let lotOverrides = [];
  const lotSh2 = ss.getSheetByName(SHEET_LOT_OVERRIDE);
  if (lotSh2 && lotSh2.getLastRow() > 1) {
    lotOverrides = lotSh2.getDataRange().getValues().slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        code:    String(r[0]).trim(),
        name:    String(r[1] || ''),
        lot:     parseInt(r[2], 10) || 0,
        addedBy: String(r[3] || ''),
        addedAt: cellToStr(r[4], 'yyyy-MM-dd HH:mm')
      }));
  }

  // まとめ発注グループの状況（Phase J, v1.27.0〜。analyze_demand.py が毎回全面書き換え）
  let groupStatus = [];
  const gsSh2 = ss.getSheetByName(SHEET_GROUP_STATUS);
  if (gsSh2 && gsSh2.getLastRow() > 1) {
    groupStatus = gsSh2.getDataRange().getValues().slice(1)
      .filter(r => String(r[0]).trim() !== '')
      .map(r => ({
        groupId:      String(r[0]).trim(),
        groupName:    String(r[1] || ''),
        supplierCode: String(r[2] || '').trim(),
        supplierName: String(r[3] || ''),
        groupUnit:    parseFloat(r[4])  || 0,
        itemUnit:     parseFloat(r[5])  || 6,
        itemCount:    parseFloat(r[6])  || 0,
        meanMonthly:  parseFloat(r[7])  || 0,
        stock:        parseFloat(r[8])  || 0,
        onOrder:      parseFloat(r[9])  || 0,
        recommended:  parseFloat(r[10]) || 0,
        shortage:     parseFloat(r[11]) || 0,
        threshold:    parseFloat(r[12]) || 0,
        due:          String(r[13] || '').trim().toUpperCase() === 'TRUE',
        proposedQty:  parseFloat(r[14]) || 0,
        lots:         parseFloat(r[15]) || 0,
        coverDays:    parseFloat(r[16]) || 0,
        daysUntilDue: r[17] === '' ? null : (parseFloat(r[17]) || 0),
        // 列が無い旧データ（v1.37.0より前の分析結果）は本単位として扱う
        unitLabel:      String(r[19] || '').trim() || '本',
        proposedPieces: parseFloat(r[20]) || 0
      }));
  }

  // グループ設定（アプリ側の再配分に必要なパラメータ。シート未作成なら既定値で自動作成される）
  const orderGroups = readOrderGroups_();

  // 入荷待ちリスト（Phase F, v1.24.0〜）。GAS内でリアルタイム集計するため常に最新
  const pendingOrders = buildPendingOrders();

  return { success: true, proposals, analyzedAt, exclusions, eol, excess, excessAcks, dead, deadAcks,
           pendingOrders, kpi, lotOverrides, groupStatus, orderGroups };
}

// §13-3 影運用の比較用（APIキー・読み取り専用・v1.40.0）。画面が getOrderProposals で読むのと同じ組み立てのうち、
// 比較に使う部分だけを返す（tools/compare_db_vs_gas.py が DB の get_compare_snapshot と突き合わせる）。書き込みはしない
function getProposalsForCompare_() {
  const r = getOrderProposals();
  return { success: true, analyzedAt: r.analyzedAt, proposals: r.proposals, groupStatus: r.groupStatus,
           kpi: r.kpi, pendingOrders: r.pendingOrders,
           counts: { excess: (r.excess || []).length, dead: (r.dead || []).length } };
}

// POST(セッション): 過剰在庫の確認済み登録/解除
// リクエスト: { action:'saveExcessAck', mode:'add'|'delete', code, name, reason }
function saveExcessAck(p, user_id) {
  const lock = LockService.getScriptLock(); // §8 G6: 今までロックなしだったため新規に取る
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
  if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
  const mode   = p.mode || '';
  const code   = String(p.code   || '').trim();
  const name   = String(p.name   || '').trim();
  const reason = String(p.reason || '').trim();
  if (!code) return { success: false, error: '商品コードが未指定です' };

  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_EXCESS_ACK);
  if (!sh) {
    sh = ss.insertSheet(SHEET_EXCESS_ACK);
    sh.appendRow(['商品コード','商品名','理由','確認者','確認日時']);
  }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');

  if (mode === 'add') {
    const data = sh.getDataRange().getValues();
    const exists = data.slice(1).some(r => String(r[0]).trim() === code);
    // 通信エラーによる再送で「既に確認済み」に来ることがある。冪等に成功扱いにする
    if (exists) return { success: true, alreadyExists: true };
    sh.appendRow([code, name, reason, user_id, now]);
    return { success: true };
  } else if (mode === 'delete') {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.deleteRow(i + 1);
        return { success: true };
      }
    }
    // 通信エラーによる再送で「既に解除済み」に来ることがある。冪等に成功扱いにする
    return { success: true, notFound: true };
  }
  return { success: false, error: '不明なmode: ' + mode };
  } finally {
    lock.releaseLock();
  }
}

// POST(セッション): 死蔵在庫の確認済み登録/解除（Phase E, v1.10.0〜）
// リクエスト: { action:'saveDeadAck', mode:'add'|'delete', code, name, reason }
function saveDeadAck(p, user_id) {
  const lock = LockService.getScriptLock(); // §8 G6: 今までロックなしだったため新規に取る
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
  if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
  const mode   = p.mode || '';
  const code   = String(p.code   || '').trim();
  const name   = String(p.name   || '').trim();
  const reason = String(p.reason || '').trim();
  if (!code) return { success: false, error: '商品コードが未指定です' };

  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_DEAD_ACK);
  if (!sh) {
    sh = ss.insertSheet(SHEET_DEAD_ACK);
    sh.appendRow(['商品コード','商品名','理由','確認者','確認日時']);
  }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');

  if (mode === 'add') {
    const data = sh.getDataRange().getValues();
    const exists = data.slice(1).some(r => String(r[0]).trim() === code);
    // 通信エラーによる再送で「既に確認済み」に来ることがある。冪等に成功扱いにする
    if (exists) return { success: true, alreadyExists: true };
    sh.appendRow([code, name, reason, user_id, now]);
    return { success: true };
  } else if (mode === 'delete') {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.deleteRow(i + 1);
        return { success: true };
      }
    }
    // 通信エラーによる再送で「既に解除済み」に来ることがある。冪等に成功扱いにする
    return { success: true, notFound: true };
  }
  return { success: false, error: '不明なmode: ' + mode };
  } finally {
    lock.releaseLock();
  }
}

// POST(セッション): 入荷済みの手動登録/解除（Phase F, v1.24.0〜）
// キーは 発注No + 商品コード（同じ商品を複数回発注していることがあるため商品コード単体では特定できない）
// 登録すると getReorderConfig の recentOrders / buildPendingOrders の両方から除外される
// リクエスト: { action:'saveReceived', mode:'add'|'delete', orderNo, code, name, qty }
function saveReceived(p, user_id) {
  const lock = LockService.getScriptLock(); // §8 G6: 今までロックなしだったため新規に取る
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
  if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
  const mode    = p.mode    || '';
  const orderNo = String(p.orderNo || '').trim();
  const code    = String(p.code    || '').trim();
  const name    = String(p.name    || '').trim();
  const qty     = parseFloat(p.qty) || 0;
  if (!orderNo || !code) return { success: false, error: '発注No・商品コードが未指定です' };

  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_RECEIVED);
  if (!sh) {
    sh = ss.insertSheet(SHEET_RECEIVED);
    sh.appendRow(RECEIVED_HEADERS);
  }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');

  if (mode === 'add') {
    const data = sh.getDataRange().getValues();
    const exists = data.slice(1).some(r => String(r[0]).trim() === orderNo && String(r[1]).trim() === code);
    // 通信エラーによる再送で「既に入荷済み」に来ることがある。冪等に成功扱いにする
    if (exists) return { success: true, alreadyExists: true };
    sh.appendRow([orderNo, code, name, qty, user_id, now]);
    return { success: true };
  } else if (mode === 'delete') {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderNo && String(data[i][1]).trim() === code) {
        sh.deleteRow(i + 1);
        return { success: true };
      }
    }
    // 通信エラーによる再送で「既に解除済み」に来ることがある。冪等に成功扱いにする
    return { success: true, notFound: true };
  }
  return { success: false, error: '不明なmode: ' + mode };
  } finally {
    lock.releaseLock();
  }
}

// POST(セッション): 提案除外の登録/解除
// リクエスト: { action:'saveProposalExclusion', mode:'add'|'delete', code, name, reason }
function saveProposalExclusion(p, user_id) {
  const lock = LockService.getScriptLock(); // §8 G6: 今までロックなしだったため新規に取る
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
  if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
  const mode   = p.mode || '';
  const code   = String(p.code   || '').trim();
  const name   = String(p.name   || '').trim();
  const reason = String(p.reason || '').trim();
  if (!code) return { success: false, error: '商品コードが未指定です' };

  // 新規登録だけを軽量に検証する。マスター全件読込・追加通信は行わない。
  // 過去に保存された不正コードも解除できるよう、deleteには形式制限を掛けない。
  if (mode === 'add' && !/^[A-Za-z0-9][A-Za-z0-9_.-]{0,63}$/.test(code)) {
    return { success: false, error: '商品コードの形式が不正です（英数字で始まる64文字以内の英数字・ハイフン・アンダースコア・ピリオド）' };
  }

  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_PROPOSAL_EXCL);
  if (!sh) {
    sh = ss.insertSheet(SHEET_PROPOSAL_EXCL);
    sh.appendRow(['商品コード','商品名','理由','登録者','登録日時']);
  }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');

  if (mode === 'add') {
    const data = sh.getDataRange().getValues();
    const exists = data.slice(1).some(r => String(r[0]).trim() === code);
    // 通信エラーによる再送で「既に除外登録済み」に来ることがある。冪等に成功扱いにする
    if (exists) return { success: true, alreadyExists: true };
    sh.appendRow([code, name, reason, user_id, now]);
    // 現在の提案シートからも即時削除（次回分析を待たずに消す）
    const prSh = ss.getSheetByName(SHEET_PROPOSALS);
    if (prSh && prSh.getLastRow() > 1) {
      const prData = prSh.getDataRange().getValues();
      for (let i = prData.length - 1; i >= 1; i--) {
        if (String(prData[i][0]).trim() === code) prSh.deleteRow(i + 1);
      }
    }
    return { success: true };
  } else if (mode === 'delete') {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.deleteRow(i + 1);
        return { success: true };
      }
    }
    // 通信エラーによる再送で「既に解除済み」に来ることがある。冪等に成功扱いにする
    return { success: true, notFound: true };
  }
  return { success: false, error: '不明なmode: ' + mode };
  } finally {
    lock.releaseLock();
  }
}

// POST(セッション): 終売フラグの登録/解除（在庫はあるが再発注できない商品用。除外設定とは別枠）
// リクエスト: { action:'saveEolFlag', mode:'add'|'delete', code, name, reason }
function saveEolFlag(p, user_id) {
  const lock = LockService.getScriptLock(); // §8 G6: 今までロックなしだったため新規に取る
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
  if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
  const mode   = p.mode   || '';
  const code   = String(p.code   || '').trim();
  const name   = String(p.name   || '').trim();
  const reason = String(p.reason || '').trim();
  if (!code) return { success: false, error: '商品コードが未指定です' };

  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_EOL);
  if (!sh) {
    sh = ss.insertSheet(SHEET_EOL);
    sh.appendRow(['商品コード','商品名','理由','登録者','登録日時']);
  }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');

  if (mode === 'add') {
    const data = sh.getDataRange().getValues();
    const exists = data.slice(1).some(r => String(r[0]).trim() === code);
    // 通信エラーによる再送で「既に終売登録済み」に来ることがある。冪等に成功扱いにする
    if (exists) return { success: true, alreadyExists: true };
    sh.appendRow([code, name, reason, user_id, now]);
    // 現在の提案シートからも即時削除（次回分析を待たずに消す）
    const prSh = ss.getSheetByName(SHEET_PROPOSALS);
    if (prSh && prSh.getLastRow() > 1) {
      const prData = prSh.getDataRange().getValues();
      for (let i = prData.length - 1; i >= 1; i--) {
        if (String(prData[i][0]).trim() === code) prSh.deleteRow(i + 1);
      }
    }
    return { success: true };
  } else if (mode === 'delete') {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.deleteRow(i + 1);
        return { success: true };
      }
    }
    // 通信エラーによる再送で「既に解除済み」に来ることがある。冪等に成功扱いにする
    return { success: true, notFound: true };
  }
  return { success: false, error: '不明なmode: ' + mode };
  } finally {
    lock.releaseLock();
  }
}

// POST(セッション): 手動の最低発注数の登録/解除
// 過去発注実績からの自動推定（GCD）より優先して使う。既存設定があれば上書き（upsert）
// 登録時は「発注提案」シートの該当行があれば提案数量も即時再計算する
// （次回のanalyze_demand.py実行を待たずに画面へ反映するため。実行後は分析結果で上書きされる）
// リクエスト: { action:'saveLotOverride', mode:'add'|'delete', code, name, lot }
function saveLotOverride(p, user_id) {
  const lock = LockService.getScriptLock(); // §8 G6: 今までロックなしだったため新規に取る
  try { lock.waitLock(10000); }
  catch(e) { return { success: false, error: 'LOCK_BUSY', message: '現在別の保存処理が実行中です' }; }
  try {
  if (!isLegacyWriterOpen_()) return legacyWriterClosedResponse_();
  const mode = p.mode || '';
  const code = String(p.code || '').trim();
  const name = String(p.name || '').trim();
  if (!code) return { success: false, error: '商品コードが未指定です' };

  const ss = getSS();
  let sh = ss.getSheetByName(SHEET_LOT_OVERRIDE);
  if (!sh) {
    sh = ss.insertSheet(SHEET_LOT_OVERRIDE);
    sh.appendRow(['商品コード','商品名','最低発注数','登録者','登録日時']);
  }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');

  if (mode === 'add') {
    const lot = parseInt(p.lot, 10);
    if (!(lot > 0)) return { success: false, error: '最低発注数は1以上の整数で指定してください' };
    const data = sh.getDataRange().getValues();
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.getRange(i + 1, 1, 1, 5).setValues([[code, name, lot, user_id, now]]);
        found = true;
        break;
      }
    }
    if (!found) sh.appendRow([code, name, lot, user_id, now]);
    applyLotToProposal_(ss, code, lot);
    return { success: true };
  } else if (mode === 'delete') {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === code) {
        sh.deleteRow(i + 1);
        return { success: true };
      }
    }
    // 通信エラーによる再送で「既に解除済み」に来ることがある。冪等に成功扱いにする
    return { success: true, notFound: true };
  }
  return { success: false, error: '不明なmode: ' + mode };
  } finally {
    lock.releaseLock();
  }
}

// ヘルパー: 「発注提案」シートに該当商品の行があれば、最低発注数と提案数量・提案金額を
// その場で再計算して書き込む（次回のanalyze_demand.py実行を待たずに画面へ反映するため）
//
// ⚠️ まとめ発注グループ（Phase J）に属する商品はここで再計算してはいけない。
//   提案数量は「系列合計を発注単位ぴったりにする配分結果」なので、1商品だけを
//   個別の不足数から再計算すると系列合計が発注単位からズレる。最低発注数の列だけ更新する
function applyLotToProposal_(ss, code, lot) {
  const prSh = ss.getSheetByName(SHEET_PROPOSALS);
  if (!prSh || prSh.getLastRow() <= 1) return;
  const data = prSh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() !== code) continue;
    if (String(data[i][20] || '').trim() !== '') {   // U列=グループID
      prSh.getRange(i + 1, 10, 1, 1).setValue(lot);  // J列=最低発注数のみ更新
      return;
    }
    const stock       = parseFloat(data[i][5])  || 0;
    const onOrder     = parseFloat(data[i][6])  || 0;
    const recommended = parseFloat(data[i][7])  || 0;
    const unitCost     = parseFloat(data[i][16]) || 0;
    const shortage     = recommended - (stock + onOrder);
    const proposedQty  = shortage > 0 ? Math.ceil(shortage / lot) * lot : 0;
    prSh.getRange(i + 1, 9, 1, 2).setValues([[proposedQty, lot]]);   // I列=提案数量 J列=最低発注数
    prSh.getRange(i + 1, 18, 1, 1).setValue(Math.round(unitCost * proposedQty)); // R列=提案金額
    return;
  }
}

// ヘルパー: LINE WORKS Incoming Webhook 通知（失敗しても本処理は継続）
// ペイロードは {body:{text}} 形式が正（LINE WORKS Incoming Webhook仕様）
// 戻り値: { sent, hasWebhook, httpStatus, responseBody } — testNotify のデバッグにも使う
function notifyLineWorks(text) {
  const result = { sent: false, hasWebhook: false, httpStatus: null, responseBody: '' };
  try {
    const webhook = _PROPS.getProperty('LINEWORKS_WEBHOOK');
    if (!webhook) return result;
    result.hasWebhook = true;
    const res = UrlFetchApp.fetch(webhook.trim(), {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ body: { text: text } }),
      muteHttpExceptions: true
    });
    result.httpStatus = res.getResponseCode();
    result.responseBody = String(res.getContentText() || '').slice(0, 300);
    result.sent = result.httpStatus >= 200 && result.httpStatus < 300;
    if (!result.sent) Logger.log('LINE WORKS通知 HTTPエラー: ' + result.httpStatus + ' ' + result.responseBody);
  } catch(e) {
    Logger.log('LINE WORKS通知エラー（無視）: ' + e);
    result.responseBody = String(e).slice(0, 300);
  }
  return result;
}

// POST(APIキー): LINE WORKS通知の疎通テスト（デバッグ用）
// レスポンスに webhook の設定有無・HTTPステータス・応答本文を返す
function testNotify() {
  const r = notifyLineWorks('🔔 発注アプリからのテスト通知です（testNotify）');
  return { success: true, ...r };
}

// ============================================================
// 初期設定関数（GASエディタから【1回だけ】手動実行）
// ============================================================
function initializeSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  function ensureSheet(name, headers) {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); Logger.log('シートを作成しました: ' + name); }
    if (sh.getLastRow() === 0) { sh.appendRow(headers); Logger.log('ヘッダーを設定しました: ' + name); }
    return sh;
  }

  ensureSheet(SHEET_HISTORY,  ['発注No','発注日','発注先コード','発注先名','FAX番号','担当者','品目数','出力方法','登録日時','user_id','requestId','requestHash','revisionBaseOrderNo','saveState']);
  ensureSheet(SHEET_ITEMS,    ['発注No','JANコード','Beaufieldコード','商品名','数量','単位','備考','手書きフラグ','登録日時']);
  ensureSheet(SHEET_REORDER,  ['商品コード','適正在庫','更新日時']);
  ensureSheet(SHEET_RECEIPT_AUTO, RECEIPT_AUTO_HEADERS);
  ensureSheet(SHEET_POSTING_LAG,  POSTING_LAG_HEADERS);

  // 仕入先の初期データは非公開の管理手順で登録する。
  ensureSheet(SHEET_SUPPLIERS, ['コード','名称','FAX','更新日時','発注方法']);

  Logger.log('✅ 初期設定完了 (Version: ' + VERSION + ')');
}

// ============================================================
// メーカー発注書テンプレート配信（Drive経由・認証付き）
// ============================================================
// 用途: ブラウザがGitHub Pages経由で公開PDFをfetchするのを廃止し、
//      Driveに保管したテンプレートをセッション認証経由で配信する。
//
// 前提:
//   - Driveに「Beaufield発注書テンプレート」フォルダを作成し、
//     スクリプトプロパティ ORDER_TEMPLATE_FOLDER_ID にIDを設定
//   - フォルダ内に ORDER_TEMPLATES で定義した名前の PDF をアップロード
//   - GASの実行ユーザー設定が「自分」になっていれば、利用者側のGoogle権限は不要
//
// レスポンス:
//   { success: true, filename, mimeType: 'application/pdf', data: <base64> }
//   または { success: false, error }
// ============================================================
function getOrderTemplate(makerKey) {
  const fileName = ORDER_TEMPLATES[makerKey];
  if (!fileName) {
    return { success: false, error: '不明なメーカーキー: ' + makerKey };
  }

  let folderId = _PROPS.getProperty('ORDER_TEMPLATE_FOLDER_ID');
  if (!folderId) {
    return { success: false, error: 'ORDER_TEMPLATE_FOLDER_ID 未設定（GASスクリプトプロパティ）' };
  }
  // URLが設定されていた場合もIDを正しく抽出
  const m = folderId.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (m) folderId = m[1];

  try {
    const folder = DriveApp.getFolderById(folderId);
    const files  = folder.getFilesByName(fileName);

    if (!files.hasNext()) {
      return { success: false, error: 'テンプレートPDFが見つかりません: ' + fileName };
    }

    const file   = files.next();
    const blob   = file.getBlob();
    const base64 = Utilities.base64Encode(blob.getBytes());

    return {
      success: true,
      filename: fileName,
      mimeType: 'application/pdf',
      data: base64
    };
  } catch(err) {
    Logger.log('getOrderTemplate error: ' + err);
    return { success: false, error: 'INTERNAL_ERROR' };
  }
}

// 共通GASへ追加する予約専用処理。フラグ未設定はすべて停止として扱う。
function ykEnabled_(key) { return _PROPS.getProperty(key) === 'true'; }
function ykRole_(raw) {
  const role = String(raw || '').trim().toLowerCase();
  return role === 'staff' ? 'user' : (role === 'user' || role === 'admin' ? role : 'none');
}
function ykFreshAuth_(token) {
  // 既存5分キャッシュを通さず、期限切れ行の削除等の副作用も起こさない。
  if (!token) return { valid: false };
  try {
    const ss = SpreadsheetApp.openById(AUTH_SHEET_ID);
    const sheets = ['sessions', 'users', 'user_app_roles'].map(n => ss.getSheetByName(n));
    if (sheets.some(s => !s)) return { valid: false, transient: true };
    const rows = sheets.map(s => s.getDataRange().getValues().slice(1));
    const sessions = rows[0].filter(r => String(r[0]) === token);
    if (sessions.length !== 1) return { valid: false };
    const uid = String(sessions[0][1]), expiresAt = Number(sessions[0][2]);
    if (!Number.isFinite(expiresAt) || expiresAt <= Date.now()) return { valid: false };
    const users = rows[1].filter(r => String(r[0]) === uid);
    const roles = rows[2].filter(r => String(r[0]) === uid && String(r[1]) === 'yoyaku-kanri');
    if (users.length !== 1 || roles.length !== 1 || !(users[0][3] === true || users[0][3] === 'TRUE')) return { valid: false };
    const role = ykRole_(roles[0][2]);
    if (role === 'none') return { valid: false };
    return { valid: true, user_id: uid, name: String(users[0][1] || uid), role: role, expiresAt: expiresAt };
  } catch(e) { return { valid: false, transient: true }; }
}
function ykCallRpc_(name, args) {
  assertTestEnv_();
  const expected = _PROPS.getProperty('ENV') === 'test' ? 'https://qxzdypqbqduwuwmwnbgk.supabase.co' : 'https://jlebreiqpqzfsjsunyfw.supabase.co';
  if (DB_URL !== expected) throw new Error('YOYAKU_PROJECT_MISMATCH');
  if (!ykEnabled_('YOYAKU_DB_ENABLED')) throw new Error('YOYAKU_DISABLED');
  const response = UrlFetchApp.fetch(DB_URL + '/rest/v1/rpc/' + name, {
    method: 'post', contentType: 'application/json',
    headers: { apikey: DB_SECRET_KEY, 'Content-Profile': 'yoyaku_api', 'Accept-Profile': 'yoyaku_api' },
    payload: JSON.stringify(args || {}), muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) throw new Error('YOYAKU_DB_HTTP_' + response.getResponseCode());
  const r = JSON.parse(response.getContentText());
  if (!r || r.success !== true) throw new Error('YOYAKU_DB_REJECTED');
  return r;
}
function ykSyncDirectory_() {
  const sourceVersion = Date.now(); // 取得開始順。ネットワークの到着順ではない。
  const ss = SpreadsheetApp.openById(AUTH_SHEET_ID);
  const us = ss.getSheetByName('users'), rs = ss.getSheetByName('user_app_roles');
  if (!us || !rs) throw new Error('YOYAKU_AUTH_SHEETS_MISSING');
  const roles = {}, seen = {};
  rs.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[1]) !== 'yoyaku-kanri') return;
    const id = String(r[0]);
    if (Object.prototype.hasOwnProperty.call(roles, id)) throw new Error('YOYAKU_DUPLICATE_ROLE');
    roles[id] = ykRole_(r[2]);
  });
  const users = us.getDataRange().getValues().slice(1).filter(r => String(r[0] || '') !== '').map(r => {
    const id = String(r[0]);
    if (seen[id]) throw new Error('YOYAKU_DUPLICATE_USER');
    seen[id] = true;
    return { user_id: id, name: String(r[1] || id), short_name: String(r[7] || r[1] || id),
             active: r[3] === true || r[3] === 'TRUE', yoyaku_role: roles[id] || 'none' };
  });
  if (!users.length) throw new Error('YOYAKU_EMPTY_DIRECTORY');
  return ykCallRpc_('yk_sync_directory', { p_users: users, p_generation: Utilities.getUuid(), p_source_version: sourceVersion });
}
function ykSendOneNotification_() {
  if (!ykEnabled_('YOYAKU_NOTIFICATIONS_ENABLED')) return;
  const test = _PROPS.getProperty('ENV') === 'test';
  const mode = _PROPS.getProperty('YOYAKU_NOTIFICATION_MODE');
  const webhook = _PROPS.getProperty('YOYAKU_LINEWORKS_WEBHOOK');
  if (test && (mode !== 'stub' || webhook)) throw new Error('YOYAKU_TEST_NOTIFICATION_GUARD');
  if (!test && (mode !== 'live' || !webhook)) throw new Error('YOYAKU_NOTIFICATION_CONFIG');
  const claimed = ykCallRpc_('yk_claim_notification', { p_claim_id: Utilities.getUuid() });
  if (!claimed.event) return;
  const event = claimed.event;
  let state = 'UNKNOWN', code = 'RESPONSE_UNKNOWN';
  if (test) { state = 'SENT'; code = 'TEST_STUB'; }
  else {
    try {
      const res = UrlFetchApp.fetch(webhook, { method: 'post', contentType: 'application/json', payload: JSON.stringify({ body: { text: event.body } }), muteHttpExceptions: true });
      const status = res.getResponseCode();
      state = status >= 200 && status < 300 ? 'SENT' : 'UNKNOWN';
      code = 'HTTP_' + status;
    } catch(e) { /* 送信済みか判定できないので自動再送しない。 */ }
  }
  // 確定の返事が消えても再送しない。期限切れclaimはDBがUNKNOWNへ移す。
  ykCallRpc_('yk_finish_notification', { p_event_id: event.event_id, p_claim_id: event.claim_id, p_state: state, p_result_code: code });
}
function ykMaintenance_() {
  if (!ykEnabled_('YOYAKU_DB_ENABLED')) return;
  try { ykSyncDirectory_(); } catch(e) { Logger.log('予約ディレクトリ同期失敗'); }
  try { ykSendOneNotification_(); } catch(e) { Logger.log('予約通知処理失敗'); }
}
function ykSha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8).map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}
function ykBackup_() {
  if (!ykEnabled_('YOYAKU_DB_ENABLED') || !ykEnabled_('YOYAKU_BACKUP_ENABLED')) return;
  const now = Date.now(), last = Number(_PROPS.getProperty('YOYAKU_BACKUP_LAST_OK') || 0);
  if (now - last < 14 * 60 * 1000) return;
  const folderId = _PROPS.getProperty('YOYAKU_BACKUP_FOLDER_ID');
  if (!folderId) throw new Error('YOYAKU_BACKUP_FOLDER_REQUIRED');
  // 初期設定時には個別共有も事前照合する。この検査だけで非公開を断定しない。
  const folder = DriveApp.getFolderById(folderId);
  if (folder.getSharingAccess() !== DriveApp.Access.PRIVATE) throw new Error('YOYAKU_BACKUP_FOLDER_NOT_PRIVATE');
  const snapshot = ykCallRpc_('yk_export_snapshot', {});
  if (ykSha256_(snapshot.canonical_text) !== snapshot.sha256) throw new Error('YOYAKU_EXPORT_DIGEST');
  const state = JSON.parse(snapshot.canonical_text).app_state, id = Utilities.getUuid();
  const envelope = JSON.stringify({ format_version: 1, sha256: snapshot.sha256, canonical_text: snapshot.canonical_text });
  const name = 'yoyaku_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss') + '_' + id + '.json.gz';
  const file = folder.createFile(Utilities.gzip(Utilities.newBlob(envelope, 'application/json', name.replace(/\.gz$/, '')), name));
  const reread = JSON.parse(Utilities.ungzip(file.getBlob()).getDataAsString('UTF-8'));
  if (reread.sha256 !== snapshot.sha256 || ykSha256_(reread.canonical_text) !== snapshot.sha256) throw new Error('YOYAKU_BACKUP_READBACK');
  ykCallRpc_('yk_record_backup', { p_backup_id: id, p_seq: state.commit_seq, p_epoch: state.writer_epoch, p_digest: snapshot.sha256, p_destination: file.getId(), p_state: 'VERIFIED' });
  _PROPS.setProperty('YOYAKU_BACKUP_LAST_OK', String(now));
  // 保存期間による削除は初期実装では行わない。運用実測後の別承認とする。
}

// 所有者のGASエディタから実行する。Web APIのactionへは追加しない。
// 定期処理が隠した例外をここでは伝播させ、未保存を成功扱いしない。
function runYoyakuBackup() {
  if (!ykEnabled_('YOYAKU_DB_ENABLED') || !ykEnabled_('YOYAKU_BACKUP_ENABLED')) throw new Error('YOYAKU_BACKUP_DISABLED');
  ykBackup_();
  const last = Number(_PROPS.getProperty('YOYAKU_BACKUP_LAST_OK') || 0);
  if (!last) throw new Error('YOYAKU_BACKUP_NOT_CREATED');
  Logger.log('予約バックアップ確認: ' + new Date(last).toISOString());
}

// Googleが生成する正式な承認URLを所有者の実行ログで確認する。
// 複数Googleアカウント時のエディタ承認ページの不具合に備える。
function getYoyakuBackupAuthorization() {
  const info = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL, ['https://www.googleapis.com/auth/drive']);
  if (info.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED) Logger.log(info.getAuthorizationUrl());
  else Logger.log('予約バックアップのDrive権限は付与済みです。');
}
