// BCARTマスター管理ツール - バックエンド
//
// [スクリプトプロパティに設定が必要]
//   BCART_TOKEN         : BCARTアクセストークン
//   GEMINI_API_KEY      : Google Gemini APIキー
//   LINEWORKS_WEBHOOK   : LINE WORKS Webhook URL（任意）
//   CSV_FOLDER_ID       : 商品.CSV保管Driveフォルダ ID
//   AUTH_GAS_URL        : portal GAS WebApp URL（セッション検証用）
//   PRICE_AUDIT_FOLDER_ID : 特価もれ検出の集計CSV(price_audit_seed.csv/price_audit_activity.csv)保管Driveフォルダ ID

const VERSION = 'v2.41.0';

// ===================== 設定 =====================
const BCART_BASE_URL = 'https://api.bcart.jp/api/v1';
const CSV_FILENAME = '商品.CSV';
const GEMINI_MODEL = 'gemini-2.5-flash-lite';
const PRICE_AUDIT_SEED = 'price_audit_seed.csv';
const PRICE_AUDIT_ACTIVITY = 'price_audit_activity.csv';
const PRICE_AUDIT_STALE_HOURS = 48; // これより古い集計CSVは警告表示

// スクリプトプロパティから機密値を取得（コード直書き禁止）
const _BCART_PROPS = PropertiesService.getScriptProperties();
const CSV_FOLDER_ID = _BCART_PROPS.getProperty('CSV_FOLDER_ID');
const AUTH_GAS_URL  = _BCART_PROPS.getProperty('AUTH_GAS_URL');
const PRICE_AUDIT_FOLDER_ID = _BCART_PROPS.getProperty('PRICE_AUDIT_FOLDER_ID');

// シート名
const SHEET_IGNORE      = '対応不要';
const SHEET_WIP         = '作業中';
const SHEET_HISTORY     = '更新履歴';
const SHEET_SP_GROUPS   = '特別価格_顧客グループ';
const SHEET_SP_DETAILS  = '特別価格_明細';
const SHEET_SP_INDIVIDUAL = '特別価格_個別';
const SHEET_SP_AUDIT_EXCLUDE = '特別価格_突合除外';
const SHEET_VF_DETAILS  = '例外表示_明細';
const SHEET_FEATURES    = '特集_管理';
const SHEET_DESC_SKIP   = '説明文不要';
const SHEET_DRAFT       = '登録ドラフト';
const SHEET_DRAFT_SETS  = '登録ドラフト_セット';
const SHEET_STOCK_LOG   = '在庫同期ログ';
const SHEET_STOCK_LOG_DETAIL = '在庫同期ログ_明細';

// 在庫夜間自動同期の設定
const STOCK_SYNC_CSV_MAX_AGE_HOURS = 24; // これより古いCSVでは同期を中止
let _requestMetric = null;

function safeMetricField_(value, maxLength) {
  const text = String(value || '');
  return text.length <= (maxLength || 80) && /^[A-Za-z0-9_-]*$/.test(text) ? text : '';
}

// ===================== エントリポイント =====================

// 計測と参照オブジェクトの再利用は1要求内だけ。認証・正本データはキャッシュしない。
let _apiPerf = null;
let _apiReadCache = null;
function apiCount_(name, value) {
  if (_apiPerf) _apiPerf.counters[name] = (_apiPerf.counters[name] || 0) + value;
}
function apiTimed_(name, callback) {
  const started = Date.now();
  try { return callback(); }
  finally {
    if (_apiPerf) {
      const phase = _apiPerf.phases[name] || { calls: 0, elapsedMs: 0 };
      phase.calls++; phase.elapsedMs += Date.now() - started;
      _apiPerf.phases[name] = phase;
    }
  }
}
function apiFetch_(url, options) {
  const kind = url === AUTH_GAS_URL ? 'auth' : String(url).startsWith(BCART_BASE_URL) ? 'bcart' : 'external';
  return apiTimed_(kind + 'Fetch', () => {
    apiCount_(kind + 'Requests', 1);
    const response = UrlFetchApp.fetch(url, options);
    try {
      apiCount_('http' + response.getResponseCode(), 1);
      apiCount_('responseChars', response.getContentText().length);
    } catch (_) { /* 計測不能でも本来の応答を変えない。 */ }
    return response;
  });
}
function apiReadFull_(sheet) {
  // 合成読取の実行中だけ同じシートの値を共有し、別要求・更新処理へ持ち越さない。
  const values = _apiReadCache && _apiReadCache.values;
  if (values && values.has(sheet)) { apiCount_('sheetValueReuse', 1); return values.get(sheet); }
  return apiTimed_('sheetFullRead', () => {
    const rows = sheet.getDataRange().getValues();
    if (values) values.set(sheet, rows);
    apiCount_('sheetCells', rows.reduce((n, row) => n + row.length, 0));
    return rows;
  });
}

function doPost(e) {
  _apiPerf = { startedAt: Date.now(), phases: {}, counters: {}, authorized: false };
  _apiReadCache = null;
  _requestMetric = { app: 'bcart-master', action: '', startedAt: Date.now(), operationId: '', attemptId: '' };
  try {
    const params = JSON.parse(e.postData.contents);
    const action = params.action;
    if (['getHistory','getSpecialPriceData','getGroupViewInfo','getFeatures','loadData','searchProductSets','getSpecialPriceScreen'].includes(action)) {
      _apiReadCache = { spreadsheet: null, sheets: Object.create(null) };
    }
    _requestMetric = {
      app: 'bcart-master', action: safeMetricField_(action, 60), startedAt: Date.now(),
      operationId: safeMetricField_(params.operation_id, 80), attemptId: safeMetricField_(params.attempt_id, 80)
    };

    // Dedicated bridge dispatcher: isolated key and fixed actions; legacy auth is unchanged.
    if (BMALL_BRIDGE_ACTIONS_.includes(action)) return jsonResponse(handleDraftBridge_(params));
    if (BMALL_AUTO_ACTIONS_.includes(action)) return jsonResponse(handleBmallAuto_(params));

    const noAuthActions = ['getVersion'];
    // AI用キーはプレビューとドラフト作成だけに限定する。
    // BCARTを変更するapply系は別キーを必要とし、漏えい時の被害範囲を分離する。
    const claudeDraftActions = ['previewLowPriceCampaign', 'previewSuffixName', 'previewHanbaiEnd', 'previewSetDescription', 'previewProductFields', 'previewSetFields', 'previewProductSort', 'getDraftSupplierSummary', 'getDraftCandidates', 'getRegisteredExamples', 'saveDrafts', 'previewProductsByNo'];
    const claudeApplyActions = ['applySuffixName', 'applyHanbaiEnd', 'applySetDescription', 'applyProductFields', 'applySetFields', 'applyProductSort'];
    // 明示した参照系以外はすべて更新系として扱う（未知のactionを誤って一般ユーザーへ開放しない）。
    const sessionReadOnlyActions = [
      'previewLowPriceCampaign', 'loadData', 'getIgnoreList', 'searchProducts', 'getSpecials', 'getHistory',
      'getCategories', 'getFeatures', 'getSpecialPriceData', 'getSpecialPriceScreen', 'getProductSetsForFeature',
      'searchProductSets', 'getSpecialPriceCurrent', 'getViewFilterCurrent', 'getMembers',
      'getGroupViewInfo', 'getGroupPricePreview', 'getCustomerGroupDuplicatePreview',
      'auditSpecialPrices', 'getAuditExclusions', 'auditSalesVsBcart',
      'getProductsForDescription', 'getSimilarProducts', 'getFeatureList',
      'previewSuffixName', 'previewHanbaiEnd', 'previewSetDescription',
      'previewProductFields', 'previewSetFields', 'previewProductSort',
      'getDrafts', 'previewStockSync', 'getGuide'
    ];
    let userName = '不明';
    if (claudeDraftActions.includes(action)) {
      const claudeKey = _BCART_PROPS.getProperty('CLAUDE_API_KEY');
      if (!claudeKey || params.apiKey !== claudeKey) return jsonResponse({ ok: false, error: 'UNAUTHORIZED' });
      userName = 'Claude(API)';
    } else if (claudeApplyActions.includes(action)) {
      const claudeApplyKey = _BCART_PROPS.getProperty('CLAUDE_APPLY_API_KEY');
      if (!claudeApplyKey || params.apiKey !== claudeApplyKey) {
        return jsonResponse({ ok: false, error: 'UNAUTHORIZED' });
      }
      userName = 'Claude(API-APPLY)';
    } else if (!noAuthActions.includes(action)) {
      const authResult = validateSession(params.session);
      if (!authResult.ok) return jsonResponse({ ok: false, error: authResult.error || 'UNAUTHORIZED' });
      _apiPerf.authorized = true;
      const role = String((authResult.user && authResult.user.role) || '').toLowerCase();
      const canMutate = Boolean(authResult.user && authResult.user.is_admin) || ['admin', 'editor'].includes(role);
      if (!sessionReadOnlyActions.includes(action) && !canMutate) {
        return jsonResponse({ ok: false, error: 'FORBIDDEN' });
      }
      if (authResult.user) {
        userName = authResult.user.name || authResult.user.user_id || '不明';
      }
    }
    params._userName = userName;
    // 特価の読取り→再計算→書込みを直列化し、未確定の処理がある間は変更を止める。
    const specialMutations = {
      duplicateCustomerGroup: duplicateCustomerGroup, saveCustomerGroup: saveCustomerGroup, addCustomerCodesToGroup: addCustomerCodesToGroup,
      saveSpecialPriceDetails: saveSpecialPriceDetails, saveIndividualPrices: saveIndividualPrices,
      applyGroupPrices: applyGroupPrices, applyIndividualPrices: applyIndividualPrices,
      deleteSpecialPriceDetail: deleteSpecialPriceDetail, deleteIndividualPrice: deleteIndividualPrice,
      deleteCustomerGroup: deleteCustomerGroup, adoptUnmanagedPrices: adoptUnmanagedPrices,
      recoverSpecialPriceOperation: recoverSpecialPriceOperation,
      saveViewFilterDetails: saveViewFilterDetails, applyViewFilters: applyViewFilters, deleteViewFilterDetail: deleteViewFilterDetail
    };
    if (Object.prototype.hasOwnProperty.call(specialMutations, action)) {
      return jsonResponse(spWithLock_(() => specialMutations[action](params), action === 'recoverSpecialPriceOperation', action === 'duplicateCustomerGroup' ? params.copy_request_id : null));
    }


    switch (action) {
      case 'getVersion':           return jsonResponse({ ok: true, version: VERSION });
      // 特価管理ガイド。公開ページに置かず、ログイン確認後にだけ返す（Guide.html はGitHubへ入れない）。
      case 'getGuide':             return jsonResponse({ ok: true, html: HtmlService.createHtmlOutputFromFile('Guide').getContent() });
      case 'loadData':             return jsonResponse(loadData());
      case 'updatePrice':          return jsonResponse(updatePrice(params));
      case 'updateJodai':          return jsonResponse(updateJodai(params));
      case 'updateJan':            return jsonResponse(updateJan(params));
      case 'updateAll':            return jsonResponse(updateAll(params));
      case 'hideProductSet':       return jsonResponse(hideProductSet(params));
      case 'setStock':             return jsonResponse(setStock(params));
      case 'markIgnore':           return jsonResponse(markIgnore(params));
      case 'unmarkIgnore':         return jsonResponse(unmarkIgnore(params));
      case 'getIgnoreList':        return jsonResponse(getIgnoreList());
      case 'markWip':              return jsonResponse(markWip(params));
      case 'unmarkWip':            return jsonResponse(unmarkWip(params));
      case 'bulkUpdate':           return jsonResponse(bulkUpdate(params));
      case 'bulkUpdateVisibility': return jsonResponse(bulkUpdateVisibility(params));
      case 'bulkIgnore':           return jsonResponse(bulkIgnore(params));
      case 'bulkMarkWip':          return jsonResponse(bulkMarkWip(params));
      case 'searchProducts':       return jsonResponse(searchProducts(params));
      case 'cloneProduct':         return jsonResponse(cloneProduct(params));
      case 'getSpecials':          return jsonResponse(getSpecials());
      case 'updateProduct':        return jsonResponse(updateProductAction(params));
      case 'deleteProduct':        return jsonResponse(deleteProduct(params));
      case 'getHistory':           return jsonResponse(getHistory());
      case 'debugData':
      case 'debugCode':
      case 'debugProduct':
        if (PropertiesService.getScriptProperties().getProperty('DEBUG_ENABLED') !== 'true') {
          return jsonResponse({ ok: false, error: 'UNAUTHORIZED' });
        }
        if (action === 'debugData')    return jsonResponse(debugData());
        if (action === 'debugCode')    return jsonResponse(debugCode(params));
        return jsonResponse(debugProduct());
      // 機能A: 新規登録
      case 'getCategories':        return jsonResponse(getCategories());
      case 'getFeatures':          return jsonResponse(getSpecials());
      case 'registerProduct':      return jsonResponse(registerProduct(params));
      case 'addSetToProduct':      return jsonResponse(addSetToProduct(params));
      case 'bulkRegisterProduct':  return jsonResponse(bulkRegisterProduct(params));
      // 機能B: 特別価格管理
      case 'getSpecialPriceData':       return jsonResponse(getSpecialPriceData());
      case 'getSpecialPriceScreen':     return jsonResponse(getSpecialPriceScreen_(params));
      case 'getCustomerGroupDuplicatePreview': return jsonResponse(getCustomerGroupDuplicatePreview(params));
      case 'getGroupPricePreview': return jsonResponse(getGroupPricePreview(params));
      case 'getGroupViewInfo':          return jsonResponse(getGroupViewInfo(params));
      case 'saveCustomerGroup':         return jsonResponse(saveCustomerGroup(params));
      case 'addCustomerCodesToGroup':   return jsonResponse(addCustomerCodesToGroup(params));
      case 'deleteCustomerGroup':       return jsonResponse(deleteCustomerGroup(params));
      case 'getProductSetsForFeature':  return jsonResponse(getProductSetsForFeature(params));
      case 'searchProductSets':         return jsonResponse(searchProductSets(params));
      case 'applyGroupPrices':          return jsonResponse(applyGroupPrices(params));
      case 'saveSpecialPriceDetails':   return jsonResponse(saveSpecialPriceDetails(params));
      case 'deleteSpecialPriceDetail':  return jsonResponse(deleteSpecialPriceDetail(params));
      case 'saveViewFilterDetails':     return jsonResponse(saveViewFilterDetails(params));
      case 'getSpecialPriceCurrent':    return jsonResponse(getSpecialPriceCurrent(params));
      case 'getViewFilterCurrent':      return jsonResponse(getViewFilterCurrent(params));
      case 'applyViewFilters':          return jsonResponse(applyViewFilters(params));
      case 'deleteViewFilterDetail':    return jsonResponse(deleteViewFilterDetail(params));
      case 'getMembers':                return jsonResponse(getMembers());
      case 'saveIndividualPrices':      return jsonResponse(saveIndividualPrices(params));
      case 'applyIndividualPrices':     return jsonResponse(applyIndividualPrices(params));
      case 'deleteIndividualPrice':     return jsonResponse(deleteIndividualPrice(params));
      case 'auditSpecialPrices':        return jsonResponse(auditSpecialPrices(params));
      case 'adoptUnmanagedPrices':      return jsonResponse(adoptUnmanagedPrices(params));
      case 'getAuditExclusions':        return jsonResponse(getAuditExclusions());
      case 'addAuditExclusion':         return jsonResponse(addAuditExclusion(params));
      case 'deleteAuditExclusion':      return jsonResponse(deleteAuditExclusion(params));
      case 'auditSalesVsBcart':         return jsonResponse(auditSalesVsBcart(params));
      // 機能C: 説明文生成
      case 'getProductsForDescription': return jsonResponse(getProductsForDescription(params));
      case 'getSimilarProducts':        return jsonResponse(getSimilarProducts(params));
      case 'generateDescription':       return jsonResponse(generateDescription(params));
      case 'factCheckDescription':      return jsonResponse(factCheckDescription(params));
      case 'applyDescription':          return jsonResponse(applyDescription(params));
      case 'markDescSkip':              return jsonResponse(markDescSkip(params));
      case 'unmarkDescSkip':            return jsonResponse(unmarkDescSkip(params));
      // 機能D: 特集管理
      case 'getFeatureList':          return jsonResponse(getFeatureList());
      case 'createFeature':           return jsonResponse(createFeature(params));
      case 'updateFeature':           return jsonResponse(updateFeature(params));
      case 'bulkUpdateFeatureOrder':  return jsonResponse(bulkUpdateFeatureOrder(params));
      case 'saveFeatureType':         return jsonResponse(saveFeatureType(params));
      case 'bulkSaveFeatureTypes':    return jsonResponse(bulkSaveFeatureTypes(params));
      // 機能E: Claudeチャット直接操作
      case 'previewLowPriceCampaign': return jsonResponse(previewLowPriceCampaign(params));
      case 'previewProductsByNo':    return jsonResponse(previewProductsByNo(params));
      case 'previewSuffixName':      return jsonResponse(previewSuffixName(params));
      case 'applySuffixName':        return jsonResponse(applySuffixName(params));
      case 'previewHanbaiEnd':       return jsonResponse(previewHanbaiEnd(params));
      case 'applyHanbaiEnd':         return jsonResponse(applyHanbaiEnd(params));
      case 'previewSetDescription':  return jsonResponse(previewSetDescription(params));
      case 'applySetDescription':    return jsonResponse(applySetDescription(params));
      case 'previewProductFields':   return jsonResponse(previewProductFields(params));
      case 'applyProductFields':     return jsonResponse(applyProductFields(params));
      case 'previewSetFields':       return jsonResponse(previewSetFields(params));
      case 'applySetFields':         return jsonResponse(applySetFields(params));
      case 'previewProductSort':     return jsonResponse(previewProductSort(params));
      case 'applyProductSort':       return jsonResponse(applyProductSort(params));
      // 商品登録ドラフト（AI叩き台作成・フェーズ1）
      case 'getDraftSupplierSummary': return jsonResponse(getDraftSupplierSummary());
      case 'getDraftCandidates':      return jsonResponse(getDraftCandidates(params));
      case 'getRegisteredExamples':   return jsonResponse(getRegisteredExamples(params));
      case 'saveDrafts':              return jsonResponse(saveDrafts(params));
      // 登録ドラフト フェーズ2（ポータルセッション認証必須。claudeActionsに追加禁止）
      case 'getDrafts':               return jsonResponse(getDrafts(params));
      case 'updateDraft':             return jsonResponse(updateDraft(params));
      case 'approveDraft':            return jsonResponse(approveDraft(params));
      case 'rejectDraft':             return jsonResponse(rejectDraft(params));
      case 'publishDraft':            return jsonResponse(publishDraft(params));
      // 在庫夜間自動同期
      case 'previewStockSync':        return jsonResponse(nightlyStockSync(true));
      default:                         return jsonResponse({ ok: false, error: 'UNKNOWN_ACTION' });
    }
  } catch (err) {
    Logger.log('doPost error: ' + err.message);
    const known = ['DATA_NOT_CONFIGURED', 'DATA_UNAVAILABLE', 'DATA_SCHEMA_ERROR'];
    return jsonResponse({ ok: false, error: known.includes(err.message) ? err.message : 'INTERNAL_ERROR' });
  }
}

function doGet(e) {
  return jsonResponse({ ok: true, version: VERSION });
}

function jsonResponse(data) {
  if (_requestMetric) {
    const metric = _requestMetric;
    _requestMetric = null;
    const timing = _apiPerf ? { serverMs: Date.now() - _apiPerf.startedAt, phases: _apiPerf.phases, counters: _apiPerf.counters } : null;
    if (timing && _apiPerf.authorized && _apiReadCache && data && data.ok === true) data._timing = timing;
    try {
      console.log(JSON.stringify({
        message: 'gas_action', app: metric.app, version: VERSION, action: metric.action,
        operationId: metric.operationId, attemptId: metric.attemptId, phase: 'complete',
        elapsedMs: Date.now() - metric.startedAt,
        outcome: data && (data.ok === true || data.success === true) ? 'success' : 'failure',
        error: data && data.error ? safeMetricField_(data.error, 80) : '',
        timing: timing
      }));
    } catch (_) {}
  }
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===================== セッション検証 =====================
// v2.38.0: 認証結果を短時間キャッシュする（2026-11-06 総合レビュー P2）。
// 以前は操作のたびにポータルGASへ問い合わせており、1回1〜3秒が上乗せされていた。
// - 成功した結果だけを AUTH_CACHE_TTL_SEC 秒保存する（失敗・一時障害は保存しない）
// - キーは通行証のSHA-256（通行証そのものはキャッシュのキーにも値にも入れない）
// - 代償: ログアウト・権限取消の反映が最大 AUTH_CACHE_TTL_SEC 秒遅れる
//   （他アプリはシート直接読み＋15分キャッシュ。ここはより短くしている）
// - ポータルの通行証は Utilities.getUuid() の形式。形式外は問い合わせ前に拒否し、
//   でたらめな値で外部通信枠を消費させない
const AUTH_CACHE_TTL_SEC = 120;
const AUTH_TOKEN_PATTERN_ = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
function authCacheKey_(token) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'bcart-master:' + token, Utilities.Charset.UTF_8);
  return 'mt_auth_v1_' + digest.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function validateSession(session) {
  return apiTimed_('auth', () => {
  if (!session || !session.token) return { ok: false, error: 'UNAUTHORIZED' };
  const token = String(session.token);
  if (!AUTH_TOKEN_PATTERN_.test(token)) return { ok: false, error: 'UNAUTHORIZED' };
  let cache = null, cacheKey = '';
  try {
    cache = CacheService.getScriptCache();
    cacheKey = authCacheKey_(token);
    const hit = cache.get(cacheKey);
    if (hit) {
      const cached = JSON.parse(hit);
      if (cached && cached.ok === true && cached.user && cached.user.user_id) {
        apiCount_('authCacheHit', 1);
        return cached;
      }
    }
  } catch (_) { cache = null; /* キャッシュが使えなくてもポータルで確認する */ }
  try {
    const res = apiFetch_(AUTH_GAS_URL, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        action: 'validateSession',
        token: session.token,
        app_name: 'bcart-master'
      }),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) return { ok: false, error: 'AUTH_UNAVAILABLE' };
    const data = JSON.parse(res.getContentText());
    if (!data || Array.isArray(data) || typeof data.ok !== 'boolean') {
      return { ok: false, error: 'AUTH_UNAVAILABLE' };
    }
    if (!data.ok) return { ok: false, error: 'UNAUTHORIZED' };
    if (!data.user_id || !String(data.role || '').trim() || typeof data.is_admin !== 'boolean') {
      return { ok: false, error: 'AUTH_UNAVAILABLE' };
    }
    const result = {
      ok: true,
      user: {
        user_id: data.user_id,
        name: data.name || data.user_id || '不明',
        role: data.role || '',
        is_admin: data.is_admin === true
      }
    };
    if (cache && cacheKey) {
      try { cache.put(cacheKey, JSON.stringify(result), AUTH_CACHE_TTL_SEC); } catch (_) { /* 保存失敗でも結果は返す */ }
    }
    return result;
  } catch (e) {
    return { ok: false, error: 'AUTH_UNAVAILABLE' };
  }

  });
}

// ===================== メインデータ読み込み =====================
function loadData() {
  const csvData = loadCsvFromDrive();
  if (!csvData.ok) return csvData;

  const bcartProducts = bcartGetAll('/products');
  if (!bcartProducts.ok) return bcartProducts;

  Utilities.sleep(500);

  const bcartSets = bcartGetAll('/product_sets');
  if (!bcartSets.ok) return bcartSets;

  const ignoreMap = getIgnoreMap();
  const wipMap = getWipMap();

  const diffs = calcDiffs(csvData.rows, bcartProducts.data, bcartSets.data, ignoreMap, wipMap);

  const csvHeaders = csvData.rows.length > 0 ? Object.keys(csvData.rows[0]) : [];
  const csvSample = csvData.rows.length > 0 ? {
    コード: csvData.rows[0]['コード'],
    売上単価: csvData.rows[0]['売上単価'],
    廃番: csvData.rows[0]['廃番']
  } : {};

  const supplierMap = {};
  csvData.rows.forEach(row => {
    if (row['コード'] && row['仕入先名']) {
      const key = String(parseInt(row['コード'], 10) || row['コード']);
      if (!supplierMap[key]) supplierMap[key] = row['仕入先名'];
    }
  });

  return {
    ok: true,
    diffs: diffs,
    supplierMap: supplierMap,
    csvUpdatedAt: csvData.updatedAt,
    isOld: csvData.isOld,
    totalCsv: csvData.rows.length,
    totalBcart: bcartSets.data.length,
    csvHeaders: csvHeaders,
    csvSample: csvSample
  };
}

// ===================== デバッグ =====================
function debugData() {
  const csvResult = loadCsvFromDrive();
  let csvDebug;
  if (csvResult.ok && csvResult.rows.length > 0) {
    const sample5 = csvResult.rows.slice(0, 5);
    csvDebug = {
      totalRows: csvResult.rows.length,
      headers: Object.keys(csvResult.rows[0]),
      sampleCodes: sample5.map(r => r['コード']),
      sampleCodesStripped: sample5.map(r => String(parseInt(r['コード'], 10) || r['コード'])),
      sample1Full: csvResult.rows[0]
    };
  } else {
    csvDebug = { error: csvResult.error };
  }

  const setsResult = bcartGetAll('/product_sets');
  let bcartDebug;
  if (setsResult.ok) {
    const data = setsResult.data;
    let matchCount = 0;
    if (csvResult.ok) {
      const bcartSetMap = {};
      data.forEach(s => { bcartSetMap[s.product_no] = true; });
      csvResult.rows.forEach(r => {
        const stripped = String(parseInt(r['コード'], 10) || r['コード']);
        const raw = r['コード'];
        if (bcartSetMap[stripped] || bcartSetMap[raw]) matchCount++;
      });
    }
    bcartDebug = {
      total: data.length,
      sampleProductNos: data.slice(0, 5).map(s => s.product_no),
      sample1Full: data[0],
      matchCountWithStrip: matchCount
    };
  } else {
    bcartDebug = { error: setsResult.error };
  }

  return { ok: true, csv: csvDebug, bcart: bcartDebug };
}

function debugCode(params) {
  const targetCode = String(params.code || '153');
  const csvResult = loadCsvFromDrive();
  if (!csvResult.ok) return csvResult;

  const matches = csvResult.rows.filter(r => {
    const key = String(parseInt(r['コード'], 10) || r['コード']);
    return key === targetCode || r['コード'] === targetCode;
  });

  const setsResult = bcartGetAll('/product_sets');
  const bcartMatch = setsResult.ok ? setsResult.data.find(s => s.product_no === targetCode) : null;

  return {
    ok: true,
    targetCode: targetCode,
    csv: {
      matchCount: matches.length,
      rows: matches.map(r => ({
        コード: r['コード'],
        商品名: r['商品名'],
        売上単価: r['売上単価'],
        仕入単価: r['仕入単価'],
        廃番: r['廃番'],
        仕入先名: r['仕入先名']
      }))
    },
    bcart: bcartMatch ? {
      id: bcartMatch.id,
      product_no: bcartMatch.product_no,
      name: bcartMatch.name,
      unit_price: bcartMatch.unit_price
    } : null
  };
}

// ===================== CSV読み込み =====================
function loadCsvFromDrive() {
  return apiTimed_('driveCsv', () => {
  try {
    const folder = DriveApp.getFolderById(CSV_FOLDER_ID);
    const files = folder.getFilesByName(CSV_FILENAME);
    if (!files.hasNext()) return { ok: false, error: 'CSV_NOT_FOUND' };

    const file = files.next();
    const updatedAtDate = file.getLastUpdated();
    const updatedAt = updatedAtDate.toLocaleString('ja-JP');
    const daysDiff = (new Date() - updatedAtDate) / (1000 * 60 * 60 * 24);
    const isOld = daysDiff > 3;

    const content = file.getBlob().getDataAsString('Shift_JIS');
    const rows = parseCsv(content);

    return { ok: true, rows: rows, updatedAt: updatedAt, updatedAtDate: updatedAtDate, isOld: isOld };
  } catch (e) {
    Logger.log('loadCsvFromDrive error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }

  });
}

// 特価もれ検出の集計CSV読み込み（UTF-8。loadCsvFromDriveはCSV_FOLDER_ID固定・Shift_JIS固定のため流用不可）
function loadAuditCsv_(folderId, filename) {
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFilesByName(filename);
  if (!files.hasNext()) return { ok: false, error: 'CSV_NOT_FOUND: ' + filename };
  const file = files.next();
  const updatedAtDate = file.getLastUpdated();
  const content = file.getBlob().getDataAsString('UTF-8');
  const rows = parseCsv(content);
  return { ok: true, rows: rows, updatedAtDate: updatedAtDate };
}

function parseCsv(content) {
  const lines = content.split('\n').filter(l => l.trim());
  if (lines.length < 2) return [];

  const headers = lines[0].split(',').map(h => h.trim().replace(/^"|"$/g, ''));
  const rows = [];

  for (let i = 1; i < lines.length; i++) {
    const values = splitCsvLine(lines[i]);
    if (values.length < headers.length) continue;
    const row = {};
    headers.forEach((h, idx) => row[h] = (values[idx] || '').trim().replace(/^"|"$/g, ''));
    rows.push(row);
  }
  return rows;
}

function splitCsvLine(line) {
  const result = [];
  let current = '';
  let inQuote = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') { inQuote = !inQuote; }
    else if (ch === ',' && !inQuote) { result.push(current); current = ''; }
    else { current += ch; }
  }
  result.push(current);
  return result;
}

// ===================== 突合処理 =====================
function calcDiffs(csvRows, bcartProducts, bcartSets, ignoreMap, wipMap) {
  const bcartSetMap = {};
  bcartSets.forEach(s => { bcartSetMap[s.product_no] = s; });

  const bcartProductMap = {};
  bcartProducts.forEach(p => { bcartProductMap[p.id] = p; });

  const diffs = [];

  csvRows.forEach(row => {
    const code = row['コード'];
    if (!code) return;

    const codeKey = String(parseInt(code, 10) || code);

    const ignoreEntry = ignoreMap[codeKey];
    const isIgnored = !!ignoreEntry;
    const isWip = !!wipMap[codeKey];
    const bcartSet = bcartSetMap[codeKey];

    if (!bcartSet) {
      const isAlsoDiscontinued = row['廃番'] === '1' || row['廃番'] === 'TRUE' || row['廃番'] === '廃番';
      if (isAlsoDiscontinued) return;
      const unregPrice = parseFloat(String(row['売上単価'] || '').replace(/,/g, '')) || 0;
      if (!unregPrice) return;
      diffs.push({
        type: 'unregistered',
        code: codeKey,
        name: row['商品名'] || row['略称'] || '',
        supplier: row['仕入先名'] || '',
        csvPrice:  unregPrice,
        csvKouri:  parseFloat(String(row['定価１'] || row['定価1'] || '').replace(/,/g, '')) || 0,
        csvShiire: parseFloat(String(row['仕入単価'] || '').replace(/,/g, '')) || 0,
        csvJan:    (row['JANCD'] || '').trim(),
        csvUnit:   (row['単位名'] || '').trim(),
        stockManagement: row['在庫有無'] || '',
        isIgnored: isIgnored,
        isWip: isWip,
        ignoreReason: ignoreEntry ? (ignoreEntry.reason || '') : '',
        ignoreDate:   ignoreEntry ? (ignoreEntry.date   || '') : '',
        bcartSetId: null,
        bcartProductId: null
      });
      return;
    }

    const bcartProduct = bcartProductMap[bcartSet.product_id] || {};
    const csvPrice  = parseFloat(String(row['売上単価'] || '').replace(/,/g, '')) || 0;
    const csvKouri  = parseFloat(String(row['定価１']   || row['定価1'] || '').replace(/,/g, '')) || 0;
    const csvShiire = parseFloat(String(row['仕入単価'] || '').replace(/,/g, '')) || 0;
    const bcartPrice = parseFloat(bcartSet.unit_price) || 0;
    const bcartJodai = parseFloat(bcartSet.jodai) || 0;
    const bcartJan   = (bcartSet.jan_code || '').trim();
    const csvJan     = (row['JANCD'] || '').trim();
    const isDiscontinued = row['廃番'] === '1' || row['廃番'] === 'TRUE' || row['廃番'] === '廃番';
    const bcartSetVisible = bcartSet.set_flag !== '非表示';

    const issues = [];

    if (csvPrice > 0 && Math.abs(csvPrice - bcartPrice) > 0) {
      issues.push({ type: 'price', csvPrice: csvPrice, bcartPrice: bcartPrice });
    }
    if (isDiscontinued && bcartSetVisible) {
      issues.push({ type: 'discontinued', bcartProductFlag: bcartProduct.flag || '' });
    }
    // ② 廃番済み・セット非表示だが親商品がまだ表示中の場合を検出
    if (isDiscontinued && !bcartSetVisible && bcartProduct.flag === '表示') {
      issues.push({ type: 'parent_visible' });
    }
    if (csvKouri > 0 && Math.abs(csvKouri - bcartJodai) > 0) {
      issues.push({ type: 'jodai', csvJodai: csvKouri, bcartJodai: bcartJodai });
    }
    if (csvJan && csvJan !== bcartJan) {
      issues.push({ type: 'jan', csvJan: csvJan, bcartJan: bcartJan });
    }

    if (issues.length > 0) {
      diffs.push({
        type: 'diff',
        code: codeKey,
        name: row['商品名'] || row['略称'] || '',
        supplier: row['仕入先名'] || '',
        issues: issues,
        stockManagement: row['在庫有無'] || '',
        csvKouri: csvKouri,
        csvShiire: csvShiire,
        isIgnored: isIgnored,
        isWip: isWip,
        ignoreReason: ignoreEntry ? (ignoreEntry.reason || '') : '',
        ignoreDate:   ignoreEntry ? (ignoreEntry.date   || '') : '',
        bcartSetId: bcartSet.id,
        bcartProductId: bcartSet.product_id
      });
    }
  });

  return diffs;
}

// ===================== BCART API =====================
function getBcartToken() {
  const token = PropertiesService.getScriptProperties().getProperty('BCART_TOKEN');
  if (!token) throw new Error('BCARTトークンが設定されていません（スクリプトプロパティ: BCART_TOKEN）');
  return token;
}

// レスポンスJSONから一覧配列を取り出す（エンドポイントごとにキー名が異なるため）
function bcartExtractRows_(parsed) {
  const page = parsed.data || parsed.product_sets || parsed.products || parsed.specials || parsed.product_stock || parsed.categories || parsed.product_features || parsed.features || parsed;
  return Array.isArray(page) ? page : [];
}

// 1ページを直列取得（429/502/503はバックオフ付きリトライ）。総件数meta.totalがあれば併せて返す
function bcartFetchPage_(url, token) {
  let res;
  for (let retry = 0; retry <= 3; retry++) {
    res = apiFetch_(url, {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + token, 'Accept': 'application/json' },
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code === 429) {
      if (retry < 3) { Utilities.sleep(5000 * (retry + 1)); continue; }
      return { ok: false, error: 'BCART_API_ERROR: 429 レート制限（しばらく待ってから再読み込みしてください）' };
    }
    if (code === 503 || code === 502) {
      if (retry < 3) { Utilities.sleep(5000 * (retry + 1)); continue; }
      Logger.log('bcartFetchPage_ 502/503: ' + res.getContentText().slice(0, 300));
      return { ok: false, error: 'BCART_API_ERROR: ' + code + ' 帯域幅エラー（しばらく待ってから再読み込みしてください）' };
    }
    break;
  }
  if (res.getResponseCode() !== 200) {
    Logger.log('bcartFetchPage_ error: ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
    return { ok: false, error: 'BCART_API_ERROR: ' + res.getResponseCode() };
  }
  const parsed = JSON.parse(res.getContentText());
  if (parsed.message || parsed.error) {
    return { ok: false, error: 'BCART_API_ERROR: ' + (parsed.message || parsed.error) };
  }
  const total = (parsed.meta && isFinite(Number(parsed.meta.total))) ? Number(parsed.meta.total) : null;
  return { ok: true, rows: bcartExtractRows_(parsed), total: total };
}

// 複数ページをfetchAllで並列取得。失敗ページは直列リトライで救済し、
// それでも失敗したら全体をエラーにする（部分データは絶対に返さない）
function bcartFetchPagesParallel_(urls, token) {
  const reqs = urls.map(u => ({
    url: u,
    method: 'get',
    headers: { 'Authorization': 'Bearer ' + token, 'Accept': 'application/json' },
    muteHttpExceptions: true
  }));
  let responses = null;
  try {
    apiCount_('bcartRequests', reqs.length);
    responses = apiTimed_('bcartParallelFetch', () => UrlFetchApp.fetchAll(reqs));
    responses.forEach(r => { apiCount_('http' + r.getResponseCode(), 1); apiCount_('responseChars', r.getContentText().length); });
  } catch (e) {
    Logger.log('bcartFetchPagesParallel_ fetchAll例外（直列リトライへ）: ' + e.message);
  }
  const rowsList = new Array(urls.length);
  for (let i = 0; i < urls.length; i++) {
    let done = false;
    if (responses && responses[i] && responses[i].getResponseCode() === 200) {
      try {
        const parsed = JSON.parse(responses[i].getContentText());
        if (!parsed.message && !parsed.error) {
          rowsList[i] = bcartExtractRows_(parsed);
          done = true;
        }
      } catch (e) { /* パース失敗→直列リトライへ */ }
    }
    if (!done) {
      const page = bcartFetchPage_(urls[i], token);
      if (!page.ok) return page;
      rowsList[i] = page.rows;
    }
  }
  return { ok: true, rowsList: rowsList };
}

function bcartGetAll(path, extraParams) {
  try {
    const token = getBcartToken();
    const limit = 100;
    const extraQs = extraParams
      ? Object.entries(extraParams).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join('&')
      : '';
    const buildUrl = offset => BCART_BASE_URL + path + '?limit=' + limit + '&offset=' + offset + (extraQs ? '&' + extraQs : '');

    const first = bcartFetchPage_(buildUrl(0), token);
    if (!first.ok) return first;
    const allData = first.rows.slice();
    if (first.rows.length < limit) return { ok: true, data: allData };
    if (first.total !== null && first.total <= limit) return { ok: true, data: allData };

    if (first.total !== null && first.total > limit) {
      // meta.totalから残りページを算出し、バッチ分割して並列取得
      const offsets = [];
      for (let off = limit; off < first.total; off += limit) offsets.push(off);
      const batchSize = 15;
      for (let i = 0; i < offsets.length; i += batchSize) {
        const batchUrls = offsets.slice(i, i + batchSize).map(buildUrl);
        const pages = bcartFetchPagesParallel_(batchUrls, token);
        if (!pages.ok) return pages;
        pages.rowsList.forEach(rows => allData.push(...rows));
        if (i + batchSize < offsets.length) Utilities.sleep(200);
      }
      return { ok: true, data: allData };
    }

    // meta.totalが取れないエンドポイントは従来の直列ページングにフォールバック
    let offset = limit;
    while (true) {
      Utilities.sleep(600);
      const page = bcartFetchPage_(buildUrl(offset), token);
      if (!page.ok) return page;
      if (page.rows.length === 0) break;
      allData.push(...page.rows);
      if (page.rows.length < limit) break;
      offset += limit;
    }
    return { ok: true, data: allData };
  } catch (e) {
    Logger.log('bcartGetAll error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

function bcartGet(path, params) {
  try {
    const token = getBcartToken();
    let url = BCART_BASE_URL + path;
    if (params) {
      const qs = Object.entries(params).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join('&');
      url += '?' + qs;
    }
    const res = apiFetch_(url, {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + token, 'Accept': 'application/json' },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) return { ok: false, error: 'BCART_API_ERROR: ' + res.getResponseCode() };
    const data = JSON.parse(res.getContentText());
    return { ok: true, data: data.data || data.product_set || data.product || data };
  } catch (e) {
    Logger.log('bcartGet error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

function bcartPatch(path, body) {
  try {
    const token = getBcartToken();
    const res = apiFetch_(BCART_BASE_URL + path, {
      method: 'patch',
      headers: {
        'Authorization': 'Bearer ' + token,
        'Accept': 'application/json',
        'Content-Type': 'application/json'
      },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code !== 200 && code !== 204) {
      const bodyText = res.getContentText().slice(0, 300);
      Logger.log('bcartPatch error: ' + code + ' ' + bodyText);
      return { ok: false, error: 'BCART_API_ERROR: ' + code + ' ' + bodyText.slice(0, 200) };
    }
    return { ok: true };
  } catch (e) {
    Logger.log('bcartPatch error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

function bcartDelete(path) {
  try {
    const token = getBcartToken();
    const res = apiFetch_(BCART_BASE_URL + path, {
      method: 'delete',
      headers: { 'Authorization': 'Bearer ' + token, 'Accept': 'application/json' },
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code !== 200 && code !== 204) return { ok: false, error: 'BCART_API_ERROR: ' + code };
    return { ok: true };
  } catch (e) {
    Logger.log('bcartDelete error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

function bcartPost(path, body) {
  try {
    const token = getBcartToken();
    const res = apiFetch_(BCART_BASE_URL + path, {
      method: 'post',
      headers: {
        'Authorization': 'Bearer ' + token,
        'Accept': 'application/json',
        'Content-Type': 'application/json'
      },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code !== 200 && code !== 201) {
      const bodyText = res.getContentText().slice(0, 300);
      Logger.log('bcartPost error: ' + code + ' ' + bodyText);
      return { ok: false, error: 'BCART_API_ERROR: ' + code + ' ' + bodyText.slice(0, 200) };
    }
    return { ok: true, data: JSON.parse(res.getContentText()) };
  } catch (e) {
    Logger.log('bcartPost error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

// ===================== 更新処理 =====================
function updatePrice(params) {
  const body = { unit_price: params.price };
  if (params.csvKouri || params.csvShiire) {
    body.group_price = {};
    if (params.csvKouri)  body.group_price['1']  = { fixed_price: params.csvKouri };
    if (params.csvShiire) body.group_price['10'] = { fixed_price: params.csvShiire };
  }
  const res = bcartPatch('/product_sets/' + params.bcartSetId, body);
  addHistory({
    userName: params._userName,
    code: params.code || '',
    name: params.name || '',
    type: '価格更新',
    before: params.beforePrice ? params.beforePrice + '円' : '',
    after: params.price + '円',
    result: res.ok ? '成功' : ('失敗: ' + res.error)
  });
  return res;
}

function updateJodai(params) {
  const body = { jodai: params.jodai };
  if (params.jodaiType) body.jodai_type = params.jodaiType;
  const res = bcartPatch('/product_sets/' + params.bcartSetId, body);
  addHistory({
    userName: params._userName,
    code: params.code || '',
    name: params.name || '',
    type: '上代更新',
    before: params.beforeJodai ? params.beforeJodai + '円' : '',
    after: params.jodai + '円',
    result: res.ok ? '成功' : ('失敗: ' + res.error)
  });
  return res;
}

function updateJan(params) {
  const res = bcartPatch('/product_sets/' + params.bcartSetId, { jan_code: params.janCode });
  addHistory({
    userName: params._userName,
    code: params.code || '',
    name: params.name || '',
    type: 'JAN更新',
    before: params.beforeJan || '',
    after: params.janCode || '',
    result: res.ok ? '成功' : ('失敗: ' + res.error)
  });
  return res;
}

function updateAll(params) {
  const body = {};
  if (params.price   !== undefined) body.unit_price = params.price;
  if (params.jodai   !== undefined) body.jodai = params.jodai;
  if (params.jodai   !== undefined && params.jodaiType) body.jodai_type = params.jodaiType;
  if (params.janCode !== undefined) body.jan_code = params.janCode;
  if (params.csvKouri || params.csvShiire) {
    body.group_price = {};
    if (params.csvKouri)  body.group_price['1']  = { fixed_price: params.csvKouri };
    if (params.csvShiire) body.group_price['10'] = { fixed_price: params.csvShiire };
  }
  const res = bcartPatch('/product_sets/' + params.bcartSetId, body);
  addHistory({
    userName: params._userName,
    code: params.code || '',
    name: params.name || '',
    type: '一括更新（価格/上代/JAN）',
    before: '',
    after: JSON.stringify(body),
    result: res.ok ? '成功' : ('失敗: ' + res.error)
  });
  return res;
}

function hideProductSet(params) {
  const res = bcartPatch('/product_sets/' + params.bcartSetId, { set_flag: '非表示' });
  addHistory({
    userName: params._userName,
    code: params.code || '',
    name: params.name || '',
    type: '廃番非表示（セット）',
    before: '表示',
    after: '非表示',
    result: res.ok ? '成功' : ('失敗: ' + res.error)
  });
  return res;
}

// ⑧ 品番存在確認付き欠品設定
function setStock(params) {
  // 品番が空だとBCARTが422（product_no必須）を返すため、手前で弾いて分かりやすく案内する
  if (!params.productNo) {
    return { ok: false, error: 'この商品は品番が登録されていないため、欠品設定できません（BCART側で品番を設定してください）' };
  }
  // 品番がBCARTに存在するか事前確認
  const checkRes = bcartGet('/product_stock/' + encodeURIComponent(params.productNo));
  if (!checkRes.ok) {
    return { ok: false, error: '品番「' + params.productNo + '」はBCARTに見つかりませんでした（' + checkRes.error + '）' };
  }
  const stockData = checkRes.data;
  const isEmpty = !stockData ||
    (Array.isArray(stockData) && stockData.length === 0) ||
    (typeof stockData === 'object' && !Array.isArray(stockData) && Object.keys(stockData).length === 0);
  if (isEmpty) {
    return { ok: false, error: '品番「' + params.productNo + '」は在庫管理が設定されていないか、BCARTに存在しません' };
  }

  // 仕様: 「欠品（在庫0）」= 通常在庫管理(stock_flag:0)で在庫0＝売り切れ表示。
  //       「在庫あり」= 無制限(stock_flag:1)＝在庫数に関係なく常に購入可（stockは送らない/BCART仕様上無視）。
  // 公式仕様: 本文は { product_stock: [...] } で包むのが必須。
  const stockEntry = (params.stock === 0)
    ? { product_no: params.productNo, stock_flag: 0, stock: 0 }
    : { product_no: params.productNo, stock_flag: 1 };
  const res = bcartPatch('/product_stock', { product_stock: [stockEntry] });
  addHistory({
    userName: params._userName,
    code: params.productNo || '',
    name: params.name || '',
    type: '欠品設定',
    before: '',
    after: params.stock === 0 ? '欠品（在庫0）' : '在庫あり（無制限）',
    result: res.ok ? '成功' : ('失敗: ' + res.error)
  });
  return res;
}

function bulkUpdate(params) {
  const results = [];
  params.items.forEach(item => {
    let res;
    if (item.type === 'price') {
      const body = { unit_price: item.price };
      if (item.csvKouri || item.csvShiire) {
        body.group_price = {};
        if (item.csvKouri)  body.group_price['1']  = { fixed_price: item.csvKouri };
        if (item.csvShiire) body.group_price['10'] = { fixed_price: item.csvShiire };
      }
      res = bcartPatch('/product_sets/' + item.bcartSetId, body);
      addHistory({
        userName: params._userName,
        code: item.code || '',
        name: item.name || '',
        type: '価格更新（一括）',
        before: item.beforePrice ? item.beforePrice + '円' : '',
        after: item.price + '円',
        result: res.ok ? '成功' : ('失敗: ' + res.error)
      });
    } else if (item.type === 'discontinued') {
      res = bcartPatch('/product_sets/' + item.bcartSetId, { set_flag: '非表示' });
      addHistory({
        userName: params._userName,
        code: item.code || '',
        name: item.name || '',
        type: '廃番非表示（セット・一括）',
        before: '表示',
        after: '非表示',
        result: res.ok ? '成功' : ('失敗: ' + res.error)
      });
    } else if (item.type === 'jodai') {
      const jodaiBody = { jodai: item.jodai };
      if (item.jodaiType) jodaiBody.jodai_type = item.jodaiType;
      res = bcartPatch('/product_sets/' + item.bcartSetId, jodaiBody);
    } else if (item.type === 'jan') {
      res = bcartPatch('/product_sets/' + item.bcartSetId, { jan_code: item.janCode });
    }
    results.push({ code: item.code, ok: res ? res.ok : false, error: res ? res.error : '' });
  });
  return { ok: true, results: results };
}

function bulkUpdateVisibility(params) {
  const flag = params.flag === '表示' ? '表示' : '非表示';
  const results = [];
  (params.items || []).forEach(item => {
    const res = bcartPatch('/products/' + item.id, { flag: flag });
    addHistory({
      userName: params._userName,
      code: item.code || '',
      name: item.name || '',
      type: '表示切替（一括）',
      before: item.beforeFlag || '',
      after: flag,
      result: res.ok ? '成功' : ('失敗: ' + res.error)
    });
    results.push({ id: item.id, ok: res.ok, error: res.ok ? '' : res.error });
  });
  return { ok: true, results: results };
}

function bulkIgnore(params) {
  const results = [];
  (params.items || []).forEach(item => {
    const res = markIgnore({ code: item.code, name: item.name, reason: params.reason || '', supplier: item.supplier || '' });
    results.push({ code: item.code, ok: res.ok });
  });
  return { ok: true, results: results };
}

function bulkMarkWip(params) {
  const results = [];
  (params.items || []).forEach(item => {
    const res = markWip({ code: item.code, name: item.name });
    results.push({ code: item.code, ok: res.ok });
  });
  return { ok: true, results: results };
}

// ===================== 商品検索 =====================
function searchProducts(params) {
  const products = bcartGetAll('/products');
  if (!products.ok) return products;

  const sets = bcartGetAll('/product_sets');
  if (!sets.ok) return sets;

  const setByProductId = {};
  sets.data.forEach(s => {
    if (!setByProductId[s.product_id]) setByProductId[s.product_id] = s;
  });

  const now = new Date();
  let filtered = products.data;

  if (params.keyword) {
    const kw = params.keyword.toLowerCase();
    filtered = filtered.filter(p =>
      (p.name || '').toLowerCase().includes(kw) ||
      (p.product_no || '').toLowerCase().includes(kw)
    );
  }

  const getDisplayEnd = p => p.hanbai_end || '';
  if (params.expired) {
    filtered = filtered.filter(p => {
      const de = getDisplayEnd(p);
      if (!de) return false;
      try { return new Date(de) < now; } catch(e) { return false; }
    });
  }

  if (params.status === '公開') {
    filtered = filtered.filter(p => p.flag === '表示');
  } else if (params.status === '非表示') {
    filtered = filtered.filter(p => p.flag === '非表示');
  }

  if (params.specialId) {
    const fid = String(params.specialId);
    filtered = filtered.filter(p =>
      String(p.feature_id1 || '') === fid ||
      String(p.feature_id2 || '') === fid ||
      String(p.feature_id3 || '') === fid
    );
  }

  // 実際に登録されている在庫(stock_flag/stock)を product_stock から取得してマップ化
  // - withStock : 欠品設定タブで現在の在庫状態を表示するため
  // - stockZero : 商品検索タブの「在庫0のみ」で、無制限(stock_flag:1)等を除いた
  //               「本当の欠品（通常在庫管理 stock_flag:0 かつ stock:0）」だけに絞り込むため
  // どちらの指定もない通常の商品検索では取得しない（速度を落とさないため）
  let stockByNo = null;
  if ((params.withStock || params.stockZero) && filtered.length) {
    const ps = bcartGetAll('/product_stock');
    if (ps.ok && Array.isArray(ps.data)) {
      stockByNo = {};
      ps.data.forEach(row => {
        if (row.product_no === undefined || row.product_no === null || row.product_no === '') return;
        const key = String(row.product_no);
        const prev = stockByNo[key];
        // 同一品番が複数行ある場合は通常在庫管理(stock_flag:0)の行を優先（欠品設定で操作する対象に合わせる）
        if (!prev || (String(prev.stock_flag) !== '0' && String(row.stock_flag) === '0')) {
          stockByNo[key] = { stock_flag: row.stock_flag, stock: row.stock };
        }
      });
    }
  }

  // 在庫0のみ: 通常在庫管理(stock_flag:0)かつ在庫数0＝実際に欠品している商品だけを残す。
  // 無制限(1)・別在庫参照(100)は在庫0表示でも常に購入可なので除外。
  // 在庫情報(product_stock)が無い商品も「欠品と確認できない」ため除外（仕様確認済 2026-06-14）。
  if (params.stockZero) {
    filtered = filtered.filter(p => {
      const s = setByProductId[p.id] || {};
      // 品番は親商品(products)側が空のセット商品があるためセット側へフォールバック（mapと同一ロジック）
      const pno = p.product_no || p.main_no || s.product_no || '';
      const live = stockByNo ? stockByNo[String(pno)] : null;
      if (!live) return false;                            // 在庫情報なし → 欠品扱いしない
      if (String(live.stock_flag) !== '0') return false;  // 無制限/別在庫参照 → 除外
      const st = live.stock;
      return st !== undefined && st !== null && st !== '' && parseInt(st) === 0;
    });
  }

  const result = filtered.map(p => {
    const s = setByProductId[p.id] || {};
    // 品番は親商品(products)側が空のセット商品があるため、セット(product_sets)側の品番でフォールバック
    const pno = p.product_no || p.main_no || s.product_no || '';
    const live = stockByNo ? stockByNo[String(pno)] : null;
    return {
      id: p.id,
      product_no: pno,
      name: p.name || '',
      flag: p.flag || '',                    // 親商品(products)の表示/非表示
      set_flag: s.set_flag || '',            // 商品セット(product_sets)の表示/非表示
      display_start: p.hanbai_start || '',
      display_end: getDisplayEnd(p),
      unit_price: s.unit_price || '',
      // 在庫数: withStock時は product_stock の実値、それ以外は従来通りセット側の値
      stock: live ? live.stock : (s.stock !== undefined ? s.stock : (s.inventory !== undefined ? s.inventory : '')),
      // 在庫フラグ: withStock時のみ product_stock から付与（0=通常/1=無制限/100=別在庫参照）
      stock_flag: live ? live.stock_flag : undefined,
      set_id: s.id || '',
      category_id: p.category_id || null,
      feature_id1: p.feature_id1 || null,
      feature_id2: p.feature_id2 || null,
      feature_id3: p.feature_id3 || null
    };
  });

  return { ok: true, products: result, total: result.length };
}

// 商品複製（商品基本情報 + 全セット、全フィールドを複製）
// 親商品は必ず非表示で作成（確認後に手動公開する運用）。商品セットは元の表示状態(set_flag)をそのまま複製する。
function cloneProduct(params) {
  const productId = String(params.productId);

  // 元商品を全フィールド取得
  const srcRes = bcartGet('/products/' + productId);
  if (!srcRes.ok) return srcRes;
  const src = srcRes.data;
  if (!src || !src.id) {
    return { ok: false, error: '元商品が見つかりませんでした（ID: ' + productId + '）' };
  }

  // 元商品の全セットを取得して複製対象を絞り込み
  const setsRes = bcartGetAll('/product_sets', { product_id: productId });
  if (!setsRes.ok) return setsRes;
  const srcSets = setsRes.data.filter(s => String(s.product_id) === productId);

  // sub_images: GETはオブジェクト形式 {1:{image,caption},...} → POSTは配列形式
  const subImages = [];
  if (src.sub_images && typeof src.sub_images === 'object') {
    Object.keys(src.sub_images).forEach(k => {
      const si = src.sub_images[k];
      if (si && (si.image || si.caption)) {
        subImages.push({ image: si.image || '', caption: si.caption || '' });
      }
    });
  }

  // 新商品作成（表示状態(flag)以外は元商品の全フィールドをそのまま複製）
  const productBody = {
    products: [{
      main_no:              src.main_no || '',
      name:                 params.productName || src.name || '',
      catch_copy:           src.catch_copy || '',
      category_id:          src.category_id || null,
      sub_category_id:      src.sub_category_id || '',
      feature_id1:          src.feature_id1 || null,
      feature_id2:          src.feature_id2 || null,
      feature_id3:          src.feature_id3 || null,
      made_in:              src.made_in || '',
      size:                 src.size || '',
      sozai:                src.sozai || '',
      caution:              src.caution || '',
      tag:                  src.tag || '',
      description:          src.description || '',
      meta_title:           src.meta_title || '',
      meta_keywords:        src.meta_keywords || '',
      meta_description:     src.meta_description || '',
      image:                src.image || '',
      view_group_filter:    src.view_group_filter || '',
      visible_customer_id:  src.visible_customer_id || '',
      hide_customer_id:     src.hide_customer_id || '',
      prepend_text:         src.prepend_text || '',
      middle_text:          src.middle_text || '',
      append_text:          src.append_text || '',
      rv_prepend_text:      src.rv_prepend_text || '',
      rv_middle_text:       src.rv_middle_text || '',
      rv_append_text:       src.rv_append_text || '',
      file_download:        src.file_download || null,
      customs:              src.customs || [],
      hanbai_start:         src.hanbai_start || null,
      hanbai_end:           src.hanbai_end || null,
      recommend_product_id: src.recommend_product_id || '',
      view_pattern:         src.view_pattern || 0,
      priority:             src.priority || 0,
      flag:                 '非表示',
      sub_images:           subImages
    }]
  };

  const step1 = bcartPost('/products', productBody);
  if (!step1.ok) {
    addHistory({
      userName: params._userName,
      code: params.productNo || '',
      name: params.productName || '',
      type: '商品複製（商品作成失敗）',
      before: '元商品ID: ' + productId,
      after: '',
      result: '失敗: ' + step1.error
    });
    return step1;
  }

  const newProductId = step1.data && step1.data.products && step1.data.products[0]
    ? step1.data.products[0].id : null;
  if (!newProductId) {
    return { ok: false, error: '新商品IDが取得できませんでした（レスポンス: ' + JSON.stringify(step1.data) + '）' };
  }

  // 全セットを新商品へ複製（表示状態(set_flag)は元のセットのまま複製）
  const results = [];
  let successCount = 0;

  for (const s of srcSets) {
    // group_price: GETレスポンスにはname/rate等の付随情報が混じるため、POSTに必要な
    // fixed_price/volume_discountだけに整形する（fixed_price未設定＝掛け率運用のグループは送らない）
    const groupPrice = {};
    if (s.group_price && typeof s.group_price === 'object') {
      Object.keys(s.group_price).forEach(gid => {
        const gp = s.group_price[gid] || {};
        if (gp.fixed_price === undefined || gp.fixed_price === null) return;
        const entry = { fixed_price: gp.fixed_price };
        if (gp.volume_discount) entry.volume_discount = gp.volume_discount;
        groupPrice[gid] = entry;
      });
    }

    const setBody = {
      product_sets: [{
        product_id:          newProductId,
        product_no:          s.product_no || '',
        jan_code:            s.jan_code || '',
        location_no:         s.location_no || '',
        jodai_type:          s.jodai_type || 'メーカー希望小売価格',
        jodai:               s.jodai || 0,
        name:                s.name || '',
        unit_price:          s.unit_price !== undefined ? s.unit_price : 0,
        min_order:           s.min_order || null,
        max_order:           s.max_order || null,
        group_price:         groupPrice,
        special_price:       s.special_price || {},
        volume_discount:     s.volume_discount || {},
        quantity:            s.quantity || 1,
        unit:                s.unit || '',
        description:         s.description || '',
        stock:               s.stock !== undefined ? s.stock : null,
        stock_flag:          s.stock_flag !== undefined ? s.stock_flag : 1,
        stock_parent:        s.stock_parent || null,
        stock_view_id:       s.stock_view_id || null,
        stock_few:           s.stock_few || 0,
        view_group_filter:   s.view_group_filter || '',
        visible_customer_id: s.visible_customer_id || '',
        hide_customer_id:    s.hide_customer_id || '',
        customs:             s.customs || [],
        option_ids:          s.option_ids || [],
        shipping_group_id:   s.shipping_group_id || null,
        shipping_size:       s.shipping_size || 0,
        priority:            s.priority || 0,
        tax_type_id:         s.tax_type_id || 1,
        set_flag:            s.set_flag || '表示'
      }]
    };
    const res = bcartPost('/product_sets', setBody);
    const setId = res.ok && res.data && res.data.product_sets && res.data.product_sets[0]
      ? res.data.product_sets[0].id : null;
    results.push({ product_no: s.product_no || '', ok: res.ok, setId: setId, error: res.ok ? null : (res.error || '') });
    if (res.ok) successCount++;
  }

  // 全セット失敗時はロールバック
  if (successCount === 0 && srcSets.length > 0) {
    bcartDelete('/products/' + newProductId);
    addHistory({
      userName: params._userName,
      code: params.productNo || '',
      name: params.productName || '',
      type: '商品複製（ロールバック完了）',
      before: '元商品ID: ' + productId,
      after: '新商品ID: ' + newProductId + ' を削除',
      result: '失敗: 全セット複製失敗'
    });
    return { ok: false, error: '全セットの複製に失敗したため商品を削除しました' };
  }

  addHistory({
    userName: params._userName,
    code: params.productNo || '',
    name: params.productName || '',
    type: '商品複製',
    before: '元商品ID: ' + productId,
    after: '新商品ID: ' + newProductId + ' / ' + successCount + '/' + srcSets.length + 'セット複製',
    result: successCount === srcSets.length ? '成功' : '一部失敗'
  });

  return { ok: true, newProductId: newProductId, setCount: srcSets.length, successCount: successCount, results: results };
}

function getSpecials() {
  const endpoints = ['/product_features', '/features'];
  for (const ep of endpoints) {
    try {
      const res = bcartGetAll(ep);
      if (res.ok && res.data) {
        const raw = res.data;
        const list = raw.product_features || raw.features || raw.data || (Array.isArray(raw) ? raw : []);
        if (list.length > 0) {
          const specials = list.map(f => ({
            id:   f.id         || f.feature_id   || f.featureId,
            name: f.name       || f.feature_name || f.title || f.featureName || String(f.id || f.feature_id || '')
          })).filter(f => f.id);
          if (specials.length > 0) {
            const typeMap = getFeatureTypeMap_();
            specials.forEach(f => { f.type = typeMap[String(f.id)] || ''; });
            return { ok: true, specials: specials };
          }
        }
      }
    } catch(e) {
      if (['DATA_NOT_CONFIGURED', 'DATA_UNAVAILABLE', 'DATA_SCHEMA_ERROR'].includes(e && e.message)) throw e;
    }
  }

  try {
    const products = bcartGetAll('/products');
    if (!products.ok) return products;
    const featureIds = new Set();
    products.data.forEach(p => {
      if (p.feature_id1) featureIds.add(p.feature_id1);
      if (p.feature_id2) featureIds.add(p.feature_id2);
      if (p.feature_id3) featureIds.add(p.feature_id3);
    });
    const featureList = [...featureIds].sort((a, b) => a - b).map(id => {
      const matched = products.data.filter(p =>
        p.feature_id1 == id || p.feature_id2 == id || p.feature_id3 == id
      );
      const sample = matched.length > 0 ? String(matched[0].name || '').substring(0, 12) : '';
      return { id: id, name: '特集' + id + ': ' + sample + ' 他' + matched.length + '件' };
    });
    return { ok: true, specials: featureList };
  } catch(e) {
    if (['DATA_NOT_CONFIGURED', 'DATA_UNAVAILABLE', 'DATA_SCHEMA_ERROR'].includes(e && e.message)) throw e;
    return { ok: false, error: 'BCART_API_ERROR' };
  }
}

function debugProduct() {
  const products = bcartGetAll('/products');
  if (!products.ok) return products;
  const sample = products.data.length > 0 ? products.data[0] : null;
  return {
    ok: true,
    total: products.data.length,
    fields: sample ? Object.keys(sample) : [],
    sample: sample
  };
}

function updateProductAction(params) {
  const results = [];
  if (params.productId && params.productFields) {
    const res = bcartPatch('/products/' + params.productId, params.productFields);
    results.push({ target: 'product', ok: res.ok, error: res.error || '' });
    if (res.ok) {
      addHistory({
        userName: params._userName || '不明',
        code: params.code || '',
        name: params.name || '',
        type: '親商品非表示',
        before: '表示',
        after: '非表示',
        result: '成功'
      });
    }
  }
  if (params.setId && params.setFields) {
    const res = bcartPatch('/product_sets/' + params.setId, params.setFields);
    results.push({ target: 'set', ok: res.ok, error: res.error || '' });
  }
  const allOk = results.length > 0 && results.every(r => r.ok);
  return { ok: allOk, results: results };
}

function deleteProduct(params) {
  return bcartDelete('/products/' + params.productId);
}

// ===================== 機能A: 新規登録 =====================
function getCategories() {
  const result = bcartGetAll('/categories');
  if (!result.ok) return result;
  return {
    ok: true,
    categories: result.data.map(c => ({ id: c.id, name: c.name || String(c.id) }))
  };
}

// 美容師限定表示（非会員・通常会員・個人会員=id1には非表示、美容室=id2・社員=id10には表示）。
// 表示グループの指定方法は既存の例外表示機能(VF_FILTER_VALUE)と同じ書式（'非会員'/'通常会員'はキーワード、以降は表示グループID）
const BEAUTY_ONLY_VIEW_GROUP_FILTER = '非会員,通常会員,1';

// 上代(csvKouri)が無い(0/null)場合は「参考上代タイプ: 非表示」とし、jodai/group_priceの
// メーカー希望小売価格を送らない（0円をメーカー希望小売価格として送るとBCART APIの
// バリデーション(422)に弾かれるため。2026-07-12 登録ドラフト承認時に発覚）
function buildJodaiFields_(csvKouri, csvShiire, jodaiType) {
  const fields = {};
  if (csvKouri) {
    fields.jodai = csvKouri;
    fields.jodai_type = jodaiType || 'メーカー希望小売価格';
    fields.group_price = { '1': { fixed_price: csvKouri } };
  } else {
    fields.jodai_type = '非表示';
  }
  if (csvShiire) {
    fields.group_price = fields.group_price || {};
    fields.group_price['10'] = { fixed_price: csvShiire };
  }
  return fields;
}

// ① 孤立商品の自動ロールバック付き新規登録
function registerProduct(params) {
  const productBody = {
    products: [Object.assign({
      name:        params.productName,
      category_id: params.categoryId,
      flag:        params.productFlag || '非表示',
      feature_id1: params.featureId1 || null,
      feature_id2: params.featureId2 || null,
      feature_id3: params.featureId3 || null
    }, (params.viewGroupFilter ? { view_group_filter: params.viewGroupFilter } : {}))]
  };

  const step1 = bcartPost('/products', productBody);
  if (!step1.ok) {
    addHistory({
      userName: params._userName,
      code: params.code || '',
      name: params.productName || '',
      type: '新規登録（商品作成失敗）',
      before: '', after: '',
      result: '失敗: ' + step1.error
    });
    return step1;
  }

  const createdProductId = step1.data && step1.data.products && step1.data.products[0]
    ? step1.data.products[0].id : null;
  if (!createdProductId) {
    return { ok: false, error: '商品IDが取得できませんでした（レスポンス: ' + JSON.stringify(step1.data) + '）' };
  }

  const setBody = {
    product_sets: [Object.assign({
      product_id:  createdProductId,
      product_no:  params.code,
      name:        params.setName,
      jan_code:    params.janCode || '',
      unit_price:  params.csvPrice,
      unit:        params.csvUnit || '',
      quantity:    1,
      min_order:   1,
      stock_flag:  1,
      tax_type_id: params.taxTypeId || 1,
      set_flag:    params.setFlag || '非表示'
    }, buildJodaiFields_(params.csvKouri, params.csvShiire, params.jodaiType))]
    // view_group_filterはproducts側のみで設定する（product_setsには設定しない・Takashi確定 2026-07-12）
  };

  const step2 = bcartPost('/product_sets', setBody);
  if (!step2.ok) {
    // 自動ロールバック: step1で作成した商品を削除する
    const rollback = bcartDelete('/products/' + createdProductId);
    if (rollback.ok) {
      addHistory({
        userName: params._userName,
        code: params.code || '',
        name: params.productName || '',
        type: '新規登録（ロールバック完了）',
        before: '', after: '商品ID: ' + createdProductId + ' を削除',
        result: '失敗: ' + step2.error
      });
      return { ok: false, error: '登録失敗（自動ロールバック完了）: ' + step2.error };
    } else {
      // ロールバックも失敗した場合は孤立商品IDを返す
      addHistory({
        userName: params._userName,
        code: params.code || '',
        name: params.productName || '',
        type: '新規登録（孤立商品: 手動削除要）',
        before: '', after: '孤立商品ID: ' + createdProductId,
        result: '失敗: ' + step2.error
      });
      return { ok: false, error: step2.error, orphanProductId: createdProductId };
    }
  }

  const createdSetId = step2.data && step2.data.product_sets && step2.data.product_sets[0]
    ? step2.data.product_sets[0].id : null;

  unmarkWip({ code: params.code });

  addHistory({
    userName: params._userName,
    code: params.code || '',
    name: params.productName || '',
    type: '新規登録',
    before: '',
    after: '商品ID: ' + createdProductId + ' / セットID: ' + createdSetId,
    result: '成功'
  });

  return { ok: true, productId: createdProductId, setId: createdSetId };
}

// 既存のBCART商品にセットを追加
function addSetToProduct(params) {
  const setBody = {
    product_sets: [Object.assign({
      product_id:  params.productId,
      product_no:  params.code,
      name:        params.setName,
      jan_code:    params.janCode || '',
      unit_price:  params.csvPrice,
      unit:        params.csvUnit || '',
      quantity:    1,
      min_order:   1,
      stock_flag:  1,
      tax_type_id: params.taxTypeId || 1,
      set_flag:    params.setFlag || '非表示'
    }, buildJodaiFields_(params.csvKouri, params.csvShiire, params.jodaiType))]
    // view_group_filterはproducts側のみで設定する（product_setsには設定しない・Takashi確定 2026-07-12）
  };

  const res = bcartPost('/product_sets', setBody);
  if (!res.ok) {
    addHistory({
      userName: params._userName,
      code: params.code || '',
      name: params.setName || '',
      type: '既存商品にセット追加（失敗）',
      before: '', after: '',
      result: '失敗: ' + res.error
    });
    return res;
  }

  const createdSetId = res.data && res.data.product_sets && res.data.product_sets[0]
    ? res.data.product_sets[0].id : null;

  unmarkWip({ code: params.code });

  addHistory({
    userName: params._userName,
    code: params.code || '',
    name: params.setName || '',
    type: '既存商品にセット追加',
    before: '',
    after: '商品ID: ' + params.productId + ' / セットID: ' + createdSetId,
    result: '成功'
  });

  return { ok: true, setId: createdSetId };
}

// 複数商品セットを紐付けた新規BCART商品を一括登録
function bulkRegisterProduct(params) {
  const tagResult = normalizeDraftProductTag_(params.productTag);
  if (!tagResult.ok) return tagResult;
  let campaignOptions = null;
  if (params.campaignDraft === true) {
    try { campaignOptions = (params.sets || []).map(s => campaignSetOptions_(s, params.sets)); }
    catch (error) { return {ok: false, error: error.message}; }
    if (!campaignOptions.length) return {ok: false, error: 'セットがありません'};
  }
  const productBody = {
    products: [Object.assign({
      name:        params.productName,
      category_id: params.categoryId,
      flag:        params.campaignDraft === true ? '非表示' : (params.productFlag || '非表示'),
      feature_id1: params.featureId1 || null,
      feature_id2: params.featureId2 || null,
      feature_id3: params.featureId3 || null
    }, (params.viewGroupFilter ? { view_group_filter: params.viewGroupFilter } : {}),
      (params.productTag !== undefined ? { tag: tagResult.tag } : {}))]
  };

  const step1 = bcartPost('/products', productBody);
  if (!step1.ok) {
    addHistory({
      userName: params._userName,
      code: (params.sets || []).map(s => s.code).join(','),
      name: params.productName,
      type: '一括新規登録（商品作成失敗）',
      before: '', after: '', result: '失敗: ' + step1.error
    });
    return step1;
  }

  const createdProductId = step1.data && step1.data.products && step1.data.products[0]
    ? step1.data.products[0].id : null;
  if (!createdProductId) {
    return { ok: false, error: '商品IDが取得できませんでした' };
  }

  // 各セットを順次登録
  const sets = params.sets || [];
  const results = [];
  let successCount = 0;

  for (const [setIndex, s] of sets.entries()) {
    const setBody = {
      product_sets: [Object.assign({
        product_id:  createdProductId,
        product_no:  s.code,
        name:        s.setName,
        jan_code:    s.janCode || '',
        unit_price:  s.csvPrice,
        unit:        s.csvUnit || '',
        quantity:    1,
        min_order:   1,
        stock_flag:  1,
        tax_type_id: params.taxTypeId || 1,
        set_flag:    params.setFlag || '非表示'
      }, buildJodaiFields_(s.csvKouri, s.csvShiire, params.jodaiType), campaignOptions ? campaignOptions[setIndex] : {})]
      // view_group_filterはproducts側のみで設定する（product_setsには設定しない・Takashi確定 2026-07-12）
    };
    const res = bcartPost('/product_sets', setBody);
    const setId = res.ok && res.data && res.data.product_sets && res.data.product_sets[0]
      ? res.data.product_sets[0].id : null;
    results.push({ code: s.code, ok: res.ok, setId, error: res.ok ? null : (res.error || '') });
    if (res.ok) successCount++;
  }

  // 全セット失敗時はロールバック
  if (successCount === 0 && sets.length > 0) {
    bcartDelete('/products/' + createdProductId);
    const firstError = (results.find(r => !r.ok) || {}).error || '不明';
    addHistory({
      userName: params._userName,
      code: sets.map(s => s.code).join(','),
      name: params.productName,
      type: '一括新規登録（ロールバック完了）',
      before: '', after: '商品ID: ' + createdProductId + ' を削除',
      result: '失敗: 全セット登録失敗（' + firstError + '）'
    });
    return { ok: false, error: '全セットの登録に失敗したため商品を削除しました（' + firstError + '）', results: results };
  }

  // 成功したセットのWIPを解除
  results.filter(r => r.ok).forEach(r => unmarkWip({ code: r.code }));

  addHistory({
    userName: params._userName,
    code: sets.map(s => s.code).join(','),
    name: params.productName,
    type: '一括新規登録',
    before: '',
    after: '商品ID: ' + createdProductId + ' / ' + successCount + '/' + sets.length + 'セット成功',
    result: successCount === sets.length ? '成功' : '一部失敗'
  });

  return { ok: true, productId: createdProductId, results };
}

// ===================== 商品登録ドラフト（AI叩き台作成・フェーズ1） =====================

// 未登録商品の抽出（calcDiffsのunregistered判定と同一基準。ドラフト用に項目を拡張）
// opts.collectExcluded: true を渡すと、除外した商品コード→除外理由 のマップも返す。
// （コード直接指定で「なぜ候補に出ないのか」を呼び出し側へ説明するために使う）
function getUnregisteredForDraft(opts) {
  const collectExcluded = Boolean(opts && opts.collectExcluded);
  const excluded = {};
  const drop_ = (k, reason) => { if (collectExcluded) excluded[k] = reason; };

  const csvData = loadCsvFromDrive();
  if (!csvData.ok) return csvData;
  const bcartSets = bcartGetAll('/product_sets');
  if (!bcartSets.ok) return bcartSets;
  const ignoreMap = getIgnoreMap();

  const bcartSetMap = {};
  bcartSets.data.forEach(s => { bcartSetMap[s.product_no] = s; });

  const rows = [];
  csvData.rows.forEach(row => {
    const code = row['コード'];
    if (!code) return;
    const codeKey = String(parseInt(code, 10) || code);
    if (bcartSetMap[codeKey]) { drop_(codeKey, 'BCARTに登録済み'); return; }
    if (ignoreMap[codeKey]) { drop_(codeKey, '対応不要マーク済み'); return; }
    const isDiscontinued = row['廃番'] === '1' || row['廃番'] === 'TRUE' || row['廃番'] === '廃番';
    if (isDiscontinued) { drop_(codeKey, '廃番'); return; }
    if ((row['在庫有無'] || '') !== 'する') { drop_(codeKey, '在庫有無が「する」以外（' + (row['在庫有無'] || '空欄') + '）'); return; }  // 差異一覧のデフォルトフィルターに合わせる（HANDOVER.md 差異検出除外ルール）
    const price = parseFloat(String(row['売上単価'] || '').replace(/,/g, '')) || 0;
    if (!price) { drop_(codeKey, '売上単価が0円'); return; }

    rows.push({
      code: codeKey,
      name: row['商品名'] || row['略称'] || '',
      kana: row['かな'] || '',
      ryakusho: row['略称'] || '',
      unit: (row['単位名'] || '').trim(),
      supplierCd: (row['仕入先CD'] || '').trim(),
      supplierName: row['仕入先名'] || '',
      price: price,
      kouri: parseFloat(String(row['定価１'] || row['定価1'] || '').replace(/,/g, '')) || 0,
      shiire: parseFloat(String(row['仕入単価'] || '').replace(/,/g, '')) || 0,
      jan: (row['JANCD'] || '').trim(),
      lastSaleKey: lastSaleDateKey_(row['最終売上日']),
      stockManagement: row['在庫有無'] || ''
    });
  });

  return { ok: true, rows: rows, excluded: excluded };
}

// 最終売上日をYYYYMMDD文字列に正規化（比較・ソート用）。不明/実績なしはnull。
// ⚠️ 商品.CSVでの実際の表記は未検証（設計書§7-9）。同源データのsales-dbはYYYYMMDD8桁・実績なしは00000000。
// スラッシュ/ハイフン区切りにもフォールバック対応するが、デプロイ後に実データで要検証。
function lastSaleDateKey_(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return null;
  if (/^\d{8}$/.test(s)) return s === '00000000' ? null : s;
  const m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) {
    const key = m[1] + ('0' + m[2]).slice(-2) + ('0' + m[3]).slice(-2);
    return key === '00000000' ? null : key;
  }
  return null;
}

function dateKeyDaysAgo_(days) {
  const d = new Date(Date.now() - days * 24 * 60 * 60 * 1000);
  return '' + d.getFullYear() + ('0' + (d.getMonth() + 1)).slice(-2) + ('0' + d.getDate()).slice(-2);
}

function dateKeyToSlash_(key) {
  if (!key) return '';
  return key.slice(0, 4) + '/' + key.slice(4, 6) + '/' + key.slice(6, 8);
}

// getDraftSupplierSummary — 仕入先別の未登録件数サマリー（バッチ計画用）
function getDraftSupplierSummary() {
  const data = getUnregisteredForDraft();
  if (!data.ok) return data;

  const cutoff1y = dateKeyDaysAgo_(365);
  const cutoff2y = dateKeyDaysAgo_(730);
  const bySupplier = {};

  data.rows.forEach(r => {
    const key = r.supplierCd || '(不明)';
    if (!bySupplier[key]) {
      bySupplier[key] = { supplierCd: r.supplierCd, supplierName: r.supplierName, countWithin1y: 0, countWithin2y: 0, countNoSale: 0, countTotal: 0 };
    }
    bySupplier[key].countTotal++;
    if (r.lastSaleKey && r.lastSaleKey >= cutoff1y) bySupplier[key].countWithin1y++;
    if (r.lastSaleKey && r.lastSaleKey >= cutoff2y) bySupplier[key].countWithin2y++;
    if (!r.lastSaleKey) bySupplier[key].countNoSale++;  // 売上履歴なし＝新商品が埋もれていないかの目印
  });

  const suppliers = Object.keys(bySupplier).map(k => bySupplier[k])
    .sort((a, b) => b.countWithin1y - a.countWithin1y);

  return { ok: true, totalUnregistered: data.rows.length, suppliers: suppliers };
}

// getDraftCandidates — ドラフト対象候補の取得
//
// 絞り込みは3モード。codes（コード直接指定）> wipOnly（作業中のみ）> supplierCd＋最終売上日 の優先順で判定する。
//
// ⚠️ 2026-09-07 修正（v2.30.0）: 以前は「最終売上日が無い商品」を lastSaleWithinDays の指定に
//    関係なく必ず除外していた（`if (!r.lastSaleKey || r.lastSaleKey < cutoff) return false;`）。
//    そのため差異一覧には未登録として出るのにドラフト候補には出ない商品が約160件あり、
//    まだ一度も売れていない新商品ほどこの穴に落ちていた（実例: 発売前の新商品3件が候補に出ず、
//    手作業での確認が必要になった）。最終売上日は「並び替えの基準」であって「除外条件」ではない。
//    売上履歴なしは既定で含め、limitに埋もれないよう先頭に並べる（excludeNoSale:true で従来動作）。
function getDraftCandidates(params) {
  // 既存認証の12680限定読取監査。任意コード/検索/保存へ権限を広げない。
  if (Object.prototype.hasOwnProperty.call(params, 'bridge12680Audit')) {
    if (params.bridge12680Audit !== true || bridgeStable_(params.codes) !== bridgeStable_([bridgeReadScope_().code]) || params.supplierCd !== bridgeReadScope_().supplierCd) bridgeFail_('TARGET_MISMATCH');
    try { return bridge12680Audit_(); } catch (error) { return { ok: false, error: bridgeSafeError_(error) }; }
  }
  const wantCodes = Array.isArray(params.codes) && params.codes.length > 0;
  const data = getUnregisteredForDraft({ collectExcluded: wantCodes });
  if (!data.ok) return data;

  const limit = params.limit || 50;
  const offset = params.offset || 0;
  // 突合キーの正規化（先頭ゼロ差を吸収）。getUnregisteredForDraft の codeKey と同じ作法。
  const normalizeCode_ = v => {
    const s = String(v == null ? '' : v).trim();
    if (!s) return '';
    const n = parseInt(s, 10);
    return String(isNaN(n) ? s : (n || s));
  };

  let mode, filtered;
  const notFound = [];

  if (wantCodes) {
    mode = 'codes';
    const want = {};
    params.codes.forEach(c => { const k = normalizeCode_(c); if (k) want[k] = true; });
    const hit = {};
    filtered = data.rows.filter(r => {
      if (!want[r.code]) return false;
      hit[r.code] = true;
      return true;
    });
    // 指定されたのに候補に無いコードは、理由を添えて返す（呼び出し側が原因を推測しなくて済むように）
    Object.keys(want).forEach(k => {
      if (!hit[k]) notFound.push({ code: k, reason: data.excluded[k] || 'CSVに該当コードが存在しない' });
    });
  } else if (params.wipOnly) {
    mode = 'wipOnly';
    const wipKeys = {};
    Object.keys(getWipMap()).forEach(k => { const n = normalizeCode_(k); if (n) wipKeys[n] = true; });
    filtered = data.rows.filter(r => wipKeys[r.code]);
  } else {
    mode = 'supplier';
    const supplierCd = params.supplierCd != null ? String(params.supplierCd).trim() : '';
    const cutoff = params.lastSaleWithinDays ? dateKeyDaysAgo_(params.lastSaleWithinDays) : null;
    filtered = data.rows.filter(r => {
      if (supplierCd && r.supplierCd !== supplierCd) return false;
      if (!r.lastSaleKey) return !params.excludeNoSale;  // 売上履歴なしは既定で含める
      if (cutoff && r.lastSaleKey < cutoff) return false;
      return true;
    });
  }

  // 売上履歴なしを先頭 → 以降は最終売上日の新しい順。
  // （末尾に置くと limit の外に出て永久に届かないため。新商品は登録の必要度が高い）
  filtered.sort((a, b) => {
    if (!a.lastSaleKey && !b.lastSaleKey) return String(a.code).localeCompare(String(b.code));
    if (!a.lastSaleKey) return -1;
    if (!b.lastSaleKey) return 1;
    return b.lastSaleKey.localeCompare(a.lastSaleKey);
  });

  const page = filtered.slice(offset, offset + limit);

  return {
    ok: true,
    mode: mode,
    total: filtered.length,
    noSaleCount: filtered.filter(r => !r.lastSaleKey).length,
    notFound: notFound,
    candidates: page.map(r => ({
      code: r.code, name: r.name, kana: r.kana, ryakusho: r.ryakusho,
      unit: r.unit, supplierCd: r.supplierCd, supplierName: r.supplierName,
      price: r.price, kouri: r.kouri, shiire: r.shiire, jan: r.jan,
      lastSaleDate: dateKeyToSlash_(r.lastSaleKey),
      stockManagement: r.stockManagement
    }))
  };
}

// getRegisteredExamples — シリーズ推定用のfew-shot教師データ（既存の登録実績）
function getRegisteredExamples(params) {
  const supplierCd = params.supplierCd != null ? String(params.supplierCd).trim() : '';
  const maxProducts = params.maxProducts || 80;

  const csvData = loadCsvFromDrive();
  if (!csvData.ok) return csvData;
  const codeToSupplier = {};
  csvData.rows.forEach(row => {
    const code = row['コード'];
    if (!code) return;
    const key = String(parseInt(code, 10) || code);
    codeToSupplier[key] = (row['仕入先CD'] || '').trim();
  });

  const productsRes = bcartGetAll('/products');
  if (!productsRes.ok) return productsRes;
  Utilities.sleep(500);
  const setsRes = bcartGetAll('/product_sets');
  if (!setsRes.ok) return setsRes;

  const productMap = {};
  productsRes.data.forEach(p => { productMap[p.id] = p; });

  const setsByProduct = {};
  setsRes.data.forEach(s => {
    const pid = String(s.product_id);
    if (!setsByProduct[pid]) setsByProduct[pid] = [];
    setsByProduct[pid].push(s);
  });

  let matchedIds = [];
  if (supplierCd) {
    matchedIds = Object.keys(setsByProduct).filter(pid =>
      setsByProduct[pid].some(s => codeToSupplier[String(parseInt(s.product_no, 10) || s.product_no)] === supplierCd)
    );
  }

  let fallback = false;
  if (matchedIds.length === 0) {
    fallback = true;
    matchedIds = Object.keys(setsByProduct).filter(pid => setsByProduct[pid].length > 1);
  }

  matchedIds.sort((a, b) => setsByProduct[b].length - setsByProduct[a].length);
  matchedIds = matchedIds.slice(0, maxProducts);

  const examples = matchedIds.map(pid => {
    const p = productMap[pid] || {};
    return {
      productId: Number(pid),
      productName: p.name || '',
      categoryId: p.category_id || null,
      featureIds: [p.feature_id1 || null, p.feature_id2 || null, p.feature_id3 || null],
      sets: setsByProduct[pid].map(s => ({ setId: s.id, productNo: s.product_no, setName: s.name }))
    };
  });

  const categoriesRes = getCategories();

  return {
    ok: true,
    examples: examples,
    categories: categoriesRes.ok ? categoriesRes.categories : [],
    fallback: fallback
  };
}

// saveDrafts — ドラフト保存（登録ドラフト／登録ドラフト_セットシートへ書き込み。部分保存はしない）
// 商品特徴: 本人提示のBカート管理画面の識別文字列と表示名を対応付ける。
// 商品特徴の定義一覧を取得するAPIはないため、この一覧を唯一の定義として画面へ返す。
const DRAFT_PRODUCT_TAGS = [
  { code: 'new', name: '新着' }, { code: 'recommend', name: 'おすすめ' },
  { code: 'limited', name: '限定商品' }, { code: 'toriyose', name: '取り寄せ品' },
  { code: 'zaikokagiri', name: '在庫限り' }, { code: 'salon', name: '導入サロン限定' },
  { code: 'sale', name: 'セール中' }, { code: 'gyomu', name: '業務用' },
  { code: 'yoyaku', name: '予約受付' }, { code: 'gentei', name: '数量限定' }
];

function normalizeDraftProductTag_(value) {
  if (value == null || value === '') return { ok: true, tag: '' };
  if (typeof value !== 'string') return { ok: false, error: '商品特徴の形式が正しくありません' };
  const codes = Array.from(new Set(value.split(',').map(s => s.trim()).filter(Boolean)));
  if (codes.some(code => !DRAFT_PRODUCT_TAGS.some(t => t.code === code))) {
    return { ok: false, error: '未対応の商品特徴があります。選択を確認してください' };
  }
  const tag = DRAFT_PRODUCT_TAGS.filter(t => codes.includes(t.code)).map(t => t.code).join(',');
  // 公式products API仕様のtag最大桁数を事前に検査し、親だけ残る登録失敗を避ける。
  if (tag.length > 21) return { ok: false, error: '商品特徴の組み合わせがBカートの制限を超えています。選択を減らしてください' };
  return { ok: true, tag: tag };
}

function draftProductTagColumn_(sheet, create) {
  // 旧21列のシートは読取時に移行しない。追加列は明示的な移行関数で用意する。
  const header = sheet.getLastColumn() >= 22 ? String(sheet.getRange(1, 22).getValue() || '').trim() : '';
  if (header && header !== 'product_tag') throw new Error('DATA_SCHEMA_ERROR');
  if (!header && create) throw new Error('DATA_SCHEMA_ERROR');
  return header || create ? 22 : null;
}

function saveDraftsUnlocked_(params, internalCapability) {
  const drafts = params.drafts || [];
  if (drafts.length === 0) return { ok: false, error: '保存するドラフトがありません' };
  for (const d of drafts) {
    if (d.draftType === 'add_to_existing') continue;
    const tagResult = normalizeDraftProductTag_(d.productTag);
    if (!tagResult.ok) return tagResult;
  }

  const parentSheet = getOrCreateSheet(SHEET_DRAFT);
  const setSheet = getOrCreateSheet(SHEET_DRAFT_SETS);
  draftProductTagColumn_(parentSheet, true);

  const parentRows = apiReadFull_(parentSheet);
  const parentStatusById = {};
  for (let i = 1; i < parentRows.length; i++) {
    if (parentRows[i][0]) parentStatusById[parentRows[i][0]] = parentRows[i][1];
  }

  // 重複ガード: 既存の下書き/承認/登録済ドラフトに含まれるcodeを収集
  const existingSetRows = apiReadFull_(setSheet);
  const activeCodes = {};
  for (let i = 1; i < existingSetRows.length; i++) {
    const draftId = existingSetRows[i][0];
    const code = existingSetRows[i][1];
    if (!draftId || !code) continue;
    const status = parentStatusById[draftId];
    if (status === '下書き' || status === '承認' || status === '登録済') {
      activeCodes[String(code)] = draftId;
    }
  }

  // 本日分の既存連番の最大値を取得
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
  let maxSeq = 0;
  for (let i = 1; i < parentRows.length; i++) {
    const id = String(parentRows[i][0] || '');
    if (id.indexOf('D' + todayStr + '-') === 0) {
      const seq = parseInt(id.split('-')[1], 10);
      if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
    }
  }

  const nowStr = new Date().toLocaleString('ja-JP');
  const savedIds = [];
  const skipped = [];
  const supplierNames = {};
  let savedCount = 0;

  drafts.forEach(d => {
    const sets = d.sets || [];
    if (sets.length === 0) {
      skipped.push({ code: '', reason: 'セットが指定されていません' });
      return;
    }
    const conflictCode = sets.map(s => s.code).find(c => activeCodes[String(c)]);
    if (conflictCode) {
      skipped.push({ code: conflictCode, reason: '既存ドラフト' + activeCodes[String(conflictCode)] + 'に含まれるためスキップ' });
      return;
    }

    maxSeq++;
    const draftId = 'D' + todayStr + '-' + ('00' + maxSeq).slice(-3);
    if (internalCapability === BMALL_BRIDGE_SAVE_CAPABILITY_) {
      if (maxSeq > 999) bridgeFail_('DAILY_ID_EXHAUSTED_NO_RESEND');
      bridgeClaimDraftIdBeforeAppend_(draftId);
    }

    parentSheet.appendRow([
      draftId, '下書き', d.draftType || 'new_product', d.targetProductId || '',
      d.productName || '', d.categoryId || '',
      d.featureId1 || '', d.featureId2 || '', d.featureId3 || '',
      d.description || '', d.confidence || '', d.reasoning || '',
      (d.refUrls || []).join('\n'), d.supplierCd || '', d.supplierName || '',
      nowStr, '', '',
      // 19-21列目: jodai_type / tax_type_id は空欄なら画面側の既定値で表示される。
      // view_group_restricted は明示的に false を渡したときだけOFF（既定はON）。
      d.jodaiType || '', d.taxTypeId || '',
      d.viewGroupRestricted === false ? false : true,
      d.draftType === 'add_to_existing' ? '' : normalizeDraftProductTag_(d.productTag).tag
    ]);

    sets.forEach(s => {
      setSheet.appendRow([
        draftId, s.code || '', s.setName || '', s.jan || '',
        s.unitPrice || '', s.jodai || '', s.shiire || '', s.unit || '',
        s.lastSaleDate || ''
      ]);
      activeCodes[String(s.code)] = draftId;
    });

    savedIds.push(draftId);
    savedCount++;
    if (d.supplierName) supplierNames[d.supplierName] = true;
  });

  if (savedCount > 0 && internalCapability !== BMALL_BRIDGE_SAVE_CAPABILITY_) {
    const webhook = PropertiesService.getScriptProperties().getProperty('LINEWORKS_WEBHOOK');
    if (webhook) {
      const supplierLabel = Object.keys(supplierNames).join('、') || '不明';
      try {
        apiFetch_(webhook, {
          method: 'post',
          contentType: 'application/json',
          payload: JSON.stringify({ content: `【BCART登録ドラフト】${savedCount}件保存（仕入先: ${supplierLabel}）\nレビューをお願いします。` }),
          muteHttpExceptions: true
        });
      } catch (e) {
        Logger.log('LINE WORKS通知エラー: ' + e);
      }
    }
  }

  return { ok: true, saved: savedCount, skipped: skipped, draftIds: savedIds };
}

// ===================== 登録ドラフト（フェーズ2: レビュー・登録実行。すべてポータルセッション認証） =====================

// 登録ドラフト列インデックス(0始まり): 0 draft_id / 1 status / 2 draft_type / 3 target_product_id /
// 4 product_name / 5 category_id / 6-8 feature_id1-3 / 9 description / 10 confidence / 11 reasoning /
// 12 ref_urls / 13 supplier_cd / 14 supplier_name / 15 created_at / 16 reviewed_at / 17 registered_product_id /
// 18 jodai_type / 19 tax_type_id / 20 view_group_restricted / 21 product_tag（任意の追加列）

// 美容師限定表示フラグの読み出し。
// ⚠️ Sheetsは setValue('TRUE'/'FALSE') を真偽値へ自動変換するため、セルには boolean と文字列が混在しうる。
// 旧実装は `r[20] !== 'FALSE'` で判定しており、boolean false が true 扱いになって「OFFが保存できない」不具合になっていた。
// 未設定(空セル)の既存ドラフトは従来どおり既定ONとする。
function parseViewGroupRestricted(v) {
  if (v === true || v === false) return v;
  const s = String(v == null ? '' : v).trim().toUpperCase();
  if (s === 'FALSE' || s === '0' || s === 'NO') return false;
  return true;
}

function getDrafts(params) {
  const status = params.status !== undefined ? params.status : '下書き';
  const supplierCd = params.supplierCd != null ? String(params.supplierCd) : '';

  const parentSheet = getOrCreateSheet(SHEET_DRAFT);
  const tagColumn = draftProductTagColumn_(parentSheet, false);
  const parentRows = apiReadFull_(parentSheet);
  const setRows = apiReadFull_(getOrCreateSheet(SHEET_DRAFT_SETS));

  const setsByDraft = {};
  for (let i = 1; i < setRows.length; i++) {
    const r = setRows[i];
    if (!r[0]) continue;
    if (!setsByDraft[r[0]]) setsByDraft[r[0]] = [];
    setsByDraft[r[0]].push({
      code: String(r[1]), setName: r[2], jan: String(r[3] || ''), unitPrice: r[4], jodai: r[5], shiire: r[6], unit: r[7], lastSaleDate: r[8], quantity: r[9] || 1, stockFlag: r[10], stockParentJson: r[11] || "", stock: r[12], campaignRole: r[13] || ""
    });
  }

  const drafts = [];
  for (let i = 1; i < parentRows.length; i++) {
    const r = parentRows[i];
    if (!r[0]) continue;
    if (status && r[1] !== status) continue;
    if (supplierCd && String(r[13]) !== supplierCd) continue;
    drafts.push({
      draftId: r[0], status: r[1], draftType: r[2], targetProductId: r[3] || null,
      productName: r[4], categoryId: r[5] || null,
      featureId1: r[6] || null, featureId2: r[7] || null, featureId3: r[8] || null,
      description: r[9], confidence: r[10], reasoning: r[11],
      refUrls: r[12] ? String(r[12]).split('\n').filter(Boolean) : [],
      supplierCd: r[13], supplierName: r[14],
      createdAt: r[15], reviewedAt: r[16] || '', registeredProductId: r[17] || null,
      jodaiType: r[18] || '', taxTypeId: r[19] || null,
      viewGroupRestricted: parseViewGroupRestricted(r[20]),
      productTag: tagColumn ? String(r[21] || '') : '',
      sets: setsByDraft[r[0]] || []
    });
  }
  drafts.sort((a, b) => b.draftId.localeCompare(a.draftId));

  return { ok: true, drafts: drafts, productTags: tagColumn ? DRAFT_PRODUCT_TAGS : null };
}

function updateDraft(params) {
  const sheet = getOrCreateSheet(SHEET_DRAFT);
  const rows = apiReadFull_(sheet);
  let rowIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === params.draftId) { rowIdx = i + 1; break; }
  }
  if (rowIdx === -1) return { ok: false, error: 'draftIdが見つかりません' };
  let productTag;
  if (params.productTag !== undefined) {
    if (rows[rowIdx - 1][2] === 'add_to_existing') return { ok: false, error: '既存商品の商品特徴はこのドラフトでは変更できません' };
    const tagResult = normalizeDraftProductTag_(params.productTag);
    if (!tagResult.ok) return tagResult;
    productTag = tagResult.tag;
    draftProductTagColumn_(sheet, true);
  }

  if (productTag !== undefined) sheet.getRange(rowIdx, 22).setValue(productTag);
  if (params.productName !== undefined) sheet.getRange(rowIdx, 5).setValue(params.productName);
  if (params.categoryId !== undefined) sheet.getRange(rowIdx, 6).setValue(params.categoryId);
  if (params.featureId1 !== undefined) sheet.getRange(rowIdx, 7).setValue(params.featureId1);
  if (params.featureId2 !== undefined) sheet.getRange(rowIdx, 8).setValue(params.featureId2);
  if (params.featureId3 !== undefined) sheet.getRange(rowIdx, 9).setValue(params.featureId3);
  if (params.description !== undefined) sheet.getRange(rowIdx, 10).setValue(params.description);
  if (params.jodaiType !== undefined) sheet.getRange(rowIdx, 19).setValue(params.jodaiType);
  if (params.taxTypeId !== undefined) sheet.getRange(rowIdx, 20).setValue(params.taxTypeId);
  // 文字列ではなく真偽値で書く（Sheetsの自動変換に依存しない）
  if (params.viewGroupRestricted !== undefined) sheet.getRange(rowIdx, 21).setValue(params.viewGroupRestricted === true);

  if (params.sets) {
    const setSheet = getOrCreateSheet(SHEET_DRAFT_SETS);
    const setRows = apiReadFull_(setSheet);
    for (let i = setRows.length; i >= 2; i--) {
      if (setRows[i - 1][0] === params.draftId) setSheet.deleteRow(i);
    }
    params.sets.forEach(s => {
      const setRow = [params.draftId, String(s.code || ''), s.setName || '', String(s.jan || ''), s.unitPrice || '', s.jodai || '', s.shiire || '', s.unit || '', s.lastSaleDate || ''];
      // キャンペーンだけ入数・在庫・購入/無料特典区分を保持する。
      if (rows[rowIdx - 1][2] === 'campaign_product') {
        setRow.push(s.quantity, s.stockFlag, s.stockParentJson || '', s.stock, s.campaignRole || '');
      }
      setSheet.appendRow(setRow);
    });
  }

  addHistory({ userName: params._userName, code: '', name: params.draftId, type: '登録ドラフト編集', before: '', after: '', result: '成功' });
  return { ok: true };
}

// 承認＝登録実行。CSV最新値で価格をリフレッシュし、シートの現在値を正として非表示登録する

// 認証は既存approveDraftのポータル権限を使用。AI用キーの許可操作を増やさない。
function campaignSetOptions_(set, allSets) {
  const quantity = Number(set.quantity);
  const price = Number(set.csvPrice), cost = Number(set.csvShiire);
  const role = String(set.campaignRole || '');
  if (!['', 'purchase', 'gift'].includes(role)) throw new Error('購入・無料特典の区分が不正です');
  const gift = role === 'gift';
  if (!Number.isInteger(quantity) || quantity < 1 || quantity > 255 ||
      !Number.isFinite(price) || price < 0 || !Number.isFinite(cost) || cost < 0 || (!gift && price < cost)) {
    throw new Error('キャンペーンの価格・原価・入数が不正です');
  }
  let giftFields = {};
  if (gift) {
    // 無料特典だけの登録や、特典区分を使った有料品の原価割れ登録は認めない。
    const code = String(set.code || '').trim().replace(/^0+(?=\d)/, '');
    const purchases = (Array.isArray(allSets) ? allSets : []).filter(s =>
      String(s.campaignRole || '') !== 'gift' &&
      String(s.code || '').trim().replace(/^0+(?=\d)/, '') === code);
    const purchase = purchases.length === 1 ? purchases[0] : null;
    if (!code || price !== 0 || quantity !== 1 || !purchase ||
        Number(purchase.quantity) !== 1 || !Number.isFinite(Number(purchase.csvPrice)) ||
        Number(purchase.csvPrice) <= 0 || Number(purchase.csvPrice) < cost ||
        Number(purchase.csvShiire) !== cost) {
      throw new Error('無料特典は同じ実原価・品番の購入用商品と組み合わせ、0円・入数1で登録してください');
    }
    // 価格グループ1/10へ上代・原価が販売価格として入るのを防ぐ。実原価はドラフトに保持する。
    giftFields = {group_price: {'1': {fixed_price: 0}, '10': {fixed_price: 0}}};
  }
  const flag = Number(set.stockFlag);
  if (flag === 0) {
    const stock = Number(set.stock);
    if (!Number.isInteger(stock) || stock < 0) throw new Error('初期在庫が不正です');
    return Object.assign({quantity: quantity, stock_flag: 0, stock: stock}, giftFields);
  }
  if (flag !== 100) throw new Error('キャンペーンの在庫無制限は許可しません');
  let parent;
  try {parent = JSON.parse(set.stockParentJson || '');} catch (_) {throw new Error('共有在庫の形式が不正です');}
  if (!parent || Array.isArray(parent) || typeof parent !== 'object' || !Object.keys(parent).length ||
      Object.keys(parent).some(id => !/^[1-9]\d*$/.test(id) || !Number.isInteger(parent[id]) || parent[id] < 1)) {
    throw new Error('共有在庫の参照先・数量が不正です');
  }
  return Object.assign({quantity: quantity, stock_flag: 100, stock_parent: parent}, giftFields);
}

function approveDraft(params) {
  const parentSheet = getOrCreateSheet(SHEET_DRAFT);
  const parentRows = apiReadFull_(parentSheet);
  let rowIdx = -1, draft = null;
  for (let i = 1; i < parentRows.length; i++) {
    if (parentRows[i][0] === params.draftId) { rowIdx = i + 1; draft = parentRows[i]; break; }
  }
  if (rowIdx === -1) return { ok: false, error: 'draftIdが見つかりません' };
  if (draft[1] !== '下書き') return { ok: false, error: 'このドラフトは下書き状態ではありません（status: ' + draft[1] + '）' };

  const tagColumn = draftProductTagColumn_(parentSheet, false);
  const tagResult = normalizeDraftProductTag_(draft[2] === 'add_to_existing' || !tagColumn ? '' : draft[21]);
  if (!tagResult.ok) return tagResult;
  const setRows = apiReadFull_(getOrCreateSheet(SHEET_DRAFT_SETS));
  const campaign = draft[2] === 'campaign_product';
  const rawSets = [];
  for (let i = 1; i < setRows.length; i++) {
    if (setRows[i][0] === params.draftId) {
      // Sheetsが数値化した値をBCART API用に文字列へ正規化（product_no/jan_codeは文字列型必須。数値のまま送ると422になる）
      rawSets.push({
        code: String(setRows[i][1]), setName: String(setRows[i][2] || ''), janCode: String(setRows[i][3] || ''),
        csvPrice: campaign ? Number(setRows[i][4]) : (Number(setRows[i][4]) || 0), csvKouri: Number(setRows[i][5]) || 0,
        csvShiire: campaign ? Number(setRows[i][6]) : (Number(setRows[i][6]) || 0), csvUnit: String(setRows[i][7] || ''),
        quantity: setRows[i][9], stockFlag: setRows[i][10], stockParentJson: setRows[i][11] || '', stock: setRows[i][12], campaignRole: String(setRows[i][13] || '')
      });
    }
  }
  if (rawSets.length === 0) return { ok: false, error: 'セットが登録されていません' };

  // CSV最新値でのリフレッシュ（ドラフト保存後に販売管理側で価格改定された場合の取りこぼし防止）
  const notes = [];
  if (campaign) {
    // 外部書込の前に全セットを検証。失敗時はBカートへ要求しない。
    try { rawSets.forEach(s => campaignSetOptions_(s, rawSets)); }
    catch (error) { return {ok: false, error: error.message}; }
  }
  let sets = rawSets;
  const csvData = campaign ? {ok: false} : loadCsvFromDrive();
  if (csvData.ok) {
    const csvMap = {};
    csvData.rows.forEach(row => {
      const code = row['コード'];
      if (!code) return;
      csvMap[String(parseInt(code, 10) || code)] = row;
    });
    sets = rawSets.map(s => {
      const row = csvMap[String(parseInt(s.code, 10) || s.code)];
      if (!row) {
        notes.push('code ' + s.code + ': CSVに見つからないためドラフト保存時の値のまま登録');
        return s;
      }
      const freshPrice  = parseFloat(String(row['売上単価'] || '').replace(/,/g, '')) || 0;
      const freshKouri  = parseFloat(String(row['定価１'] || row['定価1'] || '').replace(/,/g, '')) || 0;
      const freshShiire = parseFloat(String(row['仕入単価'] || '').replace(/,/g, '')) || 0;
      const freshJan    = (row['JANCD'] || '').trim();
      const freshUnit   = (row['単位名'] || '').trim();

      if (freshPrice && freshPrice !== s.csvPrice) notes.push('code ' + s.code + ': 売価 ' + s.csvPrice + '→' + freshPrice + '円（CSV最新値）');
      if (freshKouri !== s.csvKouri) notes.push('code ' + s.code + ': 上代 ' + s.csvKouri + '→' + freshKouri + '円（CSV最新値）');
      if (freshShiire && freshShiire !== s.csvShiire) notes.push('code ' + s.code + ': 仕入 ' + s.csvShiire + '→' + freshShiire + '円（CSV最新値）');

      return {
        code: s.code, setName: s.setName,
        janCode: freshJan || s.janCode,
        csvPrice: freshPrice || s.csvPrice,
        csvKouri: freshKouri,
        csvShiire: freshShiire || s.csvShiire,
        csvUnit: freshUnit || s.csvUnit
      };
    });
  } else if (campaign) {
    notes.push('キャンペーン確定価格・入数で非表示登録');
  } else {
    notes.push('CSV読み込み失敗のためドラフト保存時の値で登録: ' + csvData.error);
  }

  const draftType = draft[2];
  const productName = draft[4];
  const categoryId = draft[5];
  const featureId1 = draft[6] || null, featureId2 = draft[7] || null, featureId3 = draft[8] || null;
  const description = draft[9];
  const jodaiType = draft[18] || null;
  const taxTypeId = draft[19] || null;
  const viewGroupFilter = parseViewGroupRestricted(draft[20]) ? BEAUTY_ONLY_VIEW_GROUP_FILTER : null;

  let productId, results;
  if (draftType === 'add_to_existing') {
    const targetProductId = draft[3];
    results = sets.map(s => {
      const res = addSetToProduct({
        _userName: params._userName, productId: targetProductId, code: s.code, setName: s.setName,
        janCode: s.janCode, csvPrice: s.csvPrice, csvKouri: s.csvKouri, csvShiire: s.csvShiire, csvUnit: s.csvUnit,
        jodaiType: jodaiType, taxTypeId: taxTypeId, setFlag: '表示'
        // add_to_existingは既存商品自体のview_group_filterを変更しない（product_setsには設定しない方針）
      });
      return { code: s.code, ok: res.ok, setId: res.setId || null, error: res.ok ? null : res.error };
    });
    productId = Number(targetProductId);
  } else {
    const bulkRes = bulkRegisterProduct({
      _userName: params._userName, productName: productName, categoryId: categoryId,
      featureId1: featureId1, featureId2: featureId2, featureId3: featureId3,
      productFlag: '非表示', setFlag: '表示', jodaiType: jodaiType, taxTypeId: taxTypeId,
      viewGroupFilter: viewGroupFilter, productTag: tagResult.tag, sets: sets, campaignDraft: campaign
    });
    if (!bulkRes.ok) return Object.assign(bulkRes, { notes: notes });  // 全セット失敗＝ロールバック済み。ドラフトは下書きのまま
    productId = bulkRes.productId;
    results = bulkRes.results;
  }

  const allOk = results.every(r => r.ok);
  if (!allOk) {
    addHistory({
      userName: params._userName, code: sets.map(s => s.code).join(','), name: productName || '',
      type: '登録ドラフト承認（一部失敗）', before: '', after: '商品ID: ' + productId, result: '一部失敗'
    });
    return {
      ok: true, partial: true, productId: productId, results: results, notes: notes,
      message: '一部のセットが登録に失敗しました。ステータスは下書きのままです。BCART管理画面で商品ID ' + productId + ' を確認してください。'
    };
  }

  // description反映（registerProduct/bulkRegisterProduct系はdescriptionを扱わないため追加PATCH）
  let descriptionApplied = true;
  if (description) {
    const descRes = bcartPatch('/products/' + productId, { description: description });
    descriptionApplied = descRes.ok;
    if (!descRes.ok) Logger.log('approveDraft: description PATCH失敗 draftId=' + params.draftId + ' error=' + descRes.error);
  }

  parentSheet.getRange(rowIdx, 2).setValue('登録済');
  parentSheet.getRange(rowIdx, 17).setValue(new Date().toLocaleString('ja-JP'));
  parentSheet.getRange(rowIdx, 18).setValue(productId);

  addHistory({
    userName: params._userName, code: sets.map(s => s.code).join(','), name: productName || '',
    type: '登録ドラフト承認・登録', before: '', after: '商品ID: ' + productId + (notes.length ? '（' + notes.join('；') + '）' : ''), result: '成功'
  });

  return { ok: true, productId: productId, results: results, notes: notes, descriptionApplied: descriptionApplied };
}

// 却下＝対応不要マークへ。以後の候補抽出から自動的に消える
function rejectDraft(params) {
  const parentSheet = getOrCreateSheet(SHEET_DRAFT);
  const rows = apiReadFull_(parentSheet);
  let rowIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === params.draftId) { rowIdx = i + 1; break; }
  }
  if (rowIdx === -1) return { ok: false, error: 'draftIdが見つかりません' };

  const supplierName = rows[rowIdx - 1][14];
  parentSheet.getRange(rowIdx, 2).setValue('却下');
  parentSheet.getRange(rowIdx, 17).setValue(new Date().toLocaleString('ja-JP'));

  const setRows = apiReadFull_(getOrCreateSheet(SHEET_DRAFT_SETS));
  const codes = [];
  for (let i = 1; i < setRows.length; i++) {
    if (setRows[i][0] === params.draftId) codes.push({ code: String(setRows[i][1]), setName: setRows[i][2] });
  }
  codes.forEach(c => {
    markIgnore({ code: c.code, name: c.setName, reason: '登録ドラフト却下: ' + (params.reason || ''), supplier: supplierName });
  });

  addHistory({
    userName: params._userName, code: codes.map(c => c.code).join(','), name: params.draftId,
    type: '登録ドラフト却下', before: '', after: '', result: '成功'
  });
  return { ok: true };
}

// 公開＝表示化（登録済ドラフトのみ。画像アップ完了後にTakashiが押す想定）
function publishDraft(params) {
  const parentSheet = getOrCreateSheet(SHEET_DRAFT);
  const rows = apiReadFull_(parentSheet);
  let rowIdx = -1, draft = null;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === params.draftId) { rowIdx = i + 1; draft = rows[i]; break; }
  }
  if (rowIdx === -1) return { ok: false, error: 'draftIdが見つかりません' };
  if (draft[1] !== '登録済') return { ok: false, error: 'このドラフトは登録済み状態ではありません（status: ' + draft[1] + '）' };

  const draftType = draft[2];
  const registeredProductId = draft[17];
  if (!registeredProductId) return { ok: false, error: '登録済み商品IDが記録されていません' };

  const setRows = apiReadFull_(getOrCreateSheet(SHEET_DRAFT_SETS));
  const codes = [];
  for (let i = 1; i < setRows.length; i++) {
    if (setRows[i][0] === params.draftId) codes.push(String(setRows[i][1]));
  }

  const allSets = bcartGetAll('/product_sets');
  if (!allSets.ok) return allSets;
  const setIdByCode = {};
  allSets.data.forEach(s => { setIdByCode[String(s.product_no)] = s.id; });

  const results = codes.map(code => {
    const setId = setIdByCode[code];
    if (!setId) return { code: code, ok: false, error: 'BCART上にセットが見つかりません' };
    const res = bcartPatch('/product_sets/' + setId, { set_flag: '表示' });
    return { code: code, ok: res.ok, error: res.ok ? null : res.error };
  });

  if (draftType === 'new_product') {
    const productRes = bcartPatch('/products/' + registeredProductId, { flag: '表示' });
    if (!productRes.ok) return { ok: false, error: '親商品の表示化に失敗しました: ' + productRes.error, results: results };
  }

  const allOk = results.every(r => r.ok);
  parentSheet.getRange(rowIdx, 2).setValue('公開済');

  addHistory({
    userName: params._userName, code: codes.join(','), name: draft[4] || '',
    type: '登録ドラフト公開', before: '', after: '商品ID: ' + registeredProductId, result: allOk ? '成功' : '一部失敗'
  });

  return { ok: true, allOk: allOk, results: results };
}

// ===================== 会員取得 =====================
function getMembers() {
  try {
    const token = getBcartToken();
    const allMembers = [];
    let offset = 0;
    const limit = 100;

    while (true) {
      const url = BCART_BASE_URL + '/customers?limit=' + limit + '&offset=' + offset;
      const res = apiFetch_(url, {
        method: 'get',
        headers: { 'Authorization': 'Bearer ' + token, 'Accept': 'application/json' },
        muteHttpExceptions: true
      });
      if (res.getResponseCode() !== 200) {
        Logger.log('getMembers error: ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 200));
        return { ok: false, error: 'BCART_API_ERROR: ' + res.getResponseCode() };
      }
      const parsed = JSON.parse(res.getContentText());
      const page = parsed.customers || parsed.data || (Array.isArray(parsed) ? parsed : null);
      if (!page || !Array.isArray(page) || page.length === 0) break;
      allMembers.push(...page);
      if (page.length < limit) break;
      offset += limit;
      Utilities.sleep(300);
    }

    const members = allMembers.map(m => ({
      id:            String(m.id || ''),
      name:          m.comp_name || m.company_name || m.name || String(m.id || ''),
      ext_id:        String(m.ext_id || ''),
      comp_name:     String(m.comp_name || ''),
      view_group_id: String(m.view_group_id || ''),
      memo:          String(m.memo || ''),
      email:         String(m.email || ''),
      code:          String(m.code || m.customer_no || '')
    })).filter(m => m.id);

    return { ok: true, members: members };
  } catch(e) {
    Logger.log('getMembers error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

// ===================== 商品セットのピンポイント取得（v2.28.0）=====================
// 全件取得（bcartGetAll('/product_sets')は数千件・数秒）を避けるため、
// BCART APIの ids / fields パラメータで必要な分だけ取る。
//
// ⚠️ 安全策: idsが効かずAPIが「全件」を返してくる可能性に備え、
// 返ってきたidが要求外なら「idsが無視された」と判断して全件取得へフォールバックする。
// （黙って別データを掴むより、遅くても正しい方を選ぶ）
const BCART_IDS_CHUNK = 100;

function bcartGetSetsByIds_(setIds, fields) {
  const ids = [...new Set((setIds || []).map(v => String(v).trim()).filter(v => v))];
  if (ids.length === 0) return { ok: true, data: [] };

  const requested = new Set(ids);
  const out = [];
  for (let i = 0; i < ids.length; i += BCART_IDS_CHUNK) {
    const chunk = ids.slice(i, i + BCART_IDS_CHUNK);
    const extra = { ids: chunk.join(',') };
    if (fields) extra.fields = fields;
    const res = bcartGetAll('/product_sets', extra);
    if (!res.ok) return res;

    // idsが無視されていないかの検証
    const unexpected = (res.data || []).some(st => !requested.has(String(st.id)));
    if (unexpected) {
      Logger.log('bcartGetSetsByIds_: idsパラメータが効いていないため全件取得へフォールバック');
      const all = bcartGetAll('/product_sets');
      if (!all.ok) return all;
      return { ok: true, data: all.data.filter(st => requested.has(String(st.id))), fallback: true };
    }
    out.push(...(res.data || []));
  }
  return { ok: true, data: out };
}

// 商品セットID -> 標準価格(unit_price) のマップ。取得できなかったIDは入らない
function buildSetPriceMap_(setIds) {
  const res = bcartGetSetsByIds_(setIds, 'id,unit_price');
  if (!res.ok) return { ok: false, error: res.error };
  const map = {};
  res.data.forEach(st => {
    if (st && st.id !== undefined && st.id !== null) map[String(st.id)] = Number(st.unit_price || 0);
  });
  return { ok: true, map: map };
}

// 会員ID -> 表示名 のマップ。こちらも ids / fields でピンポイントに取る
function buildMemberNameMap_(memberIds) {
  const ids = [...new Set((memberIds || []).map(v => String(v).trim()).filter(v => v))];
  if (ids.length === 0) return { ok: true, map: {} };
  const requested = new Set(ids);
  const map = {};
  for (let i = 0; i < ids.length; i += BCART_IDS_CHUNK) {
    const chunk = ids.slice(i, i + BCART_IDS_CHUNK);
    const res = bcartGetAll('/customers', { ids: chunk.join(','), fields: 'id,comp_name,name,ext_id' });
    if (!res.ok) return { ok: false, error: res.error };
    const unexpected = (res.data || []).some(m => !requested.has(String(m.id)));
    if (unexpected) {
      Logger.log('buildMemberNameMap_: idsパラメータが効いていないためgetMembers()へフォールバック');
      const all = getMembers();
      if (!all.ok) return { ok: false, error: all.error };
      const m2 = {};
      all.members.forEach(m => {
        if (requested.has(String(m.id))) m2[String(m.id)] = { name: m.comp_name || m.name || String(m.id), ext_id: m.ext_id || '' };
      });
      return { ok: true, map: m2, fallback: true };
    }
    (res.data || []).forEach(m => {
      map[String(m.id)] = { name: m.comp_name || m.name || String(m.id), ext_id: String(m.ext_id || '') };
    });
  }
  return { ok: true, map: map };
}

// ===================== 商品セット検索（v2.27.0: 横断検索）=====================
// 商品セット名だけでなく、親商品名・特集名にもキーワードを当てて商品セットを返す。
// 「商品名では引っかかるのにセット名では引っかからない」問題への対応。
// どの項目で一致したかを match_by に入れて返し、画面側で理由を表示できるようにする。
const SEARCH_SET_LIMIT = 80;

function searchProductSets(params) {
  const keyword = (params.keyword || '').toLowerCase().trim();
  if (!keyword) return { ok: false, error: 'キーワードを入力してください' };

  const sets = bcartGetAll('/product_sets');
  if (!sets.ok) return sets;

  // 親商品（商品名・特集ID）。取得に失敗してもセット名検索だけは動かす
  const productById = {};
  try {
    const prods = bcartGetAll('/products');
    if (prods.ok && prods.data) {
      prods.data.forEach(p => {
        productById[String(p.id)] = {
          name: String(p.name || ''),
          featureIds: [p.feature_id1, p.feature_id2, p.feature_id3]
            .filter(v => v !== undefined && v !== null && v !== '')
            .map(v => String(v))
        };
      });
    }
  } catch (e) {
    Logger.log('searchProductSets products error: ' + e.message);
  }

  // 特集名（種類=メーカー/シリーズ等はシート側の管理値）
  const featureById = {};
  try {
    const f = getSpecials();
    if (f.ok && f.specials) f.specials.forEach(x => { featureById[String(x.id)] = String(x.name || ''); });
  } catch (e) {
    Logger.log('searchProductSets features error: ' + e.message);
  }

  const hit = [];
  for (let i = 0; i < sets.data.length; i++) {
    const st = sets.data[i];
    const setNo   = String(st.product_no || '');
    const setName = String(st.name || '');
    const prod    = productById[String(st.product_id)] || null;
    const prodName = prod ? prod.name : '';
    const featureNames = prod ? prod.featureIds.map(fid => featureById[fid] || '').filter(n => n) : [];

    const matchBy = [];
    if (setNo.toLowerCase().indexOf(keyword) >= 0) matchBy.push('品番');
    if (setName.toLowerCase().indexOf(keyword) >= 0) matchBy.push('商品セット名');
    if (prodName && prodName.toLowerCase().indexOf(keyword) >= 0) matchBy.push('商品名');
    const hitFeatures = featureNames.filter(n => n.toLowerCase().indexOf(keyword) >= 0);
    if (hitFeatures.length > 0) matchBy.push('特集');
    if (matchBy.length === 0) continue;

    hit.push({
      id:            st.id,
      product_no:    setNo,
      name:          setName,
      unit_price:    st.unit_price || 0,
      product_name:  prodName,
      feature_names: featureNames,
      match_by:      matchBy
    });
    if (hit.length >= SEARCH_SET_LIMIT) break;
  }

  return { ok: true, sets: hit, limit: SEARCH_SET_LIMIT, truncated: hit.length >= SEARCH_SET_LIMIT };
}

// ===================== 機能B: 特別価格管理 =====================

// 会員一覧キャッシュ（1リクエスト内で使い回す）
let _spCustomersCache = null;
function fetchCustomersCached() {
  if (_spCustomersCache) return _spCustomersCache;
  const res = getMembers();
  if (!res.ok) return res;
  const byExtId = {};
  const byId = {};
  res.members.forEach(m => {
    if (m.ext_id) byExtId[m.ext_id] = m;
    byId[m.id] = m;
  });
  _spCustomersCache = { ok: true, members: res.members, byExtId: byExtId, byId: byId };
  return _spCustomersCache;
}

// 得意先コード（会員のext_id）→ 会員ID解決。未登録は unresolved に残す
function resolveCustomerCodes(codes) {
  if (!codes || codes.length === 0) return { ok: true, memberIds: [], unresolved: [] };
  const c = fetchCustomersCached();
  if (!c.ok) return { ok: false, error: c.error, memberIds: [], unresolved: codes.slice() };
  const memberIds = [];
  const unresolved = [];
  codes.forEach(code => {
    const m = c.byExtId[code];
    if (m) memberIds.push(String(m.id));
    else unresolved.push(code);
  });
  return { ok: true, memberIds: memberIds, unresolved: unresolved };
}

// グループシートから該当行を探す（行の値配列を返す）
function findGroupRowValues(groupId) {
  const groupSheet = getOrCreateSheet(SHEET_SP_GROUPS);
  const groupRows = apiReadFull_(groupSheet);
  for (let i = 1; i < groupRows.length; i++) {
    if (String(groupRows[i][0]) === String(groupId)) return groupRows[i];
  }
  return null;
}

// グループの実効会員 = 手入力member_ids ∪ 得意先コード解決分。未登録コードは unresolvedCodes
function getGroupEffectiveMembers(groupId) {
  const row = findGroupRowValues(groupId);
  if (!row) return { memberIds: [], unresolvedCodes: [], notFound: true };
  const manual = String(row[2] || '').split(',').map(s => s.trim()).filter(s => s);
  const codes  = String(row[6] || '').split(',').map(s => s.trim()).filter(s => s);
  const r = resolveCustomerCodes(codes);
  // 会員APIエラー時はコード分を保留扱いにして手入力分だけで動作継続
  const merged = [...new Set(manual.concat(r.memberIds))];
  return { memberIds: merged, unresolvedCodes: r.unresolved, apiError: r.ok === false };
}

// ③ applied_at列を含めてデータを返す
// 認証・権限検証後に呼ぶ固定用途の読取。任意actionの一括実行は受け付けない。
function getSpecialPriceScreen_(params) {
  const mode = params.mode || 'screen';
  if (!['screen', 'group'].includes(mode) || (mode === 'group' && !params.group_id)) {
    return { ok: false, error: 'INVALID_READ_SCOPE' };
  }
  const cache = _apiReadCache;
  if (cache) cache.values = new Map();
  try {
    const result = mode === 'screen' ? getSpecialPriceData() : { ok: true };
    if (!result.ok) return result;
    // 部分失敗は未反映へ置き換えず、グループの確認不能として返す。
    if (params.group_id) {
      try { result.groupViewInfo = getGroupViewInfo({ group_id: params.group_id }); }
      catch (_) { result.groupViewInfo = { ok: false, error: 'GROUP_READ_FAILED' }; }
    }
    if (params.include_features === true) {
      try { result.features = getSpecials(); }
      catch (_) { result.features = { ok: false, error: 'FEATURE_READ_FAILED' }; }
    }
    return result;
  } finally {
    if (cache) delete cache.values;
  }
}

function getSpecialPriceData() {
  return apiTimed_('specialData', () => {
  const hiddenCopyId = spCopyHiddenGroupId_();
  const groupSheet = getOrCreateSheet(SHEET_SP_GROUPS);
  const groupRows = apiReadFull_(groupSheet);
  const groups = [];
  for (let i = 1; i < groupRows.length; i++) {
    if (groupRows[i][0] && String(groupRows[i][0]) !== hiddenCopyId) {
      groups.push({
        group_id:       String(groupRows[i][0]),
        group_name:     String(groupRows[i][1]),
        member_ids:     String(groupRows[i][2] || ''),
        created_at:     String(groupRows[i][3]),
        note:           groupRows[i][4] || '',
        use_view_filter: String(groupRows[i][5]).toUpperCase() === 'TRUE',
        customer_codes: String(groupRows[i][6] || ''),
        maker:          String(groupRows[i][7] || ''),
        applied_member_ids: String(groupRows[i][8] || '')
      });
    }
  }

  const visibleGroupIds = new Set(groups.map(group => group.group_id));
  const isUnpublishedCopy = id => id === hiddenCopyId || (/^GC[A-F0-9]{32}$/.test(id) && !visibleGroupIds.has(id));
  const detailSheet = getOrCreateSheet(SHEET_SP_DETAILS);
  const detailRows = apiReadFull_(detailSheet);
  const details = [];
  for (let i = 1; i < detailRows.length; i++) {
    if (detailRows[i][0] && !isUnpublishedCopy(String(detailRows[i][1]))) {
      details.push({
        detail_id:        String(detailRows[i][0]),
        group_id:         String(detailRows[i][1]),
        product_set_id:   detailRows[i][2],
        product_no:       String(detailRows[i][3]),
        product_set_name: String(detailRows[i][4]),
        unit_price:       detailRows[i][5],
        updated_at:       String(detailRows[i][6]),
        applied_at:       String(detailRows[i][7] || '')  // ③ 追加
      });
    }
  }

  const vfSheet = getOrCreateSheet(SHEET_VF_DETAILS);
  const vfRows = apiReadFull_(vfSheet);
  const vfDetails = [];
  for (let i = 1; i < vfRows.length; i++) {
    if (vfRows[i][0] && !isUnpublishedCopy(String(vfRows[i][1]))) {
      vfDetails.push({
        detail_id:        String(vfRows[i][0]),
        group_id:         String(vfRows[i][1]),
        product_set_id:   vfRows[i][2],
        product_no:       String(vfRows[i][3]),
        product_set_name: String(vfRows[i][4]),
        applied_at:       String(vfRows[i][5] || '')  // ③ VFは既存列だが意味を「反映時刻」に統一
      });
    }
  }

  const indSheet = getOrCreateSheet(SHEET_SP_INDIVIDUAL);
  const indRows = apiReadFull_(indSheet);
  const individuals = [];
  for (let i = 1; i < indRows.length; i++) {
    if (indRows[i][0]) {
      individuals.push({
        detail_id:        String(indRows[i][0]),
        customer_code:    String(indRows[i][1]),
        member_id:        String(indRows[i][2] || ''),
        customer_name:    String(indRows[i][3] || ''),
        product_set_id:   indRows[i][4],
        product_no:       String(indRows[i][5]),
        product_set_name: String(indRows[i][6]),
        unit_price:       indRows[i][7],
        updated_at:       String(indRows[i][8] || ''),
        applied_at:       String(indRows[i][9] || ''),
        note:             String(indRows[i][10] || '')
      });
    }
  }

  // ⚠️ v2.28.0: 会員名(memberMap)と標準価格(setPrices)はここでは返さない。
  // v2.27.0では全会員＋全商品セットをBCARTから取っていたため、
  // タブを開くたび・保存するたびに数秒待たされていた。
  // 表示中のグループの分だけを getGroupViewInfo で後追い取得する方式に変更した
  // （常に最新の値を出しつつ、初期表示はシート読みだけで済ませる）。
  return { ok: true, groups: groups, details: details, vfDetails: vfDetails, individuals: individuals };

  });
}

// ===================== 表示中グループの付帯情報（v2.28.0）=====================
// 特別価格設定タブで1グループを選んだときだけ呼ぶ、軽量な後追い取得。
// ・会員名（ids指定でその会員だけ）
// ・標準価格（ids指定でそのグループの商品セットだけ）
// ・会員のBCART反映状況（未反映＝追加したがまだ反映していない／取り残し＝外したがBCARTに特価が残っている）

function spBeginApplyHistory_(params, group, targets) {
  return apiTimed_('historyBegin', () => {
  const sheet = getOrCreateSheet(SHEET_HISTORY);
  const marker = '特価処理ID:' + Utilities.getUuid();
  const codes = targets.map(s => s.productNo || s.setId);
  const runId = safeMetricField_(params.apply_run_id || params.operation_id, 80);
  sheet.appendRow([new Date().toLocaleString('ja-JP'), params._userName || '不明', codes.join(','), group.name,
    '特別価格反映・途中経過', marker + (runId ? ' / 操作:' + runId : ''),
    '対象' + targets.length + '件 / 完了0件 / 未確認:' + codes.join(','), '開始・完了未確認']);
  SpreadsheetApp.flush();
  // appendRowと同時に他機能が追記しても、自分の行だけを更新する。
  const last = sheet.getLastRow(), first = Math.max(2, last - 99);
  const rows = sheet.getRange(first, 6, last - first + 1, 1).getValues();
  const index = rows.findIndex(r => String(r[0]).split(' / ')[0] === marker);
  if (index < 0) throw new Error('反映の開始履歴を確認できないため、価格は変更していません');
  return { sheet: sheet, row: first + index, marker: marker, targets: targets };

  });
}

function spCheckpointApplyHistory_(record, completed, error, finished) {
  return apiTimed_('historyCheckpoint', () => {
  const marker = String(record.sheet.getRange(record.row, 6).getValue()).split(' / ')[0];
  if (marker !== record.marker) throw new Error('反映履歴の位置が変わりました。価格を再送せず確認してください');
  const done = new Set(completed.map(String));
  const remaining = record.targets.filter(s => !done.has(s.setId)).map(s => s.productNo || s.setId);
  const text = '対象' + record.targets.length + '件 / 完了' + done.size + '件' +
    (remaining.length ? ' / 未完了・要確認:' + remaining.join(',') : ' / この処理分は全件完了') +
    (error ? ' / 停止:' + String(error).slice(0, 240) : '');
  const status = error ? (done.size ? '一部完了・停止' : '停止・要確認') :
    (finished ? '成功' : (done.size ? '途中完了・残り未確認' : '開始・完了未確認'));
  record.sheet.getRange(record.row, 7, 1, 2).setValues([[text, status]]);
  SpreadsheetApp.flush();

  });
}

// 反映日時だけでなく、承認・保存した会員と価格が現設定に一致するかを確認する。
function spSourceIsCurrent_(source) {
  return source.ready && !!source.appliedAt && !(source.unresolved || []).length &&
    spHash_(source.members) === spHash_(source.currentMembers) &&
    source.price === (source.currentMembers.length ? Number(source.currentPrice) : null);
}

function spDetailReflection_(row, currentMembers, unresolved) {
  const base = { product_set_id: String(row[2]), product_no: String(row[3]), appliedAt: String(row[7] || '') };
  try {
    const current = spIds_(currentMembers.join(','));
    if (unresolved) return Object.assign(base, { state: 'unknown', missingMemberIds: [], removedMemberIds: [] });
    const ready = row[10] === 'v1';
    const prior = ready ? spIds_(row[8]) : [];
    const missing = current.filter(id => !prior.includes(id));
    const removed = prior.filter(id => !current.includes(id));
    const samePrice = ready && (current.length ? Number(row[9]) === spPrice_(row[5]) : row[9] === '');
    return Object.assign(base, { state: ready && base.appliedAt && !missing.length && !removed.length && samePrice ? 'complete' : 'pending',
      missingMemberIds: missing, removedMemberIds: removed, priceChanged: !samePrice, initialized: ready });
  } catch (error) {
    return Object.assign(base, { state: 'unknown', missingMemberIds: [], removedMemberIds: [] });
  }
}


function getGroupViewInfo(params) {
  return apiTimed_('groupView', () => {
  const groupId = String(params.group_id || '');
  if (!groupId) return { ok: false, error: 'group_idが必要です' };

  const eff = getGroupEffectiveMembers(groupId);
  if (eff.notFound) return { ok: false, error: '指定されたグループが見つかりません' };
  const current = eff.memberIds.map(String);
  const applied = readAppliedMemberIds_(groupId);

  // このグループの商品セットID（特価＋例外表示）
  const setIds = [];
  const detailRows = apiReadFull_(getOrCreateSheet(SHEET_SP_DETAILS));
  for (let i = 1; i < detailRows.length; i++) {
    if (String(detailRows[i][1]) === groupId && detailRows[i][2] !== '') setIds.push(String(detailRows[i][2]));
  }
  const vfRows = apiReadFull_(getOrCreateSheet(SHEET_VF_DETAILS));
  for (let i = 1; i < vfRows.length; i++) {
    if (String(vfRows[i][1]) === groupId && vfRows[i][2] !== '') setIds.push(String(vfRows[i][2]));
  }

  // BCART取得は個別にtry/catchし、片方が落ちてももう片方は返す
  let setPrices = {}, priceError = '';
  try {
    const r = buildSetPriceMap_(setIds);
    if (r.ok) setPrices = r.map; else priceError = r.error || '取得失敗';
  } catch (e) {
    priceError = e.message;
    Logger.log('getGroupViewInfo setPrices error: ' + e.message);
  }

  let memberMap = {}, memberError = '';
  try {
    const r = buildMemberNameMap_([...new Set(current.concat(applied))]);
    if (r.ok) memberMap = r.map; else memberError = r.error || '取得失敗';
  } catch (e) {
    memberError = e.message;
    Logger.log('getGroupViewInfo memberMap error: ' + e.message);
  }


  const reflectionBySet = {};
  const reflectionRows = detailRows.slice(1).filter(row => row[0] && String(row[1]) === groupId)
    .map(row => spDetailReflection_(row, current, eff.apiError || eff.unresolvedCodes.length > 0));
  reflectionRows.forEach(row => { reflectionBySet[row.product_set_id] = row; });
  const pendingRows = reflectionRows.filter(row => row.state !== 'complete');
  const reflectionSummary = { total: reflectionRows.length, completed: reflectionRows.length - pendingRows.length,
    pending: pendingRows.length, unknown: reflectionRows.filter(row => row.state === 'unknown').length,
    missingMemberIds: [...new Set(pendingRows.flatMap(row => row.missingMemberIds))],
    missingAssignments: pendingRows.reduce((n, row) => n + row.missingMemberIds.length, 0),
    removedAssignments: pendingRows.reduce((n, row) => n + row.removedMemberIds.length, 0) };

  const pendingMemberIds = current.filter(id => applied.indexOf(id) < 0);
  const staleMemberIds   = applied.filter(id => current.indexOf(id) < 0);

  return {
    ok: true,
    group_id: groupId,
    reflectionBySet: reflectionBySet, reflectionSummary: reflectionSummary,
    memberIds: current,
    appliedMemberIds: applied,
    pendingMemberIds: pendingMemberIds,
    staleMemberIds: staleMemberIds,
    neverApplied: applied.length === 0,
    unresolvedCodes: eff.unresolvedCodes,
    memberMap: memberMap,
    setPrices: setPrices,
    priceError: priceError,
    memberError: memberError
  };

  });
}

// 既存シートにcustomer_codes列(7)・maker列(8)・applied_member_ids列(9)のヘッダーを補う
// ※関数名は互換のため据え置き（呼び出し箇所多数）。
//   v2.27.0でmaker列、v2.28.0でapplied_member_ids列も面倒を見るようになった
function ensureSpGroupCodesHeader(sheet) {
  if (String(sheet.getRange(1, 7).getValue() || '') !== 'customer_codes') {
    sheet.getRange(1, 7).setValue('customer_codes').setFontWeight('bold').setBackground('#f3f4f6');
  }
  if (String(sheet.getRange(1, 8).getValue() || '') !== 'maker') {
    sheet.getRange(1, 8).setValue('maker').setFontWeight('bold').setBackground('#f3f4f6');
  }
  if (String(sheet.getRange(1, 9).getValue() || '') !== 'applied_member_ids') {
    sheet.getRange(1, 9).setValue('applied_member_ids').setFontWeight('bold').setBackground('#f3f4f6');
  }
}

// 特価の反映済み条件を保持する。保存だけの変更は他グループの反映へ混入させない。
// 個別特価は既存の整合チェックと同じく優先し、グループ間は最安値を使う。
const SP_SNAPSHOT_HEADERS_ = ['applied_member_ids', 'applied_unit_price', 'applied_snapshot_version'];
const SP_PENDING_KEY_ = 'SP_PRICE_PENDING_V1';

function spIds_(value) {
  const ids = [...new Set(String(value || '').split(',').map(x => x.trim()).filter(Boolean))];
  if (ids.some(x => !/^[1-9]\d*$/.test(x))) throw new Error('会員IDが不正です');
  return ids.sort((a, b) => Number(a) - Number(b));
}

function spPrice_(value) {
  if (value === '' || value === null || value === undefined || !Number.isFinite(Number(value)) || Number(value) <= 0) {
    throw new Error('特別価格は0より大きい数値で指定してください');
  }
  return Number(value);
}

function spStable_(value) {
  if (Array.isArray(value)) return value.map(spStable_);
  if (value && typeof value === 'object') {
    const result = {};
    Object.keys(value).sort().forEach(key => { result[key] = spStable_(value[key]); });
    return result;
  }
  return value;
}

function spHash_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(spStable_(value)))
    .map(x => ('0' + ((x + 256) % 256).toString(16)).slice(-2)).join('');
}

// 送信・一覧取得・個別取得を同じ形へそろえる。未知の項目と数量割引は保持する。
function spNormalizeValue_(value) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('BCARTの特別価格形式が不正です');
  const normalized = JSON.parse(JSON.stringify(value));
  normalized.unit_price = spPrice_(value.unit_price);
  if (value.volume_discount === undefined || value.volume_discount === null || value.volume_discount === '') {
    normalized.volume_discount = null;
  }
  return normalized;
}

// カンマ区切りの会員を展開する。旧記録の照合時だけ補完前の表現も保持する。
function spExpand_(raw, legacy) {
  const result = {};
  Object.keys(raw || {}).forEach(key => {
    const value = spNormalizeValue_(raw[key]);
    spIds_(key).forEach(id => {
      if (result[id] && spHash_(spNormalizeValue_(result[id])) !== spHash_(value)) throw new Error('BCARTに同一会員の異なる価格が重複しています。管理画面で確認してください');
      result[id] = JSON.parse(JSON.stringify(legacy ? raw[key] : value));
    });
  });
  return result;
}

// 旧方式では新規会員だけvolume_discountを省略した。その表現を再現し全項目をハッシュ照合する。
// 価格だけの一致で確定しない。対象外会員・数量割引・未知項目が違えば記録を保持する。
function spLegacyAfterMatches_(journal, raw) {
  if (journal.normalizationVersion !== undefined || !Array.isArray(journal.writes) || !journal.writes.length) return false;
  const model = spReadModel_();
  const sources = model.sources.filter(s => s.setId === String(journal.setId));
  const priorMembers = new Set(sources.flatMap(s => s.ready ? s.members : s.legacyMembers));
  const added = new Set();
  journal.writes.forEach(w => {
    const source = sources.find(s => s.key === w.key && s.sheetName === w.sheetName && s.id === w.id);
    if (!source || w.setId !== String(journal.setId) ||
        spHash_({ members: source.currentMembers, price: source.currentPrice, groupId: source.groupId }) !== w.currentHash) {
      throw new Error('特価マスターが処理中に変更されました。復旧前に確認してください');
    }
    spIds_(w.members.join(',')).filter(mid => !priorMembers.has(mid)).forEach(mid => added.add(mid));
  });
  return [true, false].some(legacy => {
    const expected = spExpand_(raw, legacy);
    added.forEach(mid => {
      if (expected[mid] && expected[mid].volume_discount === null) delete expected[mid].volume_discount;
    });
    return spHash_(expected) === journal.afterHash;
  });
}

// 追加3列は通常の読取りでは作らない。書込み前に既存列と競合しないか確認する。
function spSnapshotSchema_(sheetName, write) {
  const sheet = getOrCreateSheet(sheetName);
  const start = sheetName === SHEET_SP_DETAILS ? 9 : 12;
  const max = sheet.getMaxColumns();
  if (max < start + 2) {
    if (!write) return { sheet: sheet, start: start, exists: false };
    sheet.insertColumnsAfter(max, start + 2 - max);
  }
  const headers = sheet.getRange(1, start, 1, 3).getValues()[0];
  const present = headers.every((v, i) => String(v) === SP_SNAPSHOT_HEADERS_[i]);
  if (!present) {
    if (headers.some(v => String(v || '') !== '')) throw new Error('特価反映状態の追加列が既存列と競合しています');
    if (sheet.getLastRow() > 1 && sheet.getRange(2, start, sheet.getLastRow() - 1, 3).getValues().some(r => r.some(v => v !== '' && v !== null))) {
      throw new Error('特価反映状態の追加列に既存データがあります');
    }
    if (write) sheet.getRange(1, start, 1, 3).setValues([SP_SNAPSHOT_HEADERS_]);
  }
  return { sheet: sheet, start: start, exists: present || write };
}

function spReadModel_(recoveryWrites) {
  const hiddenCopyId = spCopyHiddenGroupId_();
  const groups = {};
  const groupSheet = getOrCreateSheet(SHEET_SP_GROUPS);
  const groupRows = apiReadFull_(groupSheet);
  let lateGroupIds;
  groupRows.slice(1).forEach(row => {
    if (!row[0]) return;
    const id = String(row[0]);
    if (id === hiddenCopyId) return;
    if (groups[id]) throw new Error('導入サロングループIDが重複しています');
    const codes = String(row[6] || '').split(',').map(x => x.trim()).filter(Boolean);
    const resolved = resolveCustomerCodes(codes);
    if (!resolved.ok) throw new Error('会員情報を取得できないため反映を停止しました');
    if (codes.length) {
      const customers = fetchCustomersCached();
      codes.forEach(code => {
        if (customers.members.filter(m => String(m.ext_id || '') === code).length > 1) throw new Error('得意先コードに複数会員が該当しています');
      });
    }
    groups[id] = { id: id, name: String(row[1] || ''), members: spIds_(spIds_(row[2]).concat(resolved.memberIds).join(',')),
      appliedMembers: spIds_(row[8]), unresolved: resolved.unresolved };
  });
  const sources = [];
  [SHEET_SP_DETAILS, SHEET_SP_INDIVIDUAL].forEach(sheetName => {
    const schema = spSnapshotSchema_(sheetName, false);
    const rows = apiReadFull_(schema.sheet);
    rows.slice(1).forEach((row, index) => {
      if (!row[0] || (sheetName === SHEET_SP_DETAILS && hiddenCopyId && String(row[1]) === hiddenCopyId)) return;
      const group = sheetName === SHEET_SP_DETAILS ? groups[String(row[1])] : null;
      if (sheetName === SHEET_SP_DETAILS && !group) {
        const groupId = String(row[1]);
        // グループ一覧の読取りと明細読取りの間に複製が進んだ場合だけ、次の読取りまで表示を待つ。
        if (/^GC[A-F0-9]{32}$/.test(groupId)) {
          if (!lateGroupIds) {
            const lateCopyId = spCopyHiddenGroupId_();
            lateGroupIds = new Set(groupSheet.getRange(1, 1, groupSheet.getLastRow(), 1).getValues().map(([id]) => String(id)));
            lateGroupIds.add(lateCopyId);
          }
          if (lateGroupIds.has(groupId)) return;
        }
        throw new Error('特価明細の所属グループが見つかりません');
      }
      const ready = schema.exists && String(row[schema.start + 1] || '') === 'v1';
      if (schema.exists && row[schema.start + 1] && !ready) throw new Error('未対応の特価反映状態です');
      let members = [];
      if (ready) {
        try { members = spIds_(row[schema.start - 1]); }
        catch (error) {
          // 復旧済み価格の記録保存中に、Sheetsがカンマ区切りIDを巨大な数値へ変換した行だけを救済する。
          // 全体のBCARTハッシュ一致後に呼ぶ保存処理専用。通常読取と他行の不正値は停止を維持する。
          const repair = (recoveryWrites || []).find(w => w.key === (group ? 'G:' : 'I:') + String(row[0]) &&
            w.sheetName === sheetName && w.id === String(row[0]) && w.setId === String(row[group ? 2 : 4]));
          if (!repair || typeof row[schema.start - 1] !== 'number' ||
              Number(row[schema.start]) !== repair.price ||
              spHash_({ members: group ? group.members : spIds_(row[2]), price: row[group ? 5 : 7], groupId: group ? group.id : '' }) !== repair.currentHash) throw error;
          members = spIds_(repair.members.join(','));
        }
      }
      const price = members.length ? spPrice_(row[schema.start]) : null;
      if (ready && !members.length && row[schema.start] !== '' && row[schema.start] !== null && row[schema.start] !== undefined) throw new Error('反映済み会員と価格が一致しません');
      const setId = String(row[group ? 2 : 4] || '');
      if (!/^[1-9]\d*$/.test(setId)) throw new Error('商品セットIDが不正です');
      let currentMembers = group ? group.members : spIds_(row[2]);
      let unresolved = group ? group.unresolved : [];
      if (!group && !currentMembers.length && row[1]) {
        const resolved = resolveCustomerCodes([String(row[1])]);
        if (!resolved.ok) throw new Error('会員情報を取得できないため反映を停止しました');
        currentMembers = spIds_(resolved.memberIds.join(','));
        unresolved = resolved.unresolved;
      }
      sources.push({ key: (group ? 'G:' : 'I:') + String(row[0]), id: String(row[0]), sheetName: sheetName,
        rowIdx: index + 2, setId: setId, groupId: group ? group.id : '', type: group ? 'group' : 'individual',
        label: group ? group.name : '個別特価', productNo: String(row[group ? 3 : 5] || ''), name: String(row[group ? 4 : 6] || ''),
        currentMembers: currentMembers, currentPrice: row[group ? 5 : 7], unresolved: unresolved,
        ready: ready, members: members, price: price, appliedAt: String(row[group ? 7 : 9] || ''), legacyMembers: group ? group.appliedMembers : spIds_(row[2]) });
    });
  });
  const keys = new Set();
  const groupSets = new Set();
  sources.forEach(s => {
    if (keys.has(s.key)) throw new Error('特価明細IDが重複しています');
    keys.add(s.key);
    if (s.type === 'group') {
      const pair = s.groupId + '|' + s.setId;
      if (groupSets.has(pair)) throw new Error('同じグループ・商品の特価明細が重複しています');
      groupSets.add(pair);
    }
  });
  return { groups: groups, sources: sources };
}

function spSelectPrice_(sources, memberId) {
  const candidates = sources.filter(s => s.members.includes(memberId));
  const individual = candidates.filter(s => s.type === 'individual');
  const pool = individual.length ? individual : candidates;
  if (!pool.length) return null;
  if (individual.length && new Set(individual.map(s => s.price)).size > 1) throw new Error('同一会員・商品に異なる個別特価が重複しています');
  const price = Math.min(...pool.map(s => s.price));
  return { price: price, reason: (individual.length ? '個別特価を優先' : 'グループの最安値') + '：' +
    pool.filter(s => s.price === price).map(s => s.label).sort().join(' / ') };
}

// 新規保存は「未反映」を明示する。旧行は初回確認まで推測で移行しない。
function spMarkNewSource_(sheetName, rowIdx) {
  const schema = spSnapshotSchema_(sheetName, true);
  schema.sheet.getRange(rowIdx, schema.start, 1, 3).setValues([['', '', 'v1']]);
}

function spAuditExpected_(model) {
  const expected = {};
  const current = model.sources.map(s => Object.assign({}, s, { members: s.currentMembers,
    price: s.currentMembers.length ? spPrice_(s.currentPrice) : null }));
  [...new Set(current.map(s => s.setId))].forEach(setId => {
    const sources = current.filter(s => s.setId === setId);
    expected[setId] = {};
    [...new Set(sources.flatMap(s => s.members))].forEach(mid => {
      const decision = spSelectPrice_(sources, mid);
      const source = sources.find(s => s.members.includes(mid) && s.price === decision.price &&
        (decision.reason.startsWith('個別') ? s.type === 'individual' : s.type === 'group'));
      expected[setId][mid] = { price: decision.price, source: decision.reason, sourceType: source.type, groupId: source.groupId };
    });
  });
  return expected;
}

function deleteCustomerGroup(params) {
  const model = spReadModel_();
  const group = model.groups[String(params.group_id)];
  if (!group) return { ok: false, error: '対象が見つかりません' };
  const sources = model.sources.filter(s => s.groupId === group.id);
  spDeleteSources_(sources.map(s => s.key));
  // 例外表示は他グループが必要とする会員を残す。取得失敗時は原本の削除を止める。
  const vfSheet = getOrCreateSheet(SHEET_VF_DETAILS);
  const vfRows = apiReadFull_(vfSheet);
  const own = vfRows.slice(1).map((r, i) => ({ row: i + 2, values: r })).filter(e => String(e.values[1]) === group.id);
  const members = [...new Set(group.members.concat(group.appliedMembers))];
  for (const entry of own) {
    const setId = String(entry.values[2]);
    const peers = vfRows.slice(1).filter(r => String(r[2]) === setId && String(r[1]) !== group.id);
    const keep = new Set(peers.flatMap(r => {
      const peer = model.groups[String(r[1])];
      return peer ? peer.members.concat(peer.appliedMembers) : [];
    }));
    const current = bcartGet('/product_sets/' + setId);
    if (!current.ok || !current.data) throw new Error('例外表示を取得できないためグループ削除を停止しました');
    const ids = String(current.data.visible_customer_id || '').split(',').map(x => x.trim()).filter(Boolean)
      .filter(id => !members.includes(id) || keep.has(id));
    const patch = { visible_customer_id: ids.join(',') };
    if (!ids.length) patch.view_group_filter = '';
    const result = bcartPatch('/product_sets/' + setId, patch);
    if (!result.ok) throw new Error('例外表示の更新に失敗しました。グループを保持しています');
  }
  own.sort((a,b) => b.row - a.row).forEach(e => vfSheet.deleteRow(e.row));
  const detailSheet = getOrCreateSheet(SHEET_SP_DETAILS);
  sources.sort((a,b) => b.rowIdx - a.rowIdx).forEach(s => detailSheet.deleteRow(s.rowIdx));
  const groupSheet = getOrCreateSheet(SHEET_SP_GROUPS);
  const rows = apiReadFull_(groupSheet);
  const index = rows.findIndex((r,i) => i > 0 && String(r[0]) === group.id);
  if (index < 1) throw new Error('削除対象のグループが変わりました');
  groupSheet.deleteRow(index + 1);
  addHistory({ userName: params._userName, code: '', name: group.name, type: '顧客グループ削除', before: '', after: '他グループ・個別特価を保持', result: '成功' });
  return { ok: true };
}

function spPlanSet_(model, set, changes, initialize) {
  const old = model.sources.filter(s => s.setId === String(set.id));
  if (!initialize && old.some(s => !s.ready)) throw new Error('SP_INITIALIZE_REQUIRED: 初回設定の確認が必要です');
  const after = old.map(s => {
    const change = changes[s.key];
    if (change === 'remove') return Object.assign({}, s, { members: [], price: null, ready: true });
    if (change === 'apply' || (initialize && !s.ready)) {
      return Object.assign({}, s, { members: s.currentMembers, price: s.currentMembers.length ? spPrice_(s.currentPrice) : null, ready: true });
    }
    return s;
  });
  const actual = spExpand_(set.special_price);
  const proposed = JSON.parse(JSON.stringify(actual));
  const touched = [...new Set(old.flatMap(s => s.members.concat(initialize && !s.ready ? s.legacyMembers : [])).concat(after.flatMap(s => s.members)))].sort((a, b) => Number(a) - Number(b));
  const rows = [];
  touched.forEach(mid => {
    const decision = spSelectPrice_(after, mid);
    const before = actual[mid] ? Number(actual[mid].unit_price) : null;
    if (decision) proposed[mid] = spNormalizeValue_(Object.assign({}, proposed[mid] || {}, { unit_price: decision.price }));
    else delete proposed[mid];
    rows.push({ member_id: mid, before: before, after: decision ? decision.price : null,
      reason: decision ? decision.reason : '適用条件なし（通常価格へ戻す）', changed: before !== (decision ? decision.price : null) });
  });
  const writes = after.filter(s => changes[s.key] || (initialize && old.some(before => before.key === s.key && !before.ready))).map(s => ({
    key: s.key, id: s.id, sheetName: s.sheetName, setId: s.setId, members: s.members, price: s.price,
    appliedAt: changes[s.key] === 'remove' ? '' : new Date().toLocaleString('ja-JP'),
    currentHash: spHash_({ members: s.currentMembers, price: s.currentPrice, groupId: s.groupId })
  }));
  const signature = { sources: old.map(s => ({ key: s.key, ready: s.ready, members: s.members, price: s.price,
    currentMembers: s.currentMembers, currentPrice: s.currentPrice, legacyMembers: s.ready ? [] : s.legacyMembers })).sort((a,b) => a.key.localeCompare(b.key)),
    actual: actual, changes: changes, initialize: !!initialize };
  return { setId: String(set.id), name: set.name || (old[0] && old[0].name) || '', productNo: set.product_no || '',
    rows: rows, proposed: proposed, writes: writes, token: spHash_(signature), beforeHash: spHash_(actual), afterHash: spHash_(proposed),
    initialSources: initialize ? old.filter(s => !s.ready).map(s => ({ label: s.label, price: s.currentPrice, memberCount: s.currentMembers.length })) : [] };
}

function spApplySnapshotWrites_(writes) {
  return apiTimed_('snapshotCommit', () => {
  // 先にすべての行を検証する。失敗時は復旧記録を残して後続の特価更新を止める。
  const model = spReadModel_(writes);
  const entries = writes.map(w => {
    const s = model.sources.find(s => s.key === w.key && s.setId === w.setId);
    if (!s || spHash_({ members: s.currentMembers, price: s.currentPrice, groupId: s.groupId }) !== w.currentHash) {
      throw new Error('特価マスターが処理中に変更されました。復旧前に確認してください');
    }
    return { source: s, write: w, schema: spSnapshotSchema_(w.sheetName, true) };
  });
  entries.forEach(e => {
    // 17名等のカンマ連結を数値として丸めないよう、値より先に文字列書式を固定する。
    e.schema.sheet.getRange(e.source.rowIdx, e.schema.start).setNumberFormat('@');
    e.schema.sheet.getRange(e.source.rowIdx, e.schema.start, 1, 3).setValues([[e.write.members.join(','), e.write.price === null ? '' : e.write.price, 'v1']]);
    // 当該保存内容を反映したときだけ未反映バッジを消す。
    e.schema.sheet.getRange(e.source.rowIdx, e.source.type === 'group' ? 8 : 10).setValue(e.write.appliedAt);
    if (e.source.type === 'individual' && e.write.members.length) e.schema.sheet.getRange(e.source.rowIdx, 3).setValue(e.write.members[0]);
  });
  SpreadsheetApp.flush();

  });
}

function spRefreshGroupMarkers_() {
  const model = spReadModel_();
  Object.keys(model.groups).forEach(gid => {
    const g = model.groups[gid];
    const list = model.sources.filter(s => s.groupId === gid);
    if (list.length && list.every(s => s.ready && spHash_(s.members) === spHash_(g.members) && s.price === Number(s.currentPrice))) {
      writeAppliedMemberIds_(gid, g.members);
    }
  });
}

function spApplyPlan_(plan, approvedToken) {
  if (!approvedToken || approvedToken !== plan.token) throw new Error('設定またはBCART価格がプレビュー後に変わりました。再度確認してください');
  // リモート更新前に復旧に必要な反映状態だけを端末外のScriptPropertiesへ保存する。
  const props = PropertiesService.getScriptProperties();
  const journal = { normalizationVersion: 'v1', setId: plan.setId, beforeHash: plan.beforeHash, afterHash: plan.afterHash, writes: plan.writes };
  const encoded = JSON.stringify(journal);
  if (Utilities.newBlob(encoded).getBytes().length > 8000) throw new Error('反映条件が多いため安全な復旧記録の上限を超えています。反映していません');
  props.setProperty(SP_PENDING_KEY_, encoded);
  if (plan.beforeHash !== plan.afterHash) {
    const result = bcartPatch('/product_sets/' + plan.setId, { special_price: plan.proposed });
    if (!result.ok) throw new Error('BCART更新結果を確認できません。復旧確認後に再操作してください');
  }
  const check = bcartGet('/product_sets/' + plan.setId);
  if (!check.ok || !check.data || spHash_(spExpand_(check.data.special_price)) !== plan.afterHash) {
    throw new Error('BCART再読の価格が一致しません。復旧確認が必要です');
  }
  spApplySnapshotWrites_(plan.writes);
  props.deleteProperty(SP_PENDING_KEY_);
  return plan.rows.filter(r => r.before !== null && r.after === null).length;
}

function spWithLock_(callback, recovery, copyRequestId) {
  const lock = LockService.getScriptLock();
  if (!apiTimed_('lockWait', () => lock.tryLock(1000))) return { ok: false, error: '別の特価処理が実行中です。少し待って再操作してください' };
  try {
    const copyRaw = PropertiesService.getScriptProperties().getProperty(SP_COPY_PENDING_KEY_);
    if (copyRaw && JSON.parse(copyRaw).requestId !== copyRequestId) {
      return { ok: false, copyPending: true, error: '前回のグループ複製が未完了です。複製元の「複製」から保存を完了してください' };
    }
    if (!recovery && PropertiesService.getScriptProperties().getProperty(SP_PENDING_KEY_)) {
      return { ok: false, recoveryRequired: true, error: 'SP_RECOVERY_REQUIRED: 前回の結果が未確定です。「前回の結果を確認」を実行してください' };
    }
    return callback();
  } catch (e) {
    return { ok: false, recoveryRequired: !!PropertiesService.getScriptProperties().getProperty(SP_PENDING_KEY_),
      copyPending: !!PropertiesService.getScriptProperties().getProperty(SP_COPY_PENDING_KEY_), error: e.message };
  } finally { lock.releaseLock(); }
}

function recoverSpecialPriceOperation(params) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(SP_PENDING_KEY_);
  if (!raw) return { ok: true, recovered: false, message: '未確定の処理はありません' };
  const journal = JSON.parse(raw);
  const current = bcartGet('/product_sets/' + journal.setId);
  if (!current.ok || !current.data) return { ok: false, error: 'BCARTを取得できません。復旧記録を保持しています' };
  const hash = spHash_(spExpand_(current.data.special_price));
  const legacyHash = journal.normalizationVersion === undefined ? spHash_(spExpand_(current.data.special_price, true)) : null;
  if (hash === journal.afterHash || legacyHash === journal.afterHash || spLegacyAfterMatches_(journal, current.data.special_price)) {
    // 全項目の一致を確認した旧記録は、シート更新前に正規化ハッシュへ移す。
    // 途中のシート保存が失敗しても、次回は更新済みの一部行から旧表現を推測しない。
    if (journal.normalizationVersion === undefined) {
      journal.normalizationVersion = 'v1';
      journal.afterHash = hash;
      const encoded = JSON.stringify(journal);
      if (Utilities.newBlob(encoded).getBytes().length > 8000) throw new Error('復旧記録の上限を超えています。記録を保持しています');
      props.setProperty(SP_PENDING_KEY_, encoded);
    }
    spApplySnapshotWrites_(journal.writes);
    spRefreshGroupMarkers_();
    props.deleteProperty(SP_PENDING_KEY_);
    addHistory({ userName: params._userName, code: '', name: journal.setId, type: '特価反映の復旧確認', before: '', after: 'BCART再読一致・反映状態を確定', result: '成功' });
    return { ok: true, recovered: true, message: 'BCART再読が一致したため、前回の反映状態を確定しました' };
  }
  if (hash === journal.beforeHash || legacyHash === journal.beforeHash) {
    props.deleteProperty(SP_PENDING_KEY_);
    return { ok: true, recovered: false, message: 'BCARTは変更前のままです。プレビューから反映し直してください' };
  }
  return { ok: false, error: 'BCARTが変更前・変更後のどちらとも一致しません。復旧記録を保持しています。管理者の確認が必要です' };
}

function spGroupTargets_(model, groupId, items) {
  const group = model.groups[String(groupId)];
  if (!group) throw new Error('指定されたグループが見つかりません');
  const list = model.sources.filter(s => s.groupId === group.id);
  if (!list.length) throw new Error('反映する特別価格がありません');
  if (!items) return list;
  if (!Array.isArray(items) || !items.length) throw new Error('反映対象がありません');
  const ids = new Set();
  return items.map(item => {
    const id = String(item.product_set_id);
    const source = list.find(s => s.setId === id);
    if (!source || ids.has(id)) throw new Error('グループにない商品、または重複した商品が指定されています');
    ids.add(id);
    if (item.unit_price !== undefined && spPrice_(item.unit_price) !== spPrice_(source.currentPrice)) throw new Error('保存価格が変わりました。再度プレビューしてください');
    return source;
  });
}

function getGroupPricePreview(params) {
  const lock = LockService.getScriptLock();
  if (!apiTimed_('lockWait', () => lock.tryLock(1000))) return { ok: false, error: '別の特価処理が実行中です' };
  try {
    if (PropertiesService.getScriptProperties().getProperty(SP_COPY_PENDING_KEY_)) return { ok: false, copyPending: true, error: '前回のグループ複製が未完了です。複製元の「複製」から保存を完了してください' };
    if (PropertiesService.getScriptProperties().getProperty(SP_PENDING_KEY_)) return { ok: false, recoveryRequired: true, error: '前回の結果を確認してからプレビューしてください' };
    const model = spReadModel_();
    const allTargets = spGroupTargets_(model, params.group_id);
    const targets = params.pending_only === true && params.initialize !== true
      ? allTargets.filter(source => !spSourceIsCurrent_(source)) : allTargets;
    const group = model.groups[String(params.group_id)];
    const sets = bcartGetSetsByIds_(targets.map(s => s.setId));
    if (!sets.ok) return sets;
    const initialize = params.initialize === true;
    const results = targets.map(s => {
      const set = sets.data.find(x => String(x.id) === s.setId);
      if (!set) throw new Error('商品セットが見つかりません');
      const changes = {}; changes[s.key] = 'apply';
      const plan = spPlanSet_(model, set, changes, initialize);
      return { product_set_id: s.setId, product_no: s.productNo, product_set_name: s.name, unit_price: spPrice_(s.currentPrice),
        rows: plan.rows, token: plan.token, initialSources: plan.initialSources };
    });
    return { ok: true, results: results, skippedAppliedCount: allTargets.length - targets.length, totalCount: allTargets.length, initialize: initialize, memberCount: group.members.length, unresolvedCodes: group.unresolved,
      rule: 'グループ間は最安値。個別特価は優先。保存のみの他グループ変更は未反映のまま保持。' };
  } catch (e) { return { ok: false, initializationRequired: e.message.includes('SP_INITIALIZE_REQUIRED'), error: e.message }; }
  finally { lock.releaseLock(); }
}

function applyGroupPrices(params) {
  const model = spReadModel_();
  const targets = spGroupTargets_(model, params.group_id, params.items);
  const group = model.groups[String(params.group_id)];
  // 履歴が保存できなければ、Bカートへは1件も送信しない。
  const record = spBeginApplyHistory_(params, group, targets);
  let successCount = 0, failCount = 0, removedPriceCount = 0, historyError = false;
  const errors = [], completedSetIds = [];
  for (const source of targets) {
    try {
      const current = bcartGet('/product_sets/' + source.setId);
      if (!current.ok || !current.data) throw new Error('BCART価格を取得できません');
      const changes = {}; changes[source.key] = 'apply';
      const plan = spPlanSet_(spReadModel_(), current.data, changes, params.initialize === true);
      removedPriceCount += spApplyPlan_(plan, (params.preview_tokens || {})[source.setId]);
      successCount++;
      completedSetIds.push(source.setId);
      // 次の商品へ進む前に、価格再読とスナップショット保存済みの結果を残す。
      try { spCheckpointApplyHistory_(record, completedSetIds, '', false); }
      catch (error) { historyError = true; throw new Error('価格反映は確認済みですが、履歴保存に失敗しました。再送せず確認してください'); }
    } catch (error) {
      failCount = targets.length - successCount;
      errors.push(source.productNo + ': ' + error.message);
      break;
    }
  }
  try {
    if (!PropertiesService.getScriptProperties().getProperty(SP_PENDING_KEY_)) spRefreshGroupMarkers_();
  } catch (error) { errors.push('反映記録の集計: ' + error.message); }
  try { spCheckpointApplyHistory_(record, completedSetIds, errors.join(' / '), !errors.length); }
  catch (error) { historyError = true; errors.push('履歴保存を確認できません。価格を再送せず一覧を確認してください'); }
  return { ok: true, successCount: successCount, failCount: failCount, errors: errors, completedSetIds: completedSetIds,
    stopped: errors.length > 0, historyError: historyError, removedPriceCount: removedPriceCount,
    memberCount: group.members.length, unresolvedCodes: group.unresolved,
    recoveryRequired: !!PropertiesService.getScriptProperties().getProperty(SP_PENDING_KEY_), appliedRecorded: !failCount && !errors.length };
}

function spDeleteSources_(keys) {
  let model = spReadModel_();
  const targets = model.sources.filter(s => keys.includes(s.key));
  const setIds = [...new Set(targets.map(s => s.setId))];
  // 全セットの初期状態を先に確認し、旧データ未確認のまま途中削除しない。
  setIds.forEach(id => { if (model.sources.some(s => s.setId === id && !s.ready)) throw new Error('初回設定の確認後に削除してください'); });
  for (const setId of setIds) {
    model = spReadModel_();
    const result = bcartGet('/product_sets/' + setId);
    if (!result.ok || !result.data) throw new Error('BCART価格を取得できないため削除を停止しました');
    const changes = {};
    targets.filter(s => s.setId === setId).forEach(s => { changes[s.key] = 'remove'; });
    const plan = spPlanSet_(model, result.data, changes, false);
    spApplyPlan_(plan, plan.token);
  }
  return targets;
}

function deleteSpecialPriceDetail(params) {
  const model = spReadModel_();
  const source = model.sources.find(s => s.key === 'G:' + String(params.detail_id));
  if (!source) return { ok: false, error: '対象が見つかりません' };
  spDeleteSources_([source.key]);
  getOrCreateSheet(SHEET_SP_DETAILS).deleteRow(source.rowIdx);
  addHistory({ userName: params._userName, code: source.productNo, name: source.name, type: '特別価格削除', before: '', after: '残る条件から価格を再計算', result: '成功' });
  return { ok: true };
}

function deleteIndividualPrice(params) {
  const source = spReadModel_().sources.find(s => s.key === 'I:' + String(params.detail_id));
  if (!source) return { ok: false, error: '対象が見つかりません' };
  spDeleteSources_([source.key]);
  getOrCreateSheet(SHEET_SP_INDIVIDUAL).deleteRow(source.rowIdx);
  addHistory({ userName: params._userName, code: source.productNo, name: source.name, type: '個別特価削除', before: '', after: '残るグループ価格へ戻す', result: '成功' });
  return { ok: true };
}

function applyIndividualPrices(params) {
  const model = spReadModel_();
  const ids = params.detail_ids && params.detail_ids.length ? params.detail_ids.map(String) : null;
  const targets = model.sources.filter(s => s.type === 'individual' && (!ids || ids.includes(s.id)));
  if (ids && ids.some(id => !targets.some(s => s.id === id))) throw new Error('個別特価の対象が見つかりません');
  const pending = targets.filter(s => !s.currentMembers.length).flatMap(s => s.unresolved);
  const active = targets.filter(s => s.currentMembers.length);
  let successCount = 0, failCount = 0;
  const errors = [];
  const setIds = [...new Set(active.map(s => s.setId))];
  for (const setId of setIds) {
    const list = active.filter(s => s.setId === setId);
    try {
      const current = bcartGet('/product_sets/' + setId);
      if (!current.ok || !current.data) throw new Error('BCART価格を取得できません');
      const changes = {}; list.forEach(s => { changes[s.key] = 'apply'; });
      const plan = spPlanSet_(spReadModel_(), current.data, changes, false);
      spApplyPlan_(plan, plan.token);
      successCount += list.length;
    } catch (e) { failCount = active.length - successCount; errors.push(e.message); break; }
  }
  addHistory({ userName: params._userName, code: '', name: '個別特価', type: '個別特価適用', before: '', after: '成功: ' + successCount + '件 / 失敗: ' + failCount + '件', result: failCount ? '一部失敗' : '成功' });
  return { ok: true, successCount: successCount, failCount: failCount, errors: errors, resolvedNow: 0, skippedPending: [...new Set(pending)] };
}


// ===================== 分割反映（v2.29.0）=====================
// 画面に進捗（n / 全件）を出すため、クライアントが items をチャンクに分けて
// applyGroupPrices / applyViewFilters を複数回呼ぶ。
// そのとき履歴と applied_member_ids は「最後の1回」だけ書きたいので is_final で制御する。
//
// ⚠️ 会員IDはクライアントから受け取らない（毎回サーバがシートから導出する）。
//    受け取れる形にすると、任意の会員へ特価を書ける／消せる口になるため。
//    applied_member_ids を最後まで更新しないので、途中のチャンクでも
//    removedMemberIds は同じ値になり、分割しても結果は変わらない。
function isFinalChunk_(params) {
  return params.is_final === undefined || params.is_final === true;
}

// このグループの明細に未反映(applied_at空)が残っていないか。
// クライアントが報告する集計だけを信じないための、サーバ側の裏取り。
function hasUnappliedDetails_(groupId) {
  const rows = apiReadFull_(getOrCreateSheet(SHEET_SP_DETAILS));
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1]) === String(groupId) && rows[i][0] && !String(rows[i][7] || '')) return true;
  }
  return false;
}

// 「BCARTに反映」した時点の会員IDを記録する。
// グループに会員を足しただけではBCARTは変わらないため、
// 『いま反映済みの会員』と『いまグループにいる会員』の差＝未反映、を出すのに使う。
function readAppliedMemberIds_(groupId) {
  const row = findGroupRowValues(groupId);
  if (!row) return [];
  return String(row[8] || '').split(',').map(x => x.trim()).filter(x => x);
}

function writeAppliedMemberIds_(groupId, memberIds) {
  const sheet = getOrCreateSheet(SHEET_SP_GROUPS);
  ensureSpGroupCodesHeader(sheet);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(groupId)) {
      const cell = sheet.getRange(i + 1, 9);
      cell.setNumberFormat('@');
      cell.setValue(memberIds.join(','));
      return true;
    }
  }
  return false;
}

// 複製はアプリ内の新規設定保存だけ。BCARTの価格・表示APIは呼ばない。
const SP_COPY_PENDING_KEY_ = 'SP_GROUP_COPY_PENDING_V1';
const SP_COPY_JOURNAL_SHEET_ = '特別価格_複製作業';
const SP_COPY_JOURNAL_HEADER_ = 'group_copy_journal_v1';
const SP_COPY_BATCH_ROWS_ = 100;

// 正本と同じファイルに復旧控えを置く。作成はGASエディタから明示実行する。
function setupGroupCopyJournal() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    setupGroupCopyJournal_();
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}

function setupGroupCopyJournal_() {
  const ss = getDataSpreadsheet_();
  let sheet = ss.getSheetByName(SP_COPY_JOURNAL_SHEET_);
  if (!sheet) {
    sheet = ss.insertSheet(SP_COPY_JOURNAL_SHEET_);
    sheet.getRange(1, 1).setValue(SP_COPY_JOURNAL_HEADER_);
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1).setValue(SP_COPY_JOURNAL_HEADER_);
  } else if (sheet.getRange(1, 1).getValue() !== SP_COPY_JOURNAL_HEADER_) {
    throw new Error('複製作業シートの見出しが一致しません。管理者に確認してください');
  }
  if (!sheet.isSheetHidden()) sheet.hideSheet();
}

function spCopyJournalSheet_() {
  const sheet = getDataSpreadsheet_().getSheetByName(SP_COPY_JOURNAL_SHEET_);
  if (!sheet || sheet.getRange(1, 1).getValue() !== SP_COPY_JOURNAL_HEADER_) {
    throw new Error('複製保存の準備ができていません。管理者に確認してください');
  }
  return sheet;
}

function spCopyEnsureRows_(sheet, lastRow) {
  const max = sheet.getMaxRows();
  if (lastRow > max) sheet.insertRowsAfter(max, lastRow - max);
}

function spCopyClearJournal_(sheet) {
  const count = sheet.getLastRow() - 1;
  if (count > 0) sheet.getRange(2, 1, count, 1).clearContent();
}

function spCopyLoadPending_(state) {
  // 旧版で作成済みの復旧控えも読み出す。
  if (!state.journalCells) return state;
  const cells = spCopyJournalSheet_().getRange(2, 1, state.journalCells, 1).getValues();
  const encoded = cells.map(([value]) => String(value).slice(1)).join('');
  if (spHash_(encoded) !== state.journalHash) {
    throw new Error('複製の復旧控えを照合できません。管理者に確認してください');
  }
  const pending = JSON.parse(encoded);
  if (pending.requestId !== state.requestId || pending.newId !== state.newId) {
    throw new Error('複製の復旧控えが一致しません。管理者に確認してください');
  }
  return pending;
}

function spCopyStartJournal_(props, pending) {
  const sheet = spCopyJournalSheet_();
  const encoded = JSON.stringify(pending);
  // セルの文字数制限に収める。接頭文字で数値や数式への変換を防ぐ。
  const rows = encoded.match(/.{1,16000}/gsu).map(part => ['#' + part]);
  const state = { requestId: pending.requestId, newId: pending.newId, completedRows: 0,
    journalCells: rows.length, journalHash: spHash_(encoded) };
  spCopyEnsureRows_(sheet, rows.length + 1);
  spCopyClearJournal_(sheet);
  sheet.getRange(2, 1, rows.length, 1).setValues(rows);
  SpreadsheetApp.flush();
  spCopyLoadPending_(state);
  // 控えの再読が済むまで、通常の特価更新を止める目印は付けない。
  props.setProperty(SP_COPY_PENDING_KEY_, JSON.stringify(state));
  return state;
}

function spCopyHiddenGroupId_() {
  const raw = PropertiesService.getScriptProperties().getProperty(SP_COPY_PENDING_KEY_);
  const state = raw ? JSON.parse(raw) : null;
  return state && state.journalCells ? state.newId : '';
}

function spCopyProgress_(pending, completedRows) {
  const detailCount = pending.detailRows.length;
  const viewCount = pending.viewRows.length;
  const remainingDetails = Math.max(0, detailCount - completedRows);
  const remainingViews = viewCount - Math.max(0, completedRows - detailCount);
  const remainingSteps = Math.ceil(remainingDetails / SP_COPY_BATCH_ROWS_) + Math.ceil(remainingViews / SP_COPY_BATCH_ROWS_) + 1;
  return { savedRows: completedRows, totalRows: detailCount + viewCount, remainingSteps: remainingSteps,
    groupName: pending.form.group_name };
}

function spCopySource_(groupId) {
  const groupRows = apiReadFull_(getOrCreateSheet(SHEET_SP_GROUPS));
  const found = groupRows.slice(1).filter(r => String(r[0]) === String(groupId));
  if (found.length !== 1) throw new Error('複製元のグループが見つからないか、IDが重複しています');
  const row = found[0];
  const group = { group_id: String(row[0]), group_name: String(row[1]), member_ids: String(row[2] || ''),
    note: String(row[4] || ''), use_view_filter: String(row[5]).toUpperCase() === 'TRUE',
    customer_codes: String(row[6] || ''), maker: String(row[7] || '') };
  const readItems = (sheetName, hasPrice) => {
    const seen = new Set();
    return apiReadFull_(getOrCreateSheet(sheetName)).slice(1)
      .filter(r => r[0] && String(r[1]) === group.group_id).map(r => {
        const id = String(r[2] || '');
        if (!/^[1-9]\d*$/.test(id) || seen.has(id)) throw new Error('複製元の商品セットIDが不正または重複しています');
        seen.add(id);
        const item = { product_set_id: id, product_no: String(r[3] || ''), product_set_name: String(r[4] || '') };
        if (hasPrice) item.unit_price = spPrice_(r[5]);
        return item;
      });
  };
  const source = { group: group, items: readItems(SHEET_SP_DETAILS, true), viewItems: readItems(SHEET_VF_DETAILS, false) };
  source.token = spHash_(source);
  return source;
}

function getCustomerGroupDuplicatePreview(params) {
  const lock = LockService.getScriptLock();
  if (!apiTimed_('lockWait', () => lock.tryLock(1000))) return { ok: false, error: '別の特価処理が実行中です。少し待ってください' };
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(SP_COPY_PENDING_KEY_);
    if (raw) {
      const state = JSON.parse(raw);
      const pending = spCopyLoadPending_(state);
      if (pending.sourceGroup.group_id !== String(params.source_group_id)) {
        return { ok: false, error: '前回の複製保存が未完了です。「' + pending.sourceGroup.group_name + '」の複製画面で保存を再開してください' };
      }
      const source = { group: pending.sourceGroup, token: pending.sourceToken,
        items: pending.detailRows.map(r => ({ product_set_id: r[2], product_no: r[3], product_set_name: r[4], unit_price: r[5] })),
        viewItems: pending.viewRows.map(r => ({ product_set_id: r[2], product_no: r[3], product_set_name: r[4] })) };
      return { ok: true, source: source, resume: pending.form, copy_request_id: pending.requestId,
        copy_progress: spCopyProgress_(pending, state.completedRows || 0) };
    }
    return { ok: true, source: spCopySource_(params.source_group_id) };
  } catch (e) { return { ok: false, error: e.message }; }
  finally { lock.releaseLock(); }
}

// Sheetsの文字列書式が変換する真偽値・価格だけを正規化する。他の列は厳密に照合する。
function spCopyComparableRow_(sheetName, row) {
  const normalized = row.slice();
  if (sheetName === SHEET_SP_GROUPS) {
    const value = normalized[5];
    if (value === true || value === 'TRUE' || value === 'true') normalized[5] = true;
    else if (value === false || value === 'FALSE' || value === 'false') normalized[5] = false;
    else throw new Error('複製先の例外表示設定が不正です。管理者の確認が必要です');
  } else if (sheetName === SHEET_SP_DETAILS) {
    normalized[5] = spPrice_(normalized[5]);
  }
  return normalized;
}

function spCopyMissingRows_(sheetName, existing, rows) {
  const expected = new Map(rows.map(row => [row[0], JSON.stringify(spCopyComparableRow_(sheetName, row))]));
  const found = new Set();
  existing.slice(1).forEach(row => {
    const id = String(row[0]);
    if (!expected.has(id)) return;
    const width = rows[0].length;
    if (found.has(id) || JSON.stringify(spCopyComparableRow_(sheetName, row.slice(0, width))) !== expected.get(id)) {
      throw new Error('複製先の保存内容が変わりました。管理者の確認が必要です');
    }
    found.add(id);
  });
  return rows.filter(row => !found.has(row[0]));
}

function spCopyWriteRows_(sheetName, rows, verifyOnly) {
  if (!rows.length) return;
  const sheet = getOrCreateSheet(sheetName);
  const existing = apiReadFull_(sheet);
  const missing = spCopyMissingRows_(sheetName, existing, rows);
  if (missing.length && !verifyOnly) {
    const start = sheet.getLastRow() + 1;
    spCopyEnsureRows_(sheet, start + missing.length - 1);
    const range = sheet.getRange(start, 1, missing.length, missing[0].length);
    // IDのカンマ連結・品番・コードを文字列として保持する。
    range.setNumberFormat('@');
    if (sheetName === SHEET_SP_DETAILS) sheet.getRange(start, 6, missing.length, 1).setNumberFormat('0.########');
    range.setValues(missing.map(row => row.map((value, column) => {
      if (sheetName === SHEET_SP_GROUPS && column === 5) value = value === true ? 'TRUE' : 'FALSE';
      return typeof value === 'string' && value.startsWith('=') ? "'" + value : value;
    })));
    SpreadsheetApp.flush();
    if (!spCopyMissingRows_(sheetName, apiReadFull_(sheet), rows).length) return;
  }
  if (missing.length) throw new Error('複製の保存結果を照合できません。管理者に確認してください');
}

function duplicateCustomerGroup(params) {
  const props = PropertiesService.getScriptProperties();
  const requestId = String(params.copy_request_id || '');
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(requestId)) throw new Error('複製の確認情報がありません。複製画面を開き直してください');
  const newId = 'GC' + requestId.replace(/-/g, '').toUpperCase();
  const raw = props.getProperty(SP_COPY_PENDING_KEY_);
  let state, pending;
  if (raw) {
    state = JSON.parse(raw);
    if (state.requestId !== requestId) throw new Error('前回の複製保存を完了してから操作してください');
    pending = spCopyLoadPending_(state);
  } else {
    const completed = apiReadFull_(getOrCreateSheet(SHEET_SP_GROUPS)).slice(1).find(r => String(r[0]) === newId);
    if (completed) return { ok: true, done: true, group_id: newId, alreadyCreated: true, message: '前回保存したグループを確認しました。重複作成していません' };
    const source = spCopySource_(params.source_group_id);
    if (!params.source_token || params.source_token !== source.token) throw new Error('複製元が確認後に変わりました。複製画面を開き直してください');
    const name = String(params.group_name || '').trim();
    if (!name) throw new Error('グループ名は必須です');
    const names = apiReadFull_(getOrCreateSheet(SHEET_SP_GROUPS));
    if (names.slice(1).some(r => r[0] && String(r[1]).trim() === name)) throw new Error('同じグループ名があります。新しい名前を付けてください');
    const ids = spIds_(params.member_ids || '').join(',');
    const codes = [...new Set(String(params.customer_codes || '').split(',').map(v => v.trim()).filter(Boolean))].join(',');
    if (!Array.isArray(params.items) || params.items.length !== source.items.length) throw new Error('複製する価格明細が一致しません。複製画面を開き直してください');
    const allowedIds = new Set(source.items.map(item => item.product_set_id));
    const prices = new Map();
    params.items.forEach(item => {
      const id = String(item && item.product_set_id);
      if (prices.has(id) || !allowedIds.has(id)) throw new Error('複製する商品が不正または重複しています');
      prices.set(id, spPrice_(item.unit_price));
    });
    const form = { group_name: name, maker: String(params.maker || '').trim(), note: String(params.note || '').trim(),
      member_ids: ids, customer_codes: codes, use_view_filter: params.use_view_filter === true,
      copy_view_filters: params.copy_view_filters === true,
      items: source.items.map(item => ({ product_set_id: item.product_set_id, unit_price: prices.get(item.product_set_id) })) };
    const date = new Date().toLocaleString('ja-JP');
    pending = { requestId: requestId, newId: newId, sourceGroup: source.group, sourceToken: source.token, form: form,
      groupRows: [[newId, name, ids, date, form.note, form.use_view_filter, codes, form.maker, '']],
      detailRows: source.items.map((item, i) => ['DC' + newId.slice(2) + '_' + i, newId, item.product_set_id,
        item.product_no, item.product_set_name, prices.get(item.product_set_id), date, '', '', '', 'v1']),
      viewRows: form.copy_view_filters ? source.viewItems.map((item, i) => ['VC' + newId.slice(2) + '_' + i, newId,
        item.product_set_id, item.product_no, item.product_set_name, '']) : [] };
    // 列契約を確認してから記録する。反映済み会員・価格・日時はコピーしない。
    const groups = getOrCreateSheet(SHEET_SP_GROUPS);
    const headers = groups.getRange(1, 7, 1, 3).getValues()[0];
    if (spHash_(headers) !== spHash_(['customer_codes', 'maker', 'applied_member_ids'])) throw new Error('グループ列の構成が一致しません');
    if (pending.groupRows[0].some(value => typeof value === 'string' && value.length > 50000)) {
      throw new Error('グループ名・メモなどの入力が長すぎます');
    }
    if (source.items.length) spSnapshotSchema_(SHEET_SP_DETAILS, true);
    state = spCopyStartJournal_(props, pending);
    if (params.copy_steps === true) return { ok: true, done: false, progress: spCopyProgress_(pending, 0) };
  }
  // 各回の読戻し後に進捗を記録する。応答が途切れても、同じ明細IDを再照合する。
  const detailCount = pending.detailRows.length;
  const total = detailCount + pending.viewRows.length;
  const done = state.completedRows || 0;
  if (state.journalCells && params.copy_steps === true && done < total) {
    const inDetails = done < detailCount;
    const rows = inDetails ? pending.detailRows : pending.viewRows;
    const offset = inDetails ? done : done - detailCount;
    const batch = rows.slice(offset, offset + SP_COPY_BATCH_ROWS_);
    spCopyWriteRows_(inDetails ? SHEET_SP_DETAILS : SHEET_VF_DETAILS, batch);
    state.completedRows = done + batch.length;
    props.setProperty(SP_COPY_PENDING_KEY_, JSON.stringify(state));
    return { ok: true, done: false, progress: spCopyProgress_(pending, state.completedRows) };
  }
  const verifyOnly = !!state.journalCells && params.copy_steps === true;
  spCopyWriteRows_(SHEET_SP_DETAILS, pending.detailRows, verifyOnly);
  spCopyWriteRows_(SHEET_VF_DETAILS, pending.viewRows, verifyOnly);
  // 最後にグループ行を登録し、全明細が揃うまで画面に出さない。
  spCopyWriteRows_(SHEET_SP_GROUPS, pending.groupRows);
  props.deleteProperty(SP_COPY_PENDING_KEY_);
  if (state.journalCells) {
    try {
      spCopyClearJournal_(spCopyJournalSheet_());
      SpreadsheetApp.flush();
    } catch (e) { Logger.log('複製作業シートの控え消去に失敗しました'); }
  }
  let historyWarning = false;
  try {
    addHistory({ userName: params._userName, code: '', name: pending.form.group_name, type: '導入サロングループ複製',
      before: pending.sourceGroup.group_name, after: 'アプリ保存のみ / 特価' + pending.detailRows.length + '件 / 例外表示' + pending.viewRows.length + '件', result: '成功' });
  } catch (e) { historyWarning = true; }
  return { ok: true, done: true, group_id: newId, savedCount: pending.detailRows.length, viewCount: pending.viewRows.length,
    historyWarning: historyWarning, message: '複製したグループを保存しました。BCARTへの反映は価格設定から行ってください' };
}


function saveCustomerGroup(params) {
  const sheet = getOrCreateSheet(SHEET_SP_GROUPS);
  ensureSpGroupCodesHeader(sheet);
  const rows = apiReadFull_(sheet);
  const memberIds = params.member_ids || '';
  // customer_codes は渡されたときだけ更新（会員選択モーダル等からの保存で消さない）
  const hasCodes = params.customer_codes !== undefined && params.customer_codes !== null;
  // maker も同様に、渡されたときだけ更新する
  const hasMaker = params.maker !== undefined && params.maker !== null;

  const uvf = params.use_view_filter === true || params.use_view_filter === 'TRUE' ? 'TRUE' : 'FALSE';
  if (params.group_id) {
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === params.group_id) {
        sheet.getRange(i + 1, 2).setValue(params.group_name);
        const mCell = sheet.getRange(i + 1, 3);
        mCell.setNumberFormat('@');
        mCell.setValue(memberIds);
        sheet.getRange(i + 1, 5).setValue(params.note || '');
        sheet.getRange(i + 1, 6).setValue(uvf);
        if (hasCodes) {
          const cCell = sheet.getRange(i + 1, 7);
          cCell.setNumberFormat('@');
          cCell.setValue(String(params.customer_codes));
        }
        if (hasMaker) {
          const kCell = sheet.getRange(i + 1, 8);
          kCell.setNumberFormat('@');
          kCell.setValue(String(params.maker));
        }
        return { ok: true, group_id: params.group_id };
      }
    }
  }

  const newId = 'G' + new Date().getTime().toString(36).toUpperCase();
  sheet.appendRow([newId, params.group_name, '', new Date().toLocaleString('ja-JP'), params.note || '', uvf]);
  const lastRow = sheet.getLastRow();
  const mCell = sheet.getRange(lastRow, 3);
  mCell.setNumberFormat('@');
  mCell.setValue(memberIds);
  if (hasCodes) {
    const cCell = sheet.getRange(lastRow, 7);
    cCell.setNumberFormat('@');
    cCell.setValue(String(params.customer_codes));
  }
  if (hasMaker) {
    const kCell = sheet.getRange(lastRow, 8);
    kCell.setNumberFormat('@');
    kCell.setValue(String(params.maker));
  }
  return { ok: true, group_id: newId };
}

// 得意先コードをグループのcustomer_codes列だけに追記する（既存の会員・note・use_view_filterは変更しない）。
// saveCustomerGroupは全項目上書き型で会員を"置換"してしまうため流用できず、この専用アクションを用意した。
// 特価もれ検出①の結果から選択会員を（既存/新規）グループへ追加する動線で使う。
function addCustomerCodesToGroup(params) {
  const codes = (params.codes || []).map(c => String(c).trim()).filter(c => c);
  if (codes.length === 0) return { ok: false, error: 'codesが空です' };

  ensureSpGroupCodesHeader(getOrCreateSheet(SHEET_SP_GROUPS));
  const sheet = getOrCreateSheet(SHEET_SP_GROUPS);
  const rows = apiReadFull_(sheet);

  if (params.group_id) {
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(params.group_id)) {
        const existing = String(rows[i][6] || '').split(',').map(s => s.trim()).filter(s => s);
        const existingNorm = new Set(existing.map(normCode_));
        let added = 0;
        codes.forEach(code => {
          if (!existingNorm.has(normCode_(code))) {
            existing.push(code);
            existingNorm.add(normCode_(code));
            added++;
          }
        });
        const cCell = sheet.getRange(i + 1, 7);
        cCell.setNumberFormat('@');
        cCell.setValue(existing.join(','));
        addHistory({
          userName: params._userName, code: '', name: String(rows[i][1] || ''),
          type: 'グループ会員追加(特価もれ)', before: '', after: String(rows[i][1] || '') + ' / ' + added + '件',
          result: '成功'
        });
        return { ok: true, group_id: String(params.group_id), group_name: String(rows[i][1] || ''), added: added };
      }
    }
    return { ok: false, error: '指定されたグループが見つかりません' };
  }

  if (!params.group_name) return { ok: false, error: 'group_idまたはgroup_nameが必要です' };
  const newId = 'G' + new Date().getTime().toString(36).toUpperCase();
  sheet.appendRow([newId, params.group_name, '', new Date().toLocaleString('ja-JP'), '', 'FALSE']);
  const lastRow = sheet.getLastRow();
  const cCell = sheet.getRange(lastRow, 7);
  cCell.setNumberFormat('@');
  cCell.setValue(codes.join(','));

  addHistory({
    userName: params._userName, code: '', name: params.group_name,
    type: 'グループ会員追加(特価もれ)', before: '', after: params.group_name + ' / ' + codes.length + '件（新規グループ）',
    result: '成功'
  });

  return { ok: true, group_id: newId, group_name: params.group_name, added: codes.length };
}



function getProductSetsForFeature(params) {
  const featureId = String(params.featureId);
  const products = bcartGetAll('/products');
  if (!products.ok) return products;
  const allSets = bcartGetAll('/product_sets');
  if (!allSets.ok) return allSets;

  const setByProductId = {};
  allSets.data.forEach(s => {
    if (!setByProductId[s.product_id]) setByProductId[s.product_id] = [];
    setByProductId[s.product_id].push(s);
  });

  const matchProducts = products.data.filter(p =>
    String(p.feature_id1 || '') === featureId ||
    String(p.feature_id2 || '') === featureId ||
    String(p.feature_id3 || '') === featureId
  );

  const sets = [];
  matchProducts.forEach(p => {
    (setByProductId[p.id] || []).forEach(s => {
      sets.push({
        id:            s.id,
        product_no:    s.product_no || '',
        name:          s.name || p.name || '',
        unit_price:    s.unit_price || 0,
        special_price: s.special_price || {}
      });
    });
  });

  sets.sort((a, b) => String(a.product_no).localeCompare(String(b.product_no)));
  return { ok: true, sets: sets };
}

// ③ アプリ保存時にapplied_atをクリア（未反映状態にする）
function saveSpecialPriceDetails(params) {
  if (!findGroupRowValues(params.group_id)) throw new Error('指定されたグループが見つかりません');
  if (!Array.isArray(params.items) || !params.items.length) throw new Error('保存する特価がありません');
  const uniqueSetIds = new Set();
  params.items.forEach(item => {
    const id = String(item.product_set_id || '');
    if (!/^[1-9]\d*$/.test(id) || uniqueSetIds.has(id)) throw new Error('商品セットIDが不正または重複しています');
    uniqueSetIds.add(id); spPrice_(item.unit_price);
  });
  spSnapshotSchema_(SHEET_SP_DETAILS, true);
  const detailSheet = getOrCreateSheet(SHEET_SP_DETAILS);
  let detailRows = apiReadFull_(detailSheet);

  // v2.38.0: 1件ずつ setValue×4 ＋ 50ms待ち（100件で約400回の書込＋5秒）だったのを、
  // 「既存行の更新は連続する行ごとに1回」「新規行は最後に1回」のまとめ書きにした（総合レビュー P3）。
  // 書く値・列・新規行の反映状態（v1）は従来と同じ。間の行を読み直した値で上書きしないよう、
  // 更新は連続する行のかたまり単位でだけ書く。
  const nowStr = new Date().toLocaleString('ja-JP');
  const rowIndexByKey = {};
  const usedIds = new Set();
  for (let i = 1; i < detailRows.length; i++) {
    usedIds.add(String(detailRows[i][0]));
    const key = String(detailRows[i][1]) + ' ' + String(detailRows[i][2]);
    if (!(key in rowIndexByKey)) rowIndexByKey[key] = i;   // 従来どおり最初に一致した行を更新する
  }
  const updates = [];   // { row: シート行番号, values: [E,F,G,H] }
  const newRows = [];
  params.items.forEach(item => {
    const key = String(params.group_id) + ' ' + String(item.product_set_id);
    const i = rowIndexByKey[key];
    if (i !== undefined) {
      updates.push({ row: i + 1, values: [item.product_set_name || '', item.unit_price, nowStr, ''] });  // ③ applied_atをクリア（未反映）
      detailRows[i][5] = item.unit_price;
    } else {
      // IDは従来と同じ形式。待ち時間を入れないので、既存・同一要求内との重複を確認して作り直す
      let newId;
      do {
        newId = 'D' + new Date().getTime().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 5);
      } while (usedIds.has(newId));
      usedIds.add(newId);
      newRows.push([newId, params.group_id, item.product_set_id, item.product_no || '', item.product_set_name || '', item.unit_price, nowStr, '']);  // ③ applied_at空で追加
    }
  });
  updates.sort((a, b) => a.row - b.row);
  for (let k = 0; k < updates.length;) {
    let end = k;
    while (end + 1 < updates.length && updates[end + 1].row === updates[end].row + 1) end++;
    const block = updates.slice(k, end + 1);
    detailSheet.getRange(block[0].row, 5, block.length, 4).setValues(block.map(u => u.values));
    k = end + 1;
  }
  if (newRows.length) {
    const firstRow = detailSheet.getLastRow() + 1;
    detailSheet.getRange(firstRow, 1, newRows.length, 8).setValues(newRows);
    const schema = spSnapshotSchema_(SHEET_SP_DETAILS, true);
    schema.sheet.getRange(firstRow, schema.start, newRows.length, 3).setValues(newRows.map(() => ['', '', 'v1']));
    newRows.forEach(r => detailRows.push(r));
  }

  addHistory({
    userName: params._userName,
    code: '', name: params.group_id,
    type: '特別価格アプリ保存',
    before: '', after: params.items.length + '件',
    result: '成功'
  });
  return { ok: true, savedCount: params.items.length };
}

// ③ BCART反映時にapplied_atを記録




// ===================== 例外表示設定 =====================
const VF_FILTER_VALUE = '非会員,通常会員,1,2';

function getSpecialPriceCurrent(params) {
  const setIds = (params.product_set_ids || []).map(String);

  // v2.28.0: 全件取得をやめ、必要な商品セットだけをidsで取る
  const allSets = bcartGetSetsByIds_(setIds);
  if (!allSets.ok) return allSets;

  const results = setIds.map(setId => {
    const setData = allSets.data.find(s => String(s.id) === setId);
    if (!setData) return { product_set_id: setId, error: '商品セットが見つかりません' };
    return {
      product_set_id: setId,
      unit_price: setData.unit_price,
      all_special: setData.special_price || {}
    };
  });

  return { ok: true, results: results };
}

function getViewFilterCurrent(params) {
  const memberIds = params.member_ids || [];
  const results = [];
  (params.product_set_ids || []).forEach(setId => {
    const res = bcartGet('/product_sets/' + setId);
    if (res.ok && res.data) {
      const cur = res.data;
      const curVcid  = String(cur.visible_customer_id || '');
      const curFilter = String(cur.view_group_filter || '');
      const existingIds = curVcid.split(',').map(s => s.trim()).filter(s => s);
      const mergedIds   = [...new Set([...existingIds, ...memberIds])];
      results.push({
        product_set_id:            setId,
        before_view_group_filter:  curFilter,
        before_visible_customer_id: curVcid,
        after_view_group_filter:   VF_FILTER_VALUE,
        after_visible_customer_id: mergedIds.join(','),
        already_set:               memberIds.every(id => existingIds.includes(id)) && curFilter === VF_FILTER_VALUE
      });
    } else {
      results.push({ product_set_id: setId, error: res.error || '取得失敗' });
    }
    Utilities.sleep(100);
  });
  return { ok: true, results: results };
}

// ③ アプリ保存時にapplied_atをクリア（VF）
function saveViewFilterDetails(params) {
  const sheet = getOrCreateSheet(SHEET_VF_DETAILS);
  let rows = apiReadFull_(sheet);

  params.items.forEach(item => {
    let found = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]) === params.group_id && String(rows[i][2]) === String(item.product_set_id)) {
        sheet.getRange(i + 1, 5).setValue(item.product_set_name || '');
        sheet.getRange(i + 1, 6).setValue('');  // ③ applied_atをクリア（未反映）
        rows[i][4] = item.product_set_name;
        found = true;
        break;
      }
    }
    if (!found) {
      const newId = 'V' + new Date().getTime().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 4);
      const newRow = [newId, params.group_id, item.product_set_id, item.product_no || '', item.product_set_name || '', ''];  // ③ applied_at空で追加
      sheet.appendRow(newRow);
      rows.push(newRow);
    }
    Utilities.sleep(50);
  });

  addHistory({
    userName: params._userName, code: '', name: params.group_id,
    type: '例外表示アプリ保存', before: '', after: params.items.length + '件', result: '成功'
  });
  return { ok: true, savedCount: params.items.length };
}

// ③ BCART反映時にapplied_atを記録（VF）
function applyViewFilters(params) {
  const eff = getGroupEffectiveMembers(params.group_id);
  const memberIds = eff.memberIds;
  if (memberIds.length === 0) {
    if (eff.unresolvedCodes.length > 0) {
      return { ok: false, error: '有効な会員がいません（未登録の得意先コード: ' + eff.unresolvedCodes.join(', ') + '）' };
    }
    return { ok: false, error: 'グループの会員ID・得意先コードが設定されていません' };
  }

  const vfSheet = getOrCreateSheet(SHEET_VF_DETAILS);
  let vfRows = apiReadFull_(vfSheet);

  let successCount = 0, failCount = 0;
  const errors = [];

  params.items.forEach(item => {
    const cur = bcartGet('/product_sets/' + item.product_set_id);
    let existingIds = [];
    if (cur.ok && cur.data) {
      existingIds = String(cur.data.visible_customer_id || '').split(',').map(s => s.trim()).filter(s => s);
    }
    const merged = [...new Set([...existingIds, ...memberIds])].join(',');

    const res = bcartPatch('/product_sets/' + item.product_set_id, {
      view_group_filter:   VF_FILTER_VALUE,
      visible_customer_id: merged
    });
    if (res.ok) {
      successCount++;
      // ③ applied_atに反映時刻を記録
      const nowStr = new Date().toLocaleString('ja-JP');
      for (let i = 1; i < vfRows.length; i++) {
        if (String(vfRows[i][1]) === params.group_id && String(vfRows[i][2]) === String(item.product_set_id)) {
          vfSheet.getRange(i + 1, 6).setValue(nowStr);
          vfRows[i][5] = nowStr;
          break;
        }
      }
    } else {
      failCount++;
      errors.push('setId ' + item.product_set_id + ': ' + res.error);
    }
    Utilities.sleep(150);
  });

  // 分割反映の途中では履歴を書かない（1操作1行に保つ）
  if (isFinalChunk_(params)) {
    const totalSuccess = Number(params.prior_success || 0) + successCount;
    const totalFail    = Number(params.prior_fail || 0) + failCount;
    addHistory({
      userName: params._userName, code: '', name: params.group_id,
      type: '例外表示適用',
      before: '', after: '成功: ' + totalSuccess + '件 / 失敗: ' + totalFail + '件' + (eff.unresolvedCodes.length > 0 ? ' / 未登録保留: ' + eff.unresolvedCodes.length + '件' : ''),
      result: totalFail > 0 ? '一部失敗' : '成功'
    });
  }
  return { ok: true, successCount: successCount, failCount: failCount, errors: errors, memberCount: memberIds.length, unresolvedCodes: eff.unresolvedCodes };
}

function deleteViewFilterDetail(params) {
  const memberIds = getGroupEffectiveMembers(params.group_id).memberIds;

  if (params.product_set_id && memberIds.length > 0) {
    const cur = bcartGet('/product_sets/' + params.product_set_id);
    if (cur.ok && cur.data) {
      let ids = String(cur.data.visible_customer_id || '').split(',').map(s => s.trim()).filter(s => s);
      ids = ids.filter(id => !memberIds.includes(id));
      const patch = { visible_customer_id: ids.join(',') };
      if (ids.length === 0) patch.view_group_filter = '';
      bcartPatch('/product_sets/' + params.product_set_id, patch);
    }
  }

  const sheet = getOrCreateSheet(SHEET_VF_DETAILS);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === params.detail_id) { sheet.deleteRow(i + 1); break; }
  }

  addHistory({
    userName: params._userName, code: '', name: 'group:' + params.group_id + ' / set:' + params.product_set_id,
    type: '例外表示削除', before: '', after: '', result: '成功'
  });
  return { ok: true };
}

// ===================== 個別特価（1得意先×1商品） =====================

// 品番の正規化（数値なら先頭0を除去して統一。CSVコード⇔product_no照合用）
function normalizeProductNo(v) {
  const s = String(v == null ? '' : v).trim();
  if (!s) return '';
  const n = parseInt(s, 10);
  return (!isNaN(n) && /^\d+$/.test(s)) ? String(n) : s.toLowerCase();
}

// 一括保存（貼り付けインポート兼用）。items: [{customer_code, product_no, unit_price, note}]
// 会員未登録の得意先コードは member_id 空欄＝保留として保持し、反映時に再解決する
function saveIndividualPrices(params) {
  const items = params.items || [];
  if (items.length === 0) return { ok: false, error: '登録データがありません' };
  if (items.length > 500) return { ok: false, error: '一度に登録できるのは500件までです' };

  const allSets = bcartGetAll('/product_sets');
  if (!allSets.ok) return allSets;
  const setByNo = {};
  allSets.data.forEach(s => {
    const key = normalizeProductNo(s.product_no);
    if (key && !setByNo[key]) setByNo[key] = s;
  });

  const customers = fetchCustomersCached();  // 取得失敗でも保留として登録は続行

  spSnapshotSchema_(SHEET_SP_INDIVIDUAL, true);
  const sheet = getOrCreateSheet(SHEET_SP_INDIVIDUAL);
  const rows = apiReadFull_(sheet);
  const rowKey = {};  // customer_code|product_set_id → 行番号
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) rowKey[String(rows[i][1]) + '|' + String(rows[i][4])] = i + 1;
  }

  let added = 0, updated = 0;
  const unknownProducts = [];
  const pendingCodes = [];
  const nowStr = new Date().toLocaleString('ja-JP');

  items.forEach(item => {
    const code = String(item.customer_code || '').trim();
    const pno = normalizeProductNo(item.product_no);
    const price = Number(item.unit_price);
    if (!code || !pno || !(price > 0)) return;
    const set = setByNo[pno];
    if (!set) { unknownProducts.push(String(item.product_no)); return; }

    let memberId = '', memberName = '';
    if (customers.ok) {
      const m = customers.byExtId[code];
      if (m) { memberId = String(m.id); memberName = m.comp_name || m.name || ''; }
    }
    if (!memberId) pendingCodes.push(code);

    const key = code + '|' + String(set.id);
    if (rowKey[key]) {
      const r = rowKey[key];
      sheet.getRange(r, 3).setValue(memberId);
      if (memberName) sheet.getRange(r, 4).setValue(memberName);
      sheet.getRange(r, 8).setValue(price);
      sheet.getRange(r, 9).setValue(nowStr);
      sheet.getRange(r, 10).setValue('');  // 価格変更＝未反映に戻す
      if (item.note !== undefined && item.note !== null) sheet.getRange(r, 11).setValue(String(item.note));
      updated++;
    } else {
      const newId = 'I' + new Date().getTime().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 6);
      sheet.appendRow([newId, code, memberId, memberName, set.id, String(set.product_no || ''), set.name || '', price, nowStr, '', String(item.note || '')]);
      rowKey[key] = sheet.getLastRow();
      spMarkNewSource_(SHEET_SP_INDIVIDUAL, sheet.getLastRow());
      added++;
    }
  });

  addHistory({
    userName: params._userName, code: '', name: '個別特価',
    type: '個別特価アプリ保存',
    before: '',
    after: '新規' + added + '件 / 更新' + updated + '件' + (pendingCodes.length > 0 ? ' / 未登録保留' + [...new Set(pendingCodes)].length + '件' : ''),
    result: unknownProducts.length > 0 ? '一部スキップ' : '成功'
  });

  return {
    ok: true, added: added, updated: updated,
    pendingCodes: [...new Set(pendingCodes)],
    unknownProducts: [...new Set(unknownProducts)]
  };
}

// BCART反映。product_set単位でPATCHをまとめ、保留行（会員未登録）は反映前に再解決を試みる




// ===================== マスター整合チェック =====================
// BCART実態（special_price）とアプリ内マスター（グループ明細＋個別特価）を突合する
function auditSpecialPrices(params) {
  const allSets = bcartGetAll('/product_sets');
  if (!allSets.ok) return allSets;
  const customers = fetchCustomersCached();
  const memberName = function(id) {
    return (customers.ok && customers.byId[id]) ? (customers.byId[id].comp_name || customers.byId[id].name || '') : '';
  };
  const memberCode = function(id) {
    return (customers.ok && customers.byId[id]) ? customers.byId[id].ext_id : '';
  };

  // 除外設定を読み込み、会員ID・得意先コードのSetを構築（チェック対象外の得意先）
  const { excludedMemberIds, excludedCodes } = buildAuditExclusionSets_(customers);
  let excludedCount = 0;

  // 期待値マップ expected[setId][memberId] = {price, source, sourceType, groupId}
  const expected = spAuditExpected_(spReadModel_());
  const pendingCodes = {};  // 未登録得意先コード → 出所

  const groupSheet = getOrCreateSheet(SHEET_SP_GROUPS);
  const groupRows = apiReadFull_(groupSheet);
  const groupInfo = {};
  for (let i = 1; i < groupRows.length; i++) {
    if (!groupRows[i][0]) continue;
    const gid = String(groupRows[i][0]);
    const manual = String(groupRows[i][2] || '').split(',').map(s => s.trim()).filter(s => s);
    const codes = String(groupRows[i][6] || '').split(',').map(s => s.trim()).filter(s => s);
    const r = resolveCustomerCodes(codes);
    r.unresolved.forEach(code => { pendingCodes[code] = 'グループ: ' + String(groupRows[i][1]); });
    groupInfo[gid] = { name: String(groupRows[i][1]), memberIds: [...new Set(manual.concat(r.memberIds))] };
  }

  const detailSheet = getOrCreateSheet(SHEET_SP_DETAILS);
  const detailRows = apiReadFull_(detailSheet);
  for (let i = 1; i < detailRows.length; i++) {
    if (!detailRows[i][0]) continue;
    const gid = String(detailRows[i][1]);
    const g = groupInfo[gid];
    if (!g) continue;
    const setId = String(detailRows[i][2]);
    const price = Number(detailRows[i][5]);
    if (!expected[setId]) expected[setId] = {};

  }

  const indSheet = getOrCreateSheet(SHEET_SP_INDIVIDUAL);
  const indRows = apiReadFull_(indSheet);
  for (let i = 1; i < indRows.length; i++) {
    if (!indRows[i][0]) continue;
    const mid = String(indRows[i][2] || '');
    const code = String(indRows[i][1] || '');
    if (!mid) { if (!pendingCodes[code]) pendingCodes[code] = '個別特価'; continue; }
    const setId = String(indRows[i][4]);
    if (!expected[setId]) expected[setId] = {};

  }

  // BCART実態と突合
  const unmanaged = [], mismatch = [], missing = [];
  let bcartEntries = 0, matched = 0;
  const LIMIT = 300;
  allSets.data.forEach(s => {
    const setId = String(s.id);
    const actual = expandSpecialPrice_(s.special_price);
    const exp = expected[setId] || {};
    Object.keys(actual).forEach(mid => {
      if (excludedMemberIds.has(mid)) { excludedCount++; return; }
      bcartEntries++;
      if (exp[mid] === undefined) {
        if (unmanaged.length < LIMIT) unmanaged.push({ product_no: String(s.product_no || ''), set_name: s.name || '', member_id: mid, member_name: memberName(mid), customer_code: memberCode(mid), bcart_price: actual[mid], set_id: setId });
      } else if (Number(exp[mid].price) !== Number(actual[mid])) {
        if (mismatch.length < LIMIT) mismatch.push({ product_no: String(s.product_no || ''), set_name: s.name || '', member_id: mid, member_name: memberName(mid), customer_code: memberCode(mid), bcart_price: actual[mid], expected_price: exp[mid].price, source: exp[mid].source, set_id: setId, source_type: exp[mid].sourceType, group_id: exp[mid].groupId });
      } else {
        matched++;
      }
    });
    Object.keys(exp).forEach(mid => {
      if (actual[mid] === undefined) {
        if (excludedMemberIds.has(mid)) { excludedCount++; return; }
        if (missing.length < LIMIT) missing.push({ product_no: String(s.product_no || ''), set_name: s.name || '', member_id: mid, member_name: memberName(mid), customer_code: memberCode(mid), expected_price: exp[mid].price, source: exp[mid].source, set_id: setId, source_type: exp[mid].sourceType, group_id: exp[mid].groupId });
      }
    });
    delete expected[setId];
  });
  // アプリ内マスターにあるがBCARTに商品セット自体が存在しない
  Object.keys(expected).forEach(setId => {
    Object.keys(expected[setId]).forEach(mid => {
      if (excludedMemberIds.has(mid)) { excludedCount++; return; }
      const e = expected[setId][mid];
      if (missing.length < LIMIT) missing.push({ product_no: '(セットID:' + setId + ')', set_name: '商品セットがBCARTに存在しません', member_id: mid, member_name: memberName(mid), customer_code: memberCode(mid), expected_price: e.price, source: e.source, set_id: setId, source_type: e.sourceType, group_id: e.groupId, set_missing: true });
    });
  });

  const pending = Object.keys(pendingCodes).filter(code => {
    if (excludedCodes.has(normCode_(code))) { excludedCount++; return false; }
    return true;
  }).map(code => ({ customer_code: code, source: pendingCodes[code] }));

  return {
    ok: true,
    summary: {
      sets: allSets.data.length,
      bcartEntries: bcartEntries,
      matched: matched,
      unmanaged: unmanaged.length,
      mismatch: mismatch.length,
      missing: missing.length,
      pending: pending.length,
      excluded: excludedCount
    },
    unmanaged: unmanaged, mismatch: mismatch, missing: missing, pending: pending,
    truncated: unmanaged.length >= LIMIT || mismatch.length >= LIMIT || missing.length >= LIMIT
  };
}

// ===================== 特価もれ検出（販売実績×BCART特価設定） =====================
// sales.db由来の集計CSV（price_audit_seed.csv/price_audit_activity.csv）とBCART実態を突合する。
// auditSpecialPrices（アプリのマスター↔BCART）とは情報源が異なり、こちらは販売履歴↔BCARTを直接照合する。
function auditSalesVsBcart(params) {
  if (!PRICE_AUDIT_FOLDER_ID) {
    return { ok: false, error: 'PRICE_AUDIT_FOLDER_ID_NOT_SET: スクリプトプロパティにPRICE_AUDIT_FOLDER_IDを設定してください' };
  }

  const seedRes = loadAuditCsv_(PRICE_AUDIT_FOLDER_ID, PRICE_AUDIT_SEED);
  if (!seedRes.ok) return seedRes;
  const activityRes = loadAuditCsv_(PRICE_AUDIT_FOLDER_ID, PRICE_AUDIT_ACTIVITY);
  if (!activityRes.ok) return activityRes;

  const ageHours = (new Date() - seedRes.updatedAtDate) / (1000 * 60 * 60);
  const stale = ageHours > PRICE_AUDIT_STALE_HOURS;
  const csvUpdatedAt = seedRes.updatedAtDate.toLocaleString('ja-JP');

  const allSets = bcartGetAll('/product_sets');
  if (!allSets.ok) return allSets;
  const customers = fetchCustomersCached();

  // 得意先コード（正規化）→ 会員 のマップを1回だけ構築（行ごとの線形探索を避ける）
  const memberByNormCode = {};
  if (customers.ok) {
    customers.members.forEach(m => {
      if (m.ext_id) {
        const nc = normCode_(m.ext_id);
        if (!memberByNormCode[nc]) memberByNormCode[nc] = m;
      }
    });
  }

  // 品番（正規化）→ 商品セット、(setId|memberId) → BCART特価 のマップ
  const setByNormProductNo = {};
  const specialByKey = {};
  allSets.data.forEach(s => {
    const npno = normCode_(s.product_no);
    if (npno && !setByNormProductNo[npno]) setByNormProductNo[npno] = s;
    const actual = expandSpecialPrice_(s.special_price);
    Object.keys(actual).forEach(mid => { specialByKey[String(s.id) + '|' + mid] = actual[mid]; });
  });

  const { excludedMemberIds, excludedCodes } = buildAuditExclusionSets_(customers);

  // 直近の販売実績ペア（得意先×商品・正規化キー）
  const activitySet = new Set();
  activityRes.rows.forEach(row => {
    const nc = normCode_(row['得意先コード']);
    const npno = normCode_(row['商品コード']);
    if (nc && npno) activitySet.add(nc + '|' + npno);
  });

  const missing = [], mismatch = [];
  let matched = 0, excludedCount = 0, unregisteredCount = 0, noBcartProductCount = 0;
  const LIMIT = 300;

  seedRes.rows.forEach(row => {
    const code = row['得意先コード'];
    const ncCode = normCode_(code);
    if (excludedCodes.has(ncCode)) { excludedCount++; return; }

    const member = memberByNormCode[ncCode];
    if (!member) { unregisteredCount++; return; }
    const memberId = String(member.id);
    if (excludedMemberIds.has(memberId)) { excludedCount++; return; }

    const npno = normCode_(row['商品コード']);
    const set = setByNormProductNo[npno];
    if (!set) { noBcartProductCount++; return; }

    const setId = String(set.id);
    const expectedPrice = Number(row['実勢価格']);
    const salonPrice = Number(row['サロン価']);
    const rate = salonPrice ? Math.round((expectedPrice / salonPrice) * 1000) / 10 : null;
    const baseRow = {
      product_no: String(set.product_no || row['商品コード'] || ''),
      set_name: set.name || row['商品名'] || '',
      customer_code: code, member_id: memberId, member_name: member.comp_name || member.name || '',
      set_id: setId, expected_price: expectedPrice,
      count: Number(row['回数']) || 0, last_sale_date: row['最終売上日'] || '',
      salon_price: salonPrice, rate: rate,
      price_variance: Number(row['価格ばらつき数']) || 1,
      source: '販売実績'
    };

    const bcartPrice = specialByKey[setId + '|' + memberId];
    if (bcartPrice === undefined) {
      if (missing.length < LIMIT) missing.push(baseRow);
    } else if (isNaN(bcartPrice) || Math.abs(Number(bcartPrice) - expectedPrice) > 0.01) {
      if (mismatch.length < LIMIT) {
        const row2 = Object.assign({}, baseRow, {
          bcart_price: bcartPrice,
          diff: Math.round((expectedPrice - Number(bcartPrice)) * 100) / 100
        });
        mismatch.push(row2);
      }
    } else {
      matched++;
    }
  });

  // ③休眠特価: BCART全特価エントリのうち、会員が得意先に解決でき・除外でなく・直近実績が無いもの
  const dormant = [];
  allSets.data.forEach(s => {
    const actual = expandSpecialPrice_(s.special_price);
    const npno = normCode_(s.product_no);
    Object.keys(actual).forEach(mid => {
      if (excludedMemberIds.has(mid)) { excludedCount++; return; }
      const member = customers.ok ? customers.byId[mid] : null;
      if (!member || !member.ext_id) return;  // 得意先コードに解決できない会員は対象外
      const ncCode = normCode_(member.ext_id);
      if (excludedCodes.has(ncCode)) { excludedCount++; return; }
      if (activitySet.has(ncCode + '|' + npno)) return;  // 直近実績あり＝休眠していない
      if (dormant.length < LIMIT) {
        dormant.push({
          customer_code: member.ext_id, member_id: mid, member_name: member.comp_name || member.name || '',
          product_no: String(s.product_no || ''), set_name: s.name || '',
          bcart_price: actual[mid], set_id: String(s.id)
        });
      }
    });
  });

  return {
    ok: true,
    stale: stale, csvUpdatedAt: csvUpdatedAt,
    summary: {
      missing: missing.length, mismatch: mismatch.length, dormant: dormant.length,
      matched: matched, excluded: excludedCount,
      unregistered: unregisteredCount, noBcartProduct: noBcartProductCount
    },
    missing: missing, mismatch: mismatch, dormant: dormant,
    truncated: missing.length >= LIMIT || mismatch.length >= LIMIT || dormant.length >= LIMIT
  };
}

// product_sets の special_price を { 会員ID: 価格 } に展開する。
// キーは複数会員IDがカンマ区切りで入ることがある（例 "10001,10002"）ため個別に分解する。
// auditSpecialPrices / auditSalesVsBcart の両方から使う共通ヘルパー。
function expandSpecialPrice_(sp) {
  const actual = {};
  Object.keys(sp || {}).forEach(key => {
    const price = (sp[key] && sp[key].unit_price !== undefined) ? Number(sp[key].unit_price) : NaN;
    key.split(',').map(x => x.trim()).filter(x => x).forEach(mid => { actual[mid] = price; });
  });
  return actual;
}

// マスター整合チェック・特価もれ検出 共通: 除外設定シートから除外対象の会員ID・得意先コードのSetを構築する。
// auditSpecialPrices / auditSalesVsBcart の両方から使う（同じ`特別価格_突合除外`シートを共用）。
function buildAuditExclusionSets_(customers) {
  const exSheet = getOrCreateSheet(SHEET_SP_AUDIT_EXCLUDE);
  const exRows = apiReadFull_(exSheet);
  const excludedMemberIds = new Set();  // String(会員ID)
  const excludedCodes = new Set();      // normCode_(得意先コード)
  for (let i = 1; i < exRows.length; i++) {
    if (!exRows[i][0]) continue;
    const exCode = String(exRows[i][1] || '').trim();
    const exMid = String(exRows[i][2] || '').trim();
    if (exMid) excludedMemberIds.add(exMid);
    if (exCode) {
      excludedCodes.add(normCode_(exCode));
      const m = findMemberByCode_(customers, exCode);
      if (m) excludedMemberIds.add(String(m.id));
    }
  }
  return { excludedMemberIds, excludedCodes };
}

// 得意先コード正規化（ext_id表記ゆれ吸収: ゼロ埋め差を数値化で吸収。非数値はそのまま）
function normCode_(code) {
  const s = String(code || '').trim();
  const n = parseInt(s, 10);
  return isNaN(n) ? s : String(n);
}

// 得意先コード（ext_id）から会員を解決。raw一致→正規化総当たりの2段構え
function findMemberByCode_(customers, code) {
  if (!customers || !customers.ok || !code) return null;
  const raw = String(code).trim();
  if (customers.byExtId[raw]) return customers.byExtId[raw];
  const norm = normCode_(raw);
  for (let i = 0; i < customers.members.length; i++) {
    const m = customers.members[i];
    if (m.ext_id && normCode_(m.ext_id) === norm) return m;
  }
  return null;
}

// 「マスター未登録の特価」を個別特価シートへ反映済み扱いで取り込む（BCARTには既に設定済みのためPATCHしない）
function adoptUnmanagedPrices(params) {
  const items = params.items || [];
  if (!items.length) return { ok: false, error: 'items が空です' };

  const sheet = getOrCreateSheet(SHEET_SP_INDIVIDUAL);
  const rows = apiReadFull_(sheet);
  const rowKey = {};  // customer_code|product_set_id → 行番号
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) rowKey[String(rows[i][1]) + '|' + String(rows[i][4])] = i + 1;
  }

  let added = 0, updated = 0;
  const skipped = [];
  const nowStr = new Date().toLocaleString('ja-JP');

  items.forEach(item => {
    const code = String(item.customer_code || '').trim();
    const setId = String(item.set_id || '').trim();
    const price = Number(item.unit_price);
    if (!code) { skipped.push((item.product_no || '') + ' / ' + (item.member_name || item.member_id || '') + '：得意先コードが無いため取り込めません'); return; }
    if (!setId || !(price > 0)) { skipped.push((item.product_no || '') + '：セットIDまたは価格が不正です'); return; }

    const memberId = String(item.member_id || '');
    const memberName = String(item.member_name || '');
    const productNo = String(item.product_no || '');
    const setName = String(item.set_name || '');

    const actual = bcartGet('/product_sets/' + setId);
    if (!actual.ok || !actual.data || !spExpand_(actual.data.special_price)[memberId] ||
        Number(spExpand_(actual.data.special_price)[memberId].unit_price) !== price) {
      skipped.push(productNo + '：BCART現在価格と一致しないため取り込みません'); return;
    }
    const key = code + '|' + setId;
    if (rowKey[key]) {
      const r = rowKey[key];
      if (memberId) sheet.getRange(r, 3).setValue(memberId);
      if (memberName) sheet.getRange(r, 4).setValue(memberName);
      sheet.getRange(r, 8).setValue(price);
      sheet.getRange(r, 9).setValue(nowStr);
      sheet.getRange(r, 10).setValue(nowStr);  // 反映済み扱い（BCARTに既に設定あり）
      const snapshot = spSnapshotSchema_(SHEET_SP_INDIVIDUAL, true);
      snapshot.sheet.getRange(r, snapshot.start, 1, 3).setValues([[memberId, price, 'v1']]);
      updated++;
    } else {
      const newId = 'I' + new Date().getTime().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 6);
      sheet.appendRow([newId, code, memberId, memberName, setId, productNo, setName, price, nowStr, nowStr, 'マスター整合チェックから取り込み']);
      rowKey[key] = sheet.getLastRow();
      const snapshot = spSnapshotSchema_(SHEET_SP_INDIVIDUAL, true);
      snapshot.sheet.getRange(sheet.getLastRow(), snapshot.start, 1, 3).setValues([[memberId, price, 'v1']]);
      added++;
    }
  });

  addHistory({
    userName: params._userName, code: '', name: '個別特価',
    type: '個別特価取り込み(マスター整合チェック)',
    before: '', after: '新規' + added + '件 / 更新' + updated + '件',
    result: skipped.length > 0 ? '一部スキップ' : '成功'
  });

  return { ok: true, added: added, updated: updated, skipped: skipped };
}

// ===================== マスター整合チェック・特価もれ検出 共通の除外設定 =====================
function getAuditExclusions() {
  const sheet = getOrCreateSheet(SHEET_SP_AUDIT_EXCLUDE);
  const rows = apiReadFull_(sheet);
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    list.push({
      exclude_id:    String(rows[i][0]),
      customer_code: String(rows[i][1] || ''),
      member_id:     String(rows[i][2] || ''),
      label:         String(rows[i][3] || ''),
      reason:        String(rows[i][4] || ''),
      created_at:    String(rows[i][5] || '')
    });
  }
  return { ok: true, exclusions: list };
}

function addAuditExclusion(params) {
  const input = String(params.code_or_id || '').trim();
  if (!input) return { ok: false, error: '得意先コードまたは会員IDを入力してください' };
  const reason = String(params.reason || '').trim();

  const customers = fetchCustomersCached();
  let customerCode = '', memberId = '', label = '';

  // ① 得意先コード（ext_id）として解決を試みる
  const byCode = findMemberByCode_(customers, input);
  if (byCode) {
    memberId = String(byCode.id);
    customerCode = String(byCode.ext_id || input);
    label = byCode.comp_name || byCode.name || '';
  } else if (customers.ok && customers.byId[input]) {
    // ② 会員IDとして解決
    const m = customers.byId[input];
    memberId = String(m.id);
    customerCode = String(m.ext_id || '');
    label = m.comp_name || m.name || '';
  } else {
    // ③ 未解決でも登録は許可（未登録得意先の除外に必要）。入力値を得意先コードとして保持
    customerCode = input;
  }

  const sheet = getOrCreateSheet(SHEET_SP_AUDIT_EXCLUDE);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    const rc = String(rows[i][1] || '').trim();
    const rm = String(rows[i][2] || '').trim();
    if ((customerCode && rc && normCode_(rc) === normCode_(customerCode)) || (memberId && rm && rm === memberId)) {
      return { ok: true, duplicated: true, exclude_id: String(rows[i][0]), resolved: { customer_code: rc, member_id: rm, label: String(rows[i][3] || '') } };
    }
  }

  const excludeId = 'X' + new Date().getTime().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 6);
  const nowStr = new Date().toLocaleString('ja-JP');
  sheet.appendRow([excludeId, customerCode, memberId, label, reason, nowStr]);

  addHistory({
    userName: params._userName, code: customerCode, name: label,
    type: '除外設定追加', before: '', after: (customerCode || memberId) + (reason ? '（' + reason + '）' : ''),
    result: '成功'
  });

  return { ok: true, exclude_id: excludeId, resolved: { customer_code: customerCode, member_id: memberId, label: label } };
}

function deleteAuditExclusion(params) {
  const id = String(params.exclude_id || '').trim();
  if (!id) return { ok: false, error: 'exclude_id が指定されていません' };
  const sheet = getOrCreateSheet(SHEET_SP_AUDIT_EXCLUDE);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === id) {
      const label = String(rows[i][3] || '') || String(rows[i][1] || '');
      sheet.deleteRow(i + 1);
      addHistory({
        userName: params._userName, code: String(rows[i][1] || ''), name: label,
        type: '除外設定削除', before: label, after: '', result: '成功'
      });
      return { ok: true };
    }
  }
  return { ok: false, error: '該当する除外設定が見つかりません' };
}

// ===================== 更新履歴 =====================
function addHistory(entry) {
  try {
    const sheet = getOrCreateSheet(SHEET_HISTORY);
    sheet.appendRow([
      new Date().toLocaleString('ja-JP'),
      entry.userName || '不明',
      entry.code || '',
      entry.name || '',
      entry.type || '',
      entry.before || '',
      entry.after || '',
      entry.result || '成功'
    ]);
  } catch(e) {
    Logger.log('履歴書き込みエラー: ' + e);
  }
}

function getHistory() {
  const sheet = getOrCreateSheet(SHEET_HISTORY), list = [];
  let end = sheet.getLastRow();
  while (end >= 2 && list.length < 200) {
    const start = Math.max(2, end - 199);
    const rows = apiTimed_('sheetHistoryRead', () => sheet.getRange(start, 1, end - start + 1, 8).getValues());
    apiCount_('historyRowsRead', rows.length); apiCount_('sheetCells', rows.length * 8);
    for (let i = rows.length - 1; i >= 0 && list.length < 200; i--) {
      if (rows[i][0]) list.push({ date: String(rows[i][0]), userName: rows[i][1], code: rows[i][2], name: rows[i][3],
        type: rows[i][4], before: rows[i][5], after: rows[i][6], result: rows[i][7] });
    }
    end = start - 1;
  }
  return { ok: true, list: list };
}

// ===================== シート管理 =====================
function getDataSpreadsheet_() {
  if (_apiReadCache && _apiReadCache.spreadsheet) { apiCount_('spreadsheetReuse', 1); return _apiReadCache.spreadsheet; }
  const ssId = PropertiesService.getScriptProperties().getProperty('MASTER_TOOL_SS_ID');
  if (!ssId) throw new Error('DATA_NOT_CONFIGURED');
  try {
    const ss = apiTimed_('spreadsheetOpen', () => SpreadsheetApp.openById(ssId));
    if (_apiReadCache) _apiReadCache.spreadsheet = ss;
    return ss;
  } catch (e) { throw new Error('DATA_UNAVAILABLE'); }
}

function requiredSheetHeaders_(sheetName) {
  const map = {};
  map[SHEET_IGNORE] = ['商品コード', '商品名', '理由', '登録日時', '仕入先名'];
  map[SHEET_WIP] = ['商品コード', '商品名', '登録日時'];
  map[SHEET_DESC_SKIP] = ['商品ID', '商品名', '登録日時'];
  map[SHEET_HISTORY] = ['日時', '操作者', '商品コード', '商品名', '操作種別', '変更前', '変更後', '結果'];
  map[SHEET_SP_GROUPS] = ['group_id', 'group_name', 'member_ids', 'created_at', 'note', 'use_view_filter', 'customer_codes'];
  map[SHEET_SP_INDIVIDUAL] = ['detail_id', 'customer_code', 'member_id', 'customer_name', 'product_set_id', 'product_no', 'product_set_name', 'unit_price', 'updated_at', 'applied_at', 'note'];
  map[SHEET_VF_DETAILS] = ['detail_id', 'group_id', 'product_set_id', 'product_no', 'product_set_name', 'applied_at'];
  map[SHEET_SP_DETAILS] = ['detail_id', 'group_id', 'product_set_id', 'product_no', 'product_set_name', 'unit_price', 'updated_at', 'applied_at'];
  map[SHEET_FEATURES] = ['feature_id', 'type', 'updated_at'];
  map[SHEET_DRAFT] = ['draft_id', 'status', 'draft_type', 'target_product_id', 'product_name', 'category_id', 'feature_id1', 'feature_id2', 'feature_id3', 'description', 'confidence', 'reasoning', 'ref_urls', 'supplier_cd', 'supplier_name', 'created_at', 'reviewed_at', 'registered_product_id', 'jodai_type', 'tax_type_id', 'view_group_restricted'];
  map[SHEET_DRAFT_SETS] = ['draft_id', 'code', 'set_name', 'jan', 'unit_price', 'jodai', 'shiire', 'unit', 'last_sale_date'];
  map[SHEET_STOCK_LOG] = ['日時', 'モード', '対象数', '更新数', '0維持スキップ', 'CSV無しスキップ', '差分無しスキップ', '要確認件数', 'エラー'];
  map[SHEET_STOCK_LOG_DETAIL] = ['日時', 'モード', '種別', '品番', '商品名', '変更前', '変更後'];
  map[SHEET_SP_AUDIT_EXCLUDE] = ['exclude_id', 'customer_code', 'member_id', 'label', 'reason', 'created_at'];
  return map[sheetName] || null;
}

// 互換名を維持するが、通常処理では作成も移行も行わない。
function getOrCreateSheet(sheetName) {
  if (_apiReadCache && _apiReadCache.sheets[sheetName]) { apiCount_('sheetReuse', 1); return _apiReadCache.sheets[sheetName]; }
  return apiTimed_('sheetSchema', () => {
    const ss = getDataSpreadsheet_();
    const sheet = ss.getSheetByName(sheetName);
    const expected = requiredSheetHeaders_(sheetName);
    if (!sheet || !expected) throw new Error('DATA_SCHEMA_ERROR');
    const actual = sheet.getRange(1, 1, 1, expected.length).getValues()[0].map(v => String(v || '').trim());
    if (expected.some((name, i) => actual[i] !== name)) throw new Error('DATA_SCHEMA_ERROR');
    if (_apiReadCache) _apiReadCache.sheets[sheetName] = sheet;
    return sheet;
  });
}

// GASエディタから明示的に実行する初期設定。通常APIからは呼ばない。
function setupDataSpreadsheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('MASTER_TOOL_SS_ID')) throw new Error('DATA_ALREADY_CONFIGURED');
    const ss = SpreadsheetApp.create('BCARTマスター管理ツール_データ');
    props.setProperty('MASTER_TOOL_SS_ID', ss.getId());
    migrateDataSpreadsheetUnlocked_();
  } finally {
    lock.releaseLock();
  }
}

// 既存環境のシート作成・列追加・書式移行はこの明示関数に限定する。
// 配備時に管理者が明示実行する。既存のドラフト内容は変更しない。
function migrateDraftProductTags() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getDataSpreadsheet_().getSheetByName(SHEET_DRAFT);
    if (!sheet) throw new Error('DATA_SCHEMA_ERROR');
    const expected = requiredSheetHeaders_(SHEET_DRAFT);
    const header = sheet.getRange(1, 1, 1, expected.length).getValues()[0];
    if (expected.some((value, i) => header[i] !== value)) throw new Error('DATA_SCHEMA_ERROR');
    const existing = sheet.getLastColumn() >= 22 ? String(sheet.getRange(1, 22).getValue() || '').trim() : '';
    if (existing && existing !== 'product_tag') throw new Error('DATA_SCHEMA_ERROR');
    // 見出しが空欄でもデータがあれば上書きせず停止する。
    if (!existing && sheet.getLastColumn() >= 22 && apiReadFull_(sheet).slice(1).some(row => row[21] !== '' && row[21] != null)) throw new Error('DATA_SCHEMA_ERROR');
    if (!existing) sheet.getRange(1, 22).setValue('product_tag').setFontWeight('bold').setBackground('#f3f4f6');
    return { ok: true, column: 22, changed: !existing };
  } finally { lock.releaseLock(); }
}

function migrateDataSpreadsheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { migrateDataSpreadsheetUnlocked_(); }
  finally { lock.releaseLock(); }
}

function migrateDataSpreadsheetUnlocked_() {
  [SHEET_IGNORE, SHEET_WIP, SHEET_DESC_SKIP, SHEET_HISTORY, SHEET_SP_GROUPS,
   SHEET_SP_INDIVIDUAL, SHEET_VF_DETAILS, SHEET_SP_DETAILS, SHEET_FEATURES,
   SHEET_DRAFT, SHEET_DRAFT_SETS, SHEET_STOCK_LOG, SHEET_STOCK_LOG_DETAIL,
   SHEET_SP_AUDIT_EXCLUDE].forEach(setupOrMigrateSheet_);
  setupGroupCopyJournal_();
}

function setupOrMigrateSheet_(sheetName) {
  const ss = getDataSpreadsheet_();

  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (sheetName === SHEET_IGNORE) {
      sheet.appendRow(['商品コード', '商品名', '理由', '登録日時', '仕入先名']);
    } else if (sheetName === SHEET_WIP) {
      sheet.appendRow(['商品コード', '商品名', '登録日時']);
    } else if (sheetName === SHEET_DESC_SKIP) {
      sheet.appendRow(['商品ID', '商品名', '登録日時']);
    } else if (sheetName === SHEET_HISTORY) {
      sheet.appendRow(['日時', '操作者', '商品コード', '商品名', '操作種別', '変更前', '変更後', '結果']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_SP_GROUPS) {
      sheet.appendRow(['group_id', 'group_name', 'member_ids', 'created_at', 'note', 'use_view_filter', 'customer_codes']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_SP_INDIVIDUAL) {
      sheet.appendRow(['detail_id', 'customer_code', 'member_id', 'customer_name', 'product_set_id', 'product_no', 'product_set_name', 'unit_price', 'updated_at', 'applied_at', 'note']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#f3f4f6');
      sheet.getRange('B2:C').setNumberFormat('@');  // 得意先コード・会員IDを文字列扱い（287-1等の日付誤変換防止）
    } else if (sheetName === SHEET_VF_DETAILS) {
      sheet.appendRow(['detail_id', 'group_id', 'product_set_id', 'product_no', 'product_set_name', 'applied_at']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_SP_DETAILS) {
      // ③ applied_at列を含む8列構成
      sheet.appendRow(['detail_id', 'group_id', 'product_set_id', 'product_no', 'product_set_name', 'unit_price', 'updated_at', 'applied_at']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_FEATURES) {
      sheet.appendRow(['feature_id', 'type', 'updated_at']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_DRAFT) {
      sheet.appendRow(['draft_id', 'status', 'draft_type', 'target_product_id', 'product_name', 'category_id', 'feature_id1', 'feature_id2', 'feature_id3', 'description', 'confidence', 'reasoning', 'ref_urls', 'supplier_cd', 'supplier_name', 'created_at', 'reviewed_at', 'registered_product_id', 'jodai_type', 'tax_type_id', 'view_group_restricted', 'product_tag']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 22).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_DRAFT_SETS) {
      sheet.appendRow(['draft_id', 'code', 'set_name', 'jan', 'unit_price', 'jodai', 'shiire', 'unit', 'last_sale_date']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#f3f4f6');
      sheet.getRange('B2:B').setNumberFormat('@');  // code
      sheet.getRange('D2:D').setNumberFormat('@');  // jan（先頭ゼロ・大桁数の誤変換防止）
    } else if (sheetName === SHEET_STOCK_LOG) {
      sheet.appendRow(['日時', 'モード', '対象数', '更新数', '0維持スキップ', 'CSV無しスキップ', '差分無しスキップ', '要確認件数', 'エラー']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_STOCK_LOG_DETAIL) {
      sheet.appendRow(['日時', 'モード', '種別', '品番', '商品名', '変更前', '変更後']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#f3f4f6');
      sheet.getRange('D2:D').setNumberFormat('@');  // 品番（先頭ゼロの誤変換防止）
    } else if (sheetName === SHEET_SP_AUDIT_EXCLUDE) {
      sheet.appendRow(['exclude_id', 'customer_code', 'member_id', 'label', 'reason', 'created_at']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#f3f4f6');
      sheet.getRange('B2:C').setNumberFormat('@');  // 得意先コード・会員IDを文字列扱い
    }
  } else {
    // 既存シートのマイグレーション処理
    if (sheetName === SHEET_IGNORE) {
      const lastCol = sheet.getLastColumn();
      if (lastCol < 5) {
        sheet.getRange(1, 5).setValue('仕入先名');
      } else {
        const headerVal = sheet.getRange(1, 5).getValue();
        if (!headerVal) sheet.getRange(1, 5).setValue('仕入先名');
      }
    } else if (sheetName === SHEET_SP_GROUPS) {
      // use_view_filter 列の自動追加
      if (sheet.getLastColumn() < 6) {
        sheet.getRange(1, 6).setValue('use_view_filter');
        sheet.getRange(1, 6).setFontWeight('bold').setBackground('#f3f4f6');
      }
    } else if (sheetName === SHEET_SP_DETAILS) {
      // ③ applied_at 列の自動追加（既存シートへのマイグレーション）
      if (sheet.getLastColumn() < 8) {
        sheet.getRange(1, 8).setValue('applied_at');
        sheet.getRange(1, 8).setFontWeight('bold').setBackground('#f3f4f6');
      }
    } else if (sheetName === SHEET_DRAFT) {
      // jodai_type / tax_type_id / view_group_restricted 列の自動追加（既存シートへのマイグレーション）
      if (sheet.getLastColumn() < 20) {
        sheet.getRange(1, 19, 1, 2).setValues([['jodai_type', 'tax_type_id']]);
        sheet.getRange(1, 19, 1, 2).setFontWeight('bold').setBackground('#f3f4f6');
      }
      if (sheet.getLastColumn() < 21) {
        sheet.getRange(1, 21).setValue('view_group_restricted');
        sheet.getRange(1, 21).setFontWeight('bold').setBackground('#f3f4f6');
      }
      const tagHeader = sheet.getLastColumn() >= 22 ? String(sheet.getRange(1, 22).getValue() || '').trim() : '';
      if (tagHeader && tagHeader !== 'product_tag') throw new Error('DATA_SCHEMA_ERROR');
      if (!tagHeader) sheet.getRange(1, 22).setValue('product_tag').setFontWeight('bold').setBackground('#f3f4f6');
    } else if (sheetName === SHEET_DRAFT_SETS) {
      // code/jan列をテキスト書式に統一（既存シートへのマイグレーション。数値化された既存値はapproveDraft側のString()正規化で吸収）
      sheet.getRange('B2:B').setNumberFormat('@');
      sheet.getRange('D2:D').setNumberFormat('@');
    }
  }
  const expected = requiredSheetHeaders_(sheetName);
  if (!expected) throw new Error('DATA_SCHEMA_ERROR');
  const actual = sheet.getRange(1, 1, 1, expected.length).getValues()[0].map(v => String(v || '').trim());
  expected.forEach((name, i) => {
    if (!actual[i]) {
      sheet.getRange(1, i + 1).setValue(name).setFontWeight('bold').setBackground('#f3f4f6');
    } else if (actual[i] !== name) {
      throw new Error('DATA_SCHEMA_ERROR');
    }
  });
  return sheet;
}

function getIgnoreMap() {
  const sheet = getOrCreateSheet(SHEET_IGNORE);
  const rows = apiReadFull_(sheet);
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) {
      const rawDate = String(rows[i][3] || '');
      map[rows[i][0]] = {
        reason: rows[i][2] || '',
        date:   rawDate.split(' ')[0] || rawDate
      };
    }
  }
  return map;
}

function getWipMap() {
  const sheet = getOrCreateSheet(SHEET_WIP);
  const rows = apiReadFull_(sheet);
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) map[rows[i][0]] = true;
  }
  return map;
}

function markIgnore(params) {
  const sheet = getOrCreateSheet(SHEET_IGNORE);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === params.code) {
      sheet.getRange(i + 1, 3).setValue(params.reason);
      if (params.supplier) sheet.getRange(i + 1, 5).setValue(params.supplier);
      return { ok: true };
    }
  }
  sheet.appendRow([params.code, params.name, params.reason, new Date().toLocaleString('ja-JP'), params.supplier || '']);
  return { ok: true };
}

function unmarkIgnore(params) {
  const sheet = getOrCreateSheet(SHEET_IGNORE);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === params.code) { sheet.deleteRow(i + 1); return { ok: true }; }
  }
  return { ok: true };
}

function getIgnoreList() {
  const sheet = getOrCreateSheet(SHEET_IGNORE);
  const lastCol = sheet.getLastColumn();
  const rows = apiReadFull_(sheet);
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) {
      list.push({
        code:         rows[i][0],
        name:         rows[i][1],
        reason:       rows[i][2],
        registeredAt: rows[i][3],
        supplier:     lastCol >= 5 ? (rows[i][4] || '') : ''
      });
    }
  }
  return { ok: true, list: list };
}

function markWip(params) {
  const sheet = getOrCreateSheet(SHEET_WIP);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(params.code)) return { ok: true };
  }
  sheet.appendRow([params.code, params.name, new Date().toLocaleString('ja-JP')]);
  return { ok: true };
}

function unmarkWip(params) {
  const sheet = getOrCreateSheet(SHEET_WIP);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(params.code)) { sheet.deleteRow(i + 1); return { ok: true }; }
  }
  return { ok: true };
}

// ===================== 機能C-補助: 説明文不要フラグ =====================
function getDescSkipMap() {
  const sheet = getOrCreateSheet(SHEET_DESC_SKIP);
  const rows = apiReadFull_(sheet);
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) map[String(rows[i][0])] = true;
  }
  return map;
}

function markDescSkip(params) {
  const sheet = getOrCreateSheet(SHEET_DESC_SKIP);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(params.id)) return { ok: true };
  }
  sheet.appendRow([params.id, params.name, new Date().toLocaleString('ja-JP')]);
  return { ok: true };
}

function unmarkDescSkip(params) {
  const sheet = getOrCreateSheet(SHEET_DESC_SKIP);
  const rows = apiReadFull_(sheet);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(params.id)) { sheet.deleteRow(i + 1); return { ok: true }; }
  }
  return { ok: true };
}

// ===================== 機能C: 説明文生成（Gemini API） =====================

function getProductsForDescription(params) {
  const products = bcartGetAll('/products');
  if (!products.ok) return products;

  const categoriesRes = bcartGetAll('/categories');
  const categoryMap = {};
  if (categoriesRes.ok) {
    categoriesRes.data.forEach(c => { categoryMap[String(c.id)] = c.name || String(c.id); });
  }

  const allMapped = products.data.map(p => ({
    id: p.id,
    name: p.name || '',
    category_id: String(p.category_id || ''),
    category_name: categoryMap[String(p.category_id)] || '',
    detail: p.description || '',
    flag: p.flag || '',
    feature_id1: p.feature_id1 || null,
    feature_id2: p.feature_id2 || null,
    feature_id3: p.feature_id3 || null
  }));

  const skipMap = getDescSkipMap();

  // 説明文不要リストのみ表示モード
  if (params && params.skipOnly) {
    const skipList = allMapped.filter(p => skipMap[String(p.id)]).sort((a, b) => b.id - a.id);
    return { ok: true, products: skipList, skipOnly: true, total: allMapped.length };
  }

  // 通常モード: 説明文なし かつ 不要フラグなし
  const noDetail  = allMapped.filter(p => (!p.detail || p.detail.trim() === '') && !skipMap[String(p.id)]).sort((a, b) => b.id - a.id);
  const hasDetail = allMapped.filter(p => p.detail && p.detail.trim() !== '');
  const skipCount = Object.keys(skipMap).length;

  return { ok: true, products: noDetail, withDetail: hasDetail.length, total: allMapped.length, skipCount: skipCount };
}

function getSimilarProducts(params) {
  const name      = params && params.name      ? String(params.name)      : '';
  const excludeId = params && params.excludeId ? String(params.excludeId) : '';
  if (!name) return { ok: true, products: [] };

  const baseName = _getBaseNameGas(name);
  if (!baseName || baseName.length < 4) return { ok: true, products: [] };

  const res = bcartGetAll('/products');
  if (!res.ok) return res;

  const matches = res.data
    .filter(p => {
      if (String(p.id) === excludeId) return false;
      if (!p.description || !p.description.trim()) return false;
      return _getBaseNameGas(p.name || '').indexOf(baseName) >= 0;
    })
    .map(p => ({ id: p.id, name: p.name, detail: p.description }));

  return { ok: true, products: matches };
}

function _getBaseNameGas(name) {
  return (name || '')
    .replace(/[\d]+(\.\d+)?\s*(g|ml|mL|L|ℓ|kg|cc|本|枚|個|set|セット|pack|パック|step|ステップ|oz)/gi, '')
    .replace(/[\d]+/g, '')
    .replace(/\b(mini|max|super|pro|lite|light|plus|compact|large|extra|jumbo|ex)\b/gi, '')
    .replace(/(ミニ|マックス|スーパー|プロ|ライト|プラス|コンパクト|ラージ|エクストラ|ジャンボ)/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

// groundingMetadata からソースURL・検索クエリを抽出する共通ヘルパー
function extractGroundingInfo(candidate) {
  const sources = [];
  const queries = [];
  try {
    const meta = candidate.groundingMetadata || {};
    Logger.log('groundingMetadata: ' + JSON.stringify(meta).slice(0, 1000));

    // ソースURL: groundingChunks（標準）
    (meta.groundingChunks || []).forEach(function(chunk) {
      if (chunk.web && chunk.web.uri) {
        sources.push({ uri: chunk.web.uri, title: chunk.web.title || chunk.web.uri });
      }
    });
    // ソースURL: groundingAttributions（旧API）
    if (!sources.length) {
      (meta.groundingAttributions || []).forEach(function(attr) {
        if (attr.web && attr.web.uri) {
          sources.push({ uri: attr.web.uri, title: attr.web.title || attr.web.uri });
        }
      });
    }
    // 検索クエリ（ソースURLがない場合のフォールバック表示用）
    (meta.webSearchQueries || []).forEach(function(q) { queries.push(q); });
  } catch(e) {
    Logger.log('extractGroundingInfo error: ' + e.message);
  }
  return { sources: sources, queries: queries };
}

function generateDescription(params) {
  const apiKey = (PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) return { ok: false, error: 'GEMINI_API_KEYが設定されていません（スクリプトプロパティ: GEMINI_API_KEY）' };

  const productName  = params.productName  || '';
  const categoryName = params.categoryName || '美容商材';
  const useSearch    = params.useSearch !== false;

  const prompt = useSearch
    ? 'あなたは美容商材の専門ライターです。\n' +
      'Web検索で「' + productName + '」の商品情報を調べ、美容室・エステサロン向けBtoB商材の説明文を日本語で作成してください。\n\n' +
      '商品名: ' + productName + '\n' +
      'カテゴリ: ' + categoryName + '\n\n' +
      '・検索で得た実際の商品情報をもとに、100〜150文字程度で簡潔に説明してください。\n' +
      '・見出しや箇条書きは使わず、自然な文章で書いてください。\n' +
      '・余計な前置き・後書きは不要です。説明文の本文のみ出力してください。\n' +
      '・検索で確認できない情報（成分・数値・効能等）は記載しないこと。'
    : 'あなたは美容商材の専門ライターです。\n' +
      '以下の美容商材（美容室・エステサロン向けBtoB）の商品説明文を日本語で作成してください。\n\n' +
      '商品名: ' + productName + '\n' +
      'カテゴリ: ' + categoryName + '\n\n' +
      '・どのような商品かを簡潔に説明する文章を100〜150文字程度で作成してください。\n' +
      '・見出しや箇条書きは使わず、自然な文章で書いてください。\n' +
      '・余計な前置き・後書きは不要です。説明文の本文のみ出力してください。\n' +
      '・商品名から合理的に推測できる内容のみで作成し、不確かな数値・成分・効能は記載しないこと。';

  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODEL + ':generateContent?key=' + encodeURIComponent(apiKey);
  const body = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { maxOutputTokens: 600, temperature: 0.7 }
  };
  if (useSearch) body.tools = [{ google_search: {} }];

  try {
    const res = apiFetch_(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const httpCode = res.getResponseCode();
    const rawBody  = res.getContentText();

    if (httpCode !== 200) {
      let errCode = '', errStatus = '', errMessage = '', errDetails = '';
      let quotaMetric = '', quotaId = '', quotaDimensions = '', limitValue = null;
      try {
        const errData = JSON.parse(rawBody);
        const e = errData.error || {};
        errCode    = e.code    != null ? String(e.code)    : '';
        errStatus  = e.status  != null ? String(e.status)  : '';
        errMessage = e.message != null ? String(e.message) : '';
        if (Array.isArray(e.details)) {
          errDetails = JSON.stringify(e.details);
          e.details.forEach(function(d) {
            const dtype = d['@type'] || '';
            if (dtype.indexOf('QuotaFailure') !== -1) {
              const v = (d.violations || [])[0] || {};
              quotaMetric     = v.quotaMetric     || v.subject || quotaMetric;
              quotaId         = v.quotaId         || quotaId;
              quotaDimensions = v.quotaDimensions ? JSON.stringify(v.quotaDimensions) : quotaDimensions;
              if (v.quotaValue !== undefined) limitValue = v.quotaValue;
            }
            if (dtype.indexOf('ErrorInfo') !== -1) {
              const m = d.metadata || {};
              if (!quotaMetric) quotaMetric = m.quota_metric || m.quotaMetric || '';
              if (!quotaId)     quotaId     = m.quota_id     || m.quotaId     || '';
              if (limitValue === null && m.limit !== undefined) limitValue = m.limit;
            }
          });
        }
      } catch(parseErr) {}

      var msg = 'Gemini API エラー HTTP ' + httpCode;
      if (errCode)         msg += '\ncode: '              + errCode;
      if (errStatus)       msg += '\nstatus: '            + errStatus;
      if (errMessage)      msg += '\nmessage: '           + errMessage;
      if (errDetails)      msg += '\ndetails: '           + errDetails;
      if (quotaMetric)     msg += '\nquota_metric: '      + quotaMetric;
      if (quotaId)         msg += '\nquota_id: '          + quotaId;
      if (quotaDimensions) msg += '\nquota_dimensions: '  + quotaDimensions;
      if (limitValue !== null) msg += '\nlimit: '         + limitValue;

      if (limitValue === 0 || limitValue === '0') {
        msg += '\n\n→ このプロジェクト/モデルの無料入力トークン枠が0に設定されています（使いすぎではありません）。' +
               'Google AI StudioのプロジェクトでGemini APIの無料枠クォータを確認・申請してください。';
      }

      msg += '\n\nraw: ' + rawBody.slice(0, 1000);
      return { ok: false, error: msg };
    }

    const data = JSON.parse(rawBody);
    const text = data.candidates && data.candidates[0] && data.candidates[0].content &&
                 data.candidates[0].content.parts && data.candidates[0].content.parts[0]
                 ? data.candidates[0].content.parts[0].text : '';
    if (!text) return { ok: false, error: '説明文の生成に失敗しました（空のレスポンス）\n\nraw: ' + rawBody.slice(0, 1000) };

    const grounding = extractGroundingInfo(data.candidates[0]);
    return { ok: true, text: text.trim(), sources: grounding.sources, queries: grounding.queries };
  } catch(e) {
    Logger.log('generateDescription error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

function factCheckDescription(params) {
  const apiKey = (PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) return { ok: false, error: 'GEMINI_API_KEYが設定されていません' };

  const productName  = params.productName  || '';
  const categoryName = params.categoryName || '美容商材';
  const description  = params.description  || '';
  if (!description) return { ok: false, error: '説明文が指定されていません' };

  const prompt =
    'あなたは商品情報の事実確認専門家です。\n' +
    'Web検索で以下の商品を調査し、説明文の各記述が正確かどうかを判定してください。\n\n' +
    '商品名: ' + productName + '\n' +
    'カテゴリ: ' + categoryName + '\n' +
    '確認する説明文:\n' + description + '\n\n' +
    '結果を必ず以下のJSON形式のみで出力してください（マークダウンのコードブロック不要）:\n' +
    '{"verdict":"ok","summary":"判定コメント（20文字以内）","issues":[]}\n\n' +
    'verdict の選択基準:\n' +
    '"ok"      → 記述内容がWeb検索で確認でき、正確\n' +
    '"warning" → 確認できない記述が一部あるが、明らかな誤りはない\n' +
    '"caution" → 明らかな誤りまたは確認できない重要な記述がある\n' +
    'issues: 問題点を日本語の配列で記載。okの場合は空配列[]。';

  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODEL + ':generateContent?key=' + encodeURIComponent(apiKey);
  const body = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { maxOutputTokens: 400, temperature: 0.1 },
    tools: [{ google_search: {} }]
  };

  try {
    const res = apiFetch_(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const httpCode = res.getResponseCode();
    const rawBody  = res.getContentText();
    if (httpCode !== 200) return { ok: false, error: 'Gemini API エラー HTTP ' + httpCode + '\n' + rawBody.slice(0, 500) };

    const data = JSON.parse(rawBody);
    const text = data.candidates && data.candidates[0] && data.candidates[0].content &&
                 data.candidates[0].content.parts && data.candidates[0].content.parts[0]
                 ? data.candidates[0].content.parts[0].text : '';
    if (!text) return { ok: false, error: 'チェック結果が空でした' };

    const grounding = extractGroundingInfo(data.candidates[0]);

    // JSONを抽出・パース（コードブロック等をフォールバック除去）
    let result;
    try {
      result = JSON.parse(text.trim());
    } catch(e) {
      const m = text.match(/\{[\s\S]*?\}/);
      if (m) { try { result = JSON.parse(m[0]); } catch(e2) {} }
    }
    if (!result) return { ok: false, error: 'チェック結果の解析に失敗しました\n\n' + text.slice(0, 300) };

    return {
      ok: true,
      verdict: result.verdict || 'warning',
      summary: result.summary || '',
      issues:  Array.isArray(result.issues) ? result.issues : [],
      sources: grounding.sources,
      queries: grounding.queries
    };
  } catch(e) {
    Logger.log('factCheckDescription error: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

function applyDescription(params) {
  if (!params.productId) return { ok: false, error: '商品IDが指定されていません' };
  const description = params.description || '';
  if (!description.trim()) return { ok: false, error: '説明文が空です' };

  const res = bcartPatch('/products/' + params.productId, { description: description });
  addHistory({
    userName: params._userName,
    code:   params.code || '',
    name:   params.name || '',
    type:   '説明文更新',
    before: '',
    after:  description.slice(0, 50) + (description.length > 50 ? '...' : ''),
    result: res.ok ? '成功' : ('失敗: ' + res.error)
  });
  return res;
}

// ===================== LINE WORKS通知（週次タイマー用） =====================
function weeklyCheck() {
  const result = loadData();
  if (!result.ok) return;

  const activeDiffs = result.diffs.filter(d => !d.isIgnored);
  if (activeDiffs.length === 0) return;

  const priceCount = activeDiffs.filter(d => d.issues && d.issues.some(i => i.type === 'price')).length;
  const discCount  = activeDiffs.filter(d => d.issues && d.issues.some(i => i.type === 'discontinued')).length;
  const parentCount = activeDiffs.filter(d => d.issues && d.issues.some(i => i.type === 'parent_visible')).length;
  const unregCount = activeDiffs.filter(d => d.type === 'unregistered').length;

  let msg = `【BCARTマスター管理】差異が${activeDiffs.length}件あります\n💰 価格差異: ${priceCount}件\n🚫 廃番未処理: ${discCount}件\n👻 親商品表示中: ${parentCount}件\n❌ 未登録: ${unregCount}件\n\nBCARTマスター管理ツールで確認してください。`;

  const webhook = PropertiesService.getScriptProperties().getProperty('LINEWORKS_WEBHOOK');
  if (!webhook) return;

  try {
    apiFetch_(webhook, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ body: { text: msg } }),
      muteHttpExceptions: true
    });
  } catch (e) {
    Logger.log('LINE WORKS通知エラー: ' + e);
  }
}

// ===================== 在庫夜間自動同期 =====================
// 商品.CSVの「在庫数」列を正として、BCART側で在庫管理（stock_flag:0）している
// 商品セットの在庫数を毎晩上書き同期する。
//   - BCART側の在庫がすでに0のセットは同期対象外（手動欠品設定を尊重して0のまま維持）。
//     ただしCSV側が0より大きい場合は「要確認」としてログ・通知に記録する。
//   - CSVの在庫数がマイナスの場合は0として送信する。
//   - コード突合は calcDiffs() と同じロジック（先頭ゼロを parseInt で吸収）を用いる。
function nightlyStockSync(dryRun) {
  // ⚠️ GASの時間主導トリガーは関数を「引数なし」ではなく実行イベントオブジェクトを
  //    第1引数に渡して呼び出す。`!!dryRun` だとそのオブジェクトがtruthyになり
  //    トリガー実行が常にdry-run扱いになってしまう（2026-07-20発覚・実際に7/16〜7/20の
  //    毎日の自動実行が全てdry-runになっていた）。dryRun===trueの明示チェックに変更。
  const isDry = dryRun === true;
  try {
    const csvData = loadCsvFromDrive();
    if (!csvData.ok) {
      logStockSync_({ mode: isDry ? 'dry' : 'real', error: 'CSV読み込み失敗: ' + csvData.error });
      notifyStockSyncAlert_('【在庫夜間同期】CSV読み込みに失敗しました（' + csvData.error + '）。同期は中止しました。');
      return { ok: false, error: csvData.error };
    }

    const ageHours = (new Date() - csvData.updatedAtDate) / (1000 * 60 * 60);
    if (ageHours > STOCK_SYNC_CSV_MAX_AGE_HOURS) {
      const msg = '商品.CSVの更新が' + Math.floor(ageHours) + '時間前と古いため同期を中止しました（最終更新: ' + csvData.updatedAt + '）';
      logStockSync_({ mode: isDry ? 'dry' : 'real', error: msg });
      notifyStockSyncAlert_('【在庫夜間同期】' + msg);
      return { ok: false, error: 'CSV_TOO_OLD' };
    }

    const stockRes = bcartGetAll('/product_stock', { stock_flag: 0 });
    if (!stockRes.ok) {
      logStockSync_({ mode: isDry ? 'dry' : 'real', error: 'BCART在庫取得失敗: ' + stockRes.error });
      notifyStockSyncAlert_('【在庫夜間同期】BCART在庫取得に失敗しました（' + stockRes.error + '）。同期は中止しました。');
      return { ok: false, error: stockRes.error };
    }

    // CSVの商品コード→在庫数マップ（calcDiffsと同じキー正規化: 先頭ゼロをparseIntで吸収）
    const csvStockMap = {};
    csvData.rows.forEach(row => {
      // CSV側で在庫管理する商品だけを、同期と要確認通知の共通対象にする。
      // 「しない」・空欄は在庫数が残っていても比較に使用しない。
      if ((row['在庫有無'] || '') !== 'する') return;
      const code = row['コード'];
      if (!code) return;
      const codeKey = String(parseInt(code, 10) || code);
      const rawStock = String(row['在庫数'] || '').replace(/,/g, '').trim();
      if (rawStock === '') return;
      const num = parseInt(rawStock, 10);
      if (isNaN(num)) return;
      csvStockMap[codeKey] = Math.max(0, num);
    });

    let target = 0, skipZeroKeep = 0, skipNoCsv = 0, skipNoDiff = 0;
    const updates = [];
    const needCheck = [];

    stockRes.data.forEach(s => {
      // APIの絞り込みに加えて実際の在庫区分を確認し、通常在庫管理のセットだけを扱う。
      if (!s || (s.stock_flag !== 0 && s.stock_flag !== '0')) return;
      const productNo = s.product_no;
      if (!productNo) return;
      // V3予約セット2953は予約ポータルで管理し、通常同期では上書きしない。
      // 在庫APIはセットIDではなく品番で更新するため、先頭ゼロの表記ゆれも除外する。
      if (String(productNo).trim().replace(/^0+(?=\d)/, '') === '12671') return;
      // 在庫数の欠損や不正値を欠品の0へ変換しない。
      const rawStock = s.stock;
      if (typeof rawStock !== 'number' && (typeof rawStock !== 'string' || rawStock.trim() === '')) return;
      const bcartStock = Number(rawStock);
      if (!Number.isInteger(bcartStock)) return;
      target++;
      const hasCsv = csvStockMap.hasOwnProperty(productNo);

      if (bcartStock === 0) {
        skipZeroKeep++;
        if (hasCsv && csvStockMap[productNo] > 0) {
          needCheck.push({ product_no: productNo, name: s.name || '', csvStock: csvStockMap[productNo] });
        }
        return;
      }
      if (!hasCsv) { skipNoCsv++; return; }

      const csvStock = csvStockMap[productNo];
      if (csvStock === bcartStock) { skipNoDiff++; return; }

      updates.push({ product_no: String(productNo), stock: csvStock, _before: bcartStock, _name: s.name || '' });
    });

    if (isDry) {
      logStockSync_({
        mode: 'dry', target: target, updated: updates.length,
        skipZeroKeep: skipZeroKeep, skipNoCsv: skipNoCsv, skipNoDiff: skipNoDiff,
        needCheck: needCheck.length
      });
      logStockSyncDetail_('dry', updates.map(u => ({ product_no: u.product_no, name: u._name, before: u._before, after: u.stock, status: '予定' })), needCheck);
      return {
        ok: true, dryRun: true, target: target, planned: updates.length,
        updates: updates, skipZeroKeep: skipZeroKeep, skipNoCsv: skipNoCsv, skipNoDiff: skipNoDiff,
        needCheck: needCheck
      };
    }

    let updatedCount = 0;
    const patchErrors = [];
    const chunkSize = 100;
    for (let i = 0; i < updates.length; i += chunkSize) {
      const chunkItems = updates.slice(i, i + chunkSize);
      const chunk = chunkItems.map(u => ({ product_no: u.product_no, stock: u.stock }));
      const res = bcartPatch('/product_stock', { product_stock: chunk });
      if (!res.ok) {
        patchErrors.push('件数' + chunk.length + ': ' + res.error);
        chunkItems.forEach(u => { u._success = false; });
      } else {
        updatedCount += chunk.length;
        chunkItems.forEach(u => { u._success = true; });
      }
      Utilities.sleep(400);
    }

    logStockSync_({
      mode: 'real', target: target, updated: updatedCount,
      skipZeroKeep: skipZeroKeep, skipNoCsv: skipNoCsv, skipNoDiff: skipNoDiff,
      needCheck: needCheck.length, error: patchErrors.join(' / ')
    });
    logStockSyncDetail_('real', updates.map(u => ({
      product_no: u.product_no, name: u._name, before: u._before, after: u.stock,
      status: u._success === false ? '失敗' : '更新済'
    })), needCheck);

    if (patchErrors.length > 0) {
      notifyStockSyncAlert_('【在庫夜間同期】一部の更新に失敗しました\n' + patchErrors.join('\n'));
    }
    if (needCheck.length > 0) {
      const lines = needCheck.slice(0, 20).map(n => '・' + n.product_no + ' ' + n.name + '（販売管理在庫' + n.csvStock + '）');
      let msg = '【在庫夜間同期】Bカートで通常在庫管理の在庫が0、販売管理の在庫が1以上の商品セットが' + needCheck.length + '件あります（Bカートの在庫0を維持）\n' + lines.join('\n');
      if (needCheck.length > 20) msg += '\n…他' + (needCheck.length - 20) + '件';
      notifyStockSyncAlert_(msg);
    }

    return {
      ok: true, dryRun: false, target: target, updated: updatedCount,
      skipZeroKeep: skipZeroKeep, skipNoCsv: skipNoCsv, skipNoDiff: skipNoDiff,
      needCheck: needCheck, errors: patchErrors
    };
  } catch (e) {
    Logger.log('nightlyStockSync error: ' + e.message);
    logStockSync_({ mode: isDry ? 'dry' : 'real', error: 'INTERNAL_ERROR: ' + e.message });
    notifyStockSyncAlert_('【在庫夜間同期】予期しないエラーが発生しました: ' + e.message);
    return { ok: false, error: 'INTERNAL_ERROR' };
  }
}

function logStockSync_(entry) {
  try {
    const sheet = getOrCreateSheet(SHEET_STOCK_LOG);
    sheet.appendRow([
      new Date().toLocaleString('ja-JP'),
      entry.mode || '',
      entry.target != null ? entry.target : '',
      entry.updated != null ? entry.updated : '',
      entry.skipZeroKeep != null ? entry.skipZeroKeep : '',
      entry.skipNoCsv != null ? entry.skipNoCsv : '',
      entry.skipNoDiff != null ? entry.skipNoDiff : '',
      entry.needCheck != null ? entry.needCheck : '',
      entry.error || ''
    ]);
  } catch (e) {
    Logger.log('在庫同期ログ書き込みエラー: ' + e);
  }
}

// 品番ごとの変更前後を「在庫同期ログ_明細」に記録（更新分＋要確認分の両方）
function logStockSyncDetail_(mode, updateEntries, needCheck) {
  try {
    const sheet = getOrCreateSheet(SHEET_STOCK_LOG_DETAIL);
    const now = new Date().toLocaleString('ja-JP');
    const rows = [];
    (updateEntries || []).forEach(u => {
      rows.push([now, mode, u.status || '', String(u.product_no || ''), u.name || '', u.before, u.after]);
    });
    (needCheck || []).forEach(n => {
      rows.push([now, mode, '要確認(0維持)', String(n.product_no || ''), n.name || '', 0, n.csvStock]);
    });
    if (rows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 7).setValues(rows);
    }
  } catch (e) {
    Logger.log('在庫同期明細ログ書き込みエラー: ' + e);
  }
}

function notifyStockSyncAlert_(msg) {
  const webhook = PropertiesService.getScriptProperties().getProperty('LINEWORKS_WEBHOOK');
  if (!webhook) return;
  try {
    // ⚠️ LINE WORKS Incoming Webhook（webhook.worksmobile.com）のペイロードは
    //    { body: { text } } が正（kiki-kanri で動作実績あり）。{ content } では表示されない。
    apiFetch_(webhook, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ body: { text: msg } }),
      muteHttpExceptions: true
    });
  } catch (e) {
    Logger.log('LINE WORKS通知エラー(在庫同期): ' + e);
  }
}

// 日次トリガーはこの関数を対象に設定する（nightlyStockSyncを直接トリガー登録しないこと）。
// トリガーから渡される実行イベントオブジェクトを握りつぶし、確実に本番実行(dryRun=false)を呼ぶ。
function trigger_nightlyStockSync() {
  const result = nightlyStockSync(false);
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

// GASエディタの「▶実行」は選択した関数を引数なしで呼ぶため、nightlyStockSync()を直接実行すると
// dryRun=undefined→本番更新になってしまう。安全にdry-run確認するにはこちらを選んで実行すること。
function test_dryRunStockSync() {
  const result = nightlyStockSync(true);
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

// CSV/在庫には一切触れず、LINE WORKS Webhookの疎通とペイロード形式だけを確認する。
// スクリプトプロパティ LINEWORKS_WEBHOOK を設定した直後の動作確認用。
function test_notifyStockSync() {
  notifyStockSyncAlert_('【テスト通知】在庫夜間同期のLINE WORKS疎通確認です。これが表示されれば設定OKです。');
  Logger.log('送信しました（LINEWORKS_WEBHOOK未設定の場合は何も起きません）');
}

// ===================== 無制限解除プレビュー（2026-07-20・仕様確認用の調査スクリプト） =====================
// ⚠️読み取り専用。BCARTへのPATCH送信は一切行わない。トリガー・Webアプリのボタンにも紐付いていない
// （GASエディタから手動で1回実行する想定）。「無制限(stock_flag:1)」の商品セットを全件取得し、
// 商品.CSVの在庫数と突き合わせて「無制限解除＋在庫流し込み」を実施した場合に何が起きるかを
// シート「無制限解除_プレビュー」に書き出すだけの調査用関数。まだ機能化の可否は未確定（Takashi判断待ち）。
function previewUnlimitedRelease() {
  const csvData = loadCsvFromDrive();
  if (!csvData.ok) {
    Logger.log('CSV読み込み失敗: ' + csvData.error);
    return { ok: false, error: csvData.error };
  }

  // nightlyStockSyncと同じ正規化ロジック（先頭ゼロをparseIntで吸収）
  const csvMap = {};
  csvData.rows.forEach(row => {
    const code = row['コード'];
    if (!code) return;
    const codeKey = String(parseInt(code, 10) || code);
    const rawStock = String(row['在庫数'] || '').replace(/,/g, '').trim();
    if (rawStock === '') return;
    const num = parseInt(rawStock, 10);
    if (isNaN(num)) return;
    csvMap[codeKey] = { stock: Math.max(0, num), name: row['商品名'] || '', haihan: row['廃番'] || '' };
  });

  const stockRes = bcartGetAll('/product_stock', { stock_flag: 1 });
  if (!stockRes.ok) {
    Logger.log('BCART在庫取得失敗: ' + stockRes.error);
    return { ok: false, error: stockRes.error };
  }

  const rows = [];
  let withCsv = 0, withoutCsv = 0;
  stockRes.data.forEach(s => {
    const productNo = s.product_no;
    if (!productNo) return;
    const hit = csvMap[productNo];
    if (hit) {
      withCsv++;
      rows.push([productNo, s.name || '', 'CSVあり→流し込み予定', hit.stock, hit.haihan]);
    } else {
      withoutCsv++;
      rows.push([productNo, s.name || '', 'CSVなし→対象外(要判断)', '', '']);
    }
  });

  const sheet = getOrCreateSheet('無制限解除_プレビュー');
  sheet.clear();
  sheet.appendRow(['品番', '商品名(BCART)', '判定', '流し込み予定の在庫数(CSV)', 'CSV廃番フラグ']);
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, 5).setValues(rows);
  }

  const summary = { ok: true, total: stockRes.data.length, withCsv: withCsv, withoutCsv: withoutCsv };
  Logger.log('無制限解除プレビュー結果: ' + JSON.stringify(summary, null, 2));
  return summary;
}

// ===================== 機能D: 特集管理 =====================

function getFeatureList() {
  const res = bcartGetAll('/product_features');
  if (!res.ok) return res;
  const raw = res.data;
  const list = (Array.isArray(raw) ? raw : []).map(f => ({
    id: f.id,
    name: f.name || '',
    rv_description: f.rv_description || '',
    priority: f.priority !== undefined ? Number(f.priority) : 0,
    flag: f.flag !== undefined ? Number(f.flag) : 1,
    type: ''
  }));

  const typeMap = getFeatureTypeMap_();
  list.forEach(f => { f.type = typeMap[String(f.id)] || ''; });
  list.sort((a, b) => b.priority - a.priority);
  return { ok: true, features: list };
}

function createFeature(params) {
  if (!params.name) return { ok: false, error: '特集名は必須です' };
  const payload = {
    product_features: [{
      name: params.name,
      priority: Number(params.priority || 0),
      flag: Number(params.flag !== undefined ? params.flag : 1),
      rv_description: params.rv_description || ''
    }]
  };
  const res = bcartPost('/product_features', payload);
  if (!res.ok) return res;

  // 作成された特集IDを取得して種類を保存
  try {
    const created = res.data && res.data.product_features;
    const newId = created && created[0] && created[0].id;
    if (newId && params.type) saveFeatureTypeInternal_(newId, params.type);
  } catch (e) {
    Logger.log('createFeature: 種類保存エラー ' + e.message);
  }

  addHistory({ userName: params._userName, code: '', name: params.name, type: '特集作成', before: '', after: params.name, result: '成功' });
  return { ok: true };
}

function updateFeature(params) {
  if (!params.id) return { ok: false, error: 'IDが指定されていません' };
  const payload = {
    name: params.name,
    priority: Number(params.priority || 0),
    flag: Number(params.flag !== undefined ? params.flag : 1),
    rv_description: params.rv_description || ''
  };
  const res = bcartPatch('/product_features/' + params.id, payload);
  if (!res.ok) return res;

  if (params.type !== undefined) saveFeatureTypeInternal_(params.id, params.type);
  addHistory({ userName: params._userName, code: '', name: params.name, type: '特集更新', before: '', after: params.name, result: '成功' });
  return { ok: true };
}

function bulkUpdateFeatureOrder(params) {
  if (!params.features || !params.features.length) return { ok: false, error: 'featuresが空です' };
  const payload = {
    product_features: params.features.map(f => ({ id: Number(f.id), priority: Number(f.priority) }))
  };
  const res = bcartPatch('/product_features/', payload);
  if (!res.ok) return res;
  addHistory({ userName: params._userName, code: '', name: '', type: '特集順序変更', before: '', after: params.features.length + '件', result: '成功' });
  return { ok: true };
}

function saveFeatureType(params) {
  if (!params.featureId) return { ok: false, error: 'featureIdが指定されていません' };
  saveFeatureTypeInternal_(params.featureId, params.type || '');
  return { ok: true };
}

function bulkSaveFeatureTypes(params) {
  if (!params.items || !params.items.length) return { ok: false, error: 'itemsが空です' };
  params.items.forEach(item => {
    if (item.featureId) saveFeatureTypeInternal_(item.featureId, item.type || '');
  });
  return { ok: true };
}

// ---- 内部ヘルパー ----

function getFeatureTypeMap_() {
  const sheet = getOrCreateSheet(SHEET_FEATURES);
  const data = apiReadFull_(sheet);
  const map = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] !== '') map[String(data[i][0])] = data[i][1];
  }
  return map;
}

function saveFeatureTypeInternal_(featureId, type) {
  const sheet = getOrCreateSheet(SHEET_FEATURES);
  const data = apiReadFull_(sheet);
  const now = new Date().toISOString();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(featureId)) {
      sheet.getRange(i + 1, 2).setValue(type);
      sheet.getRange(i + 1, 3).setValue(now);
      return;
    }
  }
  sheet.appendRow([featureId, type, now]);
}

// ===================== 機能E: Claudeチャット直接操作 =====================

function fetchProductsAndSets_(productIds) {
  const idSet = new Set(productIds.map(id => String(id)));
  const products = bcartGetAll('/products');
  if (!products.ok) return products;
  const sets = bcartGetAll('/product_sets');
  if (!sets.ok) return sets;
  const targetProducts = products.data.filter(p => idSet.has(String(p.id)));
  const targetSets = sets.data.filter(s => idSet.has(String(s.product_id)));
  const notFound = productIds.filter(id => !targetProducts.some(p => String(p.id) === String(id)));
  return { ok: true, products: targetProducts, sets: targetSets, notFound };
}

// ---- 操作1: 名前末尾テキスト追加 ----

function previewSuffixName(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };
  if (!params.suffix)
    return { ok: false, error: 'suffix が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const suffix = params.suffix;
  const preview = d.products.map(p => {
    const currentName = p.name || '';
    const skip = currentName.endsWith(suffix);
    const pSets = d.sets
      .filter(s => String(s.product_id) === String(p.id))
      .map(s => {
        const cur = s.name || '';
        const sSkip = cur.endsWith(suffix);
        return { setId: s.id, currentName: cur, newName: sSkip ? cur : cur + suffix, skip: sSkip };
      });
    return {
      productId: p.id,
      productNo: p.product_no || p.main_no || '',
      currentName,
      newName: skip ? currentName : currentName + suffix,
      skip,
      sets: pSets
    };
  });

  const totalChanges = preview.reduce(
    (sum, p) => sum + (p.skip ? 0 : 1) + p.sets.reduce((s2, s) => s2 + (s.skip ? 0 : 1), 0), 0
  );
  return { ok: true, preview, totalChanges, notFound: d.notFound, suffix };
}

function applySuffixName(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };
  if (!params.suffix)
    return { ok: false, error: 'suffix が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const suffix = params.suffix;
  const userName = params._userName || 'Claude(API)';
  const results = [];

  // 商品名（products）一括PATCH
  const productUpdates = d.products
    .filter(p => !(p.name || '').endsWith(suffix))
    .map(p => ({ id: p.id, name: (p.name || '') + suffix }));
  if (productUpdates.length > 0) {
    const res = bcartPatch('/products/', { products: productUpdates });
    results.push({ target: 'products', count: productUpdates.length, ok: res.ok, error: res.error || '' });
    if (res.ok) {
      productUpdates.forEach(u => {
        const p = d.products.find(p2 => p2.id === u.id);
        addHistory({ userName, code: p ? (p.product_no || p.main_no || '') : '', name: p ? (p.name || '') : '', type: '商品名末尾追加', before: p ? (p.name || '') : '', after: u.name, result: '成功' });
      });
    }
  }

  // セット名（product_sets）個別PATCH（unit_price を同時送信で API 要件を満たす）
  let setOk = 0;
  let setFail = 0;
  for (const s of d.sets) {
    if ((s.name || '').endsWith(suffix)) continue;
    const newName = (s.name || '') + suffix;
    const res = bcartPatch('/product_sets/' + s.id, { name: newName, unit_price: s.unit_price });
    if (res.ok) {
      setOk++;
      const p = d.products.find(p2 => String(p2.id) === String(s.product_id));
      addHistory({ userName, code: p ? (p.product_no || p.main_no || '') : '', name: s.name || '', type: 'セット名末尾追加', before: s.name || '', after: newName, result: '成功' });
    } else {
      setFail++;
      Logger.log('applySuffixName set PATCH failed: id=' + s.id + ' ' + res.error);
    }
    Utilities.sleep(300);
  }
  if (setOk > 0 || setFail > 0)
    results.push({ target: 'product_sets', success: setOk, failed: setFail, ok: setFail === 0 });

  return { ok: results.every(r => r.ok !== false), results, suffix };
}

// ---- 操作2: 販売終了日時の設定 ----

function previewHanbaiEnd(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };

  const hanbaiEnd = Object.prototype.hasOwnProperty.call(params, 'hanbaiEnd') ? params.hanbaiEnd : null;

  const all = bcartGetAll('/products');
  if (!all.ok) return all;

  const idSet = new Set(params.productIds.map(id => String(id)));
  const targets = all.data.filter(p => idSet.has(String(p.id)));
  const notFound = params.productIds.filter(id => !targets.some(p => String(p.id) === String(id)));

  const preview = targets.map(p => ({
    productId: p.id,
    productNo: p.product_no || p.main_no || '',
    name: p.name || '',
    currentHanbaiEnd: p.hanbai_end || null,
    newHanbaiEnd: hanbaiEnd
  }));

  return { ok: true, preview, totalChanges: preview.length, notFound, hanbaiEnd };
}

function applyHanbaiEnd(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };

  const hanbaiEnd = Object.prototype.hasOwnProperty.call(params, 'hanbaiEnd') ? params.hanbaiEnd : null;

  const all = bcartGetAll('/products');
  if (!all.ok) return all;

  const idSet = new Set(params.productIds.map(id => String(id)));
  const targets = all.data.filter(p => idSet.has(String(p.id)));
  const userName = params._userName || 'Claude(API)';

  if (targets.length === 0) return { ok: true, count: 0, message: '対象商品が見つかりませんでした' };

  const updates = targets.map(p => ({ id: p.id, hanbai_end: hanbaiEnd }));
  const res = bcartPatch('/products/', { products: updates });

  if (res.ok) {
    targets.forEach(p => {
      addHistory({ userName, code: p.product_no || p.main_no || '', name: p.name || '', type: '販売終了日時設定', before: p.hanbai_end || '（未設定）', after: hanbaiEnd || '（解除）', result: '成功' });
    });
  }

  return { ok: res.ok, count: updates.length, error: res.error || '', hanbaiEnd };
}

// ---- 操作3: 商品セット説明欄 末尾追加 ----

function previewSetDescription(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };
  if (!params.appendText)
    return { ok: false, error: 'appendText が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const appendText = params.appendText;
  const preview = d.products.map(p => {
    const pSets = d.sets
      .filter(s => String(s.product_id) === String(p.id))
      .map(s => {
        const cur = s.description || '';
        const skip = cur.includes(appendText);
        return {
          setId: s.id,
          setName: s.name || '',
          currentDescriptionPreview: cur.slice(0, 100) + (cur.length > 100 ? '…' : ''),
          skip
        };
      });
    return { productId: p.id, productNo: p.product_no || p.main_no || '', name: p.name || '', sets: pSets };
  });

  const totalChanges = preview.reduce((sum, p) => sum + p.sets.reduce((s2, s) => s2 + (s.skip ? 0 : 1), 0), 0);
  return { ok: true, preview, totalChanges, notFound: d.notFound, appendText };
}

function applySetDescription(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };
  if (!params.appendText)
    return { ok: false, error: 'appendText が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const appendText = params.appendText;
  const userName = params._userName || 'Claude(API)';
  let setOk = 0;
  let setFail = 0;

  for (const s of d.sets) {
    const cur = s.description || '';
    if (cur.includes(appendText)) continue;
    const newDesc = cur + appendText;
    const res = bcartPatch('/product_sets/' + s.id, { description: newDesc });
    if (res.ok) {
      setOk++;
      const p = d.products.find(p2 => String(p2.id) === String(s.product_id));
      addHistory({ userName, code: p ? (p.product_no || p.main_no || '') : '', name: s.name || '', type: 'セット説明末尾追加', before: cur.slice(0, 50) + (cur.length > 50 ? '…' : ''), after: '末尾追加: ' + appendText.slice(0, 30) + (appendText.length > 30 ? '…' : ''), result: '成功' });
    } else {
      setFail++;
      Logger.log('applySetDescription PATCH failed: id=' + s.id + ' ' + res.error);
    }
    Utilities.sleep(300);
  }

  return { ok: setFail === 0, success: setOk, failed: setFail };
}

// ---- 操作4: 商品フィールド一括設定（特集3・商品特徴・画像） ----

function previewProductFields(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const featureId3   = Object.prototype.hasOwnProperty.call(params, 'feature_id3') ? params.feature_id3 : null;
  const tag          = Object.prototype.hasOwnProperty.call(params, 'tag')          ? params.tag          : null;
  const imageBasePath = Object.prototype.hasOwnProperty.call(params, 'imageBasePath') ? params.imageBasePath : null;

  const preview = d.products.map(p => {
    const item = { productId: p.id, productNo: p.product_no || p.main_no || '', productName: p.name || '' };
    if (featureId3 !== null)   item.feature_id3    = { before: p.feature_id3 || null, after: featureId3 };
    if (tag !== null)          item.tag             = { before: p.tag || null, after: tag };
    if (imageBasePath !== null) item.image          = { before: p.image || null, after: imageBasePath + p.id + '.png' };
    return item;
  });

  return { ok: true, preview, totalChanges: d.products.length, notFound: d.notFound };
}

function applyProductFields(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const featureId3    = Object.prototype.hasOwnProperty.call(params, 'feature_id3')   ? params.feature_id3   : undefined;
  const tag           = Object.prototype.hasOwnProperty.call(params, 'tag')            ? params.tag            : undefined;
  const imageBasePath = Object.prototype.hasOwnProperty.call(params, 'imageBasePath') ? params.imageBasePath : undefined;
  const userName      = params._userName || 'Claude(API)';

  const productUpdates = d.products.map(p => {
    const update = { id: p.id };
    if (featureId3    !== undefined) update.feature_id3 = featureId3;
    if (tag           !== undefined) update.tag         = tag;
    if (imageBasePath !== undefined) update.image       = imageBasePath + p.id + '.png';
    return update;
  });

  const res = bcartPatch('/products/', { products: productUpdates });
  if (res.ok) {
    d.products.forEach(p => {
      const u = productUpdates.find(x => x.id === p.id);
      addHistory({ userName, code: p.product_no || p.main_no || '', name: p.name || '', type: '商品フィールド更新(Claude)', before: '', after: JSON.stringify(u), result: '成功' });
    });
  }
  return { ok: res.ok, count: productUpdates.length, error: res.error || '' };
}

// ---- 操作5: セットフィールド一括設定（上代タイプ・入数・状態） ----

function previewSetFields(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const jodaiType = Object.prototype.hasOwnProperty.call(params, 'jodai_type') ? params.jodai_type : null;
  const quantity  = Object.prototype.hasOwnProperty.call(params, 'quantity')   ? params.quantity   : null;
  const setFlag   = Object.prototype.hasOwnProperty.call(params, 'set_flag')   ? params.set_flag   : null;

  const preview = d.sets.map(s => {
    const item = { setId: s.id, productId: s.product_id, setName: s.name || '' };
    if (jodaiType !== null) item.jodai_type = { before: s.jodai_type || null, after: jodaiType };
    if (quantity  !== null) item.quantity   = { before: s.quantity   || null, after: quantity };
    if (setFlag   !== null) item.set_flag   = { before: s.set_flag   || null, after: setFlag };
    return item;
  });

  return { ok: true, preview, totalChanges: d.sets.length, notFound: d.notFound };
}

function applySetFields(params) {
  if (!params.productIds || !Array.isArray(params.productIds) || params.productIds.length === 0)
    return { ok: false, error: 'productIds が未指定です' };

  const d = fetchProductsAndSets_(params.productIds);
  if (!d.ok) return d;

  const jodaiType = Object.prototype.hasOwnProperty.call(params, 'jodai_type') ? params.jodai_type : undefined;
  const quantity  = Object.prototype.hasOwnProperty.call(params, 'quantity')   ? params.quantity   : undefined;
  const setFlag   = Object.prototype.hasOwnProperty.call(params, 'set_flag')   ? params.set_flag   : undefined;
  const userName  = params._userName || 'Claude(API)';

  let success = 0;
  let failed  = 0;

  for (const s of d.sets) {
    const body = {};
    if (jodaiType !== undefined) body.jodai_type = jodaiType;
    if (quantity  !== undefined) body.quantity   = quantity;
    if (setFlag   !== undefined) body.set_flag   = setFlag;
    if (Object.keys(body).length === 0) continue;

    const res = bcartPatch('/product_sets/' + s.id, body);
    const p = d.products.find(p2 => String(p2.id) === String(s.product_id));
    if (res.ok) {
      success++;
      addHistory({ userName, code: p ? (p.product_no || p.main_no || '') : '', name: s.name || '', type: 'セットフィールド更新(Claude)', before: '', after: JSON.stringify(body), result: '成功' });
    } else {
      failed++;
      Logger.log('applySetFields PATCH failed: setId=' + s.id + ' ' + res.error);
    }
    Utilities.sleep(300);
  }

  return { ok: failed === 0, success, failed };
}

// ---- 操作6: 商品の表示順（表示優先度）一括設定 ----

function previewProductSort(params) {
  if (!params.items || !Array.isArray(params.items) || params.items.length === 0)
    return { ok: false, error: 'items が未指定です（[{ id, sort }] の配列）' };

  const productIds = params.items.map(it => it.id);
  const d = fetchProductsAndSets_(productIds);
  if (!d.ok) return d;

  // 表示順フィールドの候補（実データに存在するものだけ現在値を拾い、フィールド名を特定する）
  const candidates = ['sort', 'priority', 'disp_no', 'sort_no', 'sort_order', 'display_order',
                      'display_priority', 'disp_order', 'view_priority', 'order', 'order_no'];

  const sortMap = {};
  params.items.forEach(it => { sortMap[String(it.id)] = it.sort; });

  const preview = d.products.map(p => {
    const cand = {};
    candidates.forEach(k => { if (Object.prototype.hasOwnProperty.call(p, k)) cand[k] = p[k]; });
    return {
      productId: p.id,
      productNo: p.product_no || p.main_no || '',
      productName: p.name || '',
      candidateFields: cand,        // 候補フィールドの現在値（ここから表示順フィールド名を特定）
      after: sortMap[String(p.id)]  // 設定したい表示順
    };
  });

  // 先頭商品の全フィールド名（候補に該当が無い場合の特定用）
  const allKeys = d.products.length > 0 ? Object.keys(d.products[0]) : [];

  return { ok: true, preview, allKeys, totalChanges: d.products.length, notFound: d.notFound };
}

function applyProductSort(params) {
  if (!params.items || !Array.isArray(params.items) || params.items.length === 0)
    return { ok: false, error: 'items が未指定です（[{ id, sort }] の配列）' };
  if (!params.sortField)
    return { ok: false, error: 'sortField が未指定です（previewで特定したフィールド名を渡してください）' };

  const productIds = params.items.map(it => it.id);
  const d = fetchProductsAndSets_(productIds);
  if (!d.ok) return d;

  const sortField = params.sortField;
  const sortMap = {};
  params.items.forEach(it => { sortMap[String(it.id)] = it.sort; });
  const userName = params._userName || 'Claude(API)';

  const productUpdates = d.products
    .filter(p => sortMap[String(p.id)] !== undefined)
    .map(p => {
      const u = { id: p.id };
      u[sortField] = sortMap[String(p.id)];
      return u;
    });

  if (productUpdates.length === 0)
    return { ok: false, error: '対象商品が見つかりません', notFound: d.notFound };

  const res = bcartPatch('/products/', { products: productUpdates });
  if (res.ok) {
    d.products.forEach(p => {
      if (sortMap[String(p.id)] === undefined) return;
      addHistory({
        userName,
        code: p.product_no || p.main_no || '',
        name: p.name || '',
        type: '表示順更新(Claude)',
        before: '',
        after: sortField + '=' + sortMap[String(p.id)],
        result: '成功'
      });
    });
  }
  return { ok: res.ok, count: productUpdates.length, error: res.error || '', notFound: d.notFound };
}

// ---- 操作7: 社内商品コード（product_no）から商品情報を引く（読み取り専用） ----
//
// 用途: line-weekly-draft スキルが sales-db の選定結果（社内商品コード）を
//       Bカートの登録状況と突合するために使う。配信候補について
//       「Bカートに存在するか」「表示中か」「画像があるか」を確認し、
//       非表示商品・画像なし商品がLINE配信に混じるのを防ぐ。
//
// ⚠️ 読み取り専用。BCARTへの書き込み（PATCH/POST）は一切行わない。
// ⚠️ 既存のClaude用アクションはすべてBカート内部ID（productIds）指定だが、
//    こちらは社内商品コード（productNos）で引ける点が違う。
//
// パラメータ:
//   productNos    : 社内商品コードの配列（必須）
//   imageBasePath : 画像URLを組み立てる場合のベース（任意）
//                   例 'https://files.bcart.jp/beaufieldec/uploads'
//                   （末尾に /items/ は付けない。product.image が '/items/...' で始まるため）
function previewProductsByNo(params) {
  if (!params.productNos || !Array.isArray(params.productNos) || params.productNos.length === 0)
    return { ok: false, error: 'productNos が未指定です' };

  const products = bcartGetAll('/products');
  if (!products.ok) return products;
  Utilities.sleep(500);
  const sets = bcartGetAll('/product_sets');
  if (!sets.ok) return sets;

  // 突合キーの正規化: 社内商品コードはゼロ埋めされている場合があるため parseInt で桁を揃える。
  // getUnregisteredForDraft と同じ作法。正規化したうえで「完全一致」で突合する（部分一致はしない）。
  // 数値化できないコード（英字混じり等）は元の文字列のまま扱う。
  const normalizeNo_ = v => {
    const s = String(v == null ? '' : v).trim();
    if (!s) return '';
    const n = parseInt(s, 10);
    return String(isNaN(n) ? s : (n || s));
  };

  const productById = {};
  products.data.forEach(p => { productById[String(p.id)] = p; });

  // product_no はセット側が正（差異一覧・登録ドラフトと同じ基準）。
  // 同一コードに複数セットがある場合は最初の1件を採用する。
  const setByNo = {};
  sets.data.forEach(s => {
    const k = normalizeNo_(s.product_no);
    if (k && !setByNo[k]) setByNo[k] = s;
  });

  // セット側に無く親商品側にしか product_no / main_no が無いケースの保険
  const productByNo = {};
  products.data.forEach(p => {
    const k = normalizeNo_(p.product_no || p.main_no || '');
    if (k && !productByNo[k]) productByNo[k] = p;
  });

  const imageBase = String(params.imageBasePath || '').replace(/\/+$/, '');
  const found = [];
  const notFound = [];

  params.productNos.forEach(raw => {
    const key = normalizeNo_(raw);
    const set = key ? (setByNo[key] || null) : null;
    const product = set
      ? (productById[String(set.product_id)] || null)
      : (key ? (productByNo[key] || null) : null);

    if (!product) { notFound.push(String(raw)); return; }

    const image = product.image || '';
    found.push({
      requestedNo: String(raw),
      productNo: set ? set.product_no : (product.product_no || product.main_no || ''),
      productId: product.id,
      productName: product.name || '',
      setId: set ? set.id : null,
      setName: set ? (set.name || '') : '',
      flag: product.flag || '',
      isVisible: product.flag === '表示',
      hasImage: Boolean(image),
      image: image,
      imageUrl: (image && imageBase) ? (imageBase + image) : '',
      categoryId: product.category_id || null,
      hanbaiEnd: product.hanbai_end || null
    });
  });

  return {
    ok: true,
    requested: params.productNos.length,
    foundCount: found.length,
    // 配信に使える＝存在し・表示中・画像ありの3条件を満たすもの
    usableCount: found.filter(f => f.isVisible && f.hasImage).length,
    found: found,
    notFound: notFound
  };
}

// 税別1,000円以下のセットを持つ、特集3が空欄の商品を読む専用処理。
// Bカート更新、シート操作、通知、認証情報の返却は行わない。
function previewLowPriceCampaign(params) {
  // この業務条件を固定し、任意APIへの中継にはしない。
  if (params && params.maxPrice !== undefined && params.maxPrice !== 1000) {
    return { ok: false, error: 'INVALID_CAMPAIGN_CONDITION' };
  }
  const featuresRes = bcartGetAll('/product_features');
  if (!featuresRes.ok) return featuresRes;
  const productsRes = bcartGetAll('/products');
  if (!productsRes.ok) return productsRes;
  const setsRes = bcartGetAll('/product_sets');
  if (!setsRes.ok) return setsRes;
  const features = featuresRes.data;
  const products = productsRes.data;
  const sets = setsRes.data;
  if (![features, products, sets].every(Array.isArray)) {
    return { ok: false, error: 'BCART_COLLECTION_INVALID' };
  }

  // 一括取得の重複や不正な親子IDを見逃して部分一覧を確定しない。
  const validId = v => (typeof v === 'number' || typeof v === 'string') &&
    /^[1-9]\d*$/.test(String(v)) && Number.isSafeInteger(Number(v));
  const idsAreUnique = rows => rows.every(r => r && validId(r.id)) &&
    new Set(rows.map(r => String(r.id))).size === rows.length;
  if (![features, products, sets].every(idsAreUnique)) {
    return { ok: false, error: 'BCART_ID_INVALID_OR_DUPLICATED' };
  }
  const featureMap = {};
  features.forEach(f => { featureMap[String(f.id)] = f; });
  const matchingCampaigns = features.filter(f => f.name === '1000円以下の商品');
  const campaign = matchingCampaigns.length === 1 ? matchingCampaigns[0] : null;
  // 既存特集APIはflagを省略する場合がある。名前とIDは必ず一致させる。
  if (!campaign || campaign.name !== '1000円以下の商品' ||
      (campaign.flag !== undefined && String(campaign.flag) !== '1')) {
    return { ok: false, error: 'CAMPAIGN_CHANGED', campaign: campaign ?
      { id: campaign.id, name: campaign.name, flag: campaign.flag === undefined ? null : campaign.flag } : null };
  }
  const campaignId = Number(campaign.id);
  if (params && params.featureId !== undefined && params.featureId !== campaignId) {
    return { ok: false, error: 'INVALID_CAMPAIGN_CONDITION' };
  }
  const productMap = {};
  products.forEach(p => { productMap[String(p.id)] = p; });
  const setsByProduct = {};
  for (const s of sets) {
    if (!validId(s.product_id) || !productMap[String(s.product_id)]) {
      return { ok: false, error: 'BCART_PRODUCT_SET_PARENT_INVALID' };
    }
    const pid = String(s.product_id);
    if (!setsByProduct[pid]) setsByProduct[pid] = [];
    setsByProduct[pid].push(s);
  }

  const isEmptyFeature = v => v === null || v === '' || v === 0 || v === '0';
  const numericPrice = v => {
    if (typeof v === 'number') return Number.isFinite(v) && v >= 0 ? v : null;
    if (typeof v !== 'string' || !/^\d+(\.\d+)?$/.test(v.trim())) return null;
    const n = Number(v.trim());
    return Number.isFinite(n) && n >= 0 ? n : null;
  };
  const displayFeature = v => {
    if (isEmptyFeature(v)) return { id: null, name: '' };
    const f = featureMap[String(v)];
    return { id: Number(v), name: f ? f.name : '', unresolved: !f };
  };
  const candidates = [];
  const invalidPrices = [];
  const summary = { products: products.length, productSets: sets.length, emptyFeature3: 0,
    occupiedFeature3: 0, emptyWithoutEligibleSet: 0, eligibleSets: 0,
    zeroPriceSets: 0, hiddenEligibleSets: 0, invalidPrices: 0, candidates: 0 };

  for (const p of products) {
    // フィールドが欠けた応答を「なし」に置き換えない。
    if (![1, 2, 3].every(n => Object.prototype.hasOwnProperty.call(p, 'feature_id' + n)) ||
        ![1, 2, 3].every(n => isEmptyFeature(p['feature_id' + n]) || validId(p['feature_id' + n]))) {
      return { ok: false, error: 'BCART_FEATURE_FIELD_INVALID' };
    }
    if (!isEmptyFeature(p.feature_id3)) { summary.occupiedFeature3++; continue; }
    summary.emptyFeature3++;
    const eligibleSets = [];
    for (const s of setsByProduct[String(p.id)] || []) {
      const price = numericPrice(s.unit_price);
      if (price === null) {
        invalidPrices.push({ productId: Number(p.id), productName: p.name || '',
          setId: Number(s.id), setName: s.name || '', productNo: String(s.product_no || ''),
          reason: 'PRICE_INVALID' });
        continue;
      }
      if (price > 1000) continue;
      const warnings = [];
      if (price === 0) { warnings.push('ZERO_PRICE'); summary.zeroPriceSets++; }
      if (s.set_flag !== '表示') { warnings.push('SET_NOT_VISIBLE'); summary.hiddenEligibleSets++; }
      if (Number(s.quantity) > 1) warnings.push('MULTIPLE_QUANTITY');
      if (Number(s.min_order) > 1) warnings.push('MINIMUM_ORDER');
      eligibleSets.push({ setId: Number(s.id), setName: s.name || '',
        productNo: String(s.product_no || ''), unitPriceExTax: price,
        quantity: s.quantity === undefined ? null : s.quantity,
        unit: s.unit || '', minOrder: s.min_order === undefined ? null : s.min_order,
        setFlag: s.set_flag || '', warnings: warnings });
    }
    if (!eligibleSets.length) { summary.emptyWithoutEligibleSet++; continue; }
    const warnings = [];
    if (p.flag !== '表示') warnings.push('PRODUCT_NOT_VISIBLE');
    if ([p.feature_id1, p.feature_id2].some(v => Number(v) === campaignId)) warnings.push('CAMPAIGN_IN_OTHER_SLOT');
    if (p.hanbai_end) warnings.push('SALE_END_DATE_SET');
    eligibleSets.sort((a, b) => a.unitPriceExTax - b.unitPriceExTax || a.setId - b.setId);
    summary.eligibleSets += eligibleSets.length;
    candidates.push({ productId: Number(p.id), productName: p.name || '', productFlag: p.flag || '',
      hanbaiEnd: p.hanbai_end || null, features: [p.feature_id1, p.feature_id2, p.feature_id3].map(displayFeature),
      eligibleSets: eligibleSets, warnings: warnings });
  }
  candidates.sort((a, b) => a.productId - b.productId);
  summary.candidates = candidates.length;
  summary.invalidPrices = invalidPrices.length;
  return { ok: true, readOnly: true, criteria: { field: 'feature_id3', currentValue: 'empty',
    priceField: 'product_sets.unit_price', priceBasis: 'standard_ex_tax', maxPrice: 1000, inclusive: true },
    campaign: { id: campaignId, name: campaign.name, flag: campaign.flag === undefined ? null : campaign.flag },
    summary: summary, candidates: candidates, invalidPrices: invalidPrices };
}

// 商品別設定は公開対象外のGASファイルへ保持する。認証情報は含めない。
// 既存の限定対象を再設定するためのAPIや画面は追加しない。
function bridgeReadScope_() {
  if (typeof BMALL_BRIDGE_READ_SCOPE_DATA_ === 'undefined') throw new Error('BRIDGE_READ_TARGET_CONFIG_MISSING');
  return BMALL_BRIDGE_READ_SCOPE_DATA_;
}

function bridgeFixedScope_() {
  if (typeof BMALL_BRIDGE_FIXED_SCOPE_DATA_ === 'undefined') throw new Error('BRIDGE_TARGET_CONFIG_MISSING');
  return BMALL_BRIDGE_FIXED_SCOPE_DATA_;
}

// 本人承認済み12680専用。通常は書込OFF、ON前に他更新停止とFOXの保存時刻を確認する。
// Dedicated bridge key is intentionally never defined here. No legacy key is reused.
const BMALL_BRIDGE_ACTIONS_ = Object.freeze([
  'getBridgeDraftCandidates', 'getBridgeRegisteredExamples',
  'getDraftBridgeSnapshot', 'saveDraftBridge'
]);
const BMALL_BRIDGE_SAVE_CAPABILITY_ = Object.freeze({}); // identity cannot arrive in JSON

// 承認payload・実マスター・監査根拠は非公開の専用設定へ分離する。
// 書込は既存のBMALL_BRIDGE_WRITE_ENABLEDがtrueの場合だけ。FOXとの時刻調整まではfalseを維持する。
const BMALL_BRIDGE_APPROVED_DRAFT_SHA256_ = ''; // 非公開設定なしなら必ず停止
const BMALL_BRIDGE_APPROVED_MASTER_SHA256_ = '';
const BMALL_BRIDGE_HIDDEN_COVERAGE_VERIFIED_ = false;
const BMALL_BRIDGE_EXCLUSIVE_WINDOW_VERIFIED_ = false;

function bridgeReleaseGate_(name, fallback) {
  // グローバル初期化順に依存させず、読取/保存処理の実行時にだけ参照する。
  if (typeof BMALL_BRIDGE_RELEASE_GATES_ === 'undefined') return fallback;
  return BMALL_BRIDGE_RELEASE_GATES_[name];
}


function bridgeFail_(code) { throw new Error('BRIDGE_' + code); }
function bridgeStable_(value) {
  if (value instanceof Date) return JSON.stringify(value.toISOString());
  if (Array.isArray(value)) return '[' + value.map(bridgeStable_).join(',') + ']';
  if (value && typeof value === 'object') return '{' + Object.keys(value).sort().map(
    k => JSON.stringify(k) + ':' + bridgeStable_(value[k])).join(',') + '}';
  return JSON.stringify(value);
}
function bridgeHash_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    bridgeStable_(value), Utilities.Charset.UTF_8).map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function bridgeExact_(value, keys) {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
      Object.keys(value).length !== keys.length || keys.some(k => !Object.prototype.hasOwnProperty.call(value, k))) {
    bridgeFail_('INVALID_FIELDS');
  }
}
function bridgeSafeError_(error) {
  return error && /^BRIDGE_[A-Z0-9_]+$/.test(error.message) ? error.message : 'BRIDGE_INTERNAL_FAILURE';
}
function bridgeKeyMatches_(actual, expected) {
  if (typeof actual !== 'string' || actual.length > 8192 || typeof expected !== 'string' || expected.length < 32) return false;
  const a = bridgeHash_(actual), b = bridgeHash_(expected);
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}
function handleDraftBridge_(params) {
  // This dispatcher is reached BEFORE the legacy auth branch adds _userName.
  // Authentication comes first. Never log params, credentials, response bodies or sheets.
  try {
    if (!params || BMALL_BRIDGE_ACTIONS_.indexOf(params.action) < 0) bridgeFail_('ACTION_NOT_ALLOWED');
    const key = PropertiesService.getScriptProperties().getProperty('BMALL_BRIDGE_API_KEY');
    if (!bridgeKeyMatches_(params.apiKey, key)) bridgeFail_('UNAUTHORIZED');
    switch (params.action) {
      case 'getBridgeDraftCandidates': {
        bridgeExact_(params, ['action', 'apiKey', 'codes', 'supplierCd']);
        if (bridgeStable_(params.codes) !== bridgeStable_([bridgeReadScope_().code]) || params.supplierCd !== bridgeReadScope_().supplierCd) bridgeFail_('TARGET_MISMATCH');
        const result = getDraftCandidates({ codes: [bridgeReadScope_().code], supplierCd: bridgeReadScope_().supplierCd, bridge12680Audit: true });
        if (!result || result.ok !== true || !Array.isArray(result.candidates)) bridgeFail_('READ_FAILED');
        const candidates = result.candidates.filter(c => String(c.code) === bridgeReadScope_().code && String(c.supplierCd) === bridgeReadScope_().supplierCd);
        return { ok: true, total: candidates.length, candidates: candidates, audit: result.audit };
      }
      case 'getBridgeRegisteredExamples': {
        bridgeExact_(params, ['action', 'apiKey', 'supplierCd', 'maxProducts']);
        if (params.supplierCd !== bridgeReadScope_().supplierCd || params.maxProducts !== 80) bridgeFail_('TARGET_MISMATCH');
        const result = getRegisteredExamples({ supplierCd: bridgeReadScope_().supplierCd, maxProducts: 80 });
        if (!result || result.ok !== true || !Array.isArray(result.examples) || !Array.isArray(result.categories)) bridgeFail_('READ_FAILED');
        // Legacy fallback scans unrelated suppliers. The dedicated bridge never exposes that fallback.
        if (result.fallback === true) bridgeFail_('NO_SUPPLIER_EXAMPLES');
        return { ok: true, fallback: false, examples: result.examples.slice(0, 80), categories: result.categories };
      }
      case 'getDraftBridgeSnapshot':
        bridgeExact_(params, ['action', 'apiKey', 'code', 'supplierCd', 'expectedDraft']);
        if (params.code !== bridgeFixedScope_().code || params.supplierCd !== bridgeFixedScope_().supplierCd) bridgeFail_('TARGET_MISMATCH');
        bridgeValidateDraftShape_(params.expectedDraft);
        return bridgeSnapshot_(params.expectedDraft);
      case 'saveDraftBridge':
        bridgeExact_(params, ['action', 'apiKey', 'drafts']);
        if (!Array.isArray(params.drafts) || params.drafts.length !== 1) bridgeFail_('ONE_DRAFT_ONLY');
        bridgeValidateDraftShape_(params.drafts[0]);
        return saveDraftBridge_(params.drafts[0]);
      default: bridgeFail_('ACTION_NOT_ALLOWED');
    }
  } catch (error) { return { ok: false, error: bridgeSafeError_(error) }; }
}
function bridgeSafeText_(value, max) {
  return typeof value === 'string' && value.trim().length > 0 && value.length <= max && !/^\s*[=+@-]/.test(value);
}
function bridgeValidateDraftShape_(d) {
  bridgeExact_(d, 'draftType targetProductId productName categoryId featureId1 featureId2 featureId3 description confidence reasoning refUrls supplierCd supplierName sets jodaiType taxTypeId viewGroupRestricted'.split(' '));
  if (d.draftType !== 'new_product' || d.targetProductId !== null || d.supplierCd !== bridgeFixedScope_().supplierCd || d.supplierName !== bridgeFixedScope_().supplierName ||
      d.jodaiType !== 'メーカー希望小売価格' || d.taxTypeId !== 1 || d.viewGroupRestricted !== bridgeFixedScope_().viewGroupRestricted ||
      bridgeStable_(d.refUrls) !== bridgeStable_([bridgeFixedScope_().ref])) bridgeFail_('TARGET_MISMATCH');
  if (!Number.isSafeInteger(d.categoryId) || d.categoryId < 1) bridgeFail_('INVALID_CATEGORY');
  ['featureId1', 'featureId2', 'featureId3'].forEach(k => {
    if (d[k] !== null && (!Number.isSafeInteger(d[k]) || d[k] < 1)) bridgeFail_('INVALID_FEATURE');
  });
  if (!['productName', 'description', 'reasoning', 'confidence'].every(k => bridgeSafeText_(d[k], 2000)) ||
      Array.from(d.description).length < 1 || Array.from(d.description).length > 150 ||
      ['高', '中', '低'].indexOf(d.confidence) < 0) bridgeFail_('INVALID_TEXT');
  if (!Array.isArray(d.sets) || d.sets.length !== 1) bridgeFail_('ONE_SET_ONLY');
  const s = d.sets[0];
  bridgeExact_(s, 'code setName jan unitPrice jodai shiire unit lastSaleDate'.split(' '));
  if (s.code !== bridgeFixedScope_().code || s.jan !== bridgeFixedScope_().jan || d.productName !== bridgeFixedScope_().productName || s.setName !== bridgeFixedScope_().setName || s.unitPrice !== bridgeFixedScope_().unitPrice || s.jodai !== bridgeFixedScope_().jodai ||
      !Number.isSafeInteger(s.shiire) || s.shiire < 0 || !bridgeSafeText_(s.unit, 20) ||
      typeof s.lastSaleDate !== 'string' || (s.lastSaleDate !== '' && !/^\d{4}\/\d{2}\/\d{2}$/.test(s.lastSaleDate))) bridgeFail_('TARGET_MISMATCH');
}
function bridgeNormalizeCode_(v) {
  const s = String(v == null ? '' : v).normalize('NFKC').trim();
  return /^\d+$/.test(s) ? s.replace(/^0+(?=\d)/, '') : s;
}
function bridgeNormalizeJan_(v) {
  return String(v == null ? '' : v).normalize('NFKC').replace(/[\s-]+/g, '');
}
function bridgeScalarKey_(v) {
  return v == null || typeof v === 'string' || (Number.isSafeInteger(v) && v >= 0);
}
function bridgeNormalizeName_(v) {
  return String(v == null ? '' : v).normalize('NFKC').toLowerCase().replace(/[\s\u3000]+/g, '');
}
function bridgeStrictNumber_(v) {
  const s = String(v == null ? '' : v).trim();
  if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(s)) bridgeFail_('MASTER_NUMBER_INVALID');
  const n = Number(s.replace(/,/g, ''));
  if (!Number.isSafeInteger(n) || n < 0) bridgeFail_('MASTER_NUMBER_INVALID');
  return n;
}
function bridgeMasterDate_(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (s === '' || s === '00000000') return '';
  const m = s.match(/^(\d{4})(?:[/-]?)(\d{2})(?:[/-]?)(\d{2})$/) || s.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/);
  if (!m) bridgeFail_('MASTER_DATE_INVALID');
  const y = Number(m[1]), mo = Number(m[2]), day = Number(m[3]), date = new Date(Date.UTC(y, mo - 1, day));
  if (date.getUTCFullYear() !== y || date.getUTCMonth() !== mo - 1 || date.getUTCDate() !== day) bridgeFail_('MASTER_DATE_INVALID');
  return m[1] + '/' + ('0' + mo).slice(-2) + '/' + ('0' + day).slice(-2);
}
function bridgeReadMaster_() {
  // Direct uncached CSV read; the legacy parser silently drops malformed rows.
  // This parser rejects malformed/missing/duplicate target data instead.
  if (!CSV_FOLDER_ID) bridgeFail_('MASTER_NOT_CONFIGURED');
  const files = DriveApp.getFolderById(CSV_FOLDER_ID).getFilesByName(CSV_FILENAME);
  if (!files.hasNext()) bridgeFail_('MASTER_MISSING');
  const file = files.next();
  if (files.hasNext()) bridgeFail_('MASTER_FILE_AMBIGUOUS');
  const updatedAt = file.getLastUpdated().getTime();
  if (!Number.isFinite(updatedAt) || Date.now() < updatedAt || Date.now() - updatedAt > 86400000) bridgeFail_('MASTER_STALE');
  const csv = Utilities.parseCsv(file.getBlob().getDataAsString('Shift_JIS'));
  if (!Array.isArray(csv) || csv.length < 2) bridgeFail_('MASTER_SCHEMA_INVALID');
  const headers = csv[0].map(v => String(v).trim().replace(/^\uFEFF/, ''));
  if (new Set(headers).size !== headers.length) bridgeFail_('MASTER_SCHEMA_INVALID');
  const priceHeader = headers.indexOf('定価１') >= 0 ? '定価１' : '定価1';
  const required = ['コード', '商品名', '仕入先CD', '仕入先名', 'JANCD', '売上単価', priceHeader, '仕入単価', '単位名', '最終売上日', '廃番'];
  if (required.some(k => headers.indexOf(k) < 0)) bridgeFail_('MASTER_SCHEMA_INVALID');
  const rows = [];
  csv.slice(1).forEach(values => {
    if (values.every(v => String(v).trim() === '')) return;
    if (values.length !== headers.length) bridgeFail_('MASTER_SCHEMA_INVALID');
    const row = {};
    headers.forEach((h, i) => { row[h] = String(values[i]).trim(); });
    if (bridgeNormalizeCode_(row['コード']) === bridgeFixedScope_().code) rows.push(row);
  });
  if (rows.length !== 1) bridgeFail_('MASTER_TARGET_AMBIGUOUS');
  const r = rows[0];
  if (!['', '0', 'FALSE'].includes(r['廃番'].toUpperCase())) bridgeFail_('MASTER_DISCONTINUED');
  if (!String(r['商品名']).normalize('NFKC').toLowerCase().replace(/[\s\u3000]+/g, '').includes(bridgeFixedScope_().sizeName)) bridgeFail_('MASTER_SIZE_MISMATCH');
  return { updatedAt: updatedAt, projection: {
    code: bridgeNormalizeCode_(r['コード']), sourceName: r['商品名'],
    supplierCd: bridgeNormalizeCode_(r['仕入先CD']), supplierName: r['仕入先名'],
    jan: r['JANCD'], unitPrice: bridgeStrictNumber_(r['売上単価']), jodai: bridgeStrictNumber_(r[priceHeader]),
    shiire: bridgeStrictNumber_(r['仕入単価']), unit: r['単位名'], lastSaleDate: bridgeMasterDate_(r['最終売上日'])
  } };
}
function bridgeCatalog_(path) { return bridgeAuditCatalog_(path).rows; }

function bridgeReadJournal_() {
  const raw = PropertiesService.getScriptProperties().getProperty(bridgeFixedScope_().attemptKey);
  if (!raw) return null;
  let j; try { j = JSON.parse(raw); } catch (_) { bridgeFail_('JOURNAL_INVALID_NO_RESEND'); }
  if (!j || !['IN_FLIGHT', 'UNKNOWN', 'UNVERIFIED', 'VERIFIED'].includes(j.state) ||
      !/^[a-f0-9]{64}$/.test(j.payloadHash) || !/^[a-f0-9]{64}$/.test(j.baselineHash) ||
      (j.draftId !== undefined && !/^D\d{8}-\d{3}$/.test(j.draftId))) bridgeFail_('JOURNAL_INVALID_NO_RESEND');
  return j;
}
function bridgeWriteJournal_(j) {
  const props = PropertiesService.getScriptProperties(), serialized = JSON.stringify(j);
  props.setProperty(bridgeFixedScope_().attemptKey, serialized);
  if (props.getProperty(bridgeFixedScope_().attemptKey) !== serialized) bridgeFail_('JOURNAL_DURABILITY_UNKNOWN_NO_RESEND');
}
function bridgeClaimDraftIdBeforeAppend_(id) {
  const j = bridgeReadJournal_();
  if (!j || j.state !== 'IN_FLIGHT' || j.draftId || !/^D\d{8}-\d{3}$/.test(id)) bridgeFail_('JOURNAL_INVALID_NO_RESEND');
  j.draftId = id;
  bridgeWriteJournal_(j); // MUST finish before the FIRST appendRow
}
function bridgeReadSheets_() {
  const ss = getDataSpreadsheet_();
  const read = name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) bridgeFail_('SHEET_MISSING');
    const range = sheet.getDataRange(), values = range.getValues(), formulas = range.getFormulas();
    const expected = requiredSheetHeaders_(name);
    if (!values.length || !expected || expected.some((h, i) => String(values[0][i] || '').trim() !== h)) bridgeFail_('SHEET_SCHEMA_INVALID');
    if (formulas.length !== values.length) bridgeFail_('SHEET_SCHEMA_INVALID');
    return { values: values, formulas: formulas };
  };
  return { parents: read(SHEET_DRAFT), children: read(SHEET_DRAFT_SETS) };
}
function bridgeBaselineHash_(sheets, excludedId) {
  const project = table => ({ header: table.values[0], headerFormulas: table.formulas[0], rows: table.values.slice(1).map((v, i) => ({
    row: i + 2, values: v, formulas: table.formulas[i + 1]
  })).filter(r => !excludedId || String(r.values[0]) !== excludedId) });
  return bridgeHash_({ parents: project(sheets.parents), children: project(sheets.children) });
}
function bridgeCellNumber_(v, nullable, zeroIfBlank) {
  if (v === '' || v === null) {
    if (nullable) return null;
    if (zeroIfBlank) return 0; // existing saveDrafts stores price 0 as an empty cell
    bridgeFail_('TARGET_ROW_INVALID');
  }
  const n = Number(v);
  if (!Number.isSafeInteger(n) || n < 0) bridgeFail_('TARGET_ROW_INVALID');
  return n;
}
function bridgeReadbackDate_(v) {
  return v instanceof Date ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd') : String(v || '');
}
function bridgeTargetPayload_(r) {
  if (parseViewGroupRestricted(r[20]) !== bridgeFixedScope_().viewGroupRestricted) bridgeFail_('TARGET_ROW_INVALID');
  if (r[21] !== '' && r[21] !== undefined) bridgeFail_('TARGET_PRODUCT_TAG_MISMATCH');
  return {
    status: String(r[1]), reviewedAt: r[16] === '' ? '' : String(r[16]), registeredProductId: r[17] === '' ? '' : String(r[17]),
    payload: { draftType: String(r[2]), targetProductId: bridgeCellNumber_(r[3], true, false), productName: String(r[4]),
      categoryId: bridgeCellNumber_(r[5], false, false), featureId1: bridgeCellNumber_(r[6], true, false),
      featureId2: bridgeCellNumber_(r[7], true, false), featureId3: bridgeCellNumber_(r[8], true, false),
      description: String(r[9]), confidence: String(r[10]), reasoning: String(r[11]),
      refUrls: String(r[12] || '').split('\n').filter(Boolean), supplierCd: String(r[13]), supplierName: String(r[14]),
      jodaiType: String(r[18]), taxTypeId: bridgeCellNumber_(r[19], false, false), viewGroupRestricted: bridgeFixedScope_().viewGroupRestricted }
  };
}
function bridgeTargetSet_(r) {
  return { code: String(r[1]), setName: String(r[2]), jan: String(r[3]),
    unitPrice: bridgeCellNumber_(r[4], false, true), jodai: bridgeCellNumber_(r[5], false, true),
    shiire: bridgeCellNumber_(r[6], false, true), unit: String(r[7]), lastSaleDate: bridgeReadbackDate_(r[8]) };
}
function bridgeValidateMaster_(d, master, categories, features) {
  const errors = [], m = master.projection, s = d.sets[0];
  if (!/^[a-f0-9]{64}$/.test(bridgeReleaseGate_('draftSha256', BMALL_BRIDGE_APPROVED_DRAFT_SHA256_)) || bridgeHash_(d) !== bridgeReleaseGate_('draftSha256', BMALL_BRIDGE_APPROVED_DRAFT_SHA256_)) errors.push('BRIDGE_APPROVED_PAYLOAD_MISSING_OR_MISMATCH');
  if (!/^[a-f0-9]{64}$/.test(bridgeReleaseGate_('masterSha256', BMALL_BRIDGE_APPROVED_MASTER_SHA256_)) || bridgeHash_(m) !== bridgeReleaseGate_('masterSha256', BMALL_BRIDGE_APPROVED_MASTER_SHA256_)) errors.push('BRIDGE_APPROVED_MASTER_MISSING_OR_MISMATCH');
  if (m.code !== bridgeFixedScope_().code || m.jan !== bridgeFixedScope_().jan || m.supplierCd !== bridgeFixedScope_().supplierCd || m.supplierName !== bridgeFixedScope_().supplierName ||
      ['unitPrice', 'jodai', 'shiire', 'unit', 'lastSaleDate'].some(k => m[k] !== s[k])) errors.push('BRIDGE_MASTER_PAYLOAD_MISMATCH');
  if (!categories.some(c => Number(c.id) === d.categoryId)) errors.push('BRIDGE_CATEGORY_NOT_FOUND');
  if (['featureId1', 'featureId2', 'featureId3'].some(k => d[k] !== null && !features.some(f => Number(f.id) === d[k]))) errors.push('BRIDGE_FEATURE_NOT_FOUND');
  return errors;
}
function bridgeSnapshot_(d) {
  // Absolutely no setProperty, appendRow, getOrCreateSheet, notification, or repair here.
  const observedAt = Date.now(); // earliest read, never make an old inventory look fresh
  const journal = bridgeReadJournal_(), sheets = bridgeReadSheets_(), rawHash = bridgeHash_(sheets);
  const products = bridgeCatalog_('/products'), productSets = bridgeCatalog_('/product_sets');
  const categories = bridgeCatalog_('/categories'), features = bridgeCatalog_('/product_features');
  const master = bridgeReadMaster_(), validationErrors = bridgeValidateMaster_(d, master, categories, features);
  const productIds = new Set(products.map(p => String(p.id)));
  if (products.some(p => typeof p.name !== 'string' || !['表示', '非表示'].includes(p.flag) ||
        ![p.product_no, p.main_no, p.jan_code].every(bridgeScalarKey_)) ||
      productSets.some(s => !productIds.has(String(s.product_id)) || typeof s.name !== 'string' ||
        !Object.prototype.hasOwnProperty.call(s, 'product_no') || !Object.prototype.hasOwnProperty.call(s, 'jan_code') ||
        ![s.product_no, s.jan_code].every(bridgeScalarKey_) ||
        !['表示', '非表示'].includes(s.set_flag))) bridgeFail_('CATALOG_COVERAGE_INVALID');
  // An unapproved expectedDraft must not turn this endpoint into an arbitrary name lookup.
  const namesToCheck = [master.projection.sourceName];
  if (bridgeHash_(d) === bridgeReleaseGate_('draftSha256', BMALL_BRIDGE_APPROVED_DRAFT_SHA256_)) namesToCheck.push(d.productName);
  const names = new Set(namesToCheck.map(bridgeNormalizeName_));
  const codeMatches = [], janMatches = [], nameMatches = [], orphanRows = [], drafts = {}, sets = {};
  const addMatches = (record, code, jan, name) => {
    if (bridgeNormalizeCode_(code) === bridgeFixedScope_().code) codeMatches.push(record);
    if (bridgeNormalizeJan_(jan) === bridgeFixedScope_().jan) janMatches.push(record);
    if (names.has(bridgeNormalizeName_(name))) nameMatches.push(record);
  };
  products.forEach(p => {
    const record = { kind: 'product', id: String(p.id), hidden: p.flag === '非表示' };
    addMatches(record, p.product_no, p.jan_code, p.name);
    if (bridgeNormalizeCode_(p.main_no) === bridgeFixedScope_().code && bridgeNormalizeCode_(p.product_no) !== bridgeFixedScope_().code) codeMatches.push(record);
  });
  productSets.forEach(s => addMatches({ kind: 'productSet', id: String(s.id), productId: String(s.product_id), hidden: s.set_flag === '非表示' }, s.product_no, s.jan_code, s.name));
  const parents = {}, childCounts = {};
  sheets.parents.values.slice(1).forEach((r, i) => {
    if (r.every(v => v === '')) return;
    const id = String(r[0] || '');
    if (!id || parents[id]) orphanRows.push({ sheet: 'drafts', row: i + 2, draftId: id, reason: !id ? 'MISSING_ID' : 'DUPLICATE_PARENT_ID' });
    parents[id] = true;
    addMatches({ kind: 'draft', id: id, status: String(r[1]) }, '', '', r[4]);
    if (journal && journal.draftId === id) {
      if (sheets.parents.formulas[i + 1].some(Boolean)) bridgeFail_('TARGET_ROW_FORMULA');
      drafts[id] = bridgeTargetPayload_(r);
    }
  });
  sheets.children.values.slice(1).forEach((r, i) => {
    if (r.every(v => v === '')) return;
    const id = String(r[0] || ''); childCounts[id] = (childCounts[id] || 0) + 1;
    if (!id || !parents[id]) orphanRows.push({ sheet: 'sets', row: i + 2, draftId: id, reason: 'MISSING_PARENT' });
    addMatches({ kind: 'draftSet', id: id, row: i + 2 }, r[1], r[3], r[2]);
    if (journal && journal.draftId === id) {
      if (sheets.children.formulas[i + 1].some(Boolean)) bridgeFail_('TARGET_ROW_FORMULA');
      if (!sets[id]) sets[id] = [];
      sets[id].push(bridgeTargetSet_(r));
    }
  });
  sheets.parents.values.slice(1).forEach((r, i) => {
    if (r[0] && !childCounts[String(r[0])] && !bridgeVerifiedArchive_(r, sheets)) orphanRows.push({ sheet: 'drafts', row: i + 2, draftId: String(r[0]), reason: 'MISSING_SETS' });
  });
  // Legacy/manual writers do not all honor this lock. An unstable read must not be complete.
  if (rawHash !== bridgeHash_(bridgeReadSheets_()) || bridgeStable_(journal) !== bridgeStable_(bridgeReadJournal_())) bridgeFail_('CONCURRENT_CHANGE');
  if (Date.now() - observedAt > 60000 || Date.now() < observedAt) bridgeFail_('SNAPSHOT_TOO_SLOW');
  return { ok: true, contractVersion: 2, complete: true,
    includesHidden: bridgeReleaseGate_('hiddenCoverageVerified', BMALL_BRIDGE_HIDDEN_COVERAGE_VERIFIED_) === true, observedAt: observedAt,
    baselineHash: bridgeBaselineHash_(sheets, journal && journal.draftId), codeMatches: codeMatches,
    janMatches: janMatches, nameMatches: nameMatches,
    validatedDraftHash: validationErrors.length ? null : bridgeHash_(d), validationErrors: validationErrors,
    drafts: drafts, sets: sets, orphanRows: orphanRows,
    attempt: journal ? { state: journal.state, payloadHash: journal.payloadHash, draftId: journal.draftId || null } : null,
    notification: { verified: true, enabled: false }
  };
}
function bridgeAssertPreflight_(s, d) {
  if (s.complete !== true || s.includesHidden !== true || Date.now() - s.observedAt > 60000 || Date.now() < s.observedAt) bridgeFail_('INCOMPLETE_PREFLIGHT');
  if (s.validatedDraftHash !== bridgeHash_(d)) bridgeFail_('PAYLOAD_NOT_APPROVED_OR_MASTER_CHANGED');
  if (s.codeMatches.length || s.janMatches.length || s.nameMatches.length) bridgeFail_('POSSIBLE_DUPLICATE');
  if (s.orphanRows.length) bridgeFail_('ORPHAN_ROWS_REQUIRE_REVIEW');
  if (s.attempt || Object.keys(s.drafts).length || Object.keys(s.sets).length) bridgeFail_('ALREADY_ATTEMPTED_NO_RESEND');
}
function bridgeAssertReadback_(before, after, d, id) {
  const payload = Object.assign({}, d); delete payload.sets;
  if (after.complete !== true || after.includesHidden !== true || after.validatedDraftHash !== bridgeHash_(d) ||
      after.observedAt < before.observedAt || Date.now() - after.observedAt > 60000 || Date.now() < after.observedAt ||
      after.baselineHash !== before.baselineHash || after.orphanRows.length ||
      bridgeStable_(Object.keys(after.drafts)) !== bridgeStable_([id]) || bridgeStable_(Object.keys(after.sets)) !== bridgeStable_([id]) ||
      bridgeStable_(after.drafts[id]) !== bridgeStable_({ status: '下書き', reviewedAt: '', registeredProductId: '', payload: payload }) ||
      bridgeStable_(after.sets[id]) !== bridgeStable_(d.sets)) bridgeFail_('READBACK_MISMATCH_NO_RESEND');
  // The only permitted new duplicate hits are exactly this saved draft/set.
  ['codeMatches', 'janMatches', 'nameMatches'].forEach(k => {
    if (after[k].some(m => !['draft', 'draftSet'].includes(m.kind) || m.id !== id)) bridgeFail_('READBACK_DUPLICATE_NO_RESEND');
  });
}
function saveDraftBridge_(draft) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('BMALL_BRIDGE_WRITE_ENABLED') !== 'true' || bridgeReleaseGate_('exclusiveWindowVerified', BMALL_BRIDGE_EXCLUSIVE_WINDOW_VERIFIED_) !== true) bridgeFail_('SAVE_DISABLED');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) bridgeFail_('BUSY_NO_WRITE');
  let claimed = false;
  try {
    if (props.getProperty(bridgeFixedScope_().attemptKey) !== null) bridgeFail_('ALREADY_ATTEMPTED_NO_RESEND');
    const before = bridgeSnapshot_(draft); bridgeAssertPreflight_(before, draft);
    const j = { state: 'IN_FLIGHT', payloadHash: bridgeHash_(draft), baselineHash: before.baselineHash, attemptedAt: Date.now() };
    bridgeWriteJournal_(j); claimed = true; // no write to sheets can occur before a durable claim
    const result = saveDrafts({ drafts: [draft] }, BMALL_BRIDGE_SAVE_CAPABILITY_);
    SpreadsheetApp.flush();
    if (!result || result.ok !== true || result.saved !== 1 || bridgeStable_(result.skipped) !== '[]' ||
        !Array.isArray(result.draftIds) || result.draftIds.length !== 1 || !/^D\d{8}-\d{3}$/.test(result.draftIds[0])) bridgeFail_('SAVE_OUTCOME_UNKNOWN_NO_RESEND');
    const recorded = bridgeReadJournal_();
    if (!recorded || recorded.draftId !== result.draftIds[0]) bridgeFail_('JOURNAL_INVALID_NO_RESEND');
    const after = bridgeSnapshot_(draft); bridgeAssertReadback_(before, after, draft, result.draftIds[0]);
    recorded.state = 'VERIFIED'; bridgeWriteJournal_(recorded);
    return result; // retain existing ok/saved/skipped/draftIds response shape
  } catch (error) {
    if (claimed) {
      try { const j = bridgeReadJournal_(); if (j) { j.state = 'UNKNOWN'; bridgeWriteJournal_(j); } } catch (_) {}
      // Never roll back automatically, delete rows, clear the journal, or resend saveDrafts.
      bridgeFail_('SAVE_OUTCOME_UNKNOWN_DO_NOT_RESEND');
    }
    throw error;
  } finally { lock.releaseLock(); }
}

// Proposal wrapper: serialize ALL calls of existing saveDrafts for ID allocation.
// Legacy callers retain their auth, payload behavior and notification side effect.
function saveDrafts(params, internalCapability) {
  if (internalCapability === BMALL_BRIDGE_SAVE_CAPABILITY_) return saveDraftsUnlocked_(params, internalCapability);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { return saveDraftsUnlocked_(params, null); }
  finally { lock.releaseLock(); }
}

// 12680限定の読取監査。既存認証のみを使用し、シート・プロパティ・通知へ書かない。
function bridgeAuditCatalog_(path) {
  const allowed = {'/products':'products','/product_sets':'product_sets','/categories':'categories','/product_features':'product_features','/view_groups':'view_groups'};
  if (!Object.prototype.hasOwnProperty.call(allowed, path)) bridgeFail_('CATALOG_PATH_INVALID');
  const token = getBcartToken(), rows = [], ids = new Set(), startedAt = Date.now();
  const request = offset => ({url:BCART_BASE_URL+path+'?limit=100&offset='+offset,
    method:'get',headers:{Authorization:'Bearer '+token,Accept:'application/json'},muteHttpExceptions:true,followRedirects:false});
  let total = null, pages = 0;
  const consume = (response, offset) => {
    response=bridgeCatalogResponse_(response,request(offset),token,path,offset);
    let body;try {body=JSON.parse(response.getContentText());} catch (_) {bridgeFail_('CATALOG_SCHEMA_INVALID');}
    const data=Array.isArray(body.data)?body.data:body[allowed[path]], rawTotal=body.meta&&body.meta.total;
    if ((typeof rawTotal!=='number'&&typeof rawTotal!=='string')||!/^\d+$/.test(String(rawTotal))) bridgeFail_('CATALOG_TOTAL_MISSING');
    const n=Number(rawTotal);
    if (!Number.isSafeInteger(n)||n<0||n>50000||!Array.isArray(data)||body.error||body.message) bridgeFail_('CATALOG_SCHEMA_INVALID');
    if (total!==null&&n!==total) bridgeFail_('CATALOG_CHANGED');total=n;
    if (data.length!==Math.min(100,total-offset)) bridgeFail_('CATALOG_PAGE_INCOMPLETE');
    data.forEach(row=>{if (!row||!/^[1-9]\d*$/.test(String(row.id))||!Number.isSafeInteger(Number(row.id))||ids.has(String(row.id))) bridgeFail_('CATALOG_ID_INVALID');ids.add(String(row.id));rows.push(row);});pages++;
  };
  const first=request(0);consume(bridgeCatalogFetch_([first],token,path,[0])[0],0);
  const offsets=[];for(let off=100;off<total;off+=100)offsets.push(off);
  // 既存GASと同じfetchAllを使い、固定ページを10件ずつ検証する。
  for(let i=0;i<offsets.length;i+=10){const chunk=offsets.slice(i,i+10),responses=bridgeCatalogFetch_(chunk.map(request),token,path,chunk);
    if(responses.length!==chunk.length)bridgeFail_('CATALOG_PAGE_INCOMPLETE');responses.forEach((r,j)=>consume(r,chunk[j]));}
  if(rows.length!==total)bridgeFail_('CATALOG_PAGE_INCOMPLETE');
  return {rows:rows,evidence:{path:path,total:total,rowCount:rows.length,pageCount:pages,limit:100,filters:[],startedAt:startedAt,completedAt:Date.now()}};
}
function bridgeArchiveCell_(v) {
  // 正規Sheets読取のUNFORMATTED_VALUE/SERIAL_NUMBERと、GAS Dateを同じ日本時間の数値へ揃える。
  // 履歴行・証跡ハッシュの値は変更しない。
  if (v instanceof Date) {
    if (!Number.isFinite(v.getTime())) bridgeFail_('ARCHIVE_DATE_INVALID');
    // スプレッドシートの実タイムゾーンで、Sheets APIのSERIAL_NUMBERと同じ値に揃える。
    const text = Utilities.formatDate(v, getDataSpreadsheet_().getSpreadsheetTimeZone(), "yyyy-MM-dd'T'HH:mm:ss.SSS");
    const parts = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})\.(\d{3})$/.exec(text);
    if (!parts) bridgeFail_('ARCHIVE_DATE_INVALID');
    const localMilliseconds = Date.UTC(Number(parts[1]), Number(parts[2]) - 1, Number(parts[3]), Number(parts[4]), Number(parts[5]), Number(parts[6]), Number(parts[7]));
    return String((localMilliseconds + 2209161600000) / 86400000);
  }
  if (v == null) return '';
  if (v === true) return 'TRUE';
  if (v === false) return 'FALSE';
  return String(v);
}
function bridgeArchiveRowHash_(r){return bridgeHash_(Array.from({length:22},(_,i)=>bridgeArchiveCell_(r[i])));}
function bridgeVerifiedArchive_(r, sheets) {
  if(String(r[1])!=='統合済'||typeof BMALL_BRIDGE_ARCHIVE_PROOFS_==='undefined')return false;
  const found=BMALL_BRIDGE_ARCHIVE_PROOFS_.filter(p=>p.draftId===String(r[0]));if(found.length!==1)return false;
  const p=found[0];if(bridgeArchiveRowHash_(r)!==p.rowSha256||r.slice(22).some(v=>v!==''&&v!=null))return false;
  const parents=sheets.parents.values.map((v,i)=>({v:v,i:i})).filter(x=>String(x.v[0])===p.draftId);
  if(parents.length!==1||sheets.parents.formulas[parents[0].i].some(Boolean))return false;
  if(sheets.children.values.slice(1).some(v=>String(v[0])===p.draftId)||!p.transferredSets.length)return false;
  return p.transferredSets.every(t=>{
    const rows=sheets.children.values.slice(1).map((v,i)=>({v:v,i:i+1})).filter(x=>bridgeNormalizeCode_(x.v[1])===t.code);
    if(rows.length!==1||String(rows[0].v[0])!==t.destinationDraftId||sheets.children.formulas[rows[0].i].some(Boolean))return false;
    const v=rows[0].v;
    return bridgeNormalizeJan_(v[3])===t.jan&&['unitPrice','jodai','shiire','unit'].every((k,j)=>bridgeArchiveCell_(v[j+4])===t[k]);
  });
}
function bridge12680Audit_() {
  const startedAt=Date.now(),sheets=bridgeReadSheets_(),baselineHash=bridgeHash_(sheets),master=bridgeReadMaster_();
  const paths=['/products','/product_sets','/categories','/product_features','/view_groups'],reads={};
  paths.forEach(p=>{reads[p]=bridgeAuditCatalog_(p);});
  const products=reads['/products'].rows,sets=reads['/product_sets'].rows,scope=bridgeReadScope_(),fixed=bridgeFixedScope_();
  const productIds=new Set(products.map(p=>String(p.id)));
  if(products.some(p=>typeof p.name!=='string'||!['表示','非表示'].includes(p.flag)||![p.product_no,p.main_no,p.jan_code].every(bridgeScalarKey_))||
     sets.some(s=>!productIds.has(String(s.product_id))||typeof s.name!=='string'||!['表示','非表示'].includes(s.set_flag)||
       !Object.prototype.hasOwnProperty.call(s,'product_no')||!Object.prototype.hasOwnProperty.call(s,'jan_code')||![s.product_no,s.jan_code].every(bridgeScalarKey_)))bridgeFail_('CATALOG_COVERAGE_INVALID');
  const identity=(ps,ss)=>({products:ps.map(p=>[p.id,p.product_no,p.main_no,p.jan_code,p.name,p.flag]),sets:ss.map(s=>[s.id,s.product_id,s.product_no,s.jan_code,s.name,s.set_flag])});
  // 画像等の別更新と区別し、コード/JAN/名称/表示/所属/全IDの安定を再取得で検証する。
  const secondProducts=bridgeAuditCatalog_('/products'),secondSets=bridgeAuditCatalog_('/product_sets');
  if(bridgeHash_(identity(products,sets))!==bridgeHash_(identity(secondProducts.rows,secondSets.rows)))bridgeFail_('CATALOG_CHANGED');
  if(baselineHash!==bridgeHash_(bridgeReadSheets_()))bridgeFail_('CONCURRENT_CHANGE');
  const targetCode=scope.code,targetJan=fixed.jan,targetNames=new Set([master.projection.sourceName,fixed.productName].map(bridgeNormalizeName_));
  const matches={code:[],jan:[],name:[]};
  const match=(kind,id,code,jan,name,hidden)=>{const r={kind:kind,id:String(id),hidden:hidden};if(bridgeNormalizeCode_(code)===targetCode)matches.code.push(r);
    if(bridgeNormalizeJan_(jan)===targetJan)matches.jan.push(r);if(targetNames.has(bridgeNormalizeName_(name)))matches.name.push(r);};
  products.forEach(p=>{match('product',p.id,p.product_no,p.jan_code,p.name,p.flag==='非表示');if(bridgeNormalizeCode_(p.main_no)===targetCode&&bridgeNormalizeCode_(p.product_no)!==targetCode)matches.code.push({kind:'product',id:String(p.id),hidden:p.flag==='非表示'});});
  sets.forEach(s=>match('productSet',s.id,s.product_no,s.jan_code,s.name,s.set_flag==='非表示'));
  const parents=new Map(),children=new Map(),orphans=[];let parentCount=0,setCount=0,verifiedArchives=0;
  sheets.parents.values.slice(1).forEach((r,i)=>{if(r.every(v=>v===''))return;parentCount++;const id=String(r[0]||'');if(!id||parents.has(id))orphans.push({reason:'INVALID_PARENT_ID',row:i+2});parents.set(id,r);match('draft',id,'','',r[4],false);});
  sheets.children.values.slice(1).forEach((r,i)=>{if(r.every(v=>v===''))return;setCount++;const id=String(r[0]||'');if(!id||!parents.has(id))orphans.push({reason:'MISSING_PARENT',row:i+2});children.set(id,(children.get(id)||0)+1);match('draftSet',id,r[1],r[3],r[2],false);});
  parents.forEach((r,id)=>{if(!children.has(id)){if(bridgeVerifiedArchive_(r,sheets))verifiedArchives++;else orphans.push({reason:'UNVERIFIED_PARENT_WITHOUT_SETS'});}});
  const typeSheet=getDataSpreadsheet_().getSheetByName(SHEET_FEATURES);if(!typeSheet)bridgeFail_('FEATURE_TYPES_MISSING');
  const types={};apiReadFull_(typeSheet).slice(1).forEach(r=>{types[String(r[0])]=String(r[1]);});
  const featureIds=[36,35],referenceCodes=['12028','12029','12395'];
  const references=referenceCodes.map(code=>{const found=sets.filter(s=>bridgeNormalizeCode_(s.product_no)===code);return {code:code,sets:found.map(s=>{
    const p=products.find(p=>String(p.id)===String(s.product_id));return {productId:p.id,productName:p.name,categoryId:p.category_id,featureIds:[p.feature_id1,p.feature_id2,p.feature_id3],
      productViewGroupFilter:p.view_group_filter,setViewGroupFilter:s.view_group_filter,taxTypeId:s.tax_type_id,jodaiType:s.jodai_type,productFlag:p.flag,setFlag:s.set_flag};})};});
  const hiddenProducts=products.filter(p=>p.flag==='非表示').length,hiddenSets=sets.filter(s=>s.set_flag==='非表示').length;
  const audit={targetCode:targetCode,targetJan:targetJan,complete:true,includesHidden:true,startedAt:startedAt,completedAt:Date.now(),catalogEvidence:paths.map(p=>reads[p].evidence),
    secondPassEvidence:[secondProducts.evidence,secondSets.evidence],catalogIdentityStable:true,hiddenProducts:hiddenProducts,hiddenSets:hiddenSets,matches:matches,
    parentRows:parentCount,setRows:setCount,verifiedArchivedParents:verifiedArchives,unverifiedOrphans:orphans.length,baselineHash:baselineHash,masterProjection:master.projection,
    category:reads['/categories'].rows.filter(c=>Number(c.id)===35).map(c=>({id:c.id,name:c.name})),
    features:reads['/product_features'].rows.filter(f=>featureIds.includes(Number(f.id))).map(f=>({id:f.id,name:f.name,type:types[String(f.id)]||null})),
    viewGroups:reads['/view_groups'].rows.filter(g=>[1,2,10].includes(Number(g.id))).map(g=>({id:g.id,name:g.name})),references:references,notification:{verified:true,enabled:false},writes:0};
  const m=master.projection;
  audit.spreadsheetTimeZone = getDataSpreadsheet_().getSpreadsheetTimeZone();
  // 秘密・台帳本文・他商品のデータは返さず、OFF/試行有無と固定マスター照合だけを返す。
  const writeSetting = PropertiesService.getScriptProperties().getProperty('BMALL_BRIDGE_WRITE_ENABLED');
  audit.releaseEvidence = {
    gasVersion: VERSION,
    writeSetting: writeSetting === null ? 'unset' : ['true', 'false'].includes(writeSetting) ? writeSetting : 'other',
    attempted: bridgeReadJournal_() !== null,
    approvedMasterMatches: bridgeHash_(master.projection) === bridgeReleaseGate_('masterSha256', BMALL_BRIDGE_APPROVED_MASTER_SHA256_),
    hiddenCoverageVerified: bridgeReleaseGate_('hiddenCoverageVerified', BMALL_BRIDGE_HIDDEN_COVERAGE_VERIFIED_) === true,
    exclusiveCoordinationAgreed: bridgeReleaseGate_('exclusiveWindowVerified', BMALL_BRIDGE_EXCLUSIVE_WINDOW_VERIFIED_) === true
  };
  return {ok:true,total:1,candidates:[{code:m.code,name:m.sourceName,supplierCd:m.supplierCd,supplierName:m.supplierName,jan:m.jan,price:m.unitPrice,kouri:m.jodai,shiire:m.shiire,unit:m.unit,lastSaleDate:m.lastSaleDate}],audit:audit};
}
