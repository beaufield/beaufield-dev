'use strict';
// 練習モード。説明会や予行で、実際の商品を読みながら操作を試すための画面。
//  ・index.html の rpc() が、すべてのDB呼び出しをここへ渡す。数量・担当・提出はこの端末の中だけで処理する
//  ・端末内の保存場所（IndexedDB）・端末番号・設定・タブの排他も本番と別の名前を使う
//  ・通信するのは、ログインの確認・商品とマスター在庫の一覧・手順書の読み出しだけ
const Practice = (() => {
  const CATALOG = 'practice:catalog', SHELF = '練習';
  const reply = (extra = {}) => ({ success: true, ...extra });
  const fail = error => ({ success: false, error });
  // 現物がなくても手順を試せるように、説明用の商品を1棚分だけ加える。
  // [商品コード, JAN, 商品名, かな, 単位, 段]
  const SAMPLES = [
    ['練習-1', '2999999000017', '練習用 シャンプー 500ml（8本と入力）', 'れんしゅうようしゃんぷー', '本', '001'],
    ['練習-2', '2999999000024', '練習用 トリートメント 500g（好きな数を入力）', 'れんしゅうようとりーとめんと', '本', '001'],
    ['練習-3', '', '練習用 コーム（バーコードなし・3個と入力）', 'れんしゅうようこーむ', '個', '002'],
    ['練習-4', '2999999000048', '練習用 カラー剤（現物なし・0と入力）', 'れんしゅうようからー', '本', '002'],
  ];
  // 棚の一覧には出ず、検索かバーコードで見つける廃番・在庫管理しない商品。
  const FOUND = ['練習-5', '2999999000055', '練習用 旧シャンプー（廃番・検索して2本と入力）', 'れんしゅうようきゅうしゃんぷー', '本'];
  const sampleCodes = new Set([...SAMPLES, FOUND].map(row => row[0]));
  let me = null, catalog = null, db = null, liveSession = null;
  const dbKey = () => 'practice:server:' + me.userId;

  async function identify() {
    const cached = await kvGet('practice:me').catch(() => null);
    const reuse = cached?.userId === S.bf.user_id;
    // 一度開いた端末では、圏外でも待たずに練習を続けられる。
    if (reuse && navigator.onLine === false) { me = cached; return false; }
    let r;
    try { r = await remoteRpc('st_whoami', {}); }
    catch (e) {
      if (!(e instanceof NetError) || !reuse) throw e;
      me = cached; return false;
    }
    if (!r.success) throw new AuthError(r.error);
    liveSession = r.active; bar();
    me = { userId: r.userId, name: r.name };
    await kvPut('practice:me', me);
    return true;
  }
  async function loadCatalog(online) {
    const cached = await kvGet(CATALOG).catch(() => null);
    // 同じ端末を別の人が使っても在庫の写しを引き継がない。旧版の一覧は数量なしで練習を続ける。
    const useSaved = () => {
      if (!cached || (cached.userId && cached.userId !== me.userId)) return false;
      if (!cached.userId) for (const row of cached.items) row[9] = row[11] = null;
      catalog = { ...cached, fromCache: true };
      return true;
    };
    if (!online && useSaved()) return;
    let r;
    try { r = await remoteRpc('st_practice_catalog', { includeBook: true }, { timeout: 30000 }); }
    catch (e) { if (e instanceof NetError && useSaved()) return; throw e; }
    if (!r.success) {
      if (r.error === 'SESSION_INVALID' || r.error === 'FORBIDDEN') throw new AuthError(r.error);
      throw new Error('PRACTICE_NOT_READY');
    }
    catalog = { userId: me.userId, fetchedAt: new Date().toISOString(), items: r.items, shelves: r.shelves };
    await kvPut(CATALOG, catalog);
  }
  function bookNotice() {
    if (!catalog || catalog.fromCache) {
      const when = C.fmtJst(catalog?.fetchedAt);
      return (when ? `前回（${when}）に取得した在庫数です。` : '在庫数は未取得です。') +
        '電波のある場所で練習を開き直すと更新できます。';
    }
    return '実際の商品を選ぶと、数量入力でマスター在庫が見られます。「練習棚」の見本には表示されません。';
  }
  const fresh = () => ({ sessionId: C.uuid(), createdAt: new Date().toISOString(), seq: 0, entries: {}, assignments: {}, epochs: {}, done: {}, submittedOnce: false });
  const save = () => kvPut(dbKey(), db);
  async function start() {
    if (db) return;
    await loadCatalog(await identify());
    db = await kvGet(dbKey()) || fresh();
    await save();
  }

  const rowsOf = () => SAMPLES.map(([code, jan, name, kana, unit, tier]) =>
    [code, jan, C.janKey(jan), name, kana, unit, SHELF, tier, false, null, true, null, 'normal'])
    .concat([[FOUND[0], FOUND[1], C.janKey(FOUND[1]), FOUND[2], FOUND[3], FOUND[4], '', '', true, null, false, null, 'catalog']], catalog.items);
  let index = null;
  const items = () => (index ??= C.buildItems(rowsOf()));
  const shelfRows = () => [[SHELF, true, 0, 'open', null, null, SAMPLES.length], ...catalog.shelves]
    .map(s => [s[0], s[1], s[2], db.done[s[0]] ? 'done' : 'open', db.done[s[0]] || null, me.userId, s[6]]);
  const stockDone = () => C.zones(2).every(z => db.assignments[z]?.submitted);
  const session = () => ({ sessionId: db.sessionId, name: '練習', status: 'counting', baseIngestedAt: null, stockZones: 2, requireHome: true,
    stockCheckedAt: stockDone() ? db.createdAt : null, createdAt: db.createdAt });
  const employee = () => ({ assignments: Object.entries(db.assignments).map(([place, a]) => ({ place, userId: me.userId, name: me.name, ...a })),
    reviews: [], conflicts: [], recounts: [], users: [], sync: [], jans: db.jans || [] });
  const view = () => C.computeView(new Map(Object.entries(db.entries)), []);
  const toRow = e => [e.id, e.seq, e.kind, e.code, e.janRaw, e.place, e.mode, e.qty, e.inputMethod, e.userId, e.clientAt, e.voided,
    e.voidReason, e.voidedBy, e.stateSeq, e.memo, e.tier, e.clientAt];
  const reopen = place => { if (db.assignments[place]) db.assignments[place].submitted = false; delete db.done[place]; };
  const touch = (e, change) => Object.assign(e, change, { stateSeq: ++db.seq });
  const owned = (p, place) => { const a = db.assignments[place]; return a && a.deviceId === p.deviceId && String(a.epoch) === String(p.assignmentEpoch) ? a : null; };

  function put(p) {
    const results = p.entries.map(x => {
      const no = error => ({ entryId: x.entryId, status: 'rejected', error });
      if (db.entries[x.entryId]) return { entryId: x.entryId, status: 'dup' };
      const a = owned(x, x.place);
      if (!a) return no('PLACE_NOT_OWNED');
      if (a.submitted) return no('PLACE_SUBMITTED');
      const ids = C.groupIds(view(), x.code, x.place, x.tier, x.janRaw, x.memo);
      if (JSON.stringify(ids) !== JSON.stringify(x.expectedIds)) return no('COUNT_CHANGED');
      if (x.code && !items().byCode.has(x.code)) return no('ITEM_UNKNOWN');
      if (x.mode === 'replace') for (const id of ids) touch(db.entries[id], { voided: true, voidReason: 'replaced', voidedBy: x.entryId });
      const { entryId, expectedIds, ...rest } = x;
      const seq = ++db.seq;
      db.entries[entryId] = { ...rest, id: entryId, userId: me.userId, seq, stateSeq: seq, voided: false, voidReason: null, voidedBy: null };
      reopen(x.place);
      return { entryId, status: 'ok' };
    });
    return reply({ results });
  }
  const restore = id => { for (const v of Object.values(db.entries)) if (v.voided && v.voidReason === 'replaced' && v.voidedBy === id) touch(v, { voided: false, voidReason: null, voidedBy: null }); };
  function cancel(p) {
    const e = db.entries[p.entryId];
    if (!e) return fail('NOT_FOUND');
    if (e.voided) return reply();
    const a = owned(p, e.place);
    if (!a || a.submitted) return fail('PLACE_NOT_OWNED');
    if (Object.values(db.entries).some(x => !x.voided && x.code === e.code && x.place === e.place && x.tier === e.tier && x.seq > e.seq)) return fail('COUNT_CHANGED');
    touch(e, { voided: true, voidReason: 'undo', voidedBy: null });
    if (e.mode === 'replace') restore(e.id);
    reopen(e.place);
    return reply();
  }
  function correct(p) {
    const e = db.entries[p.entryId];
    if (!e) return fail('NOT_OWNER');
    if (db.entries[p.correctionId]) return reply();
    if (e.voided) return fail('COUNT_CHANGED');
    if (!owned(p, e.place)) return fail('PLACE_NOT_OWNED');
    const memo = p.productMemo ?? (e.memo || '').split('\n').filter(x => x && x !== DISCONTINUE_REQUEST).concat(p.requestDiscontinue ? DISCONTINUE_REQUEST : []).join('\n');
    db.entries[p.correctionId] = { ...e, id: p.correctionId, qty: p.qty, memo, stateSeq: ++db.seq };
    touch(e, { voided: true, voidReason: 'undo', voidedBy: p.correctionId });
    for (const v of Object.values(db.entries)) if (v.voided && v.voidReason === 'replaced' && v.voidedBy === e.id) touch(v, { voidedBy: p.correctionId });
    reopen(e.place);
    return reply();
  }
  // JANの登録も端末の中だけ。本番の登録とは混ざらない。
  function janRegister(p) {
    const item = items().byCode.get(p.code), key = C.janKey(p.jan), jans = db.jans ??= [];
    if (!item) return fail('ITEM_UNKNOWN');
    if (!C.eanCheckOk(p.jan)) return fail('JAN_INVALID');
    if (item.jan.trim()) return fail('JAN_EXISTS');
    const other = items().byJan.get(key)?.[0] || items().byCode.get(jans.find(j => j[0] !== p.code && C.janKey(j[1]) === key)?.[0]);
    if (other) return { ...fail('JAN_TAKEN'), owner: { code: other.code, name: other.name } };
    db.jans = [...jans.filter(j => j[0] !== p.code), [p.code, C.digits(p.jan), p.id, me.userId, me.name]];
    return reply({ jans: db.jans });
  }
  function work(p) {
    if (p.action === 'janRegister') return janRegister(p);
    if (p.action === 'janCancel') { db.jans = (db.jans || []).filter(j => j[2] !== p.id); return reply({ jans: db.jans }); }
    if (p.action === 'correctEntry') return correct(p);
    const place = p.place, a = db.assignments[place];
    if (p.action === 'claim' || p.action === 'resumeOwn') {
      if (!C.isStock(place) && !shelfRows().some(s => s[0] === place)) return fail('PLACE_INVALID');
      if (!a || a.submitted || a.deviceId !== p.deviceId) db.epochs[place] = (db.epochs[place] || 0) + 1;
      db.assignments[place] = { deviceId: p.deviceId, epoch: db.epochs[place], submitted: false };
      reopen(place);
    } else if (p.action === 'release') {
      if (!owned(p, place) || a.submitted) return fail('PLACE_NOT_OWNED');
      delete db.assignments[place];
    } else if (p.action === 'submit') {
      if (!owned(p, place)) return fail('PLACE_NOT_OWNED');
      const now = view();
      if (!C.isStock(place) && items().list.some(i => i.inScope && i.shelf === place && !C.checked(i, now, true))) return fail('NOT_COMPLETE');
      a.submitted = true; db.submittedOnce = true;
      if (!C.isStock(place)) db.done[place] = new Date().toISOString();
    } else return fail('PRACTICE_ONLY');
    return reply({ employee: employee() });
  }

  // 1つずつ順に処理し、書き込みは端末に保存してから応答する。保存できなければ元に戻す。
  let queue = Promise.resolve();
  const WRITES = { st_put_entries: put, st_void_entry: cancel, st_employee: work };
  async function answer(name, p) {
    await start();
    if (name === 'st_whoami') return reply({ userId: me.userId, name: me.name, role: 'user', employeeVersion: 1, optionalTier: true, teamReady: false, active: session(), productInfo: null });
    if (name === 'st_get_items') return reply({ items: rowsOf(), shelves: shelfRows(), session: session() });
    if (name === 'st_get_state') return reply({ entries: Object.values(db.entries).filter(e => e.stateSeq > (p.sinceSeq || 0)).map(toRow), seq: db.seq,
      users: { [me.userId]: me.name }, employee: employee(), session: session(), shelves: shelfRows(), itemVersion: 0 });
    if (name === 'st_put_metrics') return reply();  // 練習の計測は残さない
    if (!WRITES[name]) return fail('PRACTICE_ONLY');
    const before = structuredClone(db);
    try {
      const r = WRITES[name](p);
      await save();
      return r;
    } catch (e) { db = before; throw e; }
  }
  const call = (name, p) => { const r = queue.then(() => answer(name, structuredClone(p))); queue = r.catch(() => {}); return r; };

  async function reset() {
    // 商品と在庫の一覧を残し、圏外でもすぐにやり直せるようにする。
    await new Promise((resolve, reject) => {
      const t = IDB.db.transaction(['kv', 'outbox', 'rejected'], 'readwrite');
      const kv = t.objectStore('kv'), keys = kv.getAllKeys();
      keys.onsuccess = () => keys.result.filter(k => k !== CATALOG && k !== 'practice:me').forEach(k => kv.delete(k));
      t.objectStore('outbox').clear(); t.objectStore('rejected').clear();
      t.oncomplete = resolve; t.onerror = t.onabort = () => reject(t.error);
    });
  }
  // 練習している間に本番が始まったら知らせる。
  async function watchLive() {
    if (document.visibilityState !== 'visible') return;
    const r = await remoteRpc('st_whoami', {}).catch(() => null);
    if (r?.success) { liveSession = r.active; bar(); }
  }
  function bar() {
    const box = $('practiceBar');
    box.className = liveSession ? 'live' : '';
    box.innerHTML = `<span>${liveSession ? '本番の棚卸しが実施中です。いま開いているのは練習で、入力しても本番に入りません。' : '練習中です。入力した数は本番の棚卸しに入りません。'}</span><button type="button" data-act="practiceEnd">${liveSession ? '本番の画面へ' : '練習を終える'}</button>`;
  }
  function steps() {
    const all = Object.values(db.entries);
    const readable = e => C.eanCheckOk(items().byCode.get(e.code)?.jan);
    return [
      ['「練習棚」を開いて、担当になる', Object.keys(db.epochs).length > 0],
      ['一覧から商品を押して、数量を保存する', all.some(e => e.kind === 'item' && e.qty > 0 && e.inputMethod === 'list')],
      ['手元の商品のバーコードを読んで、数量を保存する', all.some(e => ['scan', 'manual_jan'].includes(e.inputMethod))],
      ['バーコードのない商品を、一覧か検索から入力する', all.some(e => e.kind === 'item' && !readable(e))],
      ['現物がない商品に「0」を入力する', all.some(e => e.kind === 'item' && e.qty === 0)],
      ['「旧シャンプー」を検索して、廃番の商品の数とメモを残す', all.some(e => e.kind === 'item' && e.qty > 0 && e.memo && items().byCode.get(e.code)?.review === 'catalog')],
      ['「自分の記録」で、入力した数を修正する', all.some(e => e.voidReason === 'undo' && e.voidedBy)],
      ['「練習棚」を提出する', db.submittedOnce],
    ];
  }
  return { call, reset, watchLive, bar, steps, bookNotice,
    isSample: code => sampleCodes.has(code),
    bookLabel: () => catalog && !catalog.fromCache ? 'マスター在庫（練習開始時）' : 'マスター在庫（前回取得時）' };
})();
const practiceRpc = Practice.call;

ACT.practiceStart = async () => {
  if (myOps().length) return toast('未送信の記録があります。送信が終わってから開いてください。', 'error');
  if (S.session && !(await confirmYes('練習モードを開きますか？', '本番の棚卸しが実施中です。練習モードで入力した数は、本番に入りません。', '練習モードを開く'))) return;
  location.href = location.pathname + '?practice=1';
};
ACT.practiceEnd = () => location.replace(location.pathname);
ACT.practiceReset = async () => {
  if (!(await confirmYes('最初からやり直しますか？', 'この端末の練習の入力をすべて消します。本番の記録には影響しません。', '消してやり直す', 'danger'))) return;
  try { await Practice.reset(); } catch { return toast('消せませんでした。もう一度押してください。', 'error'); }
  S.ops = [];
  location.reload();
};
if (PRACTICE) {
  Practice.bar();
  document.title = '【練習】棚卸し';
  SCREENS.home = () => {
    setChrome('棚卸しの練習');
    $('main').innerHTML = `<button class="btn pri" data-act="goPlaces">数える</button>
      <button class="btn sec" data-act="goMylog">自分の記録</button>
      <div class="card">${bookToggleHtml()}<p class="muted">${esc(Practice.bookNotice())}</p></div>
      <div class="card"><h2>試してみること</h2>${Practice.steps().map(([text, done]) => `<div class="row"><div class="main">${done ? '✅' : '⬜'} ${esc(text)}</div></div>`).join('')}
        <p class="muted">「練習棚」は説明用の4品で、廃番の「旧シャンプー」だけは検索で見つけます。ほかの棚には実際の商品が並びます。入力はこのスマホの中だけに残るので、全員が同じ棚で同時に練習できます。</p></div>
      <button class="btn sec" data-act="openHelp">使い方の手順書</button>
      <button class="btn danger" data-act="practiceReset">最初からやり直す</button>
      <button class="btn sec" data-act="practiceEnd">練習を終える</button>`;
    bindBookToggle();
  };
  setInterval(Practice.watchLive, 60000);
}
