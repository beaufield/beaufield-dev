'use strict';
// 問屋商品マスター 画面
// ・データは端末に保存しない（IndexedDB・localStorage を使わない）。ログインの通行証だけを sessionStorage に置く
// ・呼ぶのは public.ws_* の入口関数だけ。値はすべて文字として差し込む（esc）
// ・ログインは2通り（config.js の auth）
//   portal  … 社内ポータルのログイン（localStorage の bf_session）を使い、発注アプリのGASから
//             この画面専用の通行証（app=wholesale）を受け取る。役割はポータルの user_app_roles の wholesale 行
//   password … Supabase のメールとパスワード（手元の試験用サーバーと、取り込みの管理者用）
{
  const C = window.WS_CONFIG || {};
  const KEY = C.publishableKey || C.anonKey;
  const PORTAL = C.auth === 'portal';
  const PORTAL_URL = C.portalUrl || 'https://beaufield.github.io/beaufield-dev/';
  const $ = id => document.getElementById(id);
  const S = {token: null, refresh: null, me: null, tab: 'search', search: {q: '', scope: null, items: [], total: 0, offset: 0}};
  if (!PORTAL) try { S.token = sessionStorage.getItem('ws_token'); S.refresh = sessionStorage.getItem('ws_refresh'); } catch { S.token = null; }

  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
  const yen = v => v === null || v === undefined || v === '' ? '—' : '¥' + Number(v).toLocaleString('ja-JP');
  const num = v => v === null || v === undefined ? '—' : Number(v).toLocaleString('ja-JP');
  const SRC = {takeda: '武田', takigawa: '滝川', own: '自社'};
  const COL = {sales: '売上単価', dl: 'DL基本単価', salon: 'サロン基本単価', real_salon: '実売サロン単価',
    gallery_dl: 'ギャラリーDL単価', gallery_salon: 'ギャラリーサロン単価', list: '上代・定価'};
  const STATUS = {loading: '送信中', staged: '仮置き（確定待ち）', committed: '確定済み', discarded: '破棄', reverted: '取消済み'};
  const ERR = {FORBIDDEN: '権限がありません', DUPLICATE_FILE: '同じファイルはすでに取り込まれています', STAGED_EXISTS: '確定待ちの仮置きが残っています',
    BATCH_NOT_STAGED: 'この回は確定待ちではありません', NOT_LATEST: '取り消せるのは、その問屋で最後に確定した回だけです',
    ABNORMAL_DIFF: '件数が普段と大きく違うため止めました', PRICE_CHANGED: '見ている間に価格が変わりました。一覧を読み直してください',
    BATCH_NOT_COMMITTED: 'この回は確定済みではありません', ITEM_NOT_FOUND: 'その問屋の商品コードは見つかりません',
    NOT_FOUND: '見つかりません', BAD_REQUEST: '入力が足りません'};

  // ログアウト済み（期限切れ・権限なし）のときは、ログイン画面の下に古いメッセージを残さない
  function showErr(el, e) { if (S.token && el) el.innerHTML = `<p class="msg">${esc(e.message)}</p>`; }
  function toast(t) { const el = $('toast'); el.textContent = t; el.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => { el.hidden = true; }, 3500); }

  function ask(text, opt = {}) {
    return new Promise(ok => {
      $('dialogText').textContent = text;
      $('dialogOk').textContent = opt.ok || '実行する';
      $('dialogOk').className = opt.danger ? 'warn' : 'primary';
      $('dialogCheckWrap').hidden = !opt.check;
      $('dialogCheck').checked = false;
      $('dialogCheckText').textContent = opt.check || '';
      $('dialogOk').disabled = !!opt.check;
      $('dialogCheck').onchange = () => { $('dialogOk').disabled = !$('dialogCheck').checked; };
      const close = v => { $('dialog').hidden = true; ok(v); };
      $('dialogOk').onclick = () => close(true);
      $('dialogCancel').onclick = () => close(false);
      $('dialog').hidden = false;
      $('dialogCancel').focus();
    });
  }

  async function api(name, p = {}, retried = false) {
    let res;
    try {
      res = await fetch(C.url + '/rest/v1/rpc/' + name, {method: 'POST',
        headers: {'Content-Type': 'application/json', apikey: KEY, Authorization: 'Bearer ' + S.token},
        body: JSON.stringify({p})});
    } catch { throw new Error('通信できませんでした。電波の状態を確かめてください'); }
    if (res.status === 401) {
      // 通行証の期限が切れたら、1回だけ取り直してやり直す（ポータル：GASから取り直し／パスワード：更新用の札）
      if (!retried && (PORTAL ? (S.token = await portalToken(true).catch(() => null)) : await refreshSession())) return api(name, p, true);
      logout(PORTAL ? 'ポータルのログインが切れました。ポータルでログインし直してから開いてください' : 'ログインの期限が切れました。もう一度ログインしてください');
      throw new Error('ログインが必要です');
    }
    const j = await res.json().catch(() => null);
    if (!res.ok) {
      const m = (j && j.message) || '';
      if (/statement timeout/.test(m)) throw new Error('時間切れで処理を中止しました（何も変わっていません）。取り込みの確定なら、手順書の「確定が時間切れになったとき」を見てください');
      throw new Error(m || ('エラー ' + res.status));
    }
    if (j && j.success === false && j.error === 'FORBIDDEN') { logout('この画面を使う権限がありません'); throw new Error(ERR.FORBIDDEN); }
    return j;
  }

  // ---------- ポータルのログイン ----------
  function portalSession() {
    try {
      const s = JSON.parse(localStorage.getItem('bf_session') || 'null');
      return s && s.token && !(s.expires && Date.now() > s.expires) ? s : null;
    } catch { return null; }
  }
  // 通行証は期限の10分前まで使い回す（別の人のものは使わない）。取れなければ null
  async function portalToken(force) {
    const s = portalSession();
    if (!s) return null;
    if (!force) {
      try {
        const t = JSON.parse(sessionStorage.getItem('ws_portal') || 'null');
        if (t && t.token && t.userId === s.user_id && t.exp * 1000 - Date.now() > 10 * 60 * 1000) return t.token;
      } catch { /* 取り直す */ }
    }
    let j;
    try {
      const res = await fetch(C.gasUrl, {method: 'POST', headers: {'Content-Type': 'application/x-www-form-urlencoded'},
        body: new URLSearchParams({action: 'issueDbToken', app: 'wholesale', session_token: s.token}).toString()});
      j = await res.json();
    } catch { throw new Error('ポータルの認証につながりませんでした。少し待ってから開き直してください'); }
    if (j && j.error === 'AUTH_UNAVAILABLE') throw new Error(j.message || '認証の確認に失敗しました。もう一度お試しください');
    if (!j || j.success !== true || !j.token) return null;
    try { sessionStorage.setItem('ws_portal', JSON.stringify({token: j.token, exp: j.exp, userId: j.userId || s.user_id})); } catch { /* 保存できなくても続ける */ }
    return j.token;
  }
  // 同じ端末で別の人がポータルにログインし直したら、前の人の画面を残さない
  if (PORTAL) {
    const owner = () => (portalSession() || {}).user_id || null;
    let seen = owner();
    const check = () => { const now = owner(); if (now !== seen) { seen = now; try { sessionStorage.removeItem('ws_portal'); } catch { /* なし */ } location.reload(); } };
    window.addEventListener('storage', e => { if (e.key === 'bf_session' || e.key === null) check(); });
    window.addEventListener('focus', check);
  }

  async function login(email, password) {
    const res = await fetch(C.url + '/auth/v1/token?grant_type=password', {method: 'POST',
      headers: {'Content-Type': 'application/json', apikey: KEY}, body: JSON.stringify({email, password})});
    const j = await res.json().catch(() => ({}));
    if (!res.ok || !j.access_token) throw new Error('メールアドレスかパスワードが違います');
    setSession(j);
  }
  function setSession(j) {
    S.token = j.access_token; S.refresh = j.refresh_token || null;
    try { sessionStorage.setItem('ws_token', S.token); if (S.refresh) sessionStorage.setItem('ws_refresh', S.refresh); }
    catch { /* 保存できなくても続ける */ }
  }
  // 同時に何本も期限切れになっても、取り直しは1回にまとめる（更新用の札は1回しか使えない）
  let refreshing = null;
  function refreshSession() {
    if (!S.refresh) return Promise.resolve(false);
    if (!refreshing) {
      const rt = S.refresh;
      refreshing = (async () => {
        try {
          const res = await fetch(C.url + '/auth/v1/token?grant_type=refresh_token', {method: 'POST',
            headers: {'Content-Type': 'application/json', apikey: KEY}, body: JSON.stringify({refresh_token: rt})});
          const j = await res.json().catch(() => ({}));
          if (!res.ok || !j.access_token) return false;
          setSession(j); return true;
        } catch { return false; } finally { setTimeout(() => { refreshing = null; }, 0); }
      })();
    }
    return refreshing;
  }

  function logout(msg) {
    // 次にログインする人へ前の人の画面・検索結果を持ち越さない
    if (S.token && !msg && !PORTAL) {   // 自分でログアウトしたときは、サーバー側でも通行証を無効にする（失敗しても画面は閉じる）
      fetch(C.url + '/auth/v1/logout', {method: 'POST', headers: {apikey: KEY, Authorization: 'Bearer ' + S.token}}).catch(() => {});
    }
    S.token = null; S.refresh = null; S.me = null; S.tab = 'search';
    S.search = {q: '', scope: null, items: [], total: 0, offset: 0};
    try { sessionStorage.removeItem('ws_token'); sessionStorage.removeItem('ws_refresh'); sessionStorage.removeItem('ws_portal'); } catch { /* なし */ }
    $('view').innerHTML = ''; $('tabs').hidden = true; $('who').innerHTML = '';
    showLogin(msg || '');
  }
  function showLogin(msg) {
    $('login').hidden = false;
    $('loginForm').hidden = PORTAL;
    $('portalBox').hidden = !PORTAL;
    $('portalLink').href = PORTAL_URL;
    (PORTAL ? $('portalMsg') : $('loginMsg')).textContent = msg;
  }

  // ---------- 画面の骨組み ----------
  const TABS = [['search', '検索'], ['import', '取り込み'], ['fix', '価格修正候補'], ['switch', '仕入先変更候補'], ['jan', 'JAN候補']];
  function renderTabs() {
    const nav = $('tabs');
    if (S.me.role !== 'admin') { nav.hidden = true; return; }
    nav.hidden = false;
    nav.innerHTML = TABS.map(([k, t]) => `<button role="tab" data-tab="${k}" aria-selected="${S.tab === k}">${t}</button>`).join('');
    nav.onclick = e => { const b = e.target.closest('button[data-tab]'); if (b) { S.tab = b.dataset.tab; renderTabs(); show(); } };
  }
  function show() {
    const v = $('view');
    if (S.me.role !== 'admin') S.tab = 'search';
    ({search: viewSearch, import: viewImport, fix: viewFix, switch: viewSwitch, jan: viewJan}[S.tab] || viewSearch)(v);
  }

  async function start() {
    $('env').textContent = C.env || '';
    $('env').hidden = !C.env;
    if (!C.url || !KEY || (PORTAL && !C.gasUrl)) { showLogin('接続先が設定されていません（config.js）'); return; }
    if (PORTAL) {
      if (!portalSession()) { showLogin('ポータルでログインしてから、もう一度開いてください'); return; }
      $('login').hidden = true;
      $('view').innerHTML = '<p class="note">確認しています…</p>';
      try { S.token = await portalToken(false); }
      catch (e) { $('view').innerHTML = ''; showLogin(e.message); return; }
      if (!S.token) { $('view').innerHTML = ''; showLogin('この画面を使う権限がありません。必要なら管理者に頼んでください'); return; }
    }
    if (!S.token) { showLogin(''); return; }
    try { S.me = await api('ws_me'); } catch (e) { if (S.token) { $('view').innerHTML = ''; showLogin(e.message); } return; }
    $('login').hidden = true;
    $('who').innerHTML = `<span>${esc(S.me.name)}（${S.me.role === 'admin' ? '管理者' : '営業'}）</span>` +
      (PORTAL ? `<a class="btn" href="${esc(PORTAL_URL)}">ポータルへ</a>` : '<button id="logout">ログアウト</button>');
    if (!PORTAL) $('logout').onclick = () => logout();
    renderTabs(); show();
  }

  $('loginForm').onsubmit = async e => {
    e.preventDefault();
    $('loginMsg').textContent = '';
    try { await login($('email').value.trim(), $('password').value); $('password').value = ''; await start(); }
    catch (err) { $('loginMsg').textContent = err.message; }
  };

  // ---------- 検索 ----------
  function viewSearch(v) {
    const admin = S.me.role === 'admin';
    const sc = S.search.scope || (admin ? 'all' : 'own');
    const scopes = admin ? [['all', 'すべて'], ['own', '自社で扱う商品'], ['both', '2社とも扱い']] : [['own', '自社で扱う商品']];
    v.innerHTML = `
      <div class="bar"><input id="q" type="search" placeholder="商品名・カナ・JAN・自社コード・問屋の商品コード" enterkeyhint="search" value="${esc(S.search.q)}" aria-label="検索"></div>
      <div class="chips">${scopes.map(([k, t]) => `<button class="chip" data-scope="${k}" aria-pressed="${sc === k}">${t}</button>`).join('')}</div>
      ${admin ? `<p class="note">比べる価格：武田＝${esc(COL[S.me.priceColumn?.takeda] || '')}・滝川＝${esc(COL[S.me.priceColumn?.takigawa] || '')}${S.me.priceColumn?.provisional ? '（暫定）' : ''}</p>` : ''}
      <div id="res"></div>`;
    const q = $('q');
    let t;
    q.oninput = () => { clearTimeout(t); t = setTimeout(() => run(true), 300); };
    q.onkeydown = e => { if (e.key === 'Enter') { clearTimeout(t); run(true); } };
    v.querySelector('.chips').onclick = e => {
      const b = e.target.closest('[data-scope]'); if (!b) return;
      S.search.scope = b.dataset.scope; viewSearch(v); if (S.search.q) run(true);
    };
    if (S.search.items.length) drawResults(); else if (!S.search.q) $('res').innerHTML = '<p class="empty">探したい商品の名前やJANを入れてください</p>';
    if (!matchMedia('(max-width:640px)').matches) q.focus();
    async function run(reset) {
      S.search.q = q.value;
      if (!S.search.q.trim()) { S.search.items = []; $('res').innerHTML = ''; return; }
      if (reset) { S.search.offset = 0; S.search.items = []; }
      const want = S.search.q;
      $('res').insertAdjacentHTML('beforeend', '<p class="loading" id="ld">検索中…</p>');
      try {
        const r = await api(admin ? 'ws_admin_search' : 'ws_sales_search', {q: want, scope: S.search.scope || sc, limit: 30, offset: S.search.offset});
        if (want !== q.value) return;
        S.search.items = S.search.items.concat(r.items); S.search.total = r.total;
        drawResults();
      } catch (e) { showErr($('res'), e); }
    }
    function drawResults() {
      const it = S.search.items;
      $('res').innerHTML = `<p class="count">${num(S.search.total)} 件${S.search.total > it.length ? `（${it.length} 件を表示）` : ''}</p>
        <div class="cards">${it.map(admin ? cardAdmin : cardSales).join('') || '<p class="empty">見つかりませんでした</p>'}</div>
        ${S.search.total > it.length ? '<button class="more" id="more">もっと見る</button>' : ''}`;
      const m = $('more'); if (m) m.onclick = () => { S.search.offset = it.length; m.remove(); run(false); };
      if (S.search.openLinks) { const c = S.search.openLinks; S.search.openLinks = null; openLinks(c); }
    }
    // ---- 紐付けの見直し（管理者）：同じJANの問屋商品から選ぶ・自動の紐付けを外す・問屋の商品コードで紐付ける ----
    if (admin) $('res').onclick = e => { const b = e.target.closest('[data-links]'); if (b) openLinks(b.dataset.links, true); };
    async function openLinks(ownCode, toggle) {
      const box = $('res').querySelector(`.links[data-own="${CSS.escape(ownCode)}"]`);
      if (!box) return;
      if (toggle && !box.hidden) { box.hidden = true; return; }
      box.hidden = false; box.innerHTML = '<p class="loading">読み込み中…</p>';
      let r;
      try { r = await api('ws_admin_link_candidates', {ownCode}); if (!r.success) throw new Error(ERR[r.error] || r.error); }
      catch (er) { box.innerHTML = `<p class="msg">${esc(er.message)}</p>`; return; }
      const tag = x => [x.linked ? '<span class="tag t-own">紐付け中</span>' : '', x.sameJan ? '<span class="tag t-no">同じJAN</span>' : '',
        x.decision === 'confirmed' ? '<span class="tag t-warn">人が確定</span>' : '', x.decision === 'excluded' ? '<span class="tag t-no">除外</span>' : ''].join(' ');
      const btn = x => x.decision ? `<button class="small" data-ld="clear" data-src="${x.source}" data-code="${esc(x.code)}">決定を戻す</button>`
        : x.linked ? `<button class="small" data-ld="excluded" data-src="${x.source}" data-code="${esc(x.code)}">外す</button>`
        : `<button class="small primary" data-ld="confirmed" data-src="${x.source}" data-code="${esc(x.code)}">これに紐付ける</button>`;
      box.innerHTML = `<p class="note">自社のJAN ${esc(r.jan || 'なし')}。紐付けは問屋ごとに1つです。決めた内容は取り込みをしても残ります。</p>
        <div class="scroll"><table><tr><th>問屋</th><th>商品コード</th><th>品名</th><th class="n">価格</th><th>状態</th><th></th></tr>
        ${r.items.map(x => `<tr><td>${SRC[x.source]}</td><td>${esc(x.code)}</td><td>${esc(title(x))}${x.status ? ' <span class="meta">' + esc(x.status) + '</span>' : ''}</td>
          <td class="n">${yen(x.price)}</td><td>${tag(x)}</td><td>${btn(x)}</td></tr>`).join('')
          || '<tr><td colspan="6" class="empty">同じJANの問屋商品はありません</td></tr>'}</table></div>
        <form class="bar link-form"><select name="src" aria-label="問屋"><option value="takeda">武田</option><option value="takigawa">滝川</option></select>
          <input name="code" class="text" placeholder="問屋の商品コード" aria-label="問屋の商品コード" required>
          <button type="submit" class="small">コードで紐付ける</button></form>`;
      const decide = async (source, itemCode, state) => {
        try { const x = await api('ws_admin_link_decide', {ownCode, source, itemCode, state}); if (!x.success) throw new Error(ERR[x.error] || x.error);
          toast(state === 'confirmed' ? '紐付けました' : state === 'excluded' ? '紐付けを外しました' : '決定を戻しました'); }
        catch (er) { toast(er.message); return; }
        S.search.openLinks = ownCode; run(true);
      };
      box.querySelectorAll('[data-ld]').forEach(b => b.onclick = () => { b.disabled = true; decide(b.dataset.src, b.dataset.code, b.dataset.ld); });
      box.querySelector('form').onsubmit = ev => { ev.preventDefault(); const f = ev.target;
        decide(f.src.value, f.code.value.trim(), 'confirmed'); };
    }
  }
  // 商品名にすでに規格が入っているときは、規格を重ねて出さない
  const title = i => { const n = i.name || '', sp = (i.spec || '').trim(); return sp && !n.includes(sp) ? n + ' ' + sp : n; };
  const handledTag = i => i.handled ? '<span class="tag t-own">自社で扱い</span>' : (i.ownCode ? '<span class="tag t-no">自社は廃番</span>' : '<span class="tag t-no">自社では未扱い</span>');
  function cardSales(i) {
    return `<div class="card"><div class="name">${esc(title(i))}</div>
      <div class="meta">JAN ${esc(i.jan || '—')}${i.ownCode ? ' ／ 自社コード ' + esc(i.ownCode) : ''} ${handledTag(i)}</div>
      <div class="prices"><span>定価 <b>${yen(i.listPrice)}</b></span><span>自社の売価 <b>${yen(i.salePrice)}</b></span>
      <span>扱い問屋 <b>${esc((i.suppliers || []).join('・') || '—')}</b></span></div></div>`;
  }
  function supBox(label, s) {
    if (!s) return `<div><b>${label}</b><div class="note">扱いなし（または未照合）</div></div>`;
    return `<div><b>${label}</b> <span class="meta">${esc(s.code)}</span>${s.status ? ' <span class="tag t-no">' + esc(s.status) + '</span>' : ''}
      <div class="p">${yen(s.price)}</div>
      ${s.planned ? `<div class="tag t-warn">${esc(s.planned.apply)} から ${yen(s.planned.price)}</div>` : ''}
      ${s.notComparable ? `<div class="note">比べない：${esc(s.notComparable)}</div>` : ''}</div>`;
  }
  function cardAdmin(i) {
    return `<div class="card"><div class="name">${esc(title(i))}</div>
      <div class="meta">JAN ${esc(i.jan || '—')}${i.ownCode ? ' ／ 自社コード ' + esc(i.ownCode) : ''} ${handledTag(i)}
      ${i.linkNote ? '<span class="tag t-warn">' + esc(i.linkNote) + '</span>' : ''}</div>
      <div class="prices"><span>定価 <b>${yen(i.listPrice)}</b></span><span>自社の売価 <b>${yen(i.salePrice)}</b></span>
      ${i.ownCode ? `<span>自社の仕入 <b>${yen(i.ownCost)}</b>（${esc(i.ownSupplier || '仕入先なし')}）</span>` : ''}</div>
      <div class="sup">${supBox('武田', i.takeda)}${supBox('滝川', i.takigawa)}</div>
      ${i.ownCode ? `<div class="card-foot"><button class="small" data-links="${esc(i.ownCode)}">紐付けを見直す</button></div>
      <div class="links" data-own="${esc(i.ownCode)}" hidden></div>` : ''}</div>`;
  }

  // ---------- 取り込み ----------
  async function viewImport(v) {
    v.innerHTML = '<p class="loading">読み込み中…</p>';
    let r;
    try { r = await api('ws_admin_batches'); } catch (e) { showErr(v, e); return; }
    const open = r.batches.filter(b => b.status === 'staged' || b.status === 'loading');
    v.innerHTML = `${open.map(stagedPanel).join('') || `<div class="panel"><h2>確定待ちの仮置きはありません</h2>
        <p class="note">問屋のファイルが届いたら、社内のPCで取り込みプログラムを実行してください（仮置きまで行います）。<br>
        例：<code>python app/importer/wsimport.py takeda</code></p></div>`}
      <div class="panel"><h2>取り込みの履歴</h2><div class="scroll"><table>
        <tr><th>回</th><th>問屋</th><th>状態</th><th>ファイル</th><th class="n">行数</th><th>版の日付</th><th class="hide-sm">確定・取消</th><th></th></tr>
        ${r.batches.map(b => `<tr><td>${b.id}</td><td>${SRC[b.source]}</td><td>${STATUS[b.status] || esc(b.status)}</td>
          <td>${esc(b.fileName)}</td><td class="n">${num(b.rows)}</td><td>${esc(b.versionDate || '')}</td>
          <td class="hide-sm">${esc((b.decidedBy || '') + ' ' + (b.decidedAt || '').slice(0, 16).replace('T', ' '))}${b.revertedAt ? '<br>取消 ' + esc(b.revertedAt.slice(0, 16).replace('T', ' ')) : ''}</td>
          <td>${b.revertible ? `<button class="small" data-revert="${b.id}">この回を取り消す</button>` : ''}</td></tr>`).join('')}
      </table></div></div>`;
    v.querySelectorAll('[data-revert]').forEach(b => b.onclick = async () => {
      const id = Number(b.dataset.revert);
      if (!await ask(`回 ${id} の確定を取り消し、取り込む前の値に戻します。\n人が決めた紐付け・JAN・反映済みの印は残ります。`, {ok: '取り消す', danger: true})) return;
      try { const x = await api('ws_admin_revert', {batchId: id}); if (!x.success) throw new Error(ERR[x.error] || x.error); toast(`取り消しました（${x.restored} 件を戻しました）`); }
      catch (e) { toast(e.message); }
      viewImport(v);
    });
    open.forEach(b => wireStaged(v, b));
  }
  function stagedPanel(b) {
    const s = b.summary || {};
    return `<div class="panel" id="st${b.id}"><h2>確定待ち：回 ${b.id}　${SRC[b.source]}　<span class="meta">${esc(b.fileName)}</span></h2>
      ${b.status === 'loading' ? '<p class="alert">送信が途中で止まっています。破棄して、取り込みをやり直してください。</p>' : ''}
      ${(b.warnings || []).map(w => `<p class="alert">⚠ ${esc(w)}</p>`).join('')}
      ${s.abnormal ? `<p class="alert">⚠ ${s.older_version ? '確定済みより古い版です。' : ''}件数が普段と大きく違います。ファイルを取り違えていないか確かめてください。</p>` : ''}
      <div class="stats">
        <div class="stat"><div class="k">今の件数</div><div class="v">${num(s.current)}</div></div>
        <div class="stat"><div class="k">ファイルの行数</div><div class="v">${num(s.rows)}</div></div>
        <div class="stat"><div class="k">新規</div><div class="v">${num(s.new)}</div></div>
        <div class="stat"><div class="k">変更（うち価格）</div><div class="v">${num(s.changed)}（${num(s.price_changed)}）</div></div>
        <div class="stat"><div class="k">消えた</div><div class="v">${num(s.removed)}</div></div>
        <div class="stat"><div class="k">JANが有効でない</div><div class="v">${num(s.jan_not_valid)}</div></div>
        <div class="stat"><div class="k">JANの重複</div><div class="v">${num(s.jan_dup)}</div></div></div>
      <div class="chips">${[['price_changed', '価格の変更'], ['new', '新規'], ['removed', '消えた'], ['changed', 'すべての変更'], ['jan_not_valid', 'JANが有効でない']]
        .map(([k, t], i) => `<button class="chip" data-kind="${k}" aria-pressed="${i === 0}">${t}</button>`).join('')}</div>
      <div class="detail scroll"></div>
      <div class="bar" style="justify-content:flex-end;margin-top:10px">
        <button data-discard="${b.id}">破棄する</button>
        ${b.status === 'staged' ? `<button class="primary" data-commit="${b.id}">確定する</button>` : ''}</div></div>`;
  }
  function wireStaged(v, b) {
    const p = $('st' + b.id);
    const det = p.querySelector('.detail');
    const load = async kind => {
      det.innerHTML = '<p class="loading">読み込み中…</p>';
      const r = await api('ws_admin_batch_detail', {batchId: b.id, kind, limit: 200});
      const keys = [...new Set(r.rows.flatMap(x => Object.keys({...(x.before || {}), ...(x.after || {})})))];
      det.innerHTML = r.rows.length ? `<table><tr><th>商品コード</th><th>品名</th>${keys.map(k => `<th class="n">${esc(COL[k] || k)}</th>`).join('')}<th>予定</th></tr>
        ${r.rows.map(x => `<tr><td>${esc(x.code)}</td><td>${esc(x.name)}${x.status ? ' <span class="tag t-no">' + esc(x.status) + '</span>' : ''}</td>
          ${keys.map(k => { const a = x.before?.[k], c = x.after?.[k];
            return `<td class="n">${a !== undefined && c !== undefined && a !== c ? `${yen(a)} → <span class="${c > a ? 'up' : 'down'}">${yen(c)}</span>` : yen(c ?? a)}</td>`; }).join('')}
          <td>${x.nextApply ? esc(x.nextApply) : ''}</td></tr>`).join('')}</table>
        ${r.rows.length >= 200 ? '<p class="note">先頭の200件だけを表示しています</p>' : ''}` : '<p class="empty">該当なし</p>';
    };
    p.querySelector('.chips').onclick = e => {
      const c = e.target.closest('[data-kind]'); if (!c) return;
      p.querySelectorAll('[data-kind]').forEach(x => x.setAttribute('aria-pressed', x === c)); load(c.dataset.kind).catch(er => { det.textContent = er.message; });
    };
    load('price_changed').catch(er => { det.textContent = er.message; });
    const cb = p.querySelector('[data-commit]');
    if (cb) cb.onclick = async () => {
      const s = b.summary || {};
      const why = s.abnormal ? '\n\n⚠ ' + [s.older_version ? `確定済みの版（${s.last_version}）より古い版です` : '',
        s.removed > 0 ? `${num(s.removed)} 件が消えます（今の件数 ${num(s.current)}）` : ''].filter(Boolean).join('。') + '。' : '';
      const okd = await ask(`回 ${b.id}（${SRC[b.source]}）を確定します。\n新規 ${num(s.new)}・変更 ${num(s.changed)}・消えた ${num(s.removed)} を反映します。${why}`,
        {ok: '確定する', check: s.abnormal ? '件数が大きく違うことを確かめたうえで確定する' : null});
      if (!okd) return;
      cb.disabled = true; cb.textContent = '確定中…';
      try { const x = await api('ws_admin_commit', {batchId: b.id, force: !!s.abnormal}); if (!x.success) throw new Error(ERR[x.error] || x.error);
        toast(`確定しました（新規 ${x.applied.inserted}・変更 ${x.applied.updated}・消えた ${x.applied.removed}）`); }
      catch (e) { toast(e.message); }
      viewImport(v);
    };
    p.querySelector('[data-discard]').onclick = async () => {
      if (!await ask(`回 ${b.id} の仮置きを破棄します。確定した表は変わりません。`, {ok: '破棄する', danger: true})) return;
      try { await api('ws_admin_discard', {batchId: b.id}); toast('破棄しました'); } catch (e) { toast(e.message); }
      viewImport(v);
    };
  }

  // ---------- ① 価格修正候補 ----------
  async function viewFix(v, inc = false) {
    v.innerHTML = '<p class="loading">読み込み中…</p>';
    let r;
    try { r = await api('ws_admin_price_fix', {includeMarked: inc}); } catch (e) { showErr(v, e); return; }
    const skipped = Object.entries(r.skipped || {});
    v.innerHTML = `<div class="panel"><h2>自社マスタの価格修正候補 <span class="tag t-warn">${r.rows.filter(x => !x.marked).length} 件</span></h2>
      <p class="note">今の仕入先の現行価格（武田＝${esc(COL[r.priceColumn?.takeda])}・滝川＝${esc(COL[r.priceColumn?.takigawa])}${r.priceColumn?.provisional ? '・暫定' : ''}）と、販売管理の仕入単価が違う商品です。
      販売管理を直したら「反映済み」を押してください。問屋の価格がまた変われば、もう一度ここに出ます。</p>
      ${skipped.length ? `<p class="note">比べなかった商品：${skipped.map(([k, n]) => `${esc(k)} ${n}件`).join('、')}</p>` : ''}
      <div class="bar"><label><input type="checkbox" id="inc" ${inc ? 'checked' : ''}> 反映済みも表示</label><button id="csv">CSVで出す</button></div>
      <div class="scroll"><table><tr><th>自社コード</th><th>商品名</th><th>仕入先</th><th class="n">自社の仕入</th><th class="n">仕入先の現行</th><th class="n">差</th><th>予定</th><th>状態</th><th></th></tr>
      ${r.rows.map(x => `<tr class="${x.marked ? 'marked' : ''}"><td>${esc(x.ownCode)}</td><td>${esc(x.name)}</td><td>${SRC[x.source]} <span class="meta">${esc(x.itemCode)}</span></td>
        <td class="n">${yen(x.ownCost)}</td><td class="n"><b>${yen(x.supplierPrice)}</b></td>
        <td class="n ${x.diff > 0 ? 'up' : 'down'}">${x.diff > 0 ? '+' : ''}${num(x.diff)}</td>
        <td>${x.planned ? esc(x.planned.apply) + ' ' + yen(x.planned.price) : ''}</td><td>${esc(x.status || '')}</td>
        <td>${x.marked ? `<span class="tag t-own">反映済み</span> <button class="small" data-unmark="${esc(x.ownCode)}">外す</button>`
                       : `<button class="small" data-mark="${esc(x.ownCode)}" data-price="${x.supplierPrice}">反映済み</button>`}</td></tr>`).join('')
        || '<tr><td colspan="9" class="empty">修正が必要な商品はありません</td></tr>'}</table></div></div>`;
    $('inc').onchange = e => viewFix(v, e.target.checked);
    $('csv').onclick = () => downloadCsv('価格修正候補', ['自社コード', '商品名', '仕入先', '問屋の商品コード', '自社の仕入単価', '仕入先の現行価格', '差', '予定の適用日', '予定の価格', '状態', '反映済み'],
      r.rows.map(x => [x.ownCode, x.name, SRC[x.source], x.itemCode, x.ownCost, x.supplierPrice, x.diff, x.planned?.apply, x.planned?.price, x.status, x.marked ? '済' : '']));
    v.querySelectorAll('[data-mark]').forEach(b => b.onclick = async () => {
      try { const x = await api('ws_admin_mark_fixed', {ownCode: b.dataset.mark, price: Number(b.dataset.price)}); if (!x.success) throw new Error(ERR[x.error] || x.error); toast('反映済みにしました'); }
      catch (e) { toast(e.message); }
      viewFix(v, inc);
    });
    v.querySelectorAll('[data-unmark]').forEach(b => b.onclick = async () => {
      await api('ws_admin_mark_fixed', {ownCode: b.dataset.unmark, unmark: true}).catch(e => toast(e.message)); viewFix(v, inc);
    });
  }

  function downloadCsv(name, head, rows) {
    const cell = x => { const s = String(x ?? ''); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
    const text = '﻿' + [head, ...rows].map(r => r.map(cell).join(',')).join('\r\n');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([text], {type: 'text/csv'}));
    const d = new Date(); a.download = `${name}_${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}.csv`;
    document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  // ---------- ② 仕入先変更候補 ----------
  async function viewSwitch(v) {
    v.innerHTML = '<p class="loading">読み込み中…</p>';
    let r;
    try { r = await api('ws_admin_switch'); } catch (e) { showErr(v, e); return; }
    v.innerHTML = `<div class="panel"><h2>仕入先の変更候補 <span class="tag t-warn">${r.rows.length} 件</span></h2>
      <p class="note">2社とも扱いがあり、条件（状態・価格・税率・受注単位）がそろう商品だけを比べ、今の仕入先よりもう一方が安いもの、または予定の価格で逆転するものを出しています。影響額＝今の差額×過去12か月の仕入数量。</p>
      <div class="bar"><button id="csv">CSVで出す</button></div>
      <div class="scroll"><table><tr><th>自社コード</th><th>商品名</th><th>今の仕入先</th><th class="n">自社の仕入</th><th class="n">武田</th><th class="n">滝川</th><th>安い方</th><th class="n">差額</th><th class="n">12か月の数量</th><th class="n">影響額</th></tr>
      ${r.rows.map(x => `<tr><td>${esc(x.ownCode)}</td><td>${esc(x.name)}</td><td>${SRC[x.currentSource] || '—'}</td><td class="n">${yen(x.ownCost)}</td>
        <td class="n">${yen(x.takeda.price)}${x.takeda.planned ? '<br><span class="tag t-warn">' + esc(x.takeda.planned.apply) + ' ' + yen(x.takeda.planned.price) + '</span>' : ''}</td>
        <td class="n">${yen(x.takigawa.price)}${x.takigawa.planned ? '<br><span class="tag t-warn">' + esc(x.takigawa.planned.apply) + ' ' + yen(x.takigawa.planned.price) + '</span>' : ''}</td>
        <td>${x.cheaper && x.cheaper !== x.currentSource ? `<b>${SRC[x.cheaper]}</b>` : `<span class="meta">${x.cheaper ? '今の仕入先' : '同額'}</span>`}${laterTag(x)}</td>
        <td class="n">${yen(x.diff)}</td><td class="n">${num(x.qty12m)}</td><td class="n"><b>${yen(x.impact)}</b></td></tr>`).join('')
        || '<tr><td colspan="10" class="empty">候補はありません</td></tr>'}</table></div>
      <details><summary>比べなかった商品（${r.notComparable.length} 件）</summary><div class="scroll"><table><tr><th>自社コード</th><th>商品名</th><th>理由</th></tr>
        ${r.notComparable.map(x => `<tr><td>${esc(x.ownCode)}</td><td>${esc(x.name)}</td><td>${esc(x.reason)}</td></tr>`).join('')}</table></div></details></div>`;
    $('csv').onclick = () => downloadCsv('仕入先変更候補', ['自社コード', '商品名', '今の仕入先', '自社の仕入単価', '武田', '滝川', '安い方', '差額', '12か月の数量', '影響額',
      '予定の適用日', '予定で安い方', '予定の差額', '予定の影響額'],
      r.rows.map(x => [x.ownCode, x.name, SRC[x.currentSource], x.ownCost, x.takeda.price, x.takigawa.price, SRC[x.cheaper] || '同額', x.diff, x.qty12m, x.impact,
        x.later?.apply, x.later ? (SRC[x.later.cheaper] || '同額') : '', x.later?.diff, x.later?.impact]));
  }
  // 予定の価格がそろった後の比較（差がなくなる・逆転する場合を示す）
  function laterTag(x) {
    const l = x.later; if (!l) return '';
    const d = esc(String(l.apply).slice(5).replace('-', '/'));
    if (l.cheaper === 'same') return `<br><span class="tag t-no">${d}から同額</span>`;
    if (l.cheaper === x.currentSource) return `<br><span class="tag t-no">${d}から今の仕入先が安い</span>`;
    return `<br><span class="tag t-warn">${d}から${SRC[l.cheaper]}が${yen(l.diff)}安い${l.impact ? `（12か月で${yen(l.impact)}）` : ''}</span>`;
  }

  // ---------- ③ JAN候補 ----------
  async function viewJan(v, grade = '') {
    v.innerHTML = '<p class="loading">読み込み中…</p>';
    let r;
    try { r = await api('ws_admin_jan_candidates', {grade}); } catch (e) { showErr(v, e); return; }
    const pending = r.rows.filter(x => !x.confirmed && x.candidates.some(c => !c.decision)).length;
    const toEnter = r.rows.filter(x => x.confirmed).length;
    v.innerHTML = `<div class="panel"><h2>JAN候補 <span class="tag t-warn">${pending} 件が判断待ち</span>${toEnter ? ` <span class="tag t-own">${toEnter} 件が販売管理への入力待ち</span>` : ''}</h2>
      <p class="note">JANが空の自社商品に、問屋マスタから探した候補です。自動では確定しません。確定したJANは販売管理に入力してください（入力されると、次の取り込みでここから消えます）。</p>
      <div class="chips">${[['', 'すべて'], ['A', 'A 確定'], ['B', 'B 有力'], ['C', 'C 要確認']].map(([k, t]) => `<button class="chip" data-g="${k}" aria-pressed="${grade === k}">${t}</button>`).join('')}</div>
      <div class="cards">${r.rows.map(o => `<div class="card"><div class="name">${esc(o.name)} ${o.confirmed ? '<span class="tag t-own">確定済み：販売管理に入力してください</span>' : ''}</div>
        <div class="meta">自社コード ${esc(o.ownCode)} ／ ${esc(o.ownSupplier || '仕入先なし')}</div>
        ${o.candidates.map(c => `<div class="cand"><span class="grade g-${esc(c.grade)}">${esc(c.grade)}</span>
          <div><b>${esc(c.jan)}</b> <span class="meta">${esc(c.itemName || '')}</span><div class="note">${esc(c.reason || '')}${c.score != null ? '（スコア ' + esc(c.score) + '）' : ''}</div></div>
          <div class="btns">${c.decision === 'confirmed' ? `<span class="tag t-own">確定</span><button class="small" data-jan="${esc(c.jan)}" data-own="${esc(o.ownCode)}" data-st="clear">戻す</button>`
            : c.decision === 'excluded' ? `<span class="tag t-no">除外</span><button class="small" data-jan="${esc(c.jan)}" data-own="${esc(o.ownCode)}" data-st="clear">戻す</button>`
            : `<button class="small primary" data-jan="${esc(c.jan)}" data-own="${esc(o.ownCode)}" data-st="confirmed">確定</button><button class="small" data-jan="${esc(c.jan)}" data-own="${esc(o.ownCode)}" data-st="excluded">除外</button>`}</div></div>`).join('')}
        </div>`).join('') || '<p class="empty">候補はありません</p>'}</div></div>`;
    v.querySelector('.chips').onclick = e => { const b = e.target.closest('[data-g]'); if (b) viewJan(v, b.dataset.g); };
    v.querySelectorAll('[data-st]').forEach(b => b.onclick = async () => {
      b.disabled = true;
      try { await api('ws_admin_jan_decide', {ownCode: b.dataset.own, jan: b.dataset.jan, state: b.dataset.st});
        toast(b.dataset.st === 'confirmed' ? '確定しました。販売管理への入力をお願いします' : b.dataset.st === 'excluded' ? '除外しました' : '元に戻しました'); }
      catch (e) { toast(e.message); }
      viewJan(v, grade);
    });
  }

  start();
}
