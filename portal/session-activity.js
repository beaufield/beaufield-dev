// 共通ログイン。表示中の起動・復帰・本人の操作だけを利用として扱う。
// 業務APIの自動通信やタイマーでは延長しない。既存の権限確認は各アプリで継続する。
(() => {
  'use strict';
  const portal = 'https://beaufield.github.io/beaufield-dev/';
  if (window.top !== window || !location.href.startsWith(portal)) return;
  const options = document.currentScript.dataset;
  if (options.staffOnly) {
    const query = new URLSearchParams(location.search);
    if (query.get('staff') !== '1' && query.get('office') !== '1') return;
  }
  const endpoint = 'https://script.google.com/macros/s/AKfycbzNVW7AaPUTuwneE-M40DTN1clO5VT2yLCHq7cjYvaHqfMfXgVi38UAOsDZQbmmN3wOzw/exec';
  const key = 'bf_session';
  const read = () => {
    try {
      const s = JSON.parse(localStorage.getItem(key));
      return s && typeof s.token === 'string' && s.token && Number.isSafeInteger(s.expires) ? s : null;
    } catch { return null; }
  };
  const initial = read();
  if (!initial && !options.portal) return;
  let currentToken = initial?.token;
  let pending = false, last = 0, locked = false, expiryTimer;
  // 30日はブラウザーの単一タイマーの上限を超える。再確認は端末内だけで行う。
  function watchExpiry() {
    clearTimeout(expiryTimer);
    const s = read();
    if (!s || locked) return;
    const wait = s.expires - Date.now();
    if (wait <= 0) { expire(s.token); return; }
    expiryTimer = setTimeout(watchExpiry, Math.min(wait, 86400000));
  }
  window.addEventListener('bf-session-updated', watchExpiry);
  function lockScreen() {
    if (locked) return;
    locked = true;
    // 他の人の画面を残さない。入力内容や下書きは消去せず、本人が戻り先を選べるようにする。
    const notice = document.createElement('dialog');
    const link = document.createElement('a');
    link.href = portal;
    link.textContent = 'ポータルでログインを確認する';
    notice.append('ログインの有効期限が切れたか、利用者が変わりました。',document.createElement('br'),link);
    notice.addEventListener('cancel', e => e.preventDefault());
    document.body.appendChild(notice);
    if (notice.showModal) notice.showModal();
    else location.replace(portal);
  }
  function expire(token) {
    if (read()?.token !== token) return;
    localStorage.removeItem(key);
    localStorage.removeItem('bf_portal_apps_v1');
    if (options.portal) location.replace(portal);
    else lockScreen();
  }
  async function touch(force) {
    if (document.hidden || locked) return;
    const s = read();
    if (options.portal) currentToken = s?.token;
    if (!s || (currentToken && currentToken !== s.token)) {
      if (!options.portal && currentToken) lockScreen();
      return;
    }
    currentToken = s.token;
    if (s.expires <= Date.now()) { expire(s.token); return; }
    // 入力中の連続照会をまとめる。直接起動・復帰は毎回確認。
    if (pending || (!force && Date.now() - last < 60000)) return;
    pending = true;
    last = Date.now();
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 30000);
    try {
      const response = await fetch(endpoint, {
        method:'POST', credentials:'omit', referrerPolicy:'no-referrer', keepalive:true,
        body:new URLSearchParams({ action:'renewSession', data:JSON.stringify({session_token:s.token}) }),
        signal:controller.signal
      });
      if (!response.ok) return;
      const result = await response.json();
      const now = read();
      if (!now || now.token !== s.token || now.user_id !== s.user_id) return;
      if (result.error === 'SESSION_INVALID') { expire(s.token); return; }
      if (result.success === true && result.user_id === now.user_id &&
          Number.isSafeInteger(result.expires) && result.expires > now.expires && result.expires > Date.now()) {
        localStorage.setItem(key, JSON.stringify({ ...now, expires:result.expires }));
        watchExpiry();
      }
    } catch { /* 圏外や一時障害では期限を延ばさず、ログインや下書きも消さない。 */ }
    finally { clearTimeout(timer); pending = false; }
  }
  window.addEventListener('storage', e => {
    if (e.key !== key && e.key !== null) return;
    if (read()?.token === currentToken) { watchExpiry(); return; } // 他タブの同じ利用者の期限更新
    if (options.portal) location.reload();
    else lockScreen();
  });
  document.addEventListener('visibilitychange', () => { if (!document.hidden) touch(true); });
  window.addEventListener('pageshow', e => { if (e.persisted) touch(true); });
  for (const event of ['pointerdown','keydown','touchstart','wheel']) {
    window.addEventListener(event, e => { if (e.isTrusted) touch(false); }, { capture:true, passive:true });
  }
  // ポータル初回はアプリ一覧取得と同時に更新済み。
  watchExpiry();
  if (!options.portal) touch(true);
  else last = Date.now();
})();
