'use strict';
// JANが空欄の商品に、現物のバーコードから読んだJANを登録する（st_0019 が必要）。
//  ・数量の明細には触れない。数量の入力中に読み取りへ移っても、入れた数字とメモは残す
//  ・別の商品との重複をサーバーで確かめるため、登録には通信が必要。数量の保存は従来どおり圏外でもできる
//  ・練習モードでは practice.js が端末の中だけで処理し、本番には送らない
const JanReg = (() => {
  Object.assign(ERR_TEXT, {
    JAN_INVALID: 'バーコードの番号を確認できませんでした。もう一度読み取ってください。',
    JAN_EXISTS: 'この商品には、もうJANが登録されています。違うときは「商品情報の修正依頼」を使ってください。',
    JAN_TAKEN: '別の商品に登録されているバーコードです。',
    JAN_REGISTERED: 'ほかの人が先に別のバーコードを登録しました。内容を確認してください。',
  });
  let busy = false;
  // 開始時の商品マスターでJANが空欄の商品だけ。DBが新しい版になるまでは何も出さない。
  const usable = item => Array.isArray(S.employee.jans) && item && !String(item.jan || '').trim();
  const now = code => S.index?.byCode.get(code);
  const mine = reg => reg.by === S.me.userId || isAdmin();
  const label = i => i.name + '（' + i.code + (i.discontinued ? '・廃番' : '') + '）';
  const accept = jans => { if (Array.isArray(jans)) { S.employee.jans = jans; rebuildView(); } };

  // 応答がないときは、同じ登録番号のまま送り直す。サーバーは1回として扱う。
  async function send(p) {
    for (;;) {
      try { return await rpc('st_employee', { sessionId: sid(), deviceId: S.deviceId, ...p }); }
      catch (e) {
        if (e instanceof AuthError) return { success: false, error: 'SESSION_INVALID' };
        const again = await ask('通信できず、確認できませんでした', '電波の届く場所で「もう一度送る」を押してください。二重には登録されません。あとにしても、数量の入力は続けられます。',
          [{ key: 'again', label: 'もう一度送る', cls: 'pri' }, { key: 'later', label: 'あとにする' }]);
        if (again !== 'again') { fetchState(false).catch(() => {}); return null; }
      }
    }
  }

  // 数量の入力画面をそのまま取り置いて、読み取り画面を開く。閉じたら入力画面へ戻す。
  async function read(item, place, skip) {
    const body = $('sheetBody'), kept = [...body.childNodes], top = body.scrollTop;
    const was = scan.active ? { mode: scan.mode, last: scan.lastQuantityJan } : null;
    body.replaceChildren();
    $('sheet').classList.add('hidden');
    try {
      return await new Promise(resolve => {
        scan.register = { name: item.name, resolve, skip, seen: '', at: 0, missAt: null };
        if (was) {
          scan.mode = 'register'; scan.paused = false; scan.notice = ''; scan.multiple = false;
          interruptFrames();
          renderScanner();
        } else openScanner(place, EMP.tier(place), 'register').catch(() => scan.close());
      });
    } finally {
      scan.register = null;
      if (scan.active) {
        if (was) { scan.mode = was.mode; scan.lastQuantityJan = was.last; scan.paused = true; renderScanner(); }
        else scan.close();
      }
      body.replaceChildren(...kept);
      $('sheet').classList.remove('hidden');
      body.scrollTop = top;
    }
  }
  // 読取部品からの1回分。誤読を防ぐため、同じ番号が続けて2回読めたときだけ採用する。
  function decoded(text, manual) {
    const reg = scan.register, raw = C.digits(text);
    if (!scan.active || !reg || (scan.paused && !manual) || !C.eanCheckOk(raw)) return;
    const key = C.janKey(raw), t = performance.now();
    if (!manual) {
      reg.missAt = null;
      if (key === reg.skip) return;  // 読み直しの直後は、前のバーコードが枠から外れるまで待つ
      if (reg.seen !== key || t - reg.at > 1500) { reg.seen = key; reg.at = t; return; }
      beep(true);
    }
    scan.paused = true;
    reg.resolve({ raw, method: manual ? 'manual_jan' : 'scan' });
  }
  function missed() {
    const reg = scan.register, t = performance.now();
    if (!reg) return;
    reg.missAt ??= t;
    if (t - reg.missAt >= barcodeClearMs) reg.skip = '';
  }

  const taken = (item, raw, owner) => ask('別の商品のバーコードです',
    `JAN ${raw} は、次の商品に登録されています。\n${owner}\n\nいま登録しようとした商品\n${label(item)}\n\n手元の商品と画面の商品名・容量・色番が同じか確かめてください。`,
    [{ key: 'again', label: '別のバーコードを読む', cls: 'pri' }, { key: 'no', label: 'やめる' }]);

  async function register(code, place, first, draw) {
    if (busy) return;
    busy = true;
    // 読み直すときは、いま登録されている番号が枠に残っていても拾わない。
    let got = first, last = C.janKey(now(code)?.reg?.jan);
    try {
      for (;;) {
        const item = now(code);
        if (!usable(item)) return toast(errText('JAN_EXISTS'), 'error');
        got ??= await read(item, place, last);
        if (!got) return;
        const { raw, method } = got;
        got = null; last = C.janKey(raw);
        const owner = (S.index.byJan.get(last) || []).find(i => i.code !== code);
        if (owner) { if (await taken(item, raw, label(owner)) === 'again') continue; return; }
        const old = now(code)?.reg;
        if (old && C.janKey(old.jan) === last) return toast('このバーコードは、もうこの商品に登録されています。');
        const answer = await ask(old ? '登録したJANを変更しますか？' : 'このJANを登録しますか？',
          `${label(item)}\n${old ? 'いまの登録　' + old.jan + '\n新しい番号　' : 'JAN　'}${raw}\n\n手元の商品の名前・容量・色番と、バーコードの下の数字を確かめてください。`,
          [{ key: 'yes', label: old ? '変更する' : '登録する', cls: 'pri' }, { key: 'again', label: '読み直す' }, { key: 'no', label: 'やめる' }]);
        if (answer === 'again') continue;
        if (answer !== 'yes') return;
        draw(true);
        const r = await send({ action: 'janRegister', id: C.uuid(), code, jan: raw, method, ...(old ? { replaceId: old.id } : {}) });
        if (!r) return;
        accept(r.jans);
        if (r.success) {
          toast('JANを登録しました。数量は「数量を保存」で別に保存します。');
          fetchState(false).catch(() => {});  // 登録前に始まった取得で、前の状態に戻さない
          return;
        }
        if (r.error === 'JAN_TAKEN' && r.owner) { draw(false); if (await taken(item, raw, r.owner.name + '（' + r.owner.code + '）') === 'again') continue; return; }
        fetchState(false).then(() => draw(false)).catch(() => {});
        return toast(errText(r.error), 'error');
      }
    } finally { busy = false; draw(false); }
  }
  // item を渡したときは、ここで確認してから取り消す（管理者の一覧）。
  async function cancel(id, item, draw = () => {}) {
    if (busy) return false;
    busy = true;
    try {
      if (item && !(await confirmYes('JANの登録を取り消しますか？', `${item.name}（${item.code}）\nJAN　${item.jan}\n\n数量の記録は変わりません。取り消した後は、別のバーコードを登録できます。`, '登録を取り消す', 'danger'))) return false;
      draw(true);
      const at = item?.sessionId || sid();
      const r = await send({ action: 'janCancel', id, sessionId: at });
      if (!r) return false;
      if (at === sid()) accept(r.jans);  // 過去の回の登録を取り消したときは、実施中の写しを入れ替えない
      if (!r.success) { toast(errText(r.error), 'error'); return false; }
      toast('JANの登録を取り消しました');
      fetchState(false).catch(() => {});
      return true;
    } finally { busy = false; draw(false); }
  }

  // 数量の入力画面に置く枠。janRaw は「見つからないバーコード → 商品検索」で読み取り済みの番号。
  function mount(box, code, place, first, returned) {
    const janRaw = first?.raw;
    const draw = working => {
      if (!box.isConnected) return;
      const item = now(code);
      box.classList.toggle('hidden', !usable(item));
      if (!usable(item)) return;
      const reg = item.reg;
      const ready = !reg && C.eanCheckOk(janRaw) && !(S.index.byJan.get(C.janKey(janRaw)) || []).length ? C.digits(janRaw) : '';
      const off = working ? 'disabled aria-busy="true"' : '';
      box.innerHTML = reg
        ? `<div class="jan-done"><span>登録したJAN <b>${esc(reg.jan)}</b></span><button type="button" id="janFix" ${off}>${mine(reg) ? '直す' : '登録した人'}</button></div>`
        : `<button type="button" class="btn sec" id="janRegister" ${off}>${working ? '登録しています…' : ready ? `読み取ったJAN ${esc(ready)} を登録` : 'JANが未登録です。バーコードを読んで登録'}</button>`;
      const start = first => register(code, place, first, w => { draw(w); if (!w) returned(); });
      if ($('janRegister')) $('janRegister').onclick = () => start(ready ? { raw: ready, method: first.method === 'manual_jan' ? 'manual_jan' : 'scan' } : null);
      if ($('janFix')) $('janFix').onclick = async () => {
        const text = `${label(item)}\nJAN　${reg.jan}\n登録した人　${reg.name}`;
        if (!mine(reg)) return ask('登録したJAN', text + '\n\n直すときは、登録した人か管理者に伝えてください。', [{ key: 'back', label: '閉じる' }]);
        const k = await ask('登録したJANを直しますか？', text + '\n\n数量の記録は変わりません。',
          [{ key: 'again', label: 'バーコードを読み直す', cls: 'pri' }, { key: 'cancel', label: '登録を取り消す', cls: 'danger' }, { key: 'back', label: '閉じる' }]);
        if (k === 'again') return start(null);
        if (k === 'cancel') return cancel(reg.id, null, w => { draw(w); if (!w) returned(); });
      };
    };
    draw(false);
  }
  return { mount, decoded, missed, cancel };
})();

// 管理者の一覧。集計が終わった後に、販売管理へまだ入っていない分だけをCSVへ取り出す。
const JAN_STATE = {
  ready: '販売管理に未登録', reflected: '販売管理に登録済み', different: '販売管理に別のJANがあります',
  taken: '販売管理でほかの商品と重複', missing: '商品マスターにない商品', cancelled: '取り消し',
};
const jstTime = iso => iso ? new Date(new Date(iso).getTime() + 9 * 3600e3).toISOString().slice(0, 19).replace('T', ' ') : '';
SCREENS.janList = async params => {
  setChrome('登録したJANの一覧');
  if (!isAdmin() || PRACTICE) { $('main').innerHTML = '<p class="card">管理者だけが開けます。</p>'; return; }
  const renderId = params.renderId = (params.renderId || 0) + 1;
  const current = () => cur().name === 'janList' && cur().params === params && params.renderId === renderId;
  $('main').innerHTML = '<p class="card">読み込んでいます…</p>';
  let rows;
  try {
    const r = await rpc('st_employee', { action: 'janList' });
    if (!r.success) throw new Error(r.error);
    rows = r.rows;
  } catch {
    if (current()) $('main').innerHTML = '<div class="errbox">一覧を取得できませんでした。</div><button class="btn sec" data-act="retryRecords">もう一度読み込む</button>';
    return;
  }
  if (!current()) return;
  const count = s => rows.filter(r => r.state === s).length;
  const attention = ['different', 'taken', 'missing'].reduce((sum, s) => sum + count(s), 0);
  const draw = () => {
    const shown = params.all ? rows : rows.filter(r => r.state === 'ready');
    $('main').innerHTML = `<div class="card"><h2>販売管理に未登録　${num(count('ready'))}品</h2>
        <p class="muted">数量の入力画面で登録したJANです。過去の棚卸しで登録した分も含みます。販売管理には自動で入りません。販売管理へ入れた分は、翌朝の商品マスターの取り込み後に「登録済み」へ変わり、この一覧から外れます。</p>
        ${attention ? `<p class="warnbox">確認が必要な登録が ${num(attention)}件あります。「すべて表示」で確かめてください。CSVの未登録分には入りません。</p>` : ''}
        <label class="toggle">すべて表示（登録済み・取り消しを含む ${num(rows.length)}件）<input type="checkbox" id="janAll" ${params.all ? 'checked' : ''}></label>
        ${shown.length ? `<button class="btn sec" id="exportJan">${params.all ? 'すべて' : '未登録分'}をCSV出力（${num(shown.length)}件）</button>` : '<p>該当する登録はありません。</p>'}</div>` +
      shown.map(r => `<div class="card jan-row" data-code="${esc(r.code)}"><b>${esc(r.name)}</b><p>商品コード ${esc(r.code)}<br>JAN　<b>${esc(r.jan)}</b>${r.method === 'manual_jan' ? '（手入力）' : ''}</p>
        <div class="muted">${esc(r.byName)}・${esc(C.fmtJst(r.at))}・${esc(r.session)}</div>
        <p>${esc(JAN_STATE[r.state] || r.state)}${r.state === 'different' ? '　' + esc(r.masterJan) : ''}${r.state === 'taken' ? '　' + esc(r.takenBy) : ''}${r.cancelledAt ? `（${esc(r.cancelledBy)}・${esc(C.fmtJst(r.cancelledAt))}）` : ''}</p>
        ${r.state !== 'cancelled' && r.state !== 'reflected' ? `<button class="btn sec sm" data-jan-cancel="${esc(r.id)}">登録を取り消す</button>` : ''}</div>`).join('');
    $('janAll').onchange = e => { params.all = e.target.checked; draw(); };
    if ($('exportJan')) $('exportJan').onclick = () => {
      const safe = v => typeof v === 'string' && /^\s*[=+@-]/.test(v) ? "'" + v : v;
      const stamp = jstTime(new Date().toISOString()).replace(/[-:]/g, '').replace(' ', '_').slice(0, 13);
      download(`JAN登録_${params.all ? 'すべて' : '販売管理未登録'}_${stamp}.csv`, C.toCsv([
        ['商品コード', '商品名', '登録するJAN', '登録者', '登録日時', '棚卸し', '入力方法', '状態', '登録番号'],
        ...shown.map(r => [r.code, r.name, r.jan, r.byName, jstTime(r.at), r.session, r.method === 'manual_jan' ? '手入力' : '読取', JAN_STATE[r.state] || r.state, r.id].map(safe))]));
    };
    $('main').querySelectorAll('[data-jan-cancel]').forEach(b => b.onclick = async () => {
      const row = rows.find(r => r.id === b.dataset.janCancel);
      if (await JanReg.cancel(row.id, row) && current()) render();
    });
  };
  draw();
};
ACT.openJanList = () => go('janList');
