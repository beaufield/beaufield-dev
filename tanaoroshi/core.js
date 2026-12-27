/* 棚卸しアプリ core.js — 画面に依存しない計算（仕様書 v1.0 §9.1・§10）
   ブラウザでは window.StCore、Node（単体試験）では module.exports で使う。
   ここに置くのは「同じ入力なら同じ答え」になる関数だけ（通信・保存・画面の操作はしない）。 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.StCore = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const STOCK = '@STOCK';

  // ---------- JAN（§10.2） ----------
  const digits = s => String(s == null ? '' : s).replace(/[^0-9]/g, '');

  // 照合キー: 13桁はそのまま、12桁(UPC-A)は先頭に0、8桁(EAN-8)はそのまま、それ以外は ''
  function janKey(s) {
    const d = digits(s);
    if (d.length === 13 || d.length === 8) return d;
    if (d.length === 12) return '0' + d;
    return '';
  }

  // チェックデジットの検査（誤読対策）。8/12/13桁のみ
  function eanCheckOk(s) {
    const d = digits(s);
    if (![8, 12, 13].includes(d.length)) return false;
    const k = d.length === 12 ? '0' + d : d;
    const body = k.slice(0, -1);
    let sum = 0;
    for (let i = 0; i < body.length; i++) {
      // 右端（チェックデジットの隣）から 3,1,3,1… の重み
      const w = (body.length - i) % 2 === 1 ? 3 : 1;
      sum += Number(body[i]) * w;
    }
    return (10 - (sum % 10)) % 10 === Number(k[k.length - 1]);
  }

  // ---------- 検索の表記ゆれ（§8.8） ----------
  // NFKC（半角カナ→全角、全角英数→半角）→ カタカナをひらがなに → 小文字 → 空白除去
  function normSearch(s) {
    return String(s == null ? '' : s)
      .normalize('NFKC')
      .replace(/[ァ-ヶ]/g, c => String.fromCharCode(c.charCodeAt(0) - 0x60))
      .toLowerCase()
      .replace(/\s+/g, '');
  }

  // ---------- 商品の写し ----------
  // st_get_items の配列 [code,jan,janKey,name,kana,unit,shelf,tier,discontinued,bookQty,inScope,price] を扱いやすい形に
  function buildItems(rows) {
    const list = [];
    const byCode = new Map();
    const byJan = new Map();
    const byShelf = new Map();
    rows.forEach((r, i) => {
      const it = {
        code: r[0], jan: r[1], janKey: r[2], name: r[3], kana: r[4], unit: r[5], shelf: r[6], tier: r[7],
        discontinued: !!r[8], book: r[9] == null ? null : Number(r[9]), inScope: !!r[10],
        price: r[11] == null ? null : Number(r[11]), review: r[12] || 'normal', order: i,
      };
      it.searchKey = normSearch(it.name + ' ' + it.kana + ' ' + it.code + ' ' + it.jan);
      list.push(it);
      byCode.set(it.code, it);
      // 商品の写しを更新するたびに作り直す。棚番なし（空文字）も進捗の対象。
      if (it.inScope) {
        if (!byShelf.has(it.shelf)) byShelf.set(it.shelf, []);
        byShelf.get(it.shelf).push(it);
      }
      if (it.janKey) {
        if (!byJan.has(it.janKey)) byJan.set(it.janKey, []);
        byJan.get(it.janKey).push(it);
      }
    });
    return { list, byCode, byJan, byShelf };
  }

  // 棚卸し中に登録されたJAN [商品コード, JAN, 登録番号, 登録者ID, 登録者名] を照合表に重ねる。商品の写し（jan）は書き換えない。
  // 開始時のマスターにJANがある商品には重ねない。取り消された分は照合表から外す。
  function setRegisteredJans(index, jans) {
    if (!index) return;
    for (const it of index.registered || []) {
      const key = janKey(it.reg.jan), rest = (index.byJan.get(key) || []).filter(x => x !== it);
      if (rest.length) index.byJan.set(key, rest); else index.byJan.delete(key);
      it.reg = null;
    }
    index.registered = [];
    for (const [code, jan, id, by, name] of jans || []) {
      const it = index.byCode.get(code), key = janKey(jan);
      if (!it || String(it.jan || '').trim() || !key) continue;
      it.reg = { jan, id, by, name };
      index.byJan.set(key, [...(index.byJan.get(key) || []), it]);
      index.registered.push(it);
    }
  }

  // 読み取った（入力した）JANの照合（§10.3）。結果: {kind:'one'|'many'|'outside'|'none', items}
  function lookupJan(index, raw) {
    const k = janKey(raw);
    const hits = k ? (index.byJan.get(k) || []) : [];
    const inScope = hits.filter(it => it.inScope);
    if (inScope.length === 1) return { kind: 'one', items: inScope };
    if (inScope.length > 1) return { kind: 'many', items: inScope };
    if (hits.length > 0) return { kind: 'outside', items: hits };
    return { kind: 'none', items: [] };
  }

  // 検索（§8.8）。スペース区切りの全語を含む商品。対象商品を先に、最大 limit 件
  function searchItems(index, query, limit) {
    const terms = String(query || '').split(/[\s　]+/).map(normSearch).filter(Boolean);
    if (!terms.length) return [];
    const hits = index.list.filter(it => terms.every(t => it.searchKey.includes(t)));
    hits.sort((a, b) => (b.inScope - a.inScope) || (a.order - b.order));
    return hits.slice(0, limit || 50);
  }

  // ---------- 記録の重ね合わせ（§9.1） ----------
  // st_get_state の配列を記録オブジェクトに
  function entryFromRow(r) {
    return {
      id: r[0], seq: Number(r[1]), kind: r[2], code: r[3], janRaw: r[4], place: r[5], mode: r[6], qty: Number(r[7]),
      inputMethod: r[8], userId: r[9], clientAt: r[10], voided: !!r[11], voidReason: r[12], voidedBy: r[13],
      stateSeq: Number(r[14]), memo: r[15] || '', tier: r[16] || '', receivedAt: r[17] || '',
    };
  }

  // server: Map(entryId → 記録。取消済みも含むサーバーの最新状態)
  // ops: 端末の未送信操作（保存順）。{type:'put', entry} / {type:'void', entryId}
  // 戻り値: active(有効な記録), byKey('code|place' → {qty,n,pending}), byCode(code → {total,n,places,pending})
  function computeView(server, ops) {
    const active = new Map();
    for (const e of server.values()) if (!e.voided) active.set(e.id, Object.assign({}, e, { pending: false }));
    const localVictims = new Map();  // 未送信の置き換え → それが消した記録
    for (const op of ops || []) {
      if (op.type === 'put') {
        const e = op.entry;
        if (server.has(e.id)) continue;  // 送信済みでサーバーに反映されている
        if (e.kind === 'item' && e.mode === 'replace') {
          const victims = [];
          for (const [id, x] of active) {
            if (x.kind === 'item' && x.code === e.code && x.place === e.place && (x.tier || '') === (e.tier || '')) { victims.push(x); active.delete(id); }
          }
          localVictims.set(e.id, victims);
        }
        active.set(e.id, Object.assign({}, e, { pending: true }));
      } else if (op.type === 'correct') {
        const e = op.entry;
        const old = active.get(op.entryId);
        if (!old || server.has(e.id)) continue;
        active.delete(old.id);
        active.set(e.id, Object.assign({}, e, { pending: true }));
        if (old.mode === 'replace') {
          localVictims.set(e.id, localVictims.get(old.id) ||
            [...server.values()].filter(v => v.voided && v.voidedBy === old.id && v.voidReason === 'replaced'));
        }
      } else if (op.type === 'void') {
        const x = active.get(op.entryId);
        if (!x) continue;
        active.delete(op.entryId);
        if (x.mode === 'replace') {
          const victims = localVictims.has(x.id) ? localVictims.get(x.id)
            : [...server.values()].filter(v => v.voided && v.voidedBy === x.id && v.voidReason === 'replaced');
          for (const v of victims) active.set(v.id, Object.assign({}, v, { voided: false, pending: true }));
        }
      }
    }
    const byKey = new Map();
    const byCode = new Map();
    for (const e of active.values()) {
      if (e.kind !== 'item') continue;
      const loc = location(e.place, e.tier);
      const k = e.code + '|' + loc;
      const a = byKey.get(k) || { qty: 0, n: 0, pending: false };
      a.qty += e.qty; a.n += 1; a.pending = a.pending || e.pending;
      byKey.set(k, a);
      const c = byCode.get(e.code) || { total: 0, n: 0, places: {}, shelves: new Map(), pending: false };
      c.total += e.qty; c.n += 1; c.places[loc] = (c.places[loc] || 0) + e.qty; c.pending = c.pending || e.pending;
      c.shelves.set(e.place, (c.shelves.get(e.place) || 0) + e.qty);
      byCode.set(e.code, c);
    }
    return { active, byKey, byCode };
  }

  // 「済」は商品コードに計数記録があること。棚全体の現物確認は提出で扱う。
  function isCounted(item, view, shelf) {
    // 同じ棚の段指定・全表示をまとめる。0個の実地確認も棚の記録に含む。
    const count = view.byCode.get(item.code);
    return shelf === undefined ? !!count : !!count?.shelves.has(shelf);
  }

  // 棚ごとの進捗 {total, counted}
  function shelfProgress(index, view, shelf) {
    let total = 0, counted = 0;
    const items = index.byShelf ? (index.byShelf.get(shelf) || []) : index.list;
    for (const it of items) {
      if (it.shelf !== shelf || !it.inScope) continue;
      total++;
      if (isCounted(it, view, shelf === '' || it.review === 'accepted' ? undefined : shelf)) counted++;
    }
    return { total, counted };
  }

  // 帳簿との差の確認を出すか（§10.4）
  function needsDiffCheck(book, total) {
    if (book == null || !isFinite(book) || book < 0) return false;
    if (book >= 1 && total === 0) return true;
    const d = Math.abs(total - book);
    return d >= 3 && d >= book * 0.3;
  }

  // ---------- 出力 ----------
  // CSV（UTF-8 BOM付き・CRLF・全項目をダブルクォート）（§11）
  function toCsv(rows) {
    const cell = v => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
    return '﻿' + rows.map(r => r.map(cell).join(',')).join('\r\n') + '\r\n';
  }

  // ---------- 小道具 ----------
  function uuid() {
    const c = (typeof crypto !== 'undefined') ? crypto : null;
    if (c && typeof c.randomUUID === 'function') return c.randomUUID();
    const b = new Uint8Array(16);
    c.getRandomValues(b);
    b[6] = (b[6] & 0x0f) | 0x40; b[8] = (b[8] & 0x3f) | 0x80;
    const h = [...b].map(x => x.toString(16).padStart(2, '0')).join('');
    return `${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}`;
  }

  // 棚と段を別に保持し、画面の集計キーだけで連結する。
  function location(place, tier) { return tier ? place + '~' + tier : place; }
  function groupIds(view, code, place, tier, janRaw, memo) {
    return [...view.active.values()].filter(e => e.place === place && (e.tier || '') === (tier || '') &&
      (code ? e.kind === 'item' && e.code === code : e.kind === 'unknown' && e.janRaw === (janRaw || '') && e.memo === (memo || '')))
      .map(e => e.id).sort();
  }
  const isStock = p => /^@STOCK(?::(?:[2-9]|10|11))?$/.test(p);
  const zones = count => Array.from({length: count || 1}, (_,i) => i ? STOCK + ':' + (i+1) : STOCK);
  const shelfLabel = s => s === '' ? '棚番なし' : s === STOCK ? 'ストック' : isStock(s) ? 'ストック ' + s.split(':')[1] : s + '棚';
  // 定位置が無い商品と、対象外から採用した発見品には別置きの実数を使う。
  function checked(item, view, strict) {
    return isCounted(item, view, strict && item.shelf && item.review !== 'accepted' ? item.shelf : undefined);
  }
  function pendingHere(op, place, server) {
    const key = op.entry?.place ?? op.place ?? server.get(op.entryId)?.place;
    return key == null || key === place;
  }
  const placeLabel = p => { const [place, tier] = String(p).split('~'); return shelfLabel(place) + (tier ? '・' + tier + '段' : ''); };

  // 小さく縮めた読取枠の輝度分布を比較する。画面全体の明るさの変化は差し引く。
  function frameMoved(before, after) {
    if (!before || !after || before.length !== after.length) return false;
    let shift = 0;
    for (let i = 0; i < before.length; i++) shift += after[i] - before[i];
    shift /= before.length;
    let changed = 0;
    for (let i = 0; i < before.length; i++) {
      if (Math.abs(after[i] - before[i] - shift) >= 24) changed++;
    }
    return changed >= before.length * 0.24;
  }

  // 中央の模様が次フレームのどこへ動いたかを縮小画像で照合する。
  // 明るさの一様な変化・模様のない面・一致の弱い画像は移動の根拠にしない。
  function sceneShift(before, after) {
    if (!before) return null;
    let best = Infinity, dx = 0, dy = 0;
    const cost = (x, y) => {
      let sum = 0, squares = 0, n = 0;
      for (let j = 20; j < 44; j += 2) {
        for (let i = 14; i < 34; i += 2) {
          const d = before[j*48+i] - after[(j+y)*48+i+x];
          sum += d; squares += d*d; n++;
        }
      }
      return squares/n - (sum/n)**2;
    };
    // 同点の反復模様では小さい移動を優先する。
    const consider = (x,y) => {
      const score = cost(x,y) + (x*x+y*y)*0.15;
      if (score < best) { best = score; dx = x; dy = y; }
    };
    for (let y = -20; y <= 20; y += 2)
      for (let x = -14; x <= 14; x += 2) consider(x,y);
    const bx = dx, by = dy;
    for (let y = Math.max(-20,by-2); y <= Math.min(20,by+2); y++)
      for (let x = Math.max(-14,bx-2); x <= Math.min(14,bx+2); x++) consider(x,y);
    if (best > 750) return null;
    return {x: dx/48, y: dy/64};
  }

  // 同じ現物の静止中はタイマーだけで再加算しない。試験・実計数で共用する。
  class TallyGate {
    constructor(interval, lastJan = '') {
      this.interval = interval;
      this.lastJan = lastJan;
      this.acceptedAt = -Infinity;
      this.needsRest = false;
      this.interrupt();
    }
    interrupt() {
      this.anchor = null;
      this.nextBoxAt = null;
      this.lostAt = -Infinity;
      this.panAt = -Infinity;
      this.removedSince = null;
      this.returnedAt = -Infinity;
      this.previousAt = -Infinity;
      this.movedAt = -Infinity;
      this.candidate = '';
      this.newJan = '';
      this.misses = 0;
    }
    accept(jan, now, center, needsRest = false) {
      this.interrupt();
      this.lastJan = jan;
      this.acceptedAt = this.previousAt = now;
      this.needsRest = needsRest;
      this.anchor = center ? {...center} : null;
      return true;
    }
    observe(jan, moved, now, frame) {
      if (now - this.previousAt > 900) {
        this.interrupt();
        moved = false;
        if (frame) frame = {center:frame.center};
      }
      this.previousAt = now;
      // 保存した箱の位置を追跡し、読めたJANがその箱から離れていれば次の箱と判定。
      // 現物を動かして交換する従来の検出は、追跡が途切れた場合にも使用する。
      const center = frame?.center;
      const following = Boolean(this.anchor && frame?.pan);
      // 手で箱を外して次の箱を同じ位置に置く場合も、消失と戻りの両方を確認する。
      if (frame?.empty && !jan) {
        if (this.removedSince == null) this.removedSince = now;
      } else {
        if (this.removedSince != null && now - this.removedSince >= 350 && moved) this.returnedAt = now;
        this.removedSince = null;
      }
      if (frame && !jan && moved) this.lostAt = now;
      if (frame?.pan && (Math.abs(frame.pan.x) >= 0.14 || Math.abs(frame.pan.y) >= 0.12)) this.panAt = now;
      // 速い移動で追跡が切れた場合は、大きな移動とJANの消失が近接した時だけ再読を許す。
      const crossed = Math.abs(this.lostAt - this.panAt) <= 375 &&
        now - Math.min(this.lostAt, this.panAt) <= 1600;
      if (!frame?.pan) this.anchor = null;
      if (this.anchor) {
        this.anchor.x += frame.pan.x;
        this.anchor.y += frame.pan.y;
      }
      const separated = this.anchor && center &&
        (Math.abs(center.x-this.anchor.x) > 0.48 || Math.abs(center.y-this.anchor.y) > 0.20);
      if (jan && jan === this.lastJan && center && (separated || crossed || now - this.returnedAt <= 1400)) {
        if (this.nextBoxAt == null) this.nextBoxAt = now;
        if (now - this.nextBoxAt >= 90 && now - this.acceptedAt >= this.interval)
          return this.accept(jan, now, center);
      } else {
        this.nextBoxAt = null;
        // 同じ印字を捉えている間は実測位置で補正し、小さなずれの蓄積を防ぐ。
        if (jan === this.lastJan && center && (!this.anchor ||
            (Math.abs(center.x-this.anchor.x) < 0.12 && Math.abs(center.y-this.anchor.y) < 0.075)))
          this.anchor = {...center};
      }
      // 新しいJANは直近3観測のうち2回を照合する。別JANを挟んだ一致は使わない。
      if (jan && jan !== this.lastJan) {
        this.candidate = '';
        if (this.newJan !== jan || now - this.firstSeen > 550) {
          this.newJan = jan;
          this.firstSeen = now;
          this.firstMoved = moved;
          this.misses = 0;
          return false;
        }
        if (now - this.firstSeen < 90) return false;
        return this.accept(jan, now, center, moved || this.firstMoved);
      }
      if (jan || ++this.misses > 1) this.newJan = '';
      if (moved) {
        this.movedAt = now;
        this.candidate = '';
      }
      if (!jan || moved || jan !== this.candidate) {
        this.candidate = moved ? '' : jan;
        this.candidateAt = now;
        return false;
      }
      if (now - this.candidateAt < 90) return false;
      // 移動中に新商品を拾った直後の同じ動きは、次の箱の交換に使わない。
      if (this.needsRest) {
        this.needsRest = false;
        this.movedAt = -Infinity;
        return false;
      }
      // 同じ印字の位置を追えている間は、手の揺れだけで再加算しない。
      if (following && center) return false;
      if (jan === this.lastJan && (now - this.acceptedAt < this.interval || now - this.movedAt > 2000)) return false;
      return this.accept(jan, now, center);
    }
  }

  // 日本時間の表示（ISO文字列 → 'M/D HH:mm'）
  function fmtJst(iso, withDate) {
    if (!iso) return '';
    const d = new Date(new Date(iso).getTime() + 9 * 3600e3);
    const hm = String(d.getUTCHours()).padStart(2, '0') + ':' + String(d.getUTCMinutes()).padStart(2, '0');
    return withDate === false ? hm : (d.getUTCMonth() + 1) + '/' + d.getUTCDate() + ' ' + hm;
  }
  function jstDate(iso) {
    const d = new Date((iso ? new Date(iso).getTime() : Date.now()) + 9 * 3600e3);
    return d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0');
  }

  return {
    frameMoved, sceneShift, TallyGate, STOCK, zones, isStock, checked, pendingHere, location, groupIds, digits, janKey, eanCheckOk, normSearch, buildItems, setRegisteredJans, lookupJan, searchItems, entryFromRow,
    computeView, isCounted, shelfProgress, needsDiffCheck, toCsv, uuid, shelfLabel, placeLabel, fmtJst, jstDate,
  };
});
