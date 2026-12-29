"use strict";
// 社員利用版。既存の認証・IndexedDB・通信再送を使い、場所と操作の意図を明示する。
const EMP = {
  assignment: (place) => S.employee.assignments.find((a) => a.place === place),
  owns: (place) => {
    const a = EMP.assignment(place);
    return !!a && !a.submitted && a.userId === S.me.userId && a.deviceId === S.deviceId;
  },
  tier: (place) => C.isStock(place) ? "" : (cur().params.tier || ""),
  draft: null,
  busy: false,
  tierOpen: false,  // 自動更新で描き直しても、開いた「段で絞る」を閉じない
  draftKey: () => "tally:" + sid() + ":" + S.me.userId,
};
const recountStatus = { open: '再カウント待ち', counted: '管理者の確認待ち', adopted: '採用済み', dismissed: '確認済み（初回を維持）' };
// 通信待ちの別商品と取り違えないよう、直前の保存を明細IDで追う。
let lastQtyReceipt = null;
function renderSaveReceipt() {
  const r = lastQtyReceipt;
  const here = cur();
  const place = here.params?.shelf ?? here.params?.place ?? (here.name === "stock" ? STOCK : undefined);
  const same = r && r.session === sid() && r.user === S.me?.userId;
  if (same && r.state === "pending") {
    if (S.rejected.some(op => op.entry?.id === r.id)) r.state = "failed";
    else if (S.sent.some(op => op.entry?.id === r.id) || S.server.has(r.id) || S.employee.myExtras?.some(e=>e.id===r.id)) r.state = "synced";
  }
  const inCamera = scan.active && scan.mode === "key";
  for (const [id, visible] of [
    ["shelfReceipt", !scan.active && ["shelf","stock","search"].includes(here.name) && r?.place === place],
    ["scanReceipt", inCamera && r?.place === scan.place],
  ]) {
    const box = $(id);
    box.classList.toggle("hidden", !(same && visible));
    if (!same || !visible) continue;
    const failed = r.state === "failed";
    const title = failed ? r.product + " · 登録の確認が必要です" : r.title;
    let status = "端末に保存済み · 送信待ち";
    if (failed) status = "送信できませんでした。「送れなかった記録」で内容を確認してください。";
    else if (r.state === "synced") status = PRACTICE ? "✓ 練習の記録に保存しました（本番には入りません）" : "✓ 同期済み";
    else if (!navigator.onLine || S.offline || S.firstFailAt) status += "（通信復帰後に自動送信）";
    box.dataset.state = r.state;
    if (box.firstElementChild.textContent !== title) box.firstElementChild.textContent = title;
    if (box.lastElementChild.textContent !== status) box.lastElementChild.textContent = status;
  }
}

// 指を下ろした時点で反応し、実行は従来どおりクリック時だけにする。
let pressedControl;
function releaseControl() {
  pressedControl?.classList.remove("touch-down");
  pressedControl = null;
}
document.addEventListener("pointerdown", ev => {
  if (!ev.isPrimary || ev.button !== 0) return;
  releaseControl();
  pressedControl = ev.target.closest("button:enabled,.row.tap");
  pressedControl?.classList.add("touch-down");
}, {passive:true});
for (const event of ["pointerup","pointercancel","scroll"]) {
  document.addEventListener(event, releaseControl, {capture:true, passive:true});
}
window.addEventListener("blur", releaseControl);
const originalSaveEntry = saveEntry;
saveEntry = (o) => {
  const tier = o.tier != null ? o.tier : EMP.tier(o.place);
  const a = EMP.assignment(o.place);
  return originalSaveEntry({
    ...o,
    tier,
    assignmentEpoch: a && a.epoch,
    expectedIds:
      o.expectedIds ||
      C.groupIds(S.view, o.code, o.place, tier, o.janRaw, o.memo),
  });
};

Object.assign(ERR_TEXT, {
  PLACE_BUSY:
    "ほかの担当者または端末が作業中です。担当者の提出を確認してください。",
  PLACE_NOT_OWNED: "この場所の担当が変わっています。記録を確認してください。",
  ASSIGNMENT_CHANGED: "担当交代前の記録です。管理者の確認が必要です。",
  PLACE_SUBMITTED: "提出済みです。再開してから入力してください。",
  COUNT_CHANGED:
    "同じ場所の記録が変更されています。最新の記録と照合してください。",
  RECOUNT_ACTIVE: "再カウントの確認中です。通常入力を止めています。",
  SAME_COUNTER: "初回を数えた人以外を再カウント担当に選んでください。",
  SUBMISSIONS_PENDING: "未提出の担当場所があります。",
  REVIEWS_PENDING: "不明品・対象範囲の確認が残っています。",
  CONFLICTS_PENDING: "重複・遅延記録の確認が残っています。",
  RECOUNTS_PENDING: "再カウントの確認が残っています。",
  PHYSICAL_CHECK_REQUIRED: "現物が残っていないことを確認してください。",
});

async function employeeAction(action, extra = {}) {
  if (placeAction && (action === "claim" || action === "submit") && placeAction.place === extra.place) {
    placeAction.label = action === "claim" ? "担当を登録中…" : "棚を提出中…";
    showPlaceAction();
  }
  const r = await rpc("st_employee", {
    sessionId: sid(),
    action,
    deviceId: S.deviceId,
    ...extra,
  });
  if (!r.success) {
    if (action === "resumeOwn" && ["BAD_REQUEST","FORBIDDEN"].includes(r.error)) {
      EMP.resumeUnavailable = sid();
      toast("商品と数量は下に表示しています。端末の切替はサーバー更新後に使えます。");
      return null;
    }
    if (action === "forceRelease" && r.error === "BAD_REQUEST" && extra.reason) {
      toast("管理者の担当解除はサーバー更新後に使えます。", "error");
      return null;
    }
    toast(errText(r.error), "error");
    return null;
  }
  if (r.employee) S.employee = r.employee;
  return r;
}
async function reloadEmployee() {
  const r = await rpc("st_get_items", { sessionId: sid() });
  if (!r.success) throw new Error(r.error);
  S.index = C.buildItems(r.items);
  S.shelves = parseShelves(r.shelves);
  await kvPut("items", {
    sessionId: sid(),
    role: S.me.role,
    items: r.items,
    shelves: r.shelves,
  });
  await fetchState(true);
}
// 棚段や表示フィルターに左右されず、定位置の商品と実際にこの棚で数えた商品を合わせて判定。
function frozenShelves() {
  const result=new Map();
  if (PRACTICE || !S.employee.issued || !Object.keys(S.employee.issued).length) return result;
  const add=(place,code)=>{
    if (!code || C.isStock(place)) return;
    if (!result.has(place)) result.set(place,{codes:new Set(),fixed:0});
    const group=result.get(place);
    if (group.codes.has(code)) return;
    group.codes.add(code);
    if (issuedBatch(code)!==undefined) group.fixed++;
  };
  for (const i of S.index.list) if (i.inScope) add(i.shelf,i.code);
  for (const e of S.view.active.values()) if (e.kind==="item") add(e.place,e.code);
  for (const [place,g] of result) {
    g.all=g.fixed===g.codes.size;
    g.readonly=g.all && !!EMP.assignment(place)?.submitted;
  }
  return result;
}
async function ensureClaim(place) {
  if (frozenShelves().get(place)?.readonly) {
    toast("全品出力済みのため、元の数量は変更できません。"); return false;
  }
  if (EMP.owns(place)) return true;
  if (S.offline || navigator.onLine === false) {
    toast("担当を開始・交代するときは通信が必要です", "error");
    return false;
  }
  if (
    !(await confirmYes(
      "この場所を担当しますか？",
      C.placeLabel(place) +
        "\n同じ現物を二重に数えないよう、この端末で担当します。",
      "担当して数える",
    ))
  )
    return false;
  const r = await employeeAction("claim", { place });
  if (!r) return false;
  await fetchState(false);
  return true;
}
function requireClaim(place) {
  if (EMP.owns(place)) return true;
  toast("棚画面の上にある「この場所を担当する」から担当を開始してください。", "error");
  return false;
}
function groupRows(code) {
  const groups = new Map();
  for (const e of S.view.active.values()) {
    if (e.kind !== "item" || e.code !== code) continue;
    const key = C.location(e.place, e.tier) + "|" + e.userId;
    const g = groups.get(key) || {
      place: e.place,
      tier: e.tier || "",
      userId: e.userId,
      qty: 0,
      at: "",
      pending: false,
    };
    g.qty += e.qty;
    g.at = e.clientAt > g.at ? e.clientAt : g.at;
    g.pending ||= e.pending;
    groups.set(key, g);
  }
  return [...groups.values()];
}
// 取消を受け付けられないときの案内（取り消せるときは null）。条件はサーバーの st_void_entry に合わせる。
// 送ってから断られると「送れなかった記録」になり、次の棚の提出まで止まる。送る前に確かめて、直し方を出す。
function voidGuide(e) {
  if (issuedBatch(e.code)!==undefined) return {title:"出力済み・固定",text:errText("SALES_FROZEN")};
  const a = EMP.assignment(e.place), place = C.placeLabel(e.place), title = "この記録は取り消せません";
  if (!isAdmin() && !EMP.owns(e.place)) {
    if (!a) return { fix: true, title, text: `${place}の担当を外しています。「修正する」を押すと、担当し直して数を直せます。まちがえて入れた商品なら 0 にします。直した後は、${place}を提出してください。` };
    if (a.userId !== S.me.userId) return { title, text: (a.submitted
      ? `${place}は${a.name}さんが提出しました。正しい数を${a.name}さんか管理者に伝えて、直してもらってください。`
      : `${place}は、いま${a.name}さんの担当です。正しい数を${a.name}さんに伝えて、直してもらってください。`) + "棚の一覧で商品を押し、「数え直して変更」を選ぶと直せます。" };
    if (a.deviceId !== S.deviceId) return { title, text: a.submitted
      ? `${place}は、あなたの別の端末から提出しました。その端末で直すか、管理者に頼んでください。`
      : `${place}は、あなたの別の端末で担当しています。${place}を開いて「この端末で続きを数える」を押してから、もう一度直してください。` };
    return { fix: true, title: "提出した棚の記録は取り消せません", text: `${place}は提出済みです。「修正する」を押して正しい数に直し、もう一度提出してください。まちがえて入れた商品なら 0 にします。` };
  }
  // 未送信の記録には受信順の番号がまだない。届いている記録より後として比べる。
  const order = x => x.seq ?? Infinity;
  const newer = [...S.view.active.values()].some(x => x.kind === "item" && x.id !== e.id && x.code === e.code && x.place === e.place && (x.tier || "") === (e.tier || "") &&
    (order(x) > order(e) || (order(x) === order(e) && x.clientAt > e.clientAt)));
  return newer ? { fix: true, title, text: "この後に、同じ商品をもう一度入れています。「修正する」を押して、この記録の数を直してください。まちがえて入れた分なら 0 にします。" } : null;
}
function recountFor(code, place, tier) {
  return S.employee.recounts.find(
    (r) =>
      r.code === code &&
      r.place === place &&
      r.tier === tier &&
      ["open", "counted"].includes(r.state),
  );
}
// マスターの数は参考表示だけに使い、数える場所の入力値には使わない。
function bookReference(item) {
  if (!canReadBook(item)) return "";
  return `<div class="qty-book" data-book-code="${esc(item.code)}">${bookLabel()}<strong>${esc(bookText(item))}</strong></div>`;
}
function sharedHtml(item, place, tier, controls = false) {
  const rows = groupRows(item.code);
  const sum = rows.reduce((n, x) => n + x.qty, 0);
  if (myRecount(item.code))
    return '<div class="warnbox">再カウント対象です。初回数量を見ずに「再カウント」画面から数えてください。</div>';
  return `<div class="card shared-records"><b>誰が・どこで登録したか</b>${
    rows.length
      ? `<div class="scrollx"><table class="rep"><thead><tr><th>場所・担当</th><th>数量</th><th>時刻</th></tr></thead><tbody>${rows
          .map(
            (g) =>
              `<tr><td>${esc(C.placeLabel(C.location(g.place, g.tier)))}<br>${esc(S.users[g.userId] || (g.userId === S.me.userId ? S.me.name : g.userId))}${g.pending ? "・端末に保存／未送信" : ""}</td><td>${num(g.qty)} ${esc(item.unit)}</td><td>${esc(C.fmtJst(g.at))}${controls && isAdmin() && issuedBatch(item.code)===undefined ? `<button class="btn sec sm" data-act="requestRecount" data-code="${esc(item.code)}" data-place="${esc(g.place)}" data-tier="${esc(g.tier)}">再カウント依頼</button>` : ""}</td></tr>`,
          )
          .join(
            "",
          )}</tbody></table></div><p>商品全体の合計 <b>${num(sum)} ${esc(item.unit)}</b></p>`
      : "<p>取得済みの記録には登録がありません。</p>"
  }
    <p class="muted">最終同期 ${esc(C.fmtJst(S.lastSyncAt) || "未取得")}。${S.offline || navigator.onLine === false ? "通信できません。他の人の最新記録は確認できていません。" : "保存時にも同じ場所の最新記録を確認します。"}</p></div>`;
}

// 作業位置を明示する。連続スキャンは選択したときだけ有効になる。
function workControls(place) {
  const a = EMP.assignment(place);
  const ti = EMP.tier(place);
  const own = EMP.owns(place);
  const canClaim = !a || (a.submitted && (isAdmin() || (a.userId === S.me.userId && a.deviceId === S.deviceId)));
  const canResume = a && !a.submitted && a.userId === S.me.userId && !own;
  const status = a ? `${esc(a.name)}・${a.submitted ? "提出済み" : "作業中"}` : "担当者はまだ決まっていません";
  const release = own ? `<button class="btn sec sm" data-act="releasePlace" data-place="${esc(place)}">担当を外す</button>
    <p class="muted">ほかの人に続きを頼むときだけ押します。あとで自分が続けるなら、押さなくて大丈夫です。</p>` : "";
  const frozen=frozenShelves().get(place);
  const notice=frozen?.fixed ? `<div class="card"><b>${frozen.all ? "全品固定" : "一部固定"}・販売管理に出力済み ${num(frozen.fixed)}品${frozen.readonly ? "（閲覧のみ）" : ""}</b>
    <p>出力済みの数量は変更・取消できません。${frozen.all ? "" : "未出力の商品は数え直せます。"}</p>
    <p class="muted">別の棚で見つけた分は、見つけた棚で別枠に追加します。${isAdmin() ? "最終合計は「販売管理用の出力」から調整できます。" : "訂正は管理者に伝えてください。"}</p></div>` : "";
  if (frozen?.readonly) return notice+`<div class="card">${status}</div>`;
  const claim = canResume
    ? EMP.resumeUnavailable === sid()
      ? "<p>この画面では商品と計数済みの数量を確認できます。元の担当画面では入力を続けられます。端末の切替はサーバー更新後に再読み込みすると使えます。</p>"
      : `<p>この棚は、あなたが別のタブまたは端末で担当しています。ここから続きを数えられます。</p>
       <button class="btn pri" data-act="resumeOwnPlace" data-place="${esc(place)}" data-epoch="${esc(a.epoch)}">この端末で続きを数える</button>`
    : canClaim
    ? `<p>${frozen?.fixed ? "出力済みの品は固定されます。" : "ここで担当を開始すると、商品を数えられます。"}</p>
      <button class="btn pri" data-act="claimPlace" data-place="${esc(place)}">${a?.submitted ? (frozen?.fixed ? "未出力の商品を数え直す" : "この場所をもう一度数える") : "この場所を担当する"}</button>`
    : a && !a.submitted && !own ? "<p>この棚は、ほかの人が数えています。</p>" + forceReleaseControl(place, a) : "";
  const tier = !C.isStock(place) && place !== "" && own ? shelfTierControls(place, ti) : "";
  const how = C.isStock(place) ? "ここにある商品を、バーコードか検索で1品ずつ入れます。何もなければ、そのまま提出します。"
    : place === "" ? "置き場所が登録されていない商品の一覧です。商品を押して数を入れます。ほかの棚で数えた商品は、もう入れなくて大丈夫です。"
    : "下の一覧の商品を押すか、バーコードを読んで、この棚にある数を入れます。1つもない商品は 0 と入れます。";
  const count = `<section class="work-stage"><h3>2. 商品を数える</h3><p>${how}</p>
    <p><b>途中でほかの棚へ移っても大丈夫です。</b>数えた分は残り、戻れば続きから数えられます。</p>
    <button class="btn sec sm" data-act="leavePlace">ほかの棚へ移る（続きはあとで）</button></section>`;
  return notice+`<div class="card">${PRACTICE ? "" : overallProgress(totals(), S.session.stockCheckedAt, false, true)}<section class="work-stage"><h3>1. 担当を決める</h3><p>${status}</p>${own ? release : claim}</section>
    ${own ? count + tier : ""}</div>`;
}
// 担当者が不在で元の端末も使えないときだけ、管理者が未提出の担当を外す。
function forceReleaseControl(place, a) {
  if (!isAdmin() || a.userId === S.me.userId) return "";
  return `<button class="btn danger sm" data-act="forceReleasePlace" data-place="${esc(place)}" data-epoch="${esc(a.epoch)}">管理者として担当を解除する</button>
    <p class="muted">担当者が不在で、元の端末も使えないときだけ使います。同期済みの数量は残ります。元の端末に残った未送信の記録は数量に入らず、確認が必要な記録として届きます。</p>`;
}
function shelfTierControls(place, selected) {
  // 定位置の段と実際の計数場所の両方を候補に含める。
  const tiers = new Set(["000", "001", "002"]);
  for (const i of S.index.list) if (i.shelf === place && i.tier) tiers.add(i.tier);
  for (const e of S.view.active.values()) if (e.place === place && e.tier) tiers.add(e.tier);
  if (selected) tiers.add(selected);
  const buttons = ["", ...[...tiers].sort()].map(t =>
    `<button data-act="selectShelfTier" data-tier="${esc(t)}" aria-pressed="${t === selected}">${t === selected ? '<span aria-hidden="true">✓ </span>' : ""}${t ? esc(t) + "段" : "この棚を全表示"}</button>`).join("");
  return `<details class="work-stage tier-filter" ${selected || EMP.tierOpen ? "open" : ""}><summary>棚の段で絞る（ふだんは使いません）</summary><div class="tier-options">${buttons}</div>
    <p>${selected ? esc(selected) + "段の商品だけを表示しています。入れた数もこの段の分として残ります。" : "いまは棚全体を表示しています。1段ずつ数えたいときだけ、段を選びます。"}</p>
    <button class="tier-qr" data-act="scanLocation" data-place="${esc(place)}">棚札QRを読む</button></details>`;
}
const originalHome = SCREENS.home;
SCREENS.home = () => {
  originalHome();
  if (S.session)
    $("main").insertAdjacentHTML(
      "afterbegin",
      `<button class="btn sec" data-act="discontinueList" data-id="${esc(sid())}">商品情報の修正依頼一覧</button><button class="btn sec" data-act="employeeTasks">${isAdmin() ? "同期状況・発見品・担当・再カウント" : "再カウントの依頼を確認"}</button>`,
    );
};
// 実施中は端末の写し、過去の棚卸しは取得した記録を使う。画面を離れたとき・取得できないときは null。
async function sessionRecords(params, current) {
  if (params.sessionId === sid()) return S;
  $("main").innerHTML = '<p class="card">記録を読み込んでいます…</p>';
  try {
    const [master, state] = await Promise.all(["st_get_items", "st_get_state"].map(name => rpc(name, { sessionId: params.sessionId })));
    if (!current()) return null;
    if (!master.success || !state.success) throw new Error(errText(master.error || state.error));
    const entries = state.entries.map(C.entryFromRow);
    return { index: C.buildItems(master.items), view: C.computeView(new Map(entries.map(e => [e.id, e])), []),
      users: state.users, session: state.session, shelves: parseShelves(master.shelves) };
  } catch (e) {
    if (current()) $("main").innerHTML = '<div class="errbox">一覧を取得できませんでした。</div><button class="btn sec" data-act="retryRecords">もう一度読み込む</button>';
    return null;
  }
}
// 従来の廃番依頼と互換。発見品メモと修正の補足を分ける。
const PRODUCT_OPTIONS = [
  [DISCONTINUE_REQUEST, "廃番にする"], ["商品名の修正依頼", "商品名が違う"],
  ["JANコードの修正依頼", "JANコードが違う"], ["棚番の修正依頼", "棚番が違う"], ["その他の修正依頼", "その他"]
];
const NOTE_PREFIX = "修正メモ：";
// 棚番の変更先は「J-003」、段を選んでいなければ「J」。修正依頼と同じく計数のメモに1行で残す。
const SHELF_PREFIX = "棚番の変更先：";
const SHELF_REQUEST = "棚番の修正依頼";
function shelfTarget(lines) {
  const m = /^(.+?)(?:-(\d{3}))?$/.exec(lines.filter(x => x.startsWith(SHELF_PREFIX)).at(-1)?.slice(SHELF_PREFIX.length) || "");
  return m && lines.includes(SHELF_REQUEST) ? { shelf: m[1], tier: m[2] || "" } : null;
}
const shelfText = (shelf, tier) => C.shelfLabel(shelf) + (tier ? "・" + tier + "段" : "");
// 商品マスターにある棚だけを、棚一覧と同じ順に出す。
function masterShelves() {
  const known = new Map(S.shelves.map(s => [s.shelf, s.sort]));
  for (const i of S.index.list) if (!known.has(i.shelf)) known.set(i.shelf, Infinity);
  return [...known].filter(([s]) => s && !C.isStock(s)).sort((a, b) => a[1] === b[1] ? (a[0] < b[0] ? -1 : 1) : a[1] - b[1]).map(x => x[0]);
}
// その棚で使っている段。途中の段は、いま商品がなくても選べるようにする。
function masterTiers(shelf) {
  const used = new Set(S.index.list.filter(i => i.shelf === shelf && /^\d{3}$/.test(i.tier)).map(i => i.tier));
  const top = Math.max(0, ...[...used].map(Number).filter(n => n < 100));
  for (let n = 0; n <= top; n++) used.add(String(n).padStart(3, "0"));
  return [...used].sort();
}
const memoLines = e => (e.memo || "").split("\n").filter(Boolean);
const baseLines = e => memoLines(e).filter(m => !PRODUCT_OPTIONS.some(([tag])=>tag===m) && !m.startsWith(NOTE_PREFIX) && !m.startsWith(SHELF_PREFIX));
const productNotes = lines => lines.filter(m=>m.startsWith(NOTE_PREFIX)).map(m=>m.slice(NOTE_PREFIX.length)).join("／");
function requestFields() {
  return `<details class="product-options" id="productOptions"><summary id="productSummary">商品情報の修正依頼（任意）</summary>
    <div class="muted">複数選択可。チェックだけで依頼できます。</div><div class="choices">
    ${PRODUCT_OPTIONS.map(([tag,label],i)=>`<label><input type="checkbox" id="${i?'productOption'+i:'requestDiscontinue'}" value="${tag}">${label}</label>`).join("")}
    </div><div id="shelfRequest" class="shelf-request hidden"><p id="shelfNow"></p><div class="choices">
      <label>変更先の棚<select id="newShelf"></select></label><label>段<select id="newTier"></select></label></div>
      <p class="muted">一覧にない棚は、下の補足に書いてください。</p></div>
    <input type="text" maxlength="100" id="productNote" autocomplete="off" placeholder="補足（任意）"></details>`;
}
function bindRequests(item, entries=[], changed=()=>{}) {
  const panel=$("productOptions"), boxes=[...panel.querySelectorAll("input[type=checkbox]")], note=$("productNote");
  const shelf=$("newShelf"), tier=$("newTier"), shelfBox=boxes.find(b=>b.value===SHELF_REQUEST);
  let touched=false;
  // 棚と段の選択肢。いまの登録と同じ棚番は選べない。以前に選んだ棚番は、商品マスターから消えていても残す。
  const option=(v,label,on,off)=>`<option value="${esc(v)}" ${on?"selected":""} ${off?"disabled":""}>${esc(label)}</option>`;
  function drawTier(to) {
    const tiers=to?.shelf ? masterTiers(to.shelf) : [];
    if (to?.tier && !tiers.includes(to.tier)) tiers.push(to.tier);
    const same=to?.shelf===item?.shelf;
    tier.innerHTML=option("",to?.shelf?"選んでください":"先に棚を選択",!to?.tier)+tiers.map(t=>{const now=same && t===item?.tier;return option(t,t+"段"+(now?"（今の段）":""),t===to?.tier && !now,now);}).join("");
    tier.disabled=!to?.shelf;
  }
  function drawShelf(to) {
    const shelves=masterShelves();
    if (to?.shelf && !shelves.includes(to.shelf)) shelves.push(to.shelf);
    shelf.innerHTML=option("","選んでください",!to?.shelf)+shelves.map(s=>option(s,C.shelfLabel(s)+(s===item?.shelf?"（今の棚）":""),s===to?.shelf)).join("");
    drawTier(to);
    $("shelfNow").textContent="今の登録："+(item?.shelf ? shelfText(item.shelf,item.tier) : "棚番なし");
  }
  const target=()=>shelfBox.checked && shelf.value ? SHELF_PREFIX+shelf.value+(tier.value ? "-"+tier.value : "") : "";
  function selected() {
    const tags=boxes.filter(b=>b.checked).map(b=>b.value);
    if (!tags.length && note.value.trim()) tags.push("その他の修正依頼");
    return tags;
  }
  function summary() {
    const to=target() && "棚番を"+shelfText(shelf.value,tier.value)+"へ";
    const labels=PRODUCT_OPTIONS.filter(([tag])=>selected().includes(tag)).map(x=>x[0]===SHELF_REQUEST && to || x[1]);
    $("shelfRequest").classList.toggle("hidden",!shelfBox.checked);
    $("productSummary").textContent=labels.length ? "修正依頼："+labels.join("・") : "商品情報の修正依頼（任意）";
  }
  function load(list) {
    if (touched) return;
    const lines=[...new Set(list.flatMap(memoLines))];
    boxes.forEach(b=>b.checked=lines.includes(b.value));
    note.value=productNotes(lines);
    drawShelf(shelfTarget(lines));
    summary();
  }
  panel.oninput=e=>{ touched=true; if (e.target===shelf) drawTier({shelf:shelf.value}); summary(); changed(); };
  load(entries);
  return {load, memo:base=>[...base, ...selected(), target(), note.value.trim() && NOTE_PREFIX+note.value.trim()].filter(Boolean).join("\n")};
}
// 同一品でも別の棚や後から届いた依頼を一緒に完了扱いにしない。
SCREENS.discontinue = async params => {
  setChrome("商品情報の修正依頼一覧");
  const renderId=params.renderId=(params.renderId||0)+1;
  const current=()=>cur().name==="discontinue" && cur().params===params && params.renderId===renderId;
  const records=await sessionRecords(params,current);
  if (!records || !current()) return;
  const {index,view,users,session}=records;
  const rows=[];
  for (const e of view.active.values()) {
    if (e.kind!=="item") continue;
    const lines=memoLines(e), tags=PRODUCT_OPTIONS.filter(([tag])=>lines.includes(tag));
    if (!tags.length) continue;
    const item=index.byCode.get(e.code), to=shelfTarget(lines);
    rows.push({id:e.id,shelfNow:item?.shelf || "",tierNow:item?.tier || "",to,onlyShelf:tags.some(t=>t[0]===SHELF_REQUEST),code:e.code,name:item?.name || e.code,jan:item?.jan || "",unit:item?.unit || "",total:view.byCode.get(e.code)?.total ?? 0,
      place:C.placeLabel(C.location(e.place,e.tier)),user:users[e.userId] || e.userId,labels:tags.map(t=>t[1]).join("／"),
      note:[...entryMemos(e),productNotes(lines)].filter(Boolean).join("／"),discontinued:requestsDiscontinue(e)});
  }
  rows.sort((a,b)=>a.code.localeCompare(b.code));
  const host=$("main"), admin=isAdmin();
  let done=null;
  if (admin && rows.length) {
    try {
      const r=await rpc("st_employee",{action:"requestStatus",sessionId:params.sessionId});
      if (r.success) done=r.done;
    } catch {}
    if (!current()) return;
  }
  const state=r=>!done ? "未取得" : done[r.id] ? "対応済み" : "未対応";
  function draw() {
    const shown=rows.filter(r=>(!params.onlyOpen || !done || !done[r.id]) && (!params.onlyOld || r.discontinued) && (!params.onlyShelf || r.onlyShelf));
    host.innerHTML=`<div class="card"><h2>${esc(session.name)}</h2><p>${new Set(rows.map(r=>r.code)).size}品・${rows.length}件
      ${done ? '（未対応 '+rows.filter(r=>!done[r.id]).length+'件）':''}</p>
      <p class="muted">販売管理の商品情報は別途修正してください。数量は全棚の合計です。同じ商品の数量は重複して足さないでください。</p>
      ${admin && rows.length && !done ? '<p>対応状況を取得できませんでした。</p><button class="btn sec" data-act="retryRecords">再読込</button>':''}
      ${done ? `<label class="toggle"><input type="checkbox" id="openOnly" ${params.onlyOpen?'checked':''}>未対応のみ</label>`:''}
      <label class="toggle"><input type="checkbox" id="oldOnly" ${params.onlyOld?'checked':''}>廃番依頼のみ</label>
      <label class="toggle"><input type="checkbox" id="shelfOnly" ${params.onlyShelf?'checked':''}>棚番の変更のみ</label>
      ${shown.length ? `<button class="btn sec" id="exportDiscontinue">表示中の依頼をCSV出力（${shown.length}件）</button>` : '<p>該当する依頼はありません。</p>'}</div>`+
      shown.map(r=>`<div class="card"><b>${esc(r.name)}</b><div class="muted">${esc(r.code)}　${esc(r.jan)}</div><p><b>${esc(r.labels)}</b></p>
        ${r.to?`<p>棚番　${esc(r.shelfNow ? shelfText(r.shelfNow,r.tierNow) : "棚番なし")} → <b>${esc(shelfText(r.to.shelf,r.to.tier))}</b>${r.to.tier?"":"（段は未選択）"}</p>`:''}
        ${r.note?`<p>${esc(r.note)}</p>`:''}<p>全棚の実棚数　${num(r.total)} ${esc(r.unit)}</p>
        ${r.discontinued && r.total>0?'<p>現物があります。廃番変更前に取扱状況を確認してください。</p>':''}
        <div class="muted">${esc(r.place)}・${esc(r.user)}</div>
        ${done?`<button class="btn sec" data-resolve="${esc(r.id)}">${done[r.id]?'✓ 対応済み（未対応に戻す）':'未対応 → 対応済みにする'}</button>`:''}</div>`).join("");
    if (done) $("openOnly").onchange=e=>{params.onlyOpen=e.target.checked;draw();};
    $("oldOnly").onchange=e=>{params.onlyOld=e.target.checked;draw();};
    $("shelfOnly").onchange=e=>{params.onlyShelf=e.target.checked;draw();};
    if (shown.length) $("exportDiscontinue").onclick=()=>{
      const safe=v=>typeof v==="string" && /^\s*[=+@-]/.test(v) ? "'"+v : v;
      download(fileBase(session)+"_商品情報の修正依頼.csv",C.toCsv([["商品コード","JAN","商品名","全棚の実棚数","単位","修正内容","備考","場所","担当",...(admin?["対応状況"]:[]),"今の棚","今の段","変更先の棚","変更先の段"],
        ...shown.map(r=>[r.code,r.jan,r.name,r.total,r.unit,r.labels,r.note,r.place,r.user,...(admin?[state(r)]:[]),r.shelfNow,r.tierNow,r.to?.shelf || "",r.to?.tier || ""].map(safe))]));
    };
    host.querySelectorAll("[data-resolve]").forEach(btn=>btn.onclick=async()=>{
      const entryId=btn.dataset.resolve;
      host.querySelectorAll("button,input").forEach(el=>el.disabled=true);
      try {
        const r=await rpc("st_employee",{action:"setRequestDone",sessionId:params.sessionId,entryId,done:!done[entryId]});
        if (!r.success || !r.done) throw Error();
        if (current()) {done=r.done;draw();}
      } catch { if(current()) {draw();toast("保存を確認できません。再読込して確認してください","error");} }
    });
  }
  draw();
};
// 廃番・在庫管理しないなど、棚卸しの一覧にない商品の現物。販売管理へ入力するかを管理者が1品ずつ決める。
const FOUND_STATE = { pending: "確認待ち", accepted: "入力する", excluded: "入力しない", normal: "棚卸しの対象（結果に入っています）" };
function foundRows({ index, view, users, shelves, session }) {
  const live = session.sessionId === sid();
  const waiting = new Set(live ? S.employee.reviews.map(r => r.code) : index.list.filter(i => i.review === "pending").map(i => i.code));
  const records = new Map([...waiting].map(code => [code, []]));
  for (const e of view.active.values()) {
    const item = e.kind === "item" && index.byCode.get(e.code);
    if (!item || !needsDecision(item)) continue;
    if (!records.has(e.code)) records.set(e.code, []);
    records.get(e.code).push(e);
  }
  const order = { pending: 0, accepted: 1, excluded: 2, normal: 3 };
  return [...records].map(([code, entries]) => {
    const item = index.byCode.get(code) || { code, name: code, unit: "", jan: "", review: "pending" };
    const state = waiting.has(code) ? "pending" : FOUND_STATE[item.review] ? item.review : "pending";
    const places = new Map();
    for (const e of entries) {
      const key = C.location(e.place, e.tier) + "|" + e.userId;
      const g = places.get(key) || { label: C.placeLabel(C.location(e.place, e.tier)), user: users[e.userId] || e.userId, qty: 0, memos: new Set() };
      g.qty += e.qty;
      entryMemos(e).forEach(m => g.memos.add(m));
      places.set(key, g);
    }
    return { item, state, decidable: waiting.has(code) || ["accepted", "excluded"].includes(state), total: entries.reduce((sum, e) => sum + e.qty, 0), places: [...places.values()],
      kinds: [item.discontinued && "廃番", unmanaged(item, shelves) ? "在庫管理しない" : !item.inScope && item.review !== "excluded" && !item.discontinued && "一覧外"].filter(Boolean) };
  }).filter(r => r.state !== "normal" || r.total > 0)
    .sort((a, b) => order[a.state] - order[b.state] || (a.item.code < b.item.code ? -1 : 1));
}
SCREENS.found = async params => {
  setChrome("廃番・管理外の発見品");
  if (!isAdmin()) { $("main").innerHTML = '<p class="card">管理者だけが開けます。</p>'; return; }
  const records = await sessionRecords(params, () => cur().name === "found" && cur().params === params);
  if (!records) return;
  const { session } = records, rows = foundRows(records), waiting = rows.filter(r => r.state === "pending").length;
  const live = session.sessionId === sid() && session.status === "counting";
  const book = i => i.book == null ? "不明" : num(i.book) + " " + i.unit;
  $("main").innerHTML = `<div class="card"><h2>${esc(session.name)}</h2><p>見つかった商品　<b>${rows.length} 品</b>（確認待ち ${waiting} 品）</p>
      <p class="muted">「入力する」は棚卸しの結果に入り、「入力しない」はこの一覧にだけ残ります。販売管理には自動で入りません。${live ? "確定するまで選び直せます。「入力しない」の商品がまた見つかると、確認待ちに戻ります。" : ""}</p>
      ${rows.length ? '<button class="btn sec" id="exportFound">一覧をCSV出力</button>' : "<p>見つかった商品はありません。</p>"}</div>` +
    rows.map(r => `<div class="card found-item" data-code="${esc(r.item.code)}"><b>${esc(r.item.name)}</b> ${r.kinds.map(k => `<span class="tag">${esc(k)}</span>`).join("")}
      <p>商品コード ${esc(r.item.code)}${r.item.jan ? "　JAN " + esc(r.item.jan) : ""}</p>
      <p>見つかった数　<b>${num(r.total)} ${esc(r.item.unit)}</b><br>帳簿在庫（開始時）　${esc(book(r.item))}</p>
      ${r.places.map(p => `<p class="found-place">${esc(p.label)}・${esc(p.user)}　${num(p.qty)} ${esc(r.item.unit)}${p.memos.size ? `<br>メモ：${esc([...p.memos].join("／"))}` : ""}</p>`).join("") || '<p class="found-place">有効な記録はありません（取り消し済み）。</p>'}
      <p>判断　<b>${esc(FOUND_STATE[r.state])}</b></p>
      ${r.decidable && live ? `<div class="grid2">${["accepted", "excluded"].map(k => `<button class="btn ${r.state === k ? "pri" : "sec"} sm" ${r.state === k ? "" : 'data-act="reviewItem"'} data-code="${esc(r.item.code)}" data-decision="${k}" aria-pressed="${r.state === k}">${r.state === k ? "✓ " : ""}${FOUND_STATE[k]}</button>`).join("")}</div>` : ""}</div>`).join("");
  if ($("exportFound")) $("exportFound").onclick = () => download(fileBase(session) + "_廃番・管理外で見つかった商品.csv",
    C.toCsv([["商品コード", "JAN", "商品名", "区分", "見つかった数", "単位", "帳簿在庫（開始時）", "場所と数", "見つけた人", "メモ", "判断"],
      ...rows.map(r => [r.item.code, r.item.jan, r.item.name, r.kinds.join("・"), r.total, r.item.unit, r.item.book ?? "",
        r.places.map(p => p.label + " " + p.qty).join("／"), [...new Set(r.places.map(p => p.user))].join("／"), [...new Set(r.places.flatMap(p => [...p.memos]))].join("／"), FOUND_STATE[r.state]])]));
};
const originalPlaces = SCREENS.places;
SCREENS.places = () => {
  originalPlaces();
  const locks=frozenShelves();
  const recorded = new Set([...S.view.active.values()].map(e => e.place));
  for (const row of $("main").querySelectorAll('[data-act="openShelf"],[data-act="openStock"]')) {
    const place = row.dataset.shelf ?? STOCK;
    const a = EMP.assignment(place);
    const lock=locks.get(place);
    if (lock?.fixed) row.querySelector(".name").insertAdjacentHTML("beforeend",` <span class="tag">${lock.all?"全品固定":"一部固定"}${lock.readonly?"・閲覧のみ":""} ${num(lock.fixed)}品</span>`);
    if (a?.submitted) continue;
    const badge = document.createElement("span");
    badge.className = "tag";
    badge.textContent = a ? (a.userId === S.me.userId ? "あなたが途中まで" : a.name + "さんが担当中") : recorded.has(place) ? "担当者なし・続きから" : "担当者なし";
    row.querySelector(".name").append(" ", badge);
  }
  $("main").insertAdjacentHTML(
    "afterbegin",
    `${PRACTICE ? "" : `<div class="card">${overallProgress(totals(), S.session.stockCheckedAt)}</div>`}
    <div class="card"><b>担当・提出状況</b>${S.employee.assignments.map((a) => `<p>${esc(C.placeLabel(a.place))}：${esc(a.name)}・${a.submitted ? "提出済み" : "作業中"}</p>`).join("") || "<p>棚を開き、担当を開始してください。</p>"}</div>`,
  );
  if (isAdmin()) $("main").insertAdjacentHTML("beforeend", '<button class="btn sec" data-act="goStockSplit">ストックを数える人数を変える</button>');
};
// バーコードで読めない商品。JANの空欄のほか、桁数・チェック数字が合わない番号も読取では一致しない。
const unreadable = i => !C.eanCheckOk(i.reg?.jan || i.jan);
const itemTags = i => (unreadable(i) ? `<span class="tag warn">${i.jan ? "バーコードで読めません" : "バーコードなし"}</span>` : "") + (i.reg ? '<span class="tag">JANを登録済み</span>' : "") +
  (i.discontinued ? '<span class="tag">廃番</span>' : "") + (unmanaged(i) ? '<span class="tag">在庫管理しない</span>' : "");
// 商品マスターで在庫管理「しない」の商品。見つけて記録した後は、棚番がないことで見分ける
// （販売管理は「しない」にすると棚番が消える。棚番なしを対象から外した部分棚卸しでは見分けられない）。
function unmanaged(i, shelves = S.shelves) {
  return i.review === "catalog" || (i.review !== "normal" && i.shelf === "" && shelves.some(s => s.shelf === "" && s.inScope));
}
// 棚卸しの一覧にない商品と廃番の商品。数量にメモを添えられ、管理者の一覧に出る。
const needsDecision = i => i.review !== "normal" || !i.inScope || i.discontinued;
const ZERO_REST_MEMO = "棚の残りをまとめて0個";
const entryMemos = e => baseLines(e).filter(m => m !== "連続スキャン" && m !== ZERO_REST_MEMO);
SCREENS.shelf = params => {
  const { shelf } = params;
  const tier = EMP.tier(shelf);
  const found = new Set(
    [...S.view.active.values()]
      .filter((e) => e.kind === "item" && e.place === shelf && (!tier || e.tier === tier))
      .map((e) => e.code),
  );
  const items = S.index.list.filter(
    (i) =>
      (i.shelf === shelf && i.inScope && (!tier || i.tier === tier)) || found.has(i.code),
  );
  const uncounted = items.filter(i => !C.isCounted(i, S.view, shelf === "" || i.review === "accepted" ? undefined : shelf));
  const noJan = items.filter(unreadable);
  const onlyNoJan = !!params.onlyNoJan && noJan.length > 0;
  const visibleItems = (S.pref.onlyUncounted ? uncounted : items).filter(i => !onlyNoJan || unreadable(i));
  const p = shelfStats(shelf);
  const own = EMP.owns(shelf);
  $("main").innerHTML =
    workControls(shelf) +
    `<p class="shelf-progress"><b>${esc(C.shelfLabel(shelf))}　全${p.total}品</b>　数えた商品 ${p.counted}品・まだ ${p.total - p.counted}品</p>
    <label class="toggle">まだ数えていない商品だけを表示（${uncounted.length}品）<input type="checkbox" id="onlyUnc" ${S.pref.onlyUncounted ? "checked" : ""}></label>
    ${noJan.length ? `<label class="toggle">バーコードで読めない商品だけを表示（${noJan.length}品）<input type="checkbox" id="onlyNoJan" ${onlyNoJan ? "checked" : ""}></label>` : ""}
    <div class="list" aria-label="${esc(tier ? tier + "段の商品" : "棚全体の商品")}">${
      visibleItems
        .map(
          (i) =>
            `<div class="row${own && issuedBatch(i.code)===undefined ? ' tap' : ''}" ${own && issuedBatch(i.code)===undefined ? 'data-act="tapEmployeeItem"' : ''} data-code="${esc(i.code)}" data-place="${esc(shelf)}"><div class="main"><div class="name">${esc(i.name)}</div><div class="sub">${esc(i.code)}・${esc(i.unit)}${itemTags(i)}${issuedBatch(i.code)!==undefined?'<span class="tag">出力済み・固定</span>':""} ${i.review === "pending" ? "・管理者確認待ち" : ""}${i.shelf !== shelf ? "・別置き" : ""}</div><div class="sub">${groupRows(
              i.code,
            )
              .map(
                (g) =>
                  esc(C.placeLabel(C.location(g.place, g.tier))) +
                  " " +
                  esc(S.users[g.userId] || g.userId) +
                  " " +
                  num(g.qty) + esc(i.unit),
              )
              .join(
                "／",
              )}</div></div><div class="side">${statusHtml(i, shelf)}${own && issuedBatch(i.code) ? `<button class="btn sec sm" data-act="addFrozenExtra" data-code="${esc(i.code)}" data-place="${esc(shelf)}">別枠に追加</button>` : ""}</div></div>`,
        )
        .join("") ||
      (S.pref.onlyUncounted || onlyNoJan ? '<div class="row">ここに表示する商品はもうありません。上のチェックを外すと、すべての商品が出ます。</div>' : '<div class="row">この場所の商品はまだ一覧にありません。現物はバーコードか商品検索で登録できます。</div>')
    }</div>${own && canZeroRest(shelf) && restItems(shelf).length ? `<button class="btn sec" data-act="openZeroRest" data-place="${esc(shelf)}">残りの商品がこの棚にないとき（まとめて0個）</button>` : ""}`;
  const tierBox = $("main").querySelector(".tier-filter");
  if (tierBox) tierBox.ontoggle = () => { EMP.tierOpen = tierBox.open; };
  if ($("onlyUnc")) $("onlyUnc").onchange = e => {
    S.pref.onlyUncounted = e.target.checked;
    savePref();
    render();
  };
  // 絞り込んだまま別の棚へ移って見落とさないよう、この画面を開いている間だけ有効にする。
  if ($("onlyNoJan")) $("onlyNoJan").onchange = e => { params.onlyNoJan = e.target.checked; render(); };
  setChrome(
    C.shelfLabel(shelf) + (tier ? ` · ${tier}段` : ""),
    own ? `<button class="btn dark" data-act="employeeScan" data-place="${esc(shelf)}">商品バーコードを読む</button><button class="btn sec" data-act="search" data-place="${esc(shelf)}">一覧にない商品を追加</button><button class="btn pri" data-act="submitPlace" data-place="${esc(shelf)}">棚を提出</button>` : "",
  );

};
// 提出の前に、まだこの棚で数えていない商品。
const restItems = place => S.index.list.filter(i => i.inScope && i.review === "normal" && i.shelf === place && !C.checked(i, S.view, S.session.requireHome));
// 棚番なしは探す範囲が会社全体なので、専用の手順（管理者の一括0）だけにする。
const canZeroRest = place => !C.isStock(place) && place !== "";
// 現物がない残りをまとめて0個にする。あった商品はチェックを外せば「まだ」のまま残る。
SCREENS.zeroRest = params => {
  const { place } = params, left = restItems(place);
  params.keep ??= new Set();
  const draw = () => {
    const n = left.filter(i => !params.keep.has(i.code)).length;
    setChrome(C.placeLabel(place) + "の残り", `<button class="btn sec" data-act="back">棚に戻る</button><button class="btn pri" data-act="doZeroRest" data-place="${esc(place)}" ${n ? "" : "disabled"}>${num(n)}品を0個にする</button>`);
  };
  $("main").innerHTML = `<div class="card"><h2>${esc(C.placeLabel(place))}に1つもない商品</h2>
    <p>棚の奥・上・足元も見て、<b>本当に1つもない商品だけ</b>にチェックを残してください。棚にある商品はチェックを外し、あとで数を入れます。</p>
    <p class="muted">0個にした商品も、あとから商品を押して数を直せます。</p></div>
    <div class="list">${left.map(i => `<label class="toggle zero-rest"><span>${esc(i.name)}<br><small>${esc(i.code)}${i.tier ? "・" + esc(i.tier) + "段" : ""}</small></span><input type="checkbox" data-zero="${esc(i.code)}" ${params.keep.has(i.code) ? "" : "checked"}></label>`).join("") || '<div class="row">残っている商品はありません。</div>'}</div>`;
  $("main").querySelectorAll("[data-zero]").forEach(box => { box.onchange = () => { params.keep[box.checked ? "delete" : "add"](box.dataset.zero); draw(); }; });
  draw();
};
// 始めた後に、ストックを分ける数を変える（管理者）。
SCREENS.stockSplit = () => {
  setChrome("ストックの分け方", '<button class="btn sec" data-act="back">やめる</button><button class="btn pri" data-act="saveZones">この分け方にする</button>');
  $("main").innerHTML = `<div class="card">${stockZonesHtml(S.session.stockZones || 1)}<p class="muted">いまは「${esc(zonesText(S.session.stockZones || 1))}」です。増やすのはいつでもできます。減らすのは、なくなる場所をまだ誰も数えていないときだけです。</p></div>`;
};
const originalStock = SCREENS.stock;
SCREENS.stock = ({shelf:zone=STOCK}={}) => {
  const own=EMP.owns(zone);
  if (own) originalStock({shelf:zone});
  else $("main").innerHTML = "";
  $("main").insertAdjacentHTML("afterbegin",workControls(zone));
  setChrome(C.placeLabel(zone), own ?
    `<button class="btn dark" data-act="employeeScan" data-place="${esc(zone)}">商品バーコードを読む</button><button class="btn sec" data-act="search" data-place="${esc(zone)}">検索して追加</button><button class="btn pri" data-act="submitPlace" data-place="${esc(zone)}">ストックを提出</button>` : "");
};
SCREENS.search = ({ place }) => {
  setChrome(
    `全商品から検索（${C.placeLabel(C.location(place, EMP.tier(place)))}）`,
  );
  $("main").innerHTML =
    `<input type="text" id="q" placeholder="商品名・かな・商品コード・JAN" autocomplete="off"><p class="muted">${PRACTICE ? "練習用の商品と、取得した商品マスター全体から探します。" : "棚卸開始時の商品マスター全体から探します。"}${S.offline ? "通信断中は端末に保持した範囲です。" : ""}</p><div id="qres"></div><button class="btn sec" data-act="unknownNoJan" data-place="${esc(place)}">見つからない商品を仮登録</button>`;
  $("q").oninput = () => {
    const all = C.searchItems(S.index, $("q").value, Infinity), hits = all.slice(0, 50);
    $("qres").innerHTML = (all.length > hits.length
      ? `<p class="warnbox">${num(all.length)}品が該当。先頭の50品を表示しています。ほか${num(all.length - hits.length)}品は、容量や色番などの言葉を足すと絞り込めます。</p>` : "") + (
      hits
        .map(
          (i) =>
            `<div class="card"><button class="btn sec" data-act="pickSearch" data-code="${esc(i.code)}" data-place="${esc(place)}">${esc(i.name)}（${esc(i.code)}）</button><p>${itemTags(i)} ${esc(i.unit)}・定位置 ${esc(C.placeLabel(C.location(i.shelf, i.tier)))}${i.inScope ? "" : "・棚卸しの一覧にない商品"}</p>${S.pref.showBook ? bookReference(i) : ""}${sharedHtml(i, place, EMP.tier(place))}</div>`,
        )
        .join("") ||
      ($("q").value.trim()
        ? "<p>保持している商品に該当がありません。仮登録で記録を残せます。</p>"
        : ""));
  };
};

// 今の場所とは別の棚に決まっている商品なら、その棚の名前を返す。ストックは何でも置く場所なので対象にしない。
// 棚を移ったのに前の棚のまま入れると、本来の棚の人も数えて二重になる。別置きの分は数えてよいので、止めずに知らせるだけにする。
const homeElsewhere = (item, place) =>
  item?.inScope && item.shelf !== "" && item.shelf !== place && !C.isStock(place) && !(PRACTICE && place === "練習")
    ? C.shelfLabel(item.shelf) : "";
const homeAdvice = place => place === "" ? "まだ数えていない分だけ入れてください。" : `${C.placeLabel(place)}にある分だけ入れてください。`;

// キー入力。置換対象を同じ場所・段だけに限定し、保存後の結果も表示する。
openQty = (item, place, method, janRaw, janMethod) => {
  // 入力中のシートを別の商品で置き換えない。押した商品と保存する商品を必ず一致させる。
  if (!$("sheet").classList.contains("hidden")) return;
  const tier = EMP.tier(place), session = sid();
  const stop = message => { if (message) toast(message, "error"); if (scan.active) scan.resume(); };
  if (!requireClaim(place)) return stop();
  if (recountFor(item.code, place, tier))
    return stop("再カウントの確認中です。「再カウント」画面をご利用ください");
  // 端末の写しですぐに開き、最新の記録は開いた後に反映する。
  let ids, here, overlap, batch;
  const read = () => {
    const before = ids && JSON.stringify([ids,batch]);
    batch = issuedBatch(item.code);
    ids = C.groupIds(S.view, item.code, place, tier);
    here = S.view.byKey.get(item.code + "|" + C.location(place, tier));
    overlap = groupRows(item.code).filter(g => g.place === place && g.tier !== tier && (!tier || !g.tier));
    return before !== undefined && before !== JSON.stringify([ids,batch]);
  };
  read();
  const st = { value: "", mode: batch!==undefined ? "extra" : ids.length ? "" : "add", saving: false };
  const locationLabel = C.placeLabel(C.location(place, tier));
  const home = homeElsewhere(item, place);
  openSheet(`<section class="qty-entry"><div class="q-name">${esc(item.name)}</div>
    ${home ? `<p class="warnbox"><b>${esc(home)}の商品です（今は${esc(C.placeLabel(place))}に入力中）</b><br>${esc(homeAdvice(place))}${esc(home)}を数えているときは「やめる」を押し、${esc(home)}を開きます。</p>` : ""}
    ${bookReference(item)}
    <div class="qty-meta"><span>${method === "scan" ? "読取済み · " : ""}${esc(item.code)} · ${esc(locationLabel)} · ${esc(item.unit)}</span><button id="qtyHistory">登録履歴</button></div>
    ${needsDecision(item) ? `<p class="qty-preview">${itemTags(item)} ${item.review === "accepted" ? "管理者が「入力する」と決めた商品です。" : item.review === "excluded" ? "管理者が「入力しない」と決めた商品です。また見つけた数を残すと、管理者がもう一度確認します。" : item.inScope ? "廃番の商品です。" : "棚卸しの一覧にない商品です。販売管理へ入力するかは管理者が決めます。"}</p>` : ""}
    <div id="employeeHere"></div><div id="janBox" class="hidden"></div>
    <div class="q-val" id="employeeValue" aria-live="polite">数量</div><div class="keys">${[1,2,3,4,5,6,7,8,9,0].map(n => `<button data-ekey="${n}">${n}</button>`).join("")}<button data-ekey="back" aria-label="1桁消す">⌫</button><button data-ekey="clear">消去</button></div>
    ${needsDecision(item) ? '<label class="memo-line">メモ<input type="text" id="itemMemo" maxlength="100" placeholder="任意。例：箱つぶれ、期限切れ" autocomplete="off"></label>' : ""}
    ${requestFields()}
    <p class="qty-preview" id="employeePreview"></p>
    <div class="qty-actions"><button class="btn sec" id="employeeCancel">やめる</button><button class="btn pri" id="employeeSave">数量を保存</button></div></section>`);
  const sheet = $("sheetBody").querySelector(".qty-entry");
  const isOpen = () => sheet.isConnected && !$("sheet").classList.contains("hidden");
  const requests = bindRequests(item);
  const drawHere = () => {
    const extra = batch!==undefined;
    if (extra) sheet.querySelector(".product-options").open=false;
    for (const b of sheet.querySelectorAll(".product-options,.memo-line")) b.classList.toggle("hidden",extra);
    if (extra) {
      const added=myExtras().filter(e=>e.code===item.code && e.place===place).reduce((n,e)=>n+e.qty,0);
      $("employeeHere").innerHTML = `<div class="warnbox"><b>出力済み・元の数量は固定</b><br>${batch?"新しく見つけた分だけ別枠に追加します。":"再発行待ちです。管理者に伝えてください。"}${added?"<br>この棚で自分が別枠に追加　"+num(added)+esc(item.unit):""}</div>`;
      return;
    }
    $("employeeHere").innerHTML = ids.length ? `<p class="qty-preview">この場所に ${num(here?.qty ?? 0)} ${esc(item.unit)} 登録済み</p><div class="modes"><button data-emode="replace">数え直して変更</button><button data-emode="add">見つけた分を追加</button></div>` : "";
    $("employeeHere").querySelectorAll("[data-emode]").forEach(b => {
      b.onclick = () => {
        st.mode = b.dataset.emode;
        requests.load(st.mode === "replace" ? [...S.view.active.values()].filter(e=>ids.includes(e.id)) : []);
        // 数え直しは前の記録を置き換えるため、前のメモも引き継ぐ。書き始めた後は変えない。
        const memo = $("itemMemo");
        if (memo && memo.value === (st.memo || "")) {
          st.memo = st.mode === "replace" ? [...new Set([...S.view.active.values()].filter(e => ids.includes(e.id)).sort((x, y) => (x.clientAt < y.clientAt ? -1 : 1)).flatMap(entryMemos))].join("／").slice(0, 100) : "";
          memo.value = st.memo;
        }
        $("employeeHere").querySelectorAll("[data-emode]").forEach(x => x.classList.toggle("on", x === b));
        update();
      };
    });
  };
  // 開いている間にこの商品の登録が変わったら、入力した数量は残し、登録方法だけ選び直してもらう。
  const refresh = () => {
    if (!isOpen() || sid() !== session || !read()) return false;
    st.mode = batch!==undefined ? "extra" : ids.length ? "" : "add";
    drawHere();
    update();
    return true;
  };
  $("qtyHistory").onclick = () => {
    const rows = groupRows(item.code);
    const history = rows.map(g => C.placeLabel(C.location(g.place, g.tier)) + " · " + (S.users[g.userId] || g.userId) + "　" + num(g.qty) + item.unit + (g.pending ? "（送信待ち）" : "")).join("\n");
    ask(item.name, history || "この商品はまだ登録されていません。", [{ key: "back", label: "数量入力に戻る" }]);
  };
  const update = () => {
    $("employeeValue").textContent = st.value === "" ? "数量" : st.value;
    $("employeeSave").disabled = !st.mode || st.value === "" || st.saving || (st.mode==="extra" && (!batch || Number(st.value)===0));
    $("employeeSave").textContent = st.saving ? "保存中…" : st.mode==="extra" ? "別枠に追加" : "数量を保存";
    if (st.saving) $("employeeSave").setAttribute("aria-busy","true");
    else $("employeeSave").removeAttribute("aria-busy");
    $("sheetBody").querySelectorAll("[data-ekey],[data-emode],#employeeCancel,#qtyHistory,#janBox button,.product-options input,#itemMemo")
      .forEach(control => { control.disabled = st.saving; });
    const q = Number(st.value);
    $("employeePreview").textContent = st.mode==="extra" ? (q ? `別枠に ${q} ${item.unit} を追加します。` : "見つけた分を1以上で入力してください。") : !st.mode
      ? "追加か数え直しかを選んでください。"
      : st.value === ""
        ? overlap.length ? "この棚に段の指定が重なる記録があります。「登録履歴」を確認し、別の現物だけ入力してください。" : "数量を入力。現物がないときは 0 を押してください。"
        : st.mode === "replace"
          ? `この場所の ${here?.qty || 0} ${item.unit} を ${q} ${item.unit} に変更します。他の場所は変更しません。`
          : `${q} ${item.unit} を追加し、この場所は合計 ${(here?.qty || 0) + q} ${item.unit} になります。`;
  };
  $("sheetBody")
    .querySelectorAll("[data-ekey]")
    .forEach(
      (b) =>
        (b.onclick = () => {
          const k = b.dataset.ekey;
          st.value =
            k === "clear"
              ? ""
              : k === "back"
                ? st.value.slice(0, -1)
                : (st.value === "0" ? "" : st.value) + k;
          st.value = st.value.slice(0, 5);
          update();
        }),
    );
  drawHere();
  update();
  JanReg.mount($("janBox"), item.code, place, janRaw ? { raw: janRaw, method: janMethod } : null, () => { if (!st.saving && refresh()) toast(changed); });
  const changed = "この商品の登録が更新されました。登録済みの数を見て、追加か数え直しかを確認してください。";
  $("employeeCancel").onclick = closeSheet;
  $("employeeSave").onclick = async () => {
    if (st.saving) return;
    if (st.value === "" || !st.mode)
      return toast("数量と登録方法を確認してください", "error");
    // 入力中に届いた変更（担当・再カウント・登録数）を、保存の直前にもう一度確かめる。
    if (sid() !== session) return toast("棚卸しの状態が変わりました。閉じて確認してください。", "error");
    if (!requireClaim(place)) return;
    const assignmentEpoch=EMP.assignment(place).epoch;
    if (recountFor(item.code, place, tier)) return toast("再カウントの確認中です。「再カウント」画面をご利用ください", "error");
    if (refresh()) return toast(changed, "error");
    st.saving = true;
    update();
    try {
      const q = Number(st.value);
      if (
        q >= 500 &&
        !(await confirmYes(
          "数量の確認",
          `${q} ${item.unit} です。桁と単位を確認してください。`,
          "この数で保存",
        ))
      )
        return;
      // 数量の確認を開いている間に登録が変わった場合も、確認前の内容で保存しない。
      if (refresh()) { toast(changed, "error"); return; }
      if (sid()!==session || !EMP.owns(place) || EMP.assignment(place).epoch!==assignmentEpoch) return toast("担当が変わりました。確認してください。","error");
      const productMemo=st.mode==="extra" ? "" : requests.memo([$("itemMemo")?.value.trim()]);
      if (productMemo.length>200) return toast("メモと補足を合わせて短くしてください","error");
      const entryId = C.uuid();
      const user = S.me.userId;
      const ok = st.mode==="extra" ? await addOp({
        type:"extra", sessionId:session, batchId:batch,
        entry:{id:entryId,code:item.code,place,tier,qty:q,userId:user,deviceId:S.deviceId,
          assignmentEpoch,clientAt:new Date().toISOString()}
      },true) : await saveEntry({
        entryId, keepInput: true,
        code: item.code,
        place,
        tier,
        qty: q,
        mode: st.mode,
        inputMethod: method,
        janRaw: janRaw || "",
        expectedIds: ids,
        memo: productMemo,
      });
      if (ok) {
        const total = S.view.byKey.get(item.code + "|" + C.location(place,tier))?.qty ?? q;
        const action = st.mode === "replace" ? "に変更" : "追加";
        lastQtyReceipt = { id:entryId, session, user, place, product:item.name, state:"pending",
          title:st.mode==="extra" ? `${item.name} · ${locationLabel}で別枠に${num(q)}${item.unit}追加` : `${item.name} · ${num(q)}${item.unit}${action} ／ ${locationLabel} 合計${num(total)}${item.unit}` };
        closeSheet();
        renderSaveReceipt();
      }
    } finally {
      st.saving = false;
      if (isOpen()) update();
    }
  };
  fetchState(false)
    .then(() => { if (!st.saving && refresh()) toast(changed); })
    .catch(() => { S.offline = true; renderBand(); });
};
checkPlaceThenQty = (item, place, method, janRaw) =>
  openQty(item, place, method, janRaw);
handleJan = async (raw, method, place) => {
  const hits = S.index.byJan.get(C.janKey(raw)) || [];
  if (!hits.length) return openUnknown(raw, place, method);
  let item = hits[0];
  if (hits.length > 1) {
    const k = await ask(
      "どの商品ですか？",
      "JANが重複しています。容量・色番・商品コードを確認してください。",
      hits
        .map((i) => ({ key: i.code, label: i.name + "（" + i.code + (i.discontinued ? "・廃番" : "") + (unmanaged(i) ? "・在庫管理しない" : "") + "）" }))
        .concat([{ key: "", label: "やめる" }]),
    );
    item = hits.find((i) => i.code === k);
  }
  if (item) openQty(item, place, method, raw);
  else if (scan.active) scan.resume();
};
const originalUnknown = openUnknown;
openUnknown = async (raw, place, method) => {
  if (!requireClaim(place)) { if (scan.active) scan.resume(); return; }
  const tier = EMP.tier(place);
  originalUnknown(raw, place, method);
  const h = $("sheetBody").querySelector(".q-name");
  if (h)
    h.textContent = raw ? "商品が見つかりません" : "一覧にない商品の仮登録";
  if ($("uMemo"))
    $("uMemo").placeholder = "商品名・容量・色番（JANなしは必須）";
  $("uSearch").onclick = () => {
    $("sheet").classList.add("hidden");
    scan.close();
    go("search", { place, tier, janRaw: raw, janMethod: method });
  };
  const old = $("uSave").onclick;
  $("uSave").onclick = () => {
    if (!raw && !$("uMemo").value.trim())
      return toast("商品が分かるメモを入れてください", "error");
    return old();
  };
};

// 数量入力と自動加算を同じ読取画面で切り替える。
const originalScanOpen = scan.open.bind(scan),
  originalScanClose = scan.close.bind(scan),
  originalDecode = scan.onDecode.bind(scan),
  originalResume = scan.resume.bind(scan);
const barcodeClearMs = 500;
let switchingScanner = false;
const trialIntervals = [600, 1000, 1400];
const tallyInterval = () => trialIntervals.includes(S.pref.tallyInterval) ? S.pref.tallyInterval : 1000;
function interruptFrames(settleMs = 0) {
  scan.frameEpoch = (scan.frameEpoch || 0) + 1;
  scan.feedbackAt = -Infinity;
  if (!scan.multiple) { scan.readState = ""; scan.readCode = ""; }
  scan.settleUntil = performance.now() + settleMs;
  scan.liveGate?.interrupt();
  scan.trial?.gates.forEach(g => g.interrupt());
}
function newTrial() {
  return { gates: trialIntervals.map(ms => new C.TallyGate(ms)), counts: [0,0,0], events: [],
    started: null, ended: null, lastName: "" };
}
// 試験では認識と加算を別々に記録し、読取に詰まった理由を後から確認できる。
function showReadState(state, item, now) {
  const code = item?.code || "";
  if (scan.readState === state && scan.readCode === code) return;
  scan.readState = state;
  scan.readCode = code;
  const trial = scan.mode === "trial" && scan.trial;
  if (trial && trial.started != null && trial.ended == null)
    trial.events.push([Math.round(now - trial.started), "", "", code, state]);
  renderScanner();
}
function readFeedback() {
  const name = S.index.byCode.get(scan.readCode)?.name || "";
  if (scan.readState === "JAN認識") return ["ready", "バーコードを認識 · 確認中", name];
  if (scan.readState === "同じJANを検出中") return ["ready", "同じJANを検出中", "次の箱に移るか、数量入力を選んでください。"];
  if (scan.readState === "加算済みのJAN") return ["ready", "この箱は加算済みです", name + "　次の箱のバーコードを枠の中央へ。"];
  if (scan.readState === "箱の入替を確認中") return ["ready", "次の箱を確認中", name + "　枠の中央で少し止めてください。"];
  if (scan.readState === "今回の加算") return ["ready", scan.mode==="tally" && issuedBatch(scan.readCode) ? "別枠に1個追加しました" : "1個追加しました", name];
  if (scan.readState === "商品照合不可") return ["error", "商品を特定できません", "「商品検索」で商品名・容量・色番を照合してください。"];
  return ["ready", "バーコードを探しています", "次の箱のバーコードを枠の中央へ。"];
}
scan.tallyFrame = function(codes, moved, now, frame) {
  if (!this.active || this.userPaused || this.paused || this.inspecting || EMP.busy || document.hidden ||
      now < this.settleUntil || (this.mode !== "tally" && this.mode !== "trial")) return;
  const multiple = codes.length > 1;
  if (this.multiple !== multiple) { this.multiple = multiple; renderScanner(); }
  if (multiple) {
    // 2枚の間を通過中は加算しない。箱の移動だけを追跡して、中央が1枚になるのを待つ。
    const gates = this.mode === "trial" ? this.trial.gates : [this.liveGate];
    for (const gate of gates) {
      gate.newJan = "";
      gate.observe("", moved, now, frame);
    }
    showReadState("複数のバーコード", null, now);
    return;
  }
  const raw = codes[0] || "";
  const jan = C.eanCheckOk(raw) ? C.janKey(raw) : "";
  if (jan) this.visibleJan = jan;
  const gate = this.mode === "trial" ? this.trial.gates[trialIntervals.indexOf(tallyInterval())] : this.liveGate;
  const hits = jan && S.index.byJan.get(jan);
  const item = hits?.length === 1 ? hits[0] : null;
  if (jan && (!item || jan !== gate.lastJan)) {
    showReadState(item ? "JAN認識" : "商品照合不可", item, now);
  } else if (now - (this.feedbackAt ?? -Infinity) >= 650) {
    const checking = frame?.center && gate.anchor ? gate.nextBoxAt != null : moved || now - gate.movedAt <= 2000;
    const state = !jan ? "未認識" : checking ? "箱の入替を確認中" : this.confirmedJan === jan ? "加算済みのJAN" : "同じJANを検出中";
    showReadState(state, item, now);
  }
  if (this.mode === "trial") {
    const trial = this.trial;
    if (!trial || trial.started == null || trial.ended != null) return;
    let changed = false;
    trial.gates.forEach((gate, i) => {
      if (!gate.observe(jan, moved, now, frame) || hits?.length !== 1) return;
      trial.counts[i]++;
      trial.lastName = hits[0].name;
      trial.events.push([Math.round(now - trial.started), trialIntervals[i], trial.counts[i], hits[0].code, "加算"]);
      if (trialIntervals[i] === tallyInterval()) {
        this.confirmedJan = jan;
        this.feedbackAt = now;
        showReadState("今回の加算", item, now);
        beep(true);
      }
      changed = true;
    });
    if (changed) renderScanner();
    return;
  }
  if (this.liveGate.observe(jan, moved, now, frame)) return this.recordTally(raw);
  if (!jan) this.onMiss();
  else {
    this.readySince = now;
    if (this.noRead) { this.noRead = false; renderScanner(); }
  }
};
function stopTrial() {
  if (scan.trial?.started != null && scan.trial.ended == null) scan.trial.ended = performance.now();
  scan.userPaused = true;
  interruptFrames();
  renderScanner();
}
document.addEventListener("visibilitychange", () => {
  if (!scan.active || !["tally","trial"].includes(scan.mode)) return;
  if (document.hidden) {
    if (scan.mode === "trial") stopTrial();
    else { scan.userPaused = true; interruptFrames(); renderScanner(); }
  }
});
// ズーム・ライト・再合焦の映像変化を箱の入れ替えとして扱わない。
for (const id of ["scanTorch","scanZoom","scanBox"]) {
  $(id).addEventListener("click", () => interruptFrames(800), true);
}

scan.open = async function (place) {
  if (this.active || switchingScanner || !requireClaim(place)) return;
  enableScanAudio();
  const tier = EMP.tier(place);
  switchingScanner = true;
  try {
    let saved = await kvGet(EMP.draftKey());
    if (saved?.ops.length && saved.place === place && saved.epoch !== EMP.assignment(place).epoch) {
      // 引き継ぎ前の下書きと、前の端末から届いた実数の二重計上を避ける。
      const rows = saved.rows.map(row => [row.code, S.index.byCode.get(row.code)?.name || row.code, row.qty]);
      const oldPlace = C.placeLabel(C.location(place, saved.tier));
      const choice = await ask("前の担当時に未保存の読取があります",
        oldPlace + "\n" + rows.map(([, name, qty]) => name + "　" + qty).join("\n") +
        "\n控えを保存し、計数済みの記録と現物を照合して続けてください。",
        [{key:"archive",label:"控えを保存して読取を続ける",cls:"pri"},{key:"back",label:"戻る"}]);
      if (choice !== "archive") return;
      download("棚卸し_未保存の読取_" + Date.now() + ".csv",
        C.toCsv([["商品コード","商品名","未保存の数","場所"], ...rows.map(row => [...row,oldPlace])]));
      const key = EMP.draftKey();
      await new Promise((resolve,reject) => {
        const tx = IDB.db.transaction("kv","readwrite"), store = tx.objectStore("kv");
        const request = store.get(key);
        request.onsuccess = () => {
          if (JSON.stringify(request.result) !== JSON.stringify(saved)) { tx.abort(); return; }
          store.put(saved,key + ":archive:" + C.uuid()); store.delete(key);
        };
        tx.oncomplete = resolve; tx.onabort = tx.onerror = () => reject(tx.error || new Error("下書きが変更されました"));
      });
      saved = null;
    }
    if (saved?.ops.length && (saved.place !== place || saved.tier !== tier ||
        saved.epoch !== EMP.assignment(place).epoch)) {
      const choice = await ask("前の場所に未保存の読取があります",
        C.placeLabel(C.location(saved.place, saved.tier)) + " の " + saved.ops.length + " 個を先に確認してください。",
        [{ key: "resume", label: "前の場所を開く", cls: "pri" }, { key: "back", label: "戻る" }]);
      if (choice === "resume") go(C.isStock(saved.place) ? "stock" : "shelf", { shelf: saved.place, tier: saved.tier });
      return;
    }
    EMP.draft = saved?.ops.length ? saved : {
      sessionId: sid(), userId: S.me.userId, place, tier,
      epoch: EMP.assignment(place).epoch, rows: [], ops: [],
    };
    const mode = EMP.draft.ops.length ? "tally" : "key";
    await openScanner(place, tier, mode);
  } catch {
    toast("読取画面を開けませんでした。もう一度開いてください。", "error");
  } finally {
    switchingScanner = false;
  }
};

async function openScanner(place, tier, mode) {
  scan.mode = mode;
  scan.tier = tier;
  scan.lastQuantityJan = "";
  scan.userPaused = false;
  scan.inspecting = false;
  const lastCode = EMP.draft?.ops.at(-1)?.code;
  const lastRow = mode === "tally" && EMP.draft?.rows.find(r => r.code === lastCode);
  scan.visibleJan = "";
  scan.liveGate = new C.TallyGate(tallyInterval(), lastRow ? C.janKey(lastRow.janRaw) : "");
  scan.confirmedJan = scan.liveGate.lastJan;
  scan.trial = null;
  scan.added = false;
  interruptFrames();
  scan.clearSince = null;
  scan.notice = "";
  scan.savedCount = 0;
  scan.noRead = false;
  scan.readySince = performance.now();
  const opening = originalScanOpen(place);
  renderScanner();
  await opening;
  if (scan.active) {
    scan.readySince = performance.now();
    renderScanner();
  }
}

function scannerStatus() {
  const location = scan.mode === "location";
  if (scan.camera === "starting") return ["pause", "カメラを準備しています", "許可を求められたらカメラの使用を許可してください。"];
  if (scan.camera === "error") return ["error", "カメラを使えません", location ? "閉じて棚画面の段ボタンで選べます。" : "下の「JANを手入力」、または棚画面の商品一覧から続けられます。"];
  if (location) return ["ready", "棚札QRを探しています", "棚札のQRを枠に合わせてください。"];
  if (scan.mode === "register") return scan.multiple ? ["pause", "複数のバーコードが見えています", "登録する商品のバーコード1本だけを枠に入れてください。"]
    : ["ready", "登録するバーコードを読んでいます", "商品のバーコードを枠に入れて、少し止めてください。数量には入りません。"];
  if (EMP.busy) return ["pause", "処理中", "読取内容を端末に記録しています。"];
  if (scan.mode === "trial") {
    const t = scan.trial;
    if (scan.multiple) return ["pause", "間隔テスト · バーコードを1本だけ枠に", "棚の数量には入りません。"];
    if (t.started == null) return ["pause", "間隔テスト · 棚の数量には入りません", "同じ20個で3通りの間隔を同時に比べます。"];
    if (scan.userPaused) return ["pause", "試験終了 · " + ((t.ended - t.started)/1000).toFixed(1) + "秒", "実物の個数と比べてください。結果CSVに各読取の時刻が入ります。"];
    const [state, title, hint] = readFeedback();
    return [state, "試験中 · " + title, hint];
  }
  if (scan.userPaused) return ["pause", "カメラの読取を停止中", "かざしても読み取りません。「読取を再開」を押すと続けられます。"];
  if (scan.multiple) return ["pause", "複数のバーコードが見えています", "数える商品のバーコード1本だけを枠に入れてください。"];
  if (scan.notice) return ["error", scan.notice, "JANで特定できないときは「商品検索」から続けられます。"];
  if (scan.savedCount && performance.now() < scan.savedUntil) return ["ready", scan.savedCount + "個を端末に保存しました",
    "続けるときは次の商品をかざしてください。"];
  if (scan.mode === "tally" && !scan.paused && !scan.noRead) return readFeedback();
  if (scan.paused) return ["pause", "読み取った商品を確認中", "数量を入力するか、入力画面を閉じてください。"];
  if (scan.mode === "key" && scan.lastQuantityJan)
    return ["ready", "次の商品をかざしてください", "同じJANを続けて読むときは、一度バーコードを枠から外してください。"];
  return ["ready", "バーコードを探しています",
    scan.noRead ? "1倍で、バーの左右の白い余白まで枠に入れてください。読めないときは「JANを手入力」を押せます。"
      : scan.mode === "tally" ? "次の箱を枠内で少し止めてください。" : "商品を1回かざすと数量入力が開きます。"];
}

function renderScanner() {
  if (!scan.active) return;
  renderSaveReceipt();
  const location = scan.mode === "location", register = scan.mode === "register";
  const tally = scan.mode === "tally";
  const [state, title, hint] = scannerStatus();
  $("scanner").classList.toggle("tally", tally);
  $("scanModes").classList.toggle("hidden", location || register);
  const trial = scan.mode === "trial";
  $("scanManual").classList.toggle("hidden", location || trial);
  $("scanSearch").classList.toggle("hidden", location || trial || register);
  $("scanPlace").classList.toggle("hidden", location || trial || register);
  $("scanClose").disabled = EMP.busy;
  $("scanLabel").textContent = register ? "JANを登録 · " + scan.register?.name : C.placeLabel(C.location(scan.place, scan.tier)) + (location ? " · 棚札QR" : " · 商品読取");
  $("scanState").textContent = title;
  $("scanStatus").dataset.state = state;
  $("scanInstruction").textContent = hint;
  for (const [id, selected] of [["scanKeyMode", scan.mode === "key"], ["scanTallyMode", tally], ["scanTrialMode", trial]]) {
    $(id).setAttribute("aria-pressed", String(selected));
    $(id).disabled = switchingScanner && scan.camera === "starting" || EMP.busy;
  }
  $("tallyControls").classList.toggle("hidden", !tally);
  $("trialControls").classList.toggle("hidden", !trial);
  if (trial) {
    const t = scan.trial;
    $("trialCounts").textContent = t.counts.map((n,i) => (trialIntervals[i]/1000).toFixed(1) + "秒 " + n + "個").join(" ／ ");
    $("trialRun").textContent = !scan.userPaused ? "試験を終了" : t.started == null ? "試験を開始" : "もう一度試す";
    $("trialRun").disabled = scan.camera !== "ready";
    $("trialExport").disabled = t.ended == null;
    $("tallyInterval").value = String(tallyInterval());
    $("tallyInterval").disabled = !scan.userPaused;
  }
  if (!tally) return;
  const d = EMP.draft;
  const last = S.index.byCode.get(d.ops.at(-1)?.code);
  const row = last && d.rows.find(x => x.code === last.code);
  const home = homeElsewhere(last, d.place);
  $("tallySummary").classList.toggle("warnbox", !!home);
  $("tallySummary").textContent = last
    ? (row.batchId ? "【出力後の別枠】" : "") + last.name + "　" + row.qty + "個 ／ 未保存 " + d.ops.length + "個" + (home ? "\n" + home + "の商品です。" + homeAdvice(d.place) : "")
    : "未保存 0個";
  if (last) $("tallySummary").insertAdjacentHTML("beforeend", bookReference(last));
  $("tallyNext").textContent = scan.userPaused ? "読取を再開" : "読取を止める";
  $("tallyNext").disabled = EMP.busy || scan.camera !== "ready";
  $("tallySave").textContent = d.ops.length + "個を保存";
  for (const id of ["tallySave", "tallyUndo", "tallyList"]) $(id).disabled = EMP.busy || !d.ops.length;
}

async function commitBeforeLeaving() {
  if (!EMP.draft?.ops.length) return true;
  scan.inspecting = true;
  try {
    if (!(await confirmYes("未保存の " + EMP.draft.ops.length + " 個があります",
      "保存して次の操作に進みます。", "保存して進む"))) return false;
    return await saveTally();
  } finally {
    scan.inspecting = false;
  }
}

async function selectScanMode(mode) {
  if (EMP.busy || scan.inspecting || scan.mode === mode || scan.camera === "starting") return;
  const fromTrial = scan.mode === "trial";
  if (mode === "key" && !(await commitBeforeLeaving())) return;
  const previousJan = scan.visibleJan || scan.lastQuantityJan;
  scan.confirmedJan = "";
  scan.mode = mode;
  scan.lastQuantityJan = "";
  scan.paused = false;
  scan.notice = "";
  scan.savedCount = 0;
  scan.userPaused = false;
  if (mode === "trial") { scan.trial = newTrial(); scan.userPaused = true; }
  if (mode === "tally") {
    scan.liveGate = new C.TallyGate(tallyInterval(), fromTrial ? scan.liveGate.lastJan : previousJan);
    scan.userPaused = fromTrial;
  }
  if (mode === "key") scan.lastQuantityJan = previousJan;
  scan.multiple = false;
  interruptFrames();
  scan.added = false;
  scan.clearSince = null;
  scan.readySince = performance.now();
  scan.noRead = false;
  renderScanner();
}
$("scanKeyMode").onclick = () => selectScanMode("key");
$("scanTallyMode").onclick = () => selectScanMode("tally");
$("scanTrialMode").onclick = () => selectScanMode("trial");
$("trialRun").onclick = () => {
  if (!scan.userPaused) return stopTrial();
  scan.trial = newTrial();
  scan.trial.started = performance.now();
  scan.confirmedJan = "";
  scan.userPaused = false;
  interruptFrames();
  renderScanner();
};
$("tallyInterval").onchange = e => {
  S.pref.tallyInterval = Number(e.target.value);
  savePref();
  renderScanner();
};
$("trialExport").onclick = () => {
  const t = scan.trial;
  if (!t || t.ended == null) return;
  const rows = [["経過ミリ秒","同一JAN間隔ミリ秒","加算後の個数","商品コード","読取状態"], ...t.events];
  trialIntervals.forEach((ms,i) => rows.push([Math.round(t.ended - t.started),ms,t.counts[i],"試験終了","終了"]));
  download("連続読取_間隔テスト.csv", C.toCsv(rows));
};
$("tallyNext").onclick = () => {
  interruptFrames();
  scan.userPaused = !scan.userPaused;
  if (!scan.userPaused) {
    scan.readySince = performance.now();
    scan.clearSince = null;
  }
  renderScanner();
};
$("scanPlace").onclick = async () => {
  if (EMP.busy || scan.inspecting || !(await commitBeforeLeaving())) return;
  scan.close();
  if (S.stack.at(-2)?.name === "places") back();
  else go("places");
};
$("scanSearch").onclick = async () => {
  if (EMP.busy || scan.inspecting || !(await commitBeforeLeaving())) return;
  const place = scan.place, tier = EMP.tier(place);
  scan.close();
  go("search", {place, tier});
};
$("scanClose").onclick = () => {
  if (EMP.busy || scan.inspecting) return;
  const n = ["location", "register"].includes(scan.mode) ? 0 : EMP.draft?.ops.length;
  scan.close();
  if (n) toast(n + "個の未保存分を端末に残しました。同じ場所で読取を開くと再開できます。");
};
$("tallyUndo").onclick = async () => {
  const d = EMP.draft;
  const last = d?.ops.at(-1);
  if (EMP.busy || !last) return;
  EMP.busy = true;
  try {
    const copy = structuredClone(d);
    copy.ops.pop();
    const row = copy.rows.find(x => x.code === last.code);
    if (--row.qty === 0) copy.rows = copy.rows.filter(x => x.code !== last.code);
    await persistDraft(copy);
    interruptFrames();
    scan.added = false;
    scan.clearSince = null;
    scan.notice = "直前の1個を取り消しました";
  } catch {
    scan.notice = "取消を保存できませんでした";
  } finally {
    EMP.busy = false;
    renderScanner();
  }
};
$("tallyList").onclick = async () => {
  if (EMP.busy || scan.inspecting) return;
  scan.inspecting = true;
  await ask("未保存の商品", EMP.draft.rows.map(x => {
    const item = S.index.byCode.get(x.code), home = homeElsewhere(item, EMP.draft.place);
    return (x.batchId ? "【別枠】" : "") + (item?.name || x.code) + (home ? "（" + home + "の商品）" : "") + " × " + x.qty;
  }).join("\n"),
    [{ key: "back", label: "読取画面へ戻る" }]);
  scan.inspecting = false;
  interruptFrames();
};
$("tallySave").onclick = () => saveTally();
$("scanManual").onclick = () => {
  if (EMP.busy || scan.inspecting) return;
  scan.paused = true;
  renderScanner();
  openManualJan(scan.place, code => {
    if (scan.mode === "register") return JanReg.decoded(code, true);
    if (scan.mode === "tally") {
      scan.paused = false;
      scan.onDecode(code, true);
    } else handleJan(code, "manual_jan", scan.place);
  });
};
scan.onMiss = function () {
  if (this.mode === "register") return JanReg.missed();
  if (!this.active || this.mode === "location" || this.inspecting || this.userPaused || EMP.busy) return;
  const now = performance.now();
  if (this.mode === "key" && this.lastQuantityJan && !this.paused) {
    this.clearSince ??= now;
    if (now - this.clearSince < barcodeClearMs) return;
    this.lastQuantityJan = "";
    this.visibleJan = "";
    this.last.t = 0;
    this.readySince = now;
    renderScanner();
  } else if (!this.noRead && !this.paused && now - this.readySince >= 4500) {
    this.noRead = true;
    renderScanner();
  }
};
async function persistDraft(d) {
  await kvPut(EMP.draftKey(), d);
  EMP.draft = d;
  scheduleSync();
}
scan.onDecode = async function (text, manual = false) {
  if (this.mode === "register") return JanReg.decoded(text, false);
  if (this.mode === "location") {
    if (this.paused || !this.active) return;
    this.paused = true;
    const raw = String(text).trim();
    const match = /^STLOC\|([^|]+)\|(\d{3})$/.exec(raw);
    const place = match ? match[1] : raw.slice(0, -3).replace(/-$/, ""),
      tier = match ? match[2] : raw.slice(-3);
    if (!/^\d{3}$/.test(tier) || !S.shelves.some(s => s.inScope && s.shelf === place)) {
      beep(false);
      await ask(
        "この棚札から場所を設定できません",
        "今回の対象棚のQRを読むか、棚画面で場所を選んでください。",
        [{ key: "ok", label: "確認した" }],
      );
      this.paused = false;
      return;
    }
    if (place === this.place) cur().params.tier = tier;
    else go("shelf", { shelf: place, tier });
    beep(true);
    this.close();
    toast(C.placeLabel(C.location(place, tier)) + " の棚札を確認しました");
    return;
  }
  if (this.mode === "trial") return;
  if (this.mode !== "tally") {
    if (!this.active || this.paused || !C.eanCheckOk(text)) return;
    this.clearSince = null;
    const jan = C.janKey(text);
    if (jan === this.lastQuantityJan) return;
    originalDecode(text);
    if (this.paused) {
      this.lastQuantityJan = jan;
      this.visibleJan = jan;
      this.noRead = false;
      renderScanner();
    }
    return;
  }
  if (manual) return this.recordTally(text, true);
  return this.tallyFrame([text], false, performance.now());
};
scan.recordTally = async function (text, manual = false) {
  if (!this.active || this.mode !== "tally" || this.inspecting || EMP.busy) return;
  const raw = C.digits(text);
  if (!C.eanCheckOk(raw)) return;
  this.clearSince = null;
  if (!manual && (this.userPaused || this.paused || document.hidden)) return;
  if (manual) {
    this.visibleJan = this.liveGate.lastJan = C.janKey(raw);
    this.liveGate.acceptedAt = performance.now();
    interruptFrames();
  }
  this.added = false;
  this.noRead = false;
  this.notice = "";
  this.savedCount = 0;
  EMP.busy = true;
  renderScanner();
  try {
    const hits = S.index.byJan.get(C.janKey(raw)) || [];
    if (hits.length !== 1) {
      beep(false);
      this.notice = hits.length ? "同じJANに複数の商品があります。「商品検索」で色番・容量を確認してください。"
        : "JAN " + raw + " は未登録です。「商品検索」で探すか、仮登録してください。";
      return;
    }
    const item = hits[0],
      d = structuredClone(EMP.draft);
    if (recountFor(item.code, d.place, d.tier)) {
      beep(false);
      this.notice = "再カウント確認中の商品のため加算していません";
      return;
    }
    let row = d.rows.find((x) => x.code === item.code);
    const batchId = issuedBatch(item.code);
    if (batchId==="" || (row && row.batchId!==batchId)) {
      beep(false); this.notice="発行状況が変わりました。加算していません。下書きを確認してください。"; return;
    }
    if (!row) {
      const ids = C.groupIds(S.view, item.code, d.place, d.tier);
      const prior = groupRows(item.code).filter(g => g.place === d.place && (g.tier === d.tier || !g.tier || !d.tier));
      if (prior.length) interruptFrames();
      if (
        prior.length &&
        !(await confirmYes(
          "登録済みの場所を確認",
          item.name +
            "\n" +
            prior
              .map(
                (g) =>
                  C.placeLabel(C.location(g.place, g.tier)) +
                  "・" +
                  (S.users[g.userId] || g.userId) +
                  "・" +
                  g.qty +
                  " " +
                  item.unit,
              )
              .join("\n") +
            "\n今数える場所は " +
            C.placeLabel(C.location(d.place, d.tier)) +
            " です。まだ数えていない別の現物ですか？",
          "この場所の未計数分を登録",
        ))
      ) {
        this.notice = "数量に加えていません";
        return;
      }
      row = {
        id: C.uuid(),
        code: item.code, batchId,
        janRaw: raw,
        qty: 0,
        expectedIds: ids,
      };
      d.rows.push(row);
    }
    if (row.qty >= 99999) {
      this.notice = "数量の上限です。ここまでの読取を保存してください。";
      return;
    }
    row.qty++;
    d.ops.push({ code: item.code });
    await persistDraft(d);
    this.added = true;
    this.confirmedJan = C.janKey(raw);
    this.liveGate.acceptedAt = this.feedbackAt = performance.now();
    showReadState("今回の加算", item, this.feedbackAt);
    beep(true);
  } catch (e) {
    beep(false);
    this.notice = "端末に保存できず、この読取は加えていません";
  } finally {
    EMP.busy = false;
    renderScanner();
  }
};
scan.resume = function () {
  originalResume();
  this.readySince = performance.now();
  this.noRead = false;
  renderScanner();
};
scan.close = function () {
  this.paused = true;
  originalScanClose();
  this.register?.resolve(null);  // JANの読み取りを途中で閉じたら、数量の入力画面へ戻る
};
async function saveTally() {
  if (EMP.busy) return false;
  EMP.busy = true;
  scan.paused = true;
  try {
    const d = EMP.draft;
    if (!d?.rows.length) return false;
    const a = EMP.assignment(d.place);
    if (!a || a.epoch !== d.epoch || !EMP.owns(d.place)) {
      toast(
        "担当が変わっています。下書きを管理者へ引き継いでください",
        "error",
      );
      return false;
    }
    const ops = d.rows.map((x) => ({
      k: opKey(),
      createdAt: Date.now(),
      userId: S.me.userId,
      type: x.batchId ? "extra" : "put", batchId:x.batchId,
      sessionId: sid(),
      entry: {
        id: x.id,
        kind: "item",
        code: x.code,
        janRaw: x.janRaw,
        place: d.place,
        tier: d.tier,
        mode: "add",
        qty: x.qty,
        inputMethod: "scan",
        memo: "連続スキャン",
        deviceId: S.deviceId,
        clientAt: new Date().toISOString(),
        userId: S.me.userId,
        expectedIds: x.expectedIds,
        assignmentEpoch: d.epoch,
        voided: false,
      },
    }));
    // 下書きの削除と送信待ちへの移動を同じ取引で行い、途中失敗による欠落を防ぐ。
    await new Promise((resolve, reject) => {
      const t = IDB.db.transaction(["kv", "outbox"], "readwrite");
      for (const o of ops) t.objectStore("outbox").put(o);
      t.objectStore("kv").delete(EMP.draftKey());
      t.oncomplete = resolve;
      t.onerror = () => reject(t.error);
      t.onabort = () => reject(t.error);
    });
    S.ops.push(...ops);
    scheduleSync();
    EMP.draft = { ...d, rows: [], ops: [] };
    rebuildView();
    scan.savedCount = d.ops.length;
    scan.savedUntil = performance.now() + 1600;
    scan.readySince = performance.now();
    scan.noRead = false;
    setTimeout(() => { if (scan.active) renderScanner(); }, 1650);
    scan.notice = "";
    scan.added = false;
    scan.paused = false;
    interruptFrames();
    flush();
    toast("今回分を端末に保存しました。送信状態を確認してください。");
    return true;
  } catch (e) {
    toast("保存できませんでした。読取下書きは残っています。", "error");
    return false;
  } finally {
    EMP.busy = false;
    scan.paused = false;
    renderScanner();
  }
}

// 管理者の確認と、独立した再カウントの作業画面。
const recountCard = r => `<div class="card"><b>${esc(S.index.byCode.get(r.code)?.name || r.code)}</b><p>${esc(C.placeLabel(C.location(r.place, r.tier)))}・${esc(r.reason)}・${esc(recountStatus[r.state] || r.state)}</p>${r.state === "open" && r.assignee === S.me.userId ? `<button class="btn pri" data-act="saveRecount" data-id="${esc(r.id)}">現物を数えて入力</button>` : ""}${isAdmin() && ["open", "counted"].includes(r.state) ? `<p>担当：${esc(S.employee.users.find((u) => u.id === r.assignee)?.name || r.assignee)}／再カウント ${r.qty == null ? "未入力" : num(r.qty)}</p>${r.state === "counted" ? `<button class="btn pri" data-act="adoptRecount" data-id="${esc(r.id)}">この場所の数量として採用</button>` : ""}<button class="btn sec" data-act="dismissRecount" data-id="${esc(r.id)}">初回を維持して確認を終える</button>` : ""}</div>`;
SCREENS.employeeTasks = () => {
  setChrome(isAdmin() ? "発見品・担当・再カウント" : "再カウント");
  // 次に自分が動く分を先に出す。社員は頼まれて数える分、管理者は結果が届いて採用を決める分。
  const rank = r => (isAdmin() ? ["counted", "open"] : ["open", "counted"]).indexOf(r.state) + 1 || 3;
  const recounts = [...S.employee.recounts].sort((x, y) => rank(x) - rank(y));
  const recountBox = (title, rows, note = "") => `<div class="card"><h2>${title}</h2>${note}${rows.map(recountCard).join("") || "<p>依頼はありません。</p>"}</div>`;
  const refresh = '<button class="btn sec" data-act="refreshEmployeeTasks">最新情報を更新</button>';
  if (!isAdmin()) {
    $("main").innerHTML = refresh + recountBox("再カウント", recounts);
    return;
  }
  const active = recounts.filter(r => rank(r) < 3), counted = active.filter(r => r.state === "counted").length;
  let h = `<div class="card"><h2>廃番・管理外の発見品</h2><p>確認待ち　<b>${S.employee.reviews.length} 品</b></p><button class="btn sec" data-act="foundList" data-id="${esc(sid())}">一覧を開いて、入力するか決める</button></div>`;
  h += `<div class="card"><h2>不明品</h2>${
    [...S.view.active.values()]
      .filter((e) => e.kind === "unknown")
      .map(
        (e) =>
          `<p>${esc(e.janRaw || "JANなし")} ${esc(e.memo)}・${esc(C.placeLabel(C.location(e.place, e.tier)))}・${esc(S.users[e.userId] || e.userId)} ${num(e.qty)}個<button class="btn sec sm" data-act="resolveUnknown" data-id="${esc(e.id)}">商品へ紐付け／除外</button></p>`,
      )
      .join("") || "<p>ありません。</p>"
  }</div>`;
  h += `<div class="card"><h2>重複・遅延記録の確認</h2>${S.employee.conflicts.map((c) => `<p>${esc(c.userId)}・${esc(c.payload.code || c.payload.memo || c.payload.janRaw)}・${esc(C.placeLabel(C.location(c.payload.place, c.payload.tier)))}・${num(c.payload.qty)} ${esc(errText(c.reason))}<button class="btn sec sm" data-act="resolveConflict" data-id="${esc(c.entryId)}">照合して処理済みにする</button></p>`).join("") || "<p>ありません。</p>"}</div>`;
  // 決まった棚と違う棚で見つかった商品だけを並べる。計数済みの全商品を並べると、確認したい商品が埋もれる。
  const strayCodes = new Set([...S.view.active.values()]
    .filter(e => e.kind === "item" && e.qty > 0 && homeElsewhere(S.index.byCode.get(e.code), e.place)).map(e => e.code));
  const stray = S.index.list.filter(i => strayCodes.has(i.code));
  h += `<div class="card"><h2>別置き・再確認　${num(stray.length)}品</h2><p class="muted">決まった棚と違う棚で見つかった商品です。その分も合計に入っています。動かすのは、棚卸しを確定した後です。ほかの商品の再カウントは、「進捗・差異」で商品を押して依頼します。</p>${
    stray.map(i => `<details><summary>${esc(i.name)}（${esc(C.shelfLabel(i.shelf))}の商品・記録 ${groupRows(i.code).length}件）</summary>${sharedHtml(i, "", "", true)}</details>`).join("") || "<p>ありません。</p>"}</div>`;
  if (active.length < recounts.length || !recounts.length) h += recountBox(recounts.length ? "再カウント（確認済み）" : "再カウント", recounts.slice(active.length));
  $("main").innerHTML = refresh + reopenedPanel() +
    (active.length ? recountBox("再カウント", active, `<p>結果の確認待ち　<b>${num(counted)}件</b>　数え直し中 ${num(active.length - counted)}件</p>`) : "") +
    teamPanel() + noShelfPanel() + h;
};
// 再カウントの採用・不明品の紐付けだけで未提出に戻った場所。本人がいなくても管理者が提出へ戻せる。
const reopenedPlaces = () => S.employee.assignments.filter(a => a.reopened && !a.submitted);
function reopenedPanel() {
  const rows = isAdmin() ? reopenedPlaces() : [];
  return rows.length ? `<div class="warnbox"><b>確認の処理で未提出に戻った場所</b>${rows.map(a =>
    `<p>${esc(C.placeLabel(a.place))}（${esc(a.name)}さんが提出済みだった場所）<button class="btn pri sm" data-act="adminSubmit" data-place="${esc(a.place)}">管理者が再提出する</button></p>`).join("")}</div>` : "";
}
// 棚番なしの残り。帳簿が0以下の品だけをまとめて0個にできる。帳簿がある品・読めない品は1品ずつ確認する。
function noShelfLeft() {
  const left = S.index.list.filter(i => i.shelf === "" && i.inScope && i.review === "normal" && !C.isCounted(i, S.view));
  const zero = left.filter(i => i.book != null && i.book <= 0);
  return { zero, check: left.filter(i => !zero.includes(i)) };
}
const otherPlacesPending = () => S.shelves.filter(s => s.inScope && s.shelf !== "").map(s => s.shelf)
  .concat(C.zones(S.session.stockZones)).filter(p => !EMP.assignment(p)?.submitted);
function noShelfPanel() {
  if (!isAdmin() || !S.shelves.some(s => s.shelf === "" && s.inScope)) return "";
  const { zero, check } = noShelfLeft(), pending = otherPlacesPending().length;
  if (!zero.length && !check.length) return "";
  const names = list => `<details><summary>商品を表示</summary>${list.map(i => `<p>${esc(i.code)} ${esc(i.name)}　帳簿 ${i.book == null ? "不明" : num(i.book)}</p>`).join("")}</details>`;
  return `<div class="card"><h2>棚番なしの残り</h2>
    ${zero.length ? `<p>帳簿が0以下で、どこにも記録がない　<b>${num(zero.length)}品</b></p>${names(zero)}
      <button class="btn pri" data-act="zeroNoShelf" ${pending ? "disabled" : ""}>${num(zero.length)}品をまとめて0個にする</button>
      ${pending ? `<p class="muted">ほかの場所がすべて提出されると押せます（未提出 ${pending}か所）。</p>` : ""}` : ""}
    ${check.length ? `<p>帳簿に在庫があるか、在庫数を読めない　<b>${num(check.length)}品</b>。「棚番なし」を担当して、1品ずつ現物を確認してください。</p>${names(check)}` : ""}</div>`;
}
// 管理者だけが見る最終受信値。未参加とオフラインを「0件」と誤認させない。
const syncProblem = t => !!(t.waiting || t.failed || t.drafts);
function syncLine(t) {
  const user=S.employee.users.find(u=>u.id===t.userId);
  return (user?.name||t.userId)+"（"+t.deviceId.slice(-5)+"） 未送信 "+t.waiting+"件・送信失敗 "+t.failed+"件・下書き "+t.drafts+"個";
}
function syncSnapshot(){
  return Object.fromEntries((S.employee.sync||[]).filter(syncProblem).map(t=>[t.userId+"/"+t.deviceId,[t.waiting,t.failed,t.drafts]]));
}
function teamPanel(){
  if (!isAdmin()) return "";
  const rows=S.employee.sync||[], reports=new Set(rows.map(t=>t.userId));
  const missing=S.employee.users.filter(u=>!reports.has(u.id));
  const trouble=rows.filter(syncProblem).length;
  const stale=rows.filter(t=>t.stale).length;
  const unverified=S.index.list.filter(i=>i.inScope && i.shelf!=="" && i.review==="normal" &&
    C.isCounted(i,S.view) && !C.isCounted(i,S.view,i.shelf));
  return `<div class="card">
    <h2>端末の同期状況</h2><p>報告あり ${reports.size}人・${rows.length}台　要確認 ${trouble}台　更新待ち ${stale}台</p>
    <p class="muted">最後に受信した件数です。通信が切れた後の入力は見えません。90秒以上経過した端末は本人に確認してください。</p>
    ${rows.map(t=>`<div class="${syncProblem(t)||t.stale?'warnbox':'row'}"><div>${esc(syncLine(t))}<div class="sub">${t.stale?'更新待ち・':''}最終受信 ${esc(C.fmtJst(t.seen))}</div></div></div>`).join("")}
    ${missing.length?`<details><summary>報告なし ${missing.length}人（参加対象外を含む）</summary><p>${esc(missing.map(u=>u.name).join("、"))}</p></details>`:""}
    <button class="btn sec sm" data-act="refreshTeam">最新の状況を確認</button></div>
    ${unverified.length?`<div class="warnbox"><b>別置きのみ・定位置未確認 ${unverified.length}品</b>
      <p>各棚の現物を確認し、なければ0個を記録してください。</p>
      <details><summary>該当商品を表示</summary>${unverified.map(i=>`<p>${esc(C.shelfLabel(i.shelf))}　${esc(i.code)} ${esc(i.name)}</p>`).join("")}</details></div>`:""}`;
}
ACT.refreshTeam=async (_,button)=>{
  button.disabled=true; button.textContent="確認中…";
  try { await fetchState(false); render(); toast("状況を更新しました"); }
  catch { toast("更新できません。通信を確認してください","error"); }
  finally {button.disabled=false; button.textContent="最新の状況を確認";}
};
const originalCloseScreen = SCREENS.close;
SCREENS.close = () => {
  originalCloseScreen();
  const places = S.shelves
    .filter((s) => s.inScope)
    .map((s) => s.shelf)
    .concat(C.zones(S.session.stockZones));
  const pending = places.filter((p) => !EMP.assignment(p)?.submitted);
  const unresolved =
    S.employee.reviews.length +
    S.employee.conflicts.length +
    S.employee.recounts.filter((r) => ["open", "counted"].includes(r.state))
      .length +
    [...S.view.active.values()].filter((e) => e.kind === "unknown").length;
  $("main").insertAdjacentHTML(
    "afterbegin",
    `<div class="card"><b>全担当の提出確認</b><p>${pending.length ? "未提出：" + esc(pending.map(C.placeLabel).join("、")) : "すべての担当場所が送信済みとして提出されています。"}</p><p>未解決の確認事項：${unresolved}</p><button class="btn sec" data-act="employeeTasks">確認画面へ</button><button class="btn sec" data-act="goReport">帳簿との差異を見る</button></div>${reopenedPanel()}${noShelfPanel()}${teamPanel()}`,
  );
  if (
    pending.length ||
    unresolved ||
    myRejected().some((o) => o.sessionId === sid())
  ) {
    const b = $("bottomInner").querySelector('[data-act="doClose"]');
    if (b) b.disabled = true;
  }
};
Object.assign(ACT, {
  discontinueList: async d => {
    go("discontinue", { sessionId: d.id });
    if (d.id === sid()) {
      await fetchState(false).catch(() => {});
      if (cur().name === "discontinue" && cur().params.sessionId === d.id) render();
    }
  },
  foundList: async d => {
    go("found", { sessionId: d.id });
    if (d.id === sid()) {
      await fetchState(false).catch(() => {});
      if (cur().name === "found" && cur().params.sessionId === d.id) render();
    }
  },
  retryRecords: render,
  undo: async d => {
    const e = S.view.active.get(d.id);
    if (!e || S.session?.status !== "counting") return render();
    const guide = voidGuide(e);
    if (guide) {
      const next = await ask(guide.title, guide.text, guide.fix
        ? [{ key: "fix", label: "修正する", cls: "pri" }, { key: "back", label: "やめる" }] : [{ key: "back", label: "閉じる" }]);
      return next === "fix" ? ACT.editMyEntry(d) : undefined;
    }
    if (await voidEntry(d.id)) toast("取り消しました");
    render();
  },
  editMyEntry: async d => {
    const e = S.view.active.get(d.id);
    if (issuedBatch(e?.code)!==undefined) return toast(errText("SALES_FROZEN"), "error");
    if (!e || e.userId !== S.me.userId || S.session?.status !== "counting") return toast("この記録は修正できません", "error");
    let a = EMP.assignment(e.place);
    if (!a || a.userId !== S.me.userId || a.deviceId !== S.deviceId) {
      if (!(await ensureClaim(e.place))) return;
      a = EMP.assignment(e.place);
    }
    if (recountFor(e.code,e.place,e.tier)) return toast("再カウントの確認中です", "error");
    const item = S.index.byCode.get(e.code);
    openSheet(`<form id="correctForm" class="qty-entry"><div class="q-name">${esc(item?.name || e.memo || e.janRaw || "未登録商品")}</div>
      ${bookReference(item)}
      <div>${esc(C.placeLabel(C.location(e.place,e.tier)))}　登録数量 ${num(e.qty)} ${esc(item?.unit || "")}</div>
      <label for="correctQty">修正後の数量</label><input id="correctQty" type="text" inputmode="numeric" pattern="[0-9]{1,5}" maxlength="5" required value="${e.qty}">
      ${e.kind==="item" ? requestFields() : ""}
      ${a.submitted ? "<p>修正するとこの棚は作業中に戻ります。確認後に再提出してください。</p>" : ""}
      <div class="qty-actions"><button type="button" class="btn sec" id="cancelCorrection">やめる</button><button class="btn pri" id="submitCorrection">修正を保存</button></div></form>`);
    const field = $("correctQty"), save = $("submitCorrection");
    const requests=e.kind==="item" ? bindRequests(item,[e],()=>update()) : null;
    const editedMemo=()=>requests ? requests.memo(baseLines(e)) : e.memo;
    const update = () => {
      const valid = /^[0-9]{1,5}$/.test(field.value);
      save.disabled = !valid || (Number(field.value) === e.qty && editedMemo() === e.memo);
    };
    $("cancelCorrection").onclick = closeSheet;
    field.oninput = update;
    update();
    field.focus(); field.select();
    let saving = false;
    $("correctForm").onsubmit = async ev => {
      ev.preventDefault();
      if (save.disabled || saving) return;
      if (!S.view.active.has(e.id)) return toast(errText("COUNT_CHANGED"), "error");
      const entry = { ...e, id: C.uuid(), qty: Number(field.value), memo: editedMemo() };
      if (entry.memo.length > 200) return toast("メモが長いため依頼を追加できません", "error");
      saving = true;
      save.disabled = true;
      const ok = await addOp({ type: "correct", productEdit: !!requests, entryId: e.id, entry, sessionId: sid(), deviceId: S.deviceId, assignmentEpoch: a.epoch });
      if (ok) { closeSheet(); toast("修正を端末に保存しました"); }
      else { saving = false; update(); }
    };
  },
  selectShelfTier: (d) => {
    cur().params.tier = d.tier;
    render();
  },
  scanLocation: async (d) => {
    if (scan.active || !requireClaim(d.place)) return;
    await openScanner(d.place, EMP.tier(d.place), "location");
  },
  refreshEmployeeTasks: async () => {
    await reloadEmployee();
    render();
  },
  employeeTasks: async () => {
    await fetchState(false);
    go("employeeTasks");
  },
  claimPlace: async (d) => {
    if (await ensureClaim(d.place)) render();
  },
  resumeOwnPlace: async d => {
    const a = EMP.assignment(d.place);
    if (!a || a.userId !== S.me.userId || a.submitted || String(a.epoch) !== d.epoch) return render();
    if (!navigator.onLine) return toast("続きを開くには通信が必要です。電波が戻ってから押してください。","error");
    if (!(await confirmYes("この端末で続きを数えますか？",
      "同期済みの数量から再開します。前の画面でまだ数えている場合は先に保存・送信してください。切替後はこの画面で入力します。",
      "この端末で再開"))) return;
    // 同じブラウザで閉じたタブの送信待ちを先に届ける。
    if (!(await ensureFlushed(10000, op => C.pendingHere(op,d.place,S.server))))
      return toast("この棚に未送信の記録があります。送信後にもう一度押してください。","error");
    const draft = await kvGet(EMP.draftKey());
    if (draft?.ops.length && draft.place===d.place && draft.epoch===a.epoch &&
        !(await confirmYes("未保存の読取が "+draft.ops.length+" 個あります",
          "元のタブで保存できる場合は戻ってください。元の画面が使えない場合は切替後にバーコード読取を開き、前回の下書きをCSVに控えてから現物と照合してください。自動加算はしません。","切り替えて照合する"))) return;
    const resumed = await employeeAction("resumeOwn",{place:d.place,assignmentEpoch:a.epoch});
    await fetchState(false);
    if (resumed && EMP.owns(d.place)) toast(C.placeLabel(d.place) + "の続きをこの端末で開きました");
  },
  forceReleasePlace: async d => {
    const a = EMP.assignment(d.place);
    if (!isAdmin() || !a || a.submitted || String(a.epoch) !== d.epoch) return render();
    if (!navigator.onLine) return toast("担当の解除には通信が必要です。電波が戻ってから押してください。","error");
    const label = C.placeLabel(d.place);
    const answer = await ask(`${a.name}さんの担当を解除しますか？`,
      `${label}は未提出です。同期済みの記録は残り、別の担当者が続きを数えられます。${a.name}さんの端末に未送信の記録があっても数量には入りません。理由を入力してください。`,
      [{ key: "yes", label: "担当を解除する", cls: "danger" }, { key: "no", label: "やめる" }],
      { placeholder: "例：早退した・端末が故障した" });
    if (!answer || answer.key !== "yes") return;
    if (!answer.value) return toast("解除の理由を入力してください","error");
    // 確認中に本人が提出・解除していないか、最新の担当を取り直してから送る。
    await fetchState(false);
    const now = EMP.assignment(d.place);
    if (!now || now.submitted || now.epoch !== a.epoch) { render(); return toast("担当が変わりました。最新の状態を確認してください。","error"); }
    const result = await employeeAction("forceRelease", { place: d.place, assignmentEpoch: a.epoch, reason: answer.value.slice(0, 200) });
    await fetchState(false);
    if (result) toast(`${label}の担当を解除しました`);
    render();
  },
  addFrozenExtra: d => {
    const i=S.index.byCode.get(d.code);
    if (i && EMP.owns(d.place) && issuedBatch(d.code)) return openQty(i,d.place,"list");
  },
  tapEmployeeItem: (d) => {
    if (issuedBatch(d.code)!==undefined) return toast(errText("SALES_FROZEN"));
    const i = S.index.byCode.get(d.code);
    if (i) return openQty(i, d.place, "list");
  },
  tapItem: (d) => {
    const i = S.index.byCode.get(d.code);
    if (i) return openQty(i, cur().params.shelf, "list");
  },
  pickSearch: (d) => {
    const i = S.index.byCode.get(d.code);
    if (i) return openQty(i, d.place, "search", cur().params.janRaw, cur().params.janMethod);
  },
  employeeScan: (d) => scan.open(d.place),
  scan: (d) => scan.open(d.place),
  search: (d) =>
    go("search", {
      place: d.place,
      tier: EMP.tier(d.place),
    }),
  unknownNoJan: (d) => openUnknown(cur().params.janRaw || "", d.place, "search"),
  back: () => back(),
  leavePlace: () => { S.stack = [{ name: "home" }, { name: "places" }]; render(); window.scrollTo(0, 0); },
  openZeroRest: d => go("zeroRest", { place: d.place }),
  doZeroRest: async (d, button) => {
    const { keep } = cur().params, session = sid();
    const targets = () => restItems(d.place).filter(i => !keep.has(i.code));
    const n = targets().length;
    if (button.disabled || !n || !requireClaim(d.place)) return;
    if (!(await confirmYes(n + "品を0個にしますか？", C.placeLabel(d.place) + "の現物を見て、1つもなかった商品だけですか？", n + "品を0個にする", "danger"))) return;
    if (sid() !== session || cur().name !== "zeroRest" || !requireClaim(d.place)) return;
    button.disabled = true; button.textContent = "保存中…";
    let saved = 0;
    for (const i of targets()) {
      if (recountFor(i.code, d.place, "")) continue;
      if (!(await saveEntry({ code: i.code, place: d.place, tier: "", qty: 0, mode: "add", inputMethod: "list", memo: ZERO_REST_MEMO }))) break;
      saved++;
    }
    if (cur().name === "zeroRest") back();
    toast(saved + "品を0個にしました" + (restItems(d.place).length ? "。残りの商品に数を入れてください" : "。「棚を提出」を押すと、この棚は終わりです"));
  },
  goStockSplit: () => go("stockSplit"),
  saveZones: async (_, button) => {
    const n = Number($("stockZones").value);
    if (n === (S.session.stockZones || 1)) return back();
    button.disabled = true;
    try {
      if (!(await employeeAction("setZones", { stockZones: n }))) return;
      await fetchState(false);
      if (cur().name === "stockSplit") back();
      toast("ストックは「" + zonesText(n) + "」に変えました");
    } catch { toast("通信できません。電波の届く場所でもう一度押してください", "error"); }
    finally { button.disabled = false; }
  },
  releasePlace: async (d, button) => {
    if (button.disabled || !EMP.owns(d.place)) return;
    button.disabled = true;
    const sessionId = sid();
    const epoch = EMP.assignment(d.place).epoch;
    const sameAssignment = () => sid() === sessionId && EMP.owns(d.place) && EMP.assignment(d.place).epoch === epoch;
    const applies = op => {
      const place = op.entry?.place ?? S.server.get(op.entryId)?.place;
      return op.sessionId === sessionId && (place == null || place === d.place);
    };
    try {
      if (!navigator.onLine) return toast("担当を外すには通信が必要です。記録と担当は端末に残っています。", "error");
      const draft = await kvGet(EMP.draftKey());
      if (draft?.place === d.place && draft.ops.length) {
        if (!sameAssignment() || draft.epoch !== epoch) return toast("下書きの担当情報を確認してください", "error");
        if (!(await confirmYes("未保存の読取が " + draft.ops.length + " 個あります", "読み取った分を保存して、次の人に引き継ぎます。", "保存して担当を外す"))) return;
        EMP.draft = draft;
        if (!(await saveTally())) return;
      }
      if (!(await ensureFlushed(10000, applies)) || myRejected().some(applies))
        return toast("この棚の送信が完了していません。上の送信状況を確認し、もう一度「担当を外す」を押してください。", "error");
      if (!sameAssignment()) return toast("担当が変わりました。棚の一覧を確認してください。", "error");
      if (S.teamReady && !(await publishSync())) return toast("同期状況を送れません。電波を確認してください。","error");
      const result = await employeeAction("release", {place: d.place, assignmentEpoch: epoch});
      if (!result) { await fetchState(false); render(); return; }
      if (cur().name === "shelf" && cur().params.shelf === d.place || cur().name === "stock" && d.place === (cur().params.shelf ?? STOCK)) back();
      else render();
      toast(C.placeLabel(d.place) + "の担当を外しました。まだ数えていない商品はそのままです。");
      await fetchState(false);
    } catch {
      toast("担当状況を確認できません。通信が戻ったら棚一覧で担当者を確認してください。", "error");
    } finally { button.disabled = false; }
  },
  submitPlace: async (d) => {
    const a = EMP.assignment(d.place);
    if (!a || a.userId !== S.me.userId || a.deviceId !== S.deviceId)
      return toast("担当を開始した端末から提出してください", "error");
    const draft = await kvGet(EMP.draftKey());
    if (draft?.ops.length)
      return toast("連続スキャンの下書きを先に保存してください", "error");
    if (
      !(await ensureFlushed(10000)) ||
      myRejected().some((o) => o.sessionId === sid())
    )
      return toast("未送信・送れなかった記録を確認してください", "error");
    if (S.teamReady && !(await publishSync())) return toast("同期状況を送れません。電波を確認してください。","error");
    await fetchState(false);
    if (!EMP.owns(d.place) || EMP.assignment(d.place).epoch !== a.epoch)
      return toast("担当が変わりました。再確認してください。","error");
    if (!C.isStock(d.place)) {
      const left = restItems(d.place);
      if (left.length) {
        const next = await ask("まだ数えていない商品が "+left.length+"品 あります",
          left.slice(0,5).map(i=>i.code+" "+i.name).join("\n")+(left.length > 5 ? "\nほか "+(left.length-5)+"品" : "")+
          "\n\n提出は、全部の商品に数を入れてからです。数えた分は残っているので、途中のままほかの棚へ移っても大丈夫です。"+
          (d.place ? "" : "\nほかの棚で数えた商品は、もう一度入れないでください。"),
          [{key:"ok",label:"続きを数える",cls:"pri"},
           {key:"leave",label:"ほかの棚へ移る（続きはあとで）"},
           ...(canZeroRest(d.place) ? [{key:"zero",label:"残りはこの棚にない（まとめて0個）"}] : [])]);
        if (next === "leave") ACT.leavePlace();
        else if (next === "zero") go("zeroRest", { place: d.place });
        else document.querySelector(".shelf-progress")?.scrollIntoView();
        return;
      }
    }
    if (
      !(await confirmYes(
        "現物の確認と提出",
        (!S.session.requireHome && d.place && !C.isStock(d.place) && S.index.list.some(i => i.inScope && i.shelf === d.place && C.isCounted(i,S.view) && !C.isCounted(i,S.view,d.place))
          ? "他の棚だけに記録がある対象品があります。この棚にもあれば戻って追加してください。 " : "") +
          (C.isStock(d.place) ? C.placeLabel(d.place)+"の全範囲を確認しましたか？ 記録 "+[...S.view.active.values()].filter(e=>e.place===d.place).length+"件。何もない場所でも、現物を見てから提出してください。" : "棚の奥・上・足元を確認しましたか？　途中で交代するときは「担当を外す」を使います。"),
        "確認して提出",
      ))
    )
      return;
    if (
      await employeeAction("submit", {
        place: d.place,
        assignmentEpoch: a.epoch,
        physicalChecked: true,
      })
    ) {
      await fetchState(false);
      toast("送信済みとして提出しました");
      back();
    }
  },
  // 確定までは何度でも選び直せるので、確認画面は挟まない。
  reviewItem: async (d) => {
    const label = FOUND_STATE[d.decision];
    if (await employeeAction("review", { code: d.code, decision: d.decision, reason: label })) {
      await reloadEmployee();
      render();
      toast(`${label}：${S.index.byCode.get(d.code)?.name || d.code}`);
    }
  },
  resolveConflict: async (d) => {
    const x = await ask(
      "記録の照合",
      "この記録は数量へ加えていません。現物・登録済み数量を確認し、必要な訂正後に理由を残してください。",
      [
        { key: "ok", label: "照合結果を記録" },
        { key: "cancel", label: "やめる" },
      ],
      { placeholder: "二重記録のため除外／別途訂正済み等" },
    );
    if (
      x.key === "ok" &&
      x.value &&
      (await employeeAction("conflictResolve", {
        entryId: d.id,
        reason: x.value,
      }))
    ) {
      await fetchState(false);
      render();
    }
  },
  resolveUnknown: async (d) => {
    const e = S.view.active.get(d.id);
    if (!e) return;
    const x = await ask(
      "不明品の解決",
      "既存商品の商品コードを入力してください。対象外と確認した場合は「対象外」と入力します。",
      [
        { key: "ok", label: "次へ" },
        { key: "cancel", label: "やめる" },
      ],
      { placeholder: "商品コード／対象外" },
    );
    if (x.key !== "ok" || !x.value) return;
    const code = x.value === "対象外" ? null : x.value;
    const i = code && S.index.byCode.get(code);
    if (code && !i) return toast("商品コードが見つかりません", "error");
    const extraBatch = issuedBatch(code);
    if (extraBatch === "") return toast("再発行待ちです。発行後に紐付けてください。", "error");
    const expectedIds = code ? C.groupIds(S.view, code, e.place, e.tier) : [];
    const placeName = C.placeLabel(C.location(e.place, e.tier));
    const existing = code && S.view.byKey.get(code + "|" + C.location(e.place, e.tier));
    if (
      !(await confirmYes(
        extraBatch ? "出力済み商品の別枠に追加" : "紐付け内容の確認",
        extraBatch
          ? `${placeName}の不明品 ${e.qty} ${i.unit} を「${i.name}」の別枠に加えます。元の出力は変わりません。同じ現物を既に数えていないか確認してください。`
          : code
          ? `${placeName}で${S.users[e.userId] || e.userId}が仮登録した ${e.qty} ${i.unit} を「${i.name}」へ加えます。この場所は ${existing?.qty ?? 0} → ${(existing?.qty ?? 0) + e.qty} ${i.unit}。同じ現物を既に記録している場合は戻ってください。`
          : "この発見記録を対象外とします。",
        "確認した",
      ))
    )
      return;
    const why = await ask(
      "理由",
      "確認した内容を残します。",
      [
        { key: "ok", label: "保存" },
        { key: "cancel", label: "やめる" },
      ],
      { placeholder: "理由" },
    );
    if (
      why.key === "ok" &&
      why.value &&
      (await employeeAction("unknownResolve", {
        ...(extraBatch ? {extraBatch, confirmedExtra:true} : {}),
        entryId: d.id,
        code,
        expectedIds,
        reason: why.value,
      }))
    ) {
      await reloadEmployee();
      render();
      if (extraBatch) toast(i.name + " の別枠に " + e.qty + i.unit + " 追加しました。別枠を確認してください。");
      else await offerSubmit(e.place, "不明品の紐付けを確認して再提出");
    }
  },
  requestRecount: async (d) => {
    const users = S.employee.users.filter(
      (u) =>
        !groupRows(d.code).some(
          (g) => g.place === d.place && g.tier === d.tier && g.userId === u.id,
        ),
    );
    const who = await ask(
      "再カウント担当",
      "初回と違う人を選んでください。",
      users
        .map((u) => ({ key: u.id, label: u.name }))
        .concat([{ key: "", label: "やめる" }]),
    );
    if (!who) return;
    const why = await ask(
      "再カウントの理由",
      C.placeLabel(C.location(d.place, d.tier)),
      [
        { key: "ok", label: "依頼する" },
        { key: "cancel", label: "やめる" },
      ],
      { placeholder: "理由" },
    );
    if (
      why.key === "ok" &&
      why.value &&
      (await employeeAction("recountRequest", {
        code: d.code,
        place: d.place,
        tier: d.tier,
        assignee: who,
        reason: why.value,
      }))
    ) {
      await fetchState(false);
      render();
      toast("再カウントを依頼しました");
    }
  },
  saveRecount: async (d) => {
    const x = await ask(
      "現物を数えて入力",
      "帳簿や初回数量に合わせず、この場所に実在する数量を入力してください。",
      [
        { key: "ok", label: "再カウントを提出" },
        { key: "cancel", label: "やめる" },
      ],
      { placeholder: "数量（0を含む整数）" },
    );
    if (x.key !== "ok") return;
    if (!/^\d{1,5}$/.test(x.value))
      return toast("数量を整数で入力してください", "error");
    if (
      await employeeAction("recountSave", { id: d.id, qty: Number(x.value) })
    ) {
      await fetchState(false);
      render();
    }
  },
  adoptRecount: async (d) => {
    const place = S.employee.recounts.find(x => x.id === d.id)?.place;
    if (
      await confirmYes(
        "再カウントを採用",
        "この場所の初回数量を置き換えます。他の場所の数量は維持します。",
        "採用する",
      )
    )
      if (
        await employeeAction("recountAdopt", {
          id: d.id,
          reason: "再カウント結果を確認して採用",
        })
      ) {
        await fetchState(false);
        render();
        if (place !== undefined) await offerSubmit(place, "再カウントの採用を確認して再提出");
      }
  },
  dismissRecount: async (d) => {
    const x = await ask(
      "初回の数量を維持",
      "判断理由を残してください。",
      [
        { key: "ok", label: "確認を終える" },
        { key: "cancel", label: "やめる" },
      ],
      { placeholder: "理由" },
    );
    if (
      x.key === "ok" &&
      x.value &&
      (await employeeAction("recountDismiss", { id: d.id, reason: x.value }))
    ) {
      await fetchState(false);
      render();
    }
  },
});

async function offerSubmit(place, reason) {
  if (EMP.assignment(place)?.reopened) await ACT.adminSubmit({ place, reason });
}
Object.assign(ACT, {
  // 採用・紐付けで未提出に戻った場所だけを、担当者を変えずに提出へ戻す。
  adminSubmit: async d => {
    const a = EMP.assignment(d.place), label = C.placeLabel(d.place);
    if (!isAdmin() || !a?.reopened || a.submitted) return render();
    if (!(await confirmYes(label + "を再提出しますか？",
      `${a.name}さんが提出した後、確認の処理で未提出に戻りました。変更した商品の数量に間違いがなければ、管理者がこのまま提出済みに戻せます。現物をもう一度見る場合は「やめる」を押し、担当者に頼んでください。`,
      "確認して再提出"))) return;
    const r = await employeeAction("adminSubmit", { place: d.place, assignmentEpoch: a.epoch, physicalChecked: true,
      reason: d.reason || "管理者が数量を確認して再提出" });
    await fetchState(false);
    render();
    if (r) toast(label + "を再提出しました");
  },
  zeroNoShelf: async () => {
    if (!isAdmin()) return;
    await fetchState(false);
    const session = sid(), zero = noShelfLeft().zero;
    if (!zero.length || otherPlacesPending().length) { render(); return toast("対象の商品か、ほかの場所の提出状況が変わりました。表示を確認してください。", "error"); }
    if (!(await confirmYes(`棚番なしの${num(zero.length)}品を0個にしますか？`,
      "帳簿の在庫が0以下で、どの棚にもストックにも記録がない商品です。すべて0個として記録します。\n帳簿に在庫がある商品は含みません。後で現物が見つかったら「棚番なし」で数え直せます。",
      `${num(zero.length)}品を0個にする`))) return;
    if (sid() !== session) return;
    // 応答が途切れても二重に記録しないよう、同じ内容の再送には同じ番号を使う。
    const codes = zero.map(i => i.code).sort(), key = session + "|" + codes.join(",");
    if (EMP.zeroOp?.key !== key) EMP.zeroOp = { key, id: C.uuid() };
    const r = await employeeAction("zeroNoShelf", { opId: EMP.zeroOp.id, codes });
    await fetchState(false);
    render();
    if (r) toast(`${num(codes.length)}品を0個で記録しました`);
  },
  // 差異の行から、数えた場所ごとの内訳と再カウント依頼を開く。
  repItem: d => {
    const item = S.index?.byCode.get(d.code);
    if (!item || !isAdmin()) return;
    const places = new Map();
    for (const g of groupRows(item.code)) {
      const key = C.location(g.place, g.tier), row = places.get(key) || { place: g.place, tier: g.tier, qty: 0, who: [] };
      row.qty += g.qty;
      row.who.push(S.users[g.userId] || g.userId);
      places.set(key, row);
    }
    openSheet(`<div class="q-name">${esc(item.name)}</div><p class="muted">${esc(item.code)}　帳簿 ${item.book == null ? "不明" : num(item.book)} ${esc(item.unit)}</p>
      ${[...places.values()].map((g, n) => {
        const recount = recountFor(item.code, g.place, g.tier);
        return `<div class="card"><b>${esc(C.placeLabel(C.location(g.place, g.tier)))}　${num(g.qty)} ${esc(item.unit)}</b><p>${esc(g.who.join("、"))}</p>
          ${issuedBatch(item.code)!==undefined ? "<p>出力済み・固定。販売管理用の出力から最終合計を調整してください。</p>" : recount ? `<p>${esc(recountStatus[recount.state])}</p>` : `<button class="btn pri" data-recount="${n}">この場所の再カウントを依頼</button>`}</div>`;
      }).join("") || `<p>まだどこにも記録がありません。${esc(C.placeLabel(C.location(item.shelf, item.tier)))}の担当者が数えます。</p>`}
      <button class="btn sec" id="repClose">閉じる</button>`);
    $("repClose").onclick = closeSheet;
    $("sheetBody").querySelectorAll("[data-recount]").forEach(b => {
      b.onclick = () => { const g = [...places.values()][b.dataset.recount]; closeSheet(); ACT.requestRecount({ code: item.code, place: g.place, tier: g.tier }); };
    });
  },
});
// 通信が切れたときに、押しても何も起きないように見えるのを防ぐ。二度押しでも1回だけ動かす。
for (const action of ["requestRecount","adoptRecount","resolveUnknown","adminSubmit","zeroNoShelf"]) {
  const perform = ACT[action];
  let running = false;
  ACT[action] = async (d, button) => {
    if (running) return;
    running = true;
    try { await perform(d, button); }
    catch { toast("通信結果を確認できません。電波を確認し、最新の状態を見てからもう一度押してください。", "error"); }
    finally { running = false; }
  };
}

// 前回の読取下書きが残っていることを、再起動後にも発見できるようにする。
const homeWithEmployee = SCREENS.home;
SCREENS.home = () => {
  homeWithEmployee();
  if (S.session)
    kvGet(EMP.draftKey())
      .then((d) => {
        if (cur().name === "home" && d?.ops.length) {
          $("employeeDraftHint")?.remove();
          $("main").insertAdjacentHTML(
            "afterbegin",
            `<div class="warnbox" id="employeeDraftHint">連続スキャンの下書き ${d.ops.length}個：${esc(C.placeLabel(C.location(d.place, d.tier)))}<button class="btn sec" data-act="resumeTally">下書きのある場所で再開</button></div>`,
          );
        }
      })
      .catch(() => {});
};
ACT.resumeTally = async () => {
  const d = await kvGet(EMP.draftKey());
  if (!d) return;
  go(C.isStock(d.place) ? "stock" : "shelf", {
    shelf: d.place,
    tier: d.tier,
  });
  await scan.open(d.place);
};

// 現場の選択欄も指で押せる大きさに揃える。
const employeeStyle = document.createElement("style");
employeeStyle.textContent =
  "select,#devScanCode{font:inherit;font-size:16px;min-height:48px;width:100%;padding:10px;border:1px solid var(--border);border-radius:10px;background:white;color:var(--text);margin:6px 0 12px}.shared-records{margin:8px 0}.hd{grid-template-columns:76px minmax(0,1fr) 72px}.hd-user{min-width:0;max-width:72px}.bottom .btn{padding:10px 8px;white-space:normal;line-height:1.4}";
employeeStyle.textContent += ".zero-rest{padding:12px 14px;border-bottom:1px solid var(--border)}.zero-rest input{flex:none}.tier-filter summary{padding:12px 0;font-weight:700}";
document.head.appendChild(employeeStyle);

// 商品の検索中は入力欄を作り直さない。
const employeeRenderLight = renderLight;
renderLight = () => {
  // 入力・検索中に再カウントの依頼や新しい写しが届いても、入力内容やフォーカスを保つ。
  for (const node of document.querySelectorAll("[data-book-code]")) {
    const item = S.index?.byCode.get(node.dataset.bookCode);
    node.hidden = !canReadBook(item);
    if (!node.hidden) node.querySelector("strong").textContent = bookText(item);
  }
  if (document.activeElement?.id === "q") return;
  employeeRenderLight();
};


// 通信や確認中に棚画面が再描画されても、同じ操作を重ねて開始しない。
let placeAction = null;
function showPlaceAction() {
  if (!placeAction) return;
  document.querySelectorAll('[data-act="claimPlace"],[data-act="submitPlace"],[data-act="resumeOwnPlace"],[data-act="forceReleasePlace"]').forEach(button => {
    if (button.dataset.act !== placeAction.action || button.dataset.place !== placeAction.place) return;
    button.disabled = true;
    button.textContent = placeAction.label;
    button.setAttribute("aria-busy","true");
  });
}
for (const action of ["claimPlace","submitPlace","resumeOwnPlace","forceReleasePlace"]) {
  const perform = ACT[action];
  ACT[action] = async (data, button) => {
    if (placeAction) return;
    placeAction = {action, place:data.place, label:action === "submitPlace" ? "提出条件を確認中…" : "担当を確認中…"};
    showPlaceAction();
    try { await perform(data, button); }
    catch { toast("通信結果を確認できません。棚の一覧で担当・提出状況を確認してください。","error"); }
    finally { placeAction = null; renderLight(); }
  };
}

// 開始・確定を二度押ししても最初の処理だけを実行する。
let sessionAction = "";
for (const action of ["doStart","doClose"]) {
  const perform = ACT[action];
  ACT[action] = async (data,button) => {
    if (sessionAction) return;
    sessionAction = action;
    const title=button.textContent;
    button.disabled=true; button.textContent="確認中…";
    try { await perform(data,button); }
    catch { toast("通信結果を確認できません。実施状況を確認してください。","error"); }
    finally { sessionAction=""; button.disabled=false;button.textContent=title; }
  };
}
