'use strict';
// 管理者が使う出力画面。対象の決定は必ずサーバーでやり直す。練習中は入口も通信も無効。
(() => {
  const F = SalesFiles;
  const stages = {issued:'出力済み・入力前',started:'入力中',sent:'送信済み・保存未確認',verified:'保存確認済み',withdrawn:'無効'};
  const reasons = {
    stock:'すべてのストックの提出を待っています。', sync:'端末に未送信・送信失敗・下書きがあります。担当者に確認してください。',
    unknown:'未登録の商品があります。管理者の確認画面で処理してください。', conflict:'送信が断られた記録があります。管理者の確認画面で処理してください。',
    cancelled:'中止した回です。すでに渡したデータは使わないでください。', legacy:'旧方式の棚卸しは参照のみです。',
    code:'商品コードが6桁ではありません', count:'未計数', home:'定位置が未提出', place:'記録した場所が未提出', price:'単価なし',
    outside:'対象外に変更', review:'発見品の判断待ち', limit:'合計が99,999を超えています', hold:'個別保留', recount:'再カウント中',
    noShelf:'棚番なし', found:'発見品', discontinued:'廃番', other:'別置きあり', zeroPrice:'0円', different:'仕入単価と異なる'
  };
  const errors = {
    SALES_STALE:'提出状況・在庫・単価・発行状況のいずれかが変わりました。「最新にする」で確認してください。',
    SALES_CLOSED:'この回では発行できません。', SALES_LOCKED:'すでに状態が変わっています。発行履歴を確認してください。',
    SALES_PRICE:'コード、単価または対象商品が変わっています。最新にして価格を取り込み直してください。',
    SALES_DATE:'対象日が一致しません。実施回を確認してください。',
    BAD_REQUEST:'この操作を受け付けられませんでした。画面とDBの版、入力内容を確認してください。'
  };
  const style = document.createElement('style');
  style.textContent = `
    #sales { color:#202126; overflow-wrap:anywhere; line-height:1.48; }
    #sales .muted { color:#5c606a; line-height:1.5; }
    #sales h2,#sales p { margin:0 0 6px; }
    #sales .sx-line { display:flex; align-items:center; gap:8px; justify-content:space-between; flex-wrap:wrap; }
    #sales .sx-text { font-size:14px; color:#454851; }
    #sales .sx-link { background:none; border:none; padding:6px 4px; min-height:42px; color:#125799; font-weight:600; }
    #sales .sx-warn { color:#983220; font-weight:700; }
    #sales .sx-flag { font-weight:700; font-size:13px; display:inline-block; padding:3px 8px; border-radius:7px; background:#ecedf1; color:#464952; }
    #sales .positive { color:#166041; background:#e0f2e9; }
    #sales .caution { color:#835006; background:#fff0ce; }
    #sales .negative { color:#942c22; background:#ffe7e3; }
    #sales .sx-pick { display:flex;align-items:center;gap:10px;cursor:pointer;min-height:50px;padding:10px 12px;background:white;border:1px solid var(--border);border-radius:11px; }
    #sales .sx-pick:has(input:checked) { border-color:#24634b;background:#f0faf5;box-shadow:inset 0 0 0 1px #24634b; }
    #sales .sx-pick:has(input:disabled) { background:#f9f9fa;cursor:default; }
    #sales input[type=checkbox] {width:22px;height:22px;flex:none;accent-color:#196145;margin:0;}
    #sales .sx-pick>span {flex:1;min-width:0;}
    #sales .sx-grid { display:grid; gap:8px; grid-template-columns: repeat(auto-fit,minmax(min(100%,275px),1fr));margin-bottom:12px; }
    #sales .sx-options { display:flex;gap:5px;flex-wrap:wrap;margin:0 0 10px; }
    #sales .sx-options button { color:#3a4049;background:#fff;border-radius:10px;border:1px solid #d9dbe0;font-size:14px;min-height:41px;padding:6px 10px; }
    #sales .sx-options [aria-pressed=true] { background:#1d2826; color:white; }
    #sales .sx-code {font-size:13px;color:#545a64;font-variant-numeric:tabular-nums;}
    #sales .sx-item {padding:12px 14px;border-bottom:1px solid var(--border);background:#fff;}
    #sales .sx-item:last-child {border:none;}
    #sales .sx-item .sx-pick {min-height:42px;margin-top:8px;padding:7px 10px;}
    #sales .sx-item b {font-size:16px;}
    #sales .tabs button {padding:6px 3px;color:#1c1c1e;font-size:14px;}
    #sales .tabs button.on {color:white;}
    #sales button:active:not(:disabled), #sales .sx-pick:active {box-shadow:inset 0 0 0 3px #a48040;background-color:#78581e;color:#fff;}
    #sales :focus-visible {outline:3px solid #065eb0;outline-offset:1px;}
    #sales input[type=search] {font-size:16px;border:1px solid #ccced2;padding:10px 12px;background:white;border-radius:9px;width:100%;min-height:44px;}
    #sales .sx-sum {display:flex;gap:10px;align-items:baseline;flex-wrap:wrap;}
    #sales .sx-sum strong {font-size:22px;color:#1a4739;}
    #sales .sx-small {flex-shrink:0;width:auto;padding:8px 11px;margin:0;min-height:44px;}
    #sales .sx-meta {font-size:13px;margin-top:6px;line-height:1.55;}
    #sales .sx-history {border-left:4px solid #24634b;}
    #sales .sx-history.inactive {border-left-color:#9aa0a6;}
    #sales .sx-alert {color:#9b2a1f;background:#fff0ec;border-radius:10px;padding:9px 12px;margin:8px 0;}
    #sales .sx-file {font-variant-numeric:tabular-nums;font-size:13px;color:#3d434d;word-break:break-all;}
    #sales .sx-total {font-size:14px;font-weight:600;color:#3d434d;margin-top:6px;}
    #sxFooter {display:flex;gap:8px;width:100%;align-items:center;}
    #sxFooter .btn {min-height:48px;font-size:15px;flex:1;}
    #sxFooter .btn.sec {flex:none;width:auto;min-width:82px;}
  `;
  document.head.appendChild(style);
  const label = r => r.found ? '発見品' : C.shelfLabel(r.shelf);
  const saleRow = r => [r.code,r.qty,r.price];
  const isCandidate = r => r.state==='ready' || r.state==='review';
  const reportable = r => r.state==='changed' || r.state==='otherSession';
  const needsWait = r => r.state==='blocked' || (r.state==='issued' && r.blocks.length>0);
  const flag = (text,cls='') => `<span class="sx-flag ${cls}">${esc(text)}</span>`;
  const link = (action,text,ref='') => `<button class="sx-link" data-sales="${action}" data-ref="${esc(ref)}">${esc(text)}</button>`;
  const button = (action,text,cls='sec sm',ref='',disabled=false) =>
    `<button class="btn ${cls}" data-sales="${action}" data-ref="${esc(ref)}" ${disabled?'disabled':''}>${esc(text)}</button>`;
  const marked = (on,text) => (on ? '✓ ' : '') + text;
  const amount = (r,q=r.qty) => q==null ? '未計数' : num(q)+(r.unit||'個');
  // 1画面に1個の状態だけを保持。画面を離れた後に返ってきた応答で別の回を描画しない。
  class SalesScreen {
    constructor(params) {
      this.id=params.sessionId; this.params=params; this.tab='shelves'; this.notice=''; this.error='';
      this.query=''; this.filter='all'; this.groups=new Set(); this.selected=new Set(); this.page=1;
    }
    active() {return cur().name==='sales' && cur().params===this.params && this.params.screen===this && !PRACTICE && isAdmin();}
    get readonly() {return this.data.barriers.some(k=>k==='legacy'||k==='cancelled');}
    async call(action, extra={}) {
      if(!this.active()) throw new Error('画面を開き直してください。');
      let r;
      try {r=await rpc('st_employee',{action,sessionId:this.id,date:this.data?.date,...extra},{timeout:35000});}
      catch {
        if(action==='salesIssue')this.pendingIssue=extra.batchId;
        throw new Error(action==='salesIssue' ? '発行の応答が届きませんでした。「最新にする」で発行履歴を確認してください。同じ商品をもう一度発行する必要はありません。' :
          '通信できませんでした。「最新にする」で結果を確認してから操作してください。');
      }
      if(!r?.success)throw new Error(errors[r?.error]||errText(r?.error));
      return r;
    }
    async readyHere() {
      if(S.offline || navigator.onLine===false) throw new Error('オンラインに戻ってから確認してください。');
      if(S.ops.concat(S.rejected,S.sent).some(x=>x.sessionId===this.id) ||
         (this.id===sid() && (await kvGet(EMP.draftKey()))?.ops?.length))
        throw new Error('この端末に未送信・要確認の記録か下書きがあります。同期・保存を確認してください。');
    }
    async load(keep=false) {
      const d=await this.call('salesList');
      if(!this.active())return;
      if(!Array.isArray(d.rows) || d.session?.sessionId!==this.id) throw new Error('出力用の記録を確認できません。');
      if(this.pendingIssue){
        const found=d.batches.find(b=>b.id===this.pendingIssue);
        this.tab='history';
        this.notice=found?'応答が届かなかった第'+found.no+'回の発行を確認しました。履歴の内容をご確認ください。':
          '応答が届かなかった発行はまだ履歴にありません。もう一度「最新にする」で確認してください。';
        this.pendingIssue=null;
      }
      // 管理者が発行後すぐ棚へ戻っても、次の定期同期を待たず固定を表示する。
      if(this.id===sid()){
        const issued={...S.employee.issued};
        for(const r of d.rows) if(r.previous?.own && r.previous.id)issued[r.code]=r.previous.id;
        S.employee.issued=issued;
      }
      this.data=d; this.byCode=new Map(d.rows.map(r=>[r.code,r]));
      this.corrected=[];this.adjustDraft=null;
      for(const r of d.rows) if(r.previous?.own) {
        r.log=d.adjustments?.[r.code]||[];
        r.final=r.log.at(-1)?.total??r.previous.qty;
        if(r.final!==r.previous.qty)this.corrected.push(r);
      }
      this.shelves=d.shelves.map(s=>({...s,label:C.shelfLabel(s.place),rows:[]}));
      const found={label:'発見品',found:true,submitted:true,rows:[]};
      const homes=new Map(this.shelves.map(s=>[s.place,s]));
      for(const r of d.rows) (r.found ? found : homes.get(r.shelf)||found).rows.push(r);
      if(found.rows.length)this.shelves.push(found);
      this.batchFilter=null;this.groups.clear();this.selected.clear();this.query='';this.page=1;this.filter='all';
      if(!keep && this.tab==='preview')this.tab='shelves';
      this.draw();
    }
    async run(el,label,work) {
      if(this.busy||!this.active())return;
      this.busy=true;this.error='';
      if($('sxError'))$('sxError').hidden=true;
      const panel=$('sales');
      if(panel)panel.inert=true;
      const original=el?.textContent;
      if(el){el.disabled=true;el.textContent=label;el.setAttribute('aria-busy','true');}
      try{await work();}
      catch(e){
        if(!this.active())return;
        this.error=e.message||'操作に失敗しました。履歴を確認してください。';
        const box=$('sxError');
        if(box){box.textContent=this.error;box.hidden=false;box.scrollIntoView({block:'center'});}
        else this.draw();
      }finally{
        this.busy=false;
        if(panel)panel.inert=false;
        if(el?.isConnected){el.textContent=original;el.disabled=!!(this.pendingIssue&&el.dataset.sales==='issue');el.removeAttribute('aria-busy');}
      }
    }
    draw(top=false) {
      if(!this.active())return;
      const d=this.data;
      if(!d){
        setChrome('販売管理用の出力');
        $('main').innerHTML=`<div class="card" id="sales"><div id="sxError" class="errbox" ${this.error?'':'hidden'}>${esc(this.error)}</div>${this.error?button('refresh','もう一度読み込む'):'提出状況と発行履歴を確認しています…'}</div>`;
        this.bind();return;
      }
      const day=d.date.replace(/^(\d+)-0?(\d+)-0?(\d+)$/,'$1年$2月$3日');
      const header=`<div class="card"><div class="sx-line"><h2>${esc(day)} 分</h2>${link('refresh','最新にする')}</div>
        <div class="muted">${esc(d.session.name)}　${esc(statusText(d.session.status))}・開始月の末日</div></div>`;
      const count=d.rows.filter(reportable).length;
      const tabs=[['shelves','棚から選ぶ'],['items','商品を確認'],['history','発行履歴 '+d.batches.length]];
      const nav=this.tab==='preview'?'':`<div class="tabs">${tabs.map(([k,t])=>`<button data-sales="tab" data-ref="${k}" aria-pressed="${k===this.tab}" class="${k===this.tab?'on':''}">${marked(k===this.tab,t)}</button>`).join('')}</div>`;
      const alerts=d.barriers.filter(k=>k!=='prices'&&k!=='stock').map(k=>reasons[k]);
      if(d.unknownCount)alerts.push('不明品 '+num(d.unknownCount)+'件は今回の出力に含めません。特定済みの商品から発行できます。修正CSVは不明品をすべて処理してから出力してください。');
      if(this.tab!=='shelves' && d.barriers.includes('stock'))alerts.push(reasons.stock);
      const empty=`<div id="sxError" class="errbox" role="alert" ${this.error?'':'hidden'}>${esc(this.error)}</div>`;
      const banner=count && this.tab!=='items'?`<div class="sx-alert sx-line"><b>要訂正・同月の重複　${count}品</b>${link('changed','内容を見る')}</div>`:'';
      let body='',footer='';
      if(this.tab==='shelves') {
        body=this.shelfView();
        footer=button('preview','棚を選んでください','dark','',true);
      } else if(this.tab==='history')body=this.historyView();
      else if(this.tab==='corrections')body=this.correctionsView();
      else {
        if(this.tab==='preview') {
          footer=button('tab','棚に戻る','sec','shelves')+button('issue','未出力分を発行','dark');
          body=`<div class="card"><h2>出力する商品を確認</h2><p class="sx-text">${esc(this.pickedShelves().map(s=>s.label).join('、'))}</p>
            <p class="sx-text">個別確認の品は最初は選ばれていません。数量・場所・単価を確認し、表示中の個別確認品をまとめてチェックできます。</p>
            <div id="sxTotal" class="sx-total" aria-live="polite"></div>
            <div class="sx-line">${link('none','選択をすべて解除')}${link('normal','通常品を全選択')}</div>
            <div class="muted">1品だけ試すときは、選択を解除してから、その商品にチェックします。</div></div>`;
        }
        body+=this.itemView();
      }
      setChrome('販売管理用の出力',footer ? `<div id="sxFooter">${footer}</div>` : '');
      $('main').innerHTML=`<div id="sales">${header}${nav}${empty}
        ${this.notice?`<div class="okbox" role="status">${esc(this.notice)}</div>`:''}
        ${alerts.length?`<div class="warnbox">${esc(alerts.join(' '))}</div>`:''}${banner}
        ${d.adjustments&&d.batches.length&&this.tab!=='preview'&&this.tab!=='corrections'?
          `<div class="card sx-line"><b>出力後の別枠　修正 ${this.corrected.length}品</b>${link('tab','別枠を確認','corrections')}</div>`:''}${body}
        <input type="file" hidden id="sxPrices" accept=".csv,text/csv">
        <input type="file" hidden id="sxArchive" accept=".zip,application/zip"></div>`;
      this.bind();this.renderItems();this.updateTotals();
      if(top)window.scrollTo(0,0);
    }
    shelfView() {
      const d=this.data, left=d.zones.filter(z=>!z.submitted), miss=d.rows.filter(x=>x.price==null).length;
      const price=d.revision ? `<b>基準仕入単価</b><div class="muted">${esc(C.fmtJst(d.updatedAt,true))} 取込・単価なし ${num(miss)}品</div>` :
        '<b>評価単価を用意する</b><div class="muted">販売管理の「商品.CSV」を選択します。</div>';
      const stock=left.length ? `<div class="warnbox">${esc(left.map(z=>C.shelfLabel(z.place)).join('、'))}の提出待ちです。全ストック提出後、棚ごとに出力できます。</div>` :
        flag('✓ 全ストック提出済み','positive');
      return `<div class="card"><div class="sx-line"><div>${price}</div>
          ${this.readonly?'':button('prices',d.revision?'単価を更新':'商品.CSVを選ぶ',d.revision?'sec sm sx-small':'dark sm')}</div>
          <div class="sx-meta">${stock}</div></div>
        <div class="sx-line"><b>定位置の棚を選ぶ</b>${link('selectAll','出力できる棚を全選択')}</div>
        <p class="muted">ストック・別棚の数も商品ごとに合算します。発行済みの品は除きます。</p>
        <div class="sx-grid">${this.shelves.map((s,i)=>{
          const count=k=>s.rows.filter(k).length, ready=count(r=>r.state==='ready'), review=count(r=>r.state==='review');
          const can=s.submitted&&(ready+review)>0;
          const changed=count(reportable), already=count(r=>r.state==='issued'), waiting=count(r=>r.state==='blocked');
          const pendingAfter=count(r=>r.state==='issued'&&needsWait(r));
          return `<label class="sx-pick"><input type="checkbox" data-shelf="${i}" ${can?'':'disabled'} ${this.groups.has(i)?'checked':''}>
            <span><span class="sx-line"><b>${esc(s.label)}</b>${s.submitted?(changed||pendingAfter?flag('要確認','negative'):already>0?flag(already===s.rows.length?'✓ 全品出力済み':'一部出力済み','positive'):s.found?flag('管理者判断'):flag('提出済み','positive')):flag('未提出')}</span>
            <span class="sx-text">出力可 ${ready}　個別確認 ${review}　保留 ${waiting}</span><br>
            <span class="sx-text">出力済み ${already}　<span class="${changed?'sx-warn':''}">訂正・重複 ${changed}</span></span>
            ${pendingAfter?'<br><span class="sx-warn">発行後の保留 '+pendingAfter+'品・使用停止</span>':''}</span></label>`;
        }).join('')}</div>
        <p class="muted">「商品を確認」では保留の理由を確認できます。数えた後に入出荷があった商品は、そこで個別に保留してください。</p>`;
    }
    pickedShelves(){return this.shelves.filter((s,i)=>this.groups.has(i));}
    candidates(){return this.pickedShelves().flatMap(s=>s.rows.filter(isCandidate));}
    updateTotals() {
      if(!this.data || !$('sxFooter'))return;
      const rows=this.candidates(), issue=this.tab==='preview';
      const chosen=issue?rows.filter(r=>this.selected.has(r.code)):rows;
      const btn=$('sxFooter').querySelector('[data-sales="'+(issue?'issue':'preview')+'"]');
      btn.disabled=!chosen.length || !!(issue&&this.pendingIssue);
      btn.textContent=issue ? '未出力分を発行（'+num(chosen.length)+'品）':
        chosen.length?'内訳を確認（候補 '+num(chosen.length)+'品）':'出力する棚を選んでください';
      if(issue) {
        const sum=F.totals(chosen.map(saleRow));
        $('sxTotal').textContent=`選択 ${num(sum.count)}品 ／ 数量 ${num(sum.quantity)} ／ ${F.money(sum.valuation)}`;
      }
    }
    scopeRows() {
      if(this.tab==='corrections')return this.data.rows.filter(r=>r.previous?.own && r.log.length);
      if(this.tab==='preview')return this.candidates();
      if(this.batchFilter)return this.data.rows.filter(r=>r.previous?.id===this.batchFilter.id);
      return this.data.rows;
    }
    itemView() {
      const preview=this.tab==='preview', rows=this.scopeRows();
      const filters=preview?[['all','全候補'],['review','個別確認'],['selected','選択中']]:
        [['all','全品'],['blocked','保留'],['review','個別確認'],['changed','訂正・重複'],['issued','出力済み']];
      return `${this.batchFilter?`<div class="sx-line"><b>第${this.batchFilter.no}回の発行分と現在の内訳</b>${link('tab','全品に戻る','items')}</div>`:'' }<div class="sx-options">${filters.map(([k,text])=>{
        const label=text+' '+num(rows.filter(r=>this.matches(r,k)).length);
        return `<button data-sales="filter" data-ref="${k}" aria-pressed="${this.filter===k}">${marked(this.filter===k,label)}</button>`;
      }).join('')}</div>
      <input type="search" id="sxSearch" aria-label="商品を絞り込む" placeholder="商品コード・商品名・棚を検索" value="${esc(this.query)}">
      <p class="muted" id="sxMatch" aria-live="polite"></p><div id="sxBulk" hidden></div><div id="sxRows" class="list"></div><div id="sxMore"></div>`;
    }
    matches(r,k) {
      if(k==='all')return true;
      if(k==='changed')return reportable(r);
      if(k==='selected')return this.selected.has(r.code);
      if(k==='blocked')return needsWait(r);
      return r.state===k;
    }
    renderItems() {
      if(!$('sxRows'))return;
      const preview=this.tab==='preview', q=this.query.trim().normalize('NFKC').toLowerCase();
      const source=this.scopeRows();
      const rows=source.filter(r=>this.matches(r,this.filter) &&
        (!q || (r.code+' '+r.name+' '+label(r)).normalize('NFKC').toLowerCase().includes(q)));
      const rank={changed:0,otherSession:1,review:2,ready:3,blocked:4,issued:5};
      rows.sort((a,b)=>rank[a.state]-rank[b.state]||a.code.localeCompare(b.code));
      const shown=rows.slice(0,50*this.page);
      const outside=preview?this.selected.size-shown.filter(r=>this.selected.has(r.code)).length:0;
      $('sxMatch').textContent=(rows.length?num(shown.length)+' / '+num(rows.length)+'品を表示':'該当する商品はありません。')+
        (outside?'　表示外の選択 '+num(outside)+'品も発行します。':'');
      $('sxMatch').classList.toggle('sx-warn',outside>0);
      this.visibleReviews=preview && this.filter!=='selected' ? shown.filter(r=>r.state==='review').map(r=>r.code) : [];
      this.drawReviewButtons();
      $('sxRows').innerHTML=shown.map(r=>this.itemCard(r,preview)).join('');
      $('sxMore').innerHTML=shown.length<rows.length ? button('more','続きを表示'):'';
    }
    drawReviewButtons(){
      const box=$('sxBulk'), codes=this.visibleReviews;
      box.hidden=!codes.length;
      if(box.hidden){box.innerHTML='';return;}
      const n=codes.filter(code=>this.selected.has(code)).length;
      box.innerHTML=`<div class="card"><b aria-live="polite">表示中の個別確認　${num(n)} / ${num(codes.length)}品を選択</b>
        <div class="sx-line" style="margin-top:8px">${button('checkReviews','まとめてチェック','pri sm','',n===codes.length)}
        ${button('clearReviews','まとめて解除','sec sm','',!n)}</div></div>`;
    }
    itemCard(r,preview) {
      const x=r.previous;
      const status={ready:flag('出力可','positive'),review:flag('個別確認','caution'),issued:needsWait(r)?flag('出力済み・保留','caution'):flag('出力済み'),
        changed:flag('要訂正','negative'),otherSession:flag('同じ月の別の回で発行済み','negative'),blocked:flag('保留','caution')};
      const places=r.places.map(([p,t,q])=>C.placeLabel(C.location(p,t))+' '+amount(r,q)).join(' ＋ ');
      const why=r.blocks.map(k=>k==='hold'?'保留中・'+r.hold:reasons[k]);
      if(!this.data.revision && r.blocks.includes('price'))why.push('商品.CSVを選択してください');
      const checks=r.checks.filter(k=>k!=='different').map(k=>reasons[k]);
      const previous= !x?'':`<div class="sx-meta">第${x.no}回・${esc(stages[x.stage])}${x.version>1?'・第'+x.version+'版':''}</div>`;
      let change='';
      if(reportable(r)){
        if(r.blocks.includes('outside'))change='発行後に対象外になりました。';
        else {
          if(x.qty!==r.qty)change+='数量 '+amount(r,x.qty)+' → '+amount(r)+'　';
          if(x.price!==r.price)change+='単価 '+F.money(x.price)+' → '+F.money(r.price);
          if(!change)change=x.own?'記録した場所の内訳または対象区分が変わりました。':'同じ月の他の回で発行したため除外しました。';
        }
        change=`<div class="sx-warn">${esc(change)}</div>`;
      }
      const action=preview?`<label class="sx-pick"><input type="checkbox" data-code="${esc(r.code)}" ${this.selected.has(r.code)?'checked':''}>
          <span>${r.state==='review'?'内訳と単価を確認して含める':'今回の出力に含める'}</span></label>`:
        this.readonly||r.state==='otherSession'?'':link('hold',r.hold?'保留を解除':'入出荷などで保留',r.code);
      return `<div class="sx-item" data-product="${esc(r.code)}">
        <div class="sx-line"><span class="sx-code">${esc(r.code)}　${esc(label(r))}</span>${status[r.state]}</div>
        <b>${esc(r.name)}</b>${change}
        <div class="sx-text">${x?.own?'元の集計':'合計'} <b>${esc(amount(r))}</b>　評価単価 ${esc(F.money(r.price))}</div>
        ${r.checks.includes('different')?'<div class="muted">基準仕入単価を使用（開始時の仕入単価 '+esc(F.money(r.appPrice))+'）</div>':''}
        ${places?`<div class="muted">${esc(places)}</div>`:''}
        ${checks.length?`<div class="sx-meta">${flag(checks.join('・'),'caution')}</div>`:''}
        ${why.length?`<div class="sx-meta sx-warn">${esc(why.join('・'))}</div>`:''}
        ${previous}${this.data.adjustments&&x?.own&&!preview ? this.correctionDetail(r) : ''}${action}</div>`;
    }
    correctionDetail(r){
      const log=r.log.map(a=>`<li>${esc(C.fmtJst(a.at))}　${esc(S.users[a.by]||a.by)}
        ${a.kind==='add'?(a.sourceEntry?'不明品から追加・':'')+esc(C.placeLabel(C.location(a.place,a.tier)))+' ＋'+esc(amount(r,a.qty)):'管理者が合計を調整'} → ${esc(amount(r,a.total))}</li>`).join('');
      return `<div class="sx-text">
        ${log?`<div class="sx-warn"><b>出力時 → 最終合計　${esc(amount(r,r.previous.qty))} → ${esc(amount(r,r.final))}</b>　${r.final===r.previous.qty?'変更なし・対象外':'修正対象'}</div>
        <details><summary>別枠の履歴 ${r.log.length}件</summary><ul>${log}</ul></details>`:'出力済み・固定'}
        ${this.readonly?'':link('adjust','最終合計を調整',r.code)}</div>`;
    }
    correctionsView(){
      const n=this.corrected.length;
      return `<div class="card"><h2>出力後の別枠</h2>
        <p>発行時の数量は固定です。必要な商品は最終合計を調整します。</p>
        ${link('tab','出力済みから探す','items')}
        <div class="sx-total">修正対象 ${num(n)}品</div>
        <p class="sx-text">全員の提出・同期後に出力します。販売管理で元の登録を照会し、該当品を最終合計に訂正してください。</p>
        ${button('exportCorrections','修正商品だけをCSV出力','dark','',!n||this.readonly||this.data.barriers.length>0||!!this.data.unknownCount)}
        </div>`+this.scopeRows().map(r=>this.itemCard(r,false)).join('');
    }
    async adjust(r){
      const value=await ask('最終合計を調整',r.code+' '+r.name+'\n出力済み '+amount(r,r.previous.qty)+' ／ 現在の合計 '+amount(r,r.final)+'\n全ての棚とストックを合わせた数を入力してください。元の記録は変わりません。',
        [{key:'yes',label:'合計を確認',cls:'pri'},{key:'no',label:'やめる'}],{placeholder:'修正後の合計（0～99999）',value:this.adjustDraft?.code===r.code?this.adjustDraft.value:''});
      if(value.key!=='yes'){this.adjustDraft=null;return;}
      this.adjustDraft={code:r.code,value:value.value};
      const raw=(value.value||'').trim().normalize('NFKC');
      if(!/^\d{1,5}$/.test(raw))throw new Error('合計は0～99999の整数で入力してください。');
      const qty=Number(raw);
      if(qty===r.final)throw new Error('現在の合計と同じです。変更はありません。');
      if(!await confirmYes(r.name,amount(r,r.final)+' → '+amount(r,qty)+(qty===r.previous.qty?'　修正出力から外れます。':''),'この合計で保存'))return;
      await this.readyHere();
      await this.call('salesAdjust',{batchId:r.previous.id,code:r.code,qty,revision:r.log.length,confirmed:true});
      this.tab='corrections';
      this.notice=r.name+' の最終合計を '+amount(r,qty)+' に調整しました。';
      await this.load();if(this.active())window.scrollTo(0,0);
    }
    async exportCorrections(){
      const rows=this.corrected;
      if(!rows.length)return;
      if(!await confirmYes('修正商品 '+num(rows.length)+'品',this.data.date+'　全員の計数・提出と同期が終わり、最終合計を確認しましたか？\n通常のZIPに含まれる商品の訂正専用です。追加で入力しないでください。','修正CSVを保存'))return;
      await this.readyHere();
      const expected=rows.map(r=>[r.code,r.previous.id,r.log.length,r.final]);
      const data=await this.call('salesCorrections',{expected,confirmed:true}).catch(e=>{
        if(e.message===errors.SALES_STALE)throw new Error('別枠の棚が未提出か、保留・同期・数量のいずれかが変わりました。「最新にする」で確認してください。');
        throw e;
      });
      if(!this.active())return;
      if(data.date!==this.data.date || JSON.stringify(data.lines)!==JSON.stringify(rows.map(r=>[r.code,r.final,r.previous.price])))
        throw new Error('確認した内容と違います。最新にして見直してください。');
      const filename='棚卸修正_'+data.date.replaceAll('-','')+'_'+this.id.slice(0,8)+'_'+Date.now()+'.csv';
      const a=document.createElement('a'),url=URL.createObjectURL(new Blob([F.quantityCSV(data.lines)],{type:'text/csv;charset=utf-8'}));
      a.href=url;a.download=filename;document.body.appendChild(a);
      try{a.click();}finally{a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);}
      this.notice=`修正 ${rows.length}品の保存を開始しました。別枠が変わったら再度出力し、最新のCSVだけを使ってください。 ${filename}`;
      this.draw(true);
    }
    historyView(){
      const batches=this.data.batches;
      if(!batches.length)return '<div class="card"><h2>発行履歴はありません</h2><p>「棚から選ぶ」で提出済みの棚を選びます。</p></div>';
      return `<div class="card"><b>同じ控えを取り直す場合</b><p class="sx-text">「ZIPを保存」を使います。再発行にはなりません。販売管理への自動入力は行いません。</p>
       <p class="muted">入力前に保存したZIPを照合してください。1品でも結果が不明なら再送せず、販売管理で確認します。</p></div>`+
       batches.map(b=>{
         const invalid=b.invalid>0, withdrawn=b.stage==='withdrawn';
         const enabled=b.stage==='issued' && !invalid;
         const next={started:['sent','全品の送信を記録'],sent:['verified','全品の保存確認を記録']}[b.stage];
         return `<div class="card sx-history ${withdrawn||invalid?'inactive':''}" data-batch="${esc(b.id)}">
          <div class="sx-line"><h2>第${b.no}回</h2>${flag(stages[b.stage],withdrawn?'':b.stage==='verified'?'positive':'caution')}</div>
          <div class="muted">${esc(C.fmtJst(b.issuedAt,true))} 発行　${esc(b.by)}</div>
          <div class="sx-sum"><strong>${num(b.count)}品</strong> 数量 ${num(b.qty)}　${F.money(b.amount)}</div>
          ${withdrawn?`<p class="muted">無効にした理由　${esc(b.last?.reason)}</p>`:invalid?`<div class="warnbox">${b.invalid}品を再確認してください。この回のファイルは使用を止めてください。</div>`:''}
          ${!withdrawn?link('batchItems','商品の内訳を見る',b.id):''}
          ${enabled?button('save','ZIPを保存','dark sm',b.id)+button('check','ZIPを照合して入力準備','sec sm',b.id):''}
          ${b.stage==='issued'&&this.data.rows.some(r=>r.previous?.id===b.id&&r.log?.length)?'<p class="muted">別枠に履歴があるため無効化できません。</p>':b.stage==='issued'?`<details><summary>全品が未入力で、旧版を回収した場合</summary>${button('withdraw','この発行を無効にする','danger sm',b.id)}</details>`:''}
          ${next&&!invalid?button(next[0],next[1],'sec sm',b.id):''}
          ${!withdrawn&&b.last?`<div class="muted">記録　${esc(C.fmtJst(b.last.at,true))}　${esc(b.last.by)}</div>`:''}
        </div>`;
       }).join('');
    }
    setTab(tab,filter='all') {
      this.tab=tab; this.filter=filter;this.query='';this.page=1;this.notice='';this.error='';this.batchFilter=null;
      this.draw(true);
    }
    bind(){
      const root=$('sales');
      const handle=e=>{
        const el=e.target.closest('button[data-sales]');
        if(!el||this.busy||el.disabled||!this.active())return;
        const {sales:action,ref}=el.dataset;
        const batch=this.data?.batches.find(b=>b.id===ref);
        switch(action) {
          case 'tab': this.setTab(ref,this.tab==='corrections'&&ref==='items'?'issued':'all');return;
          case 'adjust':return this.run(el,'確認中…',()=>this.adjust(this.byCode.get(ref)));
          case 'exportCorrections':return this.run(el,'照合中…',()=>this.exportCorrections());
          case 'changed': this.setTab('items','changed');return;
          case 'batchItems': this.batchFilter=batch;this.tab='items';this.page=1;this.query='';this.filter='all';this.notice='';this.error='';this.draw(true);return;
          case 'filter': this.filter=ref;this.page=1;this.draw();return;
          case 'more': this.page++;this.renderItems();return;
          case 'checkReviews': case 'clearReviews': {
            if(this.tab!=='preview'||this.filter==='selected')return;
            for(const code of this.visibleReviews){
              if(action==='checkReviews')this.selected.add(code);
              else this.selected.delete(code);
            }
            this.updateTotals();
            root.querySelector('[data-ref="selected"]').textContent='選択中 '+num(this.selected.size);
            this.renderItems();return;
          }
          case 'none':
            this.selected.clear();this.filter='all';this.query='';this.page=1;this.draw();return;
          case 'normal':
            for(const r of this.candidates())if(r.state==='ready')this.selected.add(r.code);
            this.draw();return;
          case 'selectAll': {
            const boxes=[...root.querySelectorAll('[data-shelf]:not(:disabled)')];
            const want=boxes.some(i=>!i.checked);
            boxes.forEach(i=>{i.checked=want;});
            this.chooseShelves();return;
          }
          case 'preview': this.selected=new Set(this.candidates().filter(r=>r.state==='ready').map(r=>r.code));this.setTab('preview');return;
          case 'prices': $('sxPrices').click();return;
          case 'check': this.checkTarget=batch;$('sxArchive').click();return;
          case 'refresh': this.notice='';return this.run(el,'確認中…',()=>this.load());
          case 'save': return this.run(el,'照合中…',()=>this.save(batch));
          case 'hold': return this.run(el,'確認中…',()=>this.hold(this.byCode.get(ref)));
          case 'issue': return this.run(el,'発行中…',()=>this.issue());
          case 'withdraw': return this.run(el,'確認中…',()=>this.withdraw(batch));
          case 'sent': case 'verified':return this.run(el,'記録中…',()=>this.record(batch,action));
        }
      };
      root.onclick=handle;
      if($('sxFooter'))$('sxFooter').onclick=handle;
      if($('sxSearch'))$('sxSearch').oninput=e=>{this.query=e.target.value;this.page=1;this.renderItems();};
      root.onchange=e=>{
        const t=e.target;
        if(this.busy||!this.active())return;
        if(t.hasAttribute('data-shelf'))this.chooseShelves();
        if(t.hasAttribute('data-code')) {
          if(t.checked)this.selected.add(t.dataset.code);else this.selected.delete(t.dataset.code);
          this.updateTotals();
          const bt=root.querySelector('[data-ref="selected"]');
          if(bt)bt.textContent=marked(this.filter==='selected','選択中 '+num(this.selected.size));
          if(this.filter==='selected')this.renderItems();else this.drawReviewButtons();
        }
        if(t.type==='file' && t.files?.[0]){
          const file=t.files[0]; t.value='';
          if(t.id==='sxPrices')this.run(root.querySelector('[data-sales="prices"]'),'読込中…',()=>this.prices(file));
          if(t.id==='sxArchive'){
            const b=this.checkTarget;
            this.run(root.querySelector('[data-sales="check"][data-ref="'+b.id+'"]'),'照合中…',()=>this.check(b,file));
          }
        }
      };
    }
    chooseShelves(){
      const boxes=[...$('sales').querySelectorAll('[data-shelf]:not(:disabled)')];
      this.groups=new Set(boxes.filter(e=>e.checked).map(e=>Number(e.dataset.shelf)));
      $('sales').querySelector('[data-sales="selectAll"]').textContent=boxes.length&&this.groups.size===boxes.length?'選択を解除':'出力できる棚を全選択';
      this.updateTotals();
    }
    async prices(file) {
      if(file.size>32*1024*1024)throw new Error('32MB以内の商品.CSVを選んでください。');
      const bytes=new Uint8Array(await file.arrayBuffer());
      const byCode=F.parsePrices(bytes), d=this.data;
      const prices=[];let diff=0, zero=0, changed=0;
      for(const r of d.rows){
        const price=byCode.get(r.code)??null;
        if(r.previous?.own && r.price!==price)changed++;
        if(price==null)continue;
        if(price!==r.appPrice)diff++;
        if(price==='0')zero++;
        prices.push({code:r.code,price});
      }
      if(!prices.length)throw new Error('対象の商品と単価が1件も一致しません。選んだファイルを確認してください。');
      const missing=d.rows.length-prices.length;
      const message=`${file.name}\n対象日 ${d.date}　基準仕入単価 ${num(prices.length)}品\n開始時の仕入単価と異なる ${num(diff)}品も基準仕入単価を使用・0円 ${num(zero)}品\n単価なし ${num(missing)}品は保留です。`+
        (changed?`\n発行済み ${changed}品の単価が変わるか、空欄になります。古い控えを使用しないでください。`:'')+
        (d.revision?'\n取り込み済みの単価を今回の一覧で置き換えます。':'')+
        '\nこの対象日の評価に使う商品.CSVであることを確認してください。';
      const source=await F.sha256(bytes);
      if(!this.active() || !await confirmYes('基準仕入単価の確認',message,'この単価を使う'))return;
      await this.call('salesPrices',{revision:d.revision,prices,source,confirmed:true});
      this.notice=`基準仕入単価を${num(prices.length)}品に設定しました。`+(missing?`単価なし ${missing}品は保留です。`:'');
      await this.load();if(this.active())window.scrollTo(0,0);
    }
    async issue(){
      const d=this.data, rows=this.candidates().filter(r=>this.selected.has(r.code));
      if(!rows.length)return;
      if(this.pendingIssue)throw new Error('前の発行結果を「最新にする」で確認してください。');
      const totals=F.totals(rows.map(saleRow));
      const msg=`${d.unknownCount?'不明品 '+num(d.unknownCount)+'件は除外して発行します。後から紐付けた分は別枠に入ります。\n':''}${d.date}　${num(totals.count)}品\n数量 ${num(totals.quantity)}　評価額 ${F.money(totals.valuation)}\n${[...new Set(rows.map(label))].join('、')}${rows.length===1 ? '\n'+rows[0].code+' '+rows[0].name:''}\n\n全保管場所の合計と単価を確認し、未送信や未反映の入出荷がないことを担当者に確認してください。\n\n発行すると元の数量が固定され、以後の追加は別枠になります。次回の通常出力から外れます。販売管理への入力は行いません。`;
      if(!await confirmYes('未出力分を発行しますか？',msg,'確認して発行'))return;
      await this.readyHere();
      const lines=rows.map(r=>({code:r.code,tag:r.tag,checked:r.state==='review'}));
      const result=await this.call('salesIssue',{batchId:C.uuid(),lines,revision:d.revision,confirmed:true});
      this.tab='history';this.batchFilter=null;
      this.notice=`第${result.no}回・${num(totals.count)}品を発行しました。「ZIPを保存」で控えを受け取れます。`;
      await this.load();if(this.active())window.scrollTo(0,0);
    }
    async hold(row){
      const params={code:row.code,hold:!row.hold,previousReason:row.hold};
      if(row.hold) {
        if(!await confirmYes('保留を解除しますか？',row.code+' '+row.name+'\n'+row.hold+'\n入出荷の処理と最新の数量を確認してください。','確認して解除'))return;
        params.confirmed=true;
      } else {
        const answer=await ask('この商品を保留',row.code+' '+row.name+'\n解除するまで出力を止めます。発行済みの控えも使用しないでください。',
          [{key:'yes',label:'保留する',cls:'pri'},{key:'no',label:'やめる'}],{placeholder:'理由を入力（例　出荷分を確認中）'});
        if(answer.key!=='yes')return;
        if(!answer.value||answer.value.length>120)throw new Error('理由を1〜120文字で入力してください。');
        params.reason=answer.value;
      }
      await this.call('salesHold',params);
      const q=this.query;this.notice=row.name+(row.hold?' の保留を解除しました。':' を保留にしました。');
      await this.load();if(this.active()){this.query=q;this.draw(true);}
    }
    async packageFor(batch) {
      await this.readyHere();
      const data=await this.call('salesBatch',{batchId:batch.id});
      if(data.batchId!==batch.id||data.sessionId!==this.id||data.date!==this.data.date||data.batchNo!==batch.no)
        throw new Error('発行番号または対象日が違います。最新にして確認してください。');
      const file=await F.bundle(data);
      if(file.plan.count!==batch.count || file.plan.quantity!==batch.qty || file.plan.valuation!==batch.amount)
        throw new Error('発行記録とファイルの合計が一致しません。使用を止めてください。');
      return file;
    }
    async save(batch) {
      const file=await this.packageFor(batch);
      if(!this.active())return;
      const a=document.createElement('a'), url=URL.createObjectURL(new Blob([file.bytes],{type:'application/zip'}));
      a.href=url;a.download=file.filename;document.body.appendChild(a);
      try {a.click();} finally {a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);}
      this.notice=`第${batch.no}回　${file.filename} の保存を開始しました。保存後に手元のZIPを照合してください。`;
      this.draw(true);
    }
    async check(batch,file) {
      if(!batch || file.size>8*1024*1024)throw new Error('対象の発行履歴から保存したZIPを選んでください。');
      const bytes=new Uint8Array(await file.arrayBuffer());
      const expected=await this.packageFor(batch);
      if(bytes.length!==expected.bytes.length||!bytes.every((b,i)=>b===expected.bytes[i]))
        throw new Error('第'+batch.no+'回の控えと一致しません。選んだZIPを使用しないでください。');
      this.notice=`第${batch.no}回・${batch.count}品のZIPが現在の発行記録に一致しました。`;
      if(!this.active())return;
      const ok=await confirmYes('ZIPの照合に合格',this.notice+'\n対象日 '+this.data.date+'　数量 '+batch.qty+'　'+F.money(batch.amount)+
        '\n入力を始める場合のみ、入力先の対象日と未入力を確認してください。開始を記録すると再取得と無効化を止めます。自動入力は行いません。','入力開始を記録');
      if(ok)await this.record(batch,'started');else this.draw(true);
    }
    async record(batch,stage){
      const msg=stage==='sent'?'全品の確認キーを送信しましたか？ 保存結果は販売管理で照会してください。':
        '販売管理で全品の保存結果を再照会し、商品コード・数量・評価単価の一致を確認しましたか？';
      if(stage!=='started'&&!await confirmYes('第'+batch.no+'回・'+batch.count+'品',msg,'確認して記録'))return;
      await this.readyHere();
      await this.call('salesState',{batchId:batch.id,stage,confirmed:true});
      this.notice=`第${batch.no}回を「${stages[stage]}」として記録しました。`;
      await this.load();if(this.active())window.scrollTo(0,0);
    }
    async withdraw(batch){
      const answer=await ask('第'+batch.no+'回を無効にしますか？',
        `${this.data.date}　${batch.count}品\n販売管理で全品の未入力を照会し、配布したファイルをすべて回収した場合だけ進めます。1品でも不明なら中止してください。履歴は残ります。`,
        [{key:'no',label:'やめる'},{key:'yes',label:'全品の未入力と回収を確認して無効化',cls:'danger'}],{placeholder:'無効にする理由を入力'});
      if(answer.key!=='yes')return;
      if(!answer.value||answer.value.length>120)throw new Error('理由を1〜120文字で入力してください。');
      await this.call('salesState',{batchId:batch.id,stage:'withdrawn',number:batch.no,confirmed:true,reason:answer.value});
      this.notice=`第${batch.no}回を無効にしました。古いZIPは使用できません。改めて棚と商品を確認してください。`;
      await this.load();if(this.active())window.scrollTo(0,0);
    }
  }
  ACT.openSales=d=>{
    if(!PRACTICE&&isAdmin()&&d.id===S.report?.session.sessionId)go('sales',{sessionId:d.id});
  };
  SCREENS.sales=params=>{
    if(PRACTICE||!isAdmin()||!params.sessionId){back();return;}
    if(params.screen) { params.screen.draw();return; }
    const screen=params.screen=new SalesScreen(params);
    screen.draw();void screen.run(null,'',()=>screen.load());
  };
})();
