'use strict';
// 販売管理用のファイル形式。通信・画面・発行の判定を持たない。単価は小数6桁まで正確に扱う。
const SalesFiles = (() => {
  const utf8 = text => new TextEncoder().encode(text);
  const sha256 = async bytes => Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)),
    x => x.toString(16).padStart(2, '0')).join('');
  const invalid = why => { throw new Error(why); };
  const pricePattern = /^(0|[1-9]\d{0,11})(?:\.\d{1,6})?$/;
  function decimal(value) {
    const s = String(value).trim();
    if (!s) return null;
    if (!/^(?:\d{1,12}|\d{1,3}(?:,\d{3}){1,3})(?:\.\d{1,6})?$/.test(s)) return undefined;
    const [whole, fraction = ''] = s.replace(/,/g, '').split('.');
    const tail = fraction.replace(/0+$/, '');
    return whole.replace(/^0+(?=\d)/, '') + (tail ? '.' + tail : '');
  }
  // 引用符内の改行、カンマ、二重引用符に対応。列をずらして別の金額を読むのを防ぐ。
  function* records(text) {
    let row = [], value = '', quoted = false, closed = false, line = 1;
    for (let i = 0; i <= text.length; i++) {
      const c = text[i];
      if (quoted) {
        if (c == null) invalid(line + '行目の引用符が閉じていません。');
        if (c === '"') {
          if (text[i + 1] === '"') { value += '"'; i++; } else { quoted = false; closed = true; }
        } else value += c;
      } else if (c == null || c === ',' || c === '\r' || c === '\n') {
        row.push(value); value = ''; closed = false;
        if (c !== ',') {
          if (row.length > 1 || row[0]) yield [line, row];
          if (c === '\r' && text[i+1] === '\n') i++;
          row = []; line++;
        }
      } else if (!closed && c === '"' && value === '') quoted = true;
      else if (closed || c === '"') invalid(line + '行目の引用符か区切りが不正です。');
      else value += c;
    }
  }
  function parsePrices(bytes) {
    let text;
    try { text = new TextDecoder('utf-8', {fatal:true}).decode(bytes); }
    catch {
      try { text = new TextDecoder('shift_jis', {fatal:true}).decode(bytes); }
      catch { invalid('文字コードを読めません。販売管理の商品.CSVかCSV UTF-8を選んでください。'); }
    }
    if (text.includes('\0')) invalid('文字コードを読めません。CSV UTF-8で保存してください。');
    let columns, k, p;
    const map = new Map();
    for (const [line, row] of records(text)) {
      if (!columns) {
        columns = row.map(v => v.trim());
        k = columns.findIndex(v => v === 'コード' || v === '商品コード');
        p = columns.indexOf('基準仕入単価');
        if (k < 0 || p < 0) invalid('「コード」または「商品コード」と「基準仕入単価」がある商品.CSVを選んでください。');
        if (new Set(columns).size !== columns.length || columns.includes('') ||
            (columns.includes('コード') && columns.includes('商品コード'))) invalid('列名が重複または空欄です。');
        continue;
      }
      if (row.length !== columns.length) invalid(line + '行目の列数が違います。');
      const raw = row[k].trim();
      if (!/^\d{1,6}$/.test(raw)) invalid(line + '行目の商品コードが不正です。');
      const code = raw.padStart(6, '0');
      if (map.has(code)) invalid('商品コード ' + code + ' が重複しています。');
      const price = decimal(row[p]);
      if (price === undefined) invalid(line + '行目（' + code + '）の基準仕入単価を確認してください。');
      map.set(code, price);
    }
    if (!map.size) invalid('価格を読み取れる明細がありません。');
    return map;
  }
  // 小数を整数に直してから合計する。四捨五入、浮動小数点の誤差、末尾の0の混入を避ける。
  function totals(lines) {
    let quantity = 0, value = 0n;
    for (const [,qty,price] of lines) {
      if (!Number.isInteger(qty) || qty < 0 || qty > 99999 || typeof price !== 'string' || !pricePattern.test(price))
        invalid('数量または評価単価が不正です。最新にしてやり直してください。');
      const [integer, fraction=''] = price.split('.');
      value += BigInt(qty) * BigInt(integer + fraction.padEnd(6,'0'));
      quantity += qty;
    }
    const tail = String(value % 1000000n).padStart(6, '0').replace(/0+$/, '');
    return {count:lines.length, quantity, valuation:String(value / 1000000n) + (tail ? '.' + tail : '')};
  }
  function money(value) {
    if (value == null) return '未設定';
    const [whole, f] = String(value).split('.');
    return whole.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (f ? '.'+f : '') + '円';
  }
  // 無圧縮のZIP（2ファイル）。日付も固定し、同じ発行の控えをバイト単位で再現できるようにする。
  const table = Uint32Array.from({length:256}, (_, i) => {
    let v=i; for (let j=0; j<8; j++) v = (v>>>1) ^ (v&1 ? 0xedb88320 : 0);
    return v;
  });
  function crc32(bytes) {
    let v=0xffffffff;
    for (const b of bytes) v=(v>>>8)^table[(v^b)&255];
    return (v^0xffffffff)>>>0;
  }
  function join(parts) {
    const out=new Uint8Array(parts.reduce((n,x)=>n+x.length,0));
    let offset=0; for(const part of parts){ out.set(part,offset);offset+=part.length; }
    return out;
  }
  function archive(entries) {
    const parts=[], directory=[];
    const u16=v=>Uint8Array.of(v,v>>>8), u32=v=>Uint8Array.of(v,v>>>8,v>>>16,v>>>24);
    let offset=0;
    for (const [name,bytes] of entries) {
      const path=utf8(name), len=u32(bytes.length);
      const common=join([u16(20),u16(0),u16(0),u16(0),u16(33),u32(crc32(bytes)),len,len,u16(path.length),u16(0)]);
      const header=join([u32(0x04034b50),common,path]);
      parts.push(header,bytes);
      directory.push(join([u32(0x02014b50),u16(20),common,u16(0),u16(0),u16(0),u32(0),u32(offset),path]));
      offset+=header.length+bytes.length;
    }
    const central=join(directory), n=u16(entries.length);
    return join([...parts,central,u32(0x06054b50),u32(0),n,n,u32(central.length),u32(offset),u16(0)]);
  }
  // 通常ZIPと修正専用CSVでコード、数量、単価の検査と文字コードを揃える。
  function quantityCSV(lines) {
    if (!lines.length) invalid('修正商品がありません。');
    totals(lines);
    let last = '', csv = '\uFEFF商品コード,数量,評価単価\r\n';
    for (const [code,qty,price] of lines) {
      if (typeof code!=='string'||!/^\d{6}$/.test(code)||code<=last) invalid('商品コードの形式、重複または順序に問題があります。');
      last=code; csv+=code+','+qty+','+price+'\r\n';
    }
    return csv;
  }
  async function bundle(batch) {
    const {date, lines, sessionId, batchId, batchNo, issuedAt, source} = batch;
    const uuid=/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) ||
        new Date(Date.UTC(+date.slice(0,4), +date.slice(5,7), 0)).toISOString().slice(0,10)!==date ||
        !Array.isArray(lines) || !lines.length || !uuid.test(batchId) || !uuid.test(sessionId) ||
        !Number.isInteger(batchNo) || batchNo<=0 || !/^[a-f0-9]{64}$/.test(source) || !Number.isFinite(Date.parse(issuedAt)))
      invalid('発行情報が不正です。履歴から取り直してください。');
    const csv=quantityCSV(lines);
    const csvBytes=utf8(csv), file='stocktake_'+date.replaceAll('-','');
    const plan = {format:'stocktake-sales-v1',date,sessionId,batchId,batchNo,issuedAt,source,
      ...totals(lines),sha256:await sha256(csvBytes)};
    const bytes = archive([['input_csv/'+file+'.csv',csvBytes],['notes/plan.json',utf8(JSON.stringify(plan,null,2)+'\n')]]);
    return {plan,bytes,filename:file+'_'+String(batchNo).padStart(3,'0')+'_'+batchId.slice(0,8)+'.zip'};
  }
  return {parsePrices, decimal, money, totals, bundle, quantityCSV, sha256};
})();
if (typeof module !== 'undefined' && module.exports) module.exports = SalesFiles;
