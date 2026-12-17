const P = PropertiesService.getScriptProperties();
const SOURCE_ID = P.getProperty("SOURCE_ID");
// The private spreadsheet is for store staff, so sheet names, headings and request status/quantity values are Japanese.
// Code uses the English keys below; the partner UI and API stay English.
const SHEETS = {Partners:'取引先',Requests:'発注依頼',Acquisitions:'確保記録',Favorites:'お気に入り',CatalogSnapshot:'カタログ',PriceLog:'価格履歴',LatestChanges:'直近の価格変動',Entry:'確保入力',PriceView:'取引先別の卸価格',Status:'状況',Wholesale:'卸買取',Settings:'設定',Staff:'スタッフ'};
const HEADERS = {
  Partners:['取引先ID','取引先名','パスワード（ハッシュ）','上乗せ率（例 13 ／ 0:15, 1000:12）','有効','上限の既定値','仲介手数料率（%）','表示の絞り込み（JSON）','登録日時'],
  Settings:['項目','値'],
  Staff:['スタッフID','名前','パスワード（ハッシュ）','有効'],
  Requests:['依頼ID','取引先ID','カードID','カード名','型番','セット','数量','上限単価（円）','状態','作成日時','更新日時','上限超過の開始（自動）'],
  Acquisitions:['記録ID','依頼ID','枚数','確定単価（円）','確保日時','仲介手数料率（%）','精算完了日時','受け渡し完了日時'],
  Favorites:['取引先ID','カードID','有効','更新日時'],
  CatalogSnapshot:['カードID','元価格（円）','カード情報（JSON）'],   // row 2 holds {slot,version,count}
  PriceLog:['時点','カードID','元価格（円）'],                        // one row per price change (0 = removed)
  Wholesale:['カードID','カード名','型番','セット','レアリティ','レギュレーション','元の買取価格（円）','増やす率（%）','卸買取価格（円）'],
  LatestChanges:['カードID','変動前（円）','変動後（円）']             // row 2 holds {from,to}
};
const SETUP_SHEETS = ['Partners','Requests','Acquisitions'];
const OLD_HISTORY_SHEET = '（削除可）旧価格履歴';
const STATUS_JA = {ACTIVE:'有効',PAUSED:'一時停止',CANCELLED:'キャンセル'}, UNLIMITED_JA = '無制限';
const MANIFEST_KEY = 'wholesale_catalog_v5', BACKOFF_KEY = 'wholesale_catalog_backoff_v4';
const MIN_CATALOG_RATIO = 0.9;   // refuse a refresh that loses more than 10% of the cards
const REFRESH_BACKOFF_SEC = 300; // wait 5 minutes before retrying a failed/refused refresh
             // set by doPost from the Worker (trusted only after the API key check)
let EXPORT_PENDING = false;      // set when requests, acquisitions, partner rates or base prices change
// Collection list: written to 「集荷リスト」 here and, when Script property EXPORT_ID is set, to 「卸依頼（自動）」 in each spreadsheet listed there (several IDs may be separated by commas).
const COLLECTION_SHEET = '集荷リスト', EXPORT_SHEET = '卸依頼（自動）';
// Broker fee: a share of each partner's sales (確定単価 × 枚数) paid to the intermediary. Never sent to partners.
const DEFAULT_FEE_PCT = 3;
function feePct_(v){if(v===''||v==null)return DEFAULT_FEE_PCT;const n=Number(v);return Number.isFinite(n)&&n>=0&&n<=100?n:DEFAULT_FEE_PCT}
const COLLECTION_HEADERS = ['カードID','カード名','型番','セット','レアリティ','状態','必要枚数','無制限の依頼','買取上限（円）','元価格（円）','依頼した取引先','画像URL'];

// Run once from the editor after adding ADMIN_PASSWORD in Script properties.
function setup_() {
  if (P.getProperty('DATA_ID')) throw new Error('Already initialized.');
  const pass=P.getProperty('ADMIN_PASSWORD'); if (!pass || pass.length<12) throw new Error('Set ADMIN_PASSWORD (12+ characters) first.');
  const db=SpreadsheetApp.create('TCK Wholesale 卸管理（非公開）');
  P.setProperty('PEPPER', Utilities.getUuid()+Utilities.getUuid());
  P.setProperty('ADMIN_HASH', hash_('admin',pass));
  SETUP_SHEETS.forEach((n,i)=>{const s=i===0?db.getSheets()[0].setName(SHEETS[n]):db.insertSheet(SHEETS[n]);s.appendRow(HEADERS[n]);s.setFrozenRows(1);});
  P.setProperty('DATA_ID',db.getId()); P.deleteProperty('ADMIN_PASSWORD');
  P.setProperty('wholesale_ids_v2','1');P.setProperty('wholesale_sheets_ja','1');P.setProperty('wholesale_rates_text_v1','1');P.setProperty('wholesale_partner_defaults_v1','1');P.setProperty('wholesale_fee_v1','1');
  console.log('Private operations spreadsheet: '+db.getUrl());
}
// The browser UI lives on GitHub Pages. No HtmlService page is served, so google.script.run cannot reach this project.
function doGet(){return ContentService.createTextOutput('Not found.');}
function hash_(id,pass){return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(id+'\n'+pass,P.getProperty('PEPPER')));}
function sheet_(key){return SpreadsheetApp.openById(P.getProperty('DATA_ID')).getSheetByName(SHEETS[key]);}
function rows_(key){const s=sheet_(key);ensureGrid_(s,1,HEADERS[key].length);const v=s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,HEADERS[key].length).getValues();if(key==='Requests')v.forEach(r=>{r[6]=qtyIn_(r[6]);r[8]=statusIn_(r[8])});return v;}
// Request quantity/status are stored in Japanese on the sheet and handled as English codes in code (English values are still accepted).
function statusIn_(v){v=String(v).trim();return Object.keys(STATUS_JA).find(k=>STATUS_JA[k]===v)||v.toUpperCase()}
function statusOut_(v){return STATUS_JA[v]||v}
function qtyIn_(v){return v===UNLIMITED_JA||String(v).toUpperCase()==='UNLIMITED'?'UNLIMITED':v}
function qtyOut_(v){return v==='UNLIMITED'?UNLIMITED_JA:v}
function lock_(fn){const l=LockService.getScriptLock();l.waitLock(20000);try{return fn();}finally{l.releaseLock();}}
function eq_(a,b){a=String(a);b=String(b);let v=a.length^b.length;for(let i=0;i<Math.max(a.length,b.length);i++)v|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);return v===0;}
function byId_(a,b){return a.id<b.id?-1:a.id>b.id?1:0}

// ---------- Accounts and sessions ----------
// Optional Script property ADMIN_ID renames the administrator login (default "admin"). The admin hash is always tied to "admin".
function adminId_(){const v=String(P.getProperty('ADMIN_ID')||'admin').trim().toLowerCase();return /^[a-z0-9_-]{1,40}$/.test(v)?v:'admin'}
function safe_(v){const s=String(v??'');return /^[=+\-@]/.test(s)?"'"+s:s;}
// For cells formatted as plain text: a lone "-" (a rarity) stays as is.
function textCell_(v){const s=String(v??'');return /^[=+@]|^-./.test(s)?"'"+s:s;}
function posInt_(v,max=100000000){const n=Number(v);if(!Number.isSafeInteger(n)||n<1||n>max)throw new Error('Enter a valid positive integer.');return n;}
function rates_(v){if(!Array.isArray(v)||!v.length||v.length>20)throw new Error('At least one rate is required.');const a=v.map(x=>({min:Number(x.min),pct:Number(x.pct)}));if(a[0].min!==0||a.some((x,i)=>!Number.isSafeInteger(x.min)||x.min<0||!Number.isFinite(x.pct)||x.pct<0||x.pct>1000||i&&x.min<=a[i-1].min))throw new Error('Rates must begin at 0 with increasing minimum prices and 0–1000% markup.');return a;}
// Markup rates are stored as text: "13" (flat 13%) or "0:15, 1000:12, 10000:10" (from base price: %). Older JSON is still read.
function parseRates_(v){
  if(Array.isArray(v))return rates_(v);
  const s=String(v??'').trim();
  if(!s)throw Error('上乗せ率が空です');
  if(s.startsWith('['))return rates_(JSON.parse(s));
  if(/^\d+(?:\.\d+)?\s*[%％]?$/.test(s))return rates_([{min:0,pct:Number(s.replace(/[%％]/,''))}]);
  return rates_(s.split(/[,、\n]+/).map(x=>x.trim()).filter(Boolean).map(x=>{const m=x.match(/^([\d,]+)\s*[:：]\s*(\d+(?:\.\d+)?)\s*[%％]?$/);if(!m)throw Error('上乗せ率の書き方が正しくありません');return {min:Number(m[1].replace(/,/g,'')),pct:Number(m[2])}}));
}
function ratesOrNull_(v){try{return parseRates_(v)}catch{return null}}
function formatRates_(rates){return rates.length===1?String(rates[0].pct):rates.map(r=>r.min+':'+r.pct).join(', ')}
// ---------- Maximum unit price ----------
// A request's maximum (発注依頼 H列) is one of:
//   fixed : a number, e.g. 5000
//   follow: "+10%（最大¥8,000）" = today's wholesale price +10%, never above ¥8,000
//   none  : "上限なし" = buy at any price
function niceCeil_(x){const unit=x>=10000?1000:x>=1000?100:x>=100?10:1;return Math.ceil((x-1e-8)/unit)*unit}
function pct_(v){const n=Number(v);if(!Number.isFinite(n)||n<0||n>1000||Math.round(n*10)!==n*10)throw new Error('Enter a valid percentage.');return n}
function maxInput_(v){
  if(v&&typeof v==='object'){
    if(v.mode==='none')return {mode:'none'};
    if(v.mode==='follow')return {mode:'follow',pct:pct_(v.pct),cap:posInt_(v.cap)};
    if(v.mode==='fixed')return {mode:'fixed',max:posInt_(v.max)};
    throw new Error('Enter a valid maximum price.');
  }
  const s=String(v??'').trim();
  if(/^(上限なし|なし|no\s*limit|none|unlimited)$/i.test(s))return {mode:'none'};
  const f=s.match(/^\+?\s*(\d+(?:\.\d+)?)\s*[%％]\s*(?:[（(]|\/|,|、)?\s*(?:最大|上限|cap|max)?\s*[¥￥]?\s*([\d,]+)\s*(?:円)?\s*[)）]?$/i);
  if(f)return {mode:'follow',pct:pct_(f[1]),cap:posInt_(f[2].replace(/,/g,''))};
  return {mode:'fixed',max:posInt_(typeof v==='number'?v:s.replace(/[¥￥,\s円]/g,''))};
}
function maxSpec_(v){try{return maxInput_(v)}catch{return null}}
function maxText_(spec){return spec.mode==='fixed'?spec.max:spec.mode==='none'?'上限なし':'+'+spec.pct+'%（最大¥'+spec.cap.toLocaleString('ja-JP')+'）'}
function effectiveMax_(spec,current){
  if(!spec)return 0;
  if(spec.mode==='none')return Infinity;
  if(spec.mode==='fixed')return spec.max;
  return current==null?spec.cap:Math.min(spec.cap,niceCeil_(current*(1+spec.pct/100)));
}
function price_(base,rates){let rate=rates[0].pct;for(const r of rates)if(base>=r.min)rate=r.pct;const p=base*(1+rate/100);const unit=p>=10000?1000:p>=1000?100:p>=100?10:1;const rounded=Math.ceil((p-1e-8)/unit)*unit;const next=rounded>=10000?1000:rounded>=1000?100:rounded>=100?10:1;return Math.ceil(rounded/next)*next;}

// ---------- Catalog ----------
// Stable card ID: the product number in the image URL (unique per card in the source sheet).
// Name or set-code edits in the source sheet no longer change the ID. Other image hosts fall back to a hash of set/number/name.
function cardId_(name,number,set,image){
  const m=String(image||'').match(/^https:\/\/files\.cardrush\.media\/[a-z0-9_-]+\/ocha_products\/(\d+)\.[a-z0-9]+(?:\?.*)?$/i);
  if(m)return 'cr'+m[1];
  return 'h'+Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,[set,number,name].join('\n'),Utilities.Charset.UTF_8)).slice(0,22);
}
// Source: the 「買取価格」 tab of the spreadsheet in Script property SOURCE_ID. Columns are found by their heading, so reordering is safe.
// The wholesale base price is the source 買取価格 plus a markup that depends on the source price (tiers edited in the admin screen,
// kept in the Worker), with the lower digits set to 0 (2–3 digits: ones, 4–5 digits: last two, 6 digits: last three, 7+ digits: last four).
// The result is also written to the 「卸買取」 sheet of the private spreadsheet.
const SOURCE_SHEET = '買取価格';
const DEFAULT_MARKUP = [{min:0,pct:10}];
function markupTiers_(){
  const cache=CacheService.getScriptCache(),hit=cache.get('wholesale_markup_v1');
  if(hit){try{return JSON.parse(hit)}catch{}}
  const ok=t=>Array.isArray(t)&&t.length&&t[0].min===0&&t.every(r=>Number.isSafeInteger(r.min)&&Number.isFinite(r.pct));
  let t;
  try{t=workerFetch_('/sync/state','get').markup}catch(err){console.error('markup fetch failed: '+err)}
  if(ok(t)){P.setProperty('markup_last',JSON.stringify(t));cache.put('wholesale_markup_v1',JSON.stringify(t),30);return t}
  // Worker unreachable or answered with something unusable: keep the last tiers that worked instead of falling back to the default.
  try{const last=JSON.parse(P.getProperty('markup_last')||'null');if(ok(last))return last}catch{}
  return DEFAULT_MARKUP;
}
function markupValid_(t){return Array.isArray(t)&&t.length>0&&t.length<=12&&t[0].min===0&&t.every((r,i)=>Number.isSafeInteger(r.min)&&Number.isFinite(r.pct)&&r.pct>=0&&r.pct<=1000&&(i===0||r.min>t[i-1].min))}
// What a markup setting would change, compared with the prices now in use (nothing is saved).
function markupImpact_(tiers){
  if(!markupValid_(tiers))throw new Error('Invalid markup.');
  const snap=catalogSnapshot_();
  let up=0,down=0,same=0,sumPct=0,maxUp=0,maxDown=0,total=0;
  const perTier=tiers.map(()=>0);
  for(const c of snap.cards){
    if(!(c.raw>0)||!(c.base>0))continue;
    total++;
    const nb=boosted_(c.raw,markupPct_(c.raw,tiers)),d=nb-c.base;
    let ti=0;for(let i=0;i<tiers.length;i++)if(c.raw>=tiers[i].min)ti=i;perTier[ti]++;
    if(d>0){up++;if(d>maxUp)maxUp=d}else if(d<0){down++;if(d<maxDown)maxDown=d}else same++;
    sumPct+=d/c.base*100;
  }
  return {total,up,down,same,avgPct:total?Math.round(sumPct/total*100)/100:0,maxUp,maxDown,perTier};
}
function markupKey_(t){return t.map(r=>r.min+':'+r.pct).join(',')}
function markupPct_(raw,tiers){let pct=tiers[0].pct;for(const r of tiers)if(raw>=r.min)pct=r.pct;return pct}
function boosted_(raw,pct){const x=Math.round(raw*(1+pct/100)*1e6)/1e6,n=String(Math.floor(x)).length,u=n<=1?1:n<=3?10:n<=5?100:n===6?1000:10000;return Math.floor(x/u)*u}
const SOURCE_COLUMNS = {productId:'ocha_product_id',name:'カード',number:'型番',set:'パックコード',rarity:'レアリティ',reg:'レギュレーションブロック',price:'買取価格',image:'画像URL'};
function readCatalog_(tiers){
  const s=SpreadsheetApp.openById(SOURCE_ID).getSheetByName(SOURCE_SHEET);
  if(!s)throw Error('元シートに「'+SOURCE_SHEET+'」タブがありません');
  const last=s.getLastRow();if(last<2)return [];
  const head=s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0].map(h=>String(h).replace(/^\ufeff/,'').trim()),col={};
  for(const [key,label] of Object.entries(SOURCE_COLUMNS)){const i=head.indexOf(label);if(i<0)throw Error('元シートの見出しに「'+label+'」がありません');col[key]=i}
  const values=s.getRange(2,1,last-1,Math.max(...Object.values(col))+1).getDisplayValues(),seen=new Set();let duplicates=0;
  const cards=values.flatMap(r=>{
    const raw=r[col.price].trim(),name=r[col.name].trim(),image=r[col.image].trim(),pid=r[col.productId].trim();
    if(!/^[¥￥]?\s*[\d,]+(?:\.0+)?$/.test(raw))return [];   // blank rows (only the 「カード」 formula) are skipped here
    const rawPrice=Number(raw.replace(/[¥￥,\s]/g,''));
    if(!name||!Number.isSafeInteger(rawPrice)||rawPrice<=0||!/^https:\/\//i.test(image))return [];
    const pct=markupPct_(rawPrice,tiers),base=boosted_(rawPrice,pct);
    if(base<=0)return [];
    const number=r[col.number].trim(),set=r[col.set].trim(),id=/^\d+$/.test(pid)?'cr'+pid:cardId_(name,number,set,image);
    if(seen.has(id)){duplicates++;return []}seen.add(id);
    return [{id,name,number,set,rarity:r[col.rarity].trim(),reg:r[col.reg].trim(),image,base,raw:rawPrice,pct}];
  });
  if(duplicates)console.warn('Skipped '+duplicates+' duplicate product rows');
  return cards;
}
function catalogVersion_(cards,tiersKey){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify([tiersKey,cards.map(c=>[c.id,c.name,c.number,c.set,c.rarity,c.image,c.reg])]),Utilities.Charset.UTF_8));}

function catalogSnapshot_(){
  const cache=CacheService.getScriptCache(),target=slot_();
  const hit=cachedSnapshot_(cache,target);if(hit)return hit;
  return lock_(()=>cachedSnapshot_(cache,target)||refreshSnapshot_(cache,target,false));
}
function cachedSnapshot_(cache,target){
  const raw=cache.get(MANIFEST_KEY);if(!raw)return null;
  try{
    const m=JSON.parse(raw);if(m.slot<target&&!cache.get(BACKOFF_KEY))return null; // stale snapshots are served only while waiting to retry
    if(m.tiers!==markupKey_(markupTiers_()))return null; // the markup was changed in the admin screen
    const keys=Array.from({length:m.parts},(_,i)=>m.prefix+i),data=cache.getAll(keys);
    if(keys.some(k=>!data[k]))return null;
    return {version:m.version,slot:m.slot,tiers:m.tiers,cards:keys.flatMap(k=>JSON.parse(data[k]))};
  }catch{return null;}
}
// Must be called inside lock_. force=true skips the shrink check and the retry wait (admin "取り込む" button).
function refreshSnapshot_(cache,target,force){
  migrateIds_();
  const s=ensureTable_('CatalogSnapshot');
  let snap=readSnapshotSheet_(s);
  const tiers=markupTiers_(),tiersKey=markupKey_(tiers);
  if((!snap||snap.legacy||snap.noReg||snap.slot<target||snap.tiers!==tiersKey)&&(force||!cache.get(BACKOFF_KEY))){
    try{
      const cards=readCatalog_(tiers).sort(byId_);
      if(!cards.length)throw Error('元シートの「'+SOURCE_SHEET+'」に取り込める行がありません');
      const prevCount=snap?snap.cards.length:0;
      if(!force&&prevCount&&cards.length<prevCount*MIN_CATALOG_RATIO)throw Error('件数が前回 '+prevCount+'件 → '+cards.length+'件 に減ったため取り込みを保留しました（元シートの更新途中の可能性）');
      const next={version:catalogVersion_(cards,tiersKey),slot:target,tiers:tiersKey,cards};
      try{recordHistory_(snap,next)}catch(err){console.error('Price history update failed: '+err)}
      writeSnapshotSheet_(s,next);
      P.setProperty('wholesale_sheet_pending','1'); // the store's read-only sheet is rewritten by periodicSync, so saving the markup returns sooner
      P.deleteProperty('wholesale_catalog_error');cache.remove(BACKOFF_KEY);
      snap=next;EXPORT_PENDING=true;
    }catch(err){
      const message=String(err?.message||err);
      P.setProperty('wholesale_catalog_error',JSON.stringify({at:new Date().toISOString(),slot:target,message:message.slice(0,300)}));
      console.error('Catalog refresh failed; keeping previous snapshot: '+message);
      if(!snap)throw err;
      cache.put(BACKOFF_KEY,'1',REFRESH_BACKOFF_SEC);
    }
  }
  if(!snap)throw Error('Catalog unavailable');
  putSnapshotCache_(cache,snap,snap.slot>=target&&!snap.legacy&&!snap.noReg&&snap.tiers===tiersKey?21600:REFRESH_BACKOFF_SEC);
  return snap;
}
function readSnapshotSheet_(s){
  const n=s.getLastRow();if(n<3)return null;
  try{
    const head=s.getRange(1,1,1,3).getDisplayValues()[0],data=s.getRange(2,1,n-1,3).getValues();
    if([HEADERS.CatalogSnapshot,['Card ID','Base JPY','Card JSON']].some(h=>h.join('\t')===head.join('\t'))){
      const meta=JSON.parse(data[0][2]);
      const cards=data.slice(1).filter(r=>r[0]&&Number.isFinite(r[1])&&r[1]>0).map(([id,base,json])=>{const [name,number,set,rarity,image,reg,raw,pct]=JSON.parse(json);return {id:String(id),name,number,set,rarity,image,base,reg:reg??'',raw:raw??base,pct:pct??0}});
      // Snapshots saved before the regulation block / source price were stored are re-read once from the source (noReg).
      const noReg=data.length>1&&JSON.parse(data[1][2]).length<8;
      return typeof meta?.slot==='string'&&typeof meta.version==='string'&&cards.length?{slot:meta.slot,version:meta.version,tiers:meta.tiers||'',cards,noReg}:null;
    }
    // Layout before v14: [JSON card ID, rarity, base] with [slot, version] in row 2.
    const [slot]=data.shift();
    const cards=data.filter(r=>r[0]&&Number.isFinite(r[2])&&r[2]>0).map(([old,rarity,base])=>{const [name,number,set,image]=JSON.parse(old);return {id:cardId_(name,number,set,image),name,number,set,rarity:String(rarity),image,base}}).sort(byId_);
    return typeof slot==='string'&&cards.length?{slot,version:'legacy',cards,legacy:true}:null;
  }catch(err){console.error('Unreadable CatalogSnapshot: '+err);return null}
}
function writeSnapshotSheet_(s,snap){
  const values=[HEADERS.CatalogSnapshot,[snap.slot,'',JSON.stringify({slot:snap.slot,version:snap.version,count:snap.cards.length,tiers:snap.tiers||''})],...snap.cards.map(c=>[c.id,c.base,JSON.stringify([c.name,c.number,c.set,c.rarity,c.image,c.reg??'',c.raw??c.base,c.pct??0])])];
  const old=s.getLastRow();while(values.length<old)values.push(['','','']);
  ensureGrid_(s,values.length,3);
  s.getRange(1,1,values.length,1).setNumberFormat('@');
  s.getRange(1,1,values.length,3).setValues(values);
  SpreadsheetApp.flush();
}
// 「卸買取」: the source price, the markup that applied and the wholesale base price (read-only copy for the store).
function writeWholesaleSheet_(snap){
  const s=ensureTable_('Wholesale'),n=HEADERS.Wholesale.length;
  const rows=snap.cards.map(c=>[c.id,c.name,c.number,c.set,c.rarity,c.reg??'',c.raw??c.base,c.pct??0,c.base]);
  ensureGrid_(s,rows.length+1,n);
  s.getRange(1,1,1,n).setValues([HEADERS.Wholesale]);
  const old=s.getLastRow()-1;if(old>rows.length)s.getRange(rows.length+2,1,old-rows.length,n).clearContent();
  s.getRange(2,1,rows.length,3).setNumberFormat('@');s.getRange(2,7,rows.length,1).setNumberFormat('"¥"#,##0');s.getRange(2,9,rows.length,1).setNumberFormat('"¥"#,##0');
  s.getRange(2,1,rows.length,n).setValues(rows);
  SpreadsheetApp.flush();
}
function putSnapshotCache_(cache,snap,ttl){
  const prefix='wcat:'+Utilities.getUuid()+':',parts=[];let items=[],size=2;
  for(const card of snap.cards){const len=JSON.stringify(card).length+1;if(items.length&&size+len>20000){parts.push(JSON.stringify(items));items=[];size=2}items.push(card);size+=len}
  if(items.length)parts.push(JSON.stringify(items));
  const payload={};parts.forEach((part,i)=>payload[prefix+i]=part);
  try{if(parts.length)cache.putAll(payload,ttl);cache.put(MANIFEST_KEY,JSON.stringify({prefix,parts:parts.length,version:snap.version,slot:snap.slot,tiers:snap.tiers||''}),ttl)}catch{}
}

function catalog_(){return catalogSnapshot_().cards;}

function status_(snap){let error=null;try{error=JSON.parse(P.getProperty('wholesale_catalog_error')||'null')}catch{}let exportError=null;try{exportError=JSON.parse(P.getProperty('wholesale_export_error')||'null')}catch{}const current=slot_();return {slot:snap.slot,current,count:snap.cards.length,upToDate:snap.slot>=current&&!snap.legacy,error,exportAt:P.getProperty('wholesale_export_at')||'',exportError};}

function buyCap_(maximum,rates){
  let best=0;
  for(let i=0;i<rates.length;i++){
    let lo=Math.max(1,rates[i].min),hi=Math.min(maximum,i+1<rates.length?rates[i+1].min-1:maximum);
    while(lo<=hi){const mid=Math.floor((lo+hi)/2);if(price_(mid,rates)<=maximum){best=Math.max(best,mid);lo=mid+1}else hi=mid-1}
  }
  return best;
}
function data_(u){
 const req=rows_('Requests').filter(r=>u.admin||r[1]===u.id);
 if(!req.length)return [];
 const acqById=new Map();for(const a of rows_('Acquisitions')){if(!acqById.has(a[1]))acqById.set(a[1],[]);acqById.get(a[1]).push(a)}
 const partners=u.admin?new Map(rows_('Partners').map(r=>[r[0],r])):null;
 const catalog=new Map(catalog_().map(c=>[c.id,c]));
 return req.map(r=>{
  const a=acqById.get(r[0])||[],collected=a.reduce((sum,x)=>sum+Number(x[2]),0),c=catalog.get(r[2]),partner=partners?.get(r[1]);
  const rates=u.admin?(partner?ratesOrNull_(partner[3]):null):u.rates;
  const current=c&&rates?price_(c.base,rates):null;
  const spec=maxSpec_(r[7]),eff=effectiveMax_(spec,current),noLimit=eff===Infinity,partnerFee=u.admin?feePct_(partner?.[6]):0;
  const status=r[6]!=='UNLIMITED'&&collected>=r[6]?'Completed':r[8]==='CANCELLED'?'Cancelled':r[8]==='PAUSED'||u.admin&&partner?.[4]!==true?'Paused':current===null?'Unavailable':!noLimit&&current>eff?'Over Budget':'Collecting';
  return {id:r[0],cardId:r[2],partner:u.admin?r[1]:undefined,partnerName:u.admin?(partner?.[1]||r[1]):undefined,name:r[3],number:r[4],set:r[5],image:c?.image||'',rarity:c?.rarity||'',quantity:r[6],max:noLimit?null:eff,maxSpec:spec,maxInvalid:!spec,overBy:status==='Over Budget'?current-eff:0,current,status,rawStatus:r[8],collected,remaining:r[6]==='UNLIMITED'?'UNLIMITED':Math.max(0,r[6]-collected),base:u.admin?c?.base:undefined,buyCap:u.admin&&rates?(noLimit?null:buyCap_(eff,rates)):undefined,eligible:u.admin?Boolean(partner?.[4]===true&&r[8]==='ACTIVE'&&(r[6]==='UNLIMITED'||collected<r[6])):undefined,created:new Date(r[9]).toISOString(),overSince:status==='Over Budget'&&r[11] instanceof Date&&!isNaN(r[11])?r[11].toISOString():null,feePct:u.admin?partnerFee:undefined,fee:u.admin?Math.floor(a.reduce((sum,x)=>sum+x[2]*x[3]*(x[5]===''||x[5]==null?partnerFee:feePct_(x[5]))/100,0)+1e-9):undefined,acquisitions:a.map(x=>({quantity:x[2],price:x[3],date:new Date(x[4]).toISOString()})),total:a.reduce((sum,x)=>sum+x[2]*x[3],0)};
 });
}



// ---------- Sheet helpers ----------
function ensureTable_(key){
 const headers=HEADERS[key],db=SpreadsheetApp.openById(P.getProperty('DATA_ID'));let s=db.getSheetByName(SHEETS[key]);
 if(!s){s=db.insertSheet(SHEETS[key]);s.getRange(1,1,1,headers.length).setValues([headers]);s.setFrozenRows(1)}
 // Unused columns still count toward the 10 million cell limit of the spreadsheet.
 if(s.getMaxColumns()>headers.length)s.deleteColumns(headers.length+1,s.getMaxColumns()-headers.length);
 return s;
}
function ensureGrid_(s,rows,cols){if(rows>s.getMaxRows())s.insertRowsAfter(s.getMaxRows(),rows-s.getMaxRows());if(cols>s.getMaxColumns())s.insertColumnsAfter(s.getMaxColumns(),cols-s.getMaxColumns())}
// Price slots start at 03:00 and 15:00 JST (until 2026-12-09 they were 00:00 and 12:00, so older labels still exist).
// Slot labels sort in time order, so a stored slot that is not older than the current one counts as up to date.
function slot_(now=new Date()){const t=new Date(now.getTime()-3*3600000),day=Utilities.formatDate(t,'Asia/Tokyo','yyyy-MM-dd'),hour=Number(Utilities.formatDate(t,'Asia/Tokyo','HH'));return day+(hour<12?' 03:00':' 15:00')}

// ---------- Price history (changes only) ----------
// PriceLog keeps one row per card and slot only when the base price changed (0 = removed from the catalog),
// sorted by card ID then slot so a card's rows are contiguous. LatestChanges holds the newest slot's changes for "Price trends".
function recordHistory_(prev,next){
  const s=ensureTable_('PriceLog'),logged=P.getProperty('wholesale_log_slot')||'';
  let before,from;
  if(prev&&!prev.legacy&&prev.slot===logged&&prev.slot<next.slot){before=new Map(prev.cards.map(c=>[c.id,c.base]));from=prev.slot}
  else {({before,from}=latestLogged_(s,next.slot));if(logged&&logged<next.slot&&logged>from)from=logged}
  const ids=new Set(next.cards.map(c=>c.id)),changes=[],log=[];
  for(const c of next.cards){const b=before.get(c.id);if(b!==c.base)log.push([next.slot,c.id,c.base]);if(b>0&&b!==c.base)changes.push([c.id,b,c.base])}
  for(const [id,b] of before)if(b>0&&!ids.has(id))log.push([next.slot,id,0]);
  if(!logged||logged<next.slot){
    if(log.length){
      const start=s.getLastRow()+1;ensureGrid_(s,start+log.length-1,3);
      s.getRange(start,1,log.length,2).setNumberFormat('@');
      s.getRange(start,1,log.length,3).setValues(log);
      s.getRange(2,1,s.getLastRow()-1,3).sort([{column:2,ascending:true},{column:1,ascending:true}]);
    }
    SpreadsheetApp.flush();P.setProperty('wholesale_log_slot',next.slot);
  }
  const c=ensureTable_('LatestChanges'),values=[[JSON.stringify({from:from||'',to:next.slot}),'',''],...changes];
  const old=c.getLastRow()-1;while(values.length<old)values.push(['','','']);
  ensureGrid_(c,values.length+1,3);
  c.getRange(2,1,values.length,1).setNumberFormat('@');
  c.getRange(2,1,values.length,3).setValues(values);
}
// Latest logged base per card before `slot` (used when the previous snapshot is not known to match the log).
function latestLogged_(s,slot){
  const before=new Map(),at=new Map();let from='';const n=s.getLastRow()-1;
  if(n>0){
    const slots=s.getRange(2,1,n,1).getDisplayValues(),v=s.getRange(2,2,n,2).getValues();
    v.forEach(([id,base],i)=>{const sl=slots[i][0];id=String(id);if(!id||!sl||sl>=slot||!Number.isFinite(base))return;if(!at.has(id)||sl>=at.get(id)){at.set(id,sl);before.set(id,base)}if(sl>from)from=sl});
  }
  return {before,from};
}


// ---------- Collection list export ----------
// One row per card with open requests (active partner, status 有効, quantity left): what to buy and the highest buy price
// that still keeps every partner's maximum (the largest of the per-request caps).
function collectionRows_(list){
  // Split per card into 集荷中 (today's price is within the maximum), 上限超過 and 掲載対象外, so staff see what to buy now.
  const groups=new Map(),order={'集荷中':0,'上限超過':1,'掲載対象外':2};
  for(const r of list){
    if(!r.eligible)continue;
    const state=r.status==='Collecting'?'集荷中':r.status==='Over Budget'?'上限超過':'掲載対象外',key=r.cardId+'|'+state;
    let g=groups.get(key);
    if(!g){g={id:r.cardId,state,name:textCell_(String(r.name).replace(/^'/,'')),number:textCell_(String(r.number).replace(/^'/,'')),set:textCell_(String(r.set).replace(/^'/,'')),rarity:textCell_(r.rarity),qty:0,unlimited:0,cap:0,base:r.base,partners:new Set(),image:r.image};groups.set(key,g)}
    if(r.remaining==='UNLIMITED')g.unlimited++;else g.qty+=r.remaining;
    g.cap=Math.max(g.cap,r.buyCap===null?Infinity:r.buyCap||0);g.partners.add(r.partnerName);
  }
  return [...groups.values()].sort((a,b)=>order[a.state]-order[b.state]||b.cap-a.cap||(a.id<b.id?-1:1)).map(g=>[String(g.id).replace(/^cr/,''),g.name,g.number,g.set,g.rarity,g.state,g.qty||'',g.unlimited||'',g.cap===Infinity?'上限なし':g.cap,g.base??'',[...g.partners].join('、'),g.image]);
}
// Row 1: last update, row 2: headings, row 3+: data in columns A–L. Columns to the right are left alone (for lookup formulas).
function writeCollection_(s,rows,stamp){
  const n=COLLECTION_HEADERS.length;
  ensureGrid_(s,rows.length+2,n);
  s.getRange(1,1).setValue('最終更新：'+stamp+'（依頼・変更・確保記録・取り込みのたびに自動で書き換わります。A〜L列は編集しないでください）');
  s.getRange(2,1,1,n).setValues([COLLECTION_HEADERS]);
  const last=s.getLastRow();if(last>=3)s.getRange(3,1,last-2,n).clearContent();
  if(rows.length){s.getRange(3,1,rows.length,6).setNumberFormat('@');s.getRange(3,11,rows.length,2).setNumberFormat('@');s.getRange(3,1,rows.length,n).setValues(rows.map(r=>[String(r[0]),...r.slice(1)]))}
}
function collectionSheet_(book,name){let s=book.getSheetByName(name);if(!s){s=book.insertSheet(name);s.setFrozenRows(2)}return s}
function exportCollection_(){
  try{
    lock_(()=>{
      const list=data_({admin:true});
      const rows=collectionRows_(list),stamp=Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy/MM/dd HH:mm');
      writeCollection_(collectionSheet_(SpreadsheetApp.openById(P.getProperty('DATA_ID')),COLLECTION_SHEET),rows,stamp);
      // EXPORT_ID may hold several spreadsheet IDs separated by commas, spaces or line breaks; each one gets its own 卸依頼（自動） tab.
      const failed=[];
      for(const id of String(P.getProperty('EXPORT_ID')||'').split(/[\s,、]+/).filter(Boolean)){
        try{writeCollection_(collectionSheet_(SpreadsheetApp.openById(id),EXPORT_SHEET),rows,stamp)}
        catch(err){failed.push(id.slice(0,8)+'…: '+String(err?.message||err).slice(0,120))}
      }
      SpreadsheetApp.flush();
      P.setProperty('wholesale_export_at',stamp);
      if(failed.length)throw new Error('Export failed for '+failed.join(' / '));
    });
    if(P.getProperty('wholesale_export_error'))P.deleteProperty('wholesale_export_error');
  }catch(err){
    P.setProperty('wholesale_export_error',JSON.stringify({at:new Date().toISOString(),message:String(err?.message||err).slice(0,300)}));
    console.error('Collection export failed: '+err);
  }
}

// ---------- One-time migration to stable IDs (runs automatically, keeps the old PriceHistory sheet) ----------
function migrateIds_(){
  if(P.getProperty('wholesale_ids_v2'))return;
  const db=SpreadsheetApp.openById(P.getProperty('DATA_ID'));
  const newId=v=>{const s=String(v);if(!s.startsWith('['))return s;try{const [name,number,set,image]=JSON.parse(s);return cardId_(name,number,set,image)}catch{return s}};
  for(const [key,col] of [['Requests',3],['Favorites',2]]){
    const s=db.getSheetByName(SHEETS[key])||db.getSheetByName(key);if(!s||s.getLastRow()<2)continue;
    const r=s.getRange(2,col,s.getLastRow()-1,1),v=r.getValues();
    if(v.some(x=>String(x[0]).startsWith('[')))r.setValues(v.map(x=>[newId(x[0])]));
  }
  const old=db.getSheetByName('PriceHistory')||db.getSheetByName(OLD_HISTORY_SHEET);
  if(old&&!db.getSheetByName(SHEETS.PriceLog)&&!db.getSheetByName('PriceLog')&&old.getLastRow()>1&&old.getLastColumn()>1){
    const width=old.getLastColumn(),heads=old.getRange(1,1,1,width).getDisplayValues()[0],vals=old.getRange(2,1,old.getLastRow()-1,width).getValues();
    const bySlot=new Map();
    heads.forEach((h,i)=>{const m=String(h).trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?$/);if(i&&m)bySlot.set(m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')+' '+(m[4]?m[4].padStart(2,'0')+':'+m[5]:'00:00'),i)});
    const cols=[...bySlot].sort((a,b)=>a[0]<b[0]?-1:a[0]>b[0]?1:0),entries=new Map();
    for(const r of vals){
      const id=newId(r[0]);if(!id||id.startsWith('['))continue;let prev=null;
      for(const [slot,i] of cols){const base=Number.isFinite(r[i])&&r[i]>0?r[i]:0;if(prev===null&&base===0)continue;if(base!==prev)entries.set(id+'\n'+slot,[slot,id,base]);prev=base}
    }
    const s=ensureTable_('PriceLog'),rows=[...entries.values()];
    if(rows.length){ensureGrid_(s,rows.length+1,3);s.getRange(2,1,rows.length,2).setNumberFormat('@');s.getRange(2,1,rows.length,3).setValues(rows);s.getRange(2,1,rows.length,3).sort([{column:2,ascending:true},{column:1,ascending:true}])}
    if(cols.length)P.setProperty('wholesale_log_slot',cols[cols.length-1][0]);
    SpreadsheetApp.flush();
  }
  P.setProperty('wholesale_ids_v2','1');
}

// ---------- One-time rename of the v14 English sheets to Japanese ----------
function migrateSheetNames_(){
  if(P.getProperty('wholesale_sheets_ja'))return;
  lock_(()=>{
    if(P.getProperty('wholesale_sheets_ja'))return;
    const db=SpreadsheetApp.openById(P.getProperty('DATA_ID'));
    for(const key of Object.keys(SHEETS)){
      const s=db.getSheetByName(key);
      if(!s||db.getSheetByName(SHEETS[key]))continue;
      s.setName(SHEETS[key]);
      ensureGrid_(s,1,HEADERS[key].length);
      s.getRange(1,1,1,HEADERS[key].length).setValues([HEADERS[key]]);
    }
    const r=db.getSheetByName(SHEETS.Requests);
    if(r&&r.getLastRow()>1){const g=r.getRange(2,7,r.getLastRow()-1,3);g.setValues(g.getValues().map(([q,max,st])=>[qtyOut_(qtyIn_(q)),max,statusOut_(statusIn_(st))]))}
    const old=db.getSheetByName('PriceHistory');if(old&&!db.getSheetByName(OLD_HISTORY_SHEET))old.setName(OLD_HISTORY_SHEET);
    if(db.getName()==='TCK Wholesale — Private Operations')db.rename('TCK Wholesale 卸管理（非公開）');
    SpreadsheetApp.flush();
    P.setProperty('wholesale_sheets_ja','1');
  });
}

// One-time conversion of JSON markup rates to the text form, with checkboxes for 有効.
function migrateRates_(){
  if(P.getProperty('wholesale_rates_text_v1'))return;
  lock_(()=>{
    if(P.getProperty('wholesale_rates_text_v1'))return;
    const s=sheet_('Partners'),n=s.getLastRow();
    s.getRange(1,1,1,5).setValues([HEADERS.Partners.slice(0,5)]);
    if(n>=2){
      const g=s.getRange(2,4,n-1,1),v=g.getValues().map(([x])=>{const r=ratesOrNull_(x);return [r?formatRates_(r):x]});
      g.setNumberFormat('@');g.setValues(v);s.getRange(2,5,n-1,1).insertCheckboxes();
    }
    SpreadsheetApp.flush();P.setProperty('wholesale_rates_text_v1','1');
  });
}
function migratePartnerDefaults_(){
  if(P.getProperty('wholesale_partner_defaults_v1'))return;
  lock_(()=>{
    if(P.getProperty('wholesale_partner_defaults_v1'))return;
    const s=sheet_('Partners');ensureGrid_(s,1,6);s.getRange(1,6).setValue(HEADERS.Partners[5]);
    SpreadsheetApp.flush();P.setProperty('wholesale_partner_defaults_v1','1');
  });
}
// Adds 取引先 G 仲介手数料率, 発注依頼 L 上限超過の開始 and 確保記録 F 仲介手数料率 (existing rows get the partner's rate).
function migrateFee_(){
  if(P.getProperty('wholesale_fee_v1'))return;
  lock_(()=>{
    if(P.getProperty('wholesale_fee_v1'))return;
    const ps=sheet_('Partners'),rs=sheet_('Requests'),as=sheet_('Acquisitions');
    ensureGrid_(ps,1,7);ps.getRange(1,7).setValue(HEADERS.Partners[6]);
    ensureGrid_(rs,1,12);rs.getRange(1,12).setValue(HEADERS.Requests[11]);
    ensureGrid_(as,1,6);as.getRange(1,6).setValue(HEADERS.Acquisitions[5]);
    const partners=rows_('Partners');
    if(partners.length){const g=ps.getRange(2,7,partners.length,1);g.setValues(partners.map(p=>[p[0]&&(p[6]===''||p[6]==null)?DEFAULT_FEE_PCT:p[6]]))}
    const acq=rows_('Acquisitions');
    if(acq.length){const req=new Map(rows_('Requests').map(r=>[r[0],r[1]])),rate=new Map(partners.map(p=>[p[0],feePct_(p[6])]));as.getRange(2,6,acq.length,1).setValues(acq.map(a=>[a[1]&&(a[5]===''||a[5]==null)?rate.get(req.get(a[1]))??DEFAULT_FEE_PCT:a[5]]))}
    SpreadsheetApp.flush();P.setProperty('wholesale_fee_v1','1');
  });
}
function migrateAll_(){migrateSheetNames_();migrateRates_();migratePartnerDefaults_();migrateFee_();}

// ---------- Cloudflare Worker sync ----------
// The site and the API run on the Cloudflare Worker (data in D1). This project only:
//   1. reads the source price sheet at 03:00 / 15:00 JST and pushes the cards to the Worker (pushCatalog_),
//   2. copies partners / requests / acquisitions from the Worker to this spreadsheet and writes the collection
//      lists (mirror_), after every change on the site (the Worker calls doPost 'mirror') and every 10 minutes.
// The sheets are a read-only copy: changes are made in the admin screen of the site.
const WORKER_URL = 'https://tck-wholesale-api.sengoku-akb.workers.dev';
function workerFetch_(path,method,body){
  const r=UrlFetchApp.fetch(WORKER_URL+path,{method:method||'get',headers:{'X-Sync-Key':P.getProperty('API_KEY')},contentType:'text/plain; charset=utf-8',payload:body,muteHttpExceptions:true});
  let x;try{x=JSON.parse(r.getContentText())}catch{x=null}
  if(r.getResponseCode()!==200||!x||x.ok===false)throw Error('Worker '+path+' failed ('+r.getResponseCode()+'): '+String(x?.error||r.getContentText()).slice(0,200));
  return x;
}
// Sends the snapshot when the Worker has a different version or an older slot (prices unchanged since the last slot).
// quiet=true (first import) skips the price change log.
function pushCatalog_(snap,quiet){
  const state=workerFetch_('/sync/state','get');
  if(state.version===snap.version&&String(state.slot||'')>=snap.slot)return false;
  const q='?slot='+encodeURIComponent(snap.slot)+'&version='+encodeURIComponent(snap.version)+(quiet?'&quiet=1':'');
  const rows=snap.cards.map(c=>[c.id,c.name,c.number,c.set,c.rarity,c.image,c.base,c.reg??'']);
  for(let i=0;i<rows.length;i+=1500)workerFetch_('/sync/cards'+q,'post',JSON.stringify(rows.slice(i,i+1500)));
  workerFetch_('/sync/commit'+q,'post',JSON.stringify(rows.map(r=>r[0])));
  return true;
}
function reportMeta_(x){try{workerFetch_('/sync/meta','post',JSON.stringify(x))}catch(err){console.error('reportMeta_: '+err)}}
function ensurePushed_(){
  try{pushCatalog_(catalogSnapshot_(),false);if(P.getProperty('wholesale_catalog_error'))reportMeta_({catalog_error:JSON.parse(P.getProperty('wholesale_catalog_error'))})}
  catch(err){console.error('Catalog push failed: '+err);reportMeta_({catalog_error:{at:new Date().toISOString(),message:('Cloudflareへの送信に失敗: '+String(err?.message||err)).slice(0,300)}})}
}
// Copy the Worker's data into 取引先 / 発注依頼 / 確保記録, then rewrite 集荷リスト and 買取管理スプレッドシート「卸依頼（自動）」.
function mirror_(){
  const d=workerFetch_('/sync/dump','get'),date=v=>v?new Date(v):'';
  lock_(()=>{
    writeTable_('Partners',d.partners.map(p=>[p[0],safe_(p[1]),p[2],p[3],p[4]===true,safe_(p[5]),p[6],p[7]||'',p[8]?new Date(p[8]):'']),[4,6,8]);
    // Kept on the Worker only: the markup tiers. Written here so migrateToWorker can restore them.
    writeTable_('Settings',[['増やす%（JSON）',JSON.stringify(d.markup||DEFAULT_MARKUP)]],[1,2]);
    // Store staff accounts (kept here so migrateToWorker can restore them).
    writeTable_('Staff',(d.staff||[]).map(t=>[t[0],safe_(t[1]),t[2],t[3]===true]),[2]);
    writeTable_('Requests',d.requests.map(r=>[r[0],r[1],r[2],textCell_(r[3]),textCell_(r[4]),textCell_(r[5]),r[6],r[7],r[8],date(r[9]),date(r[10]),date(r[11])]),[3,4,5,6]);
    writeTable_('Acquisitions',d.acquisitions.map(a=>[a[0],a[1],a[2],a[3],date(a[4]),a[5],date(a[6]),date(a[7])]),[]);
    const ps=sheet_('Partners');if(d.partners.length)ps.getRange(2,5,d.partners.length,1).insertCheckboxes();
    SpreadsheetApp.flush();
  });
  exportCollection_();writeStatus_();
  reportMeta_({export_at:P.getProperty('wholesale_export_at')||null,export_error:JSON.parse(P.getProperty('wholesale_export_error')||'null')});
}
// textCols: 1-based columns stored as plain text.
function writeTable_(key,rows,textCols){
  const s=ensureTable_(key),n=HEADERS[key].length,old=s.getLastRow()-1;
  ensureGrid_(s,rows.length+1,n);
  s.getRange(1,1,1,n).setValues([HEADERS[key]]);
  if(old>rows.length)s.getRange(rows.length+2,1,old-rows.length,n).clearContent().clearDataValidations();
  // The sheets are written by this script only; old hand-entry validation rules must not reject a mirrored value.
  if(rows.length){const body=s.getRange(2,1,rows.length,n);body.clearDataValidations();for(const c of textCols)s.getRange(2,c,rows.length,1).setNumberFormat('@');body.setValues(rows)}
}
function writeWholesalePending_(){
  if(!P.getProperty('wholesale_sheet_pending'))return;
  try{writeWholesaleSheet_(catalogSnapshot_());P.deleteProperty('wholesale_sheet_pending')}catch(err){console.error('Wholesale sheet failed: '+err)}
}
function periodicSync(){
  try{migrateAll_();ensurePushed_();writeWholesalePending_();mirror_()}
  catch(err){console.error('periodicSync: '+(err?.stack||err))}
}
// Run once from the editor: keeps only the 10-minute timer (the sheets are no longer edited by hand).
function installTriggers(){
  ScriptApp.getProjectTriggers().filter(t=>['onSheetEdit','onSheetChange','periodicSync'].includes(t.getHandlerFunction())).forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('periodicSync').timeBased().everyMinutes(10).create();
  console.log('Triggers: '+ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction()).join(', '));
}
// Old installable triggers may still call these until installTriggers is run again.
function onSheetEdit(){}
function onSheetChange(){}
// Called only by the Worker with the API key.
function doPost(e){
  const json=x=>ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
  try{
    const x=JSON.parse(e?.postData?.contents||'{}'),expected=P.getProperty('API_KEY');
    if(!expected||expected.length<32||typeof x.key!=='string'||!eq_(x.key,expected))return json({ok:false,error:'Invalid request.'});
    migrateAll_();
    if(x.action==='mirror'){mirror_();return json({ok:true})}
    if(x.action==='markupImpact')return json({ok:true,result:markupImpact_(x.args&&x.args[0])});
    if(x.action==='refreshCatalog'){
      const cache=CacheService.getScriptCache();cache.remove('wholesale_markup_v1'); // the markup may have just been saved: read it fresh
      const snap=lock_(()=>refreshSnapshot_(cache,slot_(),true));
      pushCatalog_(snap,false); // the sheet copies (Wholesale, mirror) are refreshed by the next periodicSync
      return json({ok:true,result:status_(snap)});
    }
    return json({ok:false,error:'Invalid request.'});
  }catch(err){console.error('doPost: '+(err?.stack||err));return json({ok:false,error:String(err?.message||err).slice(0,300)})}
}
// One-time move of the spreadsheet data to the Worker (run from the editor). Safe to run again: accounts are replaced.
function migrateToWorker(){
  migrateAll_();
  const snap=catalogSnapshot_();
  pushCatalog_(snap,true);
  const s=sheet_('PriceLog'),n=s.getLastRow()-1,log=[];
  if(n>0){
    const slots=s.getRange(2,1,n,1).getDisplayValues(),v=s.getRange(2,2,n,2).getValues(),last=new Map();
    v.map((r,i)=>[String(r[0]),slots[i][0],r[1]]).filter(r=>r[0]&&r[1]&&Number.isFinite(r[2])).sort((a,b)=>a[0]<b[0]?-1:a[0]>b[0]?1:a[1]<b[1]?-1:a[1]>b[1]?1:0)
      .forEach(([id,slot,base])=>{log.push([id,slot,base,last.has(id)?last.get(id):null]);last.set(id,base)});
  }
  for(let i=0;i<log.length;i+=4000)workerFetch_('/sync/import?kind=pricelog','post',JSON.stringify(log.slice(i,i+4000)));
  let from='';try{const c=sheet_('LatestChanges');from=JSON.parse(c.getRange(2,1).getValue()).from||''}catch{}
  let markup=null;try{const st=rows_('Settings').find(r=>String(r[0]).indexOf('増やす%')===0);if(st)markup=JSON.parse(String(st[1]))}catch{}
  workerFetch_('/sync/import?kind=meta','post',JSON.stringify({markup,pepper:P.getProperty('PEPPER'),admin_id:String(P.getProperty('ADMIN_ID')||'admin').trim().toLowerCase(),admin_hash:P.getProperty('ADMIN_HASH'),from_slot:from}));
  const iso=v=>v&&typeof v.getTime==='function'&&!isNaN(v.getTime())?v.toISOString():'';
  const fav=sheet_('Favorites'),favs=fav&&fav.getLastRow()>1?fav.getRange(2,1,fav.getLastRow()-1,4).getValues().filter(f=>f[0]&&f[1]).map(f=>[f[0],String(f[1]),f[2]===true,iso(f[3])]):[];
  const plain=v=>String(v??'').replace(/^'/,'');
  workerFetch_('/sync/import?kind=accounts','post',JSON.stringify({
    partners:rows_('Partners').filter(p=>p[0]).map(p=>[p[0],plain(p[1]),p[2],String(p[3]),p[4]===true,plain(p[5]),p[6]===''?'':Number(p[6]),String(p[7]||''),iso(p[8])]),
    requests:rows_('Requests').filter(r=>r[0]).map(r=>[r[0],r[1],String(r[2]),plain(r[3]),plain(r[4]),plain(r[5]),r[6],r[7],r[8],iso(r[9])||new Date().toISOString(),iso(r[10])||iso(r[9])||new Date().toISOString(),iso(r[11])]),
    acquisitions:rows_('Acquisitions').filter(a=>a[0]).map(a=>[a[0],a[1],Number(a[2]),Number(a[3]),iso(a[4])||new Date().toISOString(),a[5]===''?'':Number(a[5]),iso(a[6]),iso(a[7])]),
    staff:sheet_('Staff')?rows_('Staff').filter(t=>t[0]).map(t=>[t[0],plain(t[1]),t[2],t[3]===true]):undefined,
    favorites:favs}));
  mirror_();
  console.log('Moved to the Worker: '+snap.cards.length+' cards, '+log.length+' price log rows');
}
function writeStatus_(){
  try{
    const db=SpreadsheetApp.openById(P.getProperty('DATA_ID'));let s=db.getSheetByName(SHEETS.Status);if(!s)s=db.insertSheet(SHEETS.Status);
    const st=status_(catalogSnapshot_()),fmt=iso=>iso?Utilities.formatDate(new Date(iso),'Asia/Tokyo','yyyy/MM/dd HH:mm'):'';
    const values=[
      ['取り込み・書き出しの状況',''],
      ['この表の更新',Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy/MM/dd HH:mm')],
      ['',''],
      ['価格の取り込み時点',st.slot],
      ['現在の時点',st.current],
      ['取り込み件数',st.count],
      ['取り込みの状態',st.upToDate?'最新':'保留中（管理画面「ダッシュボード」の「今すぐ取り込む」で反映できます）'],
      ['直近の取り込みエラー',st.error?fmt(st.error.at)+' '+st.error.message:'なし'],
      ['集荷リストの最終書き出し',st.exportAt||'まだありません'],
      ['書き出しエラー',st.exportError?fmt(st.exportError.at)+' '+st.exportError.message:'なし']];
    ensureGrid_(s,values.length,2);
    s.getRange(1,1,values.length,2).setValues(values.map(r=>[r[0],typeof r[1]==='string'?safe_(r[1]):r[1]]));
  }catch(err){console.error('writeStatus_: '+err)}
}

