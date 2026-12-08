const P = PropertiesService.getScriptProperties();
const SOURCE_ID = P.getProperty("SOURCE_ID");
// The private spreadsheet is for store staff, so sheet names, headings and request status/quantity values are Japanese.
// Code uses the English keys below; the partner UI and API stay English.
const SHEETS = {Partners:'取引先',Requests:'発注依頼',Acquisitions:'確保記録',Favorites:'お気に入り',CatalogSnapshot:'カタログ',PriceLog:'価格履歴',LatestChanges:'直近の価格変動',Entry:'確保入力',PriceView:'取引先別の卸価格',Status:'状況'};
const HEADERS = {
  Partners:['取引先ID','取引先名','パスワード（ハッシュ）','上乗せ率（例 13 ／ 0:15, 1000:12）','有効','上限の既定値','仲介手数料率（%）'],
  Requests:['依頼ID','取引先ID','カードID','カード名','型番','セット','数量','上限単価（円）','状態','作成日時','更新日時','上限超過の開始（自動）'],
  Acquisitions:['記録ID','依頼ID','枚数','確定単価（円）','確保日時','仲介手数料率（%）'],
  Favorites:['取引先ID','カードID','有効','更新日時'],
  CatalogSnapshot:['カードID','元価格（円）','カード情報（JSON）'],   // row 2 holds {slot,version,count}
  PriceLog:['時点','カードID','元価格（円）'],                        // one row per price change (0 = removed)
  LatestChanges:['カードID','変動前（円）','変動後（円）']             // row 2 holds {from,to}
};
const SETUP_SHEETS = ['Partners','Requests','Acquisitions'];
const OLD_HISTORY_SHEET = '（削除可）旧価格履歴';
const STATUS_JA = {ACTIVE:'有効',PAUSED:'一時停止',CANCELLED:'キャンセル'}, UNLIMITED_JA = '無制限';
const MANIFEST_KEY = 'wholesale_catalog_v4', BACKOFF_KEY = 'wholesale_catalog_backoff_v4';
const MIN_CATALOG_RATIO = 0.9;   // refuse a refresh that loses more than 10% of the cards
const REFRESH_BACKOFF_SEC = 300; // wait 5 minutes before retrying a failed/refused refresh
let REQUEST_IP = '';             // set by doPost from the Worker (trusted only after the API key check)
let EXPORT_PENDING = false;      // set when requests, acquisitions, partner rates or base prices change
// Collection list: written to 「集荷リスト」 here and, when Script property EXPORT_ID is set, to 「卸依頼（自動）」 in that spreadsheet.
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
function rows_(key){const s=sheet_(key);const v=s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,HEADERS[key].length).getValues();if(key==='Requests')v.forEach(r=>{r[6]=qtyIn_(r[6]);r[8]=statusIn_(r[8])});return v;}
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
// Failed logins are counted per client IP (IPv6 per /64), so nobody can lock another person out from elsewhere.
function ipBucket_(ip){
  ip=String(ip||'').trim().toLowerCase();
  if(!/^[0-9a-f:.]{2,45}$/.test(ip))return 'unknown';
  if(!ip.includes(':'))return ip;
  const [head,tail]=ip.split('::'),h=head?head.split(':'):[],t=tail===undefined?[]:tail?tail.split(':'):[];
  const full=tail===undefined?h:[...h,...Array(Math.max(0,8-h.length-t.length)).fill('0'),...t];
  return full.slice(0,4).map(x=>x.replace(/^0+(?=.)/,'')||'0').join(':')+'::/64';
}
const SESSION24_PREFIX='wholesale_session_v2:';
const SESSION24_MS=24*60*60*1000;
function sessionKey_(token){return SESSION24_PREFIX+Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,token))}
function cleanupSessions_(){
  const now=Date.now();if(now-Number(P.getProperty('wholesale_session_gc')||0)<3600000)return;
  const all=P.getProperties();
  Object.keys(all).filter(k=>k.startsWith(SESSION24_PREFIX)).forEach(k=>{try{const r=JSON.parse(all[k]);if(!r.expiresAt||r.expiresAt<=now)P.deleteProperty(k)}catch{P.deleteProperty(k)}});
  P.setProperty('wholesale_session_gc',String(now))
}
function login_(id,password){
  id=String(id||'').trim().toLowerCase();
  if(!/^[a-z0-9_-]{1,40}$/.test(id)||typeof password!=='string'||password.length>256)throw new Error('Invalid credentials.');
  const cache=CacheService.getScriptCache(),ip=ipBucket_(REQUEST_IP),kId='fail:'+id+':'+ip,kIp='failip:'+ip;
  const nId=Number(cache.get(kId)||0),nIp=Number(cache.get(kIp)||0);
  if(nId>=8||nIp>=30)throw new Error('Try again later.');
  const admin=id===adminId_();
  const partner=admin?null:rows_('Partners').find(r=>r[0]===id&&r[4]===true);
  const expected=admin?P.getProperty('ADMIN_HASH'):partner?.[2];
  if(!expected||!eq_(expected,hash_(admin?'admin':id,password))){cache.putAll({[kId]:String(nId+1),[kIp]:String(nIp+1)},900);throw new Error('Invalid credentials.')}
  cache.remove(kId);cleanupSessions_();
  const token=Utilities.getUuid()+Utilities.getUuid(),expiresAt=Date.now()+SESSION24_MS;
  P.setProperty(sessionKey_(token),JSON.stringify({id,expiresAt,credential:expected}));
  return {token,role:admin?'admin':'partner',name:admin?'Administrator':partner[1],accountId:id,expiresAt};
}
function auth_(token,admin=false){
  if(typeof token!=='string'||!/^[-a-f0-9]{72}$/.test(token))throw new Error('Sign in again.');
  const key=sessionKey_(token),raw=P.getProperty(key);let record=null,id=null;
  if(raw){try{record=JSON.parse(raw)}catch{}if(!record?.id||!record.expiresAt||record.expiresAt<=Date.now()){P.deleteProperty(key);throw new Error('Sign in again.')}id=record.id}
  else {id=CacheService.getScriptCache().get('session:'+token)} // Existing pre-update sessions retain their original expiry.
  const adminId=adminId_();
  if(!id||admin&&id!==adminId)throw new Error('Sign in again.');
  if(id===adminId){
    if(record&&!eq_(record.credential,P.getProperty('ADMIN_HASH'))){P.deleteProperty(key);throw new Error('Sign in again.')}
    return {id,admin:true};
  }
  const r=rows_('Partners').find(x=>x[0]===id&&x[4]===true);
  if(!r){if(record)P.deleteProperty(key);throw new Error('Account disabled.')}
  if(record&&!eq_(record.credential,r[2])){P.deleteProperty(key);throw new Error('Sign in again.')}
  const rates=ratesOrNull_(r[3]);if(!rates)throw new Error('Account disabled.');   // fix the rate text in 取引先 to re-enable
  return {id,name:r[1],rates,admin:false};
}
function logout_(token){if(typeof token==='string'&&/^[-a-f0-9]{72}$/.test(token)){P.deleteProperty(sessionKey_(token));CacheService.getScriptCache().remove('session:'+token)}}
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
// Partner default for cards added to the request list (取引先 F列): "金額 +10%", "追従 +10%（最大 +30%）", "上限なし". Empty = 金額 +0%.
function parseDefault_(v){
  const s=String(v??'').trim();
  if(!s)return {mode:'fixed',pct:0};
  if(/^(上限なし|なし|none|no\s*limit)$/i.test(s))return {mode:'none'};
  let m=s.match(/^(?:金額|fixed)?\s*\+?\s*(\d+(?:\.\d+)?)\s*[%％]$/i);if(m)return {mode:'fixed',pct:pct_(m[1])};
  m=s.match(/^(?:追従|follow)\s*\+?\s*(\d+(?:\.\d+)?)\s*[%％]\s*[（(]?\s*(?:最大|cap|max)\s*\+?\s*(\d+(?:\.\d+)?)\s*[%％]\s*[)）]?$/i);
  if(m){const pct=pct_(m[1]),capPct=pct_(m[2]);if(capPct<pct)throw new Error('The cap must be at least the follow percentage.');return {mode:'follow',pct,capPct}}
  throw new Error('Enter a valid default.');
}
function defaultInput_(v){
  if(!v||typeof v!=='object')throw new Error('Enter a valid default.');
  if(v.mode==='none')return {mode:'none'};
  if(v.mode==='fixed')return {mode:'fixed',pct:pct_(v.pct)};
  if(v.mode==='follow'){const pct=pct_(v.pct),capPct=pct_(v.capPct);if(capPct<pct)throw new Error('The cap must be at least the follow percentage.');return {mode:'follow',pct,capPct}}
  throw new Error('Enter a valid default.');
}
function defaultText_(d){return d.mode==='none'?'上限なし':d.mode==='fixed'?'金額 +'+d.pct+'%':'追従 +'+d.pct+'%（最大 +'+d.capPct+'%）'}
// Turn a "how" (same shape as a partner default) into a request maximum at today's price.
function specFromDefault_(d,current){
  if(d.mode==='none')return {mode:'none'};
  if(d.mode==='fixed')return {mode:'fixed',max:niceCeil_(current*(1+d.pct/100))};
  return {mode:'follow',pct:d.pct,cap:niceCeil_(current*(1+d.capPct/100))};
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
const SOURCE_SHEET = '買取価格';
const SOURCE_COLUMNS = {productId:'ocha_product_id',name:'カード',number:'型番',set:'パックコード',rarity:'レアリティ',price:'買取価格',image:'画像URL'};
function readCatalog_(){
  const s=SpreadsheetApp.openById(SOURCE_ID).getSheetByName(SOURCE_SHEET);
  if(!s)throw Error('元シートに「'+SOURCE_SHEET+'」タブがありません');
  const last=s.getLastRow();if(last<2)return [];
  const head=s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0].map(h=>String(h).replace(/^\ufeff/,'').trim()),col={};
  for(const [key,label] of Object.entries(SOURCE_COLUMNS)){const i=head.indexOf(label);if(i<0)throw Error('元シートの見出しに「'+label+'」がありません');col[key]=i}
  const values=s.getRange(2,1,last-1,Math.max(...Object.values(col))+1).getDisplayValues(),seen=new Set();let duplicates=0;
  const cards=values.flatMap(r=>{
    const raw=r[col.price].trim(),name=r[col.name].trim(),image=r[col.image].trim(),pid=r[col.productId].trim();
    if(!/^[¥￥]?\s*[\d,]+(?:\.0+)?$/.test(raw))return [];   // blank rows (only the 「カード」 formula) are skipped here
    const base=Number(raw.replace(/[¥￥,\s]/g,''));
    if(!name||!Number.isSafeInteger(base)||base<=0||!/^https:\/\//i.test(image))return [];
    const number=r[col.number].trim(),set=r[col.set].trim(),id=/^\d+$/.test(pid)?'cr'+pid:cardId_(name,number,set,image);
    if(seen.has(id)){duplicates++;return []}seen.add(id);
    return [{id,name,number,set,rarity:r[col.rarity].trim(),image,base}];
  });
  if(duplicates)console.warn('Skipped '+duplicates+' duplicate product rows');
  return cards;
}
function catalogVersion_(cards){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(cards.map(c=>[c.id,c.name,c.number,c.set,c.rarity,c.image])),Utilities.Charset.UTF_8));}

function catalogSnapshot_(){
  const cache=CacheService.getScriptCache(),target=slot_();
  const hit=cachedSnapshot_(cache,target);if(hit)return hit;
  return lock_(()=>cachedSnapshot_(cache,target)||refreshSnapshot_(cache,target,false));
}
function cachedSnapshot_(cache,target){
  const raw=cache.get(MANIFEST_KEY);if(!raw)return null;
  try{
    const m=JSON.parse(raw);if(m.slot!==target&&!cache.get(BACKOFF_KEY))return null; // stale snapshots are served only while waiting to retry
    const keys=Array.from({length:m.parts},(_,i)=>m.prefix+i),data=cache.getAll(keys);
    if(keys.some(k=>!data[k]))return null;
    return {version:m.version,slot:m.slot,cards:keys.flatMap(k=>JSON.parse(data[k]))};
  }catch{return null;}
}
// Must be called inside lock_. force=true skips the shrink check and the retry wait (admin "取り込む" button).
function refreshSnapshot_(cache,target,force){
  migrateIds_();
  const s=ensureTable_('CatalogSnapshot');
  let snap=readSnapshotSheet_(s);
  if((!snap||snap.legacy||snap.slot!==target)&&(force||!cache.get(BACKOFF_KEY))){
    try{
      const cards=readCatalog_().sort(byId_);
      if(!cards.length)throw Error('元シートの「'+SOURCE_SHEET+'」に取り込める行がありません');
      const prevCount=snap?snap.cards.length:0;
      if(!force&&prevCount&&cards.length<prevCount*MIN_CATALOG_RATIO)throw Error('件数が前回 '+prevCount+'件 → '+cards.length+'件 に減ったため取り込みを保留しました（元シートの更新途中の可能性）');
      const next={version:catalogVersion_(cards),slot:target,cards};
      try{recordHistory_(snap,next)}catch(err){console.error('Price history update failed: '+err)}
      writeSnapshotSheet_(s,next);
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
  putSnapshotCache_(cache,snap,snap.slot===target&&!snap.legacy?21600:REFRESH_BACKOFF_SEC);
  return snap;
}
function readSnapshotSheet_(s){
  const n=s.getLastRow();if(n<3)return null;
  try{
    const head=s.getRange(1,1,1,3).getDisplayValues()[0],data=s.getRange(2,1,n-1,3).getValues();
    if([HEADERS.CatalogSnapshot,['Card ID','Base JPY','Card JSON']].some(h=>h.join('\t')===head.join('\t'))){
      const meta=JSON.parse(data[0][2]);
      const cards=data.slice(1).filter(r=>r[0]&&Number.isFinite(r[1])&&r[1]>0).map(([id,base,json])=>{const [name,number,set,rarity,image]=JSON.parse(json);return {id:String(id),name,number,set,rarity,image,base}});
      return typeof meta?.slot==='string'&&typeof meta.version==='string'&&cards.length?{slot:meta.slot,version:meta.version,cards}:null;
    }
    // Layout before v14: [JSON card ID, rarity, base] with [slot, version] in row 2.
    const [slot]=data.shift();
    const cards=data.filter(r=>r[0]&&Number.isFinite(r[2])&&r[2]>0).map(([old,rarity,base])=>{const [name,number,set,image]=JSON.parse(old);return {id:cardId_(name,number,set,image),name,number,set,rarity:String(rarity),image,base}}).sort(byId_);
    return typeof slot==='string'&&cards.length?{slot,version:'legacy',cards,legacy:true}:null;
  }catch(err){console.error('Unreadable CatalogSnapshot: '+err);return null}
}
function writeSnapshotSheet_(s,snap){
  const values=[HEADERS.CatalogSnapshot,[snap.slot,'',JSON.stringify({slot:snap.slot,version:snap.version,count:snap.cards.length})],...snap.cards.map(c=>[c.id,c.base,JSON.stringify([c.name,c.number,c.set,c.rarity,c.image])])];
  const old=s.getLastRow();while(values.length<old)values.push(['','','']);
  ensureGrid_(s,values.length,3);
  s.getRange(1,1,values.length,1).setNumberFormat('@');
  s.getRange(1,1,values.length,3).setValues(values);
  SpreadsheetApp.flush();
}
function putSnapshotCache_(cache,snap,ttl){
  const prefix='wcat:'+Utilities.getUuid()+':',parts=[];let items=[],size=2;
  for(const card of snap.cards){const len=JSON.stringify(card).length+1;if(items.length&&size+len>20000){parts.push(JSON.stringify(items));items=[];size=2}items.push(card);size+=len}
  if(items.length)parts.push(JSON.stringify(items));
  const payload={};parts.forEach((part,i)=>payload[prefix+i]=part);
  try{if(parts.length)cache.putAll(payload,ttl);cache.put(MANIFEST_KEY,JSON.stringify({prefix,parts:parts.length,version:snap.version,slot:snap.slot}),ttl)}catch{}
}

function catalog_(){return catalogSnapshot_().cards;}
function publicCatalog_(){const snap=catalogSnapshot_();return {version:snap.version,cards:snap.cards.map(({base,...c})=>c)};}
function catalogRows_(snap,prices){return snap.cards.map((c,i)=>[c.id,c.name,c.number,c.set,c.rarity,c.image,prices[i]])}

function getPrices_(token,version){
  const u=auth_(token);if(u.admin)throw Error('Partner access required.');
  const snap=catalogSnapshot_();
  const prices=snap.cards.map(c=>price_(c.base,u.rates));
  if(version===snap.version)return {version:snap.version,slot:snap.slot,prices};
  return {version:snap.version,slot:snap.slot,rows:catalogRows_(snap,prices)};
}
function catalogStatus_(token){auth_(token,true);if(!P.getProperty('wholesale_export_at'))EXPORT_PENDING=true;return status_(catalogSnapshot_());}
function refreshCatalog_(token){auth_(token,true);const cache=CacheService.getScriptCache(),target=slot_();return status_(lock_(()=>refreshSnapshot_(cache,target,true)));}
function status_(snap){let error=null;try{error=JSON.parse(P.getProperty('wholesale_catalog_error')||'null')}catch{}let exportError=null;try{exportError=JSON.parse(P.getProperty('wholesale_export_error')||'null')}catch{}const current=slot_();return {slot:snap.slot,current,count:snap.cards.length,upToDate:snap.slot===current&&!snap.legacy,error,exportAt:P.getProperty('wholesale_export_at')||'',exportError};}

// ---------- Requests ----------
function submitRequests_(token,items){const u=auth_(token);if(u.admin||!Array.isArray(items)||!items.length||items.length>100)throw new Error('Invalid request.');const map=new Map(catalog_().map(c=>[c.id,c]));const now=new Date();const data=items.map(x=>{const c=map.get(x.id);if(!c)throw new Error('Card unavailable. Refresh the catalog.');const qty=x.quantity==='UNLIMITED'?'UNLIMITED':posInt_(x.quantity,1000000);const max=maxText_(maxInput_(x.max));return [Utilities.getUuid(),u.id,c.id,safe_(c.name),safe_(c.number),safe_(c.set),qtyOut_(qty),max,statusOut_('ACTIVE'),now,now];});EXPORT_PENDING=true;return lock_(()=>{const s=sheet_('Requests'),start=s.getLastRow()+1;ensureGrid_(s,start+data.length-1,11);s.getRange(start,3,data.length,4).setNumberFormat('@');s.getRange(start,1,data.length,11).setValues(data);return data.length;});}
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
function listRequests_(token){return data_(auth_(token));}
function updateRequest_(token,id,quantity,max,status){const u=auth_(token);EXPORT_PENDING=true;return lock_(()=>{const rows=rows_('Requests');const i=rows.findIndex(r=>r[0]===id&&(u.admin||r[1]===u.id));if(i<0)throw new Error('Request not found.');const r=rows[i];const collected=rows_('Acquisitions').filter(a=>a[1]===id).reduce((s,a)=>s+a[2],0);if(r[8]==='CANCELLED'||r[6]!=='UNLIMITED'&&collected>=r[6])throw new Error('Request is closed.');const qty=quantity==='UNLIMITED'?'UNLIMITED':posInt_(quantity,1000000);if(qty!=='UNLIMITED'&&qty<collected)throw new Error('Quantity cannot be below collected quantity.');if(!['ACTIVE','PAUSED','CANCELLED'].includes(status))throw new Error('Invalid status.');sheet_('Requests').getRange(i+2,7,1,3).setValues([[qtyOut_(qty),maxText_(maxInput_(max)),statusOut_(status)]]);sheet_('Requests').getRange(i+2,11).setValue(new Date());return true;});}
function recordAcquisition_(token,id,qty,unit){auth_(token,true);qty=posInt_(qty,1000000);unit=posInt_(unit);EXPORT_PENDING=true;addAcquisition_(id,qty,unit,new Date());return true;}
function currentPrice_(cardId,partnerId){const c=catalog_().find(x=>x.id===cardId),p=rows_('Partners').find(x=>x[0]===partnerId),rates=p?ratesOrNull_(p[3]):null;return c&&rates?price_(c.base,rates):null}
function addAcquisition_(id,qty,unit,when){const pre=rows_('Requests').find(x=>x[0]===id),current=pre?currentPrice_(pre[2],pre[1]):null;return lock_(()=>{const r=rows_('Requests').find(x=>x[0]===id);if(!r||r[8]!=='ACTIVE')throw new Error('Request is not active.');const collected=rows_('Acquisitions').filter(x=>x[1]===id).reduce((s,x)=>s+Number(x[2]||0),0);if(r[6]!=='UNLIMITED'&&collected+qty>r[6])throw new Error('Quantity exceeds request.');if(unit>effectiveMax_(maxSpec_(r[7]),current))throw new Error('Price exceeds maximum.');const fee=feePct_(rows_('Partners').find(p=>p[0]===r[1])?.[6]);sheet_('Acquisitions').appendRow([Utilities.getUuid(),id,qty,unit,when,fee]);return {name:String(r[3]).replace(/^'/,'')};});}
function listPartners_(token){auth_(token,true);return rows_('Partners').filter(r=>r[0]).map(r=>({id:r[0],name:r[1],rates:ratesOrNull_(r[3])||[{min:0,pct:0}],active:r[4]===true,feePct:feePct_(r[6])}));}
function savePartner_(token,input){auth_(token,true);const id=String(input.id||'').trim().toLowerCase();if(!/^[a-z0-9_-]{1,40}$/.test(id)||id==='admin'||id===adminId_())throw new Error('Invalid partner ID.');const name=String(input.name||'').trim();if(!name||name.length>100)throw new Error('Enter partner name.');const rates=rates_(input.rates);let fee=null;if(input.feePct!==undefined&&input.feePct!==null&&input.feePct!==''){fee=Number(input.feePct);if(!Number.isFinite(fee)||fee<0||fee>100||Math.round(fee*100)!==fee*100)throw new Error('Enter a valid percentage.')}EXPORT_PENDING=true;return lock_(()=>{const all=rows_('Partners');const i=all.findIndex(x=>x[0]===id);const pass=String(input.password||'');if((i<0||pass)&&pass.length<8)throw new Error('Password must have at least 8 characters.');if(pass.length>256)throw new Error('Password too long.');const row=[id,safe_(name),pass?hash_(id,pass):all[i][2],formatRates_(rates),!!input.active];const s=sheet_('Partners'),at=i<0?s.getLastRow()+1:i+2;ensureGrid_(s,at,5);s.getRange(at,4).setNumberFormat('@');s.getRange(at,1,1,5).setValues([row]);s.getRange(at,5).insertCheckboxes();if(fee!==null||i<0){ensureGrid_(s,at,7);s.getRange(at,7).setValue(fee??DEFAULT_FEE_PCT)}return true;});}


// ---------- Partner settings, bulk maximum update, notifications ----------
function partnerRow_(id){const all=rows_('Partners'),i=all.findIndex(r=>r[0]===id);return i<0?null:{i,row:all[i]}}
function getSettings_(token){const u=partnerOnly_(token),p=partnerRow_(u.id);let d;try{d=parseDefault_(p?.row[5])}catch{d={mode:'fixed',pct:0}}return {defaultMax:d}}
function saveSettings_(token,input){const u=partnerOnly_(token),d=defaultInput_(input?.defaultMax);return lock_(()=>{const p=partnerRow_(u.id);if(!p)throw new Error('Account disabled.');const s=sheet_('Partners');ensureGrid_(s,p.i+2,6);s.getRange(p.i+2,6).setValue(defaultText_(d));return {defaultMax:d}})}
// how: {mode:'fixed',pct} → today's price +pct%; {mode:'follow',pct,capPct}; {mode:'none'}
function raiseMax_(token,ids,how){
  const u=auth_(token);
  if(!Array.isArray(ids)||!ids.length||ids.length>500||ids.some(x=>typeof x!=='string'))throw new Error('Invalid request.');
  const d=defaultInput_(how),want=new Set(ids),cards=new Map(catalog_().map(c=>[c.id,c]));
  const partners=new Map(rows_('Partners').map(r=>[r[0],ratesOrNull_(r[3])]));
  EXPORT_PENDING=true;
  return lock_(()=>{
    const s=sheet_('Requests'),rows=rows_('Requests'),acq=rows_('Acquisitions'),now=new Date();let n=0;
    rows.forEach((r,i)=>{
      if(!want.has(r[0])||!u.admin&&r[1]!==u.id||r[8]==='CANCELLED')return;
      const collected=acq.filter(a=>a[1]===r[0]).reduce((t,a)=>t+Number(a[2]||0),0);
      if(r[6]!=='UNLIMITED'&&collected>=r[6])return;
      const c=cards.get(r[2]),rates=u.admin?partners.get(r[1]):u.rates;if(!c||!rates)return;
      const spec=specFromDefault_(d,price_(c.base,rates));
      s.getRange(i+2,8).setValue(maxText_(spec));s.getRange(i+2,11).setValue(now);n++;
    });
    return n;
  });
}
// Requests whose state changed between the previous and the latest price import (Collecting <-> Over Budget).
function notifications_(token){
  const u=partnerOnly_(token),snap=catalogSnapshot_(),s=sheet_('LatestChanges'),none={slot:snap.slot,since:null,items:[]};
  if(!s||s.getLastRow()<2)return none;
  const rows=s.getRange(2,1,s.getLastRow()-1,3).getValues();let meta;try{meta=JSON.parse(rows[0][0])}catch{return none}
  if(meta.to!==snap.slot)return none;
  const before=new Map(rows.slice(1).filter(r=>r[0]&&Number.isFinite(r[1])&&r[1]>0).map(r=>[String(r[0]),r[1]]));
  const items=[];
  for(const r of data_(u)){
    if(r.rawStatus!=='ACTIVE'||!['Collecting','Over Budget'].includes(r.status)||!before.has(r.cardId)||!r.maxSpec)continue;
    const prev=price_(before.get(r.cardId),u.rates),prevEff=effectiveMax_(r.maxSpec,prev),wasOver=prevEff!==Infinity&&prev>prevEff,isOver=r.status==='Over Budget';
    if(wasOver!==isOver)items.push({id:r.id,cardId:r.cardId,name:r.name,number:r.number,set:r.set,image:r.image,from:wasOver?'Over Budget':'Collecting',to:r.status,previous:prev,current:r.current,max:r.max});
  }
  return {slot:snap.slot,since:meta.from||null,items};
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
function partnerOnly_(token){const u=auth_(token);if(u.admin)throw Error('Partner access required.');return u}
function getFavorites_(token){
 const u=partnerOnly_(token),s=sheet_('Favorites');if(!s||s.getLastRow()<2)return {accountId:u.id,ids:[]};
 return {accountId:u.id,ids:s.getRange(2,1,s.getLastRow()-1,4).getValues().filter(x=>x[0]===u.id&&x[2]===true).map(x=>x[1])};
}
function setFavorite_(token,id,active){
 const u=partnerOnly_(token);if(typeof id!=='string'||id.length>2000||typeof active!=='boolean')throw Error('Invalid request.');
 if(active&&!catalog_().some(c=>c.id===id))throw Error('Card unavailable. Refresh the catalog.');
 return lock_(()=>{const s=ensureTable_('Favorites');const rows=s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,4).getValues();const i=rows.findIndex(x=>x[0]===u.id&&x[1]===id);if(i>=0)s.getRange(i+2,3,1,2).setValues([[active,new Date()]]);else if(active){ensureGrid_(s,s.getLastRow()+1,4);s.appendRow([u.id,id,true,new Date()])}return true});
}
function previewPrices_(token,partnerId,version){
 auth_(token,true);const p=rows_('Partners').find(r=>r[0]===partnerId);if(!p)throw Error('Request not found.');
 const snap=catalogSnapshot_(),rates=parseRates_(p[3]),prices=snap.cards.map(c=>price_(c.base,rates));
 if(version===snap.version)return {version:snap.version,slot:snap.slot,prices};
 return {version:snap.version,slot:snap.slot,rows:catalogRows_(snap,prices)};
}
function slot_(now=new Date()){const day=Utilities.formatDate(now,'Asia/Tokyo','yyyy-MM-dd'),hour=Number(Utilities.formatDate(now,'Asia/Tokyo','HH'));return day+(hour<12?' 00:00':' 12:00')}
// The `count` slots before `current`, oldest first.
function recentSlots_(current,count){const out=[];let [d,t]=current.split(' ');for(let i=0;i<count;i++){if(t==='12:00')t='00:00';else{t='12:00';const x=new Date(d+'T00:00:00Z');x.setUTCDate(x.getUTCDate()-1);d=x.toISOString().slice(0,10)}out.push(d+' '+t)}return out.reverse()}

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
// One card's logged changes [[slot, base], ...] oldest first. TextFinder avoids reading the whole log.
function loggedPrices_(id){
  const s=sheet_('PriceLog');if(!s||s.getLastRow()<2)return [];
  const found=s.getRange(2,2,s.getLastRow()-1,1).createTextFinder(id).matchCase(true).matchEntireCell(true).findAll();
  if(!found.length)return [];
  const rows=found.map(r=>r.getRow()),lo=Math.min(...rows),hi=Math.max(...rows);
  const slots=s.getRange(lo,1,hi-lo+1,1).getDisplayValues(),vals=s.getRange(lo,2,hi-lo+1,2).getValues();
  return vals.map((r,i)=>[slots[i][0],String(r[0]),r[1]]).filter(r=>r[1]===id&&r[0]&&Number.isFinite(r[2])).map(r=>[r[0],r[2]]).sort((a,b)=>a[0]<b[0]?-1:a[0]>b[0]?1:0);
}

function priceChanges_(token){
 const u=partnerOnly_(token),snap=catalogSnapshot_(),s=sheet_('LatestChanges');
 if(!s||s.getLastRow()<2)return {date:null,changes:[]};
 const rows=s.getRange(2,1,s.getLastRow()-1,3).getValues();let meta;try{meta=JSON.parse(rows[0][0])}catch{return {date:null,changes:[]}}
 if(meta.to!==snap.slot)return {date:null,changes:[]};
 const before=new Map(rows.slice(1).filter(r=>r[0]&&Number.isFinite(r[1])&&r[1]>0).map(r=>[String(r[0]),r[1]]));
 const changes=snap.cards.flatMap(c=>{const previous=before.get(c.id);if(previous===undefined)return [];const b=price_(previous,u.rates),now=price_(c.base,u.rates);if(b===now)return [];return [{id:c.id,name:c.name,number:c.number,set:c.set,image:c.image,rarity:c.rarity,before:b,now,delta:now-b}]});
 return {date:meta.from||null,changes};
}
function cardHistory_(token,id){
 const u=partnerOnly_(token);if(typeof id!=='string'||id.length>2000)throw Error('Invalid request.');
 const snap=catalogSnapshot_(),card=snap.cards.find(c=>c.id===id);if(!card)throw Error('Card unavailable. Refresh the catalog.');
 const entries=loggedPrices_(id),points=[];let j=0,last=null;
 // Each slot shows the price in force at that time (the latest change at or before it).
 for(const slot of recentSlots_(snap.slot,800)){while(j<entries.length&&entries[j][0]<=slot){last=entries[j][1];j++}if(last>0)points.push({date:slot,price:price_(last,u.rates)})}
 points.push({date:snap.slot,price:price_(card.base,u.rates)});return {name:card.name,points};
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
// 発注依頼 L: when each request was first seen over its maximum (cleared when it is back within budget, paused or closed).
function syncOverSince_(list){
  const s=sheet_('Requests'),n=s.getLastRow()-1;if(n<1)return;
  const ids=s.getRange(2,1,n,1).getValues(),cur=s.getRange(2,12,n,1).getValues(),over=new Set(list.filter(r=>r.status==='Over Budget').map(r=>r.id)),now=new Date();
  let changed=false;
  const next=ids.map(([id],i)=>{const v=cur[i][0],want=!!id&&over.has(id),has=v instanceof Date&&!isNaN(v);if(want&&!has){changed=true;return [now]}if(!want&&v!==''){changed=true;return ['']}return [v]});
  if(changed)s.getRange(2,12,n,1).setNumberFormat('yyyy/mm/dd hh:mm').setValues(next);
}
function collectionSheet_(book,name){let s=book.getSheetByName(name);if(!s){s=book.insertSheet(name);s.setFrozenRows(2)}return s}
function exportCollection_(){
  try{
    lock_(()=>{
      const list=data_({admin:true});syncOverSince_(list);
      const rows=collectionRows_(list),stamp=Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy/MM/dd HH:mm');
      writeCollection_(collectionSheet_(SpreadsheetApp.openById(P.getProperty('DATA_ID')),COLLECTION_SHEET),rows,stamp);
      const ext=P.getProperty('EXPORT_ID');
      if(ext)writeCollection_(collectionSheet_(SpreadsheetApp.openById(ext),EXPORT_SHEET),rows,stamp);
      SpreadsheetApp.flush();
      P.setProperty('wholesale_export_at',stamp);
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

// ---------- Spreadsheet-side management (installable triggers) ----------
// Run installTriggers once from the Apps Script editor. It adds: an edit trigger and a change trigger on the
// private spreadsheet, and a 10-minute timer. Handler names have no trailing underscore because triggers call them by name;
// no HtmlService page is served, so they cannot be called from a browser.
const ENTRY_FIRST_ROW = 4, ENTRY_ROWS = 50;
function installTriggers(){
  const handlers=['onSheetEdit','onSheetChange','periodicSync'];
  ScriptApp.getProjectTriggers().filter(t=>handlers.includes(t.getHandlerFunction())).forEach(t=>ScriptApp.deleteTrigger(t));
  const id=P.getProperty('DATA_ID');
  ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(id).onEdit().create();
  ScriptApp.newTrigger('onSheetChange').forSpreadsheet(id).onChange().create();
  ScriptApp.newTrigger('periodicSync').timeBased().everyMinutes(10).create();
  periodicSync();
  console.log('Triggers installed: '+ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction()).join(', '));
}
function onSheetEdit(e){
  try{
    migrateAll_();
    const range=e.range,s=range.getSheet(),name=s.getName(),row=range.getRow(),col=range.getColumn(),rows=range.getNumRows(),cols=range.getNumColumns();
    if(name===SHEETS.Entry){
      for(let r=Math.max(row,ENTRY_FIRST_ROW);r<row+rows;r++){
        if(col<=1&&col+cols-1>=1)s.getRange(r,6).setValue('');
        if(col<=5&&col+cols-1>=5&&s.getRange(r,5).getValue()===true)commitEntryRow_(s,r);
      }
      return;
    }
    if(name===SHEETS.PriceView){
      if(row===1&&col<=3&&col+cols-1>=2){renderPriceView_(s);s.getRange(1,3).setValue(false)}
      return;
    }
    if(name===SHEETS.Requests&&row+rows-1>=2&&col<=9&&col+cols-1>=7){
      const first=Math.max(row,2),n=row+rows-first,now=new Date();
      s.getRange(first,11,n,1).setValues(Array.from({length:n},()=>[now]));
    }
    if([SHEETS.Requests,SHEETS.Acquisitions,SHEETS.Partners].includes(name)){exportCollection_();writeStatus_()}
  }catch(err){console.error('onSheetEdit: '+(err?.stack||err))}
}
function onSheetChange(e){
  try{if(['REMOVE_ROW','INSERT_ROW','REMOVE_GRID','INSERT_GRID','OTHER'].includes(e?.changeType)){migrateAll_();exportCollection_();writeStatus_()}}
  catch(err){console.error('onSheetChange: '+(err?.stack||err))}
}
function periodicSync(){
  try{migrateAll_();catalogSnapshot_();exportCollection_();writeStatus_()}
  catch(err){console.error('periodicSync: '+(err?.stack||err))}
}
const ENTRY_MESSAGES = {'Request is not active.':'この依頼は「有効」ではありません（一時停止・キャンセル・確保完了）','Quantity exceeds request.':'依頼の残り枚数を超えています','Price exceeds maximum.':'上限単価を超えています','Enter a valid positive integer.':'枚数と単価は1以上の整数で入力してください'};
// 確保入力: A 依頼（選択）, B 枚数, C 確定単価, D 確保日時（空なら今）, E 記録する, F 結果
function commitEntryRow_(s,row){
  const [label,qty,unit,date]=s.getRange(row,1,1,4).getValues()[0];
  try{
    const m=String(label).match(/#([0-9A-Za-z-]+)\s*$/);if(!m)throw Error('依頼を選んでください');
    const q=posInt_(qty,1000000),u=posInt_(unit),when=date instanceof Date&&!isNaN(date)?date:new Date();
    const info=addAcquisition_(m[1],q,u,when);
    s.getRange(row,1,1,5).setValues([['','','','',false]]);
    s.getRange(row,6).setValue('✓ '+Utilities.formatDate(new Date(),'Asia/Tokyo','MM/dd HH:mm')+' 記録しました：'+info.name+' '+q+'枚 ¥'+u.toLocaleString('ja-JP'));
    exportCollection_();writeStatus_();
  }catch(err){
    const msg=String(err?.message||err);
    s.getRange(row,5).setValue(false);
    s.getRange(row,6).setValue('✗ '+(ENTRY_MESSAGES[msg]||msg));
  }
}
// 取引先別の卸価格: B1 取引先ID, C1 再表示. Row 3 headings, data from row 4.
function renderPriceView_(s){
  const pid=String(s.getRange(1,2).getValue()||'').trim(),width=7,last=s.getLastRow();
  if(last>=4)s.getRange(4,1,last-3,width).clearContent();
  if(!pid){s.getRange(1,4).setValue('取引先IDを選ぶと一覧が出ます');return}
  const p=rows_('Partners').find(r=>r[0]===pid);
  if(!p){s.getRange(1,4).setValue('取引先「'+pid+'」は登録されていません');return}
  const rates=ratesOrNull_(p[3]);
  if(!rates){s.getRange(1,4).setValue('取引先「'+p[1]+'」の上乗せ率の書き方が正しくありません（取引先シートを確認）');return}
  const snap=catalogSnapshot_(),rows=snap.cards.map(c=>[String(c.id).replace(/^cr/,''),textCell_(c.name),textCell_(c.number),textCell_(c.set),textCell_(c.rarity),c.base,price_(c.base,rates)]).sort((a,b)=>b[6]-a[6]);
  ensureGrid_(s,rows.length+3,width);
  if(rows.length){s.getRange(4,1,rows.length,5).setNumberFormat('@');s.getRange(4,1,rows.length,width).setValues(rows)}
  s.getRange(1,4).setValue(p[1]+'（上乗せ率 '+formatRates_(rates)+'）の卸価格：'+snap.slot+' 時点・'+rows.length+'件（'+Utilities.formatDate(new Date(),'Asia/Tokyo','MM/dd HH:mm')+' 表示）');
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
      ['取り込みの状態',st.upToDate?'最新':'保留中（管理画面「卸価格確認」の「今すぐ取り込む」で反映できます）'],
      ['直近の取り込みエラー',st.error?fmt(st.error.at)+' '+st.error.message:'なし'],
      ['集荷リストの最終書き出し',st.exportAt||'まだありません'],
      ['書き出しエラー',st.exportError?fmt(st.exportError.at)+' '+st.exportError.message:'なし']];
    ensureGrid_(s,values.length,2);
    s.getRange(1,1,values.length,2).setValues(values.map(r=>[r[0],typeof r[1]==='string'?safe_(r[1]):r[1]]));
  }catch(err){console.error('writeStatus_: '+err)}
}

// JSON API for the Cloudflare Worker (key API_KEY) and the GitHub Actions catalog sync (key CATALOG_KEY).
function doPost(e){
  const json=(x)=>ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
  const allowed={publicCatalog:[publicCatalog_,0],getPrices:[getPrices_,2],getFavorites:[getFavorites_,1],setFavorite:[setFavorite_,3],previewPrices:[previewPrices_,3],priceChanges:[priceChanges_,1],cardHistory:[cardHistory_,2],login:[login_,2],logout:[logout_,1],submitRequests:[submitRequests_,2],listRequests:[listRequests_,1],updateRequest:[updateRequest_,5],recordAcquisition:[recordAcquisition_,4],listPartners:[listPartners_,1],savePartner:[savePartner_,2],catalogStatus:[catalogStatus_,1],refreshCatalog:[refreshCatalog_,1],getSettings:[getSettings_,1],saveSettings:[saveSettings_,2],raiseMax:[raiseMax_,3],notifications:[notifications_,1]};
  try{
    if(!e?.postData?.contents||e.postData.contents.length>140000)return json({ok:false,error:'Invalid request.'});
    const x=JSON.parse(e.postData.contents);
    if(!x||typeof x.action!=='string'||!Object.prototype.hasOwnProperty.call(allowed,x.action)||!Array.isArray(x.args)||x.args.length!==allowed[x.action][1])return json({ok:false,error:'Invalid request.'});
    const expected=P.getProperty(x.action==='publicCatalog'?'CATALOG_KEY':'API_KEY');
    if(!expected||expected.length<32||typeof x.key!=='string'||!eq_(x.key,expected))return json({ok:false,error:'Invalid request.'});
    REQUEST_IP=typeof x.ip==='string'?x.ip.slice(0,64):'';
    migrateAll_();
    const result=allowed[x.action][0].apply(null,x.args);
    if(EXPORT_PENDING){exportCollection_();writeStatus_()}   // after the change is saved; a failed export never fails the request
    return json({ok:true,result:result===undefined?null:result});
  }catch(err){
    const msg=String(err?.message||'Request failed.');
    const publicErrors=new Set(['Invalid credentials.','Try again later.','Sign in again.','Account disabled.','Enter a valid positive integer.','At least one rate is required.','Rates must begin at 0 with increasing minimum prices and 0–1000% markup.','Partner access required.','Invalid request.','Card unavailable. Refresh the catalog.','Request not found.','Request is closed.','Quantity cannot be below collected quantity.','Invalid status.','Request is not active.','Quantity exceeds request.','Price exceeds maximum.','Invalid partner ID.','Enter partner name.','Password must have at least 8 characters.','Password too long.','Enter a valid percentage.','Enter a valid maximum price.','Enter a valid default.','The cap must be at least the follow percentage.']);
    return json({ok:false,error:publicErrors.has(msg)?msg:'Request failed. Please try again.'});
  }
}
