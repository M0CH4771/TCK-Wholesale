const SOURCE_ID = PropertiesService.getScriptProperties().getProperty("SOURCE_ID");
const P = PropertiesService.getScriptProperties();
const HEADERS = {Partners:['ID','Name','Password hash','Rates JSON','Active'], Requests:['ID','Partner ID','Card ID','Card name','Card number','Set','Quantity','Maximum JPY','Status','Created','Updated'], Acquisitions:['ID','Request ID','Quantity','Unit JPY','Date']};

// Run once from the editor after adding ADMIN_PASSWORD in Script properties.
function setup_() {
  if (P.getProperty('DATA_ID')) throw new Error('Already initialized.');
  const pass=P.getProperty('ADMIN_PASSWORD'); if (!pass || pass.length<12) throw new Error('Set ADMIN_PASSWORD (12+ characters) first.');
  const db=SpreadsheetApp.create('TCK Wholesale — Private Operations');
  P.setProperty('PEPPER', Utilities.getUuid()+Utilities.getUuid());
  P.setProperty('ADMIN_HASH', hash_('admin',pass));
  Object.keys(HEADERS).forEach((n,i)=>{const s=i===0?db.getSheets()[0].setName(n):db.insertSheet(n);s.appendRow(HEADERS[n]);s.setFrozenRows(1);});
  P.setProperty('DATA_ID',db.getId()); P.deleteProperty('ADMIN_PASSWORD');
  console.log('Private operations spreadsheet: '+db.getUrl());
}
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('TCK Wholesale');}
function hash_(id,pass){return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(id+'\n'+pass,P.getProperty('PEPPER')));}
function sheet_(name){return SpreadsheetApp.openById(P.getProperty('DATA_ID')).getSheetByName(name);}
function rows_(name){const s=sheet_(name);return s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,HEADERS[name].length).getValues();}
function lock_(fn){const l=LockService.getScriptLock();l.waitLock(20000);try{return fn();}finally{l.releaseLock();}}
function eq_(a,b){a=String(a);b=String(b);let v=a.length^b.length;for(let i=0;i<Math.max(a.length,b.length);i++)v|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);return v===0;}
const SESSION24_PREFIX='wholesale_session_v2:';
const SESSION24_MS=24*60*60*1000;
function sessionKey_(token){return SESSION24_PREFIX+Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,token))}
function cleanupSessions_(){
  const now=Date.now();if(now-Number(P.getProperty('wholesale_session_gc')||0)<3600000)return;
  const all=P.getProperties();
  Object.keys(all).filter(k=>k.startsWith(SESSION24_PREFIX)).forEach(k=>{try{const r=JSON.parse(all[k]);if(!r.expiresAt||r.expiresAt<=now)P.deleteProperty(k)}catch{P.deleteProperty(k)}});
  P.setProperty('wholesale_session_gc',String(now))
}
function login(id,password){
  id=String(id||'').trim().toLowerCase();
  if(!/^[a-z0-9_-]{1,40}$/.test(id)||typeof password!=='string'||password.length>256)throw new Error('Invalid credentials.');
  const cache=CacheService.getScriptCache(),k='fail:'+id,n=Number(cache.get(k)||0);
  if(n>=8)throw new Error('Try again later.');
  const partner=rows_('Partners').find(r=>r[0]===id&&r[4]===true);
  const expected=id==='admin'?P.getProperty('ADMIN_HASH'):partner?.[2];
  if(!expected||!eq_(expected,hash_(id,password))){cache.put(k,String(n+1),900);throw new Error('Invalid credentials.')}
  cache.remove(k);cleanupSessions_();
  const token=Utilities.getUuid()+Utilities.getUuid(),expiresAt=Date.now()+SESSION24_MS;
  P.setProperty(sessionKey_(token),JSON.stringify({id,expiresAt,credential:expected}));
  return {token,role:id==='admin'?'admin':'partner',name:id==='admin'?'Administrator':partner[1],expiresAt};
}
function auth_(token,admin=false){
  if(typeof token!=='string'||!/^[-a-f0-9]{72}$/.test(token))throw new Error('Sign in again.');
  const key=sessionKey_(token),raw=P.getProperty(key);let record=null,id=null;
  if(raw){try{record=JSON.parse(raw)}catch{}if(!record?.id||!record.expiresAt||record.expiresAt<=Date.now()){P.deleteProperty(key);throw new Error('Sign in again.')}id=record.id}
  else {id=CacheService.getScriptCache().get('session:'+token)} // Existing pre-update sessions retain their original expiry.
  if(!id||admin&&id!=='admin')throw new Error('Sign in again.');
  if(id==='admin'){
    if(record&&!eq_(record.credential,P.getProperty('ADMIN_HASH'))){P.deleteProperty(key);throw new Error('Sign in again.')}
    return {id,admin:true};
  }
  const r=rows_('Partners').find(x=>x[0]===id&&x[4]===true);
  if(!r){if(record)P.deleteProperty(key);throw new Error('Account disabled.')}
  if(record&&!eq_(record.credential,r[2])){P.deleteProperty(key);throw new Error('Sign in again.')}
  return {id,name:r[1],rates:JSON.parse(r[3]),admin:false};
}
function logout(token){if(typeof token==='string'&&/^[-a-f0-9]{72}$/.test(token)){P.deleteProperty(sessionKey_(token));CacheService.getScriptCache().remove('session:'+token)}}
function safe_(v){const s=String(v??'');return /^[=+\-@]/.test(s)?"'"+s:s;}
function posInt_(v,max=100000000){const n=Number(v);if(!Number.isSafeInteger(n)||n<1||n>max)throw new Error('Enter a valid positive integer.');return n;}
function rates_(v){if(!Array.isArray(v)||!v.length||v.length>20)throw new Error('At least one rate is required.');const a=v.map(x=>({min:Number(x.min),pct:Number(x.pct)}));if(a[0].min!==0||a.some((x,i)=>!Number.isSafeInteger(x.min)||x.min<0||!Number.isFinite(x.pct)||x.pct<0||x.pct>1000||i&&x.min<=a[i-1].min))throw new Error('Rates must begin at 0 with increasing minimum prices and 0–1000% markup.');return a;}
function price_(base,rates){let rate=rates[0].pct;for(const r of rates)if(base>=r.min)rate=r.pct;const p=base*(1+rate/100);const unit=p>=10000?1000:p>=1000?100:p>=100?10:1;const rounded=Math.ceil((p-1e-8)/unit)*unit;const next=rounded>=10000?1000:rounded>=1000?100:rounded>=100?10:1;return Math.ceil(rounded/next)*next;}
function readCatalog_(){const s=SpreadsheetApp.openById(SOURCE_ID).getSheetByName('素体');if(s.getLastRow()<2)return [];const values=s.getRange(2,1,s.getLastRow()-1,15).getDisplayValues();const seen=new Set();return values.flatMap(r=>{const raw=r[9].trim();if(!/^[¥￥]?\s*[\d,]+(?:\.0+)?$/.test(raw))return [];const base=Number(raw.replace(/[¥￥,\s]/g,''));if(!r[7]||!Number.isSafeInteger(base)||base<=0||!/^https:\/\//i.test(r[14]))return [];const id=JSON.stringify([r[7],r[1],r[3],r[14]]);if(seen.has(id))return [];seen.add(id);return [{id,name:r[7],number:r[1],set:r[3],rarity:r[0],image:r[14],base}];});}

function catalogSnapshot_(){
  const cache=CacheService.getScriptCache(), manifestKey='wholesale_catalog_v2';
  function cached(){
    const raw=cache.get(manifestKey);if(!raw)return null;
    try{
      const m=JSON.parse(raw),keys=Array.from({length:m.parts},(_,i)=>m.prefix+i),data=cache.getAll(keys);
      if(keys.some(k=>!data[k]))return null;
      return {version:m.version,cards:keys.flatMap(k=>JSON.parse(data[k]))};
    }catch{return null;}
  }
  const hit=cached();if(hit)return hit;
  return lock_(()=>{
    const second=cached();if(second)return second;
    const cards=readCatalog_().sort((a,b)=>a.id<b.id?-1:a.id>b.id?1:0);
    const version=Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(cards.map(c=>[c.id,c.rarity]))));
    const prefix='wcat:'+Utilities.getUuid()+':', parts=[];let items=[],size=2;
    for(const card of cards){const len=JSON.stringify(card).length+1;if(items.length&&size+len>20000){parts.push(JSON.stringify(items));items=[];size=2}items.push(card);size+=len}
    if(items.length)parts.push(JSON.stringify(items));
    const payload={};parts.forEach((part,i)=>payload[prefix+i]=part);
    try{if(parts.length)cache.putAll(payload,120);cache.put(manifestKey,JSON.stringify({prefix,parts:parts.length,version}),120)}catch{}
    return {version,cards};
  });
}
function catalog_(){return catalogSnapshot_().cards;}
function publicCatalog_(){const snap=catalogSnapshot_();return {version:snap.version,cards:snap.cards.map(({base,...c})=>c)};}
function getPrices_(token,version){
  const u=auth_(token);if(u.admin)throw Error('Partner access required.');
  const snap=catalogSnapshot_();
  const prices=snap.cards.map(c=>price_(c.base,u.rates));
  if(version===snap.version)return {version:snap.version,prices};
  return {version:snap.version,rows:snap.cards.map((c,i)=>[c.id,c.rarity,prices[i]])};
}
function searchCards(token,query,set,rarity,page){const u=auth_(token);if(u.admin)throw new Error('Partner access required.');const q=String(query||'').slice(0,200).normalize('NFKC').toLowerCase().split(/\s+/).filter(Boolean);const all=catalog_();const filtered=all.filter(c=>(!set||c.set===set)&&(!rarity||c.rarity===rarity)&&q.every(x=>[c.name,c.number,c.set,c.rarity].join(' ').normalize('NFKC').toLowerCase().includes(x)));const start=Math.max(0,Math.floor(Number(page)||0))*30;return {total:filtered.length,sets:[...new Set(all.map(c=>c.set))].sort(),rarities:[...new Set(all.map(c=>c.rarity))].sort(),cards:filtered.slice(start,start+30).map(({base,...c})=>({...c,price:price_(base,u.rates)}))};}
function submitRequests(token,items){const u=auth_(token);if(u.admin||!Array.isArray(items)||!items.length||items.length>100)throw new Error('Invalid request.');const map=new Map(catalog_().map(c=>[c.id,c]));const now=new Date();const data=items.map(x=>{const c=map.get(x.id);if(!c)throw new Error('Card unavailable. Refresh the catalog.');const qty=x.quantity==='UNLIMITED'?'UNLIMITED':posInt_(x.quantity,1000000);const max=posInt_(x.max);return [Utilities.getUuid(),u.id,c.id,safe_(c.name),safe_(c.number),safe_(c.set),qty,max,'ACTIVE',now,now];});return lock_(()=>{const s=sheet_('Requests');s.getRange(s.getLastRow()+1,1,data.length,11).setValues(data);return data.length;});}
function data_(u){const req=rows_('Requests').filter(r=>u.admin||r[1]===u.id);const acquisitions=rows_('Acquisitions');const partners=u.admin?new Map(rows_('Partners').map(r=>[r[0],r])):null;const catalog=new Map(catalog_().map(c=>[c.id,c]));return req.map(r=>{const a=acquisitions.filter(x=>x[1]===r[0]);const collected=a.reduce((sum,x)=>sum+Number(x[2]),0);const c=catalog.get(r[2]);const partner=partners?.get(r[1]);const current=c&&(u.admin?partner:u)?price_(c.base,u.admin?JSON.parse(partner[3]):u.rates):null;const status=r[6]!=='UNLIMITED'&&collected>=r[6]?'Completed':r[8]==='CANCELLED'?'Cancelled':r[8]==='PAUSED'?'Paused':current===null?'Unavailable':current>r[7]?'Over Budget':'Collecting';return {id:r[0],partner:u.admin?r[1]:undefined,name:r[3],number:r[4],set:r[5],quantity:r[6],max:r[7],current, status,rawStatus:r[8],collected,created:new Date(r[9]).toISOString(),acquisitions:a.map(x=>({quantity:x[2],price:x[3],date:new Date(x[4]).toISOString()})),total:a.reduce((sum,x)=>sum+x[2]*x[3],0)};});}
function listRequests(token){return data_(auth_(token));}
function updateRequest(token,id,quantity,max,status){const u=auth_(token);return lock_(()=>{const rows=rows_('Requests');const i=rows.findIndex(r=>r[0]===id&&(u.admin||r[1]===u.id));if(i<0)throw new Error('Request not found.');const r=rows[i];const collected=rows_('Acquisitions').filter(a=>a[1]===id).reduce((s,a)=>s+a[2],0);if(r[8]==='CANCELLED'||r[6]!=='UNLIMITED'&&collected>=r[6])throw new Error('Request is closed.');const qty=quantity==='UNLIMITED'?'UNLIMITED':posInt_(quantity,1000000);if(qty!=='UNLIMITED'&&qty<collected)throw new Error('Quantity cannot be below collected quantity.');if(!['ACTIVE','PAUSED','CANCELLED'].includes(status))throw new Error('Invalid status.');sheet_('Requests').getRange(i+2,7,1,3).setValues([[qty,posInt_(max),status]]);sheet_('Requests').getRange(i+2,11).setValue(new Date());return true;});}
function recordAcquisition(token,id,qty,unit){auth_(token,true);qty=posInt_(qty,1000000);unit=posInt_(unit);return lock_(()=>{const r=rows_('Requests').find(x=>x[0]===id);if(!r||r[8]!=='ACTIVE')throw new Error('Request is not active.');const collected=rows_('Acquisitions').filter(x=>x[1]===id).reduce((s,x)=>s+x[2],0);if(r[6]!=='UNLIMITED'&&collected+qty>r[6])throw new Error('Quantity exceeds request.');if(unit>r[7])throw new Error('Price exceeds maximum.');sheet_('Acquisitions').appendRow([Utilities.getUuid(),id,qty,unit,new Date()]);return true;});}
function listPartners(token){auth_(token,true);return rows_('Partners').map(r=>({id:r[0],name:r[1],rates:JSON.parse(r[3]),active:r[4]===true}));}
function savePartner(token,input){auth_(token,true);const id=String(input.id||'').trim().toLowerCase();if(!/^[a-z0-9_-]{1,40}$/.test(id)||id==='admin')throw new Error('Invalid partner ID.');const name=String(input.name||'').trim();if(!name||name.length>100)throw new Error('Enter partner name.');const rates=rates_(input.rates);return lock_(()=>{const all=rows_('Partners');const i=all.findIndex(x=>x[0]===id);const pass=String(input.password||'');if((i<0||pass)&&pass.length<8)throw new Error('Password must have at least 8 characters.');if(pass.length>256)throw new Error('Password too long.');const row=[id,safe_(name),pass?hash_(id,pass):all[i][2],JSON.stringify(rates),!!input.active];const s=sheet_('Partners');if(i<0)s.appendRow(row);else s.getRange(i+2,1,1,5).setValues([row]);return true;});}

// JSON API for the GitHub Pages client. Only named business operations are exposed.
function doPost(e){
  const json=(x)=>ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
  const allowed={publicCatalog:[publicCatalog_,0],getPrices:[getPrices_,2],login:[login,2],logout:[logout,1],searchCards:[searchCards,5],submitRequests:[submitRequests,2],listRequests:[listRequests,1],updateRequest:[updateRequest,5],recordAcquisition:[recordAcquisition,4],listPartners:[listPartners,1],savePartner:[savePartner,2]};
  try{
    if(!e?.postData?.contents||e.postData.contents.length>131072)return json({ok:false,error:'Invalid request.'});
    const x=JSON.parse(e.postData.contents);
    if(!x||typeof x.action!=='string'||!Object.prototype.hasOwnProperty.call(allowed,x.action)||!Array.isArray(x.args)||x.args.length!==allowed[x.action][1])return json({ok:false,error:'Invalid request.'});
    const result=allowed[x.action][0].apply(null,x.args);
    return json({ok:true,result:result===undefined?null:result});
  }catch(err){
    const msg=String(err?.message||'Request failed.');
    const publicErrors=new Set(['Invalid credentials.','Try again later.','Sign in again.','Account disabled.','Enter a valid positive integer.','At least one rate is required.','Rates must begin at 0 with increasing minimum prices and 0–1000% markup.','Partner access required.','Invalid request.','Card unavailable. Refresh the catalog.','Request not found.','Request is closed.','Quantity cannot be below collected quantity.','Invalid status.','Request is not active.','Quantity exceeds request.','Price exceeds maximum.','Invalid partner ID.','Enter partner name.','Password must have at least 8 characters.','Password too long.']);
    return json({ok:false,error:publicErrors.has(msg)?msg:'Request failed. Please try again.'});
  }
}
