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
  return {token,role:id==='admin'?'admin':'partner',name:id==='admin'?'Administrator':partner[1],accountId:id,expiresAt};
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
  const cache=CacheService.getScriptCache(), manifestKey='wholesale_catalog_v3', target=slot_();
  function cached(){
    const raw=cache.get(manifestKey);if(!raw)return null;
    try{
      const m=JSON.parse(raw);if(m.slot!==target)return null;
      const keys=Array.from({length:m.parts},(_,i)=>m.prefix+i),data=cache.getAll(keys);
      if(keys.some(k=>!data[k]))return null;
      return {version:m.version,slot:m.slot,cards:keys.flatMap(k=>JSON.parse(data[k]))};
    }catch{return null;}
  }
  const hit=cached();if(hit)return hit;
  return lock_(()=>{
    const second=cached();if(second)return second;
    const s=ensureTable_('CatalogSnapshot',['Card ID','Rarity','Base JPY']);
    let snap=null;
    const oldRows=s.getLastRow();
    if(oldRows>2){
      const data=s.getRange(2,1,oldRows-1,3).getValues();
      const [slot,version]=data.shift();
      const cards=data.filter(r=>r[0]&&Number.isFinite(r[2])&&r[2]>0).map(([id,rarity,base])=>{const [name,number,set,image]=JSON.parse(id);return {id,name,number,set,rarity,image,base}});
      if(typeof slot==='string'&&typeof version==='string'&&cards.length)snap={slot,version,cards};
    }
    if(!snap||snap.slot!==target){
      try{
        const cards=readCatalog_().sort((a,b)=>a.id<b.id?-1:a.id>b.id?1:0);
        if(!cards.length)throw Error('Catalog empty');
        const version=Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(cards.map(c=>[c.id,c.rarity]))));
        const values=[[target,version,''],...cards.map(c=>[c.id,c.rarity,c.base])];
        while(values.length<oldRows-1)values.push(['','','']);
        ensureGrid_(s,values.length+1,3);
        s.getRange(2,1,1,2).setNumberFormat('@');
        s.getRange(2,1,values.length,3).setValues(values);
        SpreadsheetApp.flush();
        snap={version,slot:target,cards};
      }catch(err){if(!snap)throw err;console.error('Scheduled catalog refresh failed; keeping previous snapshot')}
    }
    try{recordSnapshot_(snap.cards,snap.slot)}catch(err){console.error('Price history snapshot failed')}
    const prefix='wcat:'+Utilities.getUuid()+':',parts=[];let items=[],size=2;
    for(const card of snap.cards){const len=JSON.stringify(card).length+1;if(items.length&&size+len>20000){parts.push(JSON.stringify(items));items=[];size=2}items.push(card);size+=len}
    if(items.length)parts.push(JSON.stringify(items));
    const payload={};parts.forEach((part,i)=>payload[prefix+i]=part);
    try{if(parts.length)cache.putAll(payload,21600);if(snap.slot===target&&P.getProperty('wholesale_history_slot')===target)cache.put(manifestKey,JSON.stringify({prefix,parts:parts.length,version:snap.version,slot:snap.slot}),21600)}catch{}
    return snap;
  });
}

function catalog_(){return catalogSnapshot_().cards;}
function publicCatalog_(){const snap=catalogSnapshot_();return {version:snap.version,cards:snap.cards.map(({base,...c})=>c)};}

function getPrices_(token,version){
  const u=auth_(token);if(u.admin)throw Error('Partner access required.');
  const snap=catalogSnapshot_();
  const prices=snap.cards.map(c=>price_(c.base,u.rates));
  if(version===snap.version)return {version:snap.version,slot:snap.slot,prices};
  return {version:snap.version,slot:snap.slot,rows:snap.cards.map((c,i)=>[c.id,c.rarity,prices[i]])};
}
function searchCards(token,query,set,rarity,page){const u=auth_(token);if(u.admin)throw new Error('Partner access required.');const q=String(query||'').slice(0,200).normalize('NFKC').toLowerCase().split(/\s+/).filter(Boolean);const all=catalog_();const filtered=all.filter(c=>(!set||c.set===set)&&(!rarity||c.rarity===rarity)&&q.every(x=>[c.name,c.number,c.set,c.rarity].join(' ').normalize('NFKC').toLowerCase().includes(x)));const start=Math.max(0,Math.floor(Number(page)||0))*30;return {total:filtered.length,sets:[...new Set(all.map(c=>c.set))].sort(),rarities:[...new Set(all.map(c=>c.rarity))].sort(),cards:filtered.slice(start,start+30).map(({base,...c})=>({...c,price:price_(base,u.rates)}))};}
function submitRequests(token,items){const u=auth_(token);if(u.admin||!Array.isArray(items)||!items.length||items.length>100)throw new Error('Invalid request.');const map=new Map(catalog_().map(c=>[c.id,c]));const now=new Date();const data=items.map(x=>{const c=map.get(x.id);if(!c)throw new Error('Card unavailable. Refresh the catalog.');const qty=x.quantity==='UNLIMITED'?'UNLIMITED':posInt_(x.quantity,1000000);const max=posInt_(x.max);return [Utilities.getUuid(),u.id,c.id,safe_(c.name),safe_(c.number),safe_(c.set),qty,max,'ACTIVE',now,now];});return lock_(()=>{const s=sheet_('Requests');ensureGrid_(s,s.getLastRow()+data.length,11);s.getRange(s.getLastRow()+1,1,data.length,11).setValues(data);return data.length;});}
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
  const rates=u.admin?(partner?JSON.parse(partner[3]):null):u.rates;
  const current=c&&rates?price_(c.base,rates):null;
  const status=r[6]!=='UNLIMITED'&&collected>=r[6]?'Completed':r[8]==='CANCELLED'?'Cancelled':r[8]==='PAUSED'||u.admin&&partner?.[4]!==true?'Paused':current===null?'Unavailable':current>r[7]?'Over Budget':'Collecting';
  return {id:r[0],cardId:r[2],partner:u.admin?r[1]:undefined,partnerName:u.admin?(partner?.[1]||r[1]):undefined,name:r[3],number:r[4],set:r[5],image:c?.image||'',rarity:c?.rarity||'',quantity:r[6],max:r[7],current,status,rawStatus:r[8],collected,remaining:r[6]==='UNLIMITED'?'UNLIMITED':Math.max(0,r[6]-collected),base:u.admin?c?.base:undefined,buyCap:u.admin&&rates?buyCap_(r[7],rates):undefined,eligible:u.admin?Boolean(partner?.[4]===true&&r[8]==='ACTIVE'&&(r[6]==='UNLIMITED'||collected<r[6])):undefined,created:new Date(r[9]).toISOString(),acquisitions:a.map(x=>({quantity:x[2],price:x[3],date:new Date(x[4]).toISOString()})),total:a.reduce((sum,x)=>sum+x[2]*x[3],0)};
 });
}
function listRequests(token){return data_(auth_(token));}
function updateRequest(token,id,quantity,max,status){const u=auth_(token);return lock_(()=>{const rows=rows_('Requests');const i=rows.findIndex(r=>r[0]===id&&(u.admin||r[1]===u.id));if(i<0)throw new Error('Request not found.');const r=rows[i];const collected=rows_('Acquisitions').filter(a=>a[1]===id).reduce((s,a)=>s+a[2],0);if(r[8]==='CANCELLED'||r[6]!=='UNLIMITED'&&collected>=r[6])throw new Error('Request is closed.');const qty=quantity==='UNLIMITED'?'UNLIMITED':posInt_(quantity,1000000);if(qty!=='UNLIMITED'&&qty<collected)throw new Error('Quantity cannot be below collected quantity.');if(!['ACTIVE','PAUSED','CANCELLED'].includes(status))throw new Error('Invalid status.');sheet_('Requests').getRange(i+2,7,1,3).setValues([[qty,posInt_(max),status]]);sheet_('Requests').getRange(i+2,11).setValue(new Date());return true;});}
function recordAcquisition(token,id,qty,unit){auth_(token,true);qty=posInt_(qty,1000000);unit=posInt_(unit);return lock_(()=>{const r=rows_('Requests').find(x=>x[0]===id);if(!r||r[8]!=='ACTIVE')throw new Error('Request is not active.');const collected=rows_('Acquisitions').filter(x=>x[1]===id).reduce((s,x)=>s+x[2],0);if(r[6]!=='UNLIMITED'&&collected+qty>r[6])throw new Error('Quantity exceeds request.');if(unit>r[7])throw new Error('Price exceeds maximum.');sheet_('Acquisitions').appendRow([Utilities.getUuid(),id,qty,unit,new Date()]);return true;});}
function listPartners(token){auth_(token,true);return rows_('Partners').map(r=>({id:r[0],name:r[1],rates:JSON.parse(r[3]),active:r[4]===true}));}
function savePartner(token,input){auth_(token,true);const id=String(input.id||'').trim().toLowerCase();if(!/^[a-z0-9_-]{1,40}$/.test(id)||id==='admin')throw new Error('Invalid partner ID.');const name=String(input.name||'').trim();if(!name||name.length>100)throw new Error('Enter partner name.');const rates=rates_(input.rates);return lock_(()=>{const all=rows_('Partners');const i=all.findIndex(x=>x[0]===id);const pass=String(input.password||'');if((i<0||pass)&&pass.length<8)throw new Error('Password must have at least 8 characters.');if(pass.length>256)throw new Error('Password too long.');const row=[id,safe_(name),pass?hash_(id,pass):all[i][2],JSON.stringify(rates),!!input.active];const s=sheet_('Partners');if(i<0)s.appendRow(row);else s.getRange(i+2,1,1,5).setValues([row]);return true;});}


function ensureTable_(name,headers){
 const db=SpreadsheetApp.openById(P.getProperty('DATA_ID'));let s=db.getSheetByName(name);
 if(!s){s=db.insertSheet(name);s.getRange(1,1,1,headers.length).setValues([headers]);s.setFrozenRows(1)}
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
 return lock_(()=>{const s=ensureTable_('Favorites',['Partner ID','Card ID','Active','Updated']);const rows=s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,4).getValues();const i=rows.findIndex(x=>x[0]===u.id&&x[1]===id);if(i>=0)s.getRange(i+2,3,1,2).setValues([[active,new Date()]]);else if(active){ensureGrid_(s,s.getLastRow()+1,4);s.appendRow([u.id,id,true,new Date()])}return true});
}
function previewPrices_(token,partnerId,version){
 auth_(token,true);const p=rows_('Partners').find(r=>r[0]===partnerId);if(!p)throw Error('Request not found.');
 const snap=catalogSnapshot_(),rates=JSON.parse(p[3]),prices=snap.cards.map(c=>price_(c.base,rates));
 if(version===snap.version)return {version:snap.version,slot:snap.slot,prices};
 return {version:snap.version,slot:snap.slot,rows:snap.cards.map((c,i)=>[c.id,c.rarity,prices[i]])};
}
function slot_(now=new Date()){const day=Utilities.formatDate(now,'Asia/Tokyo','yyyy-MM-dd'),hour=Number(Utilities.formatDate(now,'Asia/Tokyo','HH'));return day+(hour<12?' 00:00':' 12:00')}

function recordSnapshot_(cards,slot){
 if(!cards.length||P.getProperty('wholesale_history_slot')===slot)return;
 const s=ensureTable_('PriceHistory',['Card ID']);let col=s.getLastColumn()+1;
 const headings=s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0];const existing=headings.indexOf(slot);if(existing>=1)col=existing+1;
 const ids=s.getLastRow()>1?s.getRange(2,1,s.getLastRow()-1,1).getValues().map(x=>String(x[0])):[];
 const index=new Map(ids.map((id,i)=>[id,i]));const next=[];const prices=ids.map(()=>['']);
 for(const c of cards){if(index.has(c.id))prices[index.get(c.id)]=[c.base];else{index.set(c.id,ids.length+next.length);next.push([c.id]);prices.push([c.base])}}
 ensureGrid_(s,ids.length+next.length+1,col);
 if(next.length)s.getRange(ids.length+2,1,next.length,1).setValues(next);
 s.getRange(1,col).setNumberFormat('@').setValue(slot);
 s.getRange(2,col,prices.length,1).setValues(prices);
 SpreadsheetApp.flush();
 P.setProperty('wholesale_history_slot',slot);
}

function priceChanges_(token){
 const u=partnerOnly_(token),snap=catalogSnapshot_(),catalog=snap.cards;
 const s=sheet_('PriceHistory'),day=snap.slot;if(!s||s.getLastColumn()<2||s.getLastRow()<2)return {date:null,changes:[]};
 const headers=s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0];let col=-1;for(let i=headers.length-1;i>=1;i--)if(headers[i]&&headers[i]<day){col=i+1;break}
 if(col<2)return {date:null,changes:[]};
 const n=s.getLastRow()-1,ids=s.getRange(2,1,n,1).getValues(),vals=s.getRange(2,col,n,1).getValues(),old=new Map(ids.map((x,i)=>[x[0],vals[i][0]]));
 const changes=catalog.flatMap(c=>{const previous=old.get(c.id);if(!Number.isFinite(previous)||previous<=0)return [];const before=price_(previous,u.rates),now=price_(c.base,u.rates);if(before===now)return [];return [{id:c.id,name:c.name,number:c.number,set:c.set,image:c.image,rarity:c.rarity,before,now,delta:now-before}]});
 return {date:headers[col-1],changes};
}
function cardHistory_(token,id){
 const u=partnerOnly_(token);if(typeof id!=='string'||id.length>2000)throw Error('Invalid request.');
 const snap=catalogSnapshot_(),card=snap.cards.find(c=>c.id===id);if(!card)throw Error('Card unavailable. Refresh the catalog.');
 const s=sheet_('PriceHistory'),day=snap.slot,points=[];
 if(s&&s.getLastColumn()>1&&s.getLastRow()>1){const ids=s.getRange(2,1,s.getLastRow()-1,1).getValues().map(r=>r[0]);const i=ids.indexOf(id);if(i>=0){const start=Math.max(2,s.getLastColumn()-731),width=s.getLastColumn()-start+1;const dates=s.getRange(1,start,1,width).getDisplayValues()[0],vals=s.getRange(i+2,start,1,width).getValues()[0];dates.forEach((d,j)=>{if(d&&d<day&&Number.isFinite(vals[j])&&vals[j]>0)points.push({date:d,price:price_(vals[j],u.rates)})})}}
 points.push({date:day,price:price_(card.base,u.rates)});return {name:card.name,points};
}

// JSON API for the GitHub Pages client. Only named business operations are exposed.
function doPost(e){
  const json=(x)=>ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
  const allowed={publicCatalog:[publicCatalog_,0],getPrices:[getPrices_,2],getFavorites:[getFavorites_,1],setFavorite:[setFavorite_,3],previewPrices:[previewPrices_,3],priceChanges:[priceChanges_,1],cardHistory:[cardHistory_,2],login:[login,2],logout:[logout,1],searchCards:[searchCards,5],submitRequests:[submitRequests,2],listRequests:[listRequests,1],updateRequest:[updateRequest,5],recordAcquisition:[recordAcquisition,4],listPartners:[listPartners,1],savePartner:[savePartner,2]};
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
