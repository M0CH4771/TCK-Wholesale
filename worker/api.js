const ORIGIN='https://m0ch4771.github.io';
const UPSTREAM='https://script.google.com/macros/s/AKfycbzsjZcwFF9LlTfvV6yqrb4XllevFyiKuDkCl8KslCFkwTJldxZy8d7x7tDUY5OFTQ-6/exec';
const ACTIONS=new Set(['login','logout','getPrices','searchCards','submitRequests','listRequests','updateRequest','recordAcquisition','listPartners','savePartner','getFavorites','setFavorite','previewPrices','priceChanges','cardHistory']);
function headers(origin){const h={'Cache-Control':'no-store','Content-Type':'application/json; charset=utf-8','X-Content-Type-Options':'nosniff','Vary':'Origin'};if(origin===ORIGIN){h['Access-Control-Allow-Origin']=ORIGIN;h['Access-Control-Allow-Methods']='POST, OPTIONS';h['Access-Control-Allow-Headers']='Content-Type';h['Access-Control-Max-Age']='600'}return h}
const reply=(origin,result,status=200)=>new Response(JSON.stringify(result),{status,headers:headers(origin)});
async function boundedBody(request){if(Number(request.headers.get('Content-Length')||0)>131072)throw Error('size');const reader=request.body?.getReader();if(!reader)return '';let n=0;const chunks=[];for(;;){const {done,value}=await reader.read();if(done)break;n+=value.byteLength;if(n>131072){await reader.cancel();throw Error('size')}chunks.push(value)}const b=new Uint8Array(n);let pos=0;for(const x of chunks){b.set(x,pos);pos+=x.byteLength}return new TextDecoder().decode(b)}
export default {async fetch(request){
 const origin=request.headers.get('Origin'),path=new URL(request.url).pathname;
 if(path==='/health'&&request.method==='GET')return reply(origin,{ok:true,service:'TCK Wholesale'});
 if(path!=='/rpc')return reply(origin,{ok:false,error:'Not found.'},404);
 if(origin!==ORIGIN)return reply(origin,{ok:false,error:'Origin not allowed.'},403);
 if(request.method==='OPTIONS')return new Response(null,{status:204,headers:headers(origin)});
 if(request.method!=='POST')return reply(origin,{ok:false,error:'Method not allowed.'},405);
 let body;try{body=JSON.parse(await boundedBody(request));if(!body||typeof body.action!=='string'||!ACTIONS.has(body.action)||!Array.isArray(body.args))throw Error('invalid')}catch{return reply(origin,{ok:false,error:'Invalid request.'},400)}
 try{
  const upstream=await fetch(UPSTREAM,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({action:body.action,args:body.args}),redirect:'follow',signal:AbortSignal.timeout(55000)});
  if(!upstream.ok||!upstream.headers.get('Content-Type')?.includes('application/json')){console.error(JSON.stringify({message:'Wholesale upstream response failure',status:upstream.status}));return reply(origin,{ok:false,error:'Service temporarily unavailable.'},502)}
  return new Response(upstream.body,{status:200,headers:headers(origin)});
 }catch{console.error(JSON.stringify({message:'Wholesale upstream unavailable'}));return reply(origin,{ok:false,error:'Service temporarily unavailable.'},502)}
}};
