/** PIN LUCE V3 — 未部署前不會影響舊版。綁定既有試算表。 */
const V3_SHEET='APP_STATE_V3';
const V3_HISTORY='APP_STATE_V3_HISTORY';
const LEGACY_DB='APP_STATE_DB';
const V3_MAX=8*1024*1024;
const CHUNK=28000;
const AUTH_TTL=3600;
function output_(data){return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);}
function hash_(s){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8));}
function prop_(){return PropertiesService.getScriptProperties();}
function sealCredentials(){
  const p=prop_(),admin=p.getProperty('ADMIN_SETUP_PASSWORD'),client=p.getProperty('CLIENT_SETUP_PASSWORD');
  if(!admin||admin.length<12||!client||client.length<10||admin===client)throw Error('管理員至少12字、客戶至少10字，兩者不可相同。');
  for(const [role,value] of [['admin',admin],['client',client]]){const salt=Utilities.getUuid()+Utilities.getUuid();p.setProperty(role+'_salt',salt);p.setProperty(role+'_hash',hash_(salt+value));}
  p.deleteProperty('ADMIN_SETUP_PASSWORD');p.deleteProperty('CLIENT_SETUP_PASSWORD');
  p.setProperty('AUTH_EPOCH',Utilities.getUuid());
  if(!p.getProperty('PUBLIC_READ'))p.setProperty('PUBLIC_READ','no');
}
function role_(token){if(!token||typeof token!=='string'||token.length>200)return '';const v=CacheService.getScriptCache().get('auth:'+hash_(token));if(!v)return '';const x=JSON.parse(v);return x.e===prop_().getProperty('AUTH_EPOCH')?x.role:''}
function login_(p){
  const role=p.role==='admin'?'admin':p.role==='client'?'client':'';
  if(!role)throw Error('無效登入類型');
  const cache=CacheService.getScriptCache(),key='failed:'+role;
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const failures=Number(cache.get(key)||0);if(failures>=8)throw Error('登入次數過多，請稍後再試。');
    const salt=prop_().getProperty(role+'_salt'),dig=prop_().getProperty(role+'_hash');
    if(!salt||!dig||hash_(salt+String(p.password||''))!==dig){cache.put(key,String(failures+1),300);throw Error('密碼不正確。');}
    cache.remove(key);const token=Utilities.getUuid()+Utilities.getUuid();
    cache.put('auth:'+hash_(token),JSON.stringify({role,e:prop_().getProperty('AUTH_EPOCH')}),AUTH_TTL);
    let v=readV3_();
    return {ok:true,token,role,revision:v.revision,state:v.state?(role==='admin'?v.state:clientView_(v.state)):null};
  }finally{lock.releaseLock()}
}
function sh_(name){const ss=SpreadsheetApp.getActiveSpreadsheet();return ss.getSheetByName(name)||ss.insertSheet(name)}
function readV3_(){
 const s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(V3_SHEET), pointer=prop_().getProperty('V3_POINTER');
 if(!s||!pointer)return {revision:0,state:null};
 const p=JSON.parse(pointer),rows=s.getRange(p.start,1,p.count,3).getValues();
 if(rows.some((r,i)=>Number(r[0])!==p.revision||Number(r[1])!==i+1||!String(r[2]).startsWith('J:')))throw Error('資料備份不完整，請管理員查核');
 return {revision:p.revision,state:JSON.parse(rows.map(r=>String(r[2]).slice(2)).join(''))};
}
function storeV3_(state,rev,old){
 // Append-only revision history. Commit pointer is changed only after the entire new snapshot is safely written.
 const s=sh_(V3_SHEET),parts=chunks_(JSON.stringify(state));
 if(s.getLastRow()===0)s.appendRow(['REVISION','CHUNK','JSON_CHUNK','TIMESTAMP']);
 const start=s.getLastRow()+1;ensureRows_(s,start+parts.length-1);
 const rows=parts.map((x,i)=>[rev,i+1,'J:'+x,new Date().toISOString()]);
 s.getRange(start,1,parts.length,4).setValues(rows);SpreadsheetApp.flush();
 prop_().setProperty('V3_POINTER',JSON.stringify({revision:rev,start,count:parts.length}));
}
function chunks_(text){if(text.length>V3_MAX)throw Error('資料過大，請先匯出並封存舊素材。');let a=[];for(let i=0;i<text.length;i+=CHUNK)a.push(text.substring(i,i+CHUNK));return a}
function ensureRows_(s,n){if(n>s.getMaxRows())s.insertRowsAfter(s.getMaxRows(),n-s.getMaxRows())}
function validState_(s){if(!s||typeof s!=='object'||!s.settings||!Array.isArray(s.tabs)||!Array.isArray(s.schedules)||!Array.isArray(s.keywordVersions)||!Array.isArray(s.gqTimeline))throw Error('資料格式不符');delete s.settings.adminPassword;delete s.settings.frontPassword;return s}
function visibleTab_(s,id){return !!s.tabs.find(t=>t.id===id&&t.visible&&!t.deleted)}
function legacyArt_(r){return ['sch9','sch10','sch11','sch12'].includes(String(r.id))&&/第二波.*藝術生活/.test(String(r.stage||''))||/第二波\s*[｜|]\s*藝術生活/.test(String(r.stage||''))}
function publicReviewAllowed_(a){return ['review','ideaReview','allocationBatch'].includes(a)&&prop_().getProperty('PUBLIC_READ')==='yes'}
function appendReviewLog_(s,actor,action){s.logs=s.logs||[];s.logs.unshift({time:new Date().toISOString(),user:actor,action:action});s.logs=s.logs.slice(0,100)}
function rateReview_(){const c=CacheService.getScriptCache(),key='public-review:'+Math.floor(Date.now()/60000),n=Number(c.get(key)||0);if(n>=40)throw Error('核對提交過於頻繁，請稍候一分鐘再試。');c.put(key,String(n+1),75)}
function clientView_(s){
 let v=JSON.parse(JSON.stringify(s));v.tabs=v.tabs.filter(t=>t.visible&&!t.deleted);
 delete v.history;delete v.histories;delete v.archive;delete v.logs;
 v.logs=[];v.histories=[];v.archive={};v.history={};
 v.schedules=(v.schedules||[]).filter(r=>!legacyArt_(r));v.keywordVersions=(v.keywordVersions||[]).filter(v=>v.id!=='kwv1');if(v.keywordSelected==='kwv1')v.keywordSelected=v.keywordVersions[0]?.id||'';
 for(const [tab,cols] of [['overview',['confirmations','authDocs']],['schedule',['schedules','gqTimeline','gqRequirements','gqDeliverables','ideas']],['creative',['creatives']],['sem',['keywordVersions']],['hub',['resources']]])if(!visibleTab_(s,tab))for(const c of cols)v[c]=[];
 const allowedDocs=new Set();if(visibleTab_(s,'schedule'))for(const d of s.documents||[])if(d.id==='doc-idea'||d.id.startsWith('doc-gq'))allowedDocs.add(d.id);if(visibleTab_(s,'sem'))allowedDocs.add('doc-key');if(!visibleTab_(s,'hub'))v.documents=(v.documents||[]).filter(x=>allowedDocs.has(x.id));
 v.blocks=Object.fromEntries(Object.entries(v.blocks||{}).filter(([k])=>visibleTab_(s,k)).map(([k,a])=>[k,a.filter(b=>!b.deleted).map(stripHistory_)]));
 for(const i of [...(v.ideas||[]),...(v.schedules||[])])for(const im of i.images||[])delete im.history;
 for(const i of v.creatives||[])for(const im of i.versions||[])delete im.history;
 delete v.settings.adminPassword;delete v.settings.frontPassword;
 return v;
}
function stripHistory_(b){delete b.imageArchive;for(const im of b.images||[])delete im.history;return b;}
function mergeLegacy_(n){
 let sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LEGACY_DB);if(!sh)return n;
 let raw=sh.getRange('A2').getValue();if(!raw)return n;
 let old=JSON.parse(raw);
 if(old.settings){delete old.settings.adminPassword;delete old.settings.frontPassword}
 n.archive=n.archive||{};n.archive.legacyAtMigration=old;
 // Preserve comments and approvals on unchanged legacy items; changed candidates keep the old status in archive only.
 for(const key of ['confirmations','authDocs','gqTimeline','schedules']){
   for(const x of n[key]||[]){
    const a=(old[key]||[]).find(v=>String(v.id)===String(x.id));
    if(!a)continue;
    for(const f of ['reply','note','contactDate'])if(a[f])x[f]=a[f];
    if(key==='authDocs'&&a.desc===x.desc||key==='confirmations'&&a.title===x.title&&a.ask===x.ask||key==='gqTimeline'&&a.date===x.date&&a.task===x.task||key==='schedules'&&a.period===x.period)x.status=a.status||x.status;
   }
 }
 n.creatives=old.creatives||n.creatives;
 for(const c of n.creatives||[])for(const x of c.versions||[])if(String(x.imgUrl).startsWith('assets/'))x.imgUrl='https://conyku0508.github.io/pin-luce-portal/'+x.imgUrl;
 for(const ver of n.keywordVersions||[])for(const row of ver.rows){const a=(old.semKeywords||[]).find(x=>x.keyword===row.keyword&&x.group===row.group&&x.match===row.match&&x.h1===row.h1&&x.h2===row.h2&&x.desc===row.desc&&x.url===row.url);if(a){row.status=a.status||row.status;row.note=a.note||''}}
 n.logs=(old.logs||[]).concat(n.logs||[]).slice(0,100);
 return n;
}
function review_(s,p,role){
 const allowed={confirmations:['overview',['status','reply','contactDate']],authDocs:['overview',['status','note']],schedules:['schedule',['status','note']],gqTimeline:['schedule',['status','note']],gqRequirements:['schedule',['status','note']],gqDeliverables:['schedule',['status','note']],creatives:['creative',['status','feedback']]};
 let c=p.collection,rows,tab,keys;
 if(String(c).startsWith('kw:')){if(role!=='admin'&&c==='kw:kwv1')throw Error('舊版資料已隱藏');tab='sem';keys=['status','note'];rows=(s.keywordVersions||[]).find(v=>v.id===c.slice(3))?.rows}
 else{const meta=allowed[c];if(!meta)throw Error('不可修改該欄位');[tab,keys]=meta;rows=s[c]}
 if(!visibleTab_(s,tab)||!keys.includes(p.key)||!Array.isArray(rows))throw Error('不可修改該欄位');
 const r=rows.find(x=>String(x.id)===String(p.id));if(!r||role!=='admin'&&c==='schedules'&&legacyArt_(r))throw Error('無此項目或已隱藏');
 if(p.key==='status'&&!['pending','discussing','approved'].includes(p.value))throw Error('狀態不符');
 if(typeof p.value!=='string'||p.value.length>3000)throw Error('回覆過長');
 const changed=r[p.key]!==p.value;r[p.key]=p.value;return changed;
}

function allocationBatch_(s,p){
 if(!visibleTab_(s,'schedule')||!Array.isArray(p.changes)||!p.changes.length||p.changes.length>Math.min(60,(s.ideas||[]).length*3))throw Error('素材配置格式不符');
 const seen=new Set(),patch=[];
 for(const item of p.changes){if(!item||typeof item.id!=='string'||!['META','LINE','PMAX'].includes(item.media)||!Array.isArray(item.waves)||item.waves.length>2||item.waves.some(w=>!['w1','w2'].includes(w))||new Set(item.waves).size!==item.waves.length)throw Error('無效素材配置');const k=item.id+'|'+item.media;if(seen.has(k))throw Error('重複素材配置');seen.add(k);const i=(s.ideas||[]).find(x=>String(x.id)===item.id);if(!i)throw Error('無此素材');patch.push([i,item.media,['w1','w2'].filter(w=>item.waves.includes(w))])}
 let changed=false;for(const [i,m,w] of patch){i.allocations=i.allocations||{};if(JSON.stringify(i.allocations[m])!==JSON.stringify(w)){changed=true;i.allocations[m]=w}}
 return changed;
}

function doGet(){return output_({ok:true,service:'PIN LUCE V3',version:35,message:'免登入核對；管理員修改需驗證。'})}
function doPost(e){try{
 const raw=e&&e.postData&&e.postData.contents||'{}';if(raw.length>V3_MAX)throw Error('資料過大');const p=JSON.parse(raw),role=role_(p.token);
 if(p.action==='login')return output_(login_(p));
 if(p.action==='getState'){if(!role&&prop_().getProperty('PUBLIC_READ')!=='yes')throw Error('請輸入客戶通行碼。');let v=readV3_();return output_({ok:true,revision:v.revision,state:v.state?(role==='admin'?v.state:clientView_(v.state)):null});}
 if(!role&&!publicReviewAllowed_(p.action))throw Error('管理員權限不足或不支援操作。');
 if(role!=='admin'&&raw.length>32768)throw Error('核對資料過長');
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try {
  const v=readV3_();if(Number(p.revision)!==v.revision)throw Error('資料已由其他人更新，請重新載入後再操作。');
  let state=v.state,changed=true;
  if(p.action==='adminSave'){if(role!=='admin')throw Error('管理員權限不足');state=validState_(p.state);if(!state)throw Error('缺少資料');if(!v.state)state=mergeLegacy_(state);}
  else if(p.action==='review'){if(!state)throw Error('尚未初始化');changed=review_(state,p,role);}
  else if(p.action==='ideaReview'){if(!state||!visibleTab_(state,'schedule'))throw Error('不可修改');const i=state.ideas.find(x=>x.id===p.id);if(!i||!['META','LINE','PMAX'].includes(p.media)||!['status','note'].includes(p.key))throw Error('不支援');if(typeof p.value!=='string'||p.value.length>3000||p.key==='status'&&!['pending','discussing','approved'].includes(p.value))throw Error('無效輸入');i.reviews=i.reviews||{};i.reviews[p.media]=i.reviews[p.media]||{status:'pending',note:''};changed=i.reviews[p.media][p.key]!==p.value;i.reviews[p.media][p.key]=p.value;}
  else if(p.action==='allocationBatch'){if(!state)throw Error('尚未初始化');changed=allocationBatch_(state,p);}
  else throw Error('不支援此操作');
  if(p.action!=='adminSave'){if(!changed)return output_({ok:true,revision:v.revision});if(role!=='admin')rateReview_();appendReviewLog_(state,role==='admin'?'管理者':'訪客（免登入）',p.action==='allocationBatch'?'提交全部 IDEA 素材配置':p.action==='ideaReview'?'核對 IDEA '+String(p.id)+' '+String(p.media):'核對 '+String(p.collection)+' '+String(p.id));}
  storeV3_(state,v.revision+1,v);
  return output_({ok:true,revision:v.revision+1});
 }finally{lock.releaseLock()}
 }catch(err){return output_({ok:false,error:String(err.message||err)})}}

function initializeV3(){const lock=LockService.getScriptLock();lock.waitLock(20000);try{const p=prop_();if(!p.getProperty('admin_hash')||!p.getProperty('client_hash'))sealCredentials();if(p.getProperty('PUBLIC_READ')!=='yes')throw Error('公共瀏覽設定未確認');if(readV3_().state)throw Error('V3 已初始化，防止覆寫');const seed=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('V3_PRIVATE_SEED');if(!seed)throw Error('找不到私人初始化資料');const rows=seed.getRange(1,1,seed.getLastRow(),1).getValues();if(!rows.length||rows.some(r=>!String(r[0]).startsWith('J:')))throw Error('初始化資料格式錯誤');const s=mergeLegacy_(validState_(JSON.parse(rows.map(r=>String(r[0]).slice(2)).join(''))));storeV3_(s,1);console.log('V3 initialized: '+s.tabs.length+' tabs; '+s.schedules.length+' schedule rows.');}finally{lock.releaseLock()}}
