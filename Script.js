let trades = [];
let equityChart, dailyChart, winLossChart;
let importedWorkbookActive = false;
let manualTrades = [];
let manualEditIndex = -1;
let activeManualWeekKey = '';

const $ = id => document.getElementById(id);
const REPORT_WIDTH = 1600;
const SAVED_RANGE_KEY = 'qOptionsSelectedReportRange';
const LEGACY_MANUAL_KEY = 'qOptionsManualTradesByWeekV1';
const LEGACY_EXCEL_KEY = 'qOptionsExcelTradesByRangeV1';
const LEGACY_QUEUE_KEY = 'qOptions2026PendingChangesV1';
const MANUAL_WEEKS_KEY = 'qOptionsUnifiedTradesV1';
const UNIFIED_READY_KEY = 'qOptionsUnifiedMigratedV1';
const EXCEL_RANGES_KEY = 'qOptionsUnifiedUnusedExcelV1';
const MANUAL_DRAFTS_KEY = 'qOptionsManualDraftsByWeekV1';
const REPORT_CHECKPOINTS_KEY = 'qOptionsUnifiedCheckpointsV1';
const MANUAL_PAGE_OPEN_KEY = 'qOptionsManualPageOpenV1';
const FIREBASE_CONFIG = {
  apiKey:'AIzaSyAl8kINnBU9-BiI_F3hcGgGmqLmAHWGecs',
  authDomain:'q-options-2026.firebaseapp.com',
  projectId:'q-options-2026',
  storageBucket:'q-options-2026.firebasestorage.app',
  messagingSenderId:'654345473672',
  appId:'1:654345473672:web:3393e6891b4c34004a193d',
  databaseURL:'https://q-options-2026-default-rtdb.europe-west1.firebasedatabase.app'
};
const CLOUD_ROOT_PATH='qOptionsUnifiedV1';
const LEGACY_CLOUD_ROOT='qOptionsSharedV1';
const CLOUD_QUEUE_KEY='qOptionsUnifiedPendingV1';
const CLOUD_BACKUP_KEY='qOptionsUnifiedBeforeMigrationV1';
let cloudRootRef=null, cloudReady=false, cloudStarted=false, cloudConnected=false;
let applyingCloudState=false, cloudSending=false, cloudRetryTimer=null;
let cloudRemoteState=null, cloudLocalBaseline=null;
let migrationBackupText=null, cloudLastError='', cloudConnectionTimer=null;
// Cloud data is authoritative. Browser storage is only an optional cache.
let ledgerMemoryJSON=null,localCacheFull=false,queueDurable=true;
let queuePersistChain=Promise.resolve();
function putLocalIfChanged(key,value){
  const json=JSON.stringify(value);
  if(key===MANUAL_WEEKS_KEY)ledgerMemoryJSON=json;
  try{if(localStorage.getItem(key)!==json)localStorage.setItem(key,json);if(key===MANUAL_WEEKS_KEY)localCacheFull=false;return true;}
  catch(err){if(key===MANUAL_WEEKS_KEY)localCacheFull=true;console.warn('Optional cache unavailable',err);return false;}
}
function migratedLocally(){try{return localStorage.getItem(UNIFIED_READY_KEY)==='1'}catch(_e){return false;}}
function canEditLedger(){return cloudReady;}
function backupDB(mode,action){return new Promise((resolve,reject)=>{
  const req=indexedDB.open('QOptionsMigrationBackups',1);
  req.onupgradeneeded=()=>{if(!req.result.objectStoreNames.contains('backups'))req.result.createObjectStore('backups');};
  req.onerror=()=>reject(req.error);req.onblocked=()=>reject(new Error('IndexedDB blocked'));
  req.onsuccess=()=>{const db=req.result;let tx,op;try{tx=db.transaction('backups',mode);op=action(tx.objectStore('backups'));}catch(e){db.close();reject(e);return;}
    tx.oncomplete=()=>{db.close();resolve(op.result);};tx.onerror=tx.onabort=()=>{db.close();reject(tx.error||op.error);};};
});}
let cloudQueue=[];
try{cloudQueue=JSON.parse(localStorage.getItem(CLOUD_QUEUE_KEY)||'[]')||[]}catch(_e){}
if(!Array.isArray(cloudQueue))cloudQueue=[];

function writeManualWeeks(weeks,{sync=true}={}){
  if(sync && !applyingCloudState) createReportCheckpoint();
  putLocalIfChanged(MANUAL_WEEKS_KEY,weeks||{});
  if(sync) scheduleCloudSave();
}
function writeExcelRanges(ranges,{sync=true}={}){
  if(sync && !applyingCloudState) createReportCheckpoint();
  putLocalIfChanged(EXCEL_RANGES_KEY,ranges||{});
  if(sync) scheduleCloudSave();
}
function sharedCloudPayload(){
  return {initialized:true,manualWeeks:readManualWeeks(),excelRanges:readExcelRanges(),checkpoints:readReportCheckpoints()};
}
// Firebase removes null-valued fields; compare equivalent stored rows consistently.
function cloudComparable(value){
  if(Array.isArray(value))return value.map(cloudComparable);
  if(value && typeof value==='object')return Object.fromEntries(Object.keys(value).sort().filter(k=>value[k]!=null).map(k=>[k,cloudComparable(value[k])]));
  return value;
}
function cloudEqual(a,b){return JSON.stringify(cloudComparable(a))===JSON.stringify(cloudComparable(b))}
function cloudRows(list){return Array.isArray(list)?list.filter(t=>t && typeof t==='object'):Object.values(list||{}).filter(t=>t && typeof t==='object')}
function cloudBuckets(list){
  const result=new Map();
  cloudRows(list).forEach(t=>{const sig=tradeStorageSignature(t);if(!result.has(sig))result.set(sig,[]);result.get(sig).push(t)});
  return result;
}
function cloudDiff(before,after){
  const changes=[];
  for(const field of ['manualWeeks']){
    const oldStore=before?.[field]||{},newStore=after?.[field]||{};
    for(const week of new Set([...Object.keys(oldStore),...Object.keys(newStore)])){
      const oldRows=cloudBuckets(oldStore[week]),newRows=cloudBuckets(newStore[week]);
      for(const sig of new Set([...oldRows.keys(),...newRows.keys()])){
        const oldList=oldRows.get(sig)||[],newList=newRows.get(sig)||[];
        if(!cloudEqual(oldList,newList))changes.push({field,week,sig,rows:newList});
      }
    }
  }
  return changes;
}
function mergeCloudCheckpoints(a,b){
  const byId=new Map();
  [...cloudRows(a),...cloudRows(b)].forEach(cp=>{if(cp.id)byId.set(cp.id,cp)});
  return [...byId.values()].sort((x,y)=>(y.createdAt||0)-(x.createdAt||0)).slice(0,40);
}
function applyCloudBatch(state,batch){
  const result={...state,initialized:true,manualWeeks:{...(state?.manualWeeks||{})},excelRanges:{...(state?.excelRanges||{})}};
  for(const change of batch.changes||[]){
    if(change.field!=='manualWeeks')continue;
    const group=result[change.field];
    const rows=cloudRows(group[change.week]);
    const first=rows.findIndex(t=>tradeStorageSignature(t)===change.sig);
    const remaining=rows.filter(t=>tradeStorageSignature(t)!==change.sig);
    remaining.splice(first<0?remaining.length:first,0,...cloudRows(change.rows));
    if(remaining.length)group[change.week]=remaining;else delete group[change.week];
  }
  result.checkpoints=mergeCloudCheckpoints(state?.checkpoints,batch.checkpoints);
  return result;
}
function cloudStatus(message){
  for(const id of ['cloudSyncStatus','manualCloudSyncStatus']){const el=$(id);if(el)el.textContent=message;}
}
function updateCloudStatus(){
  if(!cloudReady)cloudStatus(cloudLastError||'المزامنة: جارٍ الاتصال…');
  else if(cloudQueue.length)cloudStatus((cloudConnected?'مزامنة':'غير متصل')+': '+cloudQueue.length+' تغييرات معلّقة'+(!queueDurable?' — لا تغلقي الصفحة قبل تأكيد الحفظ أو نزّلي نسخة احتياطية':''));
  else if(!cloudConnected)cloudStatus('غير متصل — عرض النسخة المتاحة');
  else cloudStatus('✓ متصل — تمت المزامنة مع السحابة (السجل الموحد 2)'+(localCacheFull?' — التخزين المحلي ممتلئ؛ الحفظ السحابي يعمل':''));
}
function persistCloudQueue(){
  const snapshot=JSON.stringify(cloudQueue);
  let localOK=false;
  try{localStorage.setItem(CLOUD_QUEUE_KEY,snapshot);localOK=true;}catch(err){console.warn('Queue local cache unavailable',err);}
  queueDurable=localOK||!cloudQueue.length;
  // Serialized writes preserve order even if network responses and edits overlap.
  queuePersistChain=queuePersistChain.catch(()=>{}).then(async()=>{
    let idbOK=false;
    try{await backupDB('readwrite',store=>store.put(snapshot,CLOUD_QUEUE_KEY));idbOK=true;}catch(err){console.warn('Queue IndexedDB unavailable',err);}
    if(JSON.stringify(cloudQueue)===snapshot){queueDurable=localOK||idbOK||!cloudQueue.length;updateCloudStatus();}
  });
  return queuePersistChain;
}
function scheduleCloudSave(){
  if(!cloudStarted || applyingCloudState)return;
  const next=sharedCloudPayload();
  const changes=cloudDiff(cloudLocalBaseline||next,next);
  cloudLocalBaseline=next;
  if(!changes.length)return;
  const id=(globalThis.crypto?.randomUUID?.()||`${Date.now()}-${Math.random().toString(36).slice(2)}`).replace(/[^a-zA-Z0-9-]/g,'');
  cloudQueue.push({id,changes});
  persistCloudQueue();updateCloudStatus();flushCloudQueue();
}
function mergeStoredRanges(first,second){
  const result={};
  [first,second].forEach(store=>{
    Object.entries(store||{}).forEach(([key,list])=>{
      result[key]=mergeTradesWithoutDuplicates(result[key]||[],cloudRows(list));
    });
  });
  return result;
}
function applyCloudStores(data){
  const beforeEdit=manualEditIndex>=0?manualTrades[manualEditIndex]:null;
  applyingCloudState=true;
  try{
    const clean=store=>Object.fromEntries(Object.entries(store||{}).map(([k,v])=>[k,cloudRows(v)]).filter(([,v])=>v.length));
    writeManualWeeks(clean(data?.manualWeeks),{sync:false});
    // Legacy Excel data stays archived; the unified ledger is the only live store.
    // History is optional; a full local history must not block trade synchronization.
    // Checkpoints remain local, including the original historical archive.
    cloudLocalBaseline=sharedCloudPayload();
  }finally{applyingCloudState=false;}
  activeManualWeekKey=selectedWeekKey();
  manualTrades=storedTradesForSelectedRange();
  if(beforeEdit){
    const index=manualTrades.findIndex(t=>tradeStorageSignature(t)===tradeStorageSignature(beforeEdit));
    if(index>=0){manualEditIndex=index;saveManualDraft();}
    else{resetManualEditor();showToast('تغيرت الصفقة على جهاز آخر؛ افتحيها مجددًا للتعديل');}
  }
  trades=storedTradesForSelectedRange().map(t=>({...t}));
  importedWorkbookActive=trades.length>0;
  renderManualTrades();render();
  if($('previewModal') && !$('previewModal').hidden)showLivePreview();
}
function displayCloudState(){
  if(!cloudRemoteState)return;
  let view=cloudRemoteState;
  for(const batch of cloudQueue){if(!view.appliedChanges?.[batch.id])view=applyCloudBatch(view,batch)}
  applyCloudStores(view);
}
// Direct HTTPS REST synchronization; conditional writes protect concurrent devices.
const CLOUD_REST_URL=FIREBASE_CONFIG.databaseURL.replace(/\/$/,'')+'/'+CLOUD_ROOT_PATH;
let cloudCycleBusy=false,cloudPollTimer=null,cloudVersion=undefined;
async function cloudRequest(path='',options={},base=CLOUD_REST_URL){
  const controller=new AbortController();const timeout=setTimeout(()=>controller.abort(),15000);
  try{
    const res=await fetch(base+path+'.json',{cache:'no-store',...options,signal:controller.signal});
    if(!res.ok && res.status!==412)throw new Error('HTTP '+res.status);
    return {status:res.status,data:await res.json(),etag:res.headers.get('ETag')};
  }finally{clearTimeout(timeout);}
}
function queueCloudPoll(delay=5000){clearTimeout(cloudPollTimer);cloudPollTimer=setTimeout(runCloudCycle,delay);}
function flushCloudQueue(){if(cloudStarted && !cloudCycleBusy)queueCloudPoll(0);}
function cloudPhase(message){cloudStatus('السجل الموحد — '+message);}
async function readCloudTradeStores(){
  const ledger=await cloudRequest('/weeks');
  return {initialized:true,manualWeeks:ledger.data||{},excelRanges:{}};
}

async function updateCloudWeek(field,week,transform){
  if(field!=='manualWeeks'||!/^\d{4}-\d{2}-\d{2}__\d{4}-\d{2}-\d{2}$/.test(week))throw new Error('مسار أسبوع غير صالح: '+week);
  const path='/weeks/'+week;
  for(let attempt=0;attempt<5;attempt++){
    const read=await cloudRequest(path,{headers:{'X-Firebase-ETag':'true'}});
    const old=cloudRows(read.data),next=transform(old);
    if(cloudEqual(old,next))return;
    if(!read.etag)throw new Error('لم يسمح المتصفح بقراءة ETag؛ لا يمكن الحفظ الآمن');
    const result=await cloudRequest(path,{method:'PUT',headers:{'Content-Type':'application/json','if-match':read.etag},body:JSON.stringify(next.length?next:null)});
    if(result.status!==412)return;
  }
  throw new Error('تعارض متكرر في حفظ الأسبوع '+week);
}
async function sendCloudBatch(batch){
  if(!batch||typeof batch.id!=='string'||!/^[a-zA-Z0-9-]+$/.test(batch.id)||!Array.isArray(batch.changes))throw new Error('توجد تغييرات محلية غير صالحة؛ نزّلي النسخة الاحتياطية');
  const receipt='/appliedChanges/'+batch.id;
  if((await cloudRequest(receipt)).data!=null)return;
  const groups=new Map();
  for(const change of batch.changes){
    const key=JSON.stringify([change.field,change.week]);
    if(!groups.has(key))groups.set(key,[]);
    groups.get(key).push(change);
  }
  for(const [key,changes] of groups){
    const [field,week]=JSON.parse(key);
    await updateCloudWeek(field,week,old=>{
      let rows=old;
      for(const change of changes){
        const first=rows.findIndex(t=>tradeStorageSignature(t)===change.sig);
        rows=rows.filter(t=>tradeStorageSignature(t)!==change.sig);
        rows.splice(first<0?rows.length:first,0,...cloudRows(change.rows));
      }
      return rows;
    });
  }
  await cloudRequest(receipt,{method:'PUT',headers:{'Content-Type':'application/json'},body:JSON.stringify(Date.now())});
}
async function runCloudCycle(){
  if(cloudCycleBusy)return;cloudCycleBusy=true;clearTimeout(cloudPollTimer);
  let delay=5000,phase='قراءة حالة قاعدة البيانات';
  try{
    if(!cloudReady){
      cloudPhase(phase);
      const initialized=(await cloudRequest('/initialized')).data;
      let deviceMigrated=false;try{deviceMigrated=localStorage.getItem(UNIFIED_READY_KEY)==='1'}catch(_e){}
      if(initialized!==true){
        phase='نسخ السجلين القديمين دون حذفهما';cloudPhase(phase);
        const legacyBase=FIREBASE_CONFIG.databaseURL.replace(/\/$/,'')+'/'+LEGACY_CLOUD_ROOT;
        const [manual,excel]=await Promise.all([cloudRequest('/manualWeeks',{},legacyBase),cloudRequest('/excelRanges',{},legacyBase)]);
        const local=cloudInitialLocal||sharedCloudPayload();
        const all=unifiedGroups(manual.data,excel.data,readLegacyStore(LEGACY_MANUAL_KEY),readLegacyStore(LEGACY_EXCEL_KEY),local.manualWeeks,legacyPendingGroups());
        for(const [week,rows] of Object.entries(all))await updateCloudWeek('manualWeeks',week,old=>mergeTradesWithoutDuplicates(old,rows));
        await cloudRequest('/initialized',{method:'PUT',headers:{'Content-Type':'application/json'},body:'true'});
      }else if(!deviceMigrated){
        // Only explicit pending legacy additions from another device are merged.
        // Never overwrite the new ledger with a stale legacy cache or replay old deletes.
        phase='نقل الإضافات المعلقة من هذا الجهاز';cloudPhase(phase);
        for(const [week,rows] of Object.entries(legacyPendingGroups()))await updateCloudWeek('manualWeeks',week,old=>mergeTradesWithoutDuplicates(old,rows));
      }
    }
    // Preserve old pending batches; only remove each after a confirmed receipt.
    for(let i=0;i<8&&cloudQueue.length;i++){
      const batch=cloudQueue[0];phase='حفظ التغييرات المعلقة ('+cloudQueue.length+')';cloudPhase(phase);
      await sendCloudBatch(batch);
      cloudQueue=cloudQueue.filter(item=>item.id!==batch.id);persistCloudQueue();
    }
    phase='قراءة العقود من السحابة';if(!cloudReady||cloudQueue.length)cloudPhase(phase);
    const state=await readCloudTradeStores();
    const changed=!cloudRemoteState||!cloudEqual(cloudRemoteState,state)||cloudQueue.length;
    cloudRemoteState=state;
    phase='عرض العقود وتحديث الجهاز';
    if(changed||!cloudReady)displayCloudState();
    try{localStorage.setItem(UNIFIED_READY_KEY,'1')}catch(_e){}
    cloudReady=true;cloudConnected=true;cloudLastError='';updateCloudStatus();
    if(cloudQueue.length)delay=500;
  }catch(err){
    console.error('السجل الموحد sync failed',phase,err);cloudConnected=false;
    const reason=err?.name==='AbortError'?'انتهت مهلة الاتصال':err?.name==='QuotaExceededError'?'التخزين المحلي ممتلئ':String(err?.message||err);
    cloudLastError='السجل الموحد — '+phase+': '+reason;cloudStatus(cloudLastError);
  }finally{cloudCycleBusy=false;queueCloudPoll(delay);}
}
let cloudInitialLocal=null;
async function downloadCloudBackup(){
  let saved=null;try{saved=localStorage.getItem(CLOUD_BACKUP_KEY)}catch(_e){}
  if(!saved){try{saved=await backupDB('readonly',store=>store.get(CLOUD_BACKUP_KEY))}catch(_e){}}
  saved=JSON.stringify({current:sharedCloudPayload(),pendingChanges:cloudQueue,legacyManual:readLegacyStore(LEGACY_MANUAL_KEY),legacyExcel:readLegacyStore(LEGACY_EXCEL_KEY),legacyPending:readLegacyStore(LEGACY_QUEUE_KEY),previousBackup:saved||migrationBackupText,savedAt:Date.now()});
  if(!saved){showToast('لا توجد نسخة قديمة محفوظة على هذا الجهاز');return}
  const url=URL.createObjectURL(new Blob([saved],{type:'application/json'}));
  const a=document.createElement('a');a.href=url;a.download='Q-Options-before-firebase-2026.json';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000);
}
async function initSharedCloud(){
  if(cloudStarted)return;
  cloudStarted=true;cloudLocalBaseline=sharedCloudPayload();
  const initialLocal=cloudLocalBaseline;
  migrationBackupText=JSON.stringify({...initialLocal,savedAt:Date.now()});
  // Save independently of the localStorage quota, without delaying the connection.
  (async()=>{try{if(localStorage.getItem(CLOUD_BACKUP_KEY))return;}catch(_e){}
    try{const existing=await backupDB('readonly',store=>store.get(CLOUD_BACKUP_KEY));
      if(existing){migrationBackupText=existing;return;}
      await backupDB('readwrite',store=>store.add(migrationBackupText,CLOUD_BACKUP_KEY));
    }catch(err){console.warn('Backup persistence unavailable',err);showToast('النسخة الاحتياطية متاحة للتنزيل من الصفحة؛ احفظيها قبل إغلاقها');}
  })();
  $('cloudBackupDownload')?.addEventListener('click',downloadCloudBackup);
  $('manualCloudBackupDownload')?.addEventListener('click',downloadCloudBackup);
  cloudInitialLocal=initialLocal;
  // Recover pending edits from either cache. Cloud receipts prevent replay of confirmed batches.
  try{const raw=await backupDB('readonly',store=>store.get(CLOUD_QUEUE_KEY));const recovered=JSON.parse(raw||'[]');
    if(Array.isArray(recovered)){const merged=new Map();for(const batch of [...recovered,...cloudQueue])if(batch?.id)merged.set(batch.id,batch);cloudQueue=[...merged.values()];}
  }catch(err){console.warn('Queue recovery unavailable',err);}
  window.addEventListener('beforeunload',e=>{if(cloudQueue.length&&!queueDurable){e.preventDefault();e.returnValue='';}});
  window.addEventListener('online',flushCloudQueue);
  window.addEventListener('focus',flushCloudQueue);
  document.addEventListener('visibilitychange',()=>{if(!document.hidden)flushCloudQueue();});
  await runCloudCycle();
}

function readReportCheckpoints(){
  return mergeCloudCheckpoints(readLegacyStore(REPORT_CHECKPOINTS_KEY),readLegacyStore('qOptionsReportCheckpointsV1'));
}
function createReportCheckpoint(){
  if(localCacheFull)return;
  try{
    const manualWeeks=readManualWeeks(),excelRanges=readExcelRanges();
    const state=JSON.stringify({manualWeeks,excelRanges});
    const raw=readLegacyStore(REPORT_CHECKPOINTS_KEY),checkpoints=Array.isArray(raw)?raw:[];
    if(checkpoints[0]?.state===state)return;
    checkpoints.unshift({id:`${Date.now()}-${Math.random().toString(36).slice(2,7)}`,createdAt:Date.now(),state,manualWeeks,excelRanges});
    localStorage.setItem(REPORT_CHECKPOINTS_KEY,JSON.stringify(checkpoints.slice(0,40)));
  }catch(err){console.warn('Could not save report checkpoint',err)}
}
function restoreReportCheckpoint(id){
  if(!canEditLedger()){showToast('انتظري اكتمال نقل العقود أول مرة');return;}
  const checkpoint=readReportCheckpoints().find(item=>item.id===id);if(!checkpoint)return;
  if(!confirm('استعادة هذه النقطة؟ ستُستبدل الصفقات الحالية بالنسخة المحفوظة.'))return;
  createReportCheckpoint();
  applyingCloudState=true;
  writeManualWeeks(unifiedGroups(checkpoint.manualWeeks,checkpoint.excelRanges),{sync:false});
  applyingCloudState=false;
  activeManualWeekKey=selectedWeekKey();manualTrades=storedTradesForSelectedRange();
  trades=storedTradesForSelectedRange().map(t=>({...t}));importedWorkbookActive=trades.length>0;
  renderManualTrades();render();showLivePreview();scheduleCloudSave();
  showToast('تمت استعادة الصفقات');
}
function showReportCheckpoints(){
  document.getElementById('reportCheckpointsModal')?.remove();
  const list=readReportCheckpoints();
  const overlay=document.createElement('div');overlay.id='reportCheckpointsModal';
  overlay.style.cssText='position:fixed;inset:0;z-index:100001;background:#0009;display:grid;place-items:center;padding:16px;direction:rtl';
  const dateFmt=new Intl.DateTimeFormat('ar-SA',{dateStyle:'medium',timeStyle:'short'});
  const today=new Date(),todayLocal=new Date(today.getTime()-today.getTimezoneOffset()*60000).toISOString().slice(0,10);
  overlay.innerHTML=`<section style="background:#fff9ed;color:#382b20;border:2px solid #cfaa62;border-radius:18px;padding:20px;width:min(520px,100%);max-height:80vh;overflow:auto;font-family:Cairo,Arial"><h3 style="margin-top:0">استعادة الصفقات حسب التاريخ</h3><p>اختاري تاريخًا للرجوع لآخر نقطة محفوظة في ذلك اليوم أو قبله.</p><label style="display:block;font-weight:700">تاريخ الاستعادة<input id="restoreThroughDate" type="date" value="${todayLocal}" style="display:block;width:100%;box-sizing:border-box;margin:8px 0 12px;padding:11px;font:inherit"></label><button type="button" data-restore-through-date style="width:100%;padding:12px;background:#b88026;color:#fff;border:0;border-radius:10px;font:700 16px Cairo,Arial">استعادة حتى هذا التاريخ</button><hr style="margin:18px 0;border-color:#dfc991"><b>أو اختاري نقطة محفوظة:</b>${list.length?list.map((cp,i)=>`<button type="button" data-restore-checkpoint="${cp.id}" style="display:block;width:100%;text-align:right;margin:8px 0;padding:12px;border:1px solid #d0af6a;border-radius:10px;background:${i===0?'#f9ebc9':'#fff'};font:600 15px Cairo,Arial;cursor:pointer">${dateFmt.format(new Date(cp.createdAt))} — استعادة هذه النسخة</button>`).join(''):'<p>ما فيه نقاط محفوظة للحين. تُنشأ نقطة تلقائيًا قبل التعديل أو الحذف القادم.</p>'}<button type="button" data-close-checkpoints style="margin-top:10px;padding:10px 20px">إغلاق</button></section>`;
  document.body.appendChild(overlay);
  overlay.addEventListener('click',e=>{
    const restore=e.target.closest('[data-restore-checkpoint]');
    if(restore){restoreReportCheckpoint(restore.dataset.restoreCheckpoint);overlay.remove();return}
    if(e.target.closest('[data-restore-through-date]')){
      const date=overlay.querySelector('#restoreThroughDate').value;
      if(!date){showToast('اختاري تاريخ الاستعادة');return}
      const cutoff=new Date(`${date}T23:59:59.999`).getTime();
      const checkpoint=readReportCheckpoints().filter(cp=>cp.createdAt<=cutoff).sort((a,b)=>b.createdAt-a.createdAt)[0];
      if(!checkpoint){showToast('ما فيه نقطة محفوظة في هذا التاريخ أو قبله');return}
      restoreReportCheckpoint(checkpoint.id);overlay.remove();return;
    }
    if(e.target===overlay||e.target.closest('[data-close-checkpoints]'))overlay.remove();
  });
}
function stylePreviewActionButtons(){
  if(document.getElementById('previewActionStyle'))return;
  const style=document.createElement('style');style.id='previewActionStyle';
  style.textContent='.preview-actions{gap:8px!important;padding:10px!important}.preview-actions .preview-download{font-size:clamp(13px,2vw,18px)!important;padding:8px 13px!important;min-height:40px!important;border-radius:12px!important;background:linear-gradient(180deg,#ead7a9,#d4b877)!important;color:#493817!important;border:1px solid #b99a5b!important;box-shadow:0 2px 4px #70551e44!important;text-shadow:none!important}';document.head.appendChild(style);
}
function addReportCheckpointButton(){
  const actions=$('previewDownload')?.parentElement;if(!actions||$('previewCheckpoints'))return;
  stylePreviewActionButtons();
  const button=document.createElement('button');button.id='previewCheckpoints';button.type='button';button.className='preview-download';button.textContent='نقاط الاستعادة';button.addEventListener('click',showReportCheckpoints);actions.appendChild(button);
}
addReportCheckpointButton();

function selectedWeekKey(){
  const from=$('fromDate')?.value || currentWeekRange().from;
  const to=$('toDate')?.value || currentWeekRange().to;
  return `${from}__${to}`;
}

function readManualWeeks(){
  if(ledgerMemoryJSON!==null)return JSON.parse(ledgerMemoryJSON)||{};
  try{const raw=localStorage.getItem(MANUAL_WEEKS_KEY);if(raw!==null)return JSON.parse(raw)||{};
    return unifiedGroups(readLegacyStore(LEGACY_MANUAL_KEY),readLegacyStore(LEGACY_EXCEL_KEY),legacyPendingGroups());
  }catch(_e){return {}}
}


function readExcelRanges(){return {}}


function readManualDrafts(){
  try{return JSON.parse(localStorage.getItem(MANUAL_DRAFTS_KEY)||'{}')||{}}
  catch(_e){return {}}
}

function currentManualDraft(){
  return {
    symbol:$('manualSymbol')?.value||'',option:$('manualOption')?.value||'',
    strike:$('manualStrike')?.value||'',buy:$('manualBuy')?.value||'',
    sell:$('manualSell')?.value||'',customStatus:$('manualStatus')?.value||'',notes:$('manualNotes')?.value||'',
    editIndex:manualEditIndex,editSignature:manualEditIndex>=0&&manualTrades[manualEditIndex]?tradeStorageSignature(manualTrades[manualEditIndex]):null
  };
}

function saveManualDraft(){
  if(!activeManualWeekKey || !$('manualTradeForm')) return;
  try{
    const drafts=readManualDrafts();
    drafts[activeManualWeekKey]=currentManualDraft();
    localStorage.setItem(MANUAL_DRAFTS_KEY,JSON.stringify(drafts));
  }catch(_e){}
}

function restoreManualDraft(){
  const d=readManualDrafts()[activeManualWeekKey];
  if(!d) return;
  $('manualSymbol').value=d.symbol||'';$('manualOption').value=d.option||'';
  $('manualStrike').value=d.strike||'';$('manualBuy').value=d.buy||'';
  $('manualSell').value=d.sell||'';$('manualStatus').value=d.customStatus||'';$('manualNotes').value=d.notes||'';
  const editIndex=d.editSignature?manualTrades.findIndex(t=>tradeStorageSignature(t)===d.editSignature):-1;
  if(editIndex>=0){
    manualEditIndex=editIndex;
    $('manualSubmit').textContent='حفظ التعديل';
    $('manualCancelEdit').hidden=false;
  }
}

function clearManualDraft(){
  try{
    const drafts=readManualDrafts();
    delete drafts[activeManualWeekKey];
    localStorage.setItem(MANUAL_DRAFTS_KEY,JSON.stringify(drafts));
  }catch(_e){}
}

function setManualPageOpen(value){
  try{localStorage.setItem(MANUAL_PAGE_OPEN_KEY,value?'1':'0')}catch(_e){}
}

function saveActiveManualWeek(){/* Each add/edit is saved individually; selection never rewrites the ledger. */}


function tradeStorageSignature(trade){
  const strike=String(trade?.strike??'').trim();
  return JSON.stringify([
    parseDate(trade?.date)||'',String(trade?.symbol||'').trim().toUpperCase(),
    String(trade?.option||'').trim().toUpperCase(),strike!==''&&Number.isFinite(Number(strike))?String(Number(strike)):strike,
    Number(trade?.buy)||0,trade?.sell==null||trade?.sell===''?'OPEN':Number(trade.sell),
    String(trade?.notes||'').trim(),String(trade?.customStatus||'').trim()
  ]);
}


function mergeTradesWithoutDuplicates(existing,incoming){
  const merged=new Map();
  for(const trade of [...cloudRows(existing),...cloudRows(incoming)]){
    const key=tradeStorageSignature(trade);
    if(!merged.has(key))merged.set(key,{...trade});
  }
  return [...merged.values()];
}


function canonicalTradingWeekKey(dateValue){
  const iso=parseDate(dateValue);
  if(!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return '';
  const [y,m,d]=iso.split('-').map(Number);
  const date=new Date(y,m-1,d,12,0,0);
  const day=date.getDay();
  const diffToMonday=day===0?-6:1-day;
  const monday=new Date(date);
  monday.setDate(date.getDate()+diffToMonday);
  const friday=new Date(monday);
  friday.setDate(monday.getDate()+4);
  return `${toISO(monday)}__${toISO(friday)}`;
}

// يصلح تلقائياً النسخ اليدوية التي حُفظت قديماً تحت نطاقات مؤقتة عند
// تغيير حقلي «من» و«إلى»، ويعيد كل صفقة إلى أسبوع تاريخها الحقيقي.
function repairManualWeekStorage(){/* Legacy stores remain intact; canonical grouping is done during migration. */}


function deleteManualTradeEverywhere(trade){return changeUnifiedTrade(trade,null);}


function saveImportedTradesToSelectedWeek(importedTrades){
  const weeks=readManualWeeks();
  const next=unifiedGroups(weeks,{[selectedWeekKey()]:importedTrades});
  writeManualWeeks(next);
  manualTrades=storedTradesForSelectedRange();renderManualTrades();
  return importedTrades;
}


function readLegacyStore(key){try{return JSON.parse(localStorage.getItem(key)||'null')||{}}catch(_e){return {}}}
function unifiedGroups(...stores){
  const result={};
  for(const store of stores){for(const [oldKey,list] of Object.entries(store||{})){
    for(const raw of cloudRows(list)){
      const trade={...raw}, date=parseDate(trade.date),key=canonicalTradingWeekKey(date)||oldKey;
      // Keep undated legacy rows under their original range instead of inventing dates.
      if(!parseStoredRangeKey(key))continue;
      if(/^\d{4}-\d{2}-\d{2}$/.test(date))trade.date=date;
      result[key]=mergeTradesWithoutDuplicates(result[key]||[],[trade]);
    }
  }}return result;
}
function legacyPendingGroups(){
  const pending=readLegacyStore(LEGACY_QUEUE_KEY),stores={};
  for(const batch of Array.isArray(pending)?pending:[])for(const change of batch.changes||[]){
    if(!['manualWeeks','excelRanges'].includes(change.field)||!parseStoredRangeKey(change.week))continue;
    // Do not replay old deletions during migration; keep any positive pending rows.
    stores[change.week]=mergeTradesWithoutDuplicates(stores[change.week]||[],change.rows);
  }
  return unifiedGroups(stores);
}
function changeUnifiedTrade(original,replacement){
  if(!canEditLedger()){showToast('انتظري اكتمال نقل العقود أول مرة');return false;}
  const groups=readManualWeeks(),sig=original?tradeStorageSignature(original):null;
  if(sig!==null)for(const key of Object.keys(groups)){
    groups[key]=cloudRows(groups[key]).filter(t=>tradeStorageSignature(t)!==sig);
    if(!groups[key].length)delete groups[key];
  }
  if(replacement){const key=canonicalTradingWeekKey(replacement.date)||selectedWeekKey();groups[key]=mergeTradesWithoutDuplicates(groups[key]||[],[replacement]);}
  writeManualWeeks(groups);
  manualTrades=storedTradesForSelectedRange();trades=manualTrades.map(t=>({...t}));importedWorkbookActive=trades.length>0;
  return true;
}
function parseStoredRangeKey(key){
  const [from,to]=String(key||'').split('__');
  return /^\d{4}-\d{2}-\d{2}$/.test(from||'') && /^\d{4}-\d{2}-\d{2}$/.test(to||'')
    ? {from,to}
    : null;
}

function storedTradesForSelectedRange(){
  const selectedFrom=$('fromDate')?.value || currentWeekRange().from;
  const selectedTo=$('toDate')?.value || currentWeekRange().to;
  const stores=[readManualWeeks()];
  const collected=[];
  stores.forEach(store=>{
    Object.entries(store).forEach(([key,list])=>{
      const range=parseStoredRangeKey(key);
      if(!range || !Array.isArray(list)) return;
      list.forEach(trade=>{
        const tradeDate=parseDate(trade?.date);
        const hasValidDate=/^\d{4}-\d{2}-\d{2}$/.test(tradeDate);

        // الأساس هو تاريخ الصفقة نفسها، وليس مجرد تداخل نطاق التخزين.
        // لذلك أسبوع واحد لا يسحب صفقات الأسبوع السابق، بينما تحديد
        // أسبوعين أو شهر يجمع فقط الصفقات الواقعة داخل الاختيار فعلياً.
        if(hasValidDate){
          if(tradeDate>=selectedFrom && tradeDate<=selectedTo){
            collected.push({...trade,date:tradeDate});
          }
          return;
        }

        // الصفقة التي لا تحمل تاريخاً صالحاً تُعرض فقط إذا كان نطاق حفظها
        // كاملاً داخل النطاق المختار، منعاً لتسربها من أسبوع أو شهر آخر.
        if(range.from>=selectedFrom && range.to<=selectedTo){
          collected.push({...trade});
        }
      });
    });
  });
  return mergeTradesWithoutDuplicates([],collected);
}

function loadSelectedManualWeek(){
  // لا نحفظ هنا: تغيير «من» ثم «إلى» كان ينسخ صفقات الأسبوع السابق
  // إلى مفتاح تاريخ مؤقت قبل اكتمال اختيار النطاق الجديد.
  activeManualWeekKey=selectedWeekKey();
  manualTrades=storedTradesForSelectedRange();
  manualEditIndex=-1;
  return manualTrades;
}

function saveSelectedRange(){
  try{
    localStorage.setItem(SAVED_RANGE_KEY,JSON.stringify({
      from:$('fromDate')?.value || '',
      to:$('toDate')?.value || ''
    }));
  }catch(_e){}
}

function restoreSelectedRange(){
  try{
    const saved=JSON.parse(localStorage.getItem(SAVED_RANGE_KEY)||'null');
    if(saved?.from && saved?.to){
      $('fromDate').value=saved.from;
      $('toDate').value=saved.to;
      return true;
    }
  }catch(_e){}
  return false;
}
const money = n => (n < 0 ? '-$' : '$') + Math.abs(Number(n) || 0).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
const moneyInt = n => (n < 0 ? '-$' : '$') + Math.abs(Math.round(Number(n) || 0)).toLocaleString('en-US');
const pct = n => `${Number(n) >= 0 ? '+' : ''}${(Number(n) || 0).toFixed(2)}%`;

function toISO(date){
  const y = date.getFullYear();
  const m = String(date.getMonth()+1).padStart(2,'0');
  const d = String(date.getDate()).padStart(2,'0');
  return `${y}-${m}-${d}`;
}

function currentWeekRange(){
  const today = new Date();
  today.setHours(12,0,0,0);
  const day = today.getDay();
  const diffToMonday = day === 0 ? -6 : 1-day;
  const from = new Date(today);
  from.setDate(today.getDate()+diffToMonday);
  const to = new Date(from);
  // أسبوع التداول الرسمي: من الاثنين إلى الجمعة فقط.
  to.setDate(from.getDate()+4);
  return {from:toISO(from),to:toISO(to)};
}

function addDays(iso,days){
  const [y,m,d] = iso.split('-').map(Number);
  const date = new Date(y,m-1,d,12,0,0);
  date.setDate(date.getDate()+days);
  return toISO(date);
}

function setCurrentWeekRange(){
  const range = currentWeekRange();
  $('fromDate').value = range.from;
  $('toDate').value = range.to;
}

function normalizeDigits(value){
  return String(value ?? '')
    .replace(/[٠-٩]/g,d=>'0123456789'['٠١٢٣٤٥٦٧٨٩'.indexOf(d)])
    .replace(/[۰-۹]/g,d=>'0123456789'['۰۱۲۳۴۵۶۷۸۹'.indexOf(d)]);
}

function parseDate(v){
  if (!v) return '';
  if (typeof v === 'number' && window.XLSX) {
    const d = XLSX.SSF.parse_date_code(v);
    if (d) return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`;
  }

  const raw = normalizeDigits(v).trim();
  if (!raw) return '';

  // يدعم 2026-08-17 وكذلك 17/08/2026 و 17-08-2026
  let m = raw.match(/^(\d{4})[\/.-](\d{1,2})[\/.-](\d{1,2})$/);
  if (m) return `${m[1]}-${m[2].padStart(2,'0')}-${m[3].padStart(2,'0')}`;
  m = raw.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;

  const d = new Date(raw);
  if (!isNaN(d)) return toISO(d);
  return raw;
}

function num(v){
  if (v === null || v === undefined || v === '') return 0;
  const raw = normalizeDigits(v)
    .replace(/٬/g,'')
    .replace(/٫/g,'.')
    .replace(/[\s,$%٪]/g,'')
    .replace(/,/g,'');
  const n = Number(raw);
  return isNaN(n) ? 0 : n;
}

function normalizeKey(value){
  return normalizeDigits(value)
    .trim()
    .toLowerCase()
    .replace(/[أإآ]/g,'ا')
    .replace(/ة/g,'ه')
    .replace(/ى/g,'ي')
    .replace(/[\s_\-–—/\\()\[\].:%٪$]/g,'');
}

function getVal(row,aliases){
  const entries = Object.entries(row);
  const wanted = aliases.map(normalizeKey);
  for (const [k,v] of entries){
    if (wanted.includes(normalizeKey(k))) return v;
  }
  return '';
}

function normalizeRows(rows){
  return rows.map(r => {
    // إذا كانت أسماء الأعمدة مختلفة، نستخدم ترتيب الأعمدة كخيار احتياطي.
    const vals = Object.values(r);
    const pick = (aliases,index) => {
      const byName = getVal(r,aliases);
      const hasHeader=Object.keys(r).some(k=>aliases.map(normalizeKey).includes(normalizeKey(k)));
      return hasHeader ? byName : (vals[index] ?? '');
    };

    const date = parseDate(pick(['date','trade date','التاريخ','تاريخ','تاريخ الصفقة'],0));
    const symbol = pick(['symbol','ticker','company','stock','اسم الشركة','اسم السهم','الشركة','السهم','الرمز'],1) || '—';
    const option = String(pick(['option','type','contract type','نوع الخيار','الخيار','نوع العقد'],8) || '').trim().toUpperCase();
    const strike = pick(['strike','strike price','الاسترايك','سترايك','سعر الاسترايك'],2) || '—';
    const buy = num(pick(['buy','buy price','entry','entry price','سعر الشراء','سعر الدخول','الدخول'],3));
    const sellRaw = pick(['sell','sell price','exit','exit price','سعر البيع','سعر الخروج','الخروج'],4);
    const sell = sellRaw === '' || sellRaw === null || sellRaw === undefined ? null : num(sellRaw);
    // الحساب دائماً من سعري الشراء والبيع حتى لا تتعارض صيغ Excel مع التقرير.
    const profit = sell === null ? 0 : (sell-buy)*100;
    const p = sell === null || !buy ? 0 : (sell-buy)/buy*100;
    const notes = pick(['notes','note','remarks','الملاحظات','ملاحظات','ملاحظة'],7) || '';
    const customStatus = getVal(r,['status','custom status','trade status']) || '';

    return {date,symbol:String(symbol).trim(),option,strike:String(strike).trim(),buy,sell,profit,pct:p,customStatus:String(customStatus).trim(),notes:String(notes).trim()};
  }).filter(x => x.symbol !== '—' || x.date);
}

function colorize(el,value){
  el.classList.remove('positive','negative','neutral');
  el.classList.add(value > 0 ? 'positive' : value < 0 ? 'negative' : 'neutral');
}

function getFilteredTrades(){
  // بعد رفع Excel نعرض جميع صفوف الملف فوراً؛ التاريخ المختار يبقى عنواناً للتقرير.
  if(importedWorkbookActive) return [...trades];
  const from = $('fromDate').value;
  const to = $('toDate').value;
  return trades.filter(t => (!from || !t.date || t.date >= from) && (!to || !t.date || t.date <= to));
}

function tradeOutcome(trade){
  if(trade.sell===null || trade.sell===undefined || trade.sell==='') return 'open';
  const buy=Number(trade.buy)||0;
  const sell=Number(trade.sell)||0;
  if(sell>buy) return 'win';
  if(sell>0 && sell<buy) return 'stopped';
  if(sell===0 && buy>0) return 'loss';
  return 'flat';
}

function calculateStats(data){
  // مطابق تماماً لطريقة كود 41 للنسخة التجريبية.
  const closed = data.filter(t => tradeOutcome(t) !== 'open');
  const wins = closed.filter(t => tradeOutcome(t) === 'win');
  const stopped = closed.filter(t => tradeOutcome(t) === 'stopped');
  const losses = closed.filter(t => tradeOutcome(t) === 'loss');
  const counted = closed.filter(t => ['win','loss','stopped','flat'].includes(tradeOutcome(t)));
  const negativeTrades = [...losses,...stopped];
  const grossWin = wins.reduce((s,t)=>s+t.profit,0);
  const grossLoss = negativeTrades.reduce((s,t)=>s+t.profit,0);
  const net = closed.reduce((s,t)=>s+t.profit,0);
  const totalCost = closed.reduce((s,t)=>s+(Math.abs(t.buy)*100),0);
  const returnP = totalCost ? net/totalCost*100 : 0;
  const winRate = counted.length ? wins.length/counted.length*100 : 0;
  const avgWin = wins.length ? grossWin/wins.length : 0;
  const avgLoss = negativeTrades.length ? grossLoss/negativeTrades.length : 0;
  const pf = grossLoss ? grossWin/Math.abs(grossLoss) : (grossWin ? Infinity : 0);
  const expectancy = closed.length ? net/closed.length : 0;

  let peak=0,eq=0,maxDD=0;
  const ordered=[...closed].sort((a,b)=>(a.date||'').localeCompare(b.date||''));
  ordered.forEach(t=>{eq+=t.profit;peak=Math.max(peak,eq);maxDD=Math.min(maxDD,eq-peak)});

  const returns=closed.map(t=>t.pct/100);
  const mean=returns.length ? returns.reduce((a,b)=>a+b,0)/returns.length : 0;
  const variance=returns.length>1 ? returns.reduce((s,x)=>s+(x-mean)**2,0)/(returns.length-1) : 0;
  const sharpe=variance ? mean/Math.sqrt(variance)*Math.sqrt(252) : 0;

  const byDay={};
  closed.forEach(t=>{if(t.date) byDay[t.date]=(byDay[t.date]||0)+t.profit});
  const dayVals=Object.values(byDay);
  const bestDay=dayVals.length ? Math.max(...dayVals) : 0;
  const worstDay=dayVals.length ? Math.min(...dayVals) : 0;
  const best=[...closed].sort((a,b)=>b.profit-a.profit)[0] || null;

  return {closed,counted,wins,stopped,losses,grossWin,grossLoss,net,totalCost,returnP,winRate,avgWin,avgLoss,pf,expectancy,maxDD,sharpe,ordered,byDay,bestDay,worstDay,best};
}

function render(){
  const filtered=getFilteredTrades();
  const s=calculateStats(filtered);

  $('totalTrades').textContent=filtered.length;
  $('totalProfit').textContent=money(s.net); colorize($('totalProfit'),s.net);
  $('returnPct').textContent=pct(s.returnP); colorize($('returnPct'),s.returnP);
  $('wins').textContent=s.wins.length;
  $('stopped').textContent=s.stopped.length;
  $('losses').textContent=s.losses.length;
  $('winRate').textContent=`${s.winRate.toFixed(2)}%`; colorize($('winRate'),s.winRate);

  $('bestSymbol').textContent=s.best ? `${s.best.symbol} ${s.best.strike}` : '—';
  $('bestProfit').textContent=s.best ? money(s.best.profit) : '$0.00'; colorize($('bestProfit'),s.best?.profit || 0);
  $('bestPct').textContent=s.best ? pct(s.best.pct) : '0%'; colorize($('bestPct'),s.best?.pct || 0);

  $('avgWin').textContent=money(s.avgWin); colorize($('avgWin'),s.avgWin);
  $('avgLoss').textContent=money(s.avgLoss); colorize($('avgLoss'),s.avgLoss);
  $('profitFactor').textContent=s.pf===Infinity ? '∞' : s.pf.toFixed(2);
  $('expectancy').textContent=money(s.expectancy); colorize($('expectancy'),s.expectancy);
  $('maxDrawdown').textContent=money(s.maxDD); colorize($('maxDrawdown'),s.maxDD);
  $('sharpe').textContent=s.sharpe.toFixed(2); colorize($('sharpe'),s.sharpe);

  $('summaryGross').textContent=money(s.grossWin); colorize($('summaryGross'),s.grossWin);
  $('summaryLoss').textContent=money(s.grossLoss); colorize($('summaryLoss'),s.grossLoss);
  $('summaryNet').textContent=money(s.net); colorize($('summaryNet'),s.net);
  $('bestDay').textContent=money(s.bestDay); colorize($('bestDay'),s.bestDay);
  $('worstDay').textContent=money(s.worstDay); colorize($('worstDay'),s.worstDay);

  renderTable(filtered);
  renderCharts(s.ordered,s.byDay,s.wins.length,s.losses.length,s.stopped.length,s.counted.filter(t=>tradeOutcome(t)==='flat').length);
  $('equityFinal').textContent=money(s.net);
  $('rowsCount').textContent=`${filtered.length} صفقة`;
}

function escapeHtml(value){
  return String(value ?? '').replace(/[&<>"]/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[ch]));
}

function displayTradeNote(value){
  const note=String(value ?? '').trim();
  if(['ربح','رابحة','ناجحة'].includes(note)) return 'ناجحة';
  if(['خسارة','خاسرة'].includes(note)) return 'خاسرة';
  return note || '—';
}

function renderTable(data){
  const outcomeOrder={win:0,stopped:1,loss:2,open:3,flat:4};
  const orderedData=[...data].sort((a,b)=>
    (outcomeOrder[tradeOutcome(a)]??9)-(outcomeOrder[tradeOutcome(b)]??9) ||
    (a.date||'').localeCompare(b.date||'') ||
    String(a.symbol).localeCompare(String(b.symbol))
  );
  $('tradesBody').innerHTML=orderedData.map((t,i)=>{
    const outcome=tradeOutcome(t);
    const valueClass=outcome==='stopped'?'stopped':outcome==='win'?'profit':outcome==='loss'?'loss':'';
    return `
    <tr>
      <td>${i+1}</td>
      <td dir="ltr">${escapeHtml(t.symbol)}</td>
      <td>${escapeHtml(t.strike)}</td>
      <td dir="ltr">${money(t.buy).replace('$','')}</td>
      <td dir="ltr">${t.sell===null?'—':money(t.sell).replace('$','')}</td>
      <td class="${valueClass}">${t.sell===null&&t.profit===0?'<span style="color:#b48630">مفتوحة</span>':money(t.profit)}</td>
      <td class="${valueClass}">${t.sell===null&&t.profit===0?'—':pct(t.pct)}</td>
      <td>${escapeHtml(t.customStatus||'—')}</td>
      <td class="${valueClass}">${escapeHtml(displayTradeNote(t.notes))}</td>
    </tr>`;
  }).join('');
}

function chartDefaults(){
  if(!window.Chart) return;
  Chart.defaults.color='#6f604f';
  Chart.defaults.font.family='Cairo';
  Chart.defaults.borderColor='rgba(163,137,99,.20)';
  if(!Chart.registry.plugins.get('qOptionsDepth')){
    Chart.register({
      id:'qOptionsDepth',
      beforeDatasetDraw(chart){
        const ctx=chart.ctx;
        ctx.save();
        ctx.shadowColor='rgba(116,72,13,.32)';
        ctx.shadowBlur=14;
        ctx.shadowOffsetX=0;
        ctx.shadowOffsetY=8;
      },
      afterDatasetDraw(chart){chart.ctx.restore()}
    });
  }
}

function chartGradient(context,top,bottom){
  const {chart}=context;
  const area=chart.chartArea;
  if(!area) return top;
  const g=chart.ctx.createLinearGradient(0,area.top,0,area.bottom);
  g.addColorStop(0,top);
  g.addColorStop(.48,bottom);
  g.addColorStop(1,'rgba(255,255,255,.08)');
  return g;
}

function renderCharts(ordered,byDay,winCount,lossCount,stoppedCount=0,flatCount=0){
  if(!window.Chart) return;
  chartDefaults();
  const eqLabels=[],eqData=[];let cum=0;
  ordered.forEach((t,i)=>{cum+=t.profit;eqLabels.push(t.date||String(i+1));eqData.push(cum)});
  const days=Object.keys(byDay).sort(),vals=days.map(d=>byDay[d]);

  equityChart?.destroy();dailyChart?.destroy();winLossChart?.destroy();
  equityChart=new Chart($('equityChart'),{
    type:'line',
    data:{labels:eqLabels,datasets:[{data:eqData,borderColor:'#b57a18',backgroundColor:c=>chartGradient(c,'rgba(247,211,126,.72)','rgba(184,122,26,.20)'),fill:true,tension:.34,pointRadius:4,pointHoverRadius:7,pointBackgroundColor:'#fff4c9',pointBorderColor:'#b57a18',pointBorderWidth:3,borderWidth:4}]},
    options:{responsive:true,maintainAspectRatio:false,animation:false,plugins:{legend:{display:false}},scales:{x:{ticks:{maxRotation:0,autoSkip:true}},y:{ticks:{callback:v=>'$'+v}}}}
  });
  dailyChart=new Chart($('dailyChart'),{
    type:'bar',
    data:{labels:days,datasets:[{data:vals,backgroundColor:c=>chartGradient(c,c.raw>=0?'#86d6a0':'#ff9b90',c.raw>=0?'#25844b':'#b9312c'),borderColor:vals.map(v=>v>=0?'#247443':'#a92e28'),borderWidth:2,borderRadius:10,borderSkipped:false,barPercentage:.68}]},
    options:{responsive:true,maintainAspectRatio:false,animation:false,plugins:{legend:{display:false}},scales:{y:{ticks:{callback:v=>'$'+v}}}}
  });
  winLossChart=new Chart($('winLossChart'),{
    type:'doughnut',
    data:{labels:['ناجحة','خاسرة','موقوفة','انسحاب'],datasets:[{data:[winCount,lossCount,stoppedCount,flatCount],backgroundColor:c=>c.dataIndex===3?'#b6b6b6':chartGradient(c,c.dataIndex===0?'#9ee3af':c.dataIndex===1?'#ffaaa0':'#9fe9f2',c.dataIndex===0?'#27854b':c.dataIndex===1?'#b92e2a':'#159ab1'),borderColor:['#fff5d7','#fff0e8','#e8fbff','#eeeeee'],borderWidth:4,hoverOffset:10,spacing:3}]},
    options:{responsive:true,maintainAspectRatio:false,animation:false,cutout:'58%',rotation:-105,circumference:360,plugins:{legend:{position:'right',rtl:true,labels:{boxWidth:15,padding:18,font:{weight:'800'}}}}}
  });
}

async function handleFile(file){
  try{
    if(!canEditLedger()){showToast('انتظري اكتمال نقل العقود أول مرة');return;}
    const ext=file.name.split('.').pop().toLowerCase();
    let normalized=[];

    if(ext==='csv'){
      normalized=normalizeRows(parseCsv(await file.text()));
    }else{
      if(!window.XLSX) throw new Error('مكتبة Excel لم يتم تحميلها');
      const buf=await file.arrayBuffer();
      const wb=XLSX.read(buf,{type:'array',cellDates:false});

      // نفس قارئ الإكسل المستقر: نستخدم أول ورقة تحتوي على بيانات صفقات.
      for(const sheetName of wb.SheetNames){
        const ws=wb.Sheets[sheetName];
        const rows=XLSX.utils.sheet_to_json(ws,{defval:'',raw:true});
        const candidate=normalizeRows(rows);
        if(candidate.length){normalized=candidate;break}
      }
    }

    if(!normalized.length){
      showToast('لم أجد صفقات. استخدم قالب Q Options الجاهز');
      return;
    }

    // Import appends new contracts to the same ledger; never replaces the week.
    saveImportedTradesToSelectedWeek(normalized);
    trades=storedTradesForSelectedRange().map(t=>({...t}));
    importedWorkbookActive=true;
    // لا نسمح لملف Excel بتغيير التاريخ الذي اختاره المستخدم.
    saveSelectedRange();
    // تحديث فوري ثم تحديث مؤكد بعد إغلاق منتقي الملفات في Safari/iPhone.
    render();
    document.body.offsetHeight;
    await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
    render();
    setTimeout(render,80);
    setTimeout(render,260);
    showToast(`تم دمج ${normalized.length} صفقة من الملف مع السجل الموحد دون استبدال الصفقات السابقة`);
  }catch(err){
    console.error(err);
    showToast('تعذر قراءة الملف. استخدم XLSX أو CSV بالقالب المرفق');
  }finally{
    $('excelFile').value='';
  }
}

function parseCsv(text){
  const lines=text.replace(/^\uFEFF/,'').split(/\r?\n/).filter(line=>line.trim()!=='');
  if(!lines.length) return [];

  // Excel قد يحفظ CSV بفاصلة أو فاصلة منقوطة أو Tab حسب الجهاز/اللغة.
  const header=lines[0];
  const counts={',':(header.match(/,/g)||[]).length,';':(header.match(/;/g)||[]).length,'\t':(header.match(/\t/g)||[]).length};
  const delimiter=Object.entries(counts).sort((a,b)=>b[1]-a[1])[0][0];

  const split=line=>{
    const out=[];let cur='',q=false;
    for(let i=0;i<line.length;i++){
      const c=line[i];
      if(c==='"'){if(q&&line[i+1]==='"'){cur+='"';i++}else q=!q}
      else if(c===delimiter&&!q){out.push(cur);cur=''}
      else cur+=c;
    }
    out.push(cur);return out;
  };
  const headers=split(lines[0]).map(h=>h.trim());
  return lines.slice(1).map(line=>{const values=split(line),obj={};headers.forEach((h,i)=>obj[h]=values[i]??'');return obj});
}

function setRangeFromTrades(){
  const dates=trades.map(t=>t.date).filter(Boolean).sort();
  if(dates.length){$('fromDate').value=dates[0];$('toDate').value=dates[dates.length-1]}
  else setCurrentWeekRange();
}

function updateFooterClock(){
  const now=new Date();
  $('footerDate').textContent=now.toLocaleDateString('en-GB',{day:'2-digit',month:'short',year:'numeric'})+' - '+now.toLocaleTimeString('en-US',{hour:'2-digit',minute:'2-digit'});
}

function formatRange(){
  return `${$('fromDate').value || '—'}  →  ${$('toDate').value || '—'}`;
}

function safeFileRange(){
  return `${$('fromDate').value || 'from'}_${$('toDate').value || 'to'}`.replace(/[^0-9A-Za-z_-]/g,'-');
}

function topTrades(data,count=5){
  return [...data].filter(t=>t.sell!==null||t.profit!==0).sort((a,b)=>b.profit-a.profit).slice(0,count);
}

function buildPublicTrades(data,count=10){
  const closed=[...data].filter(t=>t.sell!==null||t.profit!==0);
  if(closed.length<=count) return closed;
  const wins=closed.filter(t=>t.profit>0).sort((a,b)=>b.profit-a.profit);
  const losses=closed.filter(t=>t.profit<0).sort((a,b)=>a.profit-b.profit);
  const neutral=closed.filter(t=>t.profit===0);
  const selected=[];
  const pushUnique=item=>{ if(item && !selected.includes(item)) selected.push(item); };
  const lossSlots=Math.min(2, losses.length, Math.max(1, count>=8?2:1));
  const winSlots=Math.min(wins.length, count-lossSlots);
  wins.slice(0,winSlots).forEach(pushUnique);
  losses.slice(0,lossSlots).forEach(pushUnique);
  for(const item of neutral){ if(selected.length>=count) break; pushUnique(item); }
  const rest=[...closed].sort((a,b)=>Math.abs(b.profit)-Math.abs(a.profit));
  for(const item of rest){ if(selected.length>=count) break; pushUnique(item); }
  return selected.slice(0,count).sort((a,b)=>(a.date||'').localeCompare(b.date||'') || String(a.symbol).localeCompare(String(b.symbol)));
}

function logoSrc(){
  const img=$('mainLogo');
  return img?.currentSrc || img?.src || 'QQ.PNG';
}

function chartImage(chart){
  try{return chart?.toBase64Image('image/png',1) || ''}catch{return ''}
}

// ينتظر تحميل الشعار وأي صور داخل قالب التصدير قبل تشغيل html2canvas.
// كانت هذه الدالة مستدعاة في الحفظ وPDF لكنها غير موجودة، فيتوقف الزر فورًا.
async function waitForImages(container){
  if(!container) return;
  const images=[...container.querySelectorAll('img')];
  const jobs=images.map(img=>new Promise(resolve=>{
    if(img.complete && img.naturalWidth>0){resolve();return}
    const done=()=>resolve();
    img.addEventListener('load',done,{once:true});
    img.addEventListener('error',done,{once:true});
    setTimeout(done,8000);
  }));
  if(document.fonts?.ready){
    jobs.push(Promise.race([document.fonts.ready,new Promise(r=>setTimeout(r,3000))]));
  }
  await Promise.all(jobs);
}


function tradeOptionLabel(trade){
  const explicit=String(trade.option||'').toUpperCase();
  if(explicit==='CALL' || explicit==='PUT') return explicit;
  const notes=(trade.notes||'').toLowerCase();
  if(notes.includes('put')) return 'PUT';
  if(notes.includes('call')) return 'CALL';
  return trade.pct >= 0 ? 'CALL' : 'PUT';
}

function tradeStatusMeta(trade){
  const outcome=tradeOutcome(trade);
  if(outcome==='stopped') return {cls:'stopped',labelAr:'موقوفة'};
  if(outcome==='loss') return {cls:'loss',labelAr:'خاسرة'};
  if(outcome==='open') return {cls:'open',labelAr:'مفتوحة'};
  if(outcome==='flat') return {cls:'flat',labelAr:'انسحاب'};
  return {cls:'win',labelAr:'ناجحة'};
}

function buildPdfTemplate(){
  return buildShareTemplate(10, "pdfCapture");
}


function buildShareTemplate(maxRows=10, captureId="shareCapture"){
  const filtered=getFilteredTrades();
  const s=calculateStats(filtered);
  // ترتيب التقرير: الناجحة، ثم الموقوفة، ثم الخاسرة، ثم الانسحاب.
  const outcomeOrder={win:0,stopped:1,loss:2,flat:3};
  const rowsData=[...s.counted].sort((a,b)=>
    (outcomeOrder[tradeOutcome(a)]??9)-(outcomeOrder[tradeOutcome(b)]??9) ||
    (a.date||'').localeCompare(b.date||'') ||
    String(a.symbol).localeCompare(String(b.symbol))
  );
  const periodText=`${$('fromDate').value || '—'}  →  ${$('toDate').value || '—'}`;
  const winPct = s.counted.length ? (s.wins.length / s.counted.length * 100) : 0;
  const stoppedCount = s.stopped.length;
  const flatCount = s.counted.filter(t=>tradeOutcome(t)==='flat').length;
  const lossPct = s.counted.length ? (s.losses.length / s.counted.length * 100) : 0;
  const stoppedPct = s.counted.length ? (stoppedCount / s.counted.length * 100) : 0;
  const distributionPct=n=>s.counted.length?(n/s.counted.length*100):0;
  const chartTrades=rowsData.slice(0,20);
  const denseCharts=chartTrades.length>12;
  const equityTrades=rowsData
    .filter(t=>tradeOutcome(t)==='win')
    .sort((a,b)=>a.profit-b.profit || String(a.symbol).localeCompare(String(b.symbol)))
    .slice(0,20);
  const denseEquity=equityTrades.length>12;
  const maxTrade=Math.max(1,...chartTrades.map(t=>Math.abs(t.profit)));
  const tradeBars=chartTrades.map((t,i)=>{
    const x=18+i*(304/Math.max(1,chartTrades.length));
    const h=Math.max(4,Math.abs(t.profit)/maxTrade*55);
    const y=t.profit>=0?72-h:72;
    const state=tradeOutcome(t);
    const color=state==='flat'?'#b6b6b6':state==='win'?`url(#barWin-${captureId})`:state==='stopped'?`url(#barStopped-${captureId})`:`url(#barLoss-${captureId})`;
    const slot=304/Math.max(1,chartTrades.length);
    const w=Math.min(24,Math.max(7,slot*.58));
    const barX=x+(slot-w)/2;
    const cx=barX+w/2;
    const capY=t.profit>=0?y:y+h;
    return `<g class="cylinder-bar">
      <rect x="${barX.toFixed(1)}" y="${y.toFixed(1)}" width="${w.toFixed(1)}" height="${h.toFixed(1)}" rx="${Math.min(7,w/2).toFixed(1)}" fill="${color}" stroke="${state==='flat'?'#888888':state==='win'?'#237b43':state==='stopped'?'#14859a':'#a92f29'}" stroke-width="1.2"/>
      <rect x="${(barX+w*.16).toFixed(1)}" y="${(y+2).toFixed(1)}" width="${(w*.20).toFixed(1)}" height="${Math.max(0,h-4).toFixed(1)}" rx="1.5" fill="rgba(255,255,255,.34)"/>
      <text class="bar-symbol" x="${cx.toFixed(1)}" y="146" text-anchor="start" transform="rotate(-90 ${cx.toFixed(1)} 146)">${escapeHtml(t.symbol).slice(0,5)}</text>
    </g>`;
  }).join('');
  let running=0;
  const equityValues=equityTrades.map(t=>(running+=t.profit));
  const eqMin=Math.min(0,...equityValues),eqMax=Math.max(1,...equityValues),eqRange=Math.max(1,eqMax-eqMin);
  const equityPoints=equityValues.map((v,i)=>`${(16+i*(292/Math.max(1,equityValues.length-1))).toFixed(1)},${(122-(v-eqMin)/eqRange*94).toFixed(1)}`).join(' ');
  const rows = rowsData.length ? rowsData.map(t=>{
    const option=tradeOptionLabel(t);
    const st=tradeStatusMeta(t);
    const statusAr = st.labelAr;
    const optionAr = option==='CALL' ? 'Call 📈' : 'Put 📉';
    return `
      <tr class="${st.cls==='flat'?'flat-trade':''}">
        <td class="symbol-cell"><div class="symbol-stack"><span>${escapeHtml(t.symbol)}</span></div></td>
        <td dir="ltr"><span class="info-chip ${option==='CALL'?'call':'put'}" style="display:inline;background:transparent;border:0;border-radius:0;box-shadow:none;padding:0;font-size:27px;font-weight:900;color:${option==='CALL'?'#278c43':'#dc3f36'}">${optionAr}</span></td>
        <td>${escapeHtml(t.strike)}</td>
        <td dir="ltr">${money(t.buy)}</td>
        <td dir="ltr">${t.sell===null?'—':money(t.sell)}</td>
        <td class="info-profit ${st.cls==='flat'?'flat-value':st.cls==='stopped'?'stopped-value':(t.profit>=0?'pos':'neg')}">${t.sell===null&&t.profit===0?'—':money(t.profit)}</td>
        <td class="info-pct ${st.cls==='flat'?'flat-value':st.cls==='stopped'?'stopped-value':(t.pct>=0?'pos':'neg')}">${t.sell===null&&t.profit===0?'—':pct(t.pct)}</td>
        <td><span class="info-status ${st.cls}" style="display:inline;background:transparent;border:0;border-radius:0;box-shadow:none;padding:0;font-size:27px;font-weight:900">${statusAr}</span></td>
        <td class="custom-status-cell">${escapeHtml(t.customStatus||'—')}</td>
        ${captureId==='liveShareCapture'?`<td class="report-actions-cell" style="white-space:nowrap"><button type="button" data-report-edit="${encodeURIComponent(tradeStorageSignature(t))}" aria-label="تعديل الصفقة" style="background:#d7a43d;color:#241608;border:1px solid #9b6a1d;border-radius:8px;padding:10px 14px;font:700 30px Cairo,Arial;cursor:pointer">✏️ تعديل</button> <button type="button" data-report-delete="${encodeURIComponent(tradeStorageSignature(t))}" aria-label="حذف الصفقة" style="background:#c83f37;color:white;border:1px solid #922720;border-radius:8px;padding:10px 14px;font:700 30px Cairo,Arial;cursor:pointer">🗑 حذف</button></td>`:''}
      </tr>`;
  }).join('') : `<tr><td colspan="${captureId==='liveShareCapture'?10:9}">لا توجد صفقات ضمن الفترة المحددة</td></tr>`;

  return `
    <div class="infographic-card refined-light" id="${captureId}">
      <div class="info-top-swoosh"></div>
      <div class="info-bottom-swoosh"></div>

      <div class="info-header compact logo-only">
        <div class="info-logo-wrap wide"><img src="${logoSrc()}" class="info-logo bigger" alt="Q Options"></div>
      </div>

      <div class="info-stats refined-order">
        <div class="info-stat loss-stat">
          <div class="info-stat-top"><span class="info-icon loss">−</span><div class="info-label"><b>خاسرة</b></div></div>
          <div class="digital red">${s.losses.length}</div>
        </div>
        <div class="info-stat stopped-stat">
          <div class="info-stat-top"><span class="info-icon stopped">Ⅱ</span><div class="info-label"><b>موقوفة</b></div></div>
          <div class="digital cyan">${stoppedCount}</div>
        </div>
        <div class="info-stat win-stat">
          <div class="info-stat-top"><span class="info-icon win">✓</span><div class="info-label"><b>ناجحة</b></div></div>
          <div class="digital green">${s.wins.length}</div>
        </div>
        <div class="info-stat total-trades-stat">
          <div class="info-stat-top"><span class="info-icon layers">≡</span><div class="info-label"><b>الصفقات</b></div></div>
          <div class="digital number">${s.counted.length}</div>
        </div>
        <div class="info-stat profit-new">
          <div class="info-stat-top"><span class="info-icon cash">$</span><div class="info-label"><b>الأرباح</b></div></div>
          <div class="digital profit-new-value">${moneyInt(s.net)}</div>
        </div>
      </div>

      <div class="info-bottom" style="display:none!important">
        <div class="info-box distribution-box">
          <h4>توزيع نتائج الصفقات</h4>
          <div class="distribution-layout">
            <div class="distribution-donut-wrap">
              <svg class="distribution-donut" viewBox="0 0 140 140" aria-label="توزيع نتائج الصفقات">
                <circle class="distribution-depth" cx="70" cy="74" r="50" pathLength="100"/>
                <circle class="distribution-track" cx="70" cy="70" r="50" pathLength="100"/>
                <circle class="distribution-segment win" cx="70" cy="70" r="50" pathLength="100" stroke-dasharray="${distributionPct(s.wins.length).toFixed(2)} ${(100-distributionPct(s.wins.length)).toFixed(2)}" stroke-dashoffset="0"/>
                <circle class="distribution-segment stopped" cx="70" cy="70" r="50" pathLength="100" stroke-dasharray="${distributionPct(stoppedCount).toFixed(2)} ${(100-distributionPct(stoppedCount)).toFixed(2)}" stroke-dashoffset="-${distributionPct(s.wins.length).toFixed(2)}"/>
                <circle class="distribution-segment loss" cx="70" cy="70" r="50" pathLength="100" stroke-dasharray="${distributionPct(s.losses.length).toFixed(2)} ${(100-distributionPct(s.losses.length)).toFixed(2)}" stroke-dashoffset="-${(distributionPct(s.wins.length)+distributionPct(stoppedCount)).toFixed(2)}"/>
                <circle class="distribution-segment flat" cx="70" cy="70" r="50" pathLength="100" stroke-dasharray="${distributionPct(flatCount).toFixed(2)} ${(100-distributionPct(flatCount)).toFixed(2)}" stroke-dashoffset="-${(distributionPct(s.wins.length)+distributionPct(stoppedCount)+distributionPct(s.losses.length)).toFixed(2)}"/>
              </svg>
              <div class="distribution-total"><b>${s.counted.length}</b><span>إجمالي</span></div>
            </div>
            <div class="distribution-legend">
              <div class="legend-row win"><i></i><span>ناجحة</span><b>${s.wins.length} — ${winPct.toFixed(1).replace('.0','')}%</b></div>
              <div class="legend-row stopped"><i></i><span>موقوفة</span><b>${stoppedCount} — ${stoppedPct.toFixed(1).replace('.0','')}%</b></div>
              <div class="legend-row loss"><i></i><span>خاسرة</span><b>${s.losses.length} — ${lossPct.toFixed(1).replace('.0','')}%</b></div>
              ${flatCount?`<div class="legend-row flat"><i></i><span>انسحاب</span><b>${flatCount} — ${distributionPct(flatCount).toFixed(1).replace('.0','')}%</b></div>`:''}
            </div>
          </div>
        </div>

        <div class="info-box">
          <h4>العائد من كل صفقة</h4>
          <svg class="report-mini-chart cylinder-chart ${denseCharts?'dense-chart':''}" viewBox="0 0 330 150" role="img" aria-label="العائد من كل صفقة">
            <defs>
              <linearGradient id="barWin-${captureId}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#78ce91"/><stop offset=".5" stop-color="#31a65a"/><stop offset="1" stop-color="#247947"/></linearGradient>
              <linearGradient id="barStopped-${captureId}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#8ce0ea"/><stop offset=".55" stop-color="#26adc2"/><stop offset="1" stop-color="#168298"/></linearGradient>
              <linearGradient id="barLoss-${captureId}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#ffaaa2"/><stop offset=".52" stop-color="#e65348"/><stop offset="1" stop-color="#ad302b"/></linearGradient>
            </defs>
            <g class="chart-grid"><line x1="12" y1="22" x2="320" y2="22"/><line x1="12" y1="47" x2="320" y2="47"/><line x1="12" y1="72" x2="320" y2="72"/><line x1="12" y1="97" x2="320" y2="97"/><line x1="12" y1="122" x2="320" y2="122"/></g>
            <line class="chart-zero" x1="12" y1="72" x2="320" y2="72"/>
            ${tradeBars}
          </svg>
        </div>

        <div class="info-box">
          <h4 class="equity-title">منحنى الأداء التراكمي</h4>
          <svg class="report-mini-chart equity-chart ${denseEquity?'dense-chart':''}" viewBox="0 0 330 150" role="img" aria-label="منحنى الأداء التراكمي للصفقات الناجحة">
            <defs><linearGradient id="equityFill-${captureId}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#d69b31" stop-opacity=".20"/><stop offset="1" stop-color="#d69b31" stop-opacity=".015"/></linearGradient></defs>
            <g class="chart-grid"><line x1="12" y1="28" x2="320" y2="28"/><line x1="12" y1="52" x2="320" y2="52"/><line x1="12" y1="76" x2="320" y2="76"/><line x1="12" y1="100" x2="320" y2="100"/><line x1="12" y1="123" x2="320" y2="123"/></g>
            <line class="chart-zero" x1="12" y1="123" x2="320" y2="123"/>
            <polygon points="16,123 ${equityPoints} 308,123" fill="url(#equityFill-${captureId})"/>
            <polyline points="${equityPoints}" fill="none" stroke="#a96f18" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/>
            ${equityValues.map((v,i)=>{
              const px=16+i*(292/Math.max(1,equityValues.length-1));
              const py=122-(v-eqMin)/eqRange*94;
              const trade=equityTrades[i];
              // تثبيت جميع الأسماء على خط سفلي واحد يمنع تداخلها مع
              // نقاط المنحنى أو مع الأسماء المجاورة عند كثرة الصفقات.
              const labelX=px;
              const labelY=147;
              const label=trade?.profit>0 ? `<text class="equity-symbol" x="${labelX.toFixed(1)}" y="${labelY.toFixed(1)}" text-anchor="start" transform="rotate(-90 ${labelX.toFixed(1)} ${labelY.toFixed(1)})">${escapeHtml(trade?.symbol||'').slice(0,5)}</text>` : '';
              return `<g class="equity-point"><circle cx="${px.toFixed(1)}" cy="${py.toFixed(1)}" r="4" fill="#fff4cf" stroke="#9c6414" stroke-width="3"/>${label}</g>`;
            }).join('')}
          </svg>
        </div>
      </div>

      <div class="infographic-table-panel ${rowsData.length>12?'many-trades':''}">
        <div class="info-table-head table-title-row">
          <div class="table-title-boxes unified-table-boxes">
            <h3 class="table-head-box all-trades-box">جميع الصفقات</h3>
            <div class="best-trade-badge table-head-box">
              <span class="best-cup">🏆</span>
              <span class="best-copy"><small>أفضل صفقة</small><b>${s.best ? `${escapeHtml(s.best.symbol)} ${moneyInt(s.best.profit)}` : '—'}</b></span>
            </div>
          </div>
          <div class="table-week-date table-head-box"><span class="week-date-icon">📅</span><span>${periodText}</span></div>
        </div>
        ${captureId==='liveShareCapture'?'<div class="report-table-scroll" style="max-width:100%;overflow-x:auto;overflow-y:visible;-webkit-overflow-scrolling:touch;touch-action:pan-x pan-y;overscroll-behavior-x:contain;border-radius:10px"><div style="padding:5px 10px;text-align:center;color:#806637;font:600 17px Cairo,Arial">اسحبي الجدول يمينًا ويسارًا لرؤية كل الأعمدة وأزرار التعديل والحذف</div>':''}
        <table class="info-table roomy" ${captureId==='liveShareCapture'?'style="width:2300px!important;min-width:2300px!important;max-width:none!important;table-layout:fixed!important"':''}>
          <thead>
            <tr>
              <th>الرمز</th>
              <th>الخيار</th>
              <th>الاسترايك</th>
              <th>سعر الشراء</th>
              <th>سعر البيع</th>
              <th>الربح</th>
              <th>النسبة</th>
              <th>الحالة</th>
              <th>Status</th>
              ${captureId==='liveShareCapture'?'<th>الإجراءات</th>':''}
            </tr>
          </thead>
          <tbody>${rows}</tbody>
        </table>
        ${captureId==='liveShareCapture'?'</div>':''}
      </div>

      <div class="report-footer-note footer-only">
        <div class="report-disclaimer"><span class="notice-pin" aria-hidden="true">📌</span>جميع نتائج الصفقات المطروحة في الجدول عبارة عن سعر الدخول والتوجيه بالخروج، وليست أعلى سعر محقق للعقد.</div>
        <div class="info-contact">للتواصل عبر تليجرام <b dir="ltr">@Qalshammari</b></div>
      </div>
    </div>`;
}


function setExportBusy(busy){
  ['pdfBtn','imageBtn'].forEach(id=>{if($(id)) $(id).disabled=busy});
}

function isIOSDevice(){
  return /iPad|iPhone|iPod/.test(navigator.userAgent) ||
    (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
}

function clearNativeReportPrint(){
  document.body.classList.remove('print-top-trades-report');
  const stage=$('exportStage');
  if(stage) stage.innerHTML='';
  setExportBusy(false);
}

async function openNativePdfPrint(){
  const stage=$('exportStage');
  if(!stage) return;
  setExportBusy(true);
  showToast('جاري تجهيز صفحة أهم الصفقات PDF…');
  stage.innerHTML=buildShareTemplate(10,'nativePdfCapture');
  const target=$('nativePdfCapture');
  target?.classList.add('capture-mode');
  await waitForImages(target);
  // نحول التقرير إلى صورة واحدة بنفس أبعاده قبل الطباعة؛ هذا يمنع قص الجهة
  // اليسرى في Safari ويحافظ على نسبة التصميم كاملة داخل صفحة PDF.
  if(window.html2canvas && target){
    try{
      const canvas=await html2canvas(target,{
        scale:1.35,useCORS:true,allowTaint:false,
        backgroundColor:'#ffffff',logging:false,imageTimeout:8000
      });
      const reportImage=new Image();
      reportImage.id='nativePdfImage';
      reportImage.alt='Q Options report';
      reportImage.src=canvas.toDataURL('image/png');
      stage.innerHTML='';
      stage.appendChild(reportImage);
      await new Promise(resolve=>{
        if(reportImage.complete) return resolve();
        reportImage.onload=resolve;
        reportImage.onerror=resolve;
      });
    }catch(err){console.warn('Native PDF image fallback',err)}
  }
  document.body.classList.add('print-top-trades-report');

  const cleanup=()=>{
    window.removeEventListener('afterprint',cleanup);
    clearNativeReportPrint();
  };
  window.addEventListener('afterprint',cleanup,{once:true});
  setTimeout(()=>window.print(),260);
  // احتياط لـ Safari إذا لم يرسل afterprint بعد إغلاق نافذة الطباعة.
  setTimeout(()=>{
    if(document.body.classList.contains('print-top-trades-report')) cleanup();
  },120000);
}

async function exportPdf(){
  // على iPhone/iPad: نافذة الطباعة الأصلية أكثر ثباتاً، ومنها يمكن حفظ/مشاركة PDF.
  if(isIOSDevice()){
    await openNativePdfPrint();
    return;
  }

  // إذا لم تحمل مكتبات التصدير لأي سبب، لا يتعطل الزر: ننتقل مباشرة للطباعة.
  if(!window.html2canvas || !window.jspdf){
    await openNativePdfPrint();
    return;
  }

  setExportBusy(true);
  showToast('جاري تجهيز تقرير PDF…');
  let nativeFallback=false;
  try{
    const stage=$('exportStage');
    stage.innerHTML=buildPdfTemplate();
    const target=$('pdfCapture');
    await waitForImages(target);
    await new Promise(r=>setTimeout(r,150));

    const canvas=await html2canvas(target,{
      scale:1.75,
      useCORS:true,
      allowTaint:false,
      backgroundColor:'#f8f1e5',
      logging:false,
      imageTimeout:8000
    });
    const imgData=canvas.toDataURL('image/jpeg',0.94);
    const {jsPDF}=window.jspdf;
    const pageW=210;
    const pageH=pageW*canvas.height/canvas.width;
    const pdf=new jsPDF({orientation:'portrait',unit:'mm',format:[pageW,pageH],compress:true});
    pdf.addImage(imgData,'JPEG',0,0,pageW,pageH,undefined,'FAST');

    pdf.save(`Q-Options-Weekly-Report-${safeFileRange()}.pdf`);
    showToast('تم تجهيز تقرير PDF');
  }catch(err){
    console.error(err);
    nativeFallback=true;
    await openNativePdfPrint();
  }finally{
    if(!nativeFallback){
      $('exportStage').innerHTML='';
      setExportBusy(false);
    }
  }
}

let topTradesExportState = { dataUrl:'', blob:null, filename:'' };

function fitLivePreview(){
  const content=$('previewContent');
  const viewport=$('previewLiveViewport');
  const scaleBox=$('previewLiveScale');
  const card=$('liveShareCapture');
  if(!content || !viewport || !scaleBox || !card) return;

  const available=Math.max(280, content.getBoundingClientRect().width || 320);
  const cardWidth=REPORT_WIDTH;
  const cardHeight=Math.ceil(Math.max(card.scrollHeight,card.offsetHeight,card.getBoundingClientRect().height));
  const scale=Math.min(1, available/REPORT_WIDTH);

  scaleBox.style.transform=`translateX(-50%) scale(${scale})`;
  scaleBox.style.width=`${REPORT_WIDTH}px`;
  scaleBox.style.height=`${cardHeight}px`;
  viewport.style.height=`${Math.ceil(cardHeight*scale)}px`;
}

function showLivePreview(){
  const modal=$('previewModal');
  const content=$('previewContent');
  if(!modal || !content) return;

  topTradesExportState={dataUrl:'',blob:null,filename:''};
  content.innerHTML=`<div class="preview-live-viewport" id="previewLiveViewport"><div class="preview-live-scale" id="previewLiveScale">${buildShareTemplate(10,'liveShareCapture')}</div></div>`;
  $('liveShareCapture')?.classList.add('capture-mode');
  modal.hidden=false;
  document.body.classList.add('preview-open');

  requestAnimationFrame(()=>requestAnimationFrame(fitLivePreview));
  setTimeout(fitLivePreview,250);
  setTimeout(fitLivePreview,800);
}

function hidePreview(){
  const modal=$('previewModal');
  const content=$('previewContent');
  if(modal) modal.hidden=true;
  if(content) content.innerHTML='';
  document.body.classList.remove('preview-open');
  topTradesExportState={dataUrl:'',blob:null,filename:''};
}

function openTopTradesPreview(){
  showLivePreview();
  showToast('تم فتح أهم الصفقات');
}


async function shareOrDownloadBlob(blob,dataUrl,filename,iosWindow=null){
  try{
    if(blob && typeof File!=='undefined' && navigator.share){
      const file=new File([blob],filename,{type:'image/png'});
      if(!navigator.canShare || navigator.canShare({files:[file]})){
        await navigator.share({files:[file],title:'Q Options - أهم الصفقات'});
        if(iosWindow && !iosWindow.closed) iosWindow.close();
        return true;
      }
    }
  }catch(err){
    if(err?.name==='AbortError'){
      if(iosWindow && !iosWindow.closed) iosWindow.close();
      return true;
    }
    console.warn('Native share fallback:',err);
  }

  if(isIOSDevice()){
    const w=iosWindow && !iosWindow.closed ? iosWindow : window.open('', '_blank');
    if(w){
      w.document.open();
      w.document.write(`<!doctype html><html lang="ar" dir="rtl"><head><meta name="viewport" content="width=device-width,initial-scale=1"><title>Q Options - أهم الصفقات</title><style>body{margin:0;background:#111;font-family:Arial,sans-serif} .hint{position:sticky;top:0;z-index:2;background:#fff8e8;color:#4b3418;text-align:center;padding:12px;font-weight:700} img{display:block;width:100%;height:auto;margin:0 auto}</style></head><body><div class="hint">اضغطي مطولاً على الصورة ثم اختاري حفظ في الصور</div><img src="${dataUrl}" alt="Q Options Top Trades"></body></html>`);
      w.document.close();
      showToast('فتحت الصورة للحفظ — اضغطي عليها مطولاً');
      return true;
    }
  }

  if(blob){
    const url=URL.createObjectURL(blob);
    const a=document.createElement('a');
    a.href=url;
    a.download=filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),3000);
  }else{
    const a=document.createElement('a');
    a.href=dataUrl;
    a.download=filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
  }
  return true;
}

async function saveOrShareTopTrades(e){
  e?.preventDefault?.();
  if(!window.html2canvas){showToast('مكتبة حفظ الصورة لم يتم تحميلها');return}
  // لا نفتح نافذة انتظار على الآيفون؛ يتم الحفظ من المعاينة نفسها.
  const iosWindow=null;

  const btn=$('previewDownload');
  const oldText=btn?.textContent || 'حفظ الصورة';
  if(btn){btn.disabled=true;btn.textContent='جاري تجهيز الصورة…'}
  showToast('جاري تجهيز الصورة عالية الدقة…');

  try{
    const stage=$('exportStage');
    // نلتقط نسخة مستقلة بالحجم الأصلي، وليس المعاينة المصغّرة داخل الجوال.
    // التقاط liveShareCapture كان يرث transform من المعاينة ويضغط التقرير في الزاوية.
    stage.innerHTML=buildShareTemplate(10,'shareCapture');
    const target=$('shareCapture');
    if(!target) throw new Error('لم يتم العثور على صفحة الصفقات');

    // Safari كان يحسب عرض التقرير بعرض شاشة الهاتف رغم أن لوحة الحفظ أكبر.
    // نثبت العرض على العنصر نفسه قبل أن يأخذ html2canvas القياسات.
    stage.style.setProperty('width',`${REPORT_WIDTH}px`,'important');
    stage.style.setProperty('min-width',`${REPORT_WIDTH}px`,'important');
    stage.style.setProperty('max-width',`${REPORT_WIDTH}px`,'important');
    stage.style.setProperty('display','block','important');
    stage.style.setProperty('position','fixed','important');
    stage.style.setProperty('left','0','important');
    stage.style.setProperty('top','0','important');
    target.style.setProperty('width',`${REPORT_WIDTH}px`,'important');
    target.style.setProperty('min-width',`${REPORT_WIDTH}px`,'important');
    target.style.setProperty('max-width',`${REPORT_WIDTH}px`,'important');
    target.style.setProperty('display','block','important');
    target.style.setProperty('position','relative','important');
    target.style.setProperty('margin','0','important');
    target.style.setProperty('box-sizing','border-box','important');
    target.style.setProperty('flex','none','important');
    target.style.setProperty('transform','none','important');
    target.style.setProperty('zoom','1','important');
    target.classList.add('capture-mode');
    await Promise.race([waitForImages(target),new Promise(r=>setTimeout(r,1200))]);
    await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));

    const measuredWidth=Math.round(target.getBoundingClientRect().width);
    if(measuredWidth<REPORT_WIDTH-20){
      throw new Error(`عرض التقرير غير صحيح قبل الحفظ: ${measuredWidth}px`);
    }

    const captureWidth=REPORT_WIDTH;
    const captureHeight=Math.ceil(Math.max(
      target.scrollHeight,
      target.offsetHeight,
      target.getBoundingClientRect().height
    ));

    // إصلاح قص الصفقات في تقارير 4 أسابيع على Safari / iPhone.
    // المشكلة كانت أن الحد الأدنى 2.25x قد يجعل ارتفاع الـCanvas
    // أكبر من الحد الذي يستطيع Safari إنشاءه، فيُقص الجزء السفلي من التقرير.
    // نختار أعلى دقة ممكنة مع مراعاة عدد البكسلات والبعد الأقصى للـCanvas.
    const MAX_CANVAS_PIXELS = 24_000_000;
    const MAX_CANVAS_DIMENSION = 15_500;
    const MIN_EXPORT_SCALE = 1.25;
    const MAX_EXPORT_SCALE = 3;

    const pixelScale = Math.sqrt(
      MAX_CANVAS_PIXELS / (captureWidth * captureHeight)
    );
    const dimensionScale =
      MAX_CANVAS_DIMENSION / Math.max(captureWidth, captureHeight);

    const scale = Math.max(
      MIN_EXPORT_SCALE,
      Math.min(MAX_EXPORT_SCALE, pixelScale, dimensionScale)
    );

    const outputWidth = Math.ceil(captureWidth * scale);
    const outputHeight = Math.ceil(captureHeight * scale);

    console.info('Q Options image export', {
      captureWidth,
      captureHeight,
      scale,
      outputWidth,
      outputHeight
    });

    const canvas=await html2canvas(target,{
      scale,
      width:captureWidth,
      height:captureHeight,
      useCORS:true,
      allowTaint:false,
      backgroundColor:'#fffefa',
      logging:false,
      imageTimeout:1200,
      windowWidth:captureWidth,
      windowHeight:captureHeight,
      scrollX:0,
      scrollY:0,
      onclone:clonedDocument=>{
        clonedDocument.documentElement.style.setProperty('width',`${REPORT_WIDTH}px`,'important');
        clonedDocument.documentElement.style.setProperty('min-width',`${REPORT_WIDTH}px`,'important');
        clonedDocument.body.style.setProperty('width',`${REPORT_WIDTH}px`,'important');
        clonedDocument.body.style.setProperty('min-width',`${REPORT_WIDTH}px`,'important');
        clonedDocument.body.style.setProperty('margin','0','important');
        const clonedStage=clonedDocument.getElementById('exportStage');
        const clonedTarget=clonedDocument.getElementById('shareCapture');
        if(clonedStage){
          clonedStage.style.setProperty('left','0','important');
          clonedStage.style.setProperty('width',`${REPORT_WIDTH}px`,'important');
          clonedStage.style.setProperty('min-width',`${REPORT_WIDTH}px`,'important');
          clonedStage.style.setProperty('max-width',`${REPORT_WIDTH}px`,'important');
          clonedStage.style.setProperty('transform','none','important');
        }
        if(clonedTarget){
          clonedTarget.classList.add('capture-mode');
          clonedTarget.style.setProperty('width',`${REPORT_WIDTH}px`,'important');
          clonedTarget.style.setProperty('min-width',`${REPORT_WIDTH}px`,'important');
          clonedTarget.style.setProperty('max-width',`${REPORT_WIDTH}px`,'important');
          clonedTarget.style.setProperty('display','block','important');
          clonedTarget.style.setProperty('position','relative','important');
          clonedTarget.style.setProperty('margin','0','important');
          clonedTarget.style.setProperty('box-sizing','border-box','important');
          clonedTarget.style.setProperty('flex','none','important');
          clonedTarget.style.setProperty('transform','none','important');
          clonedTarget.style.setProperty('zoom','1','important');
        }
      }
    });

    if(!canvas.width || !canvas.height) throw new Error('تعذر إنشاء مساحة الصورة');
    const dataUrl=canvas.toDataURL('image/png');
    let blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/png'));
    if(!dataUrl) throw new Error('PNG generation failed');
    if(!blob){
      const binary=atob(dataUrl.split(',')[1]);
      const bytes=new Uint8Array(binary.length);
      for(let i=0;i<binary.length;i++) bytes[i]=binary.charCodeAt(i);
      blob=new Blob([bytes],{type:'image/png'});
    }
    const filename=`Q-Options-صفحة-الصفقات-${safeFileRange()}.png`;
    topTradesExportState={dataUrl,blob,filename};

    // نعرض النسخة النهائية داخل المعاينة أولاً؛ وهذا يضمن وجود طريقة
    // للحفظ بالضغط المطوّل حتى إذا منع Safari التنزيل أو المشاركة.
    const previewContent=$('previewContent');
    if(previewContent){
      previewContent.innerHTML=`<div class="saved-image-wrap"><div class="saved-image-hint">اضغط مطولًا على الصورة ثم اختر «حفظ في الصور» إذا لم تظهر نافذة المشاركة</div><img class="saved-trades-image" src="${dataUrl}" alt="صفحة الصفقات"></div>`;
    }
    if(!blob) throw new Error('تعذر إنشاء ملف الصورة');
    if(isIOSDevice()){
      showToast('تم تجهيز الصورة — اضغط عليها مطولًا للحفظ');
    }else{
      await shareOrDownloadBlob(blob,dataUrl,filename,iosWindow);
      showToast('تم حفظ الصورة');
    }
  }catch(err){
    console.error(err);
    showToast('تعذر الحفظ التلقائي — جرّب الضغط مطولًا على المعاينة');
  }finally{
    $('exportStage').innerHTML='';
    if(btn){btn.disabled=false;btn.textContent=oldText}
  }
}


let toastTimer;
function showToast(message){
  const el=$('toast');
  el.textContent=message;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer=setTimeout(()=>el.classList.remove('show'),2600);
}

function formatArabicDate(iso){
  if(!iso) return '';
  const [y,m,d]=iso.split('-');
  return `${d}/${m}/${y}`;
}

function updateManualWeekRange(){
  const from=$('fromDate').value || currentWeekRange().from;
  const to=$('toDate').value || currentWeekRange().to;
  $('manualWeekRange').textContent=`الفترة المحددة: ${formatArabicDate(from)} إلى ${formatArabicDate(to)}`;
}

function renderManualTrades(){
  const body=$('manualTradesBody');
  body.innerHTML=manualTrades.map((t,i)=>{
    const status=tradeStatusMeta(t);
    return `<tr><td>${escapeHtml(t.symbol)}</td><td>${escapeHtml(t.option)}</td><td>${escapeHtml(t.strike)}</td><td>${Number(t.buy).toFixed(2)}</td><td>${Number(t.sell).toFixed(2)}</td><td class="manual-result ${status.cls}">${money(t.profit)}</td><td class="manual-result ${status.cls}">${pct(t.pct)}</td><td><span class="manual-status ${status.cls}">${status.labelAr}</span></td><td>${escapeHtml(t.customStatus||'—')}</td><td>${escapeHtml(displayTradeNote(t.notes))}</td><td><button type="button" class="manual-edit" data-index="${i}">تعديل</button><button type="button" class="manual-delete" data-index="${i}">حذف</button></td></tr>`;
  }).join('');
  $('manualCount').textContent=`${manualTrades.length} صفقة`;
  $('manualEmpty').hidden=manualTrades.length>0;
}

async function exportManualTradesToExcel(){
  if(!manualTrades.length){showToast('لا توجد صفقات لتنزيلها');return}
  if(!window.ExcelJS){showToast('تعذر تحميل منسق Excel');return}
  try{
    const workbook=new ExcelJS.Workbook();
    workbook.creator='Q Options Tracker';
    workbook.created=new Date();
    const sheet=workbook.addWorksheet('الصفقات الموحدة',{views:[{rightToLeft:true,state:'frozen',ySplit:1}]});
    sheet.columns=[
      {header:'الشركة',key:'symbol',width:15},{header:'السترايك',key:'strike',width:13},
      {header:'سعر الشراء',key:'buy',width:15},{header:'سعر البيع',key:'sell',width:15},
      {header:'الخيار',key:'option',width:12},{header:'الربح',key:'profit',width:15},
      {header:'النسبة',key:'pct',width:14},{header:'الحالة',key:'status',width:14},{header:'Status',key:'customStatus',width:18},
      {header:'التاريخ',key:'date',width:16},{header:'الملاحظات',key:'notes',width:25}
    ];
    manualTrades.forEach(t=>{
      const status=tradeStatusMeta(t);
      sheet.addRow({symbol:t.symbol,strike:Number(t.strike)||t.strike,buy:Number(t.buy),sell:Number(t.sell),option:t.option,profit:Number(t.profit),pct:Number(t.pct)/100,status:status.labelAr,customStatus:t.customStatus||'',date:t.date||'',notes:displayTradeNote(t.notes)});
    });

    const gold='FFD9AE55',deepGold='FF8B5A12',cream='FFFFF9ED',white='FFFFFFFF';
    const thin={style:'thin',color:{argb:'FFD8BE87'}};
    const header=sheet.getRow(1);
    header.height=30;
    header.eachCell(cell=>{
      cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:gold}};
      cell.font={name:'Arial',size:12,bold:true,color:{argb:'FF3E2912'}};
      cell.alignment={horizontal:'center',vertical:'middle'};
      cell.border={top:thin,left:thin,bottom:{style:'medium',color:{argb:deepGold}},right:thin};
    });
    for(let r=2;r<=manualTrades.length+1;r++){
      const row=sheet.getRow(r);row.height=25;
      row.eachCell({includeEmpty:true},cell=>{
        cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:r%2===0?white:cream}};
        cell.font={name:'Arial',size:11,bold:true,color:{argb:'FF30261B'}};
        cell.alignment={horizontal:'center',vertical:'middle'};
        cell.border={top:thin,left:thin,bottom:thin,right:thin};
      });
      row.getCell(3).numFmt='$0.00';row.getCell(4).numFmt='$0.00';row.getCell(6).numFmt='$0.00';row.getCell(7).numFmt='0.00%';
      const state=tradeStatusMeta(manualTrades[r-2]);
      const stateColor=state.cls==='win'?'FF238247':state.cls==='stopped'?'FF138DA4':state.cls==='loss'?'FFC43C35':'FF30261B';
      [row.getCell(6),row.getCell(7),row.getCell(8)].forEach(cell=>{cell.font={name:'Arial',size:11,bold:true,color:{argb:stateColor}}});
    }
    sheet.autoFilter={from:'A1',to:'K1'};
    const weekRow=manualTrades.length+3;
    sheet.mergeCells(`A${weekRow}:K${weekRow}`);
    const weekFrom=$('fromDate').value || currentWeekRange().from;
    const weekTo=$('toDate').value || currentWeekRange().to;
    const weekCell=sheet.getCell(`A${weekRow}`);
    weekCell.value=`تاريخ الأسبوع: ${weekFrom} → ${weekTo}`;
    weekCell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFF2D99D'}};
    weekCell.font={name:'Arial',size:12,bold:true,color:{argb:'FF5E3C10'}};
    weekCell.alignment={horizontal:'center',vertical:'middle'};
    weekCell.border={top:{style:'medium',color:{argb:deepGold}},left:thin,bottom:{style:'medium',color:{argb:deepGold}},right:thin};
    sheet.getRow(weekRow).height=28;

    const buffer=await workbook.xlsx.writeBuffer();
    const blob=new Blob([buffer],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    const url=URL.createObjectURL(blob);
    const link=document.createElement('a');
    link.href=url;link.download=`Q-Options-Manual-${safeFileRange()}.xlsx`;
    document.body.appendChild(link);link.click();link.remove();
    setTimeout(()=>URL.revokeObjectURL(url),1500);
    showToast(`تم تنزيل ${manualTrades.length} صفقة في ملف Excel منسق`);
  }catch(err){
    console.error(err);
    showToast('تعذر إنشاء ملف Excel');
  }
}

function openManualEntry(){
  loadSelectedManualWeek();
  updateManualWeekRange();
  renderManualTrades();
  $('manualEntryPage').hidden=false;
  document.body.style.overflow='hidden';
  restoreManualDraft();
  setManualPageOpen(true);
}

function closeManualEntry(){
  saveManualDraft();
  saveActiveManualWeek();
  $('manualEntryPage').hidden=true;
  document.body.style.overflow='';
  setManualPageOpen(false);
}

function applyManualTrades(closePage=true){
  if(!manualTrades.length){showToast('أضف صفقة واحدة على الأقل');return false}
  importedWorkbookActive=true;
  saveActiveManualWeek();
  trades=storedTradesForSelectedRange().map(t=>({...t}));
  render();
  if(closePage) closeManualEntry();
  showToast('تم تحديث التقرير بالصفقات المدخلة');
  return true;
}

function resetManualEditor(){
  manualEditIndex=-1;
  $('manualTradeForm').reset();
  $('manualSubmit').textContent='إضافة الصفقة';
  $('manualCancelEdit').hidden=true;
  clearManualDraft();
}

function startManualEdit(index){
  const t=manualTrades[index];
  if(!t) return;
  manualEditIndex=index;
  $('manualSymbol').value=t.symbol;
  $('manualOption').value=String(t.option||'').toUpperCase();
  $('manualStrike').value=t.strike;
  $('manualBuy').value=t.buy;
  $('manualSell').value=t.sell;
  $('manualStatus').value=t.customStatus||'';
  $('manualNotes').value=t.notes||'';
  $('manualSubmit').textContent='حفظ التعديل';
  $('manualCancelEdit').hidden=false;
  $('manualTradeForm').scrollIntoView({behavior:'smooth',block:'start'});
  saveManualDraft();
}

$('excelFile').addEventListener('change',e=>{const f=e.target.files[0];if(f) handleFile(f)});
$('demoBtn').addEventListener('click',openManualEntry);
$('manualClose').addEventListener('click',closeManualEntry);
$('manualTradeForm').addEventListener('submit',e=>{
  e.preventDefault();
  if(!canEditLedger()){showToast('انتظري اكتمال نقل العقود أول مرة');return;}
  const buy=num($('manualBuy').value),sell=num($('manualSell').value);
  const original=manualEditIndex>=0?manualTrades[manualEditIndex]:null;
  const date=original?.date || $('fromDate').value || currentWeekRange().from;
  const updatedTrade={date,symbol:$('manualSymbol').value.trim().toUpperCase(),option:$('manualOption').value,strike:$('manualStrike').value,buy,sell,profit:(sell-buy)*100,pct:buy?(sell-buy)/buy*100:0,customStatus:$('manualStatus').value.trim(),notes:$('manualNotes').value.trim()};
  const wasEditing=manualEditIndex>=0;
  if(!changeUnifiedTrade(original,updatedTrade))return;
  render();
  resetManualEditor();
  renderManualTrades();
  $('manualSymbol').focus();
  showToast(wasEditing?'تم تعديل الصفقة — بانتظار تأكيد السحابة':'تمت إضافة الصفقة — بانتظار تأكيد السحابة');
});
$('manualTradesBody').addEventListener('click',e=>{
  const edit=e.target.closest('.manual-edit');
  if(edit){startManualEdit(Number(edit.dataset.index));return}
  const del=e.target.closest('.manual-delete');
  if(!del)return;
  const index=Number(del.dataset.index);
  const deletedTrade=manualTrades[index];
  if(!deletedTrade)return;
  if(!deleteManualTradeEverywhere(deletedTrade))return;
  manualTrades=storedTradesForSelectedRange();
  if(manualEditIndex===index) resetManualEditor();
  else if(manualEditIndex>index) manualEditIndex--;
  renderManualTrades();
  // تحديث التقرير فوراً بعد حذف الصفقة المختارة من السجل الموحد.
  trades=storedTradesForSelectedRange().map(t=>({...t}));
  importedWorkbookActive=trades.length>0;
  render();
});
$('manualCancelEdit').addEventListener('click',resetManualEditor);
$('manualTradeForm').addEventListener('input',saveManualDraft);
$('manualTradeForm').addEventListener('change',saveManualDraft);
$('manualApply').addEventListener('click',()=>applyManualTrades(true));
$('manualPdf').addEventListener('click',()=>{if(applyManualTrades(true)) exportPdf()});
$('manualImage').addEventListener('click',()=>{if(applyManualTrades(true)) openTopTradesPreview()});
$('manualExcel').addEventListener('click',exportManualTradesToExcel);
$('pdfBtn').addEventListener('click',exportPdf);
$('imageBtn').addEventListener('click',openTopTradesPreview);
$('previewClose')?.addEventListener('click',hidePreview);
$('previewDownload')?.addEventListener('click',saveOrShareTopTrades);
$('previewModal')?.addEventListener('click',e=>{ if(e.target.id==='previewModal') hidePreview(); });
window.addEventListener('resize',()=>{if(!$('previewModal')?.hidden) fitLivePreview()});
function handleSelectedWeekChange(){
  saveSelectedRange();
  loadSelectedManualWeek();
  const storedRangeTrades=storedTradesForSelectedRange();
  if(storedRangeTrades.length){
    importedWorkbookActive=true;
    trades=storedRangeTrades.map(t=>({...t}));
  }else{
    importedWorkbookActive=false;
    trades=[];
  }
  render();
}
$('fromDate').addEventListener('change',handleSelectedWeekChange);
$('toDate').addEventListener('change',handleSelectedWeekChange);
window.addEventListener('beforeunload',()=>{saveManualDraft()});

// استعادة النطاق المختار، أو الأسبوع الحالي في أول زيارة.
if(!restoreSelectedRange())setCurrentWeekRange();
saveSelectedRange();
repairManualWeekStorage();
activeManualWeekKey=selectedWeekKey();
manualTrades=storedTradesForSelectedRange();
const initialStoredRangeTrades=storedTradesForSelectedRange();
if(initialStoredRangeTrades.length){
  importedWorkbookActive=true;
  trades=initialStoredRangeTrades.map(t=>({...t}));
}else{
  // لا نعرض صفقات تجريبية عند عدم وجود بيانات محفوظة حقيقية.
  trades=[];
}
updateFooterClock();
setInterval(updateFooterClock,60000);
render();
try{if(localStorage.getItem(MANUAL_PAGE_OPEN_KEY)==='1') openManualEntry()}catch(_e){}
initSharedCloud();

// Q OPTIONS FINAL READY — live preview + iOS save
console.log('Q OPTIONS BUILD v7.1 LIVE PREVIEW');


// تنزيل جميع صفقات الفترة المختارة من معاينة التقرير.
async function exportReportTradesToExcel(){
  const data=getFilteredTrades();
  if(!data.length){showToast('لا توجد صفقات في الفترة المختارة');return}
  if(!window.ExcelJS){showToast('تعذر تحميل منسق Excel');return}
  const btn=$('previewExcel');
  if(btn) btn.disabled=true;
  try{
    const order={win:0,stopped:1,loss:2,flat:3,open:4};
    const rows=[...data].sort((a,b)=>(order[tradeOutcome(a)]??9)-(order[tradeOutcome(b)]??9)||(a.date||'').localeCompare(b.date||'')||String(a.symbol).localeCompare(String(b.symbol)));
    const workbook=new ExcelJS.Workbook();
    workbook.creator='Q Options';
    workbook.calcProperties.fullCalcOnLoad=true;
    const sheet=workbook.addWorksheet('تقرير الصفقات',{views:[{rightToLeft:true,state:'frozen',ySplit:6}],pageSetup:{orientation:'landscape',paperSize:9,fitToPage:true,fitToWidth:1,fitToHeight:0}});
    sheet.columns=[16,13,14,16,16,18,16,16,18,17,32].map(width=>({width}));
    const font={name:'Cairo',size:12,bold:true,color:{argb:'FF30261B'}};
    const border={style:'thin',color:{argb:'FFD8BE87'}};
    const band=(row,text)=>{sheet.mergeCells(`A${row}:K${row}`);const c=sheet.getCell(`A${row}`);c.value=text;c.font={...font,size:row===1?22:13};c.alignment={horizontal:'center',vertical:'middle',wrapText:true};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFF2D99D'}};sheet.getRow(row).height=row===1?44:30;};
    band(1,'Q OPTIONS — تقرير الصفقات');
    band(2,`الفترة: ${$('fromDate').value||'—'} → ${$('toDate').value||'—'}`);
    sheet.getCell('A4').value='الأرباح';
    sheet.mergeCells('B4:C4');
    sheet.getCell('E4').value='عدد الصفقات';sheet.getCell('F4').value=rows.length;
    sheet.getRow(4).height=34;
    const headers=['الرمز','الخيار','السترايك','سعر الشراء','سعر البيع','الربح','النسبة','الحالة','Status','التاريخ','الملاحظات'];
    headers.forEach((h,i)=>sheet.getCell(6,i+1).value=h);
    sheet.getRow(6).height=34;
    rows.forEach((t,i)=>{
      const n=i+7,open=tradeOutcome(t)==='open';
      const buy=Number(t.buy)||0,sell=open?null:Number(t.sell)||0;
      const profit=open?0:(sell-buy)*100;
      const row=sheet.getRow(n);
      row.values=[String(t.symbol||''),t.option||'',String(t.strike??''),buy,sell,
        {formula:`IF(OR(D${n}="",E${n}=""),"",(E${n}-D${n})*100)`,result:open?'':profit},
        {formula:`IF(OR(D${n}="",D${n}=0,E${n}=""),"",(E${n}-D${n})/D${n})`,result:open||!buy?'':(sell-buy)/buy},
        {formula:`IF(E${n}="","مفتوحة",IF(E${n}>D${n},"ربح",IF(AND(E${n}=0,D${n}>0),"خسارة",IF(E${n}<D${n},"موقوفة","انسحاب"))))`,result:({win:"ربح",loss:"خسارة",stopped:"موقوفة",open:"مفتوحة",flat:"انسحاب"})[tradeOutcome(t)]},
        String(t.customStatus||''),/^\d{4}-\d{2}-\d{2}$/.test(t.date||'')?new Date(t.date+'T00:00:00Z'):t.date||'',String(t.notes||'')];
      row.height=32;
      for(let c=1;c<=11;c++){
        const cell=row.getCell(c);
        cell.font={...font};cell.alignment={horizontal:'center',vertical:'middle',wrapText:true};
        cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:i%2?'FFF7F0E5':'FFFFFFFF'}};
        cell.border={top:border,bottom:border,left:border,right:border};
      }
      [4,5,6].forEach(c=>row.getCell(c).numFmt='"$"#,##0.00;−"$"#,##0.00');
      row.getCell(7).numFmt='0.00%;−0.00%';row.getCell(10).numFmt='yyyy-mm-dd';
    });
    const end=rows.length+6;
    sheet.getCell('B4').value={formula:`SUM(F7:F${end})`,result:rows.reduce((sum,t)=>sum+(tradeOutcome(t)==='open'?0:((Number(t.sell)||0)-(Number(t.buy)||0))*100),0)};
    sheet.getCell('B4').numFmt='"$"#,##0.00;−"$"#,##0.00';
    [4,6].forEach(n=>sheet.getRow(n).eachCell(cell=>{cell.font={...font,size:n===4?16:13};cell.alignment={horizontal:'center',vertical:'middle',wrapText:true};cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFF2D99D'}};cell.border={top:border,bottom:border,left:border,right:border};}));
    for(const [label,color] of [['ربح','FF238247'],['موقوفة','FF138DA4'],['خسارة','FFC43C35'],['مفتوحة','FFB48630']]){
      sheet.addConditionalFormatting({ref:`F7:H${end}`,rules:[{type:'expression',formulae:[`$H7="${label}"`],style:{font:{color:{argb:color},bold:true}}}]});
    }
    sheet.autoFilter=`A6:K${end}`;
    sheet.pageSetup.printTitlesRow='1:6';
    band(end+2,'الأرباح لكل عقد = (سعر البيع − سعر الشراء) × 100. إجمالي الأرباح يشمل خصم الخسائر.');
    const buffer=await workbook.xlsx.writeBuffer();
    const blob=new Blob([buffer],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    const url=URL.createObjectURL(blob),link=document.createElement('a');
    link.href=url;link.download=`Q-Options-Report-${safeFileRange()}.xlsx`;
    document.body.appendChild(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),10000);
    showToast(`تم تنزيل ${rows.length} صفقة بمعادلات الأرباح`);
  }catch(err){console.error(err);showToast('تعذر تنزيل تقرير Excel')}
  finally{if(btn)btn.disabled=false;}
}
function addReportExcelButton(){
  const imageButton=$('previewDownload');
  if(!imageButton || $('previewExcel'))return;
  stylePreviewActionButtons();
  const button=document.createElement('button');
  button.id='previewExcel';button.type='button';button.className=imageButton.className;button.textContent='تنزيل ملف إكسل';
  imageButton.insertAdjacentElement('afterend',button);
  const actions=imageButton.parentElement;
  actions.style.setProperty('display','flex');actions.style.setProperty('gap','10px');actions.style.setProperty('flex-wrap','wrap');actions.style.setProperty('justify-content','center');
  button.addEventListener('click',exportReportTradesToExcel);
}
addReportExcelButton();

function commitReportTradeChange(original,replacement){
  if(!changeUnifiedTrade(original,replacement))return false;
  renderManualTrades();render();showLivePreview();return true;
}

function openReportTradeEditor(trade){
  document.getElementById('reportTradeEditor')?.remove();
  const overlay=document.createElement('div');overlay.id='reportTradeEditor';
  overlay.style.cssText='position:fixed;inset:0;z-index:100000;background:#0008;display:grid;place-items:center;padding:16px;direction:rtl';
  overlay.innerHTML=`<form style="background:#fff9ed;color:#382b20;border:2px solid #cfaa62;border-radius:18px;padding:22px;width:min(440px,100%);max-height:85vh;overflow:auto;font-family:Cairo,Arial"><h3>تعديل الصفقة</h3>${[
    ['symbol','الرمز','text'],['strike','السترايك','text'],['buy','سعر الشراء','number'],['sell','سعر البيع (فارغ للمفتوحة)','number'],['date','التاريخ','date'],['status','Status','text'],['notes','الملاحظات','text']
  ].map(([key,label,type])=>`<label style="display:block;margin:10px 0">${label}<input name="${key}" type="${type}" ${type==='number'?'step="any" min="0"':''} ${key==='symbol'||key==='buy'?'required':''} value="${escapeHtml(key==='status'?trade.customStatus??'':trade[key]??'')}" style="display:block;box-sizing:border-box;width:100%;padding:10px;font:inherit"></label>`).join('')}<label>الخيار<select name="option" style="display:block;width:100%;padding:10px;font:inherit"><option value="Call">Call</option><option value="Put">Put</option></select></label><div style="display:flex;gap:12px;margin-top:18px"><button type="submit">حفظ التعديل</button><button type="button" id="reportEditCancel">إلغاء</button></div></form>`;
  document.body.appendChild(overlay);
  const form=overlay.querySelector('form');form.elements.option.value=String(trade.option||'').toLowerCase()==='put'?'Put':'Call';
  overlay.querySelector('#reportEditCancel').onclick=()=>overlay.remove();
  form.onsubmit=e=>{
    e.preventDefault();const fields=new FormData(form),buy=Number(fields.get('buy')),rawSell=String(fields.get('sell')).trim(),sell=rawSell===''?null:Number(rawSell);
    const updated={...trade,symbol:String(fields.get('symbol')).trim().toUpperCase(),strike:String(fields.get('strike')).trim(),buy,sell,date:String(fields.get('date')),option:String(fields.get('option')),customStatus:String(fields.get('status')||'').trim(),notes:String(fields.get('notes')),profit:sell===null?0:(sell-buy)*100,pct:sell===null||!buy?0:(sell-buy)/buy*100};
    if(commitReportTradeChange(trade,updated)){overlay.remove();showToast('تم حفظ التعديل وتحديث الأرباح');}
  };
}
$('previewContent')?.addEventListener('click',e=>{
  const button=e.target.closest('[data-report-edit],[data-report-delete]');if(!button)return;
  const signature=decodeURIComponent(button.dataset.reportEdit||button.dataset.reportDelete);
  const trade=trades.find(t=>tradeStorageSignature(t)===signature);if(!trade)return;
  if(button.hasAttribute('data-report-edit'))openReportTradeEditor(trade);
  else if(confirm(`حذف صفقة ${trade.symbol}؟`)&&commitReportTradeChange(trade,null)){showToast('تم حذف الصفقة وتحديث الأرباح');}
});
