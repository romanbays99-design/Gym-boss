/**
 * Gym Boss: private workout writer. Install as a bound Apps Script in the
 * private training spreadsheet. Run setup once, then deploy as web app.
 * Public URL accepts authenticated set writes and today's private plan reads only.
 */
const TAB = 'Gym Boss Live Log';
const PLAN_TAB = 'Gym Boss Daily Plan';
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || !ss.getSheetByName(TAB)) throw new Error('Open the training sheet and add the Live Log tab first.');
  const p = PropertiesService.getScriptProperties();
  p.setProperty('SPREADSHEET_ID', ss.getId());
  if (!p.getProperty('SYNC_KEY')) p.setProperty('SYNC_KEY', (Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,''));
  console.log('Your private sync key: '+p.getProperty('SYNC_KEY'));
}
function rotateKey() {
  PropertiesService.getScriptProperties().setProperty('SYNC_KEY',(Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,''));
  console.log('New private key: '+PropertiesService.getScriptProperties().getProperty('SYNC_KEY'));
}
function json_(v) { return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return json_({ok:false,message:'Authenticated POST required.'}); }
function eq_(a,b) {
  if(typeof a!=='string'||typeof b!=='string'||a.length!==b.length)return false;
  let d=0;for(let i=0;i<a.length;i++)d|=a.charCodeAt(i)^b.charCodeAt(i);return d===0;
}
function identifier_(s){return typeof s==='string'&&/^[a-zA-Z0-9_-]{8,100}$/.test(s);}
function date_(s){return typeof s==='string'&&/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(s)&&Number.isFinite(Date.parse(s));}
function num_(v,min,max,integer){return typeof v==='number'&&Number.isFinite(v)&&v>=min&&v<=max&&(!integer||Number.isInteger(v));}
function planRows_(p,filter){
  const sh=SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID')).getSheetByName(PLAN_TAB);
  if(!sh)throw new Error('Plan tab missing');
  const last=sh.getLastRow();if(last<2)return [];
  return sh.getRange(2,1,last-1,14).getValues().filter(r=>filter(r)).map(r=>({
    date:r[0] instanceof Date?Utilities.formatDate(r[0],'Asia/Dubai','yyyy-MM-dd'):String(r[0]),
    planId:String(r[1]),title:String(r[2]),order:Number(r[3]),exercise:String(r[4]),setNo:Number(r[5]),totalSets:Number(r[6]),phase:String(r[7]),kg:Number(r[8]),reps:Number(r[9]),basis:String(r[10]),rest:Number(r[11]),cue:String(r[12]),art:String(r[13])
  }));
}
function checkedPlan_(rows){
  if(!rows.length||rows.length>100)throw new Error('Plan missing or too large');
  rows.sort((a,b)=>a.order-b.order||a.setNo-b.setNo);
  let order=0,count=0,name='',total=0;
  rows.forEach(r=>{
    if(!identifier_(r.planId)||! /^[A-Za-z][A-Za-z0-9 ()-]{0,79}$/.test(r.exercise)||!num_(r.order,1,100,true)||!num_(r.setNo,1,100,true)||!num_(r.totalSets,1,100,true)||!['warmup','work'].includes(r.phase)||!num_(r.kg,0,1000,false)||!num_(r.reps,1,100,true)||!num_(r.rest,0,600,true)||r.basis.length>150||r.cue.length>500||r.title.length>100||! /^[a-z0-9-]{0,80}$/.test(r.art)||r.planId!==rows[0].planId||r.title!==rows[0].title||r.date!==rows[0].date)throw new Error('Invalid plan row');
    if(r.order!==order){if(r.order!==order+1||(order&&count!==total))throw new Error('Missing exercise set');order=r.order;count=0;name=r.exercise;total=r.totalSets;}
    if(r.exercise!==name||r.totalSets!==total||r.setNo!==++count||count>total)throw new Error('Invalid set sequence');
  });
  if(count!==total)throw new Error('Incomplete plan');
  return rows;
}
function todayPlan_(p){
  const today=Utilities.formatDate(new Date(),'Asia/Dubai','yyyy-MM-dd');
  const rows=planRows_(p,r=>(r[0] instanceof Date?Utilities.formatDate(r[0],'Asia/Dubai','yyyy-MM-dd'):String(r[0]))===today);
  if(!rows.length)return {ok:true,date:today,plan:null};
  const sets=checkedPlan_(rows);
  return {ok:true,date:today,plan:{id:sets[0].planId,date:today,title:sets[0].title,sets:sets}};
}
function doPost(e) {
  let lock;
  try {
    if(!e||!e.postData||e.postData.contents.length>80000)return json_({ok:false,error:'Invalid request'});
    const req=JSON.parse(e.postData.contents), p=PropertiesService.getScriptProperties();
    const key=p.getProperty('SYNC_KEY');
    if(!key||!eq_(req.key,key))return json_({ok:false,error:'Authentication failed'});
    if(req.action==='ping')return json_({ok:true,ready:true,version:2});
    if(req.action==='plan')return json_(todayPlan_(p));
    if(req.action!=='sync'||!Array.isArray(req.events)||req.events.length<1||req.events.length>100)return json_({ok:false,error:'Invalid batch'});
    const plans={};
    const rows=req.events.map(x=>{
      if(!x||!identifier_(x.eventId)||!identifier_(x.sessionId)||!identifier_(x.setId)||!['TEST','LIVE'].includes(x.mode)||!['record','undo'].includes(x.action)||!num_(x.setNo,1,100,true)||typeof x.exercise!=='string'||! /^[A-Za-z][A-Za-z0-9 ()-]{0,79}$/.test(x.exercise)||!num_(x.targetKg,0,1000,false)||!num_(x.targetReps,0,100,true)||!['completed','skipped','undone'].includes(x.status)||!date_(x.time))throw new Error('Invalid event');
      if(x.action==='undo'&&x.status!=='undone'||x.action==='record'&&x.status==='undone')throw new Error('Invalid status');
      if(x.status==='completed'&&(!num_(x.kg,0,1000,false)||!num_(x.reps,0,100,true)))throw new Error('Invalid result');
      let details=['','','','',''];
      if(x.mode==='LIVE'){
        if(!identifier_(x.planId))throw new Error('Missing plan ID');
        if(!plans[x.planId])plans[x.planId]=checkedPlan_(planRows_(p,r=>String(r[1])===x.planId));
        const r=plans[x.planId][x.setNo-1];
        if(!r||r.exercise!==x.exercise||r.kg!==x.targetKg||r.reps!==x.targetReps)throw new Error('Set does not match private plan');
        details=[r.planId,r.order,r.phase,r.basis,r.setNo];
      }
      return [x.eventId,x.sessionId,x.mode,x.action,x.setId,x.setNo,x.exercise,x.targetKg,x.targetReps,x.status==='completed'?x.kg:'',x.status==='completed'?x.reps:'',x.status,x.time,new Date().toISOString(),...details];
    });
    lock=LockService.getScriptLock();lock.waitLock(15000);
    const sh=SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID')).getSheetByName(TAB);
    const last=sh.getLastRow();
    const existing=new Set(last>1?sh.getRange(2,1,last-1,1).getValues().map(r=>String(r[0])):[]);
    const append=[];rows.forEach(row=>{if(!existing.has(row[0])){append.push(row);existing.add(row[0]);}});
    if(append.length){if(last+append.length>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),Math.max(100,last+append.length-sh.getMaxRows()));sh.getRange(last+1,1,append.length,19).setValues(append);SpreadsheetApp.flush();}
    return json_({ok:true,ack:rows.map(r=>r[0])});
  } catch(err){return json_({ok:false,error:'Sync rejected or temporarily unavailable'});}
  finally{if(lock&&lock.hasLock())lock.releaseLock();}
}