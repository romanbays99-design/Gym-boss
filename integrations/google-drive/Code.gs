/**
 * Gym Boss: private workout writer. Install as a bound Apps Script in the
 * private training spreadsheet. Run setup once, then deploy as web app.
 * Public URL accepts authenticated writes only; never exposes sheet data.
 */
const TAB = 'Gym Boss Live Log';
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
function doPost(e) {
  let lock;
  try {
    if(!e||!e.postData||e.postData.contents.length>80000)return json_({ok:false,error:'Invalid request'});
    const req=JSON.parse(e.postData.contents), p=PropertiesService.getScriptProperties();
    const key=p.getProperty('SYNC_KEY');
    if(!key||!eq_(req.key,key))return json_({ok:false,error:'Authentication failed'});
    if(req.action==='ping')return json_({ok:true,ready:true});
    if(req.action!=='sync'||!Array.isArray(req.events)||req.events.length<1||req.events.length>100)return json_({ok:false,error:'Invalid batch'});
    const rows=req.events.map(x=>{
      if(!x||!identifier_(x.eventId)||!identifier_(x.sessionId)||!identifier_(x.setId)||x.mode!=='TEST'||!['record','undo'].includes(x.action)||!num_(x.setNo,1,100,true)||typeof x.exercise!=='string'||! /^[A-Za-z][A-Za-z0-9 ()-]{0,79}$/.test(x.exercise)||!num_(x.targetKg,0,1000,false)||!num_(x.targetReps,0,100,true)||!['completed','skipped','undone'].includes(x.status)||!date_(x.time))throw new Error('Invalid event');
      if(x.action==='undo'&&x.status!=='undone'||x.action==='record'&&x.status==='undone')throw new Error('Invalid status');
      if(x.status==='completed'&&(!num_(x.kg,0,1000,false)||!num_(x.reps,0,100,true)))throw new Error('Invalid result');
      return [x.eventId,x.sessionId,x.mode,x.action,x.setId,x.setNo,x.exercise,x.targetKg,x.targetReps,x.status==='completed'?x.kg:'',x.status==='completed'?x.reps:'',x.status,x.time,new Date().toISOString()];
    });
    lock=LockService.getScriptLock();lock.waitLock(15000);
    const sh=SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID')).getSheetByName(TAB);
    const last=sh.getLastRow();
    const existing=new Set(last>1?sh.getRange(2,1,last-1,1).getValues().map(r=>String(r[0])):[]);
    const append=[];rows.forEach(row=>{if(!existing.has(row[0])){append.push(row);existing.add(row[0]);}});
    if(append.length){if(last+append.length>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),Math.max(100,last+append.length-sh.getMaxRows()));sh.getRange(last+1,1,append.length,14).setValues(append);SpreadsheetApp.flush();}
    return json_({ok:true,ack:rows.map(r=>r[0])});
  } catch(err){return json_({ok:false,error:'Sync rejected or temporarily unavailable'});}
  finally{if(lock&&lock.hasLock())lock.releaseLock();}
}