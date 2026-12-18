// Optional: Google Sheet backup + live updates for the check-in app.
// 1. Make a new Google Sheet. Extensions > Apps Script. Paste this, Save.
// 2. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
// 3. Copy the web app link (ends in /exec) into the app's ☰ Settings > Google Sheet link, on every device.
function sheet_(){
  const ss=SpreadsheetApp.getActive();
  let sh=ss.getSheetByName('Scans');
  if(!sh){ sh=ss.insertSheet('Scans'); sh.appendRow(['Key','ID','Action','Time (ms)','Device','Time']); }
  return sh;
}
function doPost(e){
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sh=sheet_(); const data=JSON.parse(e.postData.contents||'{}');
    const have=new Set(sh.getRange(1,1,Math.max(sh.getLastRow(),1),1).getValues().map(r=>r[0]));
    const rows=[];
    (data.events||[]).forEach(ev=>{
      const k=ev.a+'|'+ev.v+'|'+ev.t+'|'+ev.d;
      if(!have.has(k)){ have.add(k); rows.push([k,ev.d,ev.a,ev.t,ev.v,new Date(Number(ev.t))]); }
    });
    if(rows.length) sh.getRange(sh.getLastRow()+1,1,rows.length,6).setValues(rows);
    return ContentService.createTextOutput(JSON.stringify({added:rows.length})).setMimeType(ContentService.MimeType.JSON);
  } finally { lock.releaseLock(); }
}
function doGet(){
  const sh=sheet_(); const n=sh.getLastRow();
  const vals=n>1?sh.getRange(2,1,n-1,5).getValues():[];
  const events=vals.map(r=>({d:r[1],a:r[2],t:Number(r[3]),v:String(r[4])}));
  return ContentService.createTextOutput(JSON.stringify({events})).setMimeType(ContentService.MimeType.JSON);
}
