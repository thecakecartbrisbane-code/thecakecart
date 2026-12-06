// Cake Cart LIVE backend v4.2. Deploy to the existing LIVE web app only.
const LIVE_SPREADSHEET_ID = '16973Q6a27Qwz9OV076gRIOR8m1BepY75bchQD_h_8lM';
const ALLOWED_SHEETS = {Orders:17, Expenses:6, Packaging:4};

function getSheet_(name) {
  if (!Object.prototype.hasOwnProperty.call(ALLOWED_SHEETS,name)) throw new Error('Invalid sheet: '+name);
  const ss=SpreadsheetApp.openById(LIVE_SPREADSHEET_ID);
  const sheet=ss.getSheetByName(name);
  if(!sheet) throw new Error('Sheet not found: '+name);
  return sheet;
}
function output_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function cleanId_(id) { return String(id==null?'':id).replace(/^'/,'').trim(); }
function findRow_(sheet,id) {
  const last=sheet.getLastRow(), target=cleanId_(id);
  if(!target||last<2) return -1;
  const rows=sheet.getRange(2,1,last-1,1).getDisplayValues();
  const matches=[];
  for(let i=0;i<rows.length;i++) if(cleanId_(rows[i][0])===target) matches.push(i+2);
  if(matches.length>1) throw new Error('Duplicate record ID: '+target);
  return matches.length?matches[0]:-1;
}
function readRows_(sheet,name,start,count) {
  const rows=sheet.getRange(start,1,count,ALLOWED_SHEETS[name]).getValues();
  const zone=sheet.getParent().getSpreadsheetTimeZone();
  const dates=name==='Orders'?[4,13]:name==='Expenses'?[4]:[];
  return rows.map(row=>row.map((value,i)=>{
    if(value instanceof Date) {
      if(dates.includes(i)) return Utilities.formatDate(value,zone,'yyyy-MM-dd');
      if(name==='Orders'&&i===5) return Utilities.formatDate(value,zone,'HH:mm');
      if(name==='Orders'&&i===15) return value.getTime();
    }
    return value;
  }));
}
function doGet(e) {
  try {
    const p=e&&e.parameter?e.parameter:{}, name=p.sheet, sheet=getSheet_(name);
    if(p.id!==undefined&&String(p.id).trim()!=='') {
      const id=cleanId_(p.id), row=findRow_(sheet,id);
      return output_({ok:true,found:row>0,id:id,data:row>0?readRows_(sheet,name,row,1)[0]:null});
    }
    return output_(sheet.getLastRow()?readRows_(sheet,name,1,sheet.getLastRow()):[]);
  } catch(error) { console.error('GET error:',error); return output_({ok:false,error:String(error.message||error)}); }
}
function writeRecord_(sheet,name,source) {
  if(!Array.isArray(source)) throw new Error('Upsert requires a data array');
  const width=ALLOWED_SHEETS[name], values=source.slice(0,width);
  while(values.length<width) values.push('');
  const id=cleanId_(values[0]);
  if(!id) throw new Error('Cannot save a record without an ID');
  if(name==='Packaging') {
    if(!['Box','Board'].includes(values[1])||!String(values[2]).trim()||values[3]===''||!Number.isInteger(Number(values[3]))||Number(values[3])<0) throw new Error('Invalid packaging record');
    values[3]=Number(values[3]);
  }
  values[0]="'"+id;
  // Preserve text identifiers, phone numbers, dates and user-entered text.
  for(let i=1;i<width;i++) if(typeof values[i]==='string'&&values[i]!==''&&!values[i].startsWith("'")) values[i]="'"+values[i];
  const existing=findRow_(sheet,id);
  sheet.getRange(existing>0?existing:Math.max(sheet.getLastRow()+1,2),1,1,width).setValues([values]);
  return {id:id,updated:existing>0};
}
function doPost(e) {
  let lock=null, locked=false;
  try {
    if(!e||!e.postData||!e.postData.contents) throw new Error('Missing POST data');
    const p=JSON.parse(e.postData.contents), name=p.sheet, action=p.action||'legacy';
    lock=LockService.getScriptLock(); lock.waitLock(20000); locked=true;
    const sheet=getSheet_(name);
    if(action==='upsert') {
      const result=writeRecord_(sheet,name,p.data); SpreadsheetApp.flush();
      return output_({ok:true,action:'upsert',id:result.id,updated:result.updated});
    }
    if(action==='delete') {
      const id=cleanId_(p.id); if(!id) throw new Error('Cannot delete without an ID');
      const row=findRow_(sheet,id); if(row>0) sheet.deleteRow(row);
      SpreadsheetApp.flush(); return output_({ok:true,action:'delete',id:id,deleted:row>0});
    }
    if(action==='legacy'&&name!=='Packaging') {
      if(!Array.isArray(p.data)) throw new Error('Legacy request requires data array');
      let added=0,updated=0;
      for(let i=0;i<p.data.length;i++) {
        const row=p.data[i]; if(!Array.isArray(row)||!cleanId_(row[0])||(i===0&&cleanId_(row[0]).toLowerCase()==='id')) continue;
        if(writeRecord_(sheet,name,row).updated) updated++; else added++;
      }
      SpreadsheetApp.flush(); return output_({ok:true,mode:'legacy',added:added,updated:updated});
    }
    throw new Error('Unsupported action: '+action);
  } catch(error) { console.error('POST error:',error); return output_({ok:false,error:String(error.message||error)}); }
  finally { if(locked&&lock) lock.releaseLock(); }
}
// Run once manually before deployment. Never clears or replaces any existing data.
function setupPackaging() {
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss=SpreadsheetApp.openById(LIVE_SPREADSHEET_ID);
    let sheet=ss.getSheetByName('Packaging');
    if(!sheet) sheet=ss.insertSheet('Packaging');
    if(sheet.getLastRow()===0) sheet.getRange(1,1,1,4).setValues([['id','type','size','qty']]);
    else if(JSON.stringify(sheet.getRange(1,1,1,4).getDisplayValues()[0])!==JSON.stringify(['id','type','size','qty'])) throw new Error('Existing Packaging headers differ; review before continuing');
    SpreadsheetApp.flush();
  } finally {lock.releaseLock();}
}
function testConnection() {
  ['Orders','Expenses','Packaging'].forEach(name=>console.log(name+' rows: '+getSheet_(name).getLastRow()));
  console.log('Connection successful.');
}
