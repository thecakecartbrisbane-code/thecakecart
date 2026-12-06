// Cake Cart v4.2 backend reference. Review against the existing Apps Script before deploying.
// Set Script Property CAKE_CART_SPREADSHEET_ID to the existing spreadsheet ID.
// Do not deploy a new public endpoint or change access settings without reviewing existing security.
const CC_SCHEMAS = {
  Orders: ['id','name','phone','source','date','time','type','flavour','theme','total','paid','status','delivery','reminder','notes','created','referenceImage'],
  Expenses: ['id','desc','cat','amount','date','recurring'],
  Packaging: ['id','type','size','qty']
};
function ccJson(value) { return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON); }
function ccId(value) { return String(value == null ? '' : value).replace(/^'/,'').trim(); }
function ccSheet(name) {
  if (!Object.prototype.hasOwnProperty.call(CC_SCHEMAS,name)) throw new Error('Unknown sheet');
  const id=PropertiesService.getScriptProperties().getProperty('CAKE_CART_SPREADSHEET_ID');
  if(!id) throw new Error('Missing spreadsheet ID configuration');
  const book=SpreadsheetApp.openById(id);
  let sheet=book.getSheetByName(name);
  if(!sheet && name==='Packaging') {
    sheet=book.insertSheet(name);
    sheet.getRange(1,1,1,CC_SCHEMAS[name].length).setValues([CC_SCHEMAS[name]]);
  }
  if(!sheet) throw new Error('Missing sheet '+name);
  if(sheet.getLastRow()<1) throw new Error('Missing headers in '+name);
  return sheet;
}
function ccRows(sheet,name) { return sheet.getRange(1,1,sheet.getLastRow(),CC_SCHEMAS[name].length).getDisplayValues(); }
function doGet(e) {
  const lock=LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const name=e.parameter.sheet, sheet=ccSheet(name), rows=ccRows(sheet,name);
    if(e.parameter.id !== undefined) {
      const data=rows.slice(1).find(row=>ccId(row[0])===ccId(e.parameter.id));
      return ccJson({ok:true,found:!!data,data:data||null});
    }
    return ccJson(rows);
  } catch(err) { return ccJson({ok:false,error:String(err.message)}); }
  finally { if(lock.hasLock()) lock.releaseLock(); }
}
function doPost(e) {
  const lock=LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body=JSON.parse(e.postData.contents), name=body.sheet;
    if(!['upsert','delete'].includes(body.action)) throw new Error('Unsupported action');
    const sheet=ccSheet(name), rows=ccRows(sheet,name);
    if(body.action==='upsert' && (!Array.isArray(body.data)||body.data.length!==CC_SCHEMAS[name].length)) throw new Error('Invalid record');
    const id=ccId(body.action==='delete'?body.id:body.data[0]);
    if(!id) throw new Error('Missing record ID');
    const matches=rows.slice(1).map((row,i)=>ccId(row[0])===id?i+2:0).filter(Boolean);
    if(matches.length>1) throw new Error('Duplicate ID; manual review required');
    if(body.action==='delete') { if(matches.length) sheet.deleteRow(matches[0]); }
    else {
      const values=body.data.map((value,i)=>{
        if(typeof value==='number') return value;
        const str=String(value==null?'':value);
        // Keep user-provided text from becoming executable spreadsheet formulas.
        return str.startsWith("'")?str:"'"+str;
      });
      sheet.getRange(matches[0]||sheet.getLastRow()+1,1,1,values.length).setValues([values]);
    }
    SpreadsheetApp.flush();
    return ccJson({ok:true,id});
  } catch(err) { return ccJson({ok:false,error:String(err.message)}); }
  finally { if(lock.hasLock()) lock.releaseLock(); }
}
