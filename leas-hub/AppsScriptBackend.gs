/**
 * Lea's Hub private fitness database gateway.
 * Install as the bound Apps Script of the fitness database only.
 * Never put the connection key or spreadsheet ID in public source code.
 */
const LEA_MAX_SESSIONS = 50;
const LEA_HISTORY = 'Workout History';
const LEA_RECORDS = 'Set Records';

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Lea's Hub")
    .addItem('Create / rotate connection key', 'setupLeasHub').addToUi();
}

function setupLeasHub() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || !ss.getSheetByName(LEA_HISTORY) || !ss.getSheetByName(LEA_RECORDS)) {
    throw new Error('Open the Lea’s Hub fitness database first.');
  }
  const key = Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'');
  const props = PropertiesService.getScriptProperties();
  props.setProperties({LEA_SHEET_ID:ss.getId(),LEA_KEY_HASH:leaHash_(key)});
  const html=HtmlService.createHtmlOutput('<p>Copy this private key into Fitness → History → Google Sheets in Lea’s Hub.</p><input aria-label="Connection key" readonly style="width:95%;font-size:14px" value="'+key+'" onclick="this.select()"><p><button onclick="var i=document.querySelector(\'input\');i.select();try{document.execCommand(\'copy\');}catch(e){}">Copy key</button></p><p>Rotating the key disables previous keys. Keep it private.</p>').setWidth(450).setHeight(200);
  SpreadsheetApp.getUi().showModalDialog(html,'Lea’s Hub connection key');
}

function doGet() {
  return leaJson_({ok:false,error:'Use the authenticated connection in Lea’s Hub.'});
}

function doPost(e) {
  try {
    const body=e && e.postData && e.postData.contents;
    if (typeof body !== 'string' || body.length>750000) return leaJson_({ok:false,error:'Invalid request.'});
    const q=JSON.parse(body);
    const props=PropertiesService.getScriptProperties();
    const expected=props.getProperty('LEA_KEY_HASH');
    const sheetId=props.getProperty('LEA_SHEET_ID');
    if (!expected || !sheetId || typeof q.key!=='string' || !/^[a-f0-9]{64}$/i.test(q.key) || !leaEqual_(leaHash_(q.key),expected)) {
      return leaJson_({ok:false,error:'Connection key invalid or not configured.'});
    }
    if (q.action !== 'sync') return leaJson_({ok:false,error:'Invalid action.'});
    if (!Array.isArray(q.sessions) || q.sessions.length>LEA_MAX_SESSIONS) return leaJson_({ok:false,error:'Invalid session batch.'});
    const incoming=q.sessions.map(leaValidate_);
    if (new Set(incoming.map(h=>h.id)).size!==incoming.length) return leaJson_({ok:false,error:'Duplicate session IDs in batch.'});
    const lock=LockService.getScriptLock();
    if (!lock.tryLock(20000)) return leaJson_({ok:false,error:'Database busy. Try again.'});
    try {
      const ss=SpreadsheetApp.openById(sheetId);
      const sessions=ss.getSheetByName(LEA_HISTORY), records=ss.getSheetByName(LEA_RECORDS);
      if (!sessions || !records) throw Error('Missing database tabs.');
      const sessionRows=leaRows_(sessions,6), recordRows=leaRows_(records,8);
      const seen=new Set(sessionRows.map(r=>String(r[0])));
      const setKeys=new Set(recordRows.map(r=>leaRecordKey_(r[0],r[2],r[3])));
      const insertSessions=[], insertRecords=[];
      incoming.forEach(h=>{
        if (seen.has(h.id)) return;
        h.records.forEach(r=>{
          const k=leaRecordKey_(h.id,r[0],r[1]);
          if (!setKeys.has(k)) {
            insertRecords.push([h.id,h.date,leaSafe_(r[0]),r[1],r[2]??'',r[3]??'',r[4]??'',r[5]]);
            setKeys.add(k);
          }
        });
        insertSessions.push([h.id,h.date,leaSafe_(h.name),h.done,h.total,'']);
        seen.add(h.id);
      });
      // Write sets first. If a subsequent session append fails, the set keys
      // make the retry safe and prevent duplicate records.
      leaAppend_(records,insertRecords,8);
      leaAppend_(sessions,insertSessions,6);
      SpreadsheetApp.flush();
      const allSessions=leaRows_(sessions,6), allRecords=leaRows_(records,8);
      const byId={};
      allRecords.forEach(r=>{
        const id=String(r[0]); if (!byId[id]) byId[id]=[];
        byId[id].push([String(r[2]),Number(r[3]),leaNullable_(r[4]),leaNullable_(r[5]),leaNullable_(r[6]),r[7]===true || String(r[7]).toLowerCase()==='true']);
      });
      const history=allSessions.filter(r=>/^[a-f0-9-]{36}$/i.test(String(r[0]))).map(r=>({
        id:String(r[0]),date:leaDate_(r[1]),name:String(r[2]),done:Number(r[3]),total:Number(r[4]),records:byId[String(r[0])]||[]
      }));
      return leaJson_({ok:true,added:insertSessions.length,history:history});
    } finally {lock.releaseLock();}
  } catch (err) {
    return leaJson_({ok:false,error:'Request or database operation failed. Check the database tabs and retry.'});
  }
}

function leaRows_(sheet,n) {
  const last=sheet.getLastRow();
  if(last<6)return [];
  return sheet.getRange(6,2,last-5,n).getValues().filter(r=>r[0]!=='');
}
function leaAppend_(sheet,rows,n) {
  if(!rows.length)return;
  const start=Math.max(6,sheet.getLastRow()+1),end=start+rows.length-1;
  if(end>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),end-sheet.getMaxRows());
  // Keep IDs and date strings unambiguous; data stays in the existing schema.
  sheet.getRange(start,2,rows.length,2).setNumberFormat('@');
  sheet.getRange(start,2,rows.length,n).setValues(rows);
}
function leaValidate_(h) {
  if (!h || typeof h.id!=='string' || !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(h.id) ||
      typeof h.date!=='string' || !/^\d{4}-\d{2}-\d{2}$/.test(h.date) ||
      !leaName_(h.name) || !Array.isArray(h.records) || h.records.length<1 || h.records.length>100) throw Error('Invalid session.');
  const records=h.records.map(r=>{
    if(!Array.isArray(r)||r.length!==6||!leaName_(r[0])||!Number.isInteger(r[1])||r[1]<1||r[1]>100||
       ![r[2],r[3],r[4]].every(v=>v===null||typeof v==='number'&&Number.isFinite(v)&&v>=0&&v<=10000)||
       typeof r[5]!=='boolean')throw Error('Invalid set.');
    return r;
  });
  if(new Set(records.map(r=>r[0]+'|'+r[1])).size!==records.length)throw Error('Repeated set.');
  const done=records.filter(r=>r[5]).length;
  if(done<1 || h.done!==done || h.total!==records.length)throw Error('Session totals do not match.');
  return {id:h.id,date:h.date,name:h.name,done:done,total:records.length,records:records};
}
function leaName_(v){return typeof v==='string'&&v.length>=1&&v.length<=100&&!/^[=+\-@]/.test(v);}
function leaSafe_(v){return /^[=+\-@]/.test(v)?"'"+v:v;}
function leaNullable_(v){return v===''||v===null?null:Number(v);}
function leaDate_(v){return v instanceof Date?Utilities.formatDate(v,'Asia/Kuala_Lumpur','yyyy-MM-dd'):String(v);}
function leaRecordKey_(id,name,set){return String(id)+'|'+String(name)+'|'+String(set);}
function leaHash_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s).map(x=>(x&255).toString(16).padStart(2,'0')).join('');}
function leaEqual_(a,b){if(a.length!==b.length)return false;let diff=0;for(let i=0;i<a.length;i++)diff|=a.charCodeAt(i)^b.charCodeAt(i);return diff===0;}
function leaJson_(value){return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);}
