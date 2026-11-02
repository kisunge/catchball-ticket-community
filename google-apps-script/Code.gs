const BOOK = SpreadsheetApp.getActive();
const TABLES = {
  Members: ['memberId','name','email','role','status','give90d','take30d','trustScore','companionThisMonth','joinedAt'],
  Tickets: ['ticketId','ownerId','game','gameDate','stadium','seat','qty','price','deadline','allocationType','earlyRule','earlyUntil','status','createdAt'],
  Requests: ['requestId','ticketId','memberId','qty','forCompanion','companionRelation','scoreSnapshot','rank','status','createdAt'],
  Transactions: ['transactionId','ticketId','giverId','receiverId','qty','price','status','completedAt'],
  AuditLog: ['logId','actorId','action','entityType','entityId','reason','beforeJson','afterJson','createdAt'],
  Notifications: ['notificationId','eventType','ticketId','message','channel','status','createdAt','sentAt']
};
function setupSheets(){Object.keys(TABLES).forEach(name=>{let s=BOOK.getSheetByName(name)||BOOK.insertSheet(name);if(s.getLastRow()===0)s.appendRow(TABLES[name]);s.setFrozenRows(1);});}
function doGet(e){setupSheets();return json_({ok:true,data:read_(e.parameter.table||'Tickets')});}
function doPost(e){setupSheets();const body=JSON.parse(e.postData.contents||'{}');if(!TABLES[body.table])return json_({ok:false,error:'unknown_table'});const row=TABLES[body.table].map(k=>body.data?.[k]??'');BOOK.getSheetByName(body.table).appendRow(row);appendAudit_(body);return json_({ok:true});}
function read_(name){if(!TABLES[name])throw new Error('unknown_table');const values=BOOK.getSheetByName(name).getDataRange().getDisplayValues();const heads=values.shift()||TABLES[name];return values.filter(r=>r.some(Boolean)).map(r=>Object.fromEntries(heads.map((h,i)=>[h,r[i]])));}
function appendAudit_(body){if(body.table==='AuditLog')return;BOOK.getSheetByName('AuditLog').appendRow([Utilities.getUuid(),body.actorId||'web','CREATE',body.table,body.data?.ticketId||body.data?.requestId||'',body.reason||'','',JSON.stringify(body.data||{}),new Date()]);}
function json_(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
