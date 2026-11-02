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
function sendDiscord_(title,message,url){
  const webhook=PropertiesService.getScriptProperties().getProperty('DISCORD_WEBHOOK_URL');
  if(!webhook)throw new Error('DISCORD_NOT_CONFIGURED');
  const payload={username:'캐치볼 알림',embeds:[{title:title,description:message,url:url||'',color:899139,footer:{text:'공정한 티켓 양도 커뮤니티'},timestamp:new Date().toISOString()}]};
  const response=UrlFetchApp.fetch(webhook,{method:'post',contentType:'application/json',payload:JSON.stringify(payload),muteHttpExceptions:true});
  if(response.getResponseCode()<200||response.getResponseCode()>=300)throw new Error('DISCORD_SEND_FAILED');
  return true;
}
function testDiscordNotification(){return sendDiscord_('알림 연결 완료','새 티켓과 선양도 이벤트가 이 채널에 자동으로 도착합니다.');}
function json_(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
