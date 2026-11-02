const BOOK=SpreadsheetApp.getActive();
const TABLES={
  Members:['memberId','name','email','role','status','fairTemperature','give90d','take30d','trustScore','companionThisMonth','joinedAt'],
  Tickets:['ticketId','ownerId','game','gameDate','stadium','seat','qty','price','deadline','allocationType','earlyRule','earlyUntil','status','createdAt'],
  Requests:['requestId','ticketId','memberId','qty','forCompanion','companionRelation','scoreSnapshot','rank','status','createdAt'],
  Transactions:['transactionId','ticketId','giverId','receiverId','qty','price','status','completedAt'],
  AuditLog:['logId','actorId','action','entityType','entityId','reason','beforeJson','afterJson','createdAt'],
  Notifications:['notificationId','eventType','ticketId','message','channel','status','createdAt','sentAt']
};

function initializeCommunity(){
  setupSheets_();
  const props=PropertiesService.getScriptProperties();
  let adminKey=props.getProperty('ADMIN_KEY')||props.getProperty('COMMUNITY_KEY');
  if(!adminKey)adminKey=randomKey_('ADMIN');
  props.setProperty('ADMIN_KEY',adminKey);
  props.deleteProperty('COMMUNITY_KEY');
  if(!props.getProperty('MEMBER_KEY_MAP'))props.setProperty('MEMBER_KEY_MAP','{}');
  if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='processEarlyTransfers'))ScriptApp.newTrigger('processEarlyTransfers').timeBased().everyHours(1).create();
  console.log('ADMIN_KEY_LAST4='+adminKey.slice(-4));
  return {ready:true,adminKeyLast4:adminKey.slice(-4)};
}

function bootstrapOwner(){
  const email='kisunge@gmail.com',existing=read_('Members').find(x=>String(x.email).toLowerCase()===email&&x.status!=='withdrawn');
  if(existing){console.log('OWNER_EXISTS='+existing.memberId);return existing.memberId}
  const props=PropertiesService.getScriptProperties(),adminKey=props.getProperty('ADMIN_KEY');
  if(!adminKey)throw new Error('INITIALIZE_FIRST');
  const memberId='M-'+Utilities.getUuid().slice(0,8).toUpperCase(),memberKey=randomKey_('CB');
  const row={memberId,name:'운영자',email,role:'admin',status:'active',fairTemperature:100,give90d:0,take30d:0,trustScore:100,companionThisMonth:0,joinedAt:new Date()};
  appendObject_('Members',row);const map=memberKeyMap_();map[hash_(memberKey)]=memberId;saveMemberKeyMap_(map);
  appendAudit_('system','CREATE_OWNER','Members',memberId,'',{},safeMember_(row));console.log('OWNER_MEMBER_KEY='+memberKey);return memberKey;
}

function doGet(){return json_({ok:true,service:'catchball-member-api'})}

function doPost(e){
  let body={};
  try{body=JSON.parse(e&&e.postData&&e.postData.contents||'{}')}catch(_){return json_({ok:false,error:'invalid_json'})}
  const action=String(body.action||'');
  if(action==='createMember')return createMember_(body);
  if(action==='revokeMember')return revokeMember_(body);
  if(action==='testDiscord')return testDiscord_(body);
  const member=memberFromKey_(body.memberKey);
  if(!member)return json_({ok:false,error:'unauthorized'});
  if(action==='getMe')return json_({ok:true,data:safeMember_(member)});
  if(action==='listTickets')return json_({ok:true,data:read_('Tickets').filter(x=>x.status!=='deleted')});
  if(action==='listRequests')return json_({ok:true,data:read_('Requests').filter(x=>x.memberId===member.memberId)});
  if(action==='listMembers')return json_({ok:true,data:read_('Members').filter(x=>x.status==='active').map(safeMember_)});
  if(action==='createTicket')return createTicket_(body,member);
  if(action==='createRequest')return createRequest_(body,member);
  return json_({ok:false,error:'unknown_action'});
}

function createMember_(body){
  const admin=adminFromBody_(body);if(!admin)return json_({ok:false,error:'admin_unauthorized'});
  const name=String(body.name||'').trim(),email=String(body.email||'').trim().toLowerCase();
  if(!name||!email)return json_({ok:false,error:'name_email_required'});
  if(read_('Members').some(x=>String(x.email).toLowerCase()===email&&x.status!=='withdrawn'))return json_({ok:false,error:'email_exists'});
  const memberId='M-'+Utilities.getUuid().slice(0,8).toUpperCase(),memberKey=randomKey_('CB');
  const row={memberId,name,email,role:body.role==='admin'?'admin':'member',status:'active',fairTemperature:50,give90d:0,take30d:0,trustScore:50,companionThisMonth:0,joinedAt:new Date()};
  appendObject_('Members',row);
  const map=memberKeyMap_();map[hash_(memberKey)]=memberId;saveMemberKeyMap_(map);
  appendAudit_(admin.memberId||'admin','CREATE_MEMBER','Members',memberId,'',{},safeMember_(row));
  return json_({ok:true,data:{member:safeMember_(row),memberKey}});
}

function revokeMember_(body){
  const admin=adminFromBody_(body);if(!admin)return json_({ok:false,error:'admin_unauthorized'});
  const sheet=BOOK.getSheetByName('Members'),values=sheet.getDataRange().getValues(),h=headerMap_(values[0]||[]);let found=false;
  for(let i=1;i<values.length;i++)if(String(values[i][h.memberId])===String(body.memberId)){sheet.getRange(i+1,h.status+1).setValue('suspended');found=true;break}
  if(!found)return json_({ok:false,error:'member_not_found'});
  const map=memberKeyMap_();Object.keys(map).forEach(k=>{if(map[k]===body.memberId)delete map[k]});saveMemberKeyMap_(map);
  appendAudit_(admin.memberId||'admin','REVOKE_MEMBER','Members',body.memberId,String(body.reason||''),{},{});
  return json_({ok:true});
}

function createTicket_(body,member){
  const d=body.data||{};
  if(!d.game||!d.gameDate||!d.stadium||!d.seat||!d.qty||!d.price||!d.deadline)return json_({ok:false,error:'missing_fields'});
  const now=new Date(),earlyHours=Math.min(24,Math.max(2,Number(d.earlyHours||2)));
  const row={ticketId:'T-'+Utilities.getUuid().slice(0,8).toUpperCase(),ownerId:member.memberId,game:String(d.game),gameDate:new Date(d.gameDate),stadium:String(d.stadium),seat:String(d.seat),qty:Number(d.qty),price:Number(d.price),deadline:new Date(d.deadline),allocationType:d.allocationType==='early'?'early':d.allocationType==='companion'?'companion':'normal',earlyRule:d.allocationType==='early'?String(d.earlyRule||''):'',earlyUntil:d.allocationType==='early'?new Date(now.getTime()+earlyHours*3600000):'',status:'open',createdAt:now};
  appendObject_('Tickets',row);appendAudit_(member.memberId,'CREATE','Tickets',row.ticketId,'',{},row);queueNotification_('ticket_created',row.ticketId,'새 티켓: '+row.game);
  return json_({ok:true,data:row});
}

function createRequest_(body,member){
  const d=body.data||{};if(!d.ticketId)return json_({ok:false,error:'ticket_required'});
  if(read_('Requests').some(x=>x.ticketId===d.ticketId&&x.memberId===member.memberId&&x.status!=='cancelled'))return json_({ok:false,error:'already_requested'});
  const row={requestId:'R-'+Utilities.getUuid().slice(0,8).toUpperCase(),ticketId:String(d.ticketId),memberId:member.memberId,qty:Number(d.qty||1),forCompanion:Boolean(d.forCompanion),companionRelation:String(d.companionRelation||''),scoreSnapshot:Number(member.fairTemperature||50),rank:'',status:'pending',createdAt:new Date()};
  appendObject_('Requests',row);appendAudit_(member.memberId,'CREATE','Requests',row.requestId,'',{},row);
  return json_({ok:true,data:row});
}

function testDiscord_(body){if(!adminFromBody_(body))return json_({ok:false,error:'admin_unauthorized'});sendDiscord_('연결 테스트','캐치볼 디스코드 알림이 정상 연결됐습니다.');return json_({ok:true})}
function setupSheets_(){Object.keys(TABLES).forEach(n=>{const s=BOOK.getSheetByName(n)||BOOK.insertSheet(n);if(s.getLastRow()===0)s.appendRow(TABLES[n]);s.setFrozenRows(1)});BOOK.setSpreadsheetTimeZone('Asia/Seoul')}
function read_(name){const v=BOOK.getSheetByName(name).getDataRange().getDisplayValues(),h=v.shift()||TABLES[name];return v.filter(r=>r.some(Boolean)).map(r=>Object.fromEntries(h.map((x,i)=>[x,r[i]])))}
function appendObject_(name,obj){BOOK.getSheetByName(name).appendRow(TABLES[name].map(k=>obj[k]===undefined?'':obj[k]))}
function headerMap_(row){return Object.fromEntries(row.map((v,i)=>[String(v),i]))}
function safeMember_(m){return {memberId:m.memberId,name:m.name,role:m.role,status:m.status,fairTemperature:Number(m.fairTemperature||50),give90d:Number(m.give90d||0),take30d:Number(m.take30d||0),trustScore:Number(m.trustScore||50),companionThisMonth:Number(m.companionThisMonth||0)}}
function adminAuthorized_(key){return !!key&&String(key)===PropertiesService.getScriptProperties().getProperty('ADMIN_KEY')}
function adminFromBody_(body){const member=memberFromKey_(body.memberKey);if(member&&member.role==='admin')return member;return adminAuthorized_(body.adminKey)?{memberId:'admin'}:null}
function memberFromKey_(key){if(!key)return null;const memberId=memberKeyMap_()[hash_(String(key))];if(!memberId)return null;return read_('Members').find(x=>x.memberId===memberId&&x.status==='active')||null}
function memberKeyMap_(){try{return JSON.parse(PropertiesService.getScriptProperties().getProperty('MEMBER_KEY_MAP')||'{}')}catch(_){return {}}}
function saveMemberKeyMap_(map){PropertiesService.getScriptProperties().setProperty('MEMBER_KEY_MAP',JSON.stringify(map))}
function randomKey_(prefix){const raw=Utilities.getUuid().replace(/-/g,'').toUpperCase().slice(0,16);return prefix+'-'+raw.match(/.{1,4}/g).join('-')}
function hash_(value){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,value).map(b=>(b+256)%256).map(b=>b.toString(16).padStart(2,'0')).join('')}
function appendAudit_(actor,action,type,id,reason,before,after){appendObject_('AuditLog',{logId:Utilities.getUuid(),actorId:actor,action,entityType:type,entityId:id,reason,beforeJson:JSON.stringify(before||{}),afterJson:JSON.stringify(after||{}),createdAt:new Date()})}
function queueNotification_(eventType,ticketId,message){let status='queued',sentAt='';try{sendDiscord_(eventType,message);status='sent';sentAt=new Date()}catch(_){status='failed'}appendObject_('Notifications',{notificationId:Utilities.getUuid(),eventType,ticketId,message,channel:'discord',status,createdAt:new Date(),sentAt})}
function sendDiscord_(title,message){const w=PropertiesService.getScriptProperties().getProperty('DISCORD_WEBHOOK_URL');if(!w)throw new Error('DISCORD_NOT_CONFIGURED');const p={username:'캐치볼 알림',embeds:[{title,description:message,color:899139,footer:{text:'공정한 티켓 양도 커뮤니티'},timestamp:new Date().toISOString()}]};const r=UrlFetchApp.fetch(w,{method:'post',contentType:'application/json',payload:JSON.stringify(p),muteHttpExceptions:true});if(r.getResponseCode()<200||r.getResponseCode()>=300)throw new Error('DISCORD_SEND_FAILED')}
function processEarlyTransfers(){const s=BOOK.getSheetByName('Tickets'),v=s.getDataRange().getValues();if(v.length<2)return;const h=headerMap_(v[0]),now=new Date();for(let i=1;i<v.length;i++){const r=v[i];if(r[h.allocationType]==='early'&&r[h.status]==='open'&&r[h.earlyUntil]&&new Date(r[h.earlyUntil])<=now){s.getRange(i+1,h.allocationType+1).setValue('normal');queueNotification_('early_ended',r[h.ticketId],'선양도 종료: '+r[h.game]+' 티켓이 전체 공개됐어요.')}}}
function json_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
