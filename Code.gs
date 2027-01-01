// 靠北衛道投稿系統後端（Google 試算表）
// 使用方式：貼到 Apps Script 後，部署 > 管理部署作業 > 編輯 > 版本選「新版本」> 部署
// 執行身分：我；存取權：所有人。網址結尾 /exec 不要換，前台已寫死這個網址。

var DEFAULTS = {
  siteTitle:'靠北衛道', subtitle:'匿名投稿｜校園大小事都在這裡', systemTitle:'靠北衛道｜投稿系統',
  openGeneral:'1',openExternal:'1',openClub:'1',openTakedown:'1',
  pausedGeneral:'目前暫停開放',pausedExternal:'目前暫停開放',pausedClub:'目前暫停開放',pausedTakedown:'目前暫停開放',
  scheduleOpen:'',scheduleClose:'',
  greetSubmitted:'您好，我們已收到您的投稿，感謝您的分享。',
  greetTakedownSubmitted:'您好，我們已收到您的下架申請。',
  greetApproved:'您好，您的投稿已通過審核。',
  greetRejected:'您好，感謝您的投稿，以下是本次審核結果。',
  greetSupplement:'您好，您的社團宣傳還需要補充一些資料。',
  greetTakedownResult:'您好，以下是您的下架申請審核結果。',
  rejectReasons:'內容涉及人身攻擊\n資訊不足無法查證\n重複投稿\n不符合版規\n其他',
  supplementOptions:'活動時間\n活動地點\n報名連結\n海報圖片\n聯絡方式\n其他',
  emailSignature:'靠北衛道 管理團隊 敬上'
};
var SEED = [
 ['category','校園日常','','{"emoji":"👀"}',1],['category','校園大小事','','{"emoji":"📣"}',2],
 ['category','感情','','{"emoji":"💘"}',3],['category','其他','','{"emoji":"🔥"}',4],
 ['category','幹話／迷因','','{"emoji":"🤣"}',5],['category','靠北','','{"emoji":"😂"}',6],
 ['category','老師／課程','','{"emoji":"🏫"}',7],['category','遺失物協尋','','{"emoji":"🔍"}',8],
 ['school','其他學校','','{}',99],
 ['announcement','投稿系統開放中','歡迎使用靠北衛道投稿系統。一般投稿限衛道校內同學，非衛道人投稿、社團活動宣傳與下架申請也已開放。送出前請先閱讀投稿規範。','{"pinned":"1"}',1],
 ['qa','投稿後多久會審核？','小編會依送出順序審核，忙碌時可能需要多一點時間，請耐心等候，不要重複投稿同一篇。','{"category":"投稿"}',1],
 ['qa','可以匿名投稿嗎？','暱稱與寄送對象都是選填，沒填暱稱會顯示「匿名」。','{"category":"投稿"}',2],
 ['qa','想下架已發布的投稿怎麼辦？','請使用「下架申請」，填寫涉及投稿描述與原因，小編審核後處理。','{"category":"下架"}',3],
 ['doc','免責聲明','投稿內容由投稿者自行負責，不代表靠北衛道立場。如內容涉及不實或侵權，管理團隊得不予發布或下架處理。此文件內容可在後台編輯。','{"requiredFor":"post"}',1],
 ['doc','投稿規範','請勿人身攻擊、散布不實資訊或公開他人個人資料。重複投稿、資訊不足無法查證者，管理團隊得駁回。此文件內容可在後台編輯。','{"requiredFor":"post"}',2],
 ['doc','下架申請規範','申請時請完整填寫涉及投稿描述與原因，並提供可聯繫的 Email。資料不完整者可能無法受理。此文件內容可在後台編輯。','{"requiredFor":"takedown"}',3],
 ['doc','下架規範','為保護雙方權益，下架申請並非絕對通過。審核期間貼文不會先行隱藏，通過後才會下架。此文件內容可在後台編輯。','{"requiredFor":"takedown"}',4]
];

function sheet_(name){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if(!sh){ sh = ss.insertSheet(name); sh.appendRow(['id','code','data','updatedAt']); }
  return sh;
}
function readAll_(name){
  var sh = sheet_(name), v = sh.getDataRange().getValues(), out = [];
  for(var i=1;i<v.length;i++){ if(!v[i][2]) continue; try{ var o=JSON.parse(v[i][2]); o._row=i+1; out.push(o);}catch(e){} }
  return out;
}
function save_(name,obj){
  var sh = sheet_(name);
  var copy = {}; for(var k in obj) if(k!=='_row') copy[k]=obj[k];
  if(obj._row){ sh.getRange(obj._row,1,1,4).setValues([[obj.id||'',obj.code||'',JSON.stringify(copy),new Date()]]); }
  else { sh.appendRow([obj.id||'',obj.code||'',JSON.stringify(copy),new Date()]); obj._row = sh.getLastRow(); }
  return obj;
}
function remove_(name,id){
  var all = readAll_(name);
  for(var i=0;i<all.length;i++) if(all[i].id===id){ sheet_(name).deleteRow(all[i]._row); return true; }
  return false;
}
function nextId_(name){ var all=readAll_(name),m=0; all.forEach(function(o){ if(o.id>m)m=o.id; }); return m+1; }
function stamp_(){ return Utilities.formatDate(new Date(),'Asia/Taipei','yyyyMMdd'); }
function now_(){ return Utilities.formatDate(new Date(),'Asia/Taipei',"yyyy-MM-dd'T'HH:mm:ss'+08:00'"); }
function queryCode_(){
  var a='ABCDEFGHJKMNPQRSTUVWXYZ23456789',s='';
  for(var i=0;i<8;i++) s+=a.charAt(Math.floor(Math.random()*a.length));
  return s.slice(0,4)+'-'+s.slice(4);
}
function seqCode_(name,prefix){
  var all=readAll_(name),n=0;
  all.forEach(function(o){ if(o.code && o.code.indexOf(prefix)===0) n++; });
  return prefix + ('00'+(n+1)).slice(-Math.max(3,String(n+1).length));
}
function log_(name,action,detail){
  try{ sheet_(name).appendRow([nextId_(name),action,JSON.stringify({action:action,detail:detail,createdAt:now_()}),new Date()]); }catch(e){}
}
function mail_(to,subject,body,code){
  if(!to) return;
  try{
    MailApp.sendEmail({to:to,subject:'【靠北衛道】'+subject+'｜'+code,name:'靠北衛道｜投稿系統',
      body:body+'\n\n此信件由系統自動寄出，請勿直接回覆。\n如需聯繫，請私訊官方 Instagram。\n\n靠北衛道 管理團隊 敬上'});
    log_('郵件寄出紀錄','寄出',code+'｜'+to+'｜'+subject);
  }catch(e){ log_('郵件寄出紀錄','寄出失敗',code+'｜'+to+'｜'+e); }
}
function pub_(o){ var c={}; for(var k in o) if(k!=='_row'&&k!=='queryCodeHash') c[k]=o[k]; return c; }

function doGet(){ return out_({data:{ok:true}}); }
function doPost(e){
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    var req = JSON.parse(e.postData.contents);
    return out_({data: handle_(req.action, req.input||{})});
  }catch(err){ return out_({error:String(err && err.message || err)}); }
  finally{ lock.releaseLock(); }
}
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle_(action,input){
  if(action==='bootstrap'){
    var items = readAll_('items');
    if(!items.length){
      SEED.forEach(function(s,i){ save_('items',{id:i+1,kind:s[0],title:s[1],body:s[2],extra:JSON.parse(s[3]),sort:s[4],createdAt:now_()}); });
      items = readAll_('items');
    }
    var settings = {}; for(var k in DEFAULTS) settings[k]=DEFAULTS[k];
    readAll_('settings').forEach(function(o){ settings[o.key]=o.value; });
    return {items:items.map(pub_),settings:settings,isOwner:true};
  }
  if(action==='createUpload') return {token:'pending',size:input.size,contentType:input.contentType};
  if(action==='uploadAttachment'){
    var blob = Utilities.newBlob(Utilities.base64Decode(input.base64), input.contentType, 'attachment-'+Date.now());
    var file = DriveApp.createFile(blob);
    return {token:file.getId()};
  }
  if(action==='submitPost'){
    var code = seqCode_('submissions','KBWD-'+stamp_()+'-'), qc = queryCode_();
    var sub = {id:nextId_('submissions'),code:code,type:input.type,category:input.category||'',content:input.content||'',
      target:input.target||'',nickname:input.nickname||'',email:input.email||'',school:input.school||'',identity:input.identity||'',
      clubName:input.clubName||'',title:input.title||'',startDate:input.startDate||'',endDate:input.endDate||'',clubLink:input.clubLink||'',
      status:'pending',rejectReason:'',adminNote:'',supplementItems:[],attachmentName:input.attachmentName||'',
      attachmentType:input.attachmentType||'',hasAttachment:!!(input.receipt&&input.receipt.token&&input.receipt.token!=='pending'),
      attachmentId:(input.receipt&&input.receipt.token)||'',createdAt:now_(),reviewedAt:'',queryCode:qc};
    save_('submissions',sub);
    log_('使用紀錄','投稿送出',code+'｜'+sub.type);
    mail_(sub.email,'已收到您的投稿','您好，我們已收到您的投稿，感謝您的分享。\n\n投稿編號：'+code+'\n查詢碼：'+qc+'\n\n請保存編號與查詢碼，可在投稿查詢查看進度。',code);
    return pub_(sub);
  }
  if(action==='submitTakedown'){
    var code2 = seqCode_('takedowns','KBWD-TD-'+stamp_()+'-'), qc2 = queryCode_();
    var td = {id:nextId_('takedowns'),code:code2,postType:input.postType,email:input.email,reason:input.reason,
      identity:input.identity,name:input.name,description:input.description,status:'pending',rejectReason:'',adminNote:'',
      attachmentName:input.attachmentName||'',hasAttachment:!!(input.receipt&&input.receipt.token&&input.receipt.token!=='pending'),
      attachmentId:(input.receipt&&input.receipt.token)||'',createdAt:now_(),reviewedAt:'',queryCode:qc2};
    save_('takedowns',td);
    log_('使用紀錄','下架申請送出',code2);
    mail_(td.email,'已收到您的下架申請','您好，我們已收到您的下架申請。\n\n申請編號：'+code2+'\n查詢碼：'+qc2,code2);
    return pub_(td);
  }
  if(action==='queryProgress'){
    var code3=String(input.code||'').toUpperCase(), qc3=String(input.queryCode||'').toUpperCase();
    var all=readAll_('submissions').concat(readAll_('takedowns'));
    for(var i=0;i<all.length;i++){ var o=all[i];
      if(o.code===code3 && String(o.queryCode||'').toUpperCase()===qc3){
        return {found:true,code:o.code,kind:o.type||'takedown',status:o.status,category:o.category||o.title||o.postType||'',
          createdAt:o.createdAt,reviewedAt:o.reviewedAt||'',rejectReason:o.rejectReason||'',adminNote:o.adminNote||'',
          supplementItems:o.supplementItems||[]};
      } }
    return {found:false,code:'',kind:'',status:'',category:'',createdAt:'',reviewedAt:'',rejectReason:'',adminNote:'',supplementItems:[]};
  }
  if(action==='activateRecords'||action==='myRecords'){
    var email=String(input.email||'').toLowerCase();
    if(action==='activateRecords'&&email) log_('電子郵件註冊紀錄','開通紀錄',email);
    var subs=readAll_('submissions').filter(function(o){return email&&String(o.email||'').toLowerCase()===email;}).map(pub_);
    var tds=readAll_('takedowns').filter(function(o){return email&&String(o.email||'').toLowerCase()===email;}).map(pub_);
    return {activated:!!email,email:email,submissions:subs,takedowns:tds};
  }
  if(action==='listAdmin'){
    return {submissions:readAll_('submissions').map(pub_),takedowns:readAll_('takedowns').map(pub_)};
  }
  if(action==='reviewPost'||action==='reviewTakedown'){
    var name = action==='reviewPost'?'submissions':'takedowns';
    var list=readAll_(name);
    for(var j=0;j<list.length;j++) if(list[j].id===input.id){
      var o2=list[j]; o2.status=input.status; o2.rejectReason=input.rejectReason||'';
      o2.adminNote=input.adminNote||''; o2.supplementItems=input.supplementItems||[]; o2.reviewedAt=now_();
      save_(name,o2);
      log_('操作紀錄','審核',o2.code+'｜'+input.status);
      var subj = input.status==='approved'?'投稿審核通過':input.status==='supplement'?'社團宣傳待補充資料':'投稿審核結果通知';
      if(name==='takedowns') subj='下架申請審核結果';
      mail_(o2.email,subj,'您好，以下是本次審核結果。\n\n編號：'+o2.code+'\n狀態：'+input.status+
        (o2.rejectReason?'\n原因：'+o2.rejectReason:'')+(o2.adminNote?'\n小編說明：'+o2.adminNote:''),o2.code);
      return pub_(o2);
    }
    throw new Error('找不到這筆資料');
  }
  if(action==='deletePost'){ remove_('submissions',input.id); log_('操作紀錄','刪除投稿',String(input.id)); return {ok:true}; }
  if(action==='deleteTakedown'){ remove_('takedowns',input.id); log_('操作紀錄','刪除下架申請',String(input.id)); return {ok:true}; }
  if(action==='upsertItem'){
    var item={id:input.id||nextId_('items'),kind:input.kind,title:input.title,body:input.body||'',
      extra:input.extra||{},sort:input.sort||0,createdAt:now_()};
    if(input.id){ var ex=readAll_('items'); for(var m=0;m<ex.length;m++) if(ex[m].id===input.id){ item._row=ex[m]._row; item.createdAt=ex[m].createdAt; } }
    save_('items',item); log_('操作紀錄','編輯前台內容',item.kind+'｜'+item.title);
    return pub_(item);
  }
  if(action==='deleteItem'){ remove_('items',input.id); return {ok:true}; }
  if(action==='saveSettings'){
    var cur=readAll_('settings');
    for(var key in input.settings){
      var found=null; cur.forEach(function(o){ if(o.key===key) found=o; });
      if(found){ found.value=input.settings[key]; save_('settings',found); }
      else save_('settings',{id:nextId_('settings'),key:key,value:input.settings[key]});
    }
    log_('操作紀錄','儲存系統設定','');
    var out={}; for(var k2 in DEFAULTS) out[k2]=DEFAULTS[k2];
    readAll_('settings').forEach(function(o){ out[o.key]=o.value; });
    return out;
  }
  if(action==='attachmentUrl'){
    var list2=readAll_(input.kind==='post'?'submissions':'takedowns');
    for(var n=0;n<list2.length;n++) if(list2[n].id===input.id&&list2[n].attachmentId)
      return {url:'https://drive.google.com/file/d/'+list2[n].attachmentId+'/view'};
    return {url:''};
  }
  if(action==='logClientEvent'){ log_('使用紀錄',input.event,''); return {ok:true}; }
  throw new Error('不支援的動作：'+action);
}
