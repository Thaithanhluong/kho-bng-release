// Kho BNG. Nguồn cố định, không gửi token Google ra ngoài script.googleapis.com.
function bngDigest_(text){
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text,Utilities.Charset.UTF_8)
    .map(b=>(b&255).toString(16).padStart(2,'0')).join('');
}
function bngRelease_(path){
  return {url:'https://raw.githubusercontent.com/Thaithanhluong/kho-bng-release/main/'+path,
    muteHttpExceptions:true,followRedirects:false};
}
function bngBody_(r){
  if(r.getResponseCode()!==200)throw Error('GitHub HTTP '+r.getResponseCode()+'. Chưa tải được bản phát hành.');
  return r.getContentText('UTF-8');
}
function bngLatest_(){
  const m=JSON.parse(bngBody_(UrlFetchApp.fetchAll([bngRelease_('release.json')])[0]));
  const paths=Object.keys(m.hashes||{});
  if(!/^[a-f0-9]{40}$/.test(m.commit)||paths.length>60||
    !'AutoUpdater.gs GeminiService.gs InventoryV4.gs InvoiceParser.gs KiemTraHoaDonRa.gs PanelBNG.html ProductMatching.gs ScanInvoices.gs Suppliers.gs TriggerBNG.gs appsscript.json main.gs readPDF.gs'.split(' ').every(p=>paths.includes(p))||
    !paths.every(p=>(p==='appsscript.json'||/^[a-zA-Z][a-zA-Z0-9_]*\.(gs|html)$/.test(p))&&
      !/^BNG_Private\./i.test(p)&&/^[a-f0-9]{64}$/.test(m.hashes[p])))
    throw Error('Danh sách phát hành không hợp lệ.');
  return m;
}
function bngDownload_(m){
  const paths=Object.keys(m.hashes);
  const responses=UrlFetchApp.fetchAll(paths.map(p=>bngRelease_('src/'+p+'?v='+m.commit)));
  return paths.map((p,i)=>{
    const source=bngBody_(responses[i]);
    if(!source.trim()||bngDigest_(source)!==m.hashes[p])throw Error('Sai SHA-256 của '+p+'. Thử lại sau khi GitHub đồng bộ.');
    const [name,ext]=p.split('.');
    return {name,type:{json:'JSON',gs:'SERVER_JS',html:'HTML'}[ext],source};
  });
}
// Đọc riêng mã lỗi và số dự án. Không ghi token, mã nguồn hay phản hồi thô.
function bngProjectError_(res,writing){
  const code=res.getResponseCode();
  let err={};
  try{err=JSON.parse(res.getContentText()).error||{};}catch(ignore){}
  const details=[].concat(err.details||[],err.errors||[]).filter(Boolean);
  const item=details.find(d=>d.reason)||{};
  const raw=item.reason||err.status||'UNKNOWN';
  const reason=/^[A-Za-z_]{1,50}$/.test(raw)?raw:'UNKNOWN';
  const msg=String(err.message||'');
  const project=String((item.metadata||{}).consumer||'').match(/^projects\/(\d+)$/)||msg.match(/project\s+(\d{5,})\b/i);
  const key=reason+' '+msg;
  let hint;
  if(/ACCESS_TOKEN_SCOPE_INSUFFICIENT|insufficientPermissions|insufficient authentication scopes/i.test(key)){
    hint='Kiểm tra oauthScopes trong appsscript.json có https://www.googleapis.com/auth/script.projects rồi chạy lại và cấp quyền.';
  }else if(/script.google.com\/home\/usersettings|user has not enabled|disabled for (the )?user/i.test(msg)){
    hint='Bật Google Apps Script API cho tài khoản đang chạy tại https://script.google.com/home/usersettings';
  }else if(/SERVICE_DISABLED|accessNotConfigured|has not been used in project|disabled in project/i.test(key)){
    hint='Bật Google Apps Script API trong dự án Cloud liên kết'+(project?' số '+project[1]:'')+
      ': https://console.cloud.google.com/apis/library/script.googleapis.com'+(project?'?project='+project[1]:'');
  }else if(code===401){
    hint='Chạy bngDiagnoseUpdate từ trình chỉnh sửa và cấp lại quyền Google.';
  }else if(code===403){
    hint='Google từ chối truy cập. Kiểm tra tài khoản có quyền sửa, https://script.google.com/home/usersettings và Apps Script API trong đúng dự án Cloud.';
  }else{
    hint='Kiểm tra trạng thái Apps Script API trước khi thử lại.';
  }
  return Error('Apps Script API '+(writing?'PUT':'GET')+' HTTP '+code+' ['+reason+'] '+hint);
}

// Kiểm tra chỉ đọc, không gọi GitHub, không ghi file, không tạo trigger.
function bngDiagnoseUpdate(){
  const files=bngProject_();
  const manifest=JSON.parse(files.find(f=>f.type==='JSON'&&f.name==='appsscript').source);
  if(!(manifest.oauthScopes||[]).includes('https://www.googleapis.com/auth/script.projects'))
    throw Error('Đọc được project nhưng thiếu script.projects trong oauthScopes của appsscript.json.');
  const result='OK • Đọc được project và manifest có script.projects. Chưa thử ghi. Có thể chạy bngInstallNow.';
  console.log(result);
  return result;
}
function bngProject_(files){
  const opt={headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},followRedirects:false,muteHttpExceptions:true};
  if(files)Object.assign(opt,{method:'put',contentType:'application/json',payload:JSON.stringify({files})});
  const res=UrlFetchApp.fetch('https://script.googleapis.com/v1/projects/'+ScriptApp.getScriptId()+'/content',opt);
  if(res.getResponseCode()!==200)throw bngProjectError_(res,!!files);
  const data=JSON.parse(res.getContentText()).files;
  if(!Array.isArray(data)||!data.some(f=>f.name==='appsscript'&&f.type==='JSON'))throw Error('Thiếu manifest.');
  return data.map(f=>({name:f.name,type:f.type,source:f.source||''}));
}
function bngFingerprint_(files){
  function normalize(v){
    if(Array.isArray(v))return v.map(normalize);
    if(v&&typeof v==='object')return Object.keys(v).sort().map(k=>[k,normalize(v[k])]);
    return v;
  }
  return bngDigest_(JSON.stringify(files.map(f=>[f.name,f.type,f.type==='JSON'?normalize(JSON.parse(f.source)):f.source.replace(/\r\n/g,'\n')]).sort()));
}
function bngMergeRelease_(old,next){
  const manifest=files=>JSON.parse(files.find(f=>f.name==='appsscript').source);
  const a=manifest(old),b=manifest(next);
  if((b.oauthScopes||[]).some(s=>!(a.oauthScopes||[]).includes(s)))throw Error('Bản mới cần quyền Google bổ sung. Kiểm tra manifest trước khi cài.');
  const names=new Set(next.map(f=>f.name));
  if(names.size!==next.length)throw Error('Trùng tên file.');
  // Giữ file tùy biến. Không cho phép đổi loại file cùng tên.
  for(const f of old){
    if(!names.has(f.name))next.push(f);
    else if(!next.some(n=>n.name===f.name&&n.type===f.type))throw Error('Xung đột file '+f.name);
  }
  return next;
}
function bngUpdateState(){
  const p=PropertiesService.getScriptProperties(),u=PropertiesService.getUserProperties();
  return {commit:p.getProperty('UP_REV')||'',note:p.getProperty('UP_NOTE')||'',
    backup:!!u.getProperty('UP_BACKUP'),hours:bngUpdateTimers_().length?Number(u.getProperty('UP_HOURS')):0,
    paused:p.getProperty('UP_PAUSED')==='1'};
}
function bngUpdateTimers_(){
  return ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='bngUpdateTick');
}
function bngUpdateSchedule(hours){
  if(![0,1,6,12,24].includes(hours))throw Error('Chu kỳ không hợp lệ.');
  return bngUpdateLock_(()=>{
    const old=bngUpdateTimers_();
    if(hours){
      const current=bngFingerprint_(bngProject_()),p=PropertiesService.getScriptProperties();
      if(!p.getProperty('UP_HASH'))p.setProperty('UP_HASH',current);
      const timer=ScriptApp.newTrigger('bngUpdateTick').timeBased();
      (hours===24?timer.everyDays(1):timer.everyHours(hours)).create();
      PropertiesService.getScriptProperties().deleteProperty('UP_PAUSED');
    }
    old.forEach(t=>ScriptApp.deleteTrigger(t));
    PropertiesService.getUserProperties().setProperty('UP_HOURS',String(hours));
    return bngUpdateState();
  });
}
function bngUpdateLock_(fn){
  const locks=[];
  try{
    for(const l of [LockService.getUserLock(),LockService.getDocumentLock(),LockService.getScriptLock()]){
      if(!l||!l.tryLock(1000))throw Error('Kho đang bận. Hãy thử lại sau.');
      locks.push(l);
    }
    if(typeof bngSharedBusy_==='function'&&bngSharedBusy_())throw Error('Kho đang có lượt xử lý chung. Thử cập nhật khi đã hoàn tất.');
    return fn();
  }finally{locks.reverse().forEach(l=>l.releaseLock());}
}
function bngUpdateCheck(){
  const m=bngLatest_();
  const current=bngFingerprint_(bngProject_());
  const saved=PropertiesService.getScriptProperties().getProperty('UP_HASH');
  return Object.assign(bngUpdateState(),{latest:m.commit,modified:!!saved&&current!==saved});
}
function bngUpdateTick(e){
  if(!e||!bngUpdateTimers_().some(t=>t.getUniqueId()===String(e.triggerUid)))return;
  bngInstall_('auto');
}
function bngInstallNow(){return bngInstall_('manual');}
function bngRestorePrevious(){return bngInstall_('restore');}
function bngInstall_(mode){
  const p=PropertiesService.getScriptProperties(),u=PropertiesService.getUserProperties();
  const note=s=>p.setProperty('UP_NOTE',Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','dd/MM HH:mm')+' · '+s);
  return bngUpdateLock_(()=>{
    try{
      const rev=p.getProperty('UP_REV')||'',restore=mode==='restore';
      if(mode==='auto'&&p.getProperty('UP_PAUSED')==='1')return;
      const m=restore?null:bngLatest_();
      if(mode==='auto'&&m.commit===rev)return;
      const old=bngProject_(),before=bngFingerprint_(old);
      if(mode==='auto'&&p.getProperty('UP_HASH')&&p.getProperty('UP_HASH')!==before)
        throw Error('Có sửa đổi cục bộ. Kiểm tra trước khi cập nhật thủ công.');
      let next,commit;
      if(restore){
        const ref=JSON.parse(u.getProperty('UP_BACKUP')||'null');
        if(!ref||(ref.from!==rev&&ref.pending!==rev))throw Error('Không có bản sao phù hợp cho tài khoản này.');
        const body=DriveApp.getFileById(ref.id).getBlob().getDataAsString();
        if(bngDigest_(body)!==ref.hash)throw Error('Bản sao bị thay đổi.');
        const backup=JSON.parse(body);
        if(backup.project!==ScriptApp.getScriptId())throw Error('Sai project.');
        next=backup.files;commit=backup.rev;
      }else{
        next=bngMergeRelease_(old,bngDownload_(m));commit=m.commit;
        if(bngFingerprint_(next)===before){
          p.setProperties({UP_REV:commit,UP_HASH:before});
          note('Mã nguồn đã khớp bản phát hành.');
          return bngUpdateState();
        }
      }
      const body=JSON.stringify({project:ScriptApp.getScriptId(),rev,files:old});
      const copy=DriveApp.createFile('KhoBNG-backup-'+Date.now()+'.json',body,MimeType.PLAIN_TEXT);
      const hash=bngDigest_(body);
      if(bngDigest_(copy.getBlob().getDataAsString())!==hash)throw Error('Chưa xác minh được bản sao.');
      if(bngFingerprint_(bngProject_())!==before)throw Error('Code vừa thay đổi. Hãy thử lại.');
      const ref={id:copy.getId(),hash,from:commit};
      u.setProperty('UP_BACKUP',JSON.stringify({...ref,pending:rev}));
      p.setProperty('UP_PAUSED','1');
      bngProject_(next);
      const actual=bngFingerprint_(bngProject_());
      if(actual!==bngFingerprint_(next))throw Error('Chưa xác minh được code mới. Kiểm tra bản sao Drive.');
      u.setProperty('UP_BACKUP',JSON.stringify(ref));
      p.setProperties({UP_REV:commit,UP_HASH:actual,UP_PAUSED:restore?'1':'0'});
      note(restore?'Đã khôi phục và tạm dừng cập nhật. Tải lại Sheet.':'Đã cập nhật. Tải lại Sheet.');
      return bngUpdateState();
    }catch(err){note(String(err.message).slice(0,220));throw err;}
  });
}
