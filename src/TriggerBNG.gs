// Kho BNG • TriggerBNG
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Kho BNG')
    .addItem('Bảng điều khiển','showBNGPanel').addItem('Quản lý nhà cung cấp','openSuppliersBNG').addItem('Khôi phục OHSTEAM và ADT','restoreSuppliers761')
    .addItem('Khởi tạo các sheet còn thiếu','setupBNG')
    .addSeparator().addItem('Tùy chọn nhập tạm…','bngDraftOption76')
    .addSeparator().addItem('Xóa tất cả dữ liệu…','bngResetDialog').addToUi();
}
function showBNGPanel() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutputFromFile('PanelBNG').setTitle('Kho BNG'));
}
function bngClocks_() {
  return ScriptApp.getProjectTriggers().filter(t=>t.getTriggerSource()===ScriptApp.TriggerSource.CLOCK);
}
function bngTargets_() {return bngClocks_().filter(t=>t.getHandlerFunction()==='runBNGAuto');}
function bngUser_(){return PropertiesService.getUserProperties();}
// Chỉ trả trạng thái. Khóa Gemini luôn ở phía Apps Script.
function bngAutoSkuState_(){
  const u=bngUser_();
  const hasKey=!!u.getProperty('BNG_GEM_KEY');
  return {hasKey,approve:hasKey&&u.getProperty('BNG_GEM_APPROVE')==='1',auto:hasKey && u.getProperty('BNG_GEM_AUTO')==='1'};
}
function bngSetAutoSku(enabled,approvalMode){
  if(typeof enabled!=='boolean')throw Error('Trạng thái tự động không hợp lệ.');
  const lock=LockService.getUserLock();
  if(!lock.tryLock(1000))throw Error('Có lượt quét đang chạy. Thử lại khi hoàn tất.');
  try{
    const u=bngUser_();
    if(enabled&&!u.getProperty('BNG_GEM_KEY'))throw Error('Hãy lưu API key Gemini trước.');
    u.setProperty(approvalMode===true?'BNG_GEM_APPROVE':'BNG_GEM_AUTO',enabled?'1':'0');
    return bngAutoSkuState_();
  }finally{lock.releaseLock();}
}
// Bộ điều khiển chung của một Sheet. Trigger kỹ thuật vẫn chạy bằng tài khoản đã cài.
// Chỉ giữ DocumentLock lúc đổi trạng thái/nhận việc; không giữ trong lúc OCR hoặc gọi AI.
function bngControl_(fn){
  const lock=LockService.getDocumentLock();
  if(!lock||!lock.tryLock(3000))throw Error('Điều khiển kho đang bận. Thử lại sau.');
  try{return fn();}finally{lock.releaseLock();}
}
function bngSharedRead_(){
  const s=JSON.parse(PropertiesService.getScriptProperties().getProperty('BNG_SHARED_SCHED_V1')||'null');
  return s&&s.sheet===SpreadsheetApp.getActiveSpreadsheet().getId()?s:null;
}
function bngSharedWrite_(s){
  PropertiesService.getScriptProperties().setProperty('BNG_SHARED_SCHED_V1',JSON.stringify(s));
}
function bngSharedOwner_(s){
  return !!s && s.operator===bngUser_().getProperty('BNG_SHARED_OPERATOR_V1');
}
function bngSharedJob_(last){
  const p=PropertiesService.getScriptProperties();
  const job=JSON.parse(p.getProperty(last?'BNG_SHARED_LAST_V1':'BNG_SHARED_JOB_V1')||'{}');
  if(job.sheet!==SpreadsheetApp.getActiveSpreadsheet().getId())return {};
  if(job.busy&&Date.now()-job.start>420000){
    job.busy=false;job.error=true;job.text='Lượt trước bị gián đoạn. Kiểm tra Lần thực thi.';
  }
  return job;
}
function bngSharedBusy_(){return !!bngSharedJob_(false).busy;}
function bngRegisterClock_(minutes,old,adopt,paused){
  const u=bngUser_(), cfg=bngConfig7_();
  const heartbeat=minutes===1?1:5;
  // Lịch 5p/1p đã có có thể tái sử dụng. Lịch dài hơn chuyển thành nhịp kỹ thuật 5p.
  let fresh=adopt&&old.length===1&&Number(u.getProperty('minutes6'))===heartbeat&&
    old[0].getUniqueId()===u.getProperty('clock6')?old[0]:null;
  if(!fresh){
    if(!cfg||cfg.rev!==u.getProperty('approved7'))throw Error('Tài khoản vận hành cần xác nhận hai thư mục trước.');
    if(bngClocks_().some(t=>['scanAllInvoices','syncInventoryV4','refreshInventoryV4'].includes(t.getHandlerFunction())))
      throw Error('Xóa lịch quét/làm mới cũ của tài khoản này trước.');
    const ss=SpreadsheetApp.getActiveSpreadsheet();
    for(const name of ['BNG_LOG','BNG_DM','Tong_Hop','Nhap_Xuat_Ton','Nhap_Kho_HoaDon_Vao','Ban_Ra_HoaDon_Ra'])
      if(!ss.getSheetByName(name))throw Error('Thiếu sheet '+name);
    fresh=ScriptApp.newTrigger('runBNGAuto').timeBased().everyMinutes(heartbeat).create();
  }
  const operator=u.getProperty('BNG_SHARED_OPERATOR_V1')||Utilities.getUuid();
  const state={sheet:SpreadsheetApp.getActiveSpreadsheet().getId(),operator,trigger:fresh.getUniqueId(),
    heartbeat,minutes,enabled:!paused,next:0,lastTick:0,registeredAt:Date.now(),approvedRev:cfg&&cfg.rev===u.getProperty('approved7')?cfg.rev:''};
  u.setProperties({BNG_SHARED_OPERATOR_V1:operator,clock6:state.trigger,minutes6:String(heartbeat)});
  bngSharedWrite_(state);
  // Chỉ xóa trigger của chính tài khoản. Trigger cũ người khác sẽ tự bỏ qua khi chạy.
  for(const t of old)if(t.getUniqueId()!==state.trigger){
    try{ScriptApp.deleteTrigger(t);}catch(e){console.warn('Không xóa được lịch cũ, ID không còn được điều khiển.');}
  }
  return state;
}
function bngAdoptClock_(){
  const current=bngSharedRead_();
  if(current)return current;
  const old=bngTargets_();
  if(!old.length)return null;
  const u=bngUser_(), cfg=bngConfig7_();
  if(!cfg||cfg.rev!==u.getProperty('approved7'))return null;
  const value=Number(u.getProperty('minutes6'));
  const minutes=[1,5,10,15,30,60].includes(value)?value:5;
  // Chỉ tài khoản đang có lịch được đăng ký tự động; người xem không tự tạo lịch.
  return bngRegisterClock_(minutes,old,true);
}
function bngView() {
  const u=bngUser_(), ts=bngTargets_();
  let shared=bngSharedRead_(), migration='';
  if(!shared&&ts.length){
    try{shared=bngControl_(bngAdoptClock_);if(!shared)migration='Xác nhận thư mục trước khi đăng ký lịch cũ.';}catch(e){migration=String(e.message||e);}
  }
  const job=bngSharedJob_(false), last=bngSharedJob_(true), config=bngConfig7_(), p=PropertiesService.getScriptProperties();
  const operator=bngSharedOwner_(shared), registered=!!shared;
  const missing=operator&&!bngTargets_().some(t=>t.getUniqueId()===shared.trigger);
  const stale=registered&&Date.now()-(shared.lastTick||shared.registeredAt)>(shared.heartbeat*2+7)*60000;
  const schedule={registered,operator,enabled:registered&&shared.enabled,heartbeat:shared?.heartbeat||5,
    operatorApproved:!!shared&&!!config&&shared.approvedRev===config.rev,missing,stale,
    lastTick:shared?.lastTick||0,canTakeover:registered&&!operator&&!shared.enabled&&!job.busy,migration};
  return {stockAudit:JSON.parse(p.getProperty('BNG_STOCK_AUDIT_V1')||'null'),reportPending:!!p.getProperty('BNG_REFRESH_PENDING'),
    gemini:bngAutoSkuState_(),configured:!!config,approved:!!config&&config.rev===u.getProperty('approved7'),
    count:registered&&shared.enabled?1:0,minutes:shared?.minutes||null,schedule,
    job,stopping:!!(job.busy&&p.getProperty('BNG_SHARED_STOP_V1')===job.id),last:last.id?last:null};
}
function bngSchedule(minutes) {
  if(![0,1,5,10,15,30,60].includes(minutes))throw Error('Chu kỳ không hợp lệ.');
  bngControl_(()=>{
    let shared=bngSharedRead_()||bngAdoptClock_();
    if(!shared){
      if(minutes)bngRegisterClock_(minutes,bngTargets_(),false);
      return;
    }
    if(!minutes){
      shared.enabled=false;shared.next=0;bngSharedWrite_(shared);return;
    }
    const owner=bngSharedOwner_(shared);
    if(minutes<shared.heartbeat&&!owner)throw Error('Chỉ tài khoản vận hành có thể chuyển nhịp kỹ thuật xuống 1 phút.');
    const missing=owner&&!bngTargets_().some(t=>t.getUniqueId()===shared.trigger);
    if(owner&&(missing||shared.heartbeat!==(minutes===1?1:5))){
      if(bngSharedBusy_())throw Error('Đợi lượt đang chạy hoàn tất trước khi sửa lịch kỹ thuật.');
      shared=bngRegisterClock_(minutes,bngTargets_(),false);
    }
    const cfg=bngConfig7_();
    if(!cfg||shared.approvedRev!==cfg.rev)throw Error('Tài khoản vận hành cần kiểm tra và xác nhận lại hai thư mục.');
    shared.minutes=minutes;shared.enabled=true;shared.next=0;
    bngSharedWrite_(shared);
  });
  return bngView();
}
// Khi tài khoản cũ không còn vận hành được: tạm dừng, đợi hết việc rồi editor nhận lịch.
// Không thể xóa trigger của người khác, nhưng ID cũ không còn quyền chạy luồng kho.
function bngTakeover(){
  bngControl_(()=>{
    const old=bngSharedRead_();
    if(!old||old.enabled||bngSharedBusy_())throw Error('Tạm dừng kho và đợi lượt hiện tại hoàn tất trước.');
    if(bngSharedOwner_(old))throw Error('Bạn đã là tài khoản vận hành.');
    bngRegisterClock_(old.minutes,bngTargets_(),false,true);
  });
  return bngView();
}
function installBNGTrigger(){return bngSchedule(5);}
function removeBNGTrigger(){return bngSchedule(0);}
function bngStop(id){
  bngControl_(()=>{
    const job=bngSharedJob_(false);
    if(job.busy&&job.id===id)PropertiesService.getScriptProperties().setProperty('BNG_SHARED_STOP_V1',id);
  });
  return bngView();
}
let bngCurrent6_='';
function bngStopping_(){
  return !!bngCurrent6_&&PropertiesService.getScriptProperties().getProperty('BNG_SHARED_STOP_V1')===bngCurrent6_;
}
function bngSharedBegin_(job,triggerUid){
  return bngControl_(()=>{
    const p=PropertiesService.getScriptProperties();
    let shared=bngSharedRead_();
    if(triggerUid){
      shared=shared||bngAdoptClock_();
      if(!shared||shared.trigger!==triggerUid||!bngSharedOwner_(shared)){
        // Chỉ tự dọn lịch runBNGAuto cũ thuộc chính tài khoản đang thực thi.
        if(shared)for(const t of bngTargets_())if(t.getUniqueId()===triggerUid){
          try{ScriptApp.deleteTrigger(t);}catch(e){console.warn('Lịch cũ bị bỏ qua.');}
        }
        return false;
      }
      const now=Date.now();shared.lastTick=now;
      if(!shared.enabled||bngSharedBusy_()||(shared.minutes>shared.heartbeat&&now+15000<shared.next)){
        bngSharedWrite_(shared);return false;
      }
      shared.next=now+shared.minutes*60000;bngSharedWrite_(shared);
    }else if(bngSharedBusy_())return false;
    job.sheet=SpreadsheetApp.getActiveSpreadsheet().getId();
    job.actor=bngSharedOwner_(shared)?'Tài khoản vận hành':'Editor';
    p.deleteProperty('BNG_SHARED_STOP_V1');
    p.setProperty('BNG_SHARED_JOB_V1',JSON.stringify(job));
    return true;
  });
}
function bngSharedStage_(job){
  const json=JSON.stringify(job);
  PropertiesService.getScriptProperties().setProperty('BNG_SHARED_JOB_V1',json);
  bngUser_().setProperty('job6',json);
}
function bngSharedFinish_(job){
  const p=PropertiesService.getScriptProperties();
  job.busy=false;job.end=Date.now();
  const json=JSON.stringify(job);
  // Không ghi đè lượt khác (bảo vệ khi lease cũ đã hết hạn).
  bngControl_(()=>{
    if(bngSharedJob_(false).id!==job.id)return;
    p.setProperties({BNG_SHARED_JOB_V1:json,BNG_SHARED_LAST_V1:json});
    if(p.getProperty('BNG_SHARED_STOP_V1')===job.id)p.deleteProperty('BNG_SHARED_STOP_V1');
  });
  bngUser_().setProperties({job6:json,last6:json});
}
// Dùng cho tác vụ panel ngoài luồng quét: không cho AI/duyệt SKU chạy xen lượt kho.
function bngSkipOldClock_(event){
  if(!event||!event.triggerUid||!bngSharedRead_())return false;
  for(const t of bngClocks_())if(t.getUniqueId()===String(event.triggerUid)&&
    ['scanAllInvoices','syncInventoryV4','refreshInventoryV4'].includes(t.getHandlerFunction())){
    try{ScriptApp.deleteTrigger(t);}catch(e){console.warn('Lịch cũ bị bỏ qua.');}
  }
  return true;
}
function bngSharedTask_(mode,fn){
  const lock=LockService.getUserLock();
  if(!lock.tryLock(100))throw Error('Kho đang bận. Thử lại sau.');
  const job={busy:true,id:Utilities.getUuid(),start:Date.now(),mode,text:mode+'…'};
  let begun=false;
  try{
    if(!bngSharedBegin_(job,''))throw Error('Kho đang có lượt xử lý khác. Thử lại sau.');
    begun=true;bngCurrent6_=job.id;bngSharedStage_(job);
    const result=fn();job.text=typeof result==='string'?result:'Đã hoàn tất.';return result;
  }catch(e){job.error=true;job.text=String(e.message||e).slice(0,500);throw e;}
  finally{
    try{if(begun)bngSharedFinish_(job);}
    finally{bngCurrent6_='';lock.releaseLock();}
  }
}
function runBNGAuto(e){return bngRun_(false,e&&e.triggerUid?'Theo lịch':'Thủ công',e&&e.triggerUid?String(e.triggerUid):'');}
function bngRefresh(){return bngRun_(true,'Báo cáo','');}
function bngRun_(onlyReport,mode,triggerUid) {
  const lock=LockService.getUserLock();
  if(!lock.tryLock(100)) return bngView();
  const u=bngUser_(), p=PropertiesService.getScriptProperties();
  const key='BNG_REPORT_INPUT_V1', pending='BNG_REFRESH_PENDING';
  const job={busy:true,id:Utilities.getUuid(),start:Date.now(),mode:mode};
  let aiCheckpointReady=false,begun=false;
  function stage(text){job.text=text;bngSharedStage_(job);}
  try {
    if(!bngSharedBegin_(job,triggerUid))return;
    begun=true;bngCurrent6_=job.id;
    if(!onlyReport) {
      const config=bngConfig7_();
      if(!config || config.rev!==u.getProperty('approved7')) {
        if(mode==='Theo lịch') {job.text='Tạm ngưng. Cần xác nhận thư mục.'; return;}
        throw Error('Hãy xác nhận hai thư mục trong phần Cài đặt tự động.');
      }
      bngExpected7_=config.rev;
      // Khởi tạo mốc TRƯỚC khi quét: lần nâng cấp đầu không gửi lại kho cũ.
      // Không làm gián đoạn đồng bộ kho nếu riêng mốc AI gặp lỗi.
      try{bngGemInvoiceCheckpoint_(false);aiCheckpointReady=true;}
      catch(e){console.warn('Chưa kiểm tra được mốc hóa đơn Gemini; bỏ qua AI ở lượt này.');}
    }
    const deferred=!!p.getProperty(pending);
    if(!onlyReport && !(deferred && mode==='Theo lịch')) {
      const ncc761=bngSuppliers74_();
      job.emptyNcc=!ncc761.size;
      stage('Đang quét hai thư mục…');
      const result=scanAllInvoices();
      if(result){
        job.detail=result.firstError||'';
        const a=result.IMPORT,b=result.EXPORT;
        job.drafts=a.draft||0;
        job.ignored=(a.ignored||0)+(b.ignored||0);
        job.stats=[a.ok,b.ok,a.skipped+b.skipped,a.duplicate+b.duplicate,a.review+b.review,
          a.errors+b.errors+Number(!!a.folderError)+Number(!!b.folderError)];
      }
      if(!result || bngStopping_()){
        job.text=bngStopping_()?'Đã dừng. Chạy ngay để tiếp tục.':'Đã lưu tiến độ. Cần thêm một lượt quét.';
        job.paused=true;
      }
    }
    const log72=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('BNG_LOG');
    if(!job.paused && (log72.getLastRow()<2 || !log72.getRange(2,7,log72.getLastRow()-1,1).getValues().some(r=>['OK','DRAFT'].includes(r[0])))){
      if(!onlyReport && aiCheckpointReady){
        try{bngGemInvoiceCheckpoint_(true,true);}catch(e){console.warn('Chưa lưu được mốc Gemini của kho trống.');}
      }
      if(job.stats && job.stats[5]) throw Error('Không có hóa đơn OK. '+(job.detail||'Xem BNG_LOG cột O.'));
      job.paused=true;job.text='Chưa có hóa đơn. Giữ nguyên báo cáo.';
    }
    if(!job.paused) {
      stage('Đang kiểm tra dữ liệu…');
      const state=bngInputState_();
      if(bngStopping_()) job.text='Đã dừng trước khi cập nhật báo cáo.';
      else if(onlyReport || deferred || state!==p.getProperty(key)) {
        if(Date.now()-job.start>240000) {
          p.setProperty(pending,'1');
          job.text='Đã lưu hóa đơn. Cập nhật báo cáo ở lượt sau.';
        } else {
          stage('Đang ghi báo cáo…');
          const report=refreshInventoryV4();
          job.text='Đã cập nhật 4 báo cáo • '+report.matHang+' SKU • Ẩn '+report.kiemTraTon.hidden+'.';
        }
      } else job.text='Dữ liệu không đổi.';
      if(!onlyReport&&aiCheckpointReady&&!p.getProperty(pending)&&!bngStopping_()&&Date.now()-job.start<200000&&
          (!bngSharedRead_()||bngSharedOwner_(bngSharedRead_()))&&
          bngAutoSkuState_().auto&&Date.now()>Number(u.getProperty('BNG_GEM_RETRY')||0)){
        const reportText=job.text;
        try{
          // Ghi mốc nguyên tử trước API. Nếu HTTP lỗi hoặc phản hồi hỏng,
          // không tự đốt thêm token cho cùng bộ hóa đơn ở những lượt sau.
          if(bngGemInvoiceCheckpoint_(true)){
            stage('Hóa đơn thay đổi • Đang đối chiếu SKU…');
            const resultText=bngAiScan_(true,false,true);
            job.text=(p.getProperty(pending)?'':reportText+' ')+resultText;
            if(p.getProperty(pending))job.error=true;
          }else job.text=reportText+' • Không gọi Gemini: hóa đơn không đổi.';
        }catch(aiError){
          u.setProperty('BNG_GEM_RETRY',String(Date.now()+3600000));
          job.text=reportText+' • AI lỗi, không tự gọi lại đợt đã thử. Có thể quét Gemini thủ công. '+aiError.message;
        }
      }
      if(job.stats && job.stats[5]) throw Error(job.text+' Có '+job.stats[5]+' lỗi quét. Lọc ERROR ở cột G, xem cột O trong BNG_LOG. '+(job.detail||''));
    }
  } catch(err) {
    job.error=true;job.text=String(err.message||err).slice(0,500);throw err;
  } finally {
    try {
      if(job.drafts)job.text+=' '+job.drafts+' bản chưa cấp số. Xem DRAFT trong BNG_LOG.';
      if(job.ignored)job.text+=' Đã bỏ qua '+job.ignored+' hóa đơn ngoài phạm vi mới. Xem IGNORED tại BNG_LOG.';
      if(job.emptyNcc)job.text='BNG_NCC trống. Hóa đơn vào sẽ bị bỏ qua. Vào Kho BNG → Khôi phục OHSTEAM và ADT hoặc thêm nhà cung cấp rồi Chạy ngay. '+job.text;
      if(begun)bngSharedFinish_(job);
    } finally {bngCurrent6_='';lock.releaseLock();}
  }
  return bngView();
}
// Mốc riêng của AI: chỉ hóa đơn thực sự được ghi nhận (OK/DRAFT).
// Không đưa thời điểm quét, tên file, báo cáo, danh mục, lỗi hay bản trùng vào mốc.
function bngGemInvoiceCheckpoint_(consume,emptyOnly){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const p=PropertiesService.getScriptProperties(), key='BNG_GEM_INVOICES_V1', prefix=ss.getId()+'|';
  const known=v=>!!v&&v.startsWith(prefix);
  if(!consume&&known(p.getProperty(key)))return false;
  return bngAiLock_(()=>{
    const prev=p.getProperty(key);
    if(!consume&&known(prev))return false;
    const log=ss.getSheetByName('BNG_LOG');
    if(!log)throw Error('Thiếu BNG_LOG.');
    const n=log.getLastRow()-1, accepted=[];
    for(let i=0;i<n;i+=200){
      const len=Math.min(200,n-i);
      const rows=log.getRange(i+2,5,len,3).getValues(); // E:G loại, khóa, trạng thái
      const hashes=log.getRange(i+2,14,len,1).getValues(); // N: SHA PDF
      rows.forEach(([type,id,status],j)=>{
        if((type==='IMPORT'||type==='EXPORT')&&['OK','DRAFT'].includes(status))
          accepted.push(JSON.stringify([type,id,status,hashes[j][0]]));
      });
    }
    // Không phụ thuộc thứ tự dòng. SHA PDF phân biệt bản nháp được cập nhật.
    if(emptyOnly&&accepted.length)return false;
    accepted.sort();
    const stamp=prefix+bngHash_(JSON.stringify(accepted));
    if(known(prev)&&prev===stamp)return false;
    p.setProperty(key,stamp);
    // Nếu thiếu mốc (cập nhật/copy), chỉ thiết lập mốc; không chạy lại kho cũ.
    return consume&&known(prev);
  });
}
function bngInputState_() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  function read(name,col,width) {
    const s=ss.getSheetByName(name);
    if (!s) throw Error('Thiếu '+name);
    const n=s.getLastRow()-1;
    if (name==='BNG_LOG' && n<1) return [];
    // Tính theo từng lô để không ghép toàn bộ JSON vào một chuỗi lớn.
    const parts=[];
    for (let i=0;i<n;i+=200)
      parts.push(bngHash_(JSON.stringify(s.getRange(i+2,col,Math.min(200,n-i),width).getValues())));
    return parts;
  }
  const ncc=ss.getSheetByName('BNG_NCC')?read('BNG_NCC',1,3):[];
  // Khi thay cấu trúc báo cáo, đổi dấu này để lịch tự tính lại cả khi không có HĐ mới.
  return bngHash_(JSON.stringify(['report-main-device-v1',ss.getId(),PropertiesService.getScriptProperties().getProperty('BNG_TEMP76'),read('BNG_LOG',5,9),read('BNG_DM',1,4),ncc]));
}

// Xác nhận do máy chủ hiển thị. Không nhận ID bảng đích từ JavaScript.
function bngResetDialog() {
  bngAssertResetAllowed_();
  const ss=SpreadsheetApp.getActiveSpreadsheet(), ui=SpreadsheetApp.getUi();
  const plan=bngResetPlan71_(ss);
  const phrase='XOA '+ss.getId().slice(-6);
  const answer=ui.prompt('Xóa tất cả dữ liệu kho?',
    'Bảng đang mở: '+ss.getName()+'\nID: '+ss.getId()+
    '\n\nKiểm tra đây là BẢN SAO bạn muốn làm trống.\n'+
    'Xóa '+plan.logRows+' dòng nhật ký, '+plan.products+' dòng danh mục, danh sách nhà cung cấp, tồn đầu, chi tiết nhập bán và số liệu báo cáo. '+
    'Xóa khóa Gemini của tài khoản này, ngắt thư mục và gỡ lịch đồng bộ kho của tài khoản này.\n'+
    'Giữ PDF trên Drive, tiêu đề, định dạng, mã và tab ngoài hệ thống. Không xóa lịch sử phiên bản Google Sheets.\n\n'+
    'Nhập đúng mã sau để xác nhận: '+phrase,ui.ButtonSet.OK_CANCEL);
  if(answer.getSelectedButton()!==ui.Button.OK || answer.getResponseText().trim()!==phrase){
    ss.toast('Đã hủy. Không xóa dữ liệu.');return false;
  }
  // Lấy khóa sau khi hộp thoại đã đóng. Không giữ khóa trong lúc chờ người dùng.
  const locks=[];
  try {
    for(const guard of [LockService.getUserLock(),LockService.getDocumentLock(),LockService.getScriptLock()]){
      if(!guard.tryLock(1000))throw Error('Kho đang bận. Đợi xử lý xong rồi thử lại.');
      locks.push(guard);
    }
    bngAssertResetAllowed_();
    const active=SpreadsheetApp.getActiveSpreadsheet();
    const current=bngResetPlan71_(active);
    if(plan.mark!==current.mark)throw Error('Bảng hoặc cấu hình đã thay đổi. Mở lại hộp xác nhận.');
    bngClear71_(current);
    active.toast('Đã làm trống kho. Thêm nhà cung cấp hoặc chọn Kho BNG → Khôi phục OHSTEAM và ADT trước khi quét nguồn mới.');
    return true;
  }finally{locks.reverse().forEach(g=>g.releaseLock());}
}
function bngAssertResetAllowed_(){
  const shared=bngSharedRead_();
  if(shared&&!bngSharedOwner_(shared))throw Error('Chỉ tài khoản vận hành được đặt lại kho dùng chung.');
  if(bngSharedBusy_())throw Error('Kho đang xử lý. Dừng và đợi lượt chạy hoàn tất.');
  if(shared&&shared.enabled)throw Error('Tạm dừng lịch kho trước khi đặt lại dữ liệu.');
}
function bngResetPlan71_(ss) {
  // Mỗi mục gồm tab, hàng tiêu đề, số cột quản lý và các nhãn cần đối chiếu.
  const spec=[
    ['BNG_LOG',1,16,[[1,'Thời điểm'],[7,'Trạng thái'],[13,'JSON']]],
    ['BNG_DM',1,5,[[1,'Tên trên hóa đơn'],[4,'Tồn đầu']]],
    ['Nhap_Kho_HoaDon_Vao',1,13,[[1,'Số HĐ'],[3,'Nhà cung cấp']]],
    ['Ban_Ra_HoaDon_Ra',1,12,[[1,'Số HĐ'],[3,'Khách hàng']]],
    ['Nhap_Xuat_Ton',bngStockHeaderV4_(ss.getSheetByName('Nhap_Xuat_Ton')),8,[[2,'ĐVT'],[3,'SL Nhập']]],
    ['Tong_Hop',8,8,[[2,'Số HĐ vào'],[5,'Số HĐ ra']]]
  ];
  if(ss.getSheetByName('BNG_NCC'))spec.push(['BNG_NCC',1,4,[[1,'MST'],[2,'Tên hiển thị'],[3,'Trạng thái'],[4,'Ghi chú']]]);
  const dm=ss.getSheetByName('BNG_DM');
  if(dm && dm.getMaxColumns()>=9 && typeof bngAiHeaders_==='function' &&
    JSON.stringify(dm.getRange(1,6,1,4).getValues()[0])===JSON.stringify(bngAiHeaders_())){
    spec.find(t=>t[0]==='BNG_DM')[2]=9;
  }
  const parts=[], stamp=[ss.getId(),ss.getName(),bngGetFolders().rev];
  const counts=spec.map(([tab,head,width,checks])=>{
    const sheet=ss.getSheetByName(tab);
    if(!sheet)throw Error('Thiếu tab '+tab+'. Chưa xóa dữ liệu.');
    const titles=sheet.getRange(head,1,1,width).getDisplayValues()[0];
    if(checks.some(([col,label])=>String(titles[col-1]).trim()!==label))
      throw Error('Tiêu đề '+tab+' khác mẫu. Kiểm tra cấu trúc trước khi xóa.');
    const n=Math.max(0,sheet.getLastRow()-head);
    stamp.push([sheet.getSheetId(),n]);
    if(n)parts.push(sheet.getRange(head+1,1,n,width));
    return n;
  });
  const report=ss.getSheetByName('Tong_Hop'), stock=ss.getSheetByName('Nhap_Xuat_Ton');
  const cards=['A5','C5','E5','G5'].map(cell=>report.getRange(cell));
  const labels=[report.getRange('A1'),report.getRange('A2'),stock.getRange('A2')];
  if(parts.concat(cards,labels).some(r=>!r.canEdit()))throw Error('Thiếu quyền sửa vùng dữ liệu. Chưa xóa.');
  return {parts,cards,labels,mark:JSON.stringify(stamp),logRows:counts[0],products:counts[1]};
}
function bngClear71_(plan){
  const p=PropertiesService.getScriptProperties(),u=bngUser_();
  // Chặn nhập lại từ nguồn cũ trước khi xóa dòng. Không đụng tới Drive.
  p.deleteProperty('BNG_FOLDERS_7');
  const handlers=['runBNGAuto','scanAllInvoices','syncInventoryV4','refreshInventoryV4'];
  bngClocks_().filter(t=>handlers.includes(t.getHandlerFunction())).forEach(t=>ScriptApp.deleteTrigger(t));
  ['BNG_TEMP76','BNG_PDF_SCAN_V1','BNG_PDF_SCAN_V2','BNG_PDF_SCAN_V3','BNG_REPORT_INPUT_V1','BNG_REFRESH_PENDING','BNG_STOCK_AUDIT_V1','BNG_GEM_INVOICES_V1','BNG_SHARED_SCHED_V1','BNG_SHARED_JOB_V1','BNG_SHARED_LAST_V1','BNG_SHARED_STOP_V1']
    .forEach(k=>p.deleteProperty(k));
  ['BNG_GEM_APPROVE','BNG_GEM_AUTO','BNG_GEM_MODEL','BNG_GEM_KEY','BNG_GEM_RETRY','clock6','minutes6','job6','last6','stop6','BNG_SHARED_OPERATOR_V1','approved7','BNG_PDF_SCAN_V1'].forEach(k=>u.deleteProperty(k));
  // Dọn kết quả trước, nhật ký nguồn cuối cùng. Giữ nguyên tên và vị trí tab.
  plan.parts.slice().reverse().forEach(r=>{r.clearContent();r.clearNote();});
  plan.cards.forEach(r=>r.setValue(0));
  plan.labels[0].setValue('BÁO CÁO NHẬP - XUẤT - TỒN & THUẾ GTGT');
  plan.labels[1].setValue('Chưa có hóa đơn');
  plan.labels[2].setValue('Tồn cuối = Tồn đầu + Nhập − Bán');
  SpreadsheetApp.flush();
}

function bngDraftOption76(){
  const ui=SpreadsheetApp.getUi(), props=PropertiesService.getScriptProperties();
  const mode=props.getProperty('BNG_TEMP76')==='OFF'?'TẮT':'BẬT';
  const action=ui.alert('Tính hàng chưa cấp số vào kho? Hiện tại: '+mode,
    'Có = cộng số lượng tạm. Không = chỉ lưu trong BNG_LOG. Hủy = giữ nguyên. Áp dụng chung cho kho. Cả hai chế độ đều loại tiền và VAT của bản tạm khỏi tổng chính thức.',ui.ButtonSet.YES_NO_CANCEL);
  if(action!==ui.Button.YES && action!==ui.Button.NO)return;
  return bngSharedTask_('Tùy chọn nhập tạm',()=>{
    props.setProperty('BNG_TEMP76',action===ui.Button.YES?'ON':'OFF');
    const log=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('BNG_LOG');
    if(log && log.getLastRow()>1)refreshInventoryV4();
  });
}

// Khôi phục theo cấu hình MEKONGSTEM. Không bật lại dòng đã chọn Bỏ qua.
function restoreSuppliers761(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(5000))throw Error('Kho đang bận. Hãy đợi lượt quét hoàn tất rồi thử lại.');
  let message;
  try{
    const tab=bngSupplierSheet74_();
    const existing=bngSuppliers74_();
    const defaults=[
      ['0319158591','OHSTEAM','Theo dõi','Linh kiện STEM'],
      ['0315681874','ADT','Theo dõi','Linh kiện STEM']
    ];
    const missing=defaults.filter(r=>!existing.has(r[0]));
    if(missing.length){
      const last=tab.getLastRow(), max=tab.getMaxRows();
      if(last+missing.length>max)tab.insertRowsAfter(max,last+missing.length-max);
      tab.getRange(last+1,1,missing.length,1).setNumberFormat('@');
      tab.getRange(last+1,1,missing.length,4).setValues(missing);
      SpreadsheetApp.flush();
    }
    const current=bngSuppliers74_();
    const off=defaults.filter(r=>!current.get(r[0])?.active).map(r=>r[1]);
    message=off.length?'Đang Bỏ qua trong BNG_NCC • '+off.join(', ')+'. Kiểm tra cột C.':'Đang theo dõi OHSTEAM và ADT. Mở Bảng điều khiển → Chạy ngay.';
  }finally{lock.releaseLock();}
  ss.toast(message,'Kho BNG',12);
}
