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
function bngView() {
  const u=bngUser_(), ts=bngTargets_();
  const job=JSON.parse(u.getProperty('job6')||'{}');
  if(job.busy && Date.now()-job.start>420000) {
    job.busy=false; job.text='Lượt trước bị gián đoạn. Kiểm tra mục Lần thực thi.';job.error=true;
  }
  const known=ts.length===1 && ts[0].getUniqueId()===u.getProperty('clock6');
  const config=bngConfig7_();
  const p=PropertiesService.getScriptProperties();
  return {stockAudit:JSON.parse(p.getProperty('BNG_STOCK_AUDIT_V1')||'null'),reportPending:!!p.getProperty('BNG_REFRESH_PENDING'),gemini:bngAutoSkuState_(),configured:!!config,approved:!!config && config.rev===u.getProperty('approved7'),count:ts.length,minutes:known?Number(u.getProperty('minutes6')):null,
    job:job,stopping:!!(job.busy && u.getProperty('stop6')===job.id),
    last:JSON.parse(u.getProperty('last6')||'null')};
}
function bngSchedule(minutes) {
  if(![0,1,5,10,15,30,60].includes(minutes)) throw Error('Chu kỳ không hợp lệ.');
  const guard=LockService.getDocumentLock();
  guard.waitLock(5000);
  try {
    const old=bngTargets_(), u=bngUser_();
    if(minutes) {
      const config=bngConfig7_();
      if(!config || config.rev!==u.getProperty('approved7')) throw Error('Xác nhận hai thư mục trên panel trước khi bật lịch.');
      const conflict=bngClocks_().some(t=>['scanAllInvoices','syncInventoryV4','refreshInventoryV4'].includes(t.getHandlerFunction()));
      if(conflict) throw Error('Kiểm tra lịch quét hoặc làm mới cũ trong Triggers trước khi bật.');
      const ss=SpreadsheetApp.getActiveSpreadsheet();
      for(const name of ['BNG_LOG','BNG_DM','Tong_Hop','Nhap_Xuat_Ton','Nhap_Kho_HoaDon_Vao','Ban_Ra_HoaDon_Ra'])
        if(!ss.getSheetByName(name)) throw Error('Thiếu sheet '+name);
      const builder=ScriptApp.newTrigger('runBNGAuto').timeBased();
      const fresh=(minutes===60?builder.everyHours(1):builder.everyMinutes(minutes)).create();
      u.setProperties({clock6:fresh.getUniqueId(),minutes6:String(minutes)});
    }
    old.forEach(t=>ScriptApp.deleteTrigger(t));
    if(!minutes){u.deleteProperty('clock6');u.deleteProperty('minutes6');}
    return bngView();
  } finally {guard.releaseLock();}
}
function installBNGTrigger(){return bngSchedule(5);}
function removeBNGTrigger(){return bngSchedule(0);}
function bngStop(id) {
  const u=bngUser_(), job=JSON.parse(u.getProperty('job6')||'{}');
  if(job.busy && job.id===id) u.setProperty('stop6',id);
  return bngView();
}
let bngCurrent6_='';
function bngStopping_() {
  return !!bngCurrent6_ && bngUser_().getProperty('stop6')===bngCurrent6_;
}
function runBNGAuto(e){return bngRun_(false, e && e.triggerUid?'Theo lịch':'Thủ công');}
function bngRefresh(){return bngRun_(true,'Báo cáo');}
function bngRun_(onlyReport,mode) {
  const lock=LockService.getUserLock();
  if(!lock.tryLock(100)) return bngView();
  const u=bngUser_(), p=PropertiesService.getScriptProperties();
  const key='BNG_REPORT_INPUT_V1', pending='BNG_REFRESH_PENDING';
  const job={busy:true,id:Utilities.getUuid(),start:Date.now(),mode:mode};
  let aiCheckpointReady=false;
  bngCurrent6_=job.id;
  function stage(text){job.text=text;u.setProperty('job6',JSON.stringify(job));}
  try {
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
      job.busy=false;job.end=Date.now();
      const json=JSON.stringify(job);
      u.setProperties({job6:json,last6:json});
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
    const active=SpreadsheetApp.getActiveSpreadsheet();
    const current=bngResetPlan71_(active);
    if(plan.mark!==current.mark)throw Error('Bảng hoặc cấu hình đã thay đổi. Mở lại hộp xác nhận.');
    bngClear71_(current);
    active.toast('Đã làm trống kho. Thêm nhà cung cấp hoặc chọn Kho BNG → Khôi phục OHSTEAM và ADT trước khi quét nguồn mới.');
    return true;
  }finally{locks.reverse().forEach(g=>g.releaseLock());}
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
  ['BNG_TEMP76','BNG_PDF_SCAN_V1','BNG_PDF_SCAN_V2','BNG_PDF_SCAN_V3','BNG_REPORT_INPUT_V1','BNG_REFRESH_PENDING','BNG_STOCK_AUDIT_V1','BNG_GEM_INVOICES_V1']
    .forEach(k=>p.deleteProperty(k));
  ['BNG_GEM_APPROVE','BNG_GEM_AUTO','BNG_GEM_MODEL','BNG_GEM_KEY','BNG_GEM_RETRY','clock6','minutes6','job6','last6','stop6','approved7','BNG_PDF_SCAN_V1'].forEach(k=>u.deleteProperty(k));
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
  props.setProperty('BNG_TEMP76',action===ui.Button.YES?'ON':'OFF');
  const log=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('BNG_LOG');
  if(log && log.getLastRow()>1)refreshInventoryV4();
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
