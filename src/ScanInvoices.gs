// Kho BNG • ScanInvoices
function scanAllInvoices(event) {
  if(bngSkipOldClock_(event))return;
  return bngCurrent6_?scanAllInvoices_():bngSharedTask_('Quét hóa đơn',scanAllInvoices_);
}
function scanAllInvoices_() {
  const key = 'BNG_PDF_SCAN_V3';
  const deadline = Date.now() + 4.5 * 60 * 1000;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw new Error('Đang có lượt quét khác.');
  try {
    const cfg=bngConfig7_();
    if(!cfg || (bngExpected7_ && cfg.rev!==bngExpected7_)) throw Error('Mở Thiết lập thư mục và kiểm tra lại cấu hình.');
    const folders=[{type:'IMPORT',id:cfg.input},{type:'EXPORT',id:cfg.output}];
    const suppliers=bngSuppliers74_();
    const scope=bngHash_(JSON.stringify(Array.from(suppliers,([id,x])=>[id,x.active]).sort()));
    const log = openBngLog_(suppliers);
    const props = PropertiesService.getScriptProperties();
    const previous=JSON.parse(props.getProperty(key)||'null');
    const state=previous && previous.rev===cfg.rev && previous.scope===scope ? previous : {
      rev:cfg.rev,scope:scope,
      index: 0, token: null, IMPORT: {ok:0, skipped:0, duplicate:0, review:0, errors:0}, EXPORT: {ok:0, skipped:0, duplicate:0, review:0, errors:0}
    };
    function failure(type,id,name,stage,e,folder) {
      const msg=stage+' • '+String(e.message||e).slice(0,1500);
      const ref='ERR|'+type+'|'+(folder?'DIR':'PDF')+'|'+id;
      const safe=/^\s*[=+@-]/.test(name)?"'"+name:name;
      const row=[new Date(),ref,id,safe,type,'','ERROR','','','','','','','',msg,''];
      if(!state.firstError)state.firstError=(type+' • '+name+' • '+msg).slice(0,350);
      console.error(type+' | '+name+' | '+msg);
      // Lưu một dòng lỗi cho từng ID. Không đưa lỗi vào chỉ mục file đã xử lý.
      const old=id && log.failed.get(ref);
      if(old && old.reason===msg && old.name===safe)return;
      writeAt(row,old);
    }
    function writeAt(row,old){
      let pos=log.sheet.getLastRow()+1;
      if(old){
        const check=log.sheet.getRange(old.pos,2,1,6).getValues()[0];
        if(check[0]!==old.key || check[5]!==old.row[6] || !['ERROR','IGNORED','DRAFT'].includes(check[5]))throw Error('BNG_LOG vừa thay đổi, hãy quét lại.');
        pos=old.pos;
      }
      const capacity=log.sheet.getMaxRows();
      if(pos>capacity){
        log.sheet.insertRowsAfter(capacity,Math.max(100,pos-capacity));
        bngEnsureLogColors_(log.sheet);
      }
      log.sheet.getRange(pos,1,1,row.length).setValues([row]);
      SpreadsheetApp.flush();
    }
    const save = () => props.setProperty(key, JSON.stringify(state));
    while (state.index < folders.length) {
      const {type, id} = folders[state.index];
      const stats = state[type];
      let files;
      try {
        files = state.token ? DriveApp.continueFileIterator(state.token)
          : DriveApp.getFolderById(id).getFilesByType(MimeType.PDF);
      } catch (e) {
        if (state.token) throw new Error('Không thể tiếp tục ' + type +
          '. Kiểm tra quyền Drive. Nếu mã hết hạn, chạy resetInvoiceScan rồi quét lại. ' + e.message);
        failure(type,id,'[Thư mục '+type+']','Mở thư mục',e,true);
        stats.folderError = true;
        state.index++;
        save();
        continue;
      }
      const dirErr=log.failed.get('ERR|'+type+'|DIR|'+id);
      if(dirErr){
        const fixed=dirErr.row.slice();
        fixed[6]='RESOLVED';fixed[15]='Đã mở lại được thư mục';
        writeAt(fixed,dirErr);
      }
      while (files.hasNext()) {
        if (Date.now() >= deadline || (typeof bngStopping_ === "function" && bngStopping_())) {
          state.token = files.getContinuationToken();
          save();
          console.log('Đã lưu tiến độ. Chạy lại scanAllInvoices để tiếp tục.', state.IMPORT, state.EXPORT);
          return;
        }
        const file = files.next();
        let writing = false, fileId='', stage='Đọc thông tin PDF';
        let name = '(chưa lấy được tên)';
        try {
          name = file.getName();
          fileId = file.getId();
          const version = type + ':' + fileId + ':' + file.getLastUpdated().getTime();
          if (log.seen.has(version)) {
            stats.skipped++;
          } else {
            stage="Đọc nội dung PDF";
            const hash = bngHash_(file.getBlob().getBytes());
            const exact = log.pdf.get(type + hash);
            // Chỉ tái sử dụng dữ liệu của bản đã được chấp nhận, trong đúng thư mục.
            let invoice, excluded;
            if(exact) invoice=exact.invoice;
            else {
              stage='OCR';
              const raw=bngSource76_(hash) || readPDF(fileId);
              stage='Phân tích hóa đơn';
              const parsed=bngClassify73_(raw,type,suppliers);
              invoice=parsed.invoice;
              if(!invoice)excluded=parsed;
            }
            stage='Kiểm tra phiên bản PDF';
            const current = DriveApp.getFileById(fileId).getLastUpdated().getTime();
            if (version !== type + ':' + fileId + ':' + current)
              throw Error('PDF thay đổi khi đang xử lý. Thử lại ở lượt sau.');
            if(excluded){
              const status=log.ids.has(fileId)?'REVIEW':excluded.status;
              const safe=/^\s*[=+@-]/.test(name)?"'"+name:name;
              const why=(log.ids.has(fileId)?'File đã xử lý thay đổi • ':'')+excluded.reason;
              const row=[new Date(),version,fileId,safe,type,'',status,'','','','','','',hash,why,''];
              writing=true;
              writeAt(row,log.failed.get('ERR|'+type+'|PDF|'+fileId));
              log.index(row);
              writing=false;
              if(status==='IGNORED'){
                stats.ignored=(stats.ignored||0)+1;
                stats.skipped++;
              } else stats.review++;
              console.log(status+' | '+name+' | '+why);
            } else {
              stage='Đối chiếu hóa đơn';
              let keyHD,status='OK',reason='',ref='';
              if(invoice.draft){
                // Không so trùng nội dung, số, tên hay chữ ký nghiệp vụ đối với bản chưa cấp số.
                const nameRef=name.match(/(?:^|[^A-Z0-9])(BH[0-9]{3,})(?![0-9])/i);
                invoice.number='TAM-'+fileId;
                invoice.reference=nameRef?nameRef[1].toUpperCase():'ID-'+fileId.slice(-8);
                keyHD=[invoice.sellerTaxCode,invoice.symbol.toUpperCase(),invoice.number].join('|');
                status='DRAFT';
                reason='Chưa cấp số • Tham chiếu '+invoice.reference+' • Từng file được tính riêng. Không cộng tiền và VAT vào tổng chính thức.';
              } else {
                const entry=bngEntry_(invoice);
                keyHD=entry.key;
                const old=log.byKey.get(keyHD),similar=log.content.get(entry.signature);
                if(old){
                  ref=old.id;
                  status=old.signature===entry.signature?'DUPLICATE':'REVIEW';
                  reason=exact?'PDF giống hệt':status==='DUPLICATE'?'Trùng khóa và chi tiết hóa đơn':'Trùng khóa, khác chi tiết';
                }else if(log.ids.has(fileId)||similar||log.pending.has(keyHD)){
                  status='REVIEW';
                  ref=(similar&&similar.id)||(log.pending.get(keyHD)||fileId);
                  reason=similar?'Cùng ngày, MST và chi tiết nhưng khác khóa':log.ids.has(fileId)?'File cũ đổi khóa':'Khóa đang chờ đối chiếu';
                }
              }
              const json = JSON.stringify(invoice);
              if (json.length > 48000) throw Error('JSON quá dài để lưu trong một ô');
              const row = [new Date(),version,fileId,/^[=+@-]/.test(name) ? "'" + name : name,
                type,keyHD,status,invoice.date,invoice.items.length,invoice.subTotal,
                invoice.taxTotal,invoice.grandTotal,json,hash,reason,ref ? 'ID: '+ref : ''];
              writing = true;
              const draftSlot=log.drafts.get(type+'|'+fileId);
              const errSlot=log.failed.get('ERR|'+type+'|PDF|'+fileId);
              writeAt(row,draftSlot || errSlot);
              if(draftSlot && errSlot){
                const fixed=errSlot.row.slice();fixed[6]='RESOLVED';fixed[15]='Đã cập nhật lại tệp';
                writeAt(fixed,errSlot);
              }
              log.index(row);
              writing = false;
              const countKey=status.toLowerCase();
              stats[countKey]=(stats[countKey]||0)+1;
              console.log(status + ' | ' + name + ' | ' + keyHD);
            }
          }
        } catch (e) {
          if (writing) throw e; // Dừng khi trạng thái ghi chưa chắc chắn.
          stats.errors++;
          failure(type,fileId,name,stage,e,false);
        }
        state.token = files.getContinuationToken();
        save();
      }
      state.index++;
      state.token = null;
      save();
    }
    props.deleteProperty(key);
    const summary = {IMPORT:state.IMPORT, EXPORT:state.EXPORT};
    if(state.firstError)summary.firstError=state.firstError;
    console.log('Kết thúc lượt quét: ' + JSON.stringify(summary));
    return summary;
  } finally {
    lock.releaseLock();
  }
}

// Chỉ xóa vị trí quét đã lưu của dự án, không xóa file.
function resetInvoiceScan() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw new Error('Đang quét, chưa thể đặt lại.');
  try {
    PropertiesService.getScriptProperties().deleteProperty('BNG_PDF_SCAN_V3');
  } finally {
    lock.releaseLock();
  }
}

// Mỗi phiên bản file có một dòng. Chỉ dùng dòng OK khi tính kho.
// REVIEW giữ nguyên bản OK cũ để người dùng đối chiếu. Không tự đảo giao dịch.
function openBngLog_(suppliers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw Error('Chạy trong dự án Apps Script gắn với Google Sheets.');
  const sheet = ss.getSheetByName('BNG_LOG') || ss.insertSheet('BNG_LOG');
  const headers = ['Thời điểm','Phiên bản','Drive ID','Tên PDF','Loại','Khóa hóa đơn',
    'Trạng thái','Ngày HĐ','Số dòng','Trước thuế','Thuế','Thanh toán','JSON'];
  if (!sheet.getLastRow()) {
    sheet.getRange(1,1,1,headers.length).setValues([headers])
      .setBackground('#153652').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.getRange('H:H').setNumberFormat('@');
    sheet.getRange('J:L').setNumberFormat('#,##0');
    sheet.getRange('M:M').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    sheet.setColumnWidth(4,220);
    sheet.setColumnWidth(6,260);
    sheet.setColumnWidths(10,3,120);
  }
  const extra = ['SHA-256 PDF','Lý do','Tham chiếu'];
  const rows = sheet.getRange(1,1,sheet.getLastRow(),16).getValues();
  const first = rows.shift();
  if (JSON.stringify(first.slice(0,13)) !== JSON.stringify(headers))
    throw Error('Cột A:M của BNG_LOG khác cấu trúc V2.');
  if (JSON.stringify(first.slice(13)) !== JSON.stringify(extra)) {
    const area = sheet.getRange(1,14,sheet.getLastRow(),3);
    if (!area.isBlank()) throw Error('Cột N:P đã có dữ liệu. Dừng để bảo vệ sheet.');
    sheet.getRange(1,14,1,3).setValues([extra]).setBackground('#153652')
      .setFontColor('#ffffff').setFontWeight('bold');
    sheet.setColumnWidth(15,300);
  }
  bngEnsureLogColors_(sheet);
  const seen = new Set(), ids = new Set(), byKey = new Map(), pdf = new Map();
  const content = new Map(), pending = new Map();
  const failed=new Map(),drafts=new Map();
  function index(row,i) {
    if(row[6]==='ERROR'){
      failed.set(row[1],{pos:i+2,key:row[1],reason:row[14],name:row[3],row:row});
      return;
    }
    if(row[6]==='RESOLVED')return;
    if (!row[1] && !row[6]) return;
    const id = String(row[2]);
    // Lưu MST tại cột O. Chỉ mở lại hóa đơn từng bỏ qua vì cấu hình NCC.
    if(suppliers && row[6]==='IGNORED' && row[4]==='IMPORT' && Number.isInteger(i)){
      const match=String(row[14]).match(/^(?:Nhà cung cấp chưa hỗ trợ|Nhà cung cấp tạm ngừng|Dịch vụ ngoài kho) • MST (\d{10}(?:-\d{3})?)$/);
      const supplier=match && suppliers.get(match[1]);
      if(supplier && supplier.active){
        failed.set('ERR|IMPORT|PDF|'+id,{pos:i+2,key:row[1],reason:row[14],name:row[3],row:row});
        return;
      }
    }
    seen.add(row[1]);
    if(row[6]==='IGNORED' || (row[6]==='REVIEW' && !row[5]))return;
    if(row[6]==='DRAFT'){
      if(Number.isInteger(i))drafts.set(row[4]+'|'+id,{pos:i+2,key:row[1],row:row});
      return;
    }
    ids.add(id);
    if (row[6] === 'REVIEW') pending.set(row[5],id);
    if (row[6] !== 'OK') return;
    const entry = bngEntry_(JSON.parse(row[12]));
    entry.id = id;
    if (entry.key !== row[5] || entry.invoice.type !== row[4] || byKey.has(entry.key))
      throw Error('Kiểm tra khóa hoặc dòng OK trùng trong BNG_LOG: ' + row[5]);
    byKey.set(entry.key,entry);
    content.set(entry.signature,entry);
    if (row[13]) pdf.set(row[4] + row[13],entry);
  }
  rows.forEach(index);
  return {sheet,seen,ids,byKey,pdf,content,pending,index,failed,drafts};
}

// Màu nhật ký do cột G quyết định, không phụ thuộc màu trực tiếp từng dòng.
// Quy tắc cuối bắt trạng thái mới/chưa nhận diện để không nhầm với thành công.
function bngLogPalette_(){
  return [
    ['ERROR','#b3261e','#fce8e6'],
    ['OK','#137333','#e6f4ea'],
    ['REVIEW','#805500','#fff4ce'],
    ['DRAFT','#174ea6','#e8f0fe'],
    ['DUPLICATE','#6b3da8','#f3e8fd'],
    ['IGNORED','#5f6368','#f1f3f4'],
    ['RESOLVED','#00695c','#e0f2f1'],
    ['', '#805500','#fff4ce']
  ];
}

function bngEnsureLogColors_(sheet){
  try {
    if(sheet.getRange(1,7).getValue()!=='Trạng thái')return;
    const n=sheet.getMaxRows()-1;
    if(n<1)return;
    const area=sheet.getRange(2,1,n,16);
    const marker='BNG_LOG_STATUS';
    // Dùng biểu thức không có dấu phân cách đối số để tương thích locale.
    const specs=bngLogPalette_().map(([status,font,bg])=>({
      formula:'=($G2'+(status?'="'+status+'"':'<>""')+')=(N("'+marker+'")=0)',font,bg
    }));
    const rules=sheet.getConditionalFormatRules();
    const condition=r=>r.getBooleanCondition();
    const formula=r=>{
      const c=condition(r);
      return c && c.getCriteriaType()===SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA
        ? String(c.getCriteriaValues()[0]) : '';
    };
    const managed=r=>formula(r).includes('N("'+marker+'")');
    const hex=color=>{
      try{return color.asRgbColor().asHexString().toLowerCase();}catch(e){return '';}
    };
    const matches=(r,s)=>{
      if(!r || formula(r)!==s.formula)return false;
      const ranges=r.getRanges(), c=condition(r);
      return ranges.length===1 && ranges[0].getA1Notation()===area.getA1Notation() &&
        hex(c.getFontColorObject())===s.font && hex(c.getBackgroundObject())===s.bg;
    };
    // Không tạo quy tắc trùng, tự sửa khi phạm vi tăng hoặc thứ tự bị thay đổi.
    const managedCount=rules.filter(managed).length;
    if(managedCount===specs.length && specs.every((s,i)=>matches(rules[i],s)))return;
    // Xóa riêng màu đỏ trực tiếp tồn đọng từ trước, không đụng dữ liệu/định dạng số.
    if(!managedCount && sheet.getLastRow()>1)
      sheet.getRange(2,1,sheet.getLastRow()-1,16).setFontColor('#203851');
    const newRules=specs.map(s=>SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(s.formula).setFontColor(s.font).setBackground(s.bg)
      .setRanges([area]).build());
    // Ưu tiên quy tắc theo trạng thái; giữ lại quy tắc riêng khác của người dùng.
    sheet.setConditionalFormatRules(newRules.concat(rules.filter(r=>!managed(r))));
  } catch(e){
    // Lỗi trình bày không được làm gián đoạn quét hoặc tính tồn kho.
    console.warn('BNG_LOG: chưa cập nhật được màu trạng thái • '+String(e.message||e));
  }
}

function bngHash_(value) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value)
  );
}

// Tách khóa định danh và dấu vết nghiệp vụ. Tên file không tham gia so khớp.
function bngEntry_(invoice) {
  const norm = s => String(s).normalize('NFC').toLowerCase().replace(/\s+/g,'');
  const number = invoice.number.replace(/^0+(?=\d)/,'');
  const key = [invoice.sellerTaxCode,invoice.symbol.toUpperCase(),number].join('|');
  const lines = invoice.items.map(x => JSON.stringify([
    norm(x.name),norm(x.unit),x.quantity,x.unitPrice,x.discount,norm(x.vat),x.amount,x.isShipping
  ])).sort();
  const signature = bngHash_(JSON.stringify([invoice.type,invoice.sellerTaxCode,
    invoice.date,invoice.subTotal,invoice.taxTotal,invoice.grandTotal,lines]));
  return {key,signature,invoice};
}

// Cấu hình dùng chung theo bảng tính. Tài khoản của trigger xác nhận riêng.
let bngExpected7_='';
function bngConfig7_(){
  const c=JSON.parse(PropertiesService.getScriptProperties().getProperty('BNG_FOLDERS_7')||'null');
  return c && c.ss===SpreadsheetApp.getActiveSpreadsheet().getId()?c:null;
}
function bngGetFolders(){
  const c=bngConfig7_();
  return c ? {input:c.input,output:c.output,rev:c.rev} : {input:'',output:'',rev:''};
}
function bngFolderId7_(s,label){
  const v=String(s||'').trim();
  if(/^[a-zA-Z0-9_-]{10,}$/.test(v))return v;
  const m=v.match(/^https:\/\/drive\.google\.com\/(?:drive\/(?:u\/\d+\/)?)?folders\/([\w-]{10,})(?:[/?#]|$)/i);
  if(!m)throw Error('Hóa đơn '+label+': dán ID hoặc link Drive có /folders/.');
  return m[1];
}
function bngCheckFolders(input,output){
  const a=bngFolderId7_(input,'vào'),b=bngFolderId7_(output,'ra');
  if(a===b)throw Error('Cần chọn hai thư mục khác nhau.');
  if(typeof Drive==='undefined'||!Drive.Files)throw Error('Trong Apps Script, thêm dịch vụ Drive API v3.');
  if(typeof parseInvoice!=='function'||typeof readPDF!=='function'||typeof refreshInventoryV4!=='function')
    throw Error('Kiểm tra các module readPDF, InvoiceParser và InventoryV4.');
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  for(const name of ['BNG_LOG','BNG_DM','Tong_Hop','Nhap_Xuat_Ton','Nhap_Kho_HoaDon_Vao','Ban_Ra_HoaDon_Ra'])
    if(!ss.getSheetByName(name))throw Error('Thiếu '+name+'. Chạy setupBNG để tạo các sheet còn thiếu.');
  function inspect(id,label){
    try{
      const f=DriveApp.getFolderById(id);
      if(f.isTrashed())throw Error('Thư mục trong thùng rác.');
      const pdf=f.getFilesByType(MimeType.PDF).hasNext();
      return {name:f.getName(),pdf:pdf};
    } catch(e){throw Error('Không đọc được thư mục '+label+'. Kiểm tra ID, thùng rác và quyền truy cập trực tiếp của tài khoản.');}
  }
  return {input:a,output:b,a:inspect(a,'vào'),b:inspect(b,'ra')};
}
function bngSaveFolders(input,output,rev){
  const checked=bngCheckFolders(input,output);
  return bngControl_(()=>{
    if(bngSharedBusy_())throw Error('Đợi lượt kho đang chạy hoàn tất trước khi lưu thư mục.');
    const lock=LockService.getScriptLock();
    if(!lock.tryLock(1000))throw Error('Đang xử lý dữ liệu. Thử lưu lại khi lượt chạy kết thúc.');
    try{
      const prev=bngGetFolders();
      if(prev.rev!==rev)throw Error('Cấu hình vừa được thay đổi. Mở lại phần cài đặt.');
      const changed=prev.input!==checked.input || prev.output!==checked.output;
      const next={ss:SpreadsheetApp.getActiveSpreadsheet().getId(),input:checked.input,output:checked.output,
        rev:changed?Utilities.getUuid():prev.rev};
      const props=PropertiesService.getScriptProperties();
      if(changed){
        props.setProperty('BNG_FOLDERS_7',JSON.stringify(next));
        ['BNG_PDF_SCAN_V3','BNG_REPORT_INPUT_V1','BNG_REFRESH_PENDING'].forEach(k=>props.deleteProperty(k));
      }
      PropertiesService.getUserProperties().setProperty('approved7',next.rev);
      const shared=bngSharedRead_();
      if(shared){
        if(changed){shared.enabled=false;shared.next=0;shared.approvedRev='';}
        if(bngSharedOwner_(shared))shared.approvedRev=next.rev;
        bngSharedWrite_(shared);
      }
      return {rev:next.rev,changed:changed};
    }finally{lock.releaseLock();}
  });
}

// Dùng quy tắc xác định, không dựa vào tên PDF hay yêu cầu có chữ STEM.
function bngText73_(v){
  return String(v||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .replace(/đ/g,'d').replace(/\s+/g,' ').trim();
}
function bngService73_(v){
  const s=bngText73_(v).replace(/\s/g,'');
  return /^(?:phidichvu|dichvu|chiphidichvu|phibaocao|phiketoan|phituvan|phithue|tienthue|tiendien|tiennuoc|cuocinternet|cuocvienthong|hocphi|phidaotao|phigiangday|phibaotri|phisuachua|phibanhang|phigiaohang|phivanchuyen)/.test(s);
}
function bngFilter73_(raw,type,suppliers){
  const s=bngText73_(raw), compact=s.replace(/\s/g,'');
  if(!compact)throw Error('OCR trống, chưa thể phân loại.');
  const bng='2001396439';
  const known=[...suppliers.keys(),bng];
  const mark=s.search(/(?:ten nguoi mua|ho ten nguoi mua|don vi mua hang|ten don vi mua|thong tin nguoi mua|ben mua)/);
  const top=mark<0?s:s.slice(0,mark);
  const m=top.match(/(?:ma so thue|\bmst)\s*[:.]?\s*((?:\d\s*){10}(?:-\s*(?:\d\s*){3})?)(?!\s*\d)/);
  const id=m?m[1].replace(/\s/g,''):'';
  const head=top.replace(/\s/g,'');
  const supplier=suppliers.get(id);
  if(type==='IMPORT' && supplier && !supplier.active)
    return {status:'IGNORED',reason:'Nhà cung cấp tạm ngừng • MST '+id};
  const supported=id===bng || !!(supplier && supplier.active);
  const looksKnown=/ohsteam|ohstem|giaoducadt|giaoducbng/.test(head) && (mark>=0 || !id);
  const isInvoice=/hoadon|mccqt|macuacoquanthue/.test(compact);
  const service=/phidichvubaocao|dichvubaocaothue|dichvuketoan|cuocvienthong|cuocinternet|tienthuevanphong|phidichvudaotao|phigiangday|hocphi/.test(compact);
  const table=compact.split(/stt|tenhanghoa/).pop();
  const goods=/arduino|esp32|yolo:bit|yolouno|cambien|module|dongco|robot|bo[ck]it|linhkien|machuno|orc(k[12]|junior)|thietbistem/.test(table);
  if(!isInvoice && !id)throw Error('Không đủ thông tin nhận dạng hóa đơn, kiểm tra OCR.');
  if(!supported && !id && (looksKnown || known.some(v=>head.includes(v) && !id)))return null;
  if(supported && ((id===bng) !== (type==='EXPORT')))return null;
  if(supported && /hoadondieuchinh|hoadonthaythe/.test(compact))return null;
  if(!supported){
    if(service && goods)return {status:'REVIEW',reason:'Có dấu hiệu hàng STEM và dịch vụ, cần đối chiếu'};
    if(service)return {status:'IGNORED',reason:'Dịch vụ ngoài kho'+(id?' • MST '+id:'')};
    if(id)return {status:'IGNORED',reason:'Nhà cung cấp chưa hỗ trợ • MST '+id};
    if(isInvoice && /kyhieu|nguoiban|donviban|thanhtien/.test(compact))
      return {status:'IGNORED',reason:'Mẫu hóa đơn chưa nhận diện được bên bán'};
    throw Error('OCR thiếu thông tin bên bán, cần kiểm tra.');
  }
  return null;
}
function bngClassify73_(raw,type,suppliers){
  suppliers=suppliers||bngSuppliers74_();
  const outside=bngFilter73_(raw,type,suppliers);
  if(outside)return outside;
  let invoice;
  try {invoice=parseInvoice(raw,type,suppliers);}
  catch(e){
    // Mẫu đã biết nhưng có dịch vụ ở đơn vị lạ: giữ để kiểm tra, không nuốt lỗi số liệu.
    const compact=bngText73_(raw).replace(/\s/g,'');
    const service=/phidichvu|dichvubaocao|dichvuketoan|dichvudaotao|phigiangday|hocphi|tienthuevanphong/.test(compact);
    if(service && /dòng nhập|dòng xuất|dịch vụ chưa phân loại|bảng nhập|bảng VNPT/.test(e.message))
      return {status:'REVIEW',reason:'Có dịch vụ, chưa xác minh được toàn bộ dòng hàng • '+e.message};
    if(type==='IMPORT' && /thiếu hoặc sai (bảng nhập|MST mua|tên bên bán|MST bán)/.test(e.message))
      return {status:'REVIEW',reason:'Mẫu nhập chưa tương thích • '+e.message};
    throw e;
  }
  const goods=invoice.items.filter(x=>!x.isShipping);
  const count=goods.filter(x=>bngService73_(x.name)).length;
  if(!goods.length || count===goods.length)return {status:'IGNORED',reason:'Chỉ có dịch vụ hoặc vận chuyển'};
  if(count)return {status:'REVIEW',reason:'Có cả hàng hóa và dịch vụ, cần đối chiếu nguyên hóa đơn'};
  return {invoice};
}
