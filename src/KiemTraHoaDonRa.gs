// Chỉ đọc • BNG • Chạy kiemTraHoaDonRa từ Apps Script.
// Không OCR, không thay đổi dữ liệu, trigger, quyền hoặc vị trí quét.
function kiemTraHoaDonRa(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const c=bngGetFolders(), log=ss.getSheetByName('BNG_LOG');
  if(!log)throw Error('Không có BNG_LOG. Kiểm tra đúng bảng tính.');
  if(!c.output)throw Error('Chưa cấu hình thư mục ra cho bảng tính này. Vào Kho BNG → Cài đặt tự động.');
  const rows=log.getLastRow()>1?log.getRange(2,2,log.getLastRow()-1,6).getValues():[];
  const out=rows.filter(r=>r[3]==='EXPORT');
  const byId=new Set(out.map(r=>String(r[1])));
  const prop=PropertiesService.getScriptProperties();
  const state=JSON.parse(prop.getProperty('BNG_PDF_SCAN_V3')||'null');
  const phase=!state?'Không có lượt quét lưu dở':state.rev!==c.rev?'Tiến độ thuộc cấu hình khác':
    ['Đang ở hóa đơn VÀO','Đang ở hóa đơn RA','Đã duyệt hết hai thư mục'][state.index]||'Chưa xác định';
  const r={tienDo:phase,choLamMoi:!!prop.getProperty('BNG_REFRESH_PENDING'),
    daXacNhan:PropertiesService.getUserProperties().getProperty('approved7')===c.rev,
    dongExport:out.length,exportOK:out.filter(x=>x[5]==='OK').length,
    trungThuMucVao:c.input===c.output,pdfTrucTiep:0,pdfChuaCoTrongLog:0,viDuChuaGhi:[],
    loiTatPDF:0,duoiPDFKhacDinhDang:0,thuMucCon:0,viDuThuMucCon:[]};
  const tips=[];
  try{
    const folder=DriveApp.getFolderById(c.output);
    r.tenThuMuc=folder.getName();r.linkThuMuc=folder.getUrl();
    const pdf=folder.getFilesByType(MimeType.PDF);
    while(pdf.hasNext()){
      const f=pdf.next(); r.pdfTrucTiep++;
      if(!byId.has(f.getId())){
        r.pdfChuaCoTrongLog++;
        if(r.viDuChuaGhi.length<6)r.viDuChuaGhi.push(f.getName());
      }
    }
    const dirs=folder.getFolders();
    while(dirs.hasNext()){
      const d=dirs.next();r.thuMucCon++;
      if(r.viDuThuMucCon.length<6)r.viDuThuMucCon.push({ten:d.getName(),coPDF:d.getFilesByType(MimeType.PDF).hasNext()});
    }
    const files=folder.getFiles();
    while(files.hasNext()){
      const f=files.next(),m=f.getMimeType();
      if(m==='application/vnd.google-apps.shortcut' && f.getTargetMimeType()===MimeType.PDF)r.loiTatPDF++;
      else if(m!==MimeType.PDF && /\.pdf$/i.test(f.getName()))r.duoiPDFKhacDinhDang++;
    }
    if(!r.pdfTrucTiep)tips.push('Không thấy PDF trực tiếp. Kiểm tra đúng thư mục, quyền đọc, lối tắt và thư mục con.');
    else if(r.pdfChuaCoTrongLog)tips.push('Có PDF chưa ghi. Chọn Chạy ngay. Nếu đã lưu tiến độ, tiếp tục đến khi quét hết hai thư mục.');
    else if(!r.exportOK)tips.push('Kiểm tra cột G và O của các dòng EXPORT.');
    else tips.push('Đã có EXPORT OK. Làm mới báo cáo để tính lại.');
  }catch(e){r.loiDrive=e.message;tips.push('Kiểm tra ID và quyền đọc thư mục ra bằng tài khoản chạy lịch.');}
  if(!r.daXacNhan)tips.push('Tài khoản hiện tại chưa xác nhận cấu hình thư mục trên panel.');
  if(r.choLamMoi)tips.push('Có lượt cập nhật báo cáo đang chờ.');
  r.goiY=tips;console.log(JSON.stringify(r,null,2));return r;
}
