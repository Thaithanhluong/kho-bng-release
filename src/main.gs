// Kho BNG • main
function setupBNG() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss=SpreadsheetApp.getActiveSpreadsheet();
    if(!ss) throw Error('Mở Apps Script từ Google Sheets.');
    if(typeof Drive==='undefined' || !Drive.Files) throw Error('Thêm Drive API v3 trong Dịch vụ.');
    function title(s,r,t) {
      s.getRange(r,1,1,8).merge().setValue(t).setFontWeight('bold').setFontColor('#173550');
      s.setRowHeight(r,32);
    }
    function table(name,row,cols,widths){
      const s=ss.getSheetByName(name)||ss.insertSheet(name);
      if(s.getLastRow()) return null;
      s.getRange(row,1,1,cols.length).setValues([cols]).setBackground('#173550')
        .setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
      widths.forEach((w,i)=>s.setColumnWidth(i+1,w));
      s.setRowHeight(row,44);
      s.setFrozenRows(row);
      return s;
    }
    const t=table('Tong_Hop',8,['Kỳ kế toán','Số HĐ vào','Mua vào (trước thuế)','VAT đầu vào','Số HĐ ra','Bán ra (trước thuế)','VAT đầu ra','Chênh lệch VAT'],[125,105,170,125,105,170,125,160]);
    if(t){
      title(t,1,'BÁO CÁO NHẬP - XUẤT - TỒN & THUẾ GTGT');
      title(t,2,'BNG');
      title(t,7,'TỔNG HỢP GIÁ TRỊ VÀ THUẾ GTGT THEO THÁNG');
      ['MUA VÀO TRƯỚC THUẾ','BÁN RA TRƯỚC THUẾ','THUẾ GTGT ĐẦU VÀO','THUẾ GTGT ĐẦU RA'].forEach((v,i)=>{
        for(const r of [4,5]) t.getRange(r,1+i*2,1,2).merge().setBackground('#eaf1f7')
          .setHorizontalAlignment('center').setFontWeight('bold').setValue(r===4?v:0);
      });
    }
    const stock=table('Nhap_Xuat_Ton',4,['Mã chuẩn / Tên mặt hàng','ĐVT','SL Nhập','SL Bán','Tồn cuối kỳ','Trạng thái','Ghi chú đối chiếu hóa đơn','Phân loại'],[300,70,85,85,95,130,320,110]);
    if(stock){title(stock,1,'NHẬP - XUẤT - TỒN THEO MẶT HÀNG');title(stock,2,'Tồn đầu kỳ được nhập tại BNG_DM.');}
    const line=['Số HĐ','Ngày HĐ','Khách hàng','Tên hàng hóa, dịch vụ','ĐVT','Số lượng','Đơn giá','Thành tiền trước thuế','Thuế GTGT (%)','Tiền thuế GTGT','Tổng sau thuế','Mã chuẩn'];
    const widths=[110,115,250,330,70,85,115,130,90,115,125,255];
    table('Ban_Ra_HoaDon_Ra',1,line,widths);
    line[2]='Nhà cung cấp';line.splice(7,0,'Tiền chiết khấu');widths.splice(7,0,110);
    table('Nhap_Kho_HoaDon_Vao',1,line,widths);
    table('BNG_DM',1,['Tên trên hóa đơn','ĐVT','Tên chuẩn / SKU','Tồn đầu','Ghi chú'],[425,85,320,105,260]);
    bngSupplierSheet74_();
    openBngLog_();
    SpreadsheetApp.flush();
    ss.toast('Mở Kho BNG → Bảng điều khiển → Cài đặt tự động.');
  } finally {lock.releaseLock();}
}
