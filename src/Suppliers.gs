// Kho BNG • Suppliers
function openSuppliersBNG(){
  const lock=LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const sheet=bngSupplierSheet74_();
    SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet);
  } finally {lock.releaseLock();}
}
function bngSupplierSheet74_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(), tab='BNG_NCC';
  const head=['MST','Tên hiển thị','Trạng thái','Ghi chú'];
  let s=ss.getSheetByName(tab);
  if(!s){
    s=ss.insertSheet(tab);
    s.getRange('A:A').setNumberFormat('@');
    s.getRange(1,1,1,4).setValues([head]).setBackground('#163650').setFontColor('#ffffff').setFontWeight('bold');
    s.getRange(1,1,1,4).setNotes([[
      'Giữ cả số 0 đầu. Dùng 10 chữ số hoặc 10 chữ số và -XXX cho chi nhánh.',
      'Tên hiển thị trong báo cáo nhập. JSON gốc giữ tên từ PDF.',
      'Chọn Theo dõi hoặc Bỏ qua. Dòng mới để trống trạng thái sẽ được theo dõi.',
      'Thêm ở dòng trống, sửa trực tiếp hoặc xóa cả dòng. Không xóa tab.'
    ]]);
    const rule=SpreadsheetApp.newDataValidation().requireValueInList(['Theo dõi','Bỏ qua'],true).setAllowInvalid(false).build();
    s.getRange(2,3,s.getMaxRows()-1,1).setDataValidation(rule);
    s.getRange(2,1,2,4).setValues([
      ['0319158591','CÔNG TY TNHH CÔNG NGHỆ GIÁO DỤC OHSTEAM','Theo dõi','Mặc định'],
      ['0315681874','CÔNG TY TNHH CÔNG NGHỆ GIÁO DỤC ADT','Theo dõi','Mặc định']
    ]);
    [170,430,145,320].forEach((w,i)=>s.setColumnWidth(i+1,w));
    s.setRowHeight(1,36);s.setFrozenRows(1);
    SpreadsheetApp.flush();
  }
  if(JSON.stringify(s.getRange(1,1,1,4).getDisplayValues()[0])!==JSON.stringify(head))
    throw Error('Cấu trúc BNG_NCC không đúng. Kiểm tra tiêu đề A1:D1.');
  return s;
}
function bngSuppliers74_(){
  const s=bngSupplierSheet74_();
  return bngSupplierRows74_(s.getLastRow()>1?s.getRange(2,1,s.getLastRow()-1,4).getDisplayValues():[]);
}
function bngSupplierRows74_(rows){
  const map=new Map();
  rows.forEach((row,i)=>{
    let [mst,label,mode]=row.map(v=>String(v||'').trim());
    if(!mst&&!label&&!mode)return;
    const err=why=>{throw Error('BNG_NCC dòng '+(i+2)+' • '+why);};
    mst=mst.replace(/\s/g,'');
    if(!/^\d{10}(-\d{3})?$/.test(mst))err('MST phải đủ 10 số hoặc dạng 0123456789-001. Kiểm tra số 0 đầu.');
    if(mst==='2001396439')err('MST BNG dành cho hóa đơn đầu ra.');
    if(map.has(mst))err('Trùng MST '+mst+' tại dòng '+map.get(mst).row);
    if(!label)err('Thiếu tên nhà cung cấp.');
    if(mode && !['Theo dõi','Bỏ qua'].includes(mode))err('Chọn Theo dõi hoặc Bỏ qua.');
    map.set(mst,{label:label,active:mode!=='Bỏ qua',row:i+2});
  });
  return map;
}
