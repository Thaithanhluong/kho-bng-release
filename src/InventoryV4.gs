// Kho BNG • InventoryV4
function syncInventoryV4(event) {
  if(bngSkipOldClock_(event))return;
  return bngCurrent6_?syncInventoryV4_():bngSharedTask_('Đồng bộ kho',syncInventoryV4_);
}
function syncInventoryV4_() {
  const scan = scanAllInvoices();
  if (!scan) {
    console.log('Chưa quét hết. Chạy lại syncInventoryV4 để tiếp tục.');
    return;
  }
  if ([scan.IMPORT,scan.EXPORT].some(x=>x.folderError || x.errors))
    console.warn('Có lỗi quét. Báo cáo chỉ gồm hóa đơn OK đã lưu.');
  return refreshInventoryV4();
}

function refreshInventoryV4(event) {
  if(bngSkipOldClock_(event))return;
  return bngCurrent6_?refreshInventoryV4_():bngSharedTask_('Làm mới báo cáo',refreshInventoryV4_);
}
function refreshInventoryV4_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) throw Error('Đang chạy một lượt khác.');
  const props=PropertiesService.getScriptProperties();
  let audit={ok:false,checkedAt:Date.now()};
  try {
    // Ghi dấu trước khi làm mới. Chỉ xóa sau khi cả bốn bảng đã được ghi.
    props.setProperty('BNG_REFRESH_PENDING','1');
    props.deleteProperty('BNG_STOCK_AUDIT_V1');
    const inputState=bngInputState_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    function sheet(name,r,c,header) {
      const s=ss.getSheetByName(name);
      if (!s || s.getRange(r,c).getValue() !== header) throw Error('Kiểm tra tiêu đề '+name+' dòng '+r);
      return s;
    }
    const log=sheet('BNG_LOG',1,13,'JSON');
    bngEnsureLogColors_(log);
    const buy=sheet('Nhap_Kho_HoaDon_Vao',1,1,'Số HĐ');
    const sell=sheet('Ban_Ra_HoaDon_Ra',1,1,'Số HĐ');
    const stock=ss.getSheetByName('Nhap_Xuat_Ton');
    const stockHead=bngStockHeaderV4_(stock),stockStart=stockHead+1;
    const report=sheet('Tong_Hop',8,2,'Số HĐ vào');
    if (log.getLastRow()<2) throw Error('Log trống. Giữ nguyên báo cáo.');
    const rows=log.getRange(2,2,log.getLastRow()-1,12).getValues();
    const head=['Tên trên hóa đơn','ĐVT','Tên chuẩn / SKU','Tồn đầu','Ghi chú'];
    const dm=ss.getSheetByName('BNG_DM');
    const catalog=dm && dm.getLastRow() ? dm.getRange(1,1,dm.getLastRow(),5).getValues() : [];
    if (catalog.length && JSON.stringify(catalog.shift())!==JSON.stringify(head))
      throw Error('BNG_DM khác cấu trúc, dừng để bảo vệ dữ liệu.');
    // Tên đồng nghĩa đã xác nhận chỉ thay thế SKU chưa duyệt, không ghi đè
    // lựa chọn riêng, công thức hoặc tồn đầu có thể cần đối chiếu.
    const range=dm && catalog.length?dm.getRange(2,1,catalog.length,5):null;
    const formulas=range?range.getFormulas():[];
    const aiHeader=dm && dm.getMaxColumns()>=9 &&
      JSON.stringify(dm.getRange(1,6,1,4).getValues()[0])===JSON.stringify(bngAiHeaders_());
    const reviewArea=range && aiHeader?dm.getRange(2,6,catalog.length,4):null;
    const review=reviewArea?reviewArea.getValues():[], reviewFormulas=reviewArea?reviewArea.getFormulas():[];
    const fixes=bngConfirmedSkuFixesV4_(catalog,formulas,review,reviewFormulas);
    const effective=catalog.map(r=>r.slice());
    for(const {i,sku} of fixes)effective[i][2]=sku;
    const includeDrafts=props.getProperty('BNG_TEMP76')!=='OFF';
    const result=bngBuildV4_(rows,effective,bngSuppliers74_(),includeDrafts);
    // Kiểm tra độc lập từ JSON và danh mục sẽ lưu trước khi ghi bất kỳ báo cáo nào.
    const expected=bngStockExpectedV4_(rows,effective.concat(result.add),includeDrafts);
    audit={...audit,total:expected.skus.size,raw:expected.raw,catalog:expected.catalog,catalogSku:expected.catalogSku};
    bngVerifyStockV4_(expected,result.stock);
    // Chỉ cập nhật ô văn bản OCR bị tách. Không ghi đè công thức hoặc chỉnh sửa vừa phát sinh.
    if(range){
      const groups=new Map(),fixedRows=new Set(fixes.map(x=>x.i));
      catalog.forEach((row,i)=>{
        for(const col of [0,2]){
          if(col===2 && fixedRows.has(i))continue;
          const val=row[col],clean=bngDisplay75_(val);
          if(!val || clean===val || formulas[i][col] || typeof val!=='string') continue;
          if(!groups.has(clean))groups.set(clean,[]);
          groups.get(clean).push((col===0?'A':'C')+(i+2));
        }
      });
      if(groups.size||fixes.length){
        const current=range.getValues();
        if(JSON.stringify(current)!==JSON.stringify(catalog)||JSON.stringify(range.getFormulas())!==JSON.stringify(formulas)||
          (fixes.length && (JSON.stringify(reviewArea.getValues())!==JSON.stringify(review)||
            JSON.stringify(reviewArea.getFormulas())!==JSON.stringify(reviewFormulas))))
          throw Error('BNG_DM vừa thay đổi. Hãy làm mới lại.');
        for(const [label,cells] of groups)dm.getRangeList(cells).setValue(label);
        for(const {i,sku} of fixes){
          dm.getRange(i+2,3).setNumberFormat('@').setValue(sku);
          dm.getRange(i+2,6,1,4).setValues([[sku,'','Quy tắc • Tên đồng nghĩa đã xác nhận','Đã duyệt']]);
          dm.getRange(i+2,9).setNotes([['']]);
        }
      }
    }
    const target=dm || ss.insertSheet('BNG_DM');
    if (!target.getLastRow()) {
      target.getRange(1,1,1,5).setValues([head]).setBackground('#193655').setFontColor('#ffffff').setFontWeight('bold');
      [425,85,320,105,260].forEach((w,i)=>target.setColumnWidth(i+1,w));
      target.setFrozenRows(1);
    }
    if (result.add.length) {
      const first=target.getLastRow()+1;
      bngGrowV4_(target,first+result.add.length-1);
      bngWriteV4_(target,first,result.add);
    }
    bngTableV4_(buy,2,13,result.buy,'buy');
    bngTableV4_(sell,2,12,result.sell,'sell');
    // Xóa bộ lọc cũ trước khi ghi: hàng ẩn của SKU cũ không được truyền sang SKU mới.
    const oldFilter=stock.getFilter();
    if(oldFilter)oldFilter.remove();
    bngTableV4_(stock,stockStart,8,result.stock,'stock');
    const stockEnd=stockHead+result.stock.length;
    stock.showRows(1,stockEnd);
    if(result.stock.length)stock.getRange(stockHead,1,result.stock.length+1,8).createFilter();
    bngTableV4_(report,9,8,result.months,'report');
    const t=result.months[result.months.length-1];
    const period=result.months.length===1?'Chưa có hóa đơn chính thức':result.months[0][0]+' – '+result.months[result.months.length-2][0];
    report.getRange('A1').setValue('BÁO CÁO NHẬP - XUẤT - TỒN & THUẾ GTGT • '+period);
    report.getRange('A2').setValue('CÔNG TY TNHH CÔNG NGHỆ VÀ GIÁO DỤC BNG | MST 2001396439 | '+t[1]+' HĐ vào, '+t[4]+' HĐ ra | Chờ kiểm tra: '+result.review+' | Nhập tạm: '+result.drafts);
    report.getRange('E4').setValue('THUẾ GTGT ĐẦU VÀO');
    report.getRange('G4').setValue('THUẾ GTGT ĐẦU RA');
    [t[2],t[5],t[3],t[6]].forEach((v,i)=>report.getRange(5,i*2+1).setValue(v).setNumberFormat('#,##0'));
    SpreadsheetApp.flush();
    // Đọc lại những gì thật sự được lưu (không lấy số đếm từ mảng đầu vào).
    const savedCatalog=target.getLastRow()>1?target.getRange(2,1,target.getLastRow()-1,5).getValues():[];
    const savedLog=log.getLastRow()>1?log.getRange(2,2,log.getLastRow()-1,12).getValues():[];
    const savedExpected=bngStockExpectedV4_(savedLog,savedCatalog,props.getProperty('BNG_TEMP76')!=='OFF');
    const actual=bngStockRowsV4_(stock,stockHead);
    audit={...audit,...bngStockVisibilityV4_(stock,stockStart,actual)};
    bngVerifyStockV4_(expected,actual);
    bngVerifyStockV4_(savedExpected,actual);
    if(audit.hidden)throw Error('Nhap_Xuat_Ton còn '+audit.hidden+' SKU bị ẩn. Hãy kiểm tra quyền sửa hoặc bộ lọc rồi làm mới lại.');
    audit={...audit,ok:true,checkedAt:Date.now(),raw:savedExpected.raw,catalog:savedExpected.catalog,catalogSku:savedExpected.catalogSku};
    const note='SKU: '+audit.written+'/'+audit.total+' • Ẩn: '+audit.hidden+' • Đối chiếu OK tại lần làm mới. ';
    stock.getRange('A2').setValue(note+(result.drafts?'Tồn gồm '+result.drafts+' bản chưa cấp số. Xem mã TẠM; không cộng tiền và VAT vào tổng.':'Tồn cuối = Tồn đầu + Nhập − Bán. Loại phí vận chuyển. Tồn âm cần đối chiếu chứng từ.')).setWrap(true);
    SpreadsheetApp.flush();
    props.setProperty('BNG_STOCK_AUDIT_V1',JSON.stringify(audit));
    props.setProperty('BNG_REPORT_INPUT_V1',inputState);
    props.deleteProperty('BNG_REFRESH_PENDING');
    const summary={hoaDonVao:t[1],hoaDonRa:t[4],dongNhap:result.buy.length-1,dongBan:result.sell.length-1,
      matHang:result.stock.length,tonAm:result.stock.filter(x=>x[4]<0).length,soThang:result.months.length-1,
      choDuyet:result.review,boQua:result.skip,themDanhMuc:result.add.length,kiemTraTon:audit};
    console.log(JSON.stringify(summary));
    return summary;
  } catch(e) {
    // Báo cáo có thể mới ghi một phần. Không đánh dấu đồng bộ khi kiểm tra thất bại.
    props.setProperty('BNG_STOCK_AUDIT_V1',JSON.stringify({...audit,ok:false,checkedAt:Date.now()}));
    throw e;
  } finally { lock.releaseLock(); }
}

// Nhận cả mẫu gốc dòng 4 lẫn mẫu đã bỏ dòng trống và có tiêu đề ở dòng 3.
function bngStockHeaderV4_(s){
  if(!s)throw Error('Thiếu sheet Nhap_Xuat_Ton.');
  const rows=s.getRange(3,1,2,3).getValues();
  const matches=rows.map((r,i)=>r[0]==='Mã chuẩn / Tên mặt hàng'&&r[1]==='ĐVT'&&r[2]==='SL Nhập'?i+3:0).filter(Boolean);
  if(matches.length!==1)throw Error('Kiểm tra tiêu đề Nhap_Xuat_Ton dòng 3 hoặc 4.');
  return matches[0];
}
function bngStockKeyV4_(name,unit){
  const norm=s=>String(s).normalize('NFC').toLowerCase().replace(/\s+/g,'');
  return JSON.stringify([norm(name),norm(unit)]);
}
// Tính độc lập từ nhật ký + danh mục, không lấy SKU hay số lượng từ kết quả báo cáo.
function bngStockExpectedV4_(rows,catalog,includeDrafts){
  const mapping=new Map(),skuKeys=new Set(),skus=new Map(),rawNames=new Set(),invoices=new Map();
  function get(k){if(!skus.has(k))skus.set(k,[0,0,0]);return skus.get(k);}
  for(const [raw,unit,label,opening] of catalog){
    if(!raw&&!unit&&!label&&!opening)continue;
    if(!raw||!unit||!label||(opening!==''&&!Number.isSafeInteger(opening)))throw Error('Danh mục không hợp lệ khi đối chiếu NXT.');
    const k=bngStockKeyV4_(raw,unit),sku=bngStockKeyV4_(bngDisplay75_(label),unit);
    if(mapping.has(k))throw Error('Trùng tên gốc/ĐVT trong danh mục khi đối chiếu NXT.');
    mapping.set(k,sku);skuKeys.add(sku);
    if(opening){
      const p=get(sku);
      if(p[0])throw Error('Nhiều tồn đầu cho cùng SKU khi đối chiếu NXT.');
      p[0]=opening;
    }
  }
  for(const row of rows){
    if(!['OK','DRAFT'].includes(row[5])||(!includeDrafts&&row[5]==='DRAFT'))continue;
    if(invoices.has(row[4])){
      if(invoices.get(row[4])!==row[11])throw Error('Trùng khóa khác dữ liệu khi đối chiếu NXT.');
      continue;
    }
    invoices.set(row[4],row[11]);
    const a=JSON.parse(row[11]);
    if(!['IMPORT','EXPORT'].includes(a.type))throw Error('Loại hóa đơn không hợp lệ.');
    for(const x of a.items){
      if(x.isShipping)continue;
      const raw=bngStockKeyV4_(x.name,x.unit),sku=mapping.get(raw);
      if(!sku)throw Error('Thiếu tên hàng trong BNG_DM khi đối chiếu NXT.');
      if(!Number.isFinite(x.quantity)||x.quantity<=0)throw Error('Số lượng không hợp lệ khi đối chiếu NXT.');
      rawNames.add(raw);
      get(sku)[a.type==='IMPORT'?1:2]+=x.quantity;
    }
  }
  return {skus,raw:rawNames.size,catalog:mapping.size,catalogSku:skuKeys.size};
}
function bngStockRowsV4_(s,head){
  const n=Math.max(0,s.getLastRow()-head);
  return n?s.getRange(head+1,1,n,8).getValues():[];
}
function bngVerifyStockV4_(expected,rows){
  const seen=new Set();let extra=0,dup=0,wrong=0,missing=0;
  for(const r of rows){
    if(r.every(x=>x===''))continue;
    const k=bngStockKeyV4_(r[0],r[1]),p=expected.skus.get(k);
    if(seen.has(k))dup++;
    seen.add(k);
    if(!p){extra++;continue;}
    const [opening,input,output]=p,bal=opening+input-output;
    if(r[2]!==input||r[3]!==output||r[4]!==bal||r[5]!== (bal<0?'Tồn âm':bal?'Còn hàng':'Hết hàng'))wrong++;
  }
  for(const k of expected.skus.keys())if(!seen.has(k))missing++;
  if(extra||dup||wrong||missing)throw Error('Đối chiếu Nhap_Xuat_Ton thất bại • Thiếu '+missing+' SKU • Thừa '+extra+' • Trùng '+dup+' • Sai số lượng/trạng thái '+wrong+'.');
}
function bngStockVisibilityV4_(s,start,rows){
  let hidden=0,written=0;
  const filtered=!!s.getFilter();
  for(let i=0;i<rows.length;i++){
    if(rows[i].every(x=>x===''))continue;
    written++;
    const n=start+i;
    if(s.isRowHiddenByUser(n)||(filtered&&s.isRowHiddenByFilter(n)))hidden++;
  }
  return {written,hidden,visible:written-hidden};
}
// Kiểm tra tại thời điểm bấm, không sửa dữ liệu và không thay kết quả đối chiếu lần làm mới.
function bngCheckStockVisibility(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Đang làm mới báo cáo. Thử lại sau.');
  try{
    const s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Nhap_Xuat_Ton');
    const head=bngStockHeaderV4_(s);
    return {...bngStockVisibilityV4_(s,head+1,bngStockRowsV4_(s,head)),checkedAt:Date.now()};
  }finally{lock.releaseLock();}
}

function bngGrowV4_(s,end) {
  const cap=s.getMaxRows();
  if (end>cap) s.insertRowsAfter(cap,end-cap);
}
function bngWriteV4_(s,start,rows) {
  // Luôn ghi theo lô, kích thước lô không giới hạn số dòng báo cáo.
  for (let i=0;i<rows.length;i+=1000) {
    const part=rows.slice(i,i+1000).map(row=>row.map(v=>typeof v==='string' && /^\s*=/.test(v) ? "'"+v : v));
    s.getRange(start+i,1,part.length,part[0].length).setValues(part);
  }
}
function bngTableV4_(s,start,width,rows,kind) {
  const n=rows.length, end=start+n-1, old=s.getLastRow();
  bngGrowV4_(s,end);
  if (n) {
    const body=s.getRange(start,1,n,width);
    body.setBackgrounds(rows.map((r,i)=>Array(width).fill(i%2?'#eff4f9':'#ffffff')))
      .setFontColor('#203851').setFontWeight('normal').setVerticalAlignment('middle').setWrap(true)
      .setFontFamily('Arial').setFontSize(10).setHorizontalAlignment('left');
    if (kind==='stock') {
      s.getRange(start,3,n,3).setNumberFormat('#,##0');
      s.getRange(start,2,n,5).setHorizontalAlignment('center');
      const flags=s.getRange(start,5,n,2);
      flags.setBackgrounds(rows.map((x,i)=>Array(2).fill(x[4]<0?'#fee2e2':i%2?'#eff4f9':'#ffffff')))
        .setFontColors(rows.map(x=>x[4]<0?['#b91c1c','#b91c1c']:['#203851',x[4]>0?'#006b54':'#566575']))
        .setFontWeights(rows.map(x=>Array(2).fill(x[4]<0?'bold':'normal')));
    } else if (kind==='report') {
      s.getRange(start,1,n,1).setNumberFormat('@');
      s.getRange(start,2,n,7).setNumberFormat('#,##0').setHorizontalAlignment('right');
      s.getRange(start,1,n,1).setHorizontalAlignment('center');
    } else {
      const vat=kind==='buy'?10:9;
      s.getRange(start,1,n,1).setNumberFormat('@');
      s.getRange(start,2,n,1).setNumberFormat('dd/MM/yyyy');
      s.getRange(start,6,n,width-6).setNumberFormat('#,##0');
      s.getRange(start,1,n,2).setHorizontalAlignment('center');
      s.getRange(start,5,n,2).setHorizontalAlignment('center');
      s.getRange(start,7,n,width-7).setHorizontalAlignment('right');
      s.getRange(start,vat,n,1).setNumberFormat('0%').setHorizontalAlignment('center');
    }
    bngWriteV4_(s,start,rows);
    if (kind!=='stock') s.getRange(end,1,1,width).setBackground('#dce8f3').setFontWeight('bold');
    s.autoResizeRows(start,n);
  }
  if (old>end) s.getRange(end+1,1,old-end,width).clearContent().setBackground(null).setFontWeight('normal');
}

function bngBuildV4_(rows,catalog,suppliers=new Map(),includeDrafts=true) {
  const norm=x=>String(x).normalize('NFC').toLowerCase().replace(/\s+/g,'');
  const key=(name,unit)=>JSON.stringify([norm(name),norm(unit)]);
  const display=new Map();
  const invoices=[],keys=new Map(),mapping=new Map(),products=new Map(),add=[];
  let skip=0,review=0;
  for (const row of rows) { // B:M
    if (!['OK','DRAFT'].includes(row[5])) { if(row[5]==='REVIEW') review++; skip++; continue; }
    const a=JSON.parse(row[11]);
    if(!!a.draft!==(row[5]==='DRAFT') || (a.draft && a.type!=='IMPORT'))throw Error('Trạng thái chứng từ không khớp: '+a.number);
    const id=[a.sellerTaxCode,a.symbol.toUpperCase(),a.number.replace(/^0+(?=\d)/,'')].join('|');
    if (id!==row[4] || a.type!==row[3] || !['IMPORT','EXPORT'].includes(a.type) ||
        !a.items.length || a.items.length!==row[7] || a.subTotal!==row[8] || a.taxTotal!==row[9] ||
        a.grandTotal!==row[10] || a.subTotal+a.taxTotal!==a.grandTotal ||
        a.items.reduce((s,x)=>s+x.amount,0)!==a.subTotal) throw Error('Log không khớp JSON: '+id);
    if (keys.has(id)) {
      if(keys.get(id)!==row[11]) throw Error('Hai dòng OK khác dữ liệu: '+id);
      skip++; continue;
    }
    keys.set(id,row[11]);
    const [d,m,y]=a.date.split('/').map(Number);
    const utc=Date.UTC(y,m-1,d);
    if (!Number.isFinite(utc) || new Date(utc).getUTCMonth()!==m-1 || new Date(utc).getUTCDate()!==d)
      throw Error('Sai ngày '+id);
    invoices.push({a,serial:utc/86400000+25569,period:'T'+String(m).padStart(2,'0')+'/'+y});
  }
  if (!invoices.length) throw Error('Không có hóa đơn OK. Giữ báo cáo cũ để kiểm tra.');
  let drafts=0;
  invoices.sort((x,y)=>x.serial-y.serial || x.a.number.localeCompare(y.a.number));
  function product(label,unit) {
    const k=key(label,unit);
    if(!products.has(k)) products.set(k,{label,unit,opening:0,inQty:0,outQty:0,refs:new Set(),names:new Map()});
    return products.get(k);
  }
  for (const [raw,unit,label,initial] of catalog) {
    if(!raw && !unit && !label && !initial) continue;
    if(!raw || !unit || !label || (initial!=='' && !Number.isSafeInteger(initial))) throw Error('Kiểm tra BNG_DM: '+raw);
    const k=key(raw,unit);
    if(mapping.has(k)) throw Error('Trùng tên và ĐVT tại BNG_DM: '+raw);
    const cleaned=bngDisplay75_(label);
    display.set(k,bngDisplay75_(raw));
    mapping.set(k,cleaned);
    if(initial) {
      const p=product(cleaned,unit);
      if(p.opening) throw Error('Khai tồn đầu nhiều lần: '+label);
      p.opening=initial;
    }
  }
  const aliases=new Map(bngNamesV4_().map(([raw,u,label])=>[key(raw,u),label]));
  const buy=[],sell=[],monthly=new Map();
  const total=['Tổng cộng',0,0,0,0,0,0,0];
  for (const {a,serial,period} of invoices) {
    const input=a.type==='IMPORT', dest=input?buy:sell, j=input?1:4;
    if(a.draft) {
      if(!includeDrafts){skip++;continue;}
      drafts++;
    }
    if(!a.draft && !monthly.has(period)) monthly.set(period,[period,0,0,0,0,0,0,0]);
    for(const r of a.draft?[]:[monthly.get(period),total]) {
      r[j]++; r[j+1]+=a.subTotal; r[j+2]+=a.taxTotal; r[7]=r[6]-r[3];
    }
    const details=a.items.map(x=>{
      if(!x.name || !x.unit || !Number.isFinite(x.quantity) || x.quantity<=0 ||
        x.quantity*x.unitPrice-x.discount!==x.amount || !/^(KCT|\d+%)$/i.test(x.vat))
        throw Error('Sai dòng hàng HĐ '+a.number);
      const vat=x.vat.toUpperCase()==='KCT'?'KCT':parseInt(x.vat,10)/100;
      return {x,vat,tax:Number.isSafeInteger(x.tax)?x.tax:vat==='KCT'?0:Math.round(x.amount*vat)};
    });
    const delta=a.taxTotal-details.reduce((s,x)=>s+x.tax,0);
    if(delta) {
      const taxable=details.filter(t=>t.vat!=='KCT' && t.vat>0).sort((a,b)=>b.tax-a.tax);
      if(!taxable.length || Math.abs(delta)>Math.ceil(taxable.length/2) || taxable[0].tax+delta<0)
        throw Error('Kiểm tra thuế HĐ '+a.number);
      taxable[0].tax+=delta; // Phân bổ chênh lệch làm tròn vào dòng thuế lớn nhất.
    }
    for (const {x,vat,tax} of details) {
      let label='Phí vận chuyển';
      if(!x.isShipping) {
        const k=key(x.name,x.unit);
        if (!mapping.has(k)) {
          const confirmed=bngConfirmedSkuV4_(x.name,x.unit);
          const suggest=confirmed || aliases.get(k) || bngDisplay75_(x.name);
          add.push([bngDisplay75_(x.name),x.unit,suggest,0,confirmed?'Tên thiết bị chính đã xác nhận':aliases.has(k)?'Tên gợi ý từ mẫu':'Kiểm tra tên / SKU']);
          mapping.set(k,suggest);
        }
        label=mapping.get(k);
        const p=product(label,x.unit);
        p.names.set(norm(x.name),display.get(k)||bngDisplay75_(x.name));
        if(input) p.inQty+=x.quantity; else p.outQty+=x.quantity;
        if(a.draft)p.refs=new Set(['TẠM '+a.reference,...p.refs]);
        else p.refs.add((input?'Nhập ':'Bán ')+a.number);
      }
      if(a.draft && x.isShipping)continue;
      const line=[a.draft?'TẠM '+a.reference:a.number,serial,input?(suppliers.get(a.sellerTaxCode)?.label || a.seller):(a.customer || a.buyer || ''),display.get(key(x.name,x.unit)) || bngDisplay75_(x.name),x.unit,x.quantity,x.unitPrice];
      if(a.draft){
        // Cột F cộng tồn tạm, không cộng các cột tiền vào tổng.
        dest.push(line.slice(0,6).concat(['','','','','','',label]));
        continue;
      }
      if(input) line.push(x.discount);
      dest.push(line.concat([x.amount,vat,tax,x.amount+tax,label]));
    }
  }
  for(const table of [buy,sell]) {
    const last=Array(table===buy?13:12).fill('');
    last[0]='Tổng cộng';
    for(const col of (table===buy?[7,8,10,11]:[7,9,10])) last[col]=table.reduce((s,r)=>s+(r[col]||0),0);
    table.push(last);
  }
  // Hiển thị cả tên trên HĐ và bí danh BNG_DM của SKU có phát sinh/tồn đầu.
  // Không tạo sản phẩm tồn 0 chỉ vì có tên trong danh mục.
  for(const [raw,unit,label] of catalog){
    if(!raw||!unit||!label)continue;
    const p=products.get(key(bngDisplay75_(label),unit));
    if(p)p.names.set(norm(raw),bngDisplay75_(raw));
  }
  const stock=Array.from(products.values()).sort((a,b)=>a.label.localeCompare(b.label,'vi')).map(p=>{
    const bal=p.opening+p.inQty-p.outQty;
    const refs=Array.from(p.refs);
    const names=Array.from(p.names.values()).sort((a,b)=>a.localeCompare(b,'vi'));
    const extra=names.filter(n=>norm(n)!==norm(p.label));
    const list=extra.length?'\nTên gốc (HĐ/DM): '+names.join(' | '):'';
    // Không vượt giới hạn ô Google Sheets kể cả SKU có hàng trăm bí danh.
    const note='Đầu kỳ '+p.opening+(refs.length?' • '+refs.slice(0,5).join(', ')+(refs.length>5?' … ('+refs.length+' số HĐ)':''):'')+
      (list.length>44000?list.slice(0,44000)+' … Xem thêm BNG_DM.':list);
    return [p.label,p.unit,p.inQty,p.outQty,bal,bal<0?'Tồn âm':bal?'Còn hàng':'Hết hàng',note,'Hàng hóa'];
  });
  return {buy,sell,stock,months:[...monthly.values(),total],add,skip,review,drafts};
}
// Bí danh cụ thể đã được người dùng xác nhận; không dùng so khớp mơ hồ.
function bngConfirmedNamesV4_(){
  const vision='Bộ AI Vision – Thị giác máy tính giáo dục',uno='Yolo UNO';
  return [
    ['Camera AI Vision','Bộ',vision],['Bộ Module AI Vision','Bộ',vision],
    ['Yolo UNO','Bộ',uno],['Yolo:UNO','Bộ',uno],
    ['Mạch UNO - Mạch Arduino lập trình IoT và AI (kèm vỏ)','Bộ',uno],
    ['Yolo UNO - Mạch aduino Lập trình IoT và AI (Kèm cáp Tybe C và vỏ)','Bộ',uno],
    ['Yolo UNO – Mạch Arduino lập trình IoT và AI (Kèm Cáp Type C và vỏ)','Bộ',uno]
  ];
}
function bngConfirmedSkuV4_(name,unit){
  const key=bngStockKeyV4_(name,unit);
  const exact=bngConfirmedNamesV4_().find(([raw,u])=>bngStockKeyV4_(raw,u)===key);
  if(exact)return exact[2];
  // Chỉ mở rộng các tên thiết bị chính UNO đã được xác nhận, không suy từ
  // mọi mạch Arduino UNO hoặc model có hậu tố khác.
  if(bngStockKeyV4_('',unit)===bngStockKeyV4_('','Bộ')&&typeof bngAiCoreKey_==='function'){
    const core=bngAiCoreKey_(name);
    const names=['Yolo UNO','Yolo:UNO','Yolo UNO - Mạch Arduino lập trình IoT và AI',
      'Yolo:UNO - Mạch Arduino lập trình IoT và AI','Mạch UNO - Mạch Arduino lập trình IoT và AI'];
    if(names.some(n=>bngAiCoreKey_(n)===core))return 'Yolo UNO';
  }
  return '';
}
function bngConfirmedSkuFixesV4_(catalog,formulas,review,reviewFormulas){
  const norm=s=>String(s).normalize('NFC').toLowerCase().replace(/\s+/g,'');
  const key=(s,u)=>JSON.stringify([norm(s),norm(u)]);
  const fixes=[];
  for(let i=0;i<catalog.length;i++){
    const [raw,unit,label,opening]=catalog[i];
    const target=bngConfirmedSkuV4_(raw,unit),state=review[i]?.[3];
    if(!target||norm(raw)===norm(target)||!review[i]||!reviewFormulas[i]||formulas[i]?.[2]||formulas[i]?.[3]||reviewFormulas[i].some(Boolean))continue;
    // Chỉ cập nhật dòng chưa duyệt có SKU nguyên bản hoặc đã khớp tên đúng.
    if(!['','Chưa khớp','Thiếu dữ liệu','Lỗi AI','Chờ duyệt'].includes(state)||
      (!state&&review[i].slice(0,3).some(v=>v!==''))||
      (norm(label)!==norm(raw)&&norm(label)!==norm(target)))continue;
    // Không tự chuyển tồn đầu; không thay mapping nếu tên chuẩn đã được đổi riêng.
    if(norm(label)!==norm(target)&&(Number(opening)||catalog.some(r=>
      key(r[0],r[1])===key(target,unit)&&norm(r[2])!==norm(target))))continue;
    fixes.push({i,sku:target});
  }
  return fixes;
}
function bngNamesV4_() {
  return [
    ...bngConfirmedNamesV4_(),
    ["Kit lắp ráp dự án sá ng tạo STEM Starte r Kit", "Bộ", "STEM Starter Kit"],
    ["Sách Dự án STEM Zero to Hero", "Cuốn", "Sách Dự án STEM Zero to Hero"],
    ["ORC Control Hub", "Cái", "ORC Control Hub"],
    ["Động cơ DC giảm t ốc 6V có encoder, đ ầu 6P 2.0mm cho O RC K2", "Cái", "Động cơ DC giảm tốc 6V ORC K2"],
    ["Bộ thanh lắp ráp bổ sung ORC K2", "Bộ", "Bộ thanh lắp ráp bổ sung ORC K2"],
    ["Pin sạc 2s ORC K2", "Bộ", "Pin sạc 2s ORC K2"],
    ["Yolo:Bit V5 - Máy T ính Lập Trình Stem", "Bộ", "Yolo:Bit V5"],
    ["Module gia tốc MP U6050 (Kèm dây và hộp)", "Cái", "Module gia tốc MPU6050"],
    ["Module màn hình Ol ed 0.96″ (kèm dây tí n hiệu 20cm)", "Bộ", "Module màn hình OLED 0.96″"],
    ["Module điều khiển đ ộng cơ V1 (Kèm dây tín hiệu 20cm)", "Cái", "Module điều khiển động cơ V1"],
    ["Động cơ Servo MG996R 180 độ", "Cái", "Động cơ Servo MG996R 180 độ"],
    ["Động cơ Smart Power Servo", "Cái", "Động cơ Smart Power Servo"]
  ];
}

// Chỉ sửa khoảng trắng theo tên đã đối chiếu. Không phỏng đoán SKU.
// Tên mới có thể chỉnh khoảng trắng tại BNG_DM cột A. Cột C dành cho tên chuẩn.
function bngDisplay75_(value) {
  if(typeof value!=='string')return value;
  const norm=x=>x.normalize('NFC').replace(/\s+/g,'').toLowerCase();
  if(!bngDisplay75_.map){
    const approved=[
  "Yolo UNO - Mạch aduino Lập trình IoT và AI (Kèm cáp Tybe C và vỏ)",
  "Động cơ Servo MG996R 180 độ",
  "Động cơ Smart Power Servo",
  "Bộ Kit Robot ORC K1 Junior cấp Tiểu học, kèm phụ kiện thi đấu 2026-2027 (bao gồm control hub, cơ cấu bắn bóng, cơ cấu khung đở, sân thi đấu..)",
  "Bộ Kit Robot ORC K2 Explorer cấp THCS/THPT, kèm phụ kiện thi đấu 2026-2027 (bao gồm control hub, cơ cấu cuộn bóng, cơ cấu bắn bóng, cơ cấu nâng hạ..)",
  "Kít sân thực hành và thi đấu ORC Junior 2026-2027",
  "Module Relay 4 Kênh 12C - Kèm dây tín hiệu",
  "Module 4 led RGB (kèm dây và hộp)",
  "Mạch UNO - Mạch Arduino lập trình IoT và AI (kèm vỏ)",
  "Máy bơm nước 12V-1.5L/phút",
  "Thiết bị stem",
  "Camera AI Vision",
  "Module điều khiển động cơ",
  "Module servo 8 kênh I2C",
  "Servo 12G",
  "Mạch nhận tín hiệu Gamepad",
  "Sa bàn \"Xây dựng thành phố xanh\" - Không kèm phụ kiện",
  "Bộ kit học lập trình Arduino Advance Kit",
  "Yolo UNO – Mạch Arduino lập trình IoT và AI (Kèm Cáp Type C và vỏ)",
  "Cảm biến màu sắc/ánh sáng VEML6040 (kèm dây và hộp)",
  "Module dò đường 4 mắt V2 (kèm dây tín hiệu 20cm)",
  "Kit lắp ráp dự án sáng tạo STEM Starter Kit",
  "Robot phát triển tư duy Rio kèm bản đồ 15cm",
  "Hộp 1 pin cho Yolo:Bit – Có kèm pin",
  "Kit ESP32 Camera AI Version 2",
  "Module đóng ngắt 2 kênh (kèm dây và hộp)",
  "Grove shield – mạch mở rộng cho Yolo:Bit",
  "Module mắt đọc hồng ngoại IR (kèm dây và hộp)",
  "Module nhiệt độ độ ẩm DHT20 (kèm dây và hộp)",
  "Module ánh sáng V2 (kèm dây và hộp)",
  "Mô hình STEM nhà kính công nghệ cao (Smart Green House Kit)",
  "Module LCD 1602 I2C (kèm dây tín hiệu)",
  "Module PIR (kèm dây và hộp)",
  "Module góc xoay (kèm dây và hộp)",
  "Yolo:Bit V5 - Máy Tính Lập Trình Stem",
  "Module gia tốc MPU6050 (Kèm dây và hộp)",
  "Module màn hình OLED 0.96″ (kèm dây tín hiệu 20cm)",
  "Module điều khiển động cơ V1 (Kèm dây tín hiệu 20cm)",
  "Module Mạch Mở Rộng Motion Kit - kèm hộp và dây",
  "Sách Dự án STEM Zero to Hero",
  "ORC Control Hub",
  "Động cơ DC giảm tốc 6V có encoder, đầu 6P 2.0mm cho ORC K2",
  "Bộ thanh lắp ráp bổ sung ORC K2",
  "Pin sạc 2s ORC K2",
  "Gói khối vật cho sân thi đấu ORC Junior 2026"
];
    bngDisplay75_.map=new Map(approved.map(name=>[norm(name),name]));
  }
  const match=bngDisplay75_.map.get(norm(value));
  if(!match)return value;
  // Giữ nguyên cách viết hoa thủ công khi chỉ khác chữ hoa/thường.
  return match.toLowerCase()===value.toLowerCase()?value:match;
}
