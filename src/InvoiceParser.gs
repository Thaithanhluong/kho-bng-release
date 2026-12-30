// Kho BNG • InvoiceParser
function parseInvoice(raw, expectedType, suppliers) {
  if(isOhstem76_(raw)) return parseOhstem76_(raw,expectedType,suppliers);
  const bng = '2001396439';
  const text = raw.normalize('NFC').replace(/\s+/g, ' ').trim();
  function check(ok, reason) {
    if (!ok) throw new Error('Cần kiểm tra: ' + reason);
  }
  function get(re, field) {
    const m = text.match(re);
    check(m, 'thiếu hoặc sai ' + field);
    return m[1].trim();
  }
  function money(value) {
    check(/^(?:\d+|\d{1,3}(?:\.\d{3})+)$/.test(value), 'định dạng tiền ' + value);
    const n = Number(value.replace(/\./g, ''));
    check(Number.isSafeInteger(n), 'tiền vượt giới hạn');
    return n;
  }
  check(!/hóa đơn (?:điều chỉnh|thay thế)|hoá đơn (?:điều chỉnh|thay thế)/i.test(text), 'hóa đơn đặc biệt');
  const symbol = get(/Ký hiệu:\s*([A-Z0-9]+)\b/i, 'ký hiệu');
  const number = get(/Số:\s*(\d+)\b/i, 'số hóa đơn');
  const d = text.match(/Ngày (\d{1,2}) tháng (\d{1,2}) năm (\d{4})/i);
  check(d, 'ngày lập');
  const dt = new Date(Date.UTC(+d[3], +d[2]-1, +d[1]));
  check(dt.getUTCDate() === +d[1] && dt.getUTCMonth() === +d[2]-1, 'ngày không hợp lệ');
  const date = [d[1].padStart(2,'0'), d[2].padStart(2,'0'), d[3]].join('/');
  const sellerTaxCode = get(/Mã số thuế:\s*([\d -]+)(?=Mã cửa hàng:|Địa chỉ:)/i, 'MST bán').replace(/ /g,'');
  const out = sellerTaxCode === bng;
  const type = out ? 'EXPORT' : 'IMPORT';
  check(!expectedType || expectedType === type, 'sai thư mục');
  const items = [];
  let seller, body, subTotal, taxTotal, grandTotal;
  if (!out) {
    const supplier=(suppliers || bngSuppliers74_()).get(sellerTaxCode);
    check(supplier && supplier.active, 'nhà cung cấp không được theo dõi');
    const buyer = get(/Tên người mua:.*?Mã số thuế:\s*([\d ]+)(?=Mã ĐVCQHVNSNN:)/i,'MST mua');
    check(buyer.replace(/ /g,'') === bng, 'người mua khác BNG');
    seller = get(/Tên người bán: (.*?) Mã số thuế:/i, 'tên bên bán');
    body = get(/chưa có thuế GTGT (.*?) Thuế suất Tổng tiền chưa thuế/i,'bảng nhập');
    // Một số PDF đặt lại thông tin hóa đơn ở cuối trang, giữa hai dòng hàng.
    body=body.replace(/Mẫu số\s*:?\s*\d+\s+Ký hiệu:\s*([A-Z0-9]+)\s+Số:\s*(\d+)(?= |$)/gi,(_,sym,num)=>{
      check(sym.toUpperCase()===symbol.toUpperCase() && num===number,'khác hóa đơn giữa trang');
      return ' ';
    }).replace(/\s+/g,' ').trim();
    body=bngNumbers762_(body);
    const parts = body.split(/(\d+) Hàng hóa, dịch vụ /i);
    check(parts.shift() === '' && parts.length, 'đầu bảng nhập');
    for (let i=0; i<parts.length; i+=2) {
      const m = parts[i+1].trim().match(/^(.+?) (Bộ|Cái|Cuốn|Lần|Chiếc|Gói|Hộp|Cặp|Bộ kit|Sợi|Mét|Tấm|Con|Quyển|Cây|Bịch|Viên|Dây|Túi) (\d+) ([\d.]+) (?:([\d.]+) )?(\d+%|KCT) ([\d.]+)$/i);
      check(m, 'dòng nhập ' + parts[i]);
      m[5]=m[5]||'0';
      add(parts[i], ...m.slice(1));
    }
    subTotal = money(get(/Tổng tiền chưa thuế \(Tổng cộng thành tiền chưa có thuế\) ([\d.]+)/i,'tổng hàng'));
    taxTotal = money(get(/Tổng tiền thuế \(Tổng cộng tiền thuế\) ([\d.]+)/i,'thuế'));
    grandTotal = money(get(/Tổng tiền thanh toán bằng số ([\d.]+)/i,'thanh toán'));
    const discount = money(get(/Tổng tiền chiết khấu thương mại ([\d.]+)/i,'chiết khấu'));
    check(discount === items.reduce((s,x)=>s+x.discount,0), 'lệch tổng chiết khấu');
  } else {
    seller = 'CÔNG TY TNHH CÔNG NGHỆ VÀ GIÁO DỤC BNG'; // tra theo MST
    body = get(/6\s*=\s*4\s*[x×]\s*5 (.*?) Thuế suất GTGT:/i,'bảng VNPT');
    const rate = get(/Thuế suất GTGT:\s*(\d+%|KCT)/i,'thuế suất');
    check(/Tổng tiền chiết khấu thương mại:\s*(?:0\s+)?Tiền thuế GTGT:/i.test(text),'chiết khấu VNPT');
    // Đọc liên tục từ đầu bảng. Không bỏ qua phần văn bản chưa khớp.
    const row = /^(\d+) (.+?) (Bộ|Cái|Cuốn|Lần) (\d+) ([\d.]+) ([\d.]+)(?: |$)/i;
    while (body) {
      const m = body.match(row);
      check(m, 'dòng xuất ' + (items.length+1));
      add(m[1],m[2],m[3],m[4],m[5],'0',rate,m[6]);
      body = body.slice(m[0].length);
    }
    subTotal = money(get(/Cộng tiền hàng:\s*([\d.]+)/i,'tổng hàng'));
    taxTotal = money(get(/Tiền thuế GTGT:\s*([\d.]+)/i,'thuế'));
    grandTotal = money(get(/Tổng cộng tiền thanh toán:\s*([\d.]+)/i,'thanh toán'));
  }
  function add(stt,name,unit,q,p,disc,vat,a) {
    check(+stt === items.length+1, 'STT ' + stt);
    const quantity = +q, unitPrice = money(p), discount = money(disc), amount = money(a);
    check(Number.isSafeInteger(quantity*unitPrice) && quantity>0 && quantity*unitPrice-discount === amount, 'số lượng hoặc tiền dòng ' + stt);
    const isShipping = /^Phí vận chuyển$/i.test(name);
    check(isShipping || !/^Lần$/i.test(unit), 'dịch vụ chưa phân loại');
    items.push({stt:+stt,name,unit,quantity,unitPrice,discount,vat,amount,isShipping});
  }
  check(items.length && items.reduce((s,x)=>s+x.amount,0) === subTotal,'lệch tổng hàng');
  check(subTotal + taxTotal === grandTotal,'lệch tổng thanh toán');
  return {symbol,number,date,type,seller,sellerTaxCode,items,subTotal,taxTotal,grandTotal};
}


// MISA meInvoice • OHSTEM. Không dùng tên tệp thay cho số hóa đơn.
function isOhstem76_(raw) {
  const t=bngText73_(raw).replace(/\s/g,'');
  return (t.includes('0319158591') || t.includes('ohstemeducation')) &&
    (t.includes('mst/cccd') || t.includes('1c26toh') || t.includes('tyleck') || t.includes('chuacapso'));
}
function parseOhstem76_(raw,type,suppliers){
  const s=bngLayout762_(raw.normalize('NFC')).replace(/\s+/g,' ').replace(/\s+%/g,'%').trim();
  const norm=bngText73_(bngNumbers762_(s)), flat=norm.replace(/\s/g,'');
  const ensure=(v,x)=>{if(!v)throw Error('OHSTEM MISA • '+x);return v;};
  ensure(!type || type==='IMPORT','Sai thư mục');
  ensure(!/hoadondieuchinh|hoadonthaythe|dieuchinhchohoadon|thaythechohoadon/.test(flat),'Chứng từ điều chỉnh hoặc thay thế');
  const sellerTaxCode='0319158591';
  ensure((suppliers||bngSuppliers74_()).get(sellerTaxCode)?.active,'Nhà cung cấp chưa bật');
  ensure(/masothue:?0319158591(?!\d|-\d)/.test(flat),'Kiểm tra MST bán');
  ensure(/mst\/cccd(?:chuho)?:?2001396439(?!\d|-\d)/.test(flat),'Kiểm tra MST mua');
  const symbol=ensure(norm.match(/ky hieu\s*:?\s*([a-z0-9]+)/),'Thiếu ký hiệu')[1].toUpperCase();
  const d=ensure(norm.match(/ngay (\d{1,2}) thang (\d{1,2}) nam (\d{4})/),'Thiếu ngày');
  const date=[d[1].padStart(2,'0'),d[2].padStart(2,'0'),d[3]].join('/');
  const dt=new Date(Date.UTC(+d[3],+d[2]-1,+d[1]));
  ensure(dt.getUTCDate()===+d[1] && dt.getUTCMonth()===+d[2]-1,'Ngày không hợp lệ');
  const draft=/so:?<?chuacapso/.test(flat);
  const no=norm.match(/(?:^|\s)so\s*:\s*(\d{1,12})(?!\d)/);
  ensure(draft!==!!no,'Thiếu hoặc mâu thuẫn số hóa đơn');
  const money=x=>{
    ensure(/^(?:\d+|\d{1,3}(?:\.\d{3})+)$/.test(x),'Sai định dạng tiền '+x);
    const v=Number(x.replace(/\./g,''));ensure(Number.isSafeInteger(v),'Tiền vượt giới hạn');return v;
  };
  const total=ensure(norm.match(/tong cong\s*:?\s*([\d.]+) ([\d.]+) ([\d.]+)/),'Thiếu tổng cộng');
  const [subTotal,taxTotal,grandTotal]=total.slice(1).map(money);
  // Một số trình trích PDF trả nhãn tổng hợp trước số tiền chiết khấu.
  const disc=norm.match(/so tien chiet khau\s*:?\s*(?:tong hop (?:thanh tien truoc thue (?:gtgt )?)?)?([\d.]+)/);
  const start=s.search(/\bSTT\b/i),end=s.search(/Số tiền chiết khấu|Tổng hợp/i);
  ensure(start>=0 && end>start,'Không xác định được bảng');
  let block=s.slice(start,end).trim();
  // Văn bản OCR có thể xen tiêu đề cột giữa STT và tên hàng.
  block=block.replace(/Thành tiền Thuế suất Tiền thuế trước thuế(?: GTGT)*/gi,' ')
    .replace(/Thành tiền trước thuế(?: GTGT)?|Thuế suất(?: GTGT)?|Tiền thuế(?: GTGT)?|Thành tiền sau thuế(?: GTGT)?|Số lượng|Đơn giá|Tỷ lệ CK|GTGT/gi,' ').replace(/\s+/g,' ').trim();
  block=bngNumbers762_(block)
    .replace(/^STT\s+Tên hàng ho[aá],? dịch vụ\s+ĐVT\s*/i,'')
    .replace(/^STT\s+Tên hàng hóa,? dịch vụ\s+ĐVT\s*/i,'')
    .replace(/^(?:sau thuế |trước thuế |Thành tiền )+/i,'')
    .replace(/(\d{4})- (\d{4})\b/g,'$1-$2').trim();
  if(/^STT\b/i.test(block)){
    const n=block.search(/ 1 /);
    ensure(n>=0 && !/\d/.test(block.slice(0,n)),'Không tách được tiêu đề và dòng 1');
    block=block.slice(n).trim();
  }
  // Khi OCR bỏ STT đầu, chỉ bổ sung nếu bắt đầu bằng tên sản phẩm và còn đủ trường tiền.
  if(/^\p{L}/u.test(block))block='1 '+block;
  block=block.replace(/^(\d+)(?=\p{L})/u,'$1 ');
  const items=[];
  // Cắt ở cuối cụm VAT đầu tiên trước khi tìm đơn vị. Nếu OCR sai một cột,
  // không cho biểu thức tên hàng chạy sang các cột của dòng tiếp theo.
  const endOfRow=/(?:^| )(?:\d+%|KCT) [\d.]+ [\d.]+(?= |$)/i;
  const line=/^(\d+) (.{1,399}?) (Bộ kit|Bộ|Cái|Cuốn|Lần|Chiếc|Gói|Hộp|Cặp|Sợi|Mét|Tấm|Con|Quyển|Cây|Bịch|Viên|Dây|Túi|Bộ đôi|Cục|Đôi|Bảng|Quả|Chai|Thùng|Miếng|Set|Kit|PCS) (\d+) ([\d.]+) (?:(\d+(?:[.,]\d+)?)% )?([\d.]+) (\d+%|KCT) ([\d.]+) ([\d.]+)$/i;
  while(block){
    const i=items.length+1;
    const tail=endOfRow.exec(block);
    const chunk=tail?block.slice(0,tail.index+tail[0].length):block;
    const row=chunk.replace(/ (B ộ|C ái|Cá i|L ần|Lầ n|H ộp|Hộ p|G ói|Gó i|T úi|Tú i)(?= \d+ )/gi,
      (_,unit)=>' '+unit.replace(' ',''));
    let m=tail && row.match(line);
    // Drive OCR đôi khi chèn STT vào giữa tên nhiều dòng. Tách các cột
    // từ cuối trước, không tìm STT trong số lượng, mã hàng hay đơn giá.
    if(tail && !m && i>1 && /^\p{L}/u.test(row)){
      const normalized=row.replace(/(\S)(Bộ|Cái|Lần|Chiếc|Hộp|Cuốn)(?= \d+ [\d.]+ )/gu,'$1 $2');
      const candidate=(i+' '+normalized).match(line);
      if(candidate){
        const words=candidate[2].split(' ');
        const at=words.indexOf(String(i));
        if(at>0 && at===words.lastIndexOf(String(i)) && at+1<words.length){
          const next=words[at+1];
          const shipping=bngText73_(candidate[2])==='phi '+i+' van chuyen';
          if(shipping || (/^\p{Lu}/u.test(next) && /\p{L}$/u.test(words[at-1]))){
            words.splice(at,1);
            candidate[2]=words.join(' ');
            m=candidate;
          }
        }
      }
    }
    // Khi ĐVT nằm giữa hai phần tên, chỉ chuyển đúng một đơn vị, giữ nguyên cột số.
    if(tail && !m){
      const cut=row.match(/^(\d+) (.+?) (\d+ [\d.]+ (?:(?:\d+(?:[.,]\d+)?)% )?[\d.]+ (?:\d+%|KCT) [\d.]+ [\d.]+)$/i);
      if(cut){
        // OCR Drive có thể dính ĐVT vào cuối tên. Ưu tiên sát cụm số,
        // chỉ xét sau khi đã xác định đủ các cột từ số lượng tới sau thuế.
        const joined=cut[2].match(/^(.+\S)(Bộ|Cái|Lần|Chiếc|Hộp|Gói|Cuốn|Cặp|Sợi|Tấm|Quyển|Túi|Viên|Miếng)$/iu);
        if(joined){
          m=[cut[1],joined[1],joined[2],cut[3]].join(' ').match(line);
        }else{
          // Tên nhiều dòng có thể bị chèn ĐVT ngay giữa tên.
          const titlePart=cut[2].replace(/(\S)(Bộ|Cái|Chiếc|Hộp|Gói|Cuốn)(?= \p{L})/gu,'$1 $2');
          const candidates=Array.from(titlePart.matchAll(/ (Bộ|Cái|Chiếc|Hộp|Gói|Cuốn) (?=\p{L})/gu));
          if(candidates.length===1){
            const unit=candidates[0];
            const title=titlePart.slice(0,unit.index)+' '+titlePart.slice(unit.index+unit[0].length);
            m=(cut[1]+' '+title+' '+unit[1]+' '+cut[3]).match(line);
          }
        }
      }
    }
    if(!m)throw Error('OHSTEM MISA • Không tách được cột dòng '+i+' • OCR: '+chunk.slice(0,200));
    const [,sn,name,unit,q,p,pc,amt,vat,tx,after]=m;
    const label=name.replace(/\b\d{1,3}(?:\.\d{3})+\s*(?:mAh|mW|Hz|rpm|mm|mV|mA)\b/gi,'');
    ensure(!/\d%|\bKCT\b|\d{1,3}\.\d{3}\b/i.test(label),'Cột số lẫn tên dòng '+i+' • OCR: '+chunk.slice(0,200));
    ensure(+sn===i,'Sai STT dòng '+i);
    const quantity=+q, unitPrice=money(p), amount=money(amt),tax=money(tx),gross=money(after);
    const rate=Number((pc||'0').replace(',','.')),base=quantity*unitPrice;
    const discount=base-amount;
    ensure(quantity>0 && Number.isSafeInteger(base) && rate<=100 && discount>=0 &&
      Math.abs(discount-Math.round(base*rate/100))<= (rate?1:0),'Sai tiền trước thuế hoặc chiết khấu dòng '+i);
    ensure(tax+amount===gross && (vat.toUpperCase()==='KCT'?tax===0:Math.abs(Math.round(amount*parseInt(vat,10)/100)-tax)<=1),'Sai thuế dòng '+i);
    const isShipping=bngText73_(name).replace(/\s/g,'')==='phivanchuyen';
    items.push({stt:i,name,unit,quantity,unitPrice,discount,vat:vat.toUpperCase(),amount,isShipping,tax});
    block=block.slice(chunk.length).trim();
  }
  const sum=k=>items.reduce((v,x)=>v+x[k],0);
  ensure(items.length && sum('amount')===subTotal && sum('tax')===taxTotal &&
    subTotal+taxTotal===grandTotal && sum('discount')===(disc?money(disc[1]):0),'Không khớp tổng cộng hoặc chiết khấu');
  const invoice={symbol,number:draft?'TAM':no[1],date,type:'IMPORT',seller:'CÔNG TY TNHH OHSTEM EDUCATION',
    sellerTaxCode,items,subTotal,taxTotal,grandTotal,draft};
  // Scanner đặt mã nội bộ theo Drive ID cho bản chưa cấp số.
  return invoice;
}


// Chỉ bỏ phần thập phân bằng 0 ở token số. Không làm tròn số lượng lẻ.
function bngNumbers762_(v){
  return v.replace(/(\d)\s*\.\s*(?=\d{3}(?:[.,\s]|$))/g,'$1.')
    .replace(/(\d)\s*,\s*(\d{2})(?=\s|%|$)/g,'$1,$2')
    .replace(/(^|\s)(\d+(?:\.\d{3})*),0{1,3}(?=\s|%|$)/g,'$1$2')
    .replace(/(\d)\s+%/g,'$1%');
}
function bngSource76_(hash){
  return typeof bngPrivate762_==='function'?bngPrivate762_(hash):'';
}

// STT và cột tiền ở giữa một tên hàng ba dòng. Không ghép khi thiếu mốc.
function bngLayout762_(raw){
  const rows=raw.split(/\r?\n/);
  let inside=/\bSTT\b/i.test(rows[0]);
  for(let i=1;i+1<rows.length;i++){
    const line=rows[i].trim();
    if(/\bSTT\b/i.test(line))inside=true;
    if(/^(Số tiền chiết khấu|Tổng hợp)/i.test(line))break;
    if(!inside)continue;
    const m=line.match(/^(\d+)\s+(.*?)(\bBộ\s+[\d,]+\s+[\d.,]+\s+.*%\s+[\d.]+\s+[\d.]+)$/i);
    if(!m)continue;
    const before=rows[i-1].trim(),after=rows[i+1].trim();
    if(!/^\p{L}/u.test(before)||/GTGT|thuế|ĐVT|%|\d\.\d{3}/i.test(before))continue;
    if(!after||/^(?:\d+\s|Số tiền|Tổng hợp|Phí vận chuyển)|%|\d\.\d{3}/i.test(after))continue;
    // STT được căn giữa tên có 4 dòng, hai dòng mỗi bên hàng số liệu.
    const above=(rows[i-2]||'').trim(),below=(rows[i+2]||'').trim();
    if(!m[2].trim() && /^\p{L}/u.test(above) && /^(?:\p{L}|\()/u.test(below)
      && !/ĐVT|GTGT|thuế|STT|Tổng hợp|chiết khấu|%|\d\.\d{3}/i.test(above+' '+below)
      && /^\s*\d+\s/.test(rows[i+3]||'') && +rows[i+3].trim().split(/\s/)[0]===+m[1]+1){
      rows[i]=[m[1],above,before,after,below,m[3]].join(' ');
      rows[i-2]=rows[i-1]=rows[i+1]=rows[i+2]='';
      continue;
    }
    rows[i]=[m[1],before,m[2],after,m[3]].join(' ');
    rows[i-1]=rows[i+1]='';
  }
  return rows.join('\n');
}
