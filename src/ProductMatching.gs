// C thay đổi khi duyệt. F:I lưu đề xuất và trạng thái. Ghi chú ô I ràng buộc với dữ liệu đã xem.
function bngAiHeaders_(){return ['SKU đề xuất','Độ tin cậy','Lý do','Trạng thái duyệt'];}
function bngAiLock_(fn){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(4000))throw Error('Kho đang bận. Thử lại sau.');
  try{return fn();}finally{lock.releaseLock();}
}
function bngAiNorm_(s){
  return String(s).normalize('NFD').toLowerCase().replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d')
    .replace(/\baduino\b/g,'arduino').replace(/\btybe\b/g,'type').replace(/[^a-z0-9]+/g,' ').trim();
}
function bngAiKey_(s){return String(s).normalize('NFC').toLowerCase().replace(/\s/g,'');}
// Khóa chặt hơn khóa tìm ứng viên: không bỏ dấu tiếng Việt, mã model, quy cách hay từ mô tả.
function bngAiAutoKey_(s){
  return String(s).normalize('NFC').toLowerCase().trim()
    .replace(/\baduino\b/g,'arduino').replace(/\btybe\b/g,'type').replace(/\bkít\b/g,'kit')
    .replace(/[‐‑‒–—―]/g,'-').replace(/\s*([(),:-])\s*/g,'$1').replace(/\s+/g,' ');
}
// Chỉ bỏ hậu tố phụ kiện đi kèm được liệt kê rõ ràng. Không bỏ model,
// phiên bản, điện áp, cấu hình bộ kit hoặc phụ kiện bán thành dòng riêng.
function bngAiCoreKey_(s){
  const key=bngAiAutoKey_(s);
  const m=key.match(/^(.*?)(?:\(kèm\s+([^()]*)\)|(?:[-,]|\s+)kèm\s+([^()]*))$/);
  if(!m)return key;
  const core=m[1].trim();
  const accessories=(m[2]||m[3]).trim().split(/\s*(?:,|\+| và )\s*/);
  const simple=/^(?:vỏ(?: bảo vệ)?|hộp(?: đựng)?|(?:dây|cáp)(?: (?:usb(?:[ -]?[ac]| type[ -]?c)?|type[ -]?c|tín hiệu|nối))?(?: \d+(?:[.,]\d+)?\s*(?:cm|m))?)$/;
  return core&&accessories.every(a=>simple.test(a))?core:key;
}
// Điểm Gemini không đủ để tự gộp nếu thiết bị chính chưa khớp chắc chắn.
function bngAiAutoReview_(x,rows,y,score){
  if(!Number.isFinite(score)||score<0.95)return 'Gemini dưới 95% • Cần duyệt thủ công.';
  const key=bngAiCoreKey_(x.name);
  if(!y||!key||bngAiKey_(x.unit)!==bngAiKey_(y.unit)||key!==bngAiCoreKey_(y.name))
    return 'Tên gốc chưa khớp chắc chắn • Kiểm tra thiết bị chính, model, linh kiện/bộ và quy cách.';
  if(rows.some(z=>z.group!==x.group&&z.group!==y.group&&bngAiKey_(z.unit)===bngAiKey_(x.unit)&&bngAiCoreKey_(z.name)===key))
    return 'Có nhiều SKU cùng tên chuẩn hóa • Cần duyệt thủ công.';
  return '';
}
function bngAiRead_(init){
  const s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('BNG_DM');
  if(!s||!s.getLastRow())throw Error('Khởi tạo BNG_DM trước.');
  const hdr=bngAiHeaders_(), n=s.getLastRow();
  if(s.getMaxColumns()<9){
    if(!init)return {s,rows:[],ready:false};
    s.insertColumnsAfter(s.getMaxColumns(),9-s.getMaxColumns());
  }
  const area=s.getRange(1,1,n,9),values=area.getValues(),head=values.shift();
  if(head[0]!=='Tên trên hóa đơn'||head[1]!=='ĐVT'||head[2]!=='Tên chuẩn / SKU'||head[3]!=='Tồn đầu')
    throw Error('Kiểm tra A:D trong BNG_DM.');
  const ready=hdr.every((v,i)=>head[5+i]===v);
  if(!ready){
    if(!init)return {s,rows:[],ready:false};
    const dest=s.getRange(1,6,n,4);
    if(!dest.isBlank()||dest.getNotes().some(r=>r.some(Boolean)))throw Error('F:I đã có dữ liệu. Hãy chuyển dữ liệu riêng ra ngoài vùng này.');
    s.getRange(1,6,1,4).setValues([hdr]).setBackground('#14594e').setFontColor('#ffffff').setFontWeight('bold');
    [210,115,300,145].forEach((w,i)=>s.setColumnWidth(6+i,w));
  }
  const notes=n>1?s.getRange(2,9,n-1,1).getNotes():[];
  const formulas=area.getFormulas().slice(1);
  if(formulas.some(r=>r.slice(5).some(Boolean)))throw Error('Không ghi lên công thức F:I.');
  const rows=values.map((r,k)=>({id:k+2,name:String(r[0]).trim(),unit:String(r[1]).trim(),sku:String(r[2]).trim(),
    opening:r[3],fixed:!!formulas[k][2],target:String(r[5]),score:r[6],reason:String(r[7]),state:String(r[8]),note:notes[k][0]}))
    .filter(x=>x.name&&x.unit&&x.sku);
  return {s,rows,ready:true};
}
function bngAiStamp_(x,target){
  return bngHash_(JSON.stringify([x.name,x.unit,x.sku,target||'']));
}
function bngAiIndex_(rows){
  const counts=new Map();
  for(const x of rows){
    x.group=JSON.stringify([bngAiKey_(x.unit),bngAiKey_(x.sku)]);
    counts.set(x.group,(counts.get(x.group)||0)+1);
    x.norm=bngAiNorm_(bngAiCoreKey_(x.name));
    x.words=new Set(x.norm.split(' ').filter(t=>t.length>1));
    x.digits=(x.norm.match(/\d+/g)||[]).join('|');
  }
  for(const x of rows){
    x.protected=x.fixed||counts.get(x.group)>1||bngAiKey_(x.name)!==bngAiKey_(x.sku)||x.state==='Tự duyệt'||x.state==='Đã duyệt'||x.state==='Giữ riêng';
  }
  return rows;
}
function bngAiOptions_(x,rows){
  const options=new Map();
  for(const y of rows){
    if(x.group===y.group||bngAiKey_(x.unit)!==bngAiKey_(y.unit)||x.digits!==y.digits)continue;
    if(!y.protected && y.id>x.id)continue;
    if(y.state==='Giữ riêng'||y.state==='Chờ duyệt'||/^[=+@-]/.test(y.sku))continue;
    let overlap=0;
    for(const w of x.words)if(y.words.has(w))overlap++;
    const exact=x.norm && x.norm===y.norm;
    if(!exact&&!overlap)continue;
    const score=exact?2:overlap/Math.max(x.words.size,y.words.size);
    if(!options.has(y.group)||options.get(y.group).score<score)options.set(y.group,{y,score});
  }
  return Array.from(options.values()).sort((a,b)=>b.score-a.score).slice(0,5);
}
function bngAiPlan_(rows,remote,verifyExact){
  bngAiIndex_(rows);
  const proposals=[],batch=[];
  for(const x of rows){
    if(x.protected||x.state||x.target)continue;
    const choices=bngAiOptions_(x,rows);
    if(!choices.length)continue;
    if(!verifyExact && choices[0].score===2 && !choices.slice(1).some(o=>o.score===2)){
      proposals.push({id:x.id,target:choices[0].y.id,reason:'Quy tắc • Thiết bị chính khớp sau chuẩn hóa',score:''});
    }else if(remote){
      batch.push({id:x.id,name:x.name,unit:x.unit,options:choices.map(({y})=>({id:y.id,name:y.name,sku:y.sku}))});
    }
  }
  return {proposals,batch};
}
function bngAiState(){
  const cfg=bngGemConfig_(),{rows,ready}=bngAiRead_(false);
  const pending=rows.filter(x=>x.state==='Chờ duyệt');
  const issues=rows.filter(x=>['Thiếu dữ liệu','Lỗi AI'].includes(x.state));
  return {ready,issueCount:issues.length,approve:!!cfg.key&&cfg.approve,hasKey:!!cfg.key,model:cfg.model,auto:cfg.auto,count:pending.length,
    pending:pending.slice(0,25).map(x=>({id:x.id,name:x.name,unit:x.unit,sku:x.sku,target:x.target,
      score:x.score===''?'':Math.round(x.score*100)+'%',reason:x.reason,token:x.note}))};
}
function bngAiScan(remote,repeat){
  return bngSharedTask_('Đối chiếu SKU',()=>bngAiScan_(remote===true,repeat===true,false));
}
function bngAiScan_(remote,repeat,automatic){
  const old=bngAiLock_(()=>bngAiRead_(true).rows);
  const snapshot=JSON.stringify(old);
  if(repeat)for(const x of old)if(['Chưa khớp','Lỗi AI','Thiếu dữ liệu'].includes(x.state))x.state='';
  const cfg=bngGemConfig_();
  const allow=remote && cfg.key && cfg.approve;
  const {proposals,batch}=bngAiPlan_(old,remote,allow);
  const limit=automatic?20:100;
  const questions=batch.slice(0,limit);
  const responses=[];
  let sent=0;
  for(let i=0;i<questions.length;i+=20){
    if(bngStopping_())break;
    if(automatic && !bngGemConfig_().auto)return 'Đã tắt AI.';
    const part=questions.slice(i,i+20);
    responses.push(...bngGemFetch_(part));sent+=part.length;
  }
  const changes=proposals.concat(responses.map(x=>({...x,score:x.score/100,reason:'Gemini • '+x.reason.replace(/[\r\n]/g,' ').slice(0,160)})));
  if(!changes.length)return 'Không có đề xuất mới.';
  let applied=0;
  const message=bngAiLock_(()=>{
    const {s,rows}=bngAiRead_(false);
    if(JSON.stringify(rows)!==snapshot)throw Error('Danh mục đã thay đổi. Quét lại.');
    const now=bngGemConfig_();
    if(automatic&&!now.auto)return 'Đã tắt AI.';
    const auto=allow && now.approve && now.key===cfg.key && now.model===cfg.model;
    bngAiIndex_(rows);
    const byId=new Map(rows.map(x=>[x.id,x]));
    const moving=new Set(changes.filter(x=>x.target).map(x=>x.id));
    let total=0,waiting=0,issues=0;
    const edits=[],approved=[];
    for(const c of changes){
      if(moving.has(c.target)){waiting++;continue;}
      const x=byId.get(c.id),target=c.target?byId.get(c.target).sku:'';
      const note=bngAiStamp_(x,target);
      let state=target?'Chờ duyệt':'Chưa khớp',reason=c.reason;
      if(c.status==='ERROR'||c.status==='MISSING_DATA'){
        state=c.status==='ERROR'?'Lỗi AI':'Thiếu dữ liệu';
        issues++;
      }
      if(auto && c.status==='MATCH' && target){
        const conflict=bngAiConflict_(x,rows,target)||bngAiAutoReview_(x,rows,byId.get(c.target),c.score);
        if(conflict)reason=(c.reason+' • '+conflict).slice(0,450);
        else{
          approved.push({x,target});
          // Giữ chỗ cho tồn đầu của các dòng khác trong cùng lô.
          x.sku=target;
        }
      }
      if(state==='Chờ duyệt')total++;
      edits.push({id:x.id,data:[target,c.score,reason,state],note});
    }
    edits.sort((a,b)=>a.id-b.id);
    for(let i=0;i<edits.length;){
      let j=i+1;
      while(j<edits.length&&edits[j].id===edits[j-1].id+1)j++;
      const part=edits.slice(i,j);
      s.getRange(edits[i].id,6,part.length,1).setNumberFormat('@');
      s.getRange(edits[i].id,7,part.length,1).setNumberFormat('0%');
      s.getRange(edits[i].id,6,part.length,4).setValues(part.map(e=>e.data));
      s.getRange(edits[i].id,9,part.length,1).setNotes(part.map(e=>[e.note]));
      i=j;
    }
    if(approved.length){
      PropertiesService.getScriptProperties().setProperty('BNG_REFRESH_PENDING','1');
      for(const {x,target} of approved){
        s.getRange(x.id,3).setNumberFormat('@').setValue(target);
        s.getRange(x.id,9).setValue('Tự duyệt');
        applied++;
      }
    }
    SpreadsheetApp.flush();
    const rest=batch.length-sent+waiting;
    return 'Tự duyệt '+applied+' • Chờ duyệt '+(total-applied)+
      (issues?' • '+issues+' dòng lỗi hoặc thiếu dữ liệu, xem BNG_DM cột H–I.':'')+
      (rest?' • Còn '+rest+' dòng, quét tiếp.':'');
  });
  if(applied){
    try{refreshInventoryV4();return message+' • Đã tính lại 4 báo cáo.';}
    catch(e){return message+' • Đã lưu SKU. Báo cáo chưa đồng bộ. Bấm Làm mới báo cáo. '+e.message;}
  }
  return message;
}
function bngAiConflict_(x,rows,target){
  if(x.protected||!bngAiOptions_(x,rows).some(o=>o.y.sku===target))
    return 'SKU đã thay đổi hoặc được dùng chung. Kiểm tra lại trước khi gộp.';
  if(Number(x.opening)&&rows.some(y=>y.id!==x.id&&bngAiKey_(y.unit)===bngAiKey_(x.unit)&&bngAiKey_(y.sku)===bngAiKey_(target)&&Number(y.opening)))
    return 'Cả hai SKU đều có tồn đầu. Đối chiếu cột D trước khi gộp.';
  return '';
}
function bngAiDecide(id,token,accept){
  return bngSharedTask_('Duyệt SKU',()=>bngAiDecide_(id,token,accept));
}
function bngAiDecide_(id,token,accept){
  if(!Number.isInteger(id)||typeof accept!=='boolean')throw Error('Lựa chọn không hợp lệ.');
  bngAiLock_(()=>{
    const {s,rows}=bngAiRead_(false);
    bngAiIndex_(rows);
    const x=rows.find(r=>r.id===id);
    if(!x||x.state!=='Chờ duyệt'||token!==x.note||x.note!==bngAiStamp_(x,x.target))
      throw Error('Dòng đã thay đổi. Kiểm tra lại và xóa nội dung F:I của dòng cũ để quét lại.');
    if(accept){
      const conflict=bngAiConflict_(x,rows,x.target);
      if(conflict)throw Error(conflict);
      PropertiesService.getScriptProperties().setProperty('BNG_REFRESH_PENDING','1');
      s.getRange(id,3).setNumberFormat('@').setValue(x.target);
    }
    s.getRange(id,9).setValue(accept?'Đã duyệt':'Giữ riêng');
    SpreadsheetApp.flush();
  });
  if(accept){
    try{refreshInventoryV4();}
    catch(e){return 'Đã lưu SKU. Hãy làm mới báo cáo • '+e.message;}
  }
  return accept?'Đã gộp và tính lại 4 báo cáo.':'Đã giữ riêng sản phẩm.';
}
