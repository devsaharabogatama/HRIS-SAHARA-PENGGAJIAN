function exportPayroll(rows,token,period){
 const raw=CacheService.getScriptCache().get('PAYROLL_EXPORT_'+String(token||''));const ctx=raw?JSON.parse(raw):null;
 if(!ctx||!ctx.allowed||ctx.period!==period)throw new Error('Export tidak diizinkan; muat ulang periode atau buat snapshot.');
 sharedPayrollAssert_(ctx.revision);
 if(!Array.isArray(rows)||!rows.length)throw new Error('Tidak ada data untuk diekspor.');
 const cols=payrollColumns_(), seen=new Set();
 rows=rows.map(r=>{if(!PAYROLL.categories.includes(r.category))throw new Error('Kategori tidak valid: '+r.id);if(!r.id||seen.has(r.id))throw new Error('ID kosong/duplikat: '+r.id);seen.add(r.id);r.pph=0;return payrollCalculate_(r);});
 const name='Rincian_Gaji_'+ctx.period+'_'+Utilities.formatDate(new Date(),PAYROLL.tz,'yyyyMMdd_HHmmss');
 const ss=SpreadsheetApp.create(name);const id=ss.getId();
 try{
  PAYROLL.categories.forEach((cat,i)=>{
   const sh=i===0?ss.getSheets()[0].setName(cat):ss.insertSheet(cat);
   const group=rows.filter(r=>r.category===cat), n=cols.length;
   if(sh.getMaxColumns()<n)sh.insertColumnsAfter(sh.getMaxColumns(),n-sh.getMaxColumns());
   if(sh.getMaxRows()<group.length+2)sh.insertRowsAfter(sh.getMaxRows(),group.length+2-sh.getMaxRows());
   sh.getRange(1,1,1,n).setValues([cols.map(c=>c.label)]).setFontWeight('bold').setWrap(true);
   const safeText=v=>{const s=String(v==null?'':v);return /^[=+\-@]/.test(s)?"'"+s:s;};
   if(group.length){sh.getRange(2,1,group.length,4).setNumberFormat('@');sh.getRange(2,1,group.length,n).setValues(group.map(r=>cols.map(c=>c.blank?'':c.type==='text'?safeText(r[c.key]):r[c.key])));}
   if(group.length){const colors=group.map(r=>Array(n).fill(r.attendanceStatus==='REVIEW'?'#fff5d9':'#ffffff'));sh.getRange(2,1,group.length,n).setBackgrounds(colors);sh.getRange(2,2,group.length,1).setNotes(group.map(r=>[r.attendanceStatus==='REVIEW'?'Validasi kehadiran belum selesai / provisional':r.prorated?'Gaji pokok prorata':'']));}
   const totals=cols.map((c,j)=>j===0?'TOTAL':c.type==='text'||c.blank?'':group.reduce((s,r)=>s+r[c.key],0));
   sh.getRange(group.length+2,1,1,n).setValues([totals]).setFontWeight('bold').setBorder(true,null,null,null,null,null);
   sh.getRange(2,5,group.length+1,n-4).setNumberFormat('#,##0.########');sh.getRange(2,n,group.length+1,1).setNumberFormat('#,##0');
   sh.setFrozenRows(1);sh.setFrozenColumns(2);sh.setColumnWidths(1,n,145);sh.setColumnWidth(2,220);sh.setColumnWidth(3,180);sh.setRowHeight(1,48);
  });
  SpreadsheetApp.flush();
  const url='https://www.googleapis.com/drive/v3/files/'+encodeURIComponent(id)+'/export?mimeType='+encodeURIComponent('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  const res=UrlFetchApp.fetch(url,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true});
  if(res.getResponseCode()!==200)throw new Error('Export gagal HTTP '+res.getResponseCode()+': '+res.getContentText().slice(0,300));
  sharedPayrollAssert_(ctx.revision);return {name:name+'.xlsx',base64:Utilities.base64Encode(res.getContent())};
 }finally{try{DriveApp.getFileById(id).setTrashed(true);}catch(e){console.error('File sementara gagal dibuang: '+id+' '+e.message);}}
}
