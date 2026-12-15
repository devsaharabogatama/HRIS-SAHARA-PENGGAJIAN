// ADMIN ONLY: fungsi berakhiran underscore tidak dapat dipanggil google.script.run.
// Jalankan dari editor Apps Script, setelah mengisi Script Properties.
function setupSnapshotDatabase_(){
 return withPayrollLock_(()=>{
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('PAYROLL_DATABASE_ID')){const url=SpreadsheetApp.openById(p.getProperty('PAYROLL_DATABASE_ID')).getUrl();console.log(url);return url;}
  const ss=SpreadsheetApp.create('PAYROLL DATABASE');
  ss.getSheets()[0].setName('README').getRange('A1:A4').setValues([['PAYROLL DATABASE'],['Satu tab SNAPSHOT_MM-YYYY per periode; jangan ubah layout.'],['Snapshot menyimpan BRUTO ALLOWANCE dan LOG SIMULASI sebagai nilai.'],['Capture/update melalui editor Apps Script.']]);
  p.setProperty('PAYROLL_DATABASE_ID',ss.getId());console.log(ss.getUrl());return ss.getUrl();
 });
}
function snapshotDb_(){const id=PropertiesService.getScriptProperties().getProperty('PAYROLL_DATABASE_ID');if(!id)throw new Error('Admin harus menjalankan setupSnapshotDatabase_ dahulu.');return SpreadsheetApp.openById(id);}
function snapshotName_(p){return 'SNAPSHOT_'+p;}
function snapshotRows_(cfg,identityCols){
 const src=payrollRead_(cfg);const sh=SpreadsheetApp.openById(cfg.id).getSheetByName(cfg.sheet);const header=sh.getRange(cfg.start-1,1,1,cfg.width).getDisplayValues()[0].map((x,i)=>x||('Kolom '+String.fromCharCode(65+i)));const out=[];const ids=new Set();
 src.v.forEach((v,i)=>{const d=src.d[i];if(!v.slice(0,cfg.width).some(x=>x!==''&&x!=null))return;const id=payrollKey_(d[0]);if(!id)throw new Error(cfg.sheet+' ID kosong row '+(cfg.start+i));if(ids.has(id))throw new Error(cfg.sheet+' ID duplikat: '+id);ids.add(id);
 const row=v.slice(0,cfg.width);identityCols.forEach(j=>row[j]=String(d[j]||''));if(row.some(x=>typeof x==='string'&&/^#(REF!|N\/A|VALUE!|ERROR!|DIV\/0!|NAME\?|NUM!|NULL!)/.test(x)))throw new Error(cfg.sheet+' mengandung error formula row '+(cfg.start+i));out.push(row);});
 if(!out.length)throw new Error(cfg.sheet+' kosong; capture dibatalkan.');return {rows:out,header,tz:src.tz};
}
function captureSnapshot_(){
 return withPayrollLock_(()=>{
 sharedAdminOnlyCapture_();
 const p=PropertiesService.getScriptProperties(), period=validatePeriod_(p.getProperty('SNAPSHOT_PERIOD'));
 const db=snapshotDb_(), name=snapshotName_(period);let sh=db.getSheetByName(name);
 const m=snapshotRows_(PAYROLL.master,[0,1,3,6]), b=snapshotRows_(PAYROLL.bpjs,[0]), employment=attEmploymentLive_();
 const employeeIds=new Set(employment.map(r=>r[0]));m.rows.forEach(r=>{if(!employeeIds.has(String(r[0])))throw new Error('ID master tidak ditemukan di ID KARYAWAN: '+r[0]);});
 // Validasi nominal yang digunakan payroll sebelum menimpa snapshot.
 m.rows.forEach(r=>[7,8,9,11,12,13,14,15,16].forEach(i=>payrollNumber_(r[i])));
 b.rows.forEach(r=>[15,16,19,20,21].forEach(i=>payrollNumber_(r[i])));
 const now=Utilities.formatDate(new Date(),PAYROLL.tz,'yyyy-MM-dd HH:mm:ss');
 let created=now;
 if(sh){const old=sh.getRange(1,1,1,8).getValues()[0];if(old[0]!=='PAYROLL_SNAPSHOT_V1'||old[1]!==period)throw new Error('Tab existing bukan snapshot valid; tidak ditimpa.');created=String(old[2]);}
 else sh=db.insertSheet(name);
 // Dua blok berdampingan: A:Q allowance, S:AN BPJS. Satu penulisan data.
 const offset=18,width=45,n=Math.max(5+m.rows.length,5+b.rows.length,5+employment.length,sh.getLastRow());
 if(sh.getMaxColumns()<width)sh.insertColumnsAfter(sh.getMaxColumns(),width-sh.getMaxColumns());
 if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
 const grid=Array.from({length:n},()=>Array(width).fill(''));
 const meta=['PAYROLL_SNAPSHOT_V1',period,created,now,m.rows.length,b.rows.length,m.tz,b.tz];meta.forEach((x,i)=>grid[0][i]=x);
 ['FORMAT','PERIODE','CREATED AT','UPDATED AT','ALLOWANCE ROWS','BPJS ROWS','ALLOWANCE TZ','BPJS TZ'].forEach((x,i)=>grid[1][i]=x);
 grid[3][0]='BRUTO ALLOWANCE';grid[3][offset]='LOG SIMULASI';grid[3][41]='DATA KEPEGAWAIAN';
 ['EMPLOYMENT_V1',employment.length,now,''].forEach((x,i)=>grid[0][41+i]=x);
 ['FORMAT','EMPLOYEE ROWS','UPDATED AT',''].forEach((x,i)=>grid[1][41+i]=x);
 ['EMPLOYEE_ID','JOIN_DATE','RESIGN_DATE','EMPLOYEE_STATUS'].forEach((x,i)=>grid[4][41+i]=x);
 employment.forEach((r,i)=>r.forEach((x,j)=>grid[i+5][41+j]=x));
 const safe=x=>typeof x==='string'&&/^[=+\-@]/.test(x)?"'"+x:x;
 m.header.forEach((x,i)=>grid[4][i]=safe(x));b.header.forEach((x,i)=>grid[4][offset+i]=safe(x));
 m.rows.forEach((r,i)=>r.forEach((x,j)=>grid[i+5][j]=safe(x)));b.rows.forEach((r,i)=>r.forEach((x,j)=>grid[i+5][offset+j]=safe(x)));
 sh.getRange(1,1,n,width).setNumberFormat('General');sh.getRange(1,2,1,3).setNumberFormat('@');
 sh.getRange(6,1,n-5,1).setNumberFormat('@');sh.getRange(6,offset+1,n-5,1).setNumberFormat('@');
 [2,4,7].forEach(c=>sh.getRange(6,c,n-5,1).setNumberFormat('@'));
 sh.getRange(1,42,n,4).setNumberFormat('@');sh.getRange(1,1,n,width).setValues(grid);sh.setFrozenRows(5);sh.getRange(2,1,1,8).setFontWeight('bold');sh.getRange(5,1,1,width).setFontWeight('bold');SpreadsheetApp.flush();
 snapshotRead_(period);attEmploymentSnapshot_(period);console.log('Snapshot '+period+' | '+now+' | '+db.getUrl());return {period,created,updated:now,allowanceRows:m.rows.length,bpjsRows:b.rows.length};
 });
}
function snapshotRead_(period){
 const sh=snapshotDb_().getSheetByName(snapshotName_(period));if(!sh)return null;
 const h=sh.getRange(1,1,1,8).getValues()[0];if(h[0]!=='PAYROLL_SNAPSHOT_V1'||h[1]!==period||!Number.isInteger(h[4])||!Number.isInteger(h[5])||h[4]<1||h[5]<1)throw new Error('Snapshot tidak lengkap: '+period);
 function block(col,width,count,tz){const r=sh.getRange(6,col,count,width),v=r.getValues(),d=r.getDisplayValues();const ids=new Set();d.forEach(x=>{const id=payrollKey_(x[0]);if(!id||ids.has(id))throw new Error('Snapshot ID kosong/duplikat: '+period);ids.add(id);});return {v,d,header:sh.getRange(5,col,1,width).getDisplayValues()[0],tz};}
 const ext=sh.getMaxColumns()>=49?sh.getRange(1,47,2,3).getDisplayValues():[[],[]];const allowanceVersion=ext[1][0]==='ALLOWANCE_UPDATED_AT'&&ext[0][0]?ext[0][0]:String(h[3]);
 return {m:block(1,17,h[4],h[6]),b:block(19,22,h[5],h[7]),updated:String(h[3]),allowanceVersion};
}

// ADMIN ONLY: backfill blok kepegawaian saja. Pastikan tanggal join/resign LIVE benar untuk periode lama sebelum menjalankan.
function captureEmploymentSnapshot_(){return withPayrollLock_(()=>{sharedAdminOnlyCapture_();const period=validatePeriod_(PropertiesService.getScriptProperties().getProperty('SNAPSHOT_PERIOD'));const snap=snapshotRead_(period);if(!snap)throw new Error('Snapshot master tidak tersedia; gunakan captureSnapshot_ untuk periode baru.');const sh=snapshotDb_().getSheetByName(snapshotName_(period)),rows=attEmploymentLive_(),ids=new Set(rows.map(r=>r[0]));snap.m.d.forEach(r=>{if(!ids.has(r[0]))throw new Error('ID master historis tidak ditemukan di data live: '+r[0]);});const now=Utilities.formatDate(new Date(),PAYROLL.tz,'yyyy-MM-dd HH:mm:ss');const n=Math.max(5+rows.length,sh.getLastRow());if(sh.getMaxColumns()<45)sh.insertColumnsAfter(sh.getMaxColumns(),45-sh.getMaxColumns());if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());const grid=Array.from({length:n},()=>Array(4).fill(''));grid[0]=['EMPLOYMENT_V1',rows.length,now,''];grid[1]=['FORMAT','EMPLOYEE ROWS','UPDATED AT',''];grid[3][0]='DATA KEPEGAWAIAN';grid[4]=['EMPLOYEE_ID','JOIN_DATE','RESIGN_DATE','EMPLOYEE_STATUS'];rows.forEach((r,i)=>grid[i+5]=r);sh.getRange(1,42,n,4).setNumberFormat('@').setValues(grid);sh.getRange(5,42,1,4).setFontWeight('bold');SpreadsheetApp.flush();attEmploymentSnapshot_(period);console.log('Employment snapshot '+period+' rows='+rows.length+' updated='+now);});}
function TEST_snapshot(){const p=validatePeriod_(PropertiesService.getScriptProperties().getProperty('SNAPSHOT_PERIOD')||'11-2026'),t=Date.now(),s=snapshotRead_(p),e=s?attEmploymentSnapshot_(p):null;console.log(JSON.stringify({period:p,available:!!s,updated:s?s.updated:'',allowanceRows:s?s.m.v.length:0,bpjsRows:s?s.b.v.length:0,employmentRows:e?e.rows.length:0,employmentUpdated:e?e.updated:'',durationMs:Date.now()-t}));}
