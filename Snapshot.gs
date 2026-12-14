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
 const p=PropertiesService.getScriptProperties(), period=validatePeriod_(p.getProperty('SNAPSHOT_PERIOD'));
 const db=snapshotDb_(), name=snapshotName_(period);let sh=db.getSheetByName(name);
 const m=snapshotRows_(PAYROLL.master,[0,1,3,6]), b=snapshotRows_(PAYROLL.bpjs,[0]);
 // Validasi nominal yang digunakan payroll sebelum menimpa snapshot.
 m.rows.forEach(r=>[7,8,9,11,12,13,14,15,16].forEach(i=>payrollNumber_(r[i])));
 b.rows.forEach(r=>[15,16,19,20,21].forEach(i=>payrollNumber_(r[i])));
 const now=Utilities.formatDate(new Date(),PAYROLL.tz,'yyyy-MM-dd HH:mm:ss');
 let created=now;
 if(sh){const old=sh.getRange(1,1,1,8).getValues()[0];if(old[0]!=='PAYROLL_SNAPSHOT_V1'||old[1]!==period)throw new Error('Tab existing bukan snapshot valid; tidak ditimpa.');created=String(old[2]);}
 else sh=db.insertSheet(name);
 // Dua blok berdampingan: A:Q allowance, S:AN BPJS. Satu penulisan data.
 const offset=18,width=40,n=Math.max(5+m.rows.length,5+b.rows.length,sh.getLastRow());
 if(sh.getMaxColumns()<width)sh.insertColumnsAfter(sh.getMaxColumns(),width-sh.getMaxColumns());
 if(sh.getMaxRows()<n)sh.insertRowsAfter(sh.getMaxRows(),n-sh.getMaxRows());
 const grid=Array.from({length:n},()=>Array(width).fill(''));
 const meta=['PAYROLL_SNAPSHOT_V1',period,created,now,m.rows.length,b.rows.length,m.tz,b.tz];meta.forEach((x,i)=>grid[0][i]=x);
 ['FORMAT','PERIODE','CREATED AT','UPDATED AT','ALLOWANCE ROWS','BPJS ROWS','ALLOWANCE TZ','BPJS TZ'].forEach((x,i)=>grid[1][i]=x);
 grid[3][0]='BRUTO ALLOWANCE';grid[3][offset]='LOG SIMULASI';
 const safe=x=>typeof x==='string'&&/^[=+\-@]/.test(x)?"'"+x:x;
 m.header.forEach((x,i)=>grid[4][i]=safe(x));b.header.forEach((x,i)=>grid[4][offset+i]=safe(x));
 m.rows.forEach((r,i)=>r.forEach((x,j)=>grid[i+5][j]=safe(x)));b.rows.forEach((r,i)=>r.forEach((x,j)=>grid[i+5][offset+j]=safe(x)));
 sh.getRange(1,1,n,width).setNumberFormat('General');sh.getRange(1,2,1,3).setNumberFormat('@');
 sh.getRange(6,1,n-5,1).setNumberFormat('@');sh.getRange(6,offset+1,n-5,1).setNumberFormat('@');
 [2,4,7].forEach(c=>sh.getRange(6,c,n-5,1).setNumberFormat('@'));
 sh.getRange(1,1,n,width).setValues(grid);sh.setFrozenRows(5);sh.getRange(2,1,1,8).setFontWeight('bold');sh.getRange(5,1,1,width).setFontWeight('bold');SpreadsheetApp.flush();
 snapshotRead_(period);console.log('Snapshot '+period+' | '+now+' | '+db.getUrl());return {period,created,updated:now,allowanceRows:m.rows.length,bpjsRows:b.rows.length};
 });
}
function snapshotRead_(period){
 const sh=snapshotDb_().getSheetByName(snapshotName_(period));if(!sh)return null;
 const h=sh.getRange(1,1,1,8).getValues()[0];if(h[0]!=='PAYROLL_SNAPSHOT_V1'||h[1]!==period||!Number.isInteger(h[4])||!Number.isInteger(h[5])||h[4]<1||h[5]<1)throw new Error('Snapshot tidak lengkap: '+period);
 function block(col,width,count,tz){const r=sh.getRange(6,col,count,width),v=r.getValues(),d=r.getDisplayValues();const ids=new Set();d.forEach(x=>{const id=payrollKey_(x[0]);if(!id||ids.has(id))throw new Error('Snapshot ID kosong/duplikat: '+period);ids.add(id);});return {v,d,header:sh.getRange(5,col,1,width).getDisplayValues()[0],tz};}
 return {m:block(1,17,h[4],h[6]),b:block(19,22,h[5],h[7]),updated:String(h[3])};
}
