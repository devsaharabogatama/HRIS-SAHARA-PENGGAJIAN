const PERIOD_CELLS=[['ABSEN','K1'],['CUTI','K2'],['INSENTIF','R2'],['LEMBUR','O1']];
function withPayrollLock_(fn){const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw new Error('Payroll sedang diproses pengguna lain. Coba kembali.');try{return fn();}finally{lock.releaseLock();}}
function periodOptions_(){const ss=SpreadsheetApp.openById(PAYROLL.attendance.id);const lists=PERIOD_CELLS.map(([s,c])=>{const r=ss.getSheetByName(s).getRange(c).getDataValidation();if(!r||r.getCriteriaType()!==SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST)throw new Error('Dropdown periode tidak valid: '+s+'!'+c);return r.getCriteriaValues()[0].map(String);});return lists[0].filter(p=>lists.every(l=>l.includes(p)));}
function getPayrollPeriods(){return periodOptions_();}
function validatePeriod_(p){p=String(p||'').trim();if(!/^(?:[1-9]|1[0-2])-\d{4}$/.test(p)||!periodOptions_().includes(p))throw new Error('Periode tidak valid: '+p);return p;}
function synchronizePeriod_(period){
 const ss=SpreadsheetApp.openById(PAYROLL.attendance.id);const cells=PERIOD_CELLS.map(([s,c])=>ss.getSheetByName(s).getRange(c));
 const changes=PERIOD_CELLS.filter((_,i)=>cells[i].getDisplayValue()!==period);
 if(changes.length){const url='https://sheets.googleapis.com/v4/spreadsheets/'+ss.getId()+'/values:batchUpdate';const res=UrlFetchApp.fetch(url,{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},payload:JSON.stringify({valueInputOption:'RAW',data:changes.map(([s,c])=>({range:"'"+s+"'!"+c,values:[[period]]}))}),muteHttpExceptions:true});if(res.getResponseCode()!==200)throw new Error('Sinkronisasi periode gagal HTTP '+res.getResponseCode());SpreadsheetApp.flush();}
 // Periksa periode aktual setiap baris rekap. Dua pembacaan stabil; bukan jaminan IMPORTRANGE sudah fresh.
 const deadline=Date.now()+60000;let previous='',stable=0,lastError='';
 const cfgs=[PAYROLL.attendance,PAYROLL.overtime,PAYROLL.incentive];
 while(Date.now()<deadline){try{
  if(cells.some(c=>c.getDisplayValue()!==period))throw new Error('Cell kontrol berubah.');
  const data=cfgs.map(cfg=>{const sh=ss.getSheetByName(cfg.sheet),n=Math.max(0,sh.getLastRow()-1),r=n?sh.getRange(2,1,n,cfg.width):null;return {v:r?r.getValues():[],d:r?r.getDisplayValues():[],header:sh.getRange(1,1,1,cfg.width).getDisplayValues()[0],tz:ss.getSpreadsheetTimeZone()};});
  const rawCheck=[['ABSEN',10],['LEMBUR',11],['INSENTIF',13],['CUTI',10]].map(([s,w])=>{const sh=ss.getSheetByName(s),n=Math.max(0,sh.getLastRow()-1);return n?sh.getRange(2,1,n,w).getDisplayValues():[];});
  const err=x=>/^#(REF!|N\/A|VALUE!|ERROR!|DIV\/0!|NAME\?|NUM!|NULL!)/.test(x)||/^Loading/i.test(x);
  rawCheck.forEach((rows,i)=>{if(rows.some(r=>r.some(err)))throw new Error('Data impor belum siap: '+['ABSEN','LEMBUR','INSENTIF','CUTI'][i]);if(i<2&&rows.some(r=>r[0]&&r[i===0?9:10]!==period))throw new Error('Periode data mentah belum sesuai.');});
  data.forEach((x,i)=>{const keep=[];x.d.forEach((r,j)=>{if(!r.some(v=>v!==''))return;if(r.some(err))throw new Error('Error formula '+cfgs[i].sheet);if(r[0]!==period)throw new Error('Periode rekap belum sesuai: '+cfgs[i].sheet);keep.push(j);});if(!keep.length&&rawCheck[i].some(r=>r[0]))throw new Error('Rekap kosong sementara data mentah ada: '+cfgs[i].sheet);x.v=keep.map(j=>x.v[j]);x.d=keep.map(j=>x.d[j]);});
  const signature=JSON.stringify([rawCheck,data.map(x=>x.d)]);stable=signature===previous?stable+1:1;previous=signature;
  if(stable>=2&&cells.every(c=>c.getDisplayValue()===period))return data;
 }catch(e){lastError=e.message;stable=0;previous='';}Utilities.sleep(2000);}
 throw new Error('Periode belum dapat diverifikasi. '+lastError+' Cek formula sumber dan coba Load Data lagi.');
}
function loadPayroll(period){return withPayrollLock_(()=>{
 period=validatePeriod_(period);const snap=snapshotRead_(period),live=PropertiesService.getScriptProperties().getProperty('PAYROLL_LIVE_PERIOD');
 const [a,o,inc]=synchronizePeriod_(period);
 const res=loadPayrollData_(snap?snap.m:payrollRead_(PAYROLL.master),a,o,snap?snap.b:payrollRead_(PAYROLL.bpjs),inc);
 const allowed=!!snap||period===live;const token=Utilities.getUuid();CacheService.getScriptCache().put('PAYROLL_EXPORT_'+token,JSON.stringify({period,allowed}),3600);
 if(!snap)res.warnings.unshift('LIVE MASTER: tidak ada snapshot '+period+(allowed?' (periode live ditetapkan Admin).':'; preview saja, export diblokir.'));
 return Object.assign(res,{period,masterSource:snap?'SNAPSHOT':'LIVE MASTER',updated:snap?snap.updated:'',exportAllowed:allowed,exportToken:token});
 });}
