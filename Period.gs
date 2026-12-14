const PERIOD_CELLS=[['ABSEN','K1'],['CUTI','K2'],['INSENTIF','R2'],['LEMBUR','O1']];
function withPayrollLock_(fn){const lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw new Error('Payroll sedang diproses pengguna lain. Coba kembali.');try{return fn();}finally{lock.releaseLock();}}
function periodOptions_(){const ss=SpreadsheetApp.openById(PAYROLL.attendance.id);const lists=PERIOD_CELLS.map(([s,c])=>{const r=ss.getSheetByName(s).getRange(c).getDataValidation();if(!r||r.getCriteriaType()!==SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST)throw new Error('Dropdown periode tidak valid: '+s+'!'+c);return r.getCriteriaValues()[0].map(String);});return lists[0].filter(p=>lists.every(l=>l.includes(p)));}
function getPayrollPeriods(){return periodOptions_();}
function validatePeriod_(p){p=String(p||'').trim();if(!/^(?:[1-9]|1[0-2])-\d{4}$/.test(p)||!periodOptions_().includes(p))throw new Error('Periode tidak valid: '+p);return p;}
// Profiling hanya mencatat durasi/jumlah baris, tanpa data pribadi atau nominal.
function payrollProfile_(label, fn) {
  const start=Date.now();
  try { return fn(); }
  finally { console.log('[PAYROLL PERF] '+label+' = '+(Date.now()-start)+' ms'); }
}
function periodError_(x) {
  return /^#(REF!|N\/A|VALUE!|ERROR!|DIV\/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!)/i.test(String(x)) || /^Loading/i.test(String(x));
}
function synchronizePeriod_(period) {
  const ss=SpreadsheetApp.openById(PAYROLL.attendance.id);
  const cells=PERIOD_CELLS.map(([s,c])=>ss.getSheetByName(s).getRange(c));
  const changes=payrollProfile_('cek kontrol',()=>cells.filter(c=>c.getDisplayValue()!==period));
  payrollProfile_('update kontrol ('+changes.length+' cell)',()=>{
    if(changes.length){changes.forEach(c=>c.setValue(period));SpreadsheetApp.flush();}
  });
  const tz=ss.getSpreadsheetTimeZone();
  const specs=[
    {cfg:PAYROLL.attendance,raw:'ABSEN',rawWidth:10,rawPeriod:9,critical:[0,1,4,5,6],required:[0,1]},
    {cfg:PAYROLL.overtime,raw:'LEMBUR',rawWidth:11,rawPeriod:10,critical:[0,2,5,6],required:[0,2]},
    {cfg:PAYROLL.incentive,raw:'INSENTIF',rawWidth:1,rawPeriod:null,critical:[0,1,5],required:[0,1]}
  ];
  specs.forEach((x,i)=>{
    x.sh=ss.getSheetByName(x.cfg.sheet);x.source=ss.getSheetByName(x.raw);
    if(!x.sh||!x.source)throw new Error('Sheet tidak ditemukan: '+x.cfg.sheet+' / '+x.raw);
    x.width=x.cfg.width;
    // Deteksi ID absensi bila tersedia di luar A:G; header saja yang dibaca lebih lebar.
    if(i===0){
      const header=x.sh.getRange(1,1,1,Math.max(x.width,x.sh.getLastColumn())).getDisplayValues()[0];
      const id=payrollAttendanceId_(header);
      if(id>=0){x.width=Math.max(x.width,id+1);x.critical.push(id);}
      x.header=header.slice(0,x.width);
    }else{x.header=x.sh.getRange(1,1,1,x.width).getDisplayValues()[0];}
  });
  const checkControls=()=>{if(cells.some(c=>c.getDisplayValue()!==period))throw new Error('Cell kontrol berubah.');};
  // Poll ringan: anchor impor dan satu kolom periode rekap, bukan seluruh dataset.
  // CUTI tidak dipakai dalam nominal payroll; hanya kontrolnya disinkronkan.
  function probe(){
    checkControls();
    return specs.map(x=>{
      const raw=x.source.getRange(2,1,1,x.rawWidth).getDisplayValues()[0];
      if(periodError_(raw[0]))throw new Error('Data impor belum siap: '+x.raw+' A2 ('+raw[0]+')');
      if(raw[0]&&x.rawPeriod!==null&&raw[x.rawPeriod]!==period)throw new Error('Periode impor belum sesuai: '+x.raw);
      const n=Math.max(0,x.sh.getLastRow()-1);
      const periods=n?x.sh.getRange(2,1,n,1).getDisplayValues().map(r=>r[0]):[];
      if(periods.some(v=>v!==''&&v!==period))throw new Error('Periode rekap belum sesuai: '+x.cfg.sheet);
      const count=periods.filter(v=>v===period).length;
      if(raw[0]&&!count)throw new Error('Rekap kosong sementara data mentah ada: '+x.cfg.sheet);
      if(!raw[0]&&count)throw new Error('Impor kosong sementara rekap masih berisi: '+x.cfg.sheet);
      return {n,count,anchor:raw[0]};
    });
  }
  const deadline=Date.now()+60000;let previous='',lastError='',attempt=0;
  // Jika kontrol tidak berubah, satu probe yang valid cukup. Setelah perubahan, dua probe stabil.
  const readinessStart=Date.now();
  try{
    while(Date.now()<deadline){
      attempt++;
      let state;
      try{
        state=payrollProfile_('probe '+attempt,probe);
      }catch(e){lastError=e.message;previous='';if(Date.now()<deadline)Utilities.sleep(1500);continue;}
      const signature=JSON.stringify(state);
      if(changes.length&&signature!==previous){previous=signature;if(Date.now()<deadline)Utilities.sleep(1500);continue;}
      // Dataset lengkap hanya dibaca setelah probe siap. Kesalahan kolom kritis gagal langsung.
      const data=specs.map((x,i)=>payrollProfile_('baca '+x.cfg.sheet,()=>{
        const n=state[i].n,r=n?x.sh.getRange(2,1,n,x.width):null;
        const v=r?r.getValues():[],d=r?r.getDisplayValues():[],keep=[];
        d.forEach((row,j)=>{
          if(!x.critical.some(k=>row[k]!==''&&row[k]!=null))return;
          for(const k of x.critical){if(periodError_(row[k]))throw new Error('Error formula '+x.cfg.sheet+' row '+(j+2)+' kolom '+(k+1)+': '+row[k]);}
          if(row[0]!==period)throw new Error('Periode berubah saat baca: '+x.cfg.sheet);
          if(x.required.some(k=>!String(row[k]||'').trim()))throw new Error('Identitas/periode kosong: '+x.cfg.sheet+' row '+(j+2));
          keep.push(j);
        });
        if(keep.length!==state[i].count)throw new Error('Jumlah baris berubah saat baca: '+x.cfg.sheet);
        console.log('[PAYROLL PERF] '+x.cfg.sheet+' rows='+keep.length+' width='+x.width);
        return {v:keep.map(j=>v[j]),d:keep.map(j=>d[j]),header:x.header,tz};
      }));
      // Verifikasi ringan lagi untuk mendeteksi perubahan selama pembacaan final.
      if(JSON.stringify(probe())!==signature)throw new Error('Sumber berubah selama pengambilan data. Coba Load Data lagi.');
      return data;
    }
    throw new Error('Periode belum dapat diverifikasi. '+lastError+' Cek formula sumber dan coba Load Data lagi.');
  }finally{console.log('[PAYROLL PERF] kesiapan + baca rekap = '+(Date.now()-readinessStart)+' ms; probe='+attempt);}
}
function loadPayroll(period){return payrollProfile_('total backend',()=>withPayrollLock_(()=>{
 period=payrollProfile_('validasi periode',()=>validatePeriod_(period));const snap=payrollProfile_('baca snapshot',()=>snapshotRead_(period)),live=PropertiesService.getScriptProperties().getProperty('PAYROLL_LIVE_PERIOD');
 const [a,o,inc]=synchronizePeriod_(period);
 const m=snap?snap.m:payrollProfile_('baca master live',()=>payrollRead_(PAYROLL.master));
 const b=snap?snap.b:payrollProfile_('baca BPJS live',()=>payrollRead_(PAYROLL.bpjs));
 const res=payrollProfile_('kalkulasi payroll',()=>loadPayrollData_(m,a,o,b,inc));
 const allowed=!!snap||period===live;const token=Utilities.getUuid();CacheService.getScriptCache().put('PAYROLL_EXPORT_'+token,JSON.stringify({period,allowed}),3600);
 if(!snap)res.warnings.unshift('LIVE MASTER: tidak ada snapshot '+period+(allowed?' (periode live ditetapkan Admin).':'; preview saja, export diblokir.'));
 return Object.assign(res,{period,masterSource:snap?'SNAPSHOT':'LIVE MASTER',updated:snap?snap.updated:'',exportAllowed:allowed,exportToken:token});
 }));}
