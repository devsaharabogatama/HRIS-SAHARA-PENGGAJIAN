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
  period=validatePeriod_(period);
  const ss=SpreadsheetApp.openById(PAYROLL.attendance.id);
  const cells=PERIOD_CELLS.map(([s,c])=>ss.getSheetByName(s).getRange(c));
  const changes=payrollProfile_('cek kontrol',()=>cells.filter(c=>c.getDisplayValue()!==period));
  payrollProfile_('update kontrol ('+changes.length+' cell)',()=>{
    if(changes.length){changes.forEach(c=>c.setValue(period));SpreadsheetApp.flush();}
  });
  const tz=ss.getSpreadsheetTimeZone();
  const specs=[
    {cfg:PAYROLL.attendance,raw:'ABSEN',rawWidth:10,rawPeriod:9,identity:1,probeWidth:2,optional:false,critical:[0,1,4,5,6],required:[0,1]},
    {cfg:PAYROLL.overtime,raw:'LEMBUR',rawWidth:11,rawPeriod:10,identity:2,probeWidth:4,optional:true,amounts:[5,6],critical:[0,2,5,6],required:[0,2]},
    {cfg:PAYROLL.incentive,raw:'INSENTIF',rawWidth:1,rawPeriod:null,identity:1,probeWidth:3,optional:true,amounts:[5],critical:[0,1,5],required:[0,1]}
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
  // FILTER pada LEMBUR tidak dibungkus IFNA. #N/A hanya boleh dianggap
  // kosong jika log asli mengonfirmasi tidak ada baris periode tersebut.
  // Baca hanya kolom periode, satu kali per proses load pada kasus ini.
  let overtimeEmptyVerified=false;
  function verifyEmptyOvertime(x){
    if(overtimeEmptyVerified)return;
    const formula=x.source.getRange('A2').getFormula().replace(/\s+/g,'');
    const expected='=LET(data,IMPORTRANGE("1gvR5c9QXH3OzDG6zNDYPt_v-5GssVEDhRLjo_CPhFSo","LEMBUR!A2:K"),FILTER(data,INDEX(data,0,11)=$O$1))';
    if(formula!==expected)throw new Error('LEMBUR!A2 #N/A; formula berbeda dari mapping. Periksa log sumber.');
    payrollProfile_('verifikasi LEMBUR kosong dari log asli',()=>{
      const log=SpreadsheetApp.openById('1gvR5c9QXH3OzDG6zNDYPt_v-5GssVEDhRLjo_CPhFSo').getSheetByName('LEMBUR');
      if(!log)throw new Error('Log asli LEMBUR tidak ditemukan.');
      const n=Math.max(0,log.getLastRow()-1);
      const periods=n?log.getRange(2,11,n,1).getDisplayValues().map(r=>r[0]):[];
      if(periods.some(periodError_))throw new Error('Kolom periode log asli LEMBUR mengandung error.');
      if(periods.some(v=>String(v).trim()===period))throw new Error('LEMBUR!A2 #N/A tetapi log asli masih memiliki transaksi periode '+period);
      overtimeEmptyVerified=true;
    });
  }
  // Probe membaca identitas dan periode saja; subtotal tidak dihitung sebagai transaksi.
  // CUTI hanya kontrol, karena belum digunakan pada perhitungan nominal.
  function probe(){
    checkControls();
    return specs.map(x=>{
      const raw=x.source.getRange(2,1,1,x.rawWidth).getDisplayValues()[0];
      let anchor=String(raw[0]||'').trim();
      if(periodError_(anchor)){
        if(x.raw==='LEMBUR'&&anchor==='#N/A'){verifyEmptyOvertime(x);anchor='';}
        else throw new Error('Data impor belum siap: '+x.raw+' A2 ('+anchor+')');
      }
      if(!anchor&&!x.source.getRange('A2').getFormula())throw new Error('Formula impor hilang: '+x.raw+'!A2');
      if(anchor&&x.rawPeriod!==null&&raw[x.rawPeriod]!==period)throw new Error('Periode impor belum sesuai: '+x.raw);
      const n=Math.max(0,x.sh.getLastRow()-1);
      const keys=n?x.sh.getRange(2,1,n,x.probeWidth).getDisplayValues():[];
      let count=0;
      keys.forEach((row,j)=>{
        if(payrollRecapKind_(row,x)!=='detail')return;
        if(periodError_(row[0])||periodError_(row[x.identity]))throw new Error('Error periode/identitas '+x.cfg.sheet+' row '+(j+2));
        if(row[0]!==period)throw new Error('Periode rekap belum sesuai: '+x.cfg.sheet+' row '+(j+2));
        count++;
      });
      if(anchor&&!count)throw new Error('Rekap kosong sementara data mentah ada: '+x.cfg.sheet);
      if(!anchor&&count)throw new Error('Impor kosong sementara rekap masih berisi: '+x.cfg.sheet);
      if(!count&&!x.optional)throw new Error('Data wajib kosong: '+x.cfg.sheet);
      return {n,count,anchor};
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
          const kind=payrollRecapKind_(row,x);
          const fail=(msg)=>{throw new Error(x.cfg.sheet+' row '+(j+2)+': '+msg);};
          // Error nominal pada subtotal saat ada transaksi tidak dipakai dalam hitungan.
          // Saat sumber kosong, subtotal wajib kosong/nol agar rekap lama tidak lolos.
          if(kind==='total'&&state[i].count>0)return;
          if(kind!=='detail'){
            for(const k of x.critical){if(periodError_(row[k]))fail('Error formula kolom '+(k+1)+': '+row[k]);}
            const amounts=x.amounts||[6];
            if(amounts.some(k=>v[j][k]!==''&&v[j][k]!=null&&v[j][k]!==0))fail('Nominal tanpa identitas / subtotal belum bersih');
            if(kind==='empty'&&x.critical.some(k=>k!==0&&row[k]!==''&&row[k]!=null&&!amounts.includes(k)))fail('Identitas transaksi kosong');
            return;
          }
          for(const k of x.critical){if(periodError_(row[k]))fail('Error formula kolom '+(k+1)+': '+row[k]);}
          if(row[0]!==period)fail('Periode berubah saat baca');
          if(x.required.some(k=>!String(row[k]||'').trim()))fail('Identitas/periode kosong');
          keep.push(j);
        });
        if(keep.length!==state[i].count)throw new Error('Jumlah baris berubah saat baca: '+x.cfg.sheet);
        console.log('[PAYROLL PERF] '+x.cfg.sheet+' rows='+keep.length+' width='+x.width+(x.optional&&!keep.length?' (opsional kosong; nominal 0)':''));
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
 period=payrollProfile_('validasi periode',()=>validatePeriod_(period));const shared=sharedPayrollConfig_(),snap=payrollProfile_('baca snapshot',()=>snapshotRead_(period)),live=shared.live;
 const [a,o,inc]=synchronizePeriod_(period);
 const m=snap?snap.m:payrollProfile_('baca master live',()=>payrollRead_(PAYROLL.master));
 const b=snap?snap.b:payrollProfile_('baca BPJS live',()=>payrollRead_(PAYROLL.bpjs));
 const attendanceCtx=payrollProfile_('baca hasil validasi kehadiran',()=>attPayrollContext_(period,snap,m));
 const res=payrollProfile_('kalkulasi payroll',()=>loadPayrollData_(m,a,o,b,inc,attendanceCtx));
 if(attendanceCtx.warning)res.warnings.unshift(attendanceCtx.warning);
 if(attendanceCtx.historicalUnverified)res.warnings.unshift('Snapshot kepegawaian belum tersedia; tanggal join/resign LIVE, hasil prorata provisional.');
 const review=res.rows.filter(r=>r.attendanceStatus==='REVIEW').length;if(review)res.warnings.unshift(review+' karyawan belum selesai validasi kehadiran. Export tetap diizinkan jika master eligible.');
 res.warnings.unshift('Hasil validasi tersimpan; refresh halaman Validasi Kehadiran setelah koreksi sumber ABSEN/CUTI.');
 sharedPayrollAssert_(shared.revision);const allowed=!!snap||period===live;const token=Utilities.getUuid();CacheService.getScriptCache().put('PAYROLL_EXPORT_'+token,JSON.stringify({period,allowed,revision:shared.revision}),3600);
 if(!snap)res.warnings.unshift('LIVE MASTER: tidak ada snapshot '+period+(allowed?' (periode live ditetapkan Admin).':'; preview saja, export diblokir.'));
 return Object.assign(res,{period,masterSource:snap?'SNAPSHOT':'LIVE MASTER',updated:snap?snap.updated:'',exportAllowed:allowed,exportToken:token});
 }));}

// Run these from the Apps Script editor; never run loadPayroll without a period argument.
function TEST_loadPayroll(){const p=PropertiesService.getScriptProperties().getProperty('SNAPSHOT_PERIOD')||'11-2026',t=Date.now(),r=loadPayroll(p);console.log(JSON.stringify({period:r.period,masterSource:r.masterSource,updated:r.updated,count:r.rows.length,review:r.rows.filter(x=>x.attendanceStatus==='REVIEW').length,warnings:r.warnings.length,exportAllowed:r.exportAllowed,durationMs:Date.now()-t}));}
function TEST_synchronizePeriod(){return withPayrollLock_(()=>{const p=validatePeriod_(PropertiesService.getScriptProperties().getProperty('SNAPSHOT_PERIOD')||'11-2026'),t=Date.now(),[a,o,i]=synchronizePeriod_(p);console.log(JSON.stringify({period:p,absen:a.v.length,lembur:o.v.length,insentif:i.v.length,durationMs:Date.now()-t}));});}
