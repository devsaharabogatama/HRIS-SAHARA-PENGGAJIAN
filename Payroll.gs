function payrollRead_(cfg){const ss=SpreadsheetApp.openById(cfg.id), sh=ss.getSheetByName(cfg.sheet);if(!sh)throw new Error('Sheet tidak ditemukan: '+cfg.sheet);const width=cfg.width, count=Math.max(0,sh.getLastRow()-cfg.start+1);const range=count?sh.getRange(cfg.start,1,count,width):null;return {v:range?range.getValues():[],d:range?range.getDisplayValues():[],header:sh.getRange(1,1,1,width).getDisplayValues()[0],tz:ss.getSpreadsheetTimeZone()};}
function payrollIndex_(arr,key){const map=new Map();arr.forEach(r=>{const k=key(r);if(!k)return;if(!map.has(k))map.set(k,[]);map.get(k).push(r);});return map;}
function payrollAttendanceId_(header){const cfg=PAYROLL.attendance.idColumn;if(cfg){let n=0;for(const c of String(cfg).toUpperCase()){if(c<'A'||c>'Z')throw new Error('idColumn tidak valid');n=n*26+c.charCodeAt(0)-64;}return n-1;}const hits=header.map((h,i)=>/^(employee id|nik|nik internal|nik karyawan|id karyawan)$/i.test(String(h).trim())?i:-1).filter(i=>i>=0);if(hits.length>1)throw new Error('Lebih dari satu kolom ID absensi; isi idColumn di Config.gs.');return hits.length?hits[0]:-1;}
// Klasifikasi baris pivot. ID/nama transaksi wajib ada; subtotal tidak dijumlahkan.
function payrollRecapKind_(row,spec){
 const t=v=>String(v==null?'':v).trim();
 const total=v=>/^(?:grand\s+total|subtotal|total)$/i.test(t(v))||/\s+(?:total|subtotal)$/i.test(t(v));
 const id=t(row[spec.identity]),p=t(row[0]);
 // Jangan anggap error periode atau identitas sebagai subtotal yang sah.
 if(periodError_(p)||periodError_(id))return 'detail';
 if(total(p)||total(id))return 'total';
 if(spec.optional&&(!id||!p)){
   const groups=spec.raw==='LEMBUR'?[1,3]:[2];
   if(groups.some(k=>total(row[k])))return 'total';
 }
 return id?'detail':'empty';
}
function loadPayrollData_(m,a,o,b,inc,attendanceCtx){
 if(!m.v.length||!m.d.some(r=>payrollKey_(r[0])))throw new Error('Data wajib kosong: BRUTO ALLOWANCE');
 if(!b.v.length||!b.d.some(r=>payrollKey_(r[0])))throw new Error('Data wajib kosong: LOG SIMULASI');
 if(!a.v.length)throw new Error('Data wajib kosong: REKAP ABSEN');
 const warnings=[], masters=m.v.map((v,i)=>({v,d:m.d[i],line:i+2})).filter(r=>r.d.some(x=>String(x).trim()!==''));
 const ids=payrollIndex_(masters,r=>payrollKey_(r.d[0])), names=payrollIndex_(masters,r=>payrollName_(r.d[1]));
 for(const [id,rs] of ids)if(rs.length>1)throw new Error('Employee ID duplikat pada master: '+id);
 const aid=payrollAttendanceId_(a.header), att=a.v.map((v,i)=>({v,d:a.d[i],line:i+2}));
 if(aid<0)warnings.push('REKAP ABSEN: kolom ID belum terdeteksi; Security menggunakan nama. Periksa Config.gs.');
 const attName=payrollIndex_(att,r=>payrollName_(r.d[1]));
 const attId=payrollIndex_(att,r=>aid<0?'':payrollKey_(r.d[aid]));
 const ot=payrollIndex_(o.v.map((v,i)=>({v,d:o.d[i]})),r=>payrollKey_(r.d[2]));
 const incentives=payrollIndex_(inc.v.map((v,i)=>({v,d:inc.d[i]})),r=>payrollKey_(r.d[1]));
 const bp=payrollIndex_(b.v.map((v,i)=>({v,d:b.d[i]})),r=>payrollKey_(r.d[0]));
 const rows=masters.map(r=>{
  const v=r.v,d=r.d,id=payrollKey_(d[0]),name=payrollKey_(d[1]),nk=payrollName_(name),job=payrollKey_(d[3]),category=payrollKey_(d[6]).toUpperCase(), security=job.toLowerCase()==='security';
  const warn=t=>warnings.push((id||'Row '+r.line)+' — '+name+': '+t);
  if(!id||!name)throw new Error('ID/nama master kosong pada row '+r.line);
  if(!PAYROLL.categories.includes(category))warn('Kategori tidak valid: '+category);
  const uniqueName=(names.get(nk)||[]).length===1;
  const byName=uniqueName?(attName.get(nk)||[]):[];
  if(!uniqueName)warn('Nama duplikat pada master; pencocokan berdasarkan nama dilewati.');
  if(!byName.length)warn('Kehadiran berdasarkan nama tidak ditemukan.');
  const days=byName.reduce((s,x)=>s+payrollNumber_(x.v[6]),0);
  let sec=0;
  if(security){const matches=(attId.get(id)||[]).concat(byName.filter(x=>aid<0||!payrollKey_(x.d[aid])));if(!matches.length)warn('Absensi Security tidak ditemukan.');let minutes=0;matches.forEach(x=>{try{minutes+=payrollDuration_(payrollTime_(x.v[4],x.d[4],a.tz),payrollTime_(x.v[5],x.d[5],a.tz));}catch(e){throw new Error('REKAP ABSEN row '+x.line+': '+e.message);}});sec=payrollSecurity_(minutes,Math.abs(payrollNumber_(v[11])),Math.abs(payrollNumber_(v[12])));}
  const br=bp.get(id)||[];if(br.length>1)throw new Error('LOG SIMULASI ID duplikat: '+id);if(!br.length)warn('LOG SIMULASI tidak ditemukan; potongan BPJS 0.');const bv=br.length?br[0].v:[];
  const num=(x)=>payrollNumber_(x);
  const row={id,name,job,category,basic:num(v[7]),tenure:num(v[9]),position:num(v[8]),transport:Math.abs(num(v[13]))*days,meal:Math.abs(num(v[14]))*days,otMeal:(ot.get(id)||[]).reduce((s,x)=>s+num(x.v[6]),0),incentive:(incentives.get(id)||[]).reduce((s,x)=>s+num(x.v[5]),0),communication:num(v[15]),security:sec,rapel:0,service:num(v[16]),overtime:security?0:(ot.get(id)||[]).reduce((s,x)=>s+num(x.v[5]),0),adjustment:0,taxAllowance:0,other:0,bpjsTk:0,loan:0,pension:num(bv[15]),bpjsK:num(bv[19]),family:Math.abs(num(bv[20]))+Math.abs(num(bv[21])),jht:num(bv[16]),pph:0,pphPayment:0};
  attApplyPayroll_(row,v,attendanceCtx);
  return payrollCalculate_(row);
 });
 return {columns:payrollColumns_(),rows,warnings,categories:PAYROLL.categories};
}
