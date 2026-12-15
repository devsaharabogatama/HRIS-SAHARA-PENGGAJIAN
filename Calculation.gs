function payrollNumber_(v){if(v===''||v==null)return 0;if(typeof v!=='number'||!Number.isFinite(v))throw new Error('Nominal bukan angka: '+v);return v;}
function payrollKey_(v){return String(v==null?'':v).trim();}
function payrollName_(v){return payrollKey_(v).replace(/\s+/g,' ').toLowerCase();}
function payrollTime_(v,display,tz){
 if(v===''||v==null)return null;
 if(v instanceof Date){const s=Utilities.formatDate(v,tz,'HH:mm:ss');return payrollTime_(s,s,tz);}
 if(typeof v==='number'&&v>=0&&v<1)return Math.round(v*86400)/60;
 const s=String(display||v).trim();const m=s.match(/^(\d{1,2}):([0-5]\d)(?::([0-5]\d))?\s*(AM|PM)?$/i);
 if(!m)throw new Error('Format jam tidak valid: '+s);
 let h=+m[1];if(m[4]){if(h<1||h>12)throw new Error('Jam tidak valid: '+s);h=h%12+(m[4].toUpperCase()==='PM'?12:0);}if(h>23)throw new Error('Jam tidak valid: '+s);
 return h*60+ +m[2]+ +(m[3]||0)/60;
}
function payrollDuration_(a,b){if(a===null&&b===null)return 0;if(a===null||b===null)return 480;return b<a?b+1440-a:b-a;}
function payrollSecurity_(minutes,hourRate,minuteRate){const excess=Math.max(0,minutes-PAYROLL.securityMinutes);const hours=Math.floor(excess/60);return hours*hourRate+(excess-hours*60)*minuteRate;}
function payrollCalculate_(row){let gross=0,deduction=0;payrollColumns_().forEach(c=>{if(c.blank){row[c.key]=0;return;}if(c.type==='income'||c.type==='deduction'){const n=Math.abs(payrollNumber_(row[c.key]));row[c.key]=c.type==='deduction'?-n:n;if(c.type==='income')gross+=n;else deduction-=n;}});row.gross=gross;row.deduction=deduction;row.pphPayment=0;row.thp=Math.round(gross+deduction);return row;}
