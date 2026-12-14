// Periode dilabeli bulan akhir: 11-2026 = 21 Okt sampai 20 Nov.
function attDate_(v,tz){
 if(v===''||v==null)return '';
 if(v instanceof Date)return Utilities.formatDate(v,tz||PAYROLL.tz,'yyyy-MM-dd');
 if(typeof v==='number'&&Number.isFinite(v))return new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000).toISOString().slice(0,10);
 const s=String(v).trim();let m=s.match(/^(\d{4})-(\d{2})-(\d{2})$/),k;
 if(m)k=s;else{m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);if(m)k=m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0');}
 if(!k||!Number.isFinite(Date.parse(k+'T00:00:00Z'))||new Date(k+'T00:00:00Z').toISOString().slice(0,10)!==k)throw new Error('Format tanggal tidak valid: '+s);return k;
}
function attAddDay_(d,n){return new Date(Date.parse(d+'T00:00:00Z')+n*86400000).toISOString().slice(0,10);}
function attBounds_(p){const [m,y]=p.split('-').map(Number);return {start:new Date(Date.UTC(y,m-2,21)).toISOString().slice(0,10),end:new Date(Date.UTC(y,m-1,20)).toISOString().slice(0,10)};}
function attDates_(start,end){const out=[];for(let d=start;d<=end;d=attAddDay_(d,1))out.push(d);return out;}
function attWeekday_(d){const n=new Date(d+'T00:00:00Z').getUTCDay();return n>0&&n<6;}
function attHolidayKind_(title){const s=String(title).toLowerCase();if(/cuti bersama|joint holiday|joint leave|collective leave|collective holiday|substitute holiday|observed/.test(s))return 'excluded';
 if(/\bholiday\b|libur tambahan/.test(s)&&!/^(public holiday|national holiday)$/.test(s))return 'review';
 // Conservative title allowlist. Unknown events are shown for HR review, not auto deducted.
 return /^(?:new year.s day|tahun baru masehi|tahun baru 20\d\d masehi|isra.? mi.?raj|ascension of (?:jesus|christ)|kenaikan (?:yesus|isa)|good friday|wafat (?:yesus|isa)|easter(?: sunday)?|paskah|kebangkitan yesus|chinese new year|lunar new year|tahun baru imlek|nyepi|hari suci nyepi|eid(?: ul| al|-ul|-al)?[ -]?(?:fitr|adha)|idul ?fitri|idul ?adha|hari raya idul|labou?r day|international workers. day|hari buruh|vesak|waisak|hari raya waisak|pancasila day|hari lahir pancasila|islamic new year|tahun baru islam|tahun baru hijriah|independence day|hari kemerdekaan|maulid|prophet.s birthday|birthday of the prophet|christmas day|hari raya natal|kelahiran yesus|natal)(?:\b|$)/i.test(s)?'national':'review';}
function attCalendarDefault_(period){const b=attBounds_(period),id=PropertiesService.getScriptProperties().getProperty('PAYROLL_HOLIDAY_CALENDAR_ID')||'en.indonesian#holiday@group.v.calendar.google.com';let events=[],warning='';
 try{const cal=CalendarApp.getCalendarById(id);if(!cal)throw new Error('Kalender tidak tersedia; subscribe kalender hari libur Indonesia di akun eksekutor.');const zone=cal.getTimeZone();cal.getEvents(new Date(b.start+'T00:00:00+07:00'),new Date(attAddDay_(b.end,1)+'T00:00:00+07:00')).forEach(e=>{const title=e.getTitle(),kind=attHolidayKind_(title),start=attDate_(e.getStartTime(),zone),end=attDate_(e.getEndTime(),zone);const last=e.isAllDayEvent()?attAddDay_(end,-1):end;attDates_(start,last).filter(d=>d>=b.start&&d<=b.end).forEach(date=>events.push({date,title,kind}));});}catch(e){warning='Kalender belum dapat dibaca: '+e.message+' — cek dan set tanggal kerja manual sebelum simpan.';}
 const days=attDates_(b.start,b.end).map(date=>({date,work:attWeekday_(date)&&!events.some(e=>e.date===date&&e.kind==='national'),events:events.filter(e=>e.date===date)}));return {period,start:b.start,end:b.end,days,warning,reason:'',revision:'',saved:false};}
