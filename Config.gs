const PAYROLL = {
  master: {id:'1Dv-qHFOKBNiuIU7i0fQ5QIJlEbQeLvFNXt8mK02hnwA', sheet:'BRUTO ALLOWANCE', start:2, width:17},
  attendance: {id:'1e15VoNXjl6TZW2uwNyNQuGjjzhuNCLlZTuFuNQywru0', sheet:'REKAP ABSEN', start:2, width:7, idColumn:null}, // null = deteksi header Employee ID / NIK; atau isi huruf kolom
  overtime: {id:'1e15VoNXjl6TZW2uwNyNQuGjjzhuNCLlZTuFuNQywru0', sheet:'REKAP UPAH LEMBUR', start:2, width:7},
  incentive: {id:'1e15VoNXjl6TZW2uwNyNQuGjjzhuNCLlZTuFuNQywru0', sheet:'REKAP INSENTIF', start:2, width:6},
  bpjs: {id:'1jw8VNxj36ov4HS7l5dLgkLMRUzkIPjnyRkNhXXfsr0U', sheet:'LOG SIMULASI', start:4, width:22},
  securityMinutes:9600, categories:['LOG','ADMIN','PRODUKSI'], tz:'Asia/Jakarta'
};
// [key, header, tipe, sumber]. Sumber kosong = tidak aktif.
const PAYROLL_COLUMNS = [
 ['id','Employee ID','text','A'], ['name','Full Name','text','B'], ['job','Job Position','text','D'], ['category','KATEGORI KEUANGAN','text','G'],
 ['basic','Basic Salary','income','H'], ['tenure','Tunjangan Masa Kerja','income','J'], ['position','Tunjangan Jabatan','income','I'],
 ['transport','Tunjangan Transportasi','income','N'], ['meal','Tunjangan Makan','income','O'], ['otMeal','Uang Makan Lembur','income','OVERTIME:G'], ['incentive','Insentif','income','INCENTIVE:F'], ['communication','Tunjangan Komunikasi','income','P'], ['formula','Tunjangan Formula','income',''], ['security','Lembur Security','income','ATTENDANCE'], ['rapel','Rapel Lembur','income','MANUAL'], ['service','Tunjangan Servis Kendaraan','income','Q'], ['transport2','Tunjangan Transport','income',''], ['bonus','Benefit Bonus','income',''], ['overtime','Overtime','income','OVERTIME'], ['adjustment','ADJUSTMENT','income','MANUAL'], ['taxAllowance','Tax Allowance','income','MANUAL'], ['gross','PENDAPATAN BRUTO','total','CALC'], ['absence','Potongan Ketidakhadiran','deduction','ATTENDANCE_VALIDATION'], ['other','Potongan Lain-lain','deduction','MANUAL'], ['bpjsTk','Potongan BPJS Ketenagakerjaan','deduction','BLANK'], ['loan','Pinjaman Karyawan','deduction','MANUAL'], ['pension','Jaminan Pensiun Employee','deduction','BPJS:P'], ['bpjsK','BPJS K Employee','deduction','BPJS:T'], ['family','BPJS K Family','deduction','BPJS:U:V'], ['jht','JHT Employees','deduction','BPJS:Q'], ['pph','PPH 21','deduction','PENDING'], ['deduction','Total Deduction','total','CALC'], ['pphPayment','PPH 21 Payment','total','PENDING'], ['thp','Take Home Pay','total','CALC']
];
function payrollColumns_(){return PAYROLL_COLUMNS.filter(c=>c[3]).map(c=>({key:c[0],label:c[1],type:c[2],manual:c[3]==='MANUAL',pending:c[3]==='PENDING',blank:c[3]==='BLANK'}));}
