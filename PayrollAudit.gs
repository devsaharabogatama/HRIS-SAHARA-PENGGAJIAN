/** Uji perhitungan V2 dengan data simulasi. Tidak membaca/menulis spreadsheet. */
function TEST_payrollProrata() {
  const days = Array.from({length:22}, (_,i)=>({date:'2026-11-'+String(i+1).padStart(2,'0'),work:true}));
  const master = Array(17).fill(0);
  master[7]=5500000; master[8]=500000; master[9]=100000;
  master[13]=15000; master[14]=25000;
  const cases = [
    // nama, jabatan, join, resign, actual, koreksi, dispensasi, potong, basic, absence, transport, meal, THP
    ['Aktif penuh','Operator','2020-01-01','',22,0,0,0,5500000,0,330000,550000,6980000],
    ['Potong 2 hari','Operator','2020-01-01','',20,0,0,2,5500000,-500000,300000,500000,6400000],
    ['Join 10 hari','Operator','2026-11-13','',10,0,0,0,2500000,0,150000,250000,3500000],
    ['Join 10 hari, potong 2','Operator','2026-11-13','',8,0,0,2,2500000,-500000,120000,200000,2920000],
    ['Resign hari ke-10 inklusif','Operator','2020-01-01','2026-11-10',10,0,0,0,2500000,0,150000,250000,3500000],
    ['Koreksi hadir','Operator','2020-01-01','',21,1,0,0,5500000,0,330000,550000,6980000],
    ['Dispensasi','Operator','2020-01-01','',21,0,1,0,5500000,0,315000,525000,6940000],
    ['Hadir lebih dari target','Operator','2020-01-01','',24,0,0,0,5500000,0,360000,600000,7060000],
    ['Security dikecualikan','Security','2026-11-13','',10,0,0,0,5500000,0,150000,250000,6500000]
  ];
  let passed=0;
  cases.forEach(c=>{
    const [name,job,join,resign,actual,correction,dispensation,cut,basic,absence,transport,meal,thp]=c;
    const row={id:'TEST',job,basic:master[7],position:master[8],tenure:master[9],transport:actual*master[13],meal:actual*master[14]};
    const ctx={setting:{days},emp:new Map([['TEST',['TEST',join,resign,'Active']]]),records:new Map([['TEST',{actual,correction,dispensation,cut,employmentKnown:true,status:'VALIDATED'}]])};
    attApplyPayroll_(row,master,ctx); payrollCalculate_(row);
    const expected={basic,absence,transport,meal,thp,position:500000,tenure:100000};
    Object.keys(expected).forEach(k=>{if(Math.abs(row[k]-expected[k])>1e-7)throw new Error(name+' / '+k+': expected '+expected[k]+', actual '+row[k]);});
    console.log('PASS '+name+' | basic='+row.basic+' | absence='+row.absence+' | THP='+row.thp);passed++;
  });
  console.log('PASS '+passed+'/'+cases.length+' kasus. Tidak ada perubahan spreadsheet.');
}
