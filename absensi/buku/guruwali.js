'use strict';
// Pembagian Guru Wali: jumlah siswa dibagi jumlah guru, sisa dibagikan satu per satu
const gwx=load('gwx',{});
const gwGuru=()=>gurus.filter(g=>!gwx[g]);
function gwBagi(){
 const G=gwGuru();if(!G.length||!siswa.length)return [];
 const S=[...siswa].sort((a,b)=>a.kelas.localeCompare(b.kelas,'id',{numeric:true})||a.nama.localeCompare(b.nama,'id'));
 const n=Math.floor(S.length/G.length),sisa=S.length%G.length;let i=0;
 return G.map((g,x)=>({g,s:S.slice(i,i+=n+(x<sisa?1:0))}))}
function gwInfo(){
 const G=gwGuru().length,N=siswa.length;
 $('gwInfo').textContent=!N||!gurus.length?'Unggah data peserta didik dan jadwal dahulu.':!G?'Pilih minimal satu guru.':`${N} siswa dibagi ${G} guru: ${N%G?Math.floor(N/G)+' sampai '+Math.ceil(N/G):N/G} siswa per guru.`}
function gwList(){
 $('gwList').innerHTML=gurus.map(g=>`<label><input type="checkbox" data-w="${esc(g)}" ${gwx[g]?'':'checked'}> ${esc(g)}</label>`).join('');gwInfo()}
$('gwList').onchange=e=>{gwx[e.target.dataset.w]=!e.target.checked;save('gwx',gwx);gwInfo()};
const gwRender=render;render=()=>{gwRender();gwList()};
gwList();

function gwSheet(wb,nama,judul,kolom,data){
 const ws=wb.addWorksheet(sheetName(wb,nama),{pageSetup:{paperSize:9,orientation:'portrait',fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.4,top:.5,bottom:.5,header:0,footer:0}}});
 const last=COL(kolom.length);
 judul.forEach((v,i)=>put(ws,`A${i+1}:${last}${i+1}`,v,{font:{bold:true,size:i?11:13},alignment:MID}));
 const h=judul.length+2;
 kolom.forEach(([t,w],i)=>{ws.getColumn(i+1).width=w;const c=ws.getCell(h,i+1);c.value=t;c.font={bold:true};c.alignment=MID;c.border=BOX;c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFDCE6FA'}}});
 data.forEach((r,j)=>r.forEach((v,i)=>{const c=ws.getCell(h+1+j,i+1);c.value=v;c.border=BOX;c.alignment={vertical:'middle',wrapText:true};if(typeof v==='string')c.numFmt='@'}));
 ws.pageSetup.printTitlesRow=`${h}:${h}`;ws.views=[{state:'frozen',ySplit:h}];
 return {ws,h,akhir:h+data.length}}

$('gwGo').onclick=async()=>{
 const D=gwBagi();
 if(!D.length)return alert('Unggah Dapodik dan jadwal, lalu pilih minimal satu guru.');
 $('gwGo').disabled=true;
 try{
  const wb=new ExcelJS.Workbook(),J=['DAFTAR MURID DAMPINGAN GURU WALI',cfg.sek,`Tahun Pelajaran ${cfg.tp} - Semester ${cfg.sem}`];
  const rombel=s=>[...new Set(s.map(x=>x.kelas))].join(', ');
  gwSheet(wb,'Rekap',J,[['No',5],['Nama Guru Wali',34],['NIP/NUPTK',22],['Jumlah Siswa',9],['Rombel',30]],D.map((d,i)=>[i+1,d.g,nip[d.g]||'',d.s.length,rombel(d.s)]));
  let no=0;
  const semua=gwSheet(wb,'Semua Siswa',J,[['No',5],['Nama Siswa',32],['NISN',14],['NIPD',12],['L/P',5],['Rombel',14],['Guru Wali',30],['NIP/NUPTK',22]],D.flatMap(d=>d.s.map(s=>[++no,s.nama,s.nisn,s.nis,s.jk,s.kelas,d.g,nip[d.g]||''])));
  semua.ws.pageSetup.orientation='landscape';semua.ws.autoFilter={from:{row:semua.h,column:1},to:{row:semua.akhir,column:8}};
  for(const d of D){
   const r=gwSheet(wb,d.g,[...J,'Guru Wali: '+d.g,'NIP/NUPTK: '+(nip[d.g]||'-')],[['No',5],['Nama Siswa',34],['NISN',14],['NIPD',12],['L/P',5],['Rombel',16]],d.s.map((s,i)=>[i+1,s.nama,s.nisn,s.nis,s.jk,s.kelas]));
   [`${cfg.tempat}, ${cfg.tgl}`,'Guru Wali','','','',d.g,'NIP. '+(nip[d.g]||'')].forEach((v,i)=>r.ws.getCell('D'+(r.akhir+2+i)).value=v)}
  down(await buf(wb),file(`Guru Wali ${cfg.tp} ${cfg.sem}`)+'.xlsx');$('gwSt').textContent='Selesai.'
 }catch(e){$('gwSt').textContent='Gagal: '+e.message}
 $('gwGo').disabled=false};
