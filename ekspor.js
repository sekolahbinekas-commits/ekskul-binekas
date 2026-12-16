// Ekspor Excel & PDF untuk halaman admin. Library dimuat saat tombol ditekan (folder lib/).
const STATUS_TEKS={lunas:'LUNAS',menunggu:'BELUM BAYAR',verifikasi:'SUDAH TRANSFER - MENUNGGU CEK ADMIN',batal:'KEDALUWARSA'};
const stt=o=>o.status==='batal'&&o.dibatalkan?'DIBATALKAN'+(o.dibatalkan==='orangtua'?' (OLEH ORANG TUA)':' (OLEH ADMIN)'):(STATUS_TEKS[o.status]||o.status);
const muatSkrip=src=>new Promise((ok,no)=>{if(document.querySelector('script[data-lib="'+src+'"]'))return ok();const s=document.createElement('script');s.src=src;s.dataset.lib=src;s.onload=ok;s.onerror=()=>no(new Error('Gagal memuat '+src));document.head.appendChild(s)});
const wibTeks=d=>d?new Date(d).toLocaleString('id-ID',{dateStyle:'medium',timeStyle:'short',timeZone:'Asia/Jakarta'}):'';
const ukuranGambar=u=>new Promise(ok=>{const i=new Image();i.onload=()=>ok({w:i.naturalWidth,h:i.naturalHeight});i.onerror=()=>ok({w:600,h:800});i.src=u});
const perkecil=u=>new Promise(ok=>{const i=new Image();i.onerror=()=>ok({gambar:u,w:600,h:800});i.onload=()=>{const k=Math.min(1,1200/Math.max(i.naturalWidth,i.naturalHeight)),c=document.createElement('canvas');c.width=Math.round(i.naturalWidth*k);c.height=Math.round(i.naturalHeight*k);const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.drawImage(i,0,0,c.width,c.height);ok({gambar:c.toDataURL('image/jpeg',.75),w:c.width,h:c.height})};i.src=u});
const ekskulDari=o=>o.items.filter(i=>i.id===i.ekskul).map(i=>i.nama);
const rincianDari=o=>o.items.map(i=>i.nama+(i.jadwal?' ('+i.jadwal+')':'')+' - Rp'+nomFmt(i.harga)).join('; ');
const nomFmt=n=>String(Math.round(Number(n)||0)).replace(/\B(?=(\d{3})+(?!\d))/g,'.');
function simpanBerkas(blob,nama){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=nama;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1500)}
const namaBerkas=(jenis,ext)=>jenis+' Ekskul SD Binekas '+new Date().toLocaleDateString('sv-SE',{timeZone:'Asia/Jakarta'})+'.'+ext;
function rekap(orders){
  const r={};orders.forEach(o=>new Set(ekskulDari(o)).forEach(n=>{const x=r[n]||(r[n]={nama:n,lunas:0,cek:0,belum:0,batal:0});if(o.status==='lunas')x.lunas++;else if(o.status==='verifikasi')x.cek++;else if(o.status==='menunggu')x.belum++;else x.batal++}));
  return Object.values(r).sort((a,b)=>a.nama.localeCompare(b.nama));
}
function baris(o){const s=o.siswa;return [o.id,wibTeks(o.dibuat),s.nama,s.kelas,s.rombel,s.gender,s.ortu,s.wa,s.email||'',ekskulDari(o).join(', '),rincianDari(o),o.total,o.kode||0,o.bayar||o.total,stt(o),o.bukti?'Ada ('+wibTeks(o.bukti.waktu)+')':'Belum ada',o.tolak||'',wibTeks(o.kedaluwarsa)]}
const KOLOM=['No. pendaftaran','Tanggal daftar','Nama siswa','Kelas','Nama kelas','Jenis kelamin','Orang tua','WhatsApp','Email','Ekskul','Rincian & biaya','Subtotal (Rp)','Kode unik (Rp)','Total transfer (Rp)','Status pembayaran','Bukti transfer','Catatan penolakan','Batas bayar'];

async function unduhExcel(orders,bukti,info){
 await muatSkrip('lib/exceljs.min.js');
 const wb=new ExcelJS.Workbook();wb.creator='Ekskul SD Binekas';wb.created=new Date();
 const ws=wb.addWorksheet('Pendaftar',{views:[{state:'frozen',ySplit:1}]});
 ws.columns=KOLOM.map((k,i)=>({header:k,width:[22,20,24,8,14,10,22,16,26,34,48,14,12,16,30,26,28,20][i]}));
 orders.forEach(o=>{const r=ws.addRow(baris(o));const st=o.status,c=r.getCell(15);
  c.font={bold:true,color:{argb:st==='lunas'?'FF12823F':st==='batal'?'FF888888':st==='verifikasi'?'FF1D4FA8':'FFC0392B'}};
  c.fill={type:'pattern',pattern:'solid',fgColor:{argb:st==='lunas'?'FFE6F4EA':st==='verifikasi'?'FFE5EFFF':st==='batal'?'FFEEEEEE':'FFFDE8E6'}};
  [12,13,14].forEach(n=>r.getCell(n).numFmt='#,##0');r.alignment={vertical:'top',wrapText:true}});
 const h=ws.getRow(1);h.font={bold:true,color:{argb:'FFFFFFFF'}};h.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF1E3A6E'}};h.alignment={vertical:'middle',wrapText:true};h.height=32;
 ws.autoFilter={from:'A1',to:{row:1,column:KOLOM.length}};
 const lunas=orders.filter(o=>o.status==='lunas');
 const w2=wb.addWorksheet('Ringkasan');w2.columns=[{width:34},{width:20}];
 [['Laporan pendaftaran ekskul SD Binekas',''],['Periode',info.periode||''],['Dibuat',wibTeks(new Date())],['',''],['Total pendaftaran',orders.length],['Lunas',lunas.length],['Sudah transfer, menunggu cek admin',orders.filter(o=>o.status==='verifikasi').length],['Belum bayar',orders.filter(o=>o.status==='menunggu').length],['Dibatalkan / kedaluwarsa',orders.filter(o=>o.status==='batal').length],['Dana lunas (Rp)',lunas.reduce((n,o)=>n+(o.bayar||o.total),0)],['Dana menunggu dicek (Rp)',orders.filter(o=>o.status==='verifikasi').reduce((n,o)=>n+(o.bayar||o.total),0)]].forEach(r=>w2.addRow(r));
 w2.getRow(1).font={bold:true,size:14};[10,11].forEach(n=>w2.getCell('B'+n).numFmt='#,##0');
 const w3=wb.addWorksheet('Rekap per ekskul');w3.columns=[{header:'Ekskul',width:34},{header:'Lunas',width:10},{header:'Menunggu cek',width:14},{header:'Belum bayar',width:13},{header:'Batal / kedaluwarsa',width:9},{header:'Total aktif',width:12}];
 rekap(orders).forEach(x=>w3.addRow([x.nama,x.lunas,x.cek,x.belum,x.batal,x.lunas+x.cek+x.belum]));
 w3.getRow(1).font={bold:true,color:{argb:'FFFFFFFF'}};w3.getRow(1).fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF1E3A6E'}};
 const w4=wb.addWorksheet('Bukti transfer');w4.columns=[{width:24},{width:22},{width:20},{width:34},{width:70}];
 w4.addRow(['No. pendaftaran','Nama siswa','Total transfer (Rp)','Status','Foto bukti transfer']).font={bold:true};
 let r=2;
 for(const o of orders){if(!o.bukti)continue;const d=bukti[o.id];const row=w4.addRow([o.id,o.siswa.nama,o.bayar||o.total,stt(o),d?'':'(gambar tidak dapat dimuat)']);row.getCell(3).numFmt='#,##0';row.alignment={vertical:'top'};
  if(d){const sz=await perkecil(d.gambar),W=360,H=Math.round(W*sz.h/sz.w);const id=wb.addImage({base64:sz.gambar,extension:'jpeg'});w4.addImage(id,{tl:{col:4,row:r-1},ext:{width:W,height:H}});row.height=Math.max(20,H*.75+6)}
  r++}
 const buf=await wb.xlsx.writeBuffer();simpanBerkas(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),namaBerkas('Pendaftaran','xlsx'));
}

async function unduhPdf(orders,bukti,info){
 await muatSkrip('lib/jspdf.umd.min.js');await muatSkrip('lib/jspdf.plugin.autotable.min.js');
 const {jsPDF}=window.jspdf;const doc=new jsPDF({orientation:'landscape',unit:'pt',format:'a4'});
 const W=doc.internal.pageSize.getWidth(),Hh=doc.internal.pageSize.getHeight(),lunas=orders.filter(o=>o.status==='lunas');
 doc.setFont('helvetica','bold');doc.setFontSize(16);doc.text('Laporan Pendaftaran Ekskul SD Binekas',40,44);
 doc.setFont('helvetica','normal');doc.setFontSize(10);doc.text((info.periode||'')+' · dibuat '+wibTeks(new Date()),40,60);
 doc.text('Total '+orders.length+' pendaftaran  |  Lunas '+lunas.length+'  |  Menunggu cek '+orders.filter(o=>o.status==='verifikasi').length+'  |  Belum bayar '+orders.filter(o=>o.status==='menunggu').length+'  |  Batal '+orders.filter(o=>o.status==='batal').length+'  |  Dana lunas Rp'+nomFmt(lunas.reduce((n,o)=>n+(o.bayar||o.total),0)),40,76);
 const warna={lunas:[18,130,63],menunggu:[192,57,43],verifikasi:[29,79,168],batal:[130,130,130]};
 doc.autoTable({startY:90,head:[['No. pendaftaran','Siswa','Kelas','Orang tua / kontak','Ekskul yang dipilih','Total transfer','Status','Bukti']],
  body:orders.map(o=>[o.id,o.siswa.nama,o.siswa.kelas+' '+o.siswa.rombel,o.siswa.ortu+'\n'+o.siswa.wa+'\n'+(o.siswa.email||''),ekskulDari(o).join('\n'),'Rp'+nomFmt(o.bayar||o.total),stt(o),o.bukti?'Ada':'Belum']),
  styles:{fontSize:8,cellPadding:3,valign:'top'},headStyles:{fillColor:[30,58,110]},columnStyles:{0:{cellWidth:92},6:{cellWidth:82,fontStyle:'bold'},5:{cellWidth:62}},
  didParseCell:d=>{if(d.section==='body'&&d.column.index===6){const o=orders[d.row.index];d.cell.styles.textColor=warna[o.status]||0}},
  didDrawPage:()=>{doc.setFontSize(8);doc.setTextColor(120);doc.text('Hal. '+doc.internal.getNumberOfPages(),W-60,Hh-20);doc.setTextColor(0)}});
 const rk=rekap(orders);
 doc.addPage();doc.setFont('helvetica','bold');doc.setFontSize(13);doc.text('Rekap per ekskul',40,44);
 doc.autoTable({startY:56,head:[['Ekskul','Lunas','Menunggu cek','Belum bayar','Batal / kedaluwarsa','Total aktif']],body:rk.map(x=>[x.nama,x.lunas,x.cek,x.belum,x.batal,x.lunas+x.cek+x.belum]),styles:{fontSize:9},headStyles:{fillColor:[30,58,110]}});
 for(const o of orders){if(!o.bukti)continue;const d=bukti[o.id];doc.addPage();
  doc.setFont('helvetica','bold');doc.setFontSize(12);doc.text('Bukti transfer · '+o.siswa.nama+' (Kelas '+o.siswa.kelas+' '+o.siswa.rombel+')',40,40);
  doc.setFont('helvetica','normal');doc.setFontSize(10);doc.text(o.id+'  |  Total transfer Rp'+nomFmt(o.bayar||o.total)+'  |  Status: '+stt(o),40,56);doc.text('Ekskul: '+ekskulDari(o).join(', '),40,70);
  if(d){const sz=await perkecil(d.gambar),maxW=W-80,maxH=Hh-110,k=Math.min(maxW/sz.w,maxH/sz.h,1);doc.addImage(sz.gambar,'JPEG',40,84,sz.w*k,sz.h*k)}else doc.text('(gambar tidak dapat dimuat)',40,100)}
 simpanBerkas(doc.output('blob'),namaBerkas('Pendaftaran','pdf'));
}
