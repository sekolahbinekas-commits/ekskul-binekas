// Disalin dari katalog.js. Ubah data ekskul di SINI dan di katalog.html (isinya sama).
// Sumber: katalog "Ekstrakurikuler Pilihan SD Binekas" TA 2026-2027 (ekskul SD 2026 s1) + revisi sekolah. Ubah data di sini.
const L=(a,b,la,lb)=>[{id:'l12',label:'Kelas 1-2',kelas:[1,2],jam:a,lokasi:la||''},{id:'l36',label:'Kelas 3-6',kelas:[3,4,5,6],jam:b,lokasi:lb||''}];
const STD=L('13.30-14.30','14.30-15.30'), BELA=L('13.30-15.00','14.30-16.00');
const E=(id,ikon,nama,hari,harga,min,sesi,desk,tambahan,ket)=>({id,ikon,nama,hari,harga,min,sesi,desk,tambahan:tambahan||[],ket:ket||''});
// Status pendaftar: biaya dengan baru:true hanya dikenakan jika orang tua memilih "Pendaftar baru".
const STATUS={id:'status',nama:'Status pendaftar',opsi:[['Pendaftar lama',0],['Pendaftar baru',0]]};
const KATALOG=[
E('coding','💻','Animasi Coding','Senin',600000,10,STD,'Pengenalan logika dan visual coding untuk membuat animasi, cerita, dan mini games.'),
E('komik','🖍️','Komik','Senin',630000,10,STD,'Belajar menggambar dan membuat cerita lewat komik: karakter, latar, pewarnaan, naskah. Ditutup dengan pameran dan lomba, siswa mendapat cetakan buku komik.'),
E('bulutangkis','🏸','Bulu Tangkis','Senin',825000,10,STD,'Kelenturan, kekuatan, teknik dasar sampai teknik dan mental bertanding.'),
E('karayu','🔨','Karayu Edu Art','Senin',1050000,12,STD,'Kegiatan berkarya Karayu Edu Art.'),
E('basket','🏀','Basket','Senin',700000,12,L('13.30-15.00','15.00-16.30'),'Kebugaran fisik, kelincahan, fokus, kedisiplinan, kepemimpinan, dan kerja sama tim.'),
E('cinema','🎬','Cinema Inovator','Selasa',550000,10,STD,'Membuat film pendek yang menghibur, mendidik, dan menginspirasi.'),
E('taekwondo','🥋','Taekwondo','Selasa',750000,10,BELA,'Teknik bela diri, fisik dan mental, jalur prestasi Kyorugi dan Poomsae.',
 [STATUS,{id:'seragam',nama:'Seragam',baru:true,opsi:[['Tidak beli',0],['Beli seragam',165000]]}],'Pembelian seragam hanya untuk pendaftar baru.'),
E('btis','🛼','BTIS (Inline Skate)','Selasa',950000,10,L('14.30-15.30','15.30-16.30','Lucky Square','Lucky Square'),'Sepatu roda inline freestyle dari pemula sampai atlet: teknik dasar, fisik, mental, dan bermain bersama.',[],'Lokasi di Lucky Square. Pengantaran dan penjemputan langsung di lokasi.'),
E('sains','🔬','Sains','Selasa',700000,10,L('14.30-15.30','15.30-16.30'),'Science Club: materi sains interaktif dan praktik dengan kit eksperimen.'),
E('karate','👊','Karate','Rabu',400000,20,STD,'Bela diri yang membentuk pribadi adil, sportif, dan bermental tangguh.',
 [STATUS,{id:'daftar',nama:'Biaya pendaftaran',baru:true,opsi:[['Wajib',75000]]},{id:'seragam',nama:'Seragam',baru:true,opsi:[['Tidak beli',0],['Beli seragam',225000]]}],'Biaya pendaftaran dan pembelian seragam hanya untuk pendaftar baru.'),
E('english','🗣️','Fun English','Rabu',825000,10,STD,'Bahasa Inggris lewat permainan, lagu, dan proyek kreatif.'),
E('newton','⚙️','Newton Club','Rabu',1080000,10,STD,'Sains, teknologi, rekayasa, matematika lewat proyek dan percobaan.'),
E('baseball','⚾','Baseball','Rabu',1100000,10,L('14.00-15.00','15.00-16.00'),'Baseball dan softball: koordinasi motorik, kerja sama tim, disiplin, sportivitas.'),
E('panahan','🏹','Panahan','Kamis',750000,10,BELA,'Teknik memanah yang benar, latihan fokus, dan pembentukan postur.'),
E('silat','🤸','Pencak Silat','Kamis',600000,10,BELA,'Mental spiritual, seni budaya, bela diri, olahraga, dan sportivitas.'),
E('tahfidz','📖','Tahfidz','Kamis',625000,10,STD,'Belajar Al-Quran dengan metode tilawati yang efektif untuk anak.'),
E('robo','🤖','My Robo','Kamis',720000,10,STD,'Robotik dari rakitan lego sederhana sampai prototipe, melatih berpikir sistematis.'),
E('futsal','⚽','Futsal','Sabtu',800000,15,L('08.00-10.00','08.00-10.00','Lapangan Yogya Bojongsoang','Lapangan Cherryfield'),'Teknik sepak bola dan kemampuan berperan dalam tim.'),
E('renang','🏊','Berenang','Sabtu',850000,10,[{id:'pa',label:'Putra',gender:'L',jam:'08.00-09.00'},{id:'pi',label:'Putri',gender:'P',jam:'09.00-10.00'}],'Teknik renang yang benar dan ketahanan mental bertanding.'),
E('lms','🎤','Little Muslim Speaker','Sabtu',900000,10,L('09.00-10.00','10.00-11.00'),'Public speaking ala Nabi Muhammad SAW: santun, lugas, dan terang.'),
E('padel','🎾','Padel','Sabtu',950000,10,L('08.00-10.00','08.00-10.00','Lapangan Yogya Bojongsoang','Lapangan Cherryfield'),'Olahraga ganda (2 vs 2) untuk kebugaran, refleks, koordinasi, strategi, dan ketangkasan.')
];
// Pendaftaran dibuka 25 Des 2026, ditutup 5 Jan 2027. Tagihan berlaku maksimal 14 hari dan tidak melewati batas tutup.
const SETTING_AWAL={periode:'Semester 2',pertemuan:{},pertemuanDefault:12,video:{robo:'https://drive.google.com/file/d/1mklFl7FmCQm8Ldfr5OooBLGxJ09Bc3AX/view?usp=sharing',bulutangkis:'https://sekolahbinekas-commits.github.io/ekskul-binekas/video/bulutangkis.mp4',panahan:'https://sekolahbinekas-commits.github.io/ekskul-binekas/video/panahan.mp4',futsal:'https://sekolahbinekas-commits.github.io/ekskul-binekas/video/futsal.mp4',renang:'https://sekolahbinekas-commits.github.io/ekskul-binekas/video/renang.mp4',newton:'https://sekolahbinekas-commits.github.io/ekskul-binekas/video/newton-club.mp4',tahfidz:'https://sekolahbinekas-commits.github.io/ekskul-binekas/video/tahfidz.mp4',sains:'https://drive.google.com/file/d/1z06FNor1EBjZlha72IsM2eR5Ys0V14Mp/view?usp=sharing',karate:'https://drive.google.com/file/d/1AvysDH6Z6VgfSt-WtpVfMwaxajBDOuK0/view?usp=sharing',coding:'https://drive.google.com/file/d/1dboE8NYw75jT5O9E73t81_A03gCxgCyK/view?usp=sharing',taekwondo:'https://drive.google.com/file/d/1t8m-uzpX3Y5LGv8_ltLAmwyR-SObxyVQ/view?usp=sharing',padel:'https://drive.google.com/file/d/1F8xRsB79g7_rffnjrwBOfabzo6n1NBqP/view?usp=sharing'},rekening:{bank:'',nomor:'',nama:''},buka:'2026-12-25',batas:'2027-01-05',hariBayar:14,kelas:['1 Gumujeng','1 Someah','2 Gentur','2 Rancage','3 Calakan','3 Rancingeus','3 Singer','4 Gumanti','4 Jatmika','4 Marahmay','5 Binangkit','5 Macakal','5 Rucita','6 Gumilang','6 Sonagar','6 Parigel']};
const METODE=[
];
const TZ='+07:00';
const awalBuka=st=>st.buka?new Date(st.buka+'T00:00:00'+TZ):null;
const akhirTutup=st=>st.batas?new Date(st.batas+'T23:59:59'+TZ):null;
// 'belum' | 'buka' | 'tutup'
function statusPeriode(st,now=new Date()){const a=awalBuka(st),b=akhirTutup(st);if(a&&now<a)return 'belum';if(b&&now>b)return 'tutup';return 'buka'}
function batasBayar(st,now=new Date()){const b=akhirTutup(st);return b||new Date(now.getTime()+(st.hariBayar||14)*864e5)} // batas bayar = tanggal tutup (23.59 WIB), kapan pun daftarnya
const parseKelas=t=>{const m=String(t||'').trim().match(/^([1-6])\s+(.+)$/);return m?{kelas:m[1],rombel:m[2].trim()}:null};
const normWa=w=>{let d=String(w||'').replace(/\D/g,'');if(d.startsWith('0'))d='62'+d.slice(1);return d};
const normEmail=e=>String(e||'').trim().toLowerCase();
function validasiSiswa(siswa){
 const err=m=>{throw new Error(m)};
 if(!siswa||!String(siswa.nama||'').trim())err('Nama siswa wajib diisi');
 const kelas=Number(siswa.kelas); if(!(kelas>=1&&kelas<=6))err('Pilih kelas 1-6');
 if(!['L','P'].includes(siswa.gender))err('Pilih jenis kelamin');
 if(!String(siswa.rombel||'').trim())err('Nama kelas wajib diisi');
 if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(siswa.email||'').trim()))err('Alamat email tidak valid');
 if(!String(siswa.ortu||'').trim())err('Nama orang tua wajib diisi');
 if(!/^(\+?62|0)8\d{7,12}$/.test(String(siswa.wa||'').replace(/[\s-]/g,'')))err('Nomor WhatsApp tidak valid');
}
const sesiSiswa=(e,siswa)=>e.sesi.find(s=>(!s.kelas||s.kelas.includes(Number(siswa.kelas)))&&(!s.gender||s.gender===siswa.gender));
// Jadwal selalu diambil dari katalog terbaru, supaya tagihan lama ikut berubah saat jadwal direvisi.
const jadwalKini=(siswa,i)=>{const e=i.id===i.ekskul&&KATALOG.find(x=>x.id===i.ekskul),s=e&&siswa&&sesiSiswa(e,siswa);return s?e.hari+' '+s.jam:(i.jadwal||'')};
const bentrokDengan=(e,siswa,ids)=>{const s=sesiSiswa(e,siswa),[a,b]=s.jam.split('-');for(const id of ids){const x=KATALOG.find(k=>k.id===id);if(!x||x.id===e.id||x.hari!==e.hari)continue;const [c,d]=sesiSiswa(x,siswa).jam.split('-');if(a<d&&c<b)return x}return null};
// Dipakai di browser dan di server, supaya harga dan aturan selalu sama.
function hitungPesanan(siswa,pilihan){
 const err=m=>{throw new Error(m)};
 validasiSiswa(siswa); const kelas=Number(siswa.kelas);
 if(!Array.isArray(pilihan)||!pilihan.length)err('Belum ada ekskul dipilih');
 const items=[],jadwal=[],ids=new Set();
 for(const p of pilihan){
  const e=KATALOG.find(x=>x.id===p.id); if(!e||ids.has(p.id))err('Pilihan ekskul tidak valid'); ids.add(p.id);
  const s=e.sesi.find(s=>(!s.kelas||s.kelas.includes(kelas))&&(!s.gender||s.gender===siswa.gender));
  const [a,b]=s.jam.split('-');
  const bentrok=jadwal.find(j=>j.hari===e.hari&&a<j.b&&j.a<b);
  if(bentrok)err('Jadwal bentrok: '+bentrok.nama+' dan '+e.nama+' (hari '+e.hari+')');
  jadwal.push({hari:e.hari,a,b,nama:e.nama});
  items.push({id:e.id,ekskul:e.id,nama:e.nama,harga:e.harga,jadwal:e.hari+' '+s.jam});
  for(const t of e.tambahan){
   if(t.baru&&Number((p.opsi||{}).status||0)!==1)continue; // biaya khusus pendaftar baru
   const i=t.opsi.length===1?0:Number((p.opsi||{})[t.id]||0); const o=t.opsi[i]; if(!o)err('Opsi tidak valid');
   if(o[1])items.push({id:e.id+'-'+t.id,ekskul:e.id,nama:t.nama+' '+e.nama+(t.opsi.length>1?' ('+o[0]+')':''),harga:o[1]});
  }
 }
 return {items,total:items.reduce((n,i)=>n+i.harga,0)};
}
if(typeof module!=='undefined')module.exports={KATALOG,SETTING_AWAL,METODE,hitungPesanan,validasiSiswa,parseKelas,normWa,normEmail,statusPeriode,batasBayar,akhirTutup};
