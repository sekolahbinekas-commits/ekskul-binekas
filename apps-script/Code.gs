/**
 * Backend pendaftaran ekskul SD Binekas (Google Apps Script).
 * Data di Google Sheets, kode verifikasi lewat email (MailApp), pembayaran transfer manual:
 * kode unik + unggah bukti transfer (disimpan di Google Drive) + persetujuan admin + email pemberitahuan.
 * Pengaturan rahasia ada di Project Settings > Script properties (lihat "Panduan Apps Script.md").
 */
const prop_=k=>PropertiesService.getScriptProperties().getProperty(k)||'';
const lock_=fn=>{const l=LockService.getScriptLock();l.waitLock(25000);try{return fn()}finally{l.releaseLock()}};
const hex_=b=>b.map(x=>('0'+(x&255).toString(16)).slice(-2)).join('');
const hmac_=s=>hex_(Utilities.computeHmacSha256Signature(s,prop_('TOKEN_SECRET')));
const same_=(a,b)=>{a=String(a);b=String(b);if(a.length!==b.length)return false;let d=0;for(let i=0;i<a.length;i++)d|=a.charCodeAt(i)^b.charCodeAt(i);return d===0};
// Sel Sheets yang diawali = + - @ dianggap rumus; awali dengan apostrof agar jadi teks biasa.
const aman_=v=>/^[=+\-@]/.test(String(v))?"'"+v:v;
const clip_=s=>String(s==null?'':s).trim().slice(0,80);
const wib_=d=>Utilities.formatDate(d,'Asia/Jakarta','yyyy-MM-dd HH:mm:ss')+' +0700';
function include(n){return HtmlService.createHtmlOutputFromFile(n).getContent()}

function doGet(e){
  const p=(e&&e.parameter)||{};
  let t;
  try{t=HtmlService.createTemplateFromFile(p.page==='admin'?'admin':'index')}catch(err){return json_({ok:true,nama:'Ekskul SD Binekas API'})} // mode GitHub Pages: tanpa file HTML
  const o=String(p.order_id||'');
  t.orderId=/^EKS-[A-Z0-9-]{4,40}$/.test(o)?o:'';
  return t.evaluate().setTitle('Ekskul SD Binekas').addMetaTag('viewport','width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- Pengaturan dan data (Google Sheets)
function setting_(){let s={};try{s=JSON.parse(prop_('SETTING')||'{}')}catch(e){}return Object.assign({},SETTING_AWAL,s)}
const HDR=['id','dibuat','batas bayar','status','metode','total','dibayar','url','email','wa','nama siswa','kelas','nama kelas','rincian','json'];
function ss_(){const id=prop_('SHEET_ID');if(id)return SpreadsheetApp.openById(id);const s=SpreadsheetApp.create('Data Pendaftaran Ekskul Binekas');PropertiesService.getScriptProperties().setProperty('SHEET_ID',s.getId());return s}
function tab_(nama,hdr,teks){const s=ss_();let t=s.getSheetByName(nama);if(!t){t=s.insertSheet(nama);t.appendRow(hdr);t.setFrozenRows(1);(teks||[]).forEach(c=>t.getRange(1,c,2000,1).setNumberFormat('@'))}return t}
const tOrder_=()=>tab_('Pendaftar',HDR,[10]);
function semua_(){const t=tOrder_(),n=t.getLastRow();if(n<2)return [];return t.getRange(2,1,n-1,HDR.length).getValues().map(r=>{const o=JSON.parse(r[14]);o.status=r[3];(o.items||[]).forEach(i=>{const j=jadwalKini(o.siswa,i);if(j)i.jadwal=j});return o})}
function baris_(t,id){const n=t.getLastRow();if(n<2)return 0;const v=t.getRange(2,1,n-1,1).getValues();for(let i=0;i<v.length;i++)if(v[i][0]===id)return i+2;return 0}
function barisOrder_(o){return [o.id,o.dibuat,o.kedaluwarsa,o.status,o.metode,o.total,o.bayar,o.url||'',aman_(o.siswa.email),String(o.siswa.wa),aman_(o.siswa.nama),o.siswa.kelas,aman_(o.siswa.rombel),o.items.map(i=>i.nama).join('; '),JSON.stringify(o)]}
function simpanOrder_(o){const t=tOrder_(),b=baris_(t,o.id);if(b)t.getRange(b,1,1,HDR.length).setValues([barisOrder_(o)]);else t.appendRow(barisOrder_(o))}
function hapusOrder_(id){const t=tOrder_(),b=baris_(t,id);if(!b)throw new Error('Data tidak ditemukan');t.deleteRow(b)}
function upsertProfil_(s){
  const t=tab_('Profil',['email','wa','orang tua','anak (json)'],[2]),e=normEmail(s.email),w=normWa(s.wa),n=t.getLastRow();
  const v=n>1?t.getRange(2,1,n-1,4).getValues():[];let i=v.findIndex(r=>r[0]===e);
  const p=i>=0?{email:e,wa:w,ortu:s.ortu,anak:JSON.parse(v[i][3]||'[]')}:{email:e,wa:w,ortu:s.ortu,anak:[]};
  const a={nama:s.nama,kelas:s.kelas,rombel:s.rombel,gender:s.gender};
  if(!p.anak.some(x=>x.nama.toLowerCase()===a.nama.toLowerCase()&&x.kelas===a.kelas&&x.rombel===a.rombel))p.anak.push(a);
  const row=[aman_(p.email),p.wa,aman_(p.ortu),JSON.stringify(p.anak)];
  if(i>=0)t.getRange(i+2,1,1,4).setValues([row]);else t.appendRow(row);
}
function cariProfilEmail_(e){const t=tab_('Profil',['email','wa','orang tua','anak (json)'],[2]),n=t.getLastRow();if(n<2)return null;const r=t.getRange(2,1,n-1,4).getValues().find(x=>x[0]===e);return r?{email:r[0],wa:String(r[1]),ortu:r[2],anak:JSON.parse(r[3]||'[]')}:null}

// ---------- Verifikasi kode lewat email
const MASA_SESI_=3*36e5; // sesi orang tua 3 jam sejak aktivitas terakhir (halaman memperbarui tiap dipakai)
function tanda_(k,exp){return exp+'.'+hmac_('ok:'+k+':'+exp)}
function tandaSah_(k,t){const p=String(t||'').split('.');return Number(p[0])>Date.now()&&p[1]&&same_(tanda_(k,p[0]),t)}
function otpKirim_(b){
  if(b.kanal!=='email')throw new Error('Verifikasi memakai email');
  const tujuan=normEmail(b.tujuan);
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(tujuan))throw new Error('Alamat email tidak valid');
  const c=CacheService.getScriptCache(),k='otp:'+hmac_('e:'+tujuan).slice(0,32),o=JSON.parse(c.get(k)||'null');
  if(o&&Date.now()-o.kirim<(Number(prop_('OTP_JEDA_DETIK'))||60)*1000)throw new Error('Tunggu 1 menit sebelum meminta kode lagi');
  const g=Number(c.get('otp_jam')||0);if(g>=150)throw new Error('Terlalu banyak permintaan kode. Coba lagi nanti.');
  if(MailApp.getRemainingDailyQuota()<3)throw new Error('Kuota email harian habis. Coba lagi besok.');
  const kode=String(parseInt(Utilities.getUuid().replace(/-/g,'').slice(0,12),16)%1000000).padStart(6,'0');
  const html='<div style="background:#f4f6fa;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;color:#1f2937"><table role="presentation" align="center" width="100%" style="max-width:520px;background:#ffffff;border-radius:14px;overflow:hidden;border:1px solid #e5e7eb"><tr><td style="background:linear-gradient(90deg,#1e3a6e,#15803d);background-color:#1e3a6e;padding:22px 28px;color:#ffffff"><div style="font-size:12px;letter-spacing:1.5px;opacity:.85">SEKOLAH BINEKAS</div><div style="font-size:20px;font-weight:bold;margin-top:4px">Pendaftaran Ekstrakurikuler SD</div></td></tr><tr><td style="padding:28px"><p style="margin:0 0 8px;font-size:15px">Yth. Bapak/Ibu Orang Tua/Wali,</p><p style="margin:0 0 20px;font-size:15px;line-height:1.6">Gunakan kode verifikasi berikut untuk melanjutkan pendaftaran ekstrakurikuler putra/putri Anda.</p><div style="background:#f0fdf4;border:1px dashed #15803d;border-radius:12px;padding:18px;text-align:center"><div style="font-size:12px;color:#4b5563;letter-spacing:1px">KODE VERIFIKASI</div><div style="font-size:36px;font-weight:bold;letter-spacing:10px;color:#14532d;margin-top:6px;font-family:Consolas,Menlo,monospace">'+kode+'</div></div><p style="margin:20px 0 0;font-size:13px;line-height:1.6;color:#4b5563">Kode berlaku <b>10 menit</b>. Demi keamanan, jangan berikan kode ini kepada siapa pun, termasuk pihak yang mengaku dari sekolah.</p><p style="margin:12px 0 0;font-size:13px;line-height:1.6;color:#4b5563">Jika Anda tidak merasa mendaftar, abaikan email ini.</p></td></tr><tr><td style="background:#f9fafb;padding:16px 28px;font-size:12px;color:#6b7280;border-top:1px solid #e5e7eb">Email otomatis dari sistem pendaftaran ekskul SD Binekas. Mohon tidak membalas email ini.<br>© Sekolah Binekas</td></tr></table></div>';
  MailApp.sendEmail({to:tujuan,name:'Ekskul SD Binekas',subject:'Kode verifikasi pendaftaran ekskul SD Binekas: '+kode,body:'Kode verifikasi pendaftaran ekskul SD Binekas: '+kode+'\n\nBerlaku 10 menit. Jangan berikan kode ini kepada siapa pun.',htmlBody:html});
  c.put('otp_jam',String(g+1),3600);
  c.put(k,JSON.stringify({hash:hmac_(k+':'+kode),coba:0,kirim:Date.now()}),600);
  return {ok:true};
}
function otpCek_(b){
  const tujuan=normEmail(b.tujuan),c=CacheService.getScriptCache(),k='otp:'+hmac_('e:'+tujuan).slice(0,32),o=JSON.parse(c.get(k)||'null');
  if(!o)throw new Error('Kode kedaluwarsa. Minta kode baru.');
  o.coba++;if(o.coba>5){c.remove(k);throw new Error('Terlalu banyak percobaan. Minta kode baru.')}
  if(!same_(hmac_(k+':'+String(b.kode||'').trim()),o.hash)){c.put(k,JSON.stringify(o),600);throw new Error('Kode salah')}
  c.remove(k);return {token:tanda_('email:'+tujuan,Date.now()+MASA_SESI_)};
}


// ---------- Pembayaran: transfer manual
const URUT_AKTIF_=['menunggu','verifikasi'];
function kedaluwarsa_(o){return o.status==='menunggu'&&o.kedaluwarsa&&Date.now()>new Date(o.kedaluwarsa).getTime()}
function segarkan_(o){if(kedaluwarsa_(o)){o.status='batal';return true}return false}
function cekPembayaranBerkala(){ // trigger tiap 5 menit: menutup tagihan yang lewat batas bayar
  return lock_(()=>{let n=0;semua_().forEach(o=>{if(segarkan_(o)){n++;simpanOrder_(o)}});return n});
}
const pub_=o=>{const c=JSON.parse(JSON.stringify(o));if(c.bukti)c.bukti={waktu:c.bukti.waktu};return c};
function kodeUnik_(){ // 3 digit yang belum dipakai tagihan lain yang masih aktif, supaya nominal transfer bisa dikenali
  const pakai=new Set(semua_().filter(o=>URUT_AKTIF_.indexOf(o.status)>=0).map(o=>o.kode).filter(Boolean)),pool=[];
  for(let i=101;i<=999;i++)if(!pakai.has(i))pool.push(i);
  const a=pool.length?pool:[101,999];return a[Math.floor(Math.random()*a.length)];
}
const API_BOLEH_=['apiInfo','apiOtpKirim','apiOtpCek','apiOrder','apiBuat','apiBukti','apiBatal','apiPerbarui','apiMasukKirim','apiMasukCek','apiSaya','apiAnak','apiAdminData','apiAdminStatus','apiAdminBukti','apiAdminHapus','apiAdminSetting','apiAdminCek'];
const json_=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function doPost(e){
  let n;try{n=JSON.parse(e.postData.contents)}catch(err){return ContentService.createTextOutput('OK')}
  if(n&&n.fn){ // panggilan dari halaman web di GitHub Pages: {fn, args}
    if(API_BOLEH_.indexOf(n.fn)<0)return json_({ok:false,error:'Fungsi tidak dikenal'});
    try{return json_({ok:true,data:this[n.fn].apply(null,Array.isArray(n.args)?n.args:[])})}
    catch(err){return json_({ok:false,error:String((err&&err.message)||err).replace(/^Error:\s*/,'')})}
  }
  return ContentService.createTextOutput('OK');
}

// ---------- Email pemberitahuan
function kerangka_(judul,isi){
  return '<div style="background:#f4f6fa;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;color:#1f2937"><table role="presentation" align="center" width="100%" style="max-width:540px;background:#ffffff;border-radius:14px;overflow:hidden;border:1px solid #e5e7eb"><tr><td style="background-color:#1e3a6e;padding:22px 28px;color:#ffffff"><div style="font-size:12px;letter-spacing:1.5px;opacity:.85">SEKOLAH BINEKAS</div><div style="font-size:20px;font-weight:bold;margin-top:4px">'+judul+'</div></td></tr><tr><td style="padding:26px 28px;font-size:15px;line-height:1.6">'+isi+'</td></tr><tr><td style="background:#f9fafb;padding:16px 28px;font-size:12px;color:#6b7280;border-top:1px solid #e5e7eb">Email otomatis dari sistem pendaftaran ekskul SD Binekas. Mohon tidak membalas email ini.<br>© Sekolah Binekas</td></tr></table></div>';
}
const esc_=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const rp_=n=>'Rp'+String(Math.round(Number(n))).replace(/\B(?=(\d{3})+(?!\d))/g,'.');
function rincian_(o){
  return '<table role="presentation" width="100%" style="font-size:14px;border-collapse:collapse;margin:14px 0"><tr><td style="padding:6px 0;color:#6b7280">Nomor pendaftaran</td><td style="padding:6px 0;text-align:right"><b>'+esc_(o.id)+'</b></td></tr><tr><td style="padding:6px 0;color:#6b7280">Siswa</td><td style="padding:6px 0;text-align:right">'+esc_(o.siswa.nama)+' · Kelas '+esc_(o.siswa.kelas)+' '+esc_(o.siswa.rombel)+'</td></tr>'
   +o.items.filter(i=>i.id===i.ekskul).map(i=>'<tr><td style="padding:6px 0;color:#6b7280">Ekskul</td><td style="padding:6px 0;text-align:right">'+esc_(i.nama)+(i.jadwal?'<br><span style="color:#6b7280;font-size:12px">'+esc_(i.jadwal)+'</span>':'')+'</td></tr>').join('')
   +'<tr><td style="padding:6px 0;color:#6b7280">Nominal transfer</td><td style="padding:6px 0;text-align:right"><b>'+rp_(o.bayar)+'</b></td></tr></table>';
}
function kirimEmail_(ke,subjek,judul,isi,lampiran){ // tidak pernah membuat proses utama gagal
  try{if(MailApp.getRemainingDailyQuota()<1)return false;MailApp.sendEmail({to:ke,name:'Ekskul SD Binekas',subject:subjek,body:subjek,htmlBody:kerangka_(judul,isi),attachments:lampiran||[]});return true}catch(e){console.error('email',e);return false}
}
function tglId_(d){const B=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];const t=new Date(new Date(d).getTime()+7*36e5);return t.getUTCDate()+' '+B[t.getUTCMonth()]+' '+t.getUTCFullYear()}
function invoicePdf_(o){ // invoice PDF (lunas); gagal -> null, email tetap terkirim tanpa lampiran
  try{
    const st=setting_(),rk=st.rekening||{},tgl=tglId_(o.lunas||new Date());
    const td='padding:8px;border-bottom:1px solid #e5e7eb;vertical-align:top';
    const utama=o.items.filter(i=>i.id===i.ekskul);
    const baris=utama.map(i=>{
      const e=KATALOG.find(x=>x.id===i.id),ss=e?sesiSiswa(e,o.siswa):null,lok=ss&&ss.lokasi?ss.lokasi:'',pt=(st.pertemuan||{})[i.id]||st.pertemuanDefault||12;
      const extra=o.items.filter(x=>x.ekskul===i.id&&x.id!==x.ekskul).map(x=>'<tr><td style="'+td+';padding-left:22px;color:#4b5563">+ '+esc_(x.nama)+'</td><td style="'+td+';text-align:center">-</td><td style="'+td+';text-align:right">'+rp_(x.harga)+'</td></tr>').join('');
      return '<tr><td style="'+td+'"><b>'+esc_(i.nama)+'</b><br><span style="color:#4b5563;font-size:11px">'+esc_(i.jadwal||'')+(lok?'<br>Lokasi: '+esc_(lok):'')+'</span></td><td style="'+td+';text-align:center">'+pt+' pertemuan</td><td style="'+td+';text-align:right">'+rp_(i.harga||0)+'</td></tr>'+extra;
    }).join('');
    const html='<div style="font-family:Arial,Helvetica,sans-serif;color:#1f2937;font-size:13px;padding:8px">'
     +'<table width="100%"><tr><td style="width:60%"><img src="'+LOGO_SD_.uri+'" width="190" height="'+Math.round(190*LOGO_SD_.h/LOGO_SD_.w)+'"></td><td style="text-align:right;vertical-align:top"><div style="font-size:26px;font-weight:bold;color:#1e3a6e">INVOICE</div><div style="margin-top:6px;display:inline-block;border:3px solid #15803d;color:#15803d;font-size:18px;font-weight:bold;padding:3px 14px">LUNAS</div></td></tr></table>'
     +'<div style="margin-top:4px;font-size:11px;color:#6b7280">Pendaftaran Ekstrakurikuler SD Binekas &middot; '+esc_(st.periode||'')+'</div>'
     +'<hr style="border:0;border-top:2px solid #1e3a6e;margin:10px 0 14px">'
     +'<table width="100%" style="font-size:13px"><tr><td style="color:#6b7280;width:150px;padding:3px 0">No. pendaftaran</td><td><b>'+esc_(o.id)+'</b></td></tr><tr><td style="color:#6b7280;padding:3px 0">Tanggal pendaftaran</td><td>'+esc_(tglId_(o.dibuat))+'</td></tr><tr><td style="color:#6b7280;padding:3px 0">Tanggal lunas</td><td>'+esc_(tgl)+'</td></tr><tr><td style="color:#6b7280;padding:3px 0">Nama siswa</td><td>'+esc_(o.siswa.nama)+'</td></tr><tr><td style="color:#6b7280;padding:3px 0">Kelas</td><td>'+esc_(o.siswa.kelas)+' '+esc_(o.siswa.rombel)+'</td></tr><tr><td style="color:#6b7280;padding:3px 0">Orang tua / wali</td><td>'+esc_(o.siswa.ortu)+'</td></tr><tr><td style="color:#6b7280;padding:3px 0">Email</td><td>'+esc_(o.siswa.email)+'</td></tr></table>'
     +'<table width="100%" style="border-collapse:collapse;margin-top:16px"><tr style="background:#eef2f9"><th style="padding:8px;text-align:left">Ekstrakurikuler</th><th style="padding:8px;text-align:center;width:110px">Pertemuan</th><th style="padding:8px;text-align:right;width:110px">Biaya</th></tr>'+baris
     +'<tr><td style="'+td+'" colspan="2">Subtotal</td><td style="'+td+';text-align:right">'+rp_(o.total)+'</td></tr><tr><td style="'+td+'" colspan="2">Kode unik transfer</td><td style="'+td+';text-align:right">'+rp_(o.kode||0)+'</td></tr>'
     +'<tr><td style="padding:9px 8px;font-weight:bold;font-size:15px" colspan="2">Total dibayar</td><td style="padding:9px 8px;text-align:right;font-weight:bold;font-size:15px">'+rp_(o.bayar||o.total)+'</td></tr></table>'
     +'<p style="margin-top:14px;color:#4b5563">Metode pembayaran: transfer bank'+(rk.nomor?' ke '+esc_(rk.bank)+' '+esc_(rk.nomor)+' a.n. '+esc_(rk.nama):'')+'. Status: <b style="color:#15803d">LUNAS</b>.</p>'
     +'<p style="margin-top:6px;color:#4b5563;font-size:11px">Catatan: ekskul diselenggarakan jika jumlah peserta minimal terpenuhi; sekolah akan menginformasikan bila ada perubahan jadwal atau kelas.</p>'
     +'<p style="margin-top:18px;color:#6b7280;font-size:11px">Dokumen ini dibuat otomatis oleh sistem pendaftaran ekskul SD Binekas dan sah tanpa tanda tangan.</p></div>';
    return HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf').setName('Invoice Ekskul '+o.siswa.nama.replace(/[^A-Za-z0-9 ]/g,'').trim()+' '+o.id+'.pdf');
  }catch(e){console.error('invoice',e);return null}
}
function ujiInvoice(){ // dijalankan manual dari editor: membuat invoice contoh dan menyimpannya di folder bukti
  const st=setting_(),o={id:'EKS-CONTOH0000000000',dibuat:new Date().toISOString(),lunas:new Date().toISOString(),siswa:{nama:'Contoh Siswa',kelas:'5',rombel:'Rucita',gender:'L',ortu:'Orang Tua Contoh',email:'contoh@email.com',wa:'081234567890'},items:[],total:0,kode:123,bayar:0};
  const pil=[{id:'btis'},{id:'karate',opsi:{status:1}}];const h=hitungPesanan(o.siswa,pil);o.items=h.items;o.total=h.total;o.bayar=h.total+123;
  const f=invoicePdf_(o);if(!f)throw new Error('Invoice gagal dibuat, lihat Log eksekusi');
  const file=folderBukti_().createFile(f);console.log('Invoice contoh: '+file.getUrl());return file.getUrl();
}
function emailTagihan_(o){ // dikirim saat tagihan dibuat: pengingat agar segera membayar
  const st=setting_(),rk=st.rekening||{},base=prop_('SITE_URL');
  const batas=tglId_(o.kedaluwarsa)+', pukul 23.59 WIB';
  const rek=rk.nomor?'<div style="background:#f4f6fa;border-radius:10px;padding:12px 14px;margin:12px 0;font-size:14px"><div style="color:#6b7280;font-size:12px">Transfer ke</div><div style="font-size:17px;font-weight:bold;letter-spacing:.5px">'+esc_(rk.bank)+' '+esc_(rk.nomor)+'</div><div style="color:#4b5563">a.n. '+esc_(rk.nama)+'</div></div>':'';
  return kirimEmail_(o.siswa.email,'Segera bayar: tagihan ekskul '+o.siswa.nama+' ('+rp_(o.bayar)+')','Tagihan Ekskul Menunggu Pembayaran','<p>Yth. Bapak/Ibu '+esc_(o.siswa.ortu)+',</p><p>Tagihan pendaftaran ekstrakurikuler sudah dibuat. <b>Mohon segera lakukan pembayaran</b> sebelum <b>'+esc_(batas)+'</b> agar pendaftaran tidak dibatalkan.</p>'+rincian_(o)+rek+'<p style="background:#fff3df;border-radius:10px;padding:10px 12px;font-size:13px">Transfer <b>tepat sebesar '+rp_(o.bayar)+'</b> (sudah termasuk kode unik '+rp_(o.kode||0)+') agar pembayaran mudah kami cocokkan. Setelah transfer, unggah bukti transfer di halaman pembayaran.</p>'+(base?'<p><a href="'+esc_(base+'?order_id='+o.id)+'" style="background:#15803d;color:#ffffff;padding:10px 18px;border-radius:10px;text-decoration:none;display:inline-block">Buka halaman pembayaran</a></p>':'')+'<p style="font-size:12px;color:#6b7280">Jika sudah membayar dan mengunggah bukti, abaikan email ini. Invoice akan dikirim setelah pembayaran kami terima.</p>');
}
function emailLunas_(o){
  return kirimEmail_(o.siswa.email,'Pembayaran ekskul diterima: '+o.siswa.nama,'Pembayaran Diterima ✅','<p>Yth. Bapak/Ibu '+esc_(o.siswa.ortu)+',</p><p>Pembayaran ekstrakurikuler telah kami terima dan <b>pendaftaran dinyatakan sah</b>. Terima kasih.</p>'+rincian_(o)+'<p style="font-size:13px;color:#4b5563">Simpan email ini sebagai bukti pendaftaran. Ekskul diselenggarakan jika kuota minimal peserta terpenuhi; kami akan menginformasikan bila ada perubahan.</p><p style="font-size:13px;color:#4b5563">Invoice pembayaran terlampir dalam format PDF.</p>',[invoicePdf_(o)].filter(Boolean));
}
function emailTolak_(o,alasan){
  const base=prop_('SITE_URL');
  return kirimEmail_(o.siswa.email,'Bukti transfer ekskul perlu diperiksa: '+o.siswa.nama,'Bukti Transfer Belum Sesuai','<p>Yth. Bapak/Ibu '+esc_(o.siswa.ortu)+',</p><p>Bukti transfer yang Anda kirim belum dapat kami terima.</p><p style="background:#fff3df;border-radius:10px;padding:10px 12px"><b>Alasan:</b> '+esc_(alasan||'Nominal atau bukti tidak sesuai.')+'</p>'+rincian_(o)+(base?'<p><a href="'+esc_(base+'?order_id='+o.id)+'" style="background:#15803d;color:#ffffff;padding:10px 18px;border-radius:10px;text-decoration:none;display:inline-block">Kirim ulang bukti transfer</a></p>':'<p>Silakan buka halaman pendaftaran dan kirim ulang bukti transfer.</p>'));
}
function emailAdminBukti_(o){
  const ke=prop_('ADMIN_EMAILS').split(',').map(x=>x.trim()).filter(Boolean).join(',');if(!ke)return;
  const base=prop_('SITE_URL');
  kirimEmail_(ke,'Bukti transfer baru: '+o.siswa.nama+' ('+rp_(o.bayar)+')','Bukti Transfer Menunggu Dicek','<p>Ada bukti transfer baru yang perlu diperiksa.</p>'+rincian_(o)+(base?'<p><a href="'+esc_(base+'admin.html')+'" style="background:#15803d;color:#ffffff;padding:10px 18px;border-radius:10px;text-decoration:none;display:inline-block">Buka halaman admin</a></p>':''));
}

// ---------- API untuk halaman orang tua
function apiInfo(){lock_(()=>cekPembayaranBerkala());const s=setting_();return {live:true,waVerif:false,manual:true,setting:s,periode:statusPeriode(s),kuota:kuota_()}}
function kuota_(){const k={};semua_().filter(o=>o.status==='lunas'||URUT_AKTIF_.indexOf(o.status)>=0).forEach(o=>new Set(o.items.map(i=>i.ekskul)).forEach(e=>k[e]=(k[e]||0)+1));return k} // kuota = lunas + belum bayar + menunggu dicek
function apiOtpKirim(b){return otpKirim_(b)}
function apiOtpCek(b){return otpCek_(b)}
function apiOrder(id){
  return lock_(()=>{const o=semua_().find(x=>x.id===String(id));if(!o)throw new Error('Nomor tidak ditemukan');if(segarkan_(o))simpanOrder_(o);return pub_(o)});
}
function apiBuat(b){
  b=b||{};const s=b.siswa||{},siswa={nama:clip_(s.nama),kelas:clip_(s.kelas),rombel:clip_(s.rombel),gender:clip_(s.gender),ortu:clip_(s.ortu),wa:clip_(s.wa),email:clip_(s.email)};
  const st=setting_(),per=statusPeriode(st);
  if(per==='belum')throw new Error('Pendaftaran belum dibuka');if(per==='tutup')throw new Error('Pendaftaran sudah ditutup');
  const t=b.token||{};if(!tandaSah_('email:'+normEmail(siswa.email),t.email))throw new Error('Verifikasi email belum selesai atau sudah kedaluwarsa');
  const h=hitungPesanan(siswa,b.pilihan);
  const hasil=lock_(()=>{
    const now=new Date(),kode=kodeUnik_();
    const o={id:'EKS-'+Utilities.getUuid().replace(/-/g,'').slice(0,16).toUpperCase(),dibuat:now.toISOString(),kedaluwarsa:batasBayar(st,now).toISOString(),siswa:siswa,metode:'transfer',status:'menunggu',items:h.items,total:h.total,kode:kode,bayar:h.total+kode};
    simpanOrder_(o);upsertProfil_(siswa);return o;
  });
  try{emailTagihan_(hasil)}catch(e){console.error('emailTagihan',e)}
  return pub_(hasil);
}

function folderBukti_(){ // folder "Bukti Transfer Ekskul Binekas" di dalam folder "multimedia" (jika ada), kalau tidak ada di My Drive
  const P=PropertiesService.getScriptProperties();let f=null,id=P.getProperty('BUKTI_FOLDER_ID');
  if(id){try{f=DriveApp.getFolderById(id)}catch(e){f=null}}
  if(f)return f;
  let induk=null;['multimedia','Multimedia','MULTIMEDIA','Multi Media'].some(n=>{const it=DriveApp.getFoldersByName(n);if(it.hasNext()){induk=it.next();return true}return false});
  f=induk?induk.createFolder('Bukti Transfer Ekskul Binekas'):DriveApp.createFolder('Bukti Transfer Ekskul Binekas');
  P.setProperty('BUKTI_FOLDER_ID',f.getId());return f;
}
function simpanBukti_(o,gambar){
  const m=/^data:(image\/(?:jpeg|png));base64,([A-Za-z0-9+\/=]+)$/.exec(String(gambar||''));
  if(!m)throw new Error('Unggah foto bukti transfer (JPG atau PNG)');
  if(m[2].length>3.5e6)throw new Error('Foto terlalu besar. Coba foto ulang atau potong gambarnya.');
  const bytes=Utilities.base64Decode(m[2]);
  if(bytes.length<500)throw new Error('File bukan foto yang valid');
  const f=folderBukti_();
  const file=f.createFile(Utilities.newBlob(bytes,m[1],o.id+'-'+Date.now()+(m[1]==='image/png'?'.png':'.jpg')));
  if(o.bukti&&o.bukti.fileId){try{DriveApp.getFileById(o.bukti.fileId).setTrashed(true)}catch(e){}}
  o.bukti={fileId:file.getId(),waktu:new Date().toISOString()};
}
function apiBukti(b){
  b=b||{};
  const o=lock_(()=>{
    const o=semua_().find(x=>x.id===String(b.id));if(!o)throw new Error('Nomor pendaftaran tidak ditemukan');
    if(segarkan_(o)){simpanOrder_(o)}
    if(o.status==='lunas')throw new Error('Pembayaran ini sudah diterima');
    if(o.status==='batal')throw new Error('Tagihan sudah kedaluwarsa. Silakan daftar ulang.');
    simpanBukti_(o,b.gambar);o.status='verifikasi';delete o.tolak;simpanOrder_(o);return o;
  });
  emailAdminBukti_(o);
  return pub_(o);
}
function apiBatal(sesi,id){ // orang tua membatalkan tagihannya sendiri (belum lunas)
  const p=String(sesi||'').split('|');if(p[0]!=='email'||!tandaSah_('email:'+p[1],p[2]))throw new Error('Masuk dulu lewat "Sudah pernah daftar?" supaya kami tahu ini Anda');
  const e=normEmail(p[1]);
  return pub_(lock_(()=>{
    const o=semua_().find(x=>x.id===String(id));if(!o||normEmail(o.siswa.email)!==e)throw new Error('Tagihan tidak ditemukan');
    if(o.status==='lunas')throw new Error('Pembayaran sudah diterima, hubungi admin sekolah jika perlu pembatalan');
    if(o.status==='batal')return o;
    o.status='batal';o.dibatalkan='orangtua';simpanOrder_(o);return o;
  }));
}
function apiPerbarui(sesi){ // perpanjang sesi selama orang tua masih membuka halaman
  const p=String(sesi||'').split('|');if(p[0]!=='email'||!tandaSah_('email:'+p[1],p[2]))throw new Error('Sesi berakhir, masuk lagi');
  return {token:tanda_('email:'+p[1],Date.now()+MASA_SESI_)};
}
function apiMasukKirim(b){
  const t=String((b||{}).tujuan||'').trim();if(t.indexOf('@')<0)throw new Error('Masukkan alamat email yang dipakai saat mendaftar');
  const e=normEmail(t);if(cariProfilEmail_(e))otpKirim_({kanal:'email',tujuan:e});
  return {ok:true}; // jawaban selalu sama, supaya tidak bisa dipakai menebak siapa yang terdaftar
}
function apiMasukCek(b){
  const e=normEmail((b||{}).tujuan);if(!cariProfilEmail_(e))throw new Error('Kode salah');
  const r=otpCek_({tujuan:e,kode:b.kode});return {kanal:'email',tujuan:e,token:r.token};
}
function apiAnak(sesi,aksi,idx,data){ // orang tua mengubah / menghapus data anak di akunnya (tagihan lama tidak berubah)
  const p=String(sesi||'').split('|');if(p[0]!=='email'||!tandaSah_('email:'+p[1],p[2]))throw new Error('Sesi berakhir, masuk lagi');
  return lock_(()=>{
    const e=normEmail(p[1]),t=tab_('Profil',['email','wa','orang tua','anak (json)'],[2]),n=t.getLastRow();
    const v=n>1?t.getRange(2,1,n-1,4).getValues():[],i=v.findIndex(r=>r[0]===e);if(i<0)throw new Error('Sesi berakhir, masuk lagi');
    const anak=JSON.parse(v[i][3]||'[]'),k=Number(idx);if(!(k>=0&&k<anak.length))throw new Error('Data anak tidak ditemukan');
    if(aksi==='hapus')anak.splice(k,1);
    else if(aksi==='ubah'){
      data=data||{};const a={nama:clip_(data.nama),kelas:String(data.kelas||''),rombel:clip_(data.rombel),gender:data.gender};
      validasiSiswa({nama:a.nama,kelas:a.kelas,rombel:a.rombel,gender:a.gender,email:e,ortu:String(v[i][2]||'x'),wa:String(v[i][1])||'081234567890'});
      if(anak.some((x,j)=>j!==k&&x.nama.toLowerCase()===a.nama.toLowerCase()&&String(x.kelas)===a.kelas&&x.rombel===a.rombel))throw new Error('Data anak yang sama sudah ada');
      anak[k]=a;
    }else throw new Error('Aksi tidak dikenal');
    t.getRange(i+2,4,1,1).setValues([[JSON.stringify(anak)]]);
    return {anak:anak};
  });
}
function apiSaya(sesi){
  const p=String(sesi||'').split('|');if(p[0]!=='email'||!tandaSah_('email:'+p[1],p[2]))throw new Error('Sesi berakhir, masuk lagi');
  const pr=cariProfilEmail_(p[1]);if(!pr)throw new Error('Sesi berakhir, masuk lagi');
  const orders=lock_(()=>semua_().filter(o=>normEmail(o.siswa.email)===pr.email).map(o=>{if(segarkan_(o))simpanOrder_(o);return pub_(o)}));
  return {profil:{ortu:pr.ortu,email:pr.email,wa:pr.wa,anak:pr.anak},orders:orders};
}

// ---------- API admin (selalu diperiksa kata sandi)
function admin_(pin){ // pin = "email\nkata sandi". Email boleh lebih dari satu di ADMIN_EMAILS (pisahkan koma).
  const c=CacheService.getScriptCache(),g=Number(c.get('adm_gagal')||0);
  if(g>=8)throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit lagi.');
  const t=String(pin||''),i=t.indexOf('\n'),em=(i<0?'':t.slice(0,i)).trim().toLowerCase(),pw=i<0?t:t.slice(i+1);
  const boleh=prop_('ADMIN_EMAILS').toLowerCase().split(',').map(x=>x.trim()).filter(Boolean);
  const ok=prop_('ADMIN_PASSWORD').length>=8&&boleh.indexOf(em)>=0&&same_(pw,prop_('ADMIN_PASSWORD'));
  if(!ok){c.put('adm_gagal',String(g+1),600);Utilities.sleep(1000);throw new Error('Email atau kata sandi salah')}
}
function apiAdminData(pin){admin_(pin);return lock_(()=>{cekPembayaranBerkala();return {orders:semua_().map(pub_),kuota:kuota_(),setting:setting_()}})}
function apiAdminStatus(pin,b){ // status: lunas (terima), menunggu (tolak bukti, isi alasan), batal
  admin_(pin);b=b||{};
  const r=lock_(()=>{
    const o=semua_().find(x=>x.id===b.id);if(!o||['lunas','batal','menunggu'].indexOf(b.status)<0)throw new Error('Data tidak valid');
    const lama=o.status;o.status=b.status;if(b.status==='batal')o.dibatalkan='admin';else delete o.dibatalkan;if(b.status==='lunas'&&lama!=='lunas')o.lunas=new Date().toISOString();
    if(b.status==='menunggu'){o.tolak=clip_(b.alasan)||'Nominal atau bukti tidak sesuai.';o.kedaluwarsa=batasBayar(setting_(),new Date()).toISOString()}else delete o.tolak;
    simpanOrder_(o);return {o:o,lama:lama};
  });
  let email=null;
  if(b.status==='lunas'&&r.lama!=='lunas')email=emailLunas_(r.o);
  if(b.status==='menunggu'&&r.lama==='verifikasi')email=emailTolak_(r.o,r.o.tolak);
  return {order:pub_(r.o),email:email};
}
function apiAdminBukti(pin,b){
  admin_(pin);const o=semua_().find(x=>x.id===(b||{}).id);if(!o||!o.bukti||!o.bukti.fileId)throw new Error('Belum ada bukti transfer');
  const f=DriveApp.getFileById(o.bukti.fileId),bl=f.getBlob();
  return {gambar:'data:'+bl.getContentType()+';base64,'+Utilities.base64Encode(bl.getBytes()),waktu:o.bukti.waktu};
}
function apiAdminHapus(pin,b){admin_(pin);return lock_(()=>{hapusOrder_(b.id);return {ok:true}})}
function apiAdminCek(pin){admin_(pin);return {diperiksa:cekPembayaranBerkala()}}
function apiAdminSetting(pin,b){
  admin_(pin);const pt={},d=/^\d{4}-\d\d-\d\d$/;b=b||{};
  KATALOG.forEach(e=>{const n=Math.floor(Number((b.pertemuan||{})[e.id]));if(n>0&&n<=60)pt[e.id]=n});
  const vd={};KATALOG.forEach(e=>{const u=String((b.video||{})[e.id]||'').trim();if(/^https?:\/\/\S{3,400}$/.test(u))vd[e.id]=u});
  const bk=b.rekening||{};
  const s={periode:clip_(b.periode),buka:d.test(b.buka)?b.buka:'',batas:d.test(b.batas)?b.batas:'',hariBayar:Math.min(30,Math.max(1,Math.floor(Number(b.hariBayar))||14)),
    kelas:Array.from(new Set((Array.isArray(b.kelas)?b.kelas:[]).map(clip_).filter(x=>parseKelas(x)))).slice(0,100),pertemuan:pt,video:vd,
    rekening:{bank:clip_(bk.bank),nomor:String(bk.nomor||'').replace(/[^0-9A-Za-z\- ]/g,'').slice(0,40),nama:clip_(bk.nama)}};
  PropertiesService.getScriptProperties().setProperty('SETTING',JSON.stringify(s));return setting_();
}

// ---------- Jalankan SEKALI dari editor Apps Script (menu Run > setup)
function setup(){
  const P=PropertiesService.getScriptProperties();
  if(!P.getProperty('TOKEN_SECRET'))P.setProperty('TOKEN_SECRET',Utilities.getUuid()+Utilities.getUuid());
  ss_();tOrder_();tab_('Profil',['email','wa','orang tua','anak (json)'],[2]);
  const f=folderBukti_();
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='cekPembayaranBerkala').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('cekPembayaranBerkala').timeBased().everyMinutes(5).create();
  const kurang=['ADMIN_PASSWORD','ADMIN_EMAILS'].filter(k=>!P.getProperty(k));
  Logger.log('Spreadsheet data: https://docs.google.com/spreadsheets/d/'+P.getProperty('SHEET_ID'));
  Logger.log('Folder bukti transfer: '+f.getUrl());
  Logger.log(kurang.length?'BELUM DIISI di Script properties: '+kurang.join(', '):'Konfigurasi lengkap. Lanjut Deploy > New deployment > Web app. Rekening tujuan diisi di halaman admin > Pengaturan.');
}
