/**
 * Backend pendaftaran ekskul SD Binekas (Google Apps Script).
 * Data di Google Sheets, kode verifikasi lewat email (MailApp), pembayaran QRIS dan Virtual Account lewat Midtrans.
 * Pengaturan rahasia ada di Project Settings > Script properties (lihat "Panduan Apps Script.md").
 */
const SNAP_PROD='https://app.midtrans.com/snap/v1/transactions',SNAP_SBX='https://app.sandbox.midtrans.com/snap/v1/transactions';
const API_PROD='https://api.midtrans.com',API_SBX='https://api.sandbox.midtrans.com';
const prop_=k=>PropertiesService.getScriptProperties().getProperty(k)||'';
const PROD_=()=>prop_('MIDTRANS_PRODUCTION')==='true';
const TEST_=()=>Math.floor(Number(prop_('TEST_AMOUNT')||0))||0; // jika diisi, tagihan hanya sebesar ini (uji uang sungguhan)
const authMid_=()=>'Basic '+Utilities.base64Encode(prop_('MIDTRANS_SERVER_KEY')+':');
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
function semua_(){const t=tOrder_(),n=t.getLastRow();if(n<2)return [];return t.getRange(2,1,n-1,HDR.length).getValues().map(r=>{const o=JSON.parse(r[14]);o.status=r[3];return o})}
function baris_(t,id){const n=t.getLastRow();if(n<2)return 0;const v=t.getRange(2,1,n-1,1).getValues();for(let i=0;i<v.length;i++)if(v[i][0]===id)return i+2;return 0}
function barisOrder_(o){return [o.id,o.dibuat,o.kedaluwarsa,o.status,o.metode,o.total,o.bayar,o.url||'',aman_(o.siswa.email),String(o.siswa.wa),aman_(o.siswa.nama),o.siswa.kelas,aman_(o.siswa.rombel),o.items.map(i=>i.nama).join('; '),JSON.stringify(o)]}
function simpanOrder_(o){const t=tOrder_(),b=baris_(t,o.id);if(b)t.getRange(b,1,1,HDR.length).setValues([barisOrder_(o)]);else t.appendRow(barisOrder_(o))}
function hapusOrder_(id){const t=tOrder_(),b=baris_(t,id);if(!b)throw new Error('Data tidak ditemukan');t.deleteRow(b)}
function upsertProfil_(s){
  const t=tab_('Profil',['email','wa','orang tua','anak (json)'],[2]),e=normEmail(s.email),w=normWa(s.wa),n=t.getLastRow();
  const v=n>1?t.getRange(2,1,n-1,4).getValues():[];let i=v.findIndex(r=>r[0]===e||normWa(r[1])===w);
  const p=i>=0?{email:e,wa:w,ortu:s.ortu,anak:JSON.parse(v[i][3]||'[]')}:{email:e,wa:w,ortu:s.ortu,anak:[]};
  const a={nama:s.nama,kelas:s.kelas,rombel:s.rombel,gender:s.gender};
  if(!p.anak.some(x=>x.nama.toLowerCase()===a.nama.toLowerCase()&&x.kelas===a.kelas&&x.rombel===a.rombel))p.anak.push(a);
  const row=[aman_(p.email),p.wa,aman_(p.ortu),JSON.stringify(p.anak)];
  if(i>=0)t.getRange(i+2,1,1,4).setValues([row]);else t.appendRow(row);
}
function cariProfilEmail_(e){const t=tab_('Profil',['email','wa','orang tua','anak (json)'],[2]),n=t.getLastRow();if(n<2)return null;const r=t.getRange(2,1,n-1,4).getValues().find(x=>x[0]===e);return r?{email:r[0],wa:String(r[1]),ortu:r[2],anak:JSON.parse(r[3]||'[]')}:null}

// ---------- Verifikasi kode lewat email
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
  c.remove(k);return {token:tanda_('email:'+tujuan,Date.now()+36e5)};
}

// ---------- Pembayaran (Midtrans)
function apply_(o,n){
  if(Number(n.gross_amount)!==o.bayar)return false;
  const t=n.transaction_status;
  if(t==='settlement'||(t==='capture'&&n.fraud_status==='accept'))o.status='lunas';
  else if(['deny','cancel','expire','failure'].indexOf(t)>=0&&o.status!=='lunas')o.status='batal';
  else return false;
  return true;
}
function cekStatus_(o){ // tanya langsung ke Midtrans; dipakai karena Apps Script tidak bisa menjawab webhook dengan 200
  const r=UrlFetchApp.fetch((PROD_()?API_PROD:API_SBX)+'/v2/'+o.id+'/status',{headers:{Authorization:authMid_(),Accept:'application/json'},muteHttpExceptions:true});
  if(r.getResponseCode()!==200)return false;
  let j;try{j=JSON.parse(r.getContentText())}catch(e){return false}
  return j.order_id===o.id&&apply_(o,j);
}
function kedaluwarsa_(o){return o.status==='menunggu'&&o.kedaluwarsa&&Date.now()>new Date(o.kedaluwarsa).getTime()}
function segarkan_(o,cek){let b=false;if(o.status==='menunggu'){if(cek)b=cekStatus_(o);if(o.status==='menunggu'&&kedaluwarsa_(o)){o.status='batal';b=true}}return b}
function cekPembayaranBerkala(){ // dipasang sebagai trigger tiap 5 menit
  return lock_(()=>{let n=0;semua_().filter(o=>o.status==='menunggu').forEach(o=>{n++;if(segarkan_(o,true))simpanOrder_(o)});return n});
}
const API_BOLEH_=['apiInfo','apiOtpKirim','apiOtpCek','apiOrder','apiBuat','apiMasukKirim','apiMasukCek','apiSaya','apiAdminData','apiAdminStatus','apiAdminHapus','apiAdminSetting','apiAdminCek'];
const json_=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function doPost(e){
  let n;try{n=JSON.parse(e.postData.contents)}catch(err){return ContentService.createTextOutput('OK')}
  if(n&&n.fn){ // panggilan dari halaman web di GitHub Pages: {fn, args}
    if(API_BOLEH_.indexOf(n.fn)<0)return json_({ok:false,error:'Fungsi tidak dikenal'});
    try{return json_({ok:true,data:this[n.fn].apply(null,Array.isArray(n.args)?n.args:[])})}
    catch(err){return json_({ok:false,error:String((err&&err.message)||err).replace(/^Error:\s*/,'')})}
  }
  return webhook_(n);
}
function webhook_(n){ // webhook Midtrans (cadangan; jalur utama adalah pengecekan berkala di atas)
  try{
    const sig=hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_512,''+n.order_id+n.status_code+n.gross_amount+prop_('MIDTRANS_SERVER_KEY'),Utilities.Charset.UTF_8));
    if(!same_(sig,n.signature_key||''))return ContentService.createTextOutput('forbidden');
    lock_(()=>{const o=semua_().find(x=>x.id===n.order_id);if(o&&apply_(o,n))simpanOrder_(o)});
  }catch(err){}
  return ContentService.createTextOutput('OK');
}

// ---------- API untuk halaman orang tua (dipanggil lewat google.script.run)
function apiInfo(){lock_(()=>cekPembayaranKilat_());const s=setting_();return {live:true,waVerif:false,test:TEST_(),setting:s,periode:statusPeriode(s),kuota:kuota_()}}
function cekPembayaranKilat_(){let b=false;semua_().filter(kedaluwarsa_).forEach(o=>{o.status='batal';simpanOrder_(o)})}
function kuota_(){const k={};semua_().filter(o=>o.status==='lunas'||o.status==='menunggu').forEach(o=>new Set(o.items.map(i=>i.ekskul)).forEach(e=>k[e]=(k[e]||0)+1));return k} // kuota = lunas + menunggu bayar
function apiOtpKirim(b){return otpKirim_(b)}
function apiOtpCek(b){return otpCek_(b)}
function apiOrder(id){
  return lock_(()=>{const o=semua_().find(x=>x.id===String(id));if(!o)throw new Error('Nomor tidak ditemukan');if(segarkan_(o,true))simpanOrder_(o);return o});
}
function apiBuat(b){
  b=b||{};const s=b.siswa||{},siswa={nama:clip_(s.nama),kelas:clip_(s.kelas),rombel:clip_(s.rombel),gender:clip_(s.gender),ortu:clip_(s.ortu),wa:clip_(s.wa),email:clip_(s.email)};
  const st=setting_(),per=statusPeriode(st);
  if(per==='belum')throw new Error('Pendaftaran belum dibuka');if(per==='tutup')throw new Error('Pendaftaran sudah ditutup');
  const m=METODE.find(x=>x.id===b.metode);if(!m)throw new Error('Metode pembayaran tidak valid');
  const t=b.token||{};if(!tandaSah_('email:'+normEmail(siswa.email),t.email))throw new Error('Verifikasi email belum selesai atau sudah kedaluwarsa');
  const h=hitungPesanan(siswa,b.pilihan);
  const now=new Date(),exp=batasBayar(st,now),menit=Math.max(1,Math.floor((exp-now)/6e4)),uji=TEST_();
  const o={id:'EKS-'+Utilities.getUuid().replace(/-/g,'').slice(0,16).toUpperCase(),dibuat:now.toISOString(),kedaluwarsa:exp.toISOString(),siswa:siswa,metode:m.id,status:'menunggu',items:h.items,total:h.total,bayar:uji||h.total};
  const items=uji?[{id:'uji',price:uji,quantity:1,name:'Uji coba pendaftaran ekskul'}]:o.items.map(i=>({id:i.id,price:i.harga,quantity:1,name:i.nama.slice(0,50)}));
  const base=prop_('SITE_URL')||ScriptApp.getService().getUrl(); // SITE_URL: alamat halaman di GitHub Pages
  const r=UrlFetchApp.fetch(PROD_()?SNAP_PROD:SNAP_SBX,{method:'post',contentType:'application/json',headers:{Authorization:authMid_(),Accept:'application/json'},muteHttpExceptions:true,
    payload:JSON.stringify({transaction_details:{order_id:o.id,gross_amount:o.bayar},item_details:items,customer_details:{first_name:siswa.ortu,email:siswa.email,phone:siswa.wa},enabled_payments:m.midtrans,expiry:{start_time:wib_(now),unit:'minutes',duration:menit},callbacks:{finish:base+'?order_id='+o.id}})});
  let j={};try{j=JSON.parse(r.getContentText())}catch(e){}
  if(r.getResponseCode()>=300||!j.redirect_url){console.error('Midtrans',r.getResponseCode(),r.getContentText());throw new Error('Gagal membuat pembayaran. Coba lagi sebentar lagi.')}
  o.url=j.redirect_url;
  lock_(()=>{simpanOrder_(o);upsertProfil_(siswa)});
  return o;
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
function apiSaya(sesi){
  const p=String(sesi||'').split('|');if(p[0]!=='email'||!tandaSah_('email:'+p[1],p[2]))throw new Error('Sesi berakhir, masuk lagi');
  const pr=cariProfilEmail_(p[1]);if(!pr)throw new Error('Sesi berakhir, masuk lagi');
  const orders=lock_(()=>semua_().filter(o=>normEmail(o.siswa.email)===pr.email||normWa(o.siswa.wa)===normWa(pr.wa)).map(o=>{if(segarkan_(o,true))simpanOrder_(o);return o}));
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
function apiAdminData(pin){admin_(pin);return lock_(()=>{cekPembayaranKilat_();return {orders:semua_(),kuota:kuota_(),setting:setting_(),test:TEST_()}})}
function apiAdminStatus(pin,b){admin_(pin);return lock_(()=>{const o=semua_().find(x=>x.id===b.id);if(!o||['lunas','batal'].indexOf(b.status)<0)throw new Error('Data tidak valid');o.status=b.status;simpanOrder_(o);return o})}
function apiAdminHapus(pin,b){admin_(pin);return lock_(()=>{hapusOrder_(b.id);return {ok:true}})}
function apiAdminCek(pin){admin_(pin);return {diperiksa:cekPembayaranBerkala()}}
function apiAdminSetting(pin,b){
  admin_(pin);const pt={},d=/^\d{4}-\d\d-\d\d$/;
  KATALOG.forEach(e=>{const n=Math.floor(Number((b.pertemuan||{})[e.id]));if(n>0&&n<=60)pt[e.id]=n});
  const s={periode:clip_(b.periode),buka:d.test(b.buka)?b.buka:'',batas:d.test(b.batas)?b.batas:'',hariBayar:Math.min(30,Math.max(1,Math.floor(Number(b.hariBayar))||14)),
    kelas:Array.from(new Set((Array.isArray(b.kelas)?b.kelas:[]).map(clip_).filter(x=>parseKelas(x)))).slice(0,100),pertemuanDefault:0,pertemuan:pt};
  PropertiesService.getScriptProperties().setProperty('SETTING',JSON.stringify(s));return s;
}

// ---------- Jalankan SEKALI dari editor Apps Script (menu Run > setup)
function setup(){
  const P=PropertiesService.getScriptProperties();
  if(!P.getProperty('TOKEN_SECRET'))P.setProperty('TOKEN_SECRET',Utilities.getUuid()+Utilities.getUuid());
  ss_();tOrder_();tab_('Profil',['email','wa','orang tua','anak (json)'],[2]);
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='cekPembayaranBerkala').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('cekPembayaranBerkala').timeBased().everyMinutes(5).create();
  const kurang=['MIDTRANS_SERVER_KEY','ADMIN_PASSWORD'].filter(k=>!P.getProperty(k));
  Logger.log('Spreadsheet data: https://docs.google.com/spreadsheets/d/'+P.getProperty('SHEET_ID'));
  Logger.log(kurang.length?'BELUM DIISI di Script properties: '+kurang.join(', '):'Konfigurasi lengkap. Lanjut Deploy > New deployment > Web app.');
}
