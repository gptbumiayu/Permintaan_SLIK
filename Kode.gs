// Aplikasi Permintaan SLIK - Tahap 1
const PROPS = PropertiesService.getScriptProperties();
const TAB = {
  Users:['username','nama','hash','salt','peran','kantor','status'],
  Permintaan:['id','ref','kantor','nama','jenis','identitas','alamat','tujuan','status','penginput','pengotorisasi','waktu','idFile','alasan'],
  FileKirim:['id','nama','tanggal','urut','jumlah','pembuat','isi'],
  LogAktivitas:['waktu','pengguna','aksi','objek']
};

let BUKU = null;
function buku_(){
  if(BUKU) return BUKU;
  const id = PROPS.getProperty('SHEET_ID');
  if(id) return BUKU = SpreadsheetApp.openById(id);
  BUKU = SpreadsheetApp.getActive() || SpreadsheetApp.create('Database Permintaan SLIK');
  PROPS.setProperty('SHEET_ID', BUKU.getId());
  return BUKU;
}

function setup(){
  const ss = buku_();
  console.log('Database: ' + ss.getUrl());
  Object.keys(TAB).forEach(n=>{
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.getRange(1,1,s.getMaxRows(),TAB[n].length).setNumberFormat('@');
    s.getRange(1,1,1,TAB[n].length).setValues([TAB[n]]);
  });
  if(!PROPS.getProperty('SECRET')) PROPS.setProperty('SECRET',Utilities.getUuid()+Utilities.getUuid());
  // Akun awal: sandi acak, hanya tampil sekali di Log
  [['cabang01','User Petarukan','USER_CABANG','03'],['spv01','SPV Petarukan','SPV_CABANG','03'],
   ['pusat','User Pusat','USER_PUSAT','01'],['spvpusat','SPV Pusat','SPV_PUSAT','01']].forEach(a=>tambahUser_(...a));
}
function tambahUser_(u,nama,peran,kantor){
  if(baca_('Users').some(x=>x.username===u)) return;
  const sandi = Utilities.getUuid().slice(0,10), salt = Utilities.getUuid();
  tulis_('Users',[{username:u,nama:nama,hash:hash_(sandi,salt),salt:salt,peran:peran,kantor:kantor,status:'Aktif'}]);
  console.log(u+' / '+sandi);
}
function hash_(s,salt){
  let h = salt+s;
  for(let i=0;i<300;i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,h+salt));
  return h;
}
function sheet_(n){ return buku_().getSheetByName(n); }
function baca_(n){
  const v = sheet_(n).getDataRange().getDisplayValues(), h = v.shift();
  return v.map((r,i)=>h.reduce((o,k,j)=>(o[k]=r[j],o),{_baris:i+2}));
}
function tulis_(n,list,baris){
  const s = sheet_(n), v = list.map(o=>TAB[n].map(k=>String(o[k]==null?'':o[k])));
  const r = s.getRange(baris||s.getLastRow()+1,1,v.length,TAB[n].length);
  r.setNumberFormat('@').setValues(v);
}
function tanda_(s){ return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s,PROPS.getProperty('SECRET'))); }
function userDari_(token){
  const [b,sig] = String(token||'').split('.');
  if(!b || tanda_(b)!==sig) throw Error('SESI');
  const p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString());
  const u = baca_('Users').find(x=>x.username===p.u && x.status==='Aktif');
  if(!u || p.exp<Date.now()) throw Error('SESI');
  return u;
}
function wajib_(u,...peran){ if(!peran.includes(u.peran)) throw Error('Anda tidak berhak melakukan ini.'); }
function daftar_(u){
  return baca_('Permintaan').filter(p=>!/CABANG/.test(u.peran) || p.kantor===u.kantor)
    .map(p=>{ delete p._baris; return p; }).reverse();
}
function log_(u,aksi,objek){ tulis_('LogAktivitas',[{waktu:new Date().toISOString(),pengguna:u,aksi:aksi,objek:objek}]); }

const AKSI = {
  daftar:(u)=>({}),
  simpan(u,d){
    wajib_(u,'USER_CABANG');
    const bersih = s=>String(s||'').trim().replace(/^[=+\-@]+/,'').slice(0,250);
    const nama = bersih(d.nama), alamat = bersih(d.alamat), id = String(d.identitas||'').trim().toUpperCase();
    if(!nama||!alamat) throw Error('Nama dan alamat wajib diisi.');
    if(!['I','C'].includes(d.jenis)) throw Error('Jenis debitur tidak valid.');
    const ok = d.jenis==='I' ? /^(\d{16}|(?=.*[A-Z])[A-Z0-9]{6,12})$/ : /^\d{15,16}$/;
    if(!ok.test(id)) throw Error('Nomor identitas tidak sesuai jenis debitur.');
    if(!/^0[1-8]$/.test(d.tujuan)) throw Error('Tujuan tidak valid.');
    const lama = d.id && baca_('Permintaan').find(p=>p.id===d.id && p.kantor===u.kantor);
    if(d.id && (!lama || !['Draft','Dikembalikan','Menunggu Otorisasi'].includes(lama.status))) throw Error('Data tidak dapat diubah.');
    tulis_('Permintaan',[{id:d.id||Utilities.getUuid(),kantor:u.kantor,nama:nama,jenis:d.jenis,identitas:id,alamat:alamat,
      tujuan:d.tujuan,status:'Menunggu Otorisasi',penginput:u.username,waktu:new Date().toISOString()}], lama&&lama._baris);
    log_(u.username,'simpan',nama);
  },
  otorisasi(u,d){
    wajib_(u,'SPV_CABANG');
    const p = baca_('Permintaan').find(x=>x.id===d.id && x.kantor===u.kantor);
    if(!p || p.status!=='Menunggu Otorisasi') throw Error('Status sudah berubah.');
    if(p.penginput===u.username) throw Error('Tidak boleh mengotorisasi data sendiri.');
    if(d.setuju){
      const tgl = Utilities.formatDate(new Date(),'Asia/Jakarta','yyyyMMdd'), k = 'SEQ_'+tgl.slice(0,6);
      const n = Number(PROPS.getProperty(k)||0)+1;
      if(n>999) throw Error('Nomor referensi bulan ini habis.');
      PROPS.setProperty(k,String(n));
      p.ref = 'REF'+tgl+('00'+n).slice(-3); p.status='Diotorisasi';
    } else {
      if(!String(d.alasan||'').trim()) throw Error('Alasan wajib diisi.');
      p.status='Dikembalikan'; p.alasan=String(d.alasan).replace(/^[=+\-@]+/,'');
    }
    p.pengotorisasi=u.username;
    tulis_('Permintaan',[p],p._baris); log_(u.username,p.status,p.id);
  },
  buatFile(u){
    wajib_(u,'SPV_PUSAT');
    const siap = baca_('Permintaan').filter(p=>p.status==='Diotorisasi').sort((a,b)=>a.ref.localeCompare(b.ref));
    if(!siap.length) throw Error('Belum ada data yang diotorisasi.');
    const tgl = Utilities.formatDate(new Date(),'Asia/Jakarta','yyyyMMdd');
    const urut = baca_('FileKirim').filter(f=>f.tanggal===tgl).length+1;
    const f = {id:Utilities.getUuid(),nama:'Req_IDI_'+tgl+'_'+('0'+urut).slice(-2)+'.txt',tanggal:tgl,urut:urut,jumlah:siap.length,pembuat:u.username,
      isi:siap.map(p=>[p.ref,p.tujuan,p.jenis,p.identitas].join('|')).join('\r\n')};
    if(f.isi.length>49000) throw Error('Data terlalu banyak untuk satu file.');
    tulis_('FileKirim',[f]);
    siap.forEach(p=>{ p.status='Sudah Dikirim'; p.idFile=f.id; tulis_('Permintaan',[p],p._baris); });
    log_(u.username,'buatFile',f.nama);
  }
};

function doPost(e){
  let out; const lock = LockService.getScriptLock();
  try{
    const q = JSON.parse(e.postData.contents);
    if(q.action==='login'){
      const c = CacheService.getScriptCache(), k='gagal_'+q.username, gagal = Number(c.get(k)||0);
      if(gagal>=5) throw Error('Terlalu banyak percobaan. Coba lagi 15 menit.');
      const u = baca_('Users').find(x=>x.username===q.username && x.status==='Aktif');
      if(!u || hash_(q.sandi,u.salt)!==u.hash){ c.put(k,String(gagal+1),900); throw Error('Nama pengguna atau sandi salah.'); }
      const b = Utilities.base64EncodeWebSafe(JSON.stringify({u:u.username,exp:Date.now()+8*36e5}));
      out = {ok:true,token:b+'.'+tanda_(b),data:isi_(u)};
    } else {
      const u = userDari_(q.token), f = AKSI[q.action];
      if(!Object.prototype.hasOwnProperty.call(AKSI,q.action)) throw Error('Aksi tidak dikenal.');
      if(q.action!=='daftar'){ lock.waitLock(20000); f(u,q.payload||{}); SpreadsheetApp.flush(); }
      out = {ok:true,data:isi_(u)};
    }
  }catch(err){ out = {ok:false,error:err.message}; }
  finally{ if(lock.hasLock()) lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function isi_(u){
  return {user:{username:u.username,nama:u.nama,peran:u.peran},permintaan:daftar_(u),
    file: u.peran==='SPV_PUSAT' ? baca_('FileKirim').reverse() : []};
}
