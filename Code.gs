// e-PJK SMART INVENTORY 2027 — Google Sheets backend
// Run setupDatabase once, then createAdminAccount once from the editor.
// No credentials are included in this source. Keep the spreadsheet private.
const TABLES = [
  'settings','academicYears','teachers','yearLevels','classes','categories',
  'equipmentUnits','borrowingTx','returnTx','qrDamageReports','qrReprintLogs',
  'damageReports','missingReports','maintenanceRecords','disposalRecords',
  'movementHistory','auditLogs','backupHistory'
];
const PORTAL = 'https://g-28025257-debug.github.io/epjk-2027/';
const TZ = 'Asia/Kuala_Lumpur';
const MAX_JSON = 240000;
const VERSION = '2027-gas-1';
function props_(){return PropertiesService.getScriptProperties();}
function uid_(){return Utilities.getUuid().replace(/-/g,'').toUpperCase();}
function iso_(){return new Date().toISOString();}
function date_(d){return Utilities.formatDate(d||new Date(),TZ,'yyyy-MM-dd');}
function time_(d){return Utilities.formatDate(d||new Date(),TZ,'HH:mm');}
function fail_(s){throw new Error(s);}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function sheetDB_(){const id=props_().getProperty('SPREADSHEET_ID');if(!id)fail_('Jalankan setupDatabase dahulu.');return SpreadsheetApp.openById(id);}
function locked_(fn){const l=LockService.getScriptLock();if(!l.tryLock(25000))fail_('Sistem sedang sibuk. Cuba lagi.');try{return fn();}finally{l.releaseLock();}}
function setupDatabase(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss)fail_('Buka skrip melalui Google Sheets.');
  props_().setProperty('SPREADSHEET_ID',ss.getId());
  return locked_(()=>{
    TABLES.forEach(n=>{
      const sh=ss.getSheetByName(n)||ss.insertSheet(n);
      if(!sh.getLastRow()){
        sh.getRange(1,1,1,3).setValues([['id','data_json','updated_at']])
          .setBackground('#1E3A8A').setFontColor('#FFFFFF').setFontWeight('bold');
        sh.setFrozenRows(1);
      }
    });
    const db=sheetDB_();
    if(!find_(db,'settings','school')){
      put_(db,'settings',{id:'school',schoolName:'SJK TAMIL KANGKAR PULAI',schoolStatus:'(SEKOLAH AMANAH DAN KLUSTER KECEMERLANGAN)',systemTitle:'e-PJK SMART INVENTORY 2027',panitiaName:'PANITIA PENDIDIKAN JASMANI DAN KESIHATAN',academicYear:'2027',slogan:'IMBAS • PILIH • HANTAR • REKOD AUTOMATIK',ketuaPanitiaName:'Ketua Panitia PJK',lowStockThreshold:3,portalBaseUrl:PORTAL,logoDataUrl:'',updatedAt:iso_()});
    }
    if(!find_(db,'academicYears','AY-2027'))put_(db,'academicYears',{id:'AY-2027',year:'2027',status:'AKTIF',notes:'Sesi akademik semasa'});
    ['Prasekolah','PPKI','Tahun 1','Tahun 2','Tahun 3','Tahun 4','Tahun 5','Tahun 6'].forEach((name,i)=>{
      const id=['YL-PRA','YL-PPKI','YL-T1','YL-T2','YL-T3','YL-T4','YL-T5','YL-T6'][i];
      if(!find_(db,'yearLevels',id))put_(db,'yearLevels',{id,name,order:i+1,status:'AKTIF'});
    });
    SpreadsheetApp.flush();Logger.log('DATABASE E-PJK BERJAYA DISEDIAKAN');
  });
}
function validId_(id){if(typeof id!=='string'||!/^[A-Za-z0-9][A-Za-z0-9_.-]{0,120}$/.test(id))fail_('ID tidak sah.');return id;}
function text_(x,max){return String(x==null?'':x).trim().slice(0,max||500);}
function table_(db,n){if(!TABLES.includes(n))fail_('Jadual tidak dibenarkan.');const sh=db.getSheetByName(n);if(!sh)fail_('Jadual belum disediakan.');return sh;}
function decoded_(r){
  if(!r[0])return null;
  const first=String(r[1]||'');
  const raw=first.startsWith('~') ? [first].concat(r.slice(3)).filter(x=>typeof x==='string'&&x.startsWith('~')).map(x=>x.slice(1)).join('') : first;
  if(!raw)return null;
  const d=JSON.parse(raw);
  if(d.id!==String(r[0]))fail_('ID rekod tidak sepadan.');
  return d;
}
function list_(db,n){const s=table_(db,n),len=s.getLastRow()-1;if(len<=0)return [];return s.getRange(2,1,len,Math.max(3,s.getLastColumn())).getValues().map(decoded_).filter(Boolean);}
function row_(s,id){
  const len=s.getLastRow()-1;if(len<=0)return 0;
  const cell=s.getRange(2,1,len,1).createTextFinder(id).matchEntireCell(true).matchCase(true).findNext();
  return cell?cell.getRow():0;
}
function find_(db,n,id){validId_(id);const s=table_(db,n),r=row_(s,id);return r?decoded_(s.getRange(r,1,1,Math.max(3,s.getLastColumn())).getValues()[0]):null;}
function record_(d){if(!d||typeof d!=='object'||Array.isArray(d))fail_('Rekod tidak sah.');validId_(d.id);const raw=JSON.stringify(d);if(raw.length>MAX_JSON)fail_('Rekod terlalu besar. Kecilkan gambar/lampiran.');return raw;}
function put_(db,n,d){
  const raw=record_(d), s=table_(db,n), chunk=38000;
  const parts=[];for(let i=0;i<raw.length;i+=chunk)parts.push('~'+raw.slice(i,i+chunk));
  const values=[d.id,parts[0],iso_(),...parts.slice(1)];
  const width=Math.max(s.getLastColumn(),values.length,3);
  if(s.getMaxColumns()<width)s.insertColumnsAfter(s.getMaxColumns(),width-s.getMaxColumns());
  if(width>3){const extra=[];for(let j=4;j<=width;j++)extra.push('data_json_'+(j-2));s.getRange(1,4,1,extra.length).setValues([extra]);}
  const r=row_(s,d.id)||Math.max(2,s.getLastRow()+1);
  if(s.getMaxRows()<r)s.insertRowsAfter(s.getMaxRows(),r-s.getMaxRows());
  while(values.length<width)values.push('');
  s.getRange(r,1,1,width).setNumberFormat('@').setValues([values]);
  return d;
}
function del_(db,n,id){const s=table_(db,n),r=row_(s,validId_(id));if(r)s.deleteRow(r);}
function apply_(db,changes){
  // All callers hold script lock. Validate each record before writing.
  const previous=changes.map(c=>({n:c.n,id:c.d.id,old:find_(db,c.n,c.d.id)}));
  changes.forEach(c=>record_(c.d));
  let i=0;
  try{for(;i<changes.length;i++)put_(db,changes[i].n,changes[i].d);SpreadsheetApp.flush();}
  catch(e){
    // Best-effort rollback; Sheets is not a true multi-table transaction database.
    for(let j=Math.min(i,changes.length-1);j>=0;j--){try{const p=previous[j];if(p.old)put_(db,p.n,p.old);else del_(db,p.n,p.id);}catch(ignore){}}
    try{SpreadsheetApp.flush();}catch(ignore){}
    fail_('Penyimpanan gagal. Semak rekod sebelum cuba lagi.');
  }
}
function digest_(v){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v,Utilities.Charset.UTF_8));}
function equal_(a,b){a=String(a);b=String(b);let diff=a.length^b.length;for(let i=0;i<Math.max(a.length,b.length);i++)diff|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);return diff===0;}
function adminInfo_(){const p=props_();return {username:p.getProperty('ADMIN_USER')||'',name:p.getProperty('ADMIN_NAME')||'Ketua Panitia PJK'};}
function provision_(reset){
  return locked_(()=>{
    const p=props_();
    if(p.getProperty('ADMIN_VERIFIER')&&!reset){Logger.log('Akaun sudah wujud. Gunakan resetAdminPassword jika terlupa.');return;}
    const pass=uid_()+uid_().slice(0,8),salt=uid_();
    p.setProperties({ADMIN_USER:p.getProperty('ADMIN_USER')||'adminpjk',ADMIN_NAME:p.getProperty('ADMIN_NAME')||'Ketua Panitia PJK',ADMIN_SALT:salt,ADMIN_VERIFIER:digest_(salt+':'+pass),ADMIN_EPOCH:uid_(),ADMIN_FAILS:'0',ADMIN_LOCK_UNTIL:'0'});
    Logger.log('Nama pengguna: '+p.getProperty('ADMIN_USER'));
    Logger.log('Kata laluan (simpan secara rahsia & jangan kongsi): '+pass);
    Logger.log('Akaun Ketua Panitia tersedia.');
  });
}
function createAdminAccount(){return provision_(false);}
function resetAdminPassword(){return provision_(true);}
function sessionKey_(t){return 'S_'+digest_(t);}
function auth_(t){
  if(typeof t!=='string'||!/^[A-F0-9]{64}$/.test(t))return null;
  const raw=CacheService.getScriptCache().get(sessionKey_(t));
  if(!raw||raw!==props_().getProperty('ADMIN_EPOCH'))return null;
  CacheService.getScriptCache().put(sessionKey_(t),raw,1800);
  return adminInfo_();
}
function requireAdmin_(t){const a=auth_(t);if(!a)fail_('Sesi Ketua Panitia tidak sah atau telah tamat. Log masuk semula.');return a;}
function login_(x){
  const p=props_();const now=Date.now();
  if(!p.getProperty('ADMIN_VERIFIER'))fail_('Pemilik perlu menjalankan createAdminAccount dahulu.');
  if(now<Number(p.getProperty('ADMIN_LOCK_UNTIL')||0))fail_('Terlalu banyak cubaan. Tunggu 5 minit.');
  const u=text_(x.username,100),pw=String(x.password||'');
  const ok=pw.length<=200&&equal_(u,p.getProperty('ADMIN_USER'))&&equal_(digest_(p.getProperty('ADMIN_SALT')+':'+pw),p.getProperty('ADMIN_VERIFIER'));
  if(!ok){const n=Number(p.getProperty('ADMIN_FAILS')||0)+1;p.setProperty('ADMIN_FAILS',String(n));if(n>=5){p.setProperties({ADMIN_FAILS:'0',ADMIN_LOCK_UNTIL:String(now+300000)});}fail_('Nama pengguna atau kata laluan tidak sah.');}
  p.setProperties({ADMIN_FAILS:'0',ADMIN_LOCK_UNTIL:'0'});
  const token=uid_()+uid_();CacheService.getScriptCache().put(sessionKey_(token),p.getProperty('ADMIN_EPOCH'),1800);
  return {token,profile:adminInfo_()};
}
function limit_(name,max){
  const c=CacheService.getScriptCache(),key='RATE_'+name+'_'+Math.floor(Date.now()/60000),n=Number(c.get(key)||0)+1;
  if(n>max)fail_('Terlalu banyak permintaan. Cuba semula sebentar lagi.');c.put(key,String(n),120);
}
function photo_(v){const s=String(v||'');if(!s)return '';if(s.length>160000||!/^data:image\/(?:png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/.test(s))fail_('Gambar tidak sah atau terlalu besar.');return s;}
function select_(o,keys){const out={};keys.forEach(k=>{if(Object.prototype.hasOwnProperty.call(o,k))out[k]=o[k];});return out;}
function data_(db,admin){
  const data={};TABLES.forEach(n=>data[n]=[]);
  if(admin){TABLES.forEach(n=>data[n]=list_(db,n).filter(d=>!(n==='settings'&&d.id==='adminAuth')));}
  else {
    data.settings=list_(db,'settings').filter(s=>s.id==='school').map(s=>select_(s,['id','schoolName','schoolStatus','systemTitle','panitiaName','academicYear','slogan','ketuaPanitiaName','lowStockThreshold','portalBaseUrl','logoDataUrl']));
    data.teachers=list_(db,'teachers').filter(t=>t.status==='AKTIF').map(t=>select_(t,['id','name','status']));
    ['yearLevels','classes','academicYears'].forEach(n=>data[n]=list_(db,n).filter(d=>d.status==='AKTIF').map(d=>select_(d,['id','name','code','year','yearLevelId','academicYear','status','order'])));
    data.categories=list_(db,'categories').map(c=>select_(c,['id','name','prefix','group','icon','photoDataUrl']));
    data.equipmentUnits=list_(db,'equipmentUnits').map(u=>select_(u,['id','code','name','categoryId','status','condition','location']));
  }
  // Anonymous users may see stock availability, but not loan lists, notes or admin records.
  const loanRows=admin?data.borrowingTx:list_(db,'borrowingTx');
  const overdueCodes=[];
  loanRows.forEach(tx=>{if(new Date(tx.expectedReturnIso).getTime()<Date.now())(tx.items||[]).forEach(it=>{if(!it.returnedStatus||it.returnedStatus==='DIPINJAM')overdueCodes.push(it.code);});});
  return {data,overdueCodes,adminReady:!!props_().getProperty('ADMIN_VERIFIER'),profile:admin?adminInfo_():null};
}
function audit_(actor,action,detail){return {id:'AUD-'+uid_(),actor:text_(actor,120),action:text_(action,100),detail:text_(detail,500),timestamp:iso_()};}
function active_(db,n,id){const d=find_(db,n,validId_(id));if(!d||d.status!=='AKTIF')fail_('Pilihan tidak sah atau tidak aktif: '+n);return d;}
function method_(v){return v==='Imbas QR'?'Imbas QR':'Pilihan Manual';}
function borrow_(db,x){
  const tx=x.record||{},teacher=active_(db,'teachers',tx.teacherId),yr=active_(db,'yearLevels',tx.yearLevelId),cls=active_(db,'classes',tx.classId),school=find_(db,'settings','school');
  if(!school||cls.yearLevelId!==yr.id||cls.academicYear!==school.academicYear)fail_('Kelas tidak sepadan dengan tahun/sesi.');
  if(!Array.isArray(tx.items)||!tx.items.length||tx.items.length>100)fail_('Pilih 1 hingga 100 unit.');
  const ref=validId_(tx.id);
  if(!/^PJ-[0-9]{4}-[A-F0-9]{32}$/.test(ref))fail_('Kod rujukan tidak sah. Muat semula portal.');
  if(find_(db,'borrowingTx',ref))fail_('Rujukan sudah digunakan. Semak resit dahulu.');
  const dueDate=String(tx.expectedReturnDate||''),dueTime=String(tx.expectedReturnTime||'');
  const due=new Date(dueDate+'T'+dueTime+':00+08:00');
  if(!/^\d{4}-\d{2}-\d{2}$/.test(dueDate)||!/^\d{2}:\d{2}$/.test(dueTime)||!Number.isFinite(due.getTime())||due.getTime()<Date.now()-60000)fail_('Tarikh dan masa jangkaan pemulangan tidak sah.');
  const now=new Date(),seen=new Set(),changes=[];
  const items=tx.items.map(it=>{
    const id=validId_(it.unitId);if(seen.has(id))fail_('Unit berganda.');seen.add(id);
    const u=find_(db,'equipmentUnits',id);if(!u||u.status!=='TERSEDIA')fail_('Unit '+id+' tidak tersedia.');
    changes.push({n:'equipmentUnits',d:{...u,status:'DIPINJAM',currentTxId:ref}});
    changes.push({n:'movementHistory',d:{id:'MOV-'+uid_(),unitId:id,code:u.code,name:u.name,action:'DIPINJAM',refId:ref,actor:teacher.name,timestamp:now.toISOString()}});
    return {unitId:id,code:u.code,name:u.name,categoryId:u.categoryId,method:method_(it.method),returnedStatus:'DIPINJAM',returnCondition:null,returnedAt:null,returnTxId:null};
  });
  const saved={id:ref,refId:ref,academicYear:school.academicYear,teacherId:teacher.id,teacherName:teacher.name,yearLevelId:yr.id,yearLevelName:yr.name,classId:cls.id,className:cls.name,borrowDate:date_(now),borrowTime:time_(now),borrowIso:now.toISOString(),purpose:text_(tx.purpose,150),expectedReturnDate:dueDate,expectedReturnTime:dueTime,expectedReturnIso:due.toISOString(),notes:text_(tx.notes,1000),status:'DIPINJAM',items,createdAt:now.toISOString(),identityVerified:false};
  changes.push({n:'borrowingTx',d:saved},{n:'auditLogs',d:audit_(teacher.name,'PINJAMAN','Nama guru dipilih sendiri (identiti tidak disahkan): '+ref)});
  apply_(db,changes);return {record:saved};
}
function lookup_(db,id){
  const safe=String(id||'').toUpperCase();if(!/^PJ-[0-9]{4}-[A-F0-9]{32}$/.test(safe))fail_('Kod rujukan tidak sah.');
  const tx=find_(db,'borrowingTx',safe);if(!tx)fail_('Rekod tidak ditemui.');
  // Receipt code is a bearer secret; omit notes and personal metadata not needed for return.
  const out=select_(tx,['id','refId','teacherName','className','yearLevelName','borrowDate','borrowTime','borrowIso','expectedReturnDate','expectedReturnTime','expectedReturnIso','status','purpose']);
  out.items=(tx.items||[]).map(i=>select_(i,['unitId','code','name','categoryId','method','returnedStatus','returnCondition','returnedAt','returnTxId']));return out;
}
function return_(db,x){
  const id=String(x.borrowTxId||'').toUpperCase();lookup_(db,id);
  const b=find_(db,'borrowingTx',id),rr=x.record||{},rid=validId_(rr.id);
  if(find_(db,'returnTx',rid))fail_('Rekod pemulangan sudah wujud.');
  if(!Array.isArray(x.decisions)||!x.decisions.length||x.decisions.length>100)fail_('Pilih unit untuk dipulangkan.');
  const conditions=['BAIK','ROSAK RINGAN','ROSAK TERUK','HILANG'],now=new Date(),seen=new Set(),changes=[],savedItems=[];
  const decisions=new Map();x.decisions.forEach(dec=>{const uid=validId_(dec.unitId);if(seen.has(uid)||!conditions.includes(dec.condition))fail_('Keputusan pemulangan tidak sah.');seen.add(uid);decisions.set(uid,dec);});
  const newItems=b.items.map(it=>{
    if(!decisions.has(it.unitId))return it;
    const dec=decisions.get(it.unitId);decisions.delete(it.unitId);
    if(it.returnedStatus&&it.returnedStatus!=='DIPINJAM')fail_('Unit '+it.code+' sudah dipulangkan.');
    const u=find_(db,'equipmentUnits',it.unitId);if(!u||u.status!=='DIPINJAM'||u.currentTxId!==b.id)fail_('Unit '+it.code+' bukan pinjaman ini.');
    const condition=dec.condition,notes=text_(dec.notes,1000),st=condition==='BAIK'?'TERSEDIA':(condition==='HILANG'?'HILANG':'ROSAK');
    changes.push({n:'equipmentUnits',d:{...u,status:st,condition,currentTxId:null}});
    if(st==='ROSAK')changes.push({n:'damageReports',d:{id:'DMG-'+uid_(),unitId:u.id,code:u.code,name:u.name,borrowRefId:b.refId,teacherName:b.teacherName,reportDate:date_(now),damageType:condition,remarks:notes,actionTaken:'Menunggu semakan Ketua Panitia',verificationStatus:'DALAM SEMAKAN',photoDataUrl:photo_(dec.photoDataUrl),resolvedAt:null}});
    if(st==='HILANG')changes.push({n:'missingReports',d:{id:'MIS-'+uid_(),unitId:u.id,code:u.code,name:u.name,borrowRefId:b.refId,teacherName:b.teacherName,reportDate:date_(now),lossType:'HILANG',remarks:notes,actionTaken:'Menunggu pengesahan Ketua Panitia',verificationStatus:'DALAM SEMAKAN KEHILANGAN',resolvedAt:null}});
    changes.push({n:'movementHistory',d:{id:'MOV-'+uid_(),unitId:u.id,code:u.code,name:u.name,action:condition==='HILANG'?'DILAPORKAN HILANG':'DIPULANGKAN ('+condition+')',refId:rid,actor:b.teacherName,timestamp:now.toISOString()}});
    savedItems.push({unitId:u.id,code:u.code,name:u.name,method:method_(dec.method),condition,notes});
    return {...it,returnedStatus:st==='TERSEDIA'?'BAIK':st,returnCondition:condition,returnedAt:now.toISOString(),returnTxId:rid,returnNotes:notes};
  });
  if(decisions.size)fail_('Terdapat unit yang bukan sebahagian daripada peminjaman.');
  const outstanding=newItems.some(it=>!it.returnedStatus||it.returnedStatus==='DIPINJAM');
  const status=outstanding?'DIPULANGKAN SEBAHAGIAN':newItems.some(it=>it.returnedStatus==='HILANG')?'DALAM SEMAKAN KEHILANGAN':newItems.some(it=>it.returnedStatus==='ROSAK')?'DALAM SEMAKAN KEROSAKAN':'SELESAI DIPULANGKAN';
  const saved={id:rid,borrowTxId:id,teacherName:b.teacherName,className:b.className,returnDate:date_(now),returnTime:time_(now),returnIso:now.toISOString(),notes:text_(rr.notes,1000),items:savedItems,identityVerified:false};
  changes.push({n:'borrowingTx',d:{...b,items:newItems,status}},{n:'returnTx',d:saved},{n:'auditLogs',d:audit_(b.teacherName,'PEMULANGAN','Rujukan resit digunakan; identiti tidak disahkan: '+id)});
  apply_(db,changes);
  return {record:saved,borrow:lookup_(db,id)};
}
function qrReport_(db,x){
  const t=active_(db,'teachers',x.teacherId),d=x.record||{},u=find_(db,'equipmentUnits',d.unitId);
  if(!u)fail_('Unit tidak ditemui.');
  const saved={id:'QRD-'+uid_(),unitId:u.id,code:u.code,name:u.name,issueType:text_(d.issueType,120),reportedBy:t.name,reportDate:date_(),reportIso:iso_(),notes:text_(d.notes,1000),photoDataUrl:photo_(d.photoDataUrl),status:'PERLU DICETAK SEMULA',resolvedAt:null,identityVerified:false};
  apply_(db,[{n:'qrDamageReports',d:saved},{n:'auditLogs',d:audit_(t.name,'LAPORAN QR ROSAK',u.code)}]);return {record:saved};
}
function adminWrite_(db,x,a){
  const n=x.collection;if(!TABLES.includes(n))fail_('Jadual tidak sah.');
  if(n==='auditLogs'&&x.action!=='put')fail_('Log audit tidak boleh diubah.');
  if(n==='settings'&&(x.id==='adminAuth'||x.record&&x.record.id==='adminAuth'))fail_('Akaun disimpan berasingan.');
  const id=validId_(x.action==='put'?x.record.id:x.id),old=find_(db,n,id);
  if(x.action==='remove'){
    if(['settings','borrowingTx','returnTx','movementHistory','auditLogs'].includes(n))fail_('Rekod utama tidak boleh dipadam.');
    del_(db,n,id);SpreadsheetApp.flush();return {};
  }
  if(x.action==='patch'&&!old)fail_('Rekod tidak ditemui.');
  const d=x.action==='put'?x.record:{...old,...x.partial,id};
  if(n==='equipmentUnits'&&old&&x.action==='put'&&old.createdAt!==d.createdAt)fail_('Kod unit sudah wujud.');
  if(n==='settings'&&id==='school'){d.portalBaseUrl=PORTAL;if(d.logoDataUrl)photo_(d.logoDataUrl);}
  if(n==='auditLogs'){d.actor=a.name;d.timestamp=iso_();}
  put_(db,n,d);SpreadsheetApp.flush();return {record:d};
}
function doGet(){try{const db=sheetDB_();return out_({system:'e-PJK SMART INVENTORY 2027',status:find_(db,'settings','school')?'CONNECTED':'NOT READY',version:VERSION});}catch(e){return out_({status:'NOT READY',version:VERSION});}}
function doPost(e){
  try{
    const raw=e&&e.postData?e.postData.contents:'';
    if(!raw||raw.length>420000)fail_('Permintaan tidak sah.');
    const x=JSON.parse(raw);
    return out_({ok:true,...locked_(()=>{
      const action=String(x.action||'');
      if(action==='login')return login_(x);
      if(action==='logout'){if(typeof x.token==='string'&&/^[A-F0-9]{64}$/.test(x.token))CacheService.getScriptCache().remove(sessionKey_(x.token));return {};}
      const db=sheetDB_();
      if(action==='snapshot'){const a=x.token?requireAdmin_(x.token):null;limit_('snapshot',240);return data_(db,a);}
      if(action==='lookup'){limit_('lookup',90);return {record:lookup_(db,x.ref)};}
      if(action==='borrow'){limit_('borrow',60);return borrow_(db,x);}
      if(action==='return'){limit_('return',60);return return_(db,x);}
      if(action==='qrReport'){limit_('qrReport',40);return qrReport_(db,x);}
      const a=requireAdmin_(x.token);
      if(['put','patch','remove'].includes(action))return adminWrite_(db,x,a);
      if(action==='profile'){
        const name=text_(x.name,120),user=text_(x.username,80);
        if(!name||!/^[A-Za-z0-9_.-]{3,80}$/.test(user))fail_('Nama atau nama pengguna tidak sah.');
        const p=props_();if(!equal_(digest_(p.getProperty('ADMIN_SALT')+':'+String(x.password||'')),p.getProperty('ADMIN_VERIFIER')))fail_('Kata laluan semasa tidak sah.');
        p.setProperties({ADMIN_USER:user,ADMIN_NAME:name});
        return {profile:adminInfo_()};
      }
      fail_('Tindakan tidak dibenarkan.');
    })});
  }catch(e){return out_({ok:false,error: e&&e.message?String(e.message).slice(0,300):'Ralat pelayan.'});}
}
