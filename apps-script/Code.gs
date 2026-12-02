/**
 * GPS FM — Code.gs
 * Backend untuk Web App Apps Script. Otorisasi selalu dilakukan di server.
 */
const GPSFM_SESSION_TTL = 21600; // 6 jam untuk sesi biasa
const GPSFM_REMEMBER_SESSION_TTL = 2592000; // 30 hari jika Remember Me aktif
const GPSFM_SESSION_HEADERS = ['tokenHash','userId','passwordHash','issuedAt','expiresAt','active','updatedAt'];
// Cache objek Spreadsheet hanya selama satu eksekusi Apps Script.
var GPSFM_DB_INSTANCE_ = null;
const GPSFM_STATUSES = ['Hadir','A. Sakit','B. Tugas Pondok','C. Izin Pribadi','D. Alfa'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('GPS FM — Absensi Guru Pembina Santri')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function gpsfmHashPassword_(password, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(password), Utilities.Charset.UTF_8);
  return bytes.map(function(b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

function gpsfmDb_() {
  if (GPSFM_DB_INSTANCE_) return GPSFM_DB_INSTANCE_;
  // Saat berjalan dari spreadsheet induk, gunakan spreadsheet yang terikat langsung.
  // Saat Web App berjalan tanpa konteks spreadsheet aktif, gunakan ID yang disimpan
  // oleh setupGpsFmDatabase() dari spreadsheet induk yang sama.
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    const id = active.getId();
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('GPSFM_SPREADSHEET_ID') !== id) {
      props.setProperty('GPSFM_SPREADSHEET_ID', id);
    }
    GPSFM_DB_INSTANCE_ = active;
    return GPSFM_DB_INSTANCE_;
  }

  const id = PropertiesService.getScriptProperties().getProperty('GPSFM_SPREADSHEET_ID');
  if (!id) {
    throw new Error('Spreadsheet induk belum terhubung. Buka Apps Script melalui Ekstensi → Apps Script dari spreadsheet GPS FM, lalu jalankan setupGpsFmDatabase().');
  }
  GPSFM_DB_INSTANCE_ = SpreadsheetApp.openById(id);
  return GPSFM_DB_INSTANCE_;
}

function gpsfmSheet_(name) {
  const sh = gpsfmDb_().getSheetByName(name);
  if (!sh) throw new Error('Sheet database tidak ditemukan: ' + name);
  return sh;
}

/**
 * Membaca baris berdasarkan awalan tanggal tanpa memuat seluruh kolom data.
 * Kolom tanggal dipindai terlebih dahulu, lalu hanya baris yang cocok dibaca lengkap.
 * Mendukung tanggal bertipe Date maupun teks ISO yang digunakan database.
 */
function gpsfmRowsByDatePrefix_(name, dateField, prefix) {
  const sh = gpsfmSheet_(name), lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];
  const headers = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String);
  const dateIndex = headers.indexOf(dateField);
  if (dateIndex < 0) throw new Error('Kolom database tidak ditemukan: ' + dateField + ' (' + name + ').');
  const dateValues = sh.getRange(2,dateIndex+1,lastRow-1,1).getValues();
  const matchingRows = [];
  dateValues.forEach(function(item,index) {
    if (gpsfmDateKey_(item[0]).slice(0,String(prefix).length) === String(prefix)) matchingRows.push(index+2);
  });
  if (!matchingRows.length) return [];
  const result = [];
  let start = matchingRows[0], previous = start, rows = [];
  function flush() {
    const values = sh.getRange(start,1,rows.length,lastCol).getValues();
    values.forEach(function(row,index) {
      const obj = {_row:start+index};
      headers.forEach(function(header,column) { obj[header] = row[column]; });
      result.push(obj);
    });
    rows = [];
  }
  matchingRows.forEach(function(rowNumber) {
    if (rows.length && rowNumber !== previous+1) {
      flush();
      start = rowNumber;
    }
    rows.push(rowNumber);
    previous = rowNumber;
  });
  if (rows.length) flush();
  return result;
}

/**
 * Ambil hanya baris yang cocok dengan satu kolom kunci, bukan seluruh tabel.
 * Baris yang berurutan dibaca sekaligus untuk mengurangi panggilan Spreadsheet.
 */
function gpsfmRowsMatchingValue_(name, field, value) {
  const sh=gpsfmSheet_(name),lastRow=sh.getLastRow(),lastCol=sh.getLastColumn();
  if(lastRow<2||lastCol<1)return [];
  const headers=sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String);
  const fieldIndex=headers.indexOf(field);
  if(fieldIndex<0)throw new Error('Kolom database tidak ditemukan: '+field+' ('+name+').');
  const matches=sh.getRange(2,fieldIndex+1,lastRow-1,1).createTextFinder(String(value)).matchEntireCell(true).matchCase(true).findAll();
  const rowNumbers=matches.map(function(cell){return cell.getRow();}).sort(function(a,b){return a-b;});
  if(!rowNumbers.length)return [];
  const result=[];
  let start=rowNumbers[0],previous=start,rows=[];
  function flush(){
    const values=sh.getRange(start,1,rows.length,lastCol).getValues();
    values.forEach(function(row,index){
      const obj={_row:start+index};
      headers.forEach(function(header,column){obj[header]=row[column];});
      result.push(obj);
    });
    rows=[];
  }
  rowNumbers.forEach(function(rowNumber){
    if(rows.length&&rowNumber!==previous+1){flush();start=rowNumber;}
    rows.push(rowNumber);previous=rowNumber;
  });
  if(rows.length)flush();
  return result;
}

function gpsfmRows_(name) {
  const sh = gpsfmSheet_(name), lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];
  const values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(String);
  return values.slice(1).map(function(row, i) {
    const obj = { _row: i + 2 };
    headers.forEach(function(h, j) { obj[h] = row[j]; });
    return obj;
  }).filter(function(o) { return o[headers[0]] !== '' && o[headers[0]] != null; });
}

/**
 * Cari baris berdasarkan satu kolom kunci tanpa membaca seluruh tabel.
 * Mengembalikan objek lengkap agar pemanggil tetap menerima bentuk data lama.
 */
function gpsfmFindRowByValue_(sheetName, keyName, keyValue) {
  const sh = gpsfmSheet_(sheetName), lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return null;
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(String);
  const keyIndex = headers.indexOf(keyName);
  if (keyIndex < 0) throw new Error('Kolom database tidak ditemukan: ' + keyName + ' (' + sheetName + ').');
  const matches = sh.getRange(2, keyIndex + 1, lastRow - 1, 1).createTextFinder(String(keyValue))
    .matchEntireCell(true).matchCase(true).findAll();
  if (!matches.length) return null;
  const rowNumber = matches[0].getRow(), row = sh.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
  const obj = { _row: rowNumber };
  headers.forEach(function(h, i) { obj[h] = row[i]; });
  return obj;
}

/**
 * Cari satu baris berdasarkan beberapa kolom kunci.
 * Hanya membaca kolom kunci saat pencarian, lalu mengambil satu baris lengkap
 * untuk menjaga bentuk objek dan nomor baris yang dipakai fungsi lama.
 * modes: lower = perbandingan teks tanpa membedakan kapital; date = normalisasi tanggal.
 */
function gpsfmFindRowByCriteria_(sheetName, criteria, modes, predicate) {
  const sh = gpsfmSheet_(sheetName), lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return null;
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(String);
  const keys = Object.keys(criteria || {});
  if (!keys.length) throw new Error('Kriteria pencarian database kosong.');
  const columns = {};
  keys.forEach(function(key) {
    const index = headers.indexOf(key);
    if (index < 0) throw new Error('Kolom database tidak ditemukan: ' + key + ' (' + sheetName + ').');
    columns[key] = sh.getRange(2, index + 1, lastRow - 1, 1).getValues();
  });
  const compare = function(actual, expected, mode) {
    if (mode === 'date') return gpsfmDateKey_(actual) === String(expected);
    if (mode === 'lower') return String(actual == null ? '' : actual).trim().toLowerCase() === String(expected == null ? '' : expected).trim().toLowerCase();
    return String(actual == null ? '' : actual) === String(expected == null ? '' : expected);
  };
  for (let rowIndex = 0; rowIndex < lastRow - 1; rowIndex++) {
    let matched = true;
    for (let i = 0; i < keys.length; i++) {
      const key = keys[i];
      if (!compare(columns[key][rowIndex][0], criteria[key], modes && modes[key])) {
        matched = false;
        break;
      }
    }
    if (matched) {
      const rowNumber = rowIndex + 2;
      const values = sh.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
      const obj = {_row:rowNumber};
      headers.forEach(function(header, index) { obj[header] = values[index]; });
      if (!predicate || predicate(obj)) return obj;
    }
  }
  return null;
}

function gpsfmAppend_(name, obj) {
  const sh = gpsfmSheet_(name), headers = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  sh.appendRow(headers.map(function(h) { return Object.prototype.hasOwnProperty.call(obj,h) ? obj[h] : ''; }));
}

function gpsfmUpdateRow_(name, rowNumber, obj) {
  const sh = gpsfmSheet_(name), headers = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const old = sh.getRange(rowNumber,1,1,headers.length).getValues()[0];
  headers.forEach(function(h,i) { if (Object.prototype.hasOwnProperty.call(obj,h)) old[i] = obj[h]; });
  sh.getRange(rowNumber,1,1,headers.length).setValues([old]);
}

function gpsfmWithScriptLock_(callback, timeoutMs, lockAlreadyHeld) {
  if (lockAlreadyHeld) return callback();
  const lock = LockService.getScriptLock();
  lock.waitLock(timeoutMs || 10000);
  try { return callback(); } finally { lock.releaseLock(); }
}

function gpsfmId_() { return Utilities.getUuid(); }
function gpsfmNow_() { return new Date().toISOString(); }
function gpsfmDateKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return '';
  // ISO dates/timestamps are the preferred stored format.
  const iso = raw.match(/^(\d{4}-\d{2}-\d{2})/);
  if (iso) return iso[1];
  // Also support legacy date strings such as M/D/YYYY or D/M/YYYY.
  const local = raw.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (local) {
    const a = Number(local[1]), b = Number(local[2]), year = local[3];
    const month = a > 12 ? b : (b > 12 ? a : b);
    const day = a > 12 ? a : (b > 12 ? b : a);
    return year + '-' + ('0' + month).slice(-2) + '-' + ('0' + day).slice(-2);
  }
  const parsed = new Date(raw);
  if (!isNaN(parsed.getTime())) return Utilities.formatDate(parsed, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
  return raw.slice(0, 10);
}

function gpsfmText_(value, max) {
  const s = String(value == null ? '' : value).trim();
  if (s.length > (max || 250)) throw new Error('Input terlalu panjang.');
  return s;
}
function gpsfmBool_(v) { return v === true || String(v).toLowerCase() === 'true'; }
function gpsfmPublicUser_(u) {
  return {userId:String(u.userId), username:String(u.username), fullName:String(u.fullName), role:String(u.role), mustChangePassword:gpsfmBool_(u.mustChangePassword)};
}
function gpsfmEnsurePasswordFlag_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('gpsfm_schema_password_flag_v1') === '1') return;
  gpsfmWithScriptLock_(function() {
    if (cache.get('gpsfm_schema_password_flag_v1') === '1') return;
    const sh=gpsfmSheet_('Users'),lastCol=sh.getLastColumn(),headers=sh.getRange(1,1,1,lastCol).getDisplayValues()[0];
    if(headers.indexOf('mustChangePassword')<0){
      sh.getRange(1,lastCol+1).setValue('mustChangePassword');
      const lastRow=sh.getLastRow();
      if(lastRow>1){
        const rows=sh.getRange(2,1,lastRow-1,lastCol).getValues();
        const roleIndex=headers.indexOf('role');
        const flags=rows.map(function(row){return [String(row[roleIndex])==='superadmin'?false:true];});
        sh.getRange(2,lastCol+1,flags.length,1).setValues(flags);
      }
    }
    cache.put('gpsfm_schema_password_flag_v1', '1', 21600);
  },10000,false);
}
function gpsfmAudit_(actorId, action, entityType, entityId, details) {
  gpsfmAppend_('AuditLogs', {logId:gpsfmId_(), actorId:actorId || '', action:action, entityType:entityType || '', entityId:entityId || '', details:JSON.stringify(details || {}), createdAt:gpsfmNow_()});
}
function gpsfmTokenKey_(token) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token), Utilities.Charset.UTF_8);
  return 'gpsfm_session_' + bytes.map(function(b) { return ('0' + ((b+256)%256).toString(16)).slice(-2); }).join('');
}
function gpsfmEnsureSessionSheet_(lockAlreadyHeld) {
  const ss = gpsfmDb_();
  let sh = ss.getSheetByName('UserSessions');
  if (sh) return sh;
  return gpsfmWithScriptLock_(function() {
    sh = ss.getSheetByName('UserSessions');
    if (!sh) {
      sh = ss.insertSheet('UserSessions');
      sh.getRange(1,1,1,GPSFM_SESSION_HEADERS.length).setValues([GPSFM_SESSION_HEADERS]);
      sh.setFrozenRows(1);
      sh.getRange(1,1,1,GPSFM_SESSION_HEADERS.length).setFontWeight('bold');
    }
    return sh;
  },10000,!!lockAlreadyHeld);
}
function gpsfmFindSessionRow_(tokenHash,lockAlreadyHeld) {
  const sh = gpsfmEnsureSessionSheet_(!!lockAlreadyHeld);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  const lastCol = sh.getLastColumn(),headers = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String);
  const keyIndex = headers.indexOf('tokenHash');
  if (keyIndex < 0) throw new Error('Kolom tokenHash tidak ditemukan pada UserSessions.');
  const matches = sh.getRange(2,keyIndex+1,lastRow-1,1).createTextFinder(String(tokenHash)).matchEntireCell(true).matchCase(true).findAll();
  if (!matches.length) return null;
  const rowNumber = matches[0].getRow(),row = sh.getRange(rowNumber,1,1,lastCol).getValues()[0],obj={_row:rowNumber};
  headers.forEach(function(h,i){obj[h]=row[i];});
  return obj;
}
function gpsfmSaveSession_(tokenHash, session, lockAlreadyHeld) {
  return gpsfmWithScriptLock_(function() {
    const sh = gpsfmEnsureSessionSheet_(true);
    const values = {
      tokenHash:tokenHash,userId:String(session.userId),passwordHash:String(session.passwordHash),
      issuedAt:Number(session.issuedAt),expiresAt:Number(session.expiresAt),active:true,updatedAt:gpsfmNow_()
    };
    sh.appendRow(GPSFM_SESSION_HEADERS.map(function(h){return Object.prototype.hasOwnProperty.call(values,h)?values[h]:'';}));
  },10000,!!lockAlreadyHeld);
}
function gpsfmSession_(token, allowForcedPasswordChange) {
  if (!token || String(token).length < 30) throw new Error('Sesi tidak valid. Silakan login kembali.');
  const tokenHash = gpsfmTokenKey_(token);
  let session = gpsfmFindSessionRow_(tokenHash);

  // Migrasi sesi lama secara otomatis selama token lama masih tersedia di cache.
  // Setelah migrasi, validasi sesi tidak lagi bergantung pada CacheService.
  if (!session) {
    const raw = CacheService.getScriptCache().get(tokenHash);
    if (!raw) throw new Error('Sesi berakhir. Silakan login kembali.');
    try { session = JSON.parse(raw); } catch (e) { throw new Error('Sesi tidak valid. Silakan login kembali.'); }
    const issuedAt = Number(session.issuedAt || Date.now());
    const expiresAt = issuedAt + GPSFM_SESSION_TTL * 1000;
    if (expiresAt <= Date.now()) throw new Error('Sesi berakhir. Silakan login kembali.');
    session.expiresAt = expiresAt;
    gpsfmSaveSession_(tokenHash, session);
    session = gpsfmFindSessionRow_(tokenHash);
  }

  if (!session || !gpsfmBool_(session.active) || Number(session.expiresAt) <= Date.now()) {
    throw new Error('Sesi berakhir. Silakan login kembali.');
  }
  const user = gpsfmFindRowByValue_('Users', 'userId', session.userId);
  if (!user || !gpsfmBool_(user.active)) throw new Error('Akun tidak aktif atau tidak ditemukan.');
  if (String(session.passwordHash || '') !== String(user.passwordHash || '')) {
    gpsfmUpdateRow_('UserSessions',session._row,{active:false,updatedAt:gpsfmNow_()});
    throw new Error('Password akun berubah. Silakan login kembali.');
  }
  if(gpsfmBool_(user.mustChangePassword)&&!allowForcedPasswordChange)throw new Error('Anda wajib mengganti password sebelum menggunakan aplikasi.');
  return {user:user, token:token, session:session};
}
// Perbarui hanya sesi yang sedang mengganti password; sesi perangkat lain tetap tidak berubah.
function gpsfmRefreshCurrentSessionPasswordHash_(token, userId, passwordHash) {
  if (!token || String(token).length < 30) return false;
  const tokenHash = gpsfmTokenKey_(token);
  const session = gpsfmFindSessionRow_(tokenHash,true);
  if (!session || String(session.userId || '') !== String(userId) || !gpsfmBool_(session.active)) return false;
  gpsfmUpdateRow_('UserSessions',session._row,{passwordHash:String(passwordHash),updatedAt:gpsfmNow_()});
  CacheService.getScriptCache().put(tokenHash,JSON.stringify({
    userId:String(userId),issuedAt:Number(session.issuedAt),passwordHash:String(passwordHash)
  }),GPSFM_SESSION_TTL);
  return true;
}


function gpsfmRequireAdmin_(session) {
  if (String(session.user.role) !== 'superadmin') throw new Error('Akses ditolak. Fitur ini hanya untuk superadmin.');
}
function gpsfmIsPJ_(userId, activityId) {
  const sh = gpsfmSheet_('ActivityPJ'), lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return false;
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(String);
  const userCol = headers.indexOf('userId') + 1, activityCol = headers.indexOf('activityId') + 1, activeCol = headers.indexOf('active') + 1;
  if (!userCol || !activityCol || !activeCol) throw new Error('Kolom penugasan PJ tidak lengkap.');
  const matches = sh.getRange(2, userCol, lastRow - 1, 1).createTextFinder(String(userId))
    .matchEntireCell(true).matchCase(true).findAll();
  if (!matches.length) return false;
  // Baca kolom aktivitas dan status aktif masing-masing satu kali, bukan per baris hasil pencarian.
  const activityValues = sh.getRange(2, activityCol, lastRow - 1, 1).getValues();
  const activeValues = sh.getRange(2, activeCol, lastRow - 1, 1).getValues();
  for (let i = 0; i < matches.length; i++) {
    const index = matches[i].getRow() - 2;
    if (String(activityValues[index][0]) === String(activityId) && gpsfmBool_(activeValues[index][0])) return true;
  }
  return false;
}
function gpsfmIsActivityTeacher_(teacherId, activityId) {
  const assignment = gpsfmFindRowByCriteria_('ActivityTeachers', {activityId:String(activityId),teacherId:String(teacherId)}, null, function(row) {
    return gpsfmBool_(row.active);
  });
  return !!assignment;
}
function gpsfmIsParticipantRole_(role) {
  return ['gps','supervisor','admin_administrasi'].indexOf(String(role)) >= 0;
}
function gpsfmActivity_(id) {
  const activity = gpsfmFindRowByValue_('Activities', 'activityId', id);
  return activity && gpsfmBool_(activity.active) ? activity : null;
}

function gpsfmFindUserByUsername_(username) {
  const sh = gpsfmSheet_('Users'), lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return null;
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(String);
  const keyIndex = headers.indexOf('username');
  if (keyIndex < 0) throw new Error('Kolom username tidak ditemukan pada database Users.');
  const matches = sh.getRange(2, keyIndex + 1, lastRow - 1, 1)
    .createTextFinder(String(username)).matchEntireCell(true).matchCase(false).findNext();
  if (!matches) return null;
  const rowNumber = matches.getRow();
  const values = sh.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
  const user = {_row:rowNumber};
  headers.forEach(function(header, index) { user[header] = values[index]; });
  return user;
}

function apiLogin(username, password, rememberMe) {
  gpsfmEnsurePasswordFlag_();
  username = gpsfmText_(username, 80).toLowerCase();
  password = String(password || '');
  if (!username || !password || password.length > 200) throw new Error('Username dan password wajib diisi.');
  const cache = CacheService.getScriptCache();
  // Pembatasan jumlah percobaan login dinonaktifkan sementara.
  // Verifikasi username, status akun, dan password tetap wajib dilakukan.
  // Cari satu akun secara langsung; tidak perlu membaca seluruh tabel Users.
  const user = gpsfmFindUserByUsername_(username);
  if (!user || !gpsfmBool_(user.active) || gpsfmHashPassword_(password, user.passwordSalt) !== String(user.passwordHash)) {
    throw new Error('Username atau password tidak sesuai.');
  }
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g,'');
  const issuedAt = Date.now();
  const expiresIn = gpsfmBool_(rememberMe) ? GPSFM_REMEMBER_SESSION_TTL : GPSFM_SESSION_TTL;
  const session = {userId:String(user.userId),issuedAt:issuedAt,expiresAt:issuedAt+expiresIn*1000,passwordHash:String(user.passwordHash)};
  const tokenHash = gpsfmTokenKey_(token);

  // Koordinasikan dua penulisan yang selalu terjadi saat login.
  // Lock hanya diambil setelah verifikasi password, sehingga proses baca/hash
  // pengguna tidak ikut mengantre dan login paralel tetap dapat memvalidasi akun.
  const loginWriteLock = LockService.getScriptLock();
  try {
    loginWriteLock.waitLock(20000);
    gpsfmSaveSession_(tokenHash,session,true);
    gpsfmAudit_(user.userId, 'LOGIN', 'Users', user.userId, {});
  } catch (writeError) {
    throw new Error('Server sedang menangani banyak login. Silakan coba kembali dalam beberapa saat.');
  } finally {
    if (loginWriteLock.hasLock()) loginWriteLock.releaseLock();
  }

  // Cache hanya akselerator; sumber sesi yang tahan restart berada di sheet UserSessions.
  cache.put(tokenHash,JSON.stringify(session),GPSFM_SESSION_TTL);
  return {token:token, user:gpsfmPublicUser_(user), expiresIn:expiresIn};
}


function apiLogout(token) {
  if (!token || String(token).length < 30) return {ok:true};
  const cache = CacheService.getScriptCache(), key = gpsfmTokenKey_(token);
  let session = null;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    session = gpsfmFindSessionRow_(key,true);
    if (session) gpsfmUpdateRow_('UserSessions',session._row,{active:false,updatedAt:gpsfmNow_()});
  } catch (e) {
    console.error('[GPSFM_LOGOUT_REVOKE_FAILED] '+e.message);
    throw new Error('Server sedang sibuk. Sesi belum dapat ditutup dengan aman; silakan coba keluar kembali.');
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
  cache.remove(key);
  try {
    if (session && session.userId) {
      const user = gpsfmFindRowByValue_('Users', 'userId', session.userId);
      if (user) gpsfmAudit_(user.userId, 'LOGOUT', 'Users', user.userId, {});
    }
  } catch (e) {}
  return {ok:true};
}


/**
 * Jalankan satu kali dari editor Apps Script untuk memicu permintaan
 * otorisasi scope script.external_request.
 * Endpoint tetap dan tanpa kredensial; respons HTTP non-2xx tidak menggagalkan otorisasi.
 */


/**
 * Jalankan satu kali dari editor Apps Script untuk memicu permintaan
 * otorisasi scope script.external_request.
 * Endpoint tetap dan tanpa kredensial; respons HTTP non-2xx tidak menggagalkan otorisasi.
 */
function authorizeExternalRequest() {
  const response = UrlFetchApp.fetch('https://api.onesignal.com', {
    method: 'get',
    muteHttpExceptions: true
  });
  return {
    authorized: true,
    httpStatus: response.getResponseCode()
  };
}

/* OneSignal Web Push — langganan perangkat dan pengiriman berdasarkan jadwal aktual. */
const GPSFM_ONESIGNAL_APP_ID = '28faec3d-9ee1-45a0-9234-4a5922ce4f1a';
const GPSFM_PUSH_SUBSCRIPTION_HEADERS = ['subscriptionId','userId','active','deviceLabel','createdAt','updatedAt','lastSeenAt'];
const GPSFM_PUSH_DELIVERY_HEADERS = ['dedupeKey','activityId','occurrenceDate','recipientUserId','notificationType','subscriptionIdsJson','status','response','createdAt'];

function gpsfmEnsurePushSheets_(lockAlreadyHeld) {
  const ss = gpsfmDb_();
  const subscription = ss.getSheetByName('PushSubscriptions');
  const delivery = ss.getSheetByName('PushDeliveryLog');
  if (subscription && delivery) {
    [
      ['PushSubscriptions',subscription,GPSFM_PUSH_SUBSCRIPTION_HEADERS],
      ['PushDeliveryLog',delivery,GPSFM_PUSH_DELIVERY_HEADERS]
    ].forEach(function(def) {
      const current = def[1].getLastRow() ? def[1].getRange(1,1,1,Math.max(def[1].getLastColumn(),def[2].length)).getDisplayValues()[0] : [];
      const missing = def[2].filter(function(h) { return current.indexOf(h) < 0; });
      if (missing.length) throw new Error('Struktur sheet ' + def[0] + ' tidak sesuai. Kolom hilang: ' + missing.join(', '));
    });
    return;
  }
  return gpsfmWithScriptLock_(function() {
    [
      ['PushSubscriptions', GPSFM_PUSH_SUBSCRIPTION_HEADERS],
      ['PushDeliveryLog', GPSFM_PUSH_DELIVERY_HEADERS]
    ].forEach(function(def) {
      let sh = ss.getSheetByName(def[0]);
      if (!sh) {
        sh = ss.insertSheet(def[0]);
        sh.getRange(1,1,1,def[1].length).setValues([def[1]]);
        sh.setFrozenRows(1);
        sh.getRange(1,1,1,def[1].length).setFontWeight('bold');
        return;
      }
      const current = sh.getLastRow() ? sh.getRange(1,1,1,Math.max(sh.getLastColumn(),def[1].length)).getDisplayValues()[0] : [];
      const missing = def[1].filter(function(h) { return current.indexOf(h) < 0; });
      if (missing.length) throw new Error('Struktur sheet ' + def[0] + ' tidak sesuai. Kolom hilang: ' + missing.join(', '));
    });
  },10000,!!lockAlreadyHeld);
}

function apiRegisterPushSubscription(token, subscriptionId, deviceLabel) {
  const session = gpsfmSession_(token);
  subscriptionId = gpsfmText_(subscriptionId,100);
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(subscriptionId)) throw new Error('ID langganan OneSignal tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    gpsfmEnsurePushSheets_(true);
    const old = gpsfmFindRowByCriteria_('PushSubscriptions', {subscriptionId:subscriptionId});
    const now = gpsfmNow_();
    const values = {subscriptionId:subscriptionId,userId:String(session.user.userId),active:true,deviceLabel:gpsfmText_(deviceLabel,180),updatedAt:now,lastSeenAt:now};
    if (old) gpsfmUpdateRow_('PushSubscriptions',old._row,values);
    else { values.createdAt = now; gpsfmAppend_('PushSubscriptions',values); }
    return {ok:true,registered:true};
  } finally { lock.releaseLock(); }
}


function apiUnregisterPushSubscription(token, subscriptionId) {
  const session = gpsfmSession_(token);
  subscriptionId = gpsfmText_(subscriptionId,100);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    gpsfmEnsurePushSheets_(true);
    const old = gpsfmFindRowByCriteria_('PushSubscriptions', {subscriptionId:subscriptionId,userId:String(session.user.userId)});
    if (old && gpsfmBool_(old.active)) gpsfmUpdateRow_('PushSubscriptions',old._row,{active:false,updatedAt:gpsfmNow_()});
    return {ok:true,unregistered:!!(old && gpsfmBool_(old.active))};
  } finally { lock.releaseLock(); }
}


function gpsfmPushDeliveryKey_(activityId,date,userId,type) {
  // Satu kunci per user dan per kegiatan/tanggal, bukan per perangkat.
  return [type,activityId,date,userId].join('|');
}

function gpsfmSendOneSignal_(subscriptionIds, title, message, data) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('ONESIGNAL_REST_API_KEY');
  if (!apiKey) throw new Error('Script Property ONESIGNAL_REST_API_KEY belum diatur.');
  if (!subscriptionIds.length) return {};
  const notificationPayload = {
    app_id:GPSFM_ONESIGNAL_APP_ID,include_subscription_ids:subscriptionIds,
    headings:{en:title,id:title},contents:{en:message,id:message},data:data || {}
  };
  // OneSignal hanya membuka halaman tujuan jika URL dikirim pada properti top-level,
  // bukan sekadar disisipkan ke custom data.
  if (data && data.url) notificationPayload.url = String(data.url);
  const response = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method:'post',contentType:'application/json',headers:{Authorization:'Key ' + apiKey},
    payload:JSON.stringify(notificationPayload),
    muteHttpExceptions:true
  });
  const status = response.getResponseCode(), body = response.getContentText();
  if (status < 200 || status >= 300) throw new Error('OneSignal HTTP ' + status + ': ' + body.slice(0,500));
  let parsed = {};
  try { parsed = JSON.parse(body); } catch (e) {}
  if (parsed.errors && Object.keys(parsed.errors).length) throw new Error('OneSignal menolak pengiriman: ' + JSON.stringify(parsed.errors).slice(0,500));
  // HTTP 200 saja belum cukup: OneSignal mengembalikan ID pesan hanya jika pesan berhasil dibuat.
  if (!parsed.id) throw new Error('OneSignal tidak membuat pesan. Tidak ada ID pesan; periksa subscription aktif dan konfigurasi Web Push. Respons: ' + body.slice(0,400));
  return parsed;
}

/** Trigger setiap menit: pengingat kegiatan sebelum jadwal dan pengingat absensi setelah mulai. */
function gpsfmRunScheduledPushNotifications() {
  // Trigger notifikasi diserialisasi per pengguna pemilik trigger, bukan memakai
  // script lock global yang juga dipakai penyimpanan absensi dan jadwal.
  const lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return {ok:false,skipped:'another-run'};
  try {
    gpsfmEnsurePushSheets_();
    const now = new Date(), today = Utilities.formatDate(now,'Asia/Jakarta','yyyy-MM-dd');
    const nowMinute = Number(Utilities.formatDate(now,'Asia/Jakarta','HH')) * 60 + Number(Utilities.formatDate(now,'Asia/Jakarta','mm'));
    const weekday = gpsfmWeekdayName_(today);
    const activities = gpsfmRows_('Activities').filter(function(a) {
      return gpsfmBool_(a.active) && gpsfmParseScheduleDays_(a.schedule).indexOf(weekday) >= 0;
    });
    const activeUsers = {};
    gpsfmRows_('Users').forEach(function(u) { if (gpsfmBool_(u.active)) activeUsers[String(u.userId)] = u; });
    const teacherAssignmentsByActivity = {};
    gpsfmRows_('ActivityTeachers').forEach(function(a) {
      if (!gpsfmBool_(a.active)) return;
      const key = String(a.activityId);
      if (!teacherAssignmentsByActivity[key]) teacherAssignmentsByActivity[key] = [];
      teacherAssignmentsByActivity[key].push(String(a.teacherId));
    });
    const pjAssignmentsByActivity = {};
    gpsfmRows_('ActivityPJ').forEach(function(a) {
      if (!gpsfmBool_(a.active)) return;
      const key = String(a.activityId);
      if (!pjAssignmentsByActivity[key]) pjAssignmentsByActivity[key] = [];
      pjAssignmentsByActivity[key].push(String(a.userId));
    });
    const attendanceByActivityDate = {};
    gpsfmRowsByDatePrefix_('Attendance','attendanceDate',today).forEach(function(a) {
      const key = String(a.activityId)+'|'+gpsfmDateKey_(a.attendanceDate);
      if (!attendanceByActivityDate[key]) attendanceByActivityDate[key] = {};
      attendanceByActivityDate[key][String(a.teacherId)] = true;
    });
    // Ambil status sekaligus roster guru khusus tanggal ini. Roster occurrence
    // harus diutamakan agar perubahan penugasan tidak mengubah peserta tanggal lampau/hari ini.
    const occurrencesByActivity = {};
    gpsfmEnsureOccurrenceSheet_();
    gpsfmRowsByDatePrefix_('ActivityOccurrences','occurrenceDate',today).forEach(function(o) {
      occurrencesByActivity[String(o.activityId)] = o;
    });
    const subscriptionsByUser = {};
    gpsfmRows_('PushSubscriptions').forEach(function(p) {
      if (gpsfmBool_(p.active) && activeUsers[String(p.userId)]) {
        if (!subscriptionsByUser[String(p.userId)]) subscriptionsByUser[String(p.userId)] = [];
        subscriptionsByUser[String(p.userId)].push(String(p.subscriptionId));
      }
    });
    const sent = {};
    gpsfmRowsByDatePrefix_('PushDeliveryLog','occurrenceDate',today).forEach(function(r) { if (String(r.status) === 'sent') sent[String(r.dedupeKey)] = true; });
    const results = {activitiesChecked:activities.length,teacherNotifications:0,pjNotifications:0,failed:0,skippedNoTime:0,deferredActivities:0};
    // Sisakan waktu untuk menyimpan log dan melepas lock sebelum batas eksekusi Apps Script.
    // Trigger menit berikutnya melanjutkan aktivitas yang belum diproses; log 'sent' mencegah duplikasi.
    const deadline = Date.now() + 270000;
    const deliverySheet = gpsfmSheet_('PushDeliveryLog');
    const deliveryHeaders = deliverySheet.getRange(1,1,1,deliverySheet.getLastColumn()).getDisplayValues()[0];
    let nextDeliveryRow = deliverySheet.getLastRow() + 1;

    function deliver(activity,type,userIds,title,message) {
      const ids = [], recipients = [], processedUsers = {};
      userIds.forEach(function(userId) {
        const userKey = String(userId);
        if (processedUsers[userKey]) return;
        processedUsers[userKey] = true;
        const userSubscriptionIds = subscriptionsByUser[userKey] || [];
        if (!userSubscriptionIds.length) return;
        const key = gpsfmPushDeliveryKey_(activity.activityId,today,userKey,type);
        // Kompatibel dengan log lama yang masih menyimpan satu kunci per perangkat.
        const alreadySent = sent[key] || userSubscriptionIds.some(function(subscriptionId) {
          return !!sent[key + '|' + subscriptionId];
        });
        if (alreadySent) return;
        userSubscriptionIds.forEach(function(subscriptionId) { ids.push(subscriptionId); });
        recipients.push({key:key,userId:userKey,subscriptionIds:userSubscriptionIds.slice()});
      });
      if (!ids.length) return;
      let status = 'sent', detail = 'accepted';
      try {
        const oneSignalResult = gpsfmSendOneSignal_(ids,title,message,{type:type,activityId:String(activity.activityId),date:today,url:'https://appfathanmubina.github.io/GPS-FM/pwa/'});
        detail = 'accepted id=' + String(oneSignalResult.id) +
          (oneSignalResult.recipients !== undefined ? ' recipients=' + String(oneSignalResult.recipients) : '');
      } catch (error) {
        status = 'failed'; detail = String(error.message || error).slice(0,500); results.failed++;
      }
      const loggedAt = gpsfmNow_();
      const logRows = recipients.map(function(item) {
        if (status === 'sent') sent[item.key] = true;
        const values = {dedupeKey:item.key,activityId:String(activity.activityId),occurrenceDate:today,
          recipientUserId:item.userId,notificationType:type,subscriptionIdsJson:JSON.stringify(item.subscriptionIds),
          status:status,response:detail,createdAt:loggedAt};
        return deliveryHeaders.map(function(header) {
          return Object.prototype.hasOwnProperty.call(values,header) ? values[header] : '';
        });
      });
      // Simpan hasil setiap request segera. Jika eksekusi berhenti di tengah proses,
      // notifikasi yang sudah diterima OneSignal tidak dikirim ulang pada trigger berikutnya.
      if (logRows.length) {
        deliverySheet.getRange(nextDeliveryRow,1,logRows.length,deliveryHeaders.length).setValues(logRows);
        nextDeliveryRow += logRows.length;
      }
      if (status === 'sent' && type === 'activity') results.teacherNotifications += recipients.length;
      if (status === 'sent' && type === 'attendance') results.pjNotifications += recipients.length;
    }

    for (let activityIndex = 0; activityIndex < activities.length; activityIndex++) {
      if (Date.now() >= deadline) {
        results.deferredActivities = activities.length - activityIndex;
        break;
      }
      const activity = activities[activityIndex];
      const activityId = String(activity.activityId), startMinute = gpsfmScheduleStartMinutes_(activity.schedule);
      if (startMinute === null) { results.skippedNoTime++; continue; }
      const occurrenceStatus = String((occurrencesByActivity[activityId] || {}).status || 'scheduled');
      if (['holiday','cancelled'].indexOf(occurrenceStatus) >= 0) continue;

      const teachers = {};
      const occurrence = occurrencesByActivity[activityId] || null;
      let candidateTeacherIds = (teacherAssignmentsByActivity[activityId] || []).slice();
      if (occurrence && occurrence.teacherIdsJson) {
        try {
          const snapshotIds = JSON.parse(String(occurrence.teacherIdsJson));
          if (Array.isArray(snapshotIds)) candidateTeacherIds = snapshotIds.map(String);
        } catch (e) {}
      }
      candidateTeacherIds.forEach(function(id) {
        const user = activeUsers[id];
        if (user && gpsfmIsParticipantRole_(user.role)) teachers[id] = true;
      });
      const teacherIds = Object.keys(teachers);
      const pjs = {};
      (pjAssignmentsByActivity[activityId] || []).forEach(function(id) {
        if (activeUsers[id]) pjs[id] = true;
      });
      // Pengingat kegiatan dikirim kepada seluruh guru roster dan PJ aktif.
      // Daftar roster tetap dipisahkan agar pemeriksaan kelengkapan absensi akurat.
      const activityRecipients = Object.assign({}, teachers, pjs);
      const activityRecipientIds = Object.keys(activityRecipients);
      // Jendela pengingat: mulai 10 menit sebelum jadwal hingga 5 menit sesudah waktu mulai.
      // Pengiriman dibatasi satu kali per user untuk setiap kegiatan pada tanggal tersebut.
      if (nowMinute >= startMinute - 10 && nowMinute <= startMinute + 5 && activityRecipientIds.length) {
        const startTimeText = ('0' + Math.floor(startMinute / 60)).slice(-2) + ':' +
          ('0' + (startMinute % 60)).slice(-2);
        deliver(activity,'activity',activityRecipientIds,'Pengingat Kegiatan GPS FM',
          'Kegiatan ' + String(activity.name || 'GPS FM') + ' dijadwalkan mulai pukul ' + startTimeText +
          '. Silakan bersiap dan buka GPS FM untuk melihat penugasan Anda.');
      }

      // Pertahankan pengingat absensi kepada PJ selama 30 menit pertama setelah kegiatan dimulai.
      const recordedTeachers = attendanceByActivityDate[activityId+'|'+today] || {};
      const hasMissingAttendance = teacherIds.some(function(teacherId) { return !recordedTeachers[teacherId]; });
      if (nowMinute >= startMinute && nowMinute < startMinute + 30 && teacherIds.length && hasMissingAttendance) {
        const pjIds = Object.keys(pjs);
        if (pjIds.length) deliver(activity,'attendance',pjIds,'Pengingat Input Absensi GPS FM',
          'Anda bertugas sebagai PJ kegiatan ' + String(activity.name || 'GPS FM') + '. Masih ada absensi guru yang belum lengkap. Mohon lengkapi input absensi pada GPS FM.');
      }
    }
    return results;
  } finally { lock.releaseLock(); }
}

/**
 * Pemeriksaan penerima push tanpa mengirim notifikasi.
 * Hanya dapat dijalankan oleh pemilik/editor project dari Apps Script editor.
 */
function previewGpsFmPushRecipients() {
  const activeEmail = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const effectiveEmail = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (!activeEmail || !effectiveEmail || activeEmail !== effectiveEmail) {
    throw new Error('Preview ini hanya dapat dijalankan langsung oleh pemilik project dari Apps Script editor.');
  }

  gpsfmEnsurePushSheets_();
  const today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const weekday = gpsfmWeekdayName_(today);
  const now = new Date();
  const nowMinute = Number(Utilities.formatDate(now, 'Asia/Jakarta', 'HH')) * 60 +
    Number(Utilities.formatDate(now, 'Asia/Jakarta', 'mm'));
  const users = {};
  gpsfmRows_('Users').forEach(function(u) {
    if (gpsfmBool_(u.active)) users[String(u.userId)] = u;
  });
  const subscriptions = {};
  gpsfmRows_('PushSubscriptions').forEach(function(p) {
    if (gpsfmBool_(p.active) && users[String(p.userId)]) {
      const id = String(p.userId);
      subscriptions[id] = (subscriptions[id] || 0) + 1;
    }
  });
  const attendance = {};
  gpsfmRows_('Attendance').forEach(function(a) {
    const key = String(a.activityId) + '|' + gpsfmDateKey_(a.attendanceDate);
    if (!attendance[key]) attendance[key] = {};
    attendance[key][String(a.teacherId)] = true;
  });
  // Gunakan snapshot roster per tanggal yang sama dengan proses pengiriman.
  const occurrencesByActivity = {};
  gpsfmEnsureOccurrenceSheet_();
  gpsfmRows_('ActivityOccurrences').forEach(function(o) {
    if (gpsfmDateKey_(o.occurrenceDate) === today) {
      occurrencesByActivity[String(o.activityId)] = o;
    }
  });
  const teacherAssignments = gpsfmRows_('ActivityTeachers').filter(function(a) { return gpsfmBool_(a.active); });
  const pjAssignments = gpsfmRows_('ActivityPJ').filter(function(a) { return gpsfmBool_(a.active); });
  const report = {
    date: today,
    weekday: weekday,
    generatedAt: Utilities.formatDate(now, 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'),
    triggerHandlers: ScriptApp.getProjectTriggers().map(function(t) { return t.getHandlerFunction(); }),
    activities: []
  };

  gpsfmRows_('Activities').forEach(function(activity) {
    if (!gpsfmBool_(activity.active) ||
        gpsfmParseScheduleDays_(activity.schedule).indexOf(weekday) < 0) return;
    const activityId = String(activity.activityId);
    const startMinute = gpsfmScheduleStartMinutes_(activity.schedule);
    const occurrence = occurrencesByActivity[activityId] || null;
    const occurrenceStatus = String((occurrence || {}).status || 'scheduled');
    const cancelled = ['holiday', 'cancelled'].indexOf(occurrenceStatus) >= 0;
    const withinWindow = startMinute !== null && nowMinute >= startMinute - 10 && nowMinute <= startMinute + 5;
    const teacherMap = {};
    let candidateTeacherIds = teacherAssignments.filter(function(a) {
      return String(a.activityId) === activityId;
    }).map(function(a) { return String(a.teacherId); });
    if (occurrence && occurrence.teacherIdsJson) {
      try {
        const snapshotIds = JSON.parse(String(occurrence.teacherIdsJson));
        if (Array.isArray(snapshotIds)) candidateTeacherIds = snapshotIds.map(String);
      } catch (e) {}
    }
    candidateTeacherIds.forEach(function(id) {
      const user = users[id];
      if (user && gpsfmIsParticipantRole_(user.role)) teacherMap[id] = user;
    });
    const teacherIds = Object.keys(teacherMap);
    const recorded = attendance[activityId + '|' + today] || {};
    const missingTeacherIds = teacherIds.filter(function(id) { return !recorded[id]; });
    const pjMap = {};
    if (teacherIds.length && missingTeacherIds.length && !cancelled) {
      pjAssignments.forEach(function(a) {
        const id = String(a.userId), user = users[id];
        if (String(a.activityId) === activityId && user) pjMap[id] = user;
      });
    }
    function recipientList(map) {
      return Object.keys(map).map(function(id) {
        return {
          fullName: String(map[id].fullName || map[id].username || id),
          role: String(map[id].role || ''),
          activeSubscriptions: subscriptions[id] || 0
        };
      }).sort(function(a, b) { return a.fullName.localeCompare(b.fullName); });
    }
    report.activities.push({
      activityName: String(activity.name || activityId),
      schedule: String(activity.schedule || ''),
      startTime: startMinute === null ? null : ('0' + Math.floor(startMinute / 60)).slice(-2) + ':' + ('0' + (startMinute % 60)).slice(-2),
      withinReminderWindow: withinWindow,
      occurrenceStatus: occurrenceStatus,
      skippedBecause: cancelled ? 'occurrence-' + occurrenceStatus : (startMinute === null ? 'schedule-time-not-found' : ''),
      assignedTeachers: recipientList(teacherMap),
      teachersMissingAttendance: missingTeacherIds.length,
      assignedPJsEligibleForReminder: recipientList(pjMap)
    });
  });
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}

function setupGpsFmPushNotifications() {
  gpsfmEnsurePushSheets_();
  if (!PropertiesService.getScriptProperties().getProperty('ONESIGNAL_REST_API_KEY')) {
    throw new Error('Atur Script Property ONESIGNAL_REST_API_KEY terlebih dahulu. Gunakan REST API Key OneSignal, bukan App ID.');
  }
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'gpsfmRunScheduledPushNotifications') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('gpsfmRunScheduledPushNotifications').timeBased().everyMinutes(1).create();
  return {ok:true,intervalMinutes:1,activityReminderMinutesBefore:10,activityReminderMinutesAfter:5,sheets:['PushSubscriptions','PushDeliveryLog']};
}

function apiGetBootstrap(token) {
  const s = gpsfmSession_(token, true), u = s.user;
  const canSeeAllActivities = ['superadmin','supervisor','admin_administrasi'].indexOf(String(u.role)) >= 0;
  const pjActivityIds = {};
  if (!canSeeAllActivities) {
    const assignments = gpsfmRows_('ActivityPJ');
    assignments.forEach(function(item) {
      if (String(item.userId) === String(u.userId) && gpsfmBool_(item.active)) pjActivityIds[String(item.activityId)] = true;
    });
  }
  const activities = gpsfmRows_('Activities').filter(function(a) {
    return gpsfmBool_(a.active) && (canSeeAllActivities || !!pjActivityIds[String(a.activityId)]);
  }).map(function(a) {
    return {activityId:String(a.activityId), name:String(a.name), description:String(a.description || ''), schedule:String(a.schedule || ''), isPJ:!!pjActivityIds[String(a.activityId)]};
  });
  return {user:gpsfmPublicUser_(u), activities:activities, statuses:GPSFM_STATUSES, serverDate:Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd')};
}

function apiListUsers(token) {
  const s = gpsfmSession_(token); gpsfmRequireAdmin_(s);
  return gpsfmRows_('Users').map(function(u) { return {userId:String(u.userId), username:String(u.username), fullName:String(u.fullName), role:String(u.role), active:gpsfmBool_(u.active)}; });
}

function apiSaveUser(token, data) {
  const s = gpsfmSession_(token); gpsfmRequireAdmin_(s);
  data = data || {};
  const username = gpsfmText_(data.username, 50).toLowerCase();
  const fullName = gpsfmText_(data.fullName, 120);
  const role = String(data.role || 'gps');
  if (!/^[a-z0-9._-]{3,50}$/.test(username)) throw new Error('Username 3–50 karakter: huruf kecil, angka, titik, garis bawah, atau tanda hubung.');
  if (!fullName) throw new Error('Nama lengkap wajib diisi.');
  if (['gps','supervisor','admin_administrasi','superadmin'].indexOf(role) < 0) throw new Error('Role tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const duplicate = gpsfmFindRowByCriteria_('Users', {username:username}, {username:'lower'}, function(u) {
      return String(u.userId) !== String(data.userId || '');
    });
    if (duplicate) throw new Error('Username sudah digunakan.');
    const now = gpsfmNow_(), existing = data.userId ? gpsfmFindRowByCriteria_('Users', {userId:String(data.userId)}) : null;
    let record;
    if (existing) {
      record = {username:username,fullName:fullName,role:role,active:data.active !== false,updatedAt:now};
      gpsfmUpdateRow_('Users', existing._row, record);
    } else {
      const password = String(data.password || '');
      if (password.length < 6) throw new Error('Password awal minimal 6 karakter.');
      const salt = gpsfmId_().replace(/-/g,'');
      record = {userId:gpsfmId_(),username:username,fullName:fullName,role:role,passwordSalt:salt,passwordHash:gpsfmHashPassword_(password,salt),mustChangePassword:true,active:true,createdAt:now,updatedAt:now};
      gpsfmAppend_('Users', record);
    }
    try { gpsfmAudit_(s.user.userId, existing ? 'UPDATE_USER' : 'CREATE_USER', 'Users', existing ? existing.userId : record.userId, {username:username,role:role}); }
    catch (auditError) { console.error('[GPSFM_AUDIT_FAILED] apiSaveUser: '+auditError.message); }
    return {ok:true};
  } finally { lock.releaseLock(); }
}

function apiSetUserPassword(token, userId, newPassword) {
  const auth = gpsfmSession_(token); gpsfmRequireAdmin_(auth);
  newPassword = String(newPassword || '');
  if (newPassword.length < 6) throw new Error('Password minimal 6 karakter.');
  if (newPassword.length > 200) throw new Error('Password terlalu panjang.');

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const user = gpsfmFindRowByCriteria_('Users', {userId:String(userId)});
    if (!user) throw new Error('Akun tidak ditemukan.');
    const salt = gpsfmId_().replace(/-/g,'');
    gpsfmUpdateRow_('Users',user._row,{
      passwordSalt:salt,
      passwordHash:gpsfmHashPassword_(newPassword,salt),
      mustChangePassword:true,
      updatedAt:gpsfmNow_()
    });
    try { gpsfmAudit_(auth.user.userId,'RESET_PASSWORD','Users',userId,{}); } catch (auditError) {
      console.error('Audit RESET_PASSWORD gagal: ' + auditError.message);
    }
    return {ok:true};
  } catch (error) {
    if (error && /Akun tidak ditemukan/.test(error.message || '')) throw error;
    if (error && /Lock timeout|Service invoked too many times|timed out/i.test(error.message || '')) {
      throw new Error('Server sedang sibuk memproses reset password. Silakan coba kembali.');
    }
    throw new Error('Reset password belum dapat diselesaikan. Silakan coba kembali.');
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function gpsfmEnsureActivitySchedulingSchema_() {
  const sh = gpsfmSheet_('Activities');
  let lastCol = sh.getLastColumn();
  if (lastCol < 1) throw new Error('Header sheet Activities tidak ditemukan.');
  let headers = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String);
  if (headers.indexOf('schedulingMode') >= 0) return;
  gpsfmWithScriptLock_(function() {
    lastCol = sh.getLastColumn();
    headers = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String);
    if (headers.indexOf('schedulingMode') < 0) sh.getRange(1,lastCol+1).setValue('schedulingMode');
  },10000,false);
}

function apiListActivities(token) {
  const s = gpsfmSession_(token);
  gpsfmEnsureActivitySchedulingSchema_();
  const activities = gpsfmRows_('Activities').filter(function(a) { return gpsfmBool_(a.active); });
  if (s.user.role === 'superadmin') return activities.map(function(a) {
    return {activityId:String(a.activityId),name:String(a.name),description:String(a.description || ''),schedule:String(a.schedule || ''),schedulingMode:String(a.schedulingMode || 'regular'),active:gpsfmBool_(a.active)};
  });
  const assigned = {};
  gpsfmRows_('ActivityPJ').forEach(function(p) {
    if (String(p.userId) === String(s.user.userId) && gpsfmBool_(p.active)) assigned[String(p.activityId)] = true;
  });
  return activities.filter(function(a) { return !!assigned[String(a.activityId)]; }).map(function(a) {
    return {activityId:String(a.activityId),name:String(a.name),description:String(a.description || ''),schedule:String(a.schedule || ''),schedulingMode:String(a.schedulingMode || 'regular'),active:gpsfmBool_(a.active)};
  });
}

function apiSaveActivity(token, data) {
  const s = gpsfmSession_(token); gpsfmRequireAdmin_(s);
  gpsfmEnsureActivitySchedulingSchema_();
  data = data || {};
  const name = gpsfmText_(data.name,120);
  if (!name) throw new Error('Nama kegiatan wajib diisi.');
  const allowedModes = ['regular','flexible_monthly','weekly_routine','combined'];
  const schedulingMode = String(data.schedulingMode || 'regular');
  if (allowedModes.indexOf(schedulingMode) < 0) throw new Error('Pola penjadwalan tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = gpsfmNow_(), existing = data.activityId ? gpsfmFindRowByCriteria_('Activities', {activityId:String(data.activityId)}) : null;
    if (existing) gpsfmUpdateRow_('Activities',existing._row,{name:name,description:gpsfmText_(data.description,500),schedule:gpsfmText_(data.schedule,120),schedulingMode:schedulingMode,active:data.active !== false,updatedAt:now});
    else gpsfmAppend_('Activities',{activityId:gpsfmId_(),name:name,description:gpsfmText_(data.description,500),schedule:gpsfmText_(data.schedule,120),schedulingMode:schedulingMode,active:true,createdAt:now,updatedAt:now});
    try { gpsfmAudit_(s.user.userId,existing?'UPDATE_ACTIVITY':'CREATE_ACTIVITY','Activities',existing?existing.activityId:name,{name:name,schedulingMode:schedulingMode}); }
    catch (auditError) { console.error('[GPSFM_AUDIT_FAILED] apiSaveActivity: '+auditError.message); }
    return {ok:true};
  } finally { lock.releaseLock(); }
}

function apiAssignPJ(token, activityId, userId, assigned) {
  const s = gpsfmSession_(token); gpsfmRequireAdmin_(s);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const activity = gpsfmFindRowByCriteria_('Activities', {activityId:String(activityId)});
    const user = gpsfmFindRowByCriteria_('Users', {userId:String(userId)});
    if (!activity || !user || !gpsfmBool_(user.active) || !gpsfmIsParticipantRole_(user.role)) throw new Error('Kegiatan atau akun peserta tidak valid.');
    const old = gpsfmFindRowByCriteria_('ActivityPJ', {activityId:String(activityId),userId:String(userId)});
    if (old) gpsfmUpdateRow_('ActivityPJ',old._row,{active:!!assigned});
    else if (assigned) gpsfmAppend_('ActivityPJ',{assignmentId:gpsfmId_(),activityId:activityId,userId:userId,active:true,assignedAt:gpsfmNow_(),assignedBy:s.user.userId});
    try { gpsfmAudit_(s.user.userId,assigned?'ASSIGN_PJ':'UNASSIGN_PJ','ActivityPJ',activityId,{userId:userId}); }
    catch (auditError) { console.error('[GPSFM_AUDIT_FAILED] apiAssignPJ: '+auditError.message); }
    return {ok:true};
  } finally { lock.releaseLock(); }
}

function apiGetPJAssignments(token, activityId) {
  const s = gpsfmSession_(token); gpsfmRequireAdmin_(s);
  const usersById = {};
  gpsfmRows_('Users').forEach(function(u) { usersById[String(u.userId)] = u; });
  return gpsfmRows_('ActivityPJ').filter(function(a) { return String(a.activityId) === String(activityId) && gpsfmBool_(a.active); }).map(function(a) {
    const u = usersById[String(a.userId)];
    return {userId:String(a.userId),fullName:u?String(u.fullName):'Akun tidak ditemukan'};
  });
}


/** Roster absensi berdasarkan jadwal petugas yang telah diterbitkan. Kegiatan reguler tetap memakai seluruh guru aktif. */
function gpsfmPublishedDutyTeacherIds_(activity,date,baseTeacherIds,ignoreOccurrenceSnapshot){
 const base=Array.isArray(baseTeacherIds)?baseTeacherIds.map(String):gpsfmActiveTeacherIds_(activity.activityId);
 if(String(activity.schedulingMode||'regular')==='regular')return base;
 if(!gpsfmIsValidAttendanceDate_(date)||gpsfmParseScheduleDays_(activity.schedule).indexOf(gpsfmWeekdayName_(date))<0)return [];
 // Status pengecualian dan roster snapshot per tanggal harus konsisten di
 // halaman input, target absensi, dan endpoint penyimpanan.
 if(!ignoreOccurrenceSnapshot){
  const occurrence=gpsfmGetOccurrence_(activity.activityId,date);
  const occurrenceStatus=String((occurrence||{}).status||'scheduled');
  if(['holiday','cancelled'].indexOf(occurrenceStatus)>=0)return [];
  if(occurrence&&String(occurrence.teacherIdsJson||'').trim()){
   try{
    const snapshotIds=JSON.parse(String(occurrence.teacherIdsJson));
    if(Array.isArray(snapshotIds)&&snapshotIds.length)return snapshotIds.map(String);
   }catch(e){}
  }
 }
 gpsfmEnsureActivityDutySheets_();
 const override=gpsfmFindRowByCriteria_('ActivityDutySchedules',{activityId:String(activity.activityId),dutyDate:String(date)},{dutyDate:'date'},function(row){return gpsfmBool_(row.active);});
 const mode=String(activity.schedulingMode||'');
 if(override&&gpsfmBool_(override.active)&&(String(override.source||'manual')==='manual'||String(override.source)==='snapshot')){
  if(String(override.status||'draft')==='published'){
   let ids=[];try{ids=JSON.parse(String(override.teacherIdsJson||'[]'));}catch(e){}
   return Array.isArray(ids)?ids.map(String).filter(function(id){return base.indexOf(id)>=0;}):[];
  }
  // Draf manual tidak menimpa pola rutin yang sudah diterbitkan.
  if(mode==='flexible_monthly')return [];
 }
 if(mode==='weekly_routine'||mode==='combined'){
  const routine=gpsfmFindRowByCriteria_('ActivityDutyRoutines',{activityId:String(activity.activityId),weekday:gpsfmWeekdayName_(date)},null,function(row){return gpsfmBool_(row.active);});
  if(routine){const routineStart=gpsfmDateKey_(routine.createdAt);if(routineStart&&date<routineStart)return [];let ids=[];try{ids=JSON.parse(String(routine.teacherIdsJson||'[]'));}catch(e){}return Array.isArray(ids)?ids.map(String).filter(function(id){return base.indexOf(id)>=0;}):[];}
 }
 return [];
}
function gpsfmAttendanceTeacherIds_(activityId,date,activity,baseTeacherIds){
 const currentActivity=activity||gpsfmActivity_(activityId);if(!currentActivity)return [];
 return gpsfmPublishedDutyTeacherIds_(currentActivity,date,baseTeacherIds);
}

/**
 * Ambil hanya baris Attendance untuk satu kegiatan dan tanggal.
 * Pemindaian dilakukan pada dua kolom kunci, lalu baris lengkap dibaca
 * per rentang berurutan agar tidak memindai seluruh tabel yang melebar.
 */
function gpsfmAttendanceRowsForActivityDate_(sheet,activityId,date,headers){
 const lastRow=sheet.getLastRow(),lastCol=sheet.getLastColumn();
 if(lastRow<2||lastCol<1)return {headers:headers||[],cols:{},rows:[]};
 const columnHeaders=headers||sheet.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String);
 const cols={};columnHeaders.forEach(function(h,i){cols[h]=i;});
 ['activityId','attendanceDate','teacherId','status'].forEach(function(h){
  if(!Object.prototype.hasOwnProperty.call(cols,h))throw new Error('Kolom Attendance tidak lengkap: '+h);
 });
 const activityCol=cols.activityId+1,dateCol=cols.attendanceDate+1;
 // Cari baris kegiatan dengan TextFinder, bukan menarik seluruh kolom
 // activityId dan attendanceDate ke memori pada setiap penyimpanan.
 const activityMatches=sheet.getRange(2,activityCol,lastRow-1,1)
  .createTextFinder(String(activityId)).matchEntireCell(true).matchCase(true).findAll();
 const activityRows=activityMatches.map(function(cell){return cell.getRow();}).sort(function(a,b){return a-b;});
 const rowNumbers=[];
 let scanStart=0;
 while(scanStart<activityRows.length){
  let scanEnd=scanStart+1;
  while(scanEnd<activityRows.length&&activityRows[scanEnd]===activityRows[scanEnd-1]+1)scanEnd++;
  const first=activityRows[scanStart],count=scanEnd-scanStart;
  const dateBlock=sheet.getRange(first,dateCol,count,1).getValues();
  dateBlock.forEach(function(values,index){
   if(gpsfmDateKey_(values[0])===String(date))rowNumbers.push(first+index);
  });
  scanStart=scanEnd;
 }
 const rows=[];
 let start=0;
 while(start<rowNumbers.length){
  let end=start+1;
  while(end<rowNumbers.length&&rowNumbers[end]===rowNumbers[end-1]+1)end++;
  const first=rowNumbers[start],count=end-start;
  const block=sheet.getRange(first,1,count,lastCol).getValues();
  block.forEach(function(values,index){rows.push({rowNumber:first+index,values:values});});
  start=end;
 }
 return {headers:columnHeaders,cols:cols,rows:rows};
}

function apiGetActivityTeachers(token, activityId, attendanceDate) {
  const s = gpsfmSession_(token);
  if (s.user.role !== 'superadmin' && s.user.role !== 'supervisor' && s.user.role !== 'admin_administrasi' && !gpsfmIsPJ_(s.user.userId, activityId)) throw new Error('Anda tidak memiliki akses laporan kegiatan ini.');
  if (!gpsfmActivity_(activityId)) throw new Error('Kegiatan tidak aktif atau tidak ditemukan.');
  const rosterIds = attendanceDate ? gpsfmAttendanceTeacherIds_(activityId,attendanceDate) : null;
  const assignedIds = {};
  if(rosterIds){
    // Untuk tanggal tertentu, roster snapshot occurrence adalah sumber kebenaran;
    // jangan menghapus petugas historis hanya karena assignment master berubah.
    rosterIds.forEach(function(id){assignedIds[String(id)]=true;});
  }else{
    gpsfmRows_('ActivityTeachers').forEach(function(a) {
      if(String(a.activityId)===String(activityId)&&gpsfmBool_(a.active))assignedIds[String(a.teacherId)]=true;
    });
  }
  // Keep the order from the Users sheet; do not alphabetically sort attendance teachers.
  return gpsfmRows_('Users').filter(function(u) {
    return assignedIds[String(u.userId)] && gpsfmBool_(u.active) && gpsfmIsParticipantRole_(u.role);
  }).map(function(u) {
    return {userId:String(u.userId),fullName:String(u.fullName)};
  });
}

function apiAssignActivityTeacher(token, activityId, teacherId, assigned) {
  const s = gpsfmSession_(token); gpsfmRequireAdmin_(s);
  // Snapshot histori dibuat di lock tersendiri sebelum assignment berubah.
  // Setelah snapshot pertama terbentuk, pemanggilan bersamaan tidak menimpa riwayat itu.
  gpsfmSnapshotPastOccurrences_(activityId, gpsfmActiveTeacherIds_(activityId));
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const activity = gpsfmFindRowByCriteria_('Activities', {activityId:String(activityId)});
    const teacher = gpsfmFindRowByCriteria_('Users', {userId:String(teacherId)});
    if (!activity || !teacher || !gpsfmBool_(teacher.active) || !gpsfmIsParticipantRole_(teacher.role)) throw new Error('Kegiatan atau akun peserta tidak valid.');
    const old = gpsfmFindRowByCriteria_('ActivityTeachers', {activityId:String(activityId),teacherId:String(teacherId)});
    if (old) gpsfmUpdateRow_('ActivityTeachers',old._row,{active:!!assigned,updatedAt:gpsfmNow_()});
    else if (assigned) gpsfmAppend_('ActivityTeachers',{assignmentId:gpsfmId_(),activityId:activityId,teacherId:teacherId,active:true,assignedAt:gpsfmNow_(),assignedBy:s.user.userId,updatedAt:gpsfmNow_()});
    try { gpsfmAudit_(s.user.userId,assigned?'ASSIGN_ACTIVITY_TEACHER':'UNASSIGN_ACTIVITY_TEACHER','ActivityTeachers',activityId,{teacherId:teacherId}); }
    catch (auditError) { console.error('[GPSFM_AUDIT_FAILED] apiAssignActivityTeacher: '+auditError.message); }
    return {ok:true};
  } finally { lock.releaseLock(); }
}
function apiGetAttendanceForDate(token,activityId,date){
  const s=gpsfmSession_(token);
  date=gpsfmText_(date,10);
  if(s.user.role!=='superadmin'&&!gpsfmIsPJ_(s.user.userId,activityId))throw new Error('Anda bukan PJ untuk kegiatan ini.');
  const activity=gpsfmActivity_(activityId);
  if(!activity)throw new Error('Kegiatan tidak aktif atau tidak ditemukan.');
  if(!gpsfmIsValidAttendanceDate_(date))throw new Error('Tanggal tidak valid.');

  // Bangun daftar guru dari satu pembacaan master, tanpa memanggil API lain
  // yang akan mengulang validasi sesi, aktivitas, dan roster.
  const users=gpsfmRows_('Users'),assignments=gpsfmRows_('ActivityTeachers'),assignedIds={};
  assignments.forEach(function(a){if(String(a.activityId)===String(activityId)&&gpsfmBool_(a.active))assignedIds[String(a.teacherId)]=true;});
  const baseTeacherIds=users.filter(function(u){return assignedIds[String(u.userId)]&&gpsfmBool_(u.active)&&gpsfmIsParticipantRole_(u.role);}).map(function(u){return String(u.userId);});
  const rosterIds=gpsfmAttendanceTeacherIds_(activityId,date,activity,baseTeacherIds),allowed={};
  rosterIds.forEach(function(id){allowed[String(id)]=true;});
  if(!Object.keys(allowed).length)return [];

  const sh=gpsfmSheet_('Attendance'),lastCol=sh.getLastColumn();
  if(sh.getLastRow()<2||lastCol<1)return [];
  const headers=sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String);
  const matched=gpsfmAttendanceRowsForActivityDate_(sh,activityId,date,headers),cols=matched.cols;
  return matched.rows.filter(function(item){return !!allowed[String(item.values[cols.teacherId])];}).map(function(item){
    const row=item.values,teacherId=String(row[cols.teacherId]);
    return {teacherId:teacherId,status:String(row[cols.status]),note:String(Object.prototype.hasOwnProperty.call(cols,'note')?row[cols.note]||'':''),recordedBy:String(Object.prototype.hasOwnProperty.call(cols,'recordedBy')?row[cols.recordedBy]||'':'')};
  });
}

function gpsfmIsValidAttendanceDate_(date) {
  const value = String(date || '');
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return false;
  const year = Number(match[1]), month = Number(match[2]), day = Number(match[3]);
  const check = new Date(Date.UTC(year, month - 1, day));
  return check.getUTCFullYear() === year && check.getUTCMonth() === month - 1 && check.getUTCDate() === day;
}

function gpsfmValidatePJAttendanceMonth_(user, date) {
  if (!gpsfmIsValidAttendanceDate_(date)) throw new Error('Tanggal tidak valid.');
  // Superadmin tetap mengikuti mekanisme penguncian periode yang sudah ada.
  if (String(user.role) === 'superadmin') return;

  // PJ boleh mengisi bulan berjalan, serta bulan sebelumnya sampai tanggal 2
  // pada bulan berjalan (berdasarkan kalender Asia/Jakarta, bukan 48 jam).
  const todayKey = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const currentMonth = todayKey.slice(0, 7);
  const currentDay = Number(todayKey.slice(8, 10));
  const parts = currentMonth.split('-');
  const previousMonth = Utilities.formatDate(
    new Date(Date.UTC(Number(parts[0]), Number(parts[1]) - 2, 1)),
    'UTC',
    'yyyy-MM'
  );
  const attendanceMonth = String(date).slice(0, 7);

  if (attendanceMonth === currentMonth) return;
  if (attendanceMonth === previousMonth && currentDay <= 2) return;

  throw new Error('PJ dapat menginput absensi untuk bulan berjalan dan bulan sebelumnya hanya sampai tanggal 2. Setelah itu, hubungi superadmin untuk periode lain.');
}

function apiSaveAttendanceBatch(token, data) {
  const startedAt=Date.now(),timing={};
  let mark=startedAt;
  const s=gpsfmSession_(token),u=s.user;
  data=data||{};
  const activityId=gpsfmText_(data.activityId,80),date=gpsfmText_(data.attendanceDate,10);
  const entries=Array.isArray(data.entries)?data.entries:[];
  const correctionReason=gpsfmText_(data.correctionReason,300);
  if(u.role!=='superadmin'&&!gpsfmIsPJ_(u.userId,activityId))throw new Error('Anda bukan PJ untuk kegiatan ini.');
  const activity=gpsfmActivity_(activityId);
  if(!activity)throw new Error('Kegiatan tidak aktif atau tidak ditemukan.');
  if(!gpsfmIsValidAttendanceDate_(date))throw new Error('Tanggal tidak valid.');
  gpsfmValidatePJAttendanceMonth_(u,date);
  if(!entries.length||entries.length>200)throw new Error('Pilih minimal satu guru dan maksimal 200 guru untuk disimpan.');
  timing.accessValidationMs=Date.now()-mark;mark=Date.now();

  const period=date.slice(0,7).split('-');
  const p=gpsfmRows_('Periods').find(function(x){return Number(x.year)===Number(period[0])&&Number(x.month)===Number(period[1]);});
  if(p&&String(p.status)==='locked')throw new Error('Periode laporan sudah dikunci.');

  // Baca master Users dan ActivityTeachers satu kali, lalu gunakan untuk
  // validasi akun sekaligus membentuk roster tanggal yang sah.
  const users=gpsfmRows_('Users'),assignments=gpsfmRows_('ActivityTeachers');
  const activeUsers={},userById={};
  users.forEach(function(x){
    const id=String(x.userId);userById[id]=x;
    if(gpsfmBool_(x.active)&&gpsfmIsParticipantRole_(x.role))activeUsers[id]=true;
  });
  const assignedIds={};
  assignments.forEach(function(a){
    if(String(a.activityId)===activityId&&gpsfmBool_(a.active))assignedIds[String(a.teacherId)]=true;
  });
  const baseTeacherIds=users.filter(function(x){return assignedIds[String(x.userId)]&&gpsfmBool_(x.active)&&gpsfmIsParticipantRole_(x.role);}).map(function(x){return String(x.userId);});
  const rosterIds=gpsfmAttendanceTeacherIds_(activityId,date,activity,baseTeacherIds);
  const activityTeachers={};rosterIds.forEach(function(id){activityTeachers[String(id)]=true;});
  timing.masterRosterMs=Date.now()-mark;mark=Date.now();

  const seen={},normalized=[];
  entries.forEach(function(e){
    const teacherId=gpsfmText_(e.teacherId,80),status=gpsfmText_(e.status,20);
    if(!teacherId||seen[teacherId])throw new Error('Daftar guru duplikat atau tidak valid. Muat ulang halaman dan coba lagi.');
    seen[teacherId]=true;
    if(GPSFM_STATUSES.indexOf(status)<0)throw new Error('Status kehadiran tidak valid.');
    if(!activeUsers[teacherId])throw new Error('Salah satu akun guru tidak aktif atau tidak ditemukan.');
    if(!activityTeachers[teacherId])throw new Error('Ada guru yang tidak ditugaskan pada kegiatan ini. Muat ulang daftar guru.');
    normalized.push({teacherId:teacherId,status:status,note:gpsfmText_(e.note,300)});
  });
  if(data.requireCompleteRoster===true){
    if(normalized.length!==rosterIds.length||rosterIds.some(function(id){return !seen[String(id)];}))throw new Error('File Excel harus memuat seluruh guru yang terlibat tepat satu kali. Unduh template terbaru dan periksa kembali isinya.');
  }
  timing.entryValidationMs=Date.now()-mark;mark=Date.now();

  const lock=LockService.getScriptLock();
  const lockRequestedAt=Date.now();
  try{
    lock.waitLock(10000);
    timing.lockWaitMs=Date.now()-lockRequestedAt;mark=Date.now();
    // Re-check inside the same project lock used by period locking; prevents a save racing with a lock operation.
    const lockedPeriod= gpsfmRows_('Periods').find(function(x){return Number(x.year)===Number(period[0])&&Number(x.month)===Number(period[1]);});
    if(lockedPeriod&&String(lockedPeriod.status)==='locked')throw new Error('Periode laporan sudah dikunci. Muat ulang halaman sebelum menyimpan.');
    if(data.requireCompleteRoster===true){
      const currentUsers=gpsfmRows_('Users'),currentAssignments=gpsfmRows_('ActivityTeachers'),currentAssigned={};
      currentAssignments.forEach(function(a){if(String(a.activityId)===activityId&&gpsfmBool_(a.active))currentAssigned[String(a.teacherId)]=true;});
      const currentBase=currentUsers.filter(function(x){return currentAssigned[String(x.userId)]&&gpsfmBool_(x.active)&&gpsfmIsParticipantRole_(x.role);}).map(function(x){return String(x.userId);});
      const currentRoster=gpsfmAttendanceTeacherIds_(activityId,date,activity,currentBase),currentRosterMap={};
      currentRoster.forEach(function(id){currentRosterMap[String(id)]=true;});
      if(normalized.length!==currentRoster.length||normalized.some(function(entry){return !currentRosterMap[entry.teacherId];}))throw new Error('Daftar guru kegiatan berubah saat file diproses. Unduh template terbaru dan ulangi pemeriksaan.');
    }
    const attendanceSheet=gpsfmSheet_('Attendance');
    const attendanceHeaders=attendanceSheet.getRange(1,1,1,attendanceSheet.getLastColumn()).getDisplayValues()[0].map(String);
    const attendanceCols={};attendanceHeaders.forEach(function(h,i){attendanceCols[h]=i;});
    ['attendanceId','activityId','teacherId','attendanceDate','status','note','recordedBy','createdAt','updatedAt'].forEach(function(h){
      if(!Object.prototype.hasOwnProperty.call(attendanceCols,h))throw new Error('Kolom Attendance tidak lengkap: '+h);
    });
    const matched=gpsfmAttendanceRowsForActivityDate_(attendanceSheet,activityId,date,attendanceHeaders);
    const existingByTeacher={};
    matched.rows.forEach(function(item){
      const teacherKey=String(item.values[attendanceCols.teacherId]);
      if(!Object.prototype.hasOwnProperty.call(existingByTeacher,teacherKey))existingByTeacher[teacherKey]=item;
    });
    if(data.rejectExisting===true){
      const duplicateIds=normalized.filter(function(entry){return !!existingByTeacher[entry.teacherId];}).map(function(entry){return entry.teacherId;});
      if(duplicateIds.length){
        const duplicateNames=duplicateIds.map(function(id){return userById[id]?String(userById[id].fullName):id;});
        throw new Error('Impor dibatalkan. Absensi sudah tercatat untuk: '+duplicateNames.join(', ')+'. Tidak ada data yang diubah. Untuk mengubah catatan, gunakan Input Absensi Langsung pada halaman ini; aplikasi akan meminta alasan koreksi.');
      }
    }
    timing.attendanceLookupMs=Date.now()-mark;mark=Date.now();

    const now=gpsfmNow_(),updateRows=[],insertRows=[],auditRows=[];
    const auditSheet=gpsfmSheet_('AuditLogs');
    const auditHeaders=auditSheet.getRange(1,1,1,auditSheet.getLastColumn()).getDisplayValues()[0];
    function makeAudit(action,entityId,status){
      const obj={logId:gpsfmId_(),actorId:u.userId,action:action,entityType:'Attendance',entityId:entityId,details:JSON.stringify({status:status,date:date,bulk:true,correctionReason:correctionReason||''}),createdAt:now};
      auditRows.push(auditHeaders.map(function(h){return Object.prototype.hasOwnProperty.call(obj,h)?obj[h]:'';}));
    }
    normalized.forEach(function(e){
      const old=existingByTeacher[e.teacherId];
      if(old){
        const row=old.values.slice();
        row[attendanceCols.status]=e.status;row[attendanceCols.note]=e.note;
        row[attendanceCols.recordedBy]=u.userId;row[attendanceCols.updatedAt]=now;
        updateRows.push({rowNumber:old.rowNumber,values:row});
        makeAudit('UPDATE_ATTENDANCE',String(row[attendanceCols.attendanceId]),e.status);
      }else{
        const id=gpsfmId_(),obj={attendanceId:id,activityId:activityId,teacherId:e.teacherId,attendanceDate:date,status:e.status,note:e.note,recordedBy:u.userId,createdAt:now,updatedAt:now};
        insertRows.push(attendanceHeaders.map(function(h){return Object.prototype.hasOwnProperty.call(obj,h)?obj[h]:'';}));
        makeAudit('CREATE_ATTENDANCE',id,e.status);
      }
    });
    if(updateRows.length&&!correctionReason)throw new Error('Ada absensi yang sudah tersimpan. Untuk mengubahnya, PJ wajib mengisi alasan koreksi terlebih dahulu.');
    updateRows.sort(function(a,b){return a.rowNumber-b.rowNumber;});
    let runStart=0;
    while(runStart<updateRows.length){
      let runEnd=runStart+1;
      while(runEnd<updateRows.length&&updateRows[runEnd].rowNumber===updateRows[runEnd-1].rowNumber+1)runEnd++;
      const chunk=updateRows.slice(runStart,runEnd);
      attendanceSheet.getRange(chunk[0].rowNumber,1,chunk.length,attendanceHeaders.length).setValues(chunk.map(function(x){return x.values;}));
      runStart=runEnd;
    }
    if(insertRows.length)attendanceSheet.getRange(attendanceSheet.getLastRow()+1,1,insertRows.length,attendanceHeaders.length).setValues(insertRows);
    if(auditRows.length)auditSheet.getRange(auditSheet.getLastRow()+1,1,auditRows.length,auditHeaders.length).setValues(auditRows);
    timing.writeAttendanceMs=Date.now()-mark;
  }catch(error){
    timing.totalMs=Date.now()-startedAt;
    console.error('[GPSFM_ATTENDANCE_FAILED] '+JSON.stringify({entryCount:normalized.length,timing:timing,error:String(error&&error.message||error)}));
    throw error;
  }finally{
    if(lock.hasLock())lock.releaseLock();
  }
  timing.totalMs=Date.now()-startedAt;
  console.log('[GPSFM_ATTENDANCE_TIMING] '+JSON.stringify({entryCount:normalized.length,timing:timing}));
  return {ok:true,saved:normalized.length};
}

function apiSaveAttendance(token, data) {
  const s = gpsfmSession_(token), u = s.user;
  data = data || {};
  const activityId = gpsfmText_(data.activityId,80), teacherId = gpsfmText_(data.teacherId,80);
  const date = gpsfmText_(data.attendanceDate,10), status = gpsfmText_(data.status,20), correctionReason = gpsfmText_(data.correctionReason,300);
  if (u.role !== 'superadmin' && !gpsfmIsPJ_(u.userId,activityId)) throw new Error('Anda bukan PJ untuk kegiatan ini.');
  if (!gpsfmActivity_(activityId)) throw new Error('Kegiatan tidak aktif atau tidak ditemukan.');
  const teacher = gpsfmRows_('Users').find(function(x) { return String(x.userId) === teacherId && gpsfmBool_(x.active) && gpsfmIsParticipantRole_(x.role); });
  if (!teacher) throw new Error('Peserta kegiatan tidak ditemukan atau tidak aktif.');
  if (gpsfmAttendanceTeacherIds_(activityId,date).indexOf(teacherId)<0) throw new Error('Guru tersebut tidak termasuk petugas yang diterbitkan untuk tanggal ini.');
  if (!gpsfmIsValidAttendanceDate_(date)) throw new Error('Tanggal tidak valid.');
  gpsfmValidatePJAttendanceMonth_(u, date);
  if (GPSFM_STATUSES.indexOf(status) < 0) throw new Error('Status kehadiran tidak valid.');
  const period = date.slice(0,7).split('-'), p = gpsfmRows_('Periods').find(function(x) { return Number(x.year) === Number(period[0]) && Number(x.month) === Number(period[1]); });
  if (p && String(p.status) === 'locked') throw new Error('Periode laporan sudah dikunci.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    // Re-check period after obtaining the same lock used by apiSetPeriodLock.
    const lockedPeriod = gpsfmRows_('Periods').find(function(x) { return Number(x.year) === Number(period[0]) && Number(x.month) === Number(period[1]); });
    if (lockedPeriod && String(lockedPeriod.status) === 'locked') throw new Error('Periode laporan sudah dikunci. Muat ulang halaman sebelum menyimpan.');
    const old = gpsfmFindRowByCriteria_('Attendance', {activityId:activityId,teacherId:teacherId,attendanceDate:date}, {attendanceDate:'date'});
    const now = gpsfmNow_();
    if (old) {
      if(!correctionReason)throw new Error('Absensi sudah tersimpan. Alasan koreksi wajib diisi sebelum mengubah data.');
      gpsfmUpdateRow_('Attendance',old._row,{status:status,note:gpsfmText_(data.note,300),recordedBy:u.userId,updatedAt:now});
      gpsfmAudit_(u.userId,'UPDATE_ATTENDANCE','Attendance',old.attendanceId,{status:status,date:date,correctionReason:correctionReason});
    } else {
      const id = gpsfmId_();
      gpsfmAppend_('Attendance',{attendanceId:id,activityId:activityId,teacherId:teacherId,attendanceDate:date,status:status,note:gpsfmText_(data.note,300),recordedBy:u.userId,createdAt:now,updatedAt:now});
      gpsfmAudit_(u.userId,'CREATE_ATTENDANCE','Attendance',id,{status:status,date:date});
    }
  } finally { lock.releaseLock(); }
  return {ok:true};
}


/* Target absensi mingguan dan pengecualian pertemuan. Semua pemeriksaan akses di server. */
function gpsfmParseScheduleDays_(schedule) {
  const raw=String(schedule||'').toLowerCase().replace(/[–—]/g,'-'), days=['Senin','Selasa','Rabu','Kamis','Jumat','Sabtu','Minggu'];
  if(raw.indexOf('setiap hari')>=0)return days;
  if(raw.indexOf('senin-jumat')>=0)return days.slice(0,5);
  return days.filter(function(day){return new RegExp('(^|[^a-z])'+day.toLowerCase()+'([^a-z]|$)').test(raw);});
}
function gpsfmDateFromKey_(key){const p=String(key).split('-').map(Number);return new Date(Date.UTC(p[0],p[1]-1,p[2],12,0,0));}
function gpsfmDateKeyUTC_(d){return d.getUTCFullYear()+'-'+('0'+(d.getUTCMonth()+1)).slice(-2)+'-'+('0'+d.getUTCDate()).slice(-2);}
function gpsfmWeekdayName_(key){return ['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'][gpsfmDateFromKey_(key).getUTCDay()];}
function gpsfmEnsureActivityDutySheets_(){
 const ss=gpsfmDb_();
 let schedules=ss.getSheetByName('ActivityDutySchedules'),routines=ss.getSheetByName('ActivityDutyRoutines');
 function hasActiveColumn(sheet){
  if(!sheet)return false;
  return sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0].map(String).indexOf('active')>=0;
 }
 if(schedules&&routines&&hasActiveColumn(schedules))return {schedules:schedules,routines:routines};
 return gpsfmWithScriptLock_(function(){
  schedules=ss.getSheetByName('ActivityDutySchedules');
  if(!schedules){
   schedules=ss.insertSheet('ActivityDutySchedules');
   schedules.getRange(1,1,1,12).setValues([['scheduleId','activityId','dutyDate','teacherIdsJson','status','source','notes','createdBy','createdAt','updatedBy','updatedAt','active']]);
   schedules.setFrozenRows(1);
  }else if(!hasActiveColumn(schedules)){
   // Jadwal lama tidak memiliki kolom active; seluruh baris yang sudah ada
   // dianggap aktif agar migrasi tidak menghilangkan penugasan yang tersimpan.
   const activeColumn=schedules.getLastColumn()+1,lastRow=schedules.getLastRow();
   schedules.getRange(1,activeColumn).setValue('active');
   if(lastRow>1)schedules.getRange(2,activeColumn,lastRow-1,1).setValues(Array.from({length:lastRow-1},function(){return [true];}));
  }
  routines=ss.getSheetByName('ActivityDutyRoutines');
  if(!routines){
   routines=ss.insertSheet('ActivityDutyRoutines');
   routines.getRange(1,1,1,9).setValues([['routineId','activityId','weekday','teacherIdsJson','active','createdBy','createdAt','updatedBy','updatedAt']]);
   routines.setFrozenRows(1);
  }
  return {schedules:schedules,routines:routines};
 },10000,false);
}
function gpsfmActivityDutyContext_(token,activityId){
 const s=gpsfmSession_(token),activity=gpsfmActivity_(activityId);
 if(!activity)throw new Error('Kegiatan tidak aktif atau tidak ditemukan.');
 if(['flexible_monthly','weekly_routine','combined'].indexOf(String(activity.schedulingMode||'regular'))<0)throw new Error('Kegiatan ini masih menggunakan pola Reguler.');
 if(String(s.user.role)!=='superadmin'&&!gpsfmIsPJ_(s.user.userId,activityId))throw new Error('Anda bukan PJ untuk kegiatan ini.');
 return {session:s,activity:activity,mode:String(activity.schedulingMode||'regular')};
}
function gpsfmActivityDutyTeacherIds_(activityId,teacherIds){
 const allowed={};gpsfmActiveTeacherIds_(activityId).forEach(function(id){allowed[String(id)]=true;});
 if(!Array.isArray(teacherIds)||teacherIds.length>100)throw new Error('Daftar petugas tidak valid.');
 const unique=[];
 teacherIds.forEach(function(value){
  const id=String(value||'');
  if(!id||!allowed[id])throw new Error('Petugas harus dipilih dari guru yang terdaftar aktif pada kegiatan ini.');
  if(unique.indexOf(id)<0)unique.push(id);
 });
 if(!unique.length)throw new Error('Pilih minimal satu petugas.');
 return unique;
}
function gpsfmActivityDutyMonthParts_(month){
 const match=String(month||'').match(/^(\d{4})-(\d{2})$/);
 if(!match||Number(match[2])<1||Number(match[2])>12||Number(match[1])<2020||Number(match[1])>2100)throw new Error('Bulan jadwal tidak valid.');
 return {year:Number(match[1]),month:Number(match[2]),prefix:match[1]+'-'+match[2]};
}
function apiGetActivityDutyMonth(token,activityId,month){
 const ctx=gpsfmActivityDutyContext_(token,activityId),parts=gpsfmActivityDutyMonthParts_(month);
 gpsfmEnsureActivityDutySheets_();
 const scheduledDays=gpsfmParseScheduleDays_(ctx.activity.schedule),teachers=[];
 const userMap={};gpsfmRows_('Users').forEach(function(u){if(gpsfmBool_(u.active))userMap[String(u.userId)]=u;});
 gpsfmActiveTeacherIds_(activityId).forEach(function(id){const u=userMap[id];if(u)teachers.push({userId:id,fullName:String(u.fullName||u.username||id)});});
 const routines={};
 gpsfmRows_('ActivityDutyRoutines').forEach(function(r){
  if(String(r.activityId)!==String(activityId)||!gpsfmBool_(r.active))return;
  let ids=[];try{ids=JSON.parse(String(r.teacherIdsJson||'[]'));}catch(e){}
  routines[String(r.weekday)]={teacherIds:Array.isArray(ids)?ids.map(String):[],updatedAt:String(r.updatedAt||'')};
 });
 const overrides={};
 gpsfmRows_('ActivityDutySchedules').forEach(function(r){
  if(String(r.activityId)!==String(activityId)||!gpsfmBool_(r.active)||gpsfmDateKey_(r.dutyDate).slice(0,7)!==parts.prefix)return;
  let ids=[];try{ids=JSON.parse(String(r.teacherIdsJson||'[]'));}catch(e){}
  const dateKey=gpsfmDateKey_(r.dutyDate);
  // Selaraskan dengan resolver penyimpanan yang memilih baris aktif pertama.
  if(Object.prototype.hasOwnProperty.call(overrides,dateKey))return;
  overrides[dateKey]={teacherIds:Array.isArray(ids)?ids.map(String):[],status:String(r.status||'draft'),source:String(r.source||'manual'),notes:String(r.notes||''),updatedAt:String(r.updatedAt||'')};
 });
 const lastDay=new Date(Date.UTC(parts.year,parts.month,0)).getUTCDate(),days=[];
 for(let day=1;day<=lastDay;day++){
  const date=parts.prefix+'-'+('0'+day).slice(-2),weekday=gpsfmWeekdayName_(date),scheduled=scheduledDays.indexOf(weekday)>=0;
  const override=overrides[date],routine=routines[weekday];
  let teacherIds=[],source='none',status='empty',notes='';
  if(scheduled&&override&&(override.source==='manual'||override.source==='snapshot')){
   teacherIds=override.teacherIds;source='manual';status=override.status;notes=override.notes;
  }else if(scheduled&&routine){
   teacherIds=routine.teacherIds;source='routine';status='published';
  }else if(scheduled&&override){
   teacherIds=override.teacherIds;source=override.source;status=override.status;notes=override.notes;
  }
  days.push({date:date,weekday:weekday,scheduled:scheduled,teacherIds:teacherIds,source:source,status:status,notes:notes,updatedAt:override?override.updatedAt:(routine?routine.updatedAt:'')});
 }
 return {activityId:String(activityId),activityName:String(ctx.activity.name||''),mode:ctx.mode,month:parts.prefix,scheduledDays:scheduledDays,teachers:teachers,routines:routines,days:days};
}
function apiSaveActivityDutyDate(token,data){
 data=data||{};
 const activityId=gpsfmText_(data.activityId,80),date=gpsfmText_(data.dutyDate,10),ctx=gpsfmActivityDutyContext_(token,activityId);
 if(!gpsfmIsValidAttendanceDate_(date))throw new Error('Tanggal tidak valid.');
 if(gpsfmParseScheduleDays_(ctx.activity.schedule).indexOf(gpsfmWeekdayName_(date))<0)throw new Error('Tanggal ini bukan hari kegiatan yang ditetapkan.');
 const useRoutine=data.useRoutine===true;
 if(useRoutine&&['weekly_routine','combined'].indexOf(ctx.mode)<0)throw new Error('Kegiatan ini tidak menggunakan jadwal rutin.');
 const ids=useRoutine?[]:gpsfmActivityDutyTeacherIds_(activityId,data.teacherIds||[]);
 const status=String(data.status||'published');
 if(!useRoutine&&['draft','published'].indexOf(status)<0)throw new Error('Status jadwal tidak valid.');
 gpsfmEnsureActivityDutySheets_();
 const lock=LockService.getScriptLock();lock.waitLock(30000);
 try{
  const activeOld=gpsfmFindRowByCriteria_('ActivityDutySchedules',{activityId:activityId,dutyDate:date},{dutyDate:'date'},function(row){return gpsfmBool_(row.active);});
  const old=activeOld||gpsfmFindRowByCriteria_('ActivityDutySchedules',{activityId:activityId,dutyDate:date},{dutyDate:'date'}),now=gpsfmNow_();
  if(useRoutine){
   if(old)gpsfmUpdateRow_('ActivityDutySchedules',old._row,{active:false,updatedBy:ctx.session.user.userId,updatedAt:now});
  }else if(old){
   gpsfmUpdateRow_('ActivityDutySchedules',old._row,{teacherIdsJson:JSON.stringify(ids),status:status,source:'manual',notes:gpsfmText_(data.notes,300),active:true,updatedBy:ctx.session.user.userId,updatedAt:now});
  }else{
   gpsfmAppend_('ActivityDutySchedules',{scheduleId:gpsfmId_(),activityId:activityId,dutyDate:date,teacherIdsJson:JSON.stringify(ids),status:status,source:'manual',notes:gpsfmText_(data.notes,300),active:true,createdBy:ctx.session.user.userId,createdAt:now,updatedBy:ctx.session.user.userId,updatedAt:now});
  }
  gpsfmAudit_(ctx.session.user.userId,useRoutine?'RESET_ACTIVITY_DUTY_TO_ROUTINE':'SAVE_ACTIVITY_DUTY_DATE','ActivityDutySchedules',activityId,{date:date,teacherIds:ids,status:status,useRoutine:useRoutine});
 }finally{lock.releaseLock();}
 return {ok:true};
}
function gpsfmPreparePastActivityDutyRoutineSnapshot_(activity,weekday,teacherIds,actorId,routineStartDate){
 if(!Array.isArray(teacherIds)||!teacherIds.length)return {count:0,updates:[],pending:[]};
 const today=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd');
 const startKey=gpsfmDateKey_(routineStartDate)||gpsfmDateKey_(activity.createdAt)||today;
 const start=gpsfmDateFromKey_(startKey),end=gpsfmDateFromKey_(today),earliest=new Date(end.getTime());
 earliest.setUTCDate(earliest.getUTCDate()-730);
 const cursor=start<earliest?earliest:start;
 cursor.setUTCHours(12,0,0,0);
 const scheduledDays=gpsfmParseScheduleDays_(activity.schedule);
 const sh=gpsfmSheet_('ActivityDutySchedules'),lastRow=sh.getLastRow(),lastCol=sh.getLastColumn();
 const headers=sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String),cols={};
 headers.forEach(function(header,index){cols[header]=index;});
 const values=lastRow>1?sh.getRange(2,1,lastRow-1,lastCol).getValues():[];
 const byDate={};
 values.forEach(function(row,index){
  if(String(row[cols.activityId])!==String(activity.activityId))return;
  const date=gpsfmDateKey_(row[cols.dutyDate]);
  if(!date)return;
  const current=byDate[date],currentActive=current&&gpsfmBool_(current.values[cols.active]),rowActive=gpsfmBool_(row[cols.active]);
  if(!current||(!currentActive&&rowActive))byDate[date]={rowNumber:index+2,values:row};
 });
 const pending=[],updates=[],now=gpsfmNow_();let count=0;
 while(cursor<=end){
  const date=gpsfmDateKeyUTC_(cursor);
  if(gpsfmWeekdayName_(date)===weekday&&scheduledDays.indexOf(weekday)>=0){
   const existing=byDate[date];
   if(!existing||!gpsfmBool_(existing.values[cols.active])){
    const record={scheduleId:existing?String(existing.values[cols.scheduleId]||gpsfmId_()):gpsfmId_(),activityId:String(activity.activityId),dutyDate:date,teacherIdsJson:JSON.stringify(teacherIds.map(String)),status:'published',source:'snapshot',notes:'Snapshot pola rutin sebelum perubahan',active:true,createdBy:existing&&existing.values[cols.createdBy]?existing.values[cols.createdBy]:actorId,createdAt:existing&&existing.values[cols.createdAt]?existing.values[cols.createdAt]:now,updatedBy:actorId,updatedAt:now};
    const rowValues=existing?existing.values.slice():null;
    if(rowValues){
     Object.keys(record).forEach(function(key){if(Object.prototype.hasOwnProperty.call(cols,key))rowValues[cols[key]]=record[key];});
     updates.push({rowNumber:existing.rowNumber,values:rowValues});
    }else pending.push(headers.map(function(header){return Object.prototype.hasOwnProperty.call(record,header)?record[header]:'';}));
    count++;
   }
  }
  cursor.setUTCDate(cursor.getUTCDate()+1);
 }
 return {count:count,updates:updates,pending:pending,headers:headers.length};
}
function gpsfmApplyPastActivityDutyRoutineSnapshot_(plan){
 if(!plan||!plan.count)return 0;
 const sh=gpsfmSheet_('ActivityDutySchedules'),updates=plan.updates||[];
 updates.sort(function(a,b){return a.rowNumber-b.rowNumber;});
 let index=0;
 while(index<updates.length){
  let endIndex=index+1;
  while(endIndex<updates.length&&updates[endIndex].rowNumber===updates[endIndex-1].rowNumber+1)endIndex++;
  const chunk=updates.slice(index,endIndex);
  sh.getRange(chunk[0].rowNumber,1,chunk.length,plan.headers).setValues(chunk.map(function(item){return item.values;}));
  index=endIndex;
 }
 const pending=plan.pending||[];
 if(pending.length)sh.getRange(sh.getLastRow()+1,1,pending.length,plan.headers).setValues(pending);
 return plan.count;
}
function apiSaveActivityDutyRoutine(token,data){
 data=data||{};
 const activityId=gpsfmText_(data.activityId,80),weekday=gpsfmText_(data.weekday,20),ctx=gpsfmActivityDutyContext_(token,activityId);
 if(['weekly_routine','combined'].indexOf(ctx.mode)<0)throw new Error('Pola rutin hanya tersedia untuk kegiatan Rutin Mingguan atau Kombinasi.');
 if(gpsfmParseScheduleDays_(ctx.activity.schedule).indexOf(weekday)<0)throw new Error('Hari tersebut tidak termasuk hari kegiatan.');
 const ids=gpsfmActivityDutyTeacherIds_(activityId,data.teacherIds||[]);
 gpsfmEnsureActivityDutySheets_();
 // Baca kondisi lama dan siapkan snapshot sebelum mengambil lock global.
 // Perhitungan tanggal (hingga 730 hari) tidak lagi menahan lock.
 const current=gpsfmFindRowByCriteria_('ActivityDutyRoutines',{activityId:activityId,weekday:weekday},null,function(row){return gpsfmBool_(row.active);});
 const prior=current||gpsfmFindRowByCriteria_('ActivityDutyRoutines',{activityId:activityId,weekday:weekday});
 const snapshotPlan=current?gpsfmPreparePastActivityDutyRoutineSnapshot_(ctx.activity,weekday,JSON.parse(String(current.teacherIdsJson||'[]')),ctx.session.user.userId,current.createdAt):{count:0,updates:[],pending:[],headers:gpsfmSheet_('ActivityDutySchedules').getLastColumn()};
 const lock=LockService.getScriptLock();
 lock.waitLock(30000);
 try{
  // Re-read record under lock to avoid duplicate routine rows on concurrent saves.
  const old=gpsfmFindRowByCriteria_('ActivityDutyRoutines',{activityId:activityId,weekday:weekday},null,function(row){return gpsfmBool_(row.active);});
  const inactive=old?null:gpsfmFindRowByCriteria_('ActivityDutyRoutines',{activityId:activityId,weekday:weekday});
  const snapshotCount=gpsfmApplyPastActivityDutyRoutineSnapshot_(snapshotPlan);
  const now=gpsfmNow_();
  if(old)gpsfmUpdateRow_('ActivityDutyRoutines',old._row,{teacherIdsJson:JSON.stringify(ids),active:true,updatedBy:ctx.session.user.userId,updatedAt:now});
  else if(inactive)gpsfmUpdateRow_('ActivityDutyRoutines',inactive._row,{teacherIdsJson:JSON.stringify(ids),active:true,updatedBy:ctx.session.user.userId,updatedAt:now});
  else gpsfmAppend_('ActivityDutyRoutines',{routineId:gpsfmId_(),activityId:activityId,weekday:weekday,teacherIdsJson:JSON.stringify(ids),active:true,createdBy:ctx.session.user.userId,createdAt:now,updatedBy:ctx.session.user.userId,updatedAt:now});
  gpsfmAudit_(ctx.session.user.userId,'SAVE_ACTIVITY_DUTY_ROUTINE','ActivityDutyRoutines',activityId,{weekday:weekday,teacherIds:ids,pastDatesSnapshotted:snapshotCount});
 }finally{lock.releaseLock();}
 return {ok:true};
}
function gpsfmEnsureOccurrenceSheet_(lockAlreadyHeld){
 const ss=gpsfmDb_();
 let sh=ss.getSheetByName('ActivityOccurrences');
 if(sh)return sh;
 return gpsfmWithScriptLock_(function(){
  sh=ss.getSheetByName('ActivityOccurrences');
  if(!sh){
   sh=ss.insertSheet('ActivityOccurrences');
   sh.getRange(1,1,1,9).setValues([['occurrenceId','activityId','occurrenceDate','status','reason','teacherIdsJson','updatedBy','updatedAt','createdAt']]);
   sh.setFrozenRows(1);
  }
  return sh;
 },10000,!!lockAlreadyHeld);
}
function gpsfmGetOccurrence_(activityId,date,lockAlreadyHeld){
 gpsfmEnsureOccurrenceSheet_(!!lockAlreadyHeld);
 return gpsfmFindRowByCriteria_('ActivityOccurrences', {activityId:String(activityId),occurrenceDate:String(date)}, {occurrenceDate:'date'});
}
function gpsfmSaveOccurrence_(activityId,date,status,reason,actorId,teacherIds,lockAlreadyHeld){
 const lock=lockAlreadyHeld?null:LockService.getScriptLock();
 if(lock)lock.waitLock(10000);
 try{
  const old=gpsfmGetOccurrence_(activityId,date,true),now=gpsfmNow_(),values={activityId:String(activityId),occurrenceDate:String(date),status:status,reason:reason||'',teacherIdsJson:JSON.stringify(teacherIds||[]),updatedBy:actorId||'',updatedAt:now};
  if(old)gpsfmUpdateRow_('ActivityOccurrences',old._row,values);
  else gpsfmAppend_('ActivityOccurrences',{occurrenceId:gpsfmId_(),activityId:String(activityId),occurrenceDate:String(date),status:status,reason:reason||'',teacherIdsJson:JSON.stringify(teacherIds||[]),updatedBy:actorId||'',updatedAt:now,createdAt:now});
 } finally {if(lock)lock.releaseLock();}
 return gpsfmGetOccurrence_(activityId,date,!!lockAlreadyHeld);
}
function gpsfmActiveTeacherIds_(activityId){
 const active={};gpsfmRows_('ActivityTeachers').filter(function(a){return String(a.activityId)===String(activityId)&&gpsfmBool_(a.active);}).forEach(function(a){active[String(a.teacherId)]=true;});
 return gpsfmRows_('Users').filter(function(u){return active[String(u.userId)]&&gpsfmBool_(u.active)&&gpsfmIsParticipantRole_(u.role);}).map(function(u){return String(u.userId);});
}
function gpsfmSnapshotPastOccurrences_(activityId,teacherIds,lockAlreadyHeld){
  const a=gpsfmRows_('Activities').find(function(x){return String(x.activityId)===String(activityId);});
  if(!a)return;
  const days=gpsfmParseScheduleDays_(a.schedule);
  if(!days.length)return;
  const today=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd');
  const startRaw=gpsfmDateKey_(a.createdAt)||today;
  const end=gpsfmDateFromKey_(today),start=gpsfmDateFromKey_(startRaw),earliest=new Date(end.getTime());
  earliest.setUTCDate(earliest.getUTCDate()-730);
  const cursor=start<earliest?earliest:start;
  cursor.setUTCHours(12,0,0,0);
  const candidateDates=[];
  while(cursor<end){
    const date=gpsfmDateKeyUTC_(cursor);
    if(days.indexOf(gpsfmWeekdayName_(date))>=0)candidateDates.push(date);
    cursor.setUTCDate(cursor.getUTCDate()+1);
  }
  gpsfmEnsureOccurrenceSheet_(!!lockAlreadyHeld);
  const lock=lockAlreadyHeld?null:LockService.getScriptLock();
  if(lock)lock.waitLock(10000);
  try {
    const sh=gpsfmSheet_('ActivityOccurrences');
    const lastRow=sh.getLastRow(),lastCol=sh.getLastColumn();
    const headers=sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(String),cols={};
    headers.forEach(function(h,i){cols[h]=i;});
    const existing={};
    if(lastRow>1){
      sh.getRange(2,1,lastRow-1,lastCol).getValues().forEach(function(row){
        existing[String(row[cols.activityId])+'|'+gpsfmDateKey_(row[cols.occurrenceDate])]=true;
      });
    }
    const now=gpsfmNow_(),pending=[];
    candidateDates.forEach(function(date){
      const key=String(activityId)+'|'+date;
      if(existing[key])return;
      // Snapshot harus mengikuti jadwal petugas yang benar-benar diterbitkan
      // untuk tanggal tersebut, bukan roster master saat ini. Ini menjaga
      // penugasan historis ketika ActivityTeachers berubah.
      const publishedIds=gpsfmPublishedDutyTeacherIds_(a,date,teacherIds);
      if(!publishedIds.length)return;
      const obj={occurrenceId:gpsfmId_(),activityId:String(activityId),occurrenceDate:date,status:'scheduled',reason:'',teacherIdsJson:JSON.stringify(publishedIds),updatedBy:'',updatedAt:now,createdAt:now};
      pending.push(headers.map(function(h){return Object.prototype.hasOwnProperty.call(obj,h)?obj[h]:'';}));
      existing[key]=true;
    });
    if(pending.length)sh.getRange(sh.getLastRow()+1,1,pending.length,headers.length).setValues(pending);
  } finally { if(lock)lock.releaseLock(); }
}

function gpsfmOccurrenceTeacherIds_(o,id){
 if(o&&o.teacherIdsJson){try{const ids=JSON.parse(String(o.teacherIdsJson));if(Array.isArray(ids))return ids.map(String);}catch(e){}}
 return gpsfmActiveTeacherIds_(id);
}
function gpsfmScheduleStartMinutes_(schedule){
  const match=String(schedule||'').match(/(?:^|[^0-9])([0-9]{1,2})[.:]([0-9]{2})(?![0-9])/);
  if(!match)return null;
  const hour=Number(match[1]),minute=Number(match[2]);
  if(hour>23||minute>59)return null;
  return hour*60+minute;
}
function gpsfmScheduledDueKey_(schedule,date){
  const mins=gpsfmScheduleStartMinutes_(schedule);
  if(mins===null)return date+' 00:00';
  return date+' '+('0'+Math.floor(mins/60)).slice(-2)+':'+('0'+(mins%60)).slice(-2);
}
function apiGetAttendanceTargets(token){
  const s=gpsfmSession_(token),admin=String(s.user.role)==='superadmin',today=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd'),end=gpsfmDateFromKey_(today);
  // Baca daftar PJ sekali, lalu gunakan indeks agar tidak membaca seluruh sheet ActivityPJ
  // berulang kali untuk setiap kegiatan.
  const pjRows=admin?[]:gpsfmRows_('ActivityPJ'),pjActivityIds={};
  if(!admin)pjRows.forEach(function(row){if(gpsfmBool_(row.active)&&String(row.userId)===String(s.user.userId))pjActivityIds[String(row.activityId)]=true;});
  const activities=gpsfmRows_('Activities').filter(function(a){return gpsfmBool_(a.active)&&(admin||!!pjActivityIds[String(a.activityId)]);}),attendance=gpsfmRowsByDatePrefix_('Attendance','attendanceDate',today.slice(0,7));
  // Target ditentukan per kegiatan dan tanggal jadwal, bukan per guru.
  // Satu catatan absensi apa pun untuk kegiatan/tanggal tersebut menandakan target sudah diisi.
  const attendanceDates={};
  attendance.forEach(function(row){
    const key=String(row.activityId)+'|'+gpsfmDateKey_(row.attendanceDate);
    attendanceDates[key]=true;
  });
  // Indeks occurrence dibangun sekali; jangan baca seluruh ActivityOccurrences untuk tiap tanggal.
  // Jika ada duplikat lama, pertahankan perilaku lama: gunakan baris pertama yang cocok.
  gpsfmEnsureOccurrenceSheet_();
  const occurrenceByKey={};
  gpsfmRowsByDatePrefix_('ActivityOccurrences','occurrenceDate',today.slice(0,7)).forEach(function(row){
    const key=String(row.activityId)+'|'+gpsfmDateKey_(row.occurrenceDate);
    if(!Object.prototype.hasOwnProperty.call(occurrenceByKey,key))occurrenceByKey[key]=row;
  });
  const nowJakarta=Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd HH:mm');
  const result=[];
  activities.forEach(function(a){
    const days=gpsfmParseScheduleDays_(a.schedule);if(!days.length)return;
    const monthStart=gpsfmDateFromKey_(today.slice(0,7)+'-01');
    // Target selalu menelusuri seluruh jadwal sejak tanggal 1 bulan berjalan,
    // tanpa membatasi rentang berdasarkan createdAt kegiatan.
    const cursor=monthStart;cursor.setUTCHours(12,0,0,0);const occurrences=[];
    while(cursor<=end){
      const date=gpsfmDateKeyUTC_(cursor);
      if(days.indexOf(gpsfmWeekdayName_(date))>=0){
        const due=gpsfmScheduledDueKey_(a.schedule,date),hasClock=gpsfmScheduleStartMinutes_(a.schedule)!==null;
        const isDue=hasClock?nowJakarta>=due:date<today;
        if(isDue){
          const occurrenceKey=String(a.activityId)+'|'+date;
          let o=occurrenceByKey[occurrenceKey];
          if(!o){
            o=gpsfmSaveOccurrence_(a.activityId,date,'scheduled','', '',[]);
            occurrenceByKey[occurrenceKey]=o;
          }
          if(['holiday','cancelled'].indexOf(String(o.status||'scheduled'))<0){
            let rosterReady=true;
            if(String(a.schedulingMode||'regular')!=='regular'){
              const roster=gpsfmAttendanceTeacherIds_(a.activityId,date);
              rosterReady=roster.length>0;
              if(rosterReady&&(!String(o.teacherIdsJson||'').trim()||String(o.teacherIdsJson)==='[]'))o=gpsfmSaveOccurrence_(a.activityId,date,String(o.status||'scheduled'),String(o.reason||''),'',roster);
            }
            if(rosterReady&&!attendanceDates[occurrenceKey])occurrences.push({activityId:String(a.activityId),activityName:String(a.name),schedule:String(a.schedule||''),date:date,weekday:gpsfmWeekdayName_(date),missingCount:1,status:String(o.status||'scheduled'),reason:String(o.reason||'')});
          }
        }
      }
      cursor.setUTCDate(cursor.getUTCDate()+1);
    }
    if(occurrences.length)result.push({activityId:String(a.activityId),activityName:String(a.name),schedule:String(a.schedule||''),overdueCount:occurrences.length,missingTotal:occurrences.length,occurrences:occurrences.sort(function(x,y){return y.date.localeCompare(x.date);})});
  });
  return {asOf:today,totalOccurrences:result.reduce(function(n,a){return n+a.overdueCount;},0),totalMissing:result.reduce(function(n,a){return n+a.missingTotal;},0),activities:result};
}
function apiSetOccurrenceException(token,activityId,date,status,reason){
 const s=gpsfmSession_(token),id=gpsfmText_(activityId,80),key=gpsfmText_(date,10);status=String(status||'');reason=gpsfmText_(reason,300);
 if(s.user.role!=='superadmin'&&!gpsfmIsPJ_(s.user.userId,id))throw new Error('Anda bukan PJ untuk kegiatan ini.');
 const a=gpsfmActivity_(id);if(!a)throw new Error('Kegiatan tidak aktif atau tidak ditemukan.');
 if(!/^\d{4}-\d{2}-\d{2}$/.test(key))throw new Error('Tanggal tidak valid.');
 if(gpsfmParseScheduleDays_(a.schedule).indexOf(gpsfmWeekdayName_(key))<0)throw new Error('Tanggal tersebut bukan hari jadwal kegiatan ini.');
 if(['holiday','cancelled','scheduled'].indexOf(status)<0)throw new Error('Status pengecualian tidak valid.');
 if((status==='holiday'||status==='cancelled')&&!reason)throw new Error('Alasan libur atau pembatalan wajib diisi.');
 if(key>Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd'))throw new Error('Pengecualian hanya dapat ditetapkan untuk pertemuan hari ini atau yang sudah lewat.');
 // Pastikan sheet jadwal tersedia sebelum mengambil lock; helper migrasi
 // skema dapat meminta script lock sendiri jika sheet belum pernah dibuat.
 gpsfmEnsureActivityDutySheets_();
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const old=gpsfmGetOccurrence_(id,key,true);
  let ids=[];
  if(old&&String(old.teacherIdsJson||'').trim()){
   try{const snapshot=JSON.parse(String(old.teacherIdsJson));if(Array.isArray(snapshot))ids=snapshot.map(String);}catch(e){}
  }
  // Jika occurrence lama belum memiliki snapshot, ambil roster terbit untuk
  // tanggal tersebut, bukan seluruh guru aktif kegiatan.
  if(!ids.length)ids=gpsfmPublishedDutyTeacherIds_(a,key,gpsfmActiveTeacherIds_(id),true);
  gpsfmSaveOccurrence_(id,key,status,status==='scheduled'?'':reason,s.user.userId,ids,true);
  try{gpsfmAudit_(s.user.userId,'SET_OCCURRENCE_EXCEPTION','ActivityOccurrences',id,{date:key,status:status,reason:reason});}
  catch(auditError){console.error('[GPSFM_AUDIT_FAILED] apiSetOccurrenceException: '+auditError.message);}
  return {ok:true};
 }finally{lock.releaseLock();}
}

function apiListMyAttendanceActivities(token) {
  const s = gpsfmSession_(token);
  const activities = gpsfmRows_('Activities').filter(function(a) { return gpsfmBool_(a.active); });
  // Evaluasi Diri selalu bersifat pribadi untuk seluruh role, termasuk Superadmin.
  const ids = {};
  gpsfmRowsMatchingValue_('Attendance','teacherId',String(s.user.userId)).forEach(function(row) {
    ids[String(row.activityId)] = true;
  });
  return activities.filter(function(a) { return !!ids[String(a.activityId)]; }).map(function(a) {
    return {activityId:String(a.activityId),name:String(a.name),schedule:String(a.schedule||'')};
  }).sort(function(a,b) { return a.name.localeCompare(b.name); });
}

function apiGetSupervisorDashboard(token) {
  const s = gpsfmSession_(token);
  if (String(s.user.role) !== 'supervisor' && String(s.user.role) !== 'admin_administrasi') throw new Error('Akses ditolak. Fitur ini hanya untuk Supervisor atau Admin Administrasi.');
  const today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const prefix = today.slice(0, 7);
  const activities = gpsfmRows_('Activities').filter(function(a) { return gpsfmBool_(a.active); });
  const users = gpsfmRows_('Users').filter(function(u) { return gpsfmBool_(u.active) && gpsfmIsParticipantRole_(u.role); });
  const userMap = {};
  users.forEach(function(u) { userMap[String(u.userId)] = String(u.fullName); });
  // Hanya hitung penugasan aktif yang terhubung ke akun peserta aktif.
  // Riwayat penugasan tetap disimpan, tetapi tidak boleh membesarkan roster dashboard.
  const pjRows = gpsfmRows_('ActivityPJ').filter(function(p) {
    return gpsfmBool_(p.active) && Object.prototype.hasOwnProperty.call(userMap, String(p.userId));
  });
  const teacherRows = gpsfmRows_('ActivityTeachers').filter(function(t) {
    return gpsfmBool_(t.active) && Object.prototype.hasOwnProperty.call(userMap, String(t.teacherId));
  });
  const attendance = gpsfmRowsByDatePrefix_('Attendance','attendanceDate',prefix);
  const pjsByActivity = {}, teachersByActivity = {}, recordsByActivity = {}, pjUsers = {};
  pjRows.forEach(function(p) {
    const id=String(p.activityId), userId=String(p.userId);
    if(!pjsByActivity[id])pjsByActivity[id]=[];
    if(pjsByActivity[id].indexOf(userMap[userId])<0)pjsByActivity[id].push(userMap[userId]);
    pjUsers[userId]=true;
  });
  teacherRows.forEach(function(t) {
    const id=String(t.activityId), teacherId=String(t.teacherId);
    if(!teachersByActivity[id])teachersByActivity[id]=[];
    if(teachersByActivity[id].indexOf(teacherId)<0)teachersByActivity[id].push(teacherId);
  });
  attendance.forEach(function(row) {
    const id=String(row.activityId);
    if(!recordsByActivity[id])recordsByActivity[id]=[];
    recordsByActivity[id].push(row);
  });
  const result = activities.map(function(a) {
    const id=String(a.activityId),pjs=pjsByActivity[id]||[],teacherIds=teachersByActivity[id]||[],records=recordsByActivity[id]||[],present={};
    records.forEach(function(row){present[String(row.teacherId)]=true;});
    const presentTeacherCount=Object.keys(present).length,rosterCount=teacherIds.length;
    return {activityId:id,name:String(a.name),schedule:String(a.schedule||''),pjs:pjs,rosterCount:rosterCount,monthlyRecords:records.length,presentTeacherCount:presentTeacherCount,coveragePercent:rosterCount?Math.min(100,Math.round(presentTeacherCount/rosterCount*100)):0};
  });
  return {month:prefix,totalActivities:activities.length,totalPJ:Object.keys(pjUsers).length,totalPJAssignments:pjRows.length,totalMonthlyRecords:attendance.length,activities:result};
}

function apiGetTodayScheduledActivities(token) {
  const s = gpsfmSession_(token);
  const userId = String(s.user.userId), role = String(s.user.role);
  const canSeeAllActivities = ['superadmin','supervisor','admin_administrasi'].indexOf(role) >= 0;
  const teacherActivityIds = {}, pjActivityIds = {}, assignedActivityIds = {};
  if (!canSeeAllActivities) {
    gpsfmRows_('ActivityTeachers').forEach(function(item) {
      if (String(item.teacherId) === userId && gpsfmBool_(item.active)) {
        teacherActivityIds[String(item.activityId)] = true;
        assignedActivityIds[String(item.activityId)] = true;
      }
    });
    gpsfmRows_('ActivityPJ').forEach(function(item) {
      if (String(item.userId) === userId && gpsfmBool_(item.active)) {
        pjActivityIds[String(item.activityId)] = true;
        assignedActivityIds[String(item.activityId)] = true;
      }
    });
  }

  const today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const weekday = gpsfmWeekdayName_(today);
  const activities = gpsfmRows_('Activities').filter(function(a) {
    const id = String(a.activityId);
    return gpsfmBool_(a.active) &&
      gpsfmParseScheduleDays_(a.schedule).indexOf(weekday) >= 0 &&
      (canSeeAllActivities || !!assignedActivityIds[id]);
  });
  const activityIds = {};
  activities.forEach(function(a) { activityIds[String(a.activityId)] = true; });

  const attendanceByActivity = {};
  gpsfmRowsByDatePrefix_('Attendance','attendanceDate',today).forEach(function(row) {
    const id = String(row.activityId);
    if (activityIds[id]) {
      if (!attendanceByActivity[id]) attendanceByActivity[id] = {};
      attendanceByActivity[id][String(row.teacherId)] = true;
    }
  });

  gpsfmEnsureOccurrenceSheet_();
  const occurrenceByActivity = {};
  gpsfmRowsByDatePrefix_('ActivityOccurrences','occurrenceDate',today).forEach(function(row) {
    const id = String(row.activityId);
    if (activityIds[id] && !occurrenceByActivity[id]) {
      occurrenceByActivity[id] = row;
    }
  });
  const activeTeacherAssignments = gpsfmRows_('ActivityTeachers').filter(function(row) {
    return gpsfmBool_(row.active) && activityIds[String(row.activityId)];
  });

  return {
    date: today,
    weekday: weekday,
    activities: activities.map(function(a) {
      const id = String(a.activityId), occurrence = occurrenceByActivity[id];
      const exception = occurrence && String(occurrence.status || '') === 'holiday' ? 'Libur' :
        occurrence && String(occurrence.status || '') === 'cancelled' ? 'Dibatalkan' : '';
      let rosterIds = activeTeacherAssignments.filter(function(row) {
        return String(row.activityId) === id;
      }).map(function(row) { return String(row.teacherId); });
      if(String(a.schedulingMode||'regular')!=='regular'){
        rosterIds=gpsfmAttendanceTeacherIds_(id,today,a);
      }else if (occurrence && occurrence.teacherIdsJson) {
        try {
          const snapshotIds = JSON.parse(String(occurrence.teacherIdsJson));
          if (Array.isArray(snapshotIds)) rosterIds = snapshotIds.map(String);
        } catch (e) {}
      }
      rosterIds = rosterIds.filter(function(value,index,array) { return array.indexOf(value) === index; });
      const recorded = attendanceByActivity[id] || {};
      const ownTeacher = !!teacherActivityIds[id] || rosterIds.indexOf(userId) >= 0;
      let status = 'Belum';
      if (exception) status = exception;
      else if (ownTeacher) status = recorded[userId] ? 'Sudah' : 'Belum';
      else if (pjActivityIds[id] || canSeeAllActivities) {
        const complete = rosterIds.length > 0 && rosterIds.every(function(teacherId) { return !!recorded[teacherId]; });
        status = complete ? 'Lengkap' : 'Belum Lengkap';
      }
      return {
        activityId: id,
        name: String(a.name || ''),
        schedule: String(a.schedule || ''),
        status: status,
        attendanceCount: rosterIds.filter(function(teacherId) { return !!recorded[teacherId]; }).length,
        teacherCount: rosterIds.length,
        reason: exception ? String(occurrence.reason || '') : ''
      };
    }).sort(function(a,b) { return a.name.localeCompare(b.name); })
  };
}
/**
 * Ringkasan pencapaian kehadiran seluruh kegiatan yang diikuti akun aktif.
 * Data selalu dibatasi pada userId dari sesi; role lain tidak dapat meminta
 * data guru lain melalui parameter.
 */
function apiGetMyActivityAchievement(token) {
  return gpsfmGetMyActivityAchievement_(token, '');
}

function apiGetMyActivityAchievementCurrentMonth(token) {
  const monthPrefix = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');
  return gpsfmGetMyActivityAchievement_(token, monthPrefix);
}

function gpsfmGetMyActivityAchievement_(token, monthPrefix) {
  const s = gpsfmSession_(token), userId = String(s.user.userId);
  const today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const activities = gpsfmRows_('Activities'), activityMap = {};
  activities.forEach(function(a) { activityMap[String(a.activityId)] = a; });

  // Hanya kegiatan yang memang pernah ditugaskan kepada akun ini atau
  // memiliki catatan absensi milik akun ini yang masuk ke hasil.
  const assignments = gpsfmRows_('ActivityTeachers').filter(function(row) {
    return String(row.teacherId) === userId;
  });
  const activityIds = {};
  if (!monthPrefix) assignments.forEach(function(row) { activityIds[String(row.activityId)] = true; });

  const attendanceByKey = {};
  const attendanceRows = monthPrefix ? gpsfmRowsByDatePrefix_('Attendance','attendanceDate',monthPrefix) : gpsfmRowsMatchingValue_('Attendance','teacherId',userId);
  attendanceRows.forEach(function(row) {
    const activityId = String(row.activityId), date = gpsfmDateKey_(row.attendanceDate);
    if (!date || date > today || (monthPrefix && date.slice(0,7) !== monthPrefix)) return;
    activityIds[activityId] = true;
    attendanceByKey[activityId + '|' + date] = String(row.status || '');
  });

  // Occurrence merupakan snapshot tanggal kegiatan dan roster pada saat itu.
  // Gunakan snapshot ini hanya untuk menghitung sesi yang belum diinput;
  // jangan merekonstruksi jadwal lampau dari jadwal kegiatan yang mungkin berubah.
  gpsfmEnsureOccurrenceSheet_();
  const occurrenceByKey = {};
  gpsfmRows_('ActivityOccurrences').forEach(function(row) {
    const activityId = String(row.activityId);
    const date = gpsfmDateKey_(row.occurrenceDate);
    if (!date || date > today || (monthPrefix && date.slice(0,7) !== monthPrefix)) return;
    let teacherIds = [];
    try { teacherIds = JSON.parse(String(row.teacherIdsJson || '[]')); } catch (e) {}
    if (!Array.isArray(teacherIds) || teacherIds.map(String).indexOf(userId) < 0) return;
    const status = String(row.status || '').toLowerCase();
    if (status === 'holiday' || status === 'cancelled') return;
    const key = activityId + '|' + date;
    occurrenceByKey[key] = row;
    activityIds[activityId] = true;
  });

  // Untuk kegiatan terjadwal dinamis, bentuk sesi yang menjadi hak petugas dari roster terbit.
  // Snapshot historis yang sudah ada tetap diutamakan; rentang dibatasi 730 hari agar pembacaan tetap terkendali.
  activities.forEach(function(activity){
    const activityId=String(activity.activityId);
    if(String(activity.schedulingMode||'regular')==='regular')return;
    const end=gpsfmDateFromKey_(today),earliest=new Date(end.getTime());earliest.setUTCDate(earliest.getUTCDate()-730);
    const requestedStart=monthPrefix?gpsfmDateFromKey_(monthPrefix+'-01'):earliest;
    const created=gpsfmDateFromKey_(gpsfmDateKey_(activity.createdAt)||today);
    const cursor=requestedStart<earliest?earliest:requestedStart;
    if(created>cursor)cursor.setTime(created.getTime());
    cursor.setUTCHours(12,0,0,0);end.setUTCHours(12,0,0,0);
    const scheduledDays=gpsfmParseScheduleDays_(activity.schedule);
    while(cursor<=end){
      const date=gpsfmDateKeyUTC_(cursor);
      if(scheduledDays.indexOf(gpsfmWeekdayName_(date))>=0){
        const roster=gpsfmAttendanceTeacherIds_(activityId,date);
        if(roster.indexOf(userId)>=0){
          const key=activityId+'|'+date;
          if(!occurrenceByKey[key])occurrenceByKey[key]={activityId:activityId,occurrenceDate:date,status:'scheduled',teacherIdsJson:JSON.stringify(roster)};
          activityIds[activityId]=true;
        }
      }
      cursor.setUTCDate(cursor.getUTCDate()+1);
    }
  });

  function attendanceCategory(value) {
    const raw = String(value || '').trim().replace(/^[A-D][.]\s*/i, '').toLowerCase().replace(/\s+/g, ' ');
    if (raw === 'hadir') return 'attended';
    if (raw === 'sakit') return 'sick';
    if (raw === 'tugas' || raw === 'tugas pondok') return 'duty';
    if (raw === 'izin' || raw === 'izin pribadi') return 'leave';
    if (raw === 'alpa' || raw === 'alfa') return 'absent';
    return '';
  }

  const result = [];
  Object.keys(activityIds).forEach(function(id) {
    const activity = activityMap[id];
    if (!activity) return;
    const counts = {attended:0,sick:0,duty:0,leave:0,absent:0,unrecorded:0};
    const seen = {};
    Object.keys(occurrenceByKey).forEach(function(key) {
      if (key.indexOf(id + '|') !== 0) return;
      seen[key] = true;
      const category = attendanceCategory(attendanceByKey[key]);
      if (category) counts[category]++;
      else counts.unrecorded++;
    });
    // Catatan absensi lama yang tidak memiliki snapshot occurrence tetap
    // dihitung sebagai absensi tercatat agar data historis tidak hilang.
    Object.keys(attendanceByKey).forEach(function(key) {
      if (key.indexOf(id + '|') !== 0 || seen[key]) return;
      const category = attendanceCategory(attendanceByKey[key]);
      if (category) counts[category]++;
    });
    const recorded = counts.attended + counts.sick + counts.duty + counts.leave + counts.absent;
    const total = recorded + counts.unrecorded;
    result.push({
      activityId:id,
      activityName:String(activity.name || ''),
      totalMeetings:recorded,
      attended:counts.attended,
      sick:counts.sick,
      duty:counts.duty,
      leave:counts.leave,
      absent:counts.absent,
      unrecorded:counts.unrecorded,
      knownMeetings:total,
      percentage:recorded ? Math.round(counts.attended / recorded * 100) : 0
    });
  });
  result.sort(function(a,b) { return a.activityName.localeCompare(b.activityName); });
  const totals = result.reduce(function(sum, item) {
    sum.totalMeetings += item.totalMeetings;
    sum.attended += item.attended;
    sum.unrecorded += item.unrecorded;
    return sum;
  }, {totalMeetings:0,attended:0,unrecorded:0});
  return {
    asOf:today,
    period:monthPrefix || 'all',
    totalActivities:result.length,
    totalMeetings:totals.totalMeetings,
    attended:totals.attended,
    unrecorded:totals.unrecorded,
    percentage:totals.totalMeetings ? Math.round(totals.attended / totals.totalMeetings * 100) : 0,
    activities:result
  };
}

function apiGetMonthlyReport(token, year, month) {
  const s = gpsfmSession_(token);
  year = Number(year); month = Number(month);
  if (!Number.isInteger(year) || year < 2020 || year > 2100 || !Number.isInteger(month) || month < 1 || month > 12) throw new Error('Periode laporan tidak valid.');
  const prefix = year + '-' + ('0'+month).slice(-2);
  const users = gpsfmRows_('Users'), allActivities = gpsfmRows_('Activities').filter(function(a) { return gpsfmBool_(a.active); });
  const userMap = {}, actMap = {};
  users.forEach(function(u) { userMap[String(u.userId)] = String(u.fullName); });
  allActivities.forEach(function(a) { actMap[String(a.activityId)] = String(a.name); });
  // Riwayat personal dipakai untuk daftar kegiatan; baris periode dibaca terpisah agar tidak memindai seluruh Attendance.
  const allUserAttendance = gpsfmRowsMatchingValue_('Attendance','teacherId',String(s.user.userId));
  const periodAttendance = gpsfmRowsByDatePrefix_('Attendance','attendanceDate',prefix);
  const allowedActivityIds = {}, rows = [];
  allUserAttendance.forEach(function(a) {
    const activityId=String(a.activityId);
    if (Object.prototype.hasOwnProperty.call(actMap,activityId)) allowedActivityIds[activityId]=true;
  });
  periodAttendance.forEach(function(a) {
    const activityId=String(a.activityId);
    if(String(a.teacherId)!==String(s.user.userId) || !Object.prototype.hasOwnProperty.call(actMap,activityId))return;
    rows.push(a);
  });
  const activities = allActivities.filter(function(a) { return !!allowedActivityIds[String(a.activityId)]; }).map(function(a) {
    return {activityId:String(a.activityId), activityName:String(a.name)};
  }).sort(function(a,b) { return a.activityName.localeCompare(b.activityName); });
  const result = rows.map(function(a) {
    const date = gpsfmDateKey_(a.attendanceDate);
    return {date:date,teacherId:String(a.teacherId),teacherName:userMap[String(a.teacherId)] || 'Guru tidak ditemukan',activityId:String(a.activityId),activityName:actMap[String(a.activityId)] || 'Kegiatan tidak ditemukan',status:String(a.status),note:String(a.note || '')};
  }).sort(function(a,b) { return a.date.localeCompare(b.date) || a.activityName.localeCompare(b.activityName) || a.teacherName.localeCompare(b.teacherName); });
  const summary = {'Hadir':0,'A. Sakit':0,'B. Tugas Pondok':0,'C. Izin Pribadi':0,'D. Alfa':0};
  result.forEach(function(r) {
    const raw = String(r.status || '').trim().replace(/^[A-D][.]\s*/i, '').toLowerCase().replace(/\s+/g, ' ');
    let key = '';
    if (raw === 'hadir') key = 'Hadir';
    else if (raw === 'sakit') key = 'A. Sakit';
    else if (raw === 'tugas' || raw === 'tugas pondok') key = 'B. Tugas Pondok';
    else if (raw === 'izin' || raw === 'izin pribadi') key = 'C. Izin Pribadi';
    else if (raw === 'alpa' || raw === 'alfa') key = 'D. Alfa';
    if (key) summary[key]++;
  });
  return {year:year,month:month,summary:summary,rows:result,activities:activities};
}

function apiGetSuperadminDashboardSummary(token, year, month) {
  const s = gpsfmSession_(token);
  if (String(s.user.role) !== 'superadmin') throw new Error('Akses ditolak. Fitur ini hanya untuk superadmin.');
  year = Number(year); month = Number(month);
  if (!Number.isInteger(year) || year < 2020 || year > 2100 || !Number.isInteger(month) || month < 1 || month > 12) {
    throw new Error('Periode ringkasan Dashboard tidak valid.');
  }
  const prefix = year + '-' + ('0' + month).slice(-2);
  const attendance = gpsfmRowsByDatePrefix_('Attendance', 'attendanceDate', prefix);
  const summary = {'Hadir':0,'A. Sakit':0,'B. Tugas Pondok':0,'C. Izin Pribadi':0,'D. Alfa':0};
  attendance.forEach(function(row) {
    const raw = String(row.status || '').trim().replace(/^[A-D][.]\s*/i, '').toLowerCase().replace(/\s+/g, ' ');
    let key = '';
    if (raw === 'hadir') key = 'Hadir';
    else if (raw === 'sakit') key = 'A. Sakit';
    else if (raw === 'tugas' || raw === 'tugas pondok') key = 'B. Tugas Pondok';
    else if (raw === 'izin' || raw === 'izin pribadi') key = 'C. Izin Pribadi';
    else if (raw === 'alpa' || raw === 'alfa') key = 'D. Alfa';
    if (key) summary[key]++;
  });
  return {year:year, month:month, totalRecords:attendance.length, summary:summary};
}
function gpsfmExportStatusKey_(value) {
  const raw=String(value||'').trim().replace(/^[A-D][.]\s*/i,'').toLowerCase().replace(/\s+/g,' ');
  if(raw==='hadir')return 'Hadir';
  if(raw==='sakit')return 'A. Sakit';
  if(raw==='tugas'||raw==='tugas pondok')return 'B. Tugas Pondok';
  if(raw==='izin'||raw==='izin pribadi')return 'C. Izin Pribadi';
  if(raw==='alpa'||raw==='alfa')return 'D. Alfa';
  return '';
}

/**
 * Menyediakan data rekap untuk dibentuk menjadi XLSX di browser.
 * Struktur baris, urutan peserta, tanggal, dan ringkasan dipertahankan
 * dari mekanisme ekspor sebelumnya.
 */
function apiGetAttendanceExcelData(token,year,month) {
  const s=gpsfmSession_(token);
  year=Number(year);month=Number(month);
  if(!Number.isInteger(year)||year<2020||year>2100||!Number.isInteger(month)||month<1||month>12)throw new Error('Periode ekspor tidak valid.');
  const role=String(s.user.role),isGlobal=['superadmin','supervisor','admin_administrasi'].indexOf(role)>=0;
  if(!isGlobal&&role!=='gps')throw new Error('Akses ekspor tidak diizinkan.');
  const activities=gpsfmRows_('Activities').filter(function(a){return gpsfmBool_(a.active)&&(isGlobal||gpsfmIsPJ_(s.user.userId,a.activityId));});
  if(!activities.length)throw new Error(isGlobal?'Belum ada kegiatan aktif untuk diekspor.':'Anda belum ditugaskan sebagai PJ pada kegiatan aktif.');
  const users=gpsfmRows_('Users'),prefix=year+'-'+('0'+month).slice(-2),attendance=gpsfmRowsByDatePrefix_('Attendance','attendanceDate',prefix);
  const labels=['Hadir','A. Sakit','B. Tugas Pondok','C. Izin Pribadi','D. Alfa'];
  // Selaraskan roster ekspor dengan role peserta yang dapat ditugaskan ke kegiatan.
  const teachers=users.filter(function(u){return gpsfmBool_(u.active)&&gpsfmIsParticipantRole_(u.role);});
  const teacherIds={};teachers.forEach(function(u){teacherIds[String(u.userId)]=true;});
  const attendanceByActivity={};
  attendance.forEach(function(a){
    const activityId=String(a.activityId);
    if(!teacherIds[String(a.teacherId)]||gpsfmDateKey_(a.attendanceDate).slice(0,7)!==prefix)return;
    if(!attendanceByActivity[activityId])attendanceByActivity[activityId]=[];
    attendanceByActivity[activityId].push(a);
  });
  const usedNames={};
  const sheets=activities.map(function(activity){
    const activityId=String(activity.activityId),relevant=attendanceByActivity[activityId]||[];
    const dates=Array.from(new Set(relevant.map(function(a){return gpsfmDateKey_(a.attendanceDate);}))).filter(Boolean).sort();
    let reportTeachers=teachers;
    if(String(activity.schedulingMode||'regular')!=='regular'){
      const eligible={};
      dates.forEach(function(date){gpsfmAttendanceTeacherIds_(activityId,date).forEach(function(id){eligible[String(id)]=true;});});
      // Pertahankan guru yang memiliki catatan lama agar data historis tetap terlihat.
      relevant.forEach(function(row){eligible[String(row.teacherId)]=true;});
      reportTeachers=reportTeachers.filter(function(u){return !!eligible[String(u.userId)];});
    }
    const values={};
    relevant.forEach(function(a){values[String(a.teacherId)+'|'+gpsfmDateKey_(a.attendanceDate)]=String(a.status||'');});
    const header=['No','Nama Peserta'].concat(dates.map(function(d){return d.split('-').reverse().join('-');})).concat(labels).concat(['Total Catatan']);
    const rows=[['REKAP ABSENSI — '+String(activity.name||'Kegiatan')],['Periode: '+('0'+month).slice(-2)+'/'+year],[],header];
    const totals={};labels.forEach(function(k){totals[k]=0;});
    const dailyTotals={};dates.forEach(function(d){dailyTotals[d]=0;});
    dates.forEach(function(date){
      dailyTotals[date]=reportTeachers.filter(function(u){
        return !!gpsfmExportStatusKey_(values[String(u.userId)+'|'+date]||'');
      }).length;
    });
    reportTeachers.forEach(function(u,index){
      const counts={};labels.forEach(function(k){counts[k]=0;});
      const cells=dates.map(function(date){
        const raw=values[String(u.userId)+'|'+date]||'—',key=gpsfmExportStatusKey_(raw);
        if(key)counts[key]++;
        return raw;
      });
      labels.forEach(function(k){totals[k]+=counts[k];});
      const total=labels.reduce(function(sum,k){return sum+counts[k];},0);
      rows.push([index+1,String(u.fullName||'')].concat(cells).concat(labels.map(function(k){return counts[k];})).concat([total]));
    });
    rows.push(['','TOTAL'].concat(dates.map(function(date){return dailyTotals[date];})).concat(labels.map(function(k){return totals[k];})).concat([labels.reduce(function(sum,k){return sum+totals[k];},0)]));
    let base=String(activity.name||'Kegiatan').replace(/[\[\]:*?\/\\]/g,' ').replace(/^'+|'+$/g,'').trim();
    if(!base)base='Kegiatan';base=base.slice(0,31);
    let sheetName=base,n=2;
    while(usedNames[sheetName.toLowerCase()]){const suffix=' ('+n+')';n++;sheetName=base.slice(0,31-suffix.length)+suffix;}
    usedNames[sheetName.toLowerCase()]=true;
    return {name:sheetName,rows:rows,dateCount:dates.length,teacherCount:reportTeachers.length};
  });
  gpsfmAudit_(s.user.userId,'EXPORT_ATTENDANCE_EXCEL','Attendance','',{year:year,month:month,activityCount:sheets.length});
  return {filename:'GPS-FM_Rekap-Absen_'+year+'-'+('0'+month).slice(-2)+'.xlsx',year:year,month:month,sheets:sheets,activityCount:sheets.length};
}

function apiGetActivityReport(token, activityId) {
  const s = gpsfmSession_(token);
  activityId = gpsfmText_(activityId,80);
  if (s.user.role !== 'superadmin' && s.user.role !== 'supervisor' && s.user.role !== 'admin_administrasi' && !gpsfmIsPJ_(s.user.userId, activityId)) throw new Error('Anda tidak memiliki akses laporan kegiatan ini.');
  const activity = gpsfmActivity_(activityId);
  if (!activity) throw new Error('Kegiatan tidak aktif atau tidak ditemukan.');
  const users=gpsfmRows_('Users'),userMap={};
  users.forEach(function(u){userMap[String(u.userId)]=String(u.fullName||'');});
  const allRows=gpsfmRowsMatchingValue_('Attendance','activityId',activityId);
  const dates=Array.from(new Set(allRows.map(function(a){return gpsfmDateKey_(a.attendanceDate);}))).filter(Boolean).sort();
  const rowsByKey={},teacherIds={};
  dates.forEach(function(date){
    const eligible={};gpsfmAttendanceTeacherIds_(activityId,date).forEach(function(id){eligible[String(id)]=true;});
    allRows.forEach(function(a){
      if(gpsfmDateKey_(a.attendanceDate)!==date)return;
      const id=String(a.teacherId);
      // Catatan lama tetap ditampilkan walaupun roster kegiatan kemudian berubah.
      if(eligible[id]||String(activity.schedulingMode||'regular')!=='regular'){
        teacherIds[id]=true;rowsByKey[id+'|'+date]=String(a.status).replace(/^[A-D]\\. /,'');
      }
    });
    Object.keys(eligible).forEach(function(id){teacherIds[id]=true;});
  });
  const ordered=users.filter(function(u){return !!teacherIds[String(u.userId)];});
  return {activityName:String(activity.name),dates:dates,teachers:ordered.map(function(u){const id=String(u.userId);return {userId:id,fullName:String(u.fullName||''),statuses:dates.map(function(date){return rowsByKey[id+'|'+date]||'—';})};})};
}

function apiGetTeachers(token) {
  const s = gpsfmSession_(token);
  if (s.user.role !== 'superadmin' && s.user.role !== 'gps') throw new Error('Akses ditolak.');
  return gpsfmRows_('Users').filter(function(u) { return gpsfmBool_(u.active) && String(u.role) === 'gps'; }).map(function(u) { return {userId:String(u.userId),fullName:String(u.fullName)}; });
}

function apiSetPeriodLock(token, year, month, locked) {
  const s = gpsfmSession_(token); gpsfmRequireAdmin_(s);
  year=Number(year); month=Number(month);
  if (!Number.isInteger(year) || year < 2020 || year > 2100 || !Number.isInteger(month) || month<1 || month>12) throw new Error('Periode tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const list = gpsfmRows_('Periods'), old = list.find(function(p) { return Number(p.year)===year && Number(p.month)===month; });
    const record = {periodId:old?old.periodId:gpsfmId_(),year:year,month:month,status:locked?'locked':'open',lockedAt:locked?gpsfmNow_():'',lockedBy:locked?s.user.userId:''};
    if (old) gpsfmUpdateRow_('Periods',old._row,record); else gpsfmAppend_('Periods',record);
    try { gpsfmAudit_(s.user.userId,locked?'LOCK_PERIOD':'UNLOCK_PERIOD','Periods',record.periodId,{year:year,month:month}); }
    catch (auditError) { console.error('[GPSFM_AUDIT_FAILED] apiSetPeriodLock: '+auditError.message); }
    return {ok:true};
  } finally { lock.releaseLock(); }
}

function apiChangeOwnPassword(token, oldPassword, newPassword) {
  const auth = gpsfmSession_(token, true);
  oldPassword = String(oldPassword || '');
  newPassword = String(newPassword || '');
  if (newPassword.length < 6) throw new Error('Password baru minimal 6 karakter.');
  if (newPassword.length > 200) throw new Error('Password baru terlalu panjang.');
  if (gpsfmHashPassword_(oldPassword,auth.user.passwordSalt) !== String(auth.user.passwordHash)) {
    throw new Error('Password lama tidak sesuai.');
  }

  // Serialisasi perubahan kredensial agar tidak bertabrakan dengan reset password
  // admin atau permintaan ganti password lain yang berjalan pada saat bersamaan.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);

    // Baca ulang akun setelah lock didapat; data dari pemeriksaan sesi bisa sudah usang.
    const currentUser = gpsfmFindRowByValue_('Users','userId',auth.user.userId);
    if (!currentUser || !gpsfmBool_(currentUser.active)) throw new Error('Akun tidak aktif atau tidak ditemukan.');
    if (gpsfmHashPassword_(oldPassword,currentUser.passwordSalt) !== String(currentUser.passwordHash)) {
      throw new Error('Password akun sudah berubah. Muat ulang aplikasi lalu coba kembali.');
    }

    const salt = gpsfmId_().replace(/-/g,'');
    const newPasswordHash = gpsfmHashPassword_(newPassword,salt);
    gpsfmUpdateRow_('Users',currentUser._row,{
      passwordSalt:salt,
      passwordHash:newPasswordHash,
      mustChangePassword:false,
      updatedAt:gpsfmNow_()
    });

    // Perbarui hanya sesi yang sedang dipakai. Sesi perangkat lain tetap
    // menggunakan hash lama sehingga otomatis tidak berlaku setelah password berubah.
    let currentSessionUpdated = false;
    try {
      currentSessionUpdated = gpsfmRefreshCurrentSessionPasswordHash_(token,currentUser.userId,newPasswordHash);
    } catch (sessionError) {
      console.error('Sinkronisasi sesi setelah ganti password gagal: ' + sessionError.message);
    }
    if (!currentSessionUpdated) {
      // Jangan melaporkan password gagal setelah Users berhasil diperbarui.
      // Nonaktifkan sesi lama bila memungkinkan; pengguna dapat login dengan password baru.
      try { gpsfmUpdateRow_('UserSessions',auth.session._row,{active:false,updatedAt:gpsfmNow_()}); } catch (revokeError) {}
    }

    // Audit bersifat tambahan: gangguan pada AuditLogs tidak boleh membuat UI
    // menyatakan password gagal jika Users dan sesi sudah berhasil diperbarui.
    try { gpsfmAudit_(currentUser.userId,'CHANGE_PASSWORD','Users',currentUser.userId,{}); } catch (auditError) {
      console.error('Audit CHANGE_PASSWORD gagal: ' + auditError.message);
    }

    return {ok:true,sessionKept:currentSessionUpdated};
  } catch (error) {
    if (error && /Password lama tidak sesuai|Password akun sudah berubah|Akun tidak aktif/.test(error.message || '')) throw error;
    if (error && /Lock timeout|Service invoked too many times|timed out/i.test(error.message || '')) {
      throw new Error('Server sedang sibuk memproses perubahan password. Silakan coba kembali.');
    }
    throw new Error('Perubahan password belum dapat diselesaikan. Silakan coba kembali; jika password baru sudah diterima, gunakan password baru saat login.');
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}
