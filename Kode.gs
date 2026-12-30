/**
 * ============================================================================
 * SISTEM PRESENSI & OPERASIONAL OUTLET TEH TAWA - V4
 * Pembaruan V4:
 * 1. Admin dibebaskan dari presensi (Absen Masuk khusus Role === 'User')
 * 2. Login & Identitas menggunakan NAMA + PIN (Tanpa wajib Email)
 * 3. REST API Endpoint (doPost) untuk APK Android & WebApp iOS
 * 4. HMAC-SHA256 Session Token & Audit Trail (Sheet Log_Keamanan)
 * ============================================================================
 */

const TIMEZONE = 'Asia/Jakarta';
const FOLDER_NAME = 'Presensi_Dan_Omset_Outlet_Uploads';
const MANUAL_SPREADSHEET_ID = ''; // Kosongkan jika script terikat langsung di Google Sheet
const DEFAULT_OUTLET_LAT = -7.2574719;
const DEFAULT_OUTLET_LNG = 112.7520883;
const DEFAULT_RADIUS_METER = 30;

function parseBooleanFlag(val) {
  return val === true || String(val || '').trim().toUpperCase() === 'TRUE';
}

function parseNumberValue(val) {
  if (typeof val === 'number') return val;
  const s = String(val || '').trim();
  if (!s) return NaN;
  if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) return Number(s.replace(/\./g, ''));
  if (/^-?\d+,\d+$/.test(s)) return parseFloat(s.replace(',', '.'));
  return parseFloat(s);
}

function isValidCoordinates(lat, lng) {
  return !isNaN(lat) && !isNaN(lng) && lat >= -90 && lat <= 90 && lng >= -180 && lng <= 180;
}

function validateImageBase64(base64Data, label) {
  const str = String(base64Data || '').trim();
  if (!/^data:image\/(jpeg|jpg|png|webp);base64,[A-Za-z0-9+/=\s]+$/i.test(str)) {
    throw new Error(`${label} tidak valid!`);
  }
  return str;
}

function appendRowWithTextCols(sheet, rowValues, textCols) {
  const nextRow = sheet.getLastRow() + 1;
  if (textCols && textCols.length > 0) {
    textCols.forEach(col => sheet.getRange(nextRow, col).setNumberFormat('@'));
  }
  sheet.getRange(nextRow, 1, 1, rowValues.length).setValues([rowValues]);
  return nextRow;
}

function getAppSpreadsheet() {
  if (MANUAL_SPREADSHEET_ID && MANUAL_SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(MANUAL_SPREADSHEET_ID.trim());
  }
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('DATABASE_SPREADSHEET_ID');
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {}
  }

  ss = SpreadsheetApp.create('Database_Presensi_Dan_Operasional_Outlet');
  props.setProperty('DATABASE_SPREADSHEET_ID', ss.getId());
  return ss;
}

function getServerSecret() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('SERVER_HMAC_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + '-' + new Date().getTime();
    props.setProperty('SERVER_HMAC_SECRET', secret);
  }
  return secret;
}

function doGet(e) {
  initDatabase();
  let template;
  try {
    template = HtmlService.createTemplateFromFile('index');
  } catch (err) {
    template = HtmlService.createTemplateFromFile('Index');
  }

  return template
    .evaluate()
    .setTitle('Operasional Outlet Teh Tawa')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Request body kosong atau tidak valid.');
    }
    const req = JSON.parse(e.postData.contents);
    const action = req.action;
    const payload = req.payload || {};
    let data;

    switch (action) {
      case 'getInitialState':
        data = getInitialState(payload.sessionToken);
        break;
      case 'loginWithNameAndPin':
        data = loginWithNameAndPin(payload.nama, payload.pin);
        break;
      case 'changeMyPin':
        data = changeMyPin(payload.sessionToken, payload.oldPin, payload.newPin);
        break;
      case 'submitCheckIn':
        data = submitCheckIn(payload);
        break;
      case 'submitCheckOut':
        data = submitCheckOut(payload);
        break;
      case 'submitOmsetHarian':
        data = submitOmsetHarian(payload);
        break;
      case 'saveEmployeeAdmin':
        data = saveEmployeeAdmin(payload);
        break;
      case 'deleteEmployeeAdmin':
        data = deleteEmployeeAdmin(payload);
        break;
      case 'calibrateOutletGpsAdmin':
        data = calibrateOutletGpsAdmin(payload);
        break;
      default:
        throw new Error('Aksi endpoint tidak dikenali: ' + action);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true, data: data }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 1. INISIALISASI DATABASE & STRUKTUR SHEET
 */
function initDatabase() {
  const ss = getAppSpreadsheet();

  let shKaryawan = ss.getSheetByName('Karyawan');
  if (!shKaryawan) {
    shKaryawan = ss.insertSheet('Karyawan');
    shKaryawan.appendRow(['ID_Karyawan', 'Nama', 'Keterangan', 'Role', 'Status_Aktif', 'PIN_Akses']);
    appendRowWithTextCols(shKaryawan, ['EMP-001', 'Admin', 'Owner / Admin Utama', 'Admin', true, '123456'], [6]);
    shKaryawan.getRange('A1:F1').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  } else {
    const lastRow = shKaryawan.getLastRow();
    if (lastRow < 2) {
      appendRowWithTextCols(shKaryawan, ['EMP-001', 'Admin', 'Owner / Admin Utama', 'Admin', true, '123456'], [6]);
    }
    const headers = shKaryawan.getRange(1, 1, 1, 6).getValues()[0];
    if (headers[5] !== 'PIN_Akses') {
      shKaryawan.getRange(1, 6).setValue('PIN_Akses').setFontWeight('bold');
      for (let r = 2; r <= shKaryawan.getLastRow(); r++) {
        const pinCell = shKaryawan.getRange(r, 6);
        if (!pinCell.getValue()) {
          pinCell.setNumberFormat('@').setValue('123456');
        }
      }
    }
  }

  let shPengaturan = ss.getSheetByName('Pengaturan');
  if (!shPengaturan) {
    shPengaturan = ss.insertSheet('Pengaturan');
    shPengaturan.appendRow(['Parameter', 'Value']);
    shPengaturan.appendRow(['Lat_Outlet', DEFAULT_OUTLET_LAT]);
    shPengaturan.appendRow(['Long_Outlet', DEFAULT_OUTLET_LNG]);
    shPengaturan.appendRow(['Radius_Meter', DEFAULT_RADIUS_METER]);
    shPengaturan.getRange('A1:B1').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  } else {
    repairSettingsSheet(shPengaturan);
  }

  let shPresensi = ss.getSheetByName('Presensi');
  if (!shPresensi) {
    shPresensi = ss.insertSheet('Presensi');
    shPresensi.appendRow([
      'ID_Presensi', 'Tanggal', 'ID_Karyawan', 'Nama', 'Username_Ref',
      'Jam_Masuk', 'Lat_Masuk', 'Long_Masuk', 'Foto_Masuk_URL',
      'Jam_Pulang', 'Lat_Pulang', 'Long_Pulang', 'Durasi_Menit',
      'Lembur_Jam', 'Status_Selesai', 'Gaji_Pokok', 'Uang_Lembur', 'Insentif_FullTime', 'Total_Upah_Sesi'
    ]);
    shPresensi.getRange('A1:S1').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  }

  let shOmset = ss.getSheetByName('Omset_Harian');
  if (!shOmset) {
    shOmset = ss.insertSheet('Omset_Harian');
    shOmset.appendRow(['Tanggal', 'Jam_Input', 'Total_Omset', 'Foto_SS_URL', 'Diinput_Oleh_Nama', 'Bonus_Tiap_Karyawan']);
    shOmset.getRange('A1:F1').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  }

  let shLog = ss.getSheetByName('Log_Keamanan');
  if (!shLog) {
    shLog = ss.insertSheet('Log_Keamanan');
    shLog.appendRow(['Waktu', 'Nama_Pengguna', 'Aksi', 'Status', 'Detail_Keterangan', 'Koordinat_GPS']);
    shLog.getRange('A1:F1').setFontWeight('bold').setBackground('#7f1d1d').setFontColor('#ffffff');
  }

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}

function repairSettingsSheet(shPengaturan) {
  const data = shPengaturan.getDataRange().getValues();
  const seen = {};
  for (let i = 1; i < data.length; i++) {
    const key = String(data[i][0] || '').trim();
    if (!key) continue;
    seen[key] = i + 1;
    const numVal = parseNumberValue(data[i][1]);
    if (key === 'Lat_Outlet' && (isNaN(numVal) || numVal < -90 || numVal > 90)) {
      shPengaturan.getRange(i + 1, 2).setValue(DEFAULT_OUTLET_LAT);
    } else if (key === 'Long_Outlet' && (isNaN(numVal) || numVal < -180 || numVal > 180)) {
      shPengaturan.getRange(i + 1, 2).setValue(DEFAULT_OUTLET_LNG);
    } else if (key === 'Radius_Meter' && (isNaN(numVal) || numVal <= 0)) {
      shPengaturan.getRange(i + 1, 2).setValue(DEFAULT_RADIUS_METER);
    }
  }
  if (!seen['Lat_Outlet']) shPengaturan.appendRow(['Lat_Outlet', DEFAULT_OUTLET_LAT]);
  if (!seen['Long_Outlet']) shPengaturan.appendRow(['Long_Outlet', DEFAULT_OUTLET_LNG]);
  if (!seen['Radius_Meter']) shPengaturan.appendRow(['Radius_Meter', DEFAULT_RADIUS_METER]);
}

function normalizeName(str) {
  return String(str || '').toLowerCase().replace(/\s+/g, ' ').trim();
}

function writeSecurityLog(ss, userName, action, status, detail, coords) {
  try {
    const shLog = ss.getSheetByName('Log_Keamanan');
    if (!shLog) return;
    const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    appendRowWithTextCols(shLog, [nowStr, userName || 'ANONIM', action, status, detail, coords || '-'], [1]);
  } catch (e) {}
}

/**
 * 2. SISTEM AUTENTIKASI NAMA + PIN
 */
function createSessionToken(empId, nama, role) {
  const exp = new Date().getTime() + (12 * 60 * 60 * 1000);
  const payloadObj = { id: String(empId), nama: String(nama).trim(), role: String(role).trim(), exp: exp };
  const payloadBase64 = Utilities.base64EncodeWebSafe(JSON.stringify(payloadObj));
  const signatureBytes = Utilities.computeHmacSha256Signature(payloadBase64, getServerSecret());
  const signatureBase64 = Utilities.base64EncodeWebSafe(signatureBytes);
  return `${payloadBase64}.${signatureBase64}`;
}

function verifySessionAndGetUser(ss, sessionToken) {
  if (!sessionToken || !String(sessionToken).includes('.')) {
    return null;
  }

  let verifiedId = '';
  try {
    const parts = String(sessionToken).split('.');
    const payloadBase64 = parts[0];
    const sigProvided = parts[1];
    const expectedSigBytes = Utilities.computeHmacSha256Signature(payloadBase64, getServerSecret());
    const expectedSig = Utilities.base64EncodeWebSafe(expectedSigBytes);

    if (sigProvided === expectedSig) {
      const payloadStr = Utilities.newBlob(Utilities.base64DecodeWebSafe(payloadBase64)).getDataAsString();
      const payload = JSON.parse(payloadStr);
      if (new Date().getTime() < payload.exp) {
        verifiedId = String(payload.id || '');
      }
    }
  } catch (e) {
    return null;
  }

  if (!verifiedId) return null;

  const dataKaryawan = ss.getSheetByName('Karyawan').getDataRange().getValues();
  for (let i = 1; i < dataKaryawan.length; i++) {
    const row = dataKaryawan[i];
    if (!row[0]) continue;
    const empId = String(row[0]).trim();
    const isAktif = parseBooleanFlag(row[4]);

    if (empId === verifiedId && isAktif) {
      const nama = String(row[1]).trim();
      const role = String(row[3]).trim();
      return {
        id: empId,
        nama: nama,
        role: role,
        aktif: true,
        token: createSessionToken(empId, nama, role)
      };
    }
  }

  return null;
}

function loginWithNameAndPin(namaInput, pinInput) {
  initDatabase();
  const ss = getAppSpreadsheet();
  const cleanName = normalizeName(namaInput);
  const cleanPin = String(pinInput || '').trim();

  if (!cleanName || !cleanPin) {
    throw new Error('Nama Kru dan PIN Keamanan wajib diisi.');
  }

  const dataKaryawan = ss.getSheetByName('Karyawan').getDataRange().getValues();
  for (let i = 1; i < dataKaryawan.length; i++) {
    const row = dataKaryawan[i];
    if (!row[0]) continue;
    const empId = String(row[0]).trim();
    const empName = String(row[1]).trim();
    const isAktif = parseBooleanFlag(row[4]);
    const empPin = String(row[5] !== '' && row[5] !== null && row[5] !== undefined ? row[5] : '123456').trim();

    if (normalizeName(empName) === cleanName) {
      if (!isAktif) {
        writeSecurityLog(ss, empName, 'LOGIN', 'DENIED', 'Akun berstatus Non-Aktif', '-');
        throw new Error('Akun Anda sedang Non-Aktif. Silakan hubungi Admin.');
      }
      if (empPin !== cleanPin) {
        writeSecurityLog(ss, empName, 'LOGIN', 'WRONG_PIN', 'PIN yang dimasukkan salah', '-');
        throw new Error('PIN Keamanan salah! Silakan periksa kembali PIN Anda.');
      }

      const role = String(row[3]).trim();
      const token = createSessionToken(empId, empName, role);
      writeSecurityLog(ss, empName, 'LOGIN', 'SUCCESS', `Berhasil masuk sebagai ${role} (${empId})`, '-');

      return getInitialState(token);
    }
  }

  writeSecurityLog(ss, String(namaInput).trim(), 'LOGIN', 'NOT_FOUND', 'Nama tidak terdaftar di Sheet Karyawan', '-');
  throw new Error(`Nama "${namaInput}" tidak ditemukan! Pastikan ejaan nama sesuai yang didaftarkan Admin.`);
}

function changeMyPin(sessionToken, oldPin, newPin) {
  initDatabase();
  const ss = getAppSpreadsheet();
  const user = verifySessionAndGetUser(ss, sessionToken);
  if (!user) throw new Error('Sesi tidak valid. Silakan login ulang.');

  const cleanNew = String(newPin || '').trim();
  if (cleanNew.length < 4) throw new Error('PIN baru minimal 4 karakter/angka.');

  const sh = ss.getSheetByName('Karyawan');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === user.id) {
      const currentPin = String(data[i][5] !== '' && data[i][5] !== null && data[i][5] !== undefined ? data[i][5] : '123456').trim();
      if (currentPin !== String(oldPin || '').trim()) {
        throw new Error('PIN lama yang Anda masukkan tidak sesuai.');
      }
      sh.getRange(i + 1, 6).setNumberFormat('@').setValue(cleanNew);
      writeSecurityLog(ss, user.nama, 'CHANGE_PIN', 'SUCCESS', 'Mengubah PIN pribadi', '-');
      return { success: true, message: 'PIN Keamanan Anda berhasil diperbarui!' };
    }
  }
  throw new Error('Data pengguna tidak ditemukan.');
}

/**
 * 3. FUNGSI LOAD STATE & DATA DASHBOARD
 */
function getInitialState(sessionToken) {
  try {
    initDatabase();
    const ss = getAppSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone();
    const currentUser = verifySessionAndGetUser(ss, sessionToken);

    const now = new Date();
    const todayStr = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
    const currentHour = parseInt(Utilities.formatDate(now, TIMEZONE, 'HH'), 10);
    const currentTimeStr = Utilities.formatDate(now, TIMEZONE, 'HH:mm');

    if (!currentUser) {
      return {
        requireLogin: true,
        serverTime: { date: todayStr, time: currentTimeStr, hour: currentHour }
      };
    }

    const isAdmin = currentUser.role === 'Admin';

    // Baca Daftar Karyawan
    const dataKaryawan = ss.getSheetByName('Karyawan').getDataRange().getValues();
    const allEmployees = [];
    for (let i = 1; i < dataKaryawan.length; i++) {
      const row = dataKaryawan[i];
      if (!row[0]) continue;
      allEmployees.push({
        id: String(row[0]).trim(),
        nama: String(row[1]).trim(),
        role: String(row[3]).trim(),
        aktif: parseBooleanFlag(row[4]),
        pin: isAdmin ? String(row[5] !== '' && row[5] !== null && row[5] !== undefined ? row[5] : '123456') : '******'
      });
    }

    const settings = getSettingsMap(ss);

    // Baca Data Presensi Hari Ini
    const dataPresensi = ss.getSheetByName('Presensi').getDataRange().getValues();
    const activeShifts = [];
    const todayHistory = [];
    const activeEmployeeIds = new Set();

    for (let i = 1; i < dataPresensi.length; i++) {
      const row = dataPresensi[i];
      if (!row[0]) continue;
      const rowDate = formatDateCell(row[1], ssTz);
      const isFinished = parseBooleanFlag(row[14]);

      if (rowDate === todayStr) {
        const record = {
          idPresensi: String(row[0]),
          tanggal: rowDate,
          idKaryawan: String(row[2]),
          nama: String(row[3]),
          jamMasuk: formatTimeCell(row[5], ssTz),
          fotoMasukUrl: String(row[8] || ''),
          jamPulang: formatTimeCell(row[9], ssTz),
          durasiMenit: Number(row[12] || 0),
          lemburJam: Number(row[13] || 0),
          statusSelesai: isFinished,
          gajiPokok: Number(row[15] || 0),
          uangLembur: Number(row[16] || 0),
          insentifFullTime: Number(row[17] || 0),
          totalUpah: Number(row[18] || 0)
        };
        todayHistory.push(record);

        if (!isFinished) {
          activeShifts.push(record);
          activeEmployeeIds.add(record.idKaryawan);
        }
      }
    }

    // KHUSUS KARYAWAN (USER): Admin tidak masuk daftar absen & tidak perlu absen
    const availableDropdownEmployees = isAdmin
      ? []
      : allEmployees.filter(e => {
          if (!e.aktif || e.role === 'Admin' || activeEmployeeIds.has(e.id)) return false;
          return e.id === currentUser.id;
        });

    // Baca Omset Hari Ini
    const dataOmset = ss.getSheetByName('Omset_Harian').getDataRange().getValues();
    let omsetToday = null;
    for (let i = 1; i < dataOmset.length; i++) {
      const row = dataOmset[i];
      if (!row[0]) continue;
      if (formatDateCell(row[0], ssTz) === todayStr) {
        omsetToday = {
          tanggal: todayStr,
          jamInput: formatTimeCell(row[1], ssTz),
          totalOmset: Number(row[2]),
          fotoUrl: String(row[3]),
          diinputOleh: String(row[4]),
          bonusPerKaryawan: Number(row[5])
        };
        break;
      }
    }

    // Baca 15 Log Keamanan Terakhir (Khusus Admin)
    const securityLogs = [];
    if (isAdmin) {
      const shLog = ss.getSheetByName('Log_Keamanan');
      if (shLog) {
        const logData = shLog.getDataRange().getValues();
        for (let i = logData.length - 1; i >= 1 && securityLogs.length < 15; i--) {
          const waktuCell = logData[i][0];
          const waktuStr = Object.prototype.toString.call(waktuCell) === '[object Date]'
            ? `${formatDateCell(waktuCell, ssTz)} ${formatTimeCell(waktuCell, ssTz)}`
            : String(waktuCell || '').trim();
          securityLogs.push({
            waktu: waktuStr,
            nama: String(logData[i][1]),
            aksi: String(logData[i][2]),
            status: String(logData[i][3]),
            detail: String(logData[i][4])
          });
        }
      }
    }

    return {
      requireLogin: false,
      authorized: true,
      sessionToken: currentUser.token,
      spreadsheetUrl: isAdmin ? ss.getUrl() : null,
      user: {
        id: currentUser.id,
        nama: currentUser.nama,
        role: currentUser.role
      },
      serverTime: {
        date: todayStr,
        time: currentTimeStr,
        hour: currentHour
      },
      settings: settings,
      slotInfo: {
        maxSlot: 2,
        usedSlot: activeShifts.length,
        emptySlot: Math.max(0, 2 - activeShifts.length),
        activeShifts: activeShifts
      },
      availableEmployees: availableDropdownEmployees,
      todayHistory: todayHistory,
      omsetToday: omsetToday,
      adminData: isAdmin ? {
        allEmployees: allEmployees,
        securityLogs: securityLogs
      } : null
    };
  } catch (err) {
    throw new Error('Gagal memuat sistem: ' + err.message);
  }
}

/**
 * 4. PROSES ABSEN MASUK (KHUSUS KARYAWAN / USER, ADMIN TIDAK PERLU ABSEN)
 */
function submitCheckIn(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    initDatabase();

    const ss = getAppSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone();
    const currentUser = verifySessionAndGetUser(ss, payload && payload.sessionToken);
    if (!currentUser) throw new Error('Sesi berakhir atau tidak valid. Silakan login kembali.');

    // Tolak jika Admin mencoba melakukan Check-In
    if (currentUser.role === 'Admin') {
      throw new Error('Akun Admin tidak perlu melakukan presensi masuk. Fitur absen hanya dikhususkan bagi Kru/Karyawan.');
    }

    const shKaryawan = ss.getSheetByName('Karyawan');
    const dataKaryawan = shKaryawan.getDataRange().getValues();
    let targetEmp = null;

    for (let i = 1; i < dataKaryawan.length; i++) {
      const empId = String(dataKaryawan[i][0]).trim();
      const isAktif = parseBooleanFlag(dataKaryawan[i][4]);
      if (empId === String(payload.idKaryawan || '').trim() && isAktif) {
        targetEmp = {
          id: empId,
          nama: String(dataKaryawan[i][1]).trim(),
          role: String(dataKaryawan[i][3]).trim()
        };
        break;
      }
    }

    if (!targetEmp) throw new Error('Data kru tidak ditemukan atau berstatus non-aktif.');

    if (targetEmp.role === 'Admin') {
      throw new Error('Akun dengan role Admin tidak dapat melakukan presensi.');
    }

    if (targetEmp.id !== currentUser.id) {
      writeSecurityLog(ss, currentUser.nama, 'CHECK_IN', 'CHEAT_ATTEMPT', `Mencoba absenkan orang lain: ${targetEmp.nama}`, `${payload.lat},${payload.lng}`);
      throw new Error('Pelanggaran Keamanan: Anda dilarang melakukan absen masuk untuk kru lain!');
    }

    const lat = parseFloat(payload.lat);
    const lng = parseFloat(payload.lng);
    const accuracy = parseFloat(payload.accuracy || 0);

    if (!isValidCoordinates(lat, lng)) {
      throw new Error('Koordinat GPS tidak valid.');
    }
    if (!isNaN(accuracy) && accuracy > 120) {
      throw new Error(`Sinyal GPS kurang akurat (±${Math.round(accuracy)}m). Harap nyalakan akurasi tinggi di area terbuka.`);
    }

    const settings = getSettingsMap(ss);
    const distance = calculateHaversineMeters(lat, lng, settings.latOutlet, settings.longOutlet);

    if (distance > settings.radiusMeter) {
      writeSecurityLog(ss, currentUser.nama, 'CHECK_IN', 'OUT_OF_RADIUS', `Jarak ${Math.round(distance)}m > Radius ${settings.radiusMeter}m`, `${lat},${lng}`);
      throw new Error(`Ditolak! Anda berada di luar radius outlet Teh Tawa. Jarak Anda: ${Math.round(distance)} meter (Maksimal: ${settings.radiusMeter} meter).`);
    }

    const now = new Date();
    const todayStr = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
    const timeStr = Utilities.formatDate(now, TIMEZONE, 'HH:mm:ss');

    const shPresensi = ss.getSheetByName('Presensi');
    const dataPresensi = shPresensi.getDataRange().getValues();
    let activeCount = 0;

    for (let i = 1; i < dataPresensi.length; i++) {
      const row = dataPresensi[i];
      if (!row[0]) continue;
      const rowDate = formatDateCell(row[1], ssTz);
      const isFinished = parseBooleanFlag(row[14]);

      if (rowDate === todayStr && !isFinished) {
        activeCount++;
        if (String(row[2]).trim() === targetEmp.id) {
          throw new Error(`${targetEmp.nama} saat ini sudah tercatat sedang bertugas!`);
        }
      }
    }

    if (activeCount >= 2) {
      throw new Error('Slot Penuh (2/2)! Kru shift sebelumnya wajib Checkout (Pulang) terlebih dahulu.');
    }

    const validSelfie = validateImageBase64(payload.fotoBase64, 'Foto selfie kamera langsung');
    const fileName = `MASUK_${todayStr}_${targetEmp.id}_${now.getTime()}.jpg`;
    const fotoUrl = saveBase64ToDrive(validSelfie, fileName);

    const idPresensi = `PRS-${Utilities.formatDate(now, TIMEZONE, 'yyyyMMddHHmmss')}-${Math.floor(10 + Math.random() * 89)}`;
    appendRowWithTextCols(shPresensi, [
      idPresensi, todayStr, targetEmp.id, targetEmp.nama, targetEmp.nama,
      timeStr, lat, lng, fotoUrl,
      '', '', '', 0, 0, false, 0, 0, 0, 0
    ], [2, 6, 10]);

    writeSecurityLog(ss, currentUser.nama, 'CHECK_IN', 'SUCCESS', `Masuk shift (${Math.round(distance)}m dari outlet)`, `${lat},${lng}`);

    return {
      success: true,
      message: `Selamat bertugas, ${targetEmp.nama}! Presensi masuk tercatat pukul ${timeStr} WIB.`
    };

  } finally {
    lock.releaseLock();
  }
}

/**
 * 5. PROSES PULANG (CHECKOUT)
 */
function submitCheckOut(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    initDatabase();

    const ss = getAppSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone();
    const currentUser = verifySessionAndGetUser(ss, payload && payload.sessionToken);
    if (!currentUser) throw new Error('Sesi berakhir. Silakan login ulang.');

    const settings = getSettingsMap(ss);
    const lat = parseFloat(payload.lat);
    const lng = parseFloat(payload.lng);
    const hasValidGps = isValidCoordinates(lat, lng);

    if (currentUser.role !== 'Admin') {
      if (!hasValidGps) {
        throw new Error('Koordinat GPS tidak valid. Aktifkan GPS sebelum Checkout.');
      }
      const distance = calculateHaversineMeters(lat, lng, settings.latOutlet, settings.longOutlet);
      if (distance > settings.radiusMeter) {
        writeSecurityLog(ss, currentUser.nama, 'CHECK_OUT', 'OUT_OF_RADIUS', `Mencoba checkout dari jarak ${Math.round(distance)}m`, `${lat},${lng}`);
        throw new Error(`Checkout ditolak! Anda harus berada di outlet saat checkout. Jarak saat ini: ${Math.round(distance)}m (Maks: ${settings.radiusMeter}m).`);
      }
    }

    const shPresensi = ss.getSheetByName('Presensi');
    const dataPresensi = shPresensi.getDataRange().getValues();
    const now = new Date();
    const todayStr = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
    const timeOutStr = Utilities.formatDate(now, TIMEZONE, 'HH:mm:ss');

    let targetRowIndex = -1;
    let targetRecord = null;

    for (let i = 1; i < dataPresensi.length; i++) {
      const row = dataPresensi[i];
      if (String(row[0]).trim() === String(payload.idPresensi || '').trim()) {
        if (parseBooleanFlag(row[14])) throw new Error('Sesi kerja ini sudah di-checkout sebelumnya.');
        targetRowIndex = i + 1;
        targetRecord = row;
        break;
      }
    }

    if (targetRowIndex === -1) throw new Error('Data shift aktif tidak ditemukan.');

    const shiftEmpId = String(targetRecord[2]).trim();
    if (currentUser.role !== 'Admin' && shiftEmpId !== currentUser.id) {
      writeSecurityLog(ss, currentUser.nama, 'CHECK_OUT', 'CHEAT_ATTEMPT', `Mencoba checkout akun milik ${targetRecord[3]}`, `${lat},${lng}`);
      throw new Error('Pelanggaran: Anda hanya dapat melakukan checkout untuk sesi kerja Anda sendiri!');
    }

    const shiftDateStr = formatDateCell(targetRecord[1], ssTz) || todayStr;
    const jamMasukStr = formatTimeCell(targetRecord[5], ssTz);
    const previousMinutesToday = getCompletedMinutesToday(dataPresensi, shiftDateStr, shiftEmpId, String(targetRecord[0]), ssTz);
    const alreadyGotFullTimeToday = checkAlreadyGotFullTimeIncentive(dataPresensi, shiftDateStr, shiftEmpId, String(targetRecord[0]), ssTz);

    const calc = calculateWageAndOvertime(jamMasukStr, timeOutStr, previousMinutesToday, alreadyGotFullTimeToday);
    const latPulang = hasValidGps ? lat : settings.latOutlet;
    const lngPulang = hasValidGps ? lng : settings.longOutlet;

    shPresensi.getRange(targetRowIndex, 10).setNumberFormat('@');
    shPresensi.getRange(targetRowIndex, 10, 1, 10).setValues([[
      timeOutStr, latPulang, lngPulang, calc.durasiMenit, calc.lemburJam,
      true, calc.gajiPokok, calc.uangLembur, calc.insentifFullTime, calc.totalUpah
    ]]);

    writeSecurityLog(ss, currentUser.nama, 'CHECK_OUT', 'SUCCESS', `Durasi: ${calc.durasiMenit} mnt, Upah: Rp${calc.totalUpah}`, `${latPulang},${lngPulang}`);

    return {
      success: true,
      message: `Terima kasih, ${targetRecord[3]}! Durasi kerja: ${calc.durasiMenit} menit. Estimasi Upah Sesi: Rp${calc.totalUpah.toLocaleString('id-ID')}.`
    };

  } finally {
    lock.releaseLock();
  }
}

/**
 * 6. INPUT OMSET HARIAN & AUTO-CHECKOUT MASSAL (JAM >= 21:00 WIB)
 */
function submitOmsetHarian(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    initDatabase();

    const ss = getAppSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone();
    const currentUser = verifySessionAndGetUser(ss, payload && payload.sessionToken);
    if (!currentUser) throw new Error('Sesi tidak valid. Silakan login kembali.');

    const now = new Date();
    const todayStr = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
    const timeNowStr = Utilities.formatDate(now, TIMEZONE, 'HH:mm:ss');
    const currentHour = parseInt(Utilities.formatDate(now, TIMEZONE, 'HH'), 10);

    if (currentHour < 21) {
      writeSecurityLog(ss, currentUser.nama, 'INPUT_OMSET', 'DENIED_TIME', `Mencoba input omset sebelum jam 21:00 (${timeNowStr})`, '-');
      throw new Error(`Ditolak Server! Input omset hanya dapat dilakukan mulai pukul 21:00 WIB (Jam server: ${timeNowStr} WIB).`);
    }

    const shOmset = ss.getSheetByName('Omset_Harian');
    const dataOmset = shOmset.getDataRange().getValues();
    for (let i = 1; i < dataOmset.length; i++) {
      if (formatDateCell(dataOmset[i][0], ssTz) === todayStr) {
        throw new Error(`Omset tanggal ${todayStr} sudah diinput sebelumnya oleh ${dataOmset[i][4]}!`);
      }
    }

    const totalOmset = parseFloat(payload.totalOmset);
    if (isNaN(totalOmset) || totalOmset < 0) {
      throw new Error('Nominal omset tidak valid.');
    }
    const validFoto = validateImageBase64(payload.fotoBase64, 'Foto bukti struk / rekap kasir');

    const fileName = `OMSET_${todayStr}_${now.getTime()}.jpg`;
    const fotoUrl = saveBase64ToDrive(validFoto, fileName);
    const bonusPerKaryawan = Math.floor(totalOmset / 1000000) * 5000;

    appendRowWithTextCols(shOmset, [
      todayStr, timeNowStr, totalOmset, fotoUrl, currentUser.nama, bonusPerKaryawan
    ], [1, 2]);

    const settings = getSettingsMap(ss);
    const reqLat = parseFloat(payload.lat);
    const reqLng = parseFloat(payload.lng);
    const hasValidGps = isValidCoordinates(reqLat, reqLng);
    const latPulang = hasValidGps ? reqLat : settings.latOutlet;
    const lngPulang = hasValidGps ? reqLng : settings.longOutlet;

    const shPresensi = ss.getSheetByName('Presensi');
    const dataPresensi = shPresensi.getDataRange().getValues();
    let autoCheckedOutNames = [];

    for (let i = 1; i < dataPresensi.length; i++) {
      const row = dataPresensi[i];
      if (!row[0]) continue;
      const rowDate = formatDateCell(row[1], ssTz);
      const isFinished = parseBooleanFlag(row[14]);

      if (rowDate === todayStr && !isFinished) {
        const rowIndex = i + 1;
        const empId = String(row[2]).trim();
        const empName = String(row[3]);
        const jamMasukStr = formatTimeCell(row[5], ssTz);

        const currentSheetData = shPresensi.getDataRange().getValues();
        const prevMinutes = getCompletedMinutesToday(currentSheetData, todayStr, empId, String(row[0]), ssTz);
        const alreadyFullTime = checkAlreadyGotFullTimeIncentive(currentSheetData, todayStr, empId, String(row[0]), ssTz);

        const calc = calculateWageAndOvertime(jamMasukStr, timeNowStr, prevMinutes, alreadyFullTime);

        shPresensi.getRange(rowIndex, 10).setNumberFormat('@');
        shPresensi.getRange(rowIndex, 10, 1, 10).setValues([[
          timeNowStr, latPulang, lngPulang, calc.durasiMenit, calc.lemburJam,
          true, calc.gajiPokok, calc.uangLembur, calc.insentifFullTime, calc.totalUpah
        ]]);

        autoCheckedOutNames.push(empName);
      }
    }

    writeSecurityLog(ss, currentUser.nama, 'INPUT_OMSET', 'SUCCESS', `Omset: Rp${totalOmset}, AutoCheckout: ${autoCheckedOutNames.join(', ')}`, hasValidGps ? `${latPulang},${lngPulang}` : '-');

    const checkoutInfo = autoCheckedOutNames.length > 0
      ? `Auto-Checkout otomatis berhasil untuk: ${autoCheckedOutNames.join(', ')}.`
      : 'Tidak ada kru aktif yang perlu di-checkout.';

    return {
      success: true,
      message: `Laporan Omset Rp${totalOmset.toLocaleString('id-ID')} tersimpan! Bonus tiap kru: Rp${bonusPerKaryawan.toLocaleString('id-ID')}. ${checkoutInfo}`
    };

  } finally {
    lock.releaseLock();
  }
}

/**
 * 7. FUNGSI KHUSUS ADMIN
 */
function assertAdminAccess(ss, sessionToken, actionName) {
  const user = verifySessionAndGetUser(ss, sessionToken);
  if (!user) {
    throw new Error('Sesi telah berakhir. Silakan login kembali.');
  }
  if (user.role !== 'Admin') {
    writeSecurityLog(ss, user.nama, actionName, 'HACK_ATTEMPT', 'Kru non-admin mencoba memanggil fungsi Admin!', '-');
    throw new Error('PELANGGARAN KEAMANAN: Akun Anda bukan Admin!');
  }
  return user;
}

function saveEmployeeAdmin(payload) {
  initDatabase();
  const ss = getAppSpreadsheet();
  const adminUser = assertAdminAccess(ss, payload && payload.sessionToken, 'ADMIN_SAVE_EMP');

  const sh = ss.getSheetByName('Karyawan');
  const data = sh.getDataRange().getValues();

  const cleanName = String(payload.nama || '').replace(/\s+/g, ' ').trim();
  const cleanPin = String(payload.pin !== undefined && payload.pin !== '' ? payload.pin : '123456').trim();
  const cleanRole = payload.role === 'Admin' ? 'Admin' : 'User';
  const isAktif = payload.aktif === undefined ? true : parseBooleanFlag(payload.aktif);

  if (!cleanName || !cleanPin) {
    throw new Error('Nama Lengkap dan PIN Akses wajib diisi.');
  }
  if (cleanPin.length < 4) {
    throw new Error('PIN Akses minimal 4 karakter/angka.');
  }

  for (let i = 1; i < data.length; i++) {
    const existingId = String(data[i][0]).trim();
    const existingName = normalizeName(data[i][1]);
    if (existingName === normalizeName(cleanName) && existingId !== String(payload.id || '').trim()) {
      throw new Error(`Nama "${cleanName}" sudah terdaftar dengan ID ${existingId}. Gunakan nama pembeda!`);
    }
  }

  if (payload.id) {
    const targetId = String(payload.id).trim();
    if (targetId === adminUser.id && (!isAktif || cleanRole !== 'Admin')) {
      throw new Error('Anda tidak dapat menonaktifkan atau menurunkan role akun Admin Anda sendiri.');
    }
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === targetId) {
        const keterangan = payload.keterangan !== undefined ? String(payload.keterangan) : (data[i][2] || '-');
        sh.getRange(i + 1, 6).setNumberFormat('@');
        sh.getRange(i + 1, 2, 1, 5).setValues([[
          cleanName,
          keterangan,
          cleanRole,
          isAktif,
          cleanPin
        ]]);
        writeSecurityLog(ss, adminUser.nama, 'ADMIN_UPDATE_EMP', 'SUCCESS', `Update kru ${cleanName} (${targetId})`, '-');
        return { success: true, message: `Data ${cleanName} berhasil diperbarui.` };
      }
    }
    throw new Error('ID Kru tidak ditemukan.');
  }

  let maxNum = 0;
  for (let i = 1; i < data.length; i++) {
    const match = String(data[i][0]).match(/EMP-(\d+)/);
    if (match) maxNum = Math.max(maxNum, parseInt(match[1], 10));
  }
  const newId = 'EMP-' + String(maxNum + 1).padStart(3, '0');
  const keterangan = payload.keterangan !== undefined ? String(payload.keterangan) : '-';

  appendRowWithTextCols(sh, [newId, cleanName, keterangan, cleanRole, isAktif, cleanPin], [6]);
  writeSecurityLog(ss, adminUser.nama, 'ADMIN_ADD_EMP', 'SUCCESS', `Tambah kru ${cleanName} (${newId})`, '-');

  return { success: true, message: `Kru baru ${cleanName} (${newId}) berhasil ditambahkan.` };
}

function deleteEmployeeAdmin(payload) {
  initDatabase();
  const ss = getAppSpreadsheet();
  const adminUser = assertAdminAccess(ss, payload && payload.sessionToken, 'ADMIN_DELETE_EMP');

  const sh = ss.getSheetByName('Karyawan');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(payload.idKaryawan || '').trim()) {
      if (String(data[i][0]).trim() === adminUser.id) {
        throw new Error('Anda tidak dapat menghapus akun Admin Anda sendiri yang sedang digunakan.');
      }
      const deletedName = data[i][1];
      sh.deleteRow(i + 1);
      writeSecurityLog(ss, adminUser.nama, 'ADMIN_DELETE_EMP', 'SUCCESS', `Hapus kru ${deletedName} (${payload.idKaryawan})`, '-');
      return { success: true, message: `Data ${deletedName} berhasil dihapus.` };
    }
  }
  throw new Error('ID Kru tidak ditemukan.');
}

function calibrateOutletGpsAdmin(payload) {
  initDatabase();
  const ss = getAppSpreadsheet();
  const adminUser = assertAdminAccess(ss, payload && payload.sessionToken, 'ADMIN_CALIBRATE_GPS');

  const lat = parseNumberValue(payload.lat);
  const lng = parseNumberValue(payload.lng);
  const radius = parseNumberValue(payload.radius !== undefined && payload.radius !== '' ? payload.radius : DEFAULT_RADIUS_METER);

  if (!isValidCoordinates(lat, lng)) {
    throw new Error('Koordinat GPS outlet tidak valid.');
  }
  if (isNaN(radius) || radius <= 0) {
    throw new Error('Radius toleransi harus lebih dari 0 meter.');
  }

  const sh = ss.getSheetByName('Pengaturan');
  const data = sh.getDataRange().getValues();
  const updates = {
    'Lat_Outlet': lat,
    'Long_Outlet': lng,
    'Radius_Meter': radius
  };
  const updated = {};

  for (let i = 1; i < data.length; i++) {
    const param = String(data[i][0] || '').trim();
    if (updates[param] !== undefined) {
      sh.getRange(i + 1, 2).setValue(updates[param]);
      updated[param] = true;
    }
  }

  Object.keys(updates).forEach(param => {
    if (!updated[param]) {
      sh.appendRow([param, updates[param]]);
    }
  });

  writeSecurityLog(ss, adminUser.nama, 'ADMIN_CALIBRATE_GPS', 'SUCCESS', `Set GPS ke ${lat}, ${lng} (R:${radius}m)`, `${lat},${lng}`);

  return {
    success: true,
    message: `Koordinat GPS Outlet Teh Tawa berhasil dikalibrasi (Radius: ${radius} meter).`
  };
}

/**
 * 8. RUMUS KALKULASI HAVERSINE, GAJI, LEMBUR & GOOGLE DRIVE
 */
function calculateHaversineMeters(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const toRad = deg => (deg * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a =
    Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
    Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function calculateWageAndOvertime(jamMasukStr, jamPulangStr, previousMinutesToday, alreadyGotFullTimeToday) {
  const inMatch = String(jamMasukStr || '').match(/^(\d{1,2}):(\d{2})/);
  const outMatch = String(jamPulangStr || '').match(/^(\d{1,2}):(\d{2})/);
  if (!inMatch || !outMatch) {
    throw new Error('Format jam masuk/pulang tidak valid.');
  }

  const inMinutes = Number(inMatch[1]) * 60 + Number(inMatch[2]);
  let outMinutes = Number(outMatch[1]) * 60 + Number(outMatch[2]);
  if (outMinutes < inMinutes) outMinutes += 24 * 60;

  const durasiMenit = Math.max(0, outMinutes - inMinutes);
  const menitReguler = Math.min(durasiMenit, 360);
  const menitLembur = Math.max(0, durasiMenit - 360);

  const lemburJam = Math.round((menitLembur / 60) * 100) / 100;
  const gajiPokok = Math.round((menitReguler / 60) * 5000);
  const uangLembur = Math.round((menitLembur / 60) * 5000);

  const totalMenitHariIni = previousMinutesToday + durasiMenit;
  let insentifFullTime = 0;
  if (totalMenitHariIni >= 720 && !alreadyGotFullTimeToday) {
    insentifFullTime = 10000;
  }

  return {
    durasiMenit,
    lemburJam,
    gajiPokok,
    uangLembur,
    insentifFullTime,
    totalUpah: gajiPokok + uangLembur + insentifFullTime
  };
}

function getCompletedMinutesToday(dataPresensi, todayStr, empId, excludePresensiId, ssTz) {
  let total = 0;
  for (let i = 1; i < dataPresensi.length; i++) {
    const row = dataPresensi[i];
    if (!row[0] || String(row[0]).trim() === excludePresensiId) continue;
    const isFinished = parseBooleanFlag(row[14]);
    if (formatDateCell(row[1], ssTz) === todayStr && String(row[2]).trim() === empId && isFinished) {
      total += Number(row[12] || 0);
    }
  }
  return total;
}

function checkAlreadyGotFullTimeIncentive(dataPresensi, todayStr, empId, excludePresensiId, ssTz) {
  for (let i = 1; i < dataPresensi.length; i++) {
    const row = dataPresensi[i];
    if (!row[0] || String(row[0]).trim() === excludePresensiId) continue;
    if (formatDateCell(row[1], ssTz) === todayStr && String(row[2]).trim() === empId && Number(row[17] || 0) > 0) {
      return true;
    }
  }
  return false;
}

function saveBase64ToDrive(base64Data, fileName) {
  const folders = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);

  const splitBase64 = base64Data.split(',');
  const contentType = splitBase64[0].match(/:(.*?);/) ? splitBase64[0].match(/:(.*?);/)[1] : 'image/jpeg';
  const byteCharacters = Utilities.base64Decode(splitBase64[1].trim());
  const blob = Utilities.newBlob(byteCharacters, contentType, fileName);

  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function getSettingsMap(ss) {
  const data = ss.getSheetByName('Pengaturan').getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    map[String(data[i][0] || '').trim()] = data[i][1];
  }
  const lat = parseNumberValue(map['Lat_Outlet']);
  const lng = parseNumberValue(map['Long_Outlet']);
  const radius = parseNumberValue(map['Radius_Meter']);
  return {
    latOutlet: !isNaN(lat) && lat >= -90 && lat <= 90 ? lat : DEFAULT_OUTLET_LAT,
    longOutlet: !isNaN(lng) && lng >= -180 && lng <= 180 ? lng : DEFAULT_OUTLET_LNG,
    radiusMeter: !isNaN(radius) && radius > 0 ? radius : DEFAULT_RADIUS_METER
  };
}

function formatDateCell(val, ssTimeZone) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    const tz = val.getFullYear() < 1970 ? (ssTimeZone || Session.getScriptTimeZone() || TIMEZONE) : TIMEZONE;
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function formatTimeCell(val, ssTimeZone) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    const tz = val.getFullYear() < 1970 ? (ssTimeZone || Session.getScriptTimeZone() || TIMEZONE) : TIMEZONE;
    return Utilities.formatDate(val, tz, 'HH:mm:ss');
  }
  return String(val).trim();
}
