// ============================================================
// SISTEM PENDAFTARAN ASASI UMS
// Code.gs - Google Apps Script Backend
// ============================================================

// ---------- SPREADSHEET CONFIG ----------
// Jika anda menggunakan Standalone Script (bukan Container-bound),
// isi ID Google Sheets anda di sini.
// Cara dapatkan ID: buka Google Sheets → tengok URL:
//   https://docs.google.com/spreadsheets/d/[INI_LAH_ID_NYA]/edit
// Biarkan kosong ('') jika script dibuat dari dalam Google Sheets (Extensions > Apps Script).
const SPREADSHEET_ID = '';

/**
 * Fungsi pembantu utama — dapatkan Spreadsheet sama ada:
 * 1. Melalui SPREADSHEET_ID jika diisi, ATAU
 * 2. Melalui getActiveSpreadsheet() jika script terikat (container-bound)
 */
function _getSpreadsheet() {
  // Option 1 — Standalone script: user filled in SPREADSHEET_ID above
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
  }
  // Option 2 — Container-bound script (created via Sheets → Extensions → Apps Script)
  const ss = SpreadsheetApp.getActive();
  if (!ss) {
    throw new Error(
      'Spreadsheet tidak dijumpai.\n\n' +
      'Sila lakukan SALAH SATU daripada ini:\n\n' +
      'CARA 1 (disyorkan):\n' +
      '  Buka Google Sheets anda → klik Extensions → Apps Script.\n' +
      '  Ini akan mengikat script kepada Sheets secara automatik.\n\n' +
      'CARA 2 (Standalone Script):\n' +
      '  Salin ID Google Sheets anda (dari URL) dan isi dalam\n' +
      '  pembolehubah SPREADSHEET_ID di bahagian atas Code.gs.'
    );
  }
  return ss;
}

// ---------- CONSTANTS ----------
const SHEETS = {
  ORIGINAL_DB:  'ORIGINAL_DATABASE',
  REG_LOG:      'REGISTRATION_LOG',
  DATA_BAHARU:  'DATA_BAHARU',
  LOG_AKTIVITI: 'LOG_AKTIVITI',
  SETTINGS:     'SETTINGS'
};

const INCOME_BRACKETS = [
  { kategori: 'B1',  min: 0,     max: 2559,    julat: 'Kurang daripada RM2,560' },
  { kategori: 'B2',  min: 2560,  max: 3439,    julat: 'RM2,560 – RM3,439'       },
  { kategori: 'B3',  min: 3440,  max: 4309,    julat: 'RM3,440 – RM4,309'       },
  { kategori: 'B4',  min: 4310,  max: 5249,    julat: 'RM4,310 – RM5,249'       },
  { kategori: 'M1',  min: 5250,  max: 6339,    julat: 'RM5,250 – RM6,339'       },
  { kategori: 'M2',  min: 6340,  max: 7689,    julat: 'RM6,340 – RM7,689'       },
  { kategori: 'M3',  min: 7690,  max: 9449,    julat: 'RM7,690 – RM9,449'       },
  { kategori: 'M4',  min: 9450,  max: 11819,   julat: 'RM9,450 – RM11,819'      },
  { kategori: 'T20', min: 11820, max: Infinity, julat: 'Lebih daripada RM11,819' }
];

const ASASI_PROGRAMS = [
  'UH0010001-ASASI SAINS',
  'UH0010002-ASASI TEKNOLOGI MAKLUMAT',
  'UH0010003-ASASI AGRISAINS',
  'UH0010004-ASASI SAINS SOSIAL'
];

const NEGERI_LIST = [
  'Johor','Kedah','Kelantan','Melaka','Negeri Sembilan','Pahang',
  'Pulau Pinang','Perak','Perlis','Sabah','Sarawak','Selangor',
  'Terengganu','Wilayah Persekutuan Kuala Lumpur',
  'Wilayah Persekutuan Labuan','Wilayah Persekutuan Putrajaya'
];

/** Names used in DOSM administrative_1_state.geojson */
const NEGERI_GEO_NAMES = [
  'Johor','Kedah','Kelantan','Melaka','Negeri Sembilan','Pahang',
  'Pulau Pinang','Perak','Perlis','Sabah','Sarawak','Selangor',
  'Terengganu','W.P. Kuala Lumpur','W.P. Labuan','W.P. Putrajaya'
];

/**
 * Map spreadsheet / form negeri labels → GeoJSON state property.
 */
function _negeriToGeoName(raw) {
  if (!raw) return null;
  const s = raw.toString().trim();
  if (!s) return null;

  const lower = s.toLowerCase().replace(/\s+/g, ' ');

  const aliases = {
    'johor': 'Johor',
    'kedah': 'Kedah',
    'kelantan': 'Kelantan',
    'melaka': 'Melaka',
    'malacca': 'Melaka',
    'negeri sembilan': 'Negeri Sembilan',
    'pahang': 'Pahang',
    'pulau pinang': 'Pulau Pinang',
    'penang': 'Pulau Pinang',
    'perak': 'Perak',
    'perlis': 'Perlis',
    'sabah': 'Sabah',
    'sarawak': 'Sarawak',
    'selangor': 'Selangor',
    'terengganu': 'Terengganu',
    'wilayah persekutuan kuala lumpur': 'W.P. Kuala Lumpur',
    'wp kuala lumpur': 'W.P. Kuala Lumpur',
    'kuala lumpur': 'W.P. Kuala Lumpur',
    'w.p. kuala lumpur': 'W.P. Kuala Lumpur',
    'wilayah persekutuan labuan': 'W.P. Labuan',
    'wp labuan': 'W.P. Labuan',
    'labuan': 'W.P. Labuan',
    'w.p. labuan': 'W.P. Labuan',
    'wilayah persekutuan putrajaya': 'W.P. Putrajaya',
    'wp putrajaya': 'W.P. Putrajaya',
    'putrajaya': 'W.P. Putrajaya',
    'w.p. putrajaya': 'W.P. Putrajaya'
  };

  if (aliases[lower]) return aliases[lower];

  const wpFromList = {
    'Wilayah Persekutuan Kuala Lumpur': 'W.P. Kuala Lumpur',
    'Wilayah Persekutuan Labuan': 'W.P. Labuan',
    'Wilayah Persekutuan Putrajaya': 'W.P. Putrajaya'
  };

  for (let i = 0; i < NEGERI_LIST.length; i++) {
    if (NEGERI_LIST[i].toLowerCase() === lower) {
      return wpFromList[NEGERI_LIST[i]] || NEGERI_LIST[i];
    }
  }

  if (wpFromList[s]) return wpFromList[s];

  return NEGERI_GEO_NAMES.indexOf(s) >= 0 ? s : null;
}

// ---------- ENTRY POINT ----------
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sistem Pendaftaran Asasi UMS')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- INITIAL SETUP ----------
/**
 * Run this ONCE manually from the Apps Script editor to create all sheets.
 */
function setupSystem() {
  const ss = _getSpreadsheet();

  const configs = [
    {
      name: SHEETS.ORIGINAL_DB,
      headers: ['Nomatrik','KP','Nama','Jantina','AgamaBM','KaumBM',
                'NoTelBimBit','NamaProgram','Saluran','Alamat','Alamat1',
                'Poskod','Bandar','Negeri','StatusPengajian','PendapatanKeluarga']
    },
    {
      name: SHEETS.REG_LOG,
      headers: ['LogID','Nomatrik','KP','Nama','Intake','TimestampAttendance',
                'AttendanceOrder','DokumenLengkap','PendaftaranDiterima','CatatanFail',
                'PendapatanKeluarga_Final','KategoriPendapatan','JulatPendapatan',
                'StatusBKA','OfficerEmail','LastUpdatedTimestamp',
                'PengesahanPendapatan']
    },
    {
      name: SHEETS.DATA_BAHARU,
      headers: ['Nomatrik','KP','Nama','Jantina','AgamaBM','KaumBM',
                'NoTelBimBit','NamaProgram','Saluran','Alamat','Alamat1',
                'Poskod','Bandar','Negeri','Intake','TimestampAdded','OfficerEmail']
    },
    {
      name: SHEETS.LOG_AKTIVITI,
      headers: ['LogEntryID','Timestamp','OfficerEmail','Nomatrik',
                'ActionType','OldValue','NewValue','Notes']
    },
    {
      name: SHEETS.SETTINGS,
      headers: ['Key','Value']
    }
  ];

  configs.forEach(cfg => {
    let sheet = ss.getSheetByName(cfg.name);
    if (!sheet) {
      sheet = ss.insertSheet(cfg.name);
      sheet.appendRow(cfg.headers);
      sheet.getRange(1, 1, 1, cfg.headers.length).setFontWeight('bold').setBackground('#1a237e').setFontColor('#ffffff');
    }
  });

  // Seed SETTINGS if empty
  const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  const settingsData  = settingsSheet.getDataRange().getValues();
  const keys          = settingsData.map(r => r[0]);

  if (!keys.includes('CURRENT_INTAKE')) {
    settingsSheet.appendRow(['CURRENT_INTAKE', '1']);
  }
  if (!keys.includes('AllowedOfficerEmails')) {
    const email = Session.getActiveUser().getEmail();
    settingsSheet.appendRow(['AllowedOfficerEmails', email || '*']);
  }

  return 'Setup selesai. Semua sheet telah dibuat.';
}

// ---------- AUTHORIZATION ----------
function _checkAuth() {
  const email = Session.getActiveUser().getEmail();
  const ss    = _getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (!sheet) return true;

  const data    = sheet.getDataRange().getValues();
  const emailRow = data.find(r => r[0] === 'AllowedOfficerEmails');
  if (!emailRow) return true;

  const allowed = emailRow[1].toString().split(',').map(e => e.trim().toLowerCase());
  return allowed.includes('*') || allowed.includes(email.toLowerCase());
}

// ---------- USER INFO ----------
function getUserInfo() {
  return {
    email:        Session.getActiveUser().getEmail(),
    intake:       _getCurrentIntake(),
    isAuthorized: _checkAuth()
  };
}

// ---------- SETTINGS ----------
function _getCurrentIntake() {
  const ss    = _getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (!sheet) return 1;
  const data = sheet.getDataRange().getValues();
  const row  = data.find(r => r[0] === 'CURRENT_INTAKE');
  return row ? parseInt(row[1]) : 1;
}

function getCurrentIntake() {
  return _getCurrentIntake();
}

function setCurrentIntake(intakeNumber) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };
  const email     = Session.getActiveUser().getEmail();
  const oldIntake = _getCurrentIntake();

  const ss    = _getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  const data  = sheet.getDataRange().getValues();

  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === 'CURRENT_INTAKE') {
      sheet.getRange(i + 1, 2).setValue(intakeNumber.toString());
      break;
    }
  }

  _logActivity({
    officerEmail: email,
    nomatrik:    '-',
    actionType:  'IntakeSwitch',
    oldValue:    oldIntake.toString(),
    newValue:    intakeNumber.toString(),
    notes:       `Tukar dari Intake ${oldIntake} ke Intake ${intakeNumber}`
  });

  return { success: true, intake: intakeNumber };
}

// ---------- LOOKUP HELPERS ----------
function _getSheet(name) {
  return _getSpreadsheet().getSheetByName(name);
}

function _sheetToObjects(sheet) {
  const data    = sheet.getDataRange().getValues();
  if (data.length < 2) return { headers: data[0] || [], rows: [] };
  const headers = data[0];
  const rows    = data.slice(1).map((row, idx) => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    obj._rowIndex = idx + 2; // 1-based, +1 for header
    return obj;
  });
  return { headers, rows };
}

function findStudentByMatrik(nomatrik) {
  nomatrik = nomatrik.toString().trim().toUpperCase();

  // Search ORIGINAL_DATABASE
  const origSheet = _getSheet(SHEETS.ORIGINAL_DB);
  const { rows: origRows } = _sheetToObjects(origSheet);
  const origMatch = origRows.find(r => r.Nomatrik?.toString().trim().toUpperCase() === nomatrik);
  if (origMatch) {
    origMatch._source = 'ORIGINAL_DATABASE';
    return { found: true, student: origMatch };
  }

  // Search DATA_BAHARU
  const baruSheet = _getSheet(SHEETS.DATA_BAHARU);
  const { rows: baruRows } = _sheetToObjects(baruSheet);
  const baruMatch = baruRows.find(r => r.Nomatrik?.toString().trim().toUpperCase() === nomatrik);
  if (baruMatch) {
    baruMatch._source = 'DATA_BAHARU';
    return { found: true, student: baruMatch };
  }

  return { found: false, student: null };
}

function _normalizeNomatrik(nomatrik) {
  return nomatrik.toString().trim().toUpperCase();
}

function _normalizeIntake(intake) {
  const n = parseInt(intake, 10);
  return isNaN(n) ? null : n;
}

/** Normalize Semakan Fail values from sheet or form (Ya / Tidak / Pending). */
function _normalizeSemakanValue(val) {
  if (val === null || val === undefined || val === '') return '';
  const s = val.toString().trim();
  if (!s) return '';
  const lower = s.toLowerCase();
  if (lower === 'ya' || lower === 'yes' || lower === 'y' || val === true) return 'Ya';
  if (lower === 'tidak' || lower === 'no' || lower === 'n' || val === false) return 'Tidak';
  if (lower === 'pending') return 'Pending';
  return s;
}

/**
 * Find registration log for nomatrik + intake.
 * If duplicate rows exist, prefer the row with AttendanceOrder (Section 1 complete).
 */
function _getRegLog(nomatrik, intake) {
  nomatrik = _normalizeNomatrik(nomatrik);
  const intakeNum = _normalizeIntake(intake);
  const sheet = _getSheet(SHEETS.REG_LOG);
  const { rows } = _sheetToObjects(sheet);

  const matches = rows.filter(r =>
    _normalizeNomatrik(r.Nomatrik) === nomatrik &&
    _normalizeIntake(r.Intake) === intakeNum
  );
  if (!matches.length) return null;

  const withAttendance = matches.filter(r => r.AttendanceOrder && String(r.AttendanceOrder).trim() !== '');
  const pool = withAttendance.length ? withAttendance : matches;
  return pool[pool.length - 1];
}

// ---------- SECTION 1: SERAHAN FAIL (ATTENDANCE) ----------
function logAttendance(nomatrik) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };

  const email  = Session.getActiveUser().getEmail();
  const intake = _getCurrentIntake();
  nomatrik     = nomatrik.toString().trim().toUpperCase();

  const found = findStudentByMatrik(nomatrik);
  if (!found.found) {
    return { success: false, notFound: true, message: 'Pelajar tiada dalam senarai asal' };
  }

  const student     = found.student;
  const existingLog = _getRegLog(nomatrik, intake);

  // Already attended
  if (existingLog && existingLog.TimestampAttendance) {
    return {
      success:       true,
      alreadyExists: true,
      message:       `⚠️ Kehadiran pelajar telah direkodkan sebelum ini (No. Giliran: ${existingLog.AttendanceOrder})`,
      student:       student,
      log:           existingLog
    };
  }

  const sheet = _getSheet(SHEETS.REG_LOG);
  const now   = new Date();

  // Compute next attendance order
  const { rows: allLogs } = _sheetToObjects(sheet);
  const intakeLogs = allLogs.filter(r => parseInt(r.Intake) === intake && r.AttendanceOrder);
  const maxOrder   = intakeLogs.reduce((m, r) => Math.max(m, parseInt(r.AttendanceOrder) || 0), 0);
  const newOrder   = maxOrder + 1;

  if (existingLog) {
    // Row exists but no attendance timestamp yet — update it
    sheet.getRange(existingLog._rowIndex, 6).setValue(now);    // TimestampAttendance
    sheet.getRange(existingLog._rowIndex, 7).setValue(newOrder); // AttendanceOrder
    sheet.getRange(existingLog._rowIndex, 15).setValue(email);
    sheet.getRange(existingLog._rowIndex, 16).setValue(now);
  } else {
    sheet.appendRow([
      'LOG-' + Utilities.getUuid(),
      student.Nomatrik,
      student.KP,
      student.Nama,
      intake,
      now,
      newOrder,
      'Pending',
      'Pending',
      '',
      _getRowField(student, ['PendapatanKeluarga', 'Pendapatan Keluarga']) || '',
      '', '', 'Pending',
      email, now
    ]);
  }

  _logActivity({
    officerEmail: email,
    nomatrik:    nomatrik,
    actionType:  'Attendance',
    oldValue:    '',
    newValue:    newOrder.toString(),
    notes:       `Kehadiran direkod - No. Giliran: ${newOrder}`
  });

  return {
    success:        true,
    message:        `✅ Berjaya! No. Giliran: ${newOrder}`,
    student:        student,
    attendanceOrder: newOrder
  };
}

function getAttendanceList() {
  if (!_checkAuth()) return [];
  const intake = _getCurrentIntake();
  const sheet  = _getSheet(SHEETS.REG_LOG);
  const { rows } = _sheetToObjects(sheet);

  return rows
    .filter(r => parseInt(r.Intake) === intake && r.AttendanceOrder)
    .sort((a, b) => parseInt(a.AttendanceOrder) - parseInt(b.AttendanceOrder))
    .map(r => ({
      AttendanceOrder:    r.AttendanceOrder,
      Nomatrik:           r.Nomatrik,
      Nama:               r.Nama,
      TimestampAttendance: r.TimestampAttendance
        ? Utilities.formatDate(new Date(r.TimestampAttendance), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss')
        : '',
      DokumenLengkap:     r.DokumenLengkap,
      PendaftaranDiterima: r.PendaftaranDiterima,
      StatusBKA:          r.StatusBKA
    }));
}

// ---------- SECTION 2: SEMAKAN FAIL ----------
function getSemakanFailInfo(nomatrik) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };
  nomatrik = nomatrik.toString().trim().toUpperCase();
  const intake = _getCurrentIntake();

  const found = findStudentByMatrik(nomatrik);
  if (!found.found) return { success: false, message: 'Pelajar tidak dijumpai' };

  const log = _getRegLog(nomatrik, intake);

  // --- GATE: must complete Section 1 first ---
  if (!log || !log.AttendanceOrder) {
    return {
      success: false,
      blockSection: 1,
      message: 'Pelajar belum mendaftar kehadiran. Sila rekod kehadiran di Bahagian 1 (Serahan Fail) dahulu.'
    };
  }

  return {
    success: true,
    student: found.student,
    log: {
      AttendanceOrder:     log.AttendanceOrder,
      DokumenLengkap:      _normalizeSemakanValue(log.DokumenLengkap) || 'Pending',
      PendaftaranDiterima: _normalizeSemakanValue(log.PendaftaranDiterima) || 'Pending',
      CatatanFail:         log.CatatanFail || ''
    }
  };
}

function updateSemakanFail(nomatrik, dokumenLengkap, pendaftaranDiterima, catatan) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };

  const email  = Session.getActiveUser().getEmail();
  const intake = _getCurrentIntake();
  nomatrik     = _normalizeNomatrik(nomatrik);

  dokumenLengkap      = _normalizeSemakanValue(dokumenLengkap);
  pendaftaranDiterima = _normalizeSemakanValue(pendaftaranDiterima);
  catatan             = (catatan || '').toString().trim();

  if (dokumenLengkap !== 'Ya' && dokumenLengkap !== 'Tidak') {
    return { success: false, message: 'Sila pilih status Dokumen Lengkap (Ya / Tidak)' };
  }
  if (pendaftaranDiterima !== 'Ya' && pendaftaranDiterima !== 'Tidak') {
    return { success: false, message: 'Sila pilih status Pendaftaran Diterima (Ya / Tidak)' };
  }

  const found = findStudentByMatrik(nomatrik);
  if (!found.found) return { success: false, message: 'Pelajar tidak dijumpai' };

  const student     = found.student;
  const sheet       = _getSheet(SHEETS.REG_LOG);
  const now         = new Date();
  let existingLog   = _getRegLog(nomatrik, intake);

  if (!existingLog || !existingLog.AttendanceOrder) {
    return {
      success: false,
      blockSection: 1,
      message: 'Pelajar belum mendaftar kehadiran. Sila rekod kehadiran di Bahagian 1 (Serahan Fail) dahulu.'
    };
  }

  const ri = existingLog._rowIndex;
  sheet.getRange(ri, 8).setValue(dokumenLengkap);
  sheet.getRange(ri, 9).setValue(pendaftaranDiterima);
  sheet.getRange(ri, 10).setValue(catatan || '');
  sheet.getRange(ri, 15).setValue(email);
  sheet.getRange(ri, 16).setValue(now);

  const updatedLog = _getRegLog(nomatrik, intake);

  _logActivity({
    officerEmail: email,
    nomatrik:    nomatrik,
    actionType:  'SemakanFail',
    oldValue:    `${_normalizeSemakanValue(existingLog.DokumenLengkap)}|${_normalizeSemakanValue(existingLog.PendaftaranDiterima)}`,
    newValue:    `${dokumenLengkap}|${pendaftaranDiterima}`,
    notes:       catatan
  });

  return {
    success: true,
    message: 'Semakan fail berjaya disimpan ✅',
    log: updatedLog ? {
      DokumenLengkap:      _normalizeSemakanValue(updatedLog.DokumenLengkap),
      PendaftaranDiterima: _normalizeSemakanValue(updatedLog.PendaftaranDiterima),
      CatatanFail:         updatedLog.CatatanFail || '',
      AttendanceOrder:     updatedLog.AttendanceOrder
    } : null
  };
}

// ---------- SECTION 3: SEMAKAN BKA ----------

/**
 * Read a field from a sheet row object (flexible header names / spacing).
 */
function _getRowField(row, candidates) {
  if (!row) return null;
  for (let i = 0; i < candidates.length; i++) {
    const v = row[candidates[i]];
    if (v !== null && v !== undefined && String(v).trim() !== '') return v;
  }
  const norm = function(s) {
    return s.toString().toLowerCase().replace(/[\s_]/g, '');
  };
  const keys = Object.keys(row).filter(function(k) {
    return k !== '_rowIndex' && k !== '_source';
  });
  for (let i = 0; i < candidates.length; i++) {
    const want = norm(candidates[i]);
    for (let k = 0; k < keys.length; k++) {
      if (norm(keys[k]) === want) {
        const v = row[keys[k]];
        if (v !== null && v !== undefined && String(v).trim() !== '') return v;
      }
    }
  }
  return null;
}

/**
 * Parse income: RM3000, RM 3,000, 3000, 3,000.50, or plain number from Sheets.
 */
function _parseIncome(val) {
  if (val === null || val === undefined || val === '') return NaN;
  if (typeof val === 'number' && !isNaN(val)) return val;

  let s = val.toString().trim();
  if (!s) return NaN;

  s = s.replace(/RM/gi, '').replace(/\s+/g, '');

  if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (s.indexOf(',') >= 0) {
    const parts = s.split(',');
    if (parts.length === 2 && parts[1].length <= 2) {
      s = parts[0].replace(/\./g, '') + '.' + parts[1];
    } else {
      s = s.replace(/,/g, '');
    }
  }

  const n = parseFloat(s);
  return isNaN(n) ? NaN : n;
}

/**
 * Resolve household income: REGISTRATION_LOG (saved) → ORIGINAL_DATABASE / DATA_BAHARU.
 */
function _resolveStudentIncome(student, log) {
  const tryParse = function(raw, source) {
    const n = _parseIncome(raw);
    if (!isNaN(n) && n >= 0) return { incomeValue: n, incomeRaw: raw, incomeSource: source };
    return null;
  };

  if (log) {
    const fromLog = _getRowField(log, ['PendapatanKeluarga_Final', 'PendapatanKeluarga']);
    const hit = tryParse(fromLog, 'log');
    if (hit && hit.incomeValue > 0) return hit;
  }

  if (student) {
    const fromDb = _getRowField(student, [
      'PendapatanKeluarga', 'Pendapatan Keluarga', 'Pendapatan_Keluarga',
      'pendapatan keluarga', 'PENDAPATANKELUARGA'
    ]);
    const hit = tryParse(fromDb, 'database');
    if (hit && hit.incomeValue > 0) return hit;
  }

  return { incomeValue: NaN, incomeRaw: null, incomeSource: null };
}

function _serializeBkaLog(log) {
  if (!log) return null;
  return {
    StatusBKA:           log.StatusBKA || 'Pending',
    KategoriPendapatan:  log.KategoriPendapatan || '',
    JulatPendapatan:     log.JulatPendapatan || '',
    PendapatanKeluarga_Final: log.PendapatanKeluarga_Final,
    PengesahanPendapatan: log.PengesahanPendapatan || 'Tidak'
  };
}

function calculateKategoriPendapatan(pendapatan) {
  pendapatan = _parseIncome(pendapatan);
  if (isNaN(pendapatan) || pendapatan < 0) return null;

  for (const b of INCOME_BRACKETS) {
    if (pendapatan >= b.min && pendapatan <= b.max) {
      return {
        kategori:  b.kategori,
        julat:     b.julat,
        statusBKA: pendapatan <= 11819 ? 'Layak' : 'Tidak Layak'
      };
    }
  }
  return null;
}

function getBKAInfo(nomatrik) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };
  nomatrik = _normalizeNomatrik(nomatrik);
  const intake = _getCurrentIntake();

  const found = findStudentByMatrik(nomatrik);
  if (!found.found) return { success: false, message: 'Pelajar tidak dijumpai' };

  const log = _getRegLog(nomatrik, intake);

  // --- GATE: must complete Section 1 first ---
  if (!log || !log.AttendanceOrder) {
    return {
      success: false,
      blockSection: 1,
      message: 'Pelajar belum mendaftar kehadiran. Sila rekod kehadiran di Bahagian 1 (Serahan Fail) dahulu.'
    };
  }

  const income = _resolveStudentIncome(found.student, log);
  const incomeValue  = income.incomeValue;
  const incomeRaw    = income.incomeRaw;
  const incomeSource = income.incomeSource;
  const hasIncome    = !isNaN(incomeValue) && incomeValue > 0;

  let previewBKA = null;
  if (hasIncome) {
    previewBKA = calculateKategoriPendapatan(incomeValue);
  }

  const bkaLog = _serializeBkaLog(log);

  return {
    success:      true,
    student:      found.student,
    log:          bkaLog,
    incomeValue:  hasIncome ? incomeValue : null,
    incomeRaw:    incomeRaw,
    incomeSource: incomeSource,
    needsIncome:  !hasIncome,
    previewBKA:   previewBKA
  };
}

function confirmIncome(nomatrik) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };
  
  const email = Session.getActiveUser().getEmail();
  const intake = _getCurrentIntake();
  nomatrik = _normalizeNomatrik(nomatrik);
  
  const sheet = _getSheet(SHEETS.REG_LOG);
  const log = _getRegLog(nomatrik, intake);
  
  if (!log) return { success: false, message: 'Rekod tidak dijumpai' };
  
  const ri = log._rowIndex;
  const now = new Date();
  
  const bka = calculateKategoriPendapatan(0); 
  
  // Updates the REGISTRATION_LOG sheet
  sheet.getRange(ri, 11).setValue(0);             // PendapatanKeluarga_Final
  sheet.getRange(ri, 12).setValue(bka.kategori);  // KategoriPendapatan
  sheet.getRange(ri, 13).setValue(bka.julat);     // JulatPendapatan
  sheet.getRange(ri, 14).setValue(bka.statusBKA); // StatusBKA
  sheet.getRange(ri, 17).setValue('Ya');          // PengesahanPendapatan (Boolean/Yes)
  sheet.getRange(ri, 16).setValue(now);
  
  _logActivity({
    officerEmail: email,
    nomatrik:    nomatrik,
    actionType:  'PengesahanBKA',
    oldValue:    (log.PendapatanKeluarga_Final || '—').toString(),
    newValue:    '0 (Disahkan)',
    notes:       'Pendapatan disahkan RM0 oleh pegawai'
  });
  
  return { success: true, message: 'Pendapatan telah disahkan sebagai RM0 ✅' };
}

function updateSemakanBKA(nomatrik, pendapatan) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };

  const email  = Session.getActiveUser().getEmail();
  const intake = _getCurrentIntake();
  nomatrik     = _normalizeNomatrik(nomatrik);

  const found = findStudentByMatrik(nomatrik);
  if (!found.found) return { success: false, message: 'Pelajar tidak dijumpai' };

  const cleanIncome = _parseIncome(pendapatan);
  if (isNaN(cleanIncome) || cleanIncome < 0) {
    return { success: false, message: 'Nilai pendapatan tidak sah. Contoh: 3000, RM3000, atau RM 3,000' };
  }

  const result = calculateKategoriPendapatan(cleanIncome);
  if (!result) return { success: false, message: 'Nilai pendapatan tidak sah' };

  const sheet       = _getSheet(SHEETS.REG_LOG);
  const now         = new Date();
  const existingLog = _getRegLog(nomatrik, intake);

  if (!existingLog || !existingLog.AttendanceOrder) {
    return {
      success: false,
      blockSection: 1,
      message: 'Pelajar belum mendaftar kehadiran. Sila rekod kehadiran di Bahagian 1 dahulu.'
    };
  }

  const ri = existingLog._rowIndex;
  sheet.getRange(ri, 11).setValue(cleanIncome);
  sheet.getRange(ri, 12).setValue(result.kategori);
  sheet.getRange(ri, 13).setValue(result.julat);
  sheet.getRange(ri, 14).setValue(result.statusBKA);
  sheet.getRange(ri, 15).setValue(email);
  sheet.getRange(ri, 16).setValue(now);

  _logActivity({
    officerEmail: email,
    nomatrik:    nomatrik,
    actionType:  'SemakanBKA',
    oldValue:    existingLog ? (existingLog.PendapatanKeluarga_Final || '').toString() : '',
    newValue:    cleanIncome.toString(),
    notes:       `${result.kategori} - ${result.statusBKA}`
  });

  return {
    success:     true,
    message:     'BKA berjaya dikemas kini ✅',
    kategori:    result.kategori,
    julat:       result.julat,
    statusBKA:   result.statusBKA,
    incomeValue: cleanIncome
  };
}

// ---------- SECTION 4: DATA BAHARU ----------
function addNewStudent(s) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };

  const email  = Session.getActiveUser().getEmail();
  const intake = _getCurrentIntake();
  const now    = new Date();
  const nomatrik = s.Nomatrik.toString().trim().toUpperCase();

  // Prevent duplicates
  const check = findStudentByMatrik(nomatrik);
  if (check.found) return { success: false, message: 'Pelajar ini sudah wujud dalam sistem' };

  // Validate KP format (12 digits)
  if (!/^\d{12}$/.test(s.KP.toString().trim())) {
    return { success: false, message: 'Format No. KP tidak sah (mesti 12 digit)' };
  }
  // Validate phone format
  if (!/^0\d{8,10}$/.test(s.NoTelBimBit.toString().trim())) {
    return { success: false, message: 'Format No. Tel tidak sah (contoh: 0123456789)' };
  }

  const baruSheet = _getSheet(SHEETS.DATA_BAHARU);
  baruSheet.appendRow([
    nomatrik, s.KP, s.Nama, s.Jantina, s.AgamaBM, s.KaumBM,
    s.NoTelBimBit, s.NamaProgram, s.Saluran,
    s.Alamat, s.Alamat1, s.Poskod, s.Bandar, s.Negeri,
    intake, now, email
  ]);

  // Auto-create REGISTRATION_LOG entry
  const logSheet = _getSheet(SHEETS.REG_LOG);
  logSheet.appendRow([
    'LOG-' + Utilities.getUuid(),
    nomatrik, s.KP, s.Nama, intake,
    '', '', 'Pending', 'Pending', '',
    '', '', '', 'Pending', email, now
  ]);

  _logActivity({
    officerEmail: email,
    nomatrik:    nomatrik,
    actionType:  'AddNewStudent',
    oldValue:    '',
    newValue:    nomatrik,
    notes:       `Pelajar baharu ditambah: ${s.Nama}`
  });

  return { success: true, message: `Pelajar baharu ${s.Nama} berjaya didaftarkan ✅` };
}

// ---------- SECTION 5: STATISTIK ----------
function getStatistics(filters) {
  if (!_checkAuth()) return { success: false, error: 'Tidak dibenarkan' };

  const intakeFilter = filters && filters.intake ? parseInt(filters.intake) : 0;

  const origSheet = _getSheet(SHEETS.ORIGINAL_DB);
  const { rows: origRows } = _sheetToObjects(origSheet);

  const logSheet = _getSheet(SHEETS.REG_LOG);
  const { rows: logRows } = _sheetToObjects(logSheet);

  const baruSheet = _getSheet(SHEETS.DATA_BAHARU);
  const { rows: baruRows } = _sheetToObjects(baruSheet);

  // Filtered logs
  let logs = intakeFilter > 0 ? logRows.filter(r => parseInt(r.Intake) === intakeFilter) : logRows;

  // Filtered DATA_BAHARU
  const filteredBaru = intakeFilter > 0
    ? baruRows.filter(r => parseInt(r.Intake) === intakeFilter)
    : baruRows;

  // Build nomatrik→program map
  const progMap = {};
  origRows.forEach(r => { progMap[r.Nomatrik?.toString().toUpperCase()] = r.NamaProgram; });
  baruRows.forEach(r => { progMap[r.Nomatrik?.toString().toUpperCase()] = r.NamaProgram; });

  // KPIs
  const kpi = {
    totalOriginal:   origRows.length,
    totalAttendance: logs.filter(r => r.AttendanceOrder).length,
    dokumenYa:       logs.filter(r => r.DokumenLengkap === 'Ya').length,
    dokumenTidak:    logs.filter(r => r.DokumenLengkap === 'Tidak').length,
    daftarYa:        logs.filter(r => r.PendaftaranDiterima === 'Ya').length,
    daftarTidak:     logs.filter(r => r.PendaftaranDiterima === 'Tidak').length,
    bkaLayak:        logs.filter(r => r.StatusBKA === 'Layak').length,
    bkaTidakLayak:   logs.filter(r => r.StatusBKA === 'Tidak Layak').length,
    bkaPending:      logs.filter(r => !r.StatusBKA || r.StatusBKA === 'Pending').length,
    totalDataBaharu: filteredBaru.length
  };

  // Attendance by Program
  const attendanceByProgram = {};
  ASASI_PROGRAMS.forEach(p => attendanceByProgram[p] = 0);
  logs.filter(r => r.AttendanceOrder).forEach(r => {
    const prog = progMap[r.Nomatrik?.toString().toUpperCase()] || 'Lain-lain';
    attendanceByProgram[prog] = (attendanceByProgram[prog] || 0) + 1;
  });

  // Registration approval by program
  const regByProgram = {};
  ASASI_PROGRAMS.forEach(p => { regByProgram[p] = { ya: 0, tidak: 0, pending: 0 }; });
  logs.forEach(r => {
    const prog = progMap[r.Nomatrik?.toString().toUpperCase()] || 'Lain-lain';
    if (!regByProgram[prog]) regByProgram[prog] = { ya: 0, tidak: 0, pending: 0 };
    if (r.PendaftaranDiterima === 'Ya')     regByProgram[prog].ya++;
    else if (r.PendaftaranDiterima === 'Tidak') regByProgram[prog].tidak++;
    else regByProgram[prog].pending++;
  });

  // BKA by Kategori
  const bkaByKategori = { B1:0,B2:0,B3:0,B4:0,M1:0,M2:0,M3:0,M4:0,T20:0 };
  logs.filter(r => r.KategoriPendapatan).forEach(r => {
    bkaByKategori[r.KategoriPendapatan] = (bkaByKategori[r.KategoriPendapatan] || 0) + 1;
  });

  // Gender distribution from original database
  const genderDist = { Lelaki: 0, Perempuan: 0, 'Lain-lain': 0 };
  origRows.forEach(r => {
    const g = r.Jantina?.toString() || '';
    if (g === 'Lelaki' || g === 'Perempuan') genderDist[g]++;
    else genderDist['Lain-lain']++;
  });

  // Negeri distribution — all students (ORIGINAL_DATABASE + DATA_BAHARU)
  const negeriDist = {};
  const negeriOther = { count: 0, labels: {} };
  NEGERI_GEO_NAMES.forEach(n => { negeriDist[n] = 0; });

  let studentRowsForNegeri = origRows.slice();
  if (intakeFilter > 0) {
    studentRowsForNegeri = studentRowsForNegeri.concat(
      baruRows.filter(r => parseInt(r.Intake) === intakeFilter)
    );
  } else {
    studentRowsForNegeri = studentRowsForNegeri.concat(baruRows);
  }

  studentRowsForNegeri.forEach(r => {
    const raw = _getRowField(r, ['Negeri', 'negeri', 'State']);
    const geo = _negeriToGeoName(raw);
    if (geo && negeriDist.hasOwnProperty(geo)) {
      negeriDist[geo]++;
    } else if (raw) {
      const label = raw.toString().trim();
      negeriOther.count++;
      negeriOther.labels[label] = (negeriOther.labels[label] || 0) + 1;
    } else {
      negeriOther.count++;
      negeriOther.labels['Tidak Diketahui'] = (negeriOther.labels['Tidak Diketahui'] || 0) + 1;
    }
  });

  // Saluran distribution
  const saluranDist = {};
  origRows.forEach(r => {
    const s = r.Saluran?.toString() || 'Tidak Diketahui';
    saluranDist[s] = (saluranDist[s] || 0) + 1;
  });

  return {
    success: true,
    kpi,
    attendanceByProgram,
    regByProgram,
    bkaByKategori,
    genderDist,
    negeriDist,
    negeriOther: negeriOther,
    negeriTotal: studentRowsForNegeri.length,
    saluranDist,
    programs: ASASI_PROGRAMS
  };
}

// ---------- UTILITY FUNCTIONS ----------
function getFormOptions() {
  return {
    programs: ASASI_PROGRAMS,
    negeri:   NEGERI_LIST,
    agama:    ['Islam','Kristian','Buddha','Hindu','Lain-lain'],
    kaum:     ['Melayu','Cina','India','Kadazan','Iban','Bajau','Dusun','Lain-lain'],
    saluran:  ['STPM','Matrikulasi','Diploma','A-Level','Lain-lain'],
    jantina:  ['Lelaki','Perempuan']
  };
}

// ---------- ACTIVITY LOG ----------
function _logActivity(obj) {
  try {
    const sheet = _getSheet(SHEETS.LOG_AKTIVITI);
    sheet.appendRow([
      'ACT-' + Utilities.getUuid(),
      new Date(),
      obj.officerEmail || '',
      obj.nomatrik     || '',
      obj.actionType   || '',
      obj.oldValue     || '',
      obj.newValue     || '',
      obj.notes        || ''
    ]);
  } catch(e) {
    Logger.log('Log activity error: ' + e.message);
  }
}
