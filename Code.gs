const SHEET_ID = '1AXe4u0Dsy45j2nSxzIi_tMKDI7Wgod_iTnpv1FHDdnc';
const TAB = 'SportsAttendance';
const TZ = 'Asia/Bangkok';
const HEAD = ['รหัสนักศึกษา','คำนำหน้า','ชื่อ','นามสกุล','ระดับชั้น','สาขาวิชา','ชั้นปี','ห้อง','สี','เวลาลงทะเบียน','สถานะ'];
const COLORS = ['สีแดง','สีเหลือง','สีเขียว','สีฟ้า'];
const MAJORS = {
  'ปวช.': ['การบัญชี','การตลาด','ธุรกิจค้าปลีก','การจัดการสำนักงานดิจิทัล','คหกรรมศาสตร์','การโรงแรม','โลจิสติกส์','อาหารและโภชนาการ','วิจิตรศิลป์','การออกแบบ','การถ่ายภาพและมัลติมีเดีย','ดิจิทัลกราฟิก','แฟชั่นและสิ่งทอ','เทคโนโลยีสารสนเทศ','เทคโนโลยีธุรกิจดิจิทัล'],
  'ปวส.': ['การบัญชี','การตลาด','การจัดการธุรกิจค้าปลีก','การจัดการสำนักงานดิจิทัล','การบริหารงานคหกรรมศาสตร์','การโรงแรม','การจัดการโลจิสติกส์และซัพพลายเชน','อาหารและโภชนาการ','วิจิตรศิลป์','การออกแบบ','การถ่ายภาพและมัลติมีเดีย','ดิจิทัลกราฟิก','เทคโนโลยีแฟชั่นและสิ่งทอ','เทคโนโลยีธุรกิจดิจิทัล']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('ระบบเช็คชื่อเข้าร่วมกิจกรรมกีฬาสี')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let s = ss.getSheetByName(TAB);
  if (!s) s = ss.insertSheet(TAB);
  if (!s.getLastRow()) {
    s.getRange(1, 1, 1, HEAD.length)
      .setValues([HEAD])
      .setFontWeight('bold')
      .setBackground('#172554')
      .setFontColor('#ffffff');
    s.setFrozenRows(1);
    s.getRange('A:A').setNumberFormat('@');
    s.getRange('J:J').setNumberFormat('dd/MM/yyyy HH:mm:ss');
    SpreadsheetApp.flush();
  } else if (JSON.stringify(s.getRange(1, 1, 1, HEAD.length).getValues()[0]) !== JSON.stringify(HEAD)) {
    throw new Error('หัวตารางไม่ตรงกับระบบ กรุณาตรวจสอบชีต ' + TAB);
  }
  return s;
}

function setup() {
  return locked_(() => {
    sheet_();
    return 'พร้อมใช้งาน';
  });
}

function getConfig() {
  return locked_(() => {
    sheet_();
    return { majors: MAJORS, colors: COLORS };
  });
}

function ping() {
  return locked_(() => {
    const s = sheet_();
    const n = s.getLastRow() - 1;
    const rows = n > 0 ? s.getRange(2, 1, n, 11).getValues() : [];
    const teams = {};
    COLORS.forEach(c => teams[c] = { total: 0, present: 0 });
    let total = 0, present = 0;
    rows.forEach(r => {
      if (!r[0]) return;
      total++;
      const yes = r[10] === 'มา';
      if (yes) present++;
      if (teams[r[8]]) {
        teams[r[8]].total++;
        if (yes) teams[r[8]].present++;
      }
    });
    return { online: true, total, present, teams };
  });
}

function register(data) {
  return locked_(() => {
    if (!data || typeof data !== 'object') throw new Error('ข้อมูลไม่ถูกต้อง');
    const d = {};
    ['id', 'prefix', 'first', 'last', 'level', 'major', 'year', 'room', 'color'].forEach(k => d[k] = String(data[k] || '').trim());
    if (!/^\d{11}$/.test(d.id)) throw new Error('รหัสนักศึกษาต้องเป็นตัวเลข 11 หลัก');
    if (
      !['นาย', 'นางสาว'].includes(d.prefix) ||
      !MAJORS[d.level] ||
      !MAJORS[d.level].includes(d.major) ||
      !COLORS.includes(d.color) ||
      !(d.level === 'ปวช.' ? ['1', '2', '3'] : ['1', '2']).includes(d.year) ||
      !['1', '2', '3', '4', '5'].includes(d.room)
    ) {
      throw new Error('กรุณาตรวจสอบตัวเลือก');
    }
    if (![d.first, d.last].every(v => v.length <= 80 && /^[\p{L}\p{M}][\p{L}\p{M} .’'-]*$/u.test(v))) {
      throw new Error('กรุณากรอกชื่อและนามสกุลให้ถูกต้อง');
    }
    const s = sheet_();
    if (findRow_(s, d.id)) throw new Error('รหัสนักศึกษานี้ลงทะเบียนแล้ว');
    const row = s.getLastRow() + 1;
    s.getRange(row, 1).setNumberFormat('@');
    s.getRange(row, 1, 1, 11).setValues([[d.id, d.prefix, d.first, d.last, d.level, d.major, d.year, d.room, d.color, new Date(), 'ไม่มา']]);
    SpreadsheetApp.flush();
    return { ok: true };
  });
}

function findRow_(s, id) {
  if (s.getLastRow() < 2) return 0;
  const cell = s.getRange(2, 1, s.getLastRow() - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}

function adminLogin(username, password) {
  return locked_(() => {
    const cache = CacheService.getScriptCache();
    const key = 'login_fail_global';
    const fails = Number(cache.get(key) || 0);
    if (fails >= 20) throw new Error('ลองเข้าสู่ระบบมากเกินไป กรุณารอ 5 นาที');
    const expected = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD') || '1234';
    if (username !== 'admin' || password !== expected) {
      cache.put(key, String(fails + 1), 300);
      throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
    }
    cache.remove(key);
    const token = Utilities.getUuid() + Utilities.getUuid();
    cache.put('admin_' + token, '1', 21600);
    return { token: token };
  });
}

function auth_(token) {
  if (typeof token !== 'string' || !/^[a-f0-9-]{72}$/i.test(token) || CacheService.getScriptCache().get('admin_' + token) !== '1') {
    throw new Error('SESSION_EXPIRED: กรุณาเข้าสู่ระบบใหม่');
  }
}

function adminLogout(token) {
  if (typeof token === 'string' && /^[a-f0-9-]{72}$/i.test(token)) {
    CacheService.getScriptCache().remove('admin_' + token);
  }
  return true;
}

function getDashboard(token) {
  auth_(token);
  return locked_(() => {
    auth_(token);
    const s = sheet_();
    if (s.getLastRow() < 2) return [];
    return s.getRange(2, 1, s.getLastRow() - 1, 11).getValues()
      .filter(r => r[0] !== '')
      .map(r => ({
        id: String(r[0]),
        prefix: String(r[1]),
        first: String(r[2]),
        last: String(r[3]),
        level: String(r[4]),
        major: String(r[5]),
        year: String(r[6]),
        room: String(r[7]),
        color: String(r[8]),
        time: r[9] instanceof Date ? Utilities.formatDate(r[9], TZ, 'dd/MM/yyyy HH:mm:ss') : String(r[9]),
        status: String(r[10])
      }));
  });
}

function updateAttendance(token, id, status) {
  auth_(token);
  if (!/^\d{11}$/.test(String(id)) || !['มา', 'ไม่มา'].includes(status)) throw new Error('ข้อมูลไม่ถูกต้อง');
  return locked_(() => {
    auth_(token);
    const s = sheet_();
    const row = findRow_(s, String(id));
    if (!row) throw new Error('ไม่พบรายชื่อ');
    s.getRange(row, 11).setValue(status);
    SpreadsheetApp.flush();
    return { ok: true };
  });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = req.action;
    const args = Array.isArray(req.args) ? req.args : [];
    const allowed = {
      getConfig: getConfig,
      ping: ping,
      register: register,
      adminLogin: adminLogin,
      adminLogout: adminLogout,
      getDashboard: getDashboard,
      updateAttendance: updateAttendance
    };

    if (!allowed[action]) {
      return jsonOut_({ ok: false, error: 'Invalid action' });
    }

    const result = allowed[action].apply(null, args);
    return jsonOut_({ ok: true, data: result });
  } catch (err) {
    return jsonOut_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
