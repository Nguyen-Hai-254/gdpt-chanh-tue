/*****************************************************************
 *  QUẢN LÝ GIA ĐÌNH PHẬT TỬ  –  API trên Google Apps Script
 *  (Giao diện index.html đặt trên Netlify, gọi về API này)
 *  ---------------------------------------------------------------
 *   1) Tạo Google Sheet mới > Tiện ích mở rộng > Apps Script
 *   2) Dán toàn bộ file này vào Code.gs
 *   3) Chọn hàm setup > Chạy (cấp quyền 1 lần)
 *   4) Triển khai > Tùy chọn triển khai mới > Ứng dụng web
 *        Thực thi với tư cách: Tôi   |   Ai có quyền truy cập: Bất kỳ ai
 *   5) Copy link /exec dán vào API_URL đầu file index.html
 *   6) PIN mặc định 1234 – đổi ngay trong tab Admin của Sheet
 *****************************************************************/

const SH = { CAIDAT:'CaiDat', ADMIN:'Admin', TV:'ThanhVien', DD:'DiemDanh', LE:'LichLe', TB:'ThongBao', LS:'LichSu', DA:'DeAn', QUY:'QuyDoan' };

const HEAD = {
  CaiDat:   ['Khoa','GiaTri','GhiChu'],
  Admin:    ['Ten','PIN','GhiChu'],
  ThanhVien:['ID','HoTen','PhapDanh','GioiTinh','NgaySinh','Nganh','Bac','Cap','Trai','NgayVao','QuyY','PhatNguyen','TrangThai','SDT','GhiChu','CapNhat','SDTPhuHuynh','Anh'],
  DiemDanh: ['Ngay','Nganh','CoMat','SoCoMat','SiSo','NguoiDiemDanh','CoPhep'],
  LichLe:   ['ID','TenLe','Ngay','Thang','AmLich','GhiChu'],
  ThongBao: ['ID','Ngay','NoiDung','HienThi','NguoiDang'],
  LichSu:   ['ThoiGian','ID','HoTen','Loai','ChiTiet','NguoiSua'],
  DeAn:     ['Nam','Muc','NoiDung'],
  TuHoc:    ['Nam','ID','DeAn','NoiDung'],
  QuyDoan:  ['ID','Loai','Nganh','Ngay','NguonLoai','ThanhVienID','TenNguon','SoTien','GhiChu','NguoiGhi','CapNhat','isDeleted']
};

const DS_NGANH = ['Oanh Vũ','Thiếu','Thanh'];
const ACTIVE = 'Đang sinh hoạt';
const TZ = 'Asia/Ho_Chi_Minh';

const CONTACT_ROLES = [
  ['GT', 'Gia Trưởng', ''],
  ['LDT_NAM', 'Liên Đoàn Trưởng Nam', ''],
  ['LDT_NU', 'Liên Đoàn Trưởng Nữ', ''],
  ['OV_NAM', 'Trưởng ngành Oanh Vũ Nam', 'Oanh Vũ'],
  ['OV_NU', 'Trưởng ngành Oanh Vũ Nữ', 'Oanh Vũ'],
  ['THIEU_NAM', 'Trưởng ngành Thiếu Nam', 'Thiếu'],
  ['THIEU_NU', 'Trưởng ngành Thiếu Nữ', 'Thiếu'],
  ['THANH_NAM', 'Trưởng ngành Thanh Nam', 'Thanh'],
  ['THANH_NU', 'Trưởng ngành Thanh Nữ', 'Thanh'],
  ['OV', 'Trưởng ngành Oanh Vũ', 'Oanh Vũ'],
  ['THIEU', 'Trưởng ngành Thiếu', 'Thiếu'],
  ['THANH', 'Trưởng ngành Thanh', 'Thanh']
];

const DEFAULT_SETTINGS = [
  ['TEN_GD','GIA ĐÌNH PHẬT TỬ ','Tên hiển thị trên app'],
  ['DIA_CHI','','Chùa / địa chỉ (hiện dưới tên GĐ)'],
  ['THANG_PHAT_NGUYEN','6','Sinh hoạt đủ bao nhiêu tháng thì đề xuất phát nguyện Sen Trắng'],
  ['SO_BUOI_VANG','3','Vắng liên tiếp bao nhiêu buổi thì cảnh báo'],
  ['BAC_OANHVU','Mở Mắt, Cánh Mềm, Chân Cứng, Tung Bay','Bậc học Oanh Vũ (cách nhau dấu phẩy)'],
  ['BAC_THIEU','Hướng Thiện, Sơ Thiện, Trung Thiện, Chánh Thiện','Bậc học ngành Thiếu'],
  ['BAC_THANH','Bậc 1, Bậc 2, Bậc 3, Bậc 4','Bậc học ngành Thanh – sửa theo nội quy'],
  ['BAC_HTR','Kiên, Trì, Định, Lực','Bậc học Huynh trưởng'],
  ['CAP_HTR','Tập, Tín, Tấn, Dũng','Cấp Huynh trưởng'],
  ['DS_TRAI','Lộc Uyển, A Dục, Huyền Trang, Vạn Hạnh, Trại Họp Bạn','Các trại (cách nhau dấu phẩy)'],
  ...CONTACT_ROLES.flatMap(([key, role]) => [
    [`LH_${key}_TEN`, '', role],
    [`LH_${key}_SDT`, '', '']
  ])
];
const SETTING_KEYS = DEFAULT_SETTINGS.map(r => r[0]);

const DEFAULT_LE = [
  ['Tết Nguyên Đán', 1, 1, 'Âm', ''],
  ['Rằm tháng Giêng', 15, 1, 'Âm', ''],
  ['Vía Đức Phật Xuất Gia', 8, 2, 'Âm', ''],
  ['Vía Đức Phật Nhập Niết Bàn', 15, 2, 'Âm', ''],
  ['Đại lễ Phật Đản', 15, 4, 'Âm', ''],
  ['Đại lễ Vu Lan', 15, 7, 'Âm', ''],
  ['Vía Đức Phật Thành Đạo', 8, 12, 'Âm', '']
];

/* ------------------------- TIỆN ÍCH ------------------------- */
function sh_(n){ return SpreadsheetApp.getActive().getSheetByName(n); }
function now_(){ return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function today_(){ return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function str_(v){ return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : (v == null ? '' : String(v).trim()); }

function rows_(name){
  const s = sh_(name), last = s.getLastRow(), h = HEAD[name];
  if (last < 2) return [];
  return s.getRange(2, 1, last - 1, h.length).getValues().map((r, i) => {
    const o = { _row: i + 2 };
    h.forEach((k, j) => o[k] = str_(r[j]));
    return o;
  });
}
function clean_(list){ return list.map(o => { const c = Object.assign({}, o); delete c._row; return c; }); }

function append_(name, row){
  const s = sh_(name), r = s.getLastRow() + 1;
  if (r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 200);
  s.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
}
function update_(name, rowIdx, row){
  sh_(name).getRange(rowIdx, 1, 1, row.length).setNumberFormat('@').setValues([row]);
}
function toRow_(name, o){ return HEAD[name].map(k => o[k] == null ? '' : String(o[k])); }

function withLock_(fn){
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

function parseDate_(s){
  s = String(s || '').trim(); let m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return { y:+m[1], m:+m[2], d:+m[3] };
  if ((m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/))) return { y:+m[3], m:+m[2], d:+m[1] };
  return null;
}

function currentQuarter_(date = new Date()){
  return Math.ceil(Number(Utilities.formatDate(date, TZ, 'M')) / 3);
}

function settings_(){
  const o = {};
  rows_(SH.CAIDAT).forEach(r => { if (r.Khoa) o[r.Khoa] = r.GiaTri; });
  return o;
}

/* ------------------------- ĐĂNG NHẬP ------------------------- */
const SESSION_MS = 7 * 24 * 60 * 60 * 1000; // 7 ngày
const SESSION_PREFIX = 'session_';

function expiredSession_(){
  const error = new Error('Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
  error.code = 'SESSION_EXPIRED';
  return error;
}

function auth_(token){
  const props = PropertiesService.getScriptProperties();
  const key = SESSION_PREFIX + token;
  const raw = token && props.getProperty(key);
  if (!raw) throw expiredSession_();
  let session;
  try { session = JSON.parse(raw); } catch (e) { props.deleteProperty(key); }
  if (!session || !session.name || session.expires <= Date.now()){
    props.deleteProperty(key);
    throw expiredSession_();
  }
  return session.name;
}

function login(pin){
  const c = CacheService.getScriptCache();
  const fails = Number(c.get('fails') || 0);
  if (fails >= 10) throw new Error('Nhập sai quá nhiều lần. Thử lại sau 10 phút.');
  pin = String(pin || '').trim();
  const a = pin && rows_(SH.ADMIN).find(r => r.PIN === pin);
  if (!a){ c.put('fails', String(fails + 1), 600); throw new Error('Mã PIN không đúng.'); }
  const token = Utilities.getUuid(), name = a.Ten || 'Admin';
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  const expired = Object.entries(props.getProperties()).filter(([key, value]) => {
    if (!key.startsWith(SESSION_PREFIX)) return false;
    try { return JSON.parse(value).expires <= now; } catch (e) { return true; }
  }).map(([key]) => key);
  expired.forEach(key => props.deleteProperty(key));
  props.setProperty(SESSION_PREFIX + token, JSON.stringify({ name, expires: now + SESSION_MS }));
  return { token, name };
}

function logout(token){
  if (token) PropertiesService.getScriptProperties().deleteProperty(SESSION_PREFIX + token);
  return true;
}

/* ------------------------- API ------------------------- */
const API = { getPublicData, getMemberHistory, login, logout, getAdminData, saveMember, saveAttendance, saveFilteredAttendance,
              saveNotice, deleteNotice, saveEvent, deleteEvent, saveSettings, uploadPhoto, removePhoto,
              getPlans, createPlan, savePlanCell, getStudyPlans, createStudyPlan, saveStudyLesson, deleteStudyLesson,
              getFundData, saveFundInit, saveFundEntry, saveFundEntries, deleteFundEntry, saveFundDay, deleteFundDay,
              saveFundExpenses, deleteFundExpenseDay };

function doPost(e){
  let out;
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const fn = API[body.action];
    if (!fn) throw new Error('Không có chức năng: ' + body.action);
    out = { ok: true, data: fn.apply(null, body.args || []) };
  } catch (err) {
    out = { ok: false, error: err.message || String(err) };
    if (err.code === 'SESSION_EXPIRED') out.code = err.code;
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(){
  return ContentService.createTextOutput(JSON.stringify({ ok: true, data: 'API ' + (settings_().TEN_GD || 'GĐPT') + ' đang chạy' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Dữ liệu công khai cho phụ huynh – KHÔNG có SĐT, ngày sinh đầy đủ, danh sách vắng/nghỉ */
function getPublicData(){
  const st = settings_();
  const act = rows_(SH.TV).filter(r => (r.TrangThai || ACTIVE) === ACTIVE);
  const stats = { tong:0, htr:0, nam:0, nu:0, nganh:{} };
  DS_NGANH.forEach(n => stats.nganh[n] = 0);
  act.forEach(r => {
    if (r.Nganh === 'Huynh Trưởng') { stats.htr++; return; }
    stats.tong++;
    stats.nganh[r.Nganh] = (stats.nganh[r.Nganh] || 0) + 1;
    if (r.GioiTinh === 'Nữ') stats.nu++; else stats.nam++;
  });

  const now = new Date();
  const mNow = Number(Utilities.formatDate(now, TZ, 'M'));
  const quySinhNhat = currentQuarter_(now);
  const birthdays = act.map(r => ({ r, d: parseDate_(r.NgaySinh) }))
    .filter(x => x.d && Math.ceil(x.d.m / 3) === quySinhNhat)
    .sort((a, b) => a.d.m - b.d.m || a.d.d - b.d.d);
  const publicBirthday = ({ r, d }) => ({
    ten: r.HoTen, nganh: r.Nganh, ngay: String(d.d).padStart(2, '0') + '/' + String(d.m).padStart(2, '0')
  });
  const sinhNhat = birthdays.filter(x => x.d.m === mNow).map(publicBirthday);
  const sinhNhatQuy = birthdays.map(publicBirthday);

  // Tỉ lệ tham gia 6 tháng gần đây
  const dd = rows_(SH.DD), months = {};
  dd.forEach(r => {
    const k = String(r.Ngay).slice(0, 7);
    months[k] = months[k] || { c:0, s:0 };
    months[k].c += Number(r.SoCoMat) || 0; months[k].s += Number(r.SiSo) || 0;
  });
  const thamGia6 = [];
  for (let i = 5; i >= 0; i--){
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    const k = Utilities.formatDate(d, TZ, 'yyyy-MM');
    if (months[k] && months[k].s) thamGia6.push({ thang: Utilities.formatDate(d, TZ, 'MM/yy'), tyLe: Math.round(months[k].c / months[k].s * 100) });
  }
  const kNow = Utilities.formatDate(now, TZ, 'yyyy-MM');

  const thongBao = rows_(SH.TB).filter(r => r.HienThi !== 'Ẩn')
    .sort((a, b) => String(b.Ngay).localeCompare(String(a.Ngay))).slice(0, 10)
    .map(r => ({ Ngay: r.Ngay, NoiDung: r.NoiDung }));

  return {
    tenGD: st.TEN_GD || 'Gia Đình Phật Tử', diaChi: st.DIA_CHI || '',
    lienHe: CONTACT_ROLES.map(([key, vai, nganh]) => ({
      vai, nganh, ten: st[`LH_${key}_TEN`] || '', sdt: st[`LH_${key}_SDT`] || ''
    })).filter(contact => contact.ten || contact.sdt),
    stats, sinhNhat, sinhNhatQuy, quySinhNhat, thongBao, thamGia6,
    thamGia: { tyLe: months[kNow] && months[kNow].s ? Math.round(months[kNow].c / months[kNow].s * 100) : null },
    le: clean_(rows_(SH.LE)),
    doan: act.filter(r => r.Nganh !== 'Huynh Trưởng').map(r => ({ ID: r.ID, HoTen: r.HoTen, Nganh: r.Nganh }))
  };
}

/** Phụ huynh xem lịch sử sinh hoạt của con – xác nhận bằng 4 số cuối SĐT đã đăng ký */
function getMemberHistory(id, code){
  const c = CacheService.getScriptCache(), k = 'hf_' + id, f = Number(c.get(k) || 0);
  if (f >= 5) throw new Error('Nhập sai nhiều lần. Vui lòng thử lại sau 15 phút.');
  const m = rows_(SH.TV).find(r => r.ID === id && (r.TrangThai || ACTIVE) === ACTIVE && r.Nganh !== 'Huynh Trưởng');
  if (!m) throw new Error('Không tìm thấy đoàn sinh.');
  const phone = String(m.SDTPhuHuynh).replace(/\D/g, '');
  if (phone.length < 4) throw new Error('Gia Đình chưa có SĐT phụ huynh của em này. Vui lòng liên hệ Huynh trưởng.');
  if (String(code || '').replace(/\D/g, '') !== phone.slice(-4)){ c.put(k, String(f + 1), 900); throw new Error('Mã xác nhận chưa đúng.'); }
  const jv = parseDate_(m.NgayVao), jvs = jv ? jv.y + '-' + ('0'+jv.m).slice(-2) + '-' + ('0'+jv.d).slice(-2) : '';
  const sessions = rows_(SH.DD).filter(r => r.Nganh === m.Nganh && (!jvs || r.Ngay >= jvs))
    .sort((a, b) => String(b.Ngay).localeCompare(String(a.Ngay))).slice(0, 26)
    .map(r => ({ Ngay: r.Ngay, tt: String(r.CoMat).split(',').indexOf(m.ID) >= 0 ? 'co' : (String(r.CoPhep || '').split(',').indexOf(m.ID) >= 0 ? 'phep' : 'vang') }));
  const MOC = ['Vào GĐ','Lên bậc','Quy y','Phát nguyện','Đi trại','Chuyển ngành'];
  const moc = rows_(SH.LS).filter(l => l.ID === id && MOC.indexOf(l.Loai) >= 0).map(l => ({ ThoiGian: l.ThoiGian, Loai: l.Loai, ChiTiet: l.ChiTiet }));
  return { Anh: m.Anh, HoTen: m.HoTen, PhapDanh: m.PhapDanh, Nganh: m.Nganh, Bac: m.Bac, NgayVao: m.NgayVao, QuyY: m.QuyY, PhatNguyen: m.PhatNguyen, sessions, moc };
}

/** Dữ liệu đầy đủ cho Admin */
function getAdminData(token){
  const name = auth_(token);
  fixMembers_();
  return {
    name, settings: settings_(),
    quySinhNhat: currentQuarter_(),
    members: clean_(rows_(SH.TV)),
    diemDanh: clean_(rows_(SH.DD)),
    lichSu: clean_(rows_(SH.LS)),
    thongBao: clean_(rows_(SH.TB)),
    le: clean_(rows_(SH.LE))
  };
}

/** Gắn mã cho các dòng dán tay vào sheet ThanhVien mà chưa có ID / trạng thái */
function fixMembers_(){
  const list = rows_(SH.TV);
  if (!list.some(r => r.HoTen && (!r.ID || !r.TrangThai))) return;
  withLock_(() => {
    let max = list.reduce((a, r) => Math.max(a, Number(String(r.ID).replace(/\D/g, '')) || 0), 0);
    list.forEach(r => {
      if (!r.HoTen || (r.ID && r.TrangThai)) return;
      if (!r.ID) r.ID = 'TV' + String(++max).padStart(4, '0');
      if (!r.TrangThai) r.TrangThai = ACTIVE;
      update_(SH.TV, r._row, toRow_(SH.TV, r));
    });
  });
}

/* ------------------------- GHI DỮ LIỆU ------------------------- */
const TRACK = { Nganh:'Chuyển ngành', Bac:'Lên bậc', Cap:'Lên cấp', TrangThai:'', QuyY:'Quy y', PhatNguyen:'Phát nguyện', Trai:'Đi trại' };

function saveMember(token, m){
  const who = auth_(token);
  return withLock_(() => {
    const all = rows_(SH.TV), logs = [];
    const log = (loai, ct) => {
      const l = { ThoiGian: now_(), ID: m.ID, HoTen: m.HoTen, Loai: loai, ChiTiet: ct, NguoiSua: who };
      append_(SH.LS, toRow_(SH.LS, l)); logs.push(l);
    };
    m.HoTen = String(m.HoTen || '').trim();
    if (!m.HoTen) throw new Error('Chưa nhập họ tên.');
    m.TrangThai = m.TrangThai || ACTIVE;
    m.CapNhat = now_();
    const old = m.ID ? all.find(r => r.ID === m.ID) : null;

    if (!old){
      const max = all.reduce((a, r) => Math.max(a, Number(String(r.ID).replace(/\D/g, '')) || 0), 0);
      m.ID = 'TV' + String(max + 1).padStart(4, '0');
      if (!m.NgayVao) m.NgayVao = today_();
      append_(SH.TV, toRow_(SH.TV, m));
      log('Vào GĐ', m.Nganh);
    } else {
      update_(SH.TV, old._row, toRow_(SH.TV, m));
      Object.keys(TRACK).forEach(k => {
        const a = String(old[k] || ''), b = String(m[k] || '');
        if (a === b) return;
        if (k === 'TrangThai') return log(b === ACTIVE ? 'Quay lại' : b, (a || ACTIVE) + ' → ' + b);
        if (k === 'QuyY' || k === 'PhatNguyen') return b ? log(TRACK[k], b) : null;
        if (k === 'Trai'){
          const olds = a.split(',').map(x => x.trim());
          const added = b.split(',').map(x => x.trim()).filter(x => x && olds.indexOf(x) < 0);
          return added.length ? log('Đi trại', added.join(', ')) : null;
        }
        if (b) log(TRACK[k], (a ? a + ' → ' : '') + b);
      });
    }
    return { member: m, logs };
  });
}

function saveAttendance(token, ngay, nganh, ids, phep){
  return writeAttendance_(token, ngay, nganh, ids, phep);
}

function saveFilteredAttendance(token, ngay, nganh, ids, phep, scope){
  if (!Array.isArray(scope) || !scope.length) throw new Error('Danh sách điểm danh đang trống.');
  return writeAttendance_(token, ngay, nganh, ids, phep, new Set(scope));
}

function writeAttendance_(token, ngay, nganh, ids, phep, scope){
  const who = auth_(token);
  return withLock_(() => {
    const members = rows_(SH.TV).filter(r => r.Nganh === nganh && (r.TrangThai || ACTIVE) === ACTIVE);
    const ex = rows_(SH.DD).find(r => r.Ngay === ngay && r.Nganh === nganh);
    let present = ids || [], excused = phep || [];
    if (scope){
      const activeIds = new Set(members.map(m => m.ID));
      if ([...scope].some(id => !activeIds.has(id))) throw new Error('Danh sách ngành đã thay đổi. Vui lòng tải lại trang.');
      const outsideScope = value => String(value || '').split(',').map(id => id.trim()).filter(id => id && !scope.has(id));
      present = [...outsideScope(ex?.CoMat), ...present.filter(id => scope.has(id))];
      excused = [...outsideScope(ex?.CoPhep), ...excused.filter(id => scope.has(id))];
    }
    const rec = { Ngay: ngay, Nganh: nganh, CoMat: present.join(','), SoCoMat: String(present.length), SiSo: String(members.length), NguoiDiemDanh: who, CoPhep: excused.join(',') };
    if (ex) update_(SH.DD, ex._row, toRow_(SH.DD, rec)); else append_(SH.DD, toRow_(SH.DD, rec));
    SpreadsheetApp.flush();
    return rec;
  });
}

function getPlans(token){
  auth_(token);
  return sh_(SH.DA) ? rows_(SH.DA).map(r => ({ year: +r.Nam, key: r.Muc, value: JSON.parse(r.NoiDung) })) : [];
}

function createPlan(token, year){
  auth_(token);
  if (!Number.isInteger(year) || year < 1900 || year > 2099) throw new Error('Chọn năm từ 1900 đến 2099.');
  return withLock_(() => {
    if (!sh_(SH.DA)){
      const sheet = SpreadsheetApp.getActive().insertSheet(SH.DA);
      sheet.getRange(1, 1, 1, HEAD.DeAn.length).setValues([HEAD.DeAn]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    const records = rows_(SH.DA).filter(r => +r.Nam === year);
    if (!records.some(r => r.Muc === 'year')){
      append_(SH.DA, [String(year), 'year', 'true']);
      SpreadsheetApp.flush();
    }
    return { year, plan: { year:true, ...Object.fromEntries(records.map(r => [r.Muc, JSON.parse(r.NoiDung)])) } };
  });
}

function savePlanCell(token, year, key, value){
  auth_(token);
  const note = typeof key === 'string' && /^note-(0[1-9]|1[0-2])$/.test(key);
  const date = typeof key === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(key) ? new Date(key + 'T00:00:00Z') : null;
  if (!note && (!date || date.getUTCFullYear() !== year || date.getUTCDay() !== 0 || date.toISOString().slice(0, 10) !== key)){
    throw new Error('Tuần sinh hoạt không hợp lệ.');
  }
  if (note ? typeof value !== 'string' || value.length > 2000 : !Array.isArray(value) || value.some(item =>
    !item || !['event','other','study','free'].includes(item.type) || typeof item.text !== 'string' ||
    !item.text.trim() || typeof item.level !== 'string' || (item.type === 'study' && !item.level))){
    throw new Error('Nội dung đề án không hợp lệ.');
  }
  const json = JSON.stringify(value);
  if (json.length > 40000) throw new Error('Nội dung ô quá dài.');
  return withLock_(() => {
    const records = sh_(SH.DA) ? rows_(SH.DA) : [];
    if (!records.some(r => +r.Nam === year && r.Muc === 'year')) throw new Error('Đề án chưa được tạo.');
    const existing = records.find(r => +r.Nam === year && r.Muc === key);
    const row = [String(year), key, json];
    if (existing) update_(SH.DA, existing._row, row); else append_(SH.DA, row);
    SpreadsheetApp.flush();
    return { year, key, value };
  });
}

// Dòng bậc học để trống DeAn. Mỗi bài có một dòng riêng, liên kết bằng ID bậc.
function studyRows_(){
  return sh_('TuHoc') ? rows_('TuHoc').filter(r => r.ID) : [];
}

function getStudyPlans(token){
  auth_(token);
  const rows = studyRows_(), plans = new Map();
  for (const row of rows){
    if (!row.DeAn) plans.set(row.ID, { id:row.ID, year:+row.Nam, level:JSON.parse(row.NoiDung), lessons:[] });
  }
  for (const row of rows){
    if (row.DeAn) plans.get(row.DeAn).lessons.push(JSON.parse(row.NoiDung));
  }
  return Array.from(plans.values());
}

function createStudyPlan(token, year, level){
  auth_(token);
  if (!Number.isInteger(year) || year < 1900 || year > 2099) throw new Error('Chọn năm từ 1900 đến 2099.');
  level = typeof level === 'string' ? level.trim().normalize('NFC').replace(/\s+/g, ' ') : '';
  if (!level || level.length > 100) throw new Error('Nhập tên bậc từ 1 đến 100 ký tự.');
  return withLock_(() => {
    if (!sh_('TuHoc')){
      const sheet = SpreadsheetApp.getActive().insertSheet('TuHoc');
      sheet.getRange(1, 1, 1, HEAD.TuHoc.length).setValues([HEAD.TuHoc]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    const exists = studyRows_().some(r => !r.DeAn && +r.Nam === year && JSON.parse(r.NoiDung).toLowerCase() === level.toLowerCase());
    if (exists) throw new Error('Bậc này đã có đề án trong năm đã chọn.');
    const id = Utilities.getUuid();
    append_('TuHoc', [String(year), id, '', JSON.stringify(level)]);
    SpreadsheetApp.flush();
    return { id, year, level, lessons:[] };
  });
}

function saveStudyLesson(token, planId, lesson){
  auth_(token);
  const { id, revision, title, category, teacherId, planned, completed, progress, notes } = lesson;
  if (typeof id !== 'string' || !/^[a-f0-9-]{36}$/i.test(id) ||
      typeof title !== 'string' || !title.trim() || title.length > 250 ||
      typeof notes !== 'string' || notes.length > 2000 || typeof teacherId !== 'string' ||
      !['Phật pháp','Hoạt động thanh niên','Văn nghệ','Hoạt động xã hội','Trò chơi','Khác'].includes(category) ||
      !['Dự kiến','Hoàn tất','Hoàn tất 1 phần','Chưa dạy'].includes(progress)){
    throw new Error('Thông tin bài học không hợp lệ.');
  }
  for (const date of [planned, completed]){
    if (date === '') continue;
    if (typeof date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(date) || isNaN(Date.parse(date)) ||
        new Date(date).toISOString().slice(0,10) !== date) throw new Error('Ngày không hợp lệ.');
  }
  return withLock_(() => {
    const rows = studyRows_(), plan = rows.find(r => r.ID === planId && !r.DeAn);
    if (!plan) throw new Error('Không tìm thấy đề án tu học.');
    const existing = rows.find(r => r.ID === id);
    if (existing && existing.DeAn !== planId) throw new Error('Bài học không thuộc đề án này.');
    const old = existing ? JSON.parse(existing.NoiDung) : null;
    if (revision !== (old ? old.revision : 0)) throw new Error('Bài học đã thay đổi. Vui lòng tải lại trang.');
    // Giữ nguyên tên tại lúc phân công, kể cả khi hồ sơ đã đổi hoặc ngưng sinh hoạt.
    let teacher = '';
    if (teacherId && old && old.teacherId === teacherId) teacher = old.teacher;
    else if (teacherId){
      const m = rows_(SH.TV).find(r => r.ID === teacherId && r.Nganh === 'Huynh Trưởng' && r.TrangThai === ACTIVE);
      if (!m) throw new Error('Huynh trưởng đã ngưng sinh hoạt hoặc không còn trong danh sách.');
      teacher = (m.GioiTinh === 'Nữ' ? 'Chị ' : 'Anh ') + (m.PhapDanh || m.HoTen);
    }
    const saved = { id, revision:revision + 1, title:title.trim(), category, teacherId, teacher, planned, completed, progress, notes };
    const row = [plan.Nam, id, planId, JSON.stringify(saved)];
    if (existing) update_('TuHoc', existing._row, row);
    else append_('TuHoc', row);
    SpreadsheetApp.flush();
    return saved;
  });
}

function deleteStudyLesson(token, planId, id, revision){
  auth_(token);
  return withLock_(() => {
    const row = studyRows_().find(r => r.ID === id);
    if (!row) return true;
    if (!row.DeAn || row.DeAn !== planId) throw new Error('Bài học không thuộc đề án này.');
    if (JSON.parse(row.NoiDung).revision !== revision) throw new Error('Bài học đã thay đổi. Vui lòng tải lại trang.');
    sh_('TuHoc').deleteRow(row._row);
    SpreadsheetApp.flush();
    return true;
  });
}

/* ------------------------- QUỸ ĐOÀN ------------------------- */
function ensureSheet_(name){
  let s = sh_(name);
  if (!s){
    s = SpreadsheetApp.getActive().insertSheet(name);
    s.getRange(1, 1, s.getMaxRows(), HEAD[name].length).setNumberFormat('@');
    s.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold').setBackground('#e7f1ec');
    s.setFrozenRows(1);
  } else {
    // Tự động bổ sung cột mới ở cuối HEAD nếu Sheet cũ chưa có (tránh lệch dữ liệu)
    const headers = HEAD[name];
    const current = s.getRange(1, 1, 1, headers.length).getValues()[0].map(v => String(v || '').trim());
    headers.forEach((h, i) => {
      if (!current[i]){
        s.getRange(1, i + 1).setValue(h).setFontWeight('bold').setBackground('#e7f1ec');
      }
    });
  }
  return s;
}
function isDeleted_(v){
  const s = String(v == null ? '' : v).trim().toLowerCase();
  return v === true || s === 'true' || s === '1';
}
function softDeleteRow_(name, rowObj, who){
  const updated = Object.assign({}, rowObj, {
    isDeleted: 'TRUE',
    NguoiGhi: who || rowObj.NguoiGhi || '',
    CapNhat: now_()
  });
  update_(name, rowObj._row, toRow_(name, updated));
}
function fundRows_(includeDeleted){
  if (!sh_(SH.QUY)) return [];
  const all = rows_(SH.QUY).filter(r => r.ID);
  return includeDeleted ? all : all.filter(r => !isDeleted_(r.isDeleted));
}
function validIsoDate_(date){
  return typeof date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(date) && !isNaN(Date.parse(date)) &&
    new Date(date).toISOString().slice(0, 10) === date;
}
function toFundObj_(r){
  return {
    ID: r.ID,
    Loai: r.Loai,
    Nganh: r.Nganh || '',
    Ngay: r.Ngay,
    NguonLoai: r.NguonLoai,
    ThanhVienID: r.ThanhVienID,
    TenNguon: r.TenNguon,
    SoTien: Number(r.SoTien) || 0,
    GhiChu: r.GhiChu || '',
    NguoiGhi: r.NguoiGhi || '',
    CapNhat: r.CapNhat || '',
    isDeleted: isDeleted_(r.isDeleted)
  };
}
const FUND_DOAN = ['Oanh Vũ Nam','Oanh Vũ Nữ','Thiếu Nam','Thiếu Nữ','Thanh Nam','Thanh Nữ'];
function validFundNganh_(nganh){
  const v = String(nganh || '').trim();
  if (!FUND_DOAN.includes(v)) throw new Error('Quỹ đoàn chỉ áp dụng cho Oanh Vũ Nam/Nữ, Thiếu Nam/Nữ hoặc Thanh Nam/Nữ.');
  return v;
}
function getFundData(token){
  auth_(token);
  const rows = fundRows_();
  const inits = {};
  FUND_DOAN.forEach(n => { inits[n] = null; });
  rows.filter(r => r.Loai === 'INIT').forEach(r => {
    if (FUND_DOAN.includes(r.Nganh)) inits[r.Nganh] = toFundObj_(r);
  });
  const entries = rows
    .filter(r => (r.Loai === 'THU' || r.Loai === 'CHI') && FUND_DOAN.includes(r.Nganh))
    .map(toFundObj_)
    .sort((a, b) => String(b.Ngay).localeCompare(String(a.Ngay)) || String(b.CapNhat).localeCompare(String(a.CapNhat)));
  return { inits, entries };
}
function saveFundInit(token, payload){
  const who = auth_(token);
  if (!payload || typeof payload !== 'object') throw new Error('Dữ liệu quỹ ban đầu không hợp lệ.');
  const nganh = validFundNganh_(payload.Nganh);
  const amount = Number(payload.SoTien);
  if (!Number.isFinite(amount) || !Number.isInteger(amount) || amount < 0){
    throw new Error('Số tiền quỹ ban đầu phải là số nguyên không âm.');
  }
  const date = payload.Ngay ? String(payload.Ngay).trim() : today_();
  if (!validIsoDate_(date)) throw new Error('Ngày khởi tạo quỹ không hợp lệ.');
  const notes = String(payload.GhiChu == null ? '' : payload.GhiChu).trim();
  if (notes.length > 500) throw new Error('Ghi chú tối đa 500 ký tự.');
  return withLock_(() => {
    ensureSheet_(SH.QUY);
    const initId = 'INIT|' + nganh;
    const ex = fundRows_().find(r => r.ID === initId || (r.Loai === 'INIT' && r.Nganh === nganh));
    const obj = {
      ID: initId,
      Loai: 'INIT',
      Nganh: nganh,
      Ngay: date,
      NguonLoai: '',
      ThanhVienID: '',
      TenNguon: 'Quỹ ban đầu · ' + nganh,
      SoTien: String(amount),
      GhiChu: notes,
      NguoiGhi: who,
      CapNhat: now_()
    };
    if (ex) update_(SH.QUY, ex._row, toRow_(SH.QUY, obj));
    else append_(SH.QUY, toRow_(SH.QUY, obj));
    SpreadsheetApp.flush();
    return toFundObj_(obj);
  });
}
function fundGender_(nganh){
  return String(nganh || '').endsWith(' Nữ') ? 'Nữ' : 'Nam';
}
function isFundMemberAllowed_(m, nganh){
  if (!m) return false;
  return (m.Nganh + ' ' + m.GioiTinh) === nganh || (m.Nganh === 'Huynh Trưởng' && m.GioiTinh === fundGender_(nganh));
}
function saveFundEntry(token, payload){
  const who = auth_(token);
  if (!payload || typeof payload !== 'object') throw new Error('Dữ liệu đóng quỹ không hợp lệ.');
  const nganh = validFundNganh_(payload.Nganh);
  const date = String(payload.Ngay || '').trim();
  if (!validIsoDate_(date)) throw new Error('Ngày đóng quỹ không hợp lệ.');
  const sourceType = payload.NguonLoai === 'NGOAI' ? 'NGOAI' : (payload.NguonLoai === 'TV' ? 'TV' : '');
  if (!sourceType) throw new Error('Chọn nguồn đóng quỹ hợp lệ.');
  const amount = Number(payload.SoTien);
  if (!Number.isFinite(amount) || !Number.isInteger(amount) || amount <= 0){
    throw new Error('Số tiền đóng quỹ phải là số nguyên lớn hơn 0.');
  }
  const notes = String(payload.GhiChu == null ? '' : payload.GhiChu).trim();
  if (notes.length > 500) throw new Error('Ghi chú tối đa 500 ký tự.');
  const id = payload.ID ? String(payload.ID).trim() : '';
  return withLock_(() => {
    ensureSheet_(SH.QUY);
    const rows = fundRows_();
    const ex = id ? rows.find(r => r.ID === id && r.Loai === 'THU') : null;
    if (id && !ex) throw new Error('Không tìm thấy khoản đóng quỹ cần sửa.');
    let memberId = '';
    let sourceName = '';
    if (sourceType === 'TV'){
      memberId = String(payload.ThanhVienID || '').trim();
      if (!memberId) throw new Error('Vui lòng chọn đoàn sinh đóng quỹ.');
      const m = rows_(SH.TV).find(r => r.ID === memberId);
      if (m){
        if (!isFundMemberAllowed_(m, nganh)) throw new Error('Thành viên đã chọn không thuộc đoàn ' + nganh + ' hoặc Huynh trưởng ' + fundGender_(nganh).toLowerCase() + '.');
        sourceName = m.HoTen + (m.PhapDanh ? ' (' + m.PhapDanh + ')' : '');
      }
      else if (ex && ex.ThanhVienID === memberId && ex.Nganh === nganh && ex.TenNguon) sourceName = ex.TenNguon;
      else throw new Error('Không tìm thấy đoàn sinh đã chọn.');
    } else {
      sourceName = String(payload.TenNguon || '').trim();
      if (!sourceName || sourceName.length > 150) throw new Error('Nhập tên nguồn đóng quỹ (1–150 ký tự).');
    }
    const obj = {
      ID: ex ? ex.ID : Utilities.getUuid(),
      Loai: 'THU',
      Nganh: nganh,
      Ngay: date,
      NguonLoai: sourceType,
      ThanhVienID: memberId,
      TenNguon: sourceName,
      SoTien: String(amount),
      GhiChu: notes,
      NguoiGhi: who,
      CapNhat: now_()
    };
    if (ex) update_(SH.QUY, ex._row, toRow_(SH.QUY, obj));
    else append_(SH.QUY, toRow_(SH.QUY, obj));
    SpreadsheetApp.flush();
    return toFundObj_(obj);
  });
}
function saveFundEntries(token, payload){
  const who = auth_(token);
  if (!payload || typeof payload !== 'object') throw new Error('Dữ liệu đóng quỹ không hợp lệ.');
  const nganh = validFundNganh_(payload.Nganh);
  const date = String(payload.Ngay || '').trim();
  if (!validIsoDate_(date)) throw new Error('Ngày đóng quỹ không hợp lệ.');
  if (!Array.isArray(payload.Items) || !payload.Items.length) throw new Error('Vui lòng nhập số tiền cho ít nhất 1 người.');
  const cleaned = [];
  for (const it of payload.Items){
    const memberId = String(it?.ThanhVienID || '').trim();
    const amount = Number(it?.SoTien);
    if (!memberId) throw new Error('Thiếu mã thành viên.');
    if (!Number.isFinite(amount) || !Number.isInteger(amount) || amount <= 0){
      throw new Error('Số tiền đóng quỹ phải là số nguyên lớn hơn 0.');
    }
    cleaned.push({ memberId, amount });
  }
  return withLock_(() => {
    ensureSheet_(SH.QUY);
    const byId = new Map(rows_(SH.TV).map(m => [m.ID, m]));
    const now = now_();
    const saved = [];
    for (const { memberId, amount } of cleaned){
      const m = byId.get(memberId);
      if (!isFundMemberAllowed_(m, nganh)){
        throw new Error('Có thành viên không hợp lệ hoặc không thuộc đoàn ' + nganh + ' / Huynh trưởng ' + fundGender_(nganh).toLowerCase() + '.');
      }
      const obj = {
        ID: Utilities.getUuid(),
        Loai: 'THU',
        Nganh: nganh,
        Ngay: date,
        NguonLoai: 'TV',
        ThanhVienID: memberId,
        TenNguon: m.HoTen + (m.PhapDanh ? ' (' + m.PhapDanh + ')' : ''),
        SoTien: String(amount),
        GhiChu: '',
        NguoiGhi: who,
        CapNhat: now
      };
      append_(SH.QUY, toRow_(SH.QUY, obj));
      saved.push(toFundObj_(obj));
    }
    SpreadsheetApp.flush();
    return saved;
  });
}
function saveFundDay(token, payload){
  const who = auth_(token);
  if (!payload || typeof payload !== 'object') throw new Error('Dữ liệu đóng quỹ không hợp lệ.');
  const nganh = validFundNganh_(payload.Nganh);
  const date = String(payload.Ngay || '').trim();
  if (!validIsoDate_(date)) throw new Error('Ngày đóng quỹ không hợp lệ.');
  const tvItems = Array.isArray(payload.TVItems) ? payload.TVItems : [];
  const extItems = Array.isArray(payload.ExtItems) ? payload.ExtItems : [];
  const cleanedTV = [];
  for (const it of tvItems){
    const memberId = String(it?.ThanhVienID || '').trim();
    const amount = Number(it?.SoTien);
    if (!memberId) throw new Error('Thiếu mã thành viên.');
    if (!Number.isFinite(amount) || !Number.isInteger(amount) || amount <= 0){
      throw new Error('Số tiền đóng quỹ phải là số nguyên lớn hơn 0.');
    }
    cleanedTV.push({ memberId, amount });
  }
  const cleanedExt = [];
  for (const it of extItems){
    const sourceName = String(it?.TenNguon || '').trim();
    const amount = Number(it?.SoTien);
    const notes = String(it?.GhiChu == null ? '' : it.GhiChu).trim();
    if (!sourceName || sourceName.length > 150) throw new Error('Nhập tên nguồn bên ngoài (1–150 ký tự).');
    if (!Number.isFinite(amount) || !Number.isInteger(amount) || amount <= 0){
      throw new Error('Số tiền nguồn bên ngoài phải là số nguyên lớn hơn 0.');
    }
    if (notes.length > 500) throw new Error('Ghi chú tối đa 500 ký tự.');
    cleanedExt.push({ id: String(it?.ID || '').trim(), sourceName, amount, notes });
  }
  return withLock_(() => {
    ensureSheet_(SH.QUY);
    const byId = new Map(rows_(SH.TV).map(m => [m.ID, m]));
    const existing = fundRows_().filter(r => r.Loai === 'THU' && r.Nganh === nganh && r.Ngay === date);
    const oldNameByMember = new Map(
      existing.filter(r => r.NguonLoai === 'TV' && r.ThanhVienID).map(r => [r.ThanhVienID, r.TenNguon])
    );
    const now = now_();
    // Kiểm tra hợp lệ toàn bộ trước khi xóa/ghi
    const nextRows = [];
    for (const { memberId, amount } of cleanedTV){
      const m = byId.get(memberId);
      let sourceName = '';
      if (m){
        if (!isFundMemberAllowed_(m, nganh) && !oldNameByMember.has(memberId)){
          throw new Error('Có thành viên không hợp lệ hoặc không thuộc đoàn ' + nganh + ' / Huynh trưởng ' + fundGender_(nganh).toLowerCase() + '.');
        }
        sourceName = m.HoTen + (m.PhapDanh ? ' (' + m.PhapDanh + ')' : '');
      } else if (oldNameByMember.has(memberId)){
        sourceName = oldNameByMember.get(memberId);
      } else {
        throw new Error('Không tìm thấy thành viên đã chọn.');
      }
      nextRows.push({
        ID: Utilities.getUuid(),
        Loai: 'THU',
        Nganh: nganh,
        Ngay: date,
        NguonLoai: 'TV',
        ThanhVienID: memberId,
        TenNguon: sourceName,
        SoTien: String(amount),
        GhiChu: '',
        NguoiGhi: who,
        CapNhat: now
      });
    }
    for (const { id, sourceName, amount, notes } of cleanedExt){
      nextRows.push({
        ID: id || Utilities.getUuid(),
        Loai: 'THU',
        Nganh: nganh,
        Ngay: date,
        NguonLoai: 'NGOAI',
        ThanhVienID: '',
        TenNguon: sourceName,
        SoTien: String(amount),
        GhiChu: notes,
        NguoiGhi: who,
        CapNhat: now
      });
    }
    // Xóa mềm các dòng cũ của ngày này (đánh dấu isDeleted thay vì xóa cứng)
    existing.forEach(r => softDeleteRow_(SH.QUY, r, who));
    if (nextRows.length){
      const values = nextRows.map(obj => toRow_(SH.QUY, Object.assign({}, obj, { isDeleted: '' })));
      const s = sh_(SH.QUY);
      s.getRange(s.getLastRow() + 1, 1, values.length, HEAD[SH.QUY].length).setValues(values);
    }
    SpreadsheetApp.flush();
    return nextRows.map(toFundObj_);
  });
}
function deleteFundDay(token, nganh, date){
  const who = auth_(token);
  const ng = validFundNganh_(nganh);
  if (!validIsoDate_(date)) throw new Error('Ngày đóng quỹ không hợp lệ.');
  return withLock_(() => {
    if (!sh_(SH.QUY)) return true;
    ensureSheet_(SH.QUY);
    const targets = fundRows_()
      .filter(r => r.Loai === 'THU' && r.Nganh === ng && r.Ngay === date);
    targets.forEach(r => softDeleteRow_(SH.QUY, r, who));
    if (targets.length) SpreadsheetApp.flush();
    return true;
  });
}
function saveFundExpenses(token, payload){
  const who = auth_(token);
  if (!payload || typeof payload !== 'object') throw new Error('Dữ liệu chi tiêu không hợp lệ.');
  const nganh = validFundNganh_(payload.Nganh);
  const date = String(payload.Ngay || '').trim();
  if (!validIsoDate_(date)) throw new Error('Ngày chi không hợp lệ.');
  const mode = payload.Mode === 'edit' ? 'edit' : 'create';
  const rawItems = Array.isArray(payload.Items) ? payload.Items : [];
  if (mode === 'create' && !rawItems.length) throw new Error('Vui lòng nhập ít nhất 1 khoản chi.');
  const cleaned = [];
  for (const it of rawItems){
    const name = String(it?.TenNguon || '').trim();
    const amount = Number(it?.SoTien);
    const notes = String(it?.GhiChu == null ? '' : it.GhiChu).trim();
    if (!name || name.length > 150) throw new Error('Nhập nội dung khoản chi (1–150 ký tự).');
    if (!Number.isFinite(amount) || !Number.isInteger(amount) || amount <= 0){
      throw new Error('Số tiền chi phải là số nguyên lớn hơn 0.');
    }
    if (notes.length > 500) throw new Error('Ghi chú tối đa 500 ký tự.');
    cleaned.push({ id: String(it?.ID || '').trim(), name, amount, notes });
  }
  return withLock_(() => {
    ensureSheet_(SH.QUY);
    const s = sh_(SH.QUY);
    const now = now_();
    const nextRows = cleaned.map(({ id, name, amount, notes }) => ({
      ID: id || Utilities.getUuid(),
      Loai: 'CHI',
      Nganh: nganh,
      Ngay: date,
      NguonLoai: 'CHI',
      ThanhVienID: '',
      TenNguon: name,
      SoTien: String(amount),
      GhiChu: notes,
      NguoiGhi: who,
      CapNhat: now
    }));
    if (mode === 'edit'){
      const old = fundRows_()
        .filter(r => r.Loai === 'CHI' && r.Nganh === nganh && r.Ngay === date);
      old.forEach(r => softDeleteRow_(SH.QUY, r, who));
    }
    if (nextRows.length){
      const values = nextRows.map(obj => toRow_(SH.QUY, Object.assign({}, obj, { isDeleted: '' })));
      s.getRange(s.getLastRow() + 1, 1, values.length, HEAD[SH.QUY].length).setValues(values);
    }
    SpreadsheetApp.flush();
    return nextRows.map(toFundObj_);
  });
}
function deleteFundExpenseDay(token, nganh, date){
  const who = auth_(token);
  const ng = validFundNganh_(nganh);
  if (!validIsoDate_(date)) throw new Error('Ngày chi không hợp lệ.');
  return withLock_(() => {
    if (!sh_(SH.QUY)) return true;
    ensureSheet_(SH.QUY);
    const targets = fundRows_()
      .filter(r => r.Loai === 'CHI' && r.Nganh === ng && r.Ngay === date);
    targets.forEach(r => softDeleteRow_(SH.QUY, r, who));
    if (targets.length) SpreadsheetApp.flush();
    return true;
  });
}
function deleteFundEntry(token, id){
  const who = auth_(token);
  if (!id) throw new Error('Thiếu mã khoản đóng quỹ.');
  return withLock_(() => {
    if (!sh_(SH.QUY)) return true;
    ensureSheet_(SH.QUY);
    const r = fundRows_().find(x => x.ID === id && (x.Loai === 'THU' || x.Loai === 'CHI'));
    if (r) {
      softDeleteRow_(SH.QUY, r, who);
      SpreadsheetApp.flush();
    }
    return true;
  });
}

function saveItem_(token, name, prefix, o, defaults){
  const who = auth_(token);
  return withLock_(() => {
    const ex = o.ID ? rows_(name).find(r => r.ID === o.ID) : null;
    if (!o.ID) o.ID = prefix + Date.now();
    defaults(o, who);
    if (ex) update_(name, ex._row, toRow_(name, o)); else append_(name, toRow_(name, o));
    return o;
  });
}
function deleteItem_(token, name, id){
  auth_(token);
  return withLock_(() => { const r = rows_(name).find(x => x.ID === id); if (r) sh_(name).deleteRow(r._row); return true; });
}

function saveNotice(token, n){
  return saveItem_(token, SH.TB, 'TB', n, (o, who) => { o.Ngay = o.Ngay || today_(); o.HienThi = o.HienThi || 'Hiện'; o.NguoiDang = who; });
}
function deleteNotice(token, id){ return deleteItem_(token, SH.TB, id); }

function saveEvent(token, e){
  return saveItem_(token, SH.LE, 'LE', e, o => { o.AmLich = o.AmLich === 'Dương' ? 'Dương' : 'Âm'; });
}
function deleteEvent(token, id){ return deleteItem_(token, SH.LE, id); }

function saveSettings(token, obj){
  auth_(token);
  return withLock_(() => {
    // settings_() đọc giá trị ở dòng cuối khi một khóa xuất hiện nhiều lần.
    const rowsByKey = new Map(rows_(SH.CAIDAT).map(r => [r.Khoa, r]));
    SETTING_KEYS.forEach(k => {
      if (!(k in obj)) return;
      const v = String(obj[k] == null ? '' : obj[k]).trim();
      const r = rowsByKey.get(k);
      if (r) update_(SH.CAIDAT, r._row, [k, v, r.GhiChu]);
      else append_(SH.CAIDAT, [k, v, '']);
    });
    return settings_();
  });
}

/* ------------------------- ẢNH THÀNH VIÊN (Google Drive) ------------------------- */
function photoFolder_(){
  let folder = DriveApp.getRootFolder();
  for (const name of ['Quản lý', 'Ảnh đại diện']){
    const matches = folder.getFoldersByName(name);
    folder = matches.hasNext() ? matches.next() : folder.createFolder(name);
  }
  return folder;
}
function trashPhoto_(v){ if (v && !/^https?:/.test(v)){ try { DriveApp.getFileById(v).setTrashed(true); } catch (e) {} } }

/** Nhận ảnh đã thu nhỏ (dataURL JPEG ~40KB) từ web, lưu vào Drive, ghi mã file vào cột Anh */
function uploadPhoto(token, id, dataUrl){
  auth_(token);
  const mm = String(dataUrl || '').match(/^data:(image\/[a-z]+);base64,(.+)$/);
  if (!mm) throw new Error('Ảnh không hợp lệ.');
  if (mm[2].length > 1500000) throw new Error('Ảnh quá lớn.');
  return withLock_(() => {
    const r = rows_(SH.TV).find(x => x.ID === id);
    if (!r) throw new Error('Không tìm thấy thành viên.');
    const f = photoFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(mm[2]), mm[1], id + '_' + Date.now() + '.jpg'));
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    trashPhoto_(r.Anh);
    r.Anh = f.getId(); r.CapNhat = now_();
    update_(SH.TV, r._row, toRow_(SH.TV, r));
    return { Anh: r.Anh };
  });
}
function removePhoto(token, id){
  auth_(token);
  return withLock_(() => {
    const r = rows_(SH.TV).find(x => x.ID === id);
    if (!r) throw new Error('Không tìm thấy thành viên.');
    trashPhoto_(r.Anh); r.Anh = ''; r.CapNhat = now_();
    update_(SH.TV, r._row, toRow_(SH.TV, r));
    return { Anh: '' };
  });
}

/* ------------------------- CÀI ĐẶT LẦN ĐẦU ------------------------- */
function setup(){
  const ss = SpreadsheetApp.getActive();
  withLock_(photoFolder_); // tạo thư mục ảnh và xin quyền Google Drive
  Object.keys(HEAD).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.getRange(1, 1, s.getMaxRows(), HEAD[n].length).setNumberFormat('@');
    s.getRange(1, 1, 1, HEAD[n].length).setValues([HEAD[n]]).setFontWeight('bold').setBackground('#e7f1ec');
    s.setFrozenRows(1);
  });
  const have = settings_();
  DEFAULT_SETTINGS.forEach(r => { if (!(r[0] in have)) append_(SH.CAIDAT, r); });
  if (sh_(SH.ADMIN).getLastRow() < 2) append_(SH.ADMIN, ['Gia Trưởng', '1234', 'ĐỔI MÃ PIN NÀY NGAY']);
  if (sh_(SH.LE).getLastRow() < 2) DEFAULT_LE.forEach((l, i) => append_(SH.LE, ['LE' + (i + 1), l[0], String(l[1]), String(l[2]), l[3], l[4]]));
  ['Sheet1', 'Trang tính1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}
