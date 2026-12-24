/**
 * Mã đồng bộ cho app "Đơn hàng FB" với Google Sheet.
 *
 * Cách cài (làm một lần):
 * 1. Mở Google Sheet của bạn > Tiện ích mở rộng > Apps Script.
 * 2. Xóa hết mã có sẵn, dán toàn bộ mã này vào.
 * 3. Đổi MA_BI_MAT bên dưới thành mã riêng của bạn (nhập đúng mã đó trong app). Bấm Lưu.
 * 4. Triển khai > Tùy chọn triển khai mới > chọn loại "Ứng dụng web".
 *    Thực thi với tư cách: Tôi. Người có quyền truy cập: Bất kỳ ai. Bấm Triển khai và cấp quyền.
 * 5. Sao chép "URL ứng dụng web" (đuôi /exec) dán vào mục Cài đặt của app.
 *
 * Dữ liệu gốc nằm ở trang ẩn "_DATA". Các trang Don_hang, Khach_hang, Bai_dang
 * được ghi lại sau mỗi lần đồng bộ để bạn xem, sửa trong app chứ đừng sửa ở đây.
 */
const MA_BI_MAT = 'doi-ma-nay';

const COLLS = ['posts', 'customers', 'orders'];
const STATUS_NAME = { chot: 'Đã chốt', dat: 'Đã đặt TQ', ve: 'Hàng về', gui: 'Đã gửi', xong: 'Xong', huy: 'Hủy' };

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== MA_BI_MAT) return out_({ ok: false, error: 'Sai mã bí mật' });
  return out_({ ok: true, data: readData_() });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Dữ liệu gửi lên không đọc được' }); }
  if (body.key !== MA_BI_MAT) return out_({ ok: false, error: 'Sai mã bí mật' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const merged = mergeDb_(readData_(), body.data || {});
    writeData_(merged);
    try { writeViews_(merged); } catch (err) { /* trang xem chỉ để đọc, lỗi ở đây không ảnh hưởng dữ liệu */ }
    return out_({ ok: true, data: merged, time: Date.now() });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function readData_() {
  const sh = sheet_('_DATA');
  const n = sh.getLastRow();
  if (!n) return { posts: [], customers: [], orders: [] };
  const txt = sh.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0]).slice(1); }).join('');
  try { return JSON.parse(txt); } catch (err) { return { posts: [], customers: [], orders: [] }; }
}

function writeData_(d) {
  const sh = sheet_('_DATA');
  const txt = JSON.stringify(d);
  const rows = [];
  for (let i = 0; i < txt.length; i += 40000) rows.push(['x' + txt.slice(i, i + 40000)]);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
  if (!sh.isSheetHidden()) sh.hideSheet();
}

function mergeDb_(a, b) {
  const r = {};
  COLLS.forEach(function (c) {
    const m = {};
    (a[c] || []).concat(b[c] || []).forEach(function (x) {
      if (!x || !x.id) return;
      const o = m[x.id];
      if (!o || (x.updatedAt || 0) > (o.updatedAt || 0)) m[x.id] = x;
    });
    r[c] = Object.keys(m).map(function (k) { return m[k]; });
  });
  return r;
}

function total_(o) {
  return (o.items || []).reduce(function (s, i) { return s + (+i.qty || 0) * (+i.price || 0); }, 0) + (+o.ship || 0);
}
function paid_(o) {
  return (o.payments || []).reduce(function (s, p) { return s + (+p.amount || 0); }, 0);
}

function writeViews_(d) {
  const live = function (c) { return (d[c] || []).filter(function (x) { return !x.deleted; }); };
  const posts = {}, custs = {};
  live('posts').forEach(function (p) { posts[p.id] = p; });
  live('customers').forEach(function (c) { custs[c.id] = c; });
  const orders = live('orders').sort(function (x, y) { return (y.date || '').localeCompare(x.date || ''); });

  const orderRows = orders.map(function (o) {
    const p = posts[o.postId] || {}, c = custs[o.customerId] || {};
    const t = total_(o), pd = paid_(o);
    const items = (o.items || []).map(function (i) {
      const v = [i.size, i.color].filter(String).join(', ');
      return i.name + (v ? ' (' + v + ')' : '') + ' x' + i.qty;
    }).join('; ');
    return [o.date || '', p.title || '', p.url || '', c.name || '', c.phone || '', c.address || '', items, t, pd, Math.max(0, t - pd), STATUS_NAME[o.status] || o.status || '', o.tracking || '', o.note || ''];
  });
  writeTable_('Don_hang', ['Ngày', 'Bài đăng', 'Link bài', 'Khách', 'SĐT', 'Địa chỉ', 'Hàng', 'Tổng tiền', 'Đã trả', 'Còn thu', 'Trạng thái', 'Mã vận đơn', 'Ghi chú'], orderRows);

  const custRows = live('customers').map(function (c) {
    const os = orders.filter(function (o) { return o.customerId === c.id && o.status !== 'huy'; });
    const t = os.reduce(function (s, o) { return s + total_(o); }, 0), pd = os.reduce(function (s, o) { return s + paid_(o); }, 0);
    return [c.name || '', c.phone || '', c.address || '', c.fb || '', os.length, t, pd, Math.max(0, t - pd)];
  });
  writeTable_('Khach_hang', ['Tên', 'SĐT', 'Địa chỉ', 'Tên Facebook', 'Số đơn', 'Tổng tiền', 'Đã trả', 'Còn nợ'], custRows);

  const postRows = live('posts').map(function (p) {
    const os = orders.filter(function (o) { return o.postId === p.id && o.status !== 'huy'; });
    const t = os.reduce(function (s, o) { return s + total_(o); }, 0), pd = os.reduce(function (s, o) { return s + paid_(o); }, 0);
    return [p.date || '', p.title || '', p.url || '', os.length, t, pd, Math.max(0, t - pd)];
  });
  writeTable_('Bai_dang', ['Ngày', 'Tiêu đề', 'Link', 'Số đơn', 'Tổng tiền', 'Đã thu', 'Còn thu'], postRows);
}

function writeTable_(name, head, rows) {
  const sh = sheet_(name);
  sh.clearContents();
  const all = [head].concat(rows);
  sh.getRange(1, 1, all.length, head.length).setValues(all.map(function (r) {
    return r.map(function (v) { return (typeof v === 'string' && (/^[=+\-@]/.test(v) || /^0\d+$/.test(v))) ? "'" + v : v; });
  }));
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  sh.setFrozenRows(1);
}
