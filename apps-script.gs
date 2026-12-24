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

const PHIEN_BAN = 2;
const COLLS = ['posts', 'customers', 'orders'];
const CARRIER_NAME = { spx: 'SPX', vtp: 'ViettelPost', jt: 'J&T', best: 'Best Express', direct: 'Ship trực tiếp' };
const STATUS_NAME = { chot: 'Đã chốt', dat: 'Đã đặt TQ', ve: 'Hàng về', gui: 'Đã gửi', xong: 'Khách đã nhận', huy: 'Hủy' };

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== MA_BI_MAT) return out_({ ok: false, error: 'Sai mã bí mật' });
  return out_({ ok: true, data: readData_(), version: PHIEN_BAN });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Dữ liệu gửi lên không đọc được' }); }
  if (body.key !== MA_BI_MAT) return out_({ ok: false, error: 'Sai mã bí mật' });
  if (body.action === 'resolve') {
    let url = '';
    try { url = resolveFb_(String(body.url || '')); } catch (err) { url = ''; }
    return out_({ ok: true, resolved: !!url, url: url, version: PHIEN_BAN });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const merged = mergeDb_(readData_(), body.data || {});
    writeData_(merged);
    try { writeViews_(merged); } catch (err) { /* trang xem chỉ để đọc, lỗi ở đây không ảnh hưởng dữ liệu */ }
    return out_({ ok: true, data: merged, time: Date.now(), version: PHIEN_BAN });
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
    return [o.date || '', p.title || '', p.url || '', c.name || '', c.phone || '', c.address || '', items, t, pd, Math.max(0, t - pd), STATUS_NAME[o.status] || o.status || '', CARRIER_NAME[o.carrier] || o.carrier || '', o.carrier === 'direct' ? (o.shipper ? 'Shipper: ' + o.shipper : '') : (o.tracking || ''), o.note || ''];
  });
  writeTable_('Don_hang', ['Ngày', 'Bài đăng', 'Link bài', 'Khách', 'SĐT', 'Địa chỉ', 'Hàng', 'Tổng tiền', 'Đã trả', 'Còn thu', 'Trạng thái', 'Gửi bằng', 'Mã vận đơn / Shipper', 'Ghi chú'], orderRows);

  const custRows = live('customers').map(function (c) {
    const os = orders.filter(function (o) { return o.customerId === c.id && o.status !== 'huy'; });
    const t = os.reduce(function (s, o) { return s + total_(o); }, 0), pd = os.reduce(function (s, o) { return s + paid_(o); }, 0);
    return [c.name || '', c.phone || '', c.address || '', c.fb || '', os.length, t, pd, Math.max(0, t - pd)];
  });
  writeTable_('Khach_hang', ['Tên', 'SĐT', 'Địa chỉ', 'Tên Facebook', 'Số đơn', 'Tổng tiền', 'Đã trả', 'Còn nợ'], custRows);

  const rate = function (x) { return x.cur === 'cny' ? (+x.rate || 0) : 1; };
  const cost = function (x) { return (+x.qty || 0) * (+x.cost || 0) * rate(x); };
  const srcRows = [];
  const postRows = live('posts').map(function (p) {
    const os = orders.filter(function (o) { return o.postId === p.id && o.status !== 'huy'; });
    const t = os.reduce(function (s, o) { return s + total_(o); }, 0), pd = os.reduce(function (s, o) { return s + paid_(o); }, 0);
    const rev = os.reduce(function (s, o) { return s + (o.items || []).reduce(function (a, i) { return a + (+i.qty || 0) * (+i.price || 0); }, 0); }, 0);
    const src = p.sources || [];
    const c = src.reduce(function (s, x) { return s + cost(x); }, 0), f = src.reduce(function (s, x) { return s + (+x.fee || 0); }, 0);
    src.forEach(function (x) {
      srcRows.push([p.date || '', p.title || '', x.item || '', x.size || '', x.color || '', x.origin || '', x.forwarder || '', x.link || '', +x.qty || 0, +x.cost || 0, x.cur === 'cny' ? 'tệ' : 'đồng', rate(x), +x.fee || 0, cost(x) + (+x.fee || 0)]);
    });
    return [p.date || '', p.title || '', p.url || '', os.length, t, pd, Math.max(0, t - pd), src.length ? c : '', src.length ? f : '', src.length ? rev - c - f : ''];
  });
  writeTable_('Bai_dang', ['Ngày', 'Tiêu đề', 'Link', 'Số đơn', 'Tổng tiền', 'Đã thu', 'Còn thu', 'Tiền nhập', 'Phí VC hộ', 'Lãi'], postRows);
  writeTable_('Nguon_hang', ['Ngày bài', 'Bài đăng', 'Món', 'Size', 'Màu', 'Nguồn gốc', 'Vận chuyển hộ', 'Link nhập', 'SL nhập', 'Giá nhập 1 cái', 'Đơn vị', 'Tỷ giá', 'Phí VC hộ', 'Thành tiền (đồng)'], srcRows);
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

/* Đổi link chia sẻ Facebook (facebook.com/share/...) sang link thật của bài. Trả '' nếu không lấy được. */
function resolveFb_(url) {
  const ok = /^https:\/\/(www\.|m\.|web\.)?(facebook\.com|fb\.me|fb\.watch)\//i;
  if (!ok.test(url)) return '';
  let cur = url;
  for (let i = 0; i < 6; i++) {
    const r = UrlFetchApp.fetch(cur, {
      followRedirects: false, muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36', 'Accept-Language': 'vi-VN,vi;q=0.9,en;q=0.8' }
    });
    const code = r.getResponseCode();
    const h = r.getAllHeaders();
    let loc = h.Location || h.location || '';
    if (Array.isArray(loc)) loc = loc[0];
    if (code >= 300 && code < 400 && loc) {
      if (loc.indexOf('http') !== 0) loc = 'https://www.facebook.com' + loc;
      if (/\/login|\/checkpoint|\/recover/.test(loc)) {
        const m = loc.match(/[?&]next=([^&]+)/);
        if (m) { const nx = decodeURIComponent(m[1]); if (isFbPost_(nx)) return cleanFb_(nx); }
        return '';
      }
      if (!ok.test(loc)) return '';
      cur = loc;
      if (isFbPost_(cur)) return cleanFb_(cur);
      continue;
    }
    if (code === 200) {
      const html = r.getContentText();
      const m = html.match(/<link rel="canonical" href="([^"]+)"/) || html.match(/property="og:url" content="([^"]+)"/);
      if (m) { const u = m[1].replace(/&amp;/g, '&'); if (isFbPost_(u)) return cleanFb_(u); }
    }
    return '';
  }
  return '';
}

function isFbPost_(u) {
  return /facebook\.com\//i.test(u) && !/\/share\//.test(u) &&
    /(\/posts\/|\/videos\/|\/reel\/|\/photo|permalink\.php|story\.php|\/permalink\/|fbid=|\/watch)/i.test(u);
}

function cleanFb_(u) {
  u = u.split('#')[0].replace(/:\/\/(m|web)\.facebook\.com/i, '://www.facebook.com');
  const q = u.split('?');
  if (q.length < 2) return u;
  const keep = q[1].split('&').filter(function (kv) { return /^(story_fbid|id|fbid|v|set)=/.test(kv); });
  return q[0] + (keep.length ? '?' + keep.join('&') : '');
}
