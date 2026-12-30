/**
 * 翻書越嶺，遇見你：後端（Google 試算表 + Apps Script）
 * 1. 把下面 PASSWORD 改成 10 字以上、英數混合的密碼
 * 2. 部署 → 新增部署作業 → 網頁應用程式（執行身分：我；存取：所有人）
 *    第一次會請您授權試算表和雲端硬碟（照片存在您自己的雲端硬碟，不公開）
 * 之後改程式要用「管理部署作業 → 編輯 → 版本選新版本」。
 */
var PASSWORD = 'change-me';

var HEAD = ['取書碼', '班級', '暱稱', '最常陪著我的心情', '2026 的願望', '朋友最常找我', '希望 2027 擁有', '書目登錄號', '送出時間', '同意公開照片', '分享牆', '找到書時間', '第一張：找到的書', '第二張：最喜歡的一頁', '更新時間', '程式用'];
/* 順序要和 index.html 的選項一致 */
var OPT = [
  ['開心', '平靜', '疲憊', '焦慮', '煩躁', '失落', '迷惘', '委屈', '幸福', '興奮', '挫折', '滿足'],
  ['幾乎都實現', '實現了一些', '還在努力中', '忘了許什麼', '換了新願望', '沒有實現'],
  ['一起搞笑', '說心事', '打球運動', '問功課', '吃吃喝喝', '我常自己待著'],
  ['勇氣', '自信', '平靜', '快樂', '好奇', '被理解', '自由', '堅持', '陪伴', '希望', '專注', '療癒']
];

/* 先在上方選「test」按「執行」：會請您授權，並實際存一張小照片、讀回來、再刪掉 */
function test() {
  var name = '測試_可刪除.jpg', b64 = '/9j/4AAQSkZJRgABAQAAAQABAAD/2Q==';
  var it = DriveApp.getFoldersByName('翻書越嶺照片'), f = it.hasNext() ? it.next() : DriveApp.createFolder('翻書越嶺照片');
  var x = f.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', name));
  var ok = Utilities.base64Encode(f.getFilesByName(name).next().getBlob().getBytes()) === b64;
  x.setTrashed(true); sheet();
  console.log(ok ? '成功：照片可以存進雲端硬碟，試算表也建好了。' : '失敗：照片讀回來不一樣，請截圖給 Claude。');
  if (PASSWORD === 'change-me') console.log('提醒：第 8 行的密碼還沒改，老師後台會登不進去。');
}

function doGet() { return out({ ok: true, app: 'fanshu' }); }
function doPost(e) {
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.action === 'load') return out(load(q));
    if (q.action === 'save') return out(locked(function () { return save(q.data || {}); }));
    if (q.action === 'photo') return out(photo(q));
    if (q.action === 'board') return out(board());
    if (q.action === 'img') return out(img(q));
    if (q.action === 'review') { auth(q.password); return out(locked(function () { return review(q); })); }
    if (q.action === 'list') { auth(q.password); return out({ ok: true, rows: rows().map(function (r) { return r.data; }) }); }
    if (q.action === 'del') { auth(q.password); return out(locked(function () { return del(q); })); }
    return out({ ok: false, error: 'unknown action' });
  } catch (x) { return out({ ok: false, error: x.message }); }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function locked(f) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return f(); } finally { l.releaseLock(); } }
function auth(p) {
  var c = CacheService.getScriptCache(), n = Number(c.get('fail') || 0);
  if (n >= 5) throw new Error('密碼錯誤太多次，請 10 分鐘後再試');
  if (PASSWORD === 'change-me' || p !== PASSWORD) { c.put('fail', String(n + 1), 600); throw new Error('密碼不正確'); }
  c.remove('fail');
}
function sheet() {
  var s = SpreadsheetApp.getActiveSpreadsheet(), t = s.getSheetByName('翻書越嶺');
  if (!t) { t = s.insertSheet('翻書越嶺'); t.appendRow(HEAD); t.setFrozenRows(1); }
  return t;
}
function rows() {
  var t = sheet(), n = t.getLastRow();
  if (n < 2) return [];
  return t.getRange(2, HEAD.length, n - 1, 1).getValues().map(function (v, i) {
    try { return { row: i + 2, data: JSON.parse(v[0]) }; } catch (x) { return null; }
  }).filter(function (x) { return x; });
}
function find(code) {
  code = String(code || '').toUpperCase();
  if (!/^[A-Z0-9]{6}$/.test(code)) throw new Error('取書碼是六個英文或數字');
  return rows().filter(function (r) { return r.data.code === code; })[0] || null;
}
function load(q) {
  var c = CacheService.getScriptCache(), n = Number(c.get('miss') || 0);
  if (n >= 80) throw new Error('查詢太頻繁，請稍後再試');
  var h = find(q.code);
  if (!h) { c.put('miss', String(n + 1), 600); throw new Error('找不到這組取書碼，請再看一次'); }
  var d = JSON.parse(JSON.stringify(h.data)); delete d.pic; delete d.pic2; delete d.pid; delete d.off;
  return { ok: true, data: d };
}
function txt(v, n) { return String(v == null ? '' : v).slice(0, n); }
function num(v) { v = Number(v); return v > 0 ? v : ''; }
function idx(x, m) { return x !== null && x !== '' && Number(x) >= 0 && Number(x) < m && Number(x) % 1 === 0 ? Number(x) : null; }
function save(q) {
  var hit = find(q.code), o = hit ? hit.data : null, upd = Number(q.upd) || Date.now();
  if (o && o.upd > upd) return { ok: true, stale: true };
  var a = Array.isArray(q.ans) ? q.ans : [], cls = /^([789]\d\d|老師)$/.test(String(q.cls)) ? String(q.cls) : '';
  var ans = [(Array.isArray(a[0]) ? a[0] : []).slice(0, 2).map(function (x) { return idx(x, 12); }).filter(function (x) { return x !== null; })];
  for (var i = 1; i < 4; i++) ans.push(idx(a[i] === undefined ? null : a[i], OPT[i].length));
  var nick = txt(q.nick, 12), w1 = txt(q.w1, 60);
  put(hit, {
    code: String(q.code).toUpperCase(), nick: nick, cls: cls, ans: ans, q: idx(q.q, 4) || 0,
    book: txt(q.book, 5), old: (Array.isArray(q.old) ? q.old : []).slice(0, 30).map(function (x) { return txt(x, 5); }),
    w1: w1, share: q.share === true, dd: dood(q.dd), dd2: dood(q.dd2), two: q.two === true, sent: num(q.sent), shot: q.shot === true, found: num(q.found), step: txt(q.step, 8),
    /* 下面幾項只由後端決定 */
    pic: o && o.pic || '', pic2: o && o.pic2 || '', pid: o && o.pid || Utilities.getUuid(), off: !!(o && o.off),
    upd: Math.min(upd, Date.now() + 60000)
  });
  return { ok: true };
}
/* 照片上的塗鴉：只收數字，其他一律丟掉 */
function dood(v) {
  var q; try { q = JSON.parse(txt(v, 24000) || '{}'); } catch (x) { return ''; }
  if (!q || typeof q !== 'object') return '';
  var n = function (x) { x = Math.round(Number(x)); return x >= -180 && x <= 1400 ? x : 0; };
  var A = function (a, m, k) { return (Array.isArray(a) ? a : []).slice(0, m).filter(function (x) { return Array.isArray(x); }).map(function (x) { return x.slice(0, k).map(n); }); };
  var o = { r: q.r === 1 ? 1 : 0, s: A(q.s, 24, 5), p: A(q.p, 24, 160) };
  while (JSON.stringify(o).length > 12000 && o.p.length) o.p.pop();
  return JSON.stringify(o);
}
function put(hit, d) {
  var T = function (v) { return v ? Utilities.formatDate(new Date(v), 'Asia/Taipei', 'yyyy/MM/dd HH:mm') : ''; };
  var A = [d.ans[0].map(function (x) { return OPT[0][x]; }).join('、')];
  for (var i = 1; i < 4; i++) A.push(d.ans[i] == null ? '' : OPT[i][d.ans[i]]);
  var v = [d.code, d.cls, d.nick].concat(A, [d.book, T(d.sent), d.share ? '是' : '否', d.off ? '已拿掉' : '', T(d.found), d.pic, d.pic2 || '', T(d.upd), JSON.stringify(d)])
    .map(function (x) { x = String(x); return /^[=+\-@]/.test(x) ? "'" + x : x; });
  var t = sheet(), r = hit ? hit.row : t.getLastRow() + 1;
  t.getRange(r, 1, 1, v.length).setNumberFormat('@').setValues([v]);
}
/* 公開分享牆：抽完書就會出現，只有暱稱、書名、展望，不含取書碼、班級、心情；
   到圖書室拍的照片，本人按「貼上照片牆」就公開，圖書室隨時可以拿掉 */
function pub(n) {
  n = String(n || '').trim();
  return !n || /\d{6,}|幹你|幹妳|操你|肏|雞掰|機掰|雞巴|懶叫|婊|賤人|去死|白痴|智障|低能|f+u+c+k|shit|bitch/i.test(n) ? '一位讀者' : n;
}
function board() {
  var L = rows().map(function (r) { return r.data; }).filter(function (d) { return d.sent; }).sort(function (a, b) { return b.sent - a.sent; }), c = {};
  L.forEach(function (d) { c[d.book] = (c[d.book] || 0) + 1; });
  return { ok: true, n: L.length, f: L.filter(function (d) { return d.found; }).length, b: Object.keys(c).length,
    hp: OPT[3].map(function (_, i) { return L.filter(function (d) { return d.ans[3] === i; }).length; }),
    top: Object.keys(c).map(function (k) { return [k, c[k]]; }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 10),
    ph: [1, 2].reduce(function (A, n) {
      return A.concat(L.filter(function (d) { return wallOk(d) && d[n === 2 ? 'pic2' : 'pic']; }).sort(function (a, b) { return b.found - a.found; }).slice(0, 40)
        .map(function (d) { return { pid: d.pid, n: n, nick: pub(d.nick), book: d.book, dd: d[n === 2 ? 'dd2' : 'dd'] || '' }; }));
    }, []),
    wall: L.filter(function (d) { return !d.off; }).slice(0, 120).map(function (d) {
      var k = wallOk(d);
      return { pid: k ? d.pid : '', nick: pub(d.nick), book: d.book, h: d.ans[3], pic: k && !!d.pic, dd: k && d.pic ? d.dd || '' : '' };
    }) };
}
function wallOk(d) { return d.share && d.sent && d.found && !d.off; }
function review(q) {
  var C = Array.isArray(q.codes) ? q.codes : [];
  rows().forEach(function (r) {
    if (C.indexOf(r.data.code) < 0) return;
    r.data.off = q.off === true;
    put(r, r.data);
  });
  return { ok: true };
}
/* 照片留在老師的私人雲端硬碟，由這裡讀出。已公開的用 pid；自己的用取書碼；老師用密碼 */
function img(q) {
  var d, h, n = q.n === 2 ? 2 : 1;
  if (q.password) { auth(q.password); h = find(q.code); d = h && h.data; }
  else if (q.code) d = load(q) && find(q.code).data;
  else d = rows().map(function (r) { return r.data; }).filter(function (x) { return x.pid === q.pid && wallOk(x); })[0];
  if (!d || !d[n === 2 ? 'pic2' : 'pic']) return { ok: false, error: '找不到照片' };
  var it = DriveApp.getFoldersByName('翻書越嶺照片'), f = it.hasNext() ? it.next().getFilesByName(fname(d.code, n)) : null;
  if (!f || !f.hasNext()) return { ok: false, error: '找不到照片' };
  return { ok: true, img: 'data:image/jpeg;base64,' + Utilities.base64Encode(f.next().getBlob().getBytes()) };
}
function fname(code, n) { return code + (n === 2 ? '_2' : '_1') + '.jpg'; }
/* 照片存進老師雲端硬碟的私人資料夾，重傳會換掉舊的 */
function photo(q) {
  var m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(q.img || '')), n = q.n === 2 ? 2 : 1;
  if (!m || m[1].length > 2000000) throw new Error('照片格式不對或太大');
  return locked(function () {
    var h = find(q.code); if (!h || !h.data.sent) throw new Error('找不到這組取書碼');
    var c = CacheService.getScriptCache(), k = 'up' + h.data.code, t = Number(c.get(k) || 0);
    if (t >= 20) throw new Error('上傳太多次了，請晚一點再試');
    c.put(k, String(t + 1), 3600);
    var it = DriveApp.getFoldersByName('翻書越嶺照片'), f = it.hasNext() ? it.next() : DriveApp.createFolder('翻書越嶺照片');
    var name = fname(h.data.code, n), old = f.getFilesByName(name);
    while (old.hasNext()) old.next().setTrashed(true);
    h.data[n === 2 ? 'pic2' : 'pic'] = f.createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', name)).getUrl();
    put(h, h.data);
    return { ok: true };
  });
}
function del(q) {
  var h = find(q.code); if (!h) return { ok: true };
  var it = DriveApp.getFoldersByName('翻書越嶺照片'), f = it.hasNext() ? it.next() : null;
  if (f) [1, 2].forEach(function (n) { var fs = f.getFilesByName(fname(h.data.code, n)); while (fs.hasNext()) fs.next().setTrashed(true); });
  sheet().deleteRow(h.row);
  return { ok: true };
}
