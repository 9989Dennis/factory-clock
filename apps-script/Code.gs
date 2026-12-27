/**
 * 工廠打卡系統 — 伺服器端 (Google Apps Script)
 * 所有時間、權限、薪水都在這裡判斷，手機畫面只負責顯示。
 * 名稱結尾有底線 _ 的函式，網頁無法直接呼叫。
 */
const VERSION = '2.0.0-beta9';
const TZ = 'Asia/Taipei';
const QR_SEC = 30;        // 門口 QR code 幾秒換一次
const PASS_SEC = 300;     // 掃描後幾秒內要完成打卡
const LOCK_FAILS = 5;     // 密碼連續錯幾次鎖定
const LOCK_SEC = 600;     // 鎖定幾秒
const VIEW_DAYS = 60;     // 離職後幾天內還能查看紀錄（不能打卡）
const CUT = '06:00';      // 半夜 12 點到這個時間以前的下班，算前一天的班
const WAIT_MIN = 5;       // 上班後幾分鐘內不能打下班卡
const EARLY_MIN = 30;     // 上班後幾分鐘內按下班，要先確認

// ---------- 資料表 ----------
const TABLES_ = {
  '員工': ['工號', '姓名', '密碼', '鹽', '角色', '薪資制', '薪資', '到職日', '離職日', '狀態', '須改密碼', 'LINE', 'LINE名稱', 'LINE申請', '手機', 'LINE ID', '同意保留', '評價', '註記', '登入', '身分'],
  '打卡': ['編號', '工號', '日期', '上班', '下班', '日別', '異常狀態', '加班確認', '核准加班分鐘', '假日工資', '姓名', '來源'],
  '補打卡': ['編號', '工號', '日期', '類別', '時間', '原因', '狀態', '處理時間'],
  '修改紀錄': ['編號', '修改人', '時間', '對象', '修改前', '修改後', '原因'],
  '月結': ['月份', '工號', '姓名', '正常工時', '平日加班', '休息日加班', '每小時工資', '應發金額', '月結時間', '明細'],
  '工讀申請': ['編號', 'LINE', 'LINE名稱', '姓名', '手機', 'LINE ID', '同意保留', '時間', '狀態'],
  '薪資項目': ['編號', '月份', '工號', '姓名', '名稱', '數字', '單位', '時間'],
  '對帳': ['編號', '月份', '工號', '狀態', '金額', '說明', '時間', '回覆'],
  '離職結清': ['編號', '工號', '姓名', '薪資制', '離職日', '月份', '金額', '明細', '結清時間', '結清人'],
  '通知': ['編號', '內容', '對象', '截止', '名額', '時間', '狀態', '已發則數', '要回覆'],
  '通知回覆': ['編號', '通知', '工號', '姓名', '回覆', '時間'],
  '設定': ['項目', '內容']
};
const DEFAULTS_ = {
  '工廠名稱': '我的工廠',
  '休息開始': '12:00', '休息結束': '13:00', '晚休開始': '', '晚休結束': '',
  '例假星期': '0', '休息日星期': '6',               // 0=星期日 … 6=星期六
  '加班倍率1': '4/3', '加班倍率2': '5/3', '加班倍率3': '8/3',
  '最低工資': '2026:29500:196,2027:30900:205',      // 年:月薪:時薪
  '國定假日': '2026-12-25,2027-01-01,2027-02-04,2027-02-05,2027-02-08,2027-02-09,2027-02-10,2027-03-01,2027-04-05,2027-04-06,2027-04-30,2027-06-09,2027-09-15,2027-09-28,2027-10-11,2027-10-25,2027-12-24,2027-12-31',
  '網址': '', 'LIFF網址': '',
  '進位分鐘': '0',                                  // 不足 0.5 小時的部分，超過幾分鐘就多計 0.5 小時
  '補卡通知時間': '09:00'                           // 月薪人員前一天漏打卡，幾點以後用 LINE 通知；空白不通知
};

let G_ = {};   // 同一次執行內的暫存，避免重複讀試算表

function sheet_(name) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) fail_('找不到資料表「' + name + '」，請老闆在試算表選單執行「打卡系統 → 安裝」');
  return s;
}
function rows_(name) {
  if (G_[name]) return G_[name];
  const cols = TABLES_[name], s = sheet_(name), n = s.getLastRow() - 1;
  const v = n > 0 ? s.getRange(2, 1, n, cols.length).getDisplayValues() : [];
  return G_[name] = v.map((r, i) => { const o = { _r: i + 2 }; cols.forEach((c, j) => o[c] = String(r[j]).trim()); return o; }).filter(o => o[cols[0]] !== '');
}
function put_(name, o) {   // 有 _r 就更新該列，沒有就新增一列
  const cols = TABLES_[name], s = sheet_(name), isNew = !o._r;
  if (isNew) o._r = s.getLastRow() + 1;
  if (o._r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 50);
  // 先設為純文字，試算表才不會把 08:00 自動改成日期
  s.getRange(o._r, 1, 1, cols.length).setNumberFormat('@').setValues([cols.map(c => o[c] === undefined || o[c] === null ? '' : String(o[c]))]);
  if (isNew) rows_(name).some(x => x._r === o._r) || G_[name].push(o);
  return o;
}
function log_(who, target, before, after, reason) {
  put_('修改紀錄', { '編號': id_('L'), '修改人': who, '時間': now_().text, '對象': target, '修改前': before || '(無)', '修改後': after || '(無)', '原因': reason || '' });
}
const id_ = p => p + Utilities.getUuid().replace(/-/g, '').slice(0, 12);

function locked_(fn) {   // 排隊寫入，兩人同時打卡不會互相覆蓋
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) fail_('同時使用的人較多，請再按一次');
  try { G_ = {}; const r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}

// ---------- 小工具 ----------
function fail_(msg, code) { const e = new Error(msg); e.user = true; e.code = code || ''; throw e; }
const pad_ = n => String(n).padStart(2, '0');
function now_() {
  const d = new Date(), text = Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss');
  return { ms: d.getTime(), text: text, date: text.slice(0, 10), time: text.slice(11, 16), ym: text.slice(0, 7) };
}
const min_ = t => { const p = t.split(':'); return Number(p[0]) * 60 + Number(p[1]); };
/** 手機號碼一律整理成 09 開頭的 10 碼。試算表若把開頭的 0 吃掉（剩 9 碼），這裡會補回來。 */
function tel_(s) {
  let t = String(s === undefined || s === null ? '' : s).replace(/[\s\-()+]/g, '');
  if (/^8869\d{8}$/.test(t)) t = '0' + t.slice(3); else if (/^9\d{8}$/.test(t)) t = '0' + t;
  return /^09\d{8}$/.test(t) ? t : '';
}
const okTime_ = t => /^([01]\d|2[0-3]):[0-5]\d$/.test(t || '');
function okDate_(s) { if (!/^\d{4}-\d\d-\d\d$/.test(s || '')) return false; const d = new Date(s + 'T00:00:00Z'); return !isNaN(d) && d.toISOString().slice(0, 10) === s; }
const okYm_ = s => /^20\d\d-(0[1-9]|1[0-2])$/.test(s || '');
const dow_ = s => new Date(s + 'T00:00:00Z').getUTCDay();
const daysIn_ = ym => new Date(Date.UTC(+ym.slice(0, 4), +ym.slice(5, 7), 0)).getUTCDate();
const over_ = (a, b, c, d) => Math.max(0, Math.min(b, d) - Math.max(a, c));
function clean_(s, max) { return String(s === undefined || s === null ? '' : s).replace(/[\u0000-\u001f]+/g, ' ').trim().replace(/^[=+\-@]+/, '').trim().slice(0, max || 50); }   // 開頭是 = 會變成公式，所以去掉
function hmText_(m) { return Math.floor(m / 60) + ' 小時' + (m % 60 ? ' ' + m % 60 + ' 分' : ''); }

// ---------- 設定 ----------
function cfg_() {
  if (G_.cfg) return G_.cfg;
  const o = Object.assign({}, DEFAULTS_);
  rows_('設定').forEach(r => { if (r['項目'] in DEFAULTS_) o[r['項目']] = r['內容']; });
  return G_.cfg = {
    raw: o, name: o['工廠名稱'], up: Number(o['進位分鐘']) || 0, b1: min_(o['休息開始']), b2: min_(o['休息結束']), d1: o['晚休開始'] ? min_(o['晚休開始']) : 0, d2: o['晚休結束'] ? min_(o['晚休結束']) : 0,
    off: +o['例假星期'], rest: +o['休息日星期'], hol: o['國定假日'].split(',').filter(Boolean),
    m1: o['加班倍率1'], m2: o['加班倍率2'], m3: o['加班倍率3'],
    minWage: o['最低工資'].split(',').map(x => x.split(':').map(Number)).sort((a, b) => a[0] - b[0])
  };
}
function setCfg_(k, v) { const r = rows_('設定').find(x => x['項目'] === k) || { '項目': k }; r['內容'] = v; put_('設定', r); delete G_.cfg; }
function minWage_(year) { const L = cfg_().minWage.filter(x => x[0] <= year); return L.length ? L[L.length - 1] : cfg_().minWage[0]; }
function dayType_(date) {
  const c = cfg_(), w = dow_(date);
  return c.hol.indexOf(date) >= 0 ? '國定假日' : w === c.off ? '例假' : w === c.rest ? '休息日' : '平日';
}

// ---------- 工時與薪水 ----------
const night_ = (a, b) => !!a && !!b && b < a && b < CUT;   // 下班時間比上班早，又在清晨以前：跨日下班
const outMin_ = (a, b) => min_(b) + (night_(a, b) ? 1440 : 0);
const live_ = (d, now) => d === now.date || (now.time < CUT && d === shift_(now.date, -1));   // 這天的班可能還沒結束
const future_ = (d, a, b, now) => !!b && (night_(a, b) ? shift_(d, 1) : d) + ' ' + b > now.text.slice(0, 16);
const UNIT_ = 30, DAY_ = 480;   // 最小單位 0.5 小時；一天 8 小時以內是正常工時
/** 一天的工時(分鐘)。上下班時間不固定，照實際打卡計算：扣掉休息時間，以 0.5 小時為單位，平日超過 8 小時列為加班。 */
function calcDay_(inT, outT, type, c) {
  const z = { reg: 0, ot: 0, total: 0 };
  if (!inT || !outT) return z;
  const a = min_(inT), b = outMin_(inT, outT), net = Math.max(0, b - a - (b > a ? over_(a, b, c.b1, c.b2) + (c.d2 > c.d1 ? over_(a, b, c.d1, c.d2) : 0) : 0)), more = net % UNIT_;
  z.total = net - more + (more > c.up ? UNIT_ : 0);
  z.reg = type === '平日' ? Math.min(z.total, DAY_) : 0; z.ot = z.total - z.reg;
  return z;
}
/** 那天有沒有人上班。整廠沒有人打卡就當作停工，不算漏打卡。 */
function worked_(date) {
  if (!G_.worked) { G_.worked = {}; rows_('打卡').forEach(r => { if (r['上班'] || r['下班']) G_.worked[r['日期']] = 1; }); }
  return !!G_.worked[date];
}
// 分數計算，避免 1.33、1.66 的誤差
const F_ = (n, d) => ({ n: BigInt(n), d: BigInt(d || 1) });
const fadd_ = (a, b) => ({ n: a.n * b.d + b.n * a.d, d: a.d * b.d });
const fmul_ = (a, b) => ({ n: a.n * b.n, d: a.d * b.d });
const fceil_ = a => { const q = a.n / a.d; return Number(a.n % a.d > BigInt(0) ? q + BigInt(1) : q); };
const fnum_ = a => Number(a.n * BigInt(100000) / a.d) / 100000;
const ftext_ = s => { const p = String(s).split('/'); return F_(p[0], p[1] || 1); };

const employed_ = (e, d) => d >= e['到職日'] && (!e['離職日'] || d <= e['離職日']);

/** 算一位員工一個月。issues 是月結前一定要處理的事，warn 只是提醒。 */
function calcMonth_(emp, ym) {
  const c = cfg_(), now = now_(), n = daysIn_(ym), hourly = emp['薪資制'] === '時薪', pay = Number(emp['薪資']);
  const recs = {}; rows_('打卡').forEach(r => { if (r['工號'] === emp['工號'] && r['日期'].slice(0, 7) === ym) recs[r['日期']] = r; });
  const t = { reg: 0, wd1: 0, wd2: 0, r1: 0, r2: 0, r3: 0, hol: 0, otAll: 0 };
  const days = [], issues = [], warn = [], gone = []; let active = 0, over12 = 0;
  for (let i = 1; i <= n; i++) {
    const date = ym + '-' + pad_(i), r = recs[date], type = dayType_(date), on = employed_(emp, date);
    if (on) active++;
    if (!r || (!r['上班'] && !r['下班'] && !r['假日工資'])) {
      const miss = !hourly && on && type === '平日' && date < now.date && worked_(date); if (miss) gone.push(date);
      if (miss || type !== '平日') days.push({ date: date, type: type, in: '', out: '', reg: 0, ot: 0, st: miss ? '未打卡' : '' });
      continue;
    }
    const d = calcDay_(r['上班'], r['下班'], type, c), row = { date: date, type: type, in: r['上班'], out: r['下班'], reg: d.reg, ot: d.ot, st: '', edited: false, src: r['來源'] };
    const both = r['上班'] && r['下班'], holiday = type === '國定假日' || type === '例假';
    if (!both && (r['上班'] || r['下班'])) {
      row.st = r['上班'] ? (live_(date, now) ? '上班中' : '缺下班') : '缺上班';
      if (row.st !== '上班中') issues.push({ no: emp['工號'], name: emp['姓名'], date: date, kind: 'punch', text: row.st + '打卡' });
    } else if (holiday) {
      row.ot = 0; row.total = d.total; row.pay = r['假日工資'];
      if (r['假日工資'] === '') { row.st = '待確認'; issues.push({ no: emp['工號'], name: emp['姓名'], date: date, kind: 'hol', text: type + '出勤 ' + hmText_(d.total) + '，請輸入工資' }); }
      else t.hol += Number(r['假日工資']);
    } else {
      if (type === '平日') t.reg += d.reg;
      if (d.ot) {
        if (r['加班確認'] !== '是') { row.st = '待確認'; row.wait = true; issues.push({ no: emp['工號'], name: emp['姓名'], date: date, kind: 'ot', min: d.ot, text: (type === '平日' ? '加班 ' : '休息日出勤 ') + hmText_(d.ot) + '，待確認' }); }
        else {
          const m = Math.min(d.ot, Number(r['核准加班分鐘']) || 0); row.okOt = m; t.otAll += m;
          if (type === '平日') { t.wd1 += Math.min(m, 120); t.wd2 += Math.max(0, m - 120); }
          else { t.r1 += Math.min(m, 120); t.r2 += Math.min(360, Math.max(0, m - 120)); t.r3 += Math.max(0, m - 480); }
        }
      }
    }
    if (d.total > 720) over12++;
    days.push(row);
  }
  const edited = {}; rows_('修改紀錄').forEach(l => { const m = l['對象'].match(/^打卡 (\S+) (\S+)$/); if (m && m[1] === emp['工號']) edited[m[2]] = 1; });
  days.forEach(d => { d.edited = !!edited[d.date]; });
  rows_('補打卡').forEach(f => { if (f['工號'] === emp['工號'] && f['日期'].slice(0, 7) === ym && f['狀態'] === '待審核') issues.push({ no: emp['工號'], name: emp['姓名'], date: f['日期'], kind: 'fix', text: '補打卡申請待審核' }); });

  // 每分鐘工資 = 時薪 / 60，或 月薪 / 240 / 60
  const perMin = hourly ? F_(pay, 60) : F_(pay, 14400), part = (m, k) => fmul_(fmul_(perMin, F_(m)), ftext_(k)), lines = [];
  let sum = F_(0);
  const add = (name, note, f) => { if (f.n !== BigInt(0)) { sum = fadd_(sum, f); lines.push({ name: name, note: note, v: fnum_(f) }); } };
  if (hourly) add('正常工時', hmText_(t.reg), part(t.reg, '1'));
  else add('月薪', active < n ? '在職 ' + active + ' 天 / ' + n + ' 天' : '', F_(pay * active, n));
  add('平日加班 前 2 小時', hmText_(t.wd1) + ' × ' + c.m1, part(t.wd1, c.m1));
  add('平日加班 第 3 小時起', hmText_(t.wd2) + ' × ' + c.m2, part(t.wd2, c.m2));
  add('休息日 前 2 小時', hmText_(t.r1) + ' × ' + c.m1, part(t.r1, c.m1));
  add('休息日 第 3–8 小時', hmText_(t.r2) + ' × ' + c.m2, part(t.r2, c.m2));
  add('休息日 第 9 小時起', hmText_(t.r3) + ' × ' + c.m3, part(t.r3, c.m3));
  add('假日出勤工資', '老闆確認', F_(t.hol));

  const items = rows_('薪資項目').filter(i => i['工號'] === emp['工號'] && i['月份'] === ym).map(i => ({ id: i['編號'], name: i['名稱'], num: Number(i['數字']), unit: i['單位'] }));
  items.forEach(i => add(i.name, i.unit === '月' ? i.num + ' 個月本薪' : '', i.unit === '月' ? F_(Math.round(i.num * 100) * pay, 100) : F_(i.num)));
  if (sum.n < BigInt(0)) warn.push('扣款超過應領金額，請檢查薪資項目');

  const w = minWage_(+ym.slice(0, 4)), low = hourly ? w[2] : w[1];
  if (pay < low) warn.push('低於 ' + ym.slice(0, 4) + ' 年最低工資 ' + (hourly ? '時薪 ' : '月薪 ') + low + ' 元');
  if (over12) warn.push('有 ' + over12 + ' 天工時超過 12 小時');
  if (t.otAll > 46 * 60) warn.push('本月加班 ' + hmText_(t.otAll) + '，超過 46 小時');
  if (gone.length) warn.push('有 ' + gone.length + ' 個平日沒有打卡，沒有扣薪');
  return {
    no: emp['工號'], tel: tel_(emp['手機']), items: items, name: emp['姓名'], type: emp['薪資制'], pay: pay, hour: hourly ? pay : pay / 240, reg: t.reg, wd: t.wd1 + t.wd2, rest: t.r1 + t.r2 + t.r3,
    hol: t.hol, absent: gone.length, gone: gone, amount: fceil_(sum), lines: lines, days: days, issues: issues, warn: warn
  };
}
const closed_ = ym => rows_('月結').filter(r => r['月份'] === ym);
function noClosed_(date, no) {
  if (closed_(date.slice(0, 7)).length) fail_(date.slice(0, 7) + ' 已經月結，不能再修改');
  if (no && paid_(no, date.slice(0, 7))) fail_('這位員工 ' + date.slice(0, 7) + ' 的薪水已經離職結清，不能再修改');
}
// ---------- 離職結清 ----------
// 結清時把那個月的計算結果存下來，月結直接用這份，金額不會再變，也不會重複付款
const paidRows_ = () => G_['離職結清'] || (SpreadsheetApp.getActiveSpreadsheet().getSheetByName('離職結清') ? rows_('離職結清') : []);   // 還沒結清過就沒有這張表
const paid_ = (no, ym) => paidRows_().find(r => r['工號'] === no && (!ym || r['月份'] === ym));
const calc_ = (e, ym) => { const p = paid_(e['工號'], ym); return p ? JSON.parse(p['明細']) : calcMonth_(e, ym); };
const nextYm_ = ym => ym.slice(5) === '12' ? (+ym.slice(0, 4) + 1) + '-01' : ym.slice(0, 5) + pad_(+ym.slice(5) + 1);
/** 離職的人還沒付清的月份。開始使用系統以前的月份不算。 */
function dueYms_(e) {
  const no = e['工號'], last = e['離職日'].slice(0, 7), L = []; if (!last) return L;
  if (G_.first === undefined) G_.first = rows_('打卡').reduce((m, r) => !m || r['日期'] < m ? r['日期'] : m, '');
  if (!G_.first) return L;
  const some = ym => e['薪資制'] === '月薪' || rows_('打卡').some(r => r['工號'] === no && r['日期'].slice(0, 7) === ym) || rows_('薪資項目').some(i => i['工號'] === no && i['月份'] === ym);   // 工讀生沒來的月份不用結
  for (let ym = (e['到職日'] > G_.first ? e['到職日'] : G_.first).slice(0, 7); ym <= last; ym = nextYm_(ym)) if (!closed_(ym).length && !paid_(no, ym) && some(ym)) L.push(ym);
  return L;
}
/** 最後一天的班結束才能結清：過了最後工作日，或當天已經打完上下班。 */
function ended_(e, now) {
  const d = e['離職日']; if (!d || d > now.date) return false; if (!live_(d, now)) return true;
  const r = rec_(e['工號'], d); return !!(r && r['上班'] && r['下班']);
}
const due_ = e => dueYms_(e).map(ym => Object.assign(calcMonth_(e, ym), { ym: ym }));
function staffIn_(ym) { return rows_('員工').filter(e => e['角色'] === '員工' && e['到職日'].slice(0, 7) <= ym && (!e['離職日'] || e['離職日'].slice(0, 7) >= ym)); }
function month_(ym) {
  const done = closed_(ym);
  return done.length ? { ym: ym, closed: done[0]['月結時間'], list: done.map(r => JSON.parse(r['明細'])) } : { ym: ym, closed: '', list: staffIn_(ym).map(e => calc_(e, ym)) };
}

// ---------- 打卡紀錄 ----------
const rec_ = (no, date) => rows_('打卡').find(r => r['工號'] === no && r['日期'] === date);
const recText_ = r => r ? '上班 ' + (r['上班'] || '無') + '，下班 ' + (night_(r['上班'], r['下班']) ? '翌日 ' : '') + (r['下班'] || '無') : '';
/** 現在打卡算哪一天的班。清晨以前，前一天有上班、今天還沒開始，就算前一天。 */
function workDay_(no, now, out) {
  if (now.time >= CUT) return now.date;
  const y = shift_(now.date, -1), t = rec_(no, now.date), r = rec_(no, y);
  return !(t && (t['上班'] || t['下班'])) && r && r['上班'] && (out || !r['下班'] || night_(r['上班'], r['下班'])) ? y : now.date;
}
function fillRec_(r) {   // 存檔前更新日別和異常狀態，試算表上也看得懂
  const type = r['日別'] = dayType_(r['日期']), d = calcDay_(r['上班'], r['下班'], type, cfg_()), s = [];
  if (!r['上班'] && r['下班']) s.push('缺上班');
  if (r['上班'] && !r['下班']) s.push(live_(r['日期'], now_()) ? '上班中' : '缺下班');
  if ((type === '國定假日' || type === '例假') ? (d.total && r['假日工資'] === '') : (d.ot && r['加班確認'] !== '是')) s.push('待確認');
  r['異常狀態'] = s.join('、'); r['姓名'] = (emp_(r['工號']) || {})['姓名'] || '';
  return r;
}
const saveRec_ = r => put_('打卡', fillRec_(r));
const newRec_ = (no, date) => ({ '編號': id_('P'), '工號': no, '日期': date, '上班': '', '下班': '', '加班確認': '', '核准加班分鐘': '', '假日工資': '' });
function setTimes_(r, a, b) { if (r['上班'] !== a || r['下班'] !== b) { r['加班確認'] = ''; r['核准加班分鐘'] = ''; } r['上班'] = a; r['下班'] = b; if (a && b && b < a && !night_(a, b)) fail_('下班時間不能早於上班時間。過半夜 12 點下班，最晚只能填到 05:59'); }

// ---------- 密碼、登入、QR ----------
function prop_(k) { if (!G_.props) G_.props = PropertiesService.getScriptProperties().getProperties(); if (!G_.props[k]) fail_('系統尚未安裝，請老闆在試算表選單執行「打卡系統 → 安裝」'); return G_.props[k]; }
const hmac_ = s => Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, prop_('secret'), Utilities.Charset.UTF_8)).replace(/=+$/, '');
function hashPw_(pw, salt) { let h = 'pw|' + salt + '|' + pw; for (let i = 0; i < 100; i++) h = hmac_(h + '|' + salt); return h; }
function setPw_(e, pw, must) { e['鹽'] = Utilities.getUuid(); e['密碼'] = hashPw_(pw, e['鹽']); e['須改密碼'] = must ? '是' : ''; }
function checkPw_(pw) { if (typeof pw !== 'string' || pw.length < 6 || pw.length > 50) fail_('密碼至少 6 個字'); }
/** 過了離職日就自動停用。最後一天的班可能過半夜，所以到隔天清晨才停。 */
const active_ = e => { const now = now_(); return e['狀態'] === '在職' && (!e['離職日'] || e['離職日'] >= now.date || live_(e['離職日'], now)); };
const daysAgo_ = n => Utilities.formatDate(new Date(now_().ms - n * 864e5), TZ, 'yyyy-MM-dd').slice(0, 10);
const can_ = e => active_(e) || (!!e['離職日'] && e['離職日'] >= daysAgo_(VIEW_DAYS));   // 離職後 60 天內可以查看
/** 員工或工讀生。舊資料沒有填身分時，自己申請並核准的是工讀生，老闆建立的是員工。 */
const kind_ = e => e['身分'] || ((isTest_(e['工號']) ? e['薪資制'] === '時薪' : !!e['LINE'] && rows_('工讀申請').some(w => w['狀態'] === '已核准' && w['LINE'] === e['LINE'])) ? '工讀生' : '員工');
const inGroup_ = (to, e) => to === '全部' || to === e['薪資制'] || to === kind_(e);   // 月薪、時薪是舊通知用的
const GROUPS_ = ['全部', '員工', '工讀生', '月薪', '時薪'];
const emp_ = no => rows_('員工').find(e => e['工號'] === no);
const byTel_ = t => t ? rows_('員工').find(e => e['角色'] === '員工' && active_(e) && tel_(e['手機']) === t) : undefined;
const find_ = x => byTel_(tel_(x)) || emp_(clean_(x, 20).toUpperCase());   // 員工用手機號碼找，老闆用 BOSS
// 開啟 LINE 登入後，員工的登入只認綁定的 LINE；換綁或解除後，舊的登入立刻失效
const byLine_ = e => e['角色'] === '員工' && e['登入'] !== '密碼' && lineOn_();   // 沒有手機的員工，「登入」欄是「密碼」
const key_ = e => byLine_(e) ? 'LINE|' + e['LINE'] : e['密碼'];
function session_(e, ms) { const exp = now_().ms + (ms || (e['角色'] === '老闆' ? 1 : 180) * 864e5), b = e['工號'] + '.' + exp; return b + '.' + hmac_('s|' + b + '|' + key_(e)); }
function auth_(token, role, view) {   // view：離職 60 天內也可以
  const p = String(token || '').split('.'), e = p.length === 3 && Number(p[1]) > now_().ms ? emp_(p[0]) : null;
  if (!e || !(view ? can_(e) : active_(e)) || (byLine_(e) && !e['LINE']) || hmac_('s|' + p[0] + '.' + p[1] + '|' + key_(e)) !== p[2]) fail_('請重新登入', 'LOGIN');
  if (role && e['角色'] !== role) fail_('沒有權限');
  if (role && e['須改密碼'] === '是' && !byLine_(e)) fail_('請先更改密碼', 'CHANGE');
  return e;
}
const qrToken_ = w => hmac_('qr|' + w).slice(0, 14);
function qrOk_(k) { const w = Math.floor(now_().ms / 1000 / QR_SEC); return [w, w - 1].some(x => qrToken_(x) === k); }   // 前一組也收，避免剛好換碼
function newPass_() { const b = now_().ms + '.' + Utilities.getUuid().slice(0, 8); return b + '.' + hmac_('pass|' + b).slice(0, 20); }
/** 打卡電腦：老闆在工廠的電腦登記一次，帳號密碼的員工才能在那台打卡，在家裡登入不能打卡。 */
function pcOk_(t) { const p = String(t || '').split('.'); prop_('secret'); return p.length === 2 && !!G_.props.PC_KEY && hmac_('pc|' + p[0] + '|' + G_.props.PC_KEY) === p[1]; }
function usePass_(pass, no) {
  const p = String(pass || '').split('.');
  if (p.length !== 3 || hmac_('pass|' + p[0] + '.' + p[1]).slice(0, 20) !== p[2]) fail_('請先掃描門口的 QR code', 'RESCAN');
  if (now_().ms - Number(p[0]) > PASS_SEC * 1000) fail_('掃描已超過 5 分鐘，請重新掃描', 'RESCAN');
  const cache = CacheService.getScriptCache(), who = cache.get('pass:' + p[1]);   // 掃一次只能給一個人用
  if (who && who !== no) fail_('這次掃描已經有人打過卡，請重新掃描', 'RESCAN');
  cache.put('pass:' + p[1], no, PASS_SEC + 60);
}
function url_() { return cfg_().raw['網址'] || ScriptApp.getService().getUrl() || ''; }

// ---------- LINE 登入（Channel ID 和 secret 由老闆在試算表選單填入，不會傳到網頁） ----------
const LINE_ONCE_MS = 600 * 1000;   // 不是由手機 LINE 自動登入時，登入只保留 10 分鐘
function lineOn_() { prop_('secret'); return !!(G_.props.LINE_ID && G_.props.LINE_SECRET); }
/** state 帶著這次掃描的通行碼，LINE 登入回來後不用重掃 */
function lineUrl_(pass) {
  const b = now_().ms + '~' + Utilities.getUuid().replace(/-/g, '') + '~' + (pass || ''), state = b + '~' + hmac_('line|' + b).slice(0, 24);
  return 'https://access.line.me/oauth2/v2.1/authorize?response_type=code&client_id=' + encodeURIComponent(G_.props.LINE_ID) + '&redirect_uri=' + encodeURIComponent(url_()) + '&state=' + state + '&scope=profile%20openid&nonce=' + state.split('~')[1] + '&ui_locales=zh-TW&switch_amr=false';
}
function lineState_(state) {
  const p = String(state || '').split('~');
  if (p.length !== 4 || hmac_('line|' + p.slice(0, 3).join('~')).slice(0, 24) !== p[3] || now_().ms - Number(p[0]) > 864e5) return null;
  return { rand: p[1], pass: p[2] };
}
function linePost_(path, payload) {
  const r = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/' + path, { method: 'post', payload: payload, muteHttpExceptions: true });
  if (r.getResponseCode() === 200) return JSON.parse(r.getContentText());
  console.error('LINE ' + path + ' ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 300)); return null;
}
function lineWho_(code, st) {   // 用一次性的 code 向 LINE 查是誰，並確認這份身分是發給我們的
  const bad = () => fail_('LINE 登入沒有完成，請再按一次', 'LINE');
  if (!code || !st) bad();
  const t = linePost_('token', { grant_type: 'authorization_code', code: String(code), redirect_uri: url_(), client_id: G_.props.LINE_ID, client_secret: G_.props.LINE_SECRET });
  if (!t || !t.id_token) bad();
  const w = linePost_('verify', { id_token: t.id_token, client_id: G_.props.LINE_ID, nonce: st.rand });
  if (!w || !w.sub || String(w.aud) !== String(G_.props.LINE_ID) || w.nonce !== st.rand) bad();
  return { sub: String(w.sub), name: clean_(w.name, 30) || '(沒有名稱)', amr: Array.isArray(w.amr) ? w.amr : [] };
}
const lineAsk_ = e => { try { return e['LINE申請'] ? JSON.parse(e['LINE申請']) : null; } catch (x) { return null; } };
function lineHead_() {   // 舊版安裝的「員工」表沒有這三欄標題，補上
  const cols = TABLES_['員工'], s = sheet_('員工');
  if (s.getRange(1, 1, 1, cols.length).getDisplayValues()[0][cols.length - 1] !== cols[cols.length - 1]) s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#E6F0FF');
}

function lineEnter_(w, ms) {   // 已確認是誰：找到員工就登入，找不到就發一張 15 分鐘的申請憑證
  const all = rows_('員工').filter(e => e['角色'] === '員工' && can_(e)), list = all.filter(active_);
  const e = list.find(x => x['LINE'] === w.sub) || all.filter(x => x['LINE'] === w.sub).pop();
  const wait = list.find(x => { const q = lineAsk_(x); return q && q.sub === w.sub; }), ap = rows_('工讀申請').find(x => x['LINE'] === w.sub && x['狀態'] === '待審核');
  if (e) return { token: session_(e, ms), me: mine_(e) };
  if (wait || ap) return { wait: wait ? tel_(wait['手機']) || wait['工號'] : tel_(ap['手機']), line: w.name };
  const ticket = Utilities.getUuid(), old = rows_('員工').filter(x => x['LINE'] === w.sub && x['同意保留'] === '是').pop();
  CacheService.getScriptCache().put('line:' + ticket, JSON.stringify({ sub: w.sub, name: w.name }), 900);
  return { ticket: ticket, line: w.name, old: old ? { name: old['姓名'], tel: tel_(old['手機']), lineId: old['LINE ID'] } : null };
}

// ---------- 對帳、通知 ----------
const recOpen_ = ym => rows_('對帳').some(x => x['月份'] === ym && x['工號'] === '*');
const recRow_ = (no, ym) => rows_('對帳').find(x => x['月份'] === ym && x['工號'] === no);
function recOut_(no, ym, amount) {   // 確認後金額又變了，就要重新確認
  const q = recRow_(no, ym); if (!q) return { st: '還沒確認', note: '', reply: '' };
  return { st: q['狀態'] === '已確認' && Number(q['金額']) !== amount ? '金額有變動' : q['狀態'], note: q['說明'], reply: q['回覆'], time: q['時間'] };
}
const inPoll_ = (p, e) => inGroup_(p['對象'], e) || p['對象'].split(',').indexOf(e['工號']) >= 0;
const pollOn_ = p => p['狀態'] === '開放' && (!p['要回覆'] || p['截止'] > now_().text.slice(0, 16));
const votes_ = id => rows_('通知回覆').filter(v => v['通知'] === id);
const poll_ = id => rows_('通知').find(p => p['編號'] === id) || fail_('找不到這則通知');

// ---------- LINE 官方帳號：主動發送（access token 由老闆在試算表選單填入） ----------
function bot_(path, body) {
  prop_('secret');   // 排隊鎖會清掉暫存，先重新讀取
  const o = { method: body ? 'post' : 'get', headers: { Authorization: 'Bearer ' + G_.props.LINE_BOT }, muteHttpExceptions: true };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/' + path, o);
  if (r.getResponseCode() === 200) return JSON.parse(r.getContentText() || '{}');
  console.error('LINE bot ' + path + ' ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 300)); return null;
}
function botLeft_() { const q = bot_('message/quota'), u = bot_('message/quota/consumption'); if (!q || !u) fail_('連不到 LINE 官方帳號，請檢查 access token'); return q.type === 'none' ? null : Math.max(0, q.value - u.totalUsage); }

/** 月薪人員漏打卡通知，一天檢查一次。由門口螢幕的定時更新帶動，不需要另外的 Google 權限。 */
function remind_() {
  const now = now_(), at = cfg_().raw['補卡通知時間'], KEY = 'REMIND_DAY'; prop_('secret');
  if (!at || !G_.props.LINE_BOT || now.time < at || G_.props[KEY] === now.date) return;
  const P = PropertiesService.getScriptProperties(), yes = daysAgo_(1);
  const last = locked_(() => { const d = P.getProperty(KEY); if (d === now.date) return null; P.setProperty(KEY, now.date); return d || yes; });   // 先記下今天做過，不會重複發
  if (last === null) return;
  const from = last < daysAgo_(7) ? daysAgo_(7) : last, link = cfg_().raw['LIFF網址'] || url_(); let n = 0, bad = 0;   // 停了幾天沒開，最多補查 7 天
  rows_('員工').filter(e => e['角色'] === '員工' && e['薪資制'] === '月薪' && active_(e) && e['LINE']).forEach(e => {
    const L = []; [from.slice(0, 7), yes.slice(0, 7)].filter((x, i, a) => a.indexOf(x) === i && !closed_(x).length).forEach(ym => {
      const m = calcMonth_(e, ym); m.gone.forEach(d => L.push([d, '沒有打卡'])); m.issues.filter(i => i.kind === 'punch').forEach(i => L.push([i.date, i.text]));
    });
    const T = L.filter(x => x[0] >= from && x[0] <= yes && !rows_('補打卡').some(f => f['工號'] === e['工號'] && f['日期'] === x[0] && f['狀態'] === '待審核')).sort((x, y) => x[0] < y[0] ? -1 : 1);
    if (!T.length) return;
    bot_('message/multicast', { to: [e['LINE']], messages: [{ type: 'text', text: '【' + cfg_().name + '】' + e['姓名'] + '，請補打卡：\n' + T.map(x => Number(x[0].slice(5, 7)) + '/' + Number(x[0].slice(8)) + ' ' + x[1]).join('\n') + '\n\n打開後按「申請補打卡」：\n' + link }] }) ? n++ : bad++;
  });
  if (n || bad) locked_(() => log_('系統', '漏打卡通知 ' + now.date, '', '已用 LINE 通知 ' + n + ' 人' + (bad ? '，' + bad + ' 人沒有成功' : ''), ''));
}

// ---------- 網頁入口 ----------
/** LINE 裡的畫面（LIFF）放在別的網站，用這個入口呼叫 api。權限檢查和 api 完全相同。 */
function doPost(e) {
  let q = {}; try { q = JSON.parse(e.postData.contents) || {}; } catch (x) { }
  return ContentService.createTextOutput(JSON.stringify(api(String(q.action || ''), q.data))).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  const p = e && e.parameter || {}, boot = { version: VERSION, factory: '工廠打卡', gate: '', pass: '', scan: '', error: '' };
  try {
    G_ = {}; prop_('secret'); boot.factory = cfg_().name;
    if (p.g) boot.gate = String(p.g);
    else if (p.k) { if (qrOk_(String(p.k))) { boot.pass = newPass_(); boot.scan = 'ok'; } else boot.scan = 'old'; }
    if (!p.g && lineOn_()) {
      if (p.state) {   // 從 LINE 登入回來
        const st = lineState_(p.state);
        if (st && st.pass) { boot.pass = st.pass; boot.left = PASS_SEC * 1000 - (now_().ms - Number(st.pass.split('.')[0])); boot.scan = boot.left > 0 ? 'ok' : 'old'; }
        if (p.code && st) boot.back = { code: String(p.code), state: String(p.state) }; else boot.lineErr = '沒有完成 LINE 登入，請再按一次';
      }
      boot.line = lineUrl_(boot.scan === 'ok' ? boot.pass : '');
    }
  } catch (x) { boot.error = x.user ? x.message : '系統暫時無法使用，請稍後再試'; if (!x.user) console.error(x); }
  const t = HtmlService.createTemplateFromFile('Index');
  t.boot = JSON.stringify(boot).replace(/</g, '\\u003c');
  return t.evaluate().setTitle(boot.factory + ' 打卡').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
/** 網頁唯一會呼叫的函式：api(動作, 資料) */
function api(action, a) {
  try {
    G_ = {};
    if (!Object.prototype.hasOwnProperty.call(API_, action)) fail_('沒有這個功能');
    return { ok: true, data: API_[action](a || {}) };
  } catch (x) {
    if (!x.user) console.error(action, x && x.stack || x);
    return { ok: false, msg: x.user ? x.message : '系統發生錯誤，這次操作沒有完成，請再試一次', code: x.code || '' };
  }
}

const mine_ = e => {
  const now = now_(), day = workDay_(e['工號'], now), r = rec_(e['工號'], day), m = e['角色'] === '員工' ? calc_(e, now.ym) : null;
  return { no: e['工號'], tel: tel_(e['手機']), left: active_(e) ? '' : e['離職日'], name: e['姓名'], role: e['角色'], must: e['須改密碼'] === '是' && !byLine_(e), line: byLine_(e) ? e['LINE名稱'] || 'LINE' : '', pw: !byLine_(e), ms: now.ms, date: now.date, day: day, type: dayType_(day), in: r ? r['上班'] : '', out: r ? r['下班'] : '', until: r && r['上班'] && !r['下班'] ? now.ms + Math.max(0, WAIT_MIN - outMin_(r['上班'], now.time) + min_(r['上班'])) * 60000 : 0, todo: m ? m.issues.filter(i => i.kind === 'punch').concat(m.gone.map(d => ({ date: d, kind: 'gone', text: '沒有打卡' }))).sort((x, y) => x.date < y.date ? -1 : 1) : [] };
};

function todo_(now) {   // 上月和本月還沒月結的異常
  const prev = new Date(Date.UTC(+now.ym.slice(0, 4), +now.ym.slice(5, 7) - 2, 1)).toISOString().slice(0, 7), todo = [];
  [prev, now.ym].forEach(ym => { if (!closed_(ym).length) staffIn_(ym).forEach(e => calc_(e, ym).issues.forEach(i => { if (i.kind !== 'fix' && i.date <= now.date) todo.push(i); })); });
  return todo;
}
function counts_(todo) {   // 老闆要處理的筆數。漏打卡如果員工已經申請補打卡，只算申請那一筆
  const wait = t => rows_(t).filter(x => x['狀態'] === '待審核').length, k = t => todo.filter(i => i.kind === t);
  return { line: rows_('員工').filter(e => lineAsk_(e)).length, work: wait('工讀申請'), fix: wait('補打卡'), ot: k('ot').length, hol: k('hol').length,
    punch: k('punch').filter(i => !rows_('補打卡').some(f => f['工號'] === i.no && f['日期'] === i.date && f['狀態'] === '待審核')).length };
}

// ---------- 老闆修改某一天 ----------
function editDay_(b, a) {
  const e = emp_(a.no), why = clean_(a.reason, 100), now = now_();
  if (!e || e['角色'] !== '員工' || !okDate_(a.date)) fail_('找不到資料');
  if (a.date > now.date) fail_('不能修改未來的日期');
  if ((a.in && !okTime_(a.in)) || (a.out && !okTime_(a.out))) fail_('時間不正確');
  if (!why) fail_('請填修改原因');
  if (a.date === now.date && ((a.in && a.in > now.time) || (a.out && !night_(a.in, a.out) && a.out > now.time))) fail_('不能填還沒到的時間');
  if (night_(a.in, a.out) && future_(a.date, a.in, a.out, now)) fail_('跨日的下班時間還沒到');
  if (!employed_(e, a.date)) fail_('這天不在職');
  noClosed_(a.date, a.no);
  const r = rec_(a.no, a.date) || newRec_(a.no, a.date), before = recText_(r);
  setTimes_(r, a.in || '', a.out || ''); saveRec_(r);
  log_(b['姓名'], '打卡 ' + a.no + ' ' + a.date, before, recText_(r), why);
  return {};
}
function okOt_(b, a) {
  if (!Array.isArray(a.items) || !a.items.length || a.items.length > 300) fail_('沒有要確認的加班');
  a.items.forEach(i => {
    const r = rec_(i.no, i.date); if (!r) fail_('找不到打卡紀錄'); noClosed_(i.date, i.no);
    const type = dayType_(i.date), ot = calcDay_(r['上班'], r['下班'], type, cfg_()).ot, m = Number(i.min);
    if (type === '國定假日' || type === '例假') fail_('假日出勤請輸入工資金額');
    if (!Number.isInteger(m) || m < 0 || m > ot) fail_('加班時數要在 0 到 ' + ot / 60 + ' 小時之間');
    if (m % UNIT_) fail_('加班時數以 0.5 小時為單位');
    const before = r['加班確認'] === '是' ? '加班 ' + r['核准加班分鐘'] + ' 分' : '加班待確認';
    r['加班確認'] = '是'; r['核准加班分鐘'] = String(m); saveRec_(r);
    if (before !== '加班待確認' || m !== ot) log_(b['姓名'], '打卡 ' + i.no + ' ' + i.date, before, '加班 ' + m + ' 分（打卡 ' + ot + ' 分）', clean_(i.reason, 100) || '老闆確認加班');
  });
  return {};
}
function holPay_(b, a) {
  const e = emp_(a.no), v = Number(a.pay);
  if (!e || !okDate_(a.date)) fail_('找不到資料'); noClosed_(a.date, a.no);
  if (['國定假日', '例假'].indexOf(dayType_(a.date)) < 0) fail_('這天不是國定假日或例假');
  if (a.pay === '' || !Number.isInteger(v) || v < 0 || v > 100000) fail_('請輸入 0 以上的整數金額'); if (a.check) return {};
  const r = rec_(a.no, a.date) || newRec_(a.no, a.date), before = r['假日工資'] === '' ? '' : '假日工資 ' + r['假日工資'] + ' 元';
  r['假日工資'] = String(v); saveRec_(r);
  log_(b['姓名'], '打卡 ' + a.no + ' ' + a.date, before, '假日工資 ' + v + ' 元', '老闆確認假日工資');
  return {};
}

const API_ = {
  // ----- 不用登入 -----
  hello() { return { factory: cfg_().name, version: VERSION }; },
  login(a) {
    const no = tel_(a.no) || clean_(a.no, 20).toUpperCase(), cache = CacheService.getScriptCache(), k = 'fail:' + no;
    return locked_(() => {
      const n = Number(cache.get(k)) || 0;
      if (n >= LOCK_FAILS) fail_('密碼錯誤次數太多，請 10 分鐘後再試');
      const e = find_(no);
      if (!e || !active_(e) || hashPw_(String(a.pw || ''), e['鹽']) !== e['密碼']) {
        cache.put(k, String(n + 1), LOCK_SEC);
        fail_(n + 1 >= LOCK_FAILS ? '密碼錯誤 5 次，請 10 分鐘後再試' : '帳號或密碼不正確');
      }
      if (byLine_(e)) fail_('員工請改用 LINE 登入');
      cache.remove(k);
      return { token: session_(e), me: mine_(e) };
    });
  },
  lineLogin(a) {
    if (!lineOn_()) fail_('還沒開啟 LINE 登入');
    const st = lineState_(a.state), w = lineWho_(a.code, st);   // 連 LINE 要等幾秒，所以放在排隊之外
    if (w.amr.indexOf('lineqr') >= 0) fail_('不能用 QR code 登入 LINE，請用自己手機上的 LINE', 'LINE');   // 擋下「把畫面傳給不在場的人掃」
    // 由這支手機的 LINE 自動登入才長期保留；輸入別人的 LINE 帳密登入，只能用這一次
    return lineEnter_(w, w.amr.indexOf('lineautologin') >= 0 && a.rand === st.rand ? 0 : LINE_ONCE_MS);
  },
  liffLogin(a) {   // 在 LINE 裡打開：由 LINE 發的 ID token 確認身分，不採用手機傳來的名字或代碼
    if (!lineOn_()) fail_('還沒開啟 LINE 登入');
    const w = a.idToken ? linePost_('verify', { id_token: String(a.idToken), client_id: G_.props.LINE_ID }) : null;
    if (!w || !w.sub || String(w.aud) !== String(G_.props.LINE_ID)) fail_('LINE 身分已過期，請關閉後重新打開', 'LINE');
    if (Array.isArray(w.amr) && w.amr.indexOf('lineqr') >= 0) fail_('不能用 QR code 登入 LINE，請用自己手機上的 LINE', 'LINE');
    return lineEnter_({ sub: String(w.sub), name: clean_(w.name, 30) || '(沒有名稱)' }, 12 * 36e5);
  },
  workApply(a) {   // 工讀生自己申請帳號，老闆核准後才能打卡
    return locked_(() => {
      const cache = CacheService.getScriptCache(), k = 'line:' + clean_(a.ticket, 50), raw = cache.get(k), me = a.token ? auth_(a.token, '員工', true) : null, now = now_();
      if (me && active_(me)) fail_('你已經有帳號了');
      if (!lineOn_() || !(raw || (me && me['LINE']))) fail_('等太久了，請關閉後重新打開', 'LINE');
      const w = me ? { sub: me['LINE'], name: me['LINE名稱'] } : JSON.parse(raw), tel = tel_(a.tel), name = clean_(a.name, 20);
      if (!name) fail_('請填姓名'); if (!tel) fail_('手機號碼要是 09 開頭的 10 個數字');
      if (byTel_(tel)) fail_('這個手機號碼已經登記過，請改按「老闆已經登記我」');
      if (rows_('員工').some(x => x['LINE'] === w.sub && active_(x))) fail_('這個 LINE 已經有帳號');
      if (rows_('工讀申請').some(x => x['狀態'] === '待審核' && (x['LINE'] === w.sub || tel_(x['手機']) === tel))) fail_('已經申請過，請等老闆核准');
      put_('工讀申請', { '編號': id_('W'), 'LINE': w.sub, 'LINE名稱': w.name, '姓名': name, '手機': tel, 'LINE ID': clean_(a.lineId, 30), '同意保留': a.agree ? '是' : '', '時間': now.text, '狀態': '待審核' });
      cache.remove(k); return { wait: tel, line: w.name };
    });
  },
  lineApply(a) {   // 第一次使用：員工填工號，等老闆核准
    return locked_(() => {
      const cache = CacheService.getScriptCache(), k = 'line:' + clean_(a.ticket, 50), raw = cache.get(k), e = find_(a.no), now = now_();
      if (!lineOn_() || !raw) fail_('等太久了，請重新用 LINE 登入', 'LINE');
      if (!e || e['角色'] !== '員工' || !active_(e)) fail_('找不到這個手機號碼，請問老闆');
      if (e['登入'] === '密碼') fail_('這個帳號設定為用電腦打卡，請問老闆');
      if (e['LINE']) fail_('這個帳號已經綁定 LINE。換 LINE 帳號請找老闆解除綁定');
      const w = JSON.parse(raw), q = lineAsk_(e);
      if (q && q.sub !== w.sub) fail_('這個帳號已經有人申請，請找老闆確認');
      if (rows_('員工').some(x => active_(x) && x['LINE'] === w.sub || (x !== e && (lineAsk_(x) || {}).sub === w.sub))) fail_('這個 LINE 已經用在其他帳號');
      lineHead_(); e['LINE申請'] = JSON.stringify({ id: id_('Q'), sub: w.sub, name: w.name, time: now.text }); put_('員工', e); cache.remove(k);
      return { wait: tel_(e['手機']) || e['工號'], line: w.name };
    });
  },
  gate(a) {   // 門口螢幕：一次給 10 分鐘份的 QR code，短暫斷線也不會停
    if (!a.key || a.key !== prop_('gateKey')) fail_('門口網址已失效，請老闆在「設定」重新取得', 'GATE');
    try { remind_(); } catch (x) { console.error('remind', x && x.stack || x); G_ = {}; }   // 通知失敗不能影響門口 QR code
    const now = now_(), w = Math.floor(now.ms / 1000 / QR_SEC), list = [];
    for (let i = 0; i < 20; i++) list.push([w + i, qrToken_(w + i)]);
    return { ms: now.ms, sec: QR_SEC, url: cfg_().raw['LIFF網址'] || url_(), list: list, factory: cfg_().name };
  },
  // ----- 登入後 -----
  me(a) { return mine_(auth_(a.token, '', true)); },
  scan(a) {   // 在 LINE 裡掃描：QR code 內容由伺服器判斷是否有效
    auth_(a.token, '員工');
    if (!qrOk_(String(a.k || ''))) fail_('QR code 已過期或不正確，請重新掃描門口螢幕', 'RESCAN');
    return { pass: newPass_() };
  },
  changePw(a) {
    return locked_(() => {
      const e = auth_(a.token); checkPw_(a.pw);
      if (hashPw_(String(a.old || ''), e['鹽']) !== e['密碼']) fail_('原密碼不正確');
      if (a.old === a.pw) fail_('新密碼不能和原密碼相同');
      setPw_(e, a.pw, false); put_('員工', e);
      return { token: session_(e), me: mine_(e) };
    });
  },
  // ----- 員工 -----
  punch(a) {
    const now = now_();   // 以按下的當下為準，排隊的時間不算
    return locked_(() => {
      const e = auth_(a.token, '員工'), no = e['工號'], type = a.type === '下班' ? '下班' : '上班', cache = CacheService.getScriptCache(), dup = 'dup:' + no + type;
      const last = cache.get(dup);
      if (last) return { time: last, type: type, dup: true, me: mine_(e) };   // 1 分鐘內只算一次
      if (a.pc) {
        if (byLine_(e)) fail_('請用手機掃描門口的 QR code 打卡');
        if (!pcOk_(a.pc)) fail_('這台電腦的登記已取消，請老闆重新設定', 'PC');
      } else usePass_(a.pass, no);
      const day = type === '下班' ? workDay_(no, now, true) : now.date; noClosed_(day, no);
      if (e['離職日'] && day > e['離職日']) fail_('最後工作日是 ' + e['離職日'] + '，不能再打卡');
      const r = rec_(no, day) || newRec_(no, day);
      if (type === '上班') {
        if (r['上班']) fail_('今天 ' + r['上班'] + ' 已打過上班卡');
        if (r['下班']) fail_('今天已有下班紀錄，請改用「補打卡」申請上班時間');
        setTimes_(r, now.time, '');
      } else {
        if (r['上班'] && !r['下班'] && outMin_(r['上班'], now.time) - min_(r['上班']) < WAIT_MIN) fail_('剛剛 ' + r['上班'] + ' 已打上班卡。' + WAIT_MIN + ' 分鐘後才能打下班卡。');
        if (r['下班'] && !a.again) return { again: true, day: day, old: r['下班'], time: now.time };
        if (!r['下班'] && r['上班'] && !a.again && outMin_(r['上班'], now.time) - min_(r['上班']) < EARLY_MIN) return { early: true, in: r['上班'], time: now.time };   // 剛上班就按下班，先問一次，避免誤按
        const before = recText_(r), had = !!r['下班'];
        setTimes_(r, r['上班'], now.time);
        if (had) log_(e['姓名'], '打卡 ' + no + ' ' + day, before, recText_(r), '員工重新打下班卡');
      }
      if (a.pc) r['來源'] = '電腦';
      saveRec_(r); cache.put(dup, now.time, 60);
      return { time: now.time, type: type, noIn: !r['上班'], me: mine_(e) };
    });
  },
  myMonth(a) {
    const e = auth_(a.token, '員工', true); if (!okYm_(a.ym)) fail_('月份不正確');
    const m = month_(a.ym), x = m.list.find(p => p.no === e['工號']) || calc_(e, a.ym);
    const open = !m.closed && !x.paid && recOpen_(a.ym), show = m.closed || x.paid || open;
    return { ym: a.ym, closed: m.closed, paid: x.paid || '', open: open, rec: open || recRow_(e['工號'], a.ym) ? recOut_(e['工號'], a.ym, x.amount) : null, wait: x.issues.length, days: x.days, reg: x.reg, wd: x.wd, rest: x.rest, amount: show ? x.amount : null, lines: show ? x.lines : [],
      fixes: rows_('補打卡').filter(f => f['工號'] === e['工號'] && f['日期'].slice(0, 7) === a.ym).map(fixOut_) };
  },
  confirm(a) {   // 員工對帳：確認無誤，或寫下問題
    return locked_(() => {
      const e = auth_(a.token, '員工', true), no = e['工號'], note = clean_(a.note, 200); if (!okYm_(a.ym)) fail_('月份不正確');
      if (closed_(a.ym).length) fail_('這個月已經月結'); if (paid_(no, a.ym)) fail_('這個月的薪水已經結清'); if (!recOpen_(a.ym)) fail_('老闆還沒開放這個月對帳');
      const x = calcMonth_(e, a.ym), q = recRow_(no, a.ym) || { '編號': id_('C'), '月份': a.ym, '工號': no };
      if (a.ok) {
        if (x.issues.length) fail_('還有 ' + x.issues.length + ' 件待處理，處理完才能確認');
        if (Number(a.amount) !== x.amount) fail_('金額剛剛有變動，請重新看一次再確認');
      } else if (!note) fail_('請寫下哪裡有問題');
      Object.assign(q, { '狀態': a.ok ? '已確認' : '有問題', '金額': x.amount, '說明': a.ok ? '' : note, '時間': now_().text, '回覆': '' }); put_('對帳', q);
      return {};
    });
  },
  myPolls(a) {
    const e = auth_(a.token, '員工');
    return rows_('通知').filter(p => inPoll_(p, e) && p['時間'] >= daysAgo_(30)).reverse().map(p => {
      const V = votes_(p['編號']), v = V.find(x => x['工號'] === e['工號']), max = Number(p['名額']) || 0;
      return { id: p['編號'], text: p['內容'], time: p['時間'].slice(0, 16), ask: !!p['要回覆'], end: p['截止'], on: pollOn_(p), my: v ? v['回覆'] : '', full: !!max && V.filter(x => x['回覆'] === '可以').length >= max };
    });
  },
  vote(a) {
    return locked_(() => {
      const e = auth_(a.token, '員工'), p = poll_(a.id), V = votes_(a.id), yes = !!a.yes, max = Number(p['名額']) || 0;
      if (!inPoll_(p, e)) fail_('這則通知沒有發給你'); if (!p['要回覆']) fail_('這則通知不用回覆'); if (!pollOn_(p)) fail_('已經截止，不能再回覆');
      const v = V.find(x => x['工號'] === e['工號']) || { '編號': id_('V'), '通知': a.id, '工號': e['工號'] };
      if (yes && v['回覆'] !== '可以' && max && V.filter(x => x['回覆'] === '可以').length >= max) fail_('名額已滿');
      Object.assign(v, { '姓名': e['姓名'], '回覆': yes ? '可以' : '不能', '時間': now_().text }); put_('通知回覆', v);
      return {};
    });
  },
  askFix(a) {
    return locked_(() => {
      const e = auth_(a.token, '員工', true), now = now_(), both = a.type === '上下班', L = both ? [['上班', a.time], ['下班', a.time2]] : [[a.type === '下班' ? '下班' : '上班', a.time]], why = clean_(a.reason, 100);
      if (!okDate_(a.date) || L.some(x => !okTime_(x[1]))) fail_('請填日期和時間');
      const had = rec_(e['工號'], a.date) || {}, inT = L[0][0] === '上班' ? a.time : had['上班'], outT = both ? a.time2 : L[0][0] === '下班' ? a.time : '';
      if (inT && outT && outT < inT && !night_(inT, outT)) fail_('下班時間不能早於上班時間');
      if (a.date > now.date || (a.date === now.date && L[0][0] === '上班' && a.time > now.time) || future_(a.date, inT, outT, now)) fail_('不能申請未來的時間');
      if (!employed_(e, a.date)) fail_('這天不在職');
      if (!why) fail_('請填原因');
      noClosed_(a.date, e['工號']);
      if (rows_('補打卡').some(f => f['工號'] === e['工號'] && f['日期'] === a.date && L.some(x => x[0] === f['類別']) && f['狀態'] === '待審核')) fail_('這筆已經申請過，等老闆審核中');
      L.forEach(x => put_('補打卡', { '編號': id_('F'), '工號': e['工號'], '日期': a.date, '類別': x[0], '時間': x[1], '原因': why, '狀態': '待審核', '處理時間': '' }));
      return {};
    });
  },
  // ----- 老闆 -----
  today(a) {
    auth_(a.token, '老闆'); const now = now_(), d = okDate_(a.date) ? a.date : now.date, type = dayType_(d);
    const list = rows_('員工').filter(e => e['角色'] === '員工' && e['狀態'] === '在職' && employed_(e, d)).map(e => {
      const r = rec_(e['工號'], d) || {}, a1 = r['上班'], b1 = r['下班'];
      const st = a1 && b1 ? '已下班' : a1 ? (live_(d, now) ? '上班中' : '缺下班') : b1 ? '缺上班' : type !== '平日' ? '休息' : d < now.date ? (e['薪資制'] === '月薪' && worked_(d) ? '未打卡' : '未上班') : '還沒打卡';
      return { no: e['工號'], tel: tel_(e['手機']), name: e['姓名'], kind: kind_(e), in: a1 || '', out: b1 || '', st: st };
    });
    const todo = todo_(now);
    const names = {}; rows_('員工').forEach(e => names[e['工號']] = e['姓名']);
    return { date: d, today: now.date, type: type, list: list, todo: todo, counts: counts_(todo), lines: rows_('員工').filter(e => lineAsk_(e)).map(e => { const q = lineAsk_(e); return { no: e['工號'], tel: tel_(e['手機']), name: e['姓名'], id: q.id, line: q.name, time: q.time }; }),
      works: rows_('工讀申請').filter(w => w['狀態'] === '待審核').map(w => { const o = rows_('員工').filter(e => e['角色'] === '員工' && !active_(e) && (e['LINE'] === w['LINE'] || tel_(e['手機']) === tel_(w['手機']))).pop(); return { id: w['編號'], name: w['姓名'], tel: tel_(w['手機']), line: w['LINE名稱'], time: w['時間'], old: o ? { name: o['姓名'], from: o['到職日'], to: o['離職日'], rate: o['評價'], memo: o['註記'] } : null }; }), fixes: rows_('補打卡').filter(f => f['狀態'] === '待審核').map(f => Object.assign(fixOut_(f), { name: names[f['工號']] || f['工號'] })) };
  },
  counts(a) { auth_(a.token, '老闆'); return counts_(todo_(now_())); },   // 「管理」旁邊的待處理筆數
  doLine(a) {   // 核准或拒絕 LINE 綁定
    return locked_(() => {
      const b = auth_(a.token, '老闆'), e = emp_(a.no), q = e && lineAsk_(e);
      if (!q || q.id !== a.id) fail_('這筆申請已經處理過');
      if (a.ok) {
        if (rows_('員工').some(x => x['LINE'] === q.sub && active_(x))) fail_('這個 LINE 已經綁定其他員工');
        e['LINE'] = q.sub; e['LINE名稱'] = q.name;
      }
      e['LINE申請'] = ''; put_('員工', e); log_(b['姓名'], '員工 ' + e['工號'], '', (a.ok ? '核准' : '不核准') + ' LINE 綁定：' + q.name, '');
      return {};
    });
  },
  unLine(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'), e = emp_(a.no); if (!e || !e['LINE']) fail_('這位員工沒有綁定 LINE');
      const old = e['LINE名稱']; e['LINE'] = ''; e['LINE名稱'] = ''; put_('員工', e); log_(b['姓名'], '員工 ' + e['工號'], 'LINE：' + old, '解除 LINE 綁定', '');
      return {};
    });
  },
  doFix(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'), f = rows_('補打卡').find(x => x['編號'] === a.id);
      if (!f || f['狀態'] !== '待審核') fail_('這筆申請已經處理過');
      if (a.ok) {
        noClosed_(f['日期'], f['工號']);
        const r = rec_(f['工號'], f['日期']) || newRec_(f['工號'], f['日期']), before = recText_(r);
        setTimes_(r, f['類別'] === '上班' ? f['時間'] : r['上班'], f['類別'] === '下班' ? f['時間'] : r['下班']);
        saveRec_(r); log_(b['姓名'], '打卡 ' + f['工號'] + ' ' + f['日期'], before, recText_(r), '核准補打卡：' + f['原因']);
      }
      f['狀態'] = a.ok ? '已核准' : '不核准'; f['處理時間'] = now_().text; put_('補打卡', f);
      return {};
    });
  },
  day(a) {   // 某人某天的紀錄和修改歷史
    auth_(a.token, '老闆'); const e = emp_(a.no); if (!e || !okDate_(a.date)) fail_('找不到資料');
    const r = rec_(a.no, a.date) || {}, type = dayType_(a.date);
    return { no: a.no, name: e['姓名'], date: a.date, type: type, closed: closed_(a.date.slice(0, 7)).length > 0, paid: !!paid_(a.no, a.date.slice(0, 7)), in: r['上班'] || '', out: r['下班'] || '', ot: calcDay_(r['上班'], r['下班'], type, cfg_()).ot, okOt: r['加班確認'] === '是' ? Number(r['核准加班分鐘']) : null, hol: r['假日工資'] || '',
      logs: rows_('修改紀錄').filter(l => l['對象'] === '打卡 ' + a.no + ' ' + a.date).map(l => ({ who: l['修改人'], time: l['時間'], before: l['修改前'], after: l['修改後'], reason: l['原因'] })).reverse() };
  },
  saveDay(a) {   // 修改打卡的畫面只有一個儲存按鈕：時間、假日工資、加班一起存
    return locked_(() => {
      const b = auth_(a.token, '老闆'), t = a.times, hol = a.hol !== undefined, d = { no: a.no, date: a.date }; if (!t && !hol && a.min === undefined) fail_('沒有修改');
      if (hol) holPay_(b, Object.assign({ pay: a.hol, check: true }, d));   // 先檢查金額，才不會只存一半
      if (t) editDay_(b, Object.assign({ in: t.in, out: t.out, reason: t.reason }, d));
      if (hol) holPay_(b, Object.assign({ pay: a.hol }, d));
      if (!t && a.min !== undefined) okOt_(b, { items: [Object.assign({ min: a.min }, d)] });
      const r = rec_(a.no, a.date) || {}, type = dayType_(a.date);
      return { ot: t && type !== '國定假日' && type !== '例假' ? calcDay_(r['上班'], r['下班'], type, cfg_()).ot : 0 };   // 改時間後加班要重新確認
    });
  },
  editDay(a) { return locked_(() => editDay_(auth_(a.token, '老闆'), a)); },
  okOt(a) { return locked_(() => okOt_(auth_(a.token, '老闆'), a)); },
  holPay(a) { return locked_(() => holPay_(auth_(a.token, '老闆'), a)); },
  doWork(a) {   // 核准工讀生：每次來打工都是新的一筆，以前的紀錄不會被蓋掉
    return locked_(() => {
      const b = auth_(a.token, '老闆'), w = rows_('工讀申請').find(x => x['編號'] === a.id); if (!w || w['狀態'] !== '待審核') fail_('這筆申請已經處理過');
      const out = {};
      if (a.ok) {
        const tel = tel_(w['手機']), pay = Number(a.pay);
        if (!Number.isInteger(pay) || pay <= 0 || pay > 10000) fail_('時薪請填整數');
        if (!okDate_(a.hire)) fail_('請填開始日期');
        if (byTel_(tel)) fail_('這個手機號碼已經有人使用'); if (rows_('員工').some(x => x['LINE'] === w['LINE'] && active_(x))) fail_('這個 LINE 已經有帳號');
        if (rows_('員工').some(x => x['LINE'] === w['LINE'] && x['離職日'] >= a.hire)) fail_('開始日期和上次打工的期間重疊');
        const low = minWage_(+a.hire.slice(0, 4))[2]; if (pay < low) fail_('低於 ' + a.hire.slice(0, 4) + ' 年最低時薪 ' + low + ' 元');
        const e = { '工號': newNo_(), '角色': '員工', '姓名': w['姓名'], '薪資制': '時薪', '薪資': String(pay), '到職日': a.hire, '離職日': '', '狀態': '在職', 'LINE': w['LINE'], 'LINE名稱': w['LINE名稱'], '手機': tel, 'LINE ID': w['LINE ID'], '同意保留': w['同意保留'], '身分': '工讀生' }; lineHead_();
        setPw_(e, Utilities.getUuid(), true); put_('員工', e);
      }
      w['狀態'] = a.ok ? '已核准' : '不核准'; put_('工讀申請', w); log_(b['姓名'], '工讀申請 ' + w['姓名'], '', w['狀態'], '');
      return out;
    });
  },
  endWork(a) {   // 一次結束多位工讀生。全部檢查過才寫入，不會只做一半
    return locked_(() => {
      const b = auth_(a.token, '老闆'), nos = Array.isArray(a.nos) ? a.nos : [], last = a.last;
      const L = rows_('員工').filter(e => nos.indexOf(e['工號']) >= 0 && e['角色'] === '員工' && kind_(e) === '工讀生' && active_(e));
      if (!nos.length) fail_('請先勾選工讀生'); if (L.length !== nos.length) fail_('名單有變動，請重新整理再勾選'); if (!okDate_(last)) fail_('請填最後工作日');
      const names = f => L.filter(f).map(e => e['姓名']).join('、'), early = names(e => e['到職日'] > last); if (early) fail_('最後工作日不能早於到職日：' + early);
      const done = names(e => paid_(e['工號'])); if (done) fail_('這些人已經離職結清：' + done);
      const P = rows_('打卡'), after = names(e => P.some(r => r['工號'] === e['工號'] && r['日期'] > last && (r['上班'] || r['下班']))); if (after) fail_('這些人在最後工作日之後還有打卡：' + after);
      // 人多時逐列寫入很慢，會卡住別人打卡，所以離職日整段一次寫入
      const R = L.map(e => e._r), top = Math.min.apply(null, R), g = sheet_('員工').getRange(top, TABLES_['員工'].indexOf('離職日') + 1, Math.max.apply(null, R) - top + 1, 1), V = g.getDisplayValues();
      R.forEach(r => { V[r - top][0] = last; }); g.setNumberFormat('@').setValues(V);
      log_(b['姓名'], '工讀生 ' + L.length + ' 人', '在職', '最後工作日 ' + last, '結束工讀：' + names(() => true));
      return { count: L.length };
    });
  },
  settleList(a) {   // 離職結算：已設定離職的人，還沒付清的薪水
    auth_(a.token, '老闆'); const now = now_(), S = rows_('員工').filter(e => e['角色'] === '員工' && e['離職日']), info = e => ({ no: e['工號'], tel: tel_(e['手機']), name: e['姓名'], kind: kind_(e), leave: e['離職日'] }), done = {};
    paidRows_().forEach(r => { const x = done[r['工號']] = done[r['工號']] || { no: r['工號'], name: r['姓名'], kind: kind_(emp_(r['工號']) || r), leave: r['離職日'], time: r['結清時間'], total: 0, months: [] }; x.total += Number(r['金額']); x.months.push({ ym: r['月份'], amount: Number(r['金額']), lines: JSON.parse(r['明細']).lines, closed: closed_(r['月份']).length > 0 }); });
    return { due: S.map(e => Object.assign(info(e), { ended: ended_(e, now), months: due_(e).map(x => ({ ym: x.ym, amount: x.amount, lines: x.lines, issues: x.issues, warn: x.warn })) })).filter(x => x.months.length)
      .map(x => Object.assign(x, { total: x.months.reduce((s, m) => s + m.amount, 0), bad: x.months.reduce((s, m) => s + m.issues.length, 0) })).sort((x, y) => x.leave < y.leave ? -1 : 1),
      done: Object.keys(done).map(k => done[k]).sort((x, y) => x.time > y.time ? -1 : 1) };
  },
  settle(a) {   // 記為已結清。items: [{no, total}]，total 是老闆看到的金額，有變動就不收
    return locked_(() => {
      const b = auth_(a.token, '老闆'), now = now_(), items = Array.isArray(a.items) ? a.items : []; if (!items.length || items.length > 300) fail_('請先勾選要結清的人');
      const seen = {}, L = items.map(i => {
        const e = emp_(i.no); if (!e || e['角色'] !== '員工' || seen[i.no]) fail_('名單有變動，請重新打開'); seen[i.no] = 1;
        if (!ended_(e, now)) fail_(e['姓名'] + ' 最後一天的班還沒結束，還不能結清');
        const M = due_(e), n = M.reduce((s, x) => s + x.issues.length, 0), sum = M.reduce((s, x) => s + x.amount, 0);
        if (!M.length) fail_(e['姓名'] + ' 已經結清'); if (n) fail_(e['姓名'] + ' 還有 ' + n + ' 件待處理，處理完才能結清');
        if (sum !== Number(i.total)) fail_(e['姓名'] + ' 的金額剛剛有變動，請重新確認'); if (sum < 0) fail_(e['姓名'] + ' 的扣款超過應領金額，請檢查薪資項目');
        return { e: e, M: M, sum: sum };
      });
      const cols = table_('離職結清'), out = []; delete G_['離職結清'];
      L.forEach(x => x.M.forEach(m => { const o = { '編號': id_('S'), '工號': x.e['工號'], '姓名': x.e['姓名'], '薪資制': x.e['薪資制'], '離職日': x.e['離職日'], '月份': m.ym, '金額': m.amount, '明細': JSON.stringify(Object.assign({}, m, { paid: now.text })), '結清時間': now.text, '結清人': b['姓名'] }; out.push(cols.map(c => String(o[c]))); }));
      const s = sheet_('離職結清'), top = s.getLastRow() + 1; if (top + out.length > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), out.length + 50);
      s.getRange(top, 1, out.length, cols.length).setNumberFormat('@').setValues(out);
      const total = L.reduce((n, x) => n + x.sum, 0); log_(b['姓名'], '離職結清 ' + L.length + ' 人', '', '已結清，共 ' + total + ' 元', L.map(x => x.e['姓名'] + ' ' + x.sum).join('、'));
      return { count: L.length, total: total };
    });
  },
  unsettle(a) {   // 按錯時取消
    return locked_(() => {
      const b = auth_(a.token, '老闆'), why = clean_(a.reason, 100), L = paidRows_().filter(r => r['工號'] === a.no); if (!L.length) fail_('這位員工還沒結清'); if (!why) fail_('請填取消原因');
      const c = L.find(r => closed_(r['月份']).length); if (c) fail_(c['月份'] + ' 已經月結，要先取消那個月的月結');
      const text = L.map(r => r['月份'] + ' ' + r['金額'] + ' 元').join('、'), name = L[0]['姓名'];
      L.map(r => r._r).sort((x, y) => y - x).forEach(n => sheet_('離職結清').deleteRow(n)); delete G_['離職結清'];
      log_(b['姓名'], '離職結清 ' + name, text, '取消結清', why); return {};
    });
  },
  rate(a) {   // 離職後的評價，只有老闆看得到
    return locked_(() => {
      const b = auth_(a.token, '老闆'), e = emp_(a.no), v = ['可再找回', '不再找'].indexOf(a.rate) >= 0 ? a.rate : ''; if (!e || e['角色'] !== '員工') fail_('找不到這位員工');
      if (a.agree) e['同意保留'] = '是';
      if (v === '可再找回' && e['同意保留'] !== '是') fail_('要先取得本人同意，才能保留聯絡資料');
      e['評價'] = v; e['註記'] = clean_(a.memo, 200); put_('員工', e); log_(b['姓名'], '員工 ' + e['工號'], '', '評價：' + (v || '未填'), '');
      return {};
    });
  },
  addItem(a) {   // 薪資加項或扣項。to 可以是工號、全部、員工、工讀生
    return locked_(() => {
      const b = auth_(a.token, '老闆'), name = clean_(a.name, 20), num = Number(a.num), unit = a.unit === '月' ? '月' : '元', bulk = GROUPS_.indexOf(a.to) >= 0;
      if (!okYm_(a.ym)) fail_('月份不正確'); if (closed_(a.ym).length) fail_('這個月已經月結，不能再修改'); if (!name) fail_('請填項目名稱');
      if (unit === '月' ? !(num > 0 && num <= 24 && Math.abs(num * 100 - Math.round(num * 100)) < 1e-6) : !(Number.isInteger(num) && num !== 0 && Math.abs(num) <= 10000000)) fail_(unit === '月' ? '月數請填 0.01 到 24' : '金額請填整數');
      let L = staffIn_(a.ym).filter(e => bulk ? inGroup_(a.to, e) : e['工號'] === a.to); if (!L.length) fail_('這個月沒有符合的員工');
      L = L.filter(e => !paid_(e['工號'], a.ym)); if (!L.length) fail_('已經離職結清，不能再修改');
      if (unit === '月') { L = L.filter(e => e['薪資制'] === '月薪'); if (!L.length) fail_('「幾個月本薪」只給月薪員工'); }
      if (/年終/.test(name)) { L = L.filter(e => kind_(e) === '員工'); if (!L.length) fail_('年終只給員工，不給工讀生'); }
      if (bulk) L = L.filter(e => !rows_('薪資項目').some(i => i['月份'] === a.ym && i['工號'] === e['工號'] && i['名稱'] === name));   // 重按一次不會加兩筆
      if (!L.length) fail_('這些員工都已經有「' + name + '」');
      L.forEach(e => put_('薪資項目', { '編號': id_('I'), '月份': a.ym, '工號': e['工號'], '姓名': e['姓名'], '名稱': name, '數字': num, '單位': unit, '時間': now_().text }));
      log_(b['姓名'], '薪資項目 ' + a.ym, '', name + ' ' + num + (unit === '月' ? ' 個月' : ' 元') + '，' + L.length + ' 人', '');
      return { count: L.length };
    });
  },
  delItem(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'), i = rows_('薪資項目').find(x => x['編號'] === a.id); if (!i) fail_('這個項目已經刪除'); noClosed_(i['月份'] + '-01', i['工號']);
      sheet_('薪資項目').deleteRow(i._r); delete G_['薪資項目']; log_(b['姓名'], '薪資項目 ' + i['月份'], i['姓名'] + ' ' + i['名稱'] + ' ' + i['數字'] + i['單位'], '已刪除', '');
      return {};
    });
  },
  openRec(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'); if (!okYm_(a.ym) || a.ym > now_().ym) fail_('月份不正確'); if (closed_(a.ym).length) fail_('這個月已經月結'); if (recOpen_(a.ym)) fail_('已經開放對帳');
      put_('對帳', { '編號': id_('C'), '月份': a.ym, '工號': '*', '狀態': '開放', '時間': now_().text }); log_(b['姓名'], '對帳 ' + a.ym, '', '開放對帳', ''); return {};
    });
  },
  replyRec(a) {
    return locked_(() => {
      auth_(a.token, '老闆'); const q = recRow_(a.no, a.ym), t = clean_(a.reply, 200); if (!q || q['狀態'] !== '有問題') fail_('這筆已經處理過'); if (!t) fail_('請填回覆');
      q['狀態'] = '已回覆'; q['回覆'] = t; put_('對帳', q); return {};
    });
  },
  polls(a) {
    auth_(a.token, '老闆'); const S = rows_('員工').filter(e => e['角色'] === '員工' && active_(e)), u = cfg_().raw['LIFF網址']; prop_('secret');
    return { bot: !!G_.props.LINE_BOT, staff: S.map(e => ({ no: e['工號'], name: e['姓名'], kind: kind_(e) })), list: rows_('通知').slice(-20).reverse().map(p => {
      const V = votes_(p['編號']), g = r => V.filter(v => v['回覆'] === r).map(v => v['姓名']);
      return { id: p['編號'], text: p['內容'], to: GROUPS_.indexOf(p['對象']) >= 0 ? p['對象'] : '指定人員', ask: !!p['要回覆'], time: p['時間'].slice(0, 16), end: p['截止'], max: Number(p['名額']) || 0, sent: Number(p['已發則數']) || 0, on: pollOn_(p), yes: g('可以'), no: g('不能'), none: S.filter(e => inPoll_(p, e) && !V.some(v => v['工號'] === e['工號'])).map(e => e['姓名']), link: u ? u + '?p=' + p['編號'] : '' };
    }) };
  },
  newPoll(a) {
    return locked_(() => {
      auth_(a.token, '老闆'); const text = clean_(a.text, 200), rep = !!a.ask, end = rep ? String(a.end || '').replace('T', ' ').slice(0, 16) : '', max = !rep || a.max === '' || a.max === undefined ? 0 : Number(a.max);
      if (!text) fail_('請填內容'); if (rep && (!okDate_(end.slice(0, 10)) || !okTime_(end.slice(11)))) fail_('請填回覆期限'); if (rep && end <= now_().text.slice(0, 16)) fail_('回覆期限要在現在之後');
      if (!Number.isInteger(max) || max < 0 || max > 999) fail_('名額請填整數，不限就留空');
      const S = rows_('員工').filter(e => e['角色'] === '員工' && active_(e)), bulk = GROUPS_.indexOf(a.to) >= 0, nos = bulk ? [] : S.map(e => e['工號']).filter(n => (Array.isArray(a.nos) ? a.nos : []).indexOf(n) >= 0);
      if (bulk ? !S.some(e => inGroup_(a.to, e)) : !nos.length) fail_('沒有符合的員工');
      const id = id_('Q'); put_('通知', { '編號': id, '內容': text, '對象': bulk ? a.to : nos.join(','), '截止': end, '名額': max || '', '時間': now_().text, '狀態': '開放', '要回覆': rep ? '是' : '' }); return { id: id };
    });
  },
  sendPoll(a) {   // go 不是 true 時只試算，讓老闆先看會用掉幾則
    const b = auth_(a.token, '老闆'), p = poll_(a.id), u = cfg_().raw['LIFF網址']; prop_('secret');
    if (!G_.props.LINE_BOT) fail_('還沒設定 LINE 官方帳號'); if (p['要回覆'] && !u) fail_('請先在「設定」填 LIFF 網址'); if (!pollOn_(p)) fail_('這則通知已經結束');
    const V = votes_(a.id), L = rows_('員工').filter(e => e['角色'] === '員工' && active_(e) && inPoll_(p, e) && !V.some(v => v['工號'] === e['工號'])), to = L.filter(e => e['LINE']), left = botLeft_();
    if (!a.go) return { n: to.length, left: left, miss: L.filter(e => !e['LINE']).map(e => e['姓名']) };
    if (!to.length) fail_('沒有要發送的人'); if (to.length > 500) fail_('一次最多發給 500 人'); if (left !== null && left < to.length) fail_('本月只剩 ' + left + ' 則，不夠發給 ' + to.length + ' 人');
    const cache = CacheService.getScriptCache(), k = 'send:' + a.id;
    locked_(() => { if (cache.get(k)) fail_('剛剛已經發過，請 1 分鐘後再試'); cache.put(k, '1', 60); });   // 防止連按兩次發兩遍
    const link = u + '?p=' + p['編號'], T = (t, x) => Object.assign({ type: 'text', text: t, wrap: true }, x);
    const ok = bot_('message/multicast', { to: to.map(e => e['LINE']), messages: [{ type: 'flex', altText: p['內容'], contents: { type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'md', contents: [T(p['內容'], { size: 'lg', weight: 'bold' })].concat(p['要回覆'] ? T(p['截止'].slice(5) + ' 前回覆', { size: 'sm', color: '#52617A' }) : []) }, footer: !p['要回覆'] ? undefined : { type: 'box', layout: 'vertical', contents: [{ type: 'button', style: 'primary', color: '#0B57D0', action: { type: 'uri', label: '打開回覆', uri: link } }] } } }] });
    if (!ok) { cache.remove(k); fail_('LINE 沒有發送成功，請稍後再試'); }
    return locked_(() => { const q = poll_(a.id); q['已發則數'] = (Number(q['已發則數']) || 0) + to.length; put_('通知', q); log_(b['姓名'], '通知 ' + a.id, '', '已用 LINE 發給 ' + to.length + ' 人', ''); return { n: to.length }; });
  },
  endPoll(a) { return locked_(() => { auth_(a.token, '老闆'); const p = poll_(a.id); p['狀態'] = '結束'; put_('通知', p); return {}; }); },
  month(a) {
    auth_(a.token, '老闆'); if (!okYm_(a.ym)) fail_('月份不正確'); const m = month_(a.ym), open = !m.closed && recOpen_(a.ym);
    return { ym: m.ym, closed: m.closed, open: open, canClose: a.ym < now_().ym, list: m.list.map(x => Object.assign({}, x, { rec: open || recRow_(x.no, a.ym) ? recOut_(x.no, a.ym, x.amount) : null })) };
  },
  close(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'); if (!okYm_(a.ym)) fail_('月份不正確');
      if (a.ym >= now_().ym) fail_('這個月還沒結束，下個月 1 日起才能月結');
      const m = month_(a.ym); if (m.closed) fail_('這個月已經月結');
      if (!m.list.length) fail_('這個月沒有員工資料');
      const bad = m.list.reduce((s, x) => s.concat(x.issues), []);
      if (bad.length) fail_('還有 ' + bad.length + ' 件異常沒處理，不能月結。第一件：' + bad[0].name + ' ' + bad[0].date + ' ' + bad[0].text);
      const t = now_().text, h = v => (v / 60).toFixed(2);
      m.list.forEach(x => put_('月結', { '月份': a.ym, '工號': x.no, '姓名': x.name, '正常工時': h(x.reg), '平日加班': h(x.wd), '休息日加班': h(x.rest), '每小時工資': x.hour.toFixed(2), '應發金額': x.amount, '月結時間': t, '明細': JSON.stringify(x) }));
      log_(b['姓名'], '月結 ' + a.ym, '', '已月結，共 ' + m.list.length + ' 人', '');
      return {};
    });
  },
  reopen(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'), why = clean_(a.reason, 100), L = closed_(a.ym);
      if (!L.length) fail_('這個月還沒月結'); if (!why) fail_('請填取消原因');
      const before = L.map(r => r['姓名'] + ' ' + r['應發金額']).join('，');
      L.map(r => r._r).sort((x, y) => y - x).forEach(n => sheet_('月結').deleteRow(n)); delete G_['月結'];
      log_(b['姓名'], '月結 ' + a.ym, before, '取消月結', why);
      return {};
    });
  },
  staff(a) { auth_(a.token, '老闆'); return rows_('員工').filter(e => e['角色'] === '員工').map(e => ({ no: e['工號'], tel: tel_(e['手機']), lineId: e['LINE ID'], agree: e['同意保留'] === '是', rate: e['評價'], memo: e['註記'], way: e['登入'], name: e['姓名'], kind: kind_(e), type: e['薪資制'], pay: Number(e['薪資']), hire: e['到職日'], leave: e['離職日'], on: active_(e), due: e['離職日'] ? dueYms_(e).length : 0, paid: !!paid_(e['工號']), line: e['LINE'] ? e['LINE名稱'] || 'LINE' : '' })); },
  saveStaff(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'), tel = tel_(a.tel), isNew = !!a.isNew, byPw = a.way === '密碼', no = isNew && tel ? newNo_() : clean_(a.no, 10).toUpperCase(), name = clean_(a.name, 20), pay = Number(a.pay), type = a.type;
      let e = emp_(no); if (a.tel && !tel) fail_('手機號碼要是 09 開頭的 10 個數字'); const same = byTel_(tel); if (same && same !== e) fail_('這個手機號碼已經有人使用');
      if (!/^[A-Z0-9]{1,10}$/.test(no)) fail_(byPw ? '請填手機號碼，或自訂帳號（英文和數字，最多 10 個字）' : '請填手機號碼'); if (isNew && isTest_(no)) fail_('DEMO 開頭是測試員工用的，請換一個帳號');
      if (isNew && e) fail_('工號 ' + no + ' 已經有人使用'); if (!isNew && (!e || e['角色'] !== '員工')) fail_('找不到這位員工');
      if (!name) fail_('請填姓名'); if (type !== '月薪' && type !== '時薪') fail_('請選擇月薪或時薪'); if (!Number.isInteger(pay) || pay <= 0 || pay > 1000000) fail_('薪資請填整數');
      if (!okDate_(a.hire)) fail_('請填到職日'); if (a.leave && (!okDate_(a.leave) || a.leave < a.hire)) fail_('離職日不正確');
      if (e && paid_(no) && (type !== e['薪資制'] || pay !== Number(e['薪資']) || a.hire !== e['到職日'] || (a.leave || '') !== e['離職日'])) fail_('這位員工已經離職結清。要改薪資或日期，請先到「離職結算」取消結清');
      const old = e ? e['薪資制'] + ' ' + e['薪資'] + ' 元，' + e['狀態'] : '';
      const toPw = !isNew && byPw && e['登入'] !== '密碼' && lineOn_(); if (toPw) checkPw_(a.pw);
      if (isNew) { const pw = lineOn_() && !byPw ? Utilities.getUuid() : a.pw; checkPw_(pw); e = { '工號': no, '角色': '員工' }; setPw_(e, pw, true); }
      Object.assign(e, { '姓名': name, '薪資制': type, '薪資': String(pay), '到職日': a.hire, '離職日': a.leave || '', '狀態': a.leave && a.leave < now_().date ? '停用' : '在職' }); if (tel) e['手機'] = tel;
      lineHead_(); e['身分'] = a.kind === '工讀生' || a.kind === '員工' ? a.kind : isNew ? '員工' : kind_(e);
      if (a.way !== undefined) e['登入'] = byPw ? '密碼' : '';
      if (toPw) { setPw_(e, a.pw, true); ['LINE', 'LINE名稱', 'LINE申請'].forEach(k => { e[k] = ''; }); log_(b['姓名'], '員工 ' + no, 'LINE 打卡', '改用電腦帳號密碼打卡', ''); }
      put_('員工', e); const txt = type + ' ' + pay + ' 元，' + e['狀態'];
      if (old !== txt) log_(b['姓名'], '員工 ' + no, old, txt, isNew ? '新增員工' : '修改員工');
      const w = minWage_(+now_().ym.slice(0, 4)), low = type === '時薪' ? w[2] : w[1];
      return { warn: pay < low ? '已儲存，但低於今年最低工資 ' + low + ' 元' : '' };
    });
  },
  resetPw(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'), e = emp_(a.no); if (!e || e['角色'] !== '員工') fail_('找不到這位員工'); checkPw_(a.pw);
      setPw_(e, a.pw, true); put_('員工', e); CacheService.getScriptCache().remove('fail:' + e['工號']); log_(b['姓名'], '員工 ' + e['工號'], '', '重設密碼', '');
      return {};
    });
  },
  settings(a) { auth_(a.token, '老闆'); const u = url_(); return { cfg: cfg_().raw, url: u, gateUrl: u ? u + '?g=' + prop_('gateKey') : '', version: VERSION, line: lineOn_() }; },
  saveSettings(a) {
    return locked_(() => {
      const b = auth_(a.token, '老闆'), s = a.cfg || {}, o = {}, old = cfg_().raw;
      o['工廠名稱'] = clean_(s['工廠名稱'], 30) || fail_('請填工廠名稱');
      ['進位分鐘', '補卡通知時間', '晚休開始', '晚休結束'].forEach(k => { if (s[k] === undefined) s[k] = old[k]; });   // 舊畫面沒有這幾格
      ['休息開始', '休息結束'].forEach(k => { if (!okTime_(s[k])) fail_(k + '不正確'); o[k] = s[k]; });
      if (o['休息開始'] > o['休息結束']) fail_('休息結束不能早於休息開始');
      ['晚休開始', '晚休結束'].forEach(k => { if (s[k] && !okTime_(s[k])) fail_(k + '不正確'); o[k] = s[k] || ''; });
      if (!o['晚休開始'] !== !o['晚休結束']) fail_('晚餐休息要填開始和結束，或兩格都留空'); if (o['晚休開始'] && (o['晚休開始'] >= o['晚休結束'] || o['晚休開始'] < o['休息結束'])) fail_('晚餐休息要在中午休息之後，結束要比開始晚');
      if (!/^([0-9]|[12][0-9])$/.test(String(s['進位分鐘']).trim())) fail_('多計 0.5 小時的分鐘數，請填 0 到 29'); o['進位分鐘'] = String(s['進位分鐘']).trim();
      if (s['補卡通知時間'] && !okTime_(s['補卡通知時間'])) fail_('通知時間不正確'); if (s['補卡通知時間'] && s['補卡通知時間'] < CUT) fail_('通知時間請填 06:00 以後'); o['補卡通知時間'] = s['補卡通知時間'] || '';
      ['例假星期', '休息日星期'].forEach(k => { if (!/^[0-6]$/.test(s[k])) fail_(k + '不正確'); o[k] = String(s[k]); });
      if (o['例假星期'] === o['休息日星期']) fail_('例假和休息日不能是同一天');
      ['加班倍率1', '加班倍率2', '加班倍率3'].forEach(k => { const v = String(s[k]).replace(/\s/g, ''); if (!/^\d{1,3}(\/[1-9]\d{0,2})?$/.test(v)) fail_('加班倍率請用整數或分數，例如 4/3'); o[k] = v; });
      const hol = String(s['國定假日'] || '').split(/[\s,，、]+/).filter(Boolean), bad = hol.find(h => !okDate_(h)); if (bad) fail_('國定假日格式不正確：' + clean_(bad, 20));
      o['國定假日'] = hol.filter((h, i) => hol.indexOf(h) === i).sort().join(',');
      const mw = String(s['最低工資'] || '').split(/[\s,，]+/).filter(Boolean); if (!mw.length || mw.some(x => !/^20\d\d:\d{4,6}:\d{2,4}$/.test(x))) fail_('最低工資格式：年:月薪:時薪，例如 2027:30900:205');
      o['最低工資'] = mw.join(',');
      const u = String(s['網址'] || '').trim(); if (u && !/^https:\/\/script\.google\.com\/\S+\/exec$/.test(u)) fail_('網址要以 https://script.google.com/ 開頭、/exec 結尾'); o['網址'] = u;
      const lf = String(s['LIFF網址'] || '').trim(); if (lf && !/^https:\/\/(liff|miniapp)\.line\.me\/[\w-]+$/.test(lf)) fail_('LIFF 網址要像 https://liff.line.me/1234567890-AbCdEfGh'); o['LIFF網址'] = lf;
      Object.keys(o).forEach(k => { if (o[k] !== old[k]) { setCfg_(k, o[k]); log_(b['姓名'], '設定 ' + k, old[k], o[k], ''); } });
      return {};
    });
  },
  setPc(a) {   // 把目前這台電腦登記為打卡電腦
    return locked_(() => {
      const b = auth_(a.token, '老闆'), P = PropertiesService.getScriptProperties(); prop_('secret');
      if (!G_.props.PC_KEY) { G_.props.PC_KEY = Utilities.getUuid().replace(/-/g, ''); P.setProperty('PC_KEY', G_.props.PC_KEY); }
      const id = Utilities.getUuid().slice(0, 8); log_(b['姓名'], '設定 打卡電腦', '', '已登記 ' + id, '');
      return { pc: id + '.' + hmac_('pc|' + id + '|' + G_.props.PC_KEY) };
    });
  },
  resetPc(a) { return locked_(() => { const b = auth_(a.token, '老闆'); PropertiesService.getScriptProperties().deleteProperty('PC_KEY'); G_.props = null; log_(b['姓名'], '設定 打卡電腦', '', '已取消全部登記', ''); return {}; }); },
  resetGate(a) { return locked_(() => { const b = auth_(a.token, '老闆'); PropertiesService.getScriptProperties().setProperty('gateKey', Utilities.getUuid().replace(/-/g, '')); G_.props = null; log_(b['姓名'], '設定 門口網址', '', '已更換', ''); return {}; }); }
};
const fixOut_ = f => ({ id: f['編號'], no: f['工號'], date: f['日期'], type: f['類別'], time: f['時間'], reason: f['原因'], st: f['狀態'] });

// ---------- 試算表選單（只有開得了試算表的老闆能用） ----------
function onOpen() { SpreadsheetApp.getUi().createMenu('打卡系統').addItem('安裝', 'setup').addItem('重設老闆密碼', 'resetBoss').addItem('設定 LINE 登入', 'setupLine').addItem('設定 LINE 官方帳號', 'setupBot').addItem('填入測試資料', 'fillTest').addItem('清除測試資料', 'clearTest').addToUi(); }
/** 安裝：建立資料表和老闆帳號。重複執行不會清掉資料。 */
function setup() {
  const ui = SpreadsheetApp.getUi();   // 從網頁呼叫會在這行失敗，所以外人無法執行
  const pw = install_();
  ui.alert(pw ? '安裝完成。\n\n老闆帳號：BOSS\n初始密碼：' + pw + '\n\n請先抄下來，第一次登入會要求更改。\n接著請部署網頁應用程式。' : '已安裝過，資料沒有變動。忘記密碼請用「重設老闆密碼」。');
}
function resetBoss() {
  const ui = SpreadsheetApp.getUi(); G_ = {};
  const e = emp_('BOSS'); if (!e) return ui.alert('請先執行「安裝」。');
  const pw = randPw_(); setPw_(e, pw, true); put_('員工', e); CacheService.getScriptCache().remove('fail:BOSS');
  ui.alert('老闆工號：BOSS\n新密碼：' + pw + '\n\n登入後會要求更改。');
}
/** 填 Channel ID 和 secret。存在指令碼屬性裡，不會寫進試算表，也不會傳到網頁。 */
function setupLine() {
  const ui = SpreadsheetApp.getUi(), P = PropertiesService.getScriptProperties(); G_ = {}; prop_('secret');
  const ask = t => { const r = ui.prompt('設定 LINE 登入', t, ui.ButtonSet.OK_CANCEL); return r.getSelectedButton() === ui.Button.OK ? r.getResponseText().trim() : null; };
  const id = ask('Channel ID（一串數字）。\n留空按確定，可關閉 LINE 登入，恢復用工號和密碼。'); if (id === null) return;
  if (!id) { P.deleteProperty('LINE_ID'); P.deleteProperty('LINE_SECRET'); return ui.alert('已關閉 LINE 登入，員工改用工號和密碼。'); }
  if (!/^\d{6,15}$/.test(id)) return ui.alert('Channel ID 應該是一串數字，沒有儲存。');
  const secret = ask('Channel secret（32 個英文和數字）。\n這等於密碼，請不要傳給別人。'); if (secret === null) return;
  if (!/^[0-9a-f]{32}$/i.test(secret)) return ui.alert('Channel secret 格式不對，沒有儲存。');
  P.setProperty('LINE_ID', id); P.setProperty('LINE_SECRET', secret); lineHead_();
  ui.alert('LINE 登入設定好了。\n員工下次打開網頁，要用 LINE 登入並等您核准。\n老闆仍用 BOSS 和密碼登入。');
}
function setupBot() {
  const ui = SpreadsheetApp.getUi(), P = PropertiesService.getScriptProperties(); G_ = {}; prop_('secret');
  const r = ui.prompt('設定 LINE 官方帳號', 'Channel access token（長期）。\n這等於密碼，請不要傳給別人。\n留空按確定，可停用自動發送。', ui.ButtonSet.OK_CANCEL); if (r.getSelectedButton() !== ui.Button.OK) return;
  const t = r.getResponseText().trim(); if (!t) { P.deleteProperty('LINE_BOT'); return ui.alert('已停用自動發送。'); }
  G_.props.LINE_BOT = t; const i = bot_('info'); if (!i) return ui.alert('LINE 不接受這個 token，沒有儲存。');
  P.setProperty('LINE_BOT', t); ui.alert('設定好了：' + i.displayName + '\n\n員工要先加這個官方帳號為好友，才收得到訊息。');
}
const newNo_ = () => 'E' + Utilities.getUuid().replace(/-/g, '').slice(0, 9).toUpperCase();   // 內部編號，不顯示；換手機號碼時紀錄才不會斷
const randPw_ = () => String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 90000000 + 10000000);
function table_(name) {   // 沒有這張表就建立，回傳欄位
  const ss = SpreadsheetApp.getActiveSpreadsheet(), cols = TABLES_[name]; if (ss.getSheetByName(name)) return cols;
  const s = ss.insertSheet(name); s.getRange(1, 1, s.getMaxRows(), cols.length).setNumberFormat('@');
  s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#E6F0FF'); s.setFrozenRows(1); return cols;
}
function install_() {
  G_ = {}; const ss = SpreadsheetApp.getActiveSpreadsheet(), P = PropertiesService.getScriptProperties();
  Object.keys(TABLES_).forEach(name => {
    const had = ss.getSheetByName(name), cols = table_(name);
    if (had) had.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#E6F0FF');   // 升級：補上新欄位的標題
  });
  if (!P.getProperty('secret')) P.setProperty('secret', Utilities.getUuid() + Utilities.getUuid());
  if (!P.getProperty('gateKey')) P.setProperty('gateKey', Utilities.getUuid().replace(/-/g, ''));
  Object.keys(DEFAULTS_).forEach(k => { if (!rows_('設定').some(r => r['項目'] === k)) put_('設定', { '項目': k, '內容': DEFAULTS_[k] }); });
  if (emp_('BOSS')) return '';
  const pw = randPw_(), e = { '工號': 'BOSS', '姓名': '老闆', '角色': '老闆', '到職日': now_().date, '狀態': '在職' };
  setPw_(e, pw, true); put_('員工', e);
  return pw;
}

// ---------- 測試資料（試算表選單） ----------
const TEST_ = [   // 工號、姓名、薪資制、薪資、第幾天到職、第幾天離職
  ['DEMO01', '測試陳志明', '時薪', 210, 0, 0], ['DEMO02', '測試林美惠', '月薪', 36000, 0, 0], ['DEMO03', '測試黃文雄', '月薪', 42000, 14, 0],
  ['DEMO04', '測試王秀蘭', '時薪', 215, 0, 0], ['DEMO05', '測試張家豪', '時薪', 230, 0, 45]
];
const isTest_ = no => /^DEMO\d\d$/.test(no);
const shift_ = (d, n) => new Date(Date.parse(d + 'T00:00:00Z') + n * 864e5).toISOString().slice(0, 10);
function rewrite_(name, L) {   // 整張重寫，幾百列一次寫完
  const cols = TABLES_[name], s = sheet_(name), old = s.getLastRow() - 1, n = Math.max(old, L.length); if (n < 1) return;
  if (n + 1 > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), n + 1 - s.getMaxRows());
  const v = []; for (let i = 0; i < n; i++) v.push(cols.map(c => !L[i] || L[i][c] === undefined || L[i][c] === null ? '' : String(L[i][c])));
  s.getRange(2, 1, n, cols.length).setNumberFormat('@').setValues(v); delete G_[name]; delete G_.worked;
}
function testStart_(today) { return new Date(Date.UTC(+today.slice(0, 4), +today.slice(5, 7) - 3, 1)).toISOString().slice(0, 10); }
function fillTest() {
  const ui = SpreadsheetApp.getUi();   // 從網頁呼叫會在這行失敗
  if (ui.alert('填入測試資料', '會做這些事：\n1. 先把「打卡」和「補打卡」備份成新分頁\n2. 刪除目前所有上下班紀錄和補打卡申請\n3. 新增 5 位「測試」員工，填入近 3 個月的紀錄\n4. 現有員工也填入紀錄，到職日暫時改成 3 個月前\n\n要開始嗎？', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  try { const r = fillTest_(); ui.alert('完成，共 ' + r.n + ' 筆上下班紀錄。\n備份分頁：' + r.backup + '\n\n正式使用前，請按「清除測試資料」。'); } catch (x) { if (!x.user) throw x; ui.alert('沒有變動：' + x.message); }
}
function clearTest() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('清除測試資料', '會刪除 5 位「測試」員工，和填入的測試紀錄。\n現有員工的到職日會改回來，自己打的卡會保留。\n\n要開始嗎？', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  try { const n = clearTest_(); ui.alert('已清除 ' + n + ' 筆測試紀錄。'); } catch (x) { if (!x.user) throw x; ui.alert('沒有變動：' + x.message); }
}
function noClosedSince_(from) { const c = rows_('月結').find(r => r['月份'] >= from.slice(0, 7)); if (c) fail_(c['月份'] + ' 已經月結，請先到「薪資」取消月結'); const p = paidRows_().find(r => r['月份'] >= from.slice(0, 7) && !isTest_(r['工號'])); if (p) fail_(p['姓名'] + ' 已經離職結清，請先到「離職結算」取消結清'); }
function fillTest_() {
  return locked_(() => {
    const now = now_(), P = PropertiesService.getScriptProperties(), from = testStart_(now.date), end = shift_(now.date, -1), stamp = now.text.slice(0, 16).replace(/[-:]/g, '').replace(' ', '-');
    prop_('secret'); noClosedSince_(from);
    const ss = SpreadsheetApp.getActiveSpreadsheet(), names = ['打卡', '補打卡'].map(t => { const b = '備份_' + t + '_' + stamp; if (ss.getSheetByName(b)) fail_('剛剛已經備份過，請 1 分鐘後再試'); sheet_(t).copyTo(ss).setName(b); return b; });
    // 員工：測試員工重建；現有員工的到職日往前移，原本的日期另外記下來
    const hires = JSON.parse(P.getProperty('TEST_HIRE') || '{}'), staff = rows_('員工').filter(e => !isTest_(e['工號'])), real = staff.filter(e => e['角色'] === '員工' && active_(e));
    real.forEach(e => { if (e['到職日'] > from) { if (!hires[e['工號']]) hires[e['工號']] = [e['到職日'], from]; else hires[e['工號']][1] = from; e['到職日'] = from; } });
    P.setProperty('TEST_HIRE', JSON.stringify(hires));
    const demo = TEST_.map(t => ({ '工號': t[0], '姓名': t[1], '角色': '員工', '薪資制': t[2], '薪資': String(t[3]), '到職日': shift_(from, t[4]), '離職日': t[5] ? shift_(from, t[5]) : '', '狀態': '在職', '身分': t[2] === '時薪' ? '工讀生' : '員工', '密碼': '-', '鹽': '-' }));
    rewrite_('員工', staff.concat(demo));
    const all = real.concat(demo), out = [], fix = [], months = [], forgot = {}; let k = 0;
    for (let d = from; d <= end; d = shift_(d, 1)) {
      const type = dayType_(d), ym = d.slice(0, 7), cur = ym === now.ym; if (months.indexOf(ym) < 0) months.push(ym);
      const mode = months.length - 1;   // 0 旺季、1 一般、2 淡季
      if (type === '例假' || (type === '國定假日' && !cur)) continue; k++;
      if (mode === 2 && type === '平日' && k % 9 === 4) continue;   // 淡季有幾天整廠停工
      all.forEach((e, i) => {
        if (!employed_(e, d)) return; const h = (k * 7 + i * 13) % 20, w = e['薪資制'] === '月薪';
        if (type === '休息日' && (mode !== 0 || (k + i) % 3)) return; if (type === '國定假日' && i !== all.length - 4) return;
        if (!w && mode === 2 && h % 4 === 1) return;   // 淡季工讀生不是每天來
        if (w && cur && type === '平日' && !forgot[i] && k % 9 === 5 + i % 3) { forgot[i] = 1; return; }   // 月薪每人有一天整天忘記打卡
        const s = [450, 480, 540][mode] + h % 12 - 8, t = type === '平日' ? [h === 19 || h === 8 ? 1450 + h * 2 : 1140 + h * 4, 1020 + (h % 5 ? h % 12 : 90), 930 + h * 3][mode] : 900 + h, r = newRec_(e['工號'], d);
        r['編號'] = id_('D'); r['上班'] = pad_(Math.floor(s / 60)) + ':' + pad_(s % 60); r['下班'] = pad_(Math.floor(t / 60) % 24) + ':' + pad_(t % 60);
        if (cur && h === 3) { r['下班'] = ''; if (!fix.length) fix.push({ '編號': id_('D'), '工號': e['工號'], '日期': d, '類別': '下班', '時間': '17:00', '原因': '忘記打卡', '狀態': '待審核', '處理時間': '' }); }
        const ot = calcDay_(r['上班'], r['下班'], type, cfg_()).ot; if (ot && !cur && type !== '國定假日') { r['加班確認'] = '是'; r['核准加班分鐘'] = String(ot); }
        out.push(fillRec_(r));
      });
    }
    rewrite_('打卡', out); rewrite_('補打卡', fix); if (paidRows_().length) rewrite_('離職結清', paidRows_().filter(r => !isTest_(r['工號'])));
    log_('老闆', '測試資料', '', '已填入 ' + out.length + ' 筆，備份：' + names.join('、'), '');
    return { n: out.length, backup: names.join('、') };
  });
}
function clearTest_() {
  return locked_(() => {
    const P = PropertiesService.getScriptProperties(), hires = JSON.parse(P.getProperty('TEST_HIRE') || '{}'), mine = r => /^D/.test(r['編號']) || isTest_(r['工號']), recs = rows_('打卡'), n = recs.filter(mine).length;
    const first = recs.filter(mine).map(r => r['日期']).sort()[0]; if (first) noClosedSince_(first);
    rewrite_('打卡', recs.filter(r => !mine(r))); rewrite_('補打卡', rows_('補打卡').filter(r => !mine(r)));
    ['薪資項目', '對帳', '離職結清'].forEach(t => { const L = t === '離職結清' ? paidRows_() : rows_(t); if (L.some(r => isTest_(r['工號']))) rewrite_(t, L.filter(r => !isTest_(r['工號']))); });
    const staff = rows_('員工').filter(e => !isTest_(e['工號']));
    staff.forEach(e => { const h = hires[e['工號']]; if (h && e['到職日'] === h[1]) e['到職日'] = h[0]; });   // 中途自己改過到職日的就不動
    rewrite_('員工', staff); P.deleteProperty('TEST_HIRE'); log_('老闆', '測試資料', '', '已清除 ' + n + ' 筆', '');
    return n;
  });
}
