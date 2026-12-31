/**
 * 伊手 鳥獣出没マップ 読み書きAPI(Google Apps Script)
 * 記録用のスプレッドシートで「拡張機能 → Apps Script」を開き、中身を消してこのファイルを貼り付ける。
 *
 * スクリプト プロパティ(任意):
 *   SHEET         … 記録するシート名のもと(省略時は「出没記録」)。
 *                   記録は見た日時の年ごとに「出没記録_2026」のようなシートに分けて書く(なければ作る)。
 *                   FIRST_YEAR より前の記録は FIRST_YEAR のシートに入れる。
 *                   読み込みは「出没記録」と「出没記録_YYYY」をすべて合わせて返す。
 *   ※ これまでの「出没記録」シートの行は、エディタで splitByYear を1回実行すると年ごとのシートへ移る。
 *   PHOTO_FOLDER  … 写真を保存するGoogleドライブのフォルダID(省略時は初回に「伊手鳥獣マップ写真」を作って記録する)
 *   ADMIN_KEY     … 管理者のパスワード(12文字以上)。地図を「?mode=admin」で開いて入れると、どの記録も編集・削除できる。
 *                   設定しなければ管理者の操作はできない。パスワードはこのプロパティにだけ置き、GitHub には書かない。
 *
 * 認証はまだ付けていない。URLを知っている人は誰でも読み書きできる。
 * 削除は、投稿した端末だけが持つ削除キーで行う(管理者はシートの「状態」列に「削除」と書けば非表示にできる)。
 */
const SHEET_DEFAULT = '出没記録';
// 年ごとのシートはこの年から。これより前の記録(過去の調査データ)はこの年のシートにまとめる
const FIRST_YEAR = 2026;
const HEADERS = ['id', '見た日時', '動物', '動物名(その他)', '内容', '頭数', '集落', '地目', 'fid',
  'lat', 'lng', 'メモ', '写真ID', '投稿者', '登録日時', '状態', '削除キー', '更新日時'];
const PUBLIC = HEADERS.filter(h => h !== '削除キー');
const SPECIES = ['クマ', 'シカ', 'イノシシ', 'サル', 'その他'];
const KINDS = ['目撃', '痕跡(足跡・フン)', '農作物の被害', '人身・物損'];
// 伊手地区のまわり(少し広め)。これより外の座標は受け付けない
const BBOX = { w: 141.24, s: 39.11, e: 141.41, n: 39.23 };
const MAX_PHOTO_BYTES = 1500000;

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function base_() {
  return PropertiesService.getScriptProperties().getProperty('SHEET') || SHEET_DEFAULT;
}

/** 名前を指定してシートを用意する(なければ見出しつきで作る)。name 省略時は元のシート */
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  name = name || base_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return headOf_(sh);
}

function headOf_(sh) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const head = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(String);
  if (head.every(h => !h)) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    return { sh, head: HEADERS.slice() };
  }
  const missing = HEADERS.filter(h => head.indexOf(h) < 0);
  if (missing.length) {
    sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]);
    missing.forEach(h => head.push(h));
  }
  return { sh, head };
}

/** 見た日時の年(「2025-06-01 10:00」→「2025」)。読めなければ今年 */
function yearOf_(at) {
  const m = /^(\d{4})/.exec(String(at || ''));
  const y = m ? +m[1] : new Date().getFullYear();
  return String(Math.max(y, FIRST_YEAR));
}

/** 記録の入っているシート:「出没記録」と「出没記録_YYYY」 */
function recordSheets_() {
  const base = base_(), re = new RegExp('^' + base.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(_\\d{4})?$');
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()
    .filter(sh => re.test(sh.getName()))
    .map(sh => {
      const { head } = headOf_(sh);
      const ym = /_(\d{4})$/.exec(sh.getName());
      const n = sh.getLastRow() - 1;
      const vals = n > 0 ? sh.getRange(2, 1, n, head.length).getDisplayValues() : [];
      return { sh, head, vals, year: ym ? ym[1] : '' };
    });
}

/** GET …/exec  → 削除されていない記録の一覧 */
function doGet(e) {
  try {
    const rows = [], years = new Set();
    for (const { head, vals, year } of recordSheets_()) {
      if (year) years.add(year);
      const iState = head.indexOf('状態'), iId = head.indexOf('id'), iAt = head.indexOf('見た日時');
      vals.filter(v => v[iId] && v[iState] !== '削除').forEach(v => {
        const o = Object.fromEntries(PUBLIC.map(h => [h, head.indexOf(h) < 0 ? '' : v[head.indexOf(h)]]));
        o['年'] = year || yearOf_(v[iAt]);   // どの年のシート(レイヤー)に入っているか
        years.add(o['年']);
        rows.push(o);
      });
    }
    return out_({ ok: true, rows, years: Array.from(years).sort() });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

/** POST …/exec  本文はJSON {action:'add', record, photo} または {action:'delete', id, key} */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action === 'add') return out_(add_(body, lock));
    if (body.action === 'delete') return out_(del_(body, lock));
    if (body.action === 'admin_check') return out_({ ok: isAdmin_(body.admin) });
    if (body.action === 'admin_update') return out_(adminUpdate_(body, lock));
    if (body.action === 'admin_delete') return out_(adminDelete_(body, lock));
    return out_({ ok: false, error: '不明な操作です' });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/** 投稿・編集で受け取った内容を確かめて、シートに書く形にする。おかしければ {error} */
function fields_(r) {
  r = r || {};
  const lat = Number(r.lat), lng = Number(r.lng);
  if (!(lat > BBOX.s && lat < BBOX.n && lng > BBOX.w && lng < BBOX.e)) return { error: '伊手地区の外の場所は登録できません' };
  if (SPECIES.indexOf(r['動物']) < 0) return { error: '動物の種類が正しくありません' };
  if (KINDS.indexOf(r['内容']) < 0) return { error: '内容の区分が正しくありません' };
  if (!r['見た日時']) return { error: '見た日時が必要です' };
  const clip = (s, n) => String(s == null ? '' : s).slice(0, n);
  return {
    '見た日時': clip(r['見た日時'], 16),
    '動物': r['動物'],
    '動物名(その他)': r['動物'] === 'その他' ? clip(r['動物名(その他)'], 30) : '',
    '内容': r['内容'],
    '頭数': String(Math.max(0, Math.min(99, parseInt(r['頭数'], 10) || 0))),
    '集落': clip(r['集落'], 20),
    '地目': clip(r['地目'], 4),
    'fid': r.fid ? String(parseInt(r.fid, 10)) : '',
    'lat': lat.toFixed(6),
    'lng': lng.toFixed(6),
    'メモ': clip(r['メモ'], 400),
    '投稿者': clip(r['投稿者'], 20),
  };
}

function add_(body, lock) {
  const f = fields_(body.record);
  if (f.error) return { ok: false, error: f.error };
  const key = String(body.key || '');
  if (key.length < 16) return { ok: false, error: '削除キーがありません' };

  const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  const id = Utilities.formatDate(new Date(), tz, 'yyyyMMddHHmmss') + '-' + Utilities.getUuid().slice(0, 6);
  let photoId = '';
  if (body.photo) photoId = savePhoto_(body.photo, id);

  const row = Object.assign({ 'id': id }, f, {
    '写真ID': photoId,
    '登録日時': Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
    '状態': '',
    '削除キー': key.slice(0, 64),
  });
  lock.waitLock(10000);
  const { sh, head } = sheet_(base_() + '_' + yearOf_(row['見た日時']));
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, head.length);
  range.setNumberFormat('@');  // 日付などが勝手に変換されないよう文字列で書く
  range.setValues([head.map(h => row[h] == null ? '' : String(row[h]))]);
  const pub = Object.fromEntries(PUBLIC.map(h => [h, row[h]]));
  pub['年'] = yearOf_(row['見た日時']);
  return { ok: true, row: pub };
}

function del_(body, lock) {
  lock.waitLock(10000);
  const hit = findRow_(body.id);
  if (!hit) return { ok: false, error: '記録が見つかりません' };
  const { sh, head, vals, k } = hit;
  const iKey = head.indexOf('削除キー'), iState = head.indexOf('状態'), iPhoto = head.indexOf('写真ID');
  if (!body.key || vals[k][iKey] !== String(body.key)) return { ok: false, error: 'この端末から投稿した記録ではないため削除できません' };
  sh.getRange(k + 2, iState + 1).setValue('削除');
  if (vals[k][iPhoto]) { try { DriveApp.getFileById(vals[k][iPhoto]).setTrashed(true); } catch (_) {} }
  return { ok: true };
}

/* ---------- 管理者(ADMIN_KEY を知っている人)の操作 ---------- */
function isAdmin_(k) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('adminFails') || 0);
  if (fails >= 10) return false;   // 10分間に10回まちがえたら、しばらく受け付けない
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || '';
  const ok = real.length >= 12 && String(k || '') === real;
  if (!ok && k) cache.put('adminFails', String(fails + 1), 600);
  return ok;
}

function findRow_(id) {
  for (const t of recordSheets_()) {
    const k = t.vals.findIndex(v => v[t.head.indexOf('id')] === String(id));
    if (k >= 0) return Object.assign({ k }, t);
  }
  return null;
}

function adminUpdate_(body, lock) {
  if (!isAdmin_(body.admin)) return { ok: false, error: '管理者のパスワードが違います' };
  const f = fields_(body.record);
  if (f.error) return { ok: false, error: f.error };
  lock.waitLock(10000);
  const hit = findRow_(body.id);
  if (!hit) return { ok: false, error: '記録が見つかりません' };
  const { sh, head, vals, k, year } = hit;
  f['更新日時'] = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  const v = vals[k].slice();
  Object.keys(f).forEach(h => { const i = head.indexOf(h); if (i >= 0) v[i] = f[h]; });
  const range = sh.getRange(k + 2, 1, 1, head.length);
  range.setNumberFormat('@');
  range.setValues([v]);
  const row = Object.fromEntries(PUBLIC.map(h => [h, head.indexOf(h) < 0 ? '' : v[head.indexOf(h)]]));
  row['年'] = year || yearOf_(row['見た日時']);
  return { ok: true, row };
}

/** 管理者の削除は「状態」を「削除」にするだけ(シートで消せば元に戻せる) */
function adminDelete_(body, lock) {
  if (!isAdmin_(body.admin)) return { ok: false, error: '管理者のパスワードが違います' };
  lock.waitLock(10000);
  const hit = findRow_(body.id);
  if (!hit) return { ok: false, error: '記録が見つかりません' };
  hit.sh.getRange(hit.k + 2, hit.head.indexOf('状態') + 1).setValue('削除');
  return { ok: true };
}

function photoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const fid = props.getProperty('PHOTO_FOLDER');
  if (fid) { try { return DriveApp.getFolderById(fid); } catch (_) {} }
  const f = DriveApp.createFolder('伊手鳥獣マップ写真');
  props.setProperty('PHOTO_FOLDER', f.getId());
  return f;
}

function savePhoto_(dataUrl, id) {
  const m = /^data:image\/jpeg;base64,(.+)$/.exec(String(dataUrl));
  if (!m) throw new Error('写真はJPEGで送ってください');
  const bytes = Utilities.base64Decode(m[1]);
  if (bytes.length > MAX_PHOTO_BYTES) throw new Error('写真が大きすぎます');
  const file = photoFolder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', id + '.jpg'));
  // 地図から写真を表示できるよう「リンクを知っている全員が閲覧可」にする
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (_) {}
  return file.getId();
}

/** 初回だけエディタで実行して、写真フォルダの作成とドライブの権限承認を済ませる */
function setup() {
  sheet_(base_() + '_' + new Date().getFullYear());
  Logger.log('写真フォルダ: ' + photoFolder_().getUrl());
}

/**
 * 年ごとのシートを整える。エディタで関数 splitByYear を選んで1回「実行」する。
 *  - 「出没記録」シートの行を、見た日時の年のシート(FIRST_YEAR より前は FIRST_YEAR)へ移す
 *  - FIRST_YEAR より前の年のシート(出没記録_2023 など)があれば、その行も FIRST_YEAR へ移してシートを消す
 *  - FIRST_YEAR から来年までのシートを用意する(例: 2026年なら 出没記録_2026 と 出没記録_2027)
 * 何度実行しても、同じ id は二重に入らない。
 */
function splitByYear() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), base = base_();
  const moveRows = (src, head, vals) => {
    const iId = head.indexOf('id'), iAt = head.indexOf('見た日時');
    const byYear = {};
    vals.forEach(v => { if (v.join('') !== '') (byYear[yearOf_(v[iAt])] = byYear[yearOf_(v[iAt])] || []).push(v); });
    for (const y of Object.keys(byYear).sort()) {
      const t = sheet_(base + '_' + y);
      const tn = t.sh.getLastRow() - 1;
      const have = new Set(tn > 0 ? t.sh.getRange(2, t.head.indexOf('id') + 1, tn, 1).getDisplayValues().map(r => r[0]) : []);
      const rows = byYear[y].filter(v => !have.has(v[iId])).map(v => t.head.map(h => head.indexOf(h) < 0 ? '' : v[head.indexOf(h)]));
      if (rows.length) {
        const r = t.sh.getRange(t.sh.getLastRow() + 1, 1, rows.length, t.head.length);
        r.setNumberFormat('@');
        r.setValues(rows);
      }
      Logger.log(src + ' → ' + base + '_' + y + ': ' + rows.length + '行');
    }
  };
  // 元のシート
  const b = ss.getSheetByName(base);
  if (b) {
    const { sh, head } = headOf_(b);
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      moveRows(base, head, sh.getRange(2, 1, n, head.length).getDisplayValues());
      sh.getRange(2, 1, n, sh.getLastColumn()).clearContent();
    }
  }
  // FIRST_YEAR より前の年のシート
  for (const t of recordSheets_()) {
    if (t.year && +t.year < FIRST_YEAR) {
      moveRows(t.sh.getName(), t.head, t.vals);
      ss.deleteSheet(t.sh);
      Logger.log(t.sh.getName() + ' を消しました');
    }
  }
  // FIRST_YEAR から来年までのシート
  for (let y = FIRST_YEAR; y <= new Date().getFullYear() + 1; y++) sheet_(base + '_' + y);
  Logger.log('完了');
}
