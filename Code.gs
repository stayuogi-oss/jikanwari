/**
 * 時間割メーカー（学校版）データ窓口
 * スプレッドシートの「拡張機能 → Apps Script」に、このファイルの中身をすべて貼り付けて使います。
 * あわせて、HTMLファイル「index」を作り、apps-script/index.html の中身を貼り付けてください。
 * 合言葉は下の KEYS を書きかえてください（この内容は、このスプレッドシートを編集できる人にしか見えません）。
 */
const KEYS = {
  view:  'ここに閲覧用の合言葉',      // 先生方全員（見るだけ）
  '1':   'ここに1年教務の合言葉',     // 1年の時間割を作る・直す
  '2':   'ここに2年教務の合言葉',
  '3':   'ここに3年教務の合言葉',
  chief: 'ここに教務主任の合言葉'     // すべての学年を作る・直す、バックアップの読み込み
};

const SHEET = 'docs';      // データを入れるシート名（自動で作ります）
const CHUNK = 45000;       // 1つのセルに入れる文字数（セルの上限は5万字）

/* 画面：このウェブアプリのURLを開くと時間割メーカーが出ます（HTMLファイル「index」が必要です） */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('時間割メーカー')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* 画面からの呼び出し（google.script.run） */
function api(body) {
  return handle(body).t;
}

/* GitHub Pages など外の画面からの呼び出し */
function doPost(e) {
  const o = handle(e.postData.contents);
  return ContentService.createTextOutput(o.t).setMimeType(ContentService.MimeType.JSON);
}

function handle(body) {
  let req;
  try { req = JSON.parse(body); } catch (x) { return out({ ok: false, error: 'bad_request' }); }
  const role = roleOf(req.key);
  if (!role) { Utilities.sleep(800); return out({ ok: false, error: 'bad_key' }); }
  try {
    switch (req.op) {
      case 'login':
        return out({ ok: true, role: role });
      case 'pull':
        return out(Object.assign({ ok: true, role: role }, pull(Number(req.since) || 0)));
      case 'put':
      case 'del':
        if (!validPath(req.path)) return out({ ok: false, error: 'bad_path' });
        if (!canWrite(role, req.path)) return out({ ok: false, error: 'forbidden' });
        if (req.op === 'del' && role !== 'chief' && !/^(reqs|offs)\//.test(req.path)) return out({ ok: false, error: 'forbidden' });
        return out({ ok: true, at: write([{ path: req.path, data: req.op === 'del' ? null : req.data }], req.by) });
      case 'import':
        if (role !== 'chief') return out({ ok: false, error: 'forbidden' });
        const items = Object.keys(req.docs || {}).filter(validPath).map(function (p) { return { path: p, data: req.docs[p] }; });
        return out({ ok: true, n: items.length, at: write(items, req.by || '教務主任') });
      default:
        return out({ ok: false, error: 'bad_op' });
    }
  } catch (x) {
    return out({ ok: false, error: String(x && x.message || x) });
  }
}

function out(o) {
  return { t: JSON.stringify(o) };
}

function roleOf(key) {
  if (!key) return null;
  for (const r in KEYS) if (KEYS[r] && KEYS[r].indexOf('ここに') !== 0 && KEYS[r] === String(key)) return r;
  return null;
}

function validPath(p) {
  return typeof p === 'string' && /^(school|weeks|plans|reqs|offs)\/[\w\-]+$/.test(p);
}

/* 学年教務：自分の学年の時間割・基本時間割・学年の週予定、全学年共通の週予定、動静・要望、休みの日、設定
   教務主任：すべて
   閲覧：動静・要望だけ */
function canWrite(role, p) {
  if (role === 'chief') return true;
  if (role === 'view') return /^reqs\//.test(p);   // 閲覧の先生：動静・要望だけ書ける
  if (!/^[123]$/.test(role)) return false;
  if (p === 'school/config' || p === 'school/base' + role) return true;
  let m = p.match(/^weeks\/[\d\-]+_g([123])$/);
  if (m) return m[1] === role;
  m = p.match(/^plans\/[\d\-]+_(all|g[123])$/);
  if (m) return m[1] === 'all' || m[1] === 'g' + role;
  return /^(reqs|offs)\//.test(p);
}

function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, 5).setValues([['path', 'updatedAt', 'by', 'deleted', 'json']]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function pull(since) {
  const sh = sheet(), n = sh.getLastRow() - 1, now = Date.now(), docs = [];
  if (n > 0) {
    const v = sh.getRange(2, 1, n, sh.getLastColumn()).getValues();
    for (const r of v) {
      if (!r[0] || Number(r[1]) <= since) continue;
      if (r[3]) { docs.push({ path: r[0], deleted: true }); continue; }
      const s = r.slice(4).filter(String).map(function (c) { return String(c).slice(1); }).join('');
      try { docs.push({ path: r[0], data: JSON.parse(s) }); } catch (x) {}
    }
  }
  return { now: now, docs: docs };
}

function write(items, by) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet(), n = sh.getLastRow() - 1;
    const paths = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return r[0]; }) : [];
    const at = Date.now();
    for (const it of items) {
      const s = it.data == null ? '' : JSON.stringify(it.data);
      const chunks = [];
      for (let i = 0; i < s.length; i += CHUNK) chunks.push('~' + s.slice(i, i + CHUNK)); // 先頭の ~ は数式として読まれないための印
      if (!chunks.length) chunks.push('');
      let row = paths.indexOf(it.path);
      if (row < 0) { paths.push(it.path); row = paths.length - 1; }
      const r = row + 2, width = Math.max(sh.getLastColumn(), 4 + chunks.length);
      const vals = [it.path, at, String(by || '').slice(0, 40), it.data == null ? 1 : 0].concat(chunks);
      while (vals.length < width) vals.push('');
      sh.getRange(r, 1, 1, width).setValues([vals]);
    }
    return at;
  } finally {
    lock.releaseLock();
  }
}
