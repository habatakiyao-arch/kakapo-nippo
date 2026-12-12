/**
 * 業務日報（毎日ミニミーティング）保存用 Google Apps Script
 * - このスクリプトを、保存先のGoogleスプレッドシートの「拡張機能 > Apps Script」に貼り付けます。
 * - 「プロジェクトの設定 > スクリプト プロパティ」に DOMAIN_ID（LINE WORKSのドメインID）を登録します。
 * - 「デプロイ > 新しいデプロイ > ウェブアプリ」：実行ユーザー＝自分、アクセス＝全員。
 * 画面から届いたLINE WORKSのアクセストークンを、LINE WORKSのAPIで毎回確かめてから読み書きします。
 * そのため、URLを知っているだけの人は日報を読めません。
 *
 * 【トークに自動で送る（任意）】LINE WORKSの「Incoming Webhook」で作ったURLを、
 *   スクリプト プロパティ WEBHOOK_URL に登録すると、日報を保存したときにトークへ送ります。
 *   登録したら、関数「testBot」を実行して、トークに届くか確かめます。
 */
const SHEET_REPORTS = 'reports';
const SHEET_CONFIG = 'config';

function doGet() {
  return ContentService.createTextOutput('業務日報API: OK');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const me = verify_(req.token);
    out = handle_(req, me);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** LINE WORKSのアクセストークンを確認し、同じ事業所（ドメイン）の人かどうかを確かめる */
function verify_(token) {
  if (!token) throw new Error('auth');
  const cache = CacheService.getScriptCache();
  const key = 't_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40);
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);

  const res = UrlFetchApp.fetch('https://www.worksapis.com/v1.0/users/me', {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) throw new Error('auth');
  const u = JSON.parse(res.getContentText());

  const domain = PropertiesService.getScriptProperties().getProperty('DOMAIN_ID');
  if (!domain) throw new Error('setup: スクリプト プロパティに DOMAIN_ID を登録してください（あなたのドメインIDは ' + u.domainId + ' です）');
  if (String(u.domainId) !== String(domain)) throw new Error('forbidden');

  const n = u.userName || {};
  const me = { id: u.userId, name: ((n.lastName || '') + ' ' + (n.firstName || '')).trim() || u.email || '' };
  cache.put(key, JSON.stringify(me), 600);
  return me;
}

function handle_(req, me) {
  switch (req.action) {
    case 'load':
      return { ok: true, me: me, reports: loadReports_(), template: getConfig_('template'), print: getConfig_('print') };
    case 'saveReport':
      return saveReport_(req.report, req.baseAt, me);
    case 'saveTemplate':
      if (!Array.isArray(req.template) || !req.template.length) throw new Error('bad_request');
      setConfig_('template', req.template, me);
      return { ok: true };
    case 'savePrint':
      setConfig_('print', req.print, me);
      return { ok: true };
    default:
      throw new Error('bad_request');
  }
}

/* ---------- シート ---------- */
function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('@'); // 日付を文字のまま保存する
    sh.setFrozenRows(1);
  }
  return sh;
}
function reportsSheet_() { return sheet_(SHEET_REPORTS, ['日付', 'データ(JSON)', '保存時刻', '保存した人']); }
function configSheet_() { return sheet_(SHEET_CONFIG, ['キー', 'データ(JSON)', '保存時刻', '保存した人']); }

function loadReports_() {
  const sh = reportsSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 2).getValues()
    .filter(function (r) { return r[1]; })
    .map(function (r) { try { return JSON.parse(r[1]); } catch (e) { return null; } })
    .filter(Boolean);
}

function saveReport_(report, baseAt, me) {
  if (!report || !/^\d{4}-\d{2}-\d{2}$/.test(report.date)) throw new Error('bad_request');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = reportsSheet_();
    const n = sh.getLastRow() - 1;
    const dates = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const idx = dates.indexOf(report.date);
    if (idx >= 0) {
      const cur = JSON.parse(sh.getRange(idx + 2, 2).getValue() || '{}');
      // 画面を開いた後に、ほかの人が同じ日を保存していたら上書きしない
      if (cur.at && Number(cur.at) > Number(baseAt || 0)) return { ok: false, error: 'conflict', report: cur };
    }
    const rec = { date: report.date, values: report.values || {}, fields: report.fields || [], at: Date.now(), by: me.id, byName: me.name };
    const row = [report.date, JSON.stringify(rec), new Date(rec.at), me.name];
    if (idx >= 0) sh.getRange(idx + 2, 1, 1, 4).setValues([row]);
    else sh.appendRow(row);
    let sent = null;
    try { sent = sendReportToBot_(rec, idx >= 0); } catch (e) { sent = 'error: ' + e.message; console.error(e); }
    return { ok: true, report: rec, sent: sent };
  } finally {
    lock.releaseLock();
  }
}

function getConfig_(key) {
  const sh = configSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const rows = sh.getRange(2, 1, n, 2).getValues();
  for (let i = 0; i < rows.length; i++) if (rows[i][0] === key) { try { return JSON.parse(rows[i][1]); } catch (e) { return null; } }
  return null;
}
function setConfig_(key, value, me) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = configSheet_();
    const n = sh.getLastRow() - 1;
    const keys = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return r[0]; }) : [];
    const row = [key, JSON.stringify(value), new Date(), me.name];
    const idx = keys.indexOf(key);
    if (idx >= 0) sh.getRange(idx + 2, 1, 1, 4).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
}


/* ---------- Botでトークに送る ---------- */
const WD_ = ['日', '月', '火', '水', '木', '金', '土'];

/** 日報をトーク用の文章にする */
function reportText_(rec, isUpdate) {
  const p = rec.date.split('-').map(Number);
  const d = new Date(p[0], p[1] - 1, p[2]);
  const lines = [(isUpdate ? '【更新】' : '') + '毎日ミニミーティング ' + p[1] + '月' + p[2] + '日（' + WD_[d.getDay()] + '）'];
  const fields = (rec.fields && rec.fields.length) ? rec.fields : (getConfig_('template') || []);
  const v = rec.values || {};
  fields.forEach(function (f) {
    if (f.type === 'heading') { lines.push('', '■' + f.label); return; }
    let x = v[f.id];
    if (Array.isArray(x)) x = x.join('、');
    x = (x === undefined || x === null) ? '' : String(x).trim();
    if (f.type === 'number' && x && f.hint) x += f.hint;
    lines.push(f.label + '：' + (x ? (x.indexOf('\n') >= 0 ? '\n' + x : x) : '（なし）'));
  });
  lines.push('', '保存：' + (rec.byName || ''));
  let t = lines.join('\n');
  if (t.length > 1900) t = t.slice(0, 1900) + '\n…（続きは日報アプリで見てください）';
  return t;
}

/** WEBHOOK_URL が登録されていれば送る。なければ何もしない */
function sendReportToBot_(rec, isUpdate) {
  const url = PropertiesService.getScriptProperties().getProperty('WEBHOOK_URL');
  if (!url) return null;
  return webhookSend_(url, reportText_(rec, isUpdate));
}

/** LINE WORKSの Incoming Webhook に送る */
function webhookSend_(url, text) {
  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify({
      title: '業務日報',
      body: { text: text },
      button: { label: '日報アプリで見る', url: 'https://woff.worksmobile.com/woff/Bmf2RdSohf8-nC8FsXmx3w' },
    }),
    muteHttpExceptions: true,
  });
  const code = res.getResponseCode();
  if (code >= 300) throw new Error('webhook ' + code + ' ' + res.getContentText().slice(0, 200));
  return 'sent';
}

/** 設定の確認用：エディタでこの関数を選んで「実行」すると、トークにテストの文が届きます */
function testBot() {
  const url = PropertiesService.getScriptProperties().getProperty('WEBHOOK_URL');
  if (!url) throw new Error('スクリプト プロパティに WEBHOOK_URL を登録してください');
  console.log(webhookSend_(url, '業務日報の自動送信のテストです。これが見えたら設定は完了です。'));
}
