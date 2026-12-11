/**
 * 冬期講習 個人予定の受け口（Google Apps Script）
 *
 * student.html から次を受け付けます。
 *   GET  ?action=ping              動作確認
 *   POST {action:"get", t:<生徒番号>, name:<氏名>}    番号と氏名が名簿と合えば、学年と提出済みの内容を返す
 *   POST {action:"overview", t, name}   講師だけ。全員の提出状況と、ユニットの組み合わせを返す（view.html が表にする）
 *   POST {action:"save", t:<生徒番号>, name:<氏名>, ...}  合えば予定を保存する（同じ番号なら上書き）
 *   POST {action:"appLoad", t, name}    講師だけ。時間割アプリ（index.html）の共有データを返す
 *   POST {action:"appMeta", t, name}    講師だけ。共有データの版の番号と、保存した人・日時だけを返す
 *   POST {action:"appSave", t, name, base:<読んだ版>, data:<JSON文字列>, force, allowShrink}
 *                                       講師だけ。共有データを保存する。base が今の版と違えば保存せず conflict を返す（force で上書き）。
 *                                       保存の前に、今の版を「アプリ保存_履歴」に写す（直近 APP_KEEP 版）。戻すときは アプリ保存を戻す(版の番号) を実行する。
 *                                       シーズンが空のデータは断る。生徒・ユニットの数が半分より減るデータは、allowShrink が無ければ断る（shrink）
 * 氏名はURLに載せないため、どちらもPOSTで受けます。
 *
 * このスクリプトは、回答を溜めるスプレッドシートの「拡張機能 > Apps Script」に貼ります。
 * シートは「名簿」と「回答」の2枚。最初に一度だけ 初期設定() を実行してください。
 * 生徒番号・氏名・回答はシートにだけ置き、このファイルには入れません（リポジトリは公開です）。
 */

const CONFIG = {
  DEADLINE: '2026-12-05T23:59:59+09:00', // 提出の締切。過ぎても保存でき、「回答」シートの「締切後」列に印が付く
  WEEKS: 3,
  DOWS: [0, 1, 2, 3, 4, 5, 6],            // 日〜土
  KOMAS: [1, 2, 3, 4, 5, 6, 7, 8],
  SUBJECTS: ['英', '国', '数', '理', '社', '小論文', 'その他'],
  MEMO_MAX: 500,
  MAX_BODY: 30000,
  APP_MAX_BODY: 3000000,   // 時間割アプリの共有データ（appSave）だけはこの大きさまで受ける
  ROSTER: '名簿',   // 列: 合言葉（=生徒番号） / 生徒ID / 氏名 / 学年
  ANSWERS: '回答',   // 生徒ごとの最新の1行（提出し直すと上書き）
  HISTORY: '履歴',   // 提出のたびに1行足す（上書きしない）
  OVERVIEW: '一覧',  // 全員の予定を1枚の表にしたもの。提出のたびに作り直す（手で書き込まない）
  UNITS: 'ユニット', // 列: 講師（苗字） / 科目 / メンバー（名簿の氏名を「、」でつなぐ） / メモ。担当が手で直す。view.html の「ユニット別」が読む
  ABBR: '略称',      // 列: 氏名 / 1文字。ユニット別の表で、×のマスに出す1文字（時間割アプリと同じ字）
  START: '2026-12-20', // 1週目の日曜日（日付の見出し用）
  APP: 'アプリ保存',  // 時間割アプリの共有データ。1行目＝版の番号・保存日時・保存した人・文字数、2行目から＝圧縮したデータ（手で触らない）
  APP_CHUNK: 40000,   // 1セルに入れる文字数（セルの上限は5万字）
  APP_HIST: 'アプリ保存_履歴', // 上書きする前の版を1行ずつ残す。列: 版の番号 / 保存日時 / 保存した人 / 元の文字数 / 生徒数 / ユニット数 / データ（40000字ずつ）
  APP_KEEP: 30,       // 「アプリ保存_履歴」に残す版の数
};
const ANSWER_HEADERS = ['合言葉', '氏名', '学年', '提出日時', '科目', '予定(JSON)', '補足', '保護者確認', '提出回数', '締切後'];
const HISTORY_HEADERS = ['提出日時', '合言葉', '氏名', '学年', '科目', '予定(JSON)', '補足', '保護者確認', '締切後', '入力者'];
const ROSTER_HEADERS = ['合言葉', '生徒ID', '氏名', '学年'];
const TOKEN_RE = /^[0-9]{4,10}$/;   // 生徒番号（数字のみ）
const TEACHER = '講師';   // 名簿の「学年」がこの値なら講師（科目と保護者確認は要らない）
const MARK_VALUES = ['x', 't', 'q'];   // x=×  t=△  q=？

/* ---------- 初期設定（最初に一度だけ実行） ---------- */
function 初期設定() {
  const ss = SpreadsheetApp.getActive();
  [[CONFIG.ROSTER, ROSTER_HEADERS], [CONFIG.ANSWERS, ANSWER_HEADERS], [CONFIG.HISTORY, HISTORY_HEADERS]].forEach(function (pair) {
    const sh = ss.getSheetByName(pair[0]) || ss.insertSheet(pair[0]);
    sh.getRange(1, 1, 1, pair[1].length).setValues([pair[1]]);
    sh.setFrozenRows(1);
    // 合言葉・日時などを数値や日付に変えられないよう、列を文字列にしておく
    sh.getRange(1, 1, sh.getMaxRows(), pair[1].length).setNumberFormat('@');
  });
}

/* ---------- 受け付ける処理 ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'ping') return json_({ ok: true });
  return json_({ ok: false, error: 'bad_request' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > CONFIG.APP_MAX_BODY) return json_({ ok: false, error: 'too_large' });
    let body;
    try { body = JSON.parse(raw); } catch (_) { return json_({ ok: false, error: 'bad_request' }); }
    if (!body || typeof body !== 'object') return json_({ ok: false, error: 'bad_request' });
    if (body.action !== 'appSave' && raw.length > CONFIG.MAX_BODY) return json_({ ok: false, error: 'too_large' });
    let token = normalize_(body.t);
    let member = TOKEN_RE.test(token) ? findMember_(token, body.name) : null;
    if (!member) return json_({ ok: false, error: 'not_found' });
    // 本人確認が済んでから順番待ちに入る（合わない要求で、ほかの人の提出を待たせない）
    lock.waitLock(20000);
    locked = true;

    // 講師は、一覧の「ref」を指定して、生徒の代わりに見る・出すことができる（履歴に入力者が残る）
    let actor = '';
    if (body.proxy != null && body.action !== 'overview') {
      if (member.grade !== TEACHER) return json_({ ok: false, error: 'not_found' });
      const target = memberByRef_(body.proxy);
      if (!target || target.grade === TEACHER) return json_({ ok: false, error: 'not_found' });
      // 名簿の行を足したり並べ替えたりしたあとに、古い画面から別の生徒へ書き込まないよう、画面に出ていた氏名と照らす
      if (body.proxyName != null && normalize_(body.proxyName) !== normalize_(target.name)) return json_({ ok: false, error: 'roster_changed' });
      actor = member.name;
      token = target.token;
      member = target;
    }

    const now = new Date();
    if (body.action === 'get') {
      const ans = findAnswer_(token);
      const out = { ok: true, name: member.name, grade: member.grade, role: member.grade === TEACHER ? 'teacher' : 'student', data: null };
      if (ans) { out.submittedAt = ans.submittedAt; out.data = ans.data; }
      return json_(out);
    }
    if (body.action === 'overview') {
      if (member.grade !== TEACHER) return json_({ ok: false, error: 'not_found' });   // 講師だけが見られる
      return json_(overviewData_());
    }
    if (body.action === 'appLoad' || body.action === 'appMeta' || body.action === 'appSave') {
      if (member.grade !== TEACHER) return json_({ ok: false, error: 'not_found' });   // 講師だけ
      if (body.action === 'appLoad') return json_(appLoad_(true));
      if (body.action === 'appMeta') return json_(appLoad_(false));
      return json_(appSave_(body, member, now));
    }
    if (body.action !== 'save') return json_({ ok: false, error: 'bad_request' });

    const v = validateSubmission_(body, member, now);
    if (!v.ok) return json_(v);

    const when = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
    saveAnswer_(token, member, v.record, when, isClosed_(now), actor);
    rebuildOverview_();
    return json_({ ok: true, submittedAt: when });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (_) {} }
  }
}

/* ---------- 検査（スプレッドシートに触れない関数。node でも試せる） ---------- */
function isClosed_(now) {
  return now.getTime() > new Date(CONFIG.DEADLINE).getTime();
}

function validateSubmission_(body, member, now) {
  if (!body || typeof body !== 'object') return fail_('bad_request');

  const marks = body.marks;
  if (!marks || typeof marks !== 'object' || Array.isArray(marks)) return fail_('bad_request');
  const clean = {};
  const keys = Object.keys(marks);
  if (keys.length > CONFIG.WEEKS * CONFIG.DOWS.length * CONFIG.KOMAS.length) return fail_('bad_request');
  for (let i = 0; i < keys.length; i++) {
    const m = /^(\d+)_(\d+)_(\d+)$/.exec(keys[i]);
    if (!m) return fail_('bad_request');
    const w = Number(m[1]), d = Number(m[2]), k = Number(m[3]);
    if (w >= CONFIG.WEEKS || CONFIG.DOWS.indexOf(d) < 0 || CONFIG.KOMAS.indexOf(k) < 0) return fail_('bad_request');
    if (keys[i] !== w + '_' + d + '_' + k) return fail_('bad_request');   // 「00_1_1」のような書き方は断る
    if (MARK_VALUES.indexOf(marks[keys[i]]) < 0) return fail_('bad_request');
    clean[keys[i]] = marks[keys[i]];
  }

  const isTeacher = member.grade === TEACHER;
  let subjects = body.subjects;
  if (isTeacher) {
    subjects = [];   // 講師は科目を持たない
  } else {
    if (!Array.isArray(subjects) || subjects.length < 1 || subjects.length > CONFIG.SUBJECTS.length) return fail_('need_subjects');
    const seen = {};
    for (let i = 0; i < subjects.length; i++) {
      if (CONFIG.SUBJECTS.indexOf(subjects[i]) < 0 || seen[subjects[i]]) return fail_('bad_request');
      seen[subjects[i]] = true;
    }
  }

  const memo = typeof body.memo === 'string' ? body.memo.trim() : '';
  if (memo.length > CONFIG.MEMO_MAX) return fail_('memo_too_long');

  const parentOk = body.parentOk === true;
  if (!isTeacher && /^(小|中)/.test(member.grade) && !parentOk) return fail_('need_parent');

  return { ok: true, record: { subjects: subjects, marks: clean, memo: memo, parentOk: parentOk } };
}

function fail_(code) { return { ok: false, error: code }; }

// 利用者が入れた文字列をシートに書くとき、= + - @ で始まると数式として扱われるので、頭に ' を付けて文字列にする
function cell_(v) {
  const t = String(v == null ? '' : v);
  return /^[=+\-@\t\r]/.test(t) ? "'" + t : t;
}
// cell_ で付けた ' がそのまま読めた場合に外す（文字列の書式のセルでは ' が値に残ることがある）
function uncell_(v) {
  const t = String(v == null ? '' : v);
  return /^'[=+\-@\t\r]/.test(t) ? t.slice(1) : t;
}

/* ---------- シートの読み書き ---------- */
// 全角・半角をそろえ、空白をすべて除く（「山田 太郎」と「山田太郎」を同じにする）
function normalize_(v) {
  return String(v == null ? '' : v).normalize('NFKC').replace(/\s+/g, '');
}

// 番号と氏名の両方が名簿と合うときだけ、その生徒を返す
function findMember_(token, name) {
  const want = normalize_(name);
  if (!want) return null;
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ROSTER);
  const last = sh ? sh.getLastRow() : 0;
  if (last < 2) return null;
  const rows = sh.getRange(2, 1, last - 1, ROSTER_HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (normalize_(rows[i][0]) === token && normalize_(rows[i][2]) === want) {
      return { name: String(rows[i][2]).trim(), grade: String(rows[i][3]).trim() };
    }
  }
  return null;
}

// 名簿の行番号（2から）で、生徒を1人選ぶ。番号を画面に出さずに代理入力するための指定
function memberByRef_(ref) {
  const n = Number(ref);
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ROSTER);
  if (!sh || !Number.isInteger(n) || n < 2 || n > sh.getLastRow()) return null;
  const r = sh.getRange(n, 1, 1, ROSTER_HEADERS.length).getValues()[0];
  const token = normalize_(r[0]);
  if (!TOKEN_RE.test(token)) return null;
  return { token: token, name: String(r[2]).trim(), grade: String(r[3]).trim() };
}

function findAnswerRow_(sh, token) {
  const last = sh.getLastRow();
  if (last < 2) return null;
  const rows = sh.getRange(2, 1, last - 1, ANSWER_HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (normalize_(rows[i][0]) === token) return { rowIndex: i + 2, values: rows[i] };
  }
  return null;
}

function findAnswer_(token) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ANSWERS);
  if (!sh) return null;
  const hit = findAnswerRow_(sh, token);
  if (!hit) return null;
  const v = hit.values;
  let marks = {};
  try { marks = JSON.parse(String(v[5] || '{}')); } catch (_) {}
  return {
    submittedAt: String(v[3]),
    data: {
      subjects: String(v[4] || '') ? String(v[4]).split('・') : [],
      marks: marks,
      memo: uncell_(v[6] || ''),
      parentOk: String(v[7]) === '済',
    },
  };
}

function saveAnswer_(token, member, rec, when, late, actor) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ANSWERS);
  const hit = findAnswerRow_(sh, token);
  const count = hit ? Number(hit.values[8] || 0) + 1 : 1;
  const row = [token, member.name, member.grade, when, rec.subjects.join('・'),
    JSON.stringify(rec.marks), cell_(rec.memo), rec.parentOk ? '済' : '', count, late ? '締切後' : ''];
  if (hit) sh.getRange(hit.rowIndex, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  appendHistory_([when, token, member.name, member.grade, rec.subjects.join('・'),
    JSON.stringify(rec.marks), cell_(rec.memo), rec.parentOk ? '済' : '', late ? '締切後' : '', actor || '']);
}

// 提出のたびに「履歴」シートの末尾へ1行足す。足せなくても、提出そのものは成功させる
function appendHistory_(row) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(CONFIG.HISTORY);
    if (sh) sh.appendRow(row);
  } catch (_) {}
}

// 講師向け：名簿の全員について、提出の有無と予定を返す（生徒番号は含めない）
function overviewData_() {
  const ss = SpreadsheetApp.getActive();
  const ros = ss.getSheetByName(CONFIG.ROSTER), ansSh = ss.getSheetByName(CONFIG.ANSWERS);
  const roster = ros && ros.getLastRow() >= 2 ? ros.getRange(2, 1, ros.getLastRow() - 1, ROSTER_HEADERS.length).getValues() : [];
  const answers = {};
  if (ansSh && ansSh.getLastRow() >= 2) {
    ansSh.getRange(2, 1, ansSh.getLastRow() - 1, ANSWER_HEADERS.length).getValues().forEach(function (r) { answers[normalize_(r[0])] = r; });
  }
  const people = roster.map(function (rr, i) {
    const a = answers[normalize_(rr[0])];
    const p = { ref: i + 2, name: String(rr[2]).trim(), grade: String(rr[3]).trim(), submitted: !!a };
    if (a) {
      let marks = {};
      try { marks = JSON.parse(String(a[5] || '{}')); } catch (_) {}
      p.at = String(a[3]); p.subjects = String(a[4] || ''); p.memo = uncell_(a[6] || ''); p.late = !!String(a[9] || ''); p.marks = marks;
    }
    return p;
  });
  return { ok: true, start: CONFIG.START, weeks: CONFIG.WEEKS, dows: CONFIG.DOWS, komas: CONFIG.KOMAS, people: people,
    units: unitsData_(ss), abbr: abbrData_(ss) };
}

// 「ユニット」シートの行を返す。シートが無ければ null（view.html は「まだありません」と出す）
function unitsData_(ss) {
  const sh = ss.getSheetByName(CONFIG.UNITS);
  if (!sh) return null;
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return String(r[0]).trim() || String(r[2]).trim(); })
    .map(function (r) {
      return {
        teacher: String(r[0]).trim(),
        subject: String(r[1]).trim(),
        members: String(r[2]).split(/[、,，・\s]+/).map(function (x) { return x.trim(); }).filter(String),
        memo: String(r[3] || '').trim(),
      };
    });
}

// 「略称」シートの 氏名 → 1文字
function abbrData_(ss) {
  const sh = ss.getSheetByName(CONFIG.ABBR);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    const n = String(r[0]).trim(), a = String(r[1]).trim();
    if (n && a) out[n] = a.charAt(0);
  });
  return out;
}

/* ---------- 時間割アプリの共有データ ---------- */
// 「アプリ保存」シート：A1=版の番号 B1=保存日時 C1=保存した人 D1=元の文字数、A2から下=gzip→base64 を40000字ずつ。
// base64 は + や = で始まることがあり、数式と取られないよう各セルの頭に "c" を付ける
function appSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.APP);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.APP);
    sh.getRange('A:D').setNumberFormat('@');
    sh.getRange(1, 1, 1, 4).setValues([['0', '', '', '0']]);
    sh.hideSheet();
  }
  return sh;
}

function appMetaOf_(sh) {
  const h = sh.getRange(1, 1, 1, 4).getValues()[0];
  return { rev: Number(h[0]) || 0, savedAt: String(h[1] || ''), savedBy: String(h[2] || '') };
}

function appLoad_(withData) {
  const sh = appSheet_();
  const out = appMetaOf_(sh);
  out.ok = true;
  if (withData) {
    out.data = null;
    const last = sh.getLastRow();
    if (out.rev > 0 && last >= 2) {
      const b64 = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]).slice(1); }).join('');
      const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip');
      out.data = Utilities.ungzip(blob).getDataAsString('UTF-8');
    }
  }
  return out;
}

// 共有データの大きさの目安（生徒とユニットの数）。名簿は app.shared にあり、古い形ではシーズンごとにある
function appCounts_(app) {
  const sh = app && app.shared;
  const first = app && app.seasons && app.seasons[0] && app.seasons[0].data || {};
  const st = (sh && sh.students) || first.students || [];
  const un = (sh && sh.units) || first.units || [];
  return { students: Array.isArray(st) ? st.length : 0, units: Array.isArray(un) ? un.length : 0 };
}

function appSave_(body, member, now) {
  if (typeof body.data !== 'string' || !body.data) return fail_('bad_request');
  let parsed;
  try { parsed = JSON.parse(body.data); } catch (_) { return fail_('bad_request'); }
  if (!parsed || !parsed.app || !Array.isArray(parsed.app.seasons)) return fail_('bad_request');
  if (!parsed.app.seasons.length) return fail_('empty');   // シーズンが1つもないデータは、force でも受けない
  const sh = appSheet_();
  const meta = appMetaOf_(sh);
  if (body.force !== true && Number(body.base) !== meta.rev) {
    return { ok: false, error: 'conflict', rev: meta.rev, savedAt: meta.savedAt, savedBy: meta.savedBy };
  }
  const cnt = appCounts_(parsed.app);
  let prev = null;
  if (meta.rev > 0) {
    const old = appLoad_(true).data;
    try { prev = appCounts_(JSON.parse(old).app); } catch (_) {}
    // 生徒かユニットが半分より減るときは、画面で確かめてから送ってもらう（誤操作で名簿が消えるのを防ぐ）
    if (prev && body.allowShrink !== true &&
      ((prev.students >= 4 && cnt.students * 2 < prev.students) || (prev.units >= 4 && cnt.units * 2 < prev.units))) {
      return { ok: false, error: 'shrink', before: prev, after: cnt };
    }
    appKeepHistory_(sh, meta, prev);
  }
  const gz = Utilities.gzip(Utilities.newBlob(body.data, 'application/json'));
  const b64 = Utilities.base64Encode(gz.getBytes());
  const rows = [];
  for (let i = 0; i < b64.length; i += CONFIG.APP_CHUNK) rows.push(['c' + b64.slice(i, i + CONFIG.APP_CHUNK)]);
  const rev = meta.rev + 1;
  const when = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 1).clearContent();
  sh.getRange(2, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
  sh.getRange(1, 1, 1, 4).setValues([[String(rev), when, member.name, String(body.data.length)]]);
  return { ok: true, rev: rev, savedAt: when, savedBy: member.name };
}

// 上書きする前の版を「アプリ保存_履歴」の2行目に入れる（新しい版が上）。APP_KEEP 版より古いものは消す
function appKeepHistory_(sh, meta, counts) {
  const ss = SpreadsheetApp.getActive();
  let hs = ss.getSheetByName(CONFIG.APP_HIST);
  if (!hs) {
    hs = ss.insertSheet(CONFIG.APP_HIST);
    hs.getRange(1, 1, 1, 7).setValues([['版の番号', '保存日時', '保存した人', '元の文字数', '生徒数', 'ユニット数', 'データ（手で触らない）']]);
    hs.setFrozenRows(1);
    hs.hideSheet();
  }
  const last = sh.getLastRow();
  if (last < 2) return;
  const chunks = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const head = sh.getRange(1, 1, 1, 4).getValues()[0].map(String);
  const row = head.concat([String(counts ? counts.students : ''), String(counts ? counts.units : '')], chunks);
  hs.insertRowBefore(2);
  if (hs.getMaxColumns() < row.length) hs.insertColumnsAfter(hs.getMaxColumns(), row.length - hs.getMaxColumns());
  hs.getRange(2, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  const extra = hs.getLastRow() - 1 - CONFIG.APP_KEEP;
  if (extra > 0) hs.deleteRows(2 + CONFIG.APP_KEEP, extra);
}

// 手で実行する：「アプリ保存_履歴」にある版を、共有データの新しい版として戻す。
// 例：アプリ保存を戻す(25) を実行すると、版25の中身が新しい版として保存され、講師が画面に戻ったときに読み込まれる
function アプリ保存を戻す(rev) {
  const ss = SpreadsheetApp.getActive();
  const hs = ss.getSheetByName(CONFIG.APP_HIST);
  if (!hs || hs.getLastRow() < 2) throw new Error('「' + CONFIG.APP_HIST + '」に版がありません');
  const rows = hs.getRange(2, 1, hs.getLastRow() - 1, hs.getLastColumn()).getValues();
  const hit = rows.filter(function (r) { return String(r[0]) === String(rev); })[0];
  if (!hit) throw new Error('版 ' + rev + ' が見つかりません。残っている版：' + rows.map(function (r) { return r[0]; }).join(', '));
  const chunks = hit.slice(6).map(String).filter(function (c) { return c; });
  const sh = appSheet_();
  const meta = appMetaOf_(sh);
  let prev = null;
  try { prev = appCounts_(JSON.parse(appLoad_(true).data).app); } catch (_) {}
  appKeepHistory_(sh, meta, prev);
  const now = new Date(), when = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 1).clearContent();
  sh.getRange(2, 1, chunks.length, 1).setNumberFormat('@').setValues(chunks.map(function (c) { return [c]; }));
  sh.getRange(1, 1, 1, 4).setValues([[String(meta.rev + 1), when, '版' + rev + 'から戻した', String(hit[3])]]);
  Logger.log('版 ' + rev + ' を、版 ' + (meta.rev + 1) + ' として戻しました');
}

/* ---------- 一覧シート（全員の予定を1枚で見る） ---------- */
// 手で実行しても作り直せる。失敗しても提出は成功させる
function 一覧を更新() { rebuildOverview_(true); }

function rebuildOverview_(loud) {
  try {
    const ss = SpreadsheetApp.getActive();
    const ros = ss.getSheetByName(CONFIG.ROSTER);
    const ansSh = ss.getSheetByName(CONFIG.ANSWERS);
    if (!ros || ros.getLastRow() < 2) return;
    const roster = ros.getRange(2, 1, ros.getLastRow() - 1, ROSTER_HEADERS.length).getValues();
    const answers = {};
    if (ansSh && ansSh.getLastRow() >= 2) {
      ansSh.getRange(2, 1, ansSh.getLastRow() - 1, ANSWER_HEADERS.length).getValues().forEach(function (r) { answers[normalize_(r[0])] = r; });
    }
    const slots = [];
    for (let w = 0; w < CONFIG.WEEKS; w++) CONFIG.DOWS.forEach(function (d) { CONFIG.KOMAS.forEach(function (k) { slots.push([w, d, k]); }); });
    const FIX = ['氏名', '学年', '状況', '提出日時', '来られる枠', '科目', '補足'];
    const nCols = FIX.length + slots.length;
    const startMs = new Date(CONFIG.START + 'T00:00:00+09:00').getTime();
    const WD = '日月火水木金土';
    const head1 = FIX.map(function () { return ''; }), head2 = FIX.slice();
    slots.forEach(function (s) {
      const ms = startMs + (7 * s[0] + s[1]) * 86400000;
      head1.push(s[2] === CONFIG.KOMAS[0] ? Utilities.formatDate(new Date(ms), 'Asia/Tokyo', 'M/d') + '(' + WD[s[1]] + ')' : '');
      head2.push(String(s[2]));
    });
    const values = [], colors = [];
    const GREEN = '#e6f4e6', RED = '#f4b6b6', YEL = '#fde7a6', BLUE = '#cfe3f7', GRAY = '#eeeeee';
    const MARK = { x: ['×', RED], t: ['△', YEL], q: ['？', BLUE] };
    roster.forEach(function (rr) {
      const token = normalize_(rr[0]), a = answers[token];
      const row = [cell_(rr[2]), cell_(rr[3])], bg = [];
      for (let i = 0; i < FIX.length; i++) bg.push(a ? '#ffffff' : GRAY);
      if (!a) {
        row.push('未提出', '', '', '', '');
        slots.forEach(function () { row.push(''); bg.push(GRAY); });
      } else {
        let marks = {};
        try { marks = JSON.parse(String(a[5] || '{}')); } catch (_) {}
        let nx = 0;
        const cells = slots.map(function (s) {
          const m = MARK[marks[s[0] + '_' + s[1] + '_' + s[2]]];
          if (m && m[0] === '×') nx++;
          return m || ['', GREEN];
        });
        row.push(String(a[9] || '') ? '提出済（締切後）' : '提出済', String(a[3]), (slots.length - nx) + '/' + slots.length, String(a[4]), cell_(uncell_(a[6])));
        cells.forEach(function (c) { row.push(c[0]); bg.push(c[1]); });
      }
      values.push(row); colors.push(bg);
    });
    // 講師に見せる場合は、別のスプレッドシート（番号の入った名簿を含まないもの）に書く。
    // そのIDはコードに置かず、スクリプトのプロパティ「SHARE_ID」に入れる（リポジトリは公開のため）
    const shareId = PropertiesService.getScriptProperties().getProperty('SHARE_ID');
    const target = shareId ? SpreadsheetApp.openById(shareId) : ss;
    let sh = target.getSheetByName(CONFIG.OVERVIEW) || target.insertSheet(CONFIG.OVERVIEW);
    sh.clear();
    if (sh.getMaxColumns() < nCols) sh.insertColumnsAfter(sh.getMaxColumns(), nCols - sh.getMaxColumns());
    sh.getRange(1, 1, sh.getMaxRows(), nCols).setNumberFormat('@');   // 書いた値を数式や日付にしない
    sh.getRange(1, 1, 2, nCols).setValues([head1, head2]).setBackground('#dddddd').setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange(3, 1, values.length, nCols).setValues(values).setBackgrounds(colors);
    sh.getRange(3, FIX.length + 1, values.length, slots.length).setHorizontalAlignment('center');
    sh.setColumnWidths(FIX.length + 1, slots.length, 26);
    sh.setColumnWidth(1, 90); sh.setColumnWidth(3, 110); sh.setColumnWidth(4, 130); sh.setColumnWidth(7, 160);
    sh.setFrozenRows(2); sh.setFrozenColumns(3);
    // 曜日の区切りに縦線を入れる
    for (let i = 0; i < slots.length; i += CONFIG.KOMAS.length) {
      sh.getRange(1, FIX.length + 1 + i, values.length + 2, 1).setBorder(null, true, null, null, null, null, '#888888', SpreadsheetApp.BorderStyle.SOLID);
    }
  } catch (err) {
    if (loud) throw err;
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
