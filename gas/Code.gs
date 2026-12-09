/**
 * @OnlyCurrentDoc
 * （↑ 権限を「このスプレッドシートだけ」に絞るための指定。消さないこと）
 *
 * 三角比 神経衰弱 ランキング用 Google Apps Script
 *
 * ・記録はシート「記録」に 1 行ずつたまります（なければ自動で作ります）。
 * ・ランキングは毎回シートから集計するので、行を消せばその記録はランキングから消えます。
 * ・並び順：手数の少ない順 → 時間の短い順 → 先に登録された順。
 */

var SHEET_NAME = '記録';
var HEADERS = ['日時', '名前', '難易度', '手数', '時間(秒)'];
var LEVELS = { acute: '鋭角', full: '0°〜180°' };
var MIN_MOVES = 8;                  // 8組なので8手より少なくはならない
var MAX_MOVES = 999;
var MIN_TIME_MS = 3 * 1000;
var MAX_TIME_MS = 60 * 60 * 1000;
var NAME_MAX = 6;
var TOP_N = 10;

// ===== 入口 =====

/** 記録の送信（本文は JSON：{name, level, moves, timeMs}） */
function doPost(e) {
  try {
    var body;
    try {
      body = JSON.parse((e && e.postData && e.postData.contents) || '');
    } catch (err) {
      return json_({ ok: false, error: '送信データを読み取れませんでした' });
    }
    var v = validateRecord_(body);
    if (!v.ok) return json_(v);

    var lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) {
      return json_({ ok: false, error: '混み合っています' });
    }
    try {
      var sheet = getSheet_();
      // 名前は先頭に ' を付けて「文字列」として保存（数式として解釈させない）
      sheet.appendRow([new Date(), "'" + v.name, LEVELS[v.level], v.moves, v.time]);
      SpreadsheetApp.flush();
      // 追加した行はシートの最後の行（order は見出しを除いた 0 始まりの行番号）
      var result = buildRanking_(readRows_(sheet), v.level, sheet.getLastRow() - 2);
      return json_({ ok: true, rank: result.rank, total: result.total, top: result.top });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: 'サーバーでエラーが起きました' });
  }
}

/** ランキングの取得（?level=acute または full） */
function doGet(e) {
  try {
    var level = e && e.parameter ? String(e.parameter.level || '') : '';
    if (!LEVELS.hasOwnProperty(level)) {
      return json_({ ok: false, error: '難易度の指定が正しくありません' });
    }
    var result = buildRanking_(readRows_(getSheet_()), level, -1);
    return json_({ ok: true, top: result.top, total: result.total });
  } catch (err) {
    return json_({ ok: false, error: 'サーバーでエラーが起きました' });
  }
}

// ===== 検証 =====

/** 名前を安全な形に整える（不正なら空文字） */
function sanitizeName_(raw) {
  if (typeof raw !== 'string') return '';
  var s = raw.replace(/[\u0000-\u001F\u007F-\u009F\u2028\u2029]/g, '').trim();
  // 先頭の = + - @ は数式として扱われるおそれがあるので取り除く
  s = s.replace(/^[=+\-@\s]+/, '').trim();
  return Array.from(s).slice(0, NAME_MAX).join('');
}

function validateRecord_(body) {
  if (!body || typeof body !== 'object') return { ok: false, error: '送信データが正しくありません' };

  var name = sanitizeName_(body.name);
  if (!name) return { ok: false, error: 'この名前は使えません' };

  var level = String(body.level || '');
  if (!LEVELS.hasOwnProperty(level)) return { ok: false, error: '難易度の指定が正しくありません' };

  var moves = body.moves;
  if (typeof moves !== 'number' || Math.floor(moves) !== moves || moves < MIN_MOVES || moves > MAX_MOVES) {
    return { ok: false, error: '手数が正しくありません' };
  }

  var timeMs = body.timeMs;
  if (typeof timeMs !== 'number' || !isFinite(timeMs) || timeMs < MIN_TIME_MS || timeMs > MAX_TIME_MS) {
    return { ok: false, error: '時間が正しくありません' };
  }

  return { ok: true, name: name, level: level, moves: moves, time: Math.round(timeMs / 100) / 10 };
}

// ===== 集計 =====

/** シートを取得（なければ作成して見出しを付ける） */
function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** 見出し行を除いた記録を返す（シートの上から順） */
function readRows_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var moves = Number(r[3]);
    var time = Number(r[4]);
    if (String(r[1]) === '' || !(moves > 0) || !(time > 0)) continue;
    out.push({ name: String(r[1]), level: String(r[2]), moves: moves, time: time, order: i });
  }
  return out;
}

/** myOrder に自分の行の order を渡すと、その順位を rank に入れる */
function buildRanking_(rows, level, myOrder) {
  var list = rows.filter(function (r) { return r.level === LEVELS[level]; });
  list.sort(function (a, b) {
    return a.moves - b.moves || a.time - b.time || a.order - b.order;
  });
  var rank = 0;
  for (var i = 0; i < list.length; i++) {
    if (list[i].order === myOrder) { rank = i + 1; break; }
  }
  var top = list.slice(0, TOP_N).map(function (r) {
    return { name: r.name, moves: r.moves, time: r.time };
  });
  return { rank: rank, total: list.length, top: top };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
