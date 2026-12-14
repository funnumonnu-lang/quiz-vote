/**
 * 投票クイズ — バックエンド（Google Apps Script）
 * 1問ずつ「開始 → 締め切り → 発表」を進める方式
 *
 * スプレッドシートに「rooms」「votes」の2シートを自動生成します。
 * ウェブアプリとしてデプロイし、/exec の URL を index.html の API_URL に設定してください。
 */

// スプレッドシートに紐づけたスクリプト（拡張機能 > Apps Script）なら空のままでOK。
// 独立したスクリプトにする場合だけ、対象シートのIDを入れてください。
const SHEET_ID = '';

// 部屋（イベント）をつくれる人を限定する合言葉。空なら、ページを開いた人は誰でもつくれます。
// 配布したHTMLからこのスプレッドシートを使ってもらうときは、必ず設定してください。
// 合言葉はここ（サーバー側）で照合するので、HTMLを読まれても漏れません。
const CREATE_PASS = '';

const S_ROOMS = 'rooms';
const S_VOTES = 'votes';
const ROOM_COLS = ['room','hostKey','title','phase','questions','correct','updatedAt','cur','qphase','revealed','kind'];
const VOTE_COLS = ['room','pid','name','answers','answered','updatedAt'];
const CACHE_SEC = 3;

/* phase  : edit（準備中） / live（進行中） / end（終了・全体成績） */
/* qphase : idle（未開始） / voting（受付中） / closed（締め切り） / results（発表済み） */

/* ===================== 入口 ===================== */

function doGet(e) { return handle((e && e.parameter) || {}); }

function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); }
  catch (err) { p = (e && e.parameter) || {}; }
  return handle(p);
}

function handle(p) {
  var res;
  try { res = route(p); }
  catch (err) { res = { ok: false, error: String((err && err.message) || err) }; }
  var json = JSON.stringify(res);
  if (p.callback) {
    return ContentService.createTextOutput(p.callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function route(p) {
  switch (p.action) {
    case 'ping':       return { ok: true, ver: 3, sonoba: 1, needPass: !!CREATE_PASS };
    case 'checkPass':  return { ok: true, valid: passOk(p) };
    case 'createRoom': return createRoom(p);
    case 'getConfig':  return getConfig(p);
    case 'saveConfig': return saveConfig(p);
    case 'setPhase':   return setPhase(p);
    case 'setQ':       return setQ(p);
    case 'vote':       return vote(p);
    case 'myVote':     return myVote(p);
    case 'status':     return status(p);
    case 'results':    return results(p);
    case 'roomsInfo':  return roomsInfo(p);
    case 'clearVotes': return clearVotes(p);
    case 'deleteRoom': return deleteRoom(p);
    /* ---- その場投票（sonoba.html）用 ---- */
    case 'evCreate':   return evCreate(p);
    case 'evGet':      return evGet(p);
    case 'evSave':     return evSave(p);
    case 'evAnswer':   return evAnswer(p);
    case 'evAsk':      return evAsk(p);
    case 'evLike':     return evLike(p);
    case 'evQa':       return evQa(p);
    case 'evList':     return evList(p);
    case 'evDelete':   return evDelete(p);
    default:           return { ok: false, error: 'action が不明です: ' + p.action };
  }
}

/* ===================== シート ===================== */

function book() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
}

function sheet(name, cols) {
  var bk = book();
  var sh = bk.getSheetByName(name);
  if (!sh) {
    sh = bk.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
    return sh;
  }
  // 旧バージョンのシートに列が足りなければ見出しを引き直す
  if (sh.getLastColumn() < cols.length) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
  }
  return sh;
}

function rooms() { return sheet(S_ROOMS, ROOM_COLS); }
function votes() { return sheet(S_VOTES, VOTE_COLS); }

function rowsOf(sh, width) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, width || sh.getLastColumn()).getValues();
}

function findRoom(code) {
  var data = rowsOf(rooms(), ROOM_COLS.length);
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === code) return { row: i + 2, v: data[i] };
  }
  return null;
}

function roomObj(r) {
  var phase = String(r.v[3] || 'edit');
  if (phase === 'voting' || phase === 'closed' || phase === 'results') phase = 'live'; // 旧データの読み替え
  var cur = (r.v[7] === '' || r.v[7] === undefined || r.v[7] === null) ? -1 : Number(r.v[7]);
  return {
    room: String(r.v[0]),
    hostKey: String(r.v[1]),
    title: String(r.v[2]),
    phase: phase,
    questions: JSON.parse(r.v[4] || '[]'),
    correct: JSON.parse(r.v[5] || '[]'),
    cur: cur,
    qphase: String(r.v[8] || 'idle'),
    revealed: JSON.parse(r.v[9] || '[]'),
    kind: String(r.v[10] || 'quiz')        // quiz=正解あり / poll=正解なしの投票
  };
}

function writeRoom(row, o) {
  rooms().getRange(row, 1, 1, ROOM_COLS.length).setValues([[
    o.room, o.hostKey, o.title, o.phase,
    JSON.stringify(o.questions), JSON.stringify(o.correct), new Date(),
    o.cur, o.qphase, JSON.stringify(o.revealed), o.kind
  ]]);
}

function cacheKill(code) {
  try { CacheService.getScriptCache().remove('cfg_' + code); } catch (e) {}
}

/* ===================== 各アクション ===================== */

/** 合言葉の照合。CREATE_PASS が空なら常に通す */
function passOk(p) { return !CREATE_PASS || String(p.pass || '') === CREATE_PASS; }

function createRoom(p) {
  if (!passOk(p)) return { ok: false, error: 'pass' };
  var code = newCode();
  var hostKey = Utilities.getUuid();
  var nq = Math.min(50, Math.max(1, Number(p.nq) || 10));
  var nc = Math.min(10, Math.max(2, Number(p.nc) || 4));
  var KEYS = ['A','B','C','D','E','F','G','H','I','J'];
  var qs = [], cor = [];
  for (var i = 0; i < nq; i++) {
    var ch = [];
    for (var j = 0; j < nc; j++) ch.push('選択肢 ' + KEYS[j]);
    qs.push({ text: '設問 ' + (i + 1), choices: ch, multi: false });
    cor.push([]);
  }
  var kind = (String(p.kind) === 'poll') ? 'poll' : 'quiz';
  var title = (kind === 'poll') ? 'アンケート' : '投票クイズ';
  rooms().appendRow([code, hostKey, title, 'edit',
    JSON.stringify(qs), JSON.stringify(cor), new Date(), -1, 'idle', '[]', kind]);
  return { ok: true, room: code, hostKey: hostKey,
    config: { title: title, phase: 'edit', questions: qs, cur: -1, qphase: 'idle',
              revealed: [], total: qs.length, kind: kind },
    correct: cor };
}

function newCode() {
  var a = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  for (var t = 0; t < 40; t++) {
    var s = '';
    for (var i = 0; i < 4; i++) s += a.charAt(Math.floor(Math.random() * a.length));
    if (!findRoom(s)) return s;
  }
  throw new Error('部屋コードを発行できませんでした');
}

/**
 * 参加者には「到達済みの設問」しか渡さない。
 * 先の設問は null に伏せ、正解は発表済みのものだけ返す。
 */
function maskForGuest(o) {
  var qs = o.questions.map(function (q, i) { return i <= o.cur ? q : null; });
  var cor = o.correct.map(function (c, i) { return o.revealed.indexOf(i) >= 0 ? c : null; });
  return {
    config: { title: o.title, phase: o.phase, questions: qs, cur: o.cur, qphase: o.qphase,
              revealed: o.revealed, total: o.questions.length, kind: o.kind },
    correct: cor
  };
}

function getConfig(p) {
  var code = String(p.room || '').toUpperCase();
  var isHost = !!p.hostKey;
  var cache = CacheService.getScriptCache();

  if (!isHost) {
    var hit = cache.get('cfg_' + code);
    if (hit) {
      var c = JSON.parse(hit);
      if (p.rev && String(p.rev) === String(c.rev)) return { ok: true, same: true, rev: c.rev };
      return c;
    }
  }

  var r = findRoom(code);
  if (!r) return { ok: false, error: 'notfound' };
  var o = roomObj(r);
  if (isHost && o.hostKey !== p.hostKey) return { ok: false, error: 'auth' };

  var rev = new Date(r.v[6]).getTime();
  var res;
  if (isHost) {
    res = { ok: true, rev: rev,
      config: { title: o.title, phase: o.phase, questions: o.questions, cur: o.cur,
                qphase: o.qphase, revealed: o.revealed, total: o.questions.length, kind: o.kind },
      correct: o.correct };
    return res;
  }
  var m = maskForGuest(o);
  res = { ok: true, rev: rev, config: m.config, correct: m.correct };
  cache.put('cfg_' + code, JSON.stringify(res), CACHE_SEC);
  if (p.rev && String(p.rev) === String(rev)) return { ok: true, same: true, rev: rev };
  return res;
}

function saveConfig(p) {
  var r = mustHost(p);
  var o = roomObj(r);
  var cfg = typeof p.config === 'string' ? JSON.parse(p.config) : p.config;
  var cor = typeof p.correct === 'string' ? JSON.parse(p.correct) : p.correct;
  o.title = cfg.title || o.title;
  o.questions = cfg.questions || o.questions;
  o.correct = cor || o.correct;
  if (cfg.kind === 'poll' || cfg.kind === 'quiz') o.kind = cfg.kind;
  if (o.phase === 'edit') { o.cur = -1; o.qphase = 'idle'; o.revealed = []; }
  writeRoom(r.row, o);
  cacheKill(o.room);
  return { ok: true };
}

function setPhase(p) {
  var r = mustHost(p);
  var o = roomObj(r);
  var ph = String(p.phase);
  if (['edit', 'live', 'end'].indexOf(ph) < 0) throw new Error('phase が不正です');
  o.phase = ph;
  if (ph === 'edit') { o.cur = -1; o.qphase = 'idle'; }
  if (ph === 'live' && o.cur < 0) { o.cur = 0; o.qphase = 'idle'; }
  writeRoom(r.row, o);
  cacheKill(o.room);
  return { ok: true, phase: ph, cur: o.cur, qphase: o.qphase };
}

/** 現在の設問と、その設問の状態を切り替える */
function setQ(p) {
  var r = mustHost(p);
  var o = roomObj(r);
  var cur = (p.cur === undefined || p.cur === null || p.cur === '') ? o.cur : Number(p.cur);
  var qp = String(p.qphase || o.qphase);
  if (cur < 0 || cur >= o.questions.length) throw new Error('設問番号が範囲外です');
  if (['idle', 'voting', 'closed', 'results'].indexOf(qp) < 0) throw new Error('qphase が不正です');
  o.cur = cur;
  o.qphase = qp;
  o.phase = 'live';
  if (qp === 'results' && o.revealed.indexOf(cur) < 0) o.revealed.push(cur);
  writeRoom(r.row, o);
  cacheKill(o.room);
  return { ok: true, cur: o.cur, qphase: o.qphase, revealed: o.revealed };
}

function mustHost(p) {
  var r = findRoom(String(p.room || '').toUpperCase());
  if (!r) throw new Error('部屋が見つかりません');
  if (String(r.v[1]) !== String(p.hostKey || '')) throw new Error('出題者の権限がありません');
  return r;
}

/** 1問ぶんの回答を受け取り、既存の回答にマージする */
function vote(p) {
  var code = String(p.room || '').toUpperCase();
  var r = findRoom(code);
  if (!r) return { ok: false, error: 'notfound' };
  var o = roomObj(r);

  var joining = (p.q === undefined || p.q === null || p.q === '');
  var qi = Number(p.q);
  if (!joining) {
    if (o.phase !== 'live' || o.qphase !== 'voting') return { ok: false, error: 'closed' };
    if (qi !== o.cur) return { ok: false, error: 'notcurrent' };
  }

  var pid = String(p.pid || '');
  var name = String(p.name || '');
  var pick = joining ? null :
    (typeof p.pick === 'string' ? JSON.parse(p.pick || '[]') : (p.pick || []));

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = votes();
    var data = rowsOf(sh, VOTE_COLS.length);
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]) === code && String(data[i][1]) === pid) {
        var ans = JSON.parse(data[i][3] || '{}');
        if (!joining) {
          if (pick && pick.length) ans[qi] = pick; else delete ans[qi];
        }
        sh.getRange(i + 2, 1, 1, VOTE_COLS.length)
          .setValues([[code, pid, name, JSON.stringify(ans), countKeys(ans), new Date()]]);
        return { ok: true, updated: true };
      }
    }
    var fresh = {};
    if (!joining && pick && pick.length) fresh[qi] = pick;
    sh.appendRow([code, pid, name, JSON.stringify(fresh), countKeys(fresh), new Date()]);
    return { ok: true, created: true };
  } finally { lock.releaseLock(); }
}

function countKeys(o) {
  var n = 0;
  for (var k in o) if (o[k] && o[k].length) n++;
  return n;
}

function myVote(p) {
  var code = String(p.room || '').toUpperCase();
  var pid = String(p.pid || '');
  var data = rowsOf(votes(), VOTE_COLS.length);
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === code && String(data[i][1]) === pid) {
      return { ok: true, found: true, answers: JSON.parse(data[i][3] || '{}') };
    }
  }
  return { ok: true, found: false };
}

/** 投票中でも安全に返せる「人数だけ」の情報 */
function status(p) {
  var code = String(p.room || '').toUpperCase();
  var r = findRoom(code);
  if (!r) return { ok: false, error: 'notfound' };
  var o = roomObj(r);
  var data = rowsOf(votes(), VOTE_COLS.length);
  var peers = 0, answered = 0;
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) !== code) continue;
    peers++;
    var a = JSON.parse(data[i][3] || '{}')[o.cur];
    if (a && a.length) answered++;
  }
  return { ok: true, peers: peers, answered: answered, cur: o.cur, qphase: o.qphase };
}

/** 集計。出題者は全問、参加者は発表済みの設問だけ */
function results(p) {
  var code = String(p.room || '').toUpperCase();
  var r = findRoom(code);
  if (!r) return { ok: false, error: 'notfound' };
  var o = roomObj(r);
  var isHost = String(p.hostKey || '') === o.hostKey;
  if (!isHost && !o.revealed.length) return { ok: false, error: 'hidden' };

  var data = rowsOf(votes(), VOTE_COLS.length);
  var list = [];
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) !== code) continue;
    var ans = JSON.parse(data[i][3] || '{}');
    if (!isHost) {                                   // 未発表の設問は落とす
      var keep = {};
      for (var k in ans) if (o.revealed.indexOf(Number(k)) >= 0) keep[k] = ans[k];
      ans = keep;
    }
    list.push({ name: String(data[i][2]), answers: ans });
  }
  var m = isHost
    ? { config: { title: o.title, phase: o.phase, questions: o.questions, cur: o.cur,
                  qphase: o.qphase, revealed: o.revealed, total: o.questions.length, kind: o.kind },
        correct: o.correct }
    : maskForGuest(o);
  return { ok: true, config: m.config, correct: m.correct, votes: list };
}

/**
 * 過去の部屋の状態をまとめて返す。
 * 権限キーが一致した部屋だけを返すので、コードを知っているだけでは覗けません。
 * p.keys = [["ABCD","キー"],["EFGH","キー"], ...] のJSON
 */
function roomsInfo(p) {
  var want = typeof p.keys === 'string' ? JSON.parse(p.keys || '[]') : (p.keys || []);
  if (!want.length) return { ok: true, rooms: [] };
  var map = {};
  for (var i = 0; i < want.length; i++) map[String(want[i][0]).toUpperCase()] = String(want[i][1]);

  var rows = rowsOf(rooms(), ROOM_COLS.length);
  var hit = [], codes = {};
  for (var i = 0; i < rows.length; i++) {
    var code = String(rows[i][0]);
    if (map[code] === undefined || String(rows[i][1]) !== map[code]) continue;
    var o = roomObj({ row: i + 2, v: rows[i] });
    codes[code] = hit.length;
    hit.push({ room: o.room, title: o.title, phase: o.phase, cur: o.cur, qphase: o.qphase,
               questions: o.questions.length, revealed: o.revealed.length, kind: o.kind,
               at: new Date(rows[i][6]).getTime(), peers: 0 });
  }
  if (hit.length) {                                  // 参加人数を数える
    var vs = rowsOf(votes(), VOTE_COLS.length);
    for (var i = 0; i < vs.length; i++) {
      var c = String(vs[i][0]);
      if (codes[c] !== undefined) hit[codes[c]].peers++;
    }
  }
  return { ok: true, rooms: hit };
}

function clearVotes(p) {
  var r = mustHost(p);
  var o = roomObj(r);
  dropVotes(o.room);
  o.revealed = []; o.cur = -1; o.qphase = 'idle'; o.phase = 'edit';
  writeRoom(r.row, o);
  cacheKill(o.room);
  return { ok: true };
}

function deleteRoom(p) {
  var r = mustHost(p);
  var o = roomObj(r);
  dropVotes(o.room);
  rooms().deleteRow(r.row);
  cacheKill(o.room);
  return { ok: true };
}

function dropVotes(code) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = votes();
    var data = rowsOf(sh, VOTE_COLS.length);
    for (var i = data.length - 1; i >= 0; i--) {
      if (String(data[i][0]) === code) sh.deleteRow(i + 2);
    }
  } finally { lock.releaseLock(); }
}

/* ============================================================
   その場投票（sonoba.html）
   準備なしで1問ずつ投票を開く・Q&A を受け付ける
   既存のクイズ（rooms / votes）とは別のシートに保存します
     events  : イベント1つ＝1行。設問の一覧と進行状態を state 列にJSONで持つ
     answers : 回答。イベント×設問×参加者で1行（選び直すと上書き）
     qa      : 参加者からの質問。いいねした人の一覧を likers 列に持つ
   ============================================================ */

const S_EV  = 'events';
const S_ANS = 'answers';
const S_QA  = 'qa';
const EV_COLS  = ['event','hostKey','title','state','updatedAt'];
const ANS_COLS = ['event','poll','pid','value','updatedAt'];
const QA_COLS  = ['event','id','pid','name','text','likers','state','createdAt'];
const EV_TYPES = ['choice','multi','text','scale'];   // ひとつ選ぶ / 複数選ぶ / ことば / 5段階
const EV_MAX_POLLS = 100, EV_MAX_TEXT = 40, EV_MAX_WORDS = 3, EV_MAX_ASK = 200;

function evSheet()  { return sheet(S_EV,  EV_COLS); }
function ansSheet() { return sheet(S_ANS, ANS_COLS); }
function qaSheet()  { return sheet(S_QA,  QA_COLS); }

function findEv(code) {
  var data = rowsOf(evSheet(), EV_COLS.length);
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === code) return { row: i + 2, v: data[i] };
  }
  return null;
}
function evObj(r) {
  var st = {};
  try { st = JSON.parse(r.v[3] || '{}'); } catch (e) {}
  return { event: String(r.v[0]), hostKey: String(r.v[1]), title: String(r.v[2]),
           polls: st.polls || [], cur: st.cur || '', qa: st.qa !== false,
           at: new Date(r.v[4]).getTime() };
}
function evWrite(row, o) {
  evSheet().getRange(row, 1, 1, EV_COLS.length).setValues([[
    o.event, o.hostKey, o.title,
    JSON.stringify({ polls: o.polls, cur: o.cur, qa: o.qa }), new Date()]]);
}
function evMustHost(p) {
  var r = findEv(String(p.event || '').toUpperCase());
  if (!r) throw new Error('イベントが見つかりません');
  if (String(r.v[1]) !== String(p.hostKey || '')) throw new Error('進行役の権限がありません');
  return r;
}
function evKill(code) { try { CacheService.getScriptCache().remove('ev_' + code); } catch (e) {} }
function evParse(v, d) {
  if (typeof v !== 'string') return v === undefined || v === null ? d : v;
  try { return JSON.parse(v); } catch (e) { return d; }
}

/** 参加者に結果を見せてよいか（サーバー側で判定する。画面で隠すだけにしない） */
function evVisible(poll) {
  if (!poll || poll.status === 'draft') return false;
  return poll.show === 'live' ? true : poll.status === 'shown';
}

/** 設問を正規化（不正な値を落とす） */
function evClean(q, i) {
  var type = EV_TYPES.indexOf(q.type) >= 0 ? q.type : 'choice';
  var ch = [];
  if (type === 'choice' || type === 'multi') {
    (q.choices || []).slice(0, 10).forEach(function (c) { ch.push(String(c || '').slice(0, 120)); });
    while (ch.length < 2) ch.push('');
  }
  return {
    id: String(q.id || ('q' + Date.now().toString(36) + i)).slice(0, 24),
    type: type,
    text: String(q.text || '').slice(0, 300),
    choices: ch,
    show: q.show === 'after' ? 'after' : 'live',
    status: ['draft','open','closed','shown'].indexOf(q.status) >= 0 ? q.status : 'draft'
  };
}

function evNewCode() {
  var a = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  for (var t = 0; t < 40; t++) {
    var s = '';
    for (var i = 0; i < 4; i++) s += a.charAt(Math.floor(Math.random() * a.length));
    if (!findEv(s) && !findRoom(s)) return s;     // クイズの部屋コードとも重ならないように
  }
  throw new Error('イベントコードを発行できませんでした');
}

/* ---------- 集計 ---------- */

function evNorm(s) {
  s = String(s || '');
  try { s = s.normalize('NFKC'); } catch (e) {}
  return s.replace(/\s+/g, ' ').trim().toLowerCase();
}

/** answers シートから、指定イベントの回答を設問ごとにまとめる */
function evAnswersOf(code) {
  var data = rowsOf(ansSheet(), ANS_COLS.length);
  var by = {}, pids = {};
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) !== code) continue;
    var q = String(data[i][1]);
    (by[q] = by[q] || []).push(evParse(data[i][3], null));
    pids[String(data[i][2])] = 1;
  }
  return { by: by, peers: Object.keys(pids).length };
}

function evTally(poll, list) {
  list = list || [];
  var res = { n: list.length };
  if (poll.type === 'choice' || poll.type === 'multi') {
    var c = poll.choices.map(function () { return 0; });
    list.forEach(function (v) { (v || []).forEach(function (k) { if (k >= 0 && k < c.length) c[k]++; }); });
    res.counts = c;
  } else if (poll.type === 'scale') {
    var s = [0, 0, 0, 0, 0], sum = 0, n = 0;
    list.forEach(function (v) { var k = Number(v); if (k >= 1 && k <= 5) { s[k - 1]++; sum += k; n++; } });
    res.counts = s; res.avg = n ? Math.round(sum / n * 10) / 10 : 0;
  } else {                                     // ことば：表記ゆれをまとめて数える
    var map = {}, label = {};
    list.forEach(function (v) {
      (v || []).forEach(function (w) {
        var k = evNorm(w); if (!k) return;
        map[k] = (map[k] || 0) + 1;
        if (!label[k]) { var t = String(w); try { t = t.normalize('NFKC'); } catch (e) {} label[k] = t.replace(/\s+/g, ' ').trim(); }
      });
    });
    res.words = Object.keys(map).map(function (k) { return [label[k], map[k]]; })
      .sort(function (a, b) { return b[1] - a[1]; }).slice(0, 80);
  }
  return res;
}

function evQuestions(code, isHost) {
  var data = rowsOf(qaSheet(), QA_COLS.length);
  var out = [];
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) !== code) continue;
    var st = String(data[i][6] || 'open');
    if (!isHost && st === 'hidden') continue;
    out.push({ id: String(data[i][1]), name: String(data[i][3] || ''), text: String(data[i][4]),
               likes: evParse(data[i][5], []).length, state: st,
               at: new Date(data[i][7]).getTime() });
  }
  return out;
}

/* ---------- アクション ---------- */

function evCreate(p) {
  if (!passOk(p)) return { ok: false, error: 'pass' };
  var code = evNewCode();
  var hostKey = Utilities.getUuid();
  var title = String(p.title || 'その場投票').slice(0, 80);
  evSheet().appendRow([code, hostKey, title,
    JSON.stringify({ polls: [], cur: '', qa: true }), new Date()]);
  return { ok: true, event: code, hostKey: hostKey, title: title };
}

/**
 * 状態の取得（3秒ごとに呼ばれる）。
 * 進行役：すべての設問・すべての集計・非表示の質問も返す
 * 参加者：いま開いている設問だけ。集計は「見せてよい」ときだけ。同じ内容を2秒キャッシュ
 */
function evGet(p) {
  var code = String(p.event || '').toUpperCase();
  var isHost = !!p.hostKey;
  var cache = CacheService.getScriptCache();
  if (!isHost) {
    var hit = cache.get('ev_' + code);
    if (hit) return JSON.parse(hit);
  }
  var r = findEv(code);
  if (!r) return { ok: false, error: 'notfound' };
  var o = evObj(r);
  if (isHost && o.hostKey !== p.hostKey) return { ok: false, error: 'auth' };

  var A = evAnswersOf(code);
  var res;
  if (isHost) {
    var counts = {}, results = {};
    o.polls.forEach(function (q) {
      counts[q.id] = (A.by[q.id] || []).length;
      results[q.id] = evTally(q, A.by[q.id]);
    });
    res = { ok: true, event: code, title: o.title, polls: o.polls, cur: o.cur, qa: o.qa,
            counts: counts, results: results, peers: A.peers,
            questions: evQuestions(code, true) };
    return res;
  }
  var cur = null;
  for (var i = 0; i < o.polls.length; i++) if (o.polls[i].id === o.cur) cur = o.polls[i];
  if (cur && cur.status === 'draft') cur = null;
  res = { ok: true, event: code, title: o.title, qa: o.qa,
          poll: cur, count: cur ? (A.by[cur.id] || []).length : 0,
          result: (cur && evVisible(cur)) ? evTally(cur, A.by[cur.id]) : null,
          questions: o.qa ? evQuestions(code, false) : [] };
  cache.put('ev_' + code, JSON.stringify(res), 2);
  return res;
}

/** 進行役が設問の一覧・進行状態・タイトル・Q&Aのオンオフをまとめて保存する */
function evSave(p) {
  var r = evMustHost(p);
  var o = evObj(r);
  var st = evParse(p.state, {});
  if (st.title !== undefined) o.title = String(st.title || 'その場投票').slice(0, 80);
  if (st.polls) o.polls = st.polls.slice(0, EV_MAX_POLLS).map(evClean);
  if (st.cur !== undefined) o.cur = String(st.cur || '');
  if (st.qa !== undefined) o.qa = !!st.qa;
  // 同時に「受付中」にできるのは、いま映している1問だけ
  o.polls.forEach(function (q) { if (q.status === 'open' && q.id !== o.cur) q.status = 'closed'; });
  evWrite(r.row, o);
  evKill(o.event);
  return { ok: true };
}

function evAnswer(p) {
  var code = String(p.event || '').toUpperCase();
  var r = findEv(code);
  if (!r) return { ok: false, error: 'notfound' };
  var o = evObj(r);
  var qid = String(p.poll || '');
  var q = null;
  for (var i = 0; i < o.polls.length; i++) if (o.polls[i].id === qid) q = o.polls[i];
  if (!q || o.cur !== qid || q.status !== 'open') return { ok: false, error: 'closed' };

  var v = evParse(p.value, null), val = null;
  if (q.type === 'choice' || q.type === 'multi') {
    var seen = {}, arr = [];
    (Array.isArray(v) ? v : []).forEach(function (k) {
      k = Number(k); if (k >= 0 && k < q.choices.length && !seen[k]) { seen[k] = 1; arr.push(k); }
    });
    if (q.type === 'choice') arr = arr.slice(0, 1);
    val = arr.length ? arr : null;
  } else if (q.type === 'scale') {
    var n = Number(v); val = (n >= 1 && n <= 5) ? Math.round(n) : null;
  } else {
    var ws = (Array.isArray(v) ? v : []).map(function (w) { return String(w || '').trim().slice(0, EV_MAX_TEXT); })
      .filter(function (w) { return w; }).slice(0, EV_MAX_WORDS);
    val = ws.length ? ws : null;
  }
  var pid = String(p.pid || '').slice(0, 40);
  if (!pid) return { ok: false, error: 'pid がありません' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ansSheet();
    var data = rowsOf(sh, ANS_COLS.length);
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]) === code && String(data[i][1]) === qid && String(data[i][2]) === pid) {
        if (val === null) sh.deleteRow(i + 2);           // 取り消し
        else sh.getRange(i + 2, 1, 1, ANS_COLS.length)
          .setValues([[code, qid, pid, JSON.stringify(val), new Date()]]);
        return { ok: true, value: val };
      }
    }
    if (val !== null) sh.appendRow([code, qid, pid, JSON.stringify(val), new Date()]);
    return { ok: true, value: val };
  } finally { lock.releaseLock(); }
}

function evAsk(p) {
  var code = String(p.event || '').toUpperCase();
  var r = findEv(code);
  if (!r) return { ok: false, error: 'notfound' };
  if (!evObj(r).qa) return { ok: false, error: 'closed' };
  var text = String(p.text || '').trim().slice(0, EV_MAX_ASK);
  if (!text) return { ok: false, error: '質問が空です' };
  var id = 'a' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36);
  qaSheet().appendRow([code, id, String(p.pid || '').slice(0, 40),
    String(p.name || '').trim().slice(0, 20), text, '[]', 'open', new Date()]);
  evKill(code);
  return { ok: true, id: id };
}

function evLike(p) {
  var code = String(p.event || '').toUpperCase();
  var pid = String(p.pid || '');
  if (!pid) return { ok: false, error: 'pid がありません' };
  var on = String(p.on) !== '0' && p.on !== false;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = qaSheet();
    var data = rowsOf(sh, QA_COLS.length);
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]) !== code || String(data[i][1]) !== String(p.id)) continue;
      var ls = evParse(data[i][5], []).filter(function (x) { return x !== pid; });
      if (on) ls.push(pid);
      sh.getRange(i + 2, 6).setValues([[JSON.stringify(ls)]]);
      evKill(code);
      return { ok: true, likes: ls.length };
    }
    return { ok: false, error: 'notfound' };
  } finally { lock.releaseLock(); }
}

/** 質問の状態を変える：open（受付）/ pin（取り上げ中）/ done（回答済み）/ hidden（非表示）/ delete */
function evQa(p) {
  var r = evMustHost(p);
  var code = String(r.v[0]);
  var st = String(p.state || '');
  if (['open','pin','done','hidden','delete'].indexOf(st) < 0) throw new Error('state が不正です');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = qaSheet();
    var data = rowsOf(sh, QA_COLS.length);
    for (var i = data.length - 1; i >= 0; i--) {
      if (String(data[i][0]) !== code) continue;
      // 取り上げ中は1件だけ
      if (st === 'pin' && String(data[i][6]) === 'pin' && String(data[i][1]) !== String(p.id))
        sh.getRange(i + 2, 7).setValues([['open']]);
      if (String(data[i][1]) === String(p.id)) {
        if (st === 'delete') sh.deleteRow(i + 2);
        else sh.getRange(i + 2, 7).setValues([[st]]);
      }
    }
  } finally { lock.releaseLock(); }
  evKill(code);
  return { ok: true };
}

/** 進行役の端末に控えてあるイベントの一覧（権限キーが一致したものだけ） */
function evList(p) {
  var want = evParse(p.keys, []);
  if (!want.length) return { ok: true, events: [] };
  var map = {};
  want.forEach(function (w) { map[String(w[0]).toUpperCase()] = String(w[1]); });
  var rows = rowsOf(evSheet(), EV_COLS.length), out = [];
  for (var i = 0; i < rows.length; i++) {
    var c = String(rows[i][0]);
    if (map[c] === undefined || String(rows[i][1]) !== map[c]) continue;
    var o = evObj({ row: i + 2, v: rows[i] });
    out.push({ event: c, title: o.title, polls: o.polls.length, at: o.at });
  }
  return { ok: true, events: out };
}

function evDelete(p) {
  var r = evMustHost(p);
  var code = String(r.v[0]);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    [ansSheet(), qaSheet()].forEach(function (sh) {
      var data = rowsOf(sh, 1);
      for (var i = data.length - 1; i >= 0; i--) if (String(data[i][0]) === code) sh.deleteRow(i + 2);
    });
    evSheet().deleteRow(r.row);
  } finally { lock.releaseLock(); }
  evKill(code);
  return { ok: true };
}

/* ===================== 動作確認用 ===================== */

function setup() {
  rooms(); votes(); evSheet(); ansSheet(); qaSheet();
  Logger.log('シートを準備しました: ' + book().getUrl());
}
