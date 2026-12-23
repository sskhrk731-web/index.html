/**
 * Study Shuffle — 成績記録・ランキング・称号管理用 Google Apps Script
 *
 * 【セットアップ手順】
 * 1. 問題用Googleスプレッドシートを開く
 * 2. メニュー「拡張機能」→「Apps Script」を開く
 * 3. このファイルの中身をすべて貼り付けて保存
 * 4. 右上「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *    - 次のユーザーとして実行：自分
 *    - アクセスできるユーザー：全員
 * 5. 発行されたウェブアプリURL（https://script.google.com/macros/s/.../exec）を
 *    index.html の const API = '...'; に設定
 *
 * ※ 初回アクセス時に「プレイヤー」「成績ログ」の2シートが自動作成されます。
 * ※ 管理者から上位報酬の特別称号を付与したい場合は、
 *    「プレイヤー」シートの「付与称号」列（I列）に称号名を入力してください（カンマ区切りで複数可）。
 */

const SPREADSHEET_ID = '1DzSoyWmDpynRQEofMAZoDOwF-1lcZqK9Rh-cMxHIzA4';
const SHEET_PLAYERS = 'プレイヤー';
const SHEET_LOGS = '成績ログ';
const COOLDOWN_MS = 10000;
const TZ = 'Asia/Tokyo';

const PLAYER_HEADERS = [
  'ID', 'ニックネーム', '累計ポイント', '累計正解数', '累計問題数',
  '挑戦回数', '全問正解回数', '選択称号', '付与称号', '登録日時', '更新日時', '最終送信ms'
];
const LOG_HEADERS = [
  '日時', '年月', 'ID', 'ニックネーム', '学年', '正解数', '問題数', '制限時間', '獲得ポイント'
];

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = p.action || 'ranking';
    const id = normId_(p.id || '');
    const state = loadState_();

    if (action === 'me') {
      if (!id || !state.byId[id]) {
        return jsonOut_({ ok: false, error: 'ひみつコードが見つかりませんでした' });
      }
      return jsonOut_({ ok: true, month: state.month, me: buildMe_(id, state) });
    }

    return jsonOut_({
      ok: true,
      month: state.month,
      totalRanking: formatRanking_(state.totalList, id, 50, false),
      monthlyRanking: formatRanking_(state.monthlyList, id, 50, true),
      me: (id && state.byId[id]) ? buildMe_(id, state) : null
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'サーバーエラー: ' + err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';

    if (action === 'register') return jsonOut_(handleRegister_(body));
    if (action === 'submit') return jsonOut_(handleSubmit_(body));
    if (action === 'setTitle') return jsonOut_(handleSetTitle_(body));
    if (action === 'rename') return jsonOut_(handleRename_(body));

    return jsonOut_({ ok: false, error: '不明な操作です' });
  } catch (err) {
    return jsonOut_({ ok: false, error: '処理に失敗しました: ' + err.message });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function handleRegister_(body) {
  const name = sanitizeName_(body.name);
  if (!name) return { ok: false, error: 'ニックネームを1〜16文字で入力してください' };

  const ps = ensureSheet_(SHEET_PLAYERS, PLAYER_HEADERS);
  ensureSheet_(SHEET_LOGS, LOG_HEADERS);

  const existing = new Set();
  const lastRow = ps.getLastRow();
  if (lastRow >= 2) {
    ps.getRange(2, 1, lastRow - 1, 1).getValues().forEach(r => existing.add(String(r[0]).trim()));
  }
  const id = generateId_(existing);
  const nowStr = formatDate_(new Date());

  ps.appendRow([id, name, 0, 0, 0, 0, 0, '', '', nowStr, nowStr, 0]);
  SpreadsheetApp.flush();

  const state = loadState_();
  return { ok: true, month: state.month, me: buildMe_(id, state) };
}

function handleRename_(body) {
  const id = normId_(body.id);
  const name = sanitizeName_(body.name);
  if (!id) return { ok: false, error: 'IDが指定されていません' };
  if (!name) return { ok: false, error: 'ニックネームを1〜16文字で入力してください' };

  const ps = ensureSheet_(SHEET_PLAYERS, PLAYER_HEADERS);
  const rowIdx = findPlayerRow_(ps, id);
  if (rowIdx < 0) return { ok: false, error: 'プレイヤーが見つかりません' };

  const nowStr = formatDate_(new Date());
  ps.getRange(rowIdx, 2).setValue(name);
  ps.getRange(rowIdx, 11).setValue(nowStr);
  SpreadsheetApp.flush();

  const state = loadState_();
  return { ok: true, month: state.month, me: buildMe_(id, state) };
}

function handleSetTitle_(body) {
  const id = normId_(body.id);
  const title = String(body.title || '').trim();
  if (!id) return { ok: false, error: 'IDが指定されていません' };

  const stateBefore = loadState_();
  const meBefore = buildMe_(id, stateBefore);
  if (!meBefore) return { ok: false, error: 'プレイヤーが見つかりません' };
  if (title && meBefore.titles.indexOf(title) === -1) {
    return { ok: false, error: '未獲得の称号は選択できません' };
  }

  const ps = ensureSheet_(SHEET_PLAYERS, PLAYER_HEADERS);
  const rowIdx = findPlayerRow_(ps, id);
  ps.getRange(rowIdx, 8).setValue(title);
  ps.getRange(rowIdx, 11).setValue(formatDate_(new Date()));
  SpreadsheetApp.flush();

  const state = loadState_();
  return { ok: true, month: state.month, me: buildMe_(id, state) };
}

function handleSubmit_(body) {
  const id = normId_(body.id);
  const total = Math.floor(Number(body.total));
  const correct = Math.floor(Number(body.correct));
  const limit = Math.floor(Number(body.limit) || 0);
  const grade = String(body.grade || '全学年').trim().slice(0, 10) || '全学年';

  if (!id) return { ok: false, error: 'IDが指定されていません' };
  if (!(total >= 1 && total <= 10) || !(correct >= 0 && correct <= total)) {
    return { ok: false, error: '不正なスコアデータです' };
  }
  const validLimit = [0, 10, 20, 30].indexOf(limit) >= 0 ? limit : 0;

  const ps = ensureSheet_(SHEET_PLAYERS, PLAYER_HEADERS);
  const ls = ensureSheet_(SHEET_LOGS, LOG_HEADERS);
  const rowIdx = findPlayerRow_(ps, id);
  if (rowIdx < 0) return { ok: false, error: 'プレイヤーが見つかりません' };

  const row = ps.getRange(rowIdx, 1, 1, PLAYER_HEADERS.length).getValues()[0];
  const now = new Date();
  const nowMs = now.getTime();
  const lastMs = Number(row[11] || 0);
  if (lastMs && (nowMs - lastMs) < COOLDOWN_MS) {
    return { ok: false, error: '少し時間をあけてから記録してください' };
  }

  const stateBefore = loadState_();
  const beforeTitles = new Set((buildMe_(id, stateBefore) || { titles: [] }).titles);

  // サーバー側でポイントを再計算（改ざん防止）
  const base = correct * 10;
  const timeBonus = validLimit === 10 ? correct * 3 : (validLimit === 20 ? correct * 2 : (validLimit === 30 ? correct : 0));
  const isPerfect = (total >= 5 && correct === total);
  const perfectBonus = isPerfect ? 20 : 0;
  const gained = base + timeBonus + perfectBonus;

  const nowStr = formatDate_(now);
  const monthStr = Utilities.formatDate(now, TZ, 'yyyy-MM');

  const newPoints = Number(row[2] || 0) + gained;
  const newCorrect = Number(row[3] || 0) + correct;
  const newTotal = Number(row[4] || 0) + total;
  const newPlays = Number(row[5] || 0) + 1;
  const newPerfects = Number(row[6] || 0) + (isPerfect ? 1 : 0);

  ps.getRange(rowIdx, 3, 1, 5).setValues([[newPoints, newCorrect, newTotal, newPlays, newPerfects]]);
  ps.getRange(rowIdx, 11, 1, 2).setValues([[nowStr, nowMs]]);
  ls.appendRow([nowStr, "'" + monthStr, id, row[1], grade, correct, total, validLimit, gained]);
  SpreadsheetApp.flush();

  const stateAfter = loadState_();
  const meAfter = buildMe_(id, stateAfter);
  const newTitles = meAfter.titles.filter(t => !beforeTitles.has(t));

  return {
    ok: true,
    month: stateAfter.month,
    gained: gained,
    newTitles: newTitles,
    me: meAfter
  };
}

function loadState_() {
  const ps = ensureSheet_(SHEET_PLAYERS, PLAYER_HEADERS);
  const ls = ensureSheet_(SHEET_LOGS, LOG_HEADERS);
  const month = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');

  const byId = {};
  const pLast = ps.getLastRow();
  if (pLast >= 2) {
    const rows = ps.getRange(2, 1, pLast - 1, PLAYER_HEADERS.length).getValues();
    rows.forEach(r => {
      const id = String(r[0] || '').trim();
      if (!id) return;
      byId[id] = {
        id: id,
        name: String(r[1] || 'ななし'),
        points: Number(r[2] || 0),
        correct: Number(r[3] || 0),
        total: Number(r[4] || 0),
        plays: Number(r[5] || 0),
        perfects: Number(r[6] || 0),
        selectedTitle: String(r[7] || '').trim(),
        adminTitles: splitTitles_(r[8]),
        monthlyPoints: 0,
        monthlyCorrect: 0,
        monthlyTotal: 0,
        monthlyPlays: 0
      };
    });
  }

  const lLast = ls.getLastRow();
  if (lLast >= 2) {
    const lRows = ls.getRange(2, 1, lLast - 1, LOG_HEADERS.length).getValues();
    lRows.forEach(r => {
      const m = (r[1] instanceof Date)
        ? Utilities.formatDate(r[1], TZ, 'yyyy-MM')
        : String(r[1] || '').trim();
      if (m !== month) return;
      const id = String(r[2] || '').trim();
      const pl = byId[id];
      if (!pl) return;
      pl.monthlyCorrect += Number(r[5] || 0);
      pl.monthlyTotal += Number(r[6] || 0);
      pl.monthlyPoints += Number(r[8] || 0);
      pl.monthlyPlays += 1;
    });
  }

  const allPlayers = Object.keys(byId).map(k => byId[k]);

  const totalList = allPlayers
    .filter(p => p.points > 0 || p.plays > 0)
    .sort((a, b) => (b.points - a.points) || (b.correct - a.correct) || (a.plays - b.plays));
  const totalRankMap = {};
  totalList.forEach((p, idx) => { totalRankMap[p.id] = idx + 1; });

  const monthlyList = allPlayers
    .filter(p => p.monthlyPoints > 0 || p.monthlyPlays > 0)
    .sort((a, b) => (b.monthlyPoints - a.monthlyPoints) || (b.monthlyCorrect - a.monthlyCorrect) || (a.monthlyPlays - b.monthlyPlays));
  const monthlyRankMap = {};
  monthlyList.forEach((p, idx) => { monthlyRankMap[p.id] = idx + 1; });

  // 各プレイヤーの称号一覧と表示称号を確定
  allPlayers.forEach(p => {
    const tr = totalRankMap[p.id] || 0;
    const mr = monthlyRankMap[p.id] || 0;
    const rankTitles = [];
    if (tr === 1) rankTitles.push('👑 総合チャンピオン');
    else if (tr === 2) rankTitles.push('🥈 総合2位');
    else if (tr === 3) rankTitles.push('🥉 総合3位');
    if (mr === 1) rankTitles.push('🔥 今月チャンピオン');
    else if (mr === 2) rankTitles.push('⚡ 今月2位');
    else if (mr === 3) rankTitles.push('✨ 今月3位');

    const mile = [];
    if (p.points >= 2000) mile.push('🏆 レジェンド');
    if (p.points >= 1000) mile.push('🎓 知識の賢者');
    if (p.points >= 500) mile.push('🔥 勉強マスター');
    if (p.points >= 200) mile.push('✏️ クイズチャレンジャー');
    if (p.points >= 50) mile.push('📖 コツコツ学習家');
    if (p.perfects >= 5) mile.push('🌟 パーフェクト職人');
    if (p.perfects >= 1) mile.push('💯 パーフェクト達成');
    if (p.plays >= 1) mile.push('🌱 はじめの一歩');

    const merged = [];
    p.adminTitles.concat(rankTitles, mile).forEach(t => {
      if (t && merged.indexOf(t) === -1) merged.push(t);
    });
    p.titles = merged;
    p.rankTitles = rankTitles;
    p.totalRank = tr;
    p.monthlyRank = mr;
    p.displayTitle = (p.selectedTitle && merged.indexOf(p.selectedTitle) >= 0)
      ? p.selectedTitle
      : (merged[0] || '');
    p.isSpecialTitle = p.adminTitles.indexOf(p.displayTitle) >= 0;
  });

  return { month, byId, totalList, monthlyList };
}

function buildMe_(id, state) {
  const p = state.byId[id];
  if (!p) return null;
  return {
    id: p.id,
    name: p.name,
    points: p.points,
    correct: p.correct,
    total: p.total,
    plays: p.plays,
    perfects: p.perfects,
    monthlyPoints: p.monthlyPoints,
    monthlyPlays: p.monthlyPlays,
    totalRank: p.totalRank,
    monthlyRank: p.monthlyRank,
    title: p.displayTitle,
    selectedTitle: p.selectedTitle,
    titles: p.titles,
    adminTitles: p.adminTitles,
    isSpecialTitle: p.isSpecialTitle
  };
}

function formatRanking_(list, myId, limit, isMonthly) {
  return list.slice(0, limit).map((p, idx) => ({
    rank: idx + 1,
    name: p.name,
    title: p.displayTitle,
    isSpecialTitle: p.isSpecialTitle,
    points: isMonthly ? p.monthlyPoints : p.points,
    correct: isMonthly ? p.monthlyCorrect : p.correct,
    total: isMonthly ? p.monthlyTotal : p.total,
    plays: isMonthly ? p.monthlyPlays : p.plays,
    isMe: myId ? p.id === myId : false
  }));
}

function ensureSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  }
  return sh;
}

function findPlayerRow_(ps, id) {
  const lastRow = ps.getLastRow();
  if (lastRow < 2) return -1;
  const ids = ps.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === id) return i + 2;
  }
  return -1;
}

function generateId_(existing) {
  const chars = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  for (let tries = 0; tries < 50; tries++) {
    let s = 'SS-';
    for (let i = 0; i < 4; i++) s += chars[Math.floor(Math.random() * chars.length)];
    s += '-';
    for (let i = 0; i < 4; i++) s += chars[Math.floor(Math.random() * chars.length)];
    if (!existing.has(s)) return s;
  }
  return 'SS-' + Date.now().toString(36).toUpperCase();
}

function normId_(s) {
  return String(s || '').trim().toUpperCase().replace(/[^A-Z0-9-]/g, '');
}

function sanitizeName_(s) {
  const t = String(s || '').replace(/[\r\n\t]/g, ' ').trim().replace(/^[=+\-@]+/, '').trim();
  return (t.length >= 1 && t.length <= 16) ? t : '';
}

function splitTitles_(val) {
  return String(val || '').split(/[,、\n]/).map(s => s.trim()).filter(Boolean);
}

function formatDate_(d) {
  return Utilities.formatDate(d, TZ, 'yyyy/MM/dd HH:mm:ss');
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
