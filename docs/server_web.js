window.__KK_SERVER__ = function (ENV) {
var SpreadsheetApp = ENV.SpreadsheetApp, LockService = ENV.LockService, CacheService = ENV.CacheService,
    PropertiesService = ENV.PropertiesService, Utilities = ENV.Utilities, Session = ENV.Session;
function _studentObjFromRow_(ss, r){
  const masterCsv = String(r[16] || '').trim();
  const classId = r[2];
  const stats = _computeStudentStats_(ss, r[0]);
  return {
    studentId: r[0],
    nickname: r[1],
    classId: classId,
    className: _classNameFromId_(ss, classId),
    level: r[4],
    exp: r[5],
    coins: r[6],
    stars: r[7],
    currentStageId: r[8],
    streakDays: Number(r[11]) || 0,
    wpm: stats.wpm,
    accuracy: stats.accuracy,
    clearedStages: stats.clearedStages,
    title: _titleFromLevel_(r[4]),
    masterMode: Number(r[15]) === 1,
    masterClearedStages: masterCsv ? masterCsv.split(',').filter(x => x) : [],
    gameCleared: (r[17] === true || String(r[17]).toLowerCase() === 'true'),
    owned: _csv_(r[18]),
    cosmetics: _cosOf_(r[19]),
    totalChars: Number(r[20]) || 0,
    enStageId: String(r[24] || ''),
    enGameCleared: (r[25] === true || String(r[25]).toLowerCase() === 'true'),
  };
}

function _classNameFromId_(ss, classId) {
  if (!classId) return '';
  const sheet = ss.getSheetByName('クラス');
  if (!sheet) return '';
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (_safeStr(data[i][0]) === _safeStr(classId)) return _safeStr(data[i][1]);
  }
  return '';
}

function _computeStudentStats_(ss, studentId) {
  const out = { wpm: 0, accuracy: 0, clearedStages: 0 };
  const sheet = ss.getSheetByName('進捗');
  if (!sheet) return out;
  const data = sheet.getDataRange().getValues();
  let wpmSum = 0, accSum = 0, n = 0, cleared = 0;
  for (let i = 1; i < data.length; i++) {
    if (_safeStr(data[i][0]) !== _safeStr(studentId)) continue;
    wpmSum += Number(data[i][3]) || 0;   // bestWpm
    accSum += Number(data[i][4]) || 0;   // bestAccuracy
    n++;
    if (String(data[i][8]) === 'cleared') cleared++;
  }
  if (n > 0) {
    out.wpm = Math.round(wpmSum / n);
    out.accuracy = Math.round(accSum / n);
  }
  out.clearedStages = cleared;
  return out;
}

function _titleFromLevel_(level) {
  const lv = Number(level) || 1;
  if (lv >= 40) return 'でんせつの けんし';
  if (lv >= 30) return 'たつじん けんし';
  if (lv >= 20) return 'いちにんまえ けんし';
  if (lv >= 10) return 'みならい けんし';
  return 'かけだし けんし';
}

function apiSavePlayLog(studentId, stageId, result) {
 return _withLock_(function(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('プレイログ');
  const progressSheet = ss.getSheetByName('進捗');
  const studentSheet = ss.getSheetByName('児童');
  if (!logSheet || !progressSheet) return { ok: false, message: '初期設定が未完了です' };

  const now = new Date();
  const logId = 'log-' + now.getTime();
  logSheet.appendRow([
    logId, studentId, stageId, now,
    result.durationSec || 0,
    result.wpm || 0, result.accuracy || 0, result.missCount || 0,
    result.missedKeys || '', result.stars || 0, result.cleared || false
  ]);

  const data = progressSheet.getDataRange().getValues();
  let foundRow = -1;
  for (let i = 1; i < data.length; i++) {
    if (_safeStr(data[i][0]) === _safeStr(studentId) && _safeStr(data[i][1]) === _safeStr(stageId)) { foundRow = i; break; }
  }
  const wasCleared = foundRow >= 0 && String(data[foundRow][8]) === 'cleared';
  const isFirstClear = !!result.cleared && !wasCleared && !result.master;
  const prevBestWpm = foundRow >= 0 ? (Number(data[foundRow][3]) || 0) : -1;
  const curWpm = Math.max(0, Math.min(300, Number(result.wpm) || 0));
  const newBestWpm = !!result.cleared && prevBestWpm >= 0 && curWpm > prevBestWpm;
  let kkGain = 0, kkFresh = [], kkTotal = 0, kkOwned = [];

  if (foundRow < 0) {
    progressSheet.appendRow([
      studentId, stageId, result.stars || 0,
      result.wpm || 0, result.accuracy || 0,
      1, result.cleared ? now : '', now, result.cleared ? 'cleared' : 'unlocked'
    ]);
  } else {
    const row = foundRow + 1;
    const cur = data[foundRow];
    progressSheet.getRange(row, 3).setValue(Math.max(cur[2] || 0, result.stars || 0));
    progressSheet.getRange(row, 4).setValue(Math.max(cur[3] || 0, result.wpm || 0));
    progressSheet.getRange(row, 5).setValue(Math.max(cur[4] || 0, result.accuracy || 0));
    progressSheet.getRange(row, 6).setValue((cur[5] || 0) + 1);
    if (!cur[6] && result.cleared) progressSheet.getRange(row, 7).setValue(now);
    progressSheet.getRange(row, 8).setValue(now);
    if (result.cleared) progressSheet.getRange(row, 9).setValue('cleared');
  }

  let user = null;
  if (studentSheet) {
    ensureStudentSheetColumns_(studentSheet);
    const sd = studentSheet.getDataRange().getValues();
    for (let i = 1; i < sd.length; i++) {
      if (_safeStr(sd[i][0]) === _safeStr(studentId)) {
        const row = i + 1;
        if (result.cleared && result.nextStageId) {
          const isEn = /^eng-/.test(String(result.nextStageId));
          const col = isEn ? 25 : 9;
          const curId = String(sd[i][col - 1] || '');
          if (!curId || (isEn !== /^eng-/.test(curId)) || _stageNum_(result.nextStageId) > _stageNum_(curId)) {
            studentSheet.getRange(row, col).setValue(result.nextStageId);
          }
        }
        let exp   = Number(sd[i][5]) || 0;
        let coins = Number(sd[i][6]) || 0;
        if (isFirstClear) {
          exp   += _expForStars_(result.stars);
          coins += _coinsForStars_(result.stars);
        }
        const level = _levelFromExp_(exp);
        const totalStars = _sumBestStars_(ss, studentId);
        studentSheet.getRange(row, 5).setValue(level);
        studentSheet.getRange(row, 6).setValue(exp);
        studentSheet.getRange(row, 7).setValue(coins);
        studentSheet.getRange(row, 8).setValue(totalStars);
        let gameCleared = (sd[i][17] === true || String(sd[i][17]).toLowerCase() === 'true');
        let enCleared = (sd[i][25] === true || String(sd[i][25]).toLowerCase() === 'true');
        if (result.gameCleared) {
          if (/^eng-/.test(String(stageId))) { enCleared = true; studentSheet.getRange(row, 26).setValue(true); }
          else { gameCleared = true; studentSheet.getRange(row, 18).setValue(true); }
        }
        studentSheet.getRange(row, 13).setValue(now); // lastLogin
        const rr = studentSheet.getRange(row, 1, 1, 24).getValues()[0];
        kkGain = (result.cleared && !isFirstClear && !result.master ? 1 : 0) + (newBestWpm ? 3 : 0);
        _addBonusCoins_(studentSheet, row, rr, kkGain);
        const kc = _addChars_(studentSheet, row, rr, result.typedChars);
        kkFresh = kc.fresh; kkTotal = kc.total; kkOwned = _csv_(rr[18]);
        coins = Number(rr[6]) || 0;
        user = { level: level, exp: exp, coins: coins, stars: totalStars, gameCleared: (/^eng-/.test(String(stageId)) ? enCleared : gameCleared), totalChars: kkTotal, owned: kkOwned };
        break;
      }
    }
  }
  const out = { ok: true, stats: _computeStudentStats_(ss, studentId) };
  if (user) out.user = user;
  out.selfBest = { first: prevBestWpm < 0, prevWpm: Math.max(0, prevBestWpm), wpm: curWpm, newWpm: newBestWpm, coins: newBestWpm ? 3 : 0 };
  out.coinsGained = kkGain + kkFresh.reduce(function(s, m){ return s + m.coins; }, 0);
  out.milestones = kkFresh;
  return out;
 });
}

function apiSetCurrentStage(studentId, stageId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('児童');
  if (!sheet) return { ok:false, message:'児童シートが ありません' };
  if (!studentId || !stageId) return { ok:false, message:'studentId と stageId が 必要' };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === studentId) {
      ensureStudentSheetColumns_(sheet);
      sheet.getRange(i + 1, /^eng-/.test(String(stageId)) ? 25 : 9).setValue(stageId);
      sheet.getRange(i + 1, 13).setValue(new Date()); // lastLogin
      return { ok:true };
    }
  }
  return { ok:false, message:'児童ID「'+studentId+'」が ありません' };
}


function _safeStr(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    try {
      return Utilities.formatDate(v, Session.getScriptTimeZone() || 'Asia/Tokyo', 'M-d');
    } catch (e) {
      return v.toISOString();
    }
  }
  return String(v);
}

function _studentTextCols_(sheet) {
  if (!sheet) return;
  sheet.getRange('A:D').setNumberFormat('@');
  sheet.getRange('O:O').setNumberFormat('@');
}


function _stageNum_(id){
  const m = String(id || '').match(/(\d+)/);
  return m ? parseInt(m[1], 10) : 0;
}

function _withLock_(fn){
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch(e){ /* 取れなくても 続行する */ }
  try { return fn(); } finally { try { lock.releaseLock(); } catch(e){} }
}

function _expForStars_(stars){ return 20 + (Number(stars) || 0) * 10; }   // ★1=30 / ★2=40 / ★3=50
function _coinsForStars_(stars){ return (Number(stars) || 0) * 5; }       // ★3=15
function _levelFromExp_(exp){ return Math.floor((Number(exp) || 0) / 100) + 1; } // 100EXPで1レベル

function _sumBestStars_(ss, studentId){
  const sheet = ss.getSheetByName('進捗');
  if (!sheet) return 0;
  const d = sheet.getDataRange().getValues();
  let sum = 0;
  for (let i = 1; i < d.length; i++){
    if (_safeStr(d[i][0]) === _safeStr(studentId) && String(d[i][8]) === 'cleared'){
      sum += Number(d[i][2]) || 0;
    }
  }
  return sum;
}

function sha256_(str) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str);
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}


function setupSettingsSheet_() {}
function setupStudentSheet_() {
  const sheet = createSheetIfNotExists_('児童', [
    'studentId', 'nickname', 'classId', 'pinHash',
    'level', 'exp', 'coins', 'stars',
    'currentStageId', 'equipped', 'pet', 'streakDays',
    'lastLogin', 'createdAt', 'plainPin'
  ]);
  sheet.getRange('A:D').setNumberFormat('@');
  sheet.getRange('I:I').setNumberFormat('@');
  sheet.getRange('O:O').setNumberFormat('@');
  ensureStudentSheetColumns_(sheet);
  if (sheet.getLastRow() <= 1){
    sheet.appendRow([
      's001', 'テストきし', 'home', sha256_('0000'),
      1, 0, 0, 0, 'stg-001', '', '', 0,
      new Date(), new Date(), '', 0, '', false
    ]);
  }
  formatSheet_(sheet, '#dcfce7');
}

function ensureStudentSheetColumns_(sheet) {
  if (!sheet) sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('児童');
  if (!sheet) return;
  const h15 = String(sheet.getRange(1, 15).getValue() || '').trim();
  if (!h15 || h15 !== 'plainPin'){
    sheet.getRange(1, 15).setValue('plainPin');
    sheet.getRange('O:O').setNumberFormat('@');
  }
  const h16 = String(sheet.getRange(1, 16).getValue() || '').trim();
  if (!h16 || h16 !== 'masterMode'){
    sheet.getRange(1, 16).setValue('masterMode');
  }
  const h17 = String(sheet.getRange(1, 17).getValue() || '').trim();
  if (!h17 || h17 !== 'masterClearedStages'){
    sheet.getRange(1, 17).setValue('masterClearedStages');
    sheet.getRange('Q:Q').setNumberFormat('@');
  }
  const h18 = String(sheet.getRange(1, 18).getValue() || '').trim();
  if (!h18 || h18 !== 'gameCleared'){
    sheet.getRange(1, 18).setValue('gameCleared');
  }
  const NEWH = ['owned', 'cosmetics', 'totalChars', 'milestones', 'bonusCoins', 'spentCoins'];
  const cur = sheet.getRange(1, 19, 1, 6).getValues()[0];
  if (NEWH.some(function(h, i){ return String(cur[i] || '').trim() !== h; })){
    sheet.getRange(1, 19, 1, 6).setValues([NEWH]);
    sheet.getRange('S:T').setNumberFormat('@');
    sheet.getRange('V:V').setNumberFormat('@');
  }
  const ENH = ['enStageId', 'enGameCleared'];
  const cur2 = sheet.getRange(1, 25, 1, 2).getValues()[0];
  if (ENH.some(function(h, i){ return String(cur2[i] || '').trim() !== h; })){
    sheet.getRange(1, 25, 1, 2).setValues([ENH]);
    sheet.getRange('Y:Y').setNumberFormat('@');
  }
}

function apiSetMasterMode(studentId, flag) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('児童');
  if (!sheet) return { ok:false, message:'児童シートがありません' };
  ensureStudentSheetColumns_(sheet);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === studentId) {
      sheet.getRange(i + 1, 16).setValue(flag ? 1 : 0);
      return { ok:true };
    }
  }
  return { ok:false, message:'児童ID「'+studentId+'」が ありません' };
}

function apiAddMasterClear(studentId, stageId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('児童');
  if (!sheet) return { ok:false, message:'児童シートがありません' };
  ensureStudentSheetColumns_(sheet);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === studentId) {
      const cur = String(data[i][16] || '').trim();
      const list = cur ? cur.split(',').filter(x => x) : [];
      if (!list.includes(stageId)){
        list.push(stageId);
        sheet.getRange(i + 1, 17).setValue(list.join(','));
      }
      return { ok:true };
    }
  }
  return { ok:false, message:'児童ID「'+studentId+'」が ありません' };
}

function setupWorldDefinitionSheet_() {}
function setupStageDefinitionSheet_() {}
function setupWordMasterSheet_() {}
function setupProgressSheet_() {
  const sheet = createSheetIfNotExists_('進捗', [
    'studentId', 'stageId', 'stars', 'bestWpm', 'bestAccuracy',
    'playCount', 'firstClearAt', 'lastPlayAt', 'status'
  ]);
  formatSheet_(sheet, '#fed7aa');
}

function setupPlayLogSheet_() {
  const sheet = createSheetIfNotExists_('プレイログ', [
    'logId', 'studentId', 'stageId', 'playedAt', 'durationSec',
    'wpm', 'accuracy', 'missCount', 'missedKeys', 'stars', 'cleared'
  ]);
  formatSheet_(sheet, '#fecaca');
}

function createSheetIfNotExists_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sheet;
}

function formatSheet_(sheet, color) {
  const headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn() || 1);
  headerRange.setBackground(color || '#e5e7eb');
  headerRange.setFontWeight('bold');
  headerRange.setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, sheet.getLastColumn() || 1);
}

function deleteSheet1IfEmpty_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet1 = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0) {
    ss.deleteSheet(sheet1);
  }
}


const KK_SHOP = {
  'hair-black':{slot:'hair',price:20}, 'hair-blond':{slot:'hair',price:40}, 'hair-blue':{slot:'hair',price:40}, 'hair-pink':{slot:'hair',price:40},
  'body-red':{slot:'body',price:30}, 'body-blue':{slot:'body',price:30}, 'body-green':{slot:'body',price:30}, 'body-pink':{slot:'body',price:30},
  'body-black':{slot:'body',price:60}, 'body-gold':{slot:'body',price:80},
  'cape-red':{slot:'cape',price:50}, 'cape-blue':{slot:'cape',price:50}, 'cape-gold':{slot:'cape',price:100}, 'cape-rainbow':{slot:'cape',price:150},
  'fx-star':{slot:'fx',price:80}, 'fx-fire':{slot:'fx',price:100}, 'fx-ice':{slot:'fx',price:100}, 'fx-rainbow':{slot:'fx',price:150},
  'se-kira':{slot:'se',price:60}, 'se-taiko':{slot:'se',price:60}, 'se-retro':{slot:'se',price:60}, 'se-piano':{slot:'se',price:80},
  't-kaze':{slot:'title',price:120}, 't-hoshi':{slot:'title',price:120}, 't-hayate':{slot:'title',price:120}, 't-ryu':{slot:'title',price:200}, 't-ou':{slot:'title',price:300},
};
const KK_SLOTS = ['hair','body','cape','fx','se','title'];

const KK_MILESTONES = [
  [1000,10,'m1000'], [3000,15,'m3000'], [5000,20,'m5000'], [10000,30,'m10000'],
  [20000,40,'m20000'], [30000,50,'m30000'], [50000,70,'m50000'], [100000,100,'m100000'],
];

function _dailySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('チャレンジ記録');
  if (!sh) {
    sh = ss.insertSheet('チャレンジ記録');
    sh.getRange(1, 1, 1, 6).setValues([['studentId', 'date', 'wpm', 'accuracy', 'chars', 'playedAt']]);
    sh.getRange('A:B').setNumberFormat('@');
    formatSheet_(sh, '#c7d2fe');
  }
  return sh;
}

function _csv_(v) { const s = String(v || '').trim(); return s ? s.split(',').filter(x => x) : []; }
function _cosOf_(v) { try { const o = JSON.parse(String(v || '') || '{}'); return (o && typeof o === 'object') ? o : {}; } catch (e) { return {}; } }

function _findStudentRow_(sheet, studentId) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (_safeStr(data[i][0]) === _safeStr(studentId)) return { row: i + 1, r: data[i] };
  }
  return null;
}

function _addBonusCoins_(sheet, row, r, n) {
  if (!n) return Number(r[6]) || 0;
  const coins = (Number(r[6]) || 0) + n;
  sheet.getRange(row, 7).setValue(coins);
  sheet.getRange(row, 23).setValue((Number(r[22]) || 0) + n);
  r[6] = coins; r[22] = (Number(r[22]) || 0) + n;
  return coins;
}

function _addChars_(sheet, row, r, n) {
  n = Math.max(0, Math.min(5000, Math.floor(Number(n) || 0)));
  const before = Number(r[20]) || 0, total = before + n;
  sheet.getRange(row, 21).setValue(total); r[20] = total;
  const got = _csv_(r[21]), owned = _csv_(r[18]), fresh = [];
  let coins = 0;
  KK_MILESTONES.forEach(m => {
    if (total >= m[0] && got.indexOf(m[2]) < 0) { got.push(m[2]); if (owned.indexOf(m[2]) < 0) owned.push(m[2]); coins += m[1]; fresh.push({ id: m[2], chars: m[0], coins: m[1] }); }
  });
  if (fresh.length) {
    sheet.getRange(row, 22).setValue(got.join(',')); r[21] = got.join(',');
    sheet.getRange(row, 19).setValue(owned.join(',')); r[18] = owned.join(',');
    _addBonusCoins_(sheet, row, r, coins);
  }
  return { total: total, fresh: fresh, coins: coins };
}

function apiBuyItem(studentId, itemId) {
  return _withLock_(function () {
    const item = KK_SHOP[itemId];
    if (!item) return { ok: false, message: 'その しなものは ありません' };
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('児童');
    if (!sheet) return { ok: false, message: '児童シートが ありません' };
    ensureStudentSheetColumns_(sheet);
    const f = _findStudentRow_(sheet, studentId);
    if (!f) return { ok: false, message: 'ログインしなおしてね' };
    const owned = _csv_(f.r[18]);
    const coins = Number(f.r[6]) || 0;
    if (owned.indexOf(itemId) >= 0) return { ok: true, already: true, coins: coins, owned: owned };
    if (coins < item.price) return { ok: false, message: 'コインが ' + (item.price - coins) + 'まい たりないよ', coins: coins, owned: owned };
    owned.push(itemId);
    sheet.getRange(f.row, 19).setValue(owned.join(','));
    sheet.getRange(f.row, 7).setValue(coins - item.price);
    sheet.getRange(f.row, 24).setValue((Number(f.r[23]) || 0) + item.price);
    return { ok: true, coins: coins - item.price, owned: owned };
  });
}

function apiSetCosmetic(studentId, slot, itemId) {
  return _withLock_(function () {
    if (KK_SLOTS.indexOf(slot) < 0) return { ok: false, message: 'しゅるいが ちがいます' };
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('児童');
    if (!sheet) return { ok: false, message: '児童シートが ありません' };
    ensureStudentSheetColumns_(sheet);
    const f = _findStudentRow_(sheet, studentId);
    if (!f) return { ok: false, message: 'ログインしなおしてね' };
    const cos = _cosOf_(f.r[19]);
    if (itemId) {
      const owned = _csv_(f.r[18]);
      const okTitle = slot === 'title' && /^m\d+$/.test(itemId);
      if (owned.indexOf(itemId) < 0) return { ok: false, message: 'まだ もっていないよ' };
      if (!okTitle && (!KK_SHOP[itemId] || KK_SHOP[itemId].slot !== slot)) return { ok: false, message: 'しゅるいが ちがいます' };
      cos[slot] = itemId;
    } else {
      delete cos[slot];
    }
    sheet.getRange(f.row, 20).setValue(JSON.stringify(cos));
    return { ok: true, cosmetics: cos };
  });
}

function _dailyHistory_(studentId) {
  const d = _dailySheet_().getDataRange().getValues();
  const by = {};
  let allBest = 0, plays = 0;
  for (let i = 1; i < d.length; i++) {
    if (_safeStr(d[i][0]) !== _safeStr(studentId)) continue;
    const day = _safeStr(d[i][1]), w = Number(d[i][2]) || 0;
    plays++;
    if (!by[day] || w > by[day].wpm) by[day] = { date: day, wpm: w, accuracy: Number(d[i][3]) || 0 };
    if (w > allBest) allBest = w;
  }
  const days = Object.keys(by).sort().slice(-14).map(k => by[k]);
  return { days: days, allBest: allBest, plays: plays };
}

function apiGetDailyHistory(studentId) {
  try {
    const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    const h = _dailyHistory_(studentId);
    const t = h.days.filter(x => x.date === today)[0];
    return { ok: true, today: today, todayBest: t ? t.wpm : 0, playedToday: !!t, allBest: h.allBest, days: h.days };
  } catch (e) {
    return { ok: false, message: 'きろくを よめませんでした：' + e.message };
  }
}

function apiSaveDaily(studentId, result) {
  return _withLock_(function () {
    result = result || {};
    const wpm = Math.max(0, Math.min(300, Math.round(Number(result.wpm) || 0)));
    const acc = Math.max(0, Math.min(100, Math.round(Number(result.accuracy) || 0)));
    const chars = Math.max(0, Math.min(2000, Math.round(Number(result.chars) || 0)));
    const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
    const before = _dailyHistory_(studentId);
    const firstToday = !before.days.some(x => x.date === today);
    const newBest = before.plays > 0 && wpm > before.allBest;
    _dailySheet_().appendRow([String(studentId), today, wpm, acc, chars, new Date()]);
    let coinsGained = 0, user = null, fresh = [];
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('児童');
    if (sheet) {
      ensureStudentSheetColumns_(sheet);
      const f = _findStudentRow_(sheet, studentId);
      if (f) {
        if (chars >= 10) coinsGained += (firstToday ? 5 : 0) + (newBest ? 10 : 0);
        _addBonusCoins_(sheet, f.row, f.r, coinsGained);
        const c = _addChars_(sheet, f.row, f.r, chars);
        fresh = c.fresh; coinsGained += c.coins;
        sheet.getRange(f.row, 13).setValue(new Date());
        user = { coins: Number(f.r[6]) || 0, totalChars: c.total, owned: _csv_(f.r[18]) };
      }
    }
    const h = _dailyHistory_(studentId);
    const t = h.days.filter(x => x.date === today)[0];
    return { ok: true, today: today, firstToday: firstToday, newBest: newBest, prevBest: before.allBest,
      todayBest: t ? t.wpm : wpm, allBest: h.allBest, days: h.days, coinsGained: coinsGained, milestones: fresh, user: user };
  });
}


const HOME_CLASS_ID = 'home';
const HOME_CLASS_NAME = 'おうち';
const HOME_FAIL_MAX = 5;
const HOME_LOCK_SEC = 600;

function _homeEnsure_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName('児童') && ss.getSheetByName('進捗') && ss.getSheetByName('プレイログ')) return;
  _withLock_(function(){
    if (ss.getSheetByName('児童') && ss.getSheetByName('進捗') && ss.getSheetByName('プレイログ')) return;
    setupSettingsSheet_();
    setupStudentSheet_();
    setupWorldDefinitionSheet_();
    setupStageDefinitionSheet_();
    setupWordMasterSheet_();
    setupProgressSheet_();
    setupPlayLogSheet_();
    deleteSheet1IfEmpty_();
  });
}

function _homeNick_(v) {
  return String(v == null ? '' : v).normalize('NFKC').replace(/\s+/g, ' ').trim();
}
function _homeNickKey_(v) { return _homeNick_(v).toLowerCase(); }

function _homeCheckNick_(nick) {
  if (!nick) return 'ニックネームを いれてね';
  if (nick.length > 12) return 'ニックネームは 12もじまで だよ';
  if (/[<>&"'\\]/.test(nick)) return 'つかえない きごうが はいっているよ';
  return '';
}

function _homeFailKey_(nick) { return 'hf_' + sha256_(_homeNickKey_(nick)).slice(0, 32); }
function _homeLocked_(key) {
  const n = Number(CacheService.getScriptCache().get(key) || 0);
  return n >= HOME_FAIL_MAX;
}
function _homeFail_(key) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get(key) || 0) + 1;
  c.put(key, String(n), HOME_LOCK_SEC);
  return n;
}

function _homeNewId_(data) {
  const used = {};
  for (let i = 1; i < data.length; i++) used[String(data[i][0])] = 1;
  let id;
  do { id = 'h' + Utilities.getUuid().replace(/-/g, '').slice(0, 20); } while (used[id]);
  return id;
}

function _homeStudent_(ss, row) {
  const s = _studentObjFromRow_(ss, row);
  s.classId = HOME_CLASS_ID;
  s.className = HOME_CLASS_NAME;
  return s;
}

function apiHomeLogin(nickname, pin) {
  try {
    _homeEnsure_();
    const nick = _homeNick_(nickname);
    const bad = _homeCheckNick_(nick);
    if (bad) return { ok:false, message: bad };
    if (!/^\d{4}$/.test(String(pin || ''))) return { ok:false, message:'あいことばは 4けたの すうじだよ' };
    const fk = _homeFailKey_(nick);
    if (_homeLocked_(fk)) return { ok:false, locked:true, message:'まちがいが つづいたので 10ぷん まってから もういちど ためしてね' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('児童');
    ensureStudentSheetColumns_(sheet);
    const data = sheet.getDataRange().getValues();
    const key = _homeNickKey_(nick);
    for (let i = 1; i < data.length; i++) {
      if (_homeNickKey_(data[i][1]) !== key) continue;
      const saved = String(data[i][3] || '');
      if (saved === '') return { ok:false, needSignup:true, nickname: _homeNick_(data[i][1]), message:'あいことばを きめなおしてね' };
      if (saved !== sha256_(String(pin))) {
        const n = _homeFail_(fk);
        const left = HOME_FAIL_MAX - n;
        return { ok:false, message: left > 0
          ? 'ニックネームか あいことばが ちがうよ（あと ' + left + 'かい）'
          : 'まちがいが つづいたので 10ぷん まってから もういちど ためしてね' };
      }
      CacheService.getScriptCache().remove(fk);
      sheet.getRange(i + 1, 13).setValue(new Date()); // lastLogin
      return { ok:true, student: _homeStudent_(ss, data[i]) };
    }
    _homeFail_(fk);
    return { ok:false, message:'ニックネームか あいことばが ちがうよ。はじめての ときは「あたらしく とうろく」から' };
  } catch (e) {
    return { ok:false, message:'エラー：' + (e && e.message ? e.message : String(e)) };
  }
}

function apiHomeRegister(nickname, pin) {
  try {
    _homeEnsure_();
    const nick = _homeNick_(nickname);
    const bad = _homeCheckNick_(nick);
    if (bad) return { ok:false, message: bad };
    if (!/^\d{4}$/.test(String(pin || ''))) return { ok:false, message:'あいことばは 4けたの すうじだよ' };
    return _withLock_(function(){
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName('児童');
      ensureStudentSheetColumns_(sheet);
      _studentTextCols_(sheet);
      const data = sheet.getDataRange().getValues();
      const key = _homeNickKey_(nick);
      for (let i = 1; i < data.length; i++) {
        if (_homeNickKey_(data[i][1]) !== key) continue;
        if (String(data[i][3] || '') !== '') {
          return { ok:false, taken:true, message:'「' + nick + '」は もう つかわれているよ。ちがう ニックネームに してね' };
        }
        sheet.getRange(i + 1, 4).setValue(sha256_(String(pin)));
        sheet.getRange(i + 1, 13).setValue(new Date());
        CacheService.getScriptCache().remove(_homeFailKey_(nick));
        const row = sheet.getRange(i + 1, 1, 1, Math.max(26, sheet.getLastColumn())).getValues()[0];
        return { ok:true, reclaimed:true, student: _homeStudent_(ss, row) };
      }
      const id = _homeNewId_(data);
      const now = new Date();
      const width = Math.max(26, sheet.getLastColumn());
      const row = new Array(width).fill('');
      row[0] = id; row[1] = nick; row[2] = HOME_CLASS_ID; row[3] = sha256_(String(pin));
      row[4] = 1; row[5] = 0; row[6] = 0; row[7] = 0;
      row[8] = 'stg-001'; row[11] = 0; row[12] = now; row[13] = now;
      row[14] = '';            // あいことばの 平文は のこさない
      row[15] = 0; row[17] = false;
      sheet.appendRow(row);
      return { ok:true, student: _homeStudent_(ss, row) };
    });
  } catch (e) {
    return { ok:false, message:'エラー：' + (e && e.message ? e.message : String(e)) };
  }
}


return {apiHomeLogin:apiHomeLogin,apiHomeRegister:apiHomeRegister,apiSavePlayLog:apiSavePlayLog,apiSetCurrentStage:apiSetCurrentStage,apiSetMasterMode:apiSetMasterMode,apiAddMasterClear:apiAddMasterClear,apiBuyItem:apiBuyItem,apiSetCosmetic:apiSetCosmetic,apiGetDailyHistory:apiGetDailyHistory,apiSaveDaily:apiSaveDaily};
};
