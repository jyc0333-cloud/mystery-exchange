/**
 * 미스터리 거래소 · 실시간 서버 (구글 시트 + Apps Script)
 *
 * 학생 주소 : 배포한 웹 앱 URL
 * 교사 주소 : 웹 앱 URL 끝에 ?p=teacher
 *
 * 실시간 상태는 캐시(6시간)에, 기록은 이 스프레드시트의 시트에 저장됩니다.
 *  - 게임 / 시세 / 참가자 / 거래기록 / 라운드별 자산 / 최종 결과
 */

const TTL = 21600; // 캐시 6시간

const HEAD = {
  '게임': ['만든 시각', '게임 코드', '라운드 수', '종목 수', '난이도', '추리 보너스', '종목과 숨은 규칙'],
  '시세': ['시각', '게임 코드', '라운드', '종목', '가격', '변화'],
  '참가자': ['입장 시각', '게임 코드', '이름', '계좌번호'],
  '거래기록': ['시각', '게임 코드', '라운드', '이름', '계좌번호', '종류', '종목', '수량', '단가', '금액', '내용'],
  '라운드별 자산': ['시각', '게임 코드', '라운드', '이름', '현금', '주식 평가', '총자산'],
  '최종 결과': ['정산 시각', '게임 코드', '이름', '계좌번호', '총자산', '수익률(%)', '현금', '주식', '추리 정답 수', '추리 보너스', '인증 코드', '종목별 추리'],
};

/* ---------- 처음 한 번 실행: 시트 만들기 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SSID', ss.getId());
  Object.keys(HEAD).forEach(n => sheet_(n));
  const first = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 1 && first.getLastRow() === 0) ss.deleteSheet(first);
}

/* ---------- 페이지 ---------- */
function doGet(e) {
  const teacher = e && e.parameter && e.parameter.p === 'teacher';
  return HtmlService.createHtmlOutputFromFile(teacher ? 'teacher' : 'student')
    .setTitle(teacher ? '미스터리 거래소 교사용' : '미스터리 거래소 학생용')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- 깃허브 페이지에서 오는 요청 ---------- */
function doPost(e) {
  const API = { tHello, tSetGame, tSetPin, tPoll, tKick, sHello, sJoin, sPoll, sRoster, sSend, sReport };
  let out;
  try {
    const b = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(API, b.fn)) throw new Error('알 수 없는 요청이에요.');
    const r = API[b.fn].apply(null, b.args || []);
    out = { ok: r === undefined ? null : r };
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 공용 ---------- */
const cache_ = () => CacheService.getScriptCache();
const props_ = () => PropertiesService.getScriptProperties();
function cget_(k) { const v = cache_().get(k); return v ? JSON.parse(v) : null; }
function cput_(k, v) { cache_().put(k, JSON.stringify(v), TTL); }
function lock_(fn) { const l = LockService.getScriptLock(); l.waitLock(15000); try { return fn(); } finally { l.releaseLock(); } }
const norm_ = s => String(s || '').replace(/\s+/g, '').toLowerCase();
// 같은 조인지 판단: '3조 김정보'와 '3조 이하늘'은 같은 3조로 봐요
const group_ = s => { const m = String(s || '').match(/^\s*(\d+)\s*조/); return m ? m[1] + '조' : norm_(s); };
function ss_() {
  const id = props_().getProperty('SSID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(name) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const h = HEAD[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#3b0d18').setFontColor('#f2e7d1');
    sh.setFrozenRows(1);
  }
  return sh;
}
function append_(name, rows) {
  if (!rows.length) return;
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
/* 시트 쓰기는 모아 두었다가 한 번에 (학생이 몰려도 빠르게) */
function queue_(code, name, rows) { // 잠금 안에서만 부르기
  const k = 'Q_' + code, q = cget_(k) || [];
  rows.forEach(r => q.push([name, r]));
  cput_(k, q);
  return q.length;
}
// 시트에 쓰는 동안(1~3초) 다른 조의 저장이 막히지 않게, 잠금은 '꺼낼 때'만 짧게 걸어요
function flush_(code, force) {
  const k = 'Q_' + code, busy = 'WF_' + code;
  if (!cache_().get(k)) return;
  const last = +(cache_().get('QT_' + code) || 0);
  if (!force && Date.now() - last < 15000) return;
  let q = null;
  for (let n = 0; n < (force === true ? 12 : 1) && !q; n++) {
    if (n) Utilities.sleep(700);
    q = lock_(() => {
      if (cache_().get(busy)) return null; // 다른 곳에서 쓰는 중
      const v = cget_(k) || [];
      if (!v.length) return v;
      cache_().remove(k);
      cache_().put(busy, '1', 60);
      cache_().put('QT_' + code, String(Date.now()), TTL);
      return v;
    });
  }
  if (!q || !q.length) return;
  const by = {}, done = {};
  q.forEach(([n, r]) => { (by[n] = by[n] || []).push([new Date(r[0])].concat(r.slice(1))); });
  try {
    Object.keys(by).forEach(n => { append_(n, by[n]); done[n] = true; });
    SpreadsheetApp.flush();
  } catch (e) {
    const rest = q.filter(([n]) => !done[n]); // 못 쓴 것만 다시 줄 세워요
    if (rest.length) lock_(() => cput_(k, rest.concat(cget_(k) || [])));
    throw e;
  } finally { cache_().remove(busy); }
}
function game_() {
  let g = cget_('GAME');
  if (!g) { const s = props_().getProperty('GAME'); g = s ? JSON.parse(s) : null; if (g) cput_('GAME', g); }
  return g;
}
function roster_(code) { return cget_('R_' + code) || {}; }

/* ---------- 교사 ---------- */
function auth_(pin) {
  const saved = props_().getProperty('PIN');
  if (!saved) {
    if (!pin || String(pin).length < 4) throw new Error('PIN은 4자리 이상으로 정해 주세요.');
    props_().setProperty('PIN', String(pin));
    return;
  }
  if (String(pin) !== saved) throw new Error('PIN이 맞지 않아요.');
}
function tHello(pin) {
  auth_(pin);
  let sheetUrl = '';
  try { sheetUrl = ss_().getUrl(); } catch (e) {}
  const g = game_();
  return { url: ScriptApp.getService().getUrl(), sheetUrl, game: g, rpin: g ? rpin_(g.code) : '', hk: hk_() };
}
function tSetPin(pin, newPin) {
  auth_(pin);
  newPin = String(newPin || '');
  if (!/^[0-9]{4,12}$/.test(newPin)) throw new Error('숫자 4~12자리로 정해 주세요.');
  props_().setProperty('PIN', newPin);
  return true;
}
function hk_() { let k = props_().getProperty('HK'); if (!k) { k = Utilities.getUuid(); props_().setProperty('HK', k); } return k; }
function tSetGame(pin, g, extra) {
  auth_(pin);
  g.ts = Date.now();
  // 늦게 도착한 예전 상태가 지금 라운드를 되돌리지 않게
  const cur = game_();
  if (cur && cur.code !== g.code) { try { flush_(cur.code, 'now'); } catch (e) {} } // 이전 게임의 남은 기록 마저 저장
  if (!(cur && cur.code === g.code && g.seq && cur.seq > g.seq)) { cput_('GAME', g); props_().setProperty('GAME', JSON.stringify(g)); }
  if (extra && extra.rpin) { cache_().put('RP_' + g.code, String(extra.rpin), TTL); props_().setProperty('RP_' + g.code, String(extra.rpin)); }
  if (extra) {
    lock_(() => {
      const now = Date.now();
      if (extra.meta) { const m = extra.meta; queue_(g.code, '게임', [[now, g.code, m.rounds, m.n, m.diff, m.bonus, m.rules]]); }
      if (extra.ended) queue_(g.code, '게임', [[now, g.code, extra.ended, '', '', '', extra.ended + '라운드에서 조기 종료']]);
      if (extra.prices) queue_(g.code, '시세', extra.prices.list.map(p => [now, g.code, extra.prices.round, p[0], p[1], p[2]]));
    });
    try { flush_(g.code, true); } catch (e) {}
  } else if (g.status === 'closed') { try { flush_(g.code, true); } catch (e) {} }
  return g;
}
function tPoll(pin, code) {
  auth_(pin);
  const R = roster_(code), accts = Object.keys(R);
  const all = accts.length ? cache_().getAll(accts.map(a => 'S_' + code + '_' + a)) : {};
  const players = accts.map(a => {
    const v = all['S_' + code + '_' + a];
    const sum = v ? (JSON.parse(v).sum || {}) : {};
    return Object.assign({ acct: a, name: R[a] }, sum, { name: R[a] });
  });
  try { flush_(code, 'now'); } catch (e) {}
  return { players, feed: cget_('F_' + code) || [], now: Date.now() };
}

// 대기실에서 잘못 들어온 조 내보내기
function tKick(pin, code, acct) {
  auth_(pin);
  return lock_(() => {
    const R = roster_(code);
    if (!R[acct]) return true;
    const name = R[acct];
    delete R[acct]; cput_('R_' + code, R);
    cache_().put('KK_' + code + '_' + acct, '1', TTL);
    cache_().remove('S_' + code + '_' + acct);
    queue_(code, '참가자', [[Date.now(), code, name + ' (선생님이 내보냄)', acct]]);
    return true;
  });
}

/* ---------- 학생 ---------- */
function sHello() { return { game: game_() }; }
function rpin_(code) { return cache_().get('RP_' + code) || props_().getProperty('RP_' + code) || ''; }
function sJoin(code, name, acct, takeover, rpin) {
  const g = game_();
  if (!g || g.code !== code) throw new Error('지금 열려 있는 게임이 아니에요. 화면을 새로 고쳐 주세요.');
  const rp = rpin_(code);
  if (rp && String(rpin || '') !== rp) throw new Error('방 PIN이 맞지 않아요. 선생님 화면의 4자리를 다시 확인해 주세요.');
  name = String(name).trim().slice(0, 12);
  if (!name) throw new Error('이름을 적어 주세요.');
  const gm = name.match(/^\s*(\d+)\s*조/);
  if (gm && g.mg && +gm[1] > +g.mg) throw new Error('이번 게임은 ' + g.mg + '조까지만 들어올 수 있어요.');
  return lock_(() => {
    const R = roster_(code), n = group_(name);
    const same = Object.keys(R).find(a => group_(R[a]) === n);
    if (same && same !== acct) {
      if (!takeover) return { conflict: true, holder: R[same] };
      const saved = cget_('S_' + code + '_' + same);
      return { acct: same, restore: saved ? saved.state : null };
    }
    R[acct] = name; cput_('R_' + code, R);
    if (!same) queue_(code, '참가자', [[Date.now(), code, name, acct]]);
    return { acct, restore: null };
  });
}
function sPoll(code, acct) {
  const g = game_(), k = 'I_' + code + '_' + acct;
  const R0 = roster_(code); // 캐시가 비었을 때(서버 정리)는 막지 않아요
  if (cache_().get('KK_' + code + '_' + acct)) return { g, inbox: [], kicked: true };
  if (Object.keys(R0).length && !R0[acct]) return { g, inbox: [] };
  let inbox = [];
  if (cache_().get(k)) inbox = lock_(() => { const v = cget_(k) || []; cache_().remove(k); return v; });
  return { g, inbox };
}
function sRoster(code, acct) {
  const R = roster_(code);
  if (!R[acct]) throw new Error('이 게임에 입장한 조만 볼 수 있어요.');
  return Object.keys(R).map(a => ({ acct: a, name: R[a] }));
}
function sSend(code, from, to, item, amount) {
  return lock_(() => {
    const R = roster_(code);
    if (!R[to]) throw new Error('그런 계좌번호는 없어요.');
    if (to === from) throw new Error('내 계좌로는 보낼 수 없어요.');
    if (!R[from]) throw new Error('이 게임에 입장한 조만 보낼 수 있어요.');
    // 몰아주기 방지: 한 판에 현금 최대 1만 원 또는 주식 1주
    item = +item; amount = +amount;
    if (!(amount >= 1) || Math.floor(amount) !== amount) throw new Error('보낼 양을 다시 확인해 주세요.');
    const gk = 'GV_' + code + '_' + from, gv = cget_(gk) || { c: 0, s: 0 };
    if (gv.s >= 1) throw new Error('이번 판에는 이미 주식 1주를 줬어요.');
    if (item === 0 && gv.c + amount > 100) throw new Error('현금은 한 판에 1만 원까지만 줄 수 있어요.');
    if (item !== 0 && (gv.c > 0 || amount > 1)) throw new Error('주식은 한 판에 1주만, 현금을 주지 않았을 때만 줄 수 있어요.');
    if (item === 0) gv.c += amount; else gv.s += amount;
    cput_(gk, gv);
    const k = 'I_' + code + '_' + to, box = cget_(k) || [];
    const msg = { id: Utilities.getUuid().slice(0, 12), from, fromName: R[from] || '', item, amount, t: Date.now() };
    box.push(msg);
    cput_(k, box);
    return { toName: R[to], msg };
  });
}
function sReport(code, acct, sum, state, events) {
  const R0 = roster_(code), g0 = game_();
  // 명단에 없는 계좌는 막아요. (명단 캐시가 비었을 때는 지금 열린 게임만 받아요)
  if (!R0[acct] && (Object.keys(R0).length || !g0 || g0.code !== code || g0.status === 'closed')) throw new Error('이 게임에 입장한 조만 기록을 보낼 수 있어요.');
  cput_('S_' + code + '_' + acct, { sum, state });
  const lr = 'LR_' + code + '_' + acct, last = +(cache_().get(lr) || 0);
  // 새 화면은 라운드별 자산을 '_자산' 기록으로 보내요 (늦게 도착해도 라운드가 빠지지 않게)
  const own = (events || []).filter(e => e.kind === '_자산'); events = (events || []).filter(e => e.kind !== '_자산');
  const newRound = !sum.v2 && sum.round > last && sum.round >= 1;
  const fin = sum.final && !cache_().get('FD_' + code + '_' + acct);
  if (!events.length && !own.length && !newRound && !fin) return true;
  const size = lock_(() => {
    const R = roster_(code), name = R[acct] || sum.name, now = Date.now();
    let n = 0;
    if (own.length) n = queue_(code, '라운드별 자산', own.map(e => [e.t || now, code, e.label || e.r, name, e.cash, e.stock, e.asset]));
    if (events.length) {
      n = queue_(code, '거래기록', events.map(e => [e.t || now, code, e.r, name, acct, e.kind, e.stock || '', e.qty || '', e.price || '', e.amount || '', e.text || '']));
      const F = cget_('F_' + code) || [];
      events.forEach(e => { if (e.pub) F.unshift({ t: e.t, text: e.pub, kind: e.kind }); });
      cput_('F_' + code, F.slice(0, 40));
    }
    if (newRound) { cache_().put(lr, String(sum.round), TTL); n = queue_(code, '라운드별 자산', [[now, code, sum.label || sum.round, name, sum.cash, sum.stock, sum.asset]]); }
    if (fin) {
      cache_().put('FD_' + code + '_' + acct, '1', TTL);
      const f = sum.final;
      n = queue_(code, '최종 결과', [[now, code, name, acct, f.total, Math.round((f.total / 100000 - 1) * 1000) / 10, sum.cash, f.stock, f.correct, f.bonus, f.proof, f.guessText || '']]);
    }
    return n;
  });
  try { flush_(code, size > 300 ? 'now' : false); } catch (e) {}
  return true;
}
