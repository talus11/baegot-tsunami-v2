/**
 * 지진해일 살아남기: 배곧 (v2) — 점수 기록용 구글 앱스크립트
 *
 * 하는 일
 *  - 게임이 보낸 결과를 '기록' 시트에 한 줄씩 저장합니다.
 *  - 학년·반·번호별로 '첫 판'만 공식 기록, 그다음부터는 연습으로 표시합니다.
 *  - 순위표 페이지에 반 순위와 챌린지별 TOP 10을 돌려줍니다.
 *
 * 선생님이 할 수 있는 것
 *  - 어떤 기록을 순위에서 빼려면 그 줄의 '제외' 칸에 Y 를 적으세요.
 *  - '확인필요'가 적힌 줄은 점수 계산이 맞지 않거나 위조가 의심되는 기록입니다.
 *  - 아래 설정값(MIN_CLASS 등)을 바꾼 뒤에는 '배포 > 배포 관리 > 수정 > 새 버전'으로 다시 배포하세요.
 */

/* ★ 처음 한 번: 위쪽 함수 선택 칸에서 'setup'을 고르고 ▶ 실행을 누르세요. '기록' 시트가 만들어집니다.
   (다른 함수는 게임이 쓰는 것이라 직접 실행하지 않습니다) */
function setup() {
  sheet_();
  SpreadsheetApp.getActiveSpreadsheet().toast('기록 시트가 준비됐어요. 이제 배포 > 새 배포 > 웹 앱으로 배포하세요.', '설치 완료', 8);
}

const SHEET_NAME = '기록';
const MIN_CLASS = 3;      // 반 순위에 들어가려면 공식 기록이 최소 몇 명 있어야 하는지
const TOP_N = 10;         // 챌린지별로 보여 줄 인원
const CACHE_SEC = 30;     // 순위표를 몇 초마다 새로 계산할지
const MIN_SEC = 60;       // 이보다 짧게 끝난 기록은 '확인필요'로 표시 (자동 클릭 등 의심)
const SALT = 'baegot-v2';

const HEADERS = ['저장 시각', '학생키', '학년', '반', '번호', '이름', '구분', '점수', '시간(초)',
  '잘한 행동', '아쉬운 행동', '결말', '게임오버', '스피드런 인정', '완벽한 대피', '마지막 위치',
  '체력', '침착', '배터리', '신뢰', '확인', '제외', '선택 기록', '판 번호'];
const C = Object.fromEntries(HEADERS.map((h, i) => [h, i]));

/* ---------- 점수 규칙: 게임과 같은 규칙 ---------- */
const BONUS = { '침착한 생존자': 500, '살아남았다': 300, '아슬아슬하게 살아남았다': 150, '운이 좋았다': 50, '아직 위험하다': 0 };
function scoreOf(r) {
  const base = r.ok * 100 - r.no * 80;
  const surv = r.over ? 0 : (BONUS[r.label] || 0);
  const st = Math.round((r.hp + r.calm + r.bat + r.trust) / 4);
  return Math.max(0, base + surv + st);
}
function sig(d) {
  const s = [d.grade, d.cls, d.num, d.name, d.score, d.sec, d.ok, d.no, d.label, d.over ? 1 : 0, d.playId, SALT].join('|');
  let h = 2166136261;
  for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619) >>> 0; }
  return h.toString(16);
}

/* ---------- 시트 ---------- */
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#e8eef7');
  }
  return sh;
}
function rows_() {
  // 긴 '선택 기록' 칸은 빼고 읽어 빠르게 처리합니다
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return [];
  const L = C['선택 기록'];
  const a = sh.getRange(2, 1, n - 1, L).getValues();
  const b = sh.getRange(2, L + 2, n - 1, HEADERS.length - L - 1).getValues();
  return a.map((r, i) => r.concat([''], b[i]));
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 기록 받기 ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return json_({ ok: false, busy: true, error: '접속이 많아요. 잠시 뒤 다시 보내 주세요.' });
  try {
    const d = JSON.parse(e.postData.contents);
    const res = record_(d, rows_(), row => sheet_().appendRow(row));
    return json_(res);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/** 저장 판단(시트 없이도 시험할 수 있게 분리) */
function record_(d, rows, append) {
  const need = ['grade', 'cls', 'num', 'name', 'score', 'sec', 'ok', 'no', 'label', 'playId'];
  for (const k of need) if (d[k] === undefined || d[k] === '') throw new Error(k + ' 값이 없습니다');
  const name = String(d.name).trim().slice(0, 10);
  const key = `${+d.grade}-${+d.cls}-${+d.num}`;
  if (rows.some(r => r[C['판 번호']] === d.playId)) return { ok: true, dup: true };

  const official = !rows.some(r => r[C['학생키']] === key && r[C['구분']] === '공식');
  const expect = scoreOf({ ok: +d.ok, no: +d.no, label: d.label, over: !!d.over, hp: +d.hp, calm: +d.calm, bat: +d.bat, trust: +d.trust });
  const bad = [];
  if (expect !== +d.score) bad.push('점수 불일치');
  if (sig(d) !== d.sig) bad.push('서명 불일치');
  if (+d.sec < MIN_SEC) bad.push('너무 짧음');
  if (rows.some(r => r[C['학생키']] === key && r[C['이름']] && r[C['이름']] !== name)) bad.push('같은 번호 다른 이름');

  const row = new Array(HEADERS.length).fill('');
  row[C['저장 시각']] = new Date();
  row[C['학생키']] = key;
  row[C['학년']] = +d.grade; row[C['반']] = +d.cls; row[C['번호']] = +d.num; row[C['이름']] = name;
  row[C['구분']] = official ? '공식' : '연습';
  row[C['점수']] = +d.score; row[C['시간(초)']] = +d.sec;
  row[C['잘한 행동']] = +d.ok; row[C['아쉬운 행동']] = +d.no;
  row[C['결말']] = String(d.label).slice(0, 40);
  row[C['게임오버']] = d.over ? 'Y' : '';
  row[C['스피드런 인정']] = d.speedOk && !d.over ? 'Y' : '';
  row[C['완벽한 대피']] = d.perfect && !d.over && +d.no === 0 ? 'Y' : '';
  row[C['마지막 위치']] = String(d.loc || '').slice(0, 40);
  row[C['체력']] = +d.hp; row[C['침착']] = +d.calm; row[C['배터리']] = +d.bat; row[C['신뢰']] = +d.trust;
  row[C['확인']] = bad.join(', ');
  row[C['선택 기록']] = String(d.log || '').slice(0, 2000);
  row[C['판 번호']] = String(d.playId).slice(0, 40);
  append(row);

  let rank = null;
  if (official) {
    const b = board_(rows.concat([row]));
    const i = b.top.findIndex(x => x.key === key);
    rank = i >= 0 ? i + 1 : null;
  }
  return { ok: true, official, rank };
}

/* ---------- 순위표 ---------- */
function doGet() {
  // 순위표는 30초 동안 저장해 두고 그대로 돌려줍니다 (동시에 많이 열어도 시트를 매번 계산하지 않도록)
  const cache = CacheService.getScriptCache();
  const hit = cache.get('board');
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const txt = JSON.stringify(board_(rows_()));
  try { if (txt.length < 95000) cache.put('board', txt, CACHE_SEC); } catch (e) {}
  return ContentService.createTextOutput(txt).setMimeType(ContentService.MimeType.JSON);
}

function board_(rows) {
  const t = v => (v instanceof Date ? v.getTime() : new Date(v).getTime()) || 0;
  const recs = rows
    .filter(r => r[C['구분']] === '공식' && String(r[C['제외']]).toUpperCase() !== 'Y' && !r[C['확인']])
    .map(r => ({
      key: r[C['학생키']], grade: r[C['학년']], cls: r[C['반']], num: r[C['번호']], name: r[C['이름']],
      score: +r[C['점수']], sec: +r[C['시간(초)']], label: r[C['결말']],
      speed: r[C['스피드런 인정']] === 'Y', perfect: r[C['완벽한 대피']] === 'Y', at: t(r[C['저장 시각']])
    }));
  const pick = r => ({ key: r.key, grade: r.grade, cls: r.cls, num: r.num, name: r.name, score: r.score, sec: r.sec, label: r.label });

  const top = recs.slice().sort((a, b) => b.score - a.score || a.sec - b.sec || a.at - b.at).slice(0, TOP_N).map(pick);
  const speed = recs.filter(r => r.speed).sort((a, b) => a.sec - b.sec || b.score - a.score || a.at - b.at).slice(0, TOP_N).map(pick);
  const perfect = recs.filter(r => r.perfect).sort((a, b) => a.sec - b.sec || b.score - a.score || a.at - b.at).slice(0, TOP_N).map(pick);

  const g = {};
  recs.forEach(r => { const k = r.grade + '-' + r.cls; (g[k] = g[k] || { grade: r.grade, cls: r.cls, sum: 0, n: 0 }); g[k].sum += r.score; g[k].n++; });
  const classes = Object.values(g)
    .map(x => ({ grade: x.grade, cls: x.cls, n: x.n, avg: Math.round(x.sum / x.n), ranked: x.n >= MIN_CLASS }))
    .sort((a, b) => (b.ranked - a.ranked) || b.avg - a.avg || b.n - a.n);

  // 반별 순위를 순위표에서 계산할 수 있도록 공식 기록 전체(이름, 점수, 시간, 챌린지 자격)를 함께 보냅니다
  const records = recs.map(r => ({ grade: r.grade, cls: r.cls, num: r.num, name: r.name, score: r.score, sec: r.sec, speed: r.speed, perfect: r.perfect, at: r.at }));
  classes.forEach(c => {
    const best = records.filter(r => r.grade === c.grade && r.cls === c.cls).sort((a, b) => b.score - a.score || a.sec - b.sec || a.at - b.at)[0];
    if (best) c.best = { name: best.name, num: best.num, score: best.score, sec: best.sec };
  });

  return { ok: true, v: 2, updated: new Date().toISOString(), total: recs.length, minClass: MIN_CLASS, top, speed, perfect, classes, records };
}

