/* シフト自動作成：カレンダー・メンバー・自動割り振り・チェック・xlsx書き出し（ブラウザとnode共通） */
(function (root) {
'use strict';

const GROUPS = {
  pink:   { label: 'ピンク', bg: '#E8A4A4', dk: '#9B1C1C', max: 2 },
  yellow: { label: '黄',     bg: '#FBE3A0', dk: '#7A4A00', max: 1 },
  orange: { label: 'オレンジ', bg: '#EFB47C', dk: '#8A3F00', max: 1 },
  purple: { label: '紫',     bg: '#B8ADDB', dk: '#3B2F8F', max: 1 },
  green:  { label: '緑',     bg: '#BDDAAD', dk: '#1E6B2A', max: 1 },
  mauve:  { label: '藤',     bg: '#D9AEC8', dk: '#7A2F63', max: 1 },
  gold:   { label: 'からし', bg: '#EAC458', dk: '#6B5300', max: 1 },
};
const GORDER = ['pink', 'yellow', 'orange', 'purple', 'green', 'mauve', 'gold'];

// sk = 1〜5月に取る指定公休の日数（全員4日。1月に取った分はデータから数える）
const MEMBERS = [
  { n: '小林',   g: 'pink',   nat: 'jp', sk: 4 },
  { n: '齊藤ひ', g: 'pink',   nat: 'jp', sk: 4 },
  { n: '佐藤',   g: 'pink',   nat: 'jp', sk: 4 },
  { n: '菅井',   g: 'pink',   nat: 'jp', sk: 4 },
  { n: '齋藤ま', g: 'yellow', nat: 'jp', sk: 4 },
  { n: '室野井', g: 'yellow', nat: 'jp', sk: 4 },
  { n: '山田',   g: 'yellow', nat: 'jp', sk: 4 },
  { n: '加藤',   g: 'orange', nat: 'jp', sk: 4 },
  { n: '金子',   g: 'orange', nat: 'jp', sk: 4 },
  { n: '鎌田',   g: 'purple', nat: 'jp', sk: 4 },
  { n: '榊',     g: 'purple', nat: 'jp', sk: 4 },
  { n: '劉康梅', g: 'green',  nat: 'fr', sk: 4 },
  { n: '范',     g: 'green',  nat: 'fr', sk: 4 },
  { n: '苗',     g: 'green',  nat: 'fr', sk: 4 },
  { n: 'SHEN',   g: 'mauve',  nat: 'fr', sk: 4 },
  { n: '李',     g: 'mauve',  nat: 'fr', sk: 4 },
  { n: '郭',     g: 'gold',   nat: 'fr', sk: 4 },
  { n: '劉梦琳', g: 'gold',   nat: 'fr', sk: 4 },
];
// どちらか1人は必ず出勤
const MUST_ONE = [['齊藤ひ', '菅井']];

// 2027年 年間カレンダー（2026/12/29は年次有給休暇、12/30・31は定休日：店のカレンダーどおり）
const TEIKYU = new Set(['2026-12-30','2026-12-31',
  '2027-01-12','2027-01-19','2027-01-26','2027-02-09','2027-02-16',
  '2027-03-09','2027-03-16','2027-03-23','2027-03-30','2027-04-13','2027-04-20','2027-04-27',
  '2027-05-18','2027-05-25','2027-06-08','2027-06-15','2027-06-22','2027-06-29',
  '2027-07-13','2027-07-20','2027-07-27','2027-08-10','2027-08-17','2027-08-24','2027-08-31',
  '2027-09-14','2027-09-28','2027-10-12','2027-10-19','2027-10-26',
  '2027-11-09','2027-11-16','2027-11-30','2027-12-14','2027-12-21','2027-12-28']);
const KEIKAKU = new Set(['2026-12-29','2027-01-01','2027-12-27','2027-12-29','2027-12-30','2027-12-31']);
const KAIGI = { '2027-02-02':'全体会議','2027-03-02':'全体会議','2027-04-06':'全体会議','2027-05-11':'全体会議',
  '2027-06-01':'社員総会','2027-07-06':'全体会議','2027-08-03':'全体会議','2027-09-07':'全体会議',
  '2027-10-05':'全体会議','2027-11-02':'全体会議','2027-12-07':'全体会議' };
const HOLI = { '2027-01-11':'成人の日','2027-02-11':'建国記念の日','2027-02-23':'天皇誕生日',
  '2027-03-21':'春分の日','2027-03-22':'振替休日','2027-04-29':'昭和の日','2027-05-03':'憲法記念日',
  '2027-05-04':'みどりの日','2027-05-05':'こどもの日','2027-07-19':'海の日','2027-08-11':'山の日',
  '2027-09-20':'敬老の日','2027-09-23':'秋分の日','2027-10-11':'スポーツの日','2027-11-03':'文化の日',
  '2027-11-23':'勤労感謝の日' };

const PERIOD = { id: '2027-1', label: '2027年1〜5月', start: '2027-01-01', end: '2027-05-31',
  months: ['2027-01','2027-02','2027-03','2027-04','2027-05'], skTotal: 4 };

const WD = ['日','月','火','水','木','金','土'];
const TYPES = { K: '公', S: '指', Y: '有' };
const TNAME = { K: '公休', S: '指定公休', Y: '有給' };

const pad = n => (n < 10 ? '0' : '') + n;
const toT = s => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d); };
const toS = t => { const x = new Date(t); return x.getUTCFullYear() + '-' + pad(x.getUTCMonth() + 1) + '-' + pad(x.getUTCDate()); };
const add = (s, n) => toS(toT(s) + n * 864e5);
const dow = s => new Date(toT(s)).getUTCDay();
const md = s => +s.slice(5, 7) + '/' + +s.slice(8, 10);
const mdw = s => md(s) + '(' + WD[dow(s)] + ')';
function kind(s) { if (TEIKYU.has(s)) return 'T'; if (KEIKAKU.has(s)) return 'P'; if (KAIGI[s]) return 'M'; return 'O'; }
const weekStart = s => add(s, -((dow(s) - 2 + 7) % 7)); // 火曜はじまり
function label(s) { const k = kind(s); if (k === 'T') return '全店定休日'; if (k === 'P') return '年次有給休暇（計画的付与）'; return KAIGI[s] || HOLI[s] || ''; }

function model(p) {
  const days = []; for (let s = p.start; s <= p.end; s = add(s, 1)) days.push(s);
  const weeks = [], wmap = {};
  for (const d of days) {
    const ws = weekStart(d);
    if (!wmap[ws]) {
      const w = { start: ws, end: add(ws, 6), days: [], fixed: 0, hasT: false, kaigi: false };
      for (let i = 0; i < 7; i++) { const k = kind(add(ws, i)); if (k === 'T' || k === 'P') w.fixed++; if (k === 'T') w.hasT = true; if (k === 'M') w.kaigi = true; }
      w.req = Math.max(0, 2 - w.fixed);
      wmap[ws] = w; weeks.push(w);
    }
    wmap[ws].days.push(d);
  }
  for (const w of weeks) { w.idx = weeks.indexOf(w); w.open = w.days.filter(d => { const k = kind(d); return k === 'O' || k === 'M'; }); w.relaxed = w.req >= 2; }
  return { days, weeks, wmap };
}

function rng(seed) { let a = seed >>> 0; return () => { a |= 0; a = a + 0x6D2B79F5 | 0; let t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }

const W = { over: 60, overR: 6, extra: 80, total: 40, totalR: 30, group: 400, pair: 400, meet: 10, s6: 4, s7: 40 };

/* 入力値：'K'公休 'S'指定公休 'Y'有給 'W'出勤(定休日など) 'o:文字'その他・休み扱い 'w:文字'その他・出勤扱い */
function pv(v) {
  if (!v || typeof v !== 'string') return null;
  if (v === 'K' || v === 'S' || v === 'Y') return { c: v, off: true, label: TYPES[v] };
  if (v === 'W') return { c: 'W', off: false, label: '出' };
  if (v.length > 2 && v.length <= 14 && (v[0] === 'o' || v[0] === 'w') && v[1] === ':') return { c: v[0] === 'o' ? 'O' : 'M', off: v[0] === 'o', label: v.slice(2) };
  return null;
}
const closed = d => { const k = kind(d); return k === 'T' || k === 'P'; };
// その日に休んでいるか（定休日・計画的付与は出勤の入力がなければ休み）
function isOffOn(d, v) { const x = pv(v); if (closed(d)) return !(x && !x.off); return !!(x && x.off); }
const madeSet = st => st.made || {};
const activeDay = (st, d) => !!madeSet(st)[d.slice(0, 7)];


/* ---- 追加ルール ---- */
const RTYPES = {
  apart:   { t: '同じ日に休まない', ex: '例：AさんとBさんは一緒に休まない' },
  keep:    { t: '最低◯人は出勤', ex: '例：この3人のうち2人は必ず出勤' },
  daycap:  { t: '曜日・日付ごとの休み人数', ex: '例：土日は日本籍の休みを1人まで' },
  noday:   { t: 'この曜日・日付は休まない', ex: '例：小林さんは土曜に休まない' },
  wantday: { t: 'なるべくこの曜日に休む', ex: '例：范さんはなるべく水曜に休む' },
  run:     { t: '連続出勤の上限', ex: '例：連続出勤は5日まで' },
};
const WDN = ['日', '月', '火', '水', '木', '金', '土', '祝日'], WORD = [2, 3, 4, 5, 6, 0, 1, 7];
function dayList(r) {
  const w = (r.wd || []).slice().sort((x, y) => WORD.indexOf(x) - WORD.indexOf(y)).map(x => WDN[x]);
  const ws = w.length ? w.join('・') + (w.length === 1 && w[0] !== '祝日' ? '曜' : '') : '';
  return [ws, (r.dates || []).map(md).join('・')].filter(Boolean).join('と') || '（日を選んでください）';
}
function ruleDesc(r) {
  const nm = (r.names || []).length ? r.names.join('・') : '（人を選んでください）', n = r.n | 0;
  const sc = { all: '全員', jp: '日本籍', fr: '外国籍', names: nm }[r.scope || 'all'];
  switch (r.type) {
    case 'apart': return n <= 1 ? `${nm}は同じ日に休まない` : `${nm}は同じ日に休むのは${n}人まで`;
    case 'keep': return `${nm}のうち${n}人は出勤`;
    case 'daycap': return `${dayList(r)}は${sc}の休み${n}人まで`;
    case 'noday': return `${nm}は${dayList(r)}に休まない`;
    case 'wantday': return `${nm}はなるべく${dayList(r)}に休む`;
    case 'run': return `連続出勤は${n}日まで`;
  }
  return '';
}
function compileRules(rules, members) {
  const out = { cnt: [], run: null }, all = members.map((_, i) => i);
  const ix = ns => (ns || []).map(n => members.findIndex(m => m.n === n)).filter(i => i >= 0);
  const match = r => d => (r.wd || []).includes(dow(d)) || ((r.wd || []).includes(7) && !!HOLI[d]) || (r.dates || []).includes(d);
  for (const r of rules || []) {
    if (!r || r.on === false || !RTYPES[r.type]) continue;
    const hard = !!r.hard && r.type !== 'wantday', w = hard ? 400 : 40, label = ruleDesc(r), n = r.n | 0;
    if (r.type === 'apart') { const idx = ix(r.names); if (idx.length >= 2) out.cnt.push({ idx, max: Math.max(1, n), w, when: null, label, hard }); }
    else if (r.type === 'keep') { const idx = ix(r.names); if (idx.length && n > 0) out.cnt.push({ idx, max: Math.max(0, idx.length - n), w, when: null, label, hard }); }
    else if (r.type === 'daycap') {
      const idx = r.scope === 'jp' ? all.filter(i => members[i].nat === 'jp') : r.scope === 'fr' ? all.filter(i => members[i].nat === 'fr') : r.scope === 'names' ? ix(r.names) : all;
      if (idx.length) out.cnt.push({ idx, max: Math.max(0, n), w, when: match(r), label, hard });
    }
    else if (r.type === 'noday') { const idx = ix(r.names); if (idx.length) out.cnt.push({ idx, max: 0, w, when: match(r), label, hard }); }
    else if (r.type === 'wantday') { const idx = ix(r.names); if (idx.length) out.cnt.push({ idx, max: 99, w: 0, bonus: 12, when: match(r), label, hard: false, pref: true }); }
    else if (r.type === 'run') { if (n >= 1) out.run = { n, hard }; }
  }
  return out;
}

/* 1か月分を自動で埋める。他の月・固定・手入力（有給・その他・出勤）は残す */
function generate(p, members, st, month, sk, seed) {
  const a0 = st.a || {}, lk0 = st.lock || {};
  const M = model(p), days = M.days, D = days.length, N = members.length;
  const di = {}; days.forEach((d, i) => di[d] = i);
  const kd = days.map(kind), wk = days.map(d => M.wmap[weekStart(d)]), tgt = days.map(d => d.startsWith(month));
  const madeM = madeSet(st), tw = new Set(days.filter((d, x) => tgt[x]).map(weekStart));
  // 月をまたぐ週は、まだ作っていない隣の月の日も一緒に考える（書き出すのはこの月だけ）
  const inT = days.map((d, x) => tgt[x] || (!madeM[d.slice(0, 7)] && tw.has(weekStart(d))));
  const gi = members.map(m => GORDER.indexOf(m.g)), ni = members.map(m => m.nat === 'jp' ? 0 : 1);
  const gmax = GORDER.map(g => GROUPS[g].max), G = GORDER.length;
  const pairs = MUST_ONE.map(pr => pr.map(n => members.findIndex(m => m.n === n)).filter(i => i >= 0)).filter(pr => pr.length === 2);
  const PQ = Math.max(1, pairs.length), pairOf = members.map((_, i) => pairs.findIndex(pr => pr.includes(i)));
  const v = members.map(m => days.map(d => { const x = (a0[d] || {})[m.n]; return pv(x) ? x : ''; }));
  const fx = members.map((m, i) => days.map((d, x) => !inT[x] || (!tgt[x] && !!v[i][x]) || !!(lk0[d] && lk0[d][m.n]) || (v[i][x] && v[i][x] !== 'K' && v[i][x] !== 'S')));
  for (let i = 0; i < N; i++) for (let x = 0; x < D; x++) if (!fx[i][x]) v[i][x] = '';
  const isOpen = x => kd[x] === 'O' || kd[x] === 'M';
  const off = (i, x) => isOffOn(days[x], v[i][x]);
  const known = days.map((d, x) => inT[x] || !!madeM[d.slice(0, 7)]);
  const kc = new Int16Array(D * 2), xc = new Int16Array(D * 2), gc = new Int16Array(D * G), pc = new Int16Array(D * PQ), mo = new Int16Array(D);
  const CR = compileRules(st.rules, members), NR = Math.max(1, CR.cnt.length), rcnt = new Int16Array(D * NR);
  const rw = CR.cnt.map(c => days.map((d, x) => isOpen(x) && (!c.when || c.when(d))));
  const memR = members.map((_, i) => CR.cnt.map((c, r) => c.idx.includes(i) ? r : -1).filter(r => r >= 0));
  function bump(i, x, s) {
    const val = v[i][x]; if (!isOpen(x) || !isOffOn(days[x], val)) return;
    if (val === 'K') kc[x * 2 + ni[i]] += s; else xc[x * 2 + ni[i]] += s;
    gc[x * G + gi[i]] += s; if (pairOf[i] >= 0) pc[x * PQ + pairOf[i]] += s; mo[x] += s;
    for (const r of memR[i]) if (rw[r][x]) rcnt[x * NR + r] += s;
  }
  for (let i = 0; i < N; i++) for (let x = 0; x < D; x++) if (inT[x]) bump(i, x, 1);
  function dayCost(x) {
    if (!isOpen(x) || !inT[x]) return 0;
    let c = 0; const r = wk[x].relaxed;
    for (let n = 0; n < 2; n++) {
      const k = kc[x * 2 + n], y = xc[x * 2 + n], o = Math.max(0, k - 2), oy = Math.max(0, y - 1), ot = Math.max(0, k + y - 3);
      c += (r ? W.overR : W.over) * o * o + W.extra * oy * oy + (r ? W.totalR : W.total) * ot * ot;
    }
    for (let g = 0; g < G; g++) { const o = gc[x * G + g] - gmax[g]; if (o > 0) c += W.group * o * o; }
    for (let q = 0; q < pairs.length; q++) if (pc[x * PQ + q] >= 2) c += W.pair;
    if (kd[x] === 'M') c += W.meet * mo[x];
    for (let r = 0; r < CR.cnt.length; r++) if (rw[r][x]) { const cr = CR.cnt[r], n = rcnt[x * NR + r]; if (cr.pref) c -= cr.bonus * n; else if (n > cr.max) c += cr.w * (n - cr.max) * (n - cr.max); }
    return c;
  }
  const RUN = CR.run ? CR.run.n : 6, RUNW = CR.run && CR.run.hard ? 400 : W.s7;
  function streakCost(i) {
    let c = 0, run = 0;
    for (let x = 0; x <= D; x++) {
      if (x < D && known[x] && !off(i, x)) { run++; continue; }
      if (run > RUN - 1) c += W.s6 * (run - RUN + 1) * (run - RUN + 1); if (run > RUN) c += RUNW * (run - RUN) * (run - RUN); run = 0;
    }
    return c;
  }
  const R = rng(seed || 20270101), pick = a => a[Math.floor(R() * a.length)];
  const kv = [], sv = [];
  const later = p.months.filter(m => m >= month && (m === month || !madeM[m]));
  const sOK = x => kd[x] === 'O' && !wk[x].kaigi;
  const sDays = m => days.filter((d, x) => d.startsWith(m) && sOK(x)).length;
  const share = later.length <= 1 || month === p.months[p.months.length - 1] ? 1 : sDays(month) / later.reduce((s, m) => s + sDays(m), 0);
  members.forEach((m, i) => {
    for (const w of M.weeks) {
      const cand = w.days.map(d => di[d]).filter(x => inT[x] && isOpen(x) && !fx[i][x]);
      if (!cand.length) continue;
      let rest = 0;
      for (let k = 0; k < 7; k++) { const d = add(w.start, k), x = di[d]; if (x === undefined) { if (closed(d)) rest++; continue; } if (closed(d) ? off(i, x) : v[i][x] === 'K') rest++; }
      kv.push({ i, cand, cur: [], need: Math.max(0, Math.min(2 - rest, cand.length)) });
    }
    const target = sk && sk[m.n] != null ? +sk[m.n] : m.sk;
    const haveS = days.filter((d, x) => v[i][x] === 'S').length, remain = Math.max(0, target - haveS);
    const exact = remain * share, q = Math.min(remain, Math.floor(exact) + (R() < exact - Math.floor(exact) ? 1 : 0));
    const cand = days.map((d, x) => x).filter(x => tgt[x] && sOK(x) && !fx[i][x]);
    sv.push({ i, cand, cur: [], need: Math.min(q, cand.length) });
  });
  function place(o, t) {
    for (let k = 0; k < o.need; k++) {
      let best = -1, bc = Infinity;
      for (const x of o.cand) {
        if (v[o.i][x]) continue;
        const before = dayCost(x); v[o.i][x] = t; bump(o.i, x, 1); const after = dayCost(x); bump(o.i, x, -1); v[o.i][x] = '';
        const c = after - before + R() * 0.5; if (c < bc) { bc = c; best = x; }
      }
      if (best < 0) break; v[o.i][best] = t; bump(o.i, best, 1); o.cur.push(best);
    }
  }
  kv.map((_, x) => x).sort(() => R() - 0.5).forEach(x => place(kv[x], 'K'));
  sv.slice().sort(() => R() - 0.5).forEach(o => place(o, 'S'));
  const mk = kv.filter(o => o.cur.length && o.cand.length > o.cur.length), ms = sv.filter(o => o.cur.length && o.cand.length > o.cur.length);
  const IT = 40000, T0 = 60, T1 = 0.3;
  for (let it = 0; it < IT && (mk.length || ms.length); it++) {
    const T = T0 * Math.pow(T1 / T0, it / IT), useS = ms.length && (!mk.length || R() < 0.25), o = useS ? pick(ms) : pick(mk);
    const t = useS ? 'S' : 'K', ai = Math.floor(R() * o.cur.length), a = o.cur[ai], b = pick(o.cand);
    if (v[o.i][b]) continue;
    const before = dayCost(a) + dayCost(b) + streakCost(o.i);
    bump(o.i, a, -1); v[o.i][a] = ''; v[o.i][b] = t; bump(o.i, b, 1);
    const delta = dayCost(a) + dayCost(b) + streakCost(o.i) - before;
    if (delta <= 0 || R() < Math.exp(-delta / T)) o.cur[ai] = b;
    else { bump(o.i, b, -1); v[o.i][b] = ''; v[o.i][a] = t; bump(o.i, a, 1); }
  }
  let cost = 0; for (let x = 0; x < D; x++) cost += dayCost(x); for (let i = 0; i < N; i++) cost += streakCost(i);
  const out = {};
  for (let x = 0; x < D; x++) if (tgt[x]) for (let i = 0; i < N; i++) if (v[i][x]) (out[days[x]] = out[days[x]] || {})[members[i].n] = v[i][x];
  return { a: out, cost };
}

function best(p, members, st, month, sk, tries) {
  let b = null; for (let k = 0; k < (tries || 3); k++) { const r = generate(p, members, st, month, sk, 20270101 + k * 7919 + month.charCodeAt(6) * 31); if (!b || r.cost < b.cost) b = r; } return b;
}

/* チェック：r=要対応、y=確認、a=ボス承認済み。作成済みの月だけ見る */
function check(p, members, st) {
  const a = st.a || {}, ok = st.ok || {}, sk = st.sk || {}, M = model(p), out = [], CR = compileRules(st.rules, members);
  const RUN = CR.run ? CR.run.n : 6, RUNLV = CR.run && CR.run.hard ? 'r' : 'y';
  const val = (d, n) => (a[d] || {})[n] || '', offP = (d, n) => isOffOn(d, val(d, n));
  for (const w of M.weeks) {
    if (!activeDay(st, w.days[0])) continue;
    if (w.relaxed) for (const [nat, nm] of [['jp', '日本籍'], ['fr', '外国籍']]) {
      const mx = Math.max(0, ...w.open.map(d => members.filter(m => m.nat === nat && val(d, m.n) === 'K').length));
      if (mx > 2) out.push({ d: w.days[0], lv: 'y', t: 'relax', msg: `定休なしの週（${md(w.start)}〜${md(w.end)}）：${nm}の公休が1日最大${mx}人` });
    }
    const full = w.days.every(d => activeDay(st, d)); // 月をまたぐ週は隣の月を作ってから判定
    for (const m of members) {
      let rest = 0, k = 0;
      for (let i = 0; i < 7; i++) { const d = add(w.start, i); if (d < p.start || d > p.end) { if (closed(d)) rest++; continue; } if (closed(d)) { if (offP(d, m.n)) rest++; } else if (val(d, m.n) === 'K') { rest++; k++; } }
      if (rest < 2 && full) out.push({ d: w.days.find(d => !closed(d)) || w.days[0], lv: 'r', p: m.n, t: 'week', ns: [m.n], msg: `${m.n}：${md(w.start)}〜${md(w.end)}の週は休みが${rest}日（定休含め2日必要）` });
      else if (rest > 2 && k) out.push({ d: w.days[0], lv: 'y', p: m.n, t: 'week', ns: [m.n], msg: `${m.n}：${md(w.start)}〜${md(w.end)}の週は公休が${rest - 2}日多い` });
    }
  }
  for (const d of M.days) {
    if (!activeDay(st, d) && !Object.keys(a[d] || {}).length) continue;
    const k = kind(d), appr = !!ok[d];
    if (closed(d)) { const wk = members.filter(m => !offP(d, m.n)); if (wk.length) out.push({ d, lv: 'y', t: 'closed', ns: wk.map(m => m.n), msg: `${label(d)}に出勤：${wk.map(m => m.n).join('・')}` }); continue; }
    const offs = members.filter(m => offP(d, m.n));
    for (const g of GORDER) {
      const o = offs.filter(m => m.g === g), mx = GROUPS[g].max;
      if (o.length > mx) out.push({ d, lv: appr ? 'a' : 'r', t: 'group', ns: o.map(m => m.n), msg: `${GROUPS[g].label}が${o.length}人休み（${o.map(m => m.n).join('・')}）` + (g === 'pink' ? '：2人は出勤が必要' : '') });
    }
    for (const pr of MUST_ONE) if (pr.every(n => offP(d, n))) out.push({ d, lv: appr ? 'a' : 'r', t: 'group', ns: pr.slice(), msg: `${pr.join('・')}が両方休み（どちらかは出勤）` });
    const rl = M.wmap[weekStart(d)].relaxed;
    for (const [nat, nm] of [['jp', '日本籍'], ['fr', '外国籍']]) {
      const o = offs.filter(m => m.nat === nat), kk = o.filter(m => val(d, m.n) === 'K').length, xx = o.length - kk;
      if (kk > (rl ? 4 : 2)) out.push({ d, lv: appr ? 'a' : 'y', t: 'count', msg: `${nm}の公休が${kk}人（目安${rl ? '定休なし週でも4' : 2}人）` });
      if (xx > 1) out.push({ d, lv: appr ? 'a' : 'y', t: 'count', msg: `${nm}の指定公休・有給・その他休みが${xx}人（目安1人）` });
    }
    for (const c of CR.cnt) {
      if (c.pref || (c.when && !c.when(d))) continue;
      const o = c.idx.map(i => members[i]).filter(m => offP(d, m.n));
      if (o.length > c.max) out.push({ d, lv: appr ? 'a' : c.hard ? 'r' : 'y', t: 'rule', ns: o.map(m => m.n), msg: `追加ルール「${c.label}」：${o.map(m => m.n).join('・')}が休み` });
    }
    if (k === 'M' && offs.length) out.push({ d, lv: 'y', t: 'meet', ns: offs.map(m => m.n), msg: `${KAIGI[d]}を休む：${offs.map(m => m.n).join('・')}` });
    if (M.wmap[weekStart(d)].kaigi) { const s = offs.filter(m => ['S', 'Y'].includes(val(d, m.n))); if (s.length) out.push({ d, lv: 'y', t: 'meetwk', ns: s.map(m => m.n), msg: `会議の週に指定公休・有給（${s.map(m => m.n).join('・')}）` }); }
  }
  const last = p.months[p.months.length - 1], lastMade = !!madeSet(st)[last];
  for (const m of members) {
    const target = sk[m.n] != null ? +sk[m.n] : m.sk, have = M.days.filter(d => val(d, m.n) === 'S').length;
    if (have < target && lastMade) out.push({ d: p.end, lv: 'r', p: m.n, t: 'sk', ns: [m.n], msg: `${m.n}：指定公休があと${target - have}日（5/31まで）` });
    if (have > target) out.push({ d: p.end, lv: 'y', p: m.n, t: 'sk', ns: [m.n], msg: `${m.n}：指定公休が${have - target}日多い（${have}/${target}）` });
    let run = 0, rs = null;
    for (let x = 0; x <= M.days.length; x++) {
      const d = M.days[x];
      if (d && activeDay(st, d) && !offP(d, m.n)) { if (!run) rs = d; run++; continue; }
      if (run > RUN) out.push({ d: rs, lv: RUNLV, p: m.n, t: 'run', ns: [m.n], msg: `${m.n}：${md(rs)}から${run}日連続出勤（${RUN}日まで）` });
      run = 0;
    }
  }
  const rank = { r: 0, y: 1, a: 2 };
  return out.sort((x, y) => (x.d < y.d ? -1 : x.d > y.d ? 1 : rank[x.lv] - rank[y.lv]));
}

function stats(p, members, st, name) {
  const a = st.a || {}, M = model(p), r = { K: 0, S: 0, Y: 0, O: 0, run: 0 }; let run = 0;
  for (const d of M.days) {
    const v = (a[d] || {})[name], x = pv(v); if (x && r[x.c] != null) r[x.c]++;
    if (activeDay(st, d) && !isOffOn(d, v)) { run++; r.run = Math.max(r.run, run); } else run = 0;
  }
  return r;
}

/* ---------- xlsx（スタイル付き・無圧縮zip） ---------- */
const enc = s => new TextEncoder().encode(s);
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(b) { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function zip(files) {
  const parts = [], cen = []; let off = 0;
  for (const f of files) {
    const name = enc(f.name), data = f.data, crc = crc32(data);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
    h.setUint16(10, 0, true); h.setUint16(12, 33, true); h.setUint32(14, crc, true); h.setUint32(18, data.length, true);
    h.setUint32(22, data.length, true); h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
    parts.push(new Uint8Array(h.buffer), name, data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
    c.setUint16(12, 0, true); c.setUint16(14, 33, true); c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true);
    c.setUint16(28, name.length, true); c.setUint32(42, off, true);
    cen.push(new Uint8Array(c.buffer), name);
    off += 30 + name.length + data.length;
  }
  const cs = cen.reduce((s, b) => s + b.length, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, cs, true); e.setUint32(16, off, true);
  const all = parts.concat(cen, [new Uint8Array(e.buffer)]), out = new Uint8Array(all.reduce((s, b) => s + b.length, 0));
  let o = 0; for (const b of all) { out.set(b, o); o += b.length; } return out;
}
function colName(c) { let s = ''; c++; while (c) { const r = (c - 1) % 26; s = String.fromCharCode(65 + r) + s; c = Math.floor((c - 1) / 26); } return s; }

function styleBook() {
  const fonts = [], fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'], borders = [], xfs = [], key = {}, nfs = [];
  const idx = (arr, x) => { let i = arr.indexOf(x); if (i < 0) { arr.push(x); i = arr.length - 1; } return i; };
  idx(fonts, '<font><sz val="10"/><name val="Arial"/></font>'); idx(borders, '<border><left/><right/><top/><bottom/><diagonal/></border>'); xfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>');
  function s(o) {
    const k = JSON.stringify(o); if (key[k] != null) return key[k];
    const f = idx(fonts, `<font>${o.b ? '<b/>' : ''}<sz val="${o.sz || 10}"/><color rgb="FF${(o.c || '#222222').slice(1)}"/><name val="Arial"/></font>`);
    const fi = o.bg ? idx(fills, `<fill><patternFill patternType="solid"><fgColor rgb="FF${o.bg.slice(1)}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const th = '<left style="thin"><color rgb="FFD0D0D0"/></left><right style="thin"><color rgb="FFD0D0D0"/></right>';
    const top = o.wk ? '<top style="medium"><color rgb="FF595959"/></top>' : o.sep ? '<top style="thin"><color rgb="FF808080"/></top>' : '<top style="thin"><color rgb="FFD0D0D0"/></top>';
    const bo = o.nob ? 0 : idx(borders, `<border>${th}${top}<bottom style="thin"><color rgb="FFD0D0D0"/></bottom><diagonal/></border>`);
    const nf = o.nf ? 164 + idx(nfs, o.nf) : 0;
    xfs.push(`<xf numFmtId="${nf}" fontId="${f}" fillId="${fi}" borderId="${bo}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"${nf ? ' applyNumberFormat="1"' : ''}><alignment horizontal="${o.h || 'center'}" vertical="center"${o.wrap ? ' wrapText="1"' : ''}/></xf>`);
    return key[k] = xfs.length - 1;
  }
  function xml() {
    const nx = nfs.length ? `<numFmts count="${nfs.length}">${nfs.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(f)}"/>`).join('')}</numFmts>` : '';
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${nx}<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><font><b/><color rgb="FFFFFFFF"/></font><fill><patternFill patternType="solid"><bgColor rgb="FF1F4ED8"/></patternFill></fill></dxf></dxfs></styleSheet>`;
  }
  return { s, xml };
}

function sheetXml(sh, strs) {
  const sidx = v => { let i = strs.map.get(v); if (i == null) { i = strs.list.length; strs.list.push(v); strs.map.set(v, i); } return i; };
  let rows = '';
  sh.rows.forEach((r, ri) => {
    if (!r) return;
    let cells = '';
    r.cells.forEach((c, ci) => {
      if (!c) return; const ref = colName(ci) + (ri + 1), st = c.s != null ? ` s="${c.s}"` : '';
      if (c.f) cells += `<c r="${ref}"${st}><f>${esc(c.f)}</f><v>${c.v || 0}</v></c>`;
      else if (typeof c.v === 'number') cells += `<c r="${ref}"${st}><v>${c.v}</v></c>`;
      else if (c.v != null && c.v !== '') cells += `<c r="${ref}"${st} t="s"><v>${sidx(String(c.v))}</v></c>`;
      else cells += `<c r="${ref}"${st}/>`;
    });
    rows += `<row r="${ri + 1}"${r.ht ? ` ht="${r.ht}" customHeight="1"` : ''}${r.ol ? ` outlineLevel="1"${r.hid ? ' hidden="1"' : ''}` : ''}${r.col ? ' collapsed="1"' : ''}>${cells}</row>`;
  });
  const fz = sh.freeze || [0, 0], ap = fz[0] && fz[1] ? 'bottomRight' : fz[1] ? 'bottomLeft' : 'topRight';
  const pane = fz[0] || fz[1] ? `<pane${fz[0] ? ` xSplit="${fz[0]}"` : ''}${fz[1] ? ` ySplit="${fz[1]}"` : ''} topLeftCell="${colName(fz[0])}${fz[1] + 1}" activePane="${ap}" state="frozen"/>` : '';
  const cols = sh.cols ? '<cols>' + sh.cols.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('') + '</cols>' : '';
  const merges = sh.merges && sh.merges.length ? `<mergeCells count="${sh.merges.length}">${sh.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '';
  const outl = sh.rows.some(r => r && r.ol), cf = (sh.cf || []).map((c, i) => `<conditionalFormatting sqref="${c.ref}"><cfRule type="expression" dxfId="0" priority="${i + 1}"><formula>${esc(c.f)}</formula></cfRule></conditionalFormatting>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${outl ? '<sheetPr><outlinePr summaryBelow="1"/></sheetPr>' : ''}<sheetViews><sheetView workbookViewId="0" zoomScale="110">${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="20"${outl ? ' outlineLevelRow="1"' : ''}/>${cols}<sheetData>${rows}</sheetData>${merges}${cf}</worksheet>`;
}

function localToday() { const x = new Date(); return x.getFullYear() + '-' + pad(x.getMonth() + 1) + '-' + pad(x.getDate()); }
// 今日（期間外なら一番近い日）の週の火曜日
function focusWeek(p, today) { const t = today || localToday(); return weekStart(t < p.start ? p.start : t > p.end ? p.end : t); }
function buildXlsx(p, members, st, today) {
  const fw = focusWeek(p, today), cf = [];
  const S = styleBook(), a = st.a || {}, memo = st.memo || {}, issues = check(p, members, st), M = model(p);
  const bad = {}, dayBad = {}; issues.forEach(x => { if (x.lv !== 'r') return; dayBad[x.d] = 1; (x.ns || []).forEach(n => bad[x.d + '|' + n] = 1); });
  // 色は意味のあるものだけ：指定公休・有給・研修など・ルール外・定休日
  const C = { ink: '#222222', sub: '#808080', red: '#C00000', blue: '#2F5597', head: '#F2F2F2', tk: '#FCE4E4', kk: '#EDEDED', S: '#FFE699', Y: '#BDD7EE', O: '#C6E0B4', bad: '#FF9B9B' };
  const NC = 9, rows = [], merges = [], RN = () => rows.length + 1, ORD = { K: 0, S: 1, Y: 2, O: 3, M: 4, W: 5 };
  const tgt = m => (st.sk || {})[m.n] != null ? +st.sk[m.n] : m.sk;
  const sCount = n => M.days.filter(d => (a[d] || {})[n] === 'S').length;
  const line = (cells, ht) => rows.push({ ht, cells });
  const full = (v, o, ht) => { const r = RN(), cells = [{ v, s: S.s(o) }]; for (let c = 1; c < NC; c++) cells.push({ v: '', s: S.s(o) }); line(cells, ht); merges.push(`A${r}:${colName(NC - 1)}${r}`); };
  const WDS = ['火', '水', '木', '金', '土', '日', '月'];
  line([{ v: '', s: S.s({ bg: C.head }) }].concat(WDS.map(w => ({ v: w, s: S.s({ b: 1, bg: C.head, c: w === '日' ? C.red : w === '土' ? C.blue : C.ink }) })), [{ v: '週', s: S.s({ b: 1, bg: C.head, c: C.sub }) }]), 22);
  full(`${p.label.replace('〜', '月〜')}　休日カレンダー`, { b: 1, sz: 15, nob: 1, h: 'left' }, 32);
  line([{ v: '見かた', s: S.s({ sz: 9, c: C.sub, nob: 1 }) }, { v: '名前＝公休', s: S.s({ sz: 9 }) }, { v: '★＝指定公休', s: S.s({ sz: 9, bg: C.S }) },
    { v: '(有)＝有給', s: S.s({ sz: 9, bg: C.Y }) }, { v: '研修など', s: S.s({ sz: 9, bg: C.O }) }, { v: 'ルール外', s: S.s({ sz: 9, b: 1, bg: C.bad, c: C.red }) },
    { v: '定休日', s: S.s({ sz: 9, bg: C.tk, c: C.red }) }, { v: '今日', s: S.s({ sz: 9, b: 1, bg: '#1F4ED8', c: '#FFFFFF' }) }], 20);
  line([], 8);
  full('指定公休の残り（5/31までに取得）', { b: 1, sz: 10, nob: 1, h: 'left' }, 20);
  for (const [nm, grp] of [['日本', members.filter(m => m.nat === 'jp')], ['外国', members.filter(m => m.nat === 'fr')]]) {
    for (let i = 0; i < grp.length; i += 8) {
      const cells = [{ v: i ? '' : nm, s: S.s({ sz: 9, c: C.sub, bg: C.head }) }];
      grp.slice(i, i + 8).forEach(m => { const r = tgt(m) - sCount(m.n); cells.push({ v: `${m.n}　${r}`, s: S.s({ sz: 10, b: r > 0 ? 1 : 0, c: r < 0 ? C.red : r === 0 ? C.sub : C.ink }) }); });
      line(cells, 20);
    }
  }
  line([], 10);
  const past = M.weeks.filter(w => w.start < fw).length;
  if (past) full(`今週より前の${past}週はたたんであります（左の＋で開けます）`, { sz: 9, c: C.sub, nob: 1, h: 'left' }, 18);
  const serial = d => Math.round((toT(d) - Date.UTC(1899, 11, 30)) / 864e5);
  for (const w of M.weeks) {
    const fold = w.start < fw, r0 = RN();
    const days = [0, 1, 2, 3, 4, 5, 6].map(i => add(w.start, i));
    const ent = (d, nat) => (d < p.start || d > p.end) ? [] : members.filter(m => m.nat === nat && pv((a[d] || {})[m.n])).map(m => ({ m, x: pv(a[d][m.n]) })).sort((u, v) => ORD[u.x.c] - ORD[v.x.c]);
    const J = days.map(d => ent(d, 'jp')), F = days.map(d => ent(d, 'fr'));
    const nJ = Math.max(1, ...J.map(e => e.length)), nF = Math.max(1, ...F.map(e => e.length)), hasMemo = days.some(d => memo[d]);
    const body = nJ + nF + (hasMemo ? 1 : 0);
    // 日付
    const hc = [{ v: '', s: S.s({ bg: C.head, wk: 1 }) }];
    days.forEach(d => {
      const k = kind(d), out = d < p.start || d > p.end;
      const c = out ? C.sub : (dow(d) === 0 || HOLI[d]) ? C.red : dow(d) === 6 ? C.blue : k === 'M' ? C.blue : C.ink;
      hc.push({ v: serial(d), s: S.s({ nf: k === 'M' ? 'm/d" 会議"' : HOLI[d] ? 'm/d" 祝"' : 'm/d', b: 1, sz: 12, wk: 1, c, bg: dayBad[d] ? C.bad : k === 'T' ? C.tk : k === 'P' ? C.kk : C.head }) });
    });
    hc.push({ v: `${md(w.start)}〜${md(w.end)}`, s: S.s({ sz: 8, wk: 1, bg: C.head, c: C.sub }) });
    line(hc, 24); cf.push({ ref: `B${RN() - 1}:H${RN() - 1}`, f: `B${RN() - 1}=TODAY()` });
    const b0 = RN(), brs = Array.from({ length: body }, () => ({ ht: 20, cells: new Array(NC).fill(null) }));
    const lab = (r0, n, t) => { for (let r = 0; r < n; r++) brs[r0 + r].cells[0] = { v: r ? '' : t, s: S.s({ sz: 9, c: C.sub, bg: C.head, sep: r0 && !r }) }; if (n > 1) merges.push(`A${b0 + r0}:A${b0 + r0 + n - 1}`); };
    lab(0, nJ, '日本'); lab(nJ, nF, '外国'); if (hasMemo) lab(nJ + nF, 1, 'メモ');
    days.forEach((d, i) => {
      const k = kind(d), cl = closed(d), col = i + 1, put = (r, v, o) => { brs[r].cells[col] = { v, s: S.s(Object.assign({ sep: r === nJ }, o)) }; };
      if (cl && !J[i].length && !F[i].length) {
        const o = { sz: 11, b: 1, bg: k === 'T' ? C.tk : C.kk, c: k === 'T' ? C.red : C.sub };
        for (let r = 0; r < body; r++) put(r, r ? '' : (k === 'T' ? '定休日' : '有給休暇'), o);
        merges.push(`${colName(col)}${b0}:${colName(col)}${b0 + body - 1}`); return;
      }
      const cellOf = e => {
        const n = e.m.n, x = e.x, bd = bad[d + '|' + n];
        const t = x.c === 'K' ? n : x.c === 'S' ? '★' + n : x.c === 'Y' ? n + '(有)' : x.c === 'W' ? n + ' 出勤' : n + ' ' + x.label;
        const o = { sz: t.length > 5 ? 9 : 11, bg: x.c === 'S' ? C.S : x.c === 'Y' ? C.Y : x.c === 'O' || x.c === 'M' ? C.O : cl ? (k === 'T' ? C.tk : C.kk) : null, c: C.ink, b: x.c === 'S' ? 1 : 0 };
        if (bd) { o.bg = C.bad; o.c = C.red; o.b = 1; }
        return [t, o];
      };
      for (let r = 0; r < nJ; r++) { const e = J[i][r]; if (e) put(r, ...cellOf(e)); else put(r, '', { bg: cl ? (k === 'T' ? C.tk : C.kk) : null }); }
      for (let r = 0; r < nF; r++) { const e = F[i][r]; if (e) put(nJ + r, ...cellOf(e)); else put(nJ + r, '', { bg: cl ? (k === 'T' ? C.tk : C.kk) : null }); }
      if (hasMemo) put(body - 1, memo[d] || '', { sz: 8, c: C.sub, wrap: 1 });
    });
    const short = issues.filter(x => x.lv === 'r' && x.t === 'week' && weekStart(x.d) === w.start).map(x => x.p);
    const sumTxt = (w.req >= 2 ? '公休2日' : w.req === 1 ? '公休1日\n＋定休1日' : '公休なし') + (short.length ? '\n\n休み不足\n' + short.join('\n') : '');
    for (let r = 0; r < body; r++) brs[r].cells[NC - 1] = { v: r ? '' : sumTxt, s: S.s({ sz: 9, wrap: 1, c: short.length ? C.red : C.sub, b: short.length ? 1 : 0, sep: r === nJ }) };
    merges.push(`${colName(NC - 1)}${b0}:${colName(NC - 1)}${b0 + body - 1}`);
    brs.forEach(r => rows.push(r));
    line([], 10);
    if (fold) for (let r = r0 - 1; r < rows.length; r++) if (rows[r]) { rows[r].ol = 1; rows[r].hid = 1; }
  }
  if (past) { const nx = rows.findIndex(r => r && !r.hid && rows.indexOf(r) > 0 && rows[rows.indexOf(r) - 1] && rows[rows.indexOf(r) - 1].hid); if (nx > 0) rows[nx].col = 1; }
  const sheets = [{ name: '休日カレンダー', rows, merges, cf, freeze: [0, 1], cols: [5.5].concat(new Array(7).fill(11), [11]) }];
  const hd = { b: 1, bg: C.head };
  const rs = [{ ht: 28, cells: [{ v: `${p.label} まとめ`, s: S.s({ b: 1, sz: 13, nob: 1, h: 'left' }) }] }];
  rs.push({ ht: 22, cells: ['名前', '色', '国籍', '公休', '指定公休', '残り', '有給', '研修など', '最長連勤'].map(v => ({ v, s: S.s(hd) })) });
  for (const m of members) {
    const x = stats(p, members, st, m.n), r = tgt(m) - x.S, mm = M.days.filter(d => (pv((a[d] || {})[m.n]) || {}).c === 'M').length;
    rs.push({ ht: 21, cells: [{ v: m.n, s: S.s({ b: 1, h: 'left' }) }, { v: GROUPS[m.g].label, s: S.s({ c: C.sub }) }, { v: m.nat === 'jp' ? '日本籍' : '外国籍', s: S.s({ c: C.sub }) },
      { v: x.K, s: S.s({}) }, { v: x.S, s: S.s({}) }, { v: r, s: S.s({ b: 1, c: r < 0 ? C.red : r === 0 ? C.sub : C.ink }) }, { v: x.Y, s: S.s({}) }, { v: x.O + mm, s: S.s({}) },
      { v: x.run + '日', s: S.s({ c: x.run >= 7 ? C.red : C.ink, b: x.run >= 7 ? 1 : 0 }) }] });
  }
  rs.push(null);
  ['ルール', '・週は火〜月。定休日を含めて週2日休み（定休がない週は公休2日）',
    '・1日の休み：日本籍・外国籍それぞれ 公休2人＋指定公休か有給1人まで（定休がない週は増えることがある）',
    '・同じ色の人は同じ日に休まない（ピンクは2人出勤していればOK、齊藤ひ・菅井のどちらかは出勤）。ボス承認でOK',
    '・全体会議の週は指定公休・有給を入れない。指定公休は5/31までに4日'].concat((st.rules || []).filter(r => r && r.on !== false && RTYPES[r.type]).map(r => `・追加：${ruleDesc(r)}（${r.hard && r.type !== 'wantday' ? '必ず' : 'なるべく'}）`)).forEach((v, i) => rs.push({ ht: 20, cells: [{ v, s: S.s({ b: i === 0 ? 1 : 0, h: 'left', nob: 1, c: i ? C.sub : C.ink }) }] }));
  sheets.push({ name: 'まとめ', rows: rs, freeze: [1, 2], cols: [10, 7, 8, 7, 9, 7, 7, 9, 9] });
  const ri = [{ ht: 28, cells: [{ v: '要確認', s: S.s({ b: 1, sz: 13, nob: 1, h: 'left' }) }] }, { ht: 22, cells: ['日付', '状態', '内容'].map(v => ({ v, s: S.s(hd) })) }];
  const lvName = { r: 'ルール外', y: '確認', a: '承認済' }, lvC = { r: C.red, y: '#8A6100', a: C.sub };
  issues.forEach(x => ri.push({ ht: 20, cells: [{ v: mdw(x.d), s: S.s({}) }, { v: lvName[x.lv], s: S.s({ b: 1, c: lvC[x.lv], bg: x.lv === 'r' ? C.bad : null }) }, { v: x.msg, s: S.s({ h: 'left' }) }] }));
  if (!issues.length) ri.push({ cells: [{ v: 'なし', s: S.s({}) }] });
  sheets.push({ name: '要確認', rows: ri, freeze: [0, 2], cols: [10, 9, 60] });

  const strs = { list: [], map: new Map() };
  const sx = sheets.map(sh => sheetXml(sh, strs));
  const files = [
    { name: '[Content_Types].xml', data: enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`) },
    { name: '_rels/.rels', data: enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`) },
    { name: 'xl/workbook.xml', data: enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.map((sh, i) => `<sheet name="${esc(sh.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`) },
    { name: 'xl/_rels/workbook.xml.rels', data: enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId${sheets.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`) },
    { name: 'xl/styles.xml', data: enc(S.xml()) },
  ];
  sx.forEach((x, i) => files.push({ name: `xl/worksheets/sheet${i + 1}.xml`, data: enc(x) }));
  files.push({ name: 'xl/sharedStrings.xml', data: enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strs.list.length}" uniqueCount="${strs.list.length}">${strs.list.map(v => `<si><t xml:space="preserve">${esc(v)}</t></si>`).join('')}</sst>`) });
  return zip(files);
}


/* ---- スタッフ用ページ（LINE）への公開データ ---- */
// months：公開する月（作成済みの月だけ）。sk：指定公休の日数
function buildPub(p, members, st, months) {
  const made = madeSet(st), list = months || p.months.filter(m => made[m]), out = {}, cal = {}, lab = {}, sk = {};
  const pk = (o, m) => { const r = {}; for (const k in o || {}) if (k.startsWith(m)) r[k] = o[k]; return r; };
  for (const m of p.months) if (list.includes(m) && made[m]) out[m] = { a: pk(st.a, m), memo: pk(st.memo, m) };
  for (const w of model(p).weeks) for (let i = 0; i < 7; i++) {
    const d = add(w.start, i), k = kind(d);
    if (k !== 'O') cal[d] = k; else if (HOLI[d]) cal[d] = 'H';
    if (KAIGI[d]) lab[d] = KAIGI[d]; else if (HOLI[d]) lab[d] = HOLI[d];
  }
  members.forEach(m => { sk[m.n] = st.sk && st.sk[m.n] != null ? +st.sk[m.n] : m.sk; });
  return { v: 2, kind: 'pub', at: new Date().toISOString(), period: { label: p.label, start: p.start, end: p.end, months: p.months.slice() },
    members: members.map(m => ({ n: m.n, g: m.g, nat: m.nat })), cal, lab, months: out, sk };
}

/* ---- スプレッドシートの「シフト表」シート用（公開した月だけ。結合なし） ---- */
function buildGrid(p, members, st, months, title) {
  const C = { ink: '#222222', sub: '#808080', red: '#C00000', blue: '#2F5597', head: '#F2F2F2', tk: '#FCE4E4', kk: '#EDEDED', S: '#FFE699', Y: '#BDD7EE', O: '#C6E0B4', out: '#FAFAFA', w: '#FFFFFF' };
  const a = st.a || {}, memo = st.memo || {}, M = model(p), inM = d => months.includes(d.slice(0, 7));
  const NC = 9, rows = [];
  const cell = (v, o) => Object.assign({ v: v == null ? '' : v, bg: C.w, fc: C.ink, b: 0, sz: 10, nf: '', h: 'center' }, o || {});
  const blank = o => cell('', o);
  const line = (cells, ht, kind) => { while (cells.length < NC) cells.push(blank()); rows.push({ cells, ht: ht || 21, kind: kind || '' }); };
  const WDS = ['火', '水', '木', '金', '土', '日', '月'];
  line([cell('', { bg: C.head })].concat(WDS.map(w => cell(w, { b: 1, bg: C.head, fc: w === '日' ? C.red : w === '土' ? C.blue : C.ink })), [cell('週', { b: 1, bg: C.head, fc: C.sub })]), 22, 'head');
  line([cell(title || p.label + ' シフト表', { b: 1, sz: 14, h: 'left' })], 30, 'title');
  line([cell('見かた', { sz: 9, fc: C.sub }), cell('名前＝公休', { sz: 9 }), cell('★＝指定公休', { sz: 9, bg: C.S }), cell('(有)＝有給', { sz: 9, bg: C.Y }),
    cell('研修など', { sz: 9, bg: C.O }), cell('定休日', { sz: 9, bg: C.tk, fc: C.red }), cell('今日', { sz: 9, b: 1, bg: '#1F4ED8', fc: '#FFFFFF' })], 20);
  const ORD = { K: 0, S: 1, Y: 2, O: 3, M: 4, W: 5 };
  for (const w of M.weeks) {
    const days = [0, 1, 2, 3, 4, 5, 6].map(i => add(w.start, i));
    if (!days.some(inM)) continue;
    line([], 8, 'gap');
    const ent = (d, nat) => !inM(d) ? [] : members.filter(m => m.nat === nat && pv((a[d] || {})[m.n])).map(m => ({ m, x: pv(a[d][m.n]) })).sort((u, v) => ORD[u.x.c] - ORD[v.x.c]);
    const J = days.map(d => ent(d, 'jp')), F = days.map(d => ent(d, 'fr'));
    const nJ = Math.max(1, ...J.map(e => e.length)), nF = Math.max(1, ...F.map(e => e.length)), hasMemo = days.some(d => inM(d) && memo[d]);
    const hc = [cell('', { bg: C.head })];
    days.forEach(d => {
      const k = kind(d), c = !inM(d) ? C.sub : (dow(d) === 0 || HOLI[d]) ? C.red : dow(d) === 6 ? C.blue : k === 'M' ? C.blue : C.ink;
      hc.push(cell(`=DATE(${+d.slice(0, 4)},${+d.slice(5, 7)},${+d.slice(8, 10)})`, { nf: k === 'M' ? 'm/d" 会議"' : HOLI[d] ? 'm/d" 祝"' : 'm/d', b: 1, sz: 12, fc: c, bg: k === 'T' ? C.tk : k === 'P' ? C.kk : C.head }));
    });
    hc.push(cell(`${md(w.start)}〜${md(w.end)}`, { sz: 8, bg: C.head, fc: C.sub }));
    line(hc, 24, 'date');
    const body = nJ + nF + (hasMemo ? 1 : 0), br = [];
    for (let r = 0; r < body; r++) br.push(new Array(NC).fill(null));
    const lab = (r0, n, t) => { for (let r = 0; r < n; r++) br[r0 + r][0] = cell(r ? '' : t, { sz: 9, fc: C.sub, bg: C.head }); };
    lab(0, nJ, '日本'); lab(nJ, nF, '外国'); if (hasMemo) lab(nJ + nF, 1, 'メモ');
    days.forEach((d, i) => {
      const k = kind(d), cl = closed(d), col = i + 1, bgc = !inM(d) ? C.out : cl ? (k === 'T' ? C.tk : C.kk) : C.w;
      const put = (r, v, o) => { br[r][col] = cell(v, Object.assign({ bg: bgc }, o)); };
      if (d < p.start || d > p.end) { for (let r = 0; r < body; r++) put(r, r || !cl ? '' : (k === 'T' ? '定休日' : '有給休暇'), { sz: 9, fc: C.sub, bg: C.out }); return; }
      if (!inM(d)) { for (let r = 0; r < body; r++) put(r, r ? '' : '（未公開）', { sz: 8, fc: C.sub, bg: C.out }); return; }
      if (cl && !J[i].length && !F[i].length) { for (let r = 0; r < body; r++) put(r, r ? '' : (k === 'T' ? '定休日' : '有給休暇'), { sz: 11, b: 1, fc: k === 'T' ? C.red : C.sub }); return; }
      const cellOf = e => {
        const n = e.m.n, x = e.x;
        const t = x.c === 'K' ? n : x.c === 'S' ? '★' + n : x.c === 'Y' ? n + '(有)' : x.c === 'W' ? n + ' 出勤' : n + ' ' + x.label;
        return [t, { sz: t.length > 5 ? 9 : 11, bg: x.c === 'S' ? C.S : x.c === 'Y' ? C.Y : x.c === 'O' || x.c === 'M' ? C.O : bgc, b: x.c === 'S' ? 1 : 0 }];
      };
      for (let r = 0; r < nJ; r++) { const e = J[i][r]; if (e) put(r, ...cellOf(e)); else put(r, ''); }
      for (let r = 0; r < nF; r++) { const e = F[i][r]; if (e) put(nJ + r, ...cellOf(e)); else put(nJ + r, ''); }
      if (hasMemo) put(body - 1, memo[d] || '', { sz: 8, fc: C.sub });
    });
    const sumTxt = w.req >= 2 ? '公休2日' : w.req === 1 ? '公休1日＋定休' : '公休なし';
    for (let r = 0; r < body; r++) br[r][NC - 1] = cell(r ? '' : sumTxt, { sz: 8, fc: C.sub });
    br.forEach(c => line(c, 20));
  }
  return {
    values: rows.map(r => r.cells.map(c => c.v)), bg: rows.map(r => r.cells.map(c => c.bg)), fc: rows.map(r => r.cells.map(c => c.fc)),
    bold: rows.map(r => r.cells.map(c => c.b ? 'bold' : 'normal')), size: rows.map(r => r.cells.map(c => c.sz)), nf: rows.map(r => r.cells.map(c => c.nf || '@')),
    align: rows.map(r => r.cells.map(c => c.h)), heights: rows.map(r => r.ht), kinds: rows.map(r => r.kind), widths: [44, 88, 88, 88, 88, 88, 88, 88, 92]
  };
}

function parseReq(p, members, text) {
  let d; try { d = JSON.parse(String(text || '').trim()); } catch (e) { return { error: '読めませんでした。管理ページの「アプリ取り込み用にコピー」からもう一度コピーしてください' }; }
  if (!d || d.kind !== 'req' || !Array.isArray(d.list)) return { error: '管理ページの「アプリ取り込み用にコピー」で作ったものを貼ってください' };
  const names = new Set(members.map(m => m.n)), out = [], skip = [];
  for (const r of d.list.slice(0, 100)) {
    if (!r || !names.has(r.n)) { if (r && r.n) skip.push(String(r.n).slice(0, 20) + '（名前がない）'); continue; }
    const ds = (Array.isArray(r.d) ? r.d : []).filter(x => typeof x === 'string' && /^\d{4}-\d\d-\d\d$/.test(x) && x >= p.start && x <= p.end && !closed(x));
    out.push({ n: r.n, d: [...new Set(ds)].sort(), memo: typeof r.memo === 'string' ? r.memo.slice(0, 200) : '' });
  }
  return { month: typeof d.month === 'string' ? d.month : '', list: out, skip };
}

/* ---- 履歴：2つの状態の違い（休みの入力だけを比べる） ---- */
// from・to は { '2027-03': { a: {...} }, ... }。返り値は月ごとの [{ d, n, a, b }]
function diffMonths(p, members, from, to) {
  const out = {};
  for (const m of p.months) {
    const fa = ((from || {})[m] || {}).a || {}, ta = ((to || {})[m] || {}).a || {}, list = [];
    const days = [...new Set(Object.keys(fa).concat(Object.keys(ta)))].filter(d => d.startsWith(m)).sort();
    for (const d of days) for (const mb of members) { const a = (fa[d] || {})[mb.n] || '', b = (ta[d] || {})[mb.n] || ''; if (a !== b) list.push({ d, n: mb.n, a, b }); }
    if (list.length) out[m] = list;
  }
  return out;
}
const countDiff = df => { const c = {}; for (const m in df) c[m] = df[m].length; return c; };
// 入力値を短い言葉に（空欄は出勤。定休日の空欄は休み）
function valWord(d, v) {
  if (!v) return closed(d) ? (kind(d) === 'T' ? '定休日' : '休み') : '出勤';
  const x = pv(v); if (!x) return '出勤';
  return x.c === 'K' ? '公休' : x.c === 'S' ? '指定公休' : x.c === 'Y' ? '有給' : x.c === 'W' ? '出勤' : x.label;
}

const API = { GROUPS, GORDER, MEMBERS, MUST_ONE, PERIOD, KAIGI, HOLI, WD, TYPES, TNAME, kind, label, model, weekStart, add, dow, md, mdw, generate, best, check, stats, buildXlsx, pv, isOffOn, closed, localToday, focusWeek, RTYPES, WDN, WORD, ruleDesc, compileRules, buildPub, buildGrid, parseReq, diffMonths, countDiff, valWord };
if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.Shift = API;
})(typeof window !== 'undefined' ? window : globalThis);
