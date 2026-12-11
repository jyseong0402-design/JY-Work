// 📑 수불재고 보고서 보기 (1.46.0~): 베트남팀이 자주 보는 보고용 시트만 그래프 + 표로 정리
//  읽기(readReportPack) — parseStockFile이 부름, 결과는 s.r 로 저장(탭·PC 동기화)
//   - daily report 5개: '1 daily report(일자별 품목실적)'(전체) · 롯데특정 · 롯데직납 · 이마트 · 파머
//       같은 틀: 6행 묶음 이름(매출액·물량·단가) + 7행 품목(total·팽이…표고), 위에서부터 월별(실적/목표 total) → 주별(E열 wN) → 일별(D열 날짜, E열 요일)
//   - '1-3 점포별 일간매출': 2행 머리글(A '일자'), 채널 total·(특정)·(직납) 열 아래 점포 열, 원 단위
//   - 'daily 재고보고': E열 '금일 재고' 표가 차수마다 위로 쌓임 → 맨 위(최신) 표만 (D 품목 E 재고 F 롯데 G 이마트 H 합계 I 소요일 J 소요일자 K 다음 입고량 L 입고 후 재고 M·N 입고 후 소요일·일자)
//  점포 월·주, 발주-입고 차이, 로스는 stockx.js가 이미 읽은 s.x 를 그대로 씀
//  화면(renderReport) — 탭 5개: 매출 · 점포 매출 · 발주-입고 · 로스 · 재고. 탭마다 한 줄 요약 → 그래프(SVG, 축 하나) → 숫자 표 → 계산 기준

const num = (v) => (typeof v === 'number' && Number.isFinite(v) ? v : 0);
const isInt = (v) => typeof v === 'number' && Number.isInteger(v);
const serialDate = (v) => (typeof v === 'number' && v > 40000 && v < 60000 ? new Date(Math.round((v - 25569) * 864e5)) : null);
const ymd = (d) => `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
const r0 = (v) => Math.round(num(v));
const r1 = (v) => Math.round(num(v) * 10) / 10;
const r2 = (v) => Math.round(num(v) * 100) / 100;
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const md = (s) => { const [, m, d] = String(s).split('-'); return `${+m}/${+d}`; };
const WD = ['일', '월', '화', '수', '목', '금', '토'];
const wdOf = (s) => WD[new Date(s + 'T00:00:00Z').getUTCDay()];
const addDaysStr = (s, n) => { const d = new Date(s + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return ymd(d); };

export const REP_SHEETS = {
  all: /^1\s*daily\s*report\s*\(\s*일자별\s*품목실적/i,
  spec: /^daily\s*report\s*\(\s*롯데\s*특정\s*\)/i,
  lotteD: /^daily\s*report\s*\(\s*롯데\s*직납\s*\)/i,
  emart: /^daily\s*report\s*\(\s*이마트\s*\)/i,
  farmer: /^daily\s*report\s*\(\s*파머\s*\)/i,
  storeD: /^1-3\s*점포별\s*일간/,
  inv: /^daily\s*재고보고\s*$/,
  master: /^Master\s*발주\s*,\s*출고\s*,\s*직납\s*매출/i,
};
const CH_NAMES = { all: '전체', spec: '롯데 특정', lotteD: '롯데 직납', emart: '이마트', farmer: '파머' };

/* ================= 읽기 ================= */
// 값만 읽는 가벼운 파서: 열 maxC까지만 (롯데특정 시트는 XML 30MB 넘고 맨 끝 열까지 흔적이 있어서)
function unxml(s) { return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); }
const colNum = (L) => { let n = 0; for (const ch of L) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
export function leanGrid(xml, sst, maxC = 60) {
  const rows = new Map();
  let maxR = 0;
  const rowRe = /<row [^>]*?r="(\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g;
  let m;
  while ((m = rowRe.exec(xml))) {
    if (!m[2]) continue;
    const r = +m[1];
    const row = new Map();
    const cRe = /<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let c;
    while ((c = cRe.exec(m[2]))) {
      const col = colNum(c[1]);
      if (col > maxC) continue;
      const inner = c[3] || '';
      const t = (c[2].match(/\bt="(\w+)"/) || [])[1] || '';
      let v = (inner.match(/<v>([^<]*)<\/v>/) || [])[1];
      if (v !== undefined) v = t === 's' ? sst[+v] : t === 'str' || t === 'e' ? unxml(v) : +v;
      else if (t === 'inlineStr') v = unxml([...inner.matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map((x) => x[1]).join(''));
      if (v !== undefined && v !== '') row.set(col, v);
    }
    if (row.size) { rows.set(r, row); if (r > maxR) maxR = r; }
  }
  const at = (r, c) => rows.get(r)?.get(c);
  const txt = (r, c) => { const v = at(r, c); return v === undefined || v === null ? '' : String(v).replace(/\s+/g, ' ').trim(); };
  return { at, txt, maxR, rows };
}

// daily report 한 장 → { items, months{m:{s,kg,p,tgt}}, weeks[{wk,lab,s,kg,p}], days[{d,s,kg,p}] }
// s = 백만원(시트 단위 그대로), kg, p = 원/kg. 배열은 [total, 품목…]
function readDaily(g, date) {
  let hr = 0;
  for (let r = 1; r <= 12 && !hr; r++) for (const [, v] of g.rows.get(r) || []) if (/^매출액/.test(String(v))) { hr = r; break; }
  if (!hr) return null;
  const grp = {};
  for (const [c, v] of [...(g.rows.get(hr) || [])].sort((a, b) => a[0] - b[0])) {
    const t = String(v).trim();
    const k = /^매출액/.test(t) ? 's' : /^물량/.test(t) ? 'kg' : /^단가/.test(t) ? 'p' : '';
    if (k && !grp[k] && /^total$/i.test(g.txt(hr + 1, c))) grp[k] = c; // 묶음마다 첫 번째(= 전체 시트에선 total 묶음)
  }
  if (!grp.s) return null;
  const items = [];
  for (let c = grp.s + 1; c < grp.s + 12; c++) { const n = g.txt(hr + 1, c); if (!n || /^total$/i.test(n)) break; items.push(n); }
  const w = items.length + 1;
  const vec = (r, k, f) => (grp[k] ? Array.from({ length: w }, (_, i) => f(g.at(r, grp[k] + i))) : []);
  const pick = (r) => ({ s: vec(r, 's', r2), kg: vec(r, 'kg', r1), p: vec(r, 'p', r0) });
  const months = {}, weeks = [], days = [], ahead = { s: 0, kg: 0, n: 0 };
  let mon = 0;
  const y = +date.slice(0, 4), lastDay = date;
  const from = (() => { const d = new Date(date + 'T00:00:00Z'); d.setUTCDate(1); d.setUTCMonth(d.getUTCMonth() - 1); return ymd(d); })(); // 전월 1일부터
  for (let r = hr + 2; r <= g.maxR; r++) {
    const a = g.at(r, 1), b = g.txt(r, 2), c = g.txt(r, 3), e = g.txt(r, 5);
    if (isInt(a) && a >= 1 && a <= 12) mon = a;
    if (mon && /^total$/i.test(c) && (b === '실적' || b === '목표')) {
      const v = pick(r);
      if (b === '실적') { if (v.s[0] || v.kg[0]) months[mon] = { ...(months[mon] || {}), ...v }; }
      else months[mon] = { ...(months[mon] || {}), tgt: { s: v.s[0] || 0, kg: v.kg[0] || 0, p: v.p[0] || 0 } };
      continue;
    }
    if (/^wk?\d+$/i.test(e) && isInt(g.at(r, 3))) {
      const v = pick(r);
      if (v.s[0] || v.kg[0]) weeks.push({ wk: g.at(r, 3), lab: g.txt(r, 4), ...v });
      continue;
    }
    const d = serialDate(g.at(r, 4));
    if (d && /^(mon|tue|wed|thu|fri|sat|sun)/i.test(e) && d.getUTCFullYear() === y) {
      const s = ymd(d);
      if (s >= from && s <= lastDay) days.push({ d: s, ...pick(r) });
      else if (s > lastDay && s.slice(0, 7) === date.slice(0, 7)) { const v = pick(r); if (v.s[0] || v.kg[0]) { ahead.s = r2(ahead.s + v.s[0]); ahead.kg = r1(ahead.kg + v.kg[0]); ahead.n++; } }
    }
  }
  for (const [m, v] of Object.entries(months)) if (!v.s) delete months[m]; // 목표만 있고 실적 없는 달(앞으로 올 달)은 빼되 목표는 아래에서 따로
  return { items, months, weeks: weeks.slice(-26), days, ahead };
}
function readTargets(g) { // 목표 줄만 (실적이 아직 없는 달 포함)
  const out = {};
  let hr = 0;
  for (let r = 1; r <= 12 && !hr; r++) for (const [, v] of g.rows.get(r) || []) if (/^매출액/.test(String(v))) { hr = r; break; }
  if (!hr) return out;
  let mon = 0;
  for (let r = hr + 2; r <= Math.min(g.maxR, hr + 60); r++) {
    const a = g.at(r, 1);
    if (isInt(a) && a >= 1 && a <= 12) mon = a;
    if (mon && g.txt(r, 2) === '목표' && /^total$/i.test(g.txt(r, 3))) out[mon] = r2(g.at(r, 6));
  }
  return out;
}

// 1-3 점포별 일간매출 → { cols[{n,k,g}], days[{d, v[]}] } (원)
const SD_GRP = /total$|\((특정|직납)\)$|^송캉$/i;
const sdName = (n) => n.replace(/^롯데\s*\(\s*특정\s*\)$/, '롯데 특정').replace(/^롯데\s*\(\s*직납\s*\)$/, '롯데 직납').replace(/\s*total$/i, '').trim() || '전체';
function readStoreDaily(g, date, keep = 45) {
  let hr = 0;
  for (let r = 1; r <= 6 && !hr; r++) if (g.txt(r, 1) === '일자') hr = r;
  if (!hr) return null;
  const cols = [];
  let grp = '';
  const hdr = [...(g.rows.get(hr) || [])].sort((a, b) => a[0] - b[0]);
  for (const [c, v] of hdr) {
    if (c < 2) continue;
    const n = String(v).replace(/\s+/g, ' ').trim();
    if (!n) continue;
    if (SD_GRP.test(n)) {
      const top = /^total$/i.test(n) || /^롯데 total$/i.test(n);
      const name = sdName(n);
      cols.push({ c, n: name, k: top ? 'top' : 'grp' });
      if (!top) grp = name;
    } else cols.push({ c, n, k: 'store', g: grp });
  }
  const days = [];
  for (let r = hr + 1; r <= g.maxR; r++) {
    const d = serialDate(g.at(r, 1));
    if (!d) continue;
    const s = ymd(d);
    if (s > date) continue;
    const v = cols.map((x) => r0(g.at(r, x.c)));
    if (v.some((x) => x)) days.push({ d: s, v });
  }
  return { cols: cols.map(({ n, k, g: gg }) => ({ n, k, g: gg || '' })), days: days.slice(-keep) };
}

// daily 재고보고: 맨 위 '금일 재고' 표
function readInv(g) {
  let h = 0;
  for (let r = 1; r <= g.maxR && !h; r++) if (g.txt(r, 5) === '금일 재고') h = r;
  if (!h) return null;
  const dt = (r, c) => { const d = serialDate(g.at(r, c)); return d ? ymd(d) : ''; };
  const out = {
    calc: dt(h - 1, 4), // 시트의 TODAY() — 파일을 마지막으로 계산한 날
    inDate: dt(h - 1, 10),
    round: (/(\d+)\s*차/.exec(g.txt(h - 1, 12)) || /(\d+)\s*차/.exec(g.txt(h, 11)) || [])[1] || '',
    nextLabel: g.txt(h, 11),
    salesFrom: g.txt(h - 2, 7), // 예: '기준 : 8/9~8/22'
    row: h,
    rows: [],
  };
  let blank = 0;
  for (let r = h + 1; r <= h + 40 && blank < 2; r++) {
    const n = g.txt(r, 4);
    if (!n) { blank++; continue; }
    blank = 0;
    if (n === '품목명' || /재고 현황/.test(g.txt(r, 5))) break;
    const has = [5, 6, 7, 8, 11].some((c) => typeof g.at(r, c) === 'number');
    if (!has) continue; // 팽이 시식용처럼 숫자 없는 줄
    out.rows.push({
      n, stock: r0(g.at(r, 5)), lotte: r1(g.at(r, 6)), emart: r1(g.at(r, 7)), sum: r1(g.at(r, 8)),
      days: r1(g.at(r, 9)), dayTo: dt(r, 10), inQty: r0(g.at(r, 11)), after: r0(g.at(r, 12)), afterDays: r1(g.at(r, 13)), afterTo: dt(r, 14),
    });
  }
  return out.rows.length ? out : null;
}

// 매장별 직납 로스: 'Master발주,출고,직납 매출'(57MB) 원본 줄을 주 × 매장으로 합침
//  '2-3 직납로스 매장별 분류'는 A1에 손으로 고른 한 주만, '2-4 거래처별'은 9월 초에 멈춰 있어서 원본에서 직접 계산
//  3행 머리글로 열 찾기: year · 발주일 자(주차) · 거래처 · 거래처 2(매장) · 분류 2(품목) · direct/indirect · 입고 물량 · 폐기물량(kg)
function readStoreLoss(xml, sst, date, curWk, keep = 9) {
  const want = { year: /^year$/i, wk: /^발주일\s*자$/, ch: /^거래처$/, st: /^거래처\s*2$/, it: /^분류\s*2$/, di: /^direct\/indirect$/i, inKg: /^입고\s*물량$/, loss: /^폐기물량$/ };
  const pos = {};
  const y = +date.slice(0, 4);
  const acc = new Map(); // key ch|st → {ch, n, wk: Map(wk → [in, loss]), items: Map(wk → Map(item → loss))}
  const rowRe = /<row [^>]*?r="(\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g;
  const cRe = /<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  const cell = (c) => { const t = (c[2].match(/\bt="(\w+)"/) || [])[1] || ''; const v = ((c[3] || '').match(/<v>([^<]*)<\/v>/) || [])[1]; if (v === undefined) return undefined; return t === 's' ? sst[+v] : t === 'str' ? unxml(v) : +v; };
  let m, ready = false, maxC = 0;
  while ((m = rowRe.exec(xml))) {
    if (!m[2]) continue;
    const r = +m[1];
    if (!ready) {
      if (r > 6) return null;
      const row = new Map(); let c; cRe.lastIndex = 0;
      while ((c = cRe.exec(m[2]))) { const v = cell(c); if (v !== undefined) row.set(colNum(c[1]), String(v).replace(/\s+/g, ' ').trim()); }
      for (const [k, re] of Object.entries(want)) if (!pos[k]) for (const [col, t] of row) if (re.test(t)) { pos[k] = col; break; }
      if (Object.keys(want).every((k) => pos[k])) { ready = true; maxC = Math.max(...Object.values(pos)); }
      continue;
    }
    const v = {}; let c; cRe.lastIndex = 0;
    while ((c = cRe.exec(m[2]))) { const col = colNum(c[1]); if (col > maxC) break; for (const k in pos) if (pos[k] === col) v[k] = cell(c); }
    if (String(v.di || '').toLowerCase() !== 'direct' || v.year !== y || !isInt(v.wk) || (curWk && v.wk > curWk)) continue;
    const inKg = num(v.inKg), loss = num(v.loss);
    if (!inKg && !loss) continue;
    const ch = String(v.ch || '').trim(), n = String(v.st || '').trim() || ch;
    const key = ch + '|' + n;
    let o = acc.get(key); if (!o) acc.set(key, (o = { ch, n, wk: new Map(), items: new Map() }));
    const w = o.wk.get(v.wk) || [0, 0]; w[0] += inKg; w[1] += loss; o.wk.set(v.wk, w);
    if (loss) { const it = String(v.it || '').trim() || '기타'; const im = o.items.get(v.wk) || new Map(); im.set(it, (im.get(it) || 0) + loss); o.items.set(v.wk, im); }
  }
  if (!ready || !acc.size) return null;
  const weeks = [...new Set([...acc.values()].flatMap((o) => [...o.wk.keys()]))].sort((a, b) => a - b).slice(-keep);
  const itemNames = [...new Set([...acc.values()].flatMap((o) => weeks.flatMap((wk) => [...(o.items.get(wk)?.keys() || [])])))];
  const stores = [...acc.values()].map((o) => ({
    ch: o.ch, n: o.n,
    w: weeks.map((wk) => { const x = o.wk.get(wk) || [0, 0]; return [r1(x[0]), r1(x[1])]; }),
    it: weeks.map((wk) => itemNames.map((nm) => r1(o.items.get(wk)?.get(nm) || 0))),
  })).filter((o) => o.w.some((x) => x[0] || x[1]));
  return { weeks, items: itemNames, stores };
}

export async function readReportPack(book, date) {
  const r = { ch: [] };
  const pick = (re) => book.sheets.find((s) => re.test(s.name));
  const lean = async (re, maxC) => { const s = pick(re); if (!s) return null; return leanGrid(await book.zip.file(s.path).async('string'), book.sst, maxC); };
  const miss = [];
  for (const k of ['all', 'spec', 'lotteD', 'emart', 'farmer']) {
    try {
      const g = await lean(REP_SHEETS[k], 80);
      if (!g) { miss.push(CH_NAMES[k]); continue; }
      const d = readDaily(g, date);
      if (!d) { miss.push(CH_NAMES[k]); continue; }
      if (k === 'all') d.tgt = readTargets(g);
      r.items = r.items || d.items;
      r.ch.push({ k, name: CH_NAMES[k], ...d });
    } catch (err) { console.warn('보고서', k, err); miss.push(CH_NAMES[k]); }
  }
  try { const g = await lean(REP_SHEETS.storeD, 60); if (g) r.storeD = readStoreDaily(g, date); else miss.push('1-3 점포별 일간매출'); } catch (err) { console.warn('보고서 점포 일간', err); }
  try { const g = await lean(REP_SHEETS.inv, 16); if (g) r.inv = readInv(g); if (!r.inv) miss.push('daily 재고보고'); } catch (err) { console.warn('보고서 재고', err); }
  try {
    const sh = pick(REP_SHEETS.master);
    // 기준일이 든 주 (그 뒤 주는 발주 예정이라 뺌)
    const wks = r.ch[0]?.weeks || [];
    const y = +date.slice(0, 4);
    const cw = wks.find((w) => { const e = weekEnd(w.lab, y); return e && e >= date && addDaysStr(e, -6) <= date; });
    if (sh) r.storeLoss = readStoreLoss(await book.zip.file(sh.path).async('string'), book.sst, date, cw ? cw.wk : 0);
    if (!r.storeLoss) miss.push('Master발주,출고,직납 매출(매장별 로스)');
    else r.storeLoss.cur = cw ? cw.wk : 0;
  } catch (err) { console.warn('보고서 매장별 로스', err); }
  r.missing = miss;
  return r;
}

/* ================= 그리기 ================= */
const f0 = (v) => Math.round(num(v)).toLocaleString('ko-KR');
const f1 = (v) => (Math.round(num(v) * 10) / 10).toLocaleString('ko-KR', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
const f2 = (v) => (Math.round(num(v) * 100) / 100).toLocaleString('ko-KR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const mil = (won) => f1(num(won) / 1e6);
const pc1 = (r) => (r === null || r === undefined || !Number.isFinite(r) ? '-' : `${f1(r * 100)}%`);
const chg = (a, b) => (b ? a / b - 1 : null);
const chgTd = (a, b, good = 'up') => { const c = chg(a, b); if (c === null) return '<td>-</td>'; const cls = Math.abs(c) < 0.005 ? '' : (c > 0) === (good === 'up') ? 'sr-up' : 'sr-dn'; return `<td class="${cls}">${c >= 0 ? '+' : '−'}${Math.abs(Math.round(c * 100))}%</td>`; };
const chgTxt = (a, b) => { const c = chg(a, b); return c === null ? '-' : `${c >= 0 ? '+' : '−'}${Math.abs(Math.round(c * 100))}%`; };
const COL = (i) => `var(--sr${(i % 8) + 1})`;

function niceStep(raw) {
  const p = 10 ** Math.floor(Math.log10(raw || 1)), r = raw / p;
  return (r <= 1 ? 1 : r <= 2 ? 2 : r <= 2.5 ? 2.5 : r <= 5 ? 5 : 10) * p;
}
const specs = [];
const chartBox = (spec) => `<div class="sr-chart" data-ci="${specs.push(spec) - 1}" style="height:${spec.h || 240}px"></div>${legend(spec)}`;
function legend(spec) {
  const L = [...(spec.stacks || []), ...(spec.lines || [])].filter((x) => !x.noLegend);
  if (L.length < 2) return '';
  return `<div class="sr-legend">${L.map((x) => `<span><i style="background:${x.color}${x.dash ? ';height:0;border-top:2px dashed ' + x.color + ';background:none' : ''}"></i>${esc(x.name)}</span>`).join('')}</div>`;
}

// 세로 막대(쌓기) + 선, 축 하나. spec: {labels, tips?, stacks[{name,color,vals}], lines[{name,color,vals,dash}], refs[{v,label}], fmt, unit, hi, totals, minAuto}
function drawV(el, spec) {
  const W = Math.max(260, el.clientWidth), H = spec.h || 240;
  const L = 46, R = 14, T = 18, B = 26;
  const n = spec.labels.length;
  const S = spec.stacks || [], Ln = spec.lines || [], refs = spec.refs || [];
  const tot = Array.from({ length: n }, (_, i) => S.reduce((a, x) => a + Math.max(0, num(x.vals[i])), 0));
  const allV = [...tot, ...Ln.flatMap((x) => x.vals.filter((v) => v !== null && v !== undefined)), ...refs.map((x) => x.v)];
  let max = Math.max(...allV, 0) || 1, min = 0;
  if (spec.minAuto && !S.length) { const lo = Math.min(...allV.filter((v) => v > 0)); if (Number.isFinite(lo)) min = Math.max(0, lo - (max - lo) * 0.25); }
  const step = niceStep((max - min) / 4);
  min = Math.floor(min / step) * step;
  const top = Math.ceil(max / step) * step + (max % step === 0 ? 0 : 0);
  const y = (v) => T + (H - T - B) * (1 - (v - min) / (top - min || 1));
  const slot = (W - L - R) / n, x = (i) => L + slot * (i + 0.5);
  const fmt = spec.fmt || f1;
  const tf = (t) => (step < 1 ? t.toFixed(step < 0.1 ? 2 : 1) : f0(t));
  let svg = '';
  for (let t = min; t <= top + 1e-9; t += step) svg += `<line class="gl" x1="${L}" x2="${W - R}" y1="${y(t)}" y2="${y(t)}"/><text class="ax" x="${L - 6}" y="${y(t) + 4}" text-anchor="end">${tf(t)}</text>`;
  if (spec.unit) svg += `<text class="ax" x="2" y="10">${esc(spec.unit)}</text>`;
  if (S.length) {
    const bw = Math.max(3, Math.min(30, slot * 0.62));
    for (let i = 0; i < n; i++) {
      let acc = 0;
      S.forEach((s, j) => {
        const v = Math.max(0, num(s.vals[i]));
        if (!v) return;
        const y1 = y(acc + v), y0 = y(acc);
        const gap = acc > 0 ? 1 : 0; // 쌓인 칸 사이 틈
        const op = spec.open !== undefined && i >= spec.open ? ' opacity=".4"' : i === spec.hi || spec.hi === undefined || spec.hi < 0 ? '' : ' opacity=".8"';
        svg += `<rect x="${x(i) - bw / 2}" y="${y1}" width="${bw}" height="${Math.max(0.5, y0 - y1 - gap)}" rx="${j === S.length - 1 || S.length === 1 ? 2 : 0}" fill="${s.color}"${op}/>`;
        acc += v;
      });
      if (spec.totals && tot[i] && n <= 16) svg += `<text class="vl" x="${x(i)}" y="${y(tot[i]) - 5}" text-anchor="middle">${fmt(tot[i])}</text>`;
    }
  }
  for (const r of refs) svg += `<line class="ref" x1="${L}" x2="${W - R}" y1="${y(r.v)}" y2="${y(r.v)}"/><text class="rl" x="${W - R}" y="${y(r.v) - 5}" text-anchor="end">${esc(r.label)}</text>`;
  const op0 = spec.open !== undefined ? spec.open : n; // 진행 중 기간부터는 점선·빈 점
  for (const s of Ln) {
    const pts = s.vals.map((v, i) => (v === null || v === undefined ? null : [x(i), y(v)]));
    let d = '', dOpen = '', pen = false, prev = null;
    pts.forEach((p, i) => {
      if (!p) { pen = false; prev = null; return; }
      const c = `${p[0].toFixed(1)},${p[1].toFixed(1)}`;
      if (i >= op0 && !s.dash) { if (prev) dOpen += `M${prev[0].toFixed(1)},${prev[1].toFixed(1)}L${c}`; }
      else d += `${pen ? 'L' : 'M'}${c}`;
      pen = true; prev = p;
    });
    svg += `<path d="${d}" fill="none" stroke="${s.color}" stroke-width="2"${s.dash ? ' stroke-dasharray="5 4"' : ''}/>`;
    if (dOpen) svg += `<path d="${dOpen}" fill="none" stroke="${s.color}" stroke-width="2" stroke-dasharray="3 4" opacity=".7"/>`;
    if (!s.dash) pts.forEach((p, i) => { if (p && n <= 40) svg += i >= op0 ? `<circle cx="${p[0]}" cy="${p[1]}" r="${n > 20 ? 2.5 : 4}" fill="var(--panel)" stroke="${s.color}" stroke-width="2"/>` : `<circle cx="${p[0]}" cy="${p[1]}" r="${n > 20 ? 2.5 : 4}" fill="${s.color}" stroke="var(--panel)" stroke-width="2"/>`; });
    const li = pts.map((p, i) => (p ? i : -1)).filter((i) => i >= 0).pop();
    if (s.endLabel && li !== undefined) svg += `<text class="vl" x="${pts[li][0]}" y="${refs.some((r) => Math.abs(y(r.v) - pts[li][1]) < 18) ? pts[li][1] + 18 : pts[li][1] - 9}" text-anchor="middle">${fmt(s.vals[li])}</text>`;
  }
  const every = Math.max(1, Math.ceil(n / Math.max(1, (W - L - R) / (spec.xw || 38))));
  spec.labels.forEach((lb, i) => { if (i % every === 0 || i === n - 1 && n - 1 - (Math.floor((n - 1) / every) * every) >= every / 2) svg += `<text class="ax${i === spec.hi ? ' hi' : ''}" x="${x(i)}" y="${H - 8}" text-anchor="middle">${esc(lb)}</text>`; });
  for (let i = 0; i < n; i++) svg += `<rect class="hit" data-i="${i}" x="${L + slot * i}" y="${T}" width="${slot}" height="${H - T - B}"/>`;
  el.innerHTML = `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(spec.aria || '그래프')}">${svg}</svg><div class="sr-tip" hidden></div>`;
  hover(el, spec, (i) => x(i));
}
// 가로 막대 (재고 소요일 등): spec {rows[{n, a, b, warn}], aName, bName, ref{v,label}, unit, fmt}
function drawH(el, spec) {
  const W = Math.max(260, el.clientWidth);
  const rows = spec.rows, rh = 26, T = 18, B = 22, L = Math.min(130, W * 0.32), R = 40;
  const H = T + B + rows.length * rh;
  el.style.height = H + 'px';
  const max = Math.max(...rows.map((r) => Math.max(num(r.a), num(r.b))), spec.ref?.v || 0, 1);
  const step = niceStep(max / 4), top = Math.ceil(max / step) * step;
  const x = (v) => L + (W - L - R) * (v / top);
  const fmt = spec.fmt || f1;
  let svg = '';
  for (let t = 0; t <= top + 1e-9; t += step) svg += `<line class="gl" x1="${x(t)}" x2="${x(t)}" y1="${T}" y2="${H - B}"/><text class="ax" x="${x(t)}" y="${H - 6}" text-anchor="middle">${f0(t)}</text>`;
  rows.forEach((r, i) => {
    const y0 = T + i * rh;
    svg += `<text class="ax rowl${r.warn ? ' warn' : ''}" x="${L - 8}" y="${y0 + rh / 2 + 4}" text-anchor="end">${r.warn ? '⚠ ' : ''}${esc(r.n)}</text>`;
    if (num(r.b) > num(r.a)) svg += `<rect x="${L}" y="${y0 + 5}" width="${Math.max(0, x(r.b) - L)}" height="${rh - 10}" rx="2" fill="var(--sr3)" opacity=".35"/>`;
    svg += `<rect x="${L}" y="${y0 + 5}" width="${Math.max(r.a ? 2 : 0, x(r.a) - L)}" height="${rh - 10}" rx="2" fill="${r.warn ? 'var(--danger)' : 'var(--sr1)'}"/>`;
    svg += `<text class="vl" x="${x(Math.max(num(r.a), num(r.b))) + 5}" y="${y0 + rh / 2 + 4}">${fmt(r.a)}${num(r.b) > num(r.a) ? ` → ${fmt(r.b)}` : ''}</text>`;
    svg += `<rect class="hit" data-i="${i}" x="0" y="${y0}" width="${W}" height="${rh}"/>`;
  });
  if (spec.ref) svg += `<line class="ref" x1="${x(spec.ref.v)}" x2="${x(spec.ref.v)}" y1="${T}" y2="${H - B}"/><text class="rl" x="${x(spec.ref.v) + 4}" y="${T - 6}">${esc(spec.ref.label)}</text>`;
  el.innerHTML = `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(spec.aria || '그래프')}">${svg}</svg><div class="sr-tip" hidden></div>`;
  hover(el, spec, null);
}
// 마우스/손가락을 올리면 그 칸의 값
function hover(el, spec, xAt) {
  const tip = el.querySelector('.sr-tip');
  const show = (e) => {
    const t = e.target.closest('.hit');
    if (!t) { tip.hidden = true; return; }
    const i = +t.dataset.i;
    tip.innerHTML = spec.tip(i);
    tip.hidden = false;
    const box = el.getBoundingClientRect();
    const px = xAt ? xAt(i) : e.clientX - box.left;
    const w = tip.offsetWidth;
    tip.style.left = Math.max(0, Math.min(box.width - w, px - w / 2)) + 'px';
    tip.style.top = (xAt ? 4 : Math.max(0, e.clientY - box.top - tip.offsetHeight - 10)) + 'px';
    el.querySelectorAll('.hit.on').forEach((x) => x.classList.remove('on'));
    t.classList.add('on');
  };
  el.onpointermove = show;
  el.onpointerdown = show;
  el.onpointerleave = () => { tip.hidden = true; el.querySelectorAll('.hit.on').forEach((x) => x.classList.remove('on')); };
}
function drawAll(root) {
  root.querySelectorAll('.sr-chart').forEach((el) => {
    const sp = specs[+el.dataset.ci];
    if (!sp) return;
    if (sp.kind === 'h') drawH(el, sp); else drawV(el, sp);
    el.dataset.w = el.clientWidth;
  });
}
const tipRows = (title, rows) => `<b>${esc(title)}</b>${rows.map(([c, n, v]) => `<div>${c ? `<i style="background:${c}"></i>` : ''}${esc(n)} <span>${v}</span></div>`).join('')}`;

/* ---------- 상태 ---------- */
const LS = 'jy-strep';
const st = (() => { try { return { tab: 'sales', ch: 'all', per: 'd', met: 's', sper: 'w', lby: 'type', ...JSON.parse(localStorage.getItem(LS) || '{}') }; } catch { return { tab: 'sales', ch: 'all', per: 'd', met: 's', sper: 'w' }; } })();
const save = () => { try { localStorage.setItem(LS, JSON.stringify(st)); } catch { /* */ } };
const seg = (key, opts) => `<div class="seg sr-seg" data-k="${key}">${opts.map(([v, l]) => `<button type="button" data-v="${v}" class="${st[key] === v ? 'on' : ''}">${l}</button>`).join('')}</div>`;

const TABS = [['sales', '💰 매출'], ['store', '🏬 점포 매출'], ['order', '🚚 발주-입고'], ['loss', '🗑 로스'], ['inv', '📦 재고']];

/* ---------- ① 매출 ---------- */
const MET = { s: { name: '매출', unit: '백만원', fmt: f2, tf: f1 }, kg: { name: '물량', unit: 'kg', fmt: f0, tf: f0 }, p: { name: '단가', unit: '원/kg', fmt: f0, tf: f0 } };
const sumP = (rows, i) => { const s = rows.reduce((a, x) => a + num(x.s[i]), 0), k = rows.reduce((a, x) => a + num(x.kg[i]), 0); return k ? (s * 1e6) / k : 0; };
const agg = (rows, met, i = 0) => (met === 'p' ? (rows.length === 1 ? num(rows[0].p[i]) : sumP(rows, i)) : rows.reduce((a, x) => a + num(x[met][i]), 0)); // 한 기간 단가는 시트 값 그대로
const weekEnd = (lab, year) => { const m = /(\d{1,2})\/(\d{1,2})\s*[-~]\s*(\d{1,2})\/(\d{1,2})/.exec(lab || ''); if (!m) return ''; let y = year; if (+m[3] < +m[1]) y++; return `${y}-${String(m[3]).padStart(2, '0')}-${String(m[4]).padStart(2, '0')}`; };

function salesTab(s, r) {
  const C = r.ch.find((x) => x.k === st.ch) || r.ch[0];
  if (!C) return '<p class="muted">daily report 시트를 읽지 못했습니다.</p>';
  const items = C.items || r.items || [];
  const M = MET[st.met];
  const date = s.date, curM = +date.slice(5, 7), y = +date.slice(0, 4);
  let periods = [], title = '', summary = '';
  if (st.per === 'd') {
    periods = C.days.map((d) => ({ lab: md(d.d), sub: wdOf(d.d), full: `${md(d.d)} (${wdOf(d.d)})`, row: d, key: d.d }));
    const cur = C.days.filter((d) => +d.d.slice(5, 7) === curM), n = cur.length;
    const lastDay = cur.length ? +cur[cur.length - 1].d.slice(8) : 0;
    const prev = C.days.filter((d) => +d.d.slice(5, 7) !== curM && +d.d.slice(8) <= lastDay);
    const a = agg(cur, st.met), b = agg(prev, st.met);
    title = '일별';
    summary = n ? `${curM}월 1~${lastDay}일 ${st.met === 'p' ? '평균 단가' : '누계'} <b>${M.tf(a)}${M.unit}</b>${prev.length ? ` · 전월 같은 기간 ${M.tf(b)} 대비 <b class="${a >= b === (st.met !== 'p' || true) ? '' : ''}">${chgTxt(a, b)}</b>` : ''}${st.met === 's' && s.kpi?.progress ? ` · 영업일 진도 ${Math.round(s.kpi.progress * 100)}%` : ''}` : '이번 달 일별 실적이 없습니다.';
  } else if (st.per === 'w') {
    periods = C.weeks.slice(-12).map((w) => ({ lab: `w${w.wk}`, full: `w${w.wk} ${w.lab}`, row: w, key: w.wk, open: weekEnd(w.lab, y) > date }));
    const done = periods.filter((p) => !p.open), a = done[done.length - 1], b = done[done.length - 2];
    title = '주별';
    summary = a ? `다 끝난 마지막 주 <b>${esc(a.full)}</b> ${M.name} <b>${M.tf(agg([a.row], st.met))}${M.unit}</b>${b ? ` · 전주 대비 <b>${chgTxt(agg([a.row], st.met), agg([b.row], st.met))}</b>` : ''}` : '';
  } else {
    const ms = Object.keys(C.months).map(Number).sort((a, b) => a - b);
    periods = ms.map((m) => ({ lab: `${m}월`, full: `${m}월${m === curM ? ' (진행 중)' : ''}`, row: C.months[m], key: m, open: m === curM }));
    const a = C.months[curM], b = C.months[curM - 1];
    const tg = C.k === 'all' ? C.tgt?.[curM] : 0;
    title = '월별';
    const ah = C.ahead?.n && st.met !== 'p' ? C.ahead[st.met] : 0;
    summary = a ? `${curM}월(진행 중) ${M.name} <b>${M.tf(agg([a], st.met))}${M.unit}</b>${st.met === 's' && tg ? ` · 월 목표 ${f1(tg)} 대비 <b>${Math.round((a.s[0] / tg) * 100)}%</b> (영업일 진도 ${Math.round((s.kpi?.progress || 0) * 100)}%)` : ''}${b ? ` · 전월 ${M.tf(agg([b], st.met))}` : ''}${ah ? `<br><small class="muted">※ 시트 월 합계에 기준일(${md(s.date)}) 뒤 날짜(직납 발주 예정 등) ${M.tf(ah)}${M.unit}이 들어 있어요. 기준일까지는 ${M.tf(agg([a], st.met) - ah)}${M.unit}</small>` : ''}` : '';
  }
  const hi = periods.length - 1;
  const stacks = st.met === 'p' ? [] : items.map((n, i) => ({ name: n, color: COL(i), vals: periods.map((p) => num(p.row[st.met][i + 1])) }));
  const lines = st.met === 'p' ? [{ name: '평균 단가', color: 'var(--text)', vals: periods.map((p) => p.row.p[0] || null), endLabel: true }] : [];
  if (st.per === 'm' && C.k === 'all' && st.met === 's' && C.tgt) lines.push({ name: '월 목표', color: 'var(--muted)', dash: true, vals: periods.map((p) => C.tgt[p.key] || null) });
  const openAt = periods.findIndex((p) => p.open);
  const spec = {
    labels: periods.map((p) => p.lab), hi, stacks, lines, open: openAt >= 0 ? openAt : undefined, unit: M.unit, fmt: M.tf, totals: st.met !== 'p', minAuto: st.met === 'p', h: 250, xw: st.per === 'd' ? 30 : 40,
    aria: `${C.name} ${title} ${M.name}`,
    tip: (i) => { const p = periods[i]; const rows = st.met === 'p' ? [[null, '평균', `${f0(p.row.p[0])}원/kg`], ...items.map((n, j) => [COL(j), n, f0(p.row.p[j + 1])])] : [[null, '합계', `${M.fmt(p.row[st.met][0])}`], ...items.map((n, j) => [COL(j), n, M.fmt(p.row[st.met][j + 1])]).filter((x) => x[2] !== '0' && x[2] !== '0.00')]; return tipRows(p.full, rows); },
  };
  // 표: 최근 기간이 위
  const showTgt = st.per === 'm' && C.k === 'all' && st.met === 's' && C.tgt;
  const trs = [...periods].reverse().map((p, idx, arr) => {
    const nx = arr[idx + 1];
    const v = p.row[st.met];
    const cls = [p.open ? 'sr-open' : '', idx >= 14 ? 'sr-more' : ''].filter(Boolean).join(' ');
    return `<tr${cls ? ` class="${cls}"` : ''}><th>${esc(p.full)}</th><td><b>${M.fmt(v[0])}</b></td>${showTgt ? `<td>${C.tgt[p.key] ? f1(C.tgt[p.key]) : '-'}</td><td>${C.tgt[p.key] ? `${Math.round((v[0] / C.tgt[p.key]) * 100)}%` : '-'}</td>` : ''}${items.map((_, j) => `<td>${num(v[j + 1]) ? M.fmt(v[j + 1]) : '-'}</td>`).join('')}${nx ? chgTd(v[0], nx.row[st.met][0]) : '<td>-</td>'}</tr>`;
  }).join('');
  const table = `<table class="kt sr-t"><thead><tr><th>${title}</th><th>합계</th>${showTgt ? '<th>목표</th><th>달성</th>' : ''}${items.map((n, j) => `<th><i class="sw" style="background:${COL(j)}"></i>${esc(n)}</th>`).join('')}<th>직전 대비</th></tr></thead><tbody>${trs}</tbody></table>`;
  return `
    <div class="sr-ctl">${seg('ch', r.ch.map((x) => [x.k, x.name]))}</div>
    <div class="sr-ctl">${seg('per', [['d', '일'], ['w', '주'], ['m', '월']])}${seg('met', [['s', '매출'], ['kg', '물량'], ['p', '단가']])}</div>
    <p class="sr-sum">${summary}</p>
    ${chartBox(spec)}
    <div class="tbl-wrap">${table}</div>
    ${periods.length > 14 ? `<button type="button" class="btn sm sr-moreBtn">▾ 전체 ${periods.length}개 보기</button>` : ''}
    <p class="muted sm sr-foot">원본: ${esc(C.k === 'all' ? "'1 daily report(일자별 품목실적)'" : `'daily report(${C.name.replace(' ', '')})'`)} · 매출 백만원(환율 ${s.kpi?.fx || 18.5}) · 단가 = 매출 ÷ 물량 · ${st.per === 'd' ? '전월 1일부터 기준일까지' : st.per === 'w' ? '최근 12주, 주 = 일~토' : '이번 달은 진행 중'}${st.per !== 'd' ? ' · 흐린 줄 = 진행 중' : ''}</p>`;
}

/* ---------- ② 점포 매출 ---------- */
function storeTab(s, r) {
  const x = s.x || {};
  const y = +s.date.slice(0, 4), curM = +s.date.slice(5, 7);
  const wkLab = new Map((r.ch?.[0]?.weeks || []).map((w) => [w.wk, w.lab]));
  let data = null, periods = [];
  if (st.sper === 'm' && x.storeM) { data = x.storeM; periods = Object.keys(data.months).map(Number).sort((a, b) => a - b).map((m) => ({ lab: `${m}월`, full: `${m}월${m === curM ? ' (진행 중)' : ''}`, v: data.months[m], open: m === curM })); }
  else if (st.sper === 'w' && x.storeW) { data = x.storeW; periods = data.weeks.map((w) => ({ lab: `w${w.wk}`, full: `w${w.wk}${wkLab.get(w.wk) ? ' ' + wkLab.get(w.wk) : ''}`, v: w.v, open: weekEnd(wkLab.get(w.wk), y) > s.date })); }
  else if (st.sper === 'd' && r.storeD) { data = r.storeD; periods = data.days.slice(-31).map((d) => ({ lab: md(d.d), full: `${md(d.d)} (${wdOf(d.d)})`, v: d.v })); }
  const ctl = `<div class="sr-ctl">${seg('sper', [['d', '일'], ['w', '주'], ['m', '월']])}</div>`;
  if (!data || !periods.length) return ctl + '<p class="muted">이 기간의 점포 시트를 읽지 못했습니다. (일별은 파일을 다시 불러오면 생깁니다)</p>';
  const cols = data.cols.map((c, i) => ({ ...c, i }));
  const grps = cols.filter((c) => c.k === 'grp' && periods.some((p) => num(p.v[c.i])));
  const spec = {
    labels: periods.map((p) => p.lab), hi: periods.length - 1, unit: '백만원', fmt: f1, h: 240, open: (() => { const o = periods.findIndex((p) => p.open); return o >= 0 ? o : undefined; })(), xw: st.sper === 'd' ? 30 : 40,
    lines: grps.map((g, j) => ({ name: g.n, color: COL(j), vals: periods.map((p) => num(p.v[g.i]) / 1e6) })),
    aria: '채널별 점포 매출',
    tip: (i) => tipRows(periods[i].full, grps.map((g, j) => [COL(j), g.n, mil(periods[i].v[g.i])])),
  };
  const done = periods.filter((p) => !p.open);
  const a = done[done.length - 1], b = done[done.length - 2], c3 = done[done.length - 3];
  const falling = (i) => a && b && c3 && a.v[i] < b.v[i] && b.v[i] < c3.v[i] && a.v[i] > 0;
  const W = st.sper === 'w' ? x.storeW : null;
  const avg5 = W?.avg5, avgP = W?.avgP?.v && W.avgP.from ? W.avgP : null;
  const per = st.sper === 'm' ? '월' : st.sper === 'w' ? '주' : '일';
  // 표: 기간이 아래로(최근이 위), 채널·점포는 옆으로. 맨 아래 = 직전 대비·평균 줄
  const rows = [...periods].reverse();
  const LIM = 8;
  const chgS = (c, x1, x0) => (c.k === 'store' && num(x0) < 100000 ? '<td>-</td>' : chgTd(x1, x0)); // 점포 기준값이 0.1백만원 미만이면 % 생략(작은 값끼리 +400% 같은 소음)
  const vt = (cs, first) => {
    const head = `<tr><th>${first}</th>${cs.map((c) => `<th${c.k === 'top' ? ' class="sr-colTot"' : ''}>${esc(c.n)}${c.k === 'store' && falling(c.i) ? ' <small class="sr-dn" title="다 끝난 최근 3기간 연속 감소">⚠</small>' : ''}</th>`).join('')}</tr>`;
    const body = rows.map((p, idx) => `<tr class="${[p.open ? 'sr-open' : '', p === a ? 'sr-last' : '', idx >= LIM ? 'sr-more' : ''].filter(Boolean).join(' ')}"><th>${esc(p.full)}${p === a ? ' <small>◀ 지난' + per + '</small>' : ''}</th>${cs.map((c) => `<td${c.k === 'top' ? ' class="sr-colTot"' : ''}>${num(p.v[c.i]) ? mil(p.v[c.i]) : '-'}</td>`).join('')}</tr>`).join('');
    const foot = [
      a && b ? `<tr class="sr-foot-row"><th>지난${per} 직전 대비</th>${cs.map((c) => chgS(c, a.v[c.i], b.v[c.i])).join('')}</tr>` : '',
      avg5 ? `<tr class="sr-foot-row"><th>최근 5주 평균</th>${cs.map((c) => `<td>${num(avg5[c.i]) ? mil(avg5[c.i]) : '-'}</td>`).join('')}</tr>` : '',
      avg5 && a ? `<tr class="sr-foot-row"><th>지난주 vs 5주 평균</th>${cs.map((c) => chgS(c, a.v[c.i], avg5[c.i])).join('')}</tr>` : '',
      avgP ? `<tr class="sr-foot-row"><th>w${avgP.from}~w${avgP.to} 평균</th>${cs.map((c) => `<td>${num(avgP.v[c.i]) ? mil(avgP.v[c.i]) : '-'}</td>`).join('')}</tr>` : '',
    ].join('');
    return `<div class="tbl-wrap"><table class="kt sr-t sr-vt"><thead>${head}</thead><tbody>${body}${foot}</tbody></table></div>`;
  };
  const topI = cols.findIndex((c) => c.k === 'top' && /전체|^total/i.test(c.n));
  const ti = topI;
  const fallN = cols.filter((c) => c.k === 'store' && falling(c.i)).length;
  const summary = a ? `${esc(a.full)} 전체 <b>${ti >= 0 ? mil(a.v[ti]) : '-'}백만원</b>${b && ti >= 0 ? ` · 직전 대비 <b>${chgTxt(a.v[ti], b.v[ti])}</b>` : ''}${avg5 && ti >= 0 ? ` · 최근 5주 평균 ${mil(avg5[ti])} 대비 <b>${chgTxt(a.v[ti], avg5[ti])}</b>` : ''}${fallN ? ` · 3기간 연속 감소 <b class="sr-dn">${fallN}곳</b>` : ''}` : '';
  const chanTbl = vt([...(ti >= 0 ? [cols[ti]] : []), ...grps], `채널 (백만원)`);
  const storeTbls = grps.map((g) => {
    const kids = cols.filter((c) => c.k === 'store' && c.g === g.n && periods.some((p) => num(p.v[c.i])));
    if (!kids.length) return '';
    const warn = kids.filter((c) => falling(c.i)).length;
    return `<details class="sr-det"${warn ? ' open' : ''}><summary>${esc(g.n)} 점포 ${kids.length}곳${warn ? ` <b class="sr-dn">⚠ 연속 감소 ${warn}곳</b>` : ''}</summary>${vt(kids, `${esc(g.n)} (백만원)`)}</details>`;
  }).join('');
  return `${ctl}<p class="sr-sum">${summary}</p>${chartBox(spec)}
    <h4 class="sr-h4">채널별</h4>${chanTbl}
    ${periods.length > LIM ? `<button type="button" class="btn sm sr-moreBtn" data-n="${periods.length}">▾ 전체 ${periods.length}개 보기</button>` : ''}
    <h4 class="sr-h4">점포별 <small class="muted">채널을 누르면 펼침 · 연속 감소 점포가 있으면 펼쳐져 있음</small></h4>${storeTbls}
    <p class="muted sm sr-foot">원본: ${st.sper === 'm' ? "'1-1 점포별 월매출'" : st.sper === 'w' ? "'1-2 점포별 주간매출'(최근 5주 평균·특정 기간 평균은 시트 2~3행)" : "'1-3 점포별 일간매출'(발주일 기준)"} · ⚠ = 다 끝난 최근 3기간 연속 감소 · 흐린 줄 = 진행 중</p>`;
}

/* ---------- ③ 발주-입고 ---------- */
function orderTab(s) {
  const O0 = s.x?.orders;
  if (!O0?.length) return '<p class="muted">\'2-1 (직납)발주-입고량 차이\' 시트를 읽지 못했습니다.</p>';
  const wks = [...new Set(O0.flatMap((o) => o.weeks.map((w) => w.wk)))].sort((a, b) => a - b).slice(-10);
  const O = O0.filter((o) => o.weeks.some((w) => wks.includes(w.wk) && w.order > 0)); // 최근 10주에 발주 없는 채널(케이마켓 등)은 뺌
  const stale = O0.filter((o) => !O.includes(o)).map((o) => o.name);
  const rate = (o, wk) => { const w = o.weeks.find((x) => x.wk === wk); return w && w.order ? w.ship / w.order : null; };
  const spec = {
    labels: wks.map((w) => `w${w}`), hi: wks.length - 1, unit: '이행률 %', fmt: (v) => f0(v), h: 230, minAuto: true,
    lines: O.map((o, j) => ({ name: o.name, color: COL(j), vals: wks.map((wk) => { const v = rate(o, wk); return v === null ? null : v * 100; }), endLabel: O.length === 1 })),
    refs: [{ v: 100, label: '100% = 발주만큼 출고' }],
    aria: '직납 발주 대비 출고 이행률',
    tip: (i) => tipRows(`w${wks[i]}`, O.map((o, j) => { const w = o.weeks.find((x) => x.wk === wks[i]); return [COL(j), o.name, w ? `${f0(w.ship)} / ${f0(w.order)}kg (${pc1(w.ship / w.order)})` : '-']; })),
  };
  const lastWk = wks[wks.length - 1];
  const summary = O.map((o) => { const v = rate(o, lastWk); return v === null ? '' : `${esc(o.name)} <b class="${v < 0.9 ? 'sr-dn' : ''}">${pc1(v)}</b>`; }).filter(Boolean).join(' · ');
  const table = `<table class="kt sr-t"><thead><tr><th>주차</th>${O.map((o) => `<th colspan="3" class="sr-grp">${esc(o.name)}</th>`).join('')}</tr><tr><th></th>${O.map(() => '<th>발주</th><th>출고</th><th>이행률</th>').join('')}</tr></thead><tbody>
    ${[...wks].reverse().map((wk) => `<tr><th>w${wk}</th>${O.map((o) => { const w = o.weeks.find((x) => x.wk === wk); if (!w) return '<td>-</td><td>-</td><td>-</td>'; const v = w.order ? w.ship / w.order : null; return `<td>${f0(w.order)}</td><td>${f0(w.ship)}</td><td class="${v !== null && v < 0.9 ? 'sr-dn' : ''}">${pc1(v)}</td>`; }).join('')}</tr>`).join('')}</tbody></table>`;
  const skus = O.filter((o) => o.skus?.length).map((o) => `<div class="sr-mini"><b>${esc(o.name)}</b><ul>${o.skus.filter((k) => k.short > 0).map((k) => `<li><span>${esc(k.n)}</span><span>미납 <b>${f0(k.short)}</b> / 발주 ${f0(k.order)}kg</span></li>`).join('') || '<li class="muted">미납 없음</li>'}</ul></div>`).join('');
  return `<p class="sr-sum">w${lastWk} 이행률 — ${summary}</p>${chartBox(spec)}
    <div class="tbl-wrap">${table}</div>
    ${skus ? `<h4 class="sr-h4">최근 4주 미납 많은 SKU</h4><div class="sr-minis">${skus}</div>` : ''}
    <p class="muted sm sr-foot">원본: '2-1 (직납)발주-입고량 차이' · 이행률 = 출고 ÷ 발주(kg) · 90% 미만 빨강 · 마지막 주는 진행 중일 수 있음${stale.length ? ` · 최근 10주 발주 없음: ${esc(stale.join(', '))}` : ''}</p>`;
}

/* ---------- ④ 로스 ---------- */
function lossTab(s, r) {
  const LT = s.x?.lossType, LD = s.x?.lossDirect, SL = r?.storeLoss;
  if (!LT && !LD && !SL) return '<p class="muted">로스 시트를 읽지 못했습니다.</p>';
  const curM = +s.date.slice(5, 7);
  const tg = LD?.target || 0.03;
  let html = '';
  if (LT) {
    const ms = Object.keys(LT.months).map(Number).sort((a, b) => a - b);
    const TY = [['direct', '직납'], ['wh', '창고'], ['spec', '특정 폐기'], ['oneplus', '특정 1+1']];
    const byItem = st.lby === 'item';
    const openM = ms.indexOf(curM) >= 0 ? ms.indexOf(curM) : undefined;
    const spec = {
      labels: ms.map((m) => `${m}월`), hi: ms.indexOf(curM), unit: 'kg', open: openM, fmt: f0, totals: false, h: 230,
      stacks: byItem
        ? LT.items.map((n, j) => ({ name: n, color: COL(j), vals: ms.map((m) => num(LT.months[m].items?.[j])) }))
        : TY.filter(([k]) => k !== 'oneplus').map(([k, n], j) => ({ name: n, color: COL(j), vals: ms.map((m) => num(LT.months[m][k]?.loss)) })), // 1+1은 합계에 안 들어가서 막대에서 뺌(표에만)
      aria: byItem ? '월별 품목별 로스 kg' : '월별 유형별 로스 kg',
      tip: (i) => { const o = LT.months[ms[i]]; const t = `${ms[i]}월${ms[i] === curM ? ' (진행 중)' : ''}`; return byItem ? tipRows(t, [[null, '합계', `${f0(o.total)}kg`], ...LT.items.map((n, j) => [COL(j), n, `${f1(o.items?.[j])}kg`]).filter((x) => x[2] !== '0.0kg')]) : tipRows(t, [...TY.map(([k, n], j) => [k === 'oneplus' ? null : COL(j), n, `${f0(o[k]?.loss)}kg${o[k]?.rate ? ` (${pc1(o[k].rate)})` : ''}`]), [null, '로스율(1+1 제외)', pc1(o.rate)]]); },
    };
    const rateSpec = {
      labels: ms.map((m) => `${m}월`), hi: ms.indexOf(curM), unit: '로스율 %', open: openM, fmt: f1, h: 190,
      lines: [
        { name: '전체 (1+1 제외)', color: 'var(--sr1)', vals: ms.map((m) => LT.months[m].rate * 100) },
        { name: '직납', color: 'var(--sr2)', vals: ms.map((m) => (LT.months[m].direct?.rate ? LT.months[m].direct.rate * 100 : null)) },
        { name: '특정 폐기', color: 'var(--sr3)', vals: ms.map((m) => (LT.months[m].spec?.rate ? LT.months[m].spec.rate * 100 : null)) },
      ],
      refs: [{ v: tg * 100, label: `직납 목표 ${f0(tg * 100)}%` }],
      aria: '월별 유형별 로스율',
      tip: (i) => { const o = LT.months[ms[i]]; return tipRows(`${ms[i]}월`, [[null, '전체', `${pc1(o.rate)} (${f0(o.total)} / ${f0(o.qty)}kg)`], ...TY.filter(([k]) => o[k]?.rate).map(([k, n]) => [null, n, `${pc1(o[k].rate)} (${f0(o[k].loss)} / ${f0(o[k].qty)}kg)`])]); },
    };
    const cur = LT.months[curM], prev = LT.months[curM - 1];
    const cell = (o, k) => (o[k]?.loss ? `${f0(o[k].loss)}${o[k].rate ? `<br><small class="${k === 'direct' && o[k].rate > tg ? 'sr-dn' : 'muted'}">${pc1(o[k].rate)}</small>` : ''}` : '-');
    html += `<p class="sr-sum">${cur ? `${curM}월(진행 중) 로스 <b>${f0(cur.total)}kg</b> · 물량 대비 <b>${pc1(cur.rate)}</b>${prev ? ` · 전월 ${pc1(prev.rate)}` : ''} · 직납 ${pc1(cur.direct?.rate)}(목표 ${f0(tg * 100)}%) · 특정 폐기 ${pc1(cur.spec?.rate)}${cur.oneplus?.loss ? ` · 1+1 ${f0(cur.oneplus.loss)}kg 별도` : ''}` : ''}</p>
      <div class="sr-ctl">${seg('lby', [['type', '유형별'], ['item', '품목별']])}</div>
      <h4 class="sr-h4">월별 ${byItem ? '품목별' : '유형별'} 로스 (kg) <small class="muted">${byItem ? '직납 + 창고 + 특정 폐기, 1+1 제외' : '직납 + 창고 + 특정 폐기 = 합계, 1+1은 표에만'}</small></h4>${chartBox(spec)}
      <h4 class="sr-h4">월별 로스율 <small class="muted">유형마다 그 유형 물량 대비</small></h4>${chartBox(rateSpec)}
      <h4 class="sr-h4">월별 유형별 (kg · 물량 대비 %)</h4>
      <div class="tbl-wrap"><table class="kt sr-t"><thead><tr><th>월</th>${TY.map(([, n], j) => `<th>${j < 3 ? `<i class="sw" style="background:${COL(j)}"></i>` : ''}${n}</th>`).join('')}<th>합계<br><small>1+1 제외</small></th><th>판매 물량</th><th>로스율</th></tr></thead><tbody>
      ${[...ms].reverse().map((m) => { const o = LT.months[m]; return `<tr${m === curM ? ' class="sr-open"' : ''}><th>${m}월${m === curM ? ' (진행 중)' : ''}</th>${TY.map(([k]) => `<td>${cell(o, k)}</td>`).join('')}<td><b>${f0(o.total)}</b></td><td>${f0(o.qty)}</td><td>${pc1(o.rate)}</td></tr>`; }).join('')}</tbody></table></div>
      <h4 class="sr-h4">월별 품목별 (kg, 1+1 제외)</h4>
      <div class="tbl-wrap"><table class="kt sr-t"><thead><tr><th>월</th><th>합계</th>${LT.items.map((n, j) => `<th><i class="sw" style="background:${COL(j)}"></i>${esc(n)}</th>`).join('')}</tr></thead><tbody>
      ${[...ms].reverse().map((m) => { const o = LT.months[m]; const mx = Math.max(...(o.items || []).map(num)); return `<tr${m === curM ? ' class="sr-open"' : ''}><th>${m}월${m === curM ? ' (진행 중)' : ''}</th><td><b>${f0(o.total)}</b></td>${LT.items.map((_, i) => `<td${num(o.items?.[i]) && num(o.items[i]) === mx ? ' class="sr-max"' : ''}>${num(o.items?.[i]) ? f0(o.items[i]) : '-'}</td>`).join('')}</tr>`; }).join('')}</tbody></table></div>`;
    if (cur && LT.items?.length) html += `<h4 class="sr-h4">${curM}월 품목별 · 유형별 (kg)</h4><div class="tbl-wrap"><table class="kt sr-t"><thead><tr><th>유형</th>${LT.items.map((n) => `<th>${esc(n)}</th>`).join('')}</tr></thead><tbody>
      ${TY.filter(([k]) => cur[k]).map(([k, n]) => `<tr><th>${n}</th>${LT.items.map((_, i) => `<td>${num(cur[k].items[i]) ? f1(cur[k].items[i]) : '-'}</td>`).join('')}</tr>`).join('')}
      <tr class="tot"><th>합계 (1+1 제외)</th>${LT.items.map((_, i) => `<td>${num(cur.items[i]) ? f1(cur.items[i]) : '-'}</td>`).join('')}</tr></tbody></table></div>`;
  }
  if (LD?.weeks?.length) {
    const W = LD.weeks;
    const spec = {
      labels: W.map((w) => `w${w.wk}`), hi: W.length - 1, unit: '%', fmt: f1, h: 200,
      lines: [{ name: '직납 로스율', color: 'var(--sr2)', vals: W.map((w) => w.rate * 100), endLabel: true }],
      refs: [{ v: tg * 100, label: `목표 ${f0(tg * 100)}%` }],
      aria: '주별 직납 로스율',
      tip: (i) => tipRows(`w${W[i].wk}`, [[null, '로스', `${f1(W[i].loss)}kg`], [null, '물량', `${f0(W[i].qty)}kg`], [null, '로스율', pc1(W[i].rate)]]),
    };
    html += `<h4 class="sr-h4">주별 직납 로스율 (1+1 포함)</h4>${chartBox(spec)}
      <div class="tbl-wrap"><table class="kt sr-t"><thead><tr><th>주</th><th>직납 로스 kg</th><th>물량 kg</th><th>로스율</th></tr></thead><tbody>
      ${[...W].reverse().map((w) => `<tr><th>w${w.wk}</th><td>${f1(w.loss)}</td><td>${f0(w.qty)}</td><td class="${w.rate > tg ? 'sr-dn' : 'sr-up'}">${pc1(w.rate)}</td></tr>`).join('')}</tbody></table></div>`;
  }
  if (SL?.stores?.length) html += storeLossHtml(SL);
  return html + `<p class="muted sm sr-foot">원본: '2-2 특정 로스 유형별 분류'(월별·유형별 물량 대비·품목) · '2-2 직납로스(일, 주, 월)'(주별 직납, 1+1 포함·목표 ${f0(tg * 100)}%)${SL ? " · 'Master발주,출고,직납 매출'(매장별 직납 로스: 발주 주차·direct 줄의 폐기물량 ÷ 입고 물량)" : ''} · 합계 = 직납 + 창고 + 특정 폐기</p>`;
}

// 매장별 직납 로스 (원본 줄 합계)
function storeLossHtml(SL) {
  const W = SL.weeks, ci = W.indexOf(SL.cur);
  const doneIdx = W.map((wk, i) => i).filter((i) => !SL.cur || W[i] < SL.cur);
  const last = doneIdx[doneIdx.length - 1], last4 = doneIdx.slice(-4);
  const chs = [...new Set(SL.stores.map((o) => o.ch))].filter((c) => SL.stores.some((o) => o.ch === c && o.w.some((x) => x[1])));
  const chSum = (c, i, k) => SL.stores.filter((o) => o.ch === c).reduce((a, o) => a + num(o.w[i][k]), 0);
  const spec = {
    labels: W.map((wk) => `w${wk}`), hi: last, unit: 'kg', open: ci >= 0 ? ci : undefined, fmt: f1, totals: true, h: 220,
    stacks: chs.map((c, j) => ({ name: c, color: COL(j), vals: W.map((_, i) => chSum(c, i, 1)) })),
    aria: '주별 채널별 직납 로스 kg',
    tip: (i) => tipRows(`w${W[i]}${i === ci ? ' (진행 중)' : ''}`, chs.map((c, j) => { const l = chSum(c, i, 1), n = chSum(c, i, 0); return [COL(j), c, `${f1(l)}kg${n ? ` · 입고 ${f0(n)} (${pc1(l / n)})` : ''}`]; })),
  };
  const S = SL.stores.map((o) => {
    const l4 = last4.reduce((a, i) => a + num(o.w[i][1]), 0), n4 = last4.reduce((a, i) => a + num(o.w[i][0]), 0);
    const it = SL.items.map((n, j) => [n, last4.reduce((a, i) => a + num(o.it[i][j]), 0)]).filter((x) => x[1]).sort((a, b) => b[1] - a[1]);
    return { ...o, l4, n4, rate: n4 ? l4 / n4 : null, lw: last !== undefined ? o.w[last] : [0, 0], it };
  }).filter((o) => o.l4 || o.n4).sort((a, b) => b.l4 - a.l4);
  const tot4 = S.reduce((a, o) => a + o.l4, 0), totN = S.reduce((a, o) => a + o.n4, 0);
  const top = S.filter((o) => o.l4).slice(0, 3);
  const sum = `최근 4주(w${W[last4[0]]}~w${W[last]}) 직납 로스 <b>${f1(tot4)}kg</b> · 입고 대비 <b>${pc1(totN ? tot4 / totN : null)}</b>${top.length ? ` · 많은 매장 ${top.map((o) => `${esc(o.n)} ${f1(o.l4)}kg`).join(', ')}` : ''}`;
  const wkTbl = `<table class="kt sr-t"><thead><tr><th rowspan="2">주</th>${chs.map((c) => `<th colspan="2" class="sr-grp">${esc(c)}</th>`).join('')}<th colspan="2" class="sr-grp">합계</th></tr><tr>${[...chs, ''].map(() => '<th>로스 kg</th><th>입고 대비</th>').join('')}</tr></thead><tbody>
    ${W.map((wk, i) => i).reverse().map((i) => { const cells = chs.map((c) => [chSum(c, i, 1), chSum(c, i, 0)]); const tl = cells.reduce((a, x) => a + x[0], 0), tn = cells.reduce((a, x) => a + x[1], 0); return `<tr class="${i === ci ? 'sr-open' : i === last ? 'sr-last' : ''}"><th>w${W[i]}${i === ci ? ' (진행 중)' : i === last ? ' <small>◀ 지난주</small>' : ''}</th>${[...cells, [tl, tn]].map(([l, n]) => `<td>${l ? f1(l) : '-'}</td><td>${n ? pc1(l / n) : '-'}</td>`).join('')}</tr>`; }).join('')}</tbody></table>`;
  const stTbl = `<table class="kt sr-t"><thead><tr><th>매장</th><th>채널</th><th>최근 4주<br>로스 kg</th><th>입고 kg</th><th>입고 대비</th><th>지난주<br>로스 kg</th><th>많이 나온 품목 (4주)</th></tr></thead><tbody>
    ${S.map((o) => `<tr class="${o.rate !== null && o.rate > 0.05 ? 'sr-fall' : ''}"><th>${esc(o.n)}</th><td class="sr-l">${esc(o.ch)}</td><td><b>${o.l4 ? f1(o.l4) : '-'}</b></td><td>${f0(o.n4)}</td><td class="${o.rate !== null && o.rate > 0.03 ? 'sr-dn' : ''}">${pc1(o.rate)}</td><td>${o.lw[1] ? f1(o.lw[1]) : '-'}</td><td class="sr-l">${o.it.slice(0, 3).map(([n, v]) => `${esc(n)} ${f1(v)}`).join(' · ') || '-'}</td></tr>`).join('')}</tbody></table>`;
  return `<h4 class="sr-h4">매장별 직납 로스 <small class="muted">원본 발주 줄 합계 · 입고 물량 기준</small></h4>
    <p class="sr-sum">${sum}</p>${chartBox(spec)}
    <div class="tbl-wrap">${wkTbl}</div>
    <h4 class="sr-h4">매장별 (최근 4주 · 로스 많은 순)</h4><div class="tbl-wrap">${stTbl}</div>
    <p class="muted sm">※ 입고 대비 % 는 매장 입고 물량 기준이라 위 '주별 직납 로스율'(2-2 직납로스 시트 물량 기준)과 분모가 달라요. 로스 kg은 같아요(w49 31kg). 빨간 줄 = 입고 대비 5% 넘는 매장.</p>`;
}

/* ---------- ⑤ 재고 ---------- */
function invTab(r) {
  const I = r.inv;
  if (!I) return '<p class="muted">\'daily 재고보고\' 시트의 \'금일 재고\' 표를 읽지 못했습니다. (파일을 다시 불러오면 생깁니다)</p>';
  const rows = I.rows;
  // 빨강 = 다음 입고 전에 바닥(입고일 모르면 7일 미만), 주황 = 입고해도 7일 안에 바닥
  const short = (x) => x.sum > 0 && (I.inDate && x.dayTo ? x.dayTo < I.inDate : x.days < 7);
  const thin = (x) => x.sum > 0 && !short(x) && x.afterDays < 7;
  const low = rows.filter(short), lean = rows.filter(thin);
  const spec = {
    kind: 'h', aria: '품목별 재고 예상 소요일',
    rows: rows.map((x) => ({ n: x.n, a: x.days, b: x.afterDays, warn: short(x) })),
    ref: { v: 7, label: '7일' }, fmt: f1,
    tip: (i) => { const x = rows[i]; return tipRows(x.n, [[null, '금일 재고', `${f0(x.stock)}박스`], [null, '일평균 판매', `${f1(x.sum)}박스`], ['var(--sr1)', '지금 재고로', `${f1(x.days)}일 (${x.dayTo ? md(x.dayTo) : '-'})`], ['var(--sr3)', `입고 ${f0(x.inQty)} 후`, `${f1(x.afterDays)}일 (${x.afterTo ? md(x.afterTo) : '-'})`]]); },
  };
  const names = (L) => L.slice(0, 4).map((x) => `${esc(x.n)} ${f1(x.days)}일`).join(', ') + (L.length > 4 ? ' …' : '');
  const summary = `${I.round ? `${I.round}차 ` : ''}다음 입고 <b>${I.inDate ? md(I.inDate) : '-'}</b> · 입고 전에 떨어지는 품목 <b class="${low.length ? 'sr-dn' : ''}">${low.length}개</b>${low.length ? ` (${names(low)})` : ''}${lean.length ? ` · 입고 후에도 7일 안에 떨어지는 품목 <b class="sr-warn">${lean.length}개</b> (${lean.slice(0, 3).map((x) => `${esc(x.n)} ${f1(x.afterDays)}일`).join(', ')})` : ''}`;
  const table = `<table class="kt sr-t"><thead><tr><th rowspan="2">품목</th><th rowspan="2">금일 재고<br><small>박스</small></th><th colspan="3" class="sr-grp">일평균 판매 (박스)</th><th colspan="2" class="sr-grp">지금 재고로</th><th colspan="4" class="sr-grp">다음 입고 후</th></tr><tr><th>롯데</th><th>이마트</th><th>합계</th><th>소요일</th><th>소진 예상일</th><th>입고량</th><th>재고</th><th>소요일</th><th>소진 예상일</th></tr></thead><tbody>
    ${rows.map((x) => `<tr class="${short(x) ? 'sr-fall' : ''}"><th>${short(x) ? '⚠ ' : ''}${esc(x.n)}</th><td><b>${f0(x.stock)}</b></td><td>${x.lotte ? f1(x.lotte) : '-'}</td><td>${x.emart ? f1(x.emart) : '-'}</td><td>${f1(x.sum)}</td><td class="${short(x) ? 'sr-dn' : ''}">${f1(x.days)}일</td><td>${x.dayTo ? md(x.dayTo) : '-'}</td><td>${f0(x.inQty)}</td><td>${f0(x.after)}</td><td class="${thin(x) ? 'sr-warn' : ''}">${f1(x.afterDays)}일</td><td>${x.afterTo ? md(x.afterTo) : '-'}</td></tr>`).join('')}</tbody></table>`;
  return `<p class="sr-sum">${summary}</p>
    <div class="sr-legend"><span><i style="background:var(--sr1)"></i>지금 재고로 버티는 날</span><span><i style="background:var(--sr3);opacity:.35"></i>다음 입고 후</span><span><i style="background:var(--danger)"></i>⚠ 입고 전에 떨어짐</span></div>
    ${chartBox(spec)}
    <div class="tbl-wrap">${table}</div>
    <p class="muted sm sr-foot">원본: 'daily 재고보고' ${I.row}행 '금일 재고' 표(맨 위 = 최신 차수) · ${esc(I.nextLabel)} · 시트 날짜 ${I.calc ? md(I.calc) : '-'}(파일을 연 날 기준 TODAY) · 소요일 = 재고 ÷ 일평균 판매(롯데+이마트)${I.salesFrom ? ` · 판매량 ${esc(I.salesFrom)}` : ''} · 주황 = 입고 후에도 7일 미만</p>`;
}

/* ---------- 화면 ---------- */
let ro = null;
export function renderReport(root, s) {
  specs.length = 0;
  const r = s.r;
  if (!r && !s.x) { root.innerHTML = '<div class="card empty">이 기준일 자료는 보고서 기능 전에 불러온 것이라 보고용 시트가 없습니다. 같은 파일을 📂 다시 불러와 주세요.</div>'; return; }
  const R = r || { ch: [] };
  let body = '';
  try {
    body = st.tab === 'sales' ? salesTab(s, R) : st.tab === 'store' ? storeTab(s, R) : st.tab === 'order' ? orderTab(s) : st.tab === 'loss' ? lossTab(s, R) : invTab(R);
  } catch (err) { console.error(err); body = `<p class="muted">⚠ 이 탭을 그리지 못했습니다: ${esc(err.message || err)}</p>`; }
  const T = TABS.find((x) => x[0] === st.tab) || TABS[0];
  root.innerHTML = `
    <div class="sr-tabs" role="tablist">${TABS.map(([k, l]) => `<button type="button" role="tab" data-tab="${k}" class="${st.tab === k ? 'on' : ''}">${l}</button>`).join('')}</div>
    <div class="card sr-page">
      <div class="sr-head"><h3>${T[1]}</h3><span class="muted sm">${md(s.date)} 기준 · ${esc(s.file || '')}</span></div>
      ${!r ? '<p class="muted sm">⚠ 이 기준일은 보고서 기능 전에 불러와서 매출·점포 일별·재고 탭이 비어 있습니다. 같은 파일을 다시 불러오면 채워집니다.</p>' : ''}
      ${r?.missing?.length ? `<p class="muted sm">⚠ 못 찾은 시트: ${esc(r.missing.join(', '))}</p>` : ''}
      ${body}
    </div>`;
  drawAll(root);
  root.classList.remove('sr-all');
  root.querySelectorAll('.sr-moreBtn').forEach((b) => { const n = root.querySelectorAll('.sr-t tbody tr').length; const nn = b.dataset.n || n; b.onclick = () => { const on = root.classList.toggle('sr-all'); root.querySelectorAll('.sr-moreBtn').forEach((x) => { x.textContent = on ? '▴ 접기' : `▾ 전체 ${x.dataset.n || nn}개 보기`; }); }; });
  root.querySelector('.sr-tabs').onclick = (e) => { const b = e.target.closest('[data-tab]'); if (!b) return; st.tab = b.dataset.tab; save(); renderReport(root, s); };
  root.querySelectorAll('.sr-seg').forEach((g) => { g.onclick = (e) => { const b = e.target.closest('[data-v]'); if (!b) return; st[g.dataset.k] = b.dataset.v; save(); renderReport(root, s); }; });
  if (ro) ro.disconnect();
  ro = new ResizeObserver(() => { root.querySelectorAll('.sr-chart').forEach((el) => { if (+el.dataset.w !== el.clientWidth) { const sp = specs[+el.dataset.ci]; if (sp) { if (sp.kind === 'h') drawH(el, sp); else drawV(el, sp); el.dataset.w = el.clientWidth; } } }); });
  ro.observe(root);
}
export function stopReport() { if (ro) { ro.disconnect(); ro = null; } }
