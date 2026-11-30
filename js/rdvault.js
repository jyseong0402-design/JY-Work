// 📥 RD 보관함: 이번 달 RD를 이 기기(IndexedDB)에 월별로 보관하고, 그 RD로 만들 수 있는 백업자료를 한꺼번에 만듦
// 외부 서버를 쓰지 않음(요금 없음). 파일은 이 기기 브라우저 안에만 저장됨
import { loadXLSX } from './excel.js';
import { store, todayStr } from './store.js';
import { readPartnerLedgers, readAccountLedgers, readReceipts, readEnergyRd, readCapexSource, buildArAp, buildInternal, buildPacking, buildEnergy, buildRawMaterial, buildCapex, detectBook } from './closing.js';
import { readAggregate, buildVerification } from './freight.js';

const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const ym = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
const md = (t) => { const d = new Date(t); return `${d.getMonth() + 1}/${d.getDate()}`; };
const kb = (n) => `${Math.max(1, Math.round(n / 1024)).toLocaleString()}KB`;

const RD_TYPES = { partner: '거래처원장', account: '계정별원장', receipts: '기간별입고현황', agg: '운반비 집계', energy: '전력·에너지 사용현황', capexSrc: '대흥 통합 Capex Actual' };
// 자료별: 필요한 RD 종류, 지난달 파일 보관 위치
const OUTPUTS = [
  { kind: 'arap', label: '💳 채권·채무', need: ['partner'] },
  { kind: 'arapList', label: '💳 채권·채무 (송이애 원장형)', need: ['partner'] },
  { kind: 'prepay', label: '💰 선급금', need: ['partner'] },
  { kind: 'internal', label: '🔁 내부거래 집계', need: ['account'] },
  { kind: 'freight', label: '🚚 운반비 검증', need: ['account', 'agg'] },
  { kind: 'packing', label: '📦 포장소모품비', need: ['account', 'receipts'] },
  { kind: 'energy', label: '⚡ 전력비·수도광열비', need: ['energy'] },
  { kind: 'rawmat', label: '🌾 Raw Material', need: ['receipts'] },
  { kind: 'capex', label: '🏗 CAPEX 재분류 검증', need: ['capexSrc'] },
];

/* ---------- IndexedDB ---------- */
function openDb(name, store, opts) {
  return new Promise((res, rej) => {
    const r = indexedDB.open(name, 1);
    r.onupgradeneeded = () => { if (!r.result.objectStoreNames.contains(store)) r.result.createObjectStore(store, opts); };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
const tx = async (db, store, mode, fn) => { const d = await db; return new Promise((res, rej) => { const t = d.transaction(store, mode); const out = fn(t.objectStore(store)); t.oncomplete = () => res(out?.result ?? out); t.onerror = () => rej(t.error); }); };
const rdDb = () => openDb('jywork-rd', 'files', { keyPath: 'id' });
const rdAll = async () => { const d = await rdDb(); return new Promise((res, rej) => { const q = d.transaction('files').objectStore('files').getAll(); q.onsuccess = () => res(q.result || []); q.onerror = () => rej(q.error); }); };
const rdPut = (v) => tx(rdDb(), 'files', 'readwrite', (s) => s.put(v));
const rdDel = (id) => tx(rdDb(), 'files', 'readwrite', (s) => s.delete(id));
// 지난번 만든 파일: 운반비는 jywork-freight/'last', 나머지는 jywork-closing/kind (자료생성 화면과 같은 곳)
const savedDb = (kind) => (kind === 'freight' ? ['jywork-freight', 'last'] : ['jywork-closing', kind]);
async function getSaved(kind) {
  const [db, key] = savedDb(kind);
  const d = await openDb(db, 'files');
  return new Promise((res) => { const q = d.transaction('files').objectStore('files').get(key); q.onsuccess = () => res(q.result || null); q.onerror = () => res(null); });
}
async function putSaved(kind, v) { const [db, key] = savedDb(kind); return tx(openDb(db, 'files'), 'files', 'readwrite', (s) => s.put(v, key)); }

/* ---------- RD 종류 알아보기 ---------- */
async function classify(XLSX, name, buf) {
  const f = [{ name, buf }];
  const types = [];
  let period = '', month = null, first = null, accts = null;
  try { if (readPartnerLedgers(XLSX, f).rows.length) types.push('partner'); } catch { /* 아님 */ }
  try {
    const a = readAccountLedgers(XLSX, f);
    if (a.rows.length) {
      types.push('account');
      const ds = a.rows.map((r) => r.date).sort((x, y) => x - y);
      const p = (d) => `${d.getMonth() + 1}/${d.getDate()}`;
      period = `${ds[0].getFullYear()}.${p(ds[0])}~${p(ds[ds.length - 1])}`;
      month = ym(ds[ds.length - 1]); first = ym(ds[0]);
      // 계정 목록(코드·이름) — 월마감 현황의 '필요파일' 자동 체크에 씀
      const seen = new Map();
      for (const r of a.rows) { if (seen.size >= 600) break; const c = String(r.acctCode || ''); if (c && !seen.has(c)) seen.set(c, String(r.cells['계정명'] ?? r.cells['계정과목'] ?? r.cells['계정'] ?? '').trim()); }
      accts = [...seen].map(([c, n]) => `${c}|${n}`);
    }
  } catch { /* 아님 */ }
  try {
    const r = readReceipts(XLSX, f);
    if (r.rows.length) {
      types.push('receipts');
      const ds = r.rows.map((x) => x.date).sort((x, y) => x - y);
      if (!month) month = ym(ds[ds.length - 1]); if (!first) first = ym(ds[0]);
      if (!period) period = `${ds[0].getMonth() + 1}/${ds[0].getDate()}~${ds[ds.length - 1].getMonth() + 1}/${ds[ds.length - 1].getDate()}`;
    }
  } catch { /* 아님 */ }
  try { if (readCapexSource(XLSX, f)) types.push('capexSrc'); } catch { /* 아님 */ }
  try {
    const e = readEnergyRd(XLSX, f);
    if (e.length) {
      types.push('energy');
      let k = 0;
      for (const s of e) for (const [key, r] of s.L.blocks[0].rows) if (key > k && s.L.meters.some((mt) => { const v = s.get(r, mt.c); return typeof v === 'number' && v !== 0; })) k = key;
      if (k) { if (!month) month = `${Math.floor(k / 100)}-${String(k % 100).padStart(2, '0')}`; if (!period) period = `${Math.floor(k / 100)}년 ${k % 100}월`; }
    }
  } catch { /* 아님 */ }
  try {
    const g = readAggregate(XLSX, buf);
    if (g && g.cols?.length) { types.push('agg'); if (!month) month = `${g.year}-${String(g.month).padStart(2, '0')}`; if (!period) period = `${g.year}년 ${g.month}월`; }
  } catch { /* 아님 */ }
  return { types, period, month, first, accts };
}


/* ---------- 📁 폴더 연결 (PC 크롬·엣지: File System Access) ----------
   연도 폴더(예: 2026년)를 한 번 고르면: 'N월_RD' 폴더 → RD 읽기, 'N-1월' 폴더 → 지난달 완성본, 'N월' 폴더 → 만든 파일 저장 */
const fsOk = () => typeof window !== 'undefined' && 'showDirectoryPicker' in window;
const fold = { root: null, perm: 'none', prevNames: {} };
const fdb = () => openDb('jywork-folders', 'h');
async function getRoot() { const d = await fdb(); return new Promise((res) => { const q = d.transaction('h').objectStore('h').get('root'); q.onsuccess = () => res(q.result || null); q.onerror = () => res(null); }); }
const putRoot = (h) => tx(fdb(), 'h', 'readwrite', (s) => s.put(h, 'root'));
async function checkPerm(ask) {
  if (!fold.root) { fold.perm = 'none'; return false; }
  const opt = { mode: 'readwrite' };
  let p = await fold.root.queryPermission(opt);
  if (p !== 'granted' && ask) p = await fold.root.requestPermission(opt);
  fold.perm = p;
  return p === 'granted';
}
const mNum = (ym0) => +ym0.split('-')[1];
const prevYmOf = (ym0) => { const [y, m] = ym0.split('-').map(Number); return m === 1 ? `${y - 1}-12` : `${y}-${String(m - 1).padStart(2, '0')}`; };
async function subDir(re, create) {
  for await (const [name, h] of fold.root.entries()) if (h.kind === 'directory' && re.test(name.trim())) return h;
  return create ? fold.root.getDirectoryHandle(create, { create: true }) : null;
}
const rdDirRe = (m) => new RegExp(`^0?${m}월[ _-]*RD$`, 'i');
const outDirRe = (m) => new RegExp(`^0?${m}월$`);
async function listXlsx(dir) {
  const out = [];
  if (!dir) return out;
  for await (const [name, h] of dir.entries()) if (h.kind === 'file' && /\.xls[xm]?$/i.test(name) && !name.startsWith('~$')) out.push(await h.getFile());
  return out;
}
// 지난달 폴더에서 자료별 완성본 찾기 (시트 구성으로 판단, 같은 종류가 여럿이면 최근 수정본)
async function prevFromFolder() {
  const pm = mNum(prevYmOf(st.month));
  if (mNum(st.month) === 1) return 0; // 1월은 전년도 폴더라 연결 범위 밖
  const dir = await subDir(outDirRe(pm));
  const files = await listXlsx(dir);
  if (!files.length) return 0;
  const { default: JSZip } = await import('./vendor/jszip.mjs');
  const best = {};
  for (const f of files) {
    try {
      const buf = await f.arrayBuffer();
      const d = await detectBook(JSZip, buf);
      const kinds = [];
      if (d.kinds.includes('arapList')) kinds.push('arapList');
      else if (d.kinds.includes('ar') || d.kinds.includes('ap')) kinds.push('arap');
      if (d.kinds.includes('prepay') && !kinds.includes('arap')) kinds.push('prepay');
      if (d.kinds.includes('internal')) kinds.push('internal');
      if (d.kinds.includes('packing')) kinds.push('packing');
      if (d.kinds.includes('energy')) kinds.push('energy');
      if (d.kinds.includes('rawmat')) kinds.push('rawmat');
      if (d.kinds.includes('capex')) kinds.push('capex');
      if (d.sheets.some((n) => /^운반비\d+월$/.test(n)) && d.sheets.includes('계정원장')) kinds.push('freight');
      for (const k of kinds) if (!best[k] || f.lastModified > best[k].f.lastModified) best[k] = { f, buf };
    } catch { /* 엑셀이 아니거나 잠김 */ }
  }
  let n = 0;
  for (const [k, { f, buf }] of Object.entries(best)) {
    await putSaved(k, { name: f.name, data: new Uint8Array(buf), at: Date.now(), fromFolder: prevYmOf(st.month) });
    fold.prevNames[k] = f.name;
    n++;
  }
  for (const o of OUTPUTS) { try { st.saved[o.kind] = await getSaved(o.kind); } catch { /* 무시 */ } }
  return n;
}
// 'N월_RD' 폴더의 RD를 보관함으로 (이 달로 보관, 이미 넣은 같은 파일은 건너뜀)
async function rdFromFolder() {
  const dir = await subDir(rdDirRe(mNum(st.month)));
  if (!dir) return { found: false, added: 0 };
  const files = await listXlsx(dir);
  const fresh = files.filter((f) => !st.files.some((x) => x.month === st.month && x.name === f.name && x.size === f.size && (x.lastModified || 0) >= f.lastModified));
  if (fresh.length) await addFiles(fresh, { forceMonth: st.month });
  return { found: true, added: fresh.length, total: files.length, name: dir.name };
}
// 만든 파일 이름: 지난달 파일 이름의 달 표기를 이번 달로 (없으면 앱 기본 이름)
export function renameMonth(name, fromYm, toYm) {
  if (!name) return null;
  const [fy, fm] = fromYm.split('-').map(Number), [ty, tm] = toYm.split('-').map(Number);
  const yy = (y) => String(y).slice(2), mm = (m) => String(m).padStart(2, '0');
  const pairs = [
    [`${yy(fy)}${mm(fm)}`, `${yy(ty)}${mm(tm)}`], [`${fy}.${mm(fm)}`, `${ty}.${mm(tm)}`], [`${fy}.${fm}`, `${ty}.${tm}`],
    [`${yy(fy)}년${mm(fm)}월`, `${yy(ty)}년${mm(tm)}월`], [`${yy(fy)}년 ${fm}월`, `${yy(ty)}년 ${tm}월`], [`${yy(fy)}년${fm}월`, `${yy(ty)}년${tm}월`],
    [`${fy}년 ${fm}월`, `${ty}년 ${tm}월`], [`${fy}년${mm(fm)}월`, `${ty}년${mm(tm)}월`],
  ];
  for (const [a, b] of pairs) if (name.includes(a)) return name.split(a).join(b);
  const re = new RegExp(`(^|[^0-9])0?${fm}월`);
  if (re.test(name)) return name.replace(re, (m0, p1) => `${p1}${tm}월`);
  return null;
}
async function saveToFolder(fileName, data) {
  const dir = await subDir(outDirRe(mNum(st.month)), `${mNum(st.month)}월`);
  let name = fileName;
  // 같은 이름 파일이 이미 있으면 덮어쓰지 않고 '_자동' 붙여 저장
  try { await dir.getFileHandle(name); name = name.replace(/(\.xlsx)$/i, '_자동$1'); } catch { /* 없음 */ }
  const fh = await dir.getFileHandle(name, { create: true });
  const w = await fh.createWritable();
  await w.write(data);
  await w.close();
  return `${dir.name}\\${name}`;
}
function renderFolder() {
  const box = $('#rdFolder');
  if (!box) return;
  if (!fsOk()) { box.innerHTML = '<p class="muted sm">📁 폴더 연결은 PC의 크롬·엣지에서만 됩니다. 이 기기에서는 위 칸에 파일을 넣어 주세요.</p>'; return; }
  renderYearFolder(box);
  box.insertAdjacentHTML('afterbegin', `${rdfHtml()}<hr class="rd-fold-hr">`);
}
function renderYearFolder(box) {
  const m = mNum(st.month), pm = mNum(prevYmOf(st.month));
  if (!fold.root) {
    box.innerHTML = `<div class="rd-fold"><div><b>📁 연도 폴더 연결 <small class="muted">(자료생성용, 선택)</small></b><div class="muted sm">연도 폴더(예: <code>2026년</code>)를 한 번 고르면 <code>${m}월_RD</code>의 RD를 읽고, <code>${pm}월</code>의 지난달 완성본을 쓰고, 만든 파일을 <code>${m}월</code> 폴더에 저장합니다.</div></div><button class="btn primary" id="rdPick">연도 폴더 선택</button></div>`;
    return;
  }
  if (fold.perm !== 'granted') {
    box.innerHTML = `<div class="rd-fold"><div><b>📁 연결된 폴더: ${esc(fold.root.name)}</b><div class="muted sm">브라우저를 새로 열면 보안상 한 번 허용이 필요합니다.</div></div><span><button class="btn primary" id="rdGrant">폴더 접근 허용</button> <button class="btn sm" id="rdPick">다른 폴더</button></span></div>`;
    return;
  }
  box.innerHTML = `<div class="rd-fold"><div><b>📁 ${esc(fold.root.name)}</b> <span class="muted sm">· RD: <code>${m}월_RD</code> · 지난달: <code>${pm}월</code> · 저장: <code>${m}월</code></span><div class="sm" id="rdFoldMsg">${esc(fold.msg || '')}</div></div>
    <span><button class="btn primary" id="rdFoldRun">⚡ 폴더 RD 읽고 만들기</button> <button class="btn sm" id="rdFoldRead">폴더 다시 읽기</button> <button class="btn sm" id="rdPick">다른 폴더</button></span></div>`;
}
async function folderRead() {
  fold.msg = '폴더를 읽는 중…'; renderFolder();
  try {
    const r = await rdFromFolder();
    const n = await prevFromFolder();
    const pm = mNum(prevYmOf(st.month));
    fold.msg = `${r.found ? `${r.name}: RD ${r.total}개 중 새 파일 ${r.added}개 보관` : `${mNum(st.month)}월_RD 폴더가 없습니다`} · ${pm}월 폴더에서 지난달 완성본 ${n}개 찾음`;
  } catch (e) { fold.msg = '⚠ 폴더를 읽지 못했습니다: ' + (e.message || e); }
  render();
}
async function initFolder() {
  if (!fsOk()) { renderFolder(); return; }
  try { fold.root = await getRoot(); } catch { fold.root = null; }
  if (fold.root) await checkPerm(false).catch(() => {});
  renderFolder();
  // 이미 허용된 상태로 열리면, 이 달 RD 폴더에 새 파일이 있는지 알려 줌
  if (fold.perm === 'granted') {
    try {
      const dir = await subDir(rdDirRe(mNum(st.month)));
      const files = await listXlsx(dir);
      const fresh = files.filter((f) => !st.files.some((x) => x.month === st.month && x.name === f.name && x.size === f.size));
      if (fresh.length) { fold.msg = `🔔 ${dir.name}에 새 RD ${fresh.length}개 — '폴더 RD 읽고 만들기'를 누르세요`; renderFolder(); }
    } catch { /* 무시 */ }
  }
}

/* ---------- 📂 RD 폴더 연결 (예: 업무\0.RD) ----------
   종류별 하위 폴더(계정별원장·월수불현황·기간별출고현황 …)에 '회사_YYMM.xlsx' / '회사_YYMM-YYMM.xlsx'로 쌓아 두는 폴더.
   한 번 고르면 보관함을 열거나 달을 바꿀 때마다 그 달 파일을 자동으로 보관함에 넣음 (읽기 전용, 폴더 안 파일은 건드리지 않음) */
const rdf = { dir: null, perm: 'none', msg: '', busy: false };
async function getRdRoot() { const d = await fdb(); return new Promise((res) => { const q = d.transaction('h').objectStore('h').get('rdroot'); q.onsuccess = () => res(q.result || null); q.onerror = () => res(null); }); }
const putRdRoot = (h) => tx(fdb(), 'h', 'readwrite', (s) => s.put(h, 'rdroot'));
async function rdfPerm(ask) {
  if (!rdf.dir) { rdf.perm = 'none'; return false; }
  let p = await rdf.dir.queryPermission({ mode: 'read' });
  if (p !== 'granted' && ask) p = await rdf.dir.requestPermission({ mode: 'read' });
  rdf.perm = p;
  return p === 'granted';
}
// 파일 이름의 달: '_2610' · '_2601-2608'(기간) · '2026년10월' · '2026.10' → ['2026-10', …] (없으면 null)
export function nameMonths(name) {
  const base = String(name).replace(/\.[^.]+$/, '');
  const yy = (s) => +s >= 20 && +s <= 39;
  const k = (y, m) => `${y}-${String(m).padStart(2, '0')}`;
  let m = base.match(/(?:^|\D)(\d{2})(0[1-9]|1[0-2])\s*[-~]\s*(\d{2})(0[1-9]|1[0-2])(?=$|\D)/);
  if (m && yy(m[1]) && yy(m[3])) {
    const out = [];
    for (let y = 2000 + +m[1], mo = +m[2]; y * 100 + mo <= (2000 + +m[3]) * 100 + +m[4]; mo === 12 ? (y++, mo = 1) : mo++) out.push(k(y, mo));
    return out.length ? out : null;
  }
  const all = [...base.matchAll(/(?:^|\D)(\d{2})(0[1-9]|1[0-2])(?=$|\D)/g)].filter((x) => yy(x[1]));
  if (all.length) { const x = all[all.length - 1]; return [k(2000 + +x[1], +x[2])]; }
  m = base.match(/(20[2-3]\d)\s*[년.\-_]\s*(0?[1-9]|1[0-2])(?:\s*월|(?=$|\D))/);
  return m ? [k(+m[1], +m[2])] : null;
}
const SKIP_DIR = /^(결과|result|output|old|backup|백업|archive|보관)/i;
async function walkXlsx(dir, path = '', depth = 0, out = []) {
  for await (const [name, h] of dir.entries()) {
    if (h.kind === 'directory') { if (depth < 4 && !SKIP_DIR.test(name.trim())) await walkXlsx(h, `${path}${name}\\`, depth + 1, out); }
    else if (/\.xls[xm]?$/i.test(name) && !name.startsWith('~$')) out.push({ h, name, path: path + name });
  }
  return out;
}
// 이미 확인한 파일(이름·크기·수정시각)의 종류를 기억 → 보관함이 모르는 파일은 다시 읽지 않음
const SCAN_KEY = 'jy-rdscan';
const scanCache = () => { try { return JSON.parse(localStorage.getItem(SCAN_KEY) || '{}'); } catch { return {}; } };
const saveScan = (c) => { try { localStorage.setItem(SCAN_KEY, JSON.stringify(c)); } catch { /* 무시 */ } };
const RDF_MAX = 10 * 1048576; // 폴더 자동 연결로 여는 파일 크기 상한 (계정별원장 기간 파일이 최대 약 8MB)
async function rdfScan() {
  if (!rdf.dir || rdf.perm !== 'granted' || rdf.busy) return;
  rdf.busy = true; rdf.msg = '폴더를 확인하는 중…'; rdf.list = null; renderFolder();
  try {
    const all = await walkXlsx(rdf.dir);
    const month = st.month;
    const cache = scanCache();
    const hits = [], big = [];
    for (const x of all) {
      const ms = nameMonths(x.name);
      if (!ms || !ms.includes(month)) continue;
      const f = await x.h.getFile();
      // 큰 파일(Daily Report·거래처 Master 등 수십~100MB)은 브라우저가 열다 멈추므로 읽지 않음 — RD는 보통 몇 MB
      if (f.size > RDF_MAX) { big.push(x.name); continue; }
      const sig = `${x.path}|${f.size}|${f.lastModified}`;
      if (cache[sig] && !cache[sig].length) continue; // 보관함이 모르는 파일 (이미 확인함)
      hits.push({ f, sig, path: x.path, range: ms.length > 1 });
    }
    // 다른 폴더에 같은 이름이 있으면(예: 외상매출금\대흥_관리항목원장_2610 / 외상매입금\대흥_관리항목원장_2610) 폴더 이름을 앞에 붙여 따로 보관
    const nameCount = {};
    hits.forEach((x) => { nameCount[x.f.name] = (nameCount[x.f.name] || 0) + 1; });
    // 1.40.1까지는 같은 이름끼리 서로 덮어써 하나만 남았음 → 폴더에서 온 그 옛 항목(이름·크기 같음)은 지우고 폴더 이름 붙은 것으로 다시 넣음
    const dupOld = st.files.filter((y) => y.month === month && nameCount[y.name] > 1 && hits.some((x) => x.f.name === y.name && x.f.size === y.size));
    for (const y of dupOld) await rdDel(y.id);
    if (dupOld.length) st.files = await rdAll();
    hits.forEach((x) => {
      if (nameCount[x.f.name] > 1) {
        const parts = x.path.split('\\');
        x.f = new File([x.f], `${parts[parts.length - 2] || '폴더'} ${x.f.name}`, { lastModified: x.f.lastModified, type: x.f.type });
      }
    });
    const have = (f) => st.files.some((y) => y.month === month && y.name === f.name && y.size === f.size && (y.lastModified || 0) >= f.lastModified);
    const fresh = hits.filter((x) => !have(x.f));
    const added = [], unknown = [], failed = [];
    // 한 파일씩 읽고 바로 기록 (중간에 실패해도 다음에 처음부터 다시 읽지 않음), 사이사이 화면이 멈추지 않게 쉼
    for (let i = 0; i < fresh.length; i++) {
      const x = fresh[i];
      rdf.msg = `폴더를 확인하는 중… (${i + 1}/${fresh.length}) ${x.f.name}`; renderFolder();
      await new Promise((r) => setTimeout(r, 30));
      try {
        const r = await addFiles([x.f], { forceMonth: month, onlyKnown: true, quiet: true });
        const types = r.types[x.f.name] || [];
        cache[x.sig] = types;
        (types.length ? added : unknown).push(x);
      } catch (err) {
        console.warn('RD 폴더 읽기 실패', x.path, err);
        cache[x.sig] = []; // 못 읽는 파일은 다음부터 건너뜀 (파일이 바뀌면 다시 확인)
        failed.push(x);
      }
      saveScan(cache);
    }
    const inVault = hits.filter((x) => have(x.f)).length;
    // 안내는 개수만, 파일 이름은 접어 두는 목록으로 (폰에서 글이 화면을 덮지 않게)
    rdf.msg = `${monthLabel(month)}: 폴더에서 이 달 파일 ${hits.length}개 · 보관함에 ${inVault}개${added.length ? ` (새로 ${added.length}개 넣음)` : ''}${unknown.length ? ` · 쓰지 않는 파일 ${unknown.length}개 건너뜀` : ''}${failed.length ? ` · ⚠ 읽지 못한 파일 ${failed.length}개` : ''}${big.length ? ` · ${Math.round(RDF_MAX / 1048576)}MB 넘는 큰 파일 ${big.length}개 읽지 않음` : ''}${hits.some((x) => x.range) ? ' · 여러 달이 든 기간 파일 포함' : ''}`;
    rdf.list = [
      ['새로 넣음', added.map((x) => x.f.name)],
      ['⚠ 읽지 못함', failed.map((x) => x.f.name)],
      ['보관함 자료에 쓰지 않아 건너뜀', unknown.map((x) => x.f.name)],
      [`${Math.round(RDF_MAX / 1048576)}MB 넘어 읽지 않음 (필요하면 아래에 직접 끌어다 넣기)`, big],
    ].filter((g) => g[1].length);
  } catch (e) {
    rdf.msg = '⚠ 폴더를 읽지 못했습니다: ' + (e.message || e);
  } finally {
    rdf.busy = false;
    render();
  }
}
function rdfHtml() {
  if (!rdf.dir) return `<div class="rd-fold"><div><b>📂 RD 폴더 연결</b><div class="muted sm">RD를 모아 두는 폴더(예: <code>업무\\0.RD</code>)를 한 번 고르면, 보관함을 열 때마다 하위 폴더에서 이름에 이 달(<code>_${st.month.slice(2, 4)}${st.month.slice(5)}</code>)이 든 파일을 자동으로 넣습니다.</div></div><button class="btn primary" id="rdfPick">RD 폴더 선택</button></div>`;
  if (rdf.perm !== 'granted') return `<div class="rd-fold"><div><b>📂 RD 폴더: ${esc(rdf.dir.name)}</b><div class="muted sm">브라우저를 새로 열면 보안상 한 번 허용이 필요합니다 (크롬이 '항상 허용'을 물으면 고르면 다음부터 자동).</div></div><span><button class="btn primary" id="rdfGrant">폴더 접근 허용</button> <button class="btn sm" id="rdfPick">다른 폴더</button></span></div>`;
  return `<div class="rd-fold"><div><b>📂 ${esc(rdf.dir.name)}</b> <span class="muted sm">· 자동 연결됨 (하위 폴더 포함, 결과 폴더 제외)</span><div class="sm">${esc(rdf.msg || '')}</div>${rdf.msg && !rdf.busy && rdf.list && rdf.list.length ? `<details class="rdf-list sm"><summary>파일 목록 보기</summary>${rdf.list.map(([t, ns]) => `<div class="muted">${esc(t)} ${ns.length}개</div><ul>${ns.map((n) => `<li>${esc(n)}</li>`).join('')}</ul>`).join('')}</details>` : ''}</div><span><button class="btn sm" id="rdfRead" ${rdf.busy ? 'disabled' : ''}>다시 읽기</button> <button class="btn sm" id="rdfPick">다른 폴더</button></span></div>`;
}
async function initRdFolder() {
  if (!fsOk()) return;
  try { rdf.dir = await getRdRoot(); } catch { rdf.dir = null; }
  if (rdf.dir) await rdfPerm(false).catch(() => {});
  renderFolder();
  if (rdf.perm === 'granted') await rdfScan();
}

/* ---------- 📋 월마감 현황 '필요파일' 자동 체크 ----------
   보관함에 M월 RD가 있으면 M+1월(일하는 달) 업무의 해당 필요파일을 '준비'로 표시 (이미 체크된 건 그대로, 해제는 안 함) */
const NEED_TYPE = [
  ['account', /계정별원장|계정원장/], ['partner', /거래처원장/], ['receipts', /기간별입고현황/],
  ['agg', /운반비\s*집계/], ['capexSrc', /capex\s*actual/i], ['energy', /전력비.*사용\s*현황|에너지\s*사용\s*현황/],
];
const COMPANY = ['대흥', '송이애', '군자', '중부', '이천팜', '닥터애그'];
const GENERIC = /^(ERP|RD|비용|수익|최근|개월|법인|제조|판관|시트|손익|재고|GL|INV|외상매출금|외상매입금|원재료|수불o|수불x|계정원장)$/i;
function needMatches(name, type, files) {
  const own = files.filter((f) => f.types.includes(type));
  if (!own.length) return false;
  // 회사 이름이 적혀 있으면 그 회사 파일이 하나라도 있어야
  const comps = COMPANY.filter((c) => name.includes(c));
  const pool = comps.length ? own.filter((f) => comps.some((c) => f.name.includes(c))) : own;
  if (!pool.length) return false;
  if (type !== 'account') return true;
  // 계정별원장: 적힌 계정코드(6자리 이상)나 계정 이름이 파일의 계정 목록에 있어야 (목록이 없는 예전 파일은 통과)
  const tail = name.split(/계정별원장|계정원장/)[1] || '';
  const codes = (tail.match(/\d{6,}/g) || []);
  const words = (tail.match(/[가-힣A-Za-z]{2,}/g) || []).filter((w) => !GENERIC.test(w) && !COMPANY.includes(w));
  if (!codes.length && !words.length) return true;
  return pool.some((f) => !f.accts || f.accts.some((a) => { const [c, n] = a.split('|'); return codes.some((x) => c.startsWith(x.slice(0, 8))) || words.some((w) => n.includes(w)); }));
}
const nextYm = (ym0) => { const [y, m] = ym0.split('-').map(Number); return m === 12 ? `${y + 1}-01` : `${y}-${String(m + 1).padStart(2, '0')}`; };
function syncClosing() {
  try {
    const tasks = store.get().closing || [];
    const byMonth = {};
    for (const f of st.files) (byMonth[f.month] ||= []).push(f);
    for (const [dataMonth, files] of Object.entries(byMonth)) {
      const work = nextYm(dataMonth);
      for (const t of tasks) {
        const mk = t.marks?.[work] || {};
        const add = {};
        for (const n of t.needs || []) {
          if (mk.recv?.[n.id] || mk.auto?.[n.id] === 'off') continue; // 사용자가 자동 체크를 끈 줄은 다시 켜지 않음
          const nm = String(n.name || '');
          const hit = NEED_TYPE.find(([type, re]) => re.test(nm) && needMatches(nm, type, files));
          if (hit) add[n.id] = true;
        }
        if (!Object.keys(add).length) continue;
        const marks = { ...(t.marks || {}) };
        const m = { done: '', recv: {}, ...(marks[work] || {}) };
        m.recv = { ...(m.recv || {}) }; m.auto = { ...(m.auto || {}) };
        for (const id of Object.keys(add)) { m.recv[id] = todayStr(); m.auto[id] = 'RD 보관함'; }
        marks[work] = m;
        store.upsert('closing', { id: t.id, marks });
      }
    }
  } catch (e) { console.warn('월마감 자동 체크 실패', e); }
}

/* ---------- 화면 ---------- */
const st = { month: ym(new Date(new Date().getFullYear(), new Date().getMonth() - 1, 1)), files: [], saved: {}, outs: [], busy: false };
// 앱이 만든 파일 이름(ARAP_2611.xlsx 등)에서 그 파일의 달 → 보관함 달보다 같거나 최근이면 '지난달 파일'로 쓸 수 없음
const fileYm = (name) => { const m = String(name || '').match(/_(\d{2})(\d{2})\.xlsx$/); return m ? `20${m[1]}-${m[2]}` : null; };
const tooNew = (sv) => { const f = sv && fileYm(sv.name); return !!(f && f >= st.month); };
const monthLabel = (s) => { const [y, m] = s.split('-'); return `${y}년 ${+m}월`; };

async function load() {
  try { st.files = await rdAll(); } catch { st.files = []; }
  for (const o of OUTPUTS) { try { st.saved[o.kind] = await getSaved(o.kind); } catch { st.saved[o.kind] = null; } }
  render();
  syncClosing();
}

function render() {
  if (!$('#view-rd')) return;
  $('#rdMonth').textContent = `${monthLabel(st.month)} 데이터`;
  const others = [...new Set(st.files.map((f) => f.month))].filter((m) => m !== st.month).sort();
  $('#rdOther').innerHTML = others.length ? `다른 달에 보관된 RD: ${others.map((m) => `<button class="btn sm" data-rd-month="${m}">${monthLabel(m)} (${st.files.filter((f) => f.month === m).length})</button>`).join(' ')}` : '';
  const files = st.files.filter((f) => f.month === st.month).sort((a, b) => a.addedAt - b.addedAt);
  $('#rdFiles').innerHTML = files.length
    ? `<table class="fr-table"><tr><th>파일</th><th>자동 인식</th><th>기간</th><th class="r">크기</th><th>올린 날</th><th></th></tr>
      ${files.map((f) => `<tr><td>${esc(f.name)}</td><td>${f.types.length ? f.types.map((t) => `<span class="tag">${RD_TYPES[t]}</span>`).join('') : '<span class="tag red">알 수 없음</span>'}</td>
        <td class="sm">${esc(f.period || '')}</td><td class="r sm">${kb(f.size)}</td><td class="sm">${md(f.addedAt)}</td>
        <td class="r"><button class="bd-ib" data-rd-dl="${f.id}" title="내려받기">⬇</button> <button class="bd-ib" data-rd-del="${f.id}" title="삭제">🗑</button></td></tr>`).join('')}</table>`
    : '<div class="empty">이 달에 올린 RD가 없습니다. 위 칸에 RD 파일을 넣어 주세요.</div>';
  const have = new Set(files.flatMap((f) => f.types));
  let ready = 0;
  $('#rdCan').innerHTML = `<table class="fr-table"><tr><th>자료</th><th>필요한 RD</th><th>지난달 파일</th><th>상태</th></tr>
    ${OUTPUTS.map((o) => {
      const miss = o.need.filter((t) => !have.has(t));
      const sv = st.saved[o.kind];
      const ok = !miss.length && sv && !tooNew(sv);
      if (ok) ready++;
      return `<tr><td><b>${o.label}</b></td>
        <td class="sm">${o.need.map((t) => `${RD_TYPES[t]} ${have.has(t) ? '<span class="ok">✓</span>' : '<span class="plus">✗</span>'}`).join(' · ')}</td>
        <td class="sm">${sv ? `↺ ${esc(sv.name)}` : '<span class="muted">없음</span>'} <button class="btn sm" data-rd-prev="${o.kind}">${sv ? '바꾸기' : '지난달 파일 넣기'}</button></td>
        <td class="sm">${ok ? '<b class="ok">만들 수 있음</b>' : sv && tooNew(sv) ? (fileYm(sv.name) === st.month ? `<b class="ok">✓ 이 달 자료 만듦</b> <span class="muted">(${esc(sv.name)})</span>` : `<span class="plus">보관된 파일이 ${monthLabel(fileYm(sv.name))} 것이라 이 달 자료는 만들 수 없음 — 다시 만들려면 '바꾸기'로 그 전달 완성본을 넣어 주세요</span>`) : miss.length ? `<span class="muted">${miss.map((t) => RD_TYPES[t]).join('·')} 필요</span>` : '<span class="muted">지난달 파일 필요</span>'}</td></tr>`;
    }).join('')}</table>`;
  renderFolder();
  const btn = $('#rdRun');
  btn.disabled = st.busy || !ready;
  btn.textContent = st.busy ? '만드는 중…' : `⚡ 가능한 자료 ${ready}개 한꺼번에 만들기`;
}

// onlyKnown: 보관함이 아는 RD 종류만 넣음(폴더 자동 연결용), quiet: 아래 안내 문구 대신 결과만 돌려줌
async function addFiles(list, { forceMonth, onlyKnown = false, quiet = false } = {}) {
  const types = {};
  if (!list.length) return { types };
  if (!quiet) $('#rdMsg').textContent = '파일 종류를 확인하는 중…';
  const XLSX = await loadXLSX();
  const msgs = [];
  const months = new Set();
  for (const f of list) {
    const buf = await f.arrayBuffer();
    const c = await classify(XLSX, f.name, buf);
    types[f.name] = c.types;
    // 폴더 자동 연결: 모르는 파일, 데이터가 이 달보다 12개월 넘게 앞에서 시작하는 파일(예: 여러 해 원장이 든 보고 파일)은 넣지 않음
    const span = c.first && forceMonth ? (+forceMonth.slice(0, 4) - +c.first.slice(0, 4)) * 12 + (+forceMonth.slice(5) - +c.first.slice(5)) : 0;
    if (onlyKnown && (!c.types.length || span > 12)) { types[f.name] = []; continue; }
    // 날짜가 있는 RD(계정별원장·입고현황·집계)는 그 달에, 날짜가 없는 거래처원장은 보고 있는 달에 보관
    const month = forceMonth || c.month || st.month;
    const rec = { id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`, month, name: f.name, size: f.size, lastModified: f.lastModified || 0, types: c.types, period: c.period, accts: c.accts || null, addedAt: Date.now(), data: buf };
    // 같은 달·같은 이름은 바꿔 넣기
    for (const old of st.files.filter((x) => x.month === month && x.name === f.name)) await rdDel(old.id);
    await rdPut(rec);
    months.add(month);
    msgs.push(`${f.name}: ${c.types.length ? c.types.map((t) => RD_TYPES[t]).join('+') : '알 수 없는 파일'}${month !== st.month ? ` → ${monthLabel(month)}에 보관` : ''}`);
  }
  // 넣은 RD가 다른 달 데이터면 그 달 화면으로 바로 이동
  const moved = !forceMonth && months.size === 1 && !months.has(st.month);
  if (moved) st.month = [...months][0];
  if (!quiet) $('#rdMsg').textContent = msgs.join(' / ') + (moved ? ` — ${monthLabel(st.month)} 데이터 화면으로 이동했습니다` : '');
  st.files = await rdAll();
  render();
  syncClosing();
  return { types };
}

async function setPrev(kind, file) {
  const { default: JSZip } = await import('./vendor/jszip.mjs');
  const buf = await file.arrayBuffer();
  if (kind !== 'freight') {
    const d = await detectBook(JSZip, buf).catch(() => ({ kinds: [] }));
    const okKind = kind === 'arap' ? !d.kinds.includes('arapList') && d.kinds.some((k) => k === 'ar' || k === 'ap') : d.kinds.includes(kind);
    if (!okKind) { alert(`'${file.name}'은(는) ${OUTPUTS.find((o) => o.kind === kind).label.slice(2)} 파일이 아닙니다.`); return; }
  }
  await putSaved(kind, { name: file.name, data: new Uint8Array(buf), at: Date.now() });
  st.saved[kind] = { name: file.name };
  st.saved[kind] = await getSaved(kind);
  render();
}

function download(name, data) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

async function runAll() {
  st.busy = true; render();
  $('#rdOut').innerHTML = '<div class="card"><p class="muted">RD로 자료를 만드는 중입니다… (자료당 몇 초씩 걸려요)</p></div>';
  st.outs = [];
  const cards = [];
  try {
    const [XLSX, { default: JSZip }] = await Promise.all([loadXLSX(), import('./vendor/jszip.mjs')]);
    const files = st.files.filter((f) => f.month === st.month);
    const of = (t) => files.filter((f) => f.types.includes(t)).map((f) => ({ name: f.name, buf: f.data }));
    for (const o of OUTPUTS) {
      const sv = st.saved[o.kind];
      if (!sv || tooNew(sv) || o.need.some((t) => !of(t).length)) continue;
      try {
        let out;
        const prevBuf = sv.data;
        if (o.kind === 'freight') {
          out = await buildVerification({ XLSX, JSZip, aggBuf: of('agg')[0].buf, ledgerBufs: of('account'), prevBuf });
          out.report.warnings = out.report.warnings || [];
        } else {
          const fn = { internal: buildInternal, packing: buildPacking, energy: buildEnergy, rawmat: buildRawMaterial, capex: buildCapex }[o.kind] || buildArAp;
          const rd = o.kind === 'internal' ? of('account') : o.kind === 'packing' ? [...of('account'), ...of('receipts')] : o.kind === 'energy' ? of('energy') : o.kind === 'rawmat' ? of('receipts') : o.kind === 'capex' ? of('capexSrc') : of('partner');
          out = await fn({ XLSX, JSZip, prevBuf, rdFiles: rd });
        }
        st.outs.push({ kind: o.kind, label: o.label, out });
        await putSaved(o.kind, { name: out.fileName, data: out.data, at: Date.now() }).catch(() => {});
        if (fold.root && fold.perm === 'granted') {
          const nm = renameMonth(fold.prevNames[o.kind] || sv.name, prevYmOf(st.month), st.month) || out.fileName;
          try { out.savedTo = await saveToFolder(nm, out.data); } catch (err) { out.saveErr = err.message || String(err); }
        }
        const w = out.report.warnings || [];
        const scopeBad = w.filter((x) => /범위 확인/.test(x));
        const scopeOk = (out.report.info || []).filter((x) => /범위 확인 ✓/.test(x));
        cards.push(`<div class="rd-res"><div class="rd-res-h"><span>✅ <b>${o.label}</b> → ${esc(out.fileName)}${out.savedTo ? ` <span class="ok sm">📁 ${esc(out.savedTo)} 저장됨</span>` : out.saveErr ? ` <span class="plus sm">폴더 저장 실패: ${esc(out.saveErr)}</span>` : ''}</span><button class="btn sm primary" data-rd-out="${st.outs.length - 1}">⬇ 내려받기</button></div>
          ${scopeBad.map((x) => `<div class="rd-scope bad">${esc(x)}</div>`).join('')}${scopeOk.map((x) => `<div class="rd-scope ok sm">${esc(x)}</div>`).join('')}
          ${w.length ? `<details><summary class="sm">확인할 것 ${w.length}건</summary><ul class="fr-notes">${w.map((x) => `<li>⚠ ${esc(x)}</li>`).join('')}</ul></details>` : '<div class="muted sm">확인할 것 없음</div>'}</div>`);
      } catch (e) {
        console.error(e);
        cards.push(`<div class="rd-res bad"><b>${o.label}</b>: 만들지 못했습니다 — ${esc(e.message || e)}</div>`);
      }
      $('#rdOut').innerHTML = `<div class="card">${cards.join('')}</div>`;
    }
    const zipBtn = st.outs.length > 1 ? '<button class="btn primary" id="rdZip">⬇ 전체 내려받기 (zip)</button>' : '';
    $('#rdOut').innerHTML = `<div class="card"><div class="card-head"><h2>${monthLabel(st.month)} 데이터로 만든 자료 ${st.outs.length}개</h2>${zipBtn}</div>${cards.join('')}
      <p class="muted sm">만든 파일은 이 기기에 '지난번 만든 파일'로 보관되어 다음 달에 자동으로 쓰입니다. 월마감 현황에서 완료 체크를 해 주세요.</p></div>`;
    for (const o of OUTPUTS) { try { st.saved[o.kind] = await getSaved(o.kind); } catch { /* 무시 */ } }
  } catch (e) {
    $('#rdOut').innerHTML = `<div class="card err-card"><h2>만들지 못했습니다</h2><p>${esc(e.message || e)}</p></div>`;
  } finally {
    st.busy = false; render();
  }
}

async function zipAll() {
  const { default: JSZip } = await import('./vendor/jszip.mjs');
  const z = new JSZip();
  for (const { out } of st.outs) z.file(out.fileName, out.data);
  download(`closing_${st.month.replace('-', '')}.zip`, await z.generateAsync({ type: 'blob' }));
}

export function initRdVault() {
  if (!$('#view-rd')) return;
  const zone = $('#rdDrop'), inp = $('#rdIn');
  zone.addEventListener('click', () => inp.click());
  inp.addEventListener('change', () => { const f = [...inp.files]; inp.value = ''; addFiles(f); });
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('over'));
  zone.addEventListener('drop', (e) => { e.preventDefault(); zone.classList.remove('over'); addFiles([...e.dataTransfer.files].filter((f) => /\.xls[xm]?$/i.test(f.name))); });
  // 달을 바꾸면 RD 폴더에서 그 달 파일도 자동으로 확인
  $('#rdPrev').onclick = () => { const [y, m] = st.month.split('-').map(Number); st.month = ym(new Date(y, m - 2, 1)); rdf.msg = ''; render(); rdfScan(); };
  $('#rdNext').onclick = () => { const [y, m] = st.month.split('-').map(Number); st.month = ym(new Date(y, m, 1)); rdf.msg = ''; render(); rdfScan(); };
  $('#rdRun').onclick = runAll;
  $('#rdFolder')?.addEventListener('click', async (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    try {
      if (b.id === 'rdfPick') { const h = await window.showDirectoryPicker({ id: 'jywork-rd', mode: 'read' }); rdf.dir = h; await putRdRoot(h).catch(() => {}); await rdfPerm(true); rdf.msg = ''; await rdfScan(); return; }
      if (b.id === 'rdfGrant') { if (await rdfPerm(true)) await rdfScan(); else renderFolder(); return; }
      if (b.id === 'rdfRead') { await rdfScan(); return; }
      if (b.id === 'rdPick') { const h = await window.showDirectoryPicker({ id: 'jywork-year', mode: 'readwrite' }); fold.root = h; await putRoot(h).catch(() => {}); await checkPerm(true); fold.msg = ''; await folderRead(); }
      else if (b.id === 'rdGrant') { if (await checkPerm(true)) await folderRead(); else renderFolder(); }
      else if (b.id === 'rdFoldRead') await folderRead();
      else if (b.id === 'rdFoldRun') { await folderRead(); await runAll(); }
    } catch (err) { if (err?.name !== 'AbortError') { fold.msg = '⚠ ' + (err.message || err); renderFolder(); } }
  });
  const prevIn = $('#rdPrevIn');
  let prevKind = null;
  prevIn.addEventListener('change', () => { const f = prevIn.files[0]; prevIn.value = ''; if (f && prevKind) setPrev(prevKind, f); });
  $('#view-rd').addEventListener('click', async (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    if (b.dataset.rdDel) {
      const f = st.files.find((x) => x.id === b.dataset.rdDel);
      if (f && confirm(`'${f.name}'을(를) 보관함에서 지울까요?`)) { await rdDel(f.id); st.files = await rdAll(); render(); }
    } else if (b.dataset.rdDl) {
      const f = st.files.find((x) => x.id === b.dataset.rdDl);
      if (f) download(f.name, f.data);
    } else if (b.dataset.rdPrev) { prevKind = b.dataset.rdPrev; prevIn.click(); }
    else if (b.dataset.rdOut !== undefined) { const o = st.outs[+b.dataset.rdOut]; if (o) download(o.out.fileName, o.out.data); }
    else if (b.id === 'rdZip') zipAll();
    else if (b.dataset.rdMonth) { st.month = b.dataset.rdMonth; rdf.msg = ''; render(); rdfScan(); }
  });
  load().then(initRdFolder).then(initFolder);
}

// 💬 RD에 물어보기에서 보관함 내용을 씀
export const vaultState = () => ({ files: st.files, month: st.month });
