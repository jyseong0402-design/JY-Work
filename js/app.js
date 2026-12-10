import { store, settings, todayStr, uid } from './store.js';
import { localSummarize } from './summarize.js';
import { aiSummarize, aiAnswer, aiTranscribe, aiEnabled } from './ai.js';
import { InkPad, renderInkPreview, setImageSource } from './ink.js';
import { icon } from './icons.js';
import { initFreight } from './freight-ui.js';
import { initClosing, openAutoType, setClosingPrev } from './closing-ui.js';
import { setFreightPrev } from './freight-ui.js';
import { initBoard, homeClosingHTML } from './board.js';
import { initRdVault } from './rdvault.js';
import { initRdAsk } from './rdask.js';
import { initKpi, kpiHomeSummary } from './kpi.js';
import { initStock, refreshStock, stockHomeSummary } from './stock.js';
import { inkdb } from './inkdb.js';
import { sync, loadInk, saveInk, flushInk, parseConfig, getConfig, inkReport, restoreInk, savePhoto, getPhoto, removePhoto } from './sync.js';
import { shrinkImage } from './photos.js';
import { exportExcel, importExcel } from './excel.js';
import { APP_VERSION, CHANGES, cmpVersion } from './version.js';
import { expandEvents, repeatLabel } from './recur.js';
import { WEEKLY_SEED } from './weekly-seed.js';

/* ---------- 공통 도우미 ---------- */
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const DOW = ['일', '월', '화', '수', '목', '금', '토'];
const parseD = (s) => new Date(s + 'T00:00:00');
const fmt = (s) => {
  if (!s) return '';
  const d = parseD(s);
  return `${d.getMonth() + 1}/${d.getDate()} (${DOW[d.getDay()]})`;
};
const addDays = (s, n) => { const d = parseD(s); d.setDate(d.getDate() + n); return todayStr(d); };
const weekRange = (offset = 0) => {
  const t = new Date();
  const mon = new Date(t); mon.setDate(t.getDate() - ((t.getDay() + 6) % 7) + offset * 7);
  const from = todayStr(mon);
  return [from, addDays(from, 6)];
};
const inRange = (d, from, to) => !!d && (!from || d >= from) && (!to || d <= to);
const splitList = (s) => String(s || '').split(/[,，]/).map((x) => x.trim()).filter(Boolean);
const lines = (s) => String(s || '').split('\n').map((x) => x.trim()).filter(Boolean);

function toast(msg) {
  const t = $('#toast');
  t.textContent = msg;
  t.classList.add('show');
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => t.classList.remove('show'), 2200);
}

function highlight(text, q) {
  const safe = esc(text);
  if (!q) return safe;
  const words = q.split(/\s+/).filter(Boolean).map((w) => esc(w).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
  if (!words.length) return safe;
  return safe.replace(new RegExp(`(${words.join('|')})`, 'gi'), '<mark>$1</mark>');
}

/* ---------- 화면 전환 ---------- */
function show(view) {
  $$('.nav button[data-view]').forEach((b) => b.classList.toggle('active', b.dataset.view === view));
  // 하위 메뉴(베트남 → KPI·수불재고): 안쪽 화면이면 상위 버튼도 켜짐, 사이드바에선 펼쳐 둠
  $$('.nav-group').forEach((g) => {
    const inside = !!g.querySelector(`[data-view="${view}"]`);
    g.classList.toggle('has-active', inside);
    if (inside) g.classList.add('open');
    g.classList.remove('pop');
    g.querySelector('.nav-parent')?.setAttribute('aria-expanded', g.classList.contains('open'));
  });
  $$('.view').forEach((v) => v.classList.toggle('active', v.id === 'view-' + view));
  location.hash = view;
  window.scrollTo(0, 0);
  if (view === 'stock') refreshStock();
}
$$('.nav button[data-view]').forEach((b) => b.addEventListener('click', () => show(b.dataset.view)));
// 🌓 화면 밝기: 자동(기기 설정) · 라이트 · 다크 — 이 기기 localStorage 'jy-theme', 첫 적용은 index.html 머리의 짧은 스크립트
const THEMES = { auto: ['🖥', '자동'], light: ['☀️', '라이트'], dark: ['🌙', '다크'] };
function applyTheme(t) {
  if (!THEMES[t]) t = 'auto';
  if (t === 'auto') delete document.documentElement.dataset.theme; else document.documentElement.dataset.theme = t;
  try { localStorage.setItem('jy-theme', t); } catch { /* 무시 */ }
  const b = $('#themeBtn');
  if (b) b.innerHTML = `<span class="ic">${THEMES[t][0]}</span><span>${THEMES[t][1]}</span>`;
  $$('#themeSeg [data-theme-set]').forEach((x) => x.classList.toggle('on', x.dataset.themeSet === t));
}
const curTheme = () => { try { return localStorage.getItem('jy-theme') || 'auto'; } catch { return 'auto'; } };
applyTheme(curTheme());
$('#themeBtn')?.addEventListener('click', () => { const order = ['auto', 'light', 'dark']; applyTheme(order[(order.indexOf(curTheme()) + 1) % 3]); });
$('#themeSeg')?.addEventListener('click', (e) => { const b = e.target.closest('[data-theme-set]'); if (b) applyTheme(b.dataset.themeSet); });
// 🏠 홈 화면 구성: 설정에서 고른 항목만 보임 (이 기기 localStorage 'jy-home', 기본 = 달력·할일)
const HOME_W = [['search', '🔎 검색창'], ['stats', '🔢 오늘·이번 주 숫자'], ['cal', '📅 달력·일정'], ['vn', '📈 베트남 요약'], ['closing', '📋 이번 달 월마감'], ['tasks', '✅ 할일'], ['memo', '📝 최근 메모']];
const HOME_DEFAULT = ['cal', 'tasks'];
const homeOn = () => { try { const v = JSON.parse(localStorage.getItem('jy-home') || 'null'); return Array.isArray(v) ? v : HOME_DEFAULT; } catch { return HOME_DEFAULT; } };
function applyHome() {
  const on = new Set(homeOn());
  $$('[data-hw]').forEach((el) => el.classList.toggle('hw-off', !on.has(el.dataset.hw)));
  const grid = $('#view-dashboard .home-grid');
  if (grid) {
    grid.classList.toggle('no-cal', !on.has('cal'));
    grid.classList.toggle('no-side', !['vn', 'closing', 'tasks', 'memo'].some((k) => on.has(k)));
  }
  const box = $('#homeWidgets');
  if (box) box.innerHTML = HOME_W.map(([k, n]) => `<label class="hw-item"><input type="checkbox" data-hw-set="${k}" ${on.has(k) ? 'checked' : ''}/> ${n}</label>`).join('') + '<button type="button" class="btn sm" id="hwReset">기본값(달력·할일)으로</button>';
}
$('#homeWidgets')?.addEventListener('change', (e) => {
  const c = e.target.closest('[data-hw-set]');
  if (!c) return;
  const on = new Set(homeOn());
  if (c.checked) on.add(c.dataset.hwSet); else on.delete(c.dataset.hwSet);
  try { localStorage.setItem('jy-home', JSON.stringify(HOME_W.map(([k]) => k).filter((k) => on.has(k)))); } catch { /* 무시 */ }
  applyHome();
});
$('#homeWidgets')?.addEventListener('click', (e) => { if (e.target.id === 'hwReset') { try { localStorage.removeItem('jy-home'); } catch { /* 무시 */ } applyHome(); } });
applyHome();
// ☰ 왼쪽 메뉴 구성: 설정에서 끈 메뉴는 숨김. 홈·설정은 항상 보임
// 저장 = store 'prefs' 항목 {id:'nav', off:[숨긴 화면]} → 로그인하면 탭·PC 동기화 (1.45.0의 이 기기 전용 'jy-navoff'는 처음 한 번 옮김)
const NAV_W = [['meetings', '📝 메모'], ['board', '📋 월마감 현황'], ['kpi', '📊 베트남 KPI'], ['stock', '📦 베트남 수불재고'], ['rd', '📥 RD 보관함'], ['auto', '📊 자료생성']];
const navOff = () => { const v = store.find('prefs', 'nav')?.off; return Array.isArray(v) ? v : []; };
const setNavOff = (off) => store.upsert('prefs', { id: 'nav', off: NAV_W.map(([k]) => k).filter((k) => off.has(k)) });
try {
  const old = JSON.parse(localStorage.getItem('jy-navoff') || 'null');
  if (Array.isArray(old) && !store.find('prefs', 'nav')) setNavOff(new Set(old));
  localStorage.removeItem('jy-navoff');
} catch { /* 무시 */ }
let navKey = null;
function applyNav() {
  const key = JSON.stringify(navOff());
  if (key === navKey) return; // 다른 저장 때마다 다시 그리지 않음
  navKey = key;
  const off = new Set(navOff());
  $$('.nav button[data-view]').forEach((b) => b.classList.toggle('nav-off', off.has(b.dataset.view)));
  // 묶음 안 메뉴가 모두 꺼지면 묶음(📈 베트남)도 숨김
  $$('.nav-group').forEach((g) => g.classList.toggle('nav-off', ![...g.querySelectorAll('button[data-view]')].some((b) => !off.has(b.dataset.view))));
  const box = $('#navItems');
  if (box) box.innerHTML = NAV_W.map(([k, n]) => `<label class="hw-item"><input type="checkbox" data-nav-set="${k}" ${off.has(k) ? '' : 'checked'}/> ${n}</label>`).join('') + '<button type="button" class="btn sm" id="navReset">모두 보이기</button>';
}
$('#navItems')?.addEventListener('change', (e) => {
  const c = e.target.closest('[data-nav-set]');
  if (!c) return;
  const off = new Set(navOff());
  if (c.checked) off.delete(c.dataset.navSet); else off.add(c.dataset.navSet);
  setNavOff(off);
  applyNav();
});
$('#navItems')?.addEventListener('click', (e) => { if (e.target.id === 'navReset') { setNavOff(new Set()); applyNav(); } });
applyNav();
store.subscribe(() => applyNav()); // 다른 기기에서 바꾼 값이 들어오면 바로 반영
// 화면 위 긴 설명 문구는 접어 두고 제목 옆 ⓘ로 펼침 (화면별로 펼침 상태 기억)
(() => {
  const KEY = 'jy-desc-open';
  let open;
  try { open = new Set(JSON.parse(localStorage.getItem(KEY) || '[]')); } catch { open = new Set(); }
  const save = () => { try { localStorage.setItem(KEY, JSON.stringify([...open])); } catch { /* 무시 */ } };
  $$('.view > header.vh').forEach((h) => {
    const p = h.querySelector(':scope > div > p.muted, :scope > p.muted');
    const h1 = h.querySelector('h1');
    if (!p || !h1 || p.textContent.trim().length < 40) return;
    const id = h.closest('.view').id;
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'vh-info'; b.textContent = 'ⓘ'; b.title = '이 화면 설명 보기';
    h1.appendChild(b);
    const set = (o) => { p.hidden = !o; b.classList.toggle('on', o); b.setAttribute('aria-expanded', o); };
    set(open.has(id));
    b.onclick = (e) => { e.stopPropagation(); const o = p.hidden; set(o); if (o) open.add(id); else open.delete(id); save(); };
  });
})();
// 상위 메뉴 버튼: 넓은 사이드바는 펼치기/접기, 아이콘 레일·모바일 하단바는 위로 작은 메뉴(pop)
$$('.nav-parent').forEach((b) => b.addEventListener('click', (e) => {
  e.stopPropagation();
  const g = b.closest('.nav-group');
  const rail = window.matchMedia('(max-width: 1099px)').matches;
  if (rail) g.classList.toggle('pop');
  else g.classList.toggle('open');
  b.setAttribute('aria-expanded', g.classList.contains(rail ? 'pop' : 'open'));
}));
document.addEventListener('click', (e) => { if (!e.target.closest('.nav-group')) $$('.nav-group.pop').forEach((g) => g.classList.remove('pop')); });

/* ---------- 항목 렌더링 ---------- */
function eventItem(e, q) {
  const time = e.start ? `${e.start}${e.end ? '~' + e.end : ''}` : '종일';
  return `<div class="item ${e.done ? 'done' : ''}" data-open="event" data-id="${e.id}" data-occ="${e.occ || ''}">
    <div class="when">${fmt(e.date)}<br>${esc(time)}</div>
    <div class="body"><div class="title">${highlight(e.title, q)}${e.repeat ? ` <span class="tag rep">🔁 ${esc(repeatLabel(e.startDate ? { ...e, date: e.startDate } : e))}</span>` : ''}</div>
      <div class="sub">${[e.category && `<span class="tag gray">${esc(e.category)}</span>`, e.place && '📍' + highlight(e.place, q), e.attendees && '👥 ' + highlight(e.attendees, q)].filter(Boolean).join(' ')}</div>
      ${e.note ? `<div class="sub">${highlight(e.note, q)}</div>` : ''}
    </div></div>`;
}

function meetingItem(m, q) {
  const tags = splitList(m.tags).map((t) => `<span class="tag">${esc(t)}</span>`).join('');
  const sum = m.summary || (m.content || '').slice(0, 140) || (m.inkPages ? '필기 메모' : '');
  const hit = inkHit(m, q); // 필기 쪽 글상자에서 찾은 경우: 그 글과 쪽을 보여 주고, 열 때 그 자리로 이동
  return `<div class="item" data-open="meetingView" data-id="${m.id}"${hit ? ` data-find="${esc(q)}"` : ''}>
    <div class="when">${fmt(m.date)}</div>
    <div class="body"><div class="title">${highlight(m.title, q)}</div>
      <div class="sub">${highlight(sum, q)}</div>
      ${hit ? `<div class="sub ink-hit">🔤 ${hit.p + 1}쪽: ${highlight(hit.t.replace(/\s*\n\s*/g, ' ').slice(0, 120), q)}</div>` : ''}
      <div>${tags}${m.decisions?.length ? `<span class="tag green">결정 ${m.decisions.length}</span>` : ''}${m.actions?.length ? `<span class="tag red">할일 ${m.actions.length}</span>` : ''}${m.inkPages ? `<span class="tag yellow">✍️ 필기 ${m.inkPages}쪽</span>` : ''}${m.photos?.length ? `<span class="tag gray">📷 ${m.photos.length}</span>` : ''}${m.summary ? '' : '<span class="tag gray">요약 전</span>'}</div>
    </div></div>`;
}

/* 누적 노트(시리즈): 같은 노트 이름의 기록을 한 권처럼 묶어서 날짜별로 쌓음 (정기회의, 프로젝트 등) */
const PALETTE = ['#3f8fb5', '#c9b51a', '#d0663f', '#4f9a62', '#8a63c7', '#c2577a', '#3d7bd1', '#9a8a3a', '#2f9e9e', '#b5653f'];
function seriesColor(name) {
  let h = 2166136261; // FNV-1a: 이름마다 고르게 다른 색
  for (const ch of String(name)) { h ^= ch.charCodeAt(0); h = Math.imul(h, 16777619) >>> 0; }
  return PALETTE[h % PALETTE.length];
}
function seriesList() {
  const map = new Map();
  for (const m of store.get().meetings) {
    if (!m.series) continue;
    const g = map.get(m.series) || { name: m.series, items: [] };
    g.items.push(m);
    map.set(m.series, g);
  }
  const tasks = store.get().tasks;
  return [...map.values()].map((g) => {
    g.items.sort((x, y) => y.date.localeCompare(x.date));
    const ids = new Set(g.items.map((x) => x.id));
    g.open = tasks.filter((t) => !t.done && ids.has(t.meetingId));
    g.last = g.items[0];
    return g;
  }).sort((x, y) => y.last.date.localeCompare(x.last.date));
}
function coverHTML({ color, title, sub, foot, attrs, ink }) {
  return `<div class="nb" ${attrs}>
    <div class="nb-cover" style="--c:${color}">
      <div class="nb-paper paper">${ink ? '<span class="nb-ink">✍️</span>' : ''}</div>
      <div class="nb-band"><b>${esc(title)}</b>${sub ? `<small>${esc(sub)}</small>` : ''}</div>
    </div>
    <div class="nb-foot">${foot}</div>
  </div>`;
}

function taskItem(t, q) {
  const today = todayStr();
  const over = !t.done && t.due && t.due < today;
  return `<div class="item ${t.done ? 'done' : ''}" data-open="task" data-id="${t.id}">
    <input type="checkbox" data-toggle="${t.id}" ${t.done ? 'checked' : ''} aria-label="완료" />
    <div class="body"><div class="title">${highlight(t.text, q)}</div>
      <div class="sub">${t.owner ? '👤 ' + highlight(t.owner, q) + ' ' : ''}${t.due ? `<span class="tag ${over ? 'red' : 'gray'}">${over ? '기한 지남 · ' : '~'}${fmt(t.due)}</span>` : ''}${t.source ? ` <span class="muted">· ${esc(t.source)}</span>` : ''}</div>
    </div></div>`;
}

const listHTML = (arr, fn, q, emptyMsg = '항목이 없습니다.') => (arr.length ? arr.map((x) => fn(x, q)).join('') : `<div class="empty">${emptyMsg}</div>`);
const byDate = (a, b) => `${a.date}${a.start || ''}`.localeCompare(`${b.date}${b.start || ''}`);
const byDue = (a, b) => (a.due || '9999').localeCompare(b.due || '9999');

/* ---------- 홈 ---------- */
function renderDashboard() {
  const { events, meetings, tasks } = store.get();
  const today = todayStr();
  const d = new Date();
  $('#todayLabel').textContent = `${d.getFullYear()}년 ${d.getMonth() + 1}월 ${d.getDate()}일 ${DOW[d.getDay()]}요일`;
  const [wf, wt] = weekRange();
  const todayEv = expandEvents(events, today, today);
  const weekEv = expandEvents(events, today, wt < today ? today : wt).sort(byDate);
  const open = tasks.filter((t) => !t.done);
  const overdue = open.filter((t) => t.due && t.due < today);
  $('#stats').innerHTML = `
    <div class="stat" data-calmode="list"><b>${todayEv.length}</b><span>오늘 일정</span></div>
    <div class="stat" data-preset="week"><b>${expandEvents(events, wf, wt).length}</b><span>이번 주 일정</span></div>
    <div class="stat" data-go="tasks"><b>${open.length}</b><span>미완료 할일</span></div>
    <div class="stat ${overdue.length ? 'warn' : ''}" data-preset="overdue"><b>${overdue.length}</b><span>기한 지난 할일</span></div>`;
  $('#dashEvents').innerHTML = listHTML(weekEv.slice(0, 8), eventItem, '', '이번 주 남은 일정이 없습니다.');
  $('#dashTasks').innerHTML = listHTML(open.sort(byDue).slice(0, 8), taskItem, '', '미완료 할일이 없습니다 🎉');
  $('#homeClosing').innerHTML = homeClosingHTML();
  renderHomeVn();
  $('#dashMeetings').innerHTML = listHTML([...meetings].sort((a, b) => b.date.localeCompare(a.date)).slice(0, 5), meetingItem, '', '아직 회의메모가 없습니다. “+ 회의메모”로 시작해보세요.');
}

// 🏠 홈 '베트남 요약' 카드: 최근 KPI 결산월 + 최근 수불재고 보고 (둘 다 없으면 숨김)
function renderHomeVn() {
  const box = $('#homeVn');
  if (!box) return;
  let K = null, S = null;
  try { K = kpiHomeSummary(); } catch { /* 무시 */ }
  try { S = stockHomeSummary(); } catch { /* 무시 */ }
  box.hidden = !K && !S;
  if (box.hidden) return;
  const f1 = (v) => (Math.round(v * 10) / 10).toLocaleString('ko-KR', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  const pct = (a, b) => (b ? `${Math.round((a / b) * 100)}%` : '-');
  const dl = (a, b) => { if (a === null || b === null) return ''; const d = a - b; return `<span class="${d >= 0 ? 'ok' : 'minus'}">${d >= 0 ? '▲' : '▼'}${f1(Math.abs(d))}</span>`; };
  const md = (s) => { const [, m, d] = s.split('-'); return `${+m}/${+d}`; };
  const k = K ? `<div class="hv-row" data-go-view="kpi"><div class="hv-h">📊 KPI <small>${K.month}월 결산</small></div>
      <div class="hv-n"><b>${K.sales !== null ? f1(K.sales) : '-'}</b><small>백만원</small> ${dl(K.sales, K.prev)} <span class="muted sm">전월 대비</span></div>
      <div class="hv-sub">${K.tgt ? `Target ${f1(K.tgt)} 대비 <b>${pct(K.sales, K.tgt)}</b>` : ''}${K.tgt && K.bgt ? ' · ' : ''}${K.bgt ? `BGT 대비 ${pct(K.sales, K.bgt)}` : ''}${K.ebitda !== null ? ` · 조정 EBITDA <b class="${K.ebitda >= 0 ? 'ok' : 'minus'}">${f1(K.ebitda)}</b>` : ''}</div></div>` : '';
  const s = S ? `<div class="hv-row" data-go-view="stock"><div class="hv-h">📦 수불재고 <small>${md(S.date)} 기준</small></div>
      <div class="hv-n"><b>${f1(S.mtd / 1e6)}</b><small>백만원</small> <span class="muted sm">이번 달 누계 · 진도 ${Math.round(S.progress * 100)}%</span></div>
      <div class="hv-sub">월말 예상 ${f1(S.forecast / 1e6)}${S.bgt ? ` · 월 BGT 대비 ${pct(S.mtd, S.bgt)}` : ''}${S.endTon !== null ? ` · 창고 <b class="${S.cover !== null && S.cover < 7 ? 'minus' : ''}">${S.endTon.toFixed(2)}톤${S.cover !== null ? `(${f1(S.cover)}일분)` : ''}</b>` : ''}</div>
      ${S.alerts.length ? `<ul class="hv-alert">${S.alerts.map((t) => `<li>⚠ ${esc(t)}</li>`).join('')}</ul>` : ''}</div>` : '';
  box.innerHTML = `<div class="card-head"><h2>📈 베트남</h2></div>${k}${s}`;
}

/* ---------- 일정(달력) ---------- */
let calMonth = new Date(); calMonth.setDate(1);
let selDate = todayStr();

function renderCalendar() {
  const { events, meetings } = store.get();
  const y = calMonth.getFullYear(), m = calMonth.getMonth();
  $('#calTitle').textContent = `${y}년 ${m + 1}월`;
  const start = new Date(y, m, 1 - new Date(y, m, 1).getDay());
  const today = todayStr();
  let html = DOW.map((d) => `<div class="dow">${d}</div>`).join('');
  const cells = Math.ceil((new Date(y, m, 1).getDay() + new Date(y, m + 1, 0).getDate()) / 7) * 7;
  const last = new Date(start); last.setDate(start.getDate() + cells - 1);
  const monthEv = expandEvents(events, todayStr(start), todayStr(last));
  for (let i = 0; i < cells; i++) {
    const day = new Date(start); day.setDate(start.getDate() + i);
    const ds = todayStr(day);
    const evs = monthEv.filter((e) => e.date === ds).sort(byDate);
    const items = evs.map((e) => `<div class="ev ${e.done ? 'done' : ''}">${e.repeat ? '🔁' : ''}${esc(e.start ? e.start + ' ' : '')}${esc(e.title)}</div>`);
    html += `<div class="d ${day.getMonth() !== m ? 'other' : ''} ${ds === today ? 'today' : ''} ${ds === selDate ? 'sel' : ''} ${day.getDay() === 0 ? 'sun' : ''}" data-date="${ds}">
      <span class="n">${day.getDate()}</span>${items.slice(0, 3).join('')}${items.length > 3 ? `<div class="more">+${items.length - 3}</div>` : ''}</div>`;
  }
  $('#cal').innerHTML = html;
  $('#dayTitle').innerHTML = `${fmt(selDate)} 일정 <button class="btn sm" data-new="event" data-date="${selDate}">+ 추가</button>`;
  const dayEv = expandEvents(events, selDate, selDate).sort(byDate);
  const dayMt = meetings.filter((x) => x.date === selDate);
  $('#dayEvents').innerHTML = listHTML(dayEv, eventItem, '', '이 날은 일정이 없습니다.') +
    (dayMt.length ? `<div class="group-title">이 날 작성한 메모 (달력에는 표시 안 됨)</div>${dayMt.map((x) => meetingItem(x)).join('')}` : '');
}
$('#cal').addEventListener('click', (e) => {
  const d = e.target.closest('[data-date]');
  if (!d) return;
  if (selDate === d.dataset.date) openEvent(null, d.dataset.date);
  selDate = d.dataset.date;
  renderCalendar();
});
// 홈 달력: [달력 | 목록] 전환
let calModeNow = 'week';
function setCalMode(mode) {
  calModeNow = mode;
  $('#calBox').hidden = mode !== 'cal';
  $('#weekBox').hidden = mode !== 'week';
  $('#listBox').hidden = mode !== 'list';
  $('.home-grid')?.classList.toggle('wide', mode === 'week');
  $$('#calMode button').forEach((b) => b.classList.toggle('on', b.dataset.mode === mode));
  try { localStorage.setItem('jy-calmode2', mode); } catch { /* 무시 */ }
  if (mode === 'week') renderWeek(); else renderCalendar();
}

/* ---------- 주간 보기 (시간표) ---------- */
let weekStart = (() => { const d = new Date(); d.setHours(0, 0, 0, 0); d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); return d; })();
const CAT_COLORS = { 운영: ['#fbd3ea', '#a0346f'], 영업: ['#d6e6fb', '#1d4f9a'], 생산: ['#d9f2d4', '#2f7a2a'], 전략: ['#fff3a8', '#7a6400'], 경영: ['#fcd5b0', '#8a4b10'] };
const toMin = (t) => { const [h, m] = String(t || '').split(':').map(Number); return isNaN(h) ? null : h * 60 + (m || 0); };
function renderWeek() {
  if (calModeNow !== 'week') return;
  const { events } = store.get();
  const from = todayStr(weekStart);
  const days = [...Array(7)].map((_, i) => { const d = new Date(weekStart); d.setDate(d.getDate() + i); return todayStr(d); });
  const evs = expandEvents(events, from, days[6]);
  const weekend = evs.some((e) => e.date === days[5] || e.date === days[6]);
  const shown = weekend ? days : days.slice(0, 5);
  const timed = evs.filter((e) => toMin(e.start) !== null);
  const allDay = evs.filter((e) => toMin(e.start) === null);
  let h0 = 9, h1 = 18;
  for (const e of timed) { const a = toMin(e.start), b = toMin(e.end) ?? a + 60; h0 = Math.min(h0, Math.floor(a / 60)); h1 = Math.max(h1, Math.ceil(b / 60)); }
  const we = new Date(weekStart); we.setDate(we.getDate() + 6);
  $('#calTitle').textContent = `${weekStart.getMonth() + 1}/${weekStart.getDate()} ~ ${we.getMonth() + 1}/${we.getDate()} 주간`;
  const today = todayStr();
  const head = shown.map((ds) => { const d = parseD(ds); return `<div class="wk-dh ${ds === today ? 'today' : ''}">${DOW[d.getDay()]} <span>${d.getMonth() + 1}/${d.getDate()}</span></div>`; }).join('');
  // 시간대(1시간)마다 한 줄: 그 시간에 시작하는 일정을 위아래로 쌓음 (줄 높이는 가장 많은 날에 맞춰 늘어남)
  const card = (e) => {
    const [bg, fg] = CAT_COLORS[e.category] || ['var(--primary-soft)', 'var(--primary)'];
    return `<div class="wk-ev ${e.done ? 'done' : ''}" data-open="event" data-id="${e.id}" data-occ="${e.occ || ''}" title="${esc(`${e.start}~${e.end || ''} ${e.title}${e.attendees ? ' · ' + e.attendees : ''}`)}" style="background:${bg};color:${fg}">
      <b>${esc(e.title)}</b><small>${esc(e.start)}${e.end ? '~' + esc(e.end) : ''}${e.attendees ? ' · ' + esc(e.attendees) : ''}</small></div>`;
  };
  let rows = '';
  for (let h = h0; h < h1; h++) {
    rows += `<div class="wk-hcell">${h}:00</div>`;
    rows += shown.map((ds) => {
      const list = timed.filter((e) => e.date === ds && Math.floor(toMin(e.start) / 60) === h).sort((x, y) => toMin(x.start) - toMin(y.start));
      return `<div class="wk-col${ds === today ? ' today' : ''}" data-date="${ds}">${list.map(card).join('')}</div>`;
    }).join('');
  }
  const body = `<div class="wk-body">${rows}</div>`;
  const alld = allDay.length ? `<div class="wk-all"><span class="muted sm">종일</span>${allDay.map((e) => `<button class="tag gray" data-open="event" data-id="${e.id}" data-occ="${e.occ || ''}">${fmt(e.date)} ${esc(e.title)}</button>`).join('')}</div>` : '';
  $('#wk').style.setProperty('--days', shown.length);
  $('#wk').innerHTML = `${alld}<div class="wk-head"><div></div>${head}</div>${body}
    <div class="wk-legend">${Object.entries(CAT_COLORS).map(([k, [bg, fg]]) => `<span style="background:${bg};color:${fg}">${k}</span>`).join('')}<span class="muted sm">· 빈 칸을 두 번 누르면 그 날 일정 추가</span></div>`;
}
$('#wk').addEventListener('dblclick', (e) => { const c = e.target.closest('.wk-col'); if (c && !e.target.closest('.wk-ev')) openEvent(null, c.dataset.date); });
$('#calMode').addEventListener('click', (e) => { const b = e.target.closest('button[data-mode]'); if (b) setCalMode(b.dataset.mode); });
// 홈 검색창 → 검색 화면
$('#homeSearch').addEventListener('submit', (e) => {
  e.preventDefault();
  show('search');
  $('#q').value = $('#homeQ').value.trim();
  $('#qRun').click();
});
$('#calPrev').onclick = () => { if (calModeNow === 'week') { weekStart.setDate(weekStart.getDate() - 7); renderWeek(); return; } calMonth.setMonth(calMonth.getMonth() - 1); renderCalendar(); };
$('#calNext').onclick = () => { if (calModeNow === 'week') { weekStart.setDate(weekStart.getDate() + 7); renderWeek(); return; } calMonth.setMonth(calMonth.getMonth() + 1); renderCalendar(); };
$('#calToday').onclick = () => {
  if (calModeNow === 'week') { weekStart = new Date(); weekStart.setHours(0, 0, 0, 0); weekStart.setDate(weekStart.getDate() - ((weekStart.getDay() + 6) % 7)); renderWeek(); return; }
  calMonth = new Date(); calMonth.setDate(1); selDate = todayStr(); renderCalendar();
};

/* ---------- 회의메모 목록 (노트 표지 / 목록) ---------- */
const meetingText = (m) => [m.series, m.title, m.attendees, m.tags, m.content, m.summary, (m.decisions || []).join(' '), (m.keywords || []).join(' '), (m.inkText || []).map((x) => x.t).join(' ')].join(' ').toLowerCase();
// 띄어쓰기를 무시하고도 찾음 ("11월15일" ↔ "11월 15일")
const hasWord = (t, w) => t.includes(w) || t.replace(/\s+/g, '').includes(w);
// 필기 쪽 글상자 중 찾는 말이 든 첫 글상자 { p, t }
const inkHit = (m, q) => {
  const words = String(q || '').toLowerCase().split(/\s+/).filter(Boolean);
  return words.length ? (m.inkText || []).find((x) => words.some((w) => hasWord(x.t.toLowerCase(), w))) : null;
};
const pref = (k, d) => { try { return localStorage.getItem(k) || d; } catch { return d; } };
const setPref = (k, v) => { try { localStorage.setItem(k, v); } catch { /* 무시 */ } };
let mView = pref('jy-mview2', 'list'); // 1.33.0~ 기본 = 자세히 목록(탐색기처럼)
let mSort = pref('jy-msort', 'upd-desc'); // 열 제목 누르면 정렬: name·upd·date·pages + -asc/-desc
// 수정한 날짜: 탐색기처럼 "2026-11-19 오전 9:37"
const fmtStamp = (iso) => {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(+d)) return '';
  const h = d.getHours();
  return `${todayStr(d)} ${h < 12 ? '오전' : '오후'} ${h % 12 || 12}:${String(d.getMinutes()).padStart(2, '0')}`;
};
const M_COLS = [
  ['name', '메모명', (m) => (m.title || '').toLowerCase()],
  ['upd', '수정한 날짜', (m) => m.updatedAt || m.date || ''],
  ['date', '메모 날짜', (m) => m.date || ''],
  ['pages', '쪽', (m) => m.inkPages || 0],
];
function meetingTable(list, q) {
  if (!list.length) return `<div class="empty">${q ? '검색 결과가 없습니다.' : '아직 메모가 없습니다.'}</div>`;
  const [key, dir] = mSort.split('-');
  const get = (M_COLS.find((c) => c[0] === key) || M_COLS[1])[2];
  const sorted = [...list].sort((a, b) => { const x = get(a), y = get(b); const c = x < y ? -1 : x > y ? 1 : 0; return dir === 'asc' ? c : -c; });
  const th = (k, label, cls = '') => `<th class="${cls}"><button type="button" data-msort="${k}" class="${key === k ? 'on' : ''}">${label}${key === k ? (dir === 'asc' ? ' ▲' : ' ▼') : ''}</button></th>`;
  const rows = sorted.map((m) => {
    const hit = inkHit(m, q);
    const extra = [splitList(m.tags).join(', '), m.attendees].filter(Boolean).join(' · ');
    const snip = hit ? `🔤 ${hit.p + 1}쪽: ${hit.t.replace(/\s*\n\s*/g, ' ').slice(0, 120)}` : q ? (m.summary || m.content || '').replace(/\s+/g, ' ').slice(0, 120) : '';
    return `<tr data-open="meetingView" data-id="${m.id}"${hit ? ` data-find="${esc(q)}"` : ''}>
      <td class="mt-name"><span class="mt-ic" style="background:${seriesColor(m.title || '')}">${m.inkPages ? '✍' : '📝'}</span><span><b>${highlight(m.title || '제목 없음', q)}</b>${snip ? `<small>${highlight(snip, q)}</small>` : ''}</span></td>
      <td class="mt-upd">${fmtStamp(m.updatedAt)}</td>
      <td class="mt-date">${fmt(m.date)}</td>
      <td class="mt-pg r">${m.inkPages ? `${m.inkPages}쪽` : '-'}${m.photos?.length ? ` · 📷${m.photos.length}` : ''}</td>
      <td class="mt-extra">${highlight(extra, q)}</td></tr>`;
  }).join('');
  return `<table class="mtable"><thead><tr>${th('name', '메모명')}${th('upd', '수정한 날짜', 'mt-upd')}${th('date', '메모 날짜', 'mt-date')}${th('pages', '쪽', 'r')}<th class="mt-extra">태그·참석자</th></tr></thead><tbody>${rows}</tbody></table>`;
}

function renderMeetings() {
  $$('#mView [data-mv]').forEach((b) => b.classList.toggle('on', b.dataset.mv === mView));
  const q = $('#meetingFilter').value.trim();
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  const all = store.get().meetings;
  const recent = (a, b) => (b.updatedAt || b.date || '').localeCompare(a.updatedAt || a.date || '');
  // 검색 중이거나 목록 보기면 목록
  if (words.length || mView === 'list') {
    const list = all.filter((m) => { const t = meetingText(m); return words.every((w) => hasWord(t, w)); }).sort(recent);
    $('#meetingList').className = 'mtable-wrap';
    $('#meetingList').innerHTML = meetingTable(list, q);
    return;
  }
  // 최근에 고친 메모가 앞에
  const cards = ['<button type="button" class="nb nb-new" data-new="meeting"><span>＋</span><small>새 메모</small></button>'];
  for (const m of [...all].sort(recent)) {
    cards.push(coverHTML({
      color: seriesColor(m.title || ''), title: m.title || '제목 없음', sub: '',
      attrs: `data-open="meetingView" data-id="${m.id}"`, ink: !!m.inkPages,
      foot: `<b>${m.inkPages ? `✍️ ${m.inkPages}쪽` : m.summary ? '요약됨' : '메모'}${m.photos?.length ? ` · 📷${m.photos.length}` : ''}</b><span>${fmt(m.date)}</span>`,
    }));
  }
  $('#meetingList').className = 'nb-grid';
  $('#meetingList').innerHTML = cards.join('');
}
$('#meetingFilter').addEventListener('input', renderMeetings);
// 예전 '누적 노트'의 날짜별 기록 정리 (2026-11-18): 빈 기록은 지우고, 내용 있는 기록은 일반 메모로
let migrating = false;
function migrateSeries() {
  if (migrating) return;
  const olds = store.get().meetings.filter((m) => m.series);
  if (!olds.length) return;
  migrating = true;
  try {
    const empty = (m) => !(m.content || '').trim() && !m.inkPages && !(m.summary || '').trim() && !(m.decisions || []).length && !(m.actions || []).length;
    for (const m of olds) {
      if (empty(m)) { store.remove('meetings', m.id); continue; }
      const same = olds.filter((x) => x.series === m.series && !empty(x)).length;
      const title = same > 1 && (!m.title || m.title === m.series) ? `${m.series} (${+m.date.slice(5, 7)}/${+m.date.slice(8, 10)})` : (m.title || m.series);
      store.upsert('meetings', { id: m.id, series: '', title });
    }
  } finally { migrating = false; }
}
$('#mView').addEventListener('click', (e) => { const b = e.target.closest('[data-mv]'); if (b) { mView = b.dataset.mv; setPref('jy-mview2', mView); renderMeetings(); } });
// 자세히 목록 열 제목: 같은 열을 다시 누르면 오름/내림 바꿈 (이름은 가나다순부터, 나머지는 최근·큰 것부터)
$('#meetingList').addEventListener('click', (e) => {
  const b = e.target.closest('[data-msort]');
  if (!b) return;
  e.stopPropagation();
  const k = b.dataset.msort, [key, dir] = mSort.split('-');
  mSort = `${k}-${key === k ? (dir === 'asc' ? 'desc' : 'asc') : k === 'name' ? 'asc' : 'desc'}`;
  setPref('jy-msort', mSort);
  renderMeetings();
});

/* ---------- 누적 노트 (날짜별 기록) ---------- */
const dlgSeries = $('#dlgSeries');
let curSeries = null;
function openSeries(name) {
  const g = seriesList().find((x) => x.name === name);
  if (!g) return;
  curSeries = name;
  const first = g.items[g.items.length - 1];
  const n = g.items.length;
  $('#seriesBody').innerHTML = `<div class="detail series-detail">
    <div class="series-head" style="--c:${seriesColor(name)}"><span>📒</span><div><h2>${esc(name)}</h2>
      <div class="muted sm">기록 ${n}개 · ${fmt(first.date)} ~ ${fmt(g.last.date)}${g.last.attendees ? ' · ' + esc(g.last.attendees) : ''}</div></div></div>
    <h3>아직 안 끝난 할일 (${g.open.length})</h3>
    ${g.open.length ? g.open.sort(byDue).map((t) => taskItem(t)).join('') : '<div class="muted">모두 완료했습니다 🎉</div>'}
    <h3>날짜별 기록</h3>
    <div class="timeline">${g.items.map((m, i) => `<div class="tl" data-open="meetingView" data-id="${m.id}">
      <div class="tl-no">#${n - i}<br><span>${fmt(m.date)}</span></div>
      <div class="tl-body"><b>${esc(m.title || name)}</b>${m.inkPages ? ` <span class="tag yellow">✍️ ${m.inkPages}쪽</span>` : ''}
        <div class="sub">${esc(m.summary || (m.content || '').slice(0, 160) || (m.inkPages ? '필기 메모' : '내용 없음'))}</div>
        ${m.decisions?.length ? `<ul class="dec">${m.decisions.map((d) => `<li>✔ ${esc(d)}</li>`).join('')}</ul>` : ''}
      </div></div>`).join('')}</div></div>`;
  if (!dlgSeries.open) dlgSeries.showModal();
}
// 오늘 회차 시작: 오늘 기록이 이미 있으면 이어서 쓰고, 없으면 지난 회차의 참석자·태그를 가져와 새로 시작
function startSeriesMeeting(name) {
  const items = store.get().meetings.filter((m) => m.series === name).sort((a, b) => b.date.localeCompare(a.date));
  const today = items.find((m) => m.date === todayStr());
  if (today) return openMeeting(today.id);
  const last = items[0];
  return openMeeting(null, { series: name, title: name, attendees: last?.attendees || '', tags: last?.tags || '' });
}
$('#seriesStart').onclick = () => { dlgSeries.close(); startSeriesMeeting(curSeries); };
$('#seriesExport').onclick = async () => {
  const ms = store.get().meetings.filter((m) => m.series === curSeries);
  const ids = new Set(ms.map((m) => m.id));
  try {
    await exportExcel({ meetings: ms, tasks: store.get().tasks.filter((t) => ids.has(t.meetingId)) }, `${curSeries}_${todayStr()}.xlsx`, ['meetings', 'tasks']);
    toast('엑셀로 저장했습니다.');
  } catch (e) { alert(e.message); }
};
$('#seriesRename').onclick = () => {
  const next = (prompt('노트 새 이름', curSeries) || '').trim();
  if (!next || next === curSeries) return;
  for (const m of store.get().meetings.filter((x) => x.series === curSeries)) {
    store.upsert('meetings', { id: m.id, series: next, title: m.title === curSeries ? next : m.title });
  }
  curSeries = next;
  openSeries(next);
  toast('이름을 바꿨습니다.');
};
function newSeries() {
  const name = (prompt('누적 노트 이름을 입력하세요 (예: 주간업무회의, 프로젝트A, 고객사B)') || '').trim();
  if (!name) return;
  if (seriesList().some((g) => g.name === name)) return startSeriesMeeting(name);
  openMeeting(null, { series: name, title: name });
}

/* ---------- 할일 ---------- */
function renderTasks() {
  const f = $('#taskFilter').value;
  const owner = $('#taskOwner').value.trim();
  const today = todayStr();
  let list = store.get().tasks;
  if (f === 'open') list = list.filter((t) => !t.done);
  if (f === 'done') list = list.filter((t) => t.done);
  if (f === 'overdue') list = list.filter((t) => !t.done && t.due && t.due < today);
  if (owner) list = list.filter((t) => (t.owner || '').includes(owner));
  $('#taskList').innerHTML = listHTML([...list].sort(byDue), taskItem, owner);
}
$('#taskFilter').addEventListener('change', renderTasks);
$('#taskOwner').addEventListener('input', renderTasks);

/* ---------- 조회 · 리포트 ---------- */
let lastResult = { events: [], meetings: [], tasks: [] };

function itemText(kind, x) {
  if (kind === 'events') return [x.title, x.place, x.attendees, x.note, x.category].join(' ');
  if (kind === 'meetings') return meetingText(x);
  return [x.text, x.owner, x.source].join(' ');
}

function query({ q = '', kind = 'all', from = '', to = '' }) {
  const data = store.get();
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  const out = { events: [], meetings: [], tasks: [] };
  for (const k of Object.keys(out)) {
    if (kind !== 'all' && kind !== k) continue;
    const src = k === 'events' && from && to ? expandEvents(data.events, from, to) : data[k];
    out[k] = src.filter((x) => {
      const d = k === 'tasks' ? x.due || (x.createdAt || '').slice(0, 10) : x.date;
      if ((from || to) && !inRange(d, from, to)) return false;
      const t = itemText(k, x).toLowerCase();
      return words.every((w) => hasWord(t, w));
    });
  }
  out.events.sort(byDate); out.meetings.sort(byDate); out.tasks.sort(byDue);
  return out;
}

function renderResults(title, res, q = '', opts = {}) {
  lastResult = res;
  const n = res.events.length + res.meetings.length + res.tasks.length;
  $('#resultTitle').textContent = title;
  $('#resultCount').textContent = `${n}건`;
  let html = '';
  if (res.events.length) html += `<div class="group-title">일정 (${res.events.length})</div>${res.events.map((x) => eventItem(x, q)).join('')}`;
  if (res.meetings.length) {
    html += `<div class="group-title">회의메모 (${res.meetings.length})</div>`;
    html += opts.decisions
      ? res.meetings.map((m) => `<div class="item" data-open="meetingView" data-id="${m.id}"><div class="when">${fmt(m.date)}</div><div class="body"><div class="title">${esc(m.title)}</div><ul class="sub" style="display:block">${m.decisions.map((d) => `<li>${esc(d)}</li>`).join('')}</ul></div></div>`).join('')
      : res.meetings.map((x) => meetingItem(x, q)).join('');
  }
  if (res.tasks.length) html += `<div class="group-title">할일 (${res.tasks.length})</div>${res.tasks.map((x) => taskItem(x, q)).join('')}`;
  $('#results').innerHTML = html || '<div class="empty">조건에 맞는 기록이 없습니다.</div>';
}

function runPreset(p) {
  const today = todayStr();
  const d = new Date();
  const monthFrom = todayStr(new Date(d.getFullYear(), d.getMonth(), 1));
  const monthTo = todayStr(new Date(d.getFullYear(), d.getMonth() + 1, 0));
  const none = { events: [], meetings: [], tasks: [] };
  const { tasks, meetings } = store.get();
  $$('#presets .chip').forEach((c) => c.classList.toggle('active', c.dataset.preset === p));
  if (p === 'week') { const [f, t] = weekRange(0); renderResults(`이번 주 일정 (${fmt(f)} ~ ${fmt(t)})`, { ...none, ...query({ kind: 'events', from: f, to: t }) }); }
  if (p === 'nextweek') { const [f, t] = weekRange(1); renderResults(`다음 주 일정 (${fmt(f)} ~ ${fmt(t)})`, { ...none, ...query({ kind: 'events', from: f, to: t }) }); }
  if (p === 'open') renderResults('미완료 할일', { ...none, tasks: tasks.filter((t) => !t.done).sort(byDue) });
  if (p === 'overdue') renderResults('기한 지난 할일', { ...none, tasks: tasks.filter((t) => !t.done && t.due && t.due < today).sort(byDue) });
  if (p === 'monthMeetings') renderResults(`${d.getMonth() + 1}월 회의 요약`, { ...none, meetings: meetings.filter((m) => inRange(m.date, monthFrom, monthTo)).sort(byDate) });
  if (p === 'decisions') renderResults('최근 결정사항 (최근 30일)', { ...none, meetings: meetings.filter((m) => m.decisions?.length && m.date >= addDays(today, -30)).sort((a, b) => b.date.localeCompare(a.date)) }, '', { decisions: true });
}

$('#presets').addEventListener('click', (e) => { const b = e.target.closest('[data-preset]'); if (b) runPreset(b.dataset.preset); });
const runSearch = () => {
  const params = { q: $('#q').value.trim(), kind: $('#qKind').value, from: $('#qFrom').value, to: $('#qTo').value };
  $$('#presets .chip').forEach((c) => c.classList.remove('active'));
  renderResults(params.q ? `“${params.q}” 검색 결과` : '검색 결과', query(params), params.q);
};
$('#qRun').onclick = runSearch;
$('#q').addEventListener('keydown', (e) => { if (e.key === 'Enter') runSearch(); });
$('#qReset').onclick = () => { $('#q').value = ''; $('#qKind').value = 'all'; $('#qFrom').value = ''; $('#qTo').value = ''; runSearch(); };
$('#qExport').onclick = async () => {
  try { await exportExcel(lastResult, `조회결과_${todayStr()}.xlsx`); toast('엑셀로 저장했습니다.'); } catch (e) { alert(e.message); }
};

/* ---------- AI 질문 ---------- */
function mdToHtml(md) {
  const out = [];
  const rows = esc(md).split('\n');
  for (let i = 0; i < rows.length; i++) {
    const l = rows[i];
    if (/^\s*\|.*\|\s*$/.test(l)) {
      const tbl = [];
      while (i < rows.length && /^\s*\|.*\|\s*$/.test(rows[i])) tbl.push(rows[i++]);
      i--;
      const cells = (r) => r.trim().replace(/^\||\|$/g, '').split('|').map((c) => c.trim());
      const body = tbl.filter((r) => !/^\s*\|[\s:|-]+\|\s*$/.test(r));
      out.push(`<table>${body.map((r, j) => `<tr>${cells(r).map((c) => (j ? `<td>${c}</td>` : `<th>${c}</th>`)).join('')}</tr>`).join('')}</table>`);
      continue;
    }
    if (/^#{1,4}\s/.test(l)) { out.push(`<b>${l.replace(/^#+\s/, '')}</b><br>`); continue; }
    if (/^\s*[-*]\s/.test(l)) { out.push(`• ${l.replace(/^\s*[-*]\s/, '')}<br>`); continue; }
    out.push(l + '<br>');
  }
  return out.join('').replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');
}

function buildContext(question) {
  const data = store.get();
  // 질문 단어와 겹치는 기록을 우선, 이후 최근 기록 순으로 담습니다.
  const words = question.toLowerCase().match(/[가-힣a-z0-9]{2,}/g) || [];
  const score = (t) => words.reduce((s, w) => s + (t.toLowerCase().includes(w.replace(/(은|는|이|가|을|를|에|의|와|과|도|로)$/, '')) ? 1 : 0), 0);
  const recs = [
    ...data.meetings.map((m) => ({ d: m.date, t: `[회의메모] ${m.date} | ${m.series ? '노트: ' + m.series + ' | ' : ''}${m.title} | 참석: ${m.attendees || '-'} | 태그: ${m.tags || '-'}\n요약: ${m.summary || '-'}\n결정: ${(m.decisions || []).join(' / ') || '-'}\n할일: ${(m.actions || []).map((a) => `${a.text}(${a.owner || '담당 미정'}, ${a.due || '기한 없음'})`).join(' / ') || '-'}\n원문: ${(m.content || '').slice(0, 3000)}` })),
    ...data.events.map((e) => ({ d: e.date, t: `[일정] ${e.date} ${e.start || ''}${e.end ? '~' + e.end : ''}${e.repeat ? ` (${repeatLabel(e)} 반복${e.repeatUntil ? ', ' + e.repeatUntil + '까지' : ''})` : ''} | ${e.title} | ${e.category || ''} | 장소: ${e.place || '-'} | 참석: ${e.attendees || '-'} | ${e.done ? '완료' : ''} ${e.note || ''}` })),
    ...data.tasks.map((t) => ({ d: t.due || '', t: `[할일] ${t.text} | 담당: ${t.owner || '-'} | 마감: ${t.due || '-'} | ${t.done ? '완료' : '미완료'} | 출처: ${t.source || '-'}` })),
  ].map((r) => ({ ...r, s: score(r.t) }))
    .sort((a, b) => b.s - a.s || (b.d || '').localeCompare(a.d || ''));
  let total = 0;
  const picked = [];
  for (const r of recs) {
    if (total + r.t.length > 300000) break;
    picked.push(r.t);
    total += r.t.length;
  }
  return `오늘 날짜: ${todayStr()}\n\n` + picked.join('\n\n');
}

$('#aiAsk').onclick = async () => {
  const q = $('#aiQ').value.trim();
  if (!q) return;
  if (!aiEnabled()) {
    $('#aiOut').innerHTML = '<span class="muted">AI 질문은 설정 탭에서 Claude API 키를 입력하면 사용할 수 있습니다. 키 없이도 위의 빠른 리포트와 상세 검색은 바로 사용할 수 있어요.</span>';
    return;
  }
  const btn = $('#aiAsk');
  btn.disabled = true; btn.textContent = '생각 중…';
  $('#aiOut').innerHTML = '<span class="muted">기록을 살펴보는 중입니다…</span>';
  try {
    const ans = await aiAnswer(q, buildContext(q));
    $('#aiOut').innerHTML = mdToHtml(ans);
  } catch (e) {
    $('#aiOut').innerHTML = `<span style="color:var(--danger)">${esc(e.message)}</span>`;
  } finally {
    btn.disabled = false; btn.textContent = '질문';
  }
};
$('#aiQ').addEventListener('keydown', (e) => { if (e.key === 'Enter') $('#aiAsk').click(); });

/* ---------- 폼: 일정 ---------- */
const dlgEvent = $('#dlgEvent'), fEvent = $('#formEvent');
function fill(form, obj) {
  for (const el of form.elements) {
    if (!el.name) continue;
    if (el.type === 'checkbox') el.checked = !!obj[el.name];
    else el.value = obj[el.name] ?? '';
  }
}
function read(form) {
  const o = {};
  for (const el of form.elements) {
    if (!el.name) continue;
    o[el.name] = el.type === 'checkbox' ? el.checked : el.value.trim();
  }
  return o;
}

function syncRepeatUI() {
  const rep = fEvent.elements.repeat.value;
  const occ = fEvent.elements.occ.value;
  fEvent.classList.toggle('has-repeat', !!rep);
  $('#dateLabel').textContent = rep ? '시작 날짜' : '날짜';
  $('#doneLabel').textContent = rep && occ ? `${fmt(occ)} 완료` : '완료';
  $('[data-del-one]', fEvent).hidden = !(rep && occ && fEvent.elements.id.value);
  $('[data-del]', fEvent).textContent = rep && fEvent.elements.id.value ? '반복 전체 삭제' : '삭제';
}
function openEvent(id, date, occ) {
  const e = id ? store.find('events', id) : { date: date || selDate || todayStr(), category: '회의' };
  fill(fEvent, { ...e, occ: occ || '', done: e.repeat ? (e.doneDates || []).includes(occ) : e.done });
  $('[data-del]', fEvent).style.display = id ? '' : 'none';
  $('#occNote').hidden = !(e.repeat && occ);
  $('#occNote').textContent = e.repeat && occ ? `🔁 ${repeatLabel(e)} 반복 일정 · 선택한 날짜 ${fmt(occ)} (내용을 고치면 반복 전체에 적용됩니다)` : '';
  syncRepeatUI();
  dlgEvent.showModal();
}
fEvent.elements.repeat.addEventListener('change', syncRepeatUI);
function eventFromForm() {
  const o = read(fEvent);
  const occ = o.occ;
  delete o.occ;
  if (!o.id) delete o.id;
  if (!o.repeat) o.repeatUntil = '';
  const prev = o.id ? store.find('events', o.id) : null;
  if (o.repeat) {
    // 반복 일정의 '완료'는 그 날짜만
    const set = new Set(prev?.doneDates || []);
    const day = occ || o.date;
    if (o.done) set.add(day); else set.delete(day);
    o.doneDates = [...set].sort();
    o.done = false;
  }
  return { o, occ };
}
fEvent.addEventListener('submit', (ev) => {
  if (ev.submitter?.value !== 'save') return;
  store.upsert('events', eventFromForm().o);
  toast('일정을 저장했습니다.');
});
$('[data-del]', fEvent).onclick = () => {
  const id = fEvent.elements.id.value;
  const e = store.find('events', id);
  const msg = e?.repeat ? '이 반복 일정을 모든 날짜에서 삭제할까요?' : '이 일정을 삭제할까요?';
  if (id && confirm(msg)) { store.remove('events', id); dlgEvent.close(); toast('삭제했습니다.'); }
};
$('[data-del-one]', fEvent).onclick = () => {
  const id = fEvent.elements.id.value;
  const occ = fEvent.elements.occ.value;
  const e = store.find('events', id);
  if (!e || !occ) return;
  store.upsert('events', { id, skip: [...new Set([...(e.skip || []), occ])].sort() });
  dlgEvent.close();
  toast(`${fmt(occ)} 일정만 삭제했습니다.`);
};
$('[data-meeting]', fEvent).onclick = () => {
  const { o, occ } = eventFromForm();
  if (!o.title) { fEvent.reportValidity(); return; }
  const saved = store.upsert('events', o);
  dlgEvent.close();
  const day = occ || saved.date;
  // 이 일정의 메모는 하나: 이미 있으면 그 메모를 열어 이어서 씀 (반복 회의도 같은 메모)
  const existing = store.get().meetings.filter((m) => m.eventId === saved.id).sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''))[0];
  openMeeting(existing?.id, { title: saved.title, date: day, attendees: saved.attendees, tags: saved.category, eventId: saved.id });
};

/* ---------- 회의메모 편집기 (펜 필기 + 텍스트 + 요약) ---------- */
const dlgMeeting = $('#dlgMeeting'), fMeeting = $('#formMeeting');
const actionsToText = (a = []) => a.map((x) => [x.text, x.owner, x.due].filter((v, i) => v || i === 0).join(' / ')).join('\n');
const textToActions = (s) => lines(s).map((l) => { const [text, owner = '', due = ''] = l.split(/\s*\/\s*/); return { text, owner, due }; });
// 상단 도구줄 아이콘 채우기
$$('[data-icon]').forEach((el) => el.insertAdjacentHTML('afterbegin', icon(el.dataset.icon)));
const pad = new InkPad($('#inkHost'), {
  onChange: () => scheduleSave(),
  left: $('#inkLeft'), center: $('#inkCenter'), menu: $('#moreMenu'),
  onImageOpen: (pid) => openPhoto(pid, curPhotos),
});
// 펜·형광펜·지우개·색을 고르면 필기 화면으로
$('#inkCenter').addEventListener('click', (e) => { if (e.target.closest('[data-tool],[data-act=palette]') && fMeeting.dataset.tab !== 'ink') setTab('ink'); });
// 더보기 메뉴
$('#moreBtn').onclick = (e) => { e.stopPropagation(); $('#moreMenu').classList.toggle('open'); };
document.addEventListener('pointerdown', (e) => { if (!e.target.closest('.more')) $('#moreMenu').classList.remove('open'); });
$('#moreMenu').addEventListener('click', (e) => { if (e.target.closest('button') && !e.target.closest('[data-act=finger]')) $('#moreMenu').classList.remove('open'); });
let saveTimer = null;
let lastSaved = '';
fMeeting.addEventListener('input', (e) => { if (!e.target.closest('.ink-host')) scheduleSave(); if (e.target === fMeeting.elements.content) syncTxtMove(); });
// ✍️ 키보드 글 → 필기 맨 앞 쪽 글상자 (그 위에 펜으로 덧쓰기). 되돌리기(↶)는 필기 쪽만 빠지므로 글을 되살리려면 안내
const syncTxtMove = () => {
  $('#txtMove').hidden = !fMeeting.elements.content.value.trim();
  $('#txtMoveAt').hidden = true; $('#btnTxtToInk').hidden = false; // 자리 고르기는 접음
};
// 필기가 있으면 넣을 자리(맨 앞 · 보던 쪽 뒤 · 맨 뒤)를 고름, 빈 메모는 바로 옮김
$('#btnTxtToInk').onclick = () => {
  if (inkBlocked) { toast('⚠ 이 메모의 필기를 불러오지 못해 옮길 수 없습니다'); return; }
  if (pad.isEmpty()) { txtToInk(0); return; }
  const cur = Math.min(inkViewPage, pad.pages.length - 1);
  $('#txtAtCur').textContent = `${cur + 1}쪽 뒤`;
  $('#txtAtCur').hidden = cur === pad.pages.length - 1; // 마지막 쪽이면 '맨 뒤'와 같으므로 숨김
  $('#txtMoveAt').hidden = false;
  $('#btnTxtToInk').hidden = true;
};
$('#txtMoveAt').onclick = (e) => {
  const b = e.target.closest('button');
  if (!b) return;
  $('#txtMoveAt').hidden = true;
  $('#btnTxtToInk').hidden = false;
  const k = b.dataset.at;
  if (k) txtToInk(k === 'front' ? 0 : k === 'end' ? pad.pages.length : Math.min(inkViewPage, pad.pages.length - 1) + 1);
};
function txtToInk(at) {
  const ta = fMeeting.elements.content;
  const text = ta.value;
  if (!text.trim()) return;
  const setText = (v) => { ta.value = v; syncTxtMove(); scheduleSave(300); };
  // ↶ 되돌리면 키보드 글 칸에 글이 돌아오고, ↷ 다시 하면 다시 비움
  const n = pad.insertTextPages(text, at, { undo: () => setText(text), redo: () => setText('') });
  if (!n) return;
  ta.value = '';
  syncTxtMove();
  setTab('ink');
  // 옮긴 첫 쪽 맨 위부터 보이게 (마지막 자리로 가는 것보다 뒤에)
  setTimeout(() => { const el = pad.pagesEl.children[at]; pad.pagesEl.scrollTop = el ? Math.max(0, el.offsetTop - 12) : 0; }, 120);
  scheduleSave(300);
  toast(`✍️ 필기 ${at + 1}쪽${n > 1 ? `~${at + n}쪽` : ''}으로 옮겼습니다 — 글상자 위·옆에 펜으로 쓰면 됩니다`);
}

/* ----- 자동 저장: 쓰는 동안 1.2초 쉬면 저장, 닫을 때·앱을 내릴 때도 저장 ----- */
function setSaveState(state) {
  const el = $('#saveState');
  const t = new Date();
  const hm = `${String(t.getHours()).padStart(2, '0')}:${String(t.getMinutes()).padStart(2, '0')}`;
  el.className = 'save-state ' + state;
  el.textContent = { pending: '✎ 입력 중…', saved: `✓ 자동 저장됨 ${hm}`, idle: '자동 저장', error: '⚠ 저장 실패' }[state] || '';
}
function scheduleSave(delay = 1200) {
  if (!dlgMeeting.open) return;
  setSaveState('pending');
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => saveMeeting(), delay);
}
const autoTitle = (o) => `메모 ${fmt(o.date)}`;

let inkBlocked = false, inkBlockedWarned = false;
let curPhotos = []; // 지금 열린 메모의 사진 목록 [{id, name, at}] (사진 자체는 photos.js / sync.js)
function saveMeeting({ final = false } = {}) {
  if (final) pad.commitText?.(); // 입력 중이던 글상자도 닫을 때 저장
  clearTimeout(saveTimer);
  saveTimer = null;
  const o = read(fMeeting);
  const empty = !o.content && pad.isEmpty() && !o.summary && !o.decisions && !o.actions && !o.title && !curPhotos.length;
  if (!o.id && empty) { setSaveState('idle'); return null; } // 아무것도 안 쓴 새 메모는 저장하지 않음
  if (!o.id) delete o.id;
  if (!o.title) o.title = autoTitle(o);
  // 직접 요약하지 않았으면, 회의를 마칠 때 최신 내용으로 자동 요약을 다시 만듦
  const nt = final ? noteText(o.content) : '';
  if (nt && (!o.summary || o.summarizedBy === '자동')) {
    const r = localSummarize(nt, o.date);
    Object.assign(o, { summary: r.summary, decisions: r.decisions.join('\n'), actions: actionsToText(r.actions), keywords: r.keywords.join(', '), summarizedBy: '자동' });
  }
  const prev = o.id ? store.find('meetings', o.id) : null;
  // 필기는 이번에 실제로 바뀌었을 때만 저장 (불러오는 중이거나 못 불러왔을 때 지우는 일 방지)
  // 필기가 있다고 표시된 메모인데 못 불러왔으면, 새로 쓴 획으로 원래 필기를 덮어쓰지 않음
  if (inkBlocked && pad.dirty) {
    pad.dirty = false;
    if (!inkBlockedWarned) { inkBlockedWarned = true; alert('이 메모의 원래 필기를 불러오지 못해 필기 저장을 멈췄습니다 (원래 필기 보호).\n설정 → ✍️ 필기 점검에서 확인해 주세요.'); }
  }
  // 메모를 닫을 때: 쪽에서 뺀 사진은 사진 파일도 정리 (필기를 못 불러왔거나 옮기는 중이면 건드리지 않음)
  if (final && !inkBlocked && !photoMigrating && curPhotos.length) {
    const used = pad.imageIds();
    for (const p of curPhotos) if (!used.has(p.id)) removePhoto(p.id);
    curPhotos = curPhotos.filter((p) => used.has(p.id));
  }
  const inkChanged = pad.dirty;
  const inkPages = inkChanged ? pad.pageCount() : (prev?.inkPages || 0);
  const inkRev = inkChanged ? (inkPages ? new Date().toISOString() : '') : (prev?.inkRev || '');
  // 필기 쪽 글상자 글자는 찾기용으로 메모 목록에도 함께 저장(동기화됨)
  const inkText = inkChanged ? pad.textBoxes() : (prev?.inkText || []);
  const item = { ...o, inkPages, inkRev, inkText, photos: curPhotos.map((p) => ({ ...p })), decisions: lines(o.decisions), actions: textToActions(o.actions), keywords: splitList(o.keywords) };
  const sig = JSON.stringify(item);
  let m = prev;
  if (sig !== lastSaved || inkChanged) {
    m = store.upsert('meetings', item);
    lastSaved = JSON.stringify({ ...item, id: m.id });
    if (!fMeeting.elements.id.value) {
      fMeeting.elements.id.value = m.id;
      $('[data-del]', fMeeting).style.display = '';
    }
    store.syncMeetingTasks(m);
  }
  if (inkChanged && m) {
    pad.dirty = false;
    saveInk(m.id, inkPages ? { ...pad.getData(), rev: inkRev } : null, { immediate: final })
      .catch(() => { setSaveState('error'); alert('필기를 저장하지 못했습니다. 저장 공간을 확인해주세요.'); });
  }
  if (final) flushInk();
  if (o.title !== fMeeting.elements.title.value && final) fMeeting.elements.title.value = o.title;
  setSaveState('saved');
  return m;
}
// 앱을 내리거나 다른 앱으로 전환할 때도 저장
document.addEventListener('visibilitychange', () => { if (document.hidden && dlgMeeting.open) { saveMeeting(); flushInk(); } });
window.addEventListener('pagehide', () => { if (dlgMeeting.open) { saveMeeting(); flushInk(); } });

let inkViewPage = 0; // 필기 화면을 떠날 때 보던 쪽 (키보드 글 옮길 자리 '보던 쪽 뒤')
function setTab(tab) {
  if (fMeeting.dataset.tab === 'ink' && tab !== 'ink') inkViewPage = pad.currentPage();
  fMeeting.dataset.tab = tab;
  $$('.ed-top [data-tab]').forEach((b) => b.classList.toggle('on', b.dataset.tab === tab));
  $('#sumToggle').classList.toggle('on', tab === 'sum' || !fMeeting.classList.contains('sum-collapsed') && wideScreen());
  if (tab !== 'sum') setPref('jy-ed-tab', tab);
  // 필기 탭을 처음 볼 때(아직 맨 위) 마지막으로 쓴 자리로 — 찾기 중이면 찾기 위치를 우선
  if (tab === 'ink') requestAnimationFrame(() => { pad.layout(true); if (!pad.pagesEl.scrollTop && $('#inkFind').hidden) pad.scrollToLast(); });
}
const wideScreen = () => window.matchMedia('(min-width: 1100px)').matches;
// T 버튼: 텍스트 ↔ 필기 전환
$('.ed-top').addEventListener('click', (e) => {
  const b = e.target.closest('.tbb[data-tab]'); // (폼 자체에도 data-tab이 있으므로 버튼만)
  if (b) setTab(fMeeting.dataset.tab === b.dataset.tab ? 'ink' : b.dataset.tab);
});

/* ----- 요약창 접기/펴기 (가로 화면) ----- */
function setSumCollapsed(v) {
  fMeeting.classList.toggle('sum-collapsed', v);
  $('#sumToggle').classList.toggle('on', !v);
  $('#sumToggle').title = v ? '요약·AI 창 펴기' : '요약·AI 창 접기';
  $('#sumToggle').setAttribute('aria-expanded', String(!v));
  setPref('jy-sum-collapsed', v ? '1' : '0');
  requestAnimationFrame(() => pad.layout(true));
}
let lastNoteTab = 'ink';
$('#sumToggle').onclick = () => {
  if (wideScreen()) return setSumCollapsed(!fMeeting.classList.contains('sum-collapsed'));
  if (fMeeting.dataset.tab === 'sum') setTab(lastNoteTab);
  else { lastNoteTab = fMeeting.dataset.tab; setTab('sum'); }
};
setSumCollapsed(pref('jy-sum-collapsed', '0') === '1');

/* ----- 정보줄(날짜·노트·참석자·태그)은 필요할 때만 펼침 ----- */
function setInfoOpen(v) {
  fMeeting.classList.toggle('info-open', v);
  $('#infoToggle').classList.toggle('on', v);
  setPref('jy-info-open', v ? '1' : '0');
  requestAnimationFrame(() => pad.layout(true));
}
$('#infoToggle').onclick = () => setInfoOpen(!fMeeting.classList.contains('info-open'));

/* ----- 넓게 보기: 위쪽 줄과 요약창을 숨기고 메모장만 (기기 상태창·알림창은 그대로 쓸 수 있게 브라우저 전체화면은 쓰지 않음) ----- */
function setFocus(v) {
  fMeeting.classList.toggle('focus', v);
  try { if (document.fullscreenElement) document.exitFullscreen?.().catch(() => {}); } catch { /* 지원 안 하는 브라우저 */ }
  requestAnimationFrame(() => pad.layout(true));
}
$('#focusToggle').onclick = () => setFocus(!fMeeting.classList.contains('focus'));
$('#focusExit').onclick = () => setFocus(false);
document.addEventListener('fullscreenchange', () => { if (!document.fullscreenElement && fMeeting.classList.contains('focus')) setFocus(false); });

/* ----- 편집기 안에서: 요약 복사, 이어서 기록 ----- */
$('#edCopy').onclick = async () => {
  const m = saveMeeting();
  if (!m) { toast('먼저 내용을 적어주세요.'); return; }
  try { await navigator.clipboard.writeText(summaryText(m)); toast('요약을 복사했습니다. 메일·메신저에 붙여넣으세요.'); } catch { toast('복사할 수 없습니다.'); }
};
/* ----- 누적 노트: 지난 기록 요약과 남은 할일을 옆에 보여줌 ----- */
function renderPrevBox() {
  const name = ''; // 누적 노트 없음 (2026-11-18): 지난 기록 상자는 표시 안 함
  const box = $('#prevBox');
  const curId = fMeeting.elements.id.value;
  const items = name ? store.get().meetings.filter((m) => m.series === name && m.id !== curId).sort((a, b) => b.date.localeCompare(a.date)) : [];
  box.hidden = !items.length;
  $('#edSeries').hidden = !name || !items.length;
  $('#edSeries').dataset.series = name;
  if (!items.length) return;
  const ids = new Set(items.map((m) => m.id));
  const open = store.get().tasks.filter((t) => !t.done && ids.has(t.meetingId)).sort(byDue);
  $('#prevTitle').textContent = `📚 이 노트의 지난 기록 · ${name} (${items.length}개)`;
  $('#prevList').innerHTML =
    (open.length ? `<div class="group-title">남은 할일 ${open.length}건</div>${open.map((t) => taskItem(t)).join('')}` : '') +
    `<div class="group-title">최근 기록</div>` +
    items.slice(0, 4).map((m) => `<div class="prev-item" data-open="meetingView" data-id="${m.id}"><b>${fmt(m.date)}</b> ${esc(m.summary || (m.content || '').slice(0, 100) || (m.inkPages ? '필기 메모' : '-'))}
      ${m.decisions?.length ? `<ul>${m.decisions.slice(0, 3).map((d) => `<li>${esc(d)}</li>`).join('')}</ul>` : ''}</div>`).join('') +
    (items.length > 4 ? `<button type="button" class="btn sm" data-series="${esc(name)}">전체 ${items.length}개 기록 보기</button>` : '');
}
if (0) fMeeting.elements.series.addEventListener('change', () => {
  const name = fMeeting.elements.series.value.trim();
  const last = store.get().meetings.filter((m) => m.series === name).sort((a, b) => b.date.localeCompare(a.date))[0];
  if (last) { // 같은 노트의 지난 참석자·태그를 비어 있을 때만 채움
    if (!fMeeting.elements.attendees.value) fMeeting.elements.attendees.value = last.attendees || '';
    if (!fMeeting.elements.tags.value) fMeeting.elements.tags.value = last.tags || '';
  }
  renderPrevBox();
});

async function openMeeting(id, preset = {}, find = '') {
  if (dlgMeeting.open) saveMeeting({ final: true });
  const m = id ? store.find('meetings', id) : { date: todayStr(), ...preset };
  fill(fMeeting, { ...m, decisions: (m.decisions || []).join('\n'), actions: actionsToText(m.actions), keywords: (m.keywords || []).join(', ') });
  $('#seriesList').innerHTML = seriesList().map((g) => `<option value="${esc(g.name)}"></option>`).join('');
  $('[data-del]', fMeeting).style.display = id ? '' : 'none';
  $('#sumStatus').textContent = m.summarizedBy ? `${m.summarizedBy}으로 요약됨` : '';
  $('#sumDot').classList.toggle('on', !!m.summary);
  $('#btnAiSum').title = aiEnabled() ? '' : '설정에서 API 키를 넣으면 사용할 수 있습니다';
  pad.load(null);
  curPhotos = (m.photos || []).map((p) => ({ ...p }));
  lastSaved = id ? JSON.stringify(read(fMeeting)) : '';
  setSaveState(id ? 'idle' : 'idle');
  renderPrevBox();
  setInfoOpen(!id ? true : pref('jy-info-open', '0') === '1');
  setTab(id && m.content && !m.inkPages ? 'text' : pref('jy-ed-tab', 'ink'));
  inkViewPage = 0;
  syncTxtMove();
  // 예전 버전에서 켜진 전체화면이 남아 있으면 끔 (상단 알림창이 안 내려오는 원인)
  try { if (document.fullscreenElement) document.exitFullscreen?.().catch(() => {}); } catch { /* 무시 */ }
  dlgMeeting.showModal();
  // 키보드 글은 마지막 줄이 보이게 (커서는 옮기지 않음 — 폰 자판이 뜨지 않도록)
  requestAnimationFrame(() => { const ta = fMeeting.elements.content; ta.scrollTop = ta.scrollHeight; });
  inkBlocked = false; inkBlockedWarned = false;
  if (id && m.inkPages) {
    inkBlocked = true; // 불러오기 전에는 저장하지 않음
    let ink = null;
    try { ink = await loadInk(m); } catch { /* 아래에서 안내 */ }
    const n = (ink?.pages || []).reduce((t, p) => t + (p.strokes?.length || 0), 0);
    if (n) { pad.load(ink); inkBlocked = false; if (find) { setTab('ink'); pad.reveal(find); } } else toast('⚠ 필기를 불러오지 못했습니다 — 원래 필기를 지키려고 이 메모의 필기 저장을 멈췄습니다. 설정 → ✍️ 필기 점검');
    if (!m.content) setTab('ink');
  }
  if (curPhotos.length) placeLoosePhotos();
}

/* ---------- 🔍 메모 안 찾기: 필기 쪽 글상자 + 키보드 입력 글 ---------- */
const find = { list: [], i: 0 };
function findRun(keep = false) {
  const q = $('#findQ').value;
  const ink = pad.findTexts(q).map((m) => ({ k: 'ink', m }));
  const ta = fMeeting.elements.content, txt = [];
  const kq = q.trim().toLowerCase();
  if (kq) { const v = (ta.value || '').toLowerCase(); for (let i = v.indexOf(kq); i >= 0 && txt.length < 300; i = v.indexOf(kq, i + 1)) txt.push({ k: 'text', i, n: kq.length }); }
  find.list = [...ink, ...txt];
  if (!keep) find.i = 0;
  find.i = Math.max(0, Math.min(find.i, find.list.length - 1));
  findShow();
}
function findShow() {
  const n = find.list.length, cur = find.list[find.i];
  const q = $('#findQ').value.trim();
  $('#findN').textContent = !q ? '' : n ? `${find.i + 1} / ${n}${cur.k === 'text' ? ' · 키보드 글' : ` · ${cur.m.p + 1}쪽`}` : '없음';
  $('#findN').classList.toggle('none', !!q && !n);
  const inkList = find.list.filter((x) => x.k === 'ink').map((x) => x.m);
  if (!cur) { pad.clearFind(); return; }
  if (cur.k === 'ink') {
    if (fMeeting.dataset.tab !== 'ink') setTab('ink');
    requestAnimationFrame(() => requestAnimationFrame(() => pad.showFind(inkList, inkList.indexOf(cur.m))));
  } else {
    pad.clearFind();
    if (fMeeting.dataset.tab !== 'text') setTab('text');
    const ta = fMeeting.elements.content;
    // 글자 위치를 선택해 보여 줌 (선택 표시는 입력칸에 커서가 있어야 보여서 잠깐 옮김)
    ta.focus({ preventScroll: true }); ta.setSelectionRange(cur.i, cur.i + cur.n);
    const line = ta.value.slice(0, cur.i).split('\n').length - 1;
    ta.scrollTop = Math.max(0, line * (parseFloat(getComputedStyle(ta).lineHeight) || 24) - ta.clientHeight / 3);
  }
}
function findMove(d) { findRun(true); if (!find.list.length) return; find.i = (find.i + d + find.list.length) % find.list.length; findShow(); }
function findOpen() { $('#inkFind').hidden = false; $('#findBtn').classList.add('on'); const q = $('#findQ'); q.focus(); q.select(); if (q.value) findRun(true); }
function findClose() { $('#inkFind').hidden = true; $('#findBtn')?.classList.remove('on'); pad.clearFind(); find.list = []; }
$('#findBtn').onclick = () => ($('#inkFind').hidden ? findOpen() : findClose());
$('#edFind').onclick = () => findOpen(); // 폰: ⋮ 메뉴 안 (도구줄 🔍·📷는 폰에서 숨김 — 제목 칸 자리)
$('#edPhoto').onclick = () => $('#photoBtn').click();
$('#findQ').addEventListener('input', () => findRun());
$('#findQ').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); findMove(e.shiftKey ? -1 : 1); }
  else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); findClose(); }
});
// 키보드 글에서 찾은 낱말이 선택된 채로 Enter → 줄바꿈 대신 다음 찾기 (선택을 바꿨거나 찾기가 닫혀 있으면 평소대로)
fMeeting.elements.content.addEventListener('keydown', (e) => {
  if ($('#inkFind').hidden) return;
  const cur = find.list[find.i], ta = e.target;
  const onMatch = cur?.k === 'text' && ta.selectionStart === cur.i && ta.selectionEnd === cur.i + cur.n;
  if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); findClose(); return; }
  if (e.key === 'Enter' && onMatch) { e.preventDefault(); findMove(e.shiftKey ? -1 : 1); }
});
$('#findPrev').onclick = () => findMove(-1);
$('#findNext').onclick = () => findMove(1);
$('#findClose').onclick = findClose;
// 메모가 열려 있을 때 Ctrl+F(⌘F) = 메모 안 찾기 (브라우저 찾기는 글상자를 못 찾음)
document.addEventListener('keydown', (e) => {
  if (dlgMeeting.open && (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); findOpen(); }
});

function closeMeeting() {
  findClose();
  if (fMeeting.classList.contains('focus')) setFocus(false);
  const m = saveMeeting({ final: true });
  dlgMeeting.close();
  if (m) toast(m.actions?.length ? `저장됨 · 할일 ${m.actions.length}건` : '저장했습니다.');
  return true;
}
$('[data-cancel]', fMeeting).onclick = closeMeeting;
dlgMeeting.addEventListener('cancel', (e) => { e.preventDefault(); closeMeeting(); });

/* ----- 메모 사진: 📷 버튼(탭은 카메라·갤러리), PC는 붙여넣기(Ctrl+V)·끌어놓기 ----- */
// 사진은 필기 쪽 안에 들어감 (ink.js 획 목록의 { t:'img', pid }), 사진 파일은 photos.js·sync.js
setImageSource(async (pid) => (await getPhoto(pid))?.data);
// 1.20.0(메모 위 사진 줄)에서 붙인 사진 중 쪽에 없는 것은 쪽 안으로 옮김
let photoMigrating = false;
async function placeLoosePhotos() {
  if (inkBlocked) return;
  const used = pad.imageIds();
  const loose = curPhotos.filter((p) => !used.has(p.id));
  if (!loose.length) return;
  photoMigrating = true;
  try {
    for (const p of loose) {
      const rec = await getPhoto(p.id).catch(() => null);
      pad.insertImage(p.id, rec?.w || 800, rec?.h || 600, { select: false });
    }
  } finally { photoMigrating = false; }
}
async function addPhotos(files) {
  const imgs = [...(files || [])].filter((f) => /^image\//.test(f.type));
  if (!imgs.length) return;
  setSaveState('pending');
  const recs = [];
  for (const f of imgs) {
    try {
      const s = await shrinkImage(f);
      recs.push({ id: 'ph' + uid(), name: f.name || '붙여넣은 사진', at: new Date().toISOString(), ...s });
    } catch (e) { toast(e.message || '사진을 열 수 없습니다.'); }
  }
  if (!recs.length) { setSaveState('idle'); return; }
  curPhotos.push(...recs.map(({ id, name, at }) => ({ id, name, at })));
  const m = saveMeeting(); // 새 메모면 여기서 만들어짐
  if (!m) return;
  try {
    for (const r of recs) await savePhoto({ ...r, mid: m.id });
  } catch {
    setSaveState('error');
    alert('사진을 저장하지 못했습니다. 저장 공간을 확인해주세요.');
  }
  if (fMeeting.dataset.tab !== 'ink') setTab('ink');
  await new Promise((r) => requestAnimationFrame(r));
  for (const r of recs) pad.insertImage(r.id, r.w, r.h);
  toast(recs.length > 1 ? `사진 ${recs.length}장을 넣었습니다.` : '사진을 넣었습니다. 끌어서 옮기고, 파란 점으로 크기를 바꾸세요.');
}
$('#photoBtn').onclick = () => $('#photoIn').click();
$('#photoIn').onchange = (e) => { addPhotos(e.target.files); e.target.value = ''; };
dlgMeeting.addEventListener('paste', (e) => {
  const files = [...(e.clipboardData?.files || [])].filter((f) => /^image\//.test(f.type));
  if (!files.length) return;
  e.preventDefault();
  addPhotos(files);
});
dlgMeeting.addEventListener('dragover', (e) => {
  if (![...(e.dataTransfer?.items || [])].some((i) => i.kind === 'file')) return;
  e.preventDefault();
  dlgMeeting.classList.add('drop-on');
});
dlgMeeting.addEventListener('dragleave', (e) => { if (!dlgMeeting.contains(e.relatedTarget)) dlgMeeting.classList.remove('drop-on'); });
dlgMeeting.addEventListener('drop', (e) => {
  dlgMeeting.classList.remove('drop-on');
  if (!e.dataTransfer?.files?.length) return;
  e.preventDefault();
  addPhotos(e.dataTransfer.files);
});

// 크게 보기 · 저장 · 삭제
const dlgPhoto = $('#dlgPhoto');
let pvCur = null; // { rec, list, onDelete }
async function openPhoto(pid, list, onDelete) {
  const rec = await getPhoto(pid).catch(() => null);
  if (!rec) { toast('이 사진을 아직 받지 못했습니다. 인터넷 연결·로그인을 확인해주세요.'); return; }
  pvCur = { rec, onDelete };
  const i = list.findIndex((p) => p.id === pid);
  $('#pvImg').src = rec.data;
  $('#pvInfo').textContent = `${i + 1} / ${list.length}${rec.w ? ` · ${rec.w}×${rec.h}` : ''}`;
  $('#pvDel').hidden = !onDelete;
  dlgPhoto.showModal();
}
$('#pvClose').onclick = () => dlgPhoto.close();
dlgPhoto.addEventListener('click', (e) => { if (e.target === dlgPhoto) dlgPhoto.close(); });
/* ---------- 메모 공유·내보내기 (memoshare.js) ---------- */
// 파일은 고를 때 미리 만들어 둠 → 📤 공유를 누르는 즉시 공유 창이 뜸(늦으면 브라우저가 막음)
const dlgShare = $('#dlgShare');
let shFiles = null, shJob = 0, shPages = [];
const shKind = () => $('#shKinds input:checked')?.value || 'png';
async function shPrepare() {
  const job = ++shJob;
  shFiles = null;
  $('#shShare').disabled = $('#shDown').disabled = true;
  $('#shStatus').textContent = '⏳ 만드는 중…';
  try {
    const { makeFiles, canShareFiles } = await import('./memoshare.js');
    const title = fMeeting.elements.title.value.trim() || '메모';
    const date = fMeeting.elements.date?.value || todayStr();
    const files = await makeFiles(shPages, shKind(), `${title}_${date}`);
    if (job !== shJob) return;
    shFiles = files;
    const mb = files.reduce((t, f) => t + f.size, 0) / 1048576;
    const share = canShareFiles(files);
    $('#shDown').disabled = false;
    $('#shShare').disabled = !share;
    $('#shShare').title = share ? '' : '이 기기·브라우저는 바로 공유를 지원하지 않습니다 (다운로드를 이용하세요)';
    $('#shStatus').textContent = `✅ 준비됨 · 파일 ${files.length}개 · ${mb < 1 ? `${Math.max(1, Math.round(mb * 1024))}KB` : `${mb.toFixed(1)}MB`}${share ? '' : ' · 이 기기에서는 바로 공유가 안 되어 다운로드만 가능'}`;
  } catch (err) {
    if (job === shJob) $('#shStatus').textContent = `⚠ 만들지 못했습니다: ${err.message || err}`;
  }
}
$('#edShare').onclick = () => {
  pad.commitText?.();
  shPages = pad.getData().pages.filter((p) => p.strokes.length);
  if (!shPages.length) { toast('필기 쪽이 없습니다 — 펜 필기·글상자·사진이 있는 쪽만 내보낼 수 있습니다.'); return; }
  $('#shInfo').textContent = `「${fMeeting.elements.title.value.trim() || '메모'}」 필기 ${shPages.length}쪽 · 노트 종이 모양 그대로 (빈 쪽 제외)`;
  dlgShare.showModal();
  shPrepare();
};
$('#shKinds').addEventListener('change', shPrepare);
$('#shClose').onclick = () => { shJob++; dlgShare.close(); };
$('#shDown').onclick = async () => {
  if (!shFiles) return;
  const { downloadFiles } = await import('./memoshare.js');
  await downloadFiles(shFiles);
  toast(shFiles.length > 1 ? `${shFiles.length}개 파일을 저장했습니다.` : `저장했습니다: ${shFiles[0].name}`);
};
$('#shShare').onclick = async () => {
  if (!shFiles) return;
  try {
    await navigator.share({ files: shFiles, title: fMeeting.elements.title.value.trim() || '메모' });
    dlgShare.close();
  } catch (err) {
    if (err?.name !== 'AbortError') toast(`공유하지 못했습니다 — ⬇ 다운로드를 이용해 주세요. (${err?.message || err})`);
  }
};

$('#pvSave').onclick = () => {
  if (!pvCur) return;
  const a = document.createElement('a');
  const base = (fMeeting.elements.title.value || store.find('meetings', pvCur.rec.mid)?.title || '메모').replace(/[\\/:*?"<>|]/g, '_');
  a.href = pvCur.rec.data;
  a.download = `${base}_사진.jpg`;
  a.click();
};
$('#pvDel').onclick = () => {
  if (!pvCur?.onDelete || !confirm('이 사진을 메모에서 삭제할까요?')) return;
  pvCur.onDelete(pvCur.rec.id);
  dlgPhoto.close();
};

function applySummary(r, by) {
  fMeeting.elements.summary.value = r.summary || '';
  fMeeting.elements.decisions.value = (r.decisions || []).join('\n');
  fMeeting.elements.actions.value = actionsToText(r.actions);
  fMeeting.elements.keywords.value = (r.keywords || []).join(', ');
  fMeeting.elements.summarizedBy.value = by;
  $('#sumDot').classList.add('on');
  $('#sumStatus').textContent = `${by}으로 요약했습니다. 필요하면 고치세요. (자동 저장됩니다)`;
  if (fMeeting.classList.contains('sum-collapsed')) setSumCollapsed(false);
  if (window.matchMedia('(max-width: 1099px)').matches) setTab('sum');
  scheduleSave(300);
}
// 자동 요약이 읽는 글 = 키보드 글 + 필기 쪽 글상자 글 (펜 필기 그림은 못 읽음)
function noteText(content) {
  return [content || '', ...pad.textBoxes().map((x) => x.t)].filter((t) => t.trim()).join('\n\n');
}
$('#btnLocalSum').onclick = () => {
  const content = noteText(fMeeting.elements.content.value);
  if (!content.trim()) {
    $('#sumStatus').textContent = pad.isEmpty() ? '메모 내용을 먼저 입력해주세요.' : '자동 요약은 글(키보드 글·글상자)만 읽습니다. 펜 필기는 “✨ AI 요약” 또는 “필기 텍스트 변환”을 사용하세요.';
    return;
  }
  applySummary(localSummarize(content, fMeeting.elements.date.value), '자동 요약');
};

async function busy(btn, msg, fn) {
  btn.disabled = true;
  $('#sumStatus').textContent = msg;
  try { await fn(); } catch (e) { $('#sumStatus').textContent = e.message; } finally { btn.disabled = false; }
}
$('#btnAiSum').onclick = () => {
  const o = read(fMeeting);
  if (!o.content && pad.isEmpty()) { $('#sumStatus').textContent = '메모 내용을 먼저 입력해주세요.'; return; }
  if (!aiEnabled()) {
    const nt = noteText(o.content);
    if (nt) {
      applySummary(localSummarize(nt, o.date), '자동 요약');
      $('#sumStatus').textContent = 'API 키가 없어 자동 요약을 사용했습니다. (필기 인식·AI 요약은 설정에서 키 입력 후 사용)';
    } else {
      $('#sumStatus').textContent = '펜 필기를 요약하려면 설정에서 Claude API 키를 입력해주세요.';
    }
    return;
  }
  busy($('#btnAiSum'), 'AI가 메모와 필기를 읽고 요약하는 중…', async () => applySummary(await aiSummarize(o, pad.toImages()), 'AI 요약'));
};
$('#btnTranscribe').onclick = () => {
  if (pad.isEmpty()) { $('#sumStatus').textContent = '변환할 펜 필기가 없습니다.'; return; }
  if (!aiEnabled()) { $('#sumStatus').textContent = '필기 텍스트 변환은 설정에서 Claude API 키를 입력하면 사용할 수 있습니다.'; return; }
  busy($('#btnTranscribe'), '필기를 읽는 중…', async () => {
    const text = (await aiTranscribe(pad.toImages())).trim();
    const ta = fMeeting.elements.content;
    ta.value = ta.value.trim() ? `${ta.value.trim()}\n\n[필기 변환]\n${text}` : text;
    scheduleSave(300);
    $('#sumStatus').textContent = '필기를 텍스트로 옮겼습니다. 텍스트 탭에서 확인하세요. (필기 원본도 그대로 보관됩니다)';
    setTab('text');
  });
};

fMeeting.addEventListener('submit', (ev) => {
  ev.preventDefault();
  closeMeeting();
});
$('[data-del]', fMeeting).onclick = () => {
  const id = fMeeting.elements.id.value;
  if (id && confirm('이 회의메모(필기·사진 포함)와 연결된 할일을 삭제할까요?')) {
    clearTimeout(saveTimer);
    store.remove('meetings', id);
    saveInk(id, null).catch(() => {});
    for (const p of curPhotos) removePhoto(p.id);
    curPhotos = [];
    pad.dirty = false;
    dlgMeeting.close();
    toast('삭제했습니다.');
  }
};

/* ---------- 회의 상세 ---------- */
const dlgView = $('#dlgView');
let viewId = null;
function summaryText(m) {
  return [`[${m.date}] ${m.title}`, m.attendees && `참석: ${m.attendees}`, '', '■ 요약', m.summary || '-',
    '', '■ 결정사항', ...(m.decisions?.length ? m.decisions.map((d) => '- ' + d) : ['-']),
    '', '■ 할일', ...(m.actions?.length ? m.actions.map((a) => `- ${a.text}${a.owner ? ' (' + a.owner + ')' : ''}${a.due ? ' ~' + a.due : ''}`) : ['-'])].filter((x) => x !== undefined && x !== false).join('\n');
}
function openMeetingView(id) {
  const m = store.find('meetings', id);
  if (!m) return;
  viewId = id;
  $('#viewBody').innerHTML = `<div class="detail">
    <h2>${esc(m.title)}</h2>
    <div class="muted sm">${fmt(m.date)} · ${esc(m.attendees || '참석자 미기재')} ${m.summarizedBy ? `· <span class="tag gray">${esc(m.summarizedBy)}</span>` : ''}</div>
    <div>${splitList(m.tags).map((t) => `<span class="tag">${esc(t)}</span>`).join('')}${(m.keywords || []).map((k) => `<span class="tag gray">#${esc(k)}</span>`).join('')}</div>
    <h3>요약</h3><div>${esc(m.summary || '요약 없음')}</div>
    <h3>결정사항</h3>${m.decisions?.length ? `<ul>${m.decisions.map((d) => `<li>${esc(d)}</li>`).join('')}</ul>` : '<div class="muted">없음</div>'}
    <h3>할일</h3>${m.actions?.length ? `<ul>${m.actions.map((a) => `<li>${esc(a.text)} ${a.owner ? `<span class="tag">${esc(a.owner)}</span>` : ''}${a.due ? `<span class="tag gray">~${fmt(a.due)}</span>` : ''}</li>`).join('')}</ul>` : '<div class="muted">없음</div>'}
    ${m.inkPages ? `<h3>펜 필기 (${m.inkPages}쪽)</h3><div id="viewInk" class="ink-preview"></div>` : ''}
    ${m.content ? `<h3>텍스트 메모</h3><div class="raw">${esc(m.content)}</div>` : ''}</div>`;
  dlgView.showModal();
  if (m.inkPages) loadInk(m).then((d) => renderInkPreview($('#viewInk'), d)).catch(() => {});
}
$('#viewEdit').onclick = () => { dlgView.close(); openMeeting(viewId); };
$('#viewCopy').onclick = async () => {
  try { await navigator.clipboard.writeText(summaryText(store.find('meetings', viewId))); toast('요약을 복사했습니다. 메일·메신저에 붙여넣으세요.'); } catch { toast('복사할 수 없습니다.'); }
};

/* ---------- 폼: 할일 ---------- */
const dlgTask = $('#dlgTask'), fTask = $('#formTask');
function openTask(id) {
  const t = id ? store.find('tasks', id) : { due: '' };
  fill(fTask, t);
  $('[data-del]', fTask).style.display = id ? '' : 'none';
  dlgTask.showModal();
}
fTask.addEventListener('submit', (ev) => {
  if (ev.submitter?.value !== 'save') return;
  const o = read(fTask);
  if (!o.id) delete o.id;
  store.upsert('tasks', o);
  toast('할일을 저장했습니다.');
});
$('[data-del]', fTask).onclick = () => {
  const id = fTask.elements.id.value;
  if (id && confirm('이 할일을 삭제할까요?')) { store.remove('tasks', id); dlgTask.close(); }
};

/* ---------- 전역 클릭 처리 ---------- */
document.addEventListener('click', (e) => {
  const tog = e.target.closest('[data-toggle]');
  if (tog) {
    const t = store.find('tasks', tog.dataset.toggle);
    store.upsert('tasks', { id: t.id, done: tog.checked });
    if (tog.checked) toast('완료 처리했습니다 👍');
    return;
  }
  const close = e.target.closest('[data-close]');
  if (close) { close.closest('dialog').close(); return; }
  const nw = e.target.closest('[data-new]');
  if (nw) {
    const k = nw.dataset.new;
    if (k === 'event') openEvent(null, nw.dataset.date);
    if (k === 'meeting') openMeeting(null);
    if (k === 'task') openTask(null);
    return;
  }
  const sr = e.target.closest('[data-series]');
  // 노트 표지를 누르면 창 없이 바로 오늘 기록(메모장)으로
  if (sr && sr.classList.contains('nb')) { startSeriesMeeting(sr.dataset.series); return; }
  if (sr) { if (dlgMeeting.open) closeMeeting(); if (dlgView.open) dlgView.close(); openSeries(sr.dataset.series); return; }
  const op = e.target.closest('[data-open]');
  if (op) {
    const { open, id } = op.dataset;
    if (open === 'event') openEvent(id, null, op.dataset.occ);
    if (open === 'meetingView') openMeeting(id, {}, op.dataset.find); // 요약 창 없이 바로 메모장으로 (찾기로 열면 그 글상자로)
    if (open === 'task') openTask(id);
    return;
  }
  const gv = e.target.closest('[data-go-view]');
  if (gv) { show(gv.dataset.goView); return; }
  const cm = e.target.closest('[data-calmode]');
  if (cm) { setCalMode(cm.dataset.calmode); return; }
  const go = e.target.closest('.stat[data-go]');
  if (go) { show(go.dataset.go); return; }
  const pr = e.target.closest('.stat[data-preset]');
  if (pr) { show('search'); runPreset(pr.dataset.preset); }
});
// 다이얼로그 바깥 클릭 시 닫기
$$('dialog').forEach((d) => d.addEventListener('click', (e) => { if (e.target === d) d.close(); }));

/* ---------- 설정 · 데이터 ---------- */
function renderSettings() {
  const s = settings.get();
  $('#apiKey').value = s.apiKey;
  $('#model').value = s.model;
  const on = aiEnabled();
  $('#aiBadge').textContent = on ? 'AI 사용 가능' : 'API 키 필요';
  $('#aiBadge').classList.toggle('on', on);
}
$('#saveSettings').onclick = () => {
  settings.set({ apiKey: $('#apiKey').value.trim(), model: $('#model').value });
  renderSettings();
  toast('설정을 저장했습니다.');
};
$('#xlsxExport').onclick = async () => {
  try { await exportExcel(store.get(), `업무기록_${todayStr()}.xlsx`); toast('엑셀 파일을 저장했습니다.'); } catch (e) { alert(e.message); }
};
$('#xlsxImport').onchange = async (e) => {
  const f = e.target.files[0];
  if (!f) return;
  try {
    const d = await importExcel(f);
    store.merge(d);
    toast(`가져오기 완료: 일정 ${d.events.length} · 회의 ${d.meetings.length} · 할일 ${d.tasks.length}`);
  } catch (err) { alert('가져오기 실패: ' + err.message); }
  e.target.value = '';
};
$('#jsonExport').onclick = async () => {
  let ink = {};
  try { ink = await inkdb.all(); } catch { /* 필기 없음 */ }
  const blob = new Blob([JSON.stringify({ ...store.get(), ink })], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `업무노트_백업_${todayStr()}.json`;
  a.click();
  URL.revokeObjectURL(a.href);
};
$('#jsonImport').onchange = async (e) => {
  const f = e.target.files[0];
  if (!f) return;
  try {
    const d = JSON.parse(await f.text());
    if (!d.events || !d.meetings) throw new Error('백업 파일 형식이 아닙니다.');
    const { ink = {}, ...rest } = d;
    if (confirm('현재 데이터를 백업 파일 내용으로 바꿀까요? (취소 시 합치기)')) { await inkdb.clear(); store.replaceAll(rest); } else store.merge(rest);
    for (const [id, v] of Object.entries(ink)) await inkdb.put(id, { ...v, synced: false });
    sync.syncNow();
    toast('복원했습니다.');
  } catch (err) { alert('복원 실패: ' + err.message); }
  e.target.value = '';
};
// ✍️ 필기 점검·복구
const inkRow = (x) => {
  const L = x.local, C = x.cloud, P = x.prev;
  const best = Math.max(L?.strokes || 0, C?.strokes || 0, P?.strokes || 0);
  const ok = L?.strokes && L.strokes === best;
  const btn = (from, n, label) => (n && n === best && !ok ? `<button class="btn sm primary" data-ink-restore="${x.id}" data-from="${from}">${label}</button>` : '');
  return `<tr><td>${esc(x.title || '')}<div class="muted sm">${fmt(x.date)} · 표시 ${x.pages}쪽</div></td>
    <td class="r">${L ? `${L.strokes}획${L.synced ? '' : ' <span class="muted sm">(미전송)</span>'}` : '<span class="muted">없음</span>'}</td>
    <td class="r">${P ? `${P.strokes}획` : '<span class="muted">-</span>'}</td>
    <td class="r">${C ? `${C.strokes}획 <span class="muted sm">${Math.round(C.bytes / 1024)}KB</span>` : x.cloudErr ? `<span class="minus sm">${esc(x.cloudErr)}</span>` : '<span class="muted">없음</span>'}</td>
    <td>${ok ? '<span class="ok">✓ 정상</span>' : best ? `${btn('local', L?.strokes, '이 기기 것으로')}${btn('prev', P?.strokes, '이전 판으로')}${btn('cloud', C?.strokes, '클라우드 것으로')}` : '<span class="minus">어디에도 없음</span>'}</td></tr>`;
};
async function runInkCheck() {
  const box = $('#inkCheckOut');
  box.innerHTML = '<p class="muted sm">확인하는 중…</p>';
  try {
    const r = await inkReport();
    box.innerHTML = `<p class="sm">${r.signedIn ? `☁️ 로그인됨 (${esc(r.email)})` : '<b class="minus">☁️ 로그인 안 됨 — 클라우드 필기는 확인할 수 없습니다 (위에서 로그인 후 다시 점검)</b>'}${r.error ? ` · <span class="minus">최근 동기화 오류: ${esc(r.error)}</span>` : ''}</p>
      ${r.items.length ? `<div class="fr-scroll"><table class="fr-table"><tr><th>메모</th><th class="r">이 기기</th><th class="r">이전 판</th><th class="r">클라우드</th><th>상태</th></tr>${r.items.map(inkRow).join('')}</table></div>` : '<p class="muted">필기가 있는 메모가 없습니다.</p>'}`;
  } catch (e) { box.innerHTML = `<p class="minus">점검 실패: ${esc(e.message || e)}</p>`; }
}
$('#inkCheck').onclick = runInkCheck;
$('#inkCheckOut').addEventListener('click', async (e) => {
  const b = e.target.closest('[data-ink-restore]');
  if (!b || !confirm('이 메모의 필기를 선택한 쪽 내용으로 되돌릴까요?')) return;
  try { const n = await restoreInk(b.dataset.inkRestore, b.dataset.from); toast(`필기 ${n}쪽을 되돌렸습니다.`); runInkCheck(); } catch (err) { alert(err.message || err); }
});
$('#wipe').onclick = () => {
  const cloud = sync.signedIn() ? '\n(로그인 중이라 다른 기기와 클라우드에서도 삭제됩니다)' : '';
  if (confirm('모든 일정·회의메모·할일을 삭제합니다. 먼저 백업하셨나요?' + cloud) && confirm('정말 삭제할까요? 되돌릴 수 없습니다.')) {
    store.replaceAll({ events: [], meetings: [], tasks: [] });
    inkdb.clear().catch(() => {});
    toast('모두 삭제했습니다.');
  }
};
$('#loadSample').onclick = () => {
  const t = todayStr();
  const sample = [
    { title: '주간 업무회의', date: addDays(t, -7), attendees: '김팀장, 이대리, 박주임', tags: '주간회의, 프로젝트A',
      content: '프로젝트A 1차 시안 진행 상황 공유.\n디자인 시안은 이번 주 금요일까지 완료 예정.\n예산은 기존 안대로 3천만원으로 확정.\n@이대리 고객사 요구사항 정리해서 ' + addDays(t, -2) + '까지 공유\n@박주임 일정표 업데이트 담당\n다음 회의에서 QA 일정 논의 필요.' },
    { title: '고객사 B 미팅', date: addDays(t, -2), attendees: '김팀장, 고객사 담당자', tags: '고객사B, 영업',
      content: '고객사 B 신규 계약 범위 논의.\n유지보수 포함 1년 계약으로 합의.\n견적서는 @김팀장 이 ' + addDays(t, 3) + '까지 송부.\n추가 기능 요청 2건은 검토 필요.' },
  ];
  sample.forEach((s) => {
    const r = localSummarize(s.content, s.date);
    const m = store.upsert('meetings', { ...s, summary: r.summary, decisions: r.decisions, actions: r.actions, keywords: r.keywords, summarizedBy: '자동 요약' });
    store.syncMeetingTasks(m);
  });
  [
    { title: '팀 주간회의', date: t, start: '10:00', end: '11:00', category: '회의', place: '3층 회의실', attendees: '팀 전체' },
    { title: '월간 보고서 제출', date: addDays(t, 2), category: '마감' },
    { title: '고객사 B 방문', date: addDays(t, 4), start: '14:00', category: '외근', place: '고객사 B 본사' },
  ].forEach((e) => store.upsert('events', e));
  toast('예시 데이터를 넣었습니다.');
};

/* ---------- 탭·PC 동기화 ---------- */
const timeLabel = (iso) => {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
};
sync.subscribe((s) => {
  const label = {
    off: '동기화 꺼짐 (이 기기에만 저장)',
    signedout: '로그인하면 탭·PC가 동기화됩니다',
    syncing: '동기화 중…',
    synced: `동기화됨${s.lastSync ? ' · ' + timeLabel(s.lastSync) : ''}`,
    error: '동기화 오류',
  }[s.status] || '';
  const chip = $('#syncChip');
  chip.textContent = { off: '💾 이 기기에만 저장', signedout: '☁️ 로그인 필요', syncing: '🔄 동기화 중', synced: '☁️ 동기화됨', error: '⚠️ 동기화 오류' }[s.status];
  chip.className = 'sync-chip ' + s.status;
  chip.title = s.error || label;
  $('#syncStatus').innerHTML = `<b>${esc(label)}</b>${s.email ? `<br><span class="muted sm">계정: ${esc(s.email)}</span>` : ''}${s.error ? `<br><span class="err sm">${esc(s.error)}</span>` : ''}`;
  $('#syncLogin').hidden = s.status !== 'signedout';
  $('#syncLogout').hidden = !s.email;
  $('#syncNow').hidden = !s.email;
  $('#syncSetup').open = s.status === 'off';
});
$('#syncChip').onclick = () => show('settings');
$('#syncLogin').onclick = async () => {
  try { await sync.signIn(); } catch (e) { alert(e.message); }
};
$('#syncLogout').onclick = async () => {
  if (confirm('로그아웃할까요? 이 기기의 기록은 그대로 남고, 동기화만 멈춥니다.')) await sync.signOut();
};
$('#syncNow').onclick = async () => {
  const r = await sync.syncNow();
  if (r) toast(`동기화 완료 (받음 ${r.down} · 보냄 ${r.up})`);
};
$('#fbSave').onclick = () => {
  const text = $('#fbConfig').value.trim();
  const cfg = parseConfig(text);
  if (text && !cfg) { alert('설정 형식을 인식하지 못했습니다. Firebase 콘솔의 firebaseConfig 내용을 그대로 붙여넣어주세요.'); return; }
  settings.set({ firebase: cfg });
  toast('저장했습니다. 다시 불러옵니다…');
  setTimeout(() => location.reload(), 600);
};
const curCfg = getConfig();
if (curCfg) $('#fbConfig').value = JSON.stringify(curCfg, null, 2);
sync.init();

/* ---------- 버전 표시 · 업데이트 알림 ---------- */
$('#appVer').textContent = `v${APP_VERSION}`;
$('#setVer').textContent = `버전 v${APP_VERSION} · 업데이트 내역`;
function showChanges(list, title) {
  $('#updateBody').innerHTML = `<div class="detail"><h2>${title}</h2>` + list.map((c) => `
    <h3>v${esc(c.v)} <span class="muted sm">${esc(c.date)}</span></h3>
    <ul>${c.items.map((i) => `<li>${esc(i)}</li>`).join('')}</ul>`).join('') + '</div>';
  const d = $('#dlgUpdate');
  if (!d.open) d.showModal();
}
$('#appVer').onclick = $('#setVer').onclick = () => showChanges(CHANGES.slice(0, 5), '업데이트 내역');
// 접속 시: 지난번에 본 버전보다 새 버전이면 바뀐 내용을 알려줌
(() => {
  const seen = pref('jy-seen-version', '');
  setPref('jy-seen-version', APP_VERSION);
  if (seen === APP_VERSION) return;
  const news = seen ? CHANGES.filter((c) => cmpVersion(c.v, seen) > 0) : CHANGES.slice(0, 1);
  if (news.length) setTimeout(() => showChanges(news, `🎉 새 버전 v${APP_VERSION}이 적용되었습니다`), 500);
})();
// 앱을 켜둔 동안 새 버전이 올라오면 '지금 적용' 안내
let latestRemote = APP_VERSION;
async function checkUpdate() {
  try {
    const res = await fetch('js/version.js', { cache: 'no-store' });
    const v = ((await res.text()).match(/APP_VERSION\s*=\s*'([^']+)'/) || [])[1];
    if (v && cmpVersion(v, APP_VERSION) > 0 && v !== latestRemote) {
      latestRemote = v;
      $('#updateBarText').textContent = `새 버전 v${v}이 있습니다`;
      $('#updateBar').hidden = false;
    }
  } catch { /* 오프라인 */ }
}
$('#updateApply').onclick = () => {
  if (dlgMeeting.open) saveMeeting({ final: true });
  flushInk();
  setTimeout(() => location.reload(), 400);
};
$('#updateLater').onclick = () => { $('#updateBar').hidden = true; };
document.addEventListener('visibilitychange', () => { if (!document.hidden) checkUpdate(); });
setInterval(checkUpdate, 30 * 60 * 1000);
setTimeout(checkUpdate, 5000);

initFreight();
initClosing();
initBoard({ openAuto: (type) => openAutoType(type), setPrev: (type, file) => (type === 'freight' ? setFreightPrev(file) : setClosingPrev(file)) });
initRdVault();
initRdAsk();
initKpi({ toast });
initStock({ toast });

/* ---------- 시작 ---------- */
function renderAll() {
  if (dlgSeries.open && curSeries) openSeries(curSeries);
  if (dlgMeeting.open) renderPrevBox();
  renderDashboard();
  renderCalendar();
  renderWeek();
  renderMeetings();
  renderTasks();
  renderSettings();
}
store.subscribe(renderAll);
renderAll();
// 주단위 고정 회의: 기기마다 처음 한 번 등록 (이후 수정·삭제는 일정에서)
try {
  // 주단위 고정 회의 자동 등록 (이름 없이 넣기로 사용자 결정 2026-11-18) — 기기마다 처음 한 번
  const WEEKLY_ON = true;
  if (WEEKLY_ON && !localStorage.getItem('jywork-weekly-seeded')) { store.seed('events', WEEKLY_SEED); localStorage.setItem('jywork-weekly-seeded', '1'); }
} catch { /* 저장 불가 */ }
// 예전 누적 노트 기록 정리: 시작할 때 + 다른 기기에서 받은 뒤
migrateSeries();
store.subscribe(() => setTimeout(migrateSeries, 0));
setCalMode((() => { try { return localStorage.getItem('jy-calmode2') || 'week'; } catch { return 'week'; } })());
runPreset('week');
const startView = location.hash.slice(1);
if (startView && $('#view-' + startView)) show(startView);

if ('serviceWorker' in navigator && location.protocol !== 'file:') {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
