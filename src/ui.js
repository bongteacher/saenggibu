'use strict';
const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const KEY = 'saenggibu-review-2026', LV = ['위반', '주의', '확인'];
const DESC = { '위반': '기재요령에서 금지한 내용', '주의': '고치는 것을 권하는 표현', '확인': '문맥을 보고 판단할 내용' };
const I = (d, s = 22) => `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
const ICON = {
  dup: '<rect x="8" y="8" width="12" height="12" rx="3"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2M11 12.5h6M11 15.5h4"/>', tag: '<path d="M4 5h8l8 8-7 7-9-9z"/><circle cx="8.5" cy="9" r="1"/>', book: '<path d="M5 4h11a3 3 0 0 1 3 3v13H8a3 3 0 0 1-3-3z"/><path d="M9 9h6M9 13h6"/>', gear: '<path d="M4 7h9M17 7h3M4 17h3M11 17h9"/><circle cx="15" cy="7" r="2"/><circle cx="9" cy="17" r="2"/>',
  sum: '<path d="M4 5l1.5 1.5L8 4M4 12l1.5 1.5L8 11M4 19l1.5 1.5L8 18M12 5.5h8M12 12.5h8M12 19.5h8"/>', send: '<path d="M20 4L10 14M20 4l-6 17-4-7-7-4z"/>',
  doc: '<rect x="4" y="3" width="16" height="18" rx="4"/><path d="M8 9h8M8 13h8M8 17h4"/>', area: '<rect x="3" y="3" width="7.5" height="7.5" rx="2.2"/><rect x="13.5" y="3" width="7.5" height="7.5" rx="2.2"/><rect x="3" y="13.5" width="7.5" height="7.5" rx="2.2"/><rect x="13.5" y="13.5" width="7.5" height="7.5" rx="2.2"/>',
  word: '<path d="M4 6h16M4 12h16M4 18h9"/><circle cx="18" cy="18" r="2"/>', edit: '<path d="M4 20l1-4L16 5l3 3L8 19z"/><path d="M14 7l3 3"/>', cal: '<rect x="3.5" y="5" width="17" height="15.5" rx="4"/><path d="M8 3v4M16 3v4M3.5 10.5h17"/>', file: '<path d="M12 16V5M8 9l4-4 4 4"/><path d="M4 15v2a3 3 0 0 0 3 3h10a3 3 0 0 0 3-3v-2"/>',
  '위반': '<circle cx="12" cy="12" r="9"/><path d="M6 18L18 6"/>', '주의': '<path d="M12 4l9 16H3z"/><path d="M12 10v4M12 17v.1"/>', '확인': '<circle cx="11" cy="11" r="7"/><path d="M16 16l5 5"/>',
};
const VIEWS = { sum: ['sum', '종합해서 보기'], list: ['doc', '문안으로 보기'], area: ['area', '영역별로 모아 보기'], word: ['word', '표현별로 모아 보기'], dup: ['dup', '같은 문장 찾기'], words: ['edit', '단어 관리'], send: ['send', '보내기 설정'], names: ['tag', '활동 명칭'], rules: ['book', '검사 기준'], set: ['gear', '검사 설정'], files: ['file', '파일과 사용법'] };

/* ---- 저장되는 설정(단어와 날짜만) ---- */
const SHEET = '';
const okSheet = u => /^https:\/\/docs\.google\.com\/spreadsheets\/\S+$/.test(u), okHook = u => /^https:\/\/script\.google\.com\/(?:a\/)?macros\/\S+\/exec$/.test(u);
const DATA = ['sum', 'list', 'area', 'word', 'dup'];
const TOP = ['names', 'rules', 'set'];   // 위쪽 메뉴에 두는 화면
const CATS = [['기재 불가', '위반', '상호명, 기관명, 대학명, 학교명처럼 쓸 수 없는 말', 'p.18~19'], ['글자 수', '위반', '창체와 과세특 1500바이트, 행발 900바이트 초과. 공통과목 1과 2는 합산', 'p.208'],
  ['맞춤법', '주의', '자주 틀리는 표현과 띄어쓰기, 조사 겹침', '한글 맞춤법'], ['표기 통일', '주의', "'자기주도학습'과 '자기 주도 학습'처럼 띄어쓰기가 서로 다른 말", ''], ['띄어쓰기', '주의', '두 번 띄어 쓴 곳, 쉼표 뒤, 문단 첫머리와 괄호 안쪽의 빈칸', ''], ['문장부호', '주의', '마침표 빠짐, 겹친 부호, 짝이 안 맞는 따옴표와 괄호', ''], ['끝맺음', '주의', "'~함, ~임'처럼 명사형으로 끝나지 않은 문장", 'p.30'],
  ['유의어', '주의', '다른 말로 바꾸는 것을 권하는 말', '유의어 예시 자료'], ['영문', '주의', '한글로 풀어 쓸 영문', 'p.28'], ['외국 문자', '주의', '한자, 일본어 등', 'p.28'], ['특수문자', '주의', '문단 번호와 기호', 'p.30'], ['가운뎃점', '주의', '가운뎃점', 'p.30'], ['따옴표', '주의', '한글 프로그램에서 온 둥근 따옴표', ''], ['같은 글', '주의', '글 전체가 다른 학생과 같음', 'p.82, p.95'],
  ['같은 문장', '확인', '두 명 이상이 똑같이 쓴 문장이나 긴 구절', ''], ['짧은 글', '확인', '200바이트가 안 되는 글', ''], ['긴 문장', '확인', '150자를 넘는 문장', ''], ['빈칸', '확인', '내용이나 희망분야가 비어 있음', ''], ['날짜', '확인', '없는 날짜, 학년도 밖의 날짜', ''], ['재임기간', '확인', '임원 재임기간과 학기 날짜', 'p.83'], ['항목 이름', '확인', '3학년의 자율활동 이름', 'p.83'],
  ['학교 노출', '확인', '지역이나 학교를 짐작할 수 있는 말', 'p.19'], ['대회·수상', '확인', '대회 참가와 수상 사실', 'p.18~19, p.61'], ['시험·자격', '확인', '모의고사, 자격증', 'p.18~19, p.66'], ['논문·출판·특허', '확인', '논문, 출간, 특허', 'p.18~19, p.82'], ['해외 활동', '확인', '해외 봉사와 연수', 'p.18~19'], ['부모·친인척', '확인', '부모나 친인척의 직업', 'p.18~19'], ['기관·강사', '확인', '구체적인 기관과 강사 이름', 'p.18~19']];
const fresh = () => ({ sheet: SHEET, hook: '', mode: 'msg', off: [], names: [], dupMin: 30, words: Core.DEFAULT_WORDS.map(w => ({ ...w })), allow: [...Core.DEFAULT_ALLOW], set: { ...Core.DEFAULT_SET } });
let cfg = fresh();
const okCfg = c => c && Array.isArray(c.words) && c.words.every(w => w && typeof w.words === 'string' && LV.includes(w.lv)) && Array.isArray(c.allow) && c.allow.every(a => typeof a === 'string');
const clean = c => ({ sheet: okSheet(c.sheet) ? c.sheet : SHEET, hook: okHook(c.hook) ? c.hook : '', mode: c.mode === 'sheet' ? 'sheet' : 'msg', off: (Array.isArray(c.off) ? c.off : []).filter(x => CATS.some(k => k[0] === x)), names: (Array.isArray(c.names) ? c.names : []).filter(x => typeof x === 'string'), dupMin: Math.min(100, Math.max(15, +c.dupMin || 30)), words: c.words.map(w => ({ lv: w.lv, words: w.words, fix: String(w.fix || ''), why: String(w.why || ''), ref: String(w.ref || '') })), allow: [...new Set(c.allow)], set: { ...Core.DEFAULT_SET, ...Object.fromEntries(Object.entries(c.set || {}).filter(([k, v]) => k in Core.DEFAULT_SET && typeof v === 'string')) } });
try { const c = JSON.parse(localStorage.getItem(KEY)); if (okCfg(c)) cfg = clean(c); } catch { }
const save = () => { try { localStorage.setItem(KEY, JSON.stringify(cfg)); } catch { } };
// 주소 끝의 #sheet=시트ID 로 열면 그 시트를 기억함 (공개된 코드에 시트 주소를 적지 않으려고)
{ const m = location.hash.match(/^#sheet=([\w-]{20,})$/); if (m) { cfg.sheet = `https://docs.google.com/spreadsheets/d/${m[1]}/edit`; save(); try { history.replaceState(null, '', location.pathname + location.search); } catch { } } }

/* ---- 상태 ---- */
let books = [], recs = [], res = { findings: [], missing: [], groups: [], variants: [] }, byRec = new Map(), view = 'files', shown = 20, groups = [], areas = [];
const opened = new Set();
const done = new Map(), keep = new Set();           // 처리 표시: 창을 닫으면 사라짐
const flt = { cls: null, no: '', item: '', cat: '', lv: new Set(LV), state: 'todo', q: '', kind: 'fix' };
let toastT; const toast = m => { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('on'), 2800); };
let saver = null; if (window.claude?.use) claude.use('downloads').then(d => saver = d, () => { });
const download = async (data, name, type) => {
  if (window.claude?.use) { // 사이트에서 열었을 때
    if (!saver) return '이 화면에서는 파일로 저장할 수 없습니다. 보내기로 복사하거나 내려받은 프로그램을 써 주세요.';
    try { await saver.save({ filename: name, data: new Blob([data], { type }) }); return ''; } catch (e) { return e?.code === 'declined' ? '저장을 취소했습니다.' : '저장하지 못했습니다. 잠시 뒤 다시 눌러 주세요.'; }
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([data], { type })); a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000); return '';
};
const today = () => { const d = new Date(); return `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, 0)}${String(d.getDate()).padStart(2, 0)}`; };
const copy = async (t, msg) => { let ok = true; try { await navigator.clipboard.writeText(t); } catch { const a = document.createElement('textarea'); a.value = t; ($('dialog[open]') || document.body).append(a); a.select(); ok = document.execCommand('copy'); a.remove(); } const m = ok ? msg : '복사하지 못했습니다. 글을 직접 선택해 복사해 주세요.'; toast(m); return ok; };
const itemName = r => r.item + (r.term ? ` ${r.term}학기` : '');
const groupName = r => Core.clubOf(r) ? `동아리: ${Core.clubOf(r)}` : itemName(r);
const groupRank = r => r.type === '행특' ? 4 : r.type === '세특' ? 5 : /자율|자치/.test(r.item) ? 1 : /동아리/.test(r.item) ? 2 : 3;

/* ---- 뒤로 가기를 눌러도 남도록 이 탭에만 잠시 보관 ---- */
const TAB = KEY + '-tab'; let kept = true, guarded = false;
const keepTab = () => {
  try {
    if (!books.length) { sessionStorage.removeItem(TAB); kept = true; return; }
    sessionStorage.setItem(TAB, JSON.stringify({ view, cls: flt.cls, done: [...done], books: books.map(b => ({ ...b, recs: b.recs.map(({ bytes, sen, ...r }) => r) })) })); kept = true;
  } catch { kept = false; try { sessionStorage.removeItem(TAB); } catch { } }
};
const guard = () => { if (guarded || !books.length) return; try { history.pushState({ g: 1 }, ''); guarded = true; } catch { } };
addEventListener('popstate', () => { if (!books.length) return; guarded = false; guard(); toast('뒤로 가기를 막았습니다. 넣은 파일은 그대로 있습니다.'); });
addEventListener('beforeunload', e => { if (books.length && !kept) { e.preventDefault(); e.returnValue = ''; } });
const byNo = (a, b) => a - b, ko = (a, b) => a.localeCompare(b, 'ko', { numeric: true });

async function addFiles(files) {
  const bad = [], first = !books.length;
  for (const f of files) {
    try {
      const b = Core.parseBook(await Core.readBook(await f.arrayBuffer()), f.name);
      b.recs.forEach((r, i) => r.id = f.name + '#' + i);
      for (const k of [...done.keys()]) if (k.startsWith(f.name + '#')) done.delete(k);
      books = books.filter(x => x.name !== f.name);
      books.push({ name: f.name, ...b, cls: b.recs.find(r => r.cls)?.cls || '' });
    } catch (e) { bad.push(`${f.name}: ${e instanceof RangeError || e instanceof TypeError ? '파일을 읽지 못했습니다. 엑셀에서 .xlsx로 다시 저장해 주세요.' : e.message}`); }
  }
  $('#errors').innerHTML = bad.map(b => `<p class="note bad">${esc(b)}</p>`).join('');
  // 행발처럼 반이 적혀 있지 않은 파일은 함께 넣은 반이 하나일 때만 채움
  const cl = [...new Set(books.flatMap(b => b.auto ? [] : b.recs.map(r => r.cls)))].filter(Boolean);
  if (cl.length === 1) for (const b of books) if (!b.cls) { setCls(b, cl[0]); b.auto = true; }
  if (books.length && !bad.length && (first || view === 'files')) view = 'sum';
  run(); guard();
}
function setCls(b, v) { b.cls = v; for (const r of b.recs) { r.cls = v; const g = v.match(/^([1-3])학년/); if (g) r.grade = g[1]; } }
function run() {
  recs = books.flatMap(b => b.recs);
  res = recs.length ? Core.analyze(recs, cfg) : { findings: [], missing: [], groups: [], variants: [] };
  byRec = new Map(recs.map(r => [r, []])); const nth = new Map();
  for (const f of res.findings) {
    const k = [f.rec.id, f.cat, f.hit, f.hit ? '' : f.why].join('\u0001'), n = nth.get(k) || 0; nth.set(k, n + 1);
    f.key = k + '\u0001' + n; f.done = done.get(f.key) || ''; byRec.get(f.rec).push(f);
  }
  const cs = classes(); if (!cs.includes(flt.cls)) { flt.cls = cs[0] ?? null; flt.no = ''; }
  if (!recs.length) view = 'files';
  draw(); keepTab();
}
const classes = () => [...new Set(recs.map(r => r.cls))].sort(ko);

/* ---- 거르기 ---- */
const inScope = (r, skip) => r.cls === flt.cls && (skip === 'no' || !flt.no || r.no === flt.no) && (skip === 'item' || !flt.item || itemName(r) === flt.item || groupName(r) === flt.item) && (!flt.q || r.text.includes(flt.q));
const stateOk = f => flt.state === 'todo' ? !f.done || keep.has(f.key) : flt.state === 'done' ? !!f.done || keep.has(f.key) : true;
const fOk = (f, skip) => (skip === 'lv' || flt.lv.has(f.lv)) && (skip === 'cat' || !flt.cat || f.cat === flt.cat) && inScope(f.rec, skip);
const pend = skip => res.findings.filter(f => !f.done && fOk(f, skip));
const tally = (l, k) => { const m = new Map(); for (const x of l) { const v = k(x); m.set(v, (m.get(v) || 0) + 1); } return m; };
const refilter = () => { shown = 20; keep.clear(); draw(); };

/* ---- 그리기 ---- */
function draw() {
  const has = recs.length > 0, data = DATA.includes(view);
  document.body.classList.toggle('empty', !has);
  $('#nav').innerHTML = Object.entries(VIEWS).filter(([k]) => !TOP.includes(k)).map(([k, [i, l]]) => `<button data-view="${k}" ${k === view ? 'aria-current="page"' : ''} ${!has && k !== 'files' ? 'disabled' : ''}>${I(ICON[i])}<span>${l}</span></button>`).join('');
  $('#side2').hidden = !(has && data); $('#overview').hidden = !(has && data); $('#bar').hidden = !(has && data);
  $('#search').hidden = !has; $$('#tools button').forEach(b => { b.disabled = !has && !['rules', 'set', 'names'].includes(b.dataset.view); b.dataset.view === view ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current'); }); $('#print').hidden = !!window.claude?.use;
  $('#alerts').innerHTML = books.flatMap(b => b.warn.map(w => `<p class="note"><b>개인정보 확인</b> ${esc(b.name)}: ${esc(w)}</p>`)).join('')
    + (has && data && books.some(b => !b.cls) ? `<p class="note"><b>반 확인</b> ${esc(books.filter(b => !b.cls).map(b => b.name).join(', '))}에 반이 적혀 있지 않습니다. <button class="text" data-view="files">반 적기</button></p>` : '');
  for (const k of Object.keys(VIEWS)) $('#v-' + k).hidden = k !== view;
  if (has && data) chrome();
  $('#kinds').hidden = view !== 'sum'; $('#sendAll').disabled = !recs.length;
  ({ sum: drawSum, send: drawSend, list: drawList, area: drawArea, word: drawWord, words: drawWords, dup: drawDup, names: drawNames, rules: drawRules, set: drawSet, files: drawFiles })[view]();
}
function chrome() {
  // 번호판
  const mine = recs.filter(r => r.cls === flt.cls), nums = [...new Set(mine.map(r => r.no))].sort(byNo), cs = classes();
  const pn = tally(pend('no'), f => f.rec.no);
  $('#clsBox').innerHTML = cs.length > 1 ? `<select id="fCls" aria-label="반">${cs.map(c => `<option value="${esc(c)}" ${c === flt.cls ? 'selected' : ''}>${esc(c || '반 미입력')}</option>`).join('')}</select>` : `<h2>${esc(flt.cls || '반 미입력')} 번호</h2>`;
  $('#nums').innerHTML = nums.map(n => `<button data-no="${n}" class="${pn.get(n) ? 'has' : ''}" aria-pressed="${flt.no === n}" title="${n}번, 남은 지적 ${pn.get(n) || 0}개">${n}</button>`).join('');
  const list = (id, m, cur, key, order) => { const e = [...m].sort(order); if (cur && !m.has(cur)) e.unshift([cur, pend().length]); $(id).innerHTML = e.map(([k, n]) => `<button data-${key}="${esc(k)}" aria-pressed="${cur === k}"><span>${esc(k)}</span><b>${n}</b></button>`).join('') || '<p class="dim">남은 지적이 없습니다.</p>'; };
  const ord = new Map(mine.map((r, i) => [itemName(r), i]));
  list('#items', tally(pend('item'), f => itemName(f.rec)), flt.item, 'item', (a, b) => (ord.get(a[0]) ?? 1e9) - (ord.get(b[0]) ?? 1e9));
  list('#cats', tally(pend('cat'), f => f.cat), flt.cat, 'cat', (a, b) => b[1] - a[1]);
  // 요약
  const all = res.findings.filter(f => f.rec.cls === flt.cls), d = all.filter(f => f.done), pct = all.length ? Math.round(d.length / all.length * 100) : 100;
  const cnt = nums.map(n => [n, pn.get(n) || 0]), max = Math.max(4, ...cnt.map(c => c[1])), top = Math.ceil(max / 4) * 4;
  $('#overview').innerHTML = `<section class="card report"><div class="lead"><h2>남은 지적</h2><strong>${(all.length - d.length).toLocaleString()}</strong><p class="dim">${esc(flt.cls || '반 미입력')}, 학생 ${nums.length}명<br>글 ${mine.filter(r => r.text).length}개를 검사했습니다</p></div>
   <div class="chart"><p>번호별 남은 지적</p><div class="plot"><div class="axis"><span>${top}</span><span>${top / 2}</span><span>0</span></div><div class="cols">${cnt.map(([n, c]) => `<button data-no="${n}" aria-label="${n}번 ${c}개" class="${flt.no && flt.no !== n ? 'fade' : ''}"><span class="tip">${n}번 ${c}개</span><i style="height:${c / top * 100}%"></i><em>${n}</em></button>`).join('')}</div></div></div></section>
   <section class="card ring"><svg viewBox="0 0 120 120" role="img" aria-label="처리율 ${pct}%"><circle cx="60" cy="60" r="50"/><circle class="v" cx="60" cy="60" r="50" pathLength="100" stroke-dasharray="${pct} 100" transform="rotate(-90 60 60)" ${pct ? '' : 'visibility="hidden"'}/><text x="60" y="68">${pct}%</text></svg><p>${all.length.toLocaleString()}개 중 <b>${d.length.toLocaleString()}개</b> 처리</p><p class="dim key"><span class="k1">고침 ${d.filter(f => f.done === '고침').length}</span><span class="k2">문제없음 ${d.filter(f => f.done === '문제없음').length}</span></p></section>`;
  const pl = tally(pend('lv'), f => f.lv), sum = [...pl.values()].reduce((a, b) => a + b, 0) || 1;
  $('#tiles').innerHTML = LV.map(k => `<button data-lv="${k}" class="${k}" aria-pressed="${flt.lv.has(k)}"><span class="ic">${I(ICON[k], 16)}</span><span class="nm">${k}</span><strong>${(pl.get(k) || 0).toLocaleString()}</strong><small>${DESC[k]}</small><i><u style="width:${(pl.get(k) || 0) / sum * 100}%"></u></i></button>`).join('');
  $('#fState').value = flt.state; if ($('#q').value !== flt.q) $('#q').value = flt.q;
  const act = [flt.no && flt.no + '번', flt.item, flt.cat, flt.q && `'${flt.q}'`].filter(Boolean);
  $('#active').innerHTML = act.length || flt.lv.size < 3 ? `${act.length ? `<span>${esc(act.join(', '))}</span>` : ''}<button data-act="clear">조건 지우기</button>` : '';
}
/* 한 글 안의 같은 지적은 묶어서 보여 줌 */
function bundle(fs) {
  const m = new Map();
  for (const f of fs) { const k = [f.lv, f.cat, f.done, ['띄어쓰기', '문장부호'].includes(f.cat) ? f.why : f.hit + f.why].join('\u0001'); m.has(k) ? m.get(k).push(f) : m.set(k, [f]); }
  return [...m.values()];
}
function mark(r, fs) {
  const t = r.text, sp = fs.filter(f => f.s != null && !f.done).flatMap(f => (f.more || [[f.s, f.e]]).map(([s, e]) => ({ s, e, f })));
  const cuts = [...new Set([0, t.length, ...sp.flatMap(x => [x.s, x.e])])].sort(byNo); let o = '';
  for (let i = 0; i < cuts.length - 1; i++) {
    const a = cuts[i], b = cuts[i + 1], c = sp.filter(x => x.s <= a && x.e >= b), s = esc(t.slice(a, b)), top = LV.find(l => c.some(x => x.f.lv === l));
    o += top ? `<mark class="${top}" data-f="${c.map(x => res.findings.indexOf(x.f)).join(' ')}">${s}</mark>` : s;
  }
  return o;
}
const canAllow = f => f.hit.trim() && f.hit.length <= 30 && !['끝맺음', '긴 문장', '같은 글', '같은 문장', '글자 수', '짧은 글', '빈칸', '재임기간', '날짜', '띄어쓰기', '문장부호', '항목 이름'].includes(f.cat);
const showHit = l => { const h = [...new Set(l.map(f => f.hit.trim() ? f.hit.trim() : ''))].filter(x => x && x.length < 50); return h.slice(0, 4).join(', ') + (h.length > 4 ? ' 등' : ''); };
function card(r) {
  const fs = byRec.get(r).filter(f => fOk(f) && stateOk(f)), lim = Core.LIMIT[r.type], ri = recs.indexOf(r), left = byRec.get(r).some(f => !f.done);
  return `<article class="card doc" data-r="${ri}"><header><span class="no">${r.no}번</span><h3>${esc(groupName(r))}</h3><span class="by ${r.bytes > lim ? 'over' : ''}">${r.bytes.toLocaleString()} / ${lim.toLocaleString()}바이트</span><button data-copy="${ri}">본문 복사</button>${left ? `<button class="pri" data-msg="${ri}">보내기</button>` : ''}</header>
  <div class="cols2 ${fs.length ? '' : 'one'}"><p class="body">${mark(r, fs) || '<span class="dim">입력된 내용이 없습니다.</span>'}</p>${fs.length ? `<ul>${bundle(fs).map(l => {
    const f = l[0], ids = l.map(x => res.findings.indexOf(x)).join(' '), hit = showHit(l);
    return `<li class="${f.done ? 'did' : ''}" data-f="${ids}"><p class="hd"><b class="lv ${f.lv}">${f.lv}</b><span>${esc(f.cat)}${l.length > 1 ? ` ${l.length}곳` : ''}</span></p>${hit ? `<p class="hit">${esc(hit)}</p>` : ''}${f.fix ? `<p class="fix">${esc(f.fix)}</p>` : ''}<p class="why">${esc(f.why)}</p>${f.ref ? `<p class="ref">${esc(f.ref)}</p>` : ''}<div class="acts">${['고침', '문제없음'].map(s => `<button data-done="${s}" data-ids="${ids}" aria-pressed="${f.done === s}">${s}</button>`).join('')}${canAllow(f) && !f.done ? `<button data-allow="${esc(f.hit.trim())}">이 말 모두 허용</button>` : ''}</div></li>`;
  }).join('')}</ul>` : ''}</div></article>`;
}
function drawList() {
  const l = recs.filter(r => inScope(r) && (flt.state === 'every' || byRec.get(r).some(f => fOk(f) && stateOk(f)))).map((r, i) => [r, i]).sort((a, b) => a[0].no - b[0].no || a[1] - b[1]).map(x => x[0]);
  $('#count').textContent = `문안 ${l.length.toLocaleString()}건`;
  const nodata = `<div class="card none"><h3>${flt.state === 'todo' ? '남은 지적이 없습니다' : '조건에 맞는 문안이 없습니다'}</h3><p class="dim">표시가 없어도 직접 읽는 최종 점검은 꼭 해 주세요.</p></div>`;
  $('#v-list').innerHTML = missNotes() + (l.slice(0, shown).map(card).join('') || nodata) + (l.length > shown ? `<button class="more" data-act="more">다음 ${Math.min(20, l.length - shown)}건 더 보기 (남은 문안 ${l.length - shown}건)</button>` : '');
}
const missNotes = () => flt.no || flt.cat || flt.q || flt.state !== 'todo' ? '' : res.missing.filter(m => m.cls === flt.cls && (!flt.item || itemName(m) === flt.item)).map(m => `<p class="note calm"><b>${esc(itemName(m))}</b> ${m.total}명 중 ${m.have}명만 입력되어 있습니다. 선택과목이거나 공통과목 1과 2를 합쳐 쓴 경우라면 괜찮습니다.<br><span class="dim">없는 번호: ${m.no.join(', ')}</span></p>`).join('');
/* ---- 보내기: 메신저 글과 시트 줄 ---- */
const NEAR = ['띄어쓰기', '문장부호', '긴 문장', '같은 문장'];
const where = l => {
  const f = l[0], x = f.rec.text; if (f.s == null || !NEAR.includes(f.cat)) return showHit(l);
  return l.slice(0, 5).map(g => `'${x.slice(Math.max(0, g.s - (g.e - g.s > 15 ? 0 : 8)), Math.min(g.e, g.s + 15) + 8).replace(/\s+/g, ' ').trim()}'`).join(', ') + (l.length > 5 ? ` 등 ${l.length}곳` : '');
};
const whyOf = f => f.why.replace(/ ?[^.]*허용하세요\./, '');
const grouped = fs => { // 영역(동아리, 과목) → 번호 → 지적
  const m = new Map();
  for (const f of fs) { const k = groupName(f.rec); if (!m.has(k)) m.set(k, new Map()); const g = m.get(k); g.has(f.rec) ? g.get(f.rec).push(f) : g.set(f.rec, [f]); }
  const ord = new Map(recs.map((r, i) => [r, i]));
  return [...m].map(([k, g]) => [k, [...g].sort((a, b) => a[0].no - b[0].no || ord.get(a[0]) - ord.get(b[0]))]).sort((a, b) => { const x = a[1][0][0], y = b[1][0][0], p = groupRank(x) - groupRank(y); return p || (groupRank(x) === 2 ? ko(a[0], b[0]) : Math.min(...a[1].map(z => ord.get(z[0]))) - Math.min(...b[1].map(z => ord.get(z[0])))); });
};
/* 여러 학생이 같은 지적이면 번호를 묶어 한 번만 씀 */
const byNos = (rs, line) => {
  const m = new Map(), n = new Map();
  for (const [r, x] of rs) for (const l of bundle(x)) { const t = line(l); if (!m.has(t)) m.set(t, []); if (!m.get(t).includes(r.no)) m.get(t).push(r.no); }
  for (const [t, nos] of m) { const k = nos.join(', '); n.has(k) ? n.get(k).push(t) : n.set(k, [t]); }
  return [...n].map(([k, t]) => `${k}번\n${t.join('\n')}`).join('\n\n');
};
const toMessage = fs => {
  const g = grouped(fs), one = g.length === 1, line = l => { const f = l[0], at = where(l); return `- ${at ? at + (f.fix ? ` > ${f.fix}` : '') + '\n  ' : ''}${whyOf(f)}`; };
  return `[생기부 확인 요청] ${flt.cls || ''}${one ? ' ' + g[0][0] : ''}`.replace(/ +/g, ' ').trim() + '\n' + g.map(([k, rs]) => (one ? '' : `\n< ${k} >\n`) + byNos(rs, line)).join('\n');
};
const toRows = fs => grouped(fs).flatMap(([k, rs]) => rs.flatMap(([r, x]) => bundle(x).map(l => {
  const f = l[0], c = r.cls.match(/^([1-3])학년\s*(.+?)반$/), d = today();
  return [Core.clubOf(r) ? k : r.item, r.term, r.grade || c?.[1] || '', c ? c[2] : r.cls, r.no, f.lv, f.cat, where(l) || '글 전체', f.fix, whyOf(f), `${d.slice(0, 4)}.${d.slice(4, 6)}.${d.slice(6)}.`, ''].map(v => { v = String(v ?? '').replace(/\s+/g, ' ').trim(); return /^[=+\-@]/.test(v) || /^'/.test(v) ? "'" + v : v; });
})));
const toTsv = rows => rows.map(r => r.map(c => c.includes('"') ? `"${c.replace(/"/g, '""')}"` : c).join('\t')).join('\n');
let out = [];
function openSend(fs) {
  out = fs.filter(f => !f.done); if (!out.length) return toast('보낼 지적이 없습니다.');
  const g = grouped(out), n = new Set(out.map(f => f.rec)).size;
  $('#sendT').textContent = g.length === 1 ? g[0][0] : `영역 ${g.length}개`;
  $('#sendN').textContent = `${flt.cls || ''} 문안 ${n}건, 지적 ${out.length}개`;
  $('#msgText').value = toMessage(out); setMode(cfg.mode); $('#sendMsg').textContent = ''; const d = $('#send'); if (!d.open) d.showModal();
}
function setMode(m) {
  cfg.mode = m; save(); $$('#send [data-mode]').forEach(b => b.setAttribute('aria-pressed', b.dataset.mode === m));
  $('#byMsg').hidden = m !== 'msg'; $('#bySheet').hidden = m !== 'sheet'; $('#sendMsg').textContent = '';
  for (const a of [$('#sheetGo'), $('#sheetUrl')]) cfg.sheet ? a.href = cfg.sheet : a.removeAttribute('href');
  $('#sheetUrl').textContent = cfg.sheet; $('#sheetAuto').hidden = !cfg.hook; $('#sheetHow').hidden = !!cfg.hook || !cfg.sheet; $('#sheetNone').hidden = !!(cfg.sheet || cfg.hook);
}
async function pushSheet(btn) {
  const rows = toRows(out), say = t => $('#sendMsg').textContent = t; btn.disabled = true; say('시트에 넣는 중입니다.');
  try {
    const r = await fetch(cfg.hook, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ rows }) }), j = await r.json();
    if (!j.ok) throw Error(j.error || ''); say(`시트에 ${j.added}줄을 넣고 과목순으로 정렬했습니다.${j.skipped ? ` 이미 있던 ${j.skipped}줄은 넘어갔습니다.` : ''}`);
  } catch { $('#sheetHow').hidden = !cfg.sheet; say(cfg.sheet ? '자동으로 넣지 못했습니다. 아래의 [복사하고 시트 열기]로 붙여 넣어 주세요.' : '자동으로 넣지 못했습니다. [보내기 설정]에서 주소를 확인해 주세요.'); }
  btn.disabled = false;
}

/* ---- 종합: 영역, 동아리, 과목별로 몇 번 어느 부분 ---- */
const KIND = { fix: '고칠 것 모두', spell: '맞춤법', punct: '문장부호', need: '수정 필요', all: '확인할 것까지' };
const kindOf = f => f.lv === '확인' ? 'check' : ['맞춤법', '띄어쓰기', '표기 통일'].includes(f.cat) ? 'spell' : ['문장부호', '따옴표', '가운뎃점'].includes(f.cat) ? 'punct' : 'need';
const KNAME = { spell: '맞춤법', punct: '문장부호', need: '수정 필요', check: '확인' };
const kindOk = f => { const k = kindOf(f); return flt.kind === 'all' || flt.lv.size === 1 && flt.lv.has('확인') || (flt.kind === 'fix' ? k !== 'check' : k === flt.kind); };
const visible = () => res.findings.filter(f => fOk(f) && stateOk(f) && (view !== 'sum' || kindOk(f)));
const spot = l => {
  const f = l[0], x = f.rec.text; if (f.s == null) return '<span class="dim">글 전체</span>';
  return l.slice(0, 3).map(g => { const e = Math.min(g.e, g.s + 40); return `<span class="spot">${g.s > 12 ? '…' : ''}${esc(x.slice(Math.max(0, g.s - 12), g.s))}<mark class="${f.lv}">${esc(x.slice(g.s, e))}</mark>${esc(x.slice(e, e + 12))}${e + 12 < x.length ? '…' : ''}</span>`; }).join('') + (l.length > 3 ? `<span class="dim">외 ${l.length - 3}곳</span>` : '');
};
function drawSum() {
  const base = res.findings.filter(f => fOk(f) && stateOk(f)), n = tally(base, kindOf), num = { fix: base.length - (n.get('check') || 0), all: base.length };
  $('#kinds').innerHTML = Object.entries(KIND).map(([k, t]) => `<button data-kind="${k}" aria-pressed="${flt.kind === k}">${t} <b>${num[k] ?? n.get(k) ?? 0}</b></button>`).join('');
  areas = grouped(visible()); $('#count').textContent = `영역 ${areas.length}개`;
  $('#v-sum').innerHTML = areas.map(([k, rs], i) => `<section class="card sum"><header><h3>${esc(k)}</h3><span class="dim">${rs.length}명, ${rs.reduce((a, x) => a + bundle(x[1]).length, 0)}건</span><button data-open="${i}">원문 보기</button><button class="pri" data-areamsg="${i}">보내기</button></header><div class="scroll"><table><thead><tr><th>번호</th><th>구분</th><th>고칠 부분</th><th>이렇게</th><th>이유</th></tr></thead><tbody>${rs.map(([r, fs]) => bundle(fs).map((l, y) => `<tr class="${l[0].done ? 'did' : ''}${y ? ' sub' : ''}"><td>${y ? '' : `<button class="no" data-open="${i}" data-jump="${recs.indexOf(r)}" title="${r.no}번 원문 보기">${r.no}번</button>`}</td><td class="nw"><b class="lv ${l[0].lv}">${KNAME[kindOf(l[0])]}</b></td><td>${spot(l)}</td><td class="fixc">${esc(l[0].fix)}</td><td class="dim">${esc(whyOf(l[0]))}</td></tr>`).join('')).join('')}</tbody></table></div></section>`).join('') || '<div class="card none"><h3>고칠 것이 없습니다</h3><p class="dim">\'확인할 것까지\'를 누르면 문맥을 보고 판단할 내용도 나옵니다.</p></div>';
}
function drawArea() {
  areas = grouped(visible()); $('#count').textContent = `영역 ${areas.length}개`;
  $('#v-area').innerHTML = `<p class="note calm"><b>수정을 요청할 때는 이 화면이 가장 편합니다.</b> 과목이나 동아리의 [보내기]를 누르면 그 선생님께 드릴 내용이 한 번에 모입니다. 번호를 누르면 그 학생의 원문이 열립니다.</p>` + (areas.map(([k, rs], i) => {
    const l = rs.flatMap(x => x[1]), n = tally(l, f => f.lv), on = opened.has(k) || areas.length === 1;
    return `<section class="card area"><header><h3>${esc(k)}</h3><strong>${l.length}</strong><p class="lvs">${LV.filter(x => n.get(x)).map(x => `<b class="lv ${x}">${x} ${n.get(x)}</b>`).join('')}</p><button data-toggle="${i}" aria-expanded="${on}">${on ? '원문 접기' : '원문 펼치기'}</button><button class="pri" data-areamsg="${i}">보내기</button></header><p class="chips">${rs.map(([r, x]) => `<button data-open="${i}" data-jump="${recs.indexOf(r)}" title="지적 ${x.length}개">${r.no}</button>`).join('')}</p>${on ? `<div class="docs">${rs.map(x => card(x[0])).join('')}</div>` : ''}</section>`;
  }).join('') || '<div class="card none"><h3>조건에 맞는 영역이 없습니다</h3></div>');
}
const LONG = [[/^\d+바이트.*/, '글자 수를 확인하세요.'], [/^글 전체가.*/, '글 전체가 다른 학생과 같습니다.'], [/^.* 글과 문장.*/, '다른 글과 같은 문장이 있습니다.'], [/^한 문장이 \d+자.*/, '한 문장이 150자를 넘습니다.']];
function drawWord() {
  const g = new Map();
  for (const f of res.findings) if (fOk(f) && stateOk(f)) { const h = canAllow(f) ? f.hit.trim() : '', k = [f.lv, f.cat, h, f.fix].join('\u0001'); g.has(k) ? g.get(k).l.push(f) : g.set(k, { f, h, l: [f] }); }
  groups = [...g.values()].sort((a, b) => LV.indexOf(a.f.lv) - LV.indexOf(b.f.lv) || b.l.length - a.l.length);
  $('#count').textContent = `표현 ${groups.length}개`;
  $('#v-word').innerHTML = groups.length ? `<div class="card scroll"><table><thead><tr><th>단계</th><th>분류</th><th>표현</th><th>고칠 방향</th><th class="num">횟수</th><th>번호</th><th></th></tr></thead><tbody>${groups.map((x, i) => {
    const who = [...new Set(x.l.map(f => f.rec.no))].sort(byNo);
    return `<tr><td><b class="lv ${x.f.lv}">${x.f.lv}</b></td><td class="nw">${esc(x.f.cat)}</td><td>${x.h ? `<b>${esc(x.h)}</b>` : `<span class="dim">${esc(LONG.reduce((s, [a, b]) => s.replace(a, b), x.f.why))}</span>`}</td><td class="fixc">${esc(x.f.fix)}</td><td class="num"><b>${x.l.length}</b></td><td class="dim">${who.slice(0, 10).join(', ')}${who.length > 10 ? ` 외 ${who.length - 10}명` : ''}</td><td class="nw"><button data-wordmsg="${i}">보내기</button> ${x.h ? `<button data-allow="${esc(x.h)}">허용</button>` : ''}</td></tr>`;
  }).join('')}</tbody></table></div>` : '<div class="card none"><h3>조건에 맞는 표현이 없습니다</h3></div>';
}
function drawWords() {
  $('#v-words').innerHTML = `<section class="card pad"><header class="vh"><h2>단어 관리</h2><button class="pri" data-act="add">단어 추가</button><button data-act="exp">내보내기</button><button data-act="imp">가져오기</button><button data-act="reset">처음 목록으로</button></header>
  <p class="dim">바꾸면 바로 다시 검사하고 이 컴퓨터에 저장합니다. 학생 글은 여기에 들어가지 않습니다. 같은 뜻의 단어는 쉼표로 이어 쓰세요. 축제명이나 학교 별칭도 여기에 추가하면 됩니다.</p>
  <label class="allow"><b>허용어</b> <span class="dim">검사에서 넘어갈 말. 빈칸이나 쉼표로 구분</span><textarea id="allow" rows="4">${esc(cfg.allow.join(cfg.allow.some(a => /\s/.test(a)) ? ', ' : ' '))}</textarea></label>
  <div class="scroll"><table class="edit"><thead><tr><th>찾을 말</th><th>단계</th><th>대체 표현</th><th>이유</th><th></th></tr></thead><tbody>${cfg.words.map((w, i) => `<tr><td><input data-w="${i}" data-k="words" value="${esc(w.words)}" aria-label="찾을 말"></td><td><select data-w="${i}" data-k="lv" aria-label="단계">${LV.map(l => `<option ${l === w.lv ? 'selected' : ''}>${l}</option>`).join('')}</select></td><td><input data-w="${i}" data-k="fix" value="${esc(w.fix)}" aria-label="대체 표현"></td><td><input data-w="${i}" data-k="why" value="${esc(w.why)}" aria-label="이유"></td><td><button class="text" data-del="${i}">삭제</button></td></tr>`).join('')}</tbody></table></div></section>`;
}
function drawSend() {
  $('#v-send').innerHTML = `<section class="card pad"><h2>수정 요청을 보내는 두 가지 방법</h2><p class="dim">어느 화면에서든 [보내기]를 누르면 둘 중 하나를 고를 수 있습니다.</p>
  <div class="two"><div><h3>메신저로 보내기</h3><p>고칠 내용이 글로 정리됩니다. 복사해서 담당 선생님께 붙여 넣으세요.</p></div><div><h3>시트에 모으기</h3><p>여러 반의 요청을 구글 시트 한 곳에 모읍니다. 과목, 반, 번호 순서로 자동 정렬되므로 담당 선생님은 한 번만 보면 됩니다.</p></div></div></section>
  <section class="card pad"><h2>구글 시트 주소</h2><p class="dim">모든 반이 같은 주소를 써야 한곳에 모입니다. 다른 시트를 쓰려면 주소를 바꾸세요. 이 컴퓨터에만 저장됩니다.</p>
  <label class="url"><span>시트 주소</span><input id="sheetIn" value="${esc(cfg.sheet)}" placeholder="https://docs.google.com/spreadsheets/d/..." spellcheck="false"></label><p class="acts2">${cfg.sheet ? `<a class="btn" href="${esc(cfg.sheet)}" target="_blank" rel="noopener noreferrer">시트 열기</a>` : ''}<button data-act="cpurl" ${cfg.sheet ? '' : 'disabled'}>주소 복사</button><button data-act="rsurl" ${cfg.sheet === SHEET ? 'disabled' : ''}>처음 주소로</button></p>
  <p class="note">시트를 '링크가 있는 모든 사용자'로 열어 두면 주소를 아는 사람은 누구나 봅니다. 이름은 보내지 않지만 반, 번호와 글 일부가 들어가니 주소는 선생님끼리만 나누고, 수정이 끝나면 시트를 지워 주세요.</p>
  <label class="url"><span>자동 입력 주소 <small class="dim">선택. 앱스 스크립트 웹 앱 주소(/exec로 끝남)</small></span><input id="hookIn" value="${esc(cfg.hook)}" placeholder="https://script.google.com/macros/s/.../exec" spellcheck="false"></label><p class="dim">비워 두면 복사한 뒤 시트에 붙여 넣습니다. 주소를 넣으면 버튼 한 번으로 들어갑니다.${window.claude?.use ? ' 자동 입력은 내려받은 프로그램 파일에서만 됩니다.' : ''}</p></section>`;
}
const SETL = { t1s: '1학기 시작일', t1e: '1학기 종료일', t2s: '2학기 시작일', ye: '학년말(1, 2학년)', grad: '졸업일(3학년)' };
function drawSet() {
  $('#v-set').innerHTML = `<section class="card pad"><header class="vh"><h2>검사할 내용</h2><button data-act="allon" ${cfg.off.length ? '' : 'disabled'}>모두 켜기</button></header><p class="dim">필요 없는 검사는 끄세요. 바로 다시 검사하고 이 컴퓨터에 저장합니다.</p>
  <div class="checks">${CATS.map(([k, lv, d]) => `<label><input type="checkbox" data-off="${esc(k)}" ${cfg.off.includes(k) ? '' : 'checked'}><span><b>${esc(k)}</b><small>${esc(d)}</small></span></label>`).join('')}</div></section>
  <section class="card pad"><h2>같은 문장 기준</h2><p class="dim">문장 전체가 같으면 길이가 짧아도 찾습니다. 일부만 같을 때는 아래 글자 수 이상 이어서 같아야 찾습니다. 띄어쓰기와 문장부호는 빼고 셉니다.</p><div class="dates"><label>이어서 같은 글자 수<input id="dupMin" type="number" min="15" max="100" value="${cfg.dupMin}"></label></div></section>
  <section class="card pad"><h2>임원 재임기간 기준</h2><p class="dim">재임기간이 이 날짜와 다르면 '확인'으로 표시합니다. 연수 자료에 3학년 졸업일이 2027.01.05.와 2027.01.06.로 다르게 적혀 있어 비워 두었습니다.</p><div class="dates">${Object.entries(SETL).map(([k, l]) => `<label>${l}<input data-set="${k}" value="${esc(cfg.set[k])}" placeholder="2027.01.05"></label>`).join('')}</div></section>`;
}
function drawRules() {
  $('#v-rules').innerHTML = `<section class="card pad"><h2>검사 기준</h2><p class="dim">쪽수는 2026 학교생활기록부 기재요령(고등학교)입니다. 끄고 켜기는 [검사 설정], 금지어 목록은 [단어 관리]에서 합니다.</p><div class="scroll"><table><thead><tr><th>단계</th><th>검사</th><th>찾는 내용</th><th>근거</th></tr></thead><tbody>${CATS.map(([k, lv, d, p]) => `<tr><td><b class="lv ${lv}">${lv}</b></td><td class="nw"><b>${esc(k)}</b>${cfg.off.includes(k) ? ' <span class="dim">꺼짐</span>' : ''}</td><td>${esc(d)}</td><td class="dim nw">${esc(p)}</td></tr>`).join('')}</tbody></table></div></section>
  <section class="card pad"><h2>찾지 못하는 것</h2><p>과장이나 허위 여부, 활동의 단순 나열, 글 속 학생 이름은 찾지 못합니다. 맞춤법은 자주 틀리는 표현을 목록으로 찾는 방식이라 모든 오류를 잡지는 못합니다. 문안의 [본문 복사]로 한글 프로그램 맞춤법 검사를 하거나 [AI 정밀 검토용 복사]를 함께 써 주세요.</p></section>`;
}
function drawNames() {
  const v = res.variants;
  $('#v-names').innerHTML = `<section class="card pad"><h2>활동 명칭 등록</h2><p class="dim">행사나 프로그램 이름을 정확한 표기로 한 줄에 하나씩 적으세요. 띄어쓰기나 가운뎃점이 다르게 쓰인 곳을 찾아 줍니다. 이 컴퓨터에 저장합니다.</p><textarea id="names" rows="6" placeholder="자기 주도 학습&#10;진로 탐색 캠프" aria-label="활동 명칭">${esc(cfg.names.join('\n'))}</textarea></section>
  <section class="card pad"><h2>글에서 표기가 서로 다른 말</h2><p class="dim">넣은 파일에서 붙여 쓰기도 하고 띄어 쓰기도 한 말입니다. 따로 정하지 않으면 더 많이 쓴 쪽에 맞추라고 알려 줍니다. 다른 쪽이 맞으면 눌러서 바꾸세요.</p>${v.length ? `<div class="scroll"><table><thead><tr><th>쓰인 표기 (눌러서 고르기)</th><th>맞출 표기</th></tr></thead><tbody>${v.map(x => `<tr><td class="forms">${x.forms.map(([f, n]) => `<button data-pick="${esc(f)}" aria-pressed="${f === x.pick}">${esc(f)} <b>${n}</b></button>`).join('')}</td><td class="nw"><b class="fixc">${esc(x.pick)}</b> <span class="dim">${x.reg ? '등록함' : '많이 쓴 쪽'}</span></td></tr>`).join('')}</tbody></table></div>` : `<p>${recs.length ? '표기가 서로 다른 말이 없습니다.' : '파일을 넣으면 여기에 나옵니다.'}</p>`}</section>`;
}
/* ---- 같은 문장: 누구와 누구의 어느 문장이 같은지 나란히 ---- */
function drawDup() {
  const live = g => g.list.some(f => inScope(f.rec) && (g.common || flt.lv.has('확인') && stateOk(f)));
  const l = res.groups.map((g, i) => [g, i]).filter(([g]) => live(g)), who = f => (f.rec.cls === flt.cls ? '' : f.rec.cls + ' ') + f.rec.no + '번';
  $('#count').textContent = `같은 문장 ${l.filter(x => !x[0].common).length}묶음`;
  const text = f => { const [a, b] = f.sen; let o = '', p = a; for (const [s, e] of f.more || [[f.s, f.e]]) { o += esc(f.rec.text.slice(p, s)) + `<mark class="확인">${esc(f.rec.text.slice(s, e))}</mark>`; p = e; } return o + esc(f.rec.text.slice(p, b)); };
  const btn = f => `<button class="no" data-orig="${recs.indexOf(f.rec)}" title="원문 보기">${esc(who(f))}</button>`;
  const box = ([g, i]) => {
    const same = new Set(g.list.map(f => f.rec.text.slice(...f.sen).replace(/[\s.,'"]/g, ''))).size === 1, items = [...new Set(g.list.map(f => groupName(f.rec)))], n = new Set(g.list.map(f => f.rec)).size;
    return `<section class="card sum"><header><h3>${esc(items.slice(0, 3).join(', '))}</h3><span class="dim">${g.one ? '한 학생의 글 ' + n + '개' : n + '명'}, ${same ? '문장이 같음' : '일부가 같음'}</span>${g.common ? '' : `<button class="pri" data-dupmsg="${i}">보내기</button>`}</header>${same ? `<p class="same">${text(g.list[0])}</p><p class="whos">${g.list.map(btn).join('')}</p>` : `<ul class="pairs">${g.list.map(f => `<li>${btn(f)}<p>${text(f)}</p></li>`).join('')}</ul>`}</section>`;
  };
  const a = l.filter(x => !x[0].common), c = l.filter(x => x[0].common);
  $('#v-dup').innerHTML = `<p class="note calm">같은 부분에 색을 칠했습니다. 번호를 누르면 그 학생의 원문이 열립니다.</p>` + (a.map(box).join('') || '<div class="card none"><h3>같은 문장이 없습니다</h3></div>') + (c.length ? `<h2 class="sep">공통 활동 설명으로 보이는 문장</h2><p class="dim sepd">반의 절반 이상이 함께 쓴 문장입니다. 지적 수에는 넣지 않았습니다.</p>${c.map(box).join('')}` : '');
}
/* ---- AI 정밀 검토용 복사 ---- */
const PROMPT = `너는 2026학년도 고등학교 학교생활기록부 문장을 검토하는 국어 교사다. 아래 글을 읽고 다음만 찾아 표로 정리해 줘.
1. 맞춤법, 띄어쓰기, 문장부호 오류
2. 문맥이 어색하거나 주어와 서술어가 맞지 않는 문장
3. 같은 말의 표기가 서로 다른 곳
4. 여러 학생에게 거의 같은 내용으로 쓰인 문장
5. 대학명, 기관명, 상호명, 강사명, 교외 대회와 수상, 부모 정보처럼 쓸 수 없는 내용
표의 열은 번호, 고칠 부분(원문 그대로), 고친 글, 이유로 해 줘. 문장은 '~함, ~임'처럼 명사형으로 끝내는 것이 원칙이다. 없는 내용을 지어내지 말고, 문제가 없는 번호는 적지 마.`;
let aiGroups = [];
function openAi() {
  const m = new Map(); for (const r of recs) if (r.cls === flt.cls && r.text.trim()) { const k = itemName(r); m.has(k) ? m.get(k).push(r) : m.set(k, [r]); }
  aiGroups = [...m].map(([k, l]) => [k, l.sort((a, b) => a.no - b.no)]);
  $('#aiSel').innerHTML = aiGroups.map(([k, l], i) => `<option value="${i}" ${k === flt.item ? 'selected' : ''}>${esc(k)} (${l.length}명)</option>`).join('');
  $('#aiMsg').textContent = ''; aiText(); $('#ai').showModal();
}
const aiText = () => { const [k, l] = aiGroups[+$('#aiSel').value] || ['', []]; $('#aiText').value = `${PROMPT}\n\n[${k}]\n` + l.map(r => `\n${r.no}번\n${r.text}`).join('\n'); $('#aiLen').textContent = `${$('#aiText').value.length.toLocaleString()}자`; };
function drawFiles() {
  $('#files').innerHTML = books.map((b, i) => {
    const n = new Set(b.recs.map(r => r.cls + r.no)).size, multi = new Set(b.recs.map(r => r.cls)).size > 1;
    return `<li><b class="kind">${{ '창체': '창체', '세특': '과세특', '행특': '행발' }[b.type]}</b><span class="fname">${esc(b.name)}</span><span class="dim">학생 ${n}명, 글 ${b.recs.filter(r => r.text).length}개</span>${multi ? '<span class="dim">여러 반</span>' : `<label>반 <input data-cls="${i}" value="${esc(b.cls)}" placeholder="예: 1학년 9반"></label>${b.auto ? '<span class="dim">함께 넣은 파일을 보고 채웠습니다</span>' : ''}`}<button class="text" data-rm="${i}">빼기</button></li>`;
  }).join('') + (books.length ? '<li><span class="dim">뒤로 가기를 눌러도 남도록 이 탭에 잠시 보관합니다. 탭을 닫으면 지워집니다.</span><button class="text" data-act="wipe">모두 지우기</button></li>' : '');
}

/* ---- 동작 ---- */
document.addEventListener('click', async ev => {
  const b = ev.target.closest('button'); if (!b) return; const d = b.dataset;
  if (d.view) { view = d.view; keep.clear(); draw(); keepTab(); scrollTo(0, 0); }
  else if (d.kind) { flt.kind = d.kind; drawSum(); }
  else if (d.mode) setMode(d.mode);
  else if (d.toggle) { const k = areas[+d.toggle][0], y = b.getBoundingClientRect().top; opened.has(k) ? opened.delete(k) : opened.add(k); drawArea(); scrollBy(0, $(`[data-toggle="${d.toggle}"]`).getBoundingClientRect().top - y); }
  else if (d.open) { const k = areas[+d.open][0]; opened.add(k); view = 'area'; draw(); keepTab(); const i = areas.findIndex(a => a[0] === k); (d.jump && $(`#v-area [data-r="${d.jump}"]`) || $(`[data-toggle="${i}"]`)?.closest('section'))?.scrollIntoView({ block: 'start' }); }
  else if (d.areamsg) openSend(areas[+d.areamsg][1].flatMap(x => x[1]));
  else if (d.wordmsg) openSend(groups[+d.wordmsg].l);
  else if (d.dupmsg) openSend(res.groups[+d.dupmsg].list.filter(f => f.rec.cls === flt.cls));
  else if (d.orig) { const r = recs[+d.orig]; Object.assign(flt, { cls: r.cls, no: '', item: '', cat: '', q: '', state: 'todo', lv: new Set(LV) }); opened.add(groupName(r)); view = 'area'; draw(); keepTab(); if (!$(`#v-area [data-r="${d.orig}"]`)) { flt.no = r.no; flt.state = 'every'; view = 'list'; draw(); } $(`[data-r="${d.orig}"]`)?.scrollIntoView({ block: 'start' }); }
  else if (d.pick) { const k = d.pick.replace(/\s/g, ''); cfg.names = [...cfg.names.filter(n => n.replace(/[\s·]/g, '') !== k), d.pick]; save(); run(); toast(`'${d.pick}'에 맞추도록 등록했습니다.`); }
  else if (d.act === 'allon') { cfg.off = []; save(); run(); }
  else if (b.id === 'aiOpen') openAi();
  else if (b.id === 'aiCopy') $('#aiMsg').textContent = await copy($('#aiText').value, '복사했습니다.') ? '복사했습니다. 쓰시는 AI에 붙여 넣으세요.' : '복사하지 못했습니다. 글을 직접 선택해 복사해 주세요.';
  else if (d.act === 'closeAi') $('#ai').close();
  else if (b.id === 'print') { if (view === 'list') { shown = 1e9; drawList(); } window.print(); }
  else if (b.id === 'sendAll') openSend(visible());
  else if (b.id === 'msgCopy') { if (await copy($('#msgText').value, '복사했습니다. 메신저에 붙여 넣으세요.')) $('#send').close(); else $('#sendMsg').textContent = '복사하지 못했습니다. 글을 직접 선택해 복사해 주세요.'; }
  else if (b.id === 'sheetPush') pushSheet(b);
  else if (d.act === 'closeSend') $('#send').close();
  else if (d.act === 'goset') { $('#send').close(); view = 'send'; draw(); keepTab(); $('#sheetIn').focus(); }
  else if (d.act === 'cpurl') copy(cfg.sheet, '시트 주소를 복사했습니다.');
  else if (d.act === 'rsurl') { cfg.sheet = SHEET; save(); draw(); }
  else if (d.act === 'wipe') { if (b.closest('#tools') && !b.dataset.sure) { const t = b.textContent; b.dataset.sure = 1; b.textContent = '한 번 더 누르면 지웁니다'; setTimeout(() => { delete b.dataset.sure; b.textContent = t; }, 4000); return; } books = []; done.clear(); keep.clear(); opened.clear(); Object.assign(flt, { cls: null, no: '', item: '', cat: '', q: '', state: 'todo', kind: 'fix', lv: new Set(LV) }); $('#errors').innerHTML = ''; run(); scrollTo(0, 0); toast('넣은 파일을 모두 지웠습니다.'); }
  else if (d.no) { flt.no = flt.no === d.no ? '' : d.no; refilter(); }
  else if (d.item) { flt.item = flt.item === d.item ? '' : d.item; refilter(); }
  else if (d.cat) { flt.cat = flt.cat === d.cat ? '' : d.cat; refilter(); }
  else if (d.lv) { flt.lv = flt.lv.size === 1 && flt.lv.has(d.lv) ? new Set(LV) : new Set([d.lv]); refilter(); }
  else if (d.done) {
    const l = d.ids.split(' ').map(i => res.findings[i]), on = l[0].done !== d.done;
    for (const f of l) { f.done = on ? d.done : ''; on ? done.set(f.key, d.done) : done.delete(f.key); keep.add(f.key); }
    keepTab(); chrome(); const a = b.closest('article'), t = document.createElement('template'); t.innerHTML = card(l[0].rec); a.replaceWith(t.content);
    $(`[data-done="${d.done}"][data-ids="${d.ids}"]`)?.focus({ preventScroll: true });
  }
  else if (d.allow) { cfg.allow.push(d.allow); save(); run(); toast(`'${d.allow}'을(를) 허용했습니다. 단어 관리의 허용어에서 되돌릴 수 있습니다.`); }
  else if (d.copy) copy(recs[+d.copy].text, '본문을 복사했습니다. 한글에 붙여 넣고 맞춤법 검사(F8)를 하세요.');
  else if (d.msg) openSend(byRec.get(recs[+d.msg]).filter(f => !f.done));
  else if (d.rm) { books.splice(+d.rm, 1); run(); }
  else if (d.del) { cfg.words.splice(+d.del, 1); save(); run(); }
  else if (d.act === 'more') { shown += 20; drawList(); }
  else if (d.act === 'clear') { Object.assign(flt, { no: '', item: '', cat: '', q: '', lv: new Set(LV) }); refilter(); }
  else if (d.act === 'add') { cfg.words.unshift({ lv: '위반', words: '', fix: '', why: '직접 추가한 말', ref: '' }); draw(); $('[data-w="0"]').focus(); }
  else if (d.act === 'exp') toast(await download(JSON.stringify(cfg, null, 1), '생기부검토_단어목록.json', 'application/json') || '단어 목록을 저장했습니다.');
  else if (d.act === 'imp') $('#impFile').click();
  else if (d.act === 'reset') { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = '추가한 단어가 사라집니다. 한 번 더 누르면 되돌립니다'; } else { const { sheet, hook, mode, off, names, dupMin, set } = cfg; cfg = { ...fresh(), sheet, hook, mode, off, names, dupMin, set }; save(); run(); } }
  else if (b.id === 'xlsx') { toast(await download(Core.report(res, recs), `생기부_검토결과_${today()}.xlsx`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') || '검토 결과를 엑셀로 저장했습니다. 학생 글이 들어 있으니 관리에 주의하세요.'); }
});
document.addEventListener('change', async ev => {
  const t = ev.target, d = t.dataset;
  if (t.id === 'pick') { await addFiles([...t.files]); t.value = ''; }
  else if (t.id === 'impFile') {
    try { const c = JSON.parse(await t.files[0].text()); if (!okCfg(c)) throw 0; cfg = clean(c); save(); run(); toast('단어 목록을 가져왔습니다.'); } catch { toast('단어 목록 파일이 아닙니다. 이 프로그램에서 내보낸 파일을 골라 주세요.'); }
    t.value = '';
  }
  else if (d.cls) { const b = books[+d.cls]; b.auto = false; setCls(b, t.value.trim()); run(); }
  else if (d.w) { cfg.words[+d.w][d.k] = t.value.trim(); save(); run(); }
  else if (t.id === 'allow') { cfg.allow = [...new Set(t.value.split(t.value.includes(',') ? /[,\n]/ : /\s+/).map(x => x.trim()).filter(Boolean))]; save(); run(); }
  else if (d.set) {
    const m = t.value.trim().match(/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})\D*$/);
    if (t.value.trim() && !m) { toast('날짜를 2027.01.05처럼 써 주세요.'); t.value = cfg.set[d.set]; return; }
    cfg.set[d.set] = m ? `${m[1]}.${m[2].padStart(2, 0)}.${m[3].padStart(2, 0)}` : ''; save(); run();
  }
  else if (t.id === 'sheetIn' || t.id === 'hookIn') {
    const k = t.id === 'sheetIn' ? 'sheet' : 'hook', v = t.value.trim();
    if (k === 'sheet' ? v && !okSheet(v) : v && !okHook(v)) { toast(k === 'sheet' ? '구글 시트 주소는 https://docs.google.com/spreadsheets/로 시작합니다.' : '앱스 스크립트 주소는 https://script.google.com/macros/로 시작해 /exec로 끝납니다.'); t.value = cfg[k]; return; }
    cfg[k] = v; save(); draw(); toast('주소를 저장했습니다.');
  }
  else if (d.off) { cfg.off = t.checked ? cfg.off.filter(x => x !== d.off) : [...cfg.off, d.off]; save(); run(); $(`[data-off="${d.off}"]`)?.focus({ preventScroll: true }); }
  else if (t.id === 'dupMin') { cfg.dupMin = Math.min(100, Math.max(15, Math.round(+t.value) || 30)); save(); run(); }
  else if (t.id === 'names') { cfg.names = [...new Set(t.value.split('\n').map(x => x.trim().replace(/\s+/g, ' ')).filter(x => x.length > 1))]; save(); run(); toast('활동 명칭을 저장했습니다.'); }
  else if (t.id === 'aiSel') aiText();
  else if (t.id === 'fState') { flt.state = t.value; refilter(); }
  else if (t.id === 'fCls') { flt.cls = t.value; flt.no = flt.item = ''; refilter(); }
});
let qT; $('#q').addEventListener('input', e => { clearTimeout(qT); qT = setTimeout(() => { flt.q = e.target.value.trim(); if (!DATA.includes(view)) view = 'list'; refilter(); }, 250); });
$('#q').addEventListener('change', e => e.stopPropagation());
$('#sheetGo').addEventListener('click', async () => { $('#sendMsg').textContent = await copy(toTsv(toRows(out)), '복사했습니다.') ? "복사했습니다. 시트의 '모으기'에서 A열 첫 빈칸을 누르고 Ctrl+V를 누르세요." : '복사하지 못했습니다. 다시 눌러 주세요.'; });
const hot = (ev, on) => { const l = ev.target.closest?.('li[data-f], mark[data-f]'); if (!l) return; const ids = l.dataset.f.split(' '), a = l.closest('article'); a?.querySelectorAll(l.tagName === 'LI' ? 'mark' : 'li[data-f]').forEach(m => m.classList.toggle('hot', on && m.dataset.f.split(' ').some(x => ids.includes(x)))); };
document.addEventListener('mouseover', e => hot(e, true)); document.addEventListener('mouseout', e => hot(e, false));
for (const e of ['dragover', 'dragleave', 'drop']) document.addEventListener(e, ev => { ev.preventDefault(); $('#drop').classList.toggle('over', e === 'dragover'); if (e === 'drop' && ev.dataTransfer.files.length) addFiles([...ev.dataTransfer.files]); });
try {
  const t = JSON.parse(sessionStorage.getItem(TAB));
  if (t?.books?.length) { books = t.books; for (const [k, v] of t.done) done.set(k, v); view = t.view in VIEWS ? t.view : 'sum'; flt.cls = t.cls; run(); guard(); toast('넣어 두신 파일을 그대로 불러왔습니다.'); }
} catch { books = []; }
if (!books.length) draw();
