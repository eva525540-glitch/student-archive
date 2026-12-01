/* 생기부 취합기 - 화면. 핵심 계산은 core.js, 여기서는 상태와 DOM만 다룬다.
 * 원칙: 읽어 들인 내용은 어떤 경우에도 조용히 사라지지 않는다. 무시·제외·내보내지 못하는 내용은 모두 화면에 남긴다. */
(function () {
  'use strict';
  const { AREAS, neisBytes, suspectChars, parseActivityWorkbook, classKey, joinTexts, exportWorkbook, templateNumbers } = Core;
  const OVERVIEW = '학생별';
  const DEFAULT_ROSTER = Array.from({ length: 25 }, (_, i) => i + 1);

  const state = {
    sources: [],      // {id, fileName, label}
    entries: [],      // 자율·진로로 분류된 활동 {id, srcId, num, name, ck, area, text, on, sheet, row}
    ignored: [],      // 내보내지 않는 행 {id, srcId, kind:'area'|'noNum', sheet, row, num, name, ck, areaRaw, text}
    fileIssues: [],   // {level:'err'|'warn', file, srcId, msg}
    exportNotes: [],
    roster: Object.fromEntries(AREAS.map((a) => [a.key, DEFAULT_ROSTER])),
    tab: OVERVIEW,
    onlyIssues: false,
    filesOpen: null,
    cls: '',
    limits: Object.fromEntries(AREAS.map((a) => [a.key, a.limit])),
    template: b64ToBuf(window.TEMPLATE_B64),
    templateName: window.TEMPLATE_NAME,
    seq: 0,
  };

  // ---------- 유틸 ----------
  function b64ToBuf(b64) {
    const bin = atob(b64); const u = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return u.buffer;
  }
  const $ = (id) => document.getElementById(id);
  function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (k === 'class') el.className = v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else if (v === true) el.setAttribute(k, '');
      else if (v !== false && v != null) el.setAttribute(k, v);
    }
    for (const kid of kids.flat(Infinity)) if (kid != null && kid !== false) el.append(kid.nodeType ? kid : document.createTextNode(kid));
    return el;
  }
  // ---- 아이소메트릭 도형(블록·큐브·파이프) ----
  const svgNS = 'http://www.w3.org/2000/svg';
  const PAL = {
    yellow: { t: '#FDFD96', l: '#ecea78', r: '#d3cf55' },
    pink:   { t: '#FFD3DA', l: '#FFB6C1', r: '#ee93a5' },
    mint:   { t: '#eeffee', l: '#c6f0d0', r: '#a2dbb2' },
    blue:   { t: '#e6f3ff', l: '#bfdaf3', r: '#98c0e3' },
    white:  { t: '#ffffff', l: '#eaf3fb', r: '#d2e2f0' },
  };
  /** (x0,y0)=윗면 뒤쪽 꼭짓점, w·d=가로·세로, H=높이. 왼쪽·오른쪽·윗면 순으로 그린다. */
  function isoBox(x0, y0, w, d, H, c) {
    const k = 0.866, f = (v) => v.toFixed(1);
    const T1 = [x0 + k * w, y0 + 0.5 * w], T3 = [x0 - k * d, y0 + 0.5 * d];
    const T2 = [T1[0] + T3[0] - x0, T1[1] + T3[1] - y0];
    const P = (...a) => a.map((p) => f(p[0]) + ',' + f(p[1])).join(' ');
    const dn = (p) => [p[0], p[1] + H];
    const st = 'stroke="rgba(100,120,140,.5)" stroke-width="1" stroke-linejoin="round"';
    return `<polygon points="${P(T3, T2, dn(T2), dn(T3))}" fill="${c.l}" ${st}/>` +
      `<polygon points="${P(T2, T1, dn(T1), dn(T2))}" fill="${c.r}" ${st}/>` +
      `<polygon points="${P([x0, y0], T1, T2, T3)}" fill="${c.t}" ${st}/>` +
      `<polyline points="${P(T3, T2, T1)}" fill="none" stroke="rgba(255,255,255,.75)" stroke-width="1.4" stroke-linecap="round"/>`;
  }
  function svgEl(w, h, vb, inner) {
    const s = document.createElementNS(svgNS, 'svg');
    s.setAttribute('width', w); s.setAttribute('height', h); s.setAttribute('viewBox', vb); s.setAttribute('aria-hidden', 'true');
    s.innerHTML = inner; return s;
  }
  const cube = (key, size = 56) => svgEl(size, size, '0 0 60 60', isoBox(30, 6, 24, 24, 26, PAL[key]));
  const stepBadge = (n) => svgEl(34, 34, '0 0 60 60', isoBox(30, 8, 22, 22, 22, PAL.yellow) + `<text x="30" y="40" text-anchor="middle" font-family="Varela Round,Quicksand,Malgun Gothic,sans-serif" font-weight="700" font-size="20" fill="#4d4600">${n}</text>`);

  /** 헤더 도해: 파일 더미 → 파이프 → 점검 블록 → 파이프 → 양식 */
  function buildScene() {
    const O = [45, 40], k = 0.866;
    const at = (u, v, w, d, H, z, c) => isoBox(O[0] + k * (u - v), O[1] + 0.5 * (u + v) - H - z, w, d, H, c);
    const label = (u, v, t) => `<text x="${(O[0] + k * (u - v)).toFixed(1)}" y="${(O[1] + 0.5 * (u + v) + 26).toFixed(1)}">${t}</text>`;
    $('scene').innerHTML =
      at(0, 0, 44, 44, 26, 0, PAL.yellow) + at(7, 7, 30, 30, 20, 26, PAL.mint) +
      at(48, 15, 44, 14, 14, 0, PAL.mint) +
      at(92, 0, 52, 52, 52, 0, PAL.pink) + at(106, 14, 24, 24, 14, 52, PAL.yellow) +
      at(148, 18, 44, 14, 14, 0, PAL.mint) +
      at(192, 2, 48, 48, 18, 0, PAL.blue) + at(198, 8, 36, 36, 3, 18, PAL.white) +
      label(22, 44, '넣기') + label(118, 52, '점검') + label(216, 50, '내보내기');
  }

  const inClass = (x) => x.ck === '' || x.ck === state.cls;
  const classes = () => [...new Set([...state.entries, ...state.ignored].map((e) => e.ck).filter(Boolean))].sort();
  const srcLabel = (id) => { const s = state.sources.find((x) => x.id === id); return s ? s.label : '직접 입력'; };
  const snippet = (t) => { const s = String(t).replace(/\s+/g, ' ').trim(); return s.length > 40 ? s.slice(0, 40) + '…' : s; };

  function cellEntries(area, num) { return state.entries.filter((e) => inClass(e) && e.area === area && e.num === num); }
  const textOf = (list) => joinTexts(list.filter((e) => e.on).map((e) => e.text));
  function studentNums() {
    const set = new Set();
    for (const a of AREAS) state.roster[a.key].forEach((n) => set.add(n));
    state.entries.filter(inClass).forEach((e) => set.add(e.num));
    state.ignored.filter((g) => inClass(g) && g.num != null).forEach((g) => set.add(g.num));
    return [...set].sort((a, b) => a - b);
  }
  function nameOf(num) {
    const e = state.entries.find((x) => inClass(x) && x.num === num && x.name) || state.ignored.find((x) => inClass(x) && x.num === num && x.name);
    return e ? e.name : '';
  }

  // ---------- 점검: 학생별 문제 목록 ----------
  /** 모든 문제를 한곳에서 계산한다. level: err(내용이 빠지거나 넘침) / warn(확인 필요) */
  function analyze() {
    const nums = studentNums();
    const rosterSet = Object.fromEntries(AREAS.map((a) => [a.key, new Set(state.roster[a.key])]));
    const info = {};
    for (const n of nums) info[n] = { num: n, name: nameOf(n), areas: {}, issues: [] };

    for (const n of nums) {
      for (const a of AREAS) {
        const list = cellEntries(a.key, n);
        const real = list.filter((e) => e.text.trim());
        const text = textOf(list);
        const bytes = neisBytes(text);
        const limit = state.limits[a.key];
        info[n].areas[a.key] = { count: real.length, used: real.filter((e) => e.on).length, bytes, limit, over: bytes > limit };
        const add = (level, kind, msg, details) => info[n].issues.push({ level, kind, area: a.key, msg: `${a.key}: ${msg}`, details });
        if (bytes > limit) add('err', 'over', `${bytes - limit}바이트 초과`);
        if (text && !rosterSet[a.key].has(n)) add('err', 'noRow', `양식에 ${n}번 행이 없어 이 칸은 내보내지 않음`);
        if (suspectChars(text).length) add('warn', 'sus', `나이스에서 깨질 수 있는 문자 ${suspectChars(text).join(' ')}`);
        const off = real.filter((e) => !e.on).length;
        if (off) add('warn', 'off', `제외한 활동 ${off}건 (내보내지 않음)`);
        const seen = new Map();
        real.forEach((e) => seen.set(e.text.trim(), (seen.get(e.text.trim()) || 0) + 1));
        const dups = [...seen.values()].filter((c) => c > 1).length;
        if (dups) add('warn', 'dup', `같은 내용이 중복되어 있음`);
      }
      const names = [...new Set([...state.entries, ...state.ignored].filter((e) => inClass(e) && e.num === n && e.name).map((e) => e.name))];
      if (names.length > 1) info[n].issues.push({ level: 'err', kind: 'name', area: null, msg: `같은 번호에 이름이 다름: ${names.join(', ')}` });
    }

    // 내보내지 않는 행
    const nameNums = {};
    for (const e of [...state.entries, ...state.ignored]) if (inClass(e) && e.name && e.num != null) (nameNums[e.name] = nameNums[e.name] || new Set()).add(e.num);
    const unattached = [];
    for (const g of state.ignored.filter(inClass)) {
      const detail = `${srcLabel(g.srcId)} · ${g.sheet} ${g.row}행${g.name ? ' · ' + g.name : ''} · ${snippet(g.text)}`;
      let num = g.num;
      if (num == null && g.name && nameNums[g.name] && nameNums[g.name].size === 1) num = [...nameNums[g.name]][0];
      if (num == null || !info[num]) { unattached.push({ ...g, detail }); continue; }
      const kind = g.unassigned ? 'unassigned' : g.kind;
      const msg = g.unassigned ? `영역이 정해지지 않아 내보내지 않음 (파일 표에서 영역을 골라 주세요)`
        : g.kind === 'area' ? `자율·진로가 아닌 활동은 내보내지 않음 (영역: ${g.areaRaw})`
        : `번호 칸이 비어 있어 이름으로 연결했지만 내보내지 않음`;
      const ex = info[num].issues.find((i) => i.kind === kind);
      if (ex) { ex.details.push(detail); ex.count++; ex.msg = `${msg} ${ex.count}건`; }
      else info[num].issues.push({ level: g.unassigned ? 'err' : 'warn', kind, area: null, msg: `${msg} 1건`, count: 1, details: [detail] });
    }

    let err = 0, warn = 0, bad = 0, flagged = 0;
    for (const n of nums) {
      const is = info[n].issues;
      info[n].err = is.filter((i) => i.level === 'err').length;
      info[n].warn = is.length - info[n].err;
      err += info[n].err; warn += info[n].warn;
      if (info[n].err) bad++;
      if (is.length) flagged++;
    }
    const globalErr = unattached.length + state.fileIssues.filter((i) => i.level === 'err').length;
    const globalWarn = state.fileIssues.filter((i) => i.level === 'warn').length;
    return { nums, info, unattached, err: err + globalErr, warn: warn + globalWarn, badStudents: bad, flagged, globalErr };
  }

  // ---------- 파일 읽기 ----------
  const ROW_LIMIT = 5000; // 학급 단위 부서 자료는 이보다 훨씬 짧다. 닿으면 경고한다.
  const tick = () => new Promise((r) => setTimeout(r, 0)); // 화면이 얼지 않도록 한 파일마다 숨 돌리기
  let queue = Promise.resolve();
  /** 여러 번 연달아 놓아도 순서대로 모두 처리한다 */
  function addFiles(files) {
    files = [...files].filter(Boolean);
    if (!files.length) return queue;
    queue = queue.then(() => loadFiles(files)).catch((e) => toast('파일을 읽는 중 문제가 생겼습니다: ' + e.message, true));
    return queue;
  }

  async function loadFiles(files) {
    state.exportNotes = [];
    toast(`파일 ${files.length}개 불러오는 중…`, false, true);
    // 모든 파일을 한꺼번에 메모리로 가져온 뒤, 하나씩 해석한다
    const bufs = await Promise.all(files.map((f) => f.arrayBuffer().catch((e) => e)));
    let done = 0;
    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      toast(`읽는 중 ${i + 1}/${files.length} · ${f.name}`, false, true);
      await tick();
      state.fileIssues = state.fileIssues.filter((x) => x.file !== f.name);
      if (!/\.(xlsx|xls|csv)$/i.test(f.name)) { state.fileIssues.push({ level: 'err', file: f.name, msg: `'${f.name}'은(는) 엑셀 파일이 아니라 읽지 않았습니다.` }); continue; }
      try {
        if (bufs[i] instanceof Error) throw bufs[i];
        const wb = XLSX.read(bufs[i], { type: 'array', sheetRows: ROW_LIMIT + 1, cellStyles: false, cellHTML: false, cellFormula: false });
        const parsed = parseActivityWorkbook(wb, XLSX, { fileName: f.name, rowLimit: ROW_LIMIT });
        const old = state.sources.find((s) => s.fileName === f.name);
        const keep = old ? old.defaultArea || '' : ''; // 같은 파일을 다시 놓아도 고른 영역은 유지
        if (old) removeSource(old.id, true);
        const src = { id: ++state.seq, fileName: f.name, label: f.name.replace(/\.[^.]+$/, ''), defaultArea: keep };
        state.sources.push(src);
        for (const e of parsed.entries) {
          const byDefault = !e.area && !e.areaRaw && keep;
          const area = e.area || (byDefault ? keep : null);
          if (area) state.entries.push({ id: ++state.seq, srcId: src.id, num: e.num, name: e.name, ck: classKey(e), area, fromDefault: !!byDefault, text: e.text, on: true, sheet: e.sheet, row: e.row });
          else state.ignored.push({ id: ++state.seq, srcId: src.id, kind: 'area', unassigned: !e.areaRaw, sheet: e.sheet, row: e.row, num: e.num, name: e.name, ck: classKey(e), areaRaw: e.areaRaw, text: e.text });
        }
        for (const g of parsed.skipped) state.ignored.push({ id: ++state.seq, srcId: src.id, kind: 'noNum', sheet: g.sheet, row: g.row, num: null, name: g.name, ck: classKey(g), areaRaw: g.areaRaw, text: g.text });
        for (const w of parsed.warnings) state.fileIssues.push({ level: 'err', file: f.name, srcId: src.id, msg: `${f.name}: ${w}` });
        for (const w of parsed.notes) state.fileIssues.push({ level: 'warn', file: f.name, srcId: src.id, msg: `${f.name}: ${w}` });
        if (!parsed.entries.length && !parsed.skipped.length) state.fileIssues.push({ level: 'warn', file: f.name, srcId: src.id, msg: `${f.name}: 내용이 적힌 행이 없습니다. (빈 양식이거나 내용 칸이 비어 있음)` });
        done++;
      } catch (err) {
        state.fileIssues.push({ level: 'err', file: f.name, msg: `${f.name}: 읽지 못했습니다 (${err.message})` });
      }
    }
    const cs = classes();
    if (!cs.includes(state.cls)) state.cls = cs[0] || '';
    if (state.filesOpen == null) state.filesOpen = state.sources.length <= 5;
    render();
    const bad = state.fileIssues.filter((i) => i.level === 'err').length;
    toast(`파일 ${done}/${files.length}개를 읽었습니다 · 활동 ${state.entries.length}건` + (bad ? ` · 확인 필요 ${bad}건` : ''), bad > 0);
  }

  /** 영역을 알 수 없던 행(영역 칸이 비어 있고 단서도 없음)을 이 파일의 영역으로 넣거나, 자동으로 되돌린다 */
  function setDefaultArea(src, area) {
    src.defaultArea = area;
    if (area) {
      const mine = state.ignored.filter((g) => g.srcId === src.id && g.kind === 'area' && g.unassigned);
      state.ignored = state.ignored.filter((g) => !mine.includes(g));
      for (const g of mine) state.entries.push({ id: g.id, srcId: g.srcId, num: g.num, name: g.name, ck: g.ck, area, fromDefault: true, text: g.text, on: true, sheet: g.sheet, row: g.row });
    } else {
      const back = state.entries.filter((e) => e.srcId === src.id && e.fromDefault);
      state.entries = state.entries.filter((e) => !back.includes(e));
      for (const e of back) state.ignored.push({ id: e.id, srcId: e.srcId, kind: 'area', unassigned: true, sheet: e.sheet, row: e.row, num: e.num, name: e.name, ck: e.ck, areaRaw: '', text: e.text });
    }
    state.exportNotes = [];
    render();
  }

  function removeSource(id, silent) {
    state.sources = state.sources.filter((s) => s.id !== id);
    state.entries = state.entries.filter((e) => e.srcId !== id);
    state.ignored = state.ignored.filter((e) => e.srcId !== id);
    state.fileIssues = state.fileIssues.filter((i) => i.srcId !== id);
    if (!silent) { state.exportNotes = []; render(); }
  }

  async function refreshRoster() {
    try { state.roster = await templateNumbers(JSZip, state.template); } catch (e) { /* 기본값 유지 */ }
    render();
  }

  // ---------- 화면 ----------
  let A = null; // 최근 점검 결과
  function render() {
    A = analyze();
    renderSummary(); renderNotes();
    $('work').hidden = !state.sources.length;
    if (state.sources.length) { renderTabs(); renderBar(); renderList(); }
    renderFooter();
  }

  function renderSummary() {
    if (!state.sources.length) { $('summary').replaceChildren(); return; }
    const used = state.entries.filter((e) => inClass(e) && e.on && e.text.trim());
    const by = (k) => used.filter((e) => e.area === k).length;
    const withAct = A.nums.filter((n) => AREAS.some((a) => A.info[n].areas[a.key].count)).length;
    const total = A.err + A.warn;
    const goIssues = () => { state.tab = OVERVIEW; state.onlyIssues = true; render(); };
    const tiles = [
      h('div', { class: 'stat block' }, cube('blue', 64), h('div', {}, h('b', {}, `${state.sources.length}개`), h('span', {}, '불러온 파일'), h('small', {}, `읽은 활동 ${state.entries.length + state.ignored.length}건`))),
      h('div', { class: 'stat block' }, cube('yellow', 64), h('div', {}, h('b', {}, `${used.length}건`), h('span', {}, '내보낼 활동'), h('small', {}, AREAS.map((a) => `${a.key} ${by(a.key)}`).join(' · ')))),
      h('div', { class: 'stat block' }, cube('mint', 64), h('div', {}, h('b', {}, `${withAct}명`), h('span', {}, '활동이 있는 학생'), h('small', {}, `양식 ${state.roster['자율'].length}명 기준`))),
      total
        ? h('div', { class: 'stat block bad click', tabindex: 0, role: 'button', onclick: goIssues, onkeydown: (ev) => { if (ev.key === 'Enter') goIssues(); } }, cube('pink', 64), h('div', {}, h('b', {}, `${total}건`), h('span', {}, '점검 필요'), h('small', {}, `오류 ${A.err} · 확인 ${A.warn} (눌러서 보기)`)))
        : h('div', { class: 'stat block good' }, cube('mint', 64), h('div', {}, h('b', {}, '이상 없음'), h('span', {}, '점검 결과'), h('small', {}, '누락·초과 없음'))),
    ];

    const rows = state.sources.map((s) => {
      const mine = state.entries.filter((e) => e.srcId === s.id);
      const ig = state.ignored.filter((e) => e.srcId === s.id);
      const noNum = ig.filter((g) => g.kind === 'noNum').length;
      const unset = ig.filter((g) => g.unassigned).length;
      const other = ig.length - noNum - unset;
      const issue = state.fileIssues.filter((i) => i.srcId === s.id);
      return h('div', { class: 'frow' },
        h('input', { value: s.label, 'aria-label': '활동명', title: '활동명 (참여현황 시트에 쓰입니다)', oninput: (ev) => { s.label = ev.target.value; } }),
        h('span', { class: 'fn', title: s.fileName }, s.fileName),
        h('span', { class: 'c' }, `${mine.filter((e) => e.area === '자율').length}건`),
        h('span', { class: 'c' }, `${mine.filter((e) => e.area === '진로').length}건`),
        h('select', { 'aria-label': '이 파일의 영역', title: '기재영역 칸이 비어 있고 제목에도 단서가 없는 행을 어느 영역으로 넣을지', onchange: (ev) => setDefaultArea(s, ev.target.value) },
          h('option', { value: '', selected: !s.defaultArea }, '자동'), AREAS.map((a) => h('option', { value: a.key, selected: s.defaultArea === a.key }, a.key))),
        h('span', {},
          unset ? h('span', { class: 'badge err' }, `영역미지정 ${unset}`) : null,
          noNum ? h('span', { class: 'badge err' }, `번호없음 ${noNum}`) : null,
          other ? h('span', { class: 'badge warn' }, `무시 ${other}`) : null,
          issue.length ? h('span', { class: 'badge err' }, '확인') : null,
          !unset && !noNum && !other && !issue.length ? h('span', { class: 'badge ok' }, '정상') : null),
        h('button', { class: 'x', title: '이 파일 빼기', 'aria-label': '이 파일 빼기', onclick: () => removeSource(s.id) }, '✕'));
    });
    const det = h('details', { class: 'files block' },
      h('summary', {}, `불러온 파일 ${state.sources.length}개`, h('span', { class: 'hint' }, '활동명을 고치면 참여현황 시트에 반영됩니다')),
      h('div', { class: 'ftable' },
        h('div', { class: 'frow head' }, h('span', {}, '활동명'), h('span', { class: 'fn' }, '파일'), h('span', { class: 'c' }, '자율'), h('span', { class: 'c' }, '진로'), h('span', {}, '영역'), h('span', {}, '점검'), h('span', {})),
        rows));
    if (state.filesOpen) det.setAttribute('open', '');
    det.addEventListener('toggle', () => { state.filesOpen = det.open; });
    $('summary').replaceChildren(h('div', { class: 'stats' }, tiles), det);
  }

  function renderNotes() {
    const items = [];
    for (const i of state.fileIssues) items.push({ level: i.level, msg: i.msg });
    for (const src of state.sources) {
      const n = state.ignored.filter((g) => g.srcId === src.id && g.unassigned).length;
      if (n) items.push({ level: 'err', msg: `${src.fileName}: 기재영역을 알 수 없는 ${n}건이 있어 내보내지 않습니다. 위 '불러온 파일' 표에서 이 파일의 영역(자율/진로)을 골라 주세요.` });
    }
    for (const g of A.unattached) items.push({ level: 'err', msg: `${g.kind === 'noNum' ? '번호 칸이 비어 있어 학생에 연결하지 못한 행' : '학생을 찾지 못한 행'} (내보내지 않음): ${g.detail}` });
    for (const n of state.exportNotes) items.push({ level: 'err', msg: `내보내기: ${n}` });
    if (!items.length) { $('notes').replaceChildren(); return; }
    const err = items.some((i) => i.level === 'err');
    $('notes').replaceChildren(h('div', { class: 'notes block' + (err ? ' err' : '') }, h('b', {}, err ? '내용이 빠질 수 있어요. 확인해 주세요' : '확인해 주세요'), h('ul', {}, items.map((i) => h('li', {}, i.msg)))));
  }

  function renderTabs() {
    const flagged = A.flagged + A.unattached.length + state.fileIssues.length;
    const tabs = [h('button', { class: 'tab' + (state.tab === OVERVIEW ? ' on' : ''), onclick: () => { state.tab = OVERVIEW; render(); } }, OVERVIEW, flagged ? h('span', { class: 'pill', title: '점검이 필요한 항목' }, `⚠ ${flagged}`) : null)];
    for (const a of AREAS) {
      const n = A.nums.filter((x) => A.info[x].areas[a.key].count).length;
      tabs.push(h('button', { class: 'tab' + (a.key === state.tab ? ' on' : ''), onclick: () => { state.tab = a.key; render(); } }, a.key, h('span', { class: 'n' }, n ? `${n}명` : '')));
    }
    $('tabs').replaceChildren(...tabs);
  }

  function renderBar() {
    const parts = [];
    const cs = classes();
    if (cs.length > 1) {
      parts.push(h('label', {}, '학급',
        h('select', { onchange: (ev) => { state.cls = ev.target.value; render(); } }, cs.map((c) => h('option', { value: c, selected: c === state.cls }, c.replace('-', '학년 ') + '반')))));
    }
    if (state.tab === OVERVIEW) {
      parts.push(h('label', {}, h('input', { type: 'checkbox', checked: state.onlyIssues, onchange: (ev) => { state.onlyIssues = ev.target.checked; render(); } }), '점검이 필요한 학생만 보기'));
      parts.push(h('span', {}, '칸을 누르면 그 학생의 글로 이동합니다.'));
    } else {
      parts.push(h('label', {}, '기준 바이트',
        h('input', { type: 'number', min: 100, step: 50, value: state.limits[state.tab], onchange: (ev) => { state.limits[state.tab] = Math.max(1, +ev.target.value || 1500); render(); } })));
      parts.push(h('span', {}, '⠿ 를 끌어 순서를 바꾸고, 체크를 풀면 합치기에서 빠집니다(학생별 탭에 표시됨). 글은 바로 고칠 수 있습니다.'));
    }
    $('bar').replaceChildren(...parts);
  }

  function renderList() {
    $('list').replaceChildren(state.tab === OVERVIEW ? overview() : h('div', {}, A.nums.map((n) => studentRow(n))));
  }

  // 학생별 점검표: 모든 학생을 한눈에, 문제는 빠짐없이
  function goto(area, num) {
    state.tab = area; render();
    const el = document.getElementById('stu-' + num);
    if (el) el.scrollIntoView({ block: 'center' });
  }

  function overview() {
    const rows = [h('div', { class: 'orow head' }, h('span', {}, '학생'), ...AREAS.map((a) => h('span', {}, a.key)), h('span', {}, '점검'))];
    let shown = 0;
    for (const n of A.nums) {
      const s = A.info[n];
      if (state.onlyIssues && !s.issues.length) continue;
      shown++;
      const cells = AREAS.map((a) => {
        const x = s.areas[a.key];
        if (!x.count) return h('button', { class: 'acell none', onclick: () => goto(a.key, n) }, '활동 없음');
        return h('button', { class: 'acell' + (x.over ? ' over' : ''), onclick: () => goto(a.key, n) }, h('b', {}, `${x.used}건`), ` · ${x.bytes.toLocaleString()} / ${x.limit.toLocaleString()}B`);
      });
      const issueEls = s.issues.length
        ? s.issues.map((i) => i.details
          ? h('details', {}, h('summary', {}, h('span', { class: 'badge ' + i.level }, i.msg)), i.details.map((d) => h('div', {}, d)))
          : h('span', { class: 'badge ' + i.level }, i.msg))
        : [h('span', { class: 'badge ok' }, '이상 없음')];
      rows.push(h('div', { class: 'orow' + (s.err ? ' has-err' : '') },
        h('div', { class: 'who' }, h('b', {}, `${n}번`), h('span', {}, s.name || '이름 없음')), ...cells, h('div', {}, issueEls)));
    }
    if (!shown) rows.push(h('div', { class: 'orow' }, h('span', { class: 'badge ok' }, '점검이 필요한 학생이 없습니다.')));
    return h('div', { class: 'ov block' }, rows);
  }

  function studentRow(num) {
    const area = state.tab;
    const list = cellEntries(area, num);
    const limit = state.limits[area];
    const sum = h('div', { class: 'sum' });
    const refresh = () => {
      const text = textOf(list); const bytes = neisBytes(text); const rest = limit - bytes;
      const sus = suspectChars(text);
      const pct = Math.min(100, (bytes / limit) * 100);
      sum.classList.toggle('over', rest < 0);
      sum.replaceChildren(...[
        h('div', { class: 'big' }, `${bytes.toLocaleString()}`, h('small', {}, ` / ${limit.toLocaleString()}`)),
        h('div', { class: 'meter' }, h('i', { class: rest < 0 ? 'bad' : rest < limit * 0.05 ? 'warn' : '', style: `width:${pct}%` })),
        h('div', { class: 'st' + (rest < 0 ? ' bad' : '') }, text ? (rest < 0 ? `${-rest}바이트 초과 (한글 약 ${Math.ceil(-rest / 3)}자 줄이기)` : `${rest}바이트 남음 (한글 약 ${Math.floor(rest / 3)}자)`) : '내용 없음'),
        sus.length ? h('div', { class: 'badges' }, h('span', { class: 'badge warn' }, `⚠ 깨질 수 있는 문자 ${sus.join(' ')}`)) : null,
        text ? h('button', { onclick: async (ev) => { await navigator.clipboard.writeText(text).catch(() => {}); ev.target.textContent = '복사됨 ✓'; setTimeout(() => (ev.target.textContent = '내용 복사'), 1200); } }, '내용 복사') : null].filter(Boolean));
      renderFooter();
    };

    // 이 학생·영역의 구조적 문제(바이트·특수문자는 오른쪽에서 실시간 표시)
    const issues = A.info[num].issues.filter((i) => (i.area === area || i.area == null) && i.kind !== 'over' && i.kind !== 'sus');
    const acts = h('div', { class: 'acts' },
      list.length ? list.map((e) => card(e, refresh)) : h('div', { class: 'empty' }, '활동 없음'),
      issues.length ? h('div', {}, issues.map((i) => h('span', { class: 'badge ' + i.level, title: (i.details || []).join('\n') }, i.msg))) : null,
      h('button', { class: 'add', onclick: () => { state.entries.push({ id: ++state.seq, srcId: null, num, name: '', ck: state.cls, area, text: '', on: true, sheet: '', row: 0 }); render(); } }, '+ 직접 입력'));

    const row = h('div', { class: 'stu block', id: 'stu-' + num },
      h('div', { class: 'who' }, h('div', { class: 'num' }, `${num}번`), h('span', {}, nameOf(num) || '이름 없음')),
      acts, sum);
    refresh();
    return row;
  }

  function card(e, refresh) {
    const ta = h('textarea', { rows: Math.min(8, Math.max(2, Math.ceil(e.text.length / 38))), spellcheck: 'false' });
    ta.value = e.text;
    const by = h('span', { class: 'by' });
    const setBy = () => { by.textContent = `${neisBytes(e.text)}바이트`; };
    setBy();
    ta.addEventListener('input', () => { e.text = ta.value; setBy(); refresh(); });
    const el = h('div', { class: 'card' + (e.on ? '' : ' off'), 'data-id': e.id },
      h('div', { class: 'top' },
        h('span', { class: 'grip', title: '끌어서 순서 바꾸기', onmousedown: () => { el.draggable = true; } }, '⠿'),
        h('input', { type: 'checkbox', checked: e.on, title: '합치기에 포함', 'aria-label': '합치기에 포함', onchange: (ev) => { e.on = ev.target.checked; el.classList.toggle('off', !e.on); refresh(); } }),
        h('span', { class: 'tag' }, srcLabel(e.srcId)),
        e.row ? h('span', {}, `${e.sheet} ${e.row}행`) : null,
        h('select', { title: '영역 옮기기', 'aria-label': '영역 옮기기', onchange: (ev) => { e.area = ev.target.value; render(); } },
          AREAS.map((a) => h('option', { value: a.key, selected: a.key === e.area }, a.key))),
        e.srcId == null ? h('button', { class: 'x', title: '삭제', onclick: () => { state.entries = state.entries.filter((x) => x !== e); render(); } }, '✕') : null,
        by),
      ta);
    el.addEventListener('dragstart', (ev) => { ev.dataTransfer.setData('text/x-card', String(e.id)); ev.dataTransfer.effectAllowed = 'move'; });
    el.addEventListener('dragend', () => { el.draggable = false; });
    el.addEventListener('dragover', (ev) => { if (ev.dataTransfer.types.includes('text/x-card')) { ev.preventDefault(); el.classList.add('dragover'); } });
    el.addEventListener('dragleave', () => el.classList.remove('dragover'));
    el.addEventListener('drop', (ev) => {
      const id = +ev.dataTransfer.getData('text/x-card');
      if (!id) return;
      ev.preventDefault(); ev.stopPropagation();
      const from = state.entries.find((x) => x.id === id);
      if (!from || from === e || from.num !== e.num || from.area !== e.area) { el.classList.remove('dragover'); return; }
      state.entries.splice(state.entries.indexOf(from), 1);
      state.entries.splice(state.entries.indexOf(e), 0, from);
      render();
    });
    return el;
  }

  // ---------- 내보내기 ----------
  function renderFooter() {
    const btn = $('export');
    if (!state.sources.length) { $('msg').textContent = '아직 불러온 파일이 없습니다.'; btn.disabled = true; return; }
    const a = analyze();
    const sorted = state.entries.filter((e) => inClass(e) && e.on && e.text.trim()).length;
    const cl = state.cls ? `${state.cls.replace('-', '학년 ')}반 · ` : '';
    $('msg').textContent = `${cl}파일 ${state.sources.length}개 · 내보낼 활동 ${sorted}건` + (a.err ? ` · 오류 ${a.err}` : '') + (a.warn ? ` · 확인 ${a.warn}` : '') + (!a.err && !a.warn ? ' · 이상 없음' : '');
    $('msg').style.color = a.err ? 'var(--pink-ink)' : '';
    btn.disabled = !sorted;
  }

  async function doExport() {
    const a = analyze();
    if (a.err) {
      const lines = [];
      for (const n of a.nums) for (const i of a.info[n].issues) if (i.level === 'err') lines.push(`${n}번 ${a.info[n].name || ''} - ${i.msg}`);
      for (const g of a.unattached) lines.push(`연결 못한 행 - ${g.detail}`);
      state.fileIssues.filter((i) => i.level === 'err').forEach((i) => lines.push(i.msg));
      if (!confirm(`내용이 빠지거나 기준을 넘는 곳이 ${a.err}건 있습니다.\n\n${lines.slice(0, 8).join('\n')}${lines.length > 8 ? `\n… 외 ${lines.length - 8}건` : ''}\n\n그래도 내보낼까요? (취소하면 '학생별' 탭에서 확인할 수 있습니다)`)) { state.tab = OVERVIEW; state.onlyIssues = true; render(); return; }
    }
    const data = { areas: {}, names: {}, status: {} };
    for (const num of a.nums) { const n = nameOf(num); if (n) data.names[num] = n; }
    for (const ar of AREAS) {
      data.areas[ar.key] = {};
      for (const num of a.nums) {
        const list = cellEntries(ar.key, num);
        const t = textOf(list);
        if (t) data.areas[ar.key][num] = t;
        const labels = [...new Set(list.filter((e) => e.on && e.text.trim() && e.srcId != null).map((e) => srcLabel(e.srcId).trim()).filter(Boolean))];
        if (t && labels.length) (data.status[ar.key] = data.status[ar.key] || {})[num] = labels.join(', ');
      }
    }
    try {
      const { bytes, warnings } = await exportWorkbook(JSZip, state.template, data);
      const base = state.templateName.replace(/\.xlsx$/i, '');
      const name = `${base}${state.cls ? '_' + state.cls : ''}.xlsx`;
      const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const link = h('a', { href: url, download: name }); document.body.append(link); link.click(); link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      state.exportNotes = warnings;
      render();
      $('msg').textContent = `'${name}' 저장 요청 완료` + (warnings.length ? ' (확인할 내용이 있습니다)' : '');
    } catch (err) {
      alert('내보내지 못했습니다: ' + err.message + '\n양식 파일이 올바른지 확인해 주세요.');
    }
  }

  // ---------- 드래그앤드롭 / 파일 선택 ----------
  const isFiles = (ev) => ev.dataTransfer && [...ev.dataTransfer.types].includes('Files');
  // 끄는 동안 dragover가 계속 오는지로 판단한다(요소를 드나들 때 생기는 enter/leave 흔들림에 영향받지 않음)
  let dragTimer = 0;
  const endDrag = () => { clearTimeout(dragTimer); document.body.classList.remove('dragging'); };
  window.addEventListener('dragover', (ev) => {
    if (!isFiles(ev)) return;
    ev.preventDefault();
    ev.dataTransfer.dropEffect = 'copy';
    document.body.classList.add('dragging');
    clearTimeout(dragTimer); dragTimer = setTimeout(endDrag, 200);
  }, true);
  window.addEventListener('drop', (ev) => {
    if (!isFiles(ev)) return;
    ev.preventDefault(); ev.stopPropagation(); endDrag();
    const files = [...ev.dataTransfer.files]; // await 전에 바로 꺼내 둔다
    if (files.length) addFiles(files);
  }, true);
  window.addEventListener('dragend', endDrag);

  let toastTimer = 0;
  function toast(msg, err, sticky) {
    const el = $('toast'); el.textContent = msg; el.className = err ? 'err' : ''; el.style.display = 'block';
    clearTimeout(toastTimer);
    if (!sticky) toastTimer = setTimeout(() => { el.style.display = 'none'; }, 4500);
  }
  $('drop').addEventListener('click', () => $('file').click());
  $('drop').addEventListener('keydown', (ev) => { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); $('file').click(); } });
  $('file').addEventListener('change', (ev) => { addFiles([...ev.target.files]); ev.target.value = ''; });
  $('export').addEventListener('click', doExport);
  $('tplBtn').addEventListener('click', () => $('tplFile').click());
  $('tplFile').addEventListener('change', async (ev) => {
    const f = ev.target.files[0]; ev.target.value = '';
    if (!f) return;
    state.template = await f.arrayBuffer(); state.templateName = f.name;
    await refreshRoster();
    $('msg').textContent = `내보내기 양식을 '${f.name}'(으)로 바꿨습니다.`;
  });

  buildScene();
  $('dropIcon').replaceChildren(cube('blue', 58));
  document.querySelectorAll('.step').forEach((el) => el.prepend(stepBadge(el.dataset.n)));
  render();
  refreshRoster();
  window.__state = state; window.__A = () => A; // 점검용
})();
