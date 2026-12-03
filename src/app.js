/* 생기부 취합기 - 화면. 핵심 계산은 core.js, 여기서는 상태와 DOM만 다룬다.
 * 원칙: 읽어 들인 내용은 어떤 경우에도 조용히 사라지지 않는다. 무시·제외·내보내지 못하는 내용은 모두 화면에 남긴다. */
(function () {
  'use strict';
  const { AREAS, neisBytes, suspectChars, markSegments, parseActivityWorkbook, classKey, joinTexts, exportWorkbook, templateNumbers, makeSave, applySave } = Core;
  const OVERVIEW = '학생별';
  const DEFAULT_ROSTER = Array.from({ length: 25 }, (_, i) => i + 1);

  const state = {
    sources: [],      // {id, fileName, label}
    entries: [],      // 자율·진로로 분류된 활동 {id, srcId, num, name, ck, area, text, on, sheet, row}
    ignored: [],      // 내보내지 않는 행 {id, srcId, kind:'area'|'noNum', sheet, row, num, name, ck, areaRaw, text}
    fileIssues: [],   // {level:'err'|'warn', file, srcId, msg}
    exportNotes: [],
    nameChoice: {},   // '학급|번호' → 사용자가 확정한 이름
    savedSig: {},     // 반별로 마지막 저장(또는 불러온 직후)의 내용 서명 — 저장하지 않은 변경이 있는지 알아내는 데 쓴다
    nameOpen: {},     // 확정한 뒤 '다시 선택'으로 선택창을 다시 연 학생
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
    yellow: { t: '#F1EEC8', l: '#DEDAA9', r: '#C8C390' },
    pink:   { t: '#F2E3E6', l: '#E4C4C9', r: '#CFA3AB' },
    mint:   { t: '#EFF2F0', l: '#D5DDD8', r: '#BAC7BF' },
    blue:   { t: '#EEF1F4', l: '#CFD7DF', r: '#B4C0CB' },
    white:  { t: '#ffffff', l: '#ECEFF2', r: '#D5DBE0' },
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
  const nameKey = (num) => `${state.cls}|${num}`;
  /** 같은 번호에 적힌 이름 후보와, 각 이름이 어느 파일에 몇 번 나오는지(많이 나온 순) */
  function nameCands(num) {
    const m = new Map();
    for (const e of [...state.entries, ...state.ignored]) {
      if (!inClass(e) || e.num !== num || !e.name) continue;
      const c = m.get(e.name) || { name: e.name, files: new Set(), n: 0 };
      c.n++; c.files.add(srcLabel(e.srcId)); m.set(e.name, c);
    }
    return [...m.values()].sort((a, b) => b.n - a.n);
  }
  /** 내보낼 이름: 사용자가 확정했으면 그 이름, 아니면 가장 많이 나온 이름 */
  function nameOf(num) {
    const chosen = state.nameChoice[nameKey(num)];
    if (chosen) return chosen;
    const c = nameCands(num);
    return c.length ? c[0].name : '';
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
        if (text && !rosterSet[a.key].has(n)) add('err', 'noRow', `양식에 ${n}번 행이 없어 이 칸은 내보내지 않음`);
        if (suspectChars(text).length) add('err', 'sus', `나이스에서 깨질 수 있는 문자 ${suspectChars(text).join(' ')} → 고쳐 주세요`);
        const off = real.filter((e) => !e.on).length;
        if (off) add('warn', 'off', `제외한 활동 ${off}건 (내보내지 않음)`);
        const seen = new Map();
        real.forEach((e) => seen.set(e.text.trim(), (seen.get(e.text.trim()) || 0) + 1));
        const dups = [...seen.values()].filter((c) => c > 1).length;
        if (dups) add('warn', 'dup', `같은 내용이 중복되어 있음`);
      }
      const cands = nameCands(n);
      info[n].cands = cands;
      // 이름이 서로 다르면 사용자가 어느 이름으로 넣을지 확정할 때까지 오류로 남긴다
      if (cands.length > 1 && !state.nameChoice[nameKey(n)]) info[n].issues.push({ level: 'err', kind: 'name', area: null, msg: `같은 번호에 이름이 다름: ${cands.map((c) => c.name).join(', ')} → 어느 이름으로 넣을지 골라 주세요` });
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
      const kind = g.userChoice ? 'userChoice' : g.kind;
      const msg = g.userChoice ? `'넣지 않기'로 정한 활동은 내보내지 않음`
        : g.kind === 'area' ? `자율·진로가 아닌 활동은 내보내지 않음 (영역: ${g.areaRaw})`
        : `번호 칸이 비어 있어 이름으로 연결했지만 내보내지 않음`;
      const ex = info[num].issues.find((i) => i.kind === kind);
      if (ex) { ex.details.push(detail); ex.count++; ex.msg = `${msg} ${ex.count}건`; }
      else info[num].issues.push({ level: 'warn', kind, area: null, msg: `${msg} 1건`, count: 1, details: [detail] });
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
  const isSaveFile = (f) => /\.json$/i.test(f.name);
  function addFiles(files) {
    files = [...files].filter(Boolean);
    if (!files.length) return queue;
    const saves = files.filter(isSaveFile), sheets = files.filter((f) => !isSaveFile(f));
    queue = queue.then(async () => {
      for (const f of saves) await loadSaveFile(f); // 임시저장 파일을 먼저 되살린 뒤, 함께 놓은 엑셀을 불러온다
      if (sheets.length) await loadFiles(sheets);
    }).catch((e) => toast('파일을 읽는 중 문제가 생겼습니다: ' + e.message, true));
    return queue;
  }

  const AREA_KEYS = AREAS.map((a) => a.key);
  /** 기재영역 칸에 아무 값도 없는 행: 어디에 넣을지 사용자가 정해야 한다(자동으로 분류하지 않는다) */
  const lacksArea = (e) => !e.area && !e.areaRaw;
  const sampleOf = (e) => `${e.grade ? e.grade + '학년 ' : ''}${e.cls ? e.cls + '반 ' : ''}${e.num}번${e.name ? ' ' + e.name : ''}: ${snippet(e.text)}`;

  /** 사용자가 영역을 정한 행을 놓는다: 자율/진로면 활동으로, '넣지 않기'면 무시한 행으로 남긴다 */
  function placeRow(src, r) {
    const a = src.assign[r.sheet];
    const base = { id: r.id, srcId: src.id, num: r.num, name: r.name, ck: r.ck, text: r.text, sheet: r.sheet, row: r.row, suggest: r.suggest || '', suggestWhy: r.suggestWhy || '' };
    if (AREA_KEYS.includes(a)) state.entries.push({ ...base, area: a, fromAssign: true, on: true });
    else state.ignored.push({ ...base, kind: 'area', userChoice: true, areaRaw: '넣지 않기로 함' });
  }
  const assignedRows = (src) => [...state.ignored.filter((g) => g.srcId === src.id && g.userChoice), ...state.entries.filter((e) => e.srcId === src.id && e.fromAssign)];

  async function loadFiles(files) {
    const dirtyBefore = isDirty();
    state.exportNotes = [];
    toast(`파일 ${files.length}개 불러오는 중…`, false, true);
    // 1) 모든 파일을 한꺼번에 메모리로 가져온 뒤, 하나씩 해석한다
    const bufs = await Promise.all(files.map((f) => f.arrayBuffer().catch((e) => e)));
    const loaded = [];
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
        loaded.push({ f, parsed, old: state.sources.find((s) => s.fileName === f.name) });
      } catch (err) {
        state.fileIssues.push({ level: 'err', file: f.name, msg: `${f.name}: 읽지 못했습니다 (${err.message})` });
      }
    }

    // 2) 영역 정보가 없는 행은 넣기 전에 사용자에게 어디로 넣을지 먼저 묻는다
    const ask = [];
    for (const L of loaded) {
      L.keep = L.old ? L.old.assign : {}; // 같은 파일을 다시 놓으면 전에 고른 것을 유지
      const bySheet = {};
      for (const e of L.parsed.entries.filter(lacksArea)) (bySheet[e.sheet] = bySheet[e.sheet] || []).push(e);
      L.groups = Object.entries(bySheet).filter(([sheet]) => !L.keep[sheet]).map(([sheet, rows]) => {
        const hint = rows.find((r) => r.suggest);
        return { id: L.f.name + '\u0000' + sheet, sheet, count: rows.length, sample: sampleOf(rows[0]), suggest: hint ? hint.suggest : '', why: hint ? hint.suggestWhy : '', value: '' };
      });
      if (L.groups.length) ask.push({ label: L.f.name, groups: L.groups });
    }
    let picked = {};
    if (ask.length) {
      toast('어디에 넣을지 먼저 정해 주세요', false, true);
      picked = await askAssign(ask, { title: '어디에 넣을까요?', note: '이 파일에는 자율·진로를 알려 주는 기재영역 칸의 값이 없습니다. 임의로 나누지 않고, 선택하신 대로만 넣습니다.' });
      if (!picked) for (const L of loaded) if (L.groups.length) L.cancelled = true;
    }

    // 3) 확정한 내용을 화면 자료에 넣는다
    let done = 0;
    for (const L of loaded) {
      const f = L.f, parsed = L.parsed;
      if (L.cancelled) { state.fileIssues.push({ level: 'warn', file: f.name, msg: `${f.name}: 어디에 넣을지 정하지 않아 불러오지 않았습니다.` }); continue; }
      if (L.old) removeSource(L.old.id, true);
      const assign = { ...L.keep };
      for (const g of L.groups) assign[g.sheet] = picked[g.id];
      const src = { id: ++state.seq, fileName: f.name, label: f.name.replace(/\.[^.]+$/, ''), assign };
      state.sources.push(src);
      for (const e of parsed.entries) {
        const row = { id: ++state.seq, num: e.num, name: e.name, ck: classKey(e), text: e.text, sheet: e.sheet, row: e.row, suggest: e.suggest, suggestWhy: e.suggestWhy };
        if (e.area) state.entries.push({ ...row, srcId: src.id, area: e.area, on: true });
        else if (lacksArea(e)) placeRow(src, row);
        else state.ignored.push({ ...row, srcId: src.id, kind: 'area', areaRaw: e.areaRaw });
      }
      for (const g of parsed.skipped) state.ignored.push({ id: ++state.seq, srcId: src.id, kind: 'noNum', sheet: g.sheet, row: g.row, num: null, name: g.name, ck: classKey(g), areaRaw: g.areaRaw, text: g.text });
      for (const w of parsed.warnings) state.fileIssues.push({ level: 'err', file: f.name, srcId: src.id, msg: `${f.name}: ${w}` });
      if (!parsed.entries.length && !parsed.skipped.length) state.fileIssues.push({ level: 'warn', file: f.name, srcId: src.id, msg: `${f.name}: 내용이 적힌 행이 없습니다. (빈 양식이거나 내용 칸이 비어 있음)` });
      done++;
    }
    const cs = classes();
    if (!cs.includes(state.cls)) state.cls = cs[0] || '';
    if (state.filesOpen == null) state.filesOpen = state.sources.length <= 5;
    render();
    if (!dirtyBefore) rebase(); // 방금 불러온 상태가 기준. 이후 고친 것만 '저장하지 않은 변경'으로 본다
    const bad = state.fileIssues.filter((i) => i.level === 'err').length;
    toast(`파일 ${done}/${files.length}개를 읽었습니다 · 활동 ${state.entries.length}건` + (bad ? ` · 확인 필요 ${bad}건` : ''), bad > 0);
  }

  /** 나중에 분류를 바꾸고 싶을 때: 같은 창을 현재 선택값이 채워진 채로 다시 연다 */
  async function editAssign(src) {
    const rows = assignedRows(src);
    const bySheet = {};
    for (const r of rows) (bySheet[r.sheet] = bySheet[r.sheet] || []).push(r);
    const groups = Object.entries(bySheet).map(([sheet, rs]) => ({ id: sheet, sheet, count: rs.length, sample: sampleOf(rs[0]), suggest: '', why: '', value: AREA_KEYS.includes(src.assign[sheet]) ? src.assign[sheet] : 'skip' }));
    const res = await askAssign([{ label: src.fileName, groups }], { title: '분류 바꾸기', note: '시트별로 어디에 넣을지 다시 정할 수 있습니다. 카드에서 고친 글은 그대로 옮겨집니다.' });
    if (!res) return;
    for (const g of groups) src.assign[g.sheet] = res[g.id];
    state.entries = state.entries.filter((e) => !rows.includes(e));
    state.ignored = state.ignored.filter((g) => !rows.includes(g));
    rows.forEach((r) => placeRow(src, r));
    state.exportNotes = [];
    render();
  }

  // ---------- 동글동글한 선택 버튼(알약) ----------
  /** options: ['자율','진로','skip'...]. 현재 값은 강조하고, 누르면 onPick(값) */
  function pills(options, value, onPick) {
    return h('span', { class: 'pills', role: 'group' }, options.map((o) =>
      h('button', { type: 'button', class: o === value ? 'on' : '', 'aria-pressed': o === value ? 'true' : 'false', onclick: () => onPick(o) }, o === 'skip' ? '넣지 않기' : o)));
  }

  /** 영역을 사용자가 정하는 창. files:[{label, groups:[{id,sheet,count,sample,suggest,why,value}]}] → {그룹id: 값} 또는 취소(null) */
  function askAssign(files, opts) {
    return new Promise((resolve) => {
      const choice = {};
      files.forEach((f) => f.groups.forEach((g) => { if (g.value) choice[g.id] = g.value; }));
      const okBtn = h('button', { class: 'pri', type: 'button' }, '이대로 넣기');
      const hint = h('span', { class: 'dhint' });
      const sync = () => {
        const left = files.reduce((n, f) => n + f.groups.filter((g) => !choice[g.id]).length, 0);
        okBtn.disabled = left > 0;
        hint.textContent = left ? `아직 고르지 않은 시트 ${left}개` : '모두 골랐어요';
      };
      const body = files.map((f) => h('div', { class: 'dfile' }, h('div', { class: 'dname' }, f.label), f.groups.map((g) => {
        const holder = h('span');
        const draw = () => holder.replaceChildren(pills([...AREA_KEYS, 'skip'], choice[g.id], (v) => { choice[g.id] = v; draw(); sync(); }));
        draw();
        return h('div', { class: 'dgroup' },
          h('div', { class: 'dinfo' },
            h('b', {}, `'${g.sheet}' 시트`), ` · ${g.count}건`,
            h('div', { class: 'sample' }, `예) ${g.sample}`),
            g.suggest ? h('div', { class: 'dsug' }, `참고: ${g.why}에 '${g.suggest}'이(가) 들어 있어요 (미리 선택하지는 않았어요)`) : null),
          holder);
      })));
      const close = (v) => { document.removeEventListener('keydown', onKey); ov.remove(); resolve(v); };
      const onKey = (ev) => { if (ev.key === 'Escape') close(null); };
      okBtn.addEventListener('click', () => close({ ...choice }));
      const ov = h('div', { id: 'dlg', role: 'dialog', 'aria-modal': 'true', 'aria-label': opts.title },
        h('div', { class: 'dbox block' },
          h('h2', {}, opts.title), h('p', {}, opts.note),
          h('div', { class: 'dbody' }, body),
          h('div', { class: 'dfoot' }, hint, h('button', { type: 'button', onclick: () => close(null) }, '취소'), okBtn)));
      document.addEventListener('keydown', onKey);
      document.body.append(ov);
      sync();
    });
  }

  // ---------- 임시저장 / 불러오기 ----------
  const allCks = () => [...new Set([...state.entries, ...state.ignored].map((x) => x.ck))];
  const sigOf = (ck) => JSON.stringify(makeSave(state, ck, ''));
  const rebase = () => { for (const ck of allCks()) state.savedSig[ck] = sigOf(ck); };
  /** 저장하거나 불러온 뒤로 고친 내용이 있는가 */
  function isDirty() {
    return allCks().some((ck) => state.savedSig[ck] !== sigOf(ck));
  }
  const classLabel = (ck) => (ck ? ck.replace('-', '학년 ') + '반' : '전체');
  const stamp = () => { const d = new Date(), p = (n) => String(n).padStart(2, '0'); return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}`; };

  function saveWork() {
    const ck = state.cls;
    const data = makeSave(state, ck, new Date().toISOString());
    const name = `임시저장_${ck ? ck.replace('-', '학년') + '반' : '전체'}_${stamp()}.json`;
    const url = URL.createObjectURL(new Blob([JSON.stringify(data)], { type: 'application/json' }));
    const a = h('a', { href: url, download: name }); document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    state.savedSig[ck] = sigOf(ck);
    toast(`${classLabel(ck)} 임시저장 파일을 받았어요 (활동 ${data.entries.length}건). 학생 이름과 내용이 들어 있으니 보관에 주의하세요.`);
  }

  /** 임시저장 파일을 놓으면 그 반의 작업이 저장했던 모습 그대로 돌아온다 */
  async function loadSaveFile(f) {
    let data;
    try { data = JSON.parse(await f.text()); } catch (e) { toast(`'${f.name}'은(는) 임시저장 파일이 아니라서 읽지 못했어요`, true); return; }
    if (!data || data.app !== '생기부취합기') { toast(`'${f.name}'은(는) 이 앱의 임시저장 파일이 아니에요`, true); return; }
    const ck = data.cls || '';
    const exists = [...state.entries, ...state.ignored].some((x) => x.ck === ck);
    if (exists && !confirm(`이미 불러온 ${classLabel(ck)} 내용이 있어요.\n저장해 둔 내용으로 바꿀까요?\n(지금 고친 내용은 사라집니다)`)) return;
    try {
      const r = applySave(state, data);
      state.tab = OVERVIEW; state.exportNotes = [];
      if (state.filesOpen == null) state.filesOpen = state.sources.length <= 5;
      render();
      state.savedSig[r.cls] = sigOf(r.cls);
      const when = data.savedAt ? new Date(data.savedAt).toLocaleString('ko-KR') : '';
      toast(`${classLabel(r.cls)} 임시저장을 불러왔어요 · 활동 ${r.entries}건${when ? ' · 저장 ' + when : ''}`);
    } catch (e) { toast(`임시저장 파일을 읽지 못했어요: ${e.message}`, true); }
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
      const skippedByUser = ig.filter((g) => g.userChoice).length;
      const other = ig.length - noNum - skippedByUser;
      const issue = state.fileIssues.filter((i) => i.srcId === s.id);
      return h('div', { class: 'frow' },
        h('input', { value: s.label, 'aria-label': '활동명', title: '활동명 (참여현황 시트에 쓰입니다)', oninput: (ev) => { s.label = ev.target.value; } }),
        h('span', { class: 'fn', title: s.fileName }, s.fileName),
        h('span', { class: 'c' }, `${mine.filter((e) => e.area === '자율').length}건`),
        h('span', { class: 'c' }, `${mine.filter((e) => e.area === '진로').length}건`),
        assignedRows(s).length ? h('button', { type: 'button', class: 'pillbtn', title: '영역 정보가 없던 시트의 분류를 다시 정합니다', onclick: () => editAssign(s) }, '분류 바꾸기') : h('span', { class: 'dash' }, '—'),
        h('span', {},
          skippedByUser ? h('span', { class: 'badge warn' }, `넣지않음 ${skippedByUser}`) : null,
          noNum ? h('span', { class: 'badge err' }, `번호없음 ${noNum}`) : null,
          other ? h('span', { class: 'badge warn' }, `무시 ${other}`) : null,
          issue.length ? h('span', { class: 'badge err' }, '확인') : null,
          !skippedByUser && !noNum && !other && !issue.length ? h('span', { class: 'badge ok' }, '정상') : null),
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
      parts.push(h('span', { class: 'legend' }, h('span', {}, h('i', { style: 'background:#fbd5d2;border-bottom:3px double #C62828' }), '깨질 수 있는 문자')));
      parts.push(h('span', {}, '⠿ 를 끌어 순서를 바꾸고, 체크를 풀면 합치기에서 빠집니다. 글은 바로 고칠 수 있습니다.'));
    }
    $('bar').replaceChildren(...parts);
  }

  function renderList() {
    $('list').replaceChildren(state.tab === OVERVIEW ? overview() : h('div', {}, A.nums.map((n) => studentRow(n))));
  }

  // 학생별 점검표: 모든 학생을 한눈에, 문제는 빠짐없이
  /** 고치는 탭(자율/진로)으로 가서 그 학생, 문제가 있는 카드로 이동하고 잠깐 깜빡여 알려 준다 */
  function goto(area, num, kind) {
    state.tab = area; render();
    const row = document.getElementById('stu-' + num);
    if (!row) return;
    const bad = kind === 'sus' ? row.querySelector('mark.sus') : null;
    const target = (bad && bad.closest('.card')) || row;
    target.scrollIntoView({ block: 'center' });
    target.classList.remove('pulse'); void target.offsetWidth; target.classList.add('pulse');
    setTimeout(() => target.classList.remove('pulse'), 2000);
  }

  /** 이름이 다를 때 어느 이름으로 넣을지 고르는 상자 (후보는 어느 파일에 적혀 있었는지와 함께 보여 준다) */
  function nameFixer(num) {
    const cands = nameCands(num);
    const key = nameKey(num);
    const chosen = state.nameChoice[key] || '';
    if (cands.length < 2 && !chosen) return null;
    // 확정했으면 선택창은 숨기고 한 줄만 보여 준다. '다시 선택'을 누르면 선택창이 다시 열린다
    if (chosen && !state.nameOpen[key]) {
      return h('div', { class: 'namedone' },
        h('span', {}, `✓ 이름 확정: `), h('b', {}, chosen),
        h('button', { type: 'button', class: 'pillbtn', onclick: () => { state.nameOpen[key] = true; render(); } }, '다시 선택'));
    }
    const pick = (name) => { state.nameChoice[key] = name; delete state.nameOpen[key]; render(); };
    const input = h('input', { class: 'nf-in', placeholder: '다른 이름을 직접 입력', 'aria-label': '직접 입력할 이름', onkeydown: (ev) => { if (ev.key === 'Enter' && input.value.trim()) pick(input.value.trim()); } });
    return h('div', { class: 'namefix' },
      h('div', { class: 'nf-title' }, chosen ? `지금 확정된 이름: ${chosen} — 바꿀 이름을 고르세요` : '이름이 서로 달라요. 어느 이름으로 넣을까요?'),
      h('div', { class: 'nf-opts' }, cands.map((c) =>
        h('button', { type: 'button', class: 'nf-opt' + (chosen === c.name ? ' on' : ''), onclick: () => pick(c.name), title: `${c.n}건` },
          h('b', {}, c.name), h('small', {}, [...c.files].join(', '))))),
      h('div', { class: 'nf-custom' }, input, h('button', { type: 'button', class: 'pillbtn', onclick: () => { if (input.value.trim()) pick(input.value.trim()); } }, '이 이름으로'),
        chosen ? h('button', { type: 'button', class: 'pillbtn', onclick: () => { delete state.nameOpen[key]; render(); } }, '닫기') : null));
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
        return h('button', { class: 'acell', onclick: () => goto(a.key, n) }, h('b', {}, `${x.used}건`), ` · ${x.bytes.toLocaleString()} / ${x.limit.toLocaleString()}B`);
      });
      const issueEls = s.issues.length
        ? s.issues.map((i) => i.details
          ? h('details', {}, h('summary', {}, h('span', { class: 'badge ' + i.level }, i.msg)), i.details.map((d) => h('div', {}, d)))
          : i.area
            // 어느 영역의 문제인지 알면, 눌러서 바로 고치는 탭의 그 카드로 이동
            ? h('button', { type: 'button', class: 'badge link ' + i.level, title: `눌러서 ${i.area} 탭에서 고치기`, onclick: () => goto(i.area, n, i.kind) }, `${i.msg} ›`)
            : h('span', { class: 'badge ' + i.level }, i.msg))
        : [h('span', { class: 'badge ok' }, '이상 없음')];
      issueEls.push(nameFixer(n));
      rows.push(h('div', { class: 'orow' + (s.err ? ' has-err' : '') },
        h('div', { class: 'who' }, h('b', {}, `${n}번`), h('span', { class: s.issues.some((i) => i.kind === 'name') ? 'bad' : '' }, s.name || '이름 없음')), ...cells, h('div', {}, issueEls.filter(Boolean))));
    }
    if (!shown) rows.push(h('div', { class: 'orow' }, h('span', { class: 'badge ok' }, '점검이 필요한 학생이 없습니다.')));
    return h('div', { class: 'ov block' }, rows);
  }

  function studentRow(num) {
    const area = state.tab;
    const list = cellEntries(area, num);
    const limit = state.limits[area];
    const sum = h('div', { class: 'sum' });
    const paints = []; // 이 학생 카드들의 빨간 표시를 함께 다시 그린다(앞 글이 바뀌면 뒤 글의 초과 구간도 달라짐)
    const conflict = A.info[num].issues.some((i) => i.kind === 'name');
    const chosenName = state.nameChoice[nameKey(num)] || '';
    const refresh = () => {
      paints.forEach((fn) => fn());
      const text = textOf(list); const bytes = neisBytes(text); const rest = limit - bytes;
      const sus = suspectChars(text);
      const pct = Math.min(100, (bytes / limit) * 100);
      sum.replaceChildren(...[
        h('div', { class: 'big' }, `${bytes.toLocaleString()}`, h('small', {}, ` / ${limit.toLocaleString()}`)),
        h('div', { class: 'meter' }, h('i', { style: `width:${pct}%` })),
        h('div', { class: 'st' }, text ? (rest < 0 ? `기준보다 ${-rest}바이트 많음 (한글 약 ${Math.ceil(-rest / 3)}자)` : `${rest}바이트 남음 (한글 약 ${Math.floor(rest / 3)}자)`) : '내용 없음'),
        sus.length ? h('div', { class: 'badges' }, h('span', { class: 'badge err' }, `⚠ 깨질 수 있는 문자 ${sus.join(' ')} → 빨간 글자를 고쳐 주세요`)) : null,
        text ? h('button', { onclick: async (ev) => { await navigator.clipboard.writeText(text).catch(() => {}); ev.target.textContent = '복사됨 ✓'; setTimeout(() => (ev.target.textContent = '내용 복사'), 1200); } }, '내용 복사') : null].filter(Boolean));
      renderFooter();
    };

    // 이 학생·영역의 구조적 문제(바이트·특수문자는 오른쪽에서 실시간 표시)
    const issues = A.info[num].issues.filter((i) => (i.area === area || i.area == null) && i.kind !== 'over' && i.kind !== 'sus');
    const acts = h('div', { class: 'acts' },
      list.length ? list.map((e) => card(e, refresh, { list, limit, conflict, chosenName, paints })) : h('div', { class: 'empty' }, '활동 없음'),
      issues.length ? h('div', {}, issues.map((i) => h('span', { class: 'badge ' + i.level, title: (i.details || []).join('\n') }, i.msg))) : null,
      nameFixer(num),
      h('button', { class: 'add', onclick: () => { state.entries.push({ id: ++state.seq, srcId: null, num, name: '', ck: state.cls, area, text: '', on: true, sheet: '', row: 0 }); render(); } }, '+ 직접 입력'));

    const row = h('div', { class: 'stu block', id: 'stu-' + num },
      h('div', { class: 'who' }, h('div', { class: 'num' }, `${num}번`), h('span', { class: conflict ? 'bad' : '' }, nameOf(num) || '이름 없음'), conflict ? h('span', { class: 'badge err' }, '이름 다름') : null),
      acts, sum);
    refresh();
    return row;
  }

  const esc = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  function card(e, refresh, ctx) {
    const ta = h('textarea', { rows: 2, spellcheck: 'false' });
    ta.value = e.text;
    const back = h('div', { class: 'ta-back', 'aria-hidden': 'true' });
    const by = h('span', { class: 'by' });
    const nameTag = !e.name ? null
      : ctx.conflict ? h('span', { class: 'tag bad', title: '이 파일에 적힌 이름이 같은 번호의 다른 파일과 다릅니다' }, `이름 다름: ${e.name}`)
      : ctx.chosenName && e.name !== ctx.chosenName ? h('span', { class: 'tag', title: `내보낼 이름은 '${ctx.chosenName}'로 확정했습니다` }, `파일 속 이름: ${e.name}`)
      : null;
    const autosize = () => { ta.style.height = 'auto'; ta.style.height = Math.max(60, ta.scrollHeight + 3) + 'px'; };
    // 문제 글자를 빨간색으로: 깨질 수 있는 문자(진한 빨강 밑줄), 기준 바이트를 넘는 구간(더 진한 빨강)
    const paint = () => {
      by.textContent = `${neisBytes(e.text)}바이트`;
      const segs = e.on ? markSegments(e.text, 0, 0) : [{ t: e.text, sus: false, over: false }];
      back.innerHTML = segs.map((g) => (g.sus ? `<mark class="sus">${esc(g.t)}</mark>` : esc(g.t))).join('') + '​';
      const bad = segs.some((g) => g.sus);
      el.classList.toggle('flag', bad || !!(nameTag && ctx.conflict));
    };
    ta.addEventListener('input', () => { e.text = ta.value; autosize(); refresh(); });
    ctx.paints.push(paint);
    const el = h('div', { class: 'card' + (e.on ? '' : ' off'), 'data-id': e.id },
      h('div', { class: 'top' },
        h('span', { class: 'grip', title: '끌어서 순서 바꾸기', onmousedown: () => { el.draggable = true; } }, '⠿'),
        h('input', { type: 'checkbox', checked: e.on, title: '합치기에 포함', 'aria-label': '합치기에 포함', onchange: (ev) => { e.on = ev.target.checked; el.classList.toggle('off', !e.on); refresh(); } }),
        h('span', { class: 'tag' }, srcLabel(e.srcId)),
        nameTag,
        e.row ? h('span', {}, `${e.sheet} ${e.row}행`) : null,
        pills(AREA_KEYS, e.area, (v) => { if (v !== e.area) { e.area = v; render(); } }),
        e.srcId == null ? h('button', { class: 'x', title: '삭제', onclick: () => { state.entries = state.entries.filter((x) => x !== e); render(); } }, '✕') : null,
        by),
      h('div', { class: 'ta-wrap' }, back, ta));
    requestAnimationFrame(() => { autosize(); paint(); }); // 화면에 붙은 뒤 높이를 맞춘다
    paint();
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
    $('saveBtn').disabled = !state.entries.length && !state.ignored.length;
    if (!state.sources.length) { $('msg').textContent = '아직 불러온 파일이 없습니다.'; btn.disabled = true; return; }
    const a = analyze();
    const sorted = state.entries.filter((e) => inClass(e) && e.on && e.text.trim()).length;
    const cl = state.cls ? `${state.cls.replace('-', '학년 ')}반 · ` : '';
    $('msg').textContent = `${cl}파일 ${state.sources.length}개 · 내보낼 활동 ${sorted}건` + (a.err ? ` · 오류 ${a.err}` : '') + (a.warn ? ` · 확인 ${a.warn}` : '') + (!a.err && !a.warn ? ' · 이상 없음' : '');
    $('msg').style.color = a.err ? 'var(--bad)' : '';
    btn.disabled = !sorted;
  }

  async function doExport() {
    const a = analyze();
    if (a.err) {
      const lines = [];
      for (const n of a.nums) for (const i of a.info[n].issues) if (i.level === 'err') lines.push(`${n}번 ${a.info[n].name || ''} - ${i.msg}`);
      for (const g of a.unattached) lines.push(`연결 못한 행 - ${g.detail}`);
      state.fileIssues.filter((i) => i.level === 'err').forEach((i) => lines.push(i.msg));
      if (!confirm(`고쳐야 하는 곳(내용이 빠지거나, 이름이 다르거나, 깨질 문자)이 ${a.err}건 있습니다.\n\n${lines.slice(0, 8).join('\n')}${lines.length > 8 ? `\n… 외 ${lines.length - 8}건` : ''}\n\n그래도 내보낼까요? (취소하면 '학생별' 탭에서 확인할 수 있습니다)`)) { state.tab = OVERVIEW; state.onlyIssues = true; render(); return; }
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

  // ---------- 부서별 양식 내려받기 ----------
  function download(name, b64) {
    const url = URL.createObjectURL(new Blob([b64ToBuf(b64)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = h('a', { href: url, download: name }); document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }
  function buildForms() {
    const main = (window.DEPT_FORMS || [])[0]; // 기본 '부서별 양식' 하나만 제공
    if (!main) return;
    $('forms').replaceChildren(
      h('span', {}, '부서에 보낼 양식이 필요하세요?'),
      h('button', { type: 'button', class: 'dl', title: main.name, onclick: () => download(main.name, main.b64) }, '⬇ 부서별 양식 내려받기'));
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
  $('saveBtn').addEventListener('click', saveWork);
  // 저장하지 않고 닫으려 하면 한 번 더 묻는다
  window.addEventListener('beforeunload', (ev) => { if (isDirty()) { ev.preventDefault(); ev.returnValue = ''; } });
  $('tplBtn').addEventListener('click', () => $('tplFile').click());
  $('tplFile').addEventListener('change', async (ev) => {
    const f = ev.target.files[0]; ev.target.value = '';
    if (!f) return;
    state.template = await f.arrayBuffer(); state.templateName = f.name;
    await refreshRoster();
    $('msg').textContent = `내보내기 양식을 '${f.name}'(으)로 바꿨습니다.`;
  });

  const toTop = $('toTop');
  window.addEventListener('scroll', () => toTop.classList.toggle('show', window.scrollY > 300), { passive: true });
  toTop.addEventListener('click', () => window.scrollTo({ top: 0, behavior: 'smooth' }));
  buildScene();
  buildForms();
  $('dropIcon').replaceChildren(cube('blue', 58));
  document.querySelectorAll('.step').forEach((el) => el.prepend(stepBadge(el.dataset.n)));
  render();
  refreshRoster();
  window.__state = state; window.__A = () => A; window.__isDirty = isDirty; // 점검용
})();
