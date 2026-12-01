/* 생기부 취합기 - 화면. 핵심 계산은 core.js, 여기서는 상태와 DOM만 다룬다. */
(function () {
  'use strict';
  const { AREAS, neisBytes, suspectChars, parseActivityWorkbook, classKey, joinTexts, exportWorkbook } = Core;
  const MIN_ROWS = 26; // 양식의 기본 학생 수

  const state = {
    sources: [],     // {id, fileName, label}
    entries: [],     // {id, srcId, num, name, ck, area, areaRaw, text, on}
    tab: AREAS[0].key,
    cls: '',
    limits: Object.fromEntries(AREAS.map((a) => [a.key, a.limit])),
    template: b64ToBuf(window.TEMPLATE_B64),
    templateName: window.TEMPLATE_NAME,
    notes: [],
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
    for (const kid of kids.flat()) if (kid != null && kid !== false) el.append(kid.nodeType ? kid : document.createTextNode(kid));
    return el;
  }
  const visible = (e) => e.ck === '' || e.ck === state.cls;
  const areaOf = (e) => e.area;
  const classes = () => [...new Set(state.entries.map((e) => e.ck).filter(Boolean))].sort();

  function cellEntries(area, num) {
    return state.entries.filter((e) => visible(e) && areaOf(e) === area && e.num === num);
  }
  const textOf = (list) => joinTexts(list.filter((e) => e.on).map((e) => e.text));
  function studentNums() {
    const max = Math.max(MIN_ROWS, ...state.entries.filter(visible).map((e) => e.num));
    return Array.from({ length: max }, (_, i) => i + 1);
  }
  function nameOf(num) {
    const e = state.entries.find((x) => visible(x) && x.num === num && x.name);
    return e ? e.name : '';
  }

  // ---------- 파일 읽기 ----------
  async function addFiles(files) {
    for (const f of files) {
      if (!/\.(xlsx|xls|csv)$/i.test(f.name)) { state.notes.push(`'${f.name}'은(는) 엑셀 파일이 아니라 건너뜀`); continue; }
      try {
        const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
        const parsed = parseActivityWorkbook(wb, XLSX);
        const warnings = parsed.warnings;
        // 자율·진로만 사용. 나머지 영역은 무시
        const entries = parsed.entries.filter((e) => e.area);
        const skipped = parsed.entries.length - entries.length;
        if (skipped) state.notes.push(`${f.name}: 자율·진로가 아닌 ${skipped}건은 무시했습니다.`);
        // 같은 파일을 다시 놓으면 교체
        const old = state.sources.find((s) => s.fileName === f.name);
        if (old) removeSource(old.id, true);
        const src = { id: ++state.seq, fileName: f.name, label: f.name.replace(/\.[^.]+$/, '') };
        state.sources.push(src);
        for (const e of entries) {
          state.entries.push({ id: ++state.seq, srcId: src.id, num: e.num, name: e.name, ck: classKey(e), area: e.area, areaRaw: e.areaRaw, text: e.text, on: true });
        }
        warnings.forEach((w) => state.notes.push(`${f.name}: ${w}`));
        if (!entries.length) state.notes.push(`${f.name}: 내용이 적힌 행이 없습니다.`);
      } catch (err) {
        state.notes.push(`${f.name}: 읽지 못했습니다 (${err.message})`);
      }
    }
    const cs = classes();
    if (!cs.includes(state.cls)) state.cls = cs[0] || '';
    const counts = (a) => state.entries.filter((e) => visible(e) && areaOf(e) === a).length;
    if (!counts(state.tab)) state.tab = AREAS.map((a) => a.key).find((a) => counts(a)) || state.tab;
    render();
  }

  function removeSource(id, silent) {
    state.sources = state.sources.filter((s) => s.id !== id);
    state.entries = state.entries.filter((e) => e.srcId !== id);
    if (!silent) render();
  }

  // ---------- 화면 ----------
  function render() {
    renderSources(); renderNotes();
    $('work').hidden = !state.entries.length;
    if (state.entries.length) { renderTabs(); renderBar(); renderList(); }
    renderFooter();
  }

  function renderSources() {
    $('sources').replaceChildren(...state.sources.map((s) => {
      const n = state.entries.filter((e) => e.srcId === s.id).length;
      return h('div', { class: 'src' },
        h('input', { value: s.label, 'aria-label': '활동명', title: '활동명 (참여현황 시트에 쓰입니다)', oninput: (ev) => { s.label = ev.target.value; } }),
        h('span', { class: 'fn' }, s.fileName),
        h('span', { class: 'cnt' }, `${n}건`),
        h('button', { class: 'x', title: '이 파일 빼기', onclick: () => removeSource(s.id) }, '✕'));
    }));
  }

  function renderNotes() {
    const list = [...state.notes];
    $('notes').replaceChildren(...(list.length ? [h('div', { class: 'notes' }, h('b', {}, '확인해 주세요'), h('ul', {}, list.map((t) => h('li', {}, t))))] : []));
  }

  function renderTabs() {
    const names = AREAS.map((a) => a.key);
    $('tabs').replaceChildren(...names.map((a) => {
      const n = new Set(state.entries.filter((e) => visible(e) && areaOf(e) === a).map((e) => e.num)).size;
      return h('button', { class: 'tab' + (a === state.tab ? ' on' : ''), onclick: () => { state.tab = a; render(); } }, a, h('span', { class: 'n' }, n ? `${n}명` : ''));
    }));
  }

  function renderBar() {
    const parts = [];
    const cs = classes();
    if (cs.length > 1) {
      parts.push(h('label', {}, '학급',
        h('select', { onchange: (ev) => { state.cls = ev.target.value; render(); } }, cs.map((c) => h('option', { value: c, selected: c === state.cls }, c.replace('-', '학년 ') + '반')))));
    }
    parts.push(h('label', {}, '기준 바이트',
      h('input', { type: 'number', min: 100, step: 50, value: state.limits[state.tab], onchange: (ev) => { state.limits[state.tab] = Math.max(1, +ev.target.value || 1500); render(); } })));
    parts.push(h('span', {}, '카드 왼쪽 ⠿ 를 끌어 순서를 바꾸고, 체크를 풀면 합치기에서 빠집니다. 글은 바로 고칠 수 있습니다.'));
    $('bar').replaceChildren(...parts);
  }

  function renderList() {
    const rows = [];
    for (const num of studentNums()) {
      const list = cellEntries(state.tab, num);
      rows.push(studentRow(num, list));
    }
    $('list').replaceChildren(...rows);
  }

  function studentRow(num, list) {
    const limit = state.limits[state.tab];
    const sum = h('div', { class: 'sum' });
    const refresh = () => {
      const text = textOf(list); const bytes = neisBytes(text); const rest = limit - bytes;
      const sus = suspectChars(text);
      const pct = Math.min(100, (bytes / limit) * 100);
      sum.classList.toggle('over', rest < 0);
      const kids = [
        h('div', { class: 'big' }, `${bytes.toLocaleString()}`, h('small', { style: 'font-weight:400;color:#6b7280' }, ` / ${limit.toLocaleString()}`)),
        h('div', { class: 'meter' }, h('i', { class: rest < 0 ? 'bad' : rest < limit * 0.05 ? 'warn' : '', style: `width:${pct}%` })),
        h('div', { class: 'st' + (rest < 0 ? ' bad' : '') }, text ? (rest < 0 ? `${-rest}바이트 초과 (한글 약 ${Math.ceil(-rest / 3)}자 줄이기)` : `${rest}바이트 남음 (한글 약 ${Math.floor(rest / 3)}자)`) : '내용 없음'),
        sus.length ? h('div', { class: 'sus' }, `⚠ 나이스에서 깨질 수 있는 문자: ${sus.join(' ')}`) : null,
        text ? h('button', { onclick: async (ev) => { await navigator.clipboard.writeText(text).catch(() => {}); ev.target.textContent = '복사됨 ✓'; setTimeout(() => (ev.target.textContent = '내용 복사'), 1200); } }, '내용 복사') : null,
      ];
      sum.replaceChildren(...kids.filter(Boolean));
      renderFooter();
    };

    const acts = h('div', { class: 'acts' },
      list.length ? list.map((e) => card(e, refresh)) : h('div', { class: 'empty' }, '활동 없음'),
      h('button', { class: 'add', onclick: () => { state.entries.push({ id: ++state.seq, srcId: null, num, name: '', ck: state.cls, area: state.tab, areaRaw: '', text: '', on: true }); render(); } }, '+ 직접 입력'));

    const row = h('div', { class: 'stu' },
      h('div', { class: 'who' }, h('b', {}, `${num}번`), h('span', {}, nameOf(num) || '이름 없음')),
      acts, sum);
    refresh();
    return row;
  }

  function card(e, refresh) {
    const src = state.sources.find((s) => s.id === e.srcId);
    const ta = h('textarea', { rows: Math.min(8, Math.max(2, Math.ceil(e.text.length / 38))), spellcheck: 'false' });
    ta.value = e.text;
    const by = h('span', { class: 'by' });
    const setBy = () => { by.textContent = `${neisBytes(e.text)}바이트`; };
    setBy();
    ta.addEventListener('input', () => { e.text = ta.value; setBy(); refresh(); });
    const el = h('div', { class: 'card' + (e.on ? '' : ' off'), 'data-id': e.id },
      h('div', { class: 'top' },
        h('span', { class: 'grip', title: '끌어서 순서 바꾸기', onmousedown: () => { el.draggable = true; } }, '⠿'),
        h('input', { type: 'checkbox', checked: e.on, title: '합치기에 포함', onchange: (ev) => { e.on = ev.target.checked; el.classList.toggle('off', !e.on); refresh(); } }),
        h('span', { class: 'tag' }, src ? src.label : '직접 입력'),
        h('select', { title: '영역 옮기기', onchange: (ev) => { e.area = ev.target.value; render(); } },
          AREAS.map((a) => a.key).map((a) => h('option', { value: a, selected: a === areaOf(e) }, a))),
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
      if (!from || from === e || from.num !== e.num || areaOf(from) !== areaOf(e)) { el.classList.remove('dragover'); return; }
      state.entries.splice(state.entries.indexOf(from), 1);
      state.entries.splice(state.entries.indexOf(e), 0, from);
      render();
    });
    return el;
  }

  // ---------- 내보내기 ----------
  function overCount() {
    let n = 0;
    for (const a of AREAS) for (const num of studentNums()) if (neisBytes(textOf(cellEntries(a.key, num))) > state.limits[a.key]) n++;
    return n;
  }

  function renderFooter() {
    const btn = $('export');
    if (!state.entries.length) { $('msg').textContent = '아직 불러온 파일이 없습니다.'; btn.disabled = true; return; }
    const sorted = state.entries.filter((e) => visible(e) && e.area && e.on && e.text.trim()).length;
    const over = overCount();
    const cl = state.cls ? `${state.cls.replace('-', '학년 ')}반 · ` : '';
    $('msg').textContent = `${cl}파일 ${state.sources.length}개 · 내보낼 활동 ${sorted}건` + (over ? ` · 기준 초과 ${over}곳` : '');
    $('msg').style.color = over ? 'var(--bad)' : '';
    btn.disabled = !sorted;
  }

  async function doExport() {
    const over = overCount();
    if (over && !confirm(`기준 바이트를 넘은 칸이 ${over}곳 있습니다. 그래도 내보낼까요?`)) return;
    const data = { areas: {}, names: {}, status: {} };
    for (const num of studentNums()) { const n = nameOf(num); if (n) data.names[num] = n; }
    for (const a of AREAS) {
      data.areas[a.key] = {};
      for (const num of studentNums()) {
        const list = cellEntries(a.key, num);
        const t = textOf(list);
        if (t) data.areas[a.key][num] = t;
        if (t && (a.key === '자율' || a.key === '진로')) {
          const labels = [...new Set(list.filter((e) => e.on && e.text.trim() && e.srcId != null).map((e) => state.sources.find((s) => s.id === e.srcId).label.trim()).filter(Boolean))];
          if (labels.length) (data.status[a.key] = data.status[a.key] || {})[num] = labels.join(', ');
        }
      }
    }
    try {
      const { bytes, warnings } = await exportWorkbook(JSZip, state.template, data);
      const base = state.templateName.replace(/\.xlsx$/i, '');
      const name = `${base}${state.cls ? '_' + state.cls : ''}.xlsx`;
      const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const a = h('a', { href: url, download: name }); document.body.append(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      state.notes = warnings;
      renderNotes();
      $('msg').textContent = `'${name}' 저장 요청 완료` + (warnings.length ? ' (확인할 내용이 있습니다)' : '');
    } catch (err) {
      alert('내보내지 못했습니다: ' + err.message + '\n양식 파일이 올바른지 확인해 주세요.');
    }
  }

  // ---------- 드래그앤드롭 / 파일 선택 ----------
  const isFiles = (ev) => ev.dataTransfer && [...ev.dataTransfer.types].includes('Files');
  let depth = 0;
  window.addEventListener('dragenter', (ev) => { if (isFiles(ev)) { depth++; document.body.classList.add('dragging'); } });
  window.addEventListener('dragleave', (ev) => { if (isFiles(ev) && --depth <= 0) { depth = 0; document.body.classList.remove('dragging'); } });
  window.addEventListener('dragover', (ev) => { if (isFiles(ev)) ev.preventDefault(); });
  window.addEventListener('drop', (ev) => {
    if (!isFiles(ev)) return;
    ev.preventDefault(); depth = 0; document.body.classList.remove('dragging');
    addFiles([...ev.dataTransfer.files]);
  });
  $('drop').addEventListener('click', () => $('file').click());
  $('drop').addEventListener('keydown', (ev) => { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); $('file').click(); } });
  $('file').addEventListener('change', (ev) => { addFiles([...ev.target.files]); ev.target.value = ''; });
  $('export').addEventListener('click', doExport);
  $('tplBtn').addEventListener('click', () => $('tplFile').click());
  $('tplFile').addEventListener('change', async (ev) => {
    const f = ev.target.files[0]; ev.target.value = '';
    if (!f) return;
    state.template = await f.arrayBuffer(); state.templateName = f.name;
    state.notes = [`내보내기 양식을 '${f.name}'(으)로 바꿨습니다.`];
    renderNotes();
  });

  render();
  window.__state = state; // 점검용
})();
