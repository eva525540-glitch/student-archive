/* 생기부 취합기 - 핵심 로직 (브라우저/Node 공용). 화면과 무관한 순수 함수만 둔다. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Core = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /** 영역 정의(자율·진로만 사용): key = 화면 탭 이름, tab = 내보낼 양식의 시트 이름 앞부분 */
  const AREAS = [
    { key: '자율', tab: /^1\./, match: /자율/, limit: 1500 },
    { key: '진로', tab: /^2\./, match: /진로/, limit: 1500 },
  ];
  const STATUS_SHEET = /참여현황/;

  /** 기재영역 문구 -> 영역 key (모르면 null) */
  function normalizeArea(raw) {
    const s = String(raw == null ? '' : raw).replace(/\s+/g, '');
    for (const a of AREAS) if (a.match.test(s)) return a.key;
    return null;
  }

  /** NEIS 바이트: 한글 등 2바이트 문자 3, 줄바꿈 2, 그 외(영문·숫자·특수문자·공백) 1 */
  function neisBytes(str) {
    let n = 0;
    for (const ch of String(str == null ? '' : str)) {
      if (ch === '\r') continue;
      if (ch === '\n') n += 2;
      else n += ch.codePointAt(0) > 127 ? 3 : 1;
    }
    return n;
  }

  // 한글·한자·ASCII 이외의 문자는 나이스로 옮길 때 깨질 수 있다
  const SUSPECT = /[^\u0000-\u007F가-힣ㄱ-ㆎ一-鿿]/;

  /** 나이스로 옮길 때 깨질 수 있는 문자 목록 */
  function suspectChars(str) {
    const found = new Set();
    for (const ch of String(str == null ? '' : str)) if (SUSPECT.test(ch)) found.add(ch);
    return [...found];
  }

  /**
   * 글을 '문제 표시' 단위로 나눈다. 화면에서 빨간색으로 강조하는 데 쓴다.
   * startBytes: 이 글 앞에 이미 쓴 바이트(합쳐진 글에서의 위치), limit: 기준 바이트
   * 반환: [{ t:글, sus:깨질 수 있는 문자인가, over:기준 바이트를 넘은 구간인가 }] (같은 종류는 이어 붙임)
   */
  function markSegments(text, startBytes, limit) {
    const segs = [];
    let b = startBytes || 0;
    for (const ch of String(text == null ? '' : text)) {
      b += ch === '\r' ? 0 : ch === '\n' ? 2 : ch.codePointAt(0) > 127 ? 3 : 1;
      const sus = SUSPECT.test(ch), over = !!limit && b > limit;
      const last = segs[segs.length - 1];
      if (last && last.sus === sus && last.over === over) last.t += ch;
      else segs.push({ t: ch, sus, over });
    }
    return segs;
  }

  const num = (v) => {
    const d = String(v == null ? '' : v).replace(/\D/g, '');
    return d ? parseInt(d, 10) : null;
  };
  const clean = (v) => String(v == null ? '' : v).replace(/\s+/g, '');

  /**
   * 시트의 범위(!ref)를 실제 값이 있는 칸까지로 줄인다.
   * 서식만 100만 행까지 걸린 양식은 그대로 읽으면 빈 행을 수백만 개 만들어 브라우저가 멈춘다.
   */
  function trimRange(ws, XLSX) {
    if (!ws || !ws['!ref']) return;
    let maxR = -1, maxC = -1, minR = Infinity, minC = Infinity;
    for (const key in ws) {
      if (key.charCodeAt(0) === 33) continue; // '!ref' 같은 메타 항목
      const c = ws[key];
      if (c == null || c.v === undefined || c.v === null || String(c.v).trim() === '') continue;
      const a = XLSX.utils.decode_cell(key);
      if (a.r > maxR) maxR = a.r;
      if (a.c > maxC) maxC = a.c;
      if (a.r < minR) minR = a.r;
      if (a.c < minC) minC = a.c;
    }
    if (maxR < 0) { ws['!ref'] = 'A1:A1'; return -1; }
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    return maxR;
  }

  // ---- 부서마다 다른 양식을 머리글 이름으로 찾아 읽는다 ----
  const H_NUM = (c) => /^(번호|출석번호|no\.?|번)$/i.test(c);
  const H_SID = (c) => c === '학번';
  const H_NAME = (c) => /^(이름|성명|학생명|학생이름|성함)$/.test(c);
  const H_GRADE = (c) => /^\d?학년$/.test(c);
  const H_CLS = (c) => /^(반|학급)$/.test(c);
  const H_AREA = (c) => /(기재영역|활동영역|활동구분|영역|구분|항목)/.test(c) && !/내용|특기|문구/.test(c);
  // 내용이 아닌 열(글자수·바이트·연번·시간·학교명 등)
  const H_META = (c) => /(글자수|바이트|남은|연번|순번|NEIS|이수|시간|여부|학교|전공분야|주제|담당|비고)/i.test(c);
  // 분명한 단어('기재내용','문구','진로특기' 등)가 있으면 긴 안내 문구에 '글자수'가 섞여 있어도 내용 열로 본다
  const H_TEXT_STRONG = (c) => /(기재내용|기재문구|문구|특기사항|진로특기|진특|세부능력)/.test(c);
  const H_TEXT = (c) => H_TEXT_STRONG(c) || (/(특기|내용|기록|누가|활동|의견|소감)/.test(c) && !H_META(c));
  const isHeaderRow = (cells) => (cells.some(H_NUM) || cells.some(H_SID)) && cells.some(H_NAME);
  const isNumeric = (v) => /^[\d.,\s]+$/.test(String(v == null ? '' : v)) && String(v).trim() !== '';

  /** 학번(예: 30201 → 3학년 2반 1번, 3201 → 3학년 2반 1번) */
  function splitStudentId(v) {
    const d = String(v == null ? '' : v).replace(/\D/g, '');
    if (d.length === 5) return { grade: +d[0], cls: +d.slice(1, 3), num: +d.slice(3) };
    if (d.length === 4) return { grade: +d[0], cls: +d[1], num: +d.slice(2) };
    return null;
  }

  const shortText = (v) => { const t = String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); return t.length > 18 ? t.slice(0, 18) + '…' : t; };

  /** 문구 안에 영역 이름이 하나만 나오면 그 영역, 아니면 '' (자율·진로가 함께 나오면 모호하므로 추정하지 않음) */
  function singleArea(text) {
    const hit = AREAS.filter((a) => a.match.test(String(text).replace(/\s+/g, ''))).map((a) => a.key);
    return hit.length === 1 ? hit[0] : '';
  }

  /**
   * 부서별 양식 통합문서(XLSX.read 결과)에서 활동 내용을 읽는다.
   * 양식이 달라도 머리글(학년·반·번호·이름·영역·내용)을 이름으로 찾는다. 열 순서·위치는 상관없다.
   * 한 시트에 머리글이 여러 번 나와도(표가 여러 개) 표마다 따로 읽는다.
   * opts.fileName: 영역을 추정하는 데 쓴다. opts.rowLimit: 읽기를 제한한 행 수(닿으면 경고).
   * 반환: { entries:[{num,name,grade,cls,areaRaw,area,suggest,suggestWhy,text,sheet,row}], warnings:[string], skipped:[번호 없는 행], notes:[] }
   * area는 기재영역 칸의 값만으로 정한다(없으면 null). suggest는 머리글·제목 등에서 찾은 참고용 제안일 뿐 적용하지 않는다.
   */
  function parseActivityWorkbook(wb, XLSX, opts) {
    const fileName = (opts && opts.fileName) || '';
    const entries = [];
    const warnings = [];
    const notes = [];
    const skipped = []; // 번호가 없어 학생에 연결하지 못한 행
    for (const sheetName of wb.SheetNames) {
      const ws = wb.Sheets[sheetName];
      const lastRow = trimRange(ws, XLSX);
      if (opts && opts.rowLimit && lastRow + 1 >= opts.rowLimit) warnings.push(`'${sheetName}' 시트: ${opts.rowLimit}행까지만 읽었습니다. 그 아래 내용은 읽지 못했을 수 있습니다`);
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });

      // 머리글 행을 모두 찾는다(표가 여러 개일 수 있음)
      const headers = [];
      for (let i = 0; i < aoa.length; i++) if (isHeaderRow(aoa[i].map(clean))) headers.push(i);
      if (!headers.length) {
        if (aoa.some((r) => r.some((c) => String(c).trim()))) warnings.push(`'${sheetName}' 시트: 머리글(번호·이름)을 찾지 못해 읽지 못함`);
        continue;
      }
      // 첫 머리글 위의 제목 줄에서 영역을 알 수 있으면 사용(자율·진로가 함께 나오면 쓰지 않음)
      const titleArea = singleArea(aoa.slice(0, headers[0]).map((r) => r.join(' ')).join(' '));

      headers.forEach((h, hi) => {
        const end = hi + 1 < headers.length ? headers[hi + 1] : aoa.length;
        const head = aoa[h].map(clean);
        const find = (pred) => head.findIndex(pred);
        const cNum = find(H_NUM), cSid = find(H_SID), cName = find(H_NAME);
        const cGrade = find(H_GRADE), cCls = find(H_CLS);
        const cArea = find(H_AREA);
        const idCols = new Set([cNum, cSid, cName, cGrade, cCls, cArea].filter((x) => x >= 0));
        const data = aoa.slice(h + 1, end);
        const cell = (r, c) => String(r[c] == null ? '' : r[c]);
        const total = (c) => data.reduce((n, r) => n + cell(r, c).trim().length, 0);
        const cols = head.map((_, c) => c).filter((c) => !idCols.has(c));
        // 내용 열: 머리글이 내용스러운 열. 없으면 머리글이 비었거나 낯선 열 중, 숫자만 있는 열·글자수 계산 열을 뺀 열
        let cands = cols.filter((c) => H_TEXT(head[c]));
        if (!cands.length) {
          cands = cols.filter((c) => !H_META(head[c]) && data.some((r) => cell(r, c).trim() && !isNumeric(r[c])));
        }
        cands = cands.filter((c) => total(c) > 0).sort((a, b) => total(b) - total(a));
        if (!cands.length) return; // 내용이 하나도 없는 표(빈 양식)는 정상
        const cText = cands[0];
        const others = cands.slice(1).filter((c) => H_TEXT(head[c]));
        if (others.length) warnings.push(`'${sheetName}' 시트: 내용 열이 여러 개입니다. '${aoa[h][cText]}' 열만 읽었고, 읽지 않은 열: ${others.map((c) => `'${aoa[h][c]}'`).join(', ')}`);
        const textHead = head[cText];
        const headerArea = singleArea(textHead);

        for (let r = h + 1; r < end; r++) {
          const row = aoa[r];
          const text = cell(row, cText).replace(/\r\n?/g, '\n').trim();
          if (!text) continue;
          let n = cNum >= 0 ? num(row[cNum]) : null;
          let grade = cGrade >= 0 ? num(row[cGrade]) : null;
          let cls = cCls >= 0 ? num(row[cCls]) : null;
          if (cSid >= 0) {
            const sid = splitStudentId(row[cSid]);
            if (sid) { if (n == null) n = sid.num; if (grade == null) grade = sid.grade; if (cls == null) cls = sid.cls; }
          }
          const name = cName >= 0 ? cell(row, cName).trim() : '';
          const areaRaw = cArea >= 0 ? cell(row, cArea).trim() : '';
          // 영역은 기재영역 칸에 적힌 값만 믿는다. 칸이 비었거나 없으면 area는 null로 두고,
          // 참고용 제안(suggest)만 함께 돌려준다. 어디에 넣을지는 사용자가 정한다.
          const area = normalizeArea(areaRaw);
          let suggest = '', suggestWhy = '';
          if (!area && !areaRaw) {
            if (headerArea) { suggest = headerArea; suggestWhy = `내용 열 머리글 '${shortText(aoa[h][cText])}'`; }
            else if (titleArea) { suggest = titleArea; suggestWhy = '시트 제목'; }
            else if (singleArea(sheetName)) { suggest = singleArea(sheetName); suggestWhy = '시트 이름'; }
            else if (singleArea(fileName)) { suggest = singleArea(fileName); suggestWhy = '파일 이름'; }
          }
          if (n == null) {
            skipped.push({ sheet: sheetName, row: r + 1, name, grade, cls, areaRaw, area, text });
            continue;
          }
          entries.push({ num: n, name, grade, cls, areaRaw, area, suggest, suggestWhy, text, sheet: sheetName, row: r + 1 });
        }
      });
    }
    return { entries, warnings, skipped, notes };
  }

  // ---- 임시저장: 반 하나의 작업 상태를 파일로 저장하고, 다시 넣으면 그대로 복원한다 ----
  const SAVE_APP = '생기부취합기';
  const SAVE_VERSION = 1;
  const seenIn = (x, cls) => x.ck === '' || x.ck === cls; // 그 반 화면에 보이는 항목(학급 정보가 없는 항목은 모든 반에 보임)

  /** 지금 상태에서 cls 반의 작업 내용을 저장용 객체로 만든다(JSON으로 바로 저장 가능) */
  function makeSave(state, cls, savedAt) {
    const entries = state.entries.filter((e) => seenIn(e, cls));
    const ignored = state.ignored.filter((g) => seenIn(g, cls));
    const ids = new Set([...entries, ...ignored].map((x) => x.srcId).filter((v) => v != null));
    const names = {};
    for (const k of Object.keys(state.nameChoice || {})) if (k.startsWith(cls + '|')) names[k] = state.nameChoice[k];
    return JSON.parse(JSON.stringify({
      app: SAVE_APP, version: SAVE_VERSION, savedAt: savedAt || '', cls,
      limits: state.limits,
      nameChoice: names,
      sources: state.sources.filter((s) => ids.has(s.id)).map((s) => ({ id: s.id, fileName: s.fileName, label: s.label, assign: s.assign || {} })),
      entries, ignored,
      fileIssues: state.fileIssues.filter((i) => i.srcId != null && ids.has(i.srcId)),
    }));
  }

  /** 저장 파일 내용을 상태에 되살린다. 같은 반의 기존 내용은 저장한 내용으로 바뀐다. 반환: { cls, entries, ignored } */
  function applySave(state, data) {
    if (!data || data.app !== SAVE_APP) throw new Error('임시저장 파일이 아닙니다');
    if (data.version !== SAVE_VERSION || !Array.isArray(data.entries)) throw new Error('이 앱에서 읽을 수 없는 저장 형식입니다');
    const cls = data.cls || '';
    state.entries = state.entries.filter((e) => !seenIn(e, cls));
    state.ignored = state.ignored.filter((g) => !seenIn(g, cls));
    const map = new Map();
    for (const s of data.sources || []) {
      let ex = state.sources.find((x) => x.fileName === s.fileName);
      if (!ex) { ex = { id: ++state.seq, fileName: s.fileName, label: s.label, assign: { ...(s.assign || {}) } }; state.sources.push(ex); }
      else { ex.label = s.label; ex.assign = { ...(ex.assign || {}), ...(s.assign || {}) }; }
      map.set(s.id, ex.id);
    }
    const remap = (x) => ({ ...x, id: ++state.seq, srcId: x.srcId == null ? null : (map.has(x.srcId) ? map.get(x.srcId) : null) });
    for (const e of data.entries) state.entries.push(remap(e));
    for (const g of data.ignored || []) state.ignored.push(remap(g));
    Object.assign(state.nameChoice, data.nameChoice || {});
    for (const k of Object.keys(data.limits || {})) if (k in state.limits && Number(data.limits[k]) > 0) state.limits[k] = Number(data.limits[k]);
    for (const i of data.fileIssues || []) {
      const mapped = map.get(i.srcId);
      if (mapped != null && !state.fileIssues.some((x) => x.srcId === mapped && x.msg === i.msg)) state.fileIssues.push({ ...i, srcId: mapped });
    }
    state.cls = cls;
    return { cls, entries: data.entries.length, ignored: (data.ignored || []).length };
  }

  /** 학급 키: 학년·반이 모두 비어 있으면 '' */
  function classKey(e) {
    return e.grade || e.cls ? `${e.grade || '?'}-${e.cls || '?'}` : '';
  }

  /** 선택한 항목들을 줄바꿈으로 이어 붙인다 */
  function joinTexts(texts) {
    return texts.map((t) => String(t).trim()).filter(Boolean).join('\n');
  }

  // ---------- 양식(xlsx) 채우기 ----------
  const xmlEsc = (s) =>
    String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
      // XML에서 허용되지 않는 제어문자 제거
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  const xmlUnesc = (s) =>
    s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

  const colNum = (letters) => letters.split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0);

  /** 시트 XML에서 A열 숫자(번호) -> 행 번호 */
  function rowsByNumber(xml) {
    const map = {};
    const re = /<c r="A(\d+)"([^>]*?)>\s*<v>([^<]*)<\/v>\s*<\/c>/g;
    let m;
    while ((m = re.exec(xml))) {
      if (/\bt="(s|str|inlineStr)"/.test(m[2])) continue; // 문자열 셀은 번호가 아님
      const n = parseInt(m[3], 10);
      if (!isNaN(n) && !(n in map)) map[n] = parseInt(m[1], 10);
    }
    return map;
  }

  /** 셀에 문자열 설정(서식 s 유지). 셀·행이 없으면 만들어 넣는다. */
  function setCell(xml, ref, text) {
    const rowNo = ref.match(/\d+/)[0];
    const letters = ref.match(/[A-Z]+/)[0];
    const body = text === '' ? '' : `<is><t xml:space="preserve">${xmlEsc(text)}</t></is>`;
    const build = (style) =>
      text === ''
        ? `<c r="${ref}"${style}/>`
        : `<c r="${ref}"${style} t="inlineStr">${body}</c>`;

    const cellRe = new RegExp(`<c r="${ref}"((?:\\s[^>]*?)?)(/>|>[\\s\\S]*?</c>)`);
    const cm = xml.match(cellRe);
    if (cm) {
      const style = (cm[1] || '').replace(/\s+t="[^"]*"/, '');
      return xml.replace(cellRe, () => build(style));
    }
    const rowRe = new RegExp(`(<row r="${rowNo}"[^>]*?)(/>|>([\\s\\S]*?)</row>)`);
    const rm = xml.match(rowRe);
    if (!rm) return null; // 행 자체가 없음
    if (rm[2] === '/>') return xml.replace(rowRe, () => `${rm[1]}>${build('')}</row>`);
    // 열 순서에 맞는 위치에 삽입
    const inner = rm[3];
    const cells = [...inner.matchAll(/<c r="([A-Z]+)\d+"/g)];
    let at = inner.length;
    for (const c of cells) if (colNum(c[1]) > colNum(letters)) { at = c.index; break; }
    const newInner = inner.slice(0, at) + build('') + inner.slice(at);
    return xml.replace(rowRe, () => `${rm[1]}>${newInner}</row>`);
  }

  /** 통합문서 zip에서 시트 이름·파일 경로 목록 */
  async function listSheets(zip) {
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    const relXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const rels = {};
    for (const m of relXml.matchAll(/<Relationship\b[^>]*>/g)) {
      const id = m[0].match(/\bId="([^"]+)"/);
      const target = m[0].match(/\bTarget="([^"]+)"/);
      if (id && target) rels[id[1]] = target[1];
    }
    const sheets = [];
    for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
      const name = m[0].match(/\bname="([^"]*)"/);
      const rid = m[0].match(/\br:id="([^"]*)"/);
      if (!name || !rid || !rels[rid[1]]) continue;
      let p = rels[rid[1]];
      p = p.startsWith('/') ? p.slice(1) : 'xl/' + p;
      sheets.push({ name: xmlUnesc(name[1]), path: p });
    }
    return { sheets, wbXml };
  }

  /** 양식에서 영역별로 채울 수 있는 학생 번호 목록: { 자율:[1..26], 진로:[...] } */
  async function templateNumbers(JSZip, templateBuf) {
    const zip = await JSZip.loadAsync(templateBuf);
    const { sheets } = await listSheets(zip);
    const out = {};
    for (const a of AREAS) {
      const sh = sheets.find((s) => a.tab.test(s.name));
      out[a.key] = sh ? Object.keys(rowsByNumber(await zip.file(sh.path).async('string'))).map(Number).sort((x, y) => x - y) : [];
    }
    return out;
  }

  /**
   * 양식(templateBuf)에 내용을 채워 새 xlsx 바이트를 돌려준다.
   * data = { areas:{자율:{1:'...'}, ...}, names:{1:'홍길동'}, status:{자율:{1:'활동명, ...'}, 진로:{...}} }
   * 반환: { bytes:Uint8Array, warnings:[string] }
   */
  async function exportWorkbook(JSZip, templateBuf, data) {
    const zip = await JSZip.loadAsync(templateBuf);
    const warnings = [];
    const { sheets, wbXml } = await listSheets(zip);

    const names = data.names || {};
    const fill = async (sheet, writes) => {
      let xml = await zip.file(sheet.path).async('string');
      const rows = rowsByNumber(xml);
      const missing = new Set();
      for (const w of writes) {
        const row = rows[w.num];
        if (!row) { missing.add(w.num); continue; }
        const out = setCell(xml, `${w.col}${row}`, w.text);
        if (out == null) { missing.add(w.num); continue; }
        xml = out;
      }
      zip.file(sheet.path, xml);
      return missing;
    };

    for (const a of AREAS) {
      const sheet = sheets.find((s) => a.tab.test(s.name));
      const texts = (data.areas && data.areas[a.key]) || {};
      const nums = Object.keys(texts).map(Number).filter((n) => texts[n]);
      if (!sheet) { if (nums.length) warnings.push(`양식에 '${a.key}' 시트가 없어 ${nums.length}명 내용을 넣지 못함`); continue; }
      const writes = [];
      for (const n of nums) {
        writes.push({ num: n, col: 'F', text: texts[n] });
        if (names[n]) writes.push({ num: n, col: 'B', text: names[n] });
      }
      const missing = await fill(sheet, writes);
      if (missing.size) warnings.push(`'${sheet.name}' 시트에 ${[...missing].sort((x, y) => x - y).join(', ')}번 행이 없어 넣지 못함`);
    }

    const st = sheets.find((s) => STATUS_SHEET.test(s.name));
    if (st && data.status) {
      const writes = [];
      const all = new Set();
      for (const k of Object.keys(data.status)) for (const n of Object.keys(data.status[k])) all.add(Number(n));
      for (const n of all) {
        if (names[n]) writes.push({ num: n, col: 'B', text: names[n] });
        if (data.status['자율'] && data.status['자율'][n]) writes.push({ num: n, col: 'C', text: data.status['자율'][n] });
        if (data.status['진로'] && data.status['진로'][n]) writes.push({ num: n, col: 'D', text: data.status['진로'][n] });
      }
      await fill(st, writes);
    }

    // 열 때 수식(바이트 계산) 다시 계산
    let w2 = wbXml;
    if (/<calcPr\b/.test(w2)) w2 = w2.replace(/<calcPr\b([^>]*?)\/>/, (m, a) => `<calcPr${a.replace(/\sfullCalcOnLoad="[^"]*"/, '')} fullCalcOnLoad="1"/>`);
    else if (/<\/definedNames>/.test(w2)) w2 = w2.replace(/<\/definedNames>/, '</definedNames><calcPr fullCalcOnLoad="1"/>');
    else if (/<extLst\b/.test(w2)) w2 = w2.replace(/<extLst\b/, '<calcPr fullCalcOnLoad="1"/><extLst');
    else w2 = w2.replace(/<\/workbook>/, '<calcPr fullCalcOnLoad="1"/></workbook>');
    zip.file('xl/workbook.xml', w2);

    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return { bytes, warnings };
  }

  return { AREAS, normalizeArea, neisBytes, suspectChars, markSegments, parseActivityWorkbook, classKey, joinTexts, exportWorkbook, templateNumbers, rowsByNumber, setCell, makeSave, applySave };
});
