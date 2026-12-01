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

  /** 나이스로 옮길 때 깨질 수 있는 문자(한글·한자·ASCII 이외) 목록 */
  function suspectChars(str) {
    const found = new Set();
    for (const ch of String(str == null ? '' : str)) {
      if (/[^\u0000-\u007F가-힣ㄱ-ㆎ一-鿿]/.test(ch)) found.add(ch);
    }
    return [...found];
  }

  const num = (v) => {
    const d = String(v == null ? '' : v).replace(/\D/g, '');
    return d ? parseInt(d, 10) : null;
  };
  const clean = (v) => String(v == null ? '' : v).replace(/\s+/g, '');

  /**
   * 부서별 양식 통합문서(XLSX.read 결과)에서 활동 내용을 읽는다.
   * 반환: { entries:[{num,name,grade,cls,areaRaw,area,text,sheet}], warnings:[string] }
   */
  function parseActivityWorkbook(wb, XLSX) {
    const entries = [];
    const warnings = [];
    for (const sheetName of wb.SheetNames) {
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '', raw: true });
      let h = -1;
      for (let i = 0; i < Math.min(aoa.length, 30); i++) {
        const cells = aoa[i].map(clean);
        if (cells.includes('번호') && cells.some((c) => c.includes('기재내용'))) { h = i; break; }
      }
      if (h < 0) { warnings.push(`'${sheetName}' 시트: 양식(번호/기재내용 머리글)을 찾지 못해 건너뜀`); continue; }
      const head = aoa[h].map(clean);
      const col = (pred) => head.findIndex(pred);
      const cNum = col((c) => c === '번호');
      const cName = col((c) => c === '이름' || c === '성명');
      const cGrade = col((c) => c.includes('학년'));
      const cCls = col((c) => c === '반');
      const cArea = col((c) => c.includes('기재영역'));
      const cText = col((c) => c.includes('기재내용'));
      for (let r = h + 1; r < aoa.length; r++) {
        const row = aoa[r];
        const text = String(row[cText] == null ? '' : row[cText]).replace(/\r\n?/g, '\n').trim();
        if (!text) continue;
        const n = num(row[cNum]);
        if (n == null) { warnings.push(`'${sheetName}' 시트 ${r + 1}행: 번호가 없어 건너뜀`); continue; }
        const areaRaw = cArea >= 0 ? String(row[cArea]).trim() : '';
        entries.push({
          num: n,
          name: cName >= 0 ? String(row[cName]).trim() : '',
          grade: cGrade >= 0 ? num(row[cGrade]) : null,
          cls: cCls >= 0 ? num(row[cCls]) : null,
          areaRaw,
          area: normalizeArea(areaRaw),
          text,
          sheet: sheetName,
        });
      }
    }
    return { entries, warnings };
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

  /**
   * 양식(templateBuf)에 내용을 채워 새 xlsx 바이트를 돌려준다.
   * data = { areas:{자율:{1:'...'}, ...}, names:{1:'홍길동'}, status:{자율:{1:'활동명, ...'}, 진로:{...}} }
   * 반환: { bytes:Uint8Array, warnings:[string] }
   */
  async function exportWorkbook(JSZip, templateBuf, data) {
    const zip = await JSZip.loadAsync(templateBuf);
    const warnings = [];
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

  return { AREAS, normalizeArea, neisBytes, suspectChars, parseActivityWorkbook, classKey, joinTexts, exportWorkbook, rowsByNumber, setCell };
});
