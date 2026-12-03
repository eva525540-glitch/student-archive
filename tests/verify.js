// 실행: NODE_PATH=<xlsx, jszip, @xmldom/xmldom 이 있는 node_modules> node tests/verify.js
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const JSZip = require('jszip');
const { DOMParser } = require('@xmldom/xmldom');
const Core = require('../src/core.js');

let fail = 0;
const ok = (c, m) => { console.log((c ? 'OK   ' : 'FAIL ') + m); if (!c) fail++; };
const root = path.join(__dirname, '..');

// 1) 바이트 계산
ok(Core.neisBytes('가나다') === 9, '한글 3바이트');
ok(Core.neisBytes('abc 12') === 6, '영문·숫자·공백 1바이트');
ok(Core.neisBytes('가\n나') === 8, '줄바꿈 2바이트');
ok(Core.neisBytes('가\r\n나') === 8, 'CRLF도 2바이트');
ok(Core.suspectChars('“안녕”·a').join('') === '“”·', '깨질 수 있는 특수문자 탐지');
ok(Core.suspectChars('안녕 abc 漢字').length === 0, '한글·영문·한자는 정상');

// 1-2) 문제 구간 표시(빨간 강조용)
{
  const seg = Core.markSegments('가나“다”라', 0, 0);
  ok(seg.map((x) => x.t).join('') === '가나“다”라', '조각을 이어 붙이면 원문과 같음');
  ok(seg.filter((x) => x.sus).map((x) => x.t).join('') === '“”', '깨질 수 있는 문자만 sus로 표시');
  const ov = Core.markSegments('가나다라', 0, 7); // 가나(6) 다(9>7) → 다라가 초과
  ok(ov.filter((x) => x.over).map((x) => x.t).join('') === '다라', '기준 바이트를 넘는 글자부터 over로 표시');
  const off = Core.markSegments('가나', 6, 7); // 앞에서 6바이트 썼으면 첫 글자부터 초과
  ok(off.every((x) => x.over), '앞 글 길이(startBytes)를 반영해 초과 구간 계산');
}

// 2) 부서별 양식 읽기 (실제 양식에 값 채워서)
const deptWb = XLSX.readFile(path.join(root, '부서별 양식.xlsx'));
const put = (sheet, r, vals) => { // r: 1-based 행
  const ws = deptWb.Sheets[sheet];
  ['B', 'C', 'D', 'E', 'F', 'G'].forEach((c, i) => { if (vals[i] !== undefined) ws[c + r] = { t: typeof vals[i] === 'number' ? 'n' : 's', v: vals[i] }; });
};
put('활동1', 4, [3, 2, 1, '김하나', '진로', '진로 탐색 활동에서 “직업 조사”를 수행함.']);
put('활동1', 5, [3, 2, 2, '이둘', '진로', '진로 독서 발표를 함.']);
put('활동1', 6, [3, 2, 1, '김하나', '자율', '학급 자치회 활동에 참여함.']);
put('활동2', 4, [3, 2, 1, '김하나', '진로', '진로 멘토링에 참여하여 성장함.']);
put('활동2', 5, [3, 2, 40, '없는학생', '진로', '번호가 양식 밖.']);
put('활동2', 6, [3, 2, 3, '박셋', '체육', '분류 안 되는 영역.']);
put('활동2', 7, [3, 2, '', '번호없음', '진로', '번호 칸이 비어 있음.']);
const dept = XLSX.read(XLSX.write(deptWb, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
const parsed = Core.parseActivityWorkbook(dept, XLSX);
ok(parsed.entries.length === 6, `활동 6건 읽음 (${parsed.entries.length})`);
ok(parsed.skipped.length === 1 && parsed.skipped[0].name === '번호없음' && parsed.skipped[0].row === 7, '번호 없는 행은 사라지지 않고 skipped에 남음');
ok(parsed.entries.every((e) => e.row > 3), '원본 행 번호 보존');
ok(parsed.entries[0].num === 1 && parsed.entries[0].name === '김하나' && parsed.entries[0].area === '진로', '번호·이름·영역 인식');
ok(parsed.entries.find((e) => e.num === 3).area === null, "모르는 영역('체육')은 미분류");
ok(Core.classKey(parsed.entries[0]) === '3-2', '학급 키 3-2');

// 2-2) 부서마다 다른 양식도 머리글로 읽기
{
  const wb = XLSX.utils.book_new();
  const add = (name, rows) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), name);
  add('진로활동', [['2026 진로부 자료'], [], ['No.', '성명', '진로활동 특기사항', '비고'], [1, '김하나', '진로 검사를 실시함.', '메모'], [2, '이둘', '', ''], [3, '박셋', '진로 강연을 들음.', '']]);
  add('섞인순서', [['이름', '내용', '반', '학년', '번호', '구분'], ['오다섯', '학급 봉사를 함.', 2, 3, 5, '자율활동'], ['육여섯', '모르는 구분.', 2, 3, 6, '체육']]);
  add('학번형', [['학번', '성명', '자율활동 내용'], [30203, '삼번', '자치회 임원으로 활동함.'], ['', '학번없음', '학번이 비어 있음.']]);
  add('내용열두개', [['번호', '이름', '활동내용', '세부내용'], [1, '가나', '짧은 글', '아주 긴 두번째 글입니다. '.repeat(5)]]);
  add('메모', [['아무 표', '아닌 시트'], ['가', '나']]);
  const r = Core.parseActivityWorkbook(XLSX.read(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' }), XLSX, { fileName: '진로부_자료.xlsx' });
  const by = (sheet) => r.entries.filter((e) => e.sheet === sheet);
  ok(by('진로활동').length === 2 && by('진로활동')[0].area === null && by('진로활동')[0].suggest === '진로', "영역 칸이 없으면 자동 분류하지 않고(area=null) 내용 머리글('진로활동 특기사항')을 참고 제안으로만 돌려줌");
  ok(!by('진로활동').some((e) => e.text === '메모'), "'비고' 같은 다른 열은 내용으로 읽지 않음");
  const m = by('섞인순서');
  ok(m.length === 2 && m[0].num === 5 && m[0].grade === 3 && m[0].cls === 2 && m[0].area === '자율' && m[0].text === '학급 봉사를 함.', '열 순서가 달라도 학년·반·번호·내용을 정확히 읽음');
  ok(m[1].area === null, "알 수 없는 구분('체육')은 추정하지 않고 미분류로 남김");
  const sid = by('학번형');
  ok(sid.length === 1 && sid[0].num === 3 && sid[0].grade === 3 && sid[0].cls === 2, '학번(30203)을 3학년 2반 3번으로 나눔');
  ok(r.skipped.some((g) => g.name === '학번없음'), '학번도 번호도 없는 행은 skipped에 남음');
  ok(r.warnings.some((w) => w.includes('내용 열이 여러 개')), '내용 열이 둘이면 읽지 않은 열을 경고');
  ok(r.warnings.some((w) => w.includes("'메모'")), '머리글 없는 시트는 경고');
}

// 2-3) 서식이 100만 행까지 걸린 양식도 멈추지 않고 읽기
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([['학년', '반', '번호', '이름', '기재영역', '내용'], [3, 2, 1, '김하나', '자율', '큰 범위 시트 테스트']]);
  ws['!ref'] = 'A1:J1048576'; // 빈 서식만 있는 영역이 끝까지 늘어난 상태
  XLSX.utils.book_append_sheet(wb, ws, '큰시트');
  const t0 = Date.now();
  const r = Core.parseActivityWorkbook(wb, XLSX, {});
  const ms = Date.now() - t0;
  ok(r.entries.length === 1 && r.entries[0].text === '큰 범위 시트 테스트', '큰 범위 시트에서도 내용을 정확히 읽음');
  ok(ms < 500, `큰 범위 시트를 빠르게 읽음 (${ms}ms)`);
}

// 2-4) 실제 부서별 양식 2·3 (값을 채워서 읽기)
{
  const set = (wb, sheet, cells) => { for (const [k, v] of Object.entries(cells)) wb.Sheets[sheet][k] = { t: typeof v === 'number' ? 'n' : 's', v }; };
  const reread = (wb) => XLSX.read(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });

  // 양식2: 수학프로젝트(머리글 2행, 학번 열 있음) / 지식공유(내용 열 머리글이 비어 있음)
  const w2 = XLSX.readFile(path.join(root, '부서별 양식2.xlsx'));
  const [s1, s2] = w2.SheetNames;
  set(w2, s1, { B3: 1, C3: 2, D3: 1, F3: '김하나', G3: '진로', H3: '수학 주제탐구 프로젝트에서 팀장으로 활동함.',
                B4: 1, C4: 2, D4: 2, F4: '이둘', G4: '자율', H4: '수학 프로젝트 발표를 함.' });
  set(w2, s2, { B4: 1, C4: 2, D4: 1, F4: '김하나', G4: '진로', H4: '과학 지식 공유 영상을 제작함.',
                B5: 1, C5: 2, D5: 3, F5: '박셋', H5: '영역 칸을 비워 둔 학생.' });
  const r2 = Core.parseActivityWorkbook(reread(w2), XLSX, { fileName: '부서별 양식2.xlsx' });
  const a = r2.entries.filter((e) => e.sheet === s1), b = r2.entries.filter((e) => e.sheet === s2);
  ok(a.length === 2 && a[0].num === 1 && a[0].area === '진로' && a[1].area === '자율' && a[0].text.startsWith('수학 주제탐구'), '양식2 수학프로젝트: 머리글 2행·학번 열이 있어도 정확히 읽음');
  ok(b.length === 2 && b[0].text === '과학 지식 공유 영상을 제작함.', '양식2 지식공유: 머리글이 빈 내용 열(H)을 찾아 읽음');
  ok(b.every((e) => e.num !== e.row), '연번(A열)을 내용으로 착각하지 않음');
  ok(b[0].area === '진로' && b[1].area === null && b[1].areaRaw === '', '영역 칸이 비어 있으면 미지정으로 남김(자동 분류 없음)');

  // 양식3: 표 2개짜리 시트 / 제목에 영역이 있는 시트 / 영역 단서가 없는 시트
  const w3 = XLSX.readFile(path.join(root, '부서별양식3.xlsx'));
  const [t1, t2, t3] = w3.SheetNames;
  set(w3, t1, { B2: 3, C2: 2, D2: 1, E2: '김하나', J2: '공유학교 프로그램에 참여하여 진로를 탐색함.',
                B7: 3, C7: 2, D7: 2, E7: '이둘', J7: '두 번째 표의 학생 내용.' });
  set(w3, t2, { C5: 3, D5: 2, E5: 3, F5: '박셋', H5: '전공 탐색 링크 활동에 참가함.' });
  set(w3, t3, { A2: 3, B2: 2, C2: 4, D2: '최넷', E2: '영역을 알 수 없는 문구.' });
  const r3 = Core.parseActivityWorkbook(reread(w3), XLSX, { fileName: '부서별양식3.xlsx' });
  const c = r3.entries.filter((e) => e.sheet === t1);
  ok(c.length === 2 && c[0].area === null && c[0].suggest === '진로' && c[1].num === 2 && c[1].row === 7, '양식3 공유학교: 표가 2개여도 둘 다 읽고, 머리글 반복 줄을 데이터로 읽지 않음');
  ok(r3.skipped.length === 0, "반복된 머리글이 '번호 없음' 오류로 잡히지 않음");
  const d = r3.entries.filter((e) => e.sheet === t2);
  ok(d.length === 1 && d[0].num === 3 && d[0].area === null && d[0].suggest === '진로', "양식3 '1': 제목·머리글에서 '진로'를 참고 제안만 하고 자동 분류는 하지 않음");
  const e3 = r3.entries.filter((e) => e.sheet === t3);
  ok(e3.length === 1 && e3[0].num === 4 && e3[0].area === null && e3[0].suggest === '' && e3[0].areaRaw === '', "양식3 '2': 영역을 알 수 없으면 미지정으로 남김(사라지지 않음)");
}

// 2-5) 내려받기용 배포 양식을 채워서 다시 읽기(배포한 양식이 우리 앱에서 읽히는지)
{
  const wb = XLSX.readFile(path.join(root, '부서별 양식(배포용).xlsx'));
  ok(wb.SheetNames.length >= 2, `배포용 양식 시트 ${wb.SheetNames.length}개`);
  wb.SheetNames.forEach((n, i) => {
    const ws = wb.Sheets[n];
    Object.assign(ws, { B4: { t: 'n', v: 3 }, C4: { t: 'n', v: 2 }, D4: { t: 'n', v: i + 1 }, E4: { t: 's', v: '배포자' + (i + 1) }, F4: { t: 's', v: i ? '자율' : '진로' }, G4: { t: 's', v: '배포용 양식에서 읽은 문장 ' + (i + 1) } });
  });
  const r = Core.parseActivityWorkbook(XLSX.read(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' }), XLSX, { fileName: '부서별 양식(배포용).xlsx' });
  ok(r.entries.length === wb.SheetNames.length && r.warnings.length === 0 && r.skipped.length === 0, '배포용 양식을 채우면 시트마다 한 건씩 정확히 읽힘');
  ok(r.entries.every((e) => e.area && e.grade === 3 && e.cls === 2), '학년·반·영역까지 읽힘(영역 선택창이 뜨지 않음)');
}

// 2-6) 임시저장 → 다시 불러오기
{
  const mk = () => ({ sources: [], entries: [], ignored: [], fileIssues: [], nameChoice: {}, limits: { 자율: 1500, 진로: 1500 }, seq: 0, cls: '' });
  const a = mk();
  a.sources.push({ id: 1, fileName: '진로부.xlsx', label: '진로 멘토링', assign: { 시트1: '진로' } });
  a.sources.push({ id: 2, fileName: '다른반.xlsx', label: '다른 반', assign: {} });
  const ent = (id, srcId, num, area, text, ck, extra) => ({ id, srcId, num, name: '학생' + num, ck, area, text, on: true, sheet: 'S', row: id, ...extra });
  a.entries.push(ent(10, 1, 1, '진로', '첫째 활동', '3-2'), ent(11, 1, 1, '진로', '둘째 활동(고침)', '3-2', { on: false }), ent(12, 1, 2, '자율', '자율 활동', '3-2', { fromAssign: true }),
                 ent(13, null, 1, '진로', '직접 입력한 글', '3-2'), ent(14, 2, 1, '진로', '다른 반 내용', '1-1'));
  a.ignored.push({ id: 20, srcId: 1, kind: 'area', userChoice: true, sheet: 'S', row: 9, num: 3, name: '학생3', ck: '3-2', areaRaw: '넣지 않기로 함', text: '넣지 않음' });
  a.nameChoice = { '3-2|1': '확정이름', '1-1|1': '다른반이름' };
  a.limits = { 자율: 1500, 진로: 1200 };
  a.fileIssues.push({ level: 'warn', file: '진로부.xlsx', srcId: 1, msg: '진로부.xlsx: 확인할 내용' });
  const save = Core.makeSave(a, '3-2', '2026-12-03T00:00:00Z');
  const json = JSON.stringify(save);
  ok(save.entries.length === 4 && !save.entries.some((e) => e.ck === '1-1'), '저장에는 그 반(3-2)의 활동만 담김');
  ok(Object.keys(save.nameChoice).join() === '3-2|1', '그 반에서 확정한 이름만 저장');
  ok(save.sources.length === 1 && save.sources[0].fileName === '진로부.xlsx', '그 반에 쓰인 파일만 저장');

  // 새 화면(빈 상태)에서 불러오기
  const b = mk();
  const r = Core.applySave(b, JSON.parse(json));
  ok(r.cls === '3-2' && b.cls === '3-2' && b.entries.length === 4 && b.ignored.length === 1, '빈 화면에서 그대로 복원');
  ok(b.entries.map((e) => e.text).join('|') === '첫째 활동|둘째 활동(고침)|자율 활동|직접 입력한 글', '활동 순서와 고친 글이 그대로');
  ok(b.entries[1].on === false && b.entries[2].area === '자율' && b.entries[3].srcId === null, '체크 해제·영역·직접 입력 상태가 그대로');
  ok(b.sources[0].label === '진로 멘토링' && b.sources[0].assign['시트1'] === '진로' && b.entries[0].srcId === b.sources[0].id, '파일 정보와 연결(srcId)이 다시 이어짐');
  ok(b.nameChoice['3-2|1'] === '확정이름' && b.limits['진로'] === 1200, '확정한 이름·기준 바이트 복원');
  ok(b.ignored[0].userChoice === true && b.fileIssues.length === 1 && b.fileIssues[0].srcId === b.sources[0].id, "'넣지 않기'로 정한 행과 안내 복원");
  ok(new Set(b.entries.map((e) => e.id)).size === 4, '복원한 항목마다 새 id');

  // 이미 다른 반이 열려 있는 화면에 불러오기: 다른 반은 그대로, 같은 반만 교체
  const c = mk();
  c.sources.push({ id: 5, fileName: '진로부.xlsx', label: '예전 이름', assign: {} });
  c.seq = 5;
  c.entries.push(ent(6, 5, 1, '자율', '오래된 3-2 내용', '3-2'), ent(7, null, 9, '진로', '1-1 반 내용', '1-1'));
  Core.applySave(c, JSON.parse(json));
  ok(c.entries.some((e) => e.text === '1-1 반 내용') && !c.entries.some((e) => e.text === '오래된 3-2 내용'), '다른 반은 그대로 두고 같은 반 내용만 저장한 내용으로 교체');
  ok(c.sources.filter((s) => s.fileName === '진로부.xlsx').length === 1 && c.sources.find((s) => s.fileName === '진로부.xlsx').label === '진로 멘토링', '같은 파일 이름은 새로 만들지 않고 이어 씀');

  let err = '';
  try { Core.applySave(mk(), { app: '다른앱' }); } catch (e) { err = e.message; }
  ok(err.includes('임시저장 파일이 아닙니다'), '임시저장 파일이 아니면 거부');
}

// 3) 양식에 채워서 내보내기
(async () => {
  const tpl = fs.readFileSync(path.join(root, '생기부 입력용(바이트 계산).xlsx'));
  const joined = Core.joinTexts(parsed.entries.filter((e) => e.area === '진로' && e.num === 1).map((e) => e.text));
  const res = await Core.exportWorkbook(JSZip, tpl, {
    areas: { 진로: { 1: joined, 2: '진로 독서 발표를 함.', 40: '밖' }, 자율: { 1: '학급 자치회 활동에 참여함.' } },
    names: { 1: '김하나', 2: '이둘' },
    status: { 진로: { 1: '진로탐색, 멘토링' } },
  });
  const tn = await Core.templateNumbers(JSZip, tpl);
  ok(tn['진로'].length === 25 && tn['자율'][0] === 1, '양식의 학생 번호 목록 읽기 (25명)');
  ok(res.warnings.some((w) => w.includes('40번')), '양식에 없는 번호는 경고: ' + res.warnings.join(' / '));

  // XML이 모두 올바른지
  const z = await JSZip.loadAsync(res.bytes);
  let bad = 0;
  for (const f of Object.keys(z.files).filter((n) => n.endsWith('.xml') || n.endsWith('.rels'))) {
    const errs = [];
    new DOMParser({ onError: (l, m) => errs.push(m) }).parseFromString(await z.file(f).async('string'), 'text/xml');
    if (errs.length) { bad++; console.log('   XML 오류', f, errs[0]); }
  }
  ok(bad === 0, '모든 XML 파일이 올바른 형식');

  // 다시 읽어서 값 확인
  const out = XLSX.read(res.bytes, { type: 'buffer' });
  const sh = (p) => out.SheetNames.find((n) => n.startsWith(p));
  const jin = out.Sheets[sh('2.')];
  ok(jin.F3 && jin.F3.v === '진로 탐색 활동에서 “직업 조사”를 수행함.\n진로 멘토링에 참여하여 성장함.', '진로 탭 1번 칸에 줄바꿈으로 합쳐 넣음');
  ok(jin.B3 && jin.B3.v === '김하나' && jin.B4.v === '이둘', '성명 채움');
  ok(jin.F4.v === '진로 독서 발표를 함.', '진로 탭 2번');
  ok(out.Sheets[sh('1.')].F3.v === '학급 자치회 활동에 참여함.', '자율 탭 1번');
  ok(jin.D3.v === 1500 && /LENB/.test(jin.E3.f || ''), '기존 기준 바이트·수식 보존');
  const st = out.Sheets[sh('자율&진로')];
  ok(st.D3.v === '진로탐색, 멘토링' && st.B3.v === '김하나', '참여현황 시트 채움');
  ok(out.SheetNames.length === 6, '시트 6개 유지');
  const wbxml = await z.file('xl/workbook.xml').async('string');
  ok(/fullCalcOnLoad="1"/.test(wbxml), '열 때 수식 재계산 설정');
  console.log('workbook.xml 끝부분:', wbxml.slice(-200));

  fs.writeFileSync(path.join(process.env.TEMP || '.', 'verify-out.xlsx'), res.bytes);
  console.log(fail ? `\n실패 ${fail}건` : '\n모두 통과');
  process.exit(fail ? 1 : 0);
})();
