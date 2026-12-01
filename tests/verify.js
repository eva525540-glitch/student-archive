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
const dept = XLSX.read(XLSX.write(deptWb, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
const parsed = Core.parseActivityWorkbook(dept, XLSX);
ok(parsed.entries.length === 6, `활동 6건 읽음 (${parsed.entries.length})`);
ok(parsed.entries[0].num === 1 && parsed.entries[0].name === '김하나' && parsed.entries[0].area === '진로', '번호·이름·영역 인식');
ok(parsed.entries.find((e) => e.num === 3).area === null, "모르는 영역('체육')은 미분류");
ok(Core.classKey(parsed.entries[0]) === '3-2', '학급 키 3-2');

// 3) 양식에 채워서 내보내기
(async () => {
  const tpl = fs.readFileSync(path.join(root, '생기부 입력용(바이트 계산).xlsx'));
  const joined = Core.joinTexts(parsed.entries.filter((e) => e.area === '진로' && e.num === 1).map((e) => e.text));
  const res = await Core.exportWorkbook(JSZip, tpl, {
    areas: { 진로: { 1: joined, 2: '진로 독서 발표를 함.', 40: '밖' }, 자율: { 1: '학급 자치회 활동에 참여함.' } },
    names: { 1: '김하나', 2: '이둘' },
    status: { 진로: { 1: '진로탐색, 멘토링' } },
  });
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
