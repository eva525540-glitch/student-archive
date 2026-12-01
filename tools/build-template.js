// 내보내기 양식과 내려받기용 부서별 양식을 앱에 내장한다. 파일을 바꾸면 `node tools/build-template.js` 를 다시 실행.
//  - src/template.js    : 내보낼 때 채우는 '생기부 입력용(바이트 계산)' 양식
//  - src/dept-forms.js  : 화면에서 내려받는 부서별 양식 (첫 번째가 기본)
const fs = require('fs');
const path = require('path');
const root = path.join(__dirname, '..');
const b64 = (name) => fs.readFileSync(path.join(root, name)).toString('base64');

const tpl = '생기부 입력용(바이트 계산).xlsx';
fs.writeFileSync(
  path.join(root, 'src', 'template.js'),
  `// 자동 생성 파일 - tools/build-template.js\nwindow.TEMPLATE_NAME = ${JSON.stringify(tpl)};\nwindow.TEMPLATE_B64 = "${b64(tpl)}";\n`
);

const forms = [
  { name: '부서별 양식.xlsx', label: '부서별 양식' },   // 기본
  { name: '부서별 양식2.xlsx', label: '양식2' },
  { name: '부서별양식3.xlsx', label: '양식3' },
].filter((f) => fs.existsSync(path.join(root, f.name)));
fs.writeFileSync(
  path.join(root, 'src', 'dept-forms.js'),
  `// 자동 생성 파일 - tools/build-template.js\nwindow.DEPT_FORMS = ${JSON.stringify(forms.map((f) => ({ ...f, b64: b64(f.name) })))};\n`
);
console.log('src/template.js, src/dept-forms.js 생성 (부서별 양식 ' + forms.length + '개)');
