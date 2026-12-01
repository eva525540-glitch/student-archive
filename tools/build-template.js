// 양식(생기부 입력용(바이트 계산).xlsx)을 src/template.js 로 내장한다.
// 양식을 바꾸면 `node tools/build-template.js` 를 다시 실행.
const fs = require('fs');
const path = require('path');
const root = path.join(__dirname, '..');
const name = '생기부 입력용(바이트 계산).xlsx';
const b64 = fs.readFileSync(path.join(root, name)).toString('base64');
fs.writeFileSync(
  path.join(root, 'src', 'template.js'),
  `// 자동 생성 파일 - tools/build-template.js\nwindow.TEMPLATE_NAME = ${JSON.stringify(name)};\nwindow.TEMPLATE_B64 = "${b64}";\n`
);
console.log('src/template.js 생성', Math.round(b64.length / 1024) + 'KB');
