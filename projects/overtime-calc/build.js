// src/app.html 에 ExcelJS·계산 로직을 넣어 인터넷 없이 열리는 HTML 한 파일을 만든다.
const fs = require('fs');
const path = require('path');

const root = __dirname;
const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');
const guard = (name, code) => {
  if (/<\/script/i.test(code)) throw new Error(name + ' 안에 </script 문자열이 있어 인라인할 수 없습니다.');
  return code;
};

const exceljs = guard('exceljs', read('node_modules/exceljs/dist/exceljs.min.js'));
const core = guard('core', read('src/core.js'));
const io = guard('io', read('src/xlsx-io.js'));

const html = read('src/app.html')
  .replace('/*@@EXCELJS@@*/', () => exceljs)
  .replace('/*@@CORE@@*/', () => core)
  .replace('/*@@IO@@*/', () => io);

fs.mkdirSync(path.join(root, 'dist'), { recursive: true });
const out = path.join(root, 'dist', '초과근무계산기.html');
fs.writeFileSync(out, html);
console.log('생성:', out, (html.length / 1024).toFixed(0) + 'KB');
