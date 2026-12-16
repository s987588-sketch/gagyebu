// 배포용 _site 폴더를 만든다: 허용 목록에 있는 사이트 파일만 복사(글 파일은 줄바꿈 LF로).
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..'), out = path.join(root, '_site');
const files = ['index.html', 'manifest.webmanifest', 'icon.svg', 'apple-touch-icon.png', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png'];
fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(out);
for (const f of files) {
  let b = fs.readFileSync(path.join(root, f));
  if (!f.endsWith('.png')) b = Buffer.from(b.toString('utf8').replace(/\r\n/g, '\n'), 'utf8');
  fs.writeFileSync(path.join(out, f), b);
}
console.log('_site: ' + files.length + '개 파일');
