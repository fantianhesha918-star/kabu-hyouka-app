// docs/index.html の app-version を現在時刻に書き換える(公開のたびに実行。画面側が「新しい版があります」を出す目印)
const fs = require('fs'), p = require('path').join(__dirname, 'docs', 'index.html');
let s = fs.readFileSync(p, 'utf8');
const v = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
if (!/<meta name="app-version" content="[^"]*">/.test(s)) { console.error('app-version meta not found'); process.exit(1); }
s = s.replace(/<meta name="app-version" content="[^"]*">/, '<meta name="app-version" content="' + v + '">');
fs.writeFileSync(p, s);
console.log('app-version', v);
