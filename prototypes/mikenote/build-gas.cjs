/* Run with Node.js. The output directory is independent of the static demo. */
const fs = require('node:fs');
const path = require('node:path');
const read = name => fs.readFileSync(path.join(__dirname,name),'utf8');
const out = path.resolve(process.argv[2] || path.join(__dirname,'../..'));
fs.mkdirSync(out,{recursive:true});
const html = read('index.html')
  .replace('const LIVE_GAS = false;', 'const LIVE_GAS = true;')
  .replace('<span class="demo-label">DEMO</span>', '')
  .replace('デモの記録は再読み込みで消えます','勤怠ログに保存されます')
  .replace('設定はこのブラウザに保存されます。','設定は同じ勤怠DBの利用者で共有されます。')
  .replace('みけのて デモ','みけのて');
if (!html.includes('const LIVE_GAS = true;')) throw Error('GASモードに切り替えられません');
let server = read('server.gs').replace("setTitle('勤怠・請求メモ')","setTitle('みけのて')");
server += '\nfunction getCatArt(key) {\n  switch (key) {\n';
for (const name of ['dawn','morning','day','office','night','paycat']) {
  const file = fs.readFileSync(path.join(__dirname,name+'.webp'));
  const key = name === 'office' ? 'evening' : name;
  const chunks = file.toString('base64').match(/.{1,2048}/g);
  server += "    case '"+key+"': return 'data:image/webp;base64,' + [\n      "+
    chunks.map(chunk=>JSON.stringify(chunk)).join(',\n      ')+"\n    ].join('');\n";
}
server += "    default: throw new Error('画像を選択してください');\n  }\n}\n";
fs.writeFileSync(path.join(out,'Code.gs'),server);
fs.writeFileSync(path.join(out,'Index.html'),html);
