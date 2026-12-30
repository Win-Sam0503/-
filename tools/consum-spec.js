// 消耗品尺寸：Index.html 的 CONSUM_INFO 是正本，Code.gs 的 CONSUM_SPEC（Email、LINE 叫貨單用）照它產生。
// 用法：node tools/consum-spec.js         檢查兩邊一不一樣
//       node tools/consum-spec.js write   重新產生 Code.gs 那一份
const fs = require('fs'), path = require('path'), dir = path.join(__dirname, '..', 'order-site');
const html = fs.readFileSync(path.join(dir, 'Index.html'), 'utf8'), gsf = path.join(dir, 'Code.gs'), gs = fs.readFileSync(gsf, 'utf8');
const info = eval('(' + html.match(/  var CONSUM_INFO = (\{[\s\S]*?\n  \});/)[1] + ')');
const body = Object.keys(info).map(function (n) {
  const f = info[n].split('|'), pack = (f[1] || '').split('・').filter(function (x) { return x && !/倉庫|示意圖|^1.$/.test(x); }).join('・');
  const vs = (f[4] || '').split(',').filter(Boolean).map(function (v) { return v.split('=')[0]; });
  const s = [pack, vs.join(','), f[5] || ''].join('|').replace(/\|+$/, '');
  return s ? "  '" + n + "': '" + s + "'" : '';
}).filter(Boolean).join(',\n');
const want = '/*CONSUM_SPEC*/const CONSUM_SPEC = {\n' + body + '\n};/*END*/', re = /\/\*CONSUM_SPEC\*\/[\s\S]*?\/\*END\*\//, now = (gs.match(re) || [''])[0];
if (process.argv[2] === 'write') { if (!now) throw new Error('Code.gs 找不到 CONSUM_SPEC 的位置'); fs.writeFileSync(gsf, gs.replace(re, function () { return want; })); console.log('✅ 已更新'); }
else if (now === want) console.log('✅ 消耗品尺寸兩邊一樣');
else { console.log('❌ 消耗品尺寸不一樣，請跑 node tools/consum-spec.js write'); process.exit(1); }
