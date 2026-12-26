// 檢查「寫入口」規則：訂貨網、驗收網寫試算表都要走 wrSet_／wrAppendRow_／wrDeleteBlock_。
// 用法：node tools/check-writes.js（有違規會列出來，結束碼 1）
const fs = require('fs'), path = require('path');
const files = ['order-site/Code.gs', 'receive-site/Code.gs'];
const bad = [];
for (const f of files) {
  const lines = fs.readFileSync(path.join(__dirname, '..', f), 'utf8').split('\n');
  lines.forEach((l, i) => {
    if (!/\.(setValues?|deleteRows?|appendRow)\(/.test(l)) return;
    if (/別的檔案/.test(l)) return;   // 寫別的檔案（備份、歷史匯出）不算
    if (/^function wr(Set|AppendRow|DeleteBlock)_|^\s*try \{ range\.setValues\(values\); \}/.test(l)) return;   // 寫入口本身
    bad.push(f + ':' + (i + 1) + '  ' + l.trim().slice(0, 120));
  });
}
if (bad.length) { console.log('❌ 這幾行沒有走寫入口：\n' + bad.join('\n')); process.exit(1); }
console.log('✅ 兩個網站的寫入都走寫入口');
