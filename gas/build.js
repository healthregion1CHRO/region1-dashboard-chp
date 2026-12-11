// สร้าง Orgs.gs จากรายชื่อหน่วยงานใน index.html (รัน: node gas/build.js ก่อน clasp push)
const fs = require('fs'), path = require('path');
const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const m = html.match(/const ORGS=(\[\[[\s\S]*?\]\]);/);
if (!m) throw new Error('ไม่พบ const ORGS ใน index.html');
const ORGS = eval(m[1]);
fs.writeFileSync(path.join(__dirname, 'Orgs.gs'), '// สร้างอัตโนมัติจาก index.html (gas/build.js) — อย่าแก้ด้วยมือ\nconst ORGS = ' + JSON.stringify(ORGS) + ';\n');
console.log('Orgs.gs:', ORGS.length, 'หน่วยงาน');
