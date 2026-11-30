// Швидка перевірка: генерує обидва документи з даних-зразків у tests/out/
// Запуск: npm test
const fs = require('fs'), path = require('path');
global.TLPUtil = require('../www/js/util.js');
global.TLPSchema = require('../www/js/schema.js');
const R = require('../www/js/report.js'), D = require('../www/js/docx.js'), SC = global.TLPSchema;

const S = { created: new Date().toISOString(), v: {}, saved: {} };
let errors = 0;
for (const st of SC.STEPS) {
  const e = st.validate ? st.validate(S) : [];
  if (e.length) { errors++; console.log('✗', st.num, e); } else console.log('✓', st.num);
  S.saved[st.id] = new Date().toISOString();
}
const out = path.join(__dirname, 'out'); fs.mkdirSync(out, { recursive: true });
fs.writeFileSync(path.join(out, 'TLP.docx'), D.buildDocx(R.buildReportBlocks(S), { author: R.author(S) }));
fs.writeFileSync(path.join(out, 'TLP_Timeline_A3.docx'), D.buildDocx(R.buildTimelineBlocks(S), { page: D.A3_LANDSCAPE }));
console.log(errors ? `Помилок: ${errors}` : 'Усі кроки валідні. Документи: tests/out/');
process.exit(errors ? 1 : 0);
