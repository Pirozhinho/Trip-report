// Формирует пример .docx для проверки: node tests/render-docx.js out.docx
const fs = require('fs'), path = require('path'), vm = require('vm');
globalThis.Planner = require('../js/planner.js');
vm.runInThisContext(fs.readFileSync(path.join(__dirname, '../vendor/docx.iife.js'), 'utf8') + ';globalThis.docx = docx;');
const DocGen = require('../js/docgen.js');
const ctx = { window: {} };
for (const f of ['routes-default.js', 'settings-default.js'])
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '../js', f), 'utf8'), ctx);
const plan = Planner.buildPlan(ctx.window.DEFAULT_ROUTES,
  { fuel: 84.16, consumption: 8, startDate: '2026-04-01', endDate: '2026-04-30', odometerStart: 11500 }, {});
const doc = DocGen.buildDocument(docx, plan, ctx.window.DEFAULT_SETTINGS, { colored: true });
docx.Packer.toBuffer(doc).then(b => { fs.writeFileSync(process.argv[2] || 'out.docx', b); console.log('ok', plan.total); });
