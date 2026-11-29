// Формирует пример .xlsx для проверки: node tests/render-xlsx.js out.xlsx [поездок_минимум]
const fs = require('fs'), path = require('path'), vm = require('vm');
globalThis.Planner = require('../js/planner.js');
const ExcelJS = require(path.join(__dirname, '../vendor/exceljs.min.js'));
const XlsxGen = require('../js/xlsxgen.js');
const ctx = { window: {} };
for (const f of ['routes-default.js', 'settings-default.js', 'template-xlsx.js'])
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '../js', f), 'utf8'), ctx);
const fuel = +(process.argv[3] || 84.16);
const plan = Planner.buildPlan(ctx.window.DEFAULT_ROUTES,
  { fuel, consumption: 8, startDate: '2026-04-01', endDate: '2026-04-30', odometerStart: 11500 }, {});
XlsxGen.buildWorkbook(ExcelJS, ctx.window.TEMPLATE_XLSX, plan, ctx.window.DEFAULT_SETTINGS, { colored: true })
  .then(wb => wb.xlsx.writeBuffer())
  .then(b => { fs.writeFileSync(process.argv[2] || 'out.xlsx', Buffer.from(b)); console.log('ok: км', plan.total, 'строк', plan.legs.length); });
