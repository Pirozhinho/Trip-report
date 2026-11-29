// Запуск: node tests/planner.test.js
const assert = require('assert');
const vm = require('vm');
const fs = require('fs');
const path = require('path');
const P = require('../js/planner.js');
const ctx = { window: {} };
vm.runInNewContext(fs.readFileSync(path.join(__dirname, '../js/routes-default.js'), 'utf8'), ctx);
const routes = ctx.window.DEFAULT_ROUTES;

const cases = [
  { fuel: 84.16, consumption: 8, startDate: '2026-04-01', endDate: '2026-04-30', odometerStart: 11500 },
  { fuel: 10, consumption: 9.5, startDate: '2026-04-01', endDate: '2026-04-30', odometerStart: 0 },
  { fuel: 300, consumption: 7.2, startDate: '2026-03-01', endDate: '2026-03-31', odometerStart: 5000 },
  { fuel: 45, consumption: 8, startDate: '2026-05-04', endDate: '2026-05-08', odometerStart: 100 },
  { fuel: 3, consumption: 10, startDate: '2026-05-04', endDate: '2026-05-04', odometerStart: 100 },
];
for (const c of cases) {
  for (let rep = 0; rep < 50; rep++) {
    const plan = P.buildPlan(routes, c, {});
    const target = Math.ceil(c.fuel / c.consumption * 100 - 1e-9);
    const sum = plan.legs.reduce((s, l) => s + l.km, 0);
    assert.strictEqual(sum, plan.total);
    assert.ok(plan.total >= target, 'покрытие');
    assert.ok(plan.total - target <= 1, `превышение ${plan.total - target} для ${target}`);
    assert.strictEqual(plan.odometerEnd - plan.odometerStart, plan.total);
    for (const day of plan.days) {
      const first = day.legs[0].depart;
      assert.ok(first >= 540 && first <= 600, 'старт в 9:00–10:00');
      const wd = day.legs[0].date.getDay();
      assert.ok(wd !== 0 && wd !== 6, 'без выходных');
      let prev = 0;
      for (const l of day.legs) {
        assert.strictEqual(l.depart % 5, 0); assert.strictEqual(l.arrive % 5, 0);
        assert.ok(l.depart >= prev); prev = l.arrive;
        const speed = l.km / ((l.arrive - l.depart) / 60);
        const tol = l.km < 15 ? 1.6 : 1.001; assert.ok(speed >= 52 / tol && speed <= 78 * tol, 'скорость ' + speed);
      }
      assert.ok(prev <= 21 * 60, 'возврат до 21:00');
      assert.strictEqual(day.legs[0].from, day.legs[day.legs.length - 1].to);
    }
  }
  const plan = P.buildPlan(routes, c, {});
  console.log(`топливо ${c.fuel} л, расход ${c.consumption}: цель ${plan.target.toFixed(1)} км, подобрано ${plan.total} км, ` +
    `поездок ${plan.legs.length / 2}, дней ${plan.days.length}`);
}
console.log('OK');
