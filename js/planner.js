/*
 * Расчёт: пробег по топливу, подбор маршрутов, раскладка по датам и времени.
 * Модуль не зависит от интерфейса и работает и в браузере, и в Node (для тестов).
 */
(function (root) {
  'use strict';

  const DEFAULT_PARAMS = {
    speed: 65,          // средняя скорость, км/ч
    speedVar: 20,       // разброс скорости, ±%
    startFrom: '09:00', // окно начала первого маршрута дня
    startTo: '10:00',
    stayMin: 30,        // стоянка в пункте назначения, мин
    stayMax: 120,
    gapMin: 30,         // перерыв на парковке между поездками одного дня, мин
    gapMax: 90,
    dayEnd: '21:00',    // возвращение на парковку не позже
    maxPerDay: 3,       // максимум поездок (туда-обратно) в день
    includeWeekends: false,
    step: 5,            // округление времени, мин
  };

  // ---------- утилиты ----------
  function randInt(a, b) { return a + Math.floor(Math.random() * (b - a + 1)); }
  function shuffle(arr) {
    const a = arr.slice();
    for (let i = a.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [a[i], a[j]] = [a[j], a[i]];
    }
    return a;
  }
  function roundTo(min, step) { return Math.max(step, Math.round(min / step) * step); }
  /** случайное значение в [a, b], кратное step */
  function randStep(a, b, step) {
    const lo = Math.ceil(a / step), hi = Math.floor(b / step);
    if (hi < lo) return Math.round(a / step) * step;
    return randInt(lo, hi) * step;
  }
  function parseHM(s) {
    const m = /^(\d{1,2}):(\d{2})$/.exec(String(s).trim());
    if (!m) throw new Error('Неверное время: ' + s);
    return +m[1] * 60 + +m[2];
  }
  function fmtHM(min) {
    const h = Math.floor(min / 60), m = min % 60;
    return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
  }
  /** 'YYYY-MM-DD' -> Date (локальная полночь) */
  function parseDate(s) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
    if (!m) throw new Error('Неверная дата: ' + s);
    return new Date(+m[1], +m[2] - 1, +m[3]);
  }
  function fmtDate(d) {
    return String(d.getDate()).padStart(2, '0') + '.' +
      String(d.getMonth() + 1).padStart(2, '0') + '.' + d.getFullYear();
  }

  function targetDistance(fuel, consumption) {
    return fuel / consumption * 100;
  }

  function availableDays(startStr, endStr, includeWeekends) {
    const start = parseDate(startStr), end = parseDate(endStr);
    if (end < start) throw new Error('Дата окончания раньше даты начала');
    const days = [];
    for (let d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
      const wd = d.getDay();
      if (!includeWeekends && (wd === 0 || wd === 6)) continue;
      days.push(new Date(d));
    }
    return days;
  }

  // ---------- подбор маршрутов ----------
  /**
   * Подбирает набор поездок «туда и обратно» с суммарным пробегом не меньше target
   * и минимально возможным превышением (в идеале — ровно target).
   * Возвращает { trips: [route...], total }.
   */
  function selectTrips(routes, target, opts) {
    opts = opts || {};
    const attempts = opts.attempts || 300;
    const maxTrips = opts.maxTrips || Infinity;
    const R = routes.filter(r => r.km > 0);
    if (!R.length) throw new Error('В базе нет активных маршрутов');
    const T = Math.ceil(target - 1e-9);
    const L = R.map(r => 2 * Math.round(r.km));
    const maxL = Math.max(...L);

    let best = null;
    for (let a = 0; a < attempts; a++) {
      const usage = new Array(R.length).fill(0);
      const picks = [];
      let rem = T;
      // 1) случайный набор, пока остаток велик (с поощрением разнообразия)
      const stopAt = randInt(0, 1) ? maxL : 2 * maxL;
      while (rem > stopAt) {
        const cand = [];
        let wsum = 0;
        for (let i = 0; i < R.length; i++) {
          if (L[i] > rem) continue;
          const w = 1 / (1 + 2 * usage[i]);
          cand.push([i, w]); wsum += w;
        }
        if (!cand.length) break;
        let x = Math.random() * wsum, idx = cand[cand.length - 1][0];
        for (const [i, w] of cand) { x -= w; if (x <= 0) { idx = i; break; } }
        picks.push(idx); usage[idx]++; rem -= L[idx];
      }
      // 2) добор остатка динамикой: точная сумма с минимумом поездок
      const lim = Math.max(rem, 0) + maxL;
      const cnt = new Array(lim + 1).fill(Infinity), from = new Array(lim + 1).fill(-1);
      cnt[0] = 0;
      const order = shuffle(R.map((_, i) => i));
      for (let s = 1; s <= lim; s++) {
        for (const i of order) {
          if (L[i] <= s && cnt[s - L[i]] + 1 < cnt[s]) { cnt[s] = cnt[s - L[i]] + 1; from[s] = i; }
        }
      }
      let s = Math.max(rem, 0);
      while (s <= lim && cnt[s] === Infinity) s++;
      if (s > lim) continue;
      const total = T - rem + s;
      for (let k = s; k > 0; k -= L[from[k]]) picks.push(from[k]);

      const over = total - T;
      const score = over * 1e6 + (picks.length > maxTrips ? 1e5 + picks.length : 0);
      if (!best || score < best.score) best = { score, picks: picks.slice(), total };
      if (score === 0) break;
    }
    if (!best) throw new Error('Не удалось подобрать маршруты');
    return { trips: shuffle(best.picks.map(i => R[i])), total: best.total, target: T };
  }

  // ---------- расписание ----------
  /** длительность пути: случайное кратное step в пределах скорости speed ±speedVar% */
  function legDuration(km, p) {
    const lo = km / (p.speed * (1 + p.speedVar / 100)) * 60;
    const hi = km / (p.speed * (1 - p.speedVar / 100)) * 60;
    const a = Math.ceil(lo / p.step), b = Math.floor(hi / p.step);
    if (a <= b) return Math.max(p.step, randInt(a, b) * p.step);
    return roundTo((lo + hi) / 2, p.step); // интервал уже шага — ближайшее значение
  }

  function makeDurations(trip, p) {
    const out = legDuration(trip.km, p);
    const back = legDuration(trip.km, p);
    const stay = randStep(p.stayMin, p.stayMax, p.step);
    return { out, stay, back, total: out + stay + back };
  }

  /** k дней из списка, равномерно по периоду со случайным сдвигом */
  function spreadDays(days, k) {
    if (k >= days.length) return days.slice();
    const res = [];
    for (let i = 0; i < k; i++) {
      const a = Math.floor(i * days.length / k), b = Math.floor((i + 1) * days.length / k) - 1;
      res.push(days[randInt(a, Math.max(a, b))]);
    }
    return res;
  }

  function trySchedule(trips, days, p) {
    const startFrom = parseHM(p.startFrom), startTo = parseHM(p.startTo), dayEnd = parseHM(p.dayEnd);
    const window = dayEnd - startTo;
    // длительности; слишком длинную поездку перегенерируем
    const items = trips.map(t => {
      for (let i = 0; i < 200; i++) {
        const d = makeDurations(t, p);
        if (d.total <= window) return { route: t, d };
      }
      throw new Error('Маршрут «' + t.to.split('\n')[0] + '» (' + t.km +
        ' км) не помещается в рабочий день. Увеличьте время возвращения или скорость.');
    });
    if (items.length > days.length * p.maxPerDay) {
      throw new Error('Не хватает дней: нужно ' + items.length + ' поездок, а доступно ' +
        days.length + ' дн. × ' + p.maxPerDay + ' поездок в день.');
    }
    const k = Math.min(days.length, items.length);
    const chosen = new Set(spreadDays(days, k).map(d => d.getTime()));
    const reserve = days.filter(d => !chosen.has(d.getTime()));
    const mkDay = date => ({ date, start: randStep(startFrom, startTo, p.step), list: [], used: 0 });
    const plan = days.filter(d => chosen.has(d.getTime())).map(mkDay);

    items.sort((a, b) => b.d.total - a.d.total);
    for (const it of items) {
      const fits = day => day.list.length < p.maxPerDay &&
        day.start + day.used + (day.list.length ? p.gapMax : 0) + it.d.total <= dayEnd;
      let cand = plan.filter(fits);
      if (!cand.length) {
        while (reserve.length && !cand.length) {
          const nd = mkDay(reserve.splice(randInt(0, reserve.length - 1), 1)[0]);
          plan.push(nd);
          if (fits(nd)) cand = [nd];
        }
        if (!cand.length) return null;
      }
      const minCnt = Math.min(...cand.map(x => x.list.length));
      cand = cand.filter(x => x.list.length === minCnt);
      const minUsed = Math.min(...cand.map(x => x.used));
      cand = cand.filter(x => x.used === minUsed);
      const day = cand[randInt(0, cand.length - 1)];
      day.used += (day.list.length ? p.gapMax : 0) + it.d.total;
      day.list.push(it);
    }

    plan.sort((a, b) => a.date - b.date);
    const legs = [];
    const days_ = [];
    for (const day of plan) {
      if (!day.list.length) continue;
      let t = day.start;
      const dayLegs = [];
      shuffle(day.list).forEach((it, i) => {
        if (i > 0) t += randStep(p.gapMin, p.gapMax, p.step);
        const r = it.route;
        dayLegs.push({ date: day.date, from: r.from, to: r.to, depart: t, arrive: t + it.d.out, km: r.km, routeId: r.id });
        t += it.d.out + it.d.stay;
        dayLegs.push({ date: day.date, from: r.to, to: r.from, depart: t, arrive: t + it.d.back, km: r.km, routeId: r.id });
        t += it.d.back;
      });
      legs.push(...dayLegs);
      days_.push({ date: day.date, legs: dayLegs });
    }
    return { legs, days: days_ };
  }

  function schedule(trips, days, params) {
    const p = normalizeParams(params);
    for (let i = 0; i < 100; i++) {
      const res = trySchedule(trips, days, p);
      if (res) return res;
    }
    throw new Error('Не удалось разложить поездки по дням: увеличьте период, ' +
      'число поездок в день или время возвращения.');
  }

  /**
   * Полный расчёт.
   * input: { fuel, consumption, startDate, endDate, odometerStart }
   */
  function normalizeParams(params) {
    const p = Object.assign({}, DEFAULT_PARAMS, params);
    for (const k of ['speed', 'speedVar', 'stayMin', 'stayMax', 'gapMin', 'gapMax', 'maxPerDay', 'step']) {
      p[k] = Number(p[k]);
      if (!isFinite(p[k]) || p[k] < 0) p[k] = DEFAULT_PARAMS[k];
    }
    if (p.speed <= 0) p.speed = DEFAULT_PARAMS.speed;
    p.speedVar = Math.min(p.speedVar, 90);
    p.maxPerDay = Math.max(1, Math.floor(p.maxPerDay));
    p.step = Math.max(1, p.step);
    const swap = (a, b, f) => { if (f(p[a]) > f(p[b])) [p[a], p[b]] = [p[b], p[a]]; };
    swap('stayMin', 'stayMax', Number); swap('gapMin', 'gapMax', Number); swap('startFrom', 'startTo', parseHM);
    if (parseHM(p.dayEnd) <= parseHM(p.startTo)) throw new Error('Время возвращения должно быть позже окна начала поездок');
    return p;
  }

  function buildPlan(routes, input, params) {
    const p = normalizeParams(params);
    const fuel = +input.fuel, cons = +input.consumption;
    if (!(fuel > 0)) throw new Error('Укажите объём топлива');
    if (!(cons > 0)) throw new Error('Укажите средний расход');
    const days = availableDays(input.startDate, input.endDate, p.includeWeekends);
    if (!days.length) throw new Error('В выбранном периоде нет подходящих дней');
    const target = targetDistance(fuel, cons);
    const active = routes.filter(r => r.active !== false);
    const sel = selectTrips(active, target, { maxTrips: days.length * p.maxPerDay });
    const sch = schedule(sel.trips, days, p);
    const odoStart = Math.round(+input.odometerStart || 0);
    return {
      input: Object.assign({}, input),
      target,
      total: sel.total,
      legs: sch.legs,
      days: sch.days,
      odometerStart: odoStart,
      odometerEnd: odoStart + sel.total,
    };
  }

  const api = {
    DEFAULT_PARAMS, buildPlan, selectTrips, schedule, availableDays, targetDistance,
    fmtHM, fmtDate, parseDate, parseHM,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Planner = api;
})(typeof window !== 'undefined' ? window : globalThis);
