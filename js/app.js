/* Интерфейс приложения «Путевой лист» */
(function () {
  'use strict';
  const P = window.Planner;
  const $ = (s, el) => (el || document).querySelector(s);
  const $$ = (s, el) => Array.from((el || document).querySelectorAll(s));

  // ---------- хранилище (localStorage браузера) ----------
  const KEYS = { routes: 'pl.routes', settings: 'pl.settings', params: 'pl.params', calc: 'pl.calc' };
  function load(key, def) {
    try {
      const v = localStorage.getItem(key);
      return v ? JSON.parse(v) : def;
    } catch (e) { return def; }
  }
  function save(key, val) {
    try { localStorage.setItem(key, JSON.stringify(val)); }
    catch (e) { toast('Не удалось сохранить данные в браузере'); }
  }
  const clone = (o) => JSON.parse(JSON.stringify(o));

  let routes = load(KEYS.routes, null) || clone(window.DEFAULT_ROUTES);
  let settings = Object.assign(clone(window.DEFAULT_SETTINGS), load(KEYS.settings, {}));
  let params = Object.assign({}, P.DEFAULT_PARAMS, load(KEYS.params, {}));
  let calc = load(KEYS.calc, {});
  let plan = null;

  const saveRoutes = () => save(KEYS.routes, routes);
  const nextId = () => routes.reduce((m, r) => Math.max(m, r.id || 0), 0) + 1;

  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg; t.classList.remove('hidden');
    clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add('hidden'), 2600);
  }
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  // ---------- вкладки ----------
  $$('.tab').forEach(b => b.addEventListener('click', () => {
    $$('.tab').forEach(x => x.classList.toggle('active', x === b));
    $$('.panel').forEach(p => p.classList.toggle('active', p.id === 'tab-' + b.dataset.tab));
  }));

  // ================= РАСЧЁТ =================
  const calcForm = $('#calc-form');
  (function initCalc() {
    const today = new Date();
    const iso = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
    const defaults = {
      fuel: '', consumption: '', odometerStart: '',
      startDate: iso(new Date(today.getFullYear(), today.getMonth(), 1)),
      endDate: iso(new Date(today.getFullYear(), today.getMonth() + 1, 0)),
      includeWeekends: params.includeWeekends, colored: true,
    };
    const v = Object.assign(defaults, calc);
    for (const el of calcForm.elements) {
      if (!el.name || !(el.name in v)) continue;
      if (el.type === 'checkbox') el.checked = !!v[el.name]; else el.value = v[el.name];
    }
    updateOdoHint();
  })();

  function readCalc() {
    const f = calcForm.elements;
    return {
      fuel: f.fuel.value, consumption: f.consumption.value,
      startDate: f.startDate.value, endDate: f.endDate.value,
      odometerStart: f.odometerStart.value,
      includeWeekends: f.includeWeekends.checked, colored: f.colored.checked,
      lastOdometerEnd: calc.lastOdometerEnd,
    };
  }
  calcForm.addEventListener('change', () => { calc = readCalc(); save(KEYS.calc, calc); });

  function updateOdoHint() {
    const h = $('#odo-hint');
    const last = calc.lastOdometerEnd;
    if (last != null && String(last) !== calcForm.elements.odometerStart.value) {
      h.textContent = 'Подставить конечный пробег прошлого листа: ' + last;
      h.classList.remove('hidden');
    } else h.classList.add('hidden');
  }
  $('#odo-hint').addEventListener('click', () => {
    calcForm.elements.odometerStart.value = calc.lastOdometerEnd;
    calc = readCalc(); save(KEYS.calc, calc); updateOdoHint();
  });
  calcForm.elements.odometerStart.addEventListener('input', updateOdoHint);

  function runCalc() {
    const err = $('#calc-error');
    err.classList.add('hidden');
    calc = readCalc(); save(KEYS.calc, calc);
    try {
      plan = P.buildPlan(routes, calc, Object.assign({}, params, { includeWeekends: calc.includeWeekends }));
      renderPlan();
    } catch (e) {
      plan = null;
      $('#result').classList.add('hidden');
      err.textContent = e.message; err.classList.remove('hidden');
    }
  }
  calcForm.addEventListener('submit', (e) => { e.preventDefault(); runCalc(); });
  $('#btn-regen').addEventListener('click', runCalc);

  function renderPlan() {
    const over = plan.total - plan.target;
    const fmt = (n) => n.toLocaleString('ru-RU', { maximumFractionDigits: 1 });
    $('#summary').innerHTML = `
      <div><b>${fmt(plan.target)}</b><span>расчётный пробег, км</span></div>
      <div><b>${plan.total}</b><span>по маршрутам, км${over > 0.05 ? ' (+' + fmt(over) + ')' : ''}</span></div>
      <div><b>${plan.legs.length / 2}</b><span>поездок туда-обратно</span></div>
      <div><b>${plan.days.length}</b><span>дней с поездками</span></div>
      <div><b>${plan.odometerStart} → ${plan.odometerEnd}</b><span>одометр, км</span></div>`;
    const tb = $('#legs-table tbody');
    let html = '', n = 0;
    for (const day of plan.days) {
      day.legs.forEach((l, i) => {
        n++;
        html += `<tr class="${i === 0 ? 'day-start' : ''}">
          <td class="num">${n}</td>
          <td class="nowrap">${i === 0 ? P.fmtDate(l.date) : ''}</td>
          <td class="addr">${esc(l.from)}</td><td class="addr">${esc(l.to)}</td>
          <td class="num">${P.fmtHM(l.depart)}</td><td class="num">${P.fmtHM(l.arrive)}</td>
          <td class="num">${l.km}</td></tr>`;
      });
    }
    tb.innerHTML = html;
    $('#result').classList.remove('hidden');
  }

  $('#btn-excel').addEventListener('click', async () => {
    if (!plan) return;
    try {
      const wb = await window.XlsxGen.buildWorkbook(window.ExcelJS, window.TEMPLATE_XLSX, plan, settings,
        { colored: calcForm.elements.colored.checked });
      const blob = new Blob([await wb.xlsx.writeBuffer()],
        { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = window.XlsxGen.fileName(plan);
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 5000);
      calc.lastOdometerEnd = plan.odometerEnd; save(KEYS.calc, calc); updateOdoHint();
      toast('Файл сформирован: ' + a.download);
    } catch (e) {
      console.error(e);
      toast('Ошибка формирования файла: ' + e.message);
    }
  });

  // ================= МАРШРУТЫ =================
  const routeForm = $('#route-form');
  routeForm.elements.from.value = settings.baseAddress || '';
  routeForm.addEventListener('submit', (e) => {
    e.preventDefault();
    const f = routeForm.elements;
    const km = Math.round(+f.km.value);
    if (!(km > 0)) return toast('Укажите километраж');
    routes.push({ id: nextId(), from: f.from.value.trim(), to: f.to.value.trim(), km, active: true });
    saveRoutes(); renderRoutes();
    f.to.value = ''; f.km.value = '';
    toast('Маршрут добавлен');
  });

  let editingId = null;
  function renderRoutes() {
    const q = $('#routes-search').value.trim().toLowerCase();
    const list = routes.filter(r => !q || (r.from + ' ' + r.to).toLowerCase().includes(q));
    $('#routes-count').textContent = '(' + routes.length + ', используется ' + routes.filter(r => r.active !== false).length + ')';
    $('#routes-table tbody').innerHTML = list.map(r => r.id === editingId ? `
      <tr data-id="${r.id}">
        <td><input type="checkbox" data-act="toggle" ${r.active !== false ? 'checked' : ''}></td>
        <td><textarea rows="3" data-f="from">${esc(r.from)}</textarea></td>
        <td><textarea rows="3" data-f="to">${esc(r.to)}</textarea></td>
        <td><input type="number" min="1" step="1" data-f="km" value="${r.km}"></td>
        <td><div class="row-actions"><button class="small primary" data-act="save">Сохранить</button>
          <button class="small" data-act="cancel">Отмена</button></div></td>
      </tr>` : `
      <tr data-id="${r.id}" class="${r.active === false ? 'inactive' : ''}">
        <td><input type="checkbox" data-act="toggle" ${r.active !== false ? 'checked' : ''} title="Участвует в подборе"></td>
        <td class="addr">${esc(r.from)}</td><td class="addr">${esc(r.to)}</td>
        <td class="num">${r.km}</td>
        <td><div class="row-actions"><button class="small" data-act="edit">Изменить</button>
          <button class="small danger" data-act="del">Удалить</button></div></td>
      </tr>`).join('') || '<tr><td colspan="5" class="muted">Нет маршрутов</td></tr>';
  }
  $('#routes-search').addEventListener('input', renderRoutes);
  $('#routes-table').addEventListener('click', (e) => {
    const act = e.target.dataset.act;
    const tr = e.target.closest('tr');
    if (!act || !tr) return;
    const r = routes.find(x => x.id === +tr.dataset.id);
    if (!r) return;
    if (act === 'toggle') { r.active = e.target.checked; saveRoutes(); renderRoutes(); return; }
    if (act === 'edit') editingId = r.id;
    if (act === 'cancel') editingId = null;
    if (act === 'save') {
      const km = Math.round(+$('[data-f=km]', tr).value);
      const from = $('[data-f=from]', tr).value.trim(), to = $('[data-f=to]', tr).value.trim();
      if (!(km > 0) || !from || !to) return toast('Заполните адреса и километраж');
      Object.assign(r, { from, to, km });
      saveRoutes(); editingId = null; toast('Маршрут сохранён');
    }
    if (act === 'del') {
      if (!confirm('Удалить маршрут?\n\n' + r.to)) return;
      routes = routes.filter(x => x !== r); saveRoutes();
    }
    renderRoutes();
  });

  /** разбор текста, скопированного из Excel (TSV, ячейки с переносами — в кавычках) */
  function parseTSV(text) {
    const rows = []; let row = [], cur = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) {
        if (c === '"' && text[i + 1] === '"') { cur += '"'; i++; }
        else if (c === '"') q = false;
        else cur += c;
      } else if (c === '"' && cur === '') q = true;
      else if (c === '\t') { row.push(cur); cur = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(cur); rows.push(row); row = []; cur = '';
      } else cur += c;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }
  $('#btn-import-tsv').addEventListener('click', () => {
    const rows = parseTSV($('#import-text').value);
    let added = 0;
    for (const r of rows) {
      const cells = r.map(s => s.trim());
      while (cells.length && cells[cells.length - 1] === '') cells.pop();
      let from, to, km;
      if (cells.length >= 3) [from, to, km] = cells.slice(-3);
      else if (cells.length === 2) { from = settings.baseAddress; [to, km] = cells; }
      else continue;
      km = Math.round(parseFloat(String(km).replace(',', '.')));
      if (!(km > 0) || !to) continue;
      routes.push({ id: nextId(), from: from || settings.baseAddress, to, km, active: true });
      added++;
    }
    saveRoutes(); renderRoutes();
    if (added) $('#import-text').value = '';
    toast('Добавлено маршрутов: ' + added);
  });

  $('#btn-export').addEventListener('click', () => {
    const data = { app: 'putevoy-list', version: 1, routes, settings, params };
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'путевой-лист-резервная-копия.json';
    document.body.appendChild(a); a.click(); a.remove();
  });
  $('#file-import').addEventListener('change', async (e) => {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    try {
      const data = JSON.parse(await file.text());
      if (!Array.isArray(data.routes)) throw new Error('нет списка маршрутов');
      if (!confirm('Заменить текущие маршруты, реквизиты и параметры данными из файла?')) return;
      routes = data.routes.filter(r => r && r.to && +r.km > 0)
        .map((r, i) => ({ id: i + 1, from: String(r.from || ''), to: String(r.to), km: Math.round(+r.km), active: r.active !== false }));
      settings = Object.assign(clone(window.DEFAULT_SETTINGS), data.settings || {});
      params = Object.assign({}, P.DEFAULT_PARAMS, data.params || {});
      saveRoutes(); save(KEYS.settings, settings); save(KEYS.params, params);
      renderRoutes(); renderSettings(); renderParams();
      toast('Данные загружены');
    } catch (err) { toast('Не удалось прочитать файл: ' + err.message); }
  });
  $('#btn-reset-routes').addEventListener('click', () => {
    if (!confirm('Заменить текущую базу маршрутов первоначальной? Добавленные маршруты будут удалены.')) return;
    routes = clone(window.DEFAULT_ROUTES); saveRoutes(); renderRoutes();
  });

  // ================= РЕКВИЗИТЫ =================
  const SETTINGS_FIELDS = [
    ['orgFull', 'Организация: наименование, адрес, телефон', true],
    ['okpo', 'Код по ОКПО'],
    ['orgShort', 'Организация (кратко, раздел «Задание водителю»)'],
    ['carBrand', 'Марка автомобиля'],
    ['plate', 'Государственный номерной знак'],
    ['garageNo', 'Гаражный номер'],
    ['workerFull', 'Работник (фамилия, имя, отчество)'],
    ['workerShort', 'Подпись в таблице поездок (оборотная сторона)'],
    ['tabNo', 'Табельный номер'],
    ['position', 'Должность, подразделение'],
    ['license', 'Удостоверение N'],
    ['licenseClass', 'Класс'],
    ['disposal', 'В распоряжение (наименование)'],
    ['purpose', 'Цель поездки'],
    ['directorTitle', 'Должность руководителя'],
    ['directorName', 'Руководитель (расшифровка подписи)'],
    ['accountantTitle', 'Расчёт произвёл — должность'],
    ['accountantName', 'Расчёт произвёл — расшифровка подписи'],
    ['customerCode', 'Код заказчика (в таблице поездок)'],
    ['baseAddress', 'Адрес парковки (по умолчанию для новых маршрутов)', true],
  ];
  function renderSettings() {
    $('#settings-fields').innerHTML = SETTINGS_FIELDS.map(([k, label, multi]) => `
      <label>${esc(label)}${multi
        ? `<textarea name="${k}" rows="2">${esc(settings[k])}</textarea>`
        : `<input name="${k}" value="${esc(settings[k])}">`}</label>`).join('');
  }
  $('#settings-form').addEventListener('input', (e) => {
    if (!e.target.name) return;
    settings[e.target.name] = e.target.value;
    save(KEYS.settings, settings);
    if (e.target.name === 'baseAddress') routeForm.elements.from.value = e.target.value;
  });
  $('#btn-reset-settings').addEventListener('click', () => {
    if (!confirm('Вернуть реквизиты по умолчанию?')) return;
    settings = clone(window.DEFAULT_SETTINGS); save(KEYS.settings, settings); renderSettings();
  });

  // ================= ПАРАМЕТРЫ =================
  const paramsForm = $('#params-form');
  function renderParams() {
    for (const el of paramsForm.elements) if (el.name && el.name in params) el.value = params[el.name];
  }
  paramsForm.addEventListener('change', (e) => {
    const el = e.target;
    if (!el.name) return;
    params[el.name] = el.type === 'number' ? +el.value : el.value;
    save(KEYS.params, params);
  });
  $('#btn-reset-params').addEventListener('click', () => {
    params = Object.assign({}, P.DEFAULT_PARAMS); save(KEYS.params, params); renderParams();
  });

  renderRoutes(); renderSettings(); renderParams();
})();
