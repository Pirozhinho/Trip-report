/*
 * Формирование путевого листа в формате Excel (.xlsx) на основе шаблона —
 * копии образца «Путевой лист» (js/template-xlsx.js). В шаблоне меняются только значения,
 * всё оформление (шрифты, рамки, объединения, ширины, параметры печати) берётся из образца.
 * Использует библиотеку ExcelJS (vendor/exceljs.min.js).
 */
(function (root) {
  'use strict';

  const FIRST_ROW = 7;   // первая строка таблицы поездок на оборотной стороне
  const BASE_ROWS = 6;   // строк таблицы в шаблоне
  const LAST_COL = 29;   // колонка AC
  const BACK_SHEET = 'Оборотн.стор';

  function base64ToBytes(b64) {
    if (typeof Buffer !== 'undefined') return Buffer.from(b64, 'base64');
    const bin = atob(b64), out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  const parseRange = (rng) => {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(rng);
    return { c1: m[1], r1: +m[2], c2: m[3], r2: +m[4] };
  };

  /** Вставляет count строк перед строкой `at`, сохраняя объединения ниже */
  function insertRows(ws, at, count) {
    const below = ws.model.merges.filter(r => parseRange(r).r1 >= at);
    below.forEach(r => ws.unMergeCells(r));
    const heights = [];
    for (let r = at; r <= ws.rowCount; r++) heights.push(ws.getRow(r).height);
    ws.spliceRows(at, 0, ...Array.from({ length: count }, () => []));
    heights.forEach((h, i) => { ws.getRow(at + count + i).height = h; });
    below.forEach(r => {
      const p = parseRange(r);
      ws.mergeCells(`${p.c1}${p.r1 + count}:${p.c2}${p.r2 + count}`);
    });
  }

  /** Копирует оформление и объединения строки src в строку dst */
  function cloneRowFormat(ws, src, dst) {
    const s = ws.getRow(src), d = ws.getRow(dst);
    d.height = s.height;
    for (let c = 1; c <= LAST_COL; c++) d.getCell(c).style = JSON.parse(JSON.stringify(s.getCell(c).style || {}));
    ws.model.merges.map(parseRange).filter(p => p.r1 === src && p.r2 === src)
      .forEach(p => ws.mergeCells(`${p.c1}${dst}:${p.c2}${dst}`));
  }

  /** Оценка высоты строки (пт) по самому длинному адресу: Excel не подбирает высоту объединённых ячеек */
  function rowHeight(texts, charsPerLine) {
    let lines = 2;
    for (const t of texts) {
      const n = String(t).split('\n').reduce((s, part) => s + Math.max(1, Math.ceil(part.length / charsPerLine)), 0);
      lines = Math.max(lines, n);
    }
    return Math.max(36, lines * 11 + 8);
  }

  /**
   * Возвращает ExcelJS.Workbook, заполненный по плану.
   * opts.colored === false — весь текст чёрный.
   */
  async function buildWorkbook(ExcelJS, templateB64, plan, S, opts) {
    const P = root.Planner;
    const colored = !opts || opts.colored !== false;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(base64ToBytes(templateB64));
    const front = wb.worksheets[0];
    const back = wb.getWorksheet(BACK_SHEET) || wb.worksheets[1];

    const start = P.parseDate(plan.input.startDate), end = P.parseDate(plan.input.endDate);
    const mm = String(start.getMonth() + 1).padStart(2, '0');
    const legs = plan.legs;
    const last = legs[legs.length - 1];

    /** Записать значение, сохранив оформление ячейки */
    function put(ws, addr, value) {
      const c = ws.getCell(addr);
      c.value = value;
      if (!colored && c.font && c.font.color) {
        const f = Object.assign({}, c.font); delete f.color; c.font = f;
      }
    }
    /** Заменить тексты частей rich text (оформление частей сохраняется) */
    function putRich(ws, addr, texts) {
      const c = ws.getCell(addr);
      const runs = (c.value && c.value.richText) || [];
      c.value = {
        richText: texts.map((text, i) => {
          const font = Object.assign({}, (runs[Math.min(i, runs.length - 1)] || {}).font);
          if (!colored) delete font.color;
          return { font, text };
        }),
      };
    }
    const num = (v) => { const n = Number(String(v).replace(',', '.')); return isFinite(n) && String(v).trim() !== '' ? n : v; };

    // ---------- лицевая сторона ----------
    put(front, 'R2', mm + '/' + String(start.getFullYear()).slice(-2));
    putRich(front, 'A4', ['срок действия: за период с ', P.fmtDate(start) + ' по ' + P.fmtDate(end)]);
    put(front, 'E6', S.orgFull);
    put(front, 'W6', S.okpo);
    put(front, 'F9', S.carBrand);
    put(front, 'I10', S.plate);
    put(front, 'W10', S.garageNo);
    put(front, 'C11', S.workerFull);
    put(front, 'W11', S.tabNo);
    put(front, 'F13', S.position);
    put(front, 'F15', S.license);
    put(front, 'U15', S.licenseClass);
    put(front, 'E18', S.disposal);
    put(front, 'X18', plan.odometerStart);
    put(front, 'A21', S.orgShort);
    put(front, 'F33', S.purpose);
    put(front, 'J42', S.directorTitle);
    put(front, 'W42', S.directorName);

    // ---------- оборотная сторона ----------
    putRich(back, 'A2', ['Оборотная сторона маршрутного листа легкового авт', 'омобиля от ',
      mm + '.' + start.getFullYear(), ' г.']);

    const rows = Math.max(BASE_ROWS, legs.length);
    const extra = rows - BASE_ROWS;
    const lastTpl = FIRST_ROW + BASE_ROWS - 1;
    if (extra > 0) {
      insertRows(back, lastTpl + 1, extra);
      for (let r = lastTpl + 1; r <= lastTpl + extra; r++) cloneRowFormat(back, lastTpl, r);
    }
    const lastRow = FIRST_ROW + rows - 1;
    for (let i = 0; i < rows; i++) {
      const r = FIRST_ROW + i, l = legs[i];
      if (l) {
        const d = P.fmtDate(l.date);
        put(back, 'A' + r, i + 1);
        put(back, 'B' + r, S.customerCode || '-');
        put(back, 'F' + r, l.from);
        put(back, 'K' + r, l.to);
        put(back, 'P' + r, d + '\n' + P.fmtHM(l.depart));
        put(back, 'T' + r, d + '\n' + P.fmtHM(l.arrive));
        put(back, 'X' + r, l.km);
        put(back, 'AA' + r, S.workerShort);
        back.getRow(r).height = rowHeight([l.from, l.to], 21);
      } else {
        ['A', 'B', 'F', 'K', 'P', 'T', 'X', 'AA'].forEach(c => put(back, c + r, null));
      }
    }
    const off = extra;
    put(back, 'H' + (18 + off), { formula: `SUM(X${FIRST_ROW}:Z${lastRow})`, result: plan.total });
    putRich(back, 'A' + (20 + off), [' в ', P.fmtHM(last.arrive) + ' ' + P.fmtDate(last.date) + ' ', '– заезд на парковку']);
    put(back, 'F' + (23 + off), S.accountantTitle);
    put(back, 'R' + (23 + off), S.accountantName);

    put(front, 'X30', { formula: `X18+'${BACK_SHEET}'!H${18 + off}`, result: plan.odometerEnd });

    // «Разместить не более чем на 1 стр. в ширину» — как в образце (ExcelJS этот флаг не сохраняет сам)
    front.pageSetup = Object.assign({}, front.pageSetup, { fitToPage: true, fitToWidth: 1, fitToHeight: 1 });
    back.pageSetup = Object.assign({}, back.pageSetup, { fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '4:6' });

    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });
    return wb;
  }

  function fileName(plan) {
    const d = root.Planner.parseDate(plan.input.startDate);
    return 'Путевой лист ' + String(d.getMonth() + 1).padStart(2, '0') + '.' + d.getFullYear() + '.xlsx';
  }

  const api = { buildWorkbook, fileName };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.XlsxGen = api;
})(typeof window !== 'undefined' ? window : globalThis);
