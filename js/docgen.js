/*
 * Формирование файла MS Word (.docx) «Маршрутный (путевой) лист легкового автомобиля».
 * Использует библиотеку docx (vendor/docx.iife.js, глобальная переменная `docx`).
 */
(function (root) {
  'use strict';

  const COLORS = { blue: '0066CC', red: 'FF0000', green: '008000' };

  function buildDocument(docx, plan, S, opts) {
    const {
      Document, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
      AlignmentType, VerticalAlign, TableLayoutType, HeightRule,
    } = docx;
    const P = root.Planner;
    const colored = !opts || opts.colored !== false;

    // ---------- примитивы ----------
    const FONT = 'Arial';
    const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const LINE = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
    const noBorders = { top: NONE, bottom: NONE, left: NONE, right: NONE };
    const box = { top: LINE, bottom: LINE, left: LINE, right: LINE };
    const under = { top: NONE, bottom: LINE, left: NONE, right: NONE };

    /** Фрагмент текста. kind: undefined | 'blue' | 'red' | 'green' (выделенные значения) */
    function runs(text, o) {
      o = o || {};
      const hl = !!o.kind;
      const lines = String(text == null ? '' : text).split('\n');
      return lines.map((line, i) => new TextRun({
        text: line,
        break: i > 0 ? 1 : 0,
        font: FONT,
        size: o.size || 16,
        bold: o.bold != null ? o.bold : hl,
        italics: o.italics != null ? o.italics : hl,
        color: hl && colored ? COLORS[o.kind] : undefined,
        underline: o.underline ? {} : undefined,
      }));
    }
    function para(parts, o) {
      o = o || {};
      const children = [];
      (Array.isArray(parts) ? parts : [[parts, {}]]).forEach(p => {
        if (typeof p === 'string') children.push(...runs(p, o));
        else children.push(...runs(p[0], Object.assign({}, o, p[1])));
      });
      return new Paragraph({
        children,
        alignment: o.align || AlignmentType.LEFT,
        spacing: { before: o.before || 0, after: o.after || 0 },
        keepNext: o.keepNext,
      });
    }
    function cell(content, o) {
      o = o || {};
      return new TableCell({
        children: Array.isArray(content) && content[0] instanceof Paragraph ? content
          : [para(content, o)],
        width: o.width ? { size: o.width, type: WidthType.DXA } : undefined,
        columnSpan: o.span,
        rowSpan: o.rowSpan,
        borders: o.borders || noBorders,
        verticalAlign: o.valign || VerticalAlign.BOTTOM,
        margins: { top: 20, bottom: 20, left: 60, right: 60 },
      });
    }
    function grid(widths, rows, o) {
      o = o || {};
      return new Table({
        width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
        columnWidths: widths,
        layout: TableLayoutType.FIXED,
        borders: { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE },
        rows: rows.map(r => new TableRow({
          children: r.cells || r,
          height: r.height ? { value: r.height, rule: HeightRule.ATLEAST } : undefined,
          tableHeader: r.header,
          cantSplit: true,
        })),
      });
    }
    const spacer = (h) => new Paragraph({ children: [], spacing: { before: 0, after: h || 120 } });
    const R = AlignmentType.RIGHT, C = AlignmentType.CENTER;
    const cap = (t) => [t, { size: 12 }]; // подпись под строкой

    // ---------- данные ----------
    const start = P.parseDate(plan.input.startDate), end = P.parseDate(plan.input.endDate);
    const mm = String(start.getMonth() + 1).padStart(2, '0');
    const yy = String(start.getFullYear()).slice(-2);
    const last = plan.legs[plan.legs.length - 1];
    const fmtKm = (n) => String(Math.round(n));

    // ---------- лицевая сторона ----------
    // колонки: подпись | значение | подпись справа | поле кода
    const W = [2550, 4450, 1650, 1550]; // = 10200 twip ≈ 18 см
    const front = [];
    front.push(grid([7000, 3200], [[
      cell([['МАРШРУТНЫЙ ЛИСТ ЛЕГКОВОГО АВТОМОБИЛЯ   ', { size: 24, bold: true }],
        [mm + '/' + yy, { kind: 'red', size: 24 }]], { align: R }),
      cell(''),
    ]]));
    front.push(spacer(80));
    front.push(grid(W, [
      [cell([['срок действия: за период с ', {}], [P.fmtDate(start), { kind: 'green', bold: false, italics: false }],
        [' по ', {}], [P.fmtDate(end), { kind: 'green', bold: false, italics: false }]], { span: 2, size: 18, align: C }),
        cell(''), cell('Коды', { borders: box, align: C })],
      [cell('Форма по ОКУД', { span: 3, align: R }), cell('0345001', { borders: box, align: C })],
      { height: 700, cells: [
        cell('Организация\n(индивидуальный предприниматель)'),
        cell([[S.orgFull, { kind: 'blue' }]], { borders: under }),
        cell('по ОКПО', { align: R }),
        cell([[S.okpo, { kind: 'blue' }]], { borders: box, align: C })] },
      [cell(''), cell(cap('наименование, адрес, номер телефона'), { align: C, valign: VerticalAlign.TOP }), cell(''), cell('')],
    ]));
    front.push(spacer(200));
    front.push(grid(W, [
      [cell('Марка автомобиля'), cell([[S.carBrand, { kind: 'blue' }]], { borders: under, align: C }),
        cell(''), cell('')],
      [cell('Государственный номерной знак'), cell([[S.plate, { kind: 'blue' }]], { borders: under, align: C }),
        cell('Гаражный номер', { align: R }), cell([[S.garageNo, { kind: 'blue' }]], { borders: box, align: C })],
      [cell('Работник'), cell([[S.workerFull, { kind: 'blue' }]], { borders: under, align: C }),
        cell('Табельный номер', { align: R }), cell([[S.tabNo, { kind: 'blue' }]], { borders: box, align: C })],
      [cell(''), cell(cap('фамилия, имя, отчество'), { align: C, valign: VerticalAlign.TOP }), cell(''), cell('')],
      [cell('Должность, подразделение'), cell([[S.position, { kind: 'blue' }]], { borders: under, align: C }),
        cell(''), cell('')],
      { height: 400, cells: [cell('Удостоверение N'), cell([[S.license, { kind: 'blue' }]], { borders: under, align: C }),
        cell('Класс', { align: R }), cell([[S.licenseClass, { kind: 'blue' }]], { borders: under, align: C })] },
    ]));
    front.push(spacer(500));
    front.push(para('Задание водителю', { bold: true, size: 20, align: C, after: 240 }));
    front.push(grid([2000, 3700, 2950, 1550], [
      { height: 500, cells: [cell('В распоряжение'), cell([[S.disposal, { kind: 'blue' }]], { borders: under, align: C }),
        cell('Показание одометра при выезде с парковки, км', { align: R }),
        cell([[fmtKm(plan.odometerStart), { kind: 'green' }]], { borders: box, align: C, valign: VerticalAlign.CENTER })] },
      [cell(''), cell(cap('наименование'), { align: C, valign: VerticalAlign.TOP }), cell(''), cell('')],
    ]));
    front.push(spacer(900));
    front.push(grid([3700, 2000, 2950, 1550], [
      { height: 500, cells: [cell([[S.orgShort, { kind: 'blue' }]], { borders: under, align: C }), cell(''),
        cell('Показание одометра при возвращении на парковку, км', { align: R }),
        cell([[fmtKm(plan.odometerEnd), { kind: 'red' }]], { borders: box, align: C, valign: VerticalAlign.CENTER })] },
      [cell(cap('организация'), { align: C, valign: VerticalAlign.TOP }), cell(''), cell(''), cell('')],
    ]));
    front.push(spacer(500));
    front.push(grid([2000, 5000, 3200], [
      [cell('Цель поездки'), cell([[S.purpose, { kind: 'blue' }]], { borders: under, align: C }), cell('')],
    ]));
    front.push(spacer(1100));
    front.push(grid([1300, 3500, 1900, 300, 3200], [
      [cell('М.П.'), cell([[S.directorTitle, { bold: true }]], { align: R }), cell('', { borders: under }), cell(''),
        cell([[S.directorName, { kind: 'blue' }]], { borders: under, align: C })],
      [cell(''), cell(''), cell(cap('подпись'), { align: C, valign: VerticalAlign.TOP }), cell(''),
        cell(cap('расшифровка подписи'), { align: C, valign: VerticalAlign.TOP })],
    ]));

    // ---------- оборотная сторона ----------
    const back = [];
    back.push(para([['Оборотная сторона маршрутного листа легкового автомобиля от ', {}],
      [mm + '.' + start.getFullYear(), { kind: 'green', bold: false, italics: false }], [' г.', {}]],
    { size: 18, align: C, after: 160 }));

    const TW = [520, 780, 2000, 2000, 560, 560, 560, 560, 860, 1800]; // = 10200
    const hc = (t, o) => cell([[t, { size: 14 }]], Object.assign({ borders: box, align: C, valign: VerticalAlign.CENTER }, o));
    const rows = [
      { header: true, cells: [
        hc('Номер по поряд-ку', { rowSpan: 3 }), hc('Код заказчика', { rowSpan: 3 }),
        hc('Место', { span: 2 }), hc('Время', { span: 4 }),
        hc('Пройдено, км', { rowSpan: 3 }), hc('Подпись лица, пользо-вавшегося автомо-билем', { rowSpan: 3 })] },
      { header: true, cells: [
        hc('отправления', { rowSpan: 2 }), hc('назначения', { rowSpan: 2 }),
        hc('выезда', { span: 2 }), hc('возвращения', { span: 2 })] },
      { header: true, cells: [hc('ч'), hc('мин.'), hc('ч'), hc('мин.')] },
    ];
    const dc = (t, o) => cell([[t, { kind: 'red' }]], Object.assign({ borders: box, align: C, valign: VerticalAlign.CENTER }, o));
    plan.legs.forEach((l, i) => {
      const d = P.fmtDate(l.date);
      rows.push({ height: 900, cells: [
        dc(String(i + 1)), dc(S.customerCode || '-'),
        dc(l.from, { align: AlignmentType.LEFT }), dc(l.to, { align: AlignmentType.LEFT }),
        dc(d + '\n' + P.fmtHM(l.depart), { span: 2 }), dc(d + '\n' + P.fmtHM(l.arrive), { span: 2 }),
        dc(fmtKm(l.km)), dc(S.workerShort, { valign: VerticalAlign.BOTTOM }),
      ] });
    });
    back.push(grid(TW, rows));
    back.push(spacer(240));

    const RW = [2300, 2000, 600, 2900, 2000, 400]; // = 10200
    const dash = (o) => cell([['–', { bold: true }]], Object.assign({ borders: box, align: C }, o));
    back.push(grid(RW, [
      [cell([['Результат работы за смену:', { bold: true }]], { span: 3 }),
        cell([['Расчет заработной платы:', { bold: true }]], { span: 3 })],
      { height: 360, cells: [cell([['всего в наряде, ч', { bold: true }]]), dash(), cell(''),
        cell([['за километраж, руб. коп.', { bold: true }]]), dash(), cell('')] },
      { height: 360, cells: [cell([['пройдено, км', { bold: true }]]),
        cell([[fmtKm(plan.total), { kind: 'red' }]], { borders: box, align: C }), cell(''),
        cell([['за часы, руб. коп.', { bold: true }]]), dash(), cell('')] },
      { height: 360, cells: [
        cell([['в ', {}], [P.fmtHM(last.arrive) + ' ' + P.fmtDate(last.date), { kind: 'red' }],
          [' – заезд на парковку', {}]], { span: 3 }),
        cell('Итого, руб. коп.'), dash(), cell('')] },
    ]));
    back.push(spacer(360));
    back.push(grid([1900, 2200, 300, 2200, 300, 3300], [
      [cell('Расчет произвел'), cell([[S.accountantTitle, { bold: true, italics: true }]], { borders: under, align: C }),
        cell(''), cell('', { borders: under }), cell(''),
        cell([[S.accountantName, { kind: 'blue' }]], { borders: under, align: C })],
      [cell(''), cell(cap('должность'), { align: C, valign: VerticalAlign.TOP }), cell(''),
        cell(cap('подпись'), { align: C, valign: VerticalAlign.TOP }), cell(''),
        cell(cap('расшифровка подписи'), { align: C, valign: VerticalAlign.TOP })],
    ]));

    const page = { size: { width: 11906, height: 16838 }, margin: { top: 850, bottom: 850, left: 850, right: 850 } };
    return new Document({
      creator: 'Путевой лист',
      title: 'Маршрутный лист ' + mm + '/' + yy,
      styles: { default: { document: { run: { font: FONT, size: 16 } } } },
      sections: [
        { properties: { page }, children: front },
        { properties: { page }, children: back },
      ],
    });
  }

  function fileName(plan) {
    const d = root.Planner.parseDate(plan.input.startDate);
    return 'Путевой лист ' + String(d.getMonth() + 1).padStart(2, '0') + '.' + d.getFullYear() + '.docx';
  }

  const api = { buildDocument, fileName };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.DocGen = api;
})(typeof window !== 'undefined' ? window : globalThis);
