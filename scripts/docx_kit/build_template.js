// Каркас сборки отчёта: node build_template.js
// 1) положите рядом helpers.js; 2) допишите содержимое между маркерами; 3) запустите;
// 4) python3 ../inject_toc.py report_raw.docx toc.json итог.docx; 5) python3 ../lint_report.py итог.docx --check-layout
const H = require("./helpers.js");
const { fs, FONT, MONO, TEXT_W, S, P, runs, spacer, structHeading, h1, h2, dash, code, tableCaption, table, shot,
  Document, Packer, Paragraph, TextRun, Footer, AlignmentType, PageNumber, LevelFormat, LevelSuffix, TabStopType, LeaderType } = H;
const body = []; const add = (...x) => x.flat().forEach((e) => body.push(e));
const L = AlignmentType.LEFT;

/* ===== СОДЕРЖИМОЕ (начало) ===== */
// Титульный лист — абзацы по образцу кафедры (центр, одинарный интервал); поля пользователя: [Фамилия И. О.]
add(P("Министерство науки и высшего образования Российской Федерации", { align: AlignmentType.CENTER, indent: { firstLine: 0 } }));
add(structHeading("СОДЕРЖАНИЕ", false));
add(new Paragraph({ children: [new TextRun("@@TOC@@")] }));       // сюда inject_toc.py вставит поле TOC
add(structHeading("ВВЕДЕНИЕ"));
add(P("Текст введения со ссылкой на источник [1]."));
add(h1("1 ТЕОРЕТИЧЕСКАЯ ЧАСТЬ"));
add(h2("1.1 Название подраздела"));
add(P("Текст. Таблица 1 приведена ниже, а на рисунке 1 показан результат."));
add(tableCaption("Пример таблицы"));
add(table([3000, 6355], ["Столбец", "Описание"], [["a", "первое"], ["b", "второе"]]));
add(spacer());
add(shot(1, "Пример рисунка", "что именно снять и где"));
add(structHeading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"));
const sources = ["Название источника [Электронный ресурс]. — URL: https://example.org (дата обращения: 01.01.2026)."];
sources.forEach((s) => add(new Paragraph({ numbering: { reference: "src", level: 0 }, alignment: L, children: [new TextRun(s)] })));
/* ===== СОДЕРЖИМОЕ (конец) ===== */

// Приложение: добавляйте S.toc.push({ level: 1, text: "ПРИЛОЖЕНИЕ А Название" }) и абзац Heading1 с тремя строками
// (ПРИЛОЖЕНИЕ А / (обязательное) / Название), затем строки листинга стилем "Listing".

const tabs = [{ type: TabStopType.RIGHT, position: TEXT_W, leader: LeaderType.DOT }];
const doc = new Document({
  title: "Отчёт о лабораторной работе",
  styles: {
    default: { document: { run: { font: FONT, size: 28, language: { value: "ru-RU" } },
      paragraph: { alignment: AlignmentType.JUSTIFIED, indent: { firstLine: 709 }, spacing: { line: 360, before: 0, after: 0 } } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 28, bold: true },
        paragraph: { alignment: L, indent: { firstLine: 709 }, spacing: { before: 0, after: 360, line: 360 }, keepNext: true, pageBreakBefore: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 28, bold: true },
        paragraph: { alignment: L, indent: { firstLine: 709 }, spacing: { before: 240, after: 240, line: 360 }, keepNext: true, outlineLevel: 1 } },
      { id: "StructNoToc", name: "Structural Heading (no TOC)", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 28, bold: true },
        paragraph: { alignment: AlignmentType.CENTER, indent: { firstLine: 0 }, spacing: { before: 0, after: 360, line: 360 }, keepNext: true, pageBreakBefore: true } },
      { id: "TOC1", name: "toc 1", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 28 },
        paragraph: { alignment: L, indent: { firstLine: 0 }, spacing: { line: 360 }, tabStops: tabs } },
      { id: "TOC2", name: "toc 2", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 28 },
        paragraph: { alignment: L, indent: { left: 284, firstLine: 0 }, spacing: { line: 360 }, tabStops: tabs } },
      { id: "Code", name: "Code", basedOn: "Normal", run: { font: MONO, size: 24 },
        paragraph: { alignment: L, indent: { left: 709, firstLine: 0 }, spacing: { line: 240, before: 0, after: 0 } } },
      { id: "Listing", name: "Listing", basedOn: "Normal", run: { font: MONO, size: 19 },
        paragraph: { alignment: L, indent: { firstLine: 0 }, spacing: { line: 240, before: 0, after: 0 } } },
    ],
  },
  numbering: { config: [
    { reference: "dash", levels: [{ level: 0, format: LevelFormat.BULLET, text: "–", alignment: L, suffix: LevelSuffix.SPACE,
      style: { paragraph: { indent: { left: 0, firstLine: 709 } }, run: { font: FONT } } }] },
    { reference: "src", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: L, suffix: LevelSuffix.SPACE,
      style: { paragraph: { indent: { left: 0, firstLine: 709 } }, run: { font: FONT } } }] } ] },
  sections: [{
    properties: { titlePage: true, page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1701, right: 850, footer: 567, header: 567 } } },
    footers: {
      default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, indent: { firstLine: 0 }, children: [new TextRun({ children: [PageNumber.CURRENT], size: 28 })] })] }),
      first: new Footer({ children: [new Paragraph({ children: [] })] }) },
    children: body }],
});
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync("report_raw.docx", buf);
  fs.writeFileSync("toc.json", JSON.stringify(S.toc));
  console.log("готово: report_raw.docx, toc.json; рисунков", S.fig, "таблиц", S.tbl);
});
