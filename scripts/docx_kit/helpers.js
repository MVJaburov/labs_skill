// Помощники для сборки отчёта по ГОСТ 7.32–2017 библиотекой docx (Node). Используются build_template.js.
const fs = require("fs");
const D = require("docx");
const { Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, AlignmentType, WidthType, BorderStyle,
  ShadingType, HeightRule, VerticalAlign, LineRuleType } = D;
const FONT = "Times New Roman", MONO = "Courier New", TEXT_W = 9355; // ширина текста A4 при полях 30/15 мм, в twips
const S = { toc: [], fig: 0, tbl: 0 };

// Заготовкой для пользователя считается только текст в квадратных скобках с кириллицей: [Фамилия И. О.].
// Синтаксис вида [IF EXISTS] и ссылки [1] не подсвечиваются.
const PH = /(\[[^\]\d]*[А-Яа-яЁё][^\]]*\])/g;
const IS_PH = /^\[[^\]\d]*[А-Яа-яЁё][^\]]*\]$/;
function runs(text, o = {}) {
  return text.split(PH).filter((s) => s !== "").map((s) => new TextRun({
    text: s, bold: o.bold, italics: o.italics, font: o.font, size: o.size, highlight: IS_PH.test(s) ? "yellow" : undefined }));
}
function P(text, o = {}) {
  return new Paragraph({ children: runs(text, o), alignment: o.align, indent: o.indent, spacing: o.spacing, keepNext: o.keepNext, keepLines: o.keepLines });
}
const spacer = () => new Paragraph({ children: [], spacing: { line: 240, after: 0 }, indent: { firstLine: 0 } });

// Заголовки структурных элементов: по центру, прописными, с новой страницы. inToc=false — Реферат/Содержание.
function structHeading(text, inToc = true) {
  if (!inToc) return new Paragraph({ style: "StructNoToc", children: [new TextRun(text)] });
  S.toc.push({ level: 1, text });
  return new Paragraph({ heading: "Heading1", alignment: AlignmentType.CENTER, indent: { firstLine: 0 }, children: [new TextRun(text)] });
}
const h1 = (t) => { S.toc.push({ level: 1, text: t }); return new Paragraph({ heading: "Heading1", children: [new TextRun(t)] }); };
const h2 = (t) => { S.toc.push({ level: 2, text: t }); return new Paragraph({ heading: "Heading2", children: [new TextRun(t)] }); };
const dash = (t) => new Paragraph({ numbering: { reference: "dash", level: 0 }, children: runs(t) });
const code = (t) => new Paragraph({ style: "Code", children: [new TextRun({ text: t, font: MONO })] });

const B = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
const BORDERS = { top: B, bottom: B, left: B, right: B, insideHorizontal: B, insideVertical: B };
function cellPara(c, header, keep) {
  const o = typeof c === "string" ? { t: c } : c;      // { t: "текст", mono: true } — моноширинный
  return new Paragraph({ alignment: header ? AlignmentType.CENTER : AlignmentType.LEFT, indent: { firstLine: 0 }, keepNext: keep,
    spacing: { line: 240, before: 0, after: 0 },
    children: [new TextRun({ text: o.t, bold: header, font: o.mono ? MONO : FONT, size: o.mono ? 21 : 24 })] });
}
// Подпись таблицы: над таблицей, слева, без точки; номер ведёт счётчик.
function tableCaption(title) {
  S.tbl++;
  return new Paragraph({ keepNext: true, alignment: AlignmentType.LEFT, indent: { firstLine: 0 }, spacing: { before: 120, after: 120, line: 360 },
    children: [new TextRun(`Таблица ${S.tbl} — ${title}`)] });
}
// Все строки таблицы, кроме последней, «держатся» со следующей — таблица не разрывается между страницами.
function table(widths, header, rows) {
  const mk = (cells, isHeader, keep = true) => new TableRow({ tableHeader: isHeader, cantSplit: true,
    children: cells.map((c, i) => new TableCell({ width: { size: widths[i], type: WidthType.DXA },
      margins: { top: 50, bottom: 50, left: 100, right: 100 }, verticalAlign: VerticalAlign.CENTER,
      children: [cellPara(c, isHeader, keep)] })) });
  return new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, borders: BORDERS,
    rows: [mk(header, true), ...rows.map((r, i) => mk(r, false, i < rows.length - 1))] });
}
// Подпись рисунка: под рисунком, по центру; порядок номеров проверяется.
function caption(n, title) {
  if (n !== ++S.fig) throw new Error(`Порядок рисунков: ожидался ${S.fig}, получен ${n}`);
  return new Paragraph({ alignment: AlignmentType.CENTER, indent: { firstLine: 0 }, keepLines: true,
    spacing: { before: 120, after: 240, line: 360 }, children: [new TextRun(`Рисунок ${n} — ${title}`)] });
}
// Готовое изображение (PNG): figImage(n, "файл.png", ширина_px, высота_px, "Название")
function figImage(n, file, w, h, title) {
  return [new Paragraph({ alignment: AlignmentType.CENTER, indent: { firstLine: 0 }, keepNext: true,
    spacing: { before: 120, after: 0, line: 240, lineRule: LineRuleType.AUTO },
    children: [new ImageRun({ type: "png", data: fs.readFileSync(file), transformation: { width: w, height: h },
      altText: { title: `Рисунок ${n}`, description: title, name: `fig${n}` } })] }), caption(n, title)];
}
// Рамка-заглушка под скриншот, который снимет пользователь: номер, что снять, подпись остаётся на месте.
function shot(n, title, what) {
  const red = "C00000";
  const line = (t, o = {}) => new Paragraph({ keepNext: true, alignment: AlignmentType.CENTER, indent: { firstLine: 0 },
    spacing: { line: 276, before: 0, after: 60 }, children: [new TextRun({ text: t, color: red, font: FONT, size: 24, ...o })] });
  const Dd = { style: BorderStyle.DASHED, size: 8, color: red };
  return [new Table({ width: { size: TEXT_W, type: WidthType.DXA }, columnWidths: [TEXT_W],
    borders: { top: Dd, bottom: Dd, left: Dd, right: Dd, insideHorizontal: Dd, insideVertical: Dd },
    rows: [new TableRow({ cantSplit: true, height: { value: 3000, rule: HeightRule.ATLEAST }, children: [new TableCell({
      width: { size: TEXT_W, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
      shading: { type: ShadingType.CLEAR, fill: "FFF6BF", color: "auto" }, margins: { top: 100, bottom: 100, left: 200, right: 200 },
      children: [line(`МЕСТО ДЛЯ СКРИНШОТА № ${n}`, { bold: true, highlight: "yellow" }), line(`Что снять: ${what}`),
        line("(после вставки скриншота удалите эту рамку; рисунок выровнять по центру)", { italics: true, size: 22 })] })] })] }),
    caption(n, title)];
}
module.exports = { ...D, fs, FONT, MONO, TEXT_W, S, runs, P, spacer, structHeading, h1, h2, dash, code, tableCaption, table, caption, figImage, shot };
