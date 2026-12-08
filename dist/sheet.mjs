import * as XLSX from "./vendor/xlsx.mjs";
import {
  EXTRA_HEADERS, INPUT_LIMIT, ReviewError, STATUS_LABEL, UNREVIEWED,
  chooseCandidates, columnIndexes, filteredIndexes, hasRequiredHeaders,
  markAt, safeHttp, searchUrl,
} from "./model.mjs";

const EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const CENTRAL_HEADER_SIZE = 46;
const MAX_UNPACKED = 64 * 1024 ** 2;
const BROKEN_FILE = "Не удалось прочитать XLSX. Откройте выгрузку в Excel и сохраните её заново как .xlsx.";

export { EXCEL_MIME };

function inspectZip(bytes) {
  if (bytes.byteLength > INPUT_LIMIT) throw new ReviewError("Файл больше 20 МБ. Разделите выгрузку на несколько файлов.");
  if (bytes.byteLength < 22) throw new Error("zip");
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = view.byteLength - 22;
  const earliest = Math.max(0, end - 65535);
  while (end >= earliest && (
    view.getUint32(end, true) !== 0x06054b50 || end + 22 + view.getUint16(end + 20, true) !== bytes.length
  )) end -= 1;
  if (end < earliest || view.getUint32(0, true) !== 0x04034b50) throw new Error("zip");
  const entries = view.getUint16(end + 10, true);
  if (entries > 4096) throw new ReviewError("В книге слишком много вложенных файлов. Разделите выгрузку.");
  const limit = end;
  let offset = view.getUint32(end + 16, true);
  let unpacked = 0;
  let isWorkbook = false;
  const workbookPath = new TextEncoder().encode("xl/workbook.xml");
  for (let index = 0; index < entries; index += 1) {
    if (offset + CENTRAL_HEADER_SIZE > limit || view.getUint32(offset, true) !== 0x02014b50) throw new Error("zip");
    unpacked += view.getUint32(offset + 24, true);
    if (unpacked > MAX_UNPACKED) throw new ReviewError("Распакованное содержимое XLSX слишком велико. Разделите выгрузку.");
    const nameLength = view.getUint16(offset + 28, true);
    const nameStart = offset + CENTRAL_HEADER_SIZE;
    if (nameLength === workbookPath.length && workbookPath.every((byte, i) => bytes[nameStart + i] === byte)) {
      isWorkbook = true;
    }
    offset = nameStart + nameLength + view.getUint16(offset + 30, true) + view.getUint16(offset + 32, true);
    if (offset > limit) throw new Error("zip");
  }
  if (!isWorkbook) throw new Error("workbook");
}

function packCell(cell) {
  if (!cell) return null;
  const link = safeHttp(cell.l?.Target);
  if (cell.v === undefined || cell.v === null) return link ? { t: "s", v: link, link } : null;
  let { t, v } = cell;
  if (!["s", "n", "b", "e"].includes(t)) {
    t = "s";
    v = String(v);
  }
  if (t === "s") v = String(v).slice(0, 32767);
  if (t === "b") v = Boolean(v);
  if ((t === "n" || t === "e") && !Number.isFinite(v)) return null;
  const packed = { t, v };
  if (typeof cell.z === "string" && cell.z !== "General") packed.z = cell.z.slice(0, 1024);
  if (t === "n" && typeof cell.w === "string") packed.w = cell.w.slice(0, 1024);
  if (link) packed.link = link;
  return packed;
}

function collectHeader(sheet, endColumn) {
  return Array.from({ length: endColumn + 1 }, (_, c) => packCell(sheet[XLSX.utils.encode_cell({ r: 0, c })]));
}

export function importExcel(input, filename, filters) {
  try {
    const bytes = input instanceof Uint8Array
      ? new Uint8Array(input.buffer, input.byteOffset, input.byteLength)
      : new Uint8Array(input);
    inspectZip(bytes);
    const book = XLSX.read(bytes, {
      type: "array", cellFormula: false, cellHTML: false, cellNF: true, cellText: true, cellDates: false,
    });
    for (const name of book.SheetNames) {
      const sheet = book.Sheets[name];
      if (!sheet?.["!ref"]) continue;
      const range = XLSX.utils.decode_range(sheet["!ref"]);
      if (range.s.r > 0) continue;
      const headers = collectHeader(sheet, Math.min(range.e.c, 255));
      if (!hasRequiredHeaders(headers)) continue;
      if (range.e.r > 50000 || range.e.c > 255 || (range.e.r + 1) * (range.e.c + 1) > 800000) {
        throw new ReviewError("На листе слишком много строк или столбцов. Разделите выгрузку.");
      }
      const columns = headers.map((_, index) => XLSX.utils.encode_col(index));
      const rows = [];
      for (let r = 1; r <= range.e.r; r += 1) {
        const sourceRow = r + 1;
        const cells = columns.map(column => packCell(sheet[column + sourceRow]));
        if (cells.some(cell => cell && (cell.v !== "" || cell.link))) rows.push({ sourceRow, cells });
      }
      const chosen = chooseCandidates(headers, rows, filters);
      return {
        ...chosen, headers, filename: filename.slice(0, 512), createdAt: new Date().toISOString(),
        date1904: !!book.Workbook?.WBProps?.date1904,
      };
    }
    throw new ReviewError("Нужен лист с колонками title и address в первой строке.");
  } catch (error) {
    if (error instanceof ReviewError) throw error;
    throw new ReviewError(BROKEN_FILE);
  }
}

function placedCell(sheet, r, c, packed) {
  if (!packed) return;
  const cell = { t: packed.t, v: packed.v };
  if (packed.z) cell.z = packed.z;
  if (packed.link) cell.l = { Target: packed.link };
  sheet[XLSX.utils.encode_cell({ r, c })] = cell;
}

function xlsxBytes(book) {
  return XLSX.write(book, { type: "array", bookType: "xlsx", compression: true });
}

export function exportExcel(session, progress, filter = "all") {
  const sourceIndexes = columnIndexes(session.headers);
  const indexes = filteredIndexes(session.candidates.length, progress, filter);
  const headers = session.headers.concat(EXTRA_HEADERS.map(v => ({ t: "s", v })));
  const sheet = {};
  const lastCell = { r: indexes.length, c: headers.length - 1 };
  sheet["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: lastCell });
  sheet["!autofilter"] = { ref: sheet["!ref"] };
  sheet["!cols"] = headers.map((_, index) => ({ wch: index === sourceIndexes.get("address") ? 48 : 24 }));
  headers.forEach((cell, c) => placedCell(sheet, 0, c, cell));
  for (const [rowOffset, index] of indexes.entries()) {
    const r = rowOffset + 1;
    const row = session.candidates[index];
    const mark = markAt(progress, index);
    const link = searchUrl(row, sourceIndexes);
    const checked = mark.checkedAt
      ? {
          t: "n", z: "yyyy-mm-dd hh:mm:ss",
          v: Date.parse(mark.checkedAt) / 86400000 + 25569 - (session.date1904 ? 1462 : 0),
        }
      : null;
    const extra = [
      { t: "n", v: row.sourceRow },
      { t: "s", v: link, link },
      { t: "s", v: STATUS_LABEL.get(mark.status) ?? UNREVIEWED },
      checked,
      mark.note ? { t: "s", v: mark.note } : null,
    ];
    row.cells.concat(extra).forEach((cell, c) => placedCell(sheet, r, c, cell));
  }
  const book = XLSX.utils.book_new();
  if (session.date1904) book.Workbook = { WBProps: { date1904: true } };
  XLSX.utils.book_append_sheet(book, sheet, "Результат проверки");
  return xlsxBytes(book);
}

export function demoExcel() {
  const names = [
    "Студия Ирис", "Салон Лён", "Студия Облик", "Салон Апрель", "Студия Сирень", "Салон Кедр",
    "Парикмахерская Ритм", "Студия Пион", "Салон Таис", "Салон Форма", "Студия Клевер", "Салон Мята",
  ];
  const rows = [["title", "address", "categories", "review_count", "rating", "phone", "website", "socials"]];
  for (const [index, title] of names.entries()) {
    rows.push([
      title, `Москва, ул. Примерная, ${index + 1}`, "Салон красоты", 18 + index * 4, 4.5 + (index % 5) / 10,
      index === 0 ? "+7 000 000-00-00" : null, index % 3 === 2 ? "https://example.com" : null, null,
    ]);
  }
  rows.push(rows[1].slice());
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), "Пример");
  return xlsxBytes(book);
}
