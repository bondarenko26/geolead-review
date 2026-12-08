import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import "fake-indexeddb/auto";
import * as XLSX from "../dist/vendor/xlsx.mjs";
import {
  DEFAULT_FILTERS, EXTRA_HEADERS, STATUSES, ReviewError, applyAction, columnIndexes, filteredIndexes, initialProgress,
  makeBackup, readBackup, searchUrl,
} from "../dist/model.mjs";
import {
  activeId, activateReview, createReview, listFiles, openDatabase, readReview, updateReview,
} from "../dist/database.mjs";
import { demoExcel, exportExcel, importExcel } from "../dist/sheet.mjs";

const HEADERS = ["title", "address", "categories", "review_count", "rating", "phone", "website", "socials", "labels"];
const SAMPLE = [
  ["Студия Ёлка", "Москва, ул. Садовая, 10", "Салон красоты", 12, 4.4, "+7 000 000-00-00", "https://example.com", null, "свой столбец"],
  ["СТУДИЯ  ЕЛКА", "москва ул садовая 10", "Салон красоты", 13, 4.8],
  ["Студия Ёлка", "Москва, ул. Садовая, 11", "Парикмахерская", "12", "4,4", 123, null, "@branch", "другой филиал"],
  ["Кофейня Крем", "Химки, Московская обл., ул. Садовая, 9", "Кофейня", 25, 4.7],
  ["Салон Роза", "Москва, улица Садовая, 8", "Салон красоты", 11, 5.0],
  ["Салон Лето", "Казань, улица Садовая, 20", "Салон красоты", 20, 4.9],
  [null, "Московская область, ул. Примерная, 3", "Салон красоты", 15, 5],
];

function makeBook(rows, { headers = HEADERS, withIntro = false, format = false } = {}) {
  const book = XLSX.utils.book_new();
  if (withIntro) XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([["Инструкция"]]), "Описание");
  const sheet = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  if (format) {
    sheet.F4.z = "00000";
    sheet.G2.l = { Target: "https://example.com/booking" };
  }
  XLSX.utils.book_append_sheet(book, sheet, "Выгрузка");
  return XLSX.write(book, { type: "array", bookType: "xlsx", compression: true });
}

function sample(options = {}) {
  return importExcel(makeBook(SAMPLE, { withIntro: true, format: true }), "выгрузка.xlsx", { ...DEFAULT_FILTERS, ...options });
}

test("импорт XLSX сохраняет исходные поля, номера строк и филиалы", () => {
  const session = sample({ category: "salons" });
  assert.deepEqual(session.stats, { read: 7, duplicates: 1, incomplete: 1 });
  assert.deepEqual(session.candidates.map(row => row.sourceRow), [4, 2]);
  assert.equal(session.candidates[0].cells[5].w, "00123");
  assert.equal(session.candidates[1].cells[6].link, "https://example.com/booking");
  const query = new URL(searchUrl(session.candidates[0], columnIndexes(session.headers)));
  assert.equal(query.origin, "https://yandex.ru");
  assert.equal(query.searchParams.get("text"), "Студия Ёлка Москва, ул. Садовая, 11");
});

test("другая ниша, свой регион и необязательные поля", () => {
  assert.deepEqual(sample({ category: "coffee" }).candidates.map(row => row.sourceRow), [5]);
  assert.deepEqual(sample({ region: "custom", regionQuery: "Казань" }).candidates.map(row => row.sourceRow), [7]);
  const headers = ["title", "address"];
  const raw = makeBook([["Кофейня Зёрна", "Казань"]], { headers });
  const filters = { ...DEFAULT_FILTERS, region: "any", category: "coffee", minRating: "", minReviews: "" };
  assert.equal(importExcel(raw, "маленькая.xlsx", filters).candidates.length, 1);
  assert.equal(importExcel(raw, "маленькая.xlsx", DEFAULT_FILTERS).candidates.length, 0);
  assert.throws(() => importExcel(new Uint8Array([1, 2, 3]), "битый.xlsx", filters), /Не удалось прочитать XLSX/);
  assert.throws(() => importExcel(makeBook([], { headers: ["title"] }), "без адреса.xlsx", filters), /title и address/);
});

test("граница десятки, заметки и статусы сохраняются отдельно для каждой загрузки", async () => {
  const session = importExcel(demoExcel(), "проба.xlsx", DEFAULT_FILTERS);
  assert.deepEqual([session.candidates.length, session.stats.duplicates], [12, 1]);
  let db = await openDatabase();
  const first = await createReview(db, session);
  let progress = first.progress;
  progress = await updateReview(db, first.session, { type: "note", expectedCursor: 0, index: 0, note: "Проверил вручную" });
  for (let position = 0; position < 10; position += 1) {
    progress = await updateReview(db, first.session, {
      type: "status", index: position, expectedCursor: position, advance: true,
      status: position === 0 ? "contact" : "not_working",
    });
  }
  await assert.rejects(updateReview(db, first.session, { type: "previous", expectedCursor: 9 }), ReviewError);
  assert.equal(progress.batchEnd, 10);
  assert.equal(filteredIndexes(12, progress, "marked").length, 10);
  assert.deepEqual(filteredIndexes(12, progress, "contact"), [0]);
  db.close();

  db = await openDatabase();
  assert.equal(await activeId(db), first.session.id);
  const restored = await readReview(db, first.session.id);
  assert.equal(restored.progress.cursor, 10);
  assert.equal(restored.progress.marks[0].note, "Проверил вручную");
  assert.equal(restored.progress.marks[0].status, "contact");
  const next = await updateReview(db, restored.session, { type: "batch", expectedCursor: 10 });
  assert.equal(next.batchEnd, 12);
  const second = await createReview(db, session);
  assert.notEqual(second.session.id, first.session.id);
  assert.equal((await listFiles(db)).filter(file => file.filename === "проба.xlsx").length, 2);
  assert.equal((await readReview(db, second.session.id)).progress.cursor, 0);
  await activateReview(db, first.session.id);
  assert.equal(await activeId(db), first.session.id);
  assert.equal((await readReview(db, first.session.id)).progress.cursor, 10);
  db.close();
});

test("экспорт по статусу, форматы ячеек и резервная копия", () => {
  const session = sample({ category: "salons" });
  let progress = initialProgress(session.candidates.length);
  progress = applyAction(progress, 2, { type: "status", index: 0, status: "online", advance: true });
  progress = applyAction(progress, 2, { type: "note", index: 0, note: "=Это текст" });
  const backup = readBackup(makeBackup(session, progress));
  assert.deepEqual(backup, { session, progress });
  assert.throws(() => readBackup(JSON.stringify({ format: "geolead-review", version: 2 })), /резервную копию/);

  const full = XLSX.read(exportExcel(session, progress), { type: "array", cellNF: true, cellFormula: true });
  const sheet = full.Sheets[full.SheetNames[0]];
  assert.equal(sheet["!ref"], "A1:N3");
  const values = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  assert.deepEqual(values[0], HEADERS.concat(EXTRA_HEADERS));
  assert.equal(values[1][8], "другой филиал");
  assert.equal(values[1][9], 4);
  assert.deepEqual(values[1].slice(11, 12), ["Есть онлайн-запись"]);
  assert.equal(sheet.K2.l.Target, values[1][10]);
  assert.equal(sheet.F2.z, "00000");
  assert.equal(sheet.N2.f, undefined);
  assert.equal(sheet.N2.v, "=Это текст");
  assert.match(sheet.M2.z, /yyyy/);
  assert.equal(values[2][11], "Не проверено");

  const filtered = XLSX.read(exportExcel(session, progress, "online"), { type: "array" });
  assert.equal(filtered.Sheets[filtered.SheetNames[0]]["!ref"], "A1:N2");
});

test("новые статусы и чтение отметок из старой резервной копии", () => {
  const session = sample();
  const total = session.candidates.length;
  const checkedAt = "2026-12-06T12:00:00.000Z";
  const progress = {
    ...initialProgress(total),
    marks: {
      0: { status: "unclear", checkedAt, note: "Старая заметка" },
      1: { status: "skip", checkedAt, note: "" },
    },
  };
  assert.deepEqual(STATUSES.map(({ label }) => label), ["Есть онлайн-запись", "Звонок или переписка", "Не работает"]);
  assert.deepEqual(readBackup(makeBackup(session, progress)).progress, progress);
  assert.deepEqual(filteredIndexes(total, progress, "marked"), [0]);
  assert.deepEqual(filteredIndexes(total, progress, "skip"), [1]);
  assert.throws(() => applyAction(progress, total, { type: "status", index: 0, status: "unclear" }), ReviewError);

  const next = applyAction(progress, total, { type: "status", index: 0, status: "not_working" });
  const workbook = XLSX.read(exportExcel(session, next, "not_working"), { type: "array" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  assert.equal(sheet.L2.v, "Не работает");
  assert.equal(sheet.N2.v, "Старая заметка");
  assert.deepEqual(filteredIndexes(total, next, "not_working"), [0]);
});

test("приложенная выгрузка GeoLeadScraper и круговой экспорт", { skip: !process.env.GEOLEAD_SAMPLE }, () => {
  const bytes = readFileSync(process.env.GEOLEAD_SAMPLE);
  const session = importExcel(bytes, "проверка.xlsx", { ...DEFAULT_FILTERS, category: "salons" });
  assert.equal(session.stats.read, 375);
  assert.equal(session.stats.duplicates, 1);
  assert.equal(session.candidates.length, 227);
  assert.equal(session.headers.length, 11);
  const progress = applyAction(initialProgress(session.candidates.length), session.candidates.length, {
    type: "status", index: 0, status: "contact", advance: true,
  });
  const exported = XLSX.read(exportExcel(session, progress), { type: "array" });
  const sheet = exported.Sheets[exported.SheetNames[0]];
  assert.equal(sheet["!ref"], "A1:P228");
  assert.equal(sheet.N2.v, "Звонок или переписка");
  assert.deepEqual(readFileSync(process.env.GEOLEAD_SAMPLE), bytes);
});
