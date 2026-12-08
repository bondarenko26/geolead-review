export const BATCH_SIZE = 10;
export const NOTE_LIMIT = 300;
export const INPUT_LIMIT = 20 * 1024 ** 2;
export const BACKUP_LIMIT = 96 * 1024 ** 2;
export const REQUIRED = ["title", "address"];
export const EXTRA_HEADERS = ["Строка исходного файла", "Поиск в Яндекс Картах", "Статус", "Дата проверки (UTC)", "Заметка"];

export const STATUSES = Object.freeze([
  { id: "online", label: "Есть онлайн-запись" },
  { id: "contact", label: "Звонок или переписка" },
  { id: "not_working", label: "Не работает" },
]);
export const LEGACY_STATUSES = Object.freeze([
  { id: "unclear", label: "Неясно" },
  { id: "skip", label: "Пропустить" },
]);
export const STATUS_LABEL = new Map([...STATUSES, ...LEGACY_STATUSES].map(({ id, label }) => [id, label]));
const SELECTABLE_STATUSES = new Set(STATUSES.map(({ id }) => id));
export const UNREVIEWED = "Не проверено";
export const DEFAULT_FILTERS = Object.freeze({
  region: "moscow", regionQuery: "", category: "any", categoryQuery: "", minReviews: 12, minRating: 4.4,
});

const MOSCOW = /(?:^|[^\p{L}\p{N}])(?:москва|moscow|московская\s+обл(?:асть)?|московской\s+области)(?=$|[^\p{L}\p{N}])|(?:^|[,;])\s*мо(?=$|[\s,;.])/iu;
const SALON = /салон\p{L}*\s+красоты|парикмахер|барбер|barber|маникюр|педикюр|ногтев|beauty\s+(?:salon|studio)|студия\s+(?:красоты|бровей|ресниц)/iu;
const COFFEE = /кофейн|кофе\s+с\s+собой|coffee\s*(?:shop|house)/iu;
const KNOWN_FIELDS = [...REQUIRED, "categories", "review_count", "rating", "phone", "website", "socials"];
const MARK_FILTERS = new Set(["marked", "all", "unreviewed", ...STATUS_LABEL.keys()]);

export class ReviewError extends Error {}

export function stringValue(value) {
  return value == null ? "" : String(value).trim();
}

export function normalize(value) {
  return stringValue(value).normalize("NFKC").toLowerCase().replace(/ё/g, "е")
    .replace(/[/-]/g, (separator, offset, text) => (
      /\d/.test(text[offset - 1] || "") && /\d/.test(text[offset + 1] || "") ? separator : " "
    ))
    .replace(/[^\p{L}\p{N}_/-]+/gu, " ").trim();
}

function headerKey(value) {
  return stringValue(value).replace(/^\uFEFF/, "").trim().toLowerCase();
}

export function columnIndexes(headers) {
  const indexes = new Map();
  headers.forEach((cell, index) => {
    const key = headerKey(cell?.v);
    if (!key) return;
    if (indexes.has(key) && KNOWN_FIELDS.includes(key)) {
      throw new ReviewError(`В первой строке несколько колонок «${key}». Оставьте одну.`);
    }
    indexes.set(key, index);
  });
  return indexes;
}

export function hasRequiredHeaders(headers) {
  const keys = new Set(headers.map(cell => headerKey(cell?.v)));
  return REQUIRED.every(key => keys.has(key));
}

export function safeHttp(value) {
  const original = stringValue(value);
  if (!/^https?:\/\//i.test(original) || original.length > 8192) return "";
  try {
    const url = new URL(original);
    return url.username || url.password ? "" : url.href;
  } catch {
    return "";
  }
}

export function field(row, indexes, key, { display = true } = {}) {
  const cell = row.cells[indexes.get(key)];
  if (key === "website" && cell?.link) return cell.link;
  if (display && key === "phone") return cell?.w ?? cell?.v ?? "";
  return cell?.t === "e" ? "" : cell?.v ?? "";
}

export function searchUrl(row, indexes) {
  const title = stringValue(field(row, indexes, "title"));
  const address = stringValue(field(row, indexes, "address"));
  const url = new URL("https://yandex.ru/maps/");
  url.searchParams.set("text", `${title} ${address}`);
  return url.href;
}

function parseNumber(value) {
  if (typeof value !== "number" && typeof value !== "string") return null;
  const raw = stringValue(value).replace(/\s/g, "").replace(",", ".");
  if (!/^\d+(?:\.\d+)?$/.test(raw)) return null;
  const number = Number(raw);
  return Number.isFinite(number) ? number : null;
}

export function validateFilters(filters) {
  const region = filters.region;
  const category = filters.category;
  const regionQuery = stringValue(filters.regionQuery).slice(0, 120);
  const categoryQuery = stringValue(filters.categoryQuery).slice(0, 120);
  if (!["moscow", "any", "custom"].includes(region) || !["any", "salons", "coffee", "custom"].includes(category)) {
    throw new ReviewError("Не удалось прочитать настройки фильтров.");
  }
  if (region === "custom" && !regionQuery.split(",").some(normalize)) {
    throw new ReviewError("Введите город или регион для фильтра.");
  }
  if (category === "custom" && !categoryQuery.split(",").some(normalize)) {
    throw new ReviewError("Введите категорию для фильтра.");
  }
  const minReviews = stringValue(filters.minReviews) ? parseNumber(filters.minReviews) : null;
  const minRating = stringValue(filters.minRating) ? parseNumber(filters.minRating) : null;
  if (stringValue(filters.minReviews) && !Number.isSafeInteger(minReviews)) {
    throw new ReviewError("Введите целое число отзывов от 0 или оставьте поле пустым.");
  }
  if (stringValue(filters.minRating) && (minRating === null || minRating > 5)) {
    throw new ReviewError("Введите рейтинг от 0 до 5 или оставьте поле пустым.");
  }
  return { region, regionQuery, category, categoryQuery, minReviews, minRating };
}

export function chooseCandidates(headers, rows, options) {
  if (!hasRequiredHeaders(headers)) throw new ReviewError("Нужен лист с колонками title и address в первой строке.");
  const indexes = columnIndexes(headers);
  const filters = validateFilters(options);
  const regionTerms = filters.regionQuery.split(",").map(normalize).filter(Boolean);
  const categoryTerms = filters.categoryQuery.split(",").map(normalize).filter(Boolean);
  const seen = new Set();
  const selected = new Set();
  const withWebsite = [];
  const withoutWebsite = [];
  let duplicates = 0;
  let incomplete = 0;
  for (const row of rows) {
    const title = field(row, indexes, "title");
    const address = field(row, indexes, "address");
    const titleKey = normalize(title);
    const addressKey = normalize(address);
    if (!titleKey || !addressKey) {
      incomplete += 1;
      continue;
    }
    const key = JSON.stringify([titleKey, addressKey]);
    if (seen.has(key)) duplicates += 1;
    seen.add(key);
    if (selected.has(key)) continue;
    if (filters.region === "moscow" && !MOSCOW.test(stringValue(address))) continue;
    if (filters.region === "custom" && !regionTerms.some(term => addressKey.includes(term))) continue;

    const category = stringValue(field(row, indexes, "categories")) || stringValue(title);
    if (filters.category === "salons" && !SALON.test(category)) continue;
    if (filters.category === "coffee" && !COFFEE.test(category)) continue;
    if (filters.category === "custom" && !categoryTerms.some(term => normalize(category).includes(term))) continue;

    const reviews = parseNumber(field(row, indexes, "review_count", { display: false }));
    const rating = parseNumber(field(row, indexes, "rating", { display: false }));
    if (filters.minReviews !== null && (reviews === null || reviews < filters.minReviews)) continue;
    if (filters.minRating !== null && (rating === null || rating < filters.minRating || rating > 5)) continue;
    selected.add(key);
    const group = stringValue(field(row, indexes, "website")) ? withWebsite : withoutWebsite;
    group.push(row);
  }
  return {
    candidates: withoutWebsite.concat(withWebsite),
    stats: { read: rows.length, duplicates, incomplete },
    filters,
  };
}

export function initialProgress(total) {
  return { cursor: 0, batchEnd: Math.min(total, BATCH_SIZE), marks: {} };
}

export function markAt(progress, index) {
  return progress.marks[index] ?? { status: null, checkedAt: null, note: "" };
}

export function applyAction(progress, total, action) {
  const { cursor, batchEnd } = progress;
  const next = { ...progress };
  if (action.expectedCursor !== undefined && action.expectedCursor !== cursor) {
    throw new ReviewError("Текущая карточка изменилась. Проверьте очередь и повторите действие.");
  }
  if (action.type === "previous" && cursor > 0) {
    next.cursor -= 1;
  } else if (action.type === "next" && cursor < batchEnd && markAt(progress, cursor).status) {
    next.cursor += 1;
  } else if (action.type === "batch" && cursor === batchEnd && batchEnd < total) {
    next.batchEnd = Math.min(total, batchEnd + BATCH_SIZE);
  } else if (action.type === "status" || action.type === "note") {
    const index = action.index;
    if (!Number.isInteger(index) || index < 0 || index >= total) {
      throw new ReviewError("Карточка недоступна. Откройте её снова.");
    }
    const mark = { ...markAt(progress, index) };
    if (action.type === "status" && SELECTABLE_STATUSES.has(action.status)) {
      mark.status = action.status;
      mark.checkedAt = new Date().toISOString();
      if (action.advance && index === cursor && cursor < batchEnd) next.cursor += 1;
    } else if (action.type === "note" && typeof action.note === "string") {
      mark.note = action.note.trim().slice(0, NOTE_LIMIT);
    } else {
      throw new ReviewError("Не удалось сохранить изменение.");
    }
    next.marks = { ...progress.marks };
    if (mark.status || mark.note) next.marks[index] = mark;
    else delete next.marks[index];
  } else {
    throw new ReviewError("Действие для этой карточки недоступно.");
  }
  return next;
}

export function matchesStatus(status, filter) {
  if (filter === "all") return true;
  if (filter === "marked") return !!status && status !== "skip";
  if (filter === "unreviewed") return !status;
  return status === filter;
}

export function filteredIndexes(total, progress, filter) {
  if (!MARK_FILTERS.has(filter)) throw new ReviewError("Неизвестный фильтр статусов.");
  return Array.from({ length: total }, (_, index) => index)
    .filter(index => matchesStatus(markAt(progress, index).status, filter));
}

export function countProgress(progress) {
  let checked = 0;
  let marked = 0;
  for (const mark of Object.values(progress.marks)) {
    if (mark.status) checked += 1;
    if (mark.status && mark.status !== "skip") marked += 1;
  }
  return { checked, marked };
}

export function makeBackup(session, progress) {
  const { id, ...review } = session;
  return JSON.stringify({ format: "geolead-review", version: 1, review, progress });
}

function validNumber(number, minimum, maximum) {
  return Number.isSafeInteger(number) && number >= minimum && number <= maximum;
}

function validTime(time) {
  return typeof time === "string" && time.length < 40 && Number.isFinite(Date.parse(time));
}

function restoreCell(cell) {
  if (cell === null) return null;
  if (!cell || !["s", "n", "b", "e"].includes(cell.t)) throw new Error("cell");
  const valid = (
    (cell.t === "s" && typeof cell.v === "string" && cell.v.length <= 32767)
    || ((cell.t === "n" || cell.t === "e") && typeof cell.v === "number" && Number.isFinite(cell.v))
    || (cell.t === "b" && typeof cell.v === "boolean")
  );
  if (!valid) throw new Error("value");
  const result = { t: cell.t, v: cell.v };
  if (typeof cell.z === "string") result.z = cell.z.slice(0, 1024);
  if (typeof cell.w === "string" && cell.t === "n") result.w = cell.w.slice(0, 1024);
  const link = safeHttp(cell.link);
  if (link) result.link = link;
  return result;
}

export function readBackup(json) {
  try {
    const { format, version, review, progress } = JSON.parse(json);
    if (format !== "geolead-review" || version !== 1 || !review || !progress) throw new Error("version");
    if (!Array.isArray(review.headers) || !validNumber(review.headers.length, 2, 256)) throw new Error("headers");
    const headers = review.headers.map(restoreCell);
    if (!hasRequiredHeaders(headers)) throw new Error("required");
    const indexes = columnIndexes(headers);
    if (!Array.isArray(review.candidates) || !validNumber(review.candidates.length, 0, 50000)) throw new Error("rows");
    const total = review.candidates.length;
    if (headers.length * total > 800000) throw new Error("cells");
    const sourceRows = new Set();
    const candidates = review.candidates.map(row => {
      if (
        !row || !validNumber(row.sourceRow, 2, 50001) || sourceRows.has(row.sourceRow)
        || !Array.isArray(row.cells) || row.cells.length !== headers.length
      ) throw new Error("row");
      sourceRows.add(row.sourceRow);
      const candidate = { sourceRow: row.sourceRow, cells: row.cells.map(restoreCell) };
      if (!REQUIRED.every(key => normalize(field(candidate, indexes, key)))) throw new Error("required values");
      return candidate;
    });
    const { stats, filename, createdAt } = review;
    if (
      typeof filename !== "string" || !filename || filename.length > 512 || !validTime(createdAt)
      || !stats || !validNumber(stats.read, total, 50000)
      || !validNumber(stats.duplicates, 0, stats.read) || !validNumber(stats.incomplete, 0, stats.read)
      || !validNumber(progress.batchEnd, Math.min(total, BATCH_SIZE), total)
      || (progress.batchEnd !== total && progress.batchEnd % BATCH_SIZE)
      || !validNumber(progress.cursor, 0, progress.batchEnd)
      || !progress.marks || typeof progress.marks !== "object" || Array.isArray(progress.marks)
    ) throw new Error("progress");
    const marks = {};
    for (const [key, mark] of Object.entries(progress.marks)) {
      if (
        !/^(0|[1-9]\d*)$/.test(key) || !validNumber(Number(key), 0, total - 1) || !mark
        || (mark.status !== null && !STATUS_LABEL.has(mark.status))
        || (mark.status ? !validTime(mark.checkedAt) : mark.checkedAt !== null)
        || typeof mark.note !== "string" || mark.note.length > NOTE_LIMIT
      ) throw new Error("mark");
      marks[key] = { status: mark.status, checkedAt: mark.checkedAt, note: mark.note };
    }
    return {
      session: {
        headers, candidates, filename, createdAt,
        date1904: review.date1904 === true,
        filters: validateFilters(review.filters),
        stats: { read: stats.read, duplicates: stats.duplicates, incomplete: stats.incomplete },
      },
      progress: { cursor: progress.cursor, batchEnd: progress.batchEnd, marks },
    };
  } catch {
    throw new ReviewError("Не удалось открыть резервную копию. Выберите JSON, скачанный из этого приложения.");
  }
}
