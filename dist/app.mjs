import {
  BACKUP_LIMIT, BATCH_SIZE, INPUT_LIMIT, LEGACY_STATUSES, NOTE_LIMIT, STATUSES, STATUS_LABEL, UNREVIEWED,
  ReviewError, columnIndexes, countProgress, field, filteredIndexes, makeBackup, markAt,
  readBackup, safeHttp, searchUrl, stringValue, validateFilters,
} from "./model.mjs";
import {
  activeId, activateReview, createReview, listFiles, openDatabase, readReview, updateReview,
} from "./database.mjs";

const EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const PAGE_SIZE = 30;
const dateFormat = new Intl.DateTimeFormat("ru-RU", { dateStyle: "short", timeStyle: "short" });
const labelFormat = new Intl.NumberFormat("ru-RU", { maximumFractionDigits: 2 });
const $ = id => document.getElementById(id);
const state = {
  db: null, session: null, progress: null, indexes: null, files: [], loading: true, busy: false,
  panel: "import", editIndex: null, markedFilter: "marked", listLimit: PAGE_SIZE, download: "",
};
const app = $("app");
const tabs = document.querySelectorAll("[data-tab]");

function el(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(attrs)) {
    if (value === false || value === null || value === undefined) continue;
    node.setAttribute(key, value === true ? "" : String(value));
  }
  for (const child of children) {
    if (child !== null && child !== undefined) node.append(child);
  }
  return node;
}

function button(label, action, tone = "secondary", extras = {}, iconName = "") {
  const icon = iconName && el("span", { class: `icon icon-${iconName}`, "aria-hidden": "true" });
  return el(
    "button",
    { type: "button", class: `button ${tone}`, "data-action": action, ...extras },
    icon || null, label,
  );
}

function muted(value, more = "") {
  return el("p", { class: `muted ${more}`.trim() }, value);
}

function formatNumber(value) {
  if (typeof value === "number") return labelFormat.format(value);
  return stringValue(value);
}

function caption(value, max = 390) {
  const text = stringValue(value);
  return text.length > max ? text.slice(0, max - 1) + "…" : text;
}

function statusPill(status) {
  return el("span", { class: `pill${status ? ` status-${status}` : ""}` }, STATUS_LABEL.get(status) ?? UNREVIEWED);
}

function heading(title, subtitle, action) {
  return el("header", { class: "page-heading" },
    el("div", {}, el("h1", { tabindex: "-1" }, title), subtitle ? el("p", { class: "filename" }, subtitle) : null),
    action,
  );
}

function notice(message, kind = "info") {
  if (state.download) {
    URL.revokeObjectURL(state.download);
    state.download = "";
  }
  $("notice-link").hidden = true;
  $("notice-link").removeAttribute("href");
  $("notice-text").textContent = message;
  $("notice").dataset.kind = kind;
  $("notice").hidden = !message;
}

function errorMessage(error) {
  if (error instanceof ReviewError) return error.message;
  if (error?.name === "QuotaExceededError") return "На устройстве недостаточно места, чтобы сохранить выгрузку.";
  return "Не удалось завершить действие. Повторите попытку.";
}

function go(panel, { focus = true } = {}) {
  state.panel = panel;
  state.editIndex = null;
  render();
  if (focus) focusView();
}

function focusView(preferCard = false) {
  const panel = $(`${state.panel}-panel`);
  const target = (preferCard && panel.querySelector(".candidate-title")) || panel.querySelector("h1");
  target?.focus({ preventScroll: true });
  if (target && target.getBoundingClientRect().top < 0) {
    target.scrollIntoView({ block: "start" });
  }
}

function setReview(review) {
  state.session = review.session;
  state.progress = review.progress;
  state.indexes = columnIndexes(review.session.headers);
}

function updateNav() {
  const view = state.panel === "import" ? "review" : state.panel;
  for (const tab of tabs) {
    if (tab.dataset.tab === view) tab.setAttribute("aria-current", "page");
    else tab.removeAttribute("aria-current");
  }
  const count = state.progress ? countProgress(state.progress).marked : 0;
  $("marked-count").textContent = String(count);
  $("marked-count").hidden = !count;
  $("return-review").hidden = !state.session;
  for (const id of ["import", "review", "marked", "files"]) {
    $(`${id}-panel`).hidden = id !== state.panel;
  }
}

function metric(list, label, value) {
  list.append(el("div", {}, el("dt", {}, label), el("dd", {}, String(value))));
}

function progressPanel() {
  const total = state.session.candidates.length;
  const { checked, marked } = countProgress(state.progress);
  const { read, duplicates, incomplete } = state.session.stats;
  const stats = el("dl", { class: "stats" });
  metric(stats, "Прочитано строк", read);
  metric(stats, "Убрано дублей", duplicates);
  metric(stats, "Отобрано кандидатов", total);
  if (incomplete) metric(stats, "Без названия или адреса", incomplete);
  return el("aside", { class: "panel progress-panel", "aria-label": "Прогресс выгрузки" },
    el("div", { class: "progress-line" }, el("h2", {}, "Прогресс"), el("span", {}, `${checked} из ${total}`)),
    el("progress", { max: Math.max(total, 1), value: checked, "aria-label": "Обработано карточек" }),
    el("button", { type: "button", class: "text-button sidebar-link", "data-action": "marked" }, `Отмеченные · ${marked}`),
    stats,
    el("div", { class: "sidebar-actions" },
      button("Скачать весь XLSX", "export-all", "secondary", {}, "download"),
      button("Сохранить резервную копию", "export-backup"),
    ),
  );
}

function blankState(title, explanation, ...actions) {
  return el("section", { class: "panel state-panel" },
    el("h2", {}, title), muted(explanation),
    actions.length ? el("div", { class: "card-actions" }, ...actions) : null,
  );
}

function renderReview() {
  const root = $("review-panel");
  if (!state.session) return;
  const { cursor, batchEnd } = state.progress;
  const total = state.session.candidates.length;
  let body;
  if (!total) {
    body = blankState("Кандидатов нет", "Измените фильтры и загрузите таблицу заново.",
      button("Настроить импорт", "new-import", "primary"));
  } else if (cursor >= total) {
    body = blankState("Вся выгрузка пройдена", "Откройте отмеченных кандидатов или скачайте полный результат.",
      button("Отмеченные", "marked", "primary"), button("Предыдущий", "previous"));
  } else if (cursor === batchEnd) {
    body = blankState(`Группа из ${BATCH_SIZE} карточек пройдена`,
      `Вы дошли до карточки ${cursor} из ${total}. Можно продолжить или вернуться позже.`,
      button(`Проверить ещё ${Math.min(BATCH_SIZE, total - cursor)}`, "batch", "primary"),
      button("Скачать XLSX", "export-all"), button("Предыдущий", "previous"));
  } else {
    body = candidateCard(cursor);
  }
  root.replaceChildren(
    heading("Проверка", state.session.filename, button("Новый импорт", "new-import")),
    el("div", { class: "workspace-grid" }, body, progressPanel()),
  );
}

function noteEditor(mark, index) {
  const textarea = el("textarea", {
    id: "note-input", maxlength: NOTE_LIMIT, rows: 3, placeholder: "Короткая заметка о проверке",
  });
  textarea.value = mark.note;
  return el("details", { class: "note-area" },
    el("summary", {}, mark.note ? "Изменить заметку" : "Добавить заметку"),
    mark.note ? el("p", { class: "note-preview" }, mark.note) : null,
    el("form", { class: "note-form", "data-note-index": index },
      el("label", { for: "note-input" }, `Заметка · до ${NOTE_LIMIT} символов`),
      textarea,
      el("button", { type: "submit", class: "button secondary" }, "Сохранить заметку"),
    ),
  );
}

function candidateCard(index, editing = false) {
  const total = state.session.candidates.length;
  const row = state.session.candidates[index];
  const { indexes } = state;
  const mark = markAt(state.progress, index);
  const title = caption(field(row, indexes, "title"));
  const address = caption(field(row, indexes, "address"), 620);
  const rating = formatNumber(field(row, indexes, "rating"));
  const reviews = formatNumber(field(row, indexes, "review_count"));
  const details = el("dl", { class: "card-fields" });
  for (const [key, label] of [["phone", "Телефон"], ["website", "Сайт"], ["socials", "Соцсети"]]) {
    const value = stringValue(field(row, indexes, key));
    if (!value && key !== "website") continue;
    const url = key === "website" ? safeHttp(value) : "";
    const content = url
      ? el("a", { href: url, target: "_blank", rel: "noopener noreferrer" }, caption(value))
      : value ? caption(value, 650) : el("span", { class: "muted" }, "Ссылки нет в выгрузке");
    details.append(el("div", {}, el("dt", {}, label), el("dd", {}, content)));
  }
  const maps = el("a", {
    class: "button primary", href: searchUrl(row, indexes), target: "_blank", rel: "noopener noreferrer",
  }, el("span", { class: "icon icon-map", "aria-hidden": "true" }), "Найти в Яндекс Картах");
  const statusButtons = STATUSES.map(({ id, label }) => button(label, "status", "secondary", {
    "data-status": id, "data-index": index, "aria-pressed": mark.status === id ? "true" : "false",
  }));
  const navigation = !editing && (index > 0 || mark.status)
    ? el("div", { class: "navigation-row" },
      index > 0 ? button("Предыдущий", "previous") : el("span"),
      mark.status ? button("Дальше", "next") : null)
    : null;
  return el("article", { class: "panel candidate-card" },
    el("div", { class: "card-top" },
      el("span", { class: "card-index" }, `Карточка ${index + 1} из ${total}`),
      el("span", { class: "source-row" }, "Строка Excel ", el("b", {}, String(row.sourceRow)))),
    el("header", {},
      el("h2", { class: "candidate-title", tabindex: "-1" }, title),
      el("p", { class: "address" }, address),
      rating || reviews ? el("div", { class: "rating-line" },
        rating ? el("span", { class: "rating-value" }, `Рейтинг ${rating}`) : null,
        reviews ? el("span", { class: "muted" }, `Отзывы ${reviews}`) : null,
      ) : null,
    ),
    el("div", { class: "card-actions map-action" }, maps),
    details,
    el("div", { class: "status-area" },
      el("div", { class: "status-title" }, el("h3", {}, "Статус проверки"), statusPill(mark.status)),
      el("div", { class: "status-grid", role: "group", "aria-label": "Установить статус" }, ...statusButtons),
    ),
    noteEditor(mark, index),
    navigation || null,
  );
}

function renderMarked() {
  const root = $("marked-panel");
  if (!state.session) {
    root.replaceChildren(heading("Отмеченные"),
      blankState("Выгрузка ещё не загружена", "Откройте XLSX, чтобы начать отмечать кандидатов.",
        button("Открыть импорт", "new-import", "primary")));
    return;
  }
  if (state.editIndex !== null) {
    root.replaceChildren(
      heading("Отмеченные", state.session.filename, button("Вернуться к списку", "marked")),
      candidateCard(state.editIndex, true),
    );
    return;
  }

  const results = filteredIndexes(state.session.candidates.length, state.progress, state.markedFilter);
  const filter = el("select", { id: "mark-filter", name: "mark-filter" });
  const savedStatuses = new Set(Object.values(state.progress.marks).map(mark => mark.status));
  const legacyFilters = LEGACY_STATUSES.filter(({ id }) => savedStatuses.has(id) || state.markedFilter === id);
  const filters = [
    { id: "marked", label: "Все отмеченные" }, ...STATUSES, ...legacyFilters,
    { id: "unreviewed", label: UNREVIEWED }, { id: "all", label: "Все кандидаты" },
  ];
  for (const status of filters) {
    filter.append(el("option", { value: status.id }, status.label));
  }
  filter.value = state.markedFilter;
  const content = el("section", { class: "panel" },
    el("div", { class: "marked-toolbar" },
      el("label", { for: "mark-filter" }, "Показать по статусу", el("div", { class: "select" }, filter)),
      button("Скачать выборку XLSX", "export-filter", "primary", { disabled: !results.length }, "download"),
    ),
  );
  content.append(el("p", { class: "result-count" },
    results.length ? `Кандидатов в выборке: ${results.length}` : "По этому фильтру пока нет кандидатов.",
  ));
  if (results.length) {
    const list = el("ul", { class: "record-list" });
    for (const index of results.slice(0, state.listLimit)) {
      const row = state.session.candidates[index];
      const mark = markAt(state.progress, index);
      list.append(el("li", {}, el("button", {
        type: "button", class: "record-button", "data-action": "open-candidate", "data-index": index,
      },
      el("span", { class: "record-candidate" },
        el("span", { class: "record-name" }, caption(field(row, state.indexes, "title"))),
        el("span", { class: "record-detail" }, caption(field(row, state.indexes, "address"))),
        mark.note ? el("span", { class: "record-note" }, mark.note) : null,
      ),
      el("span", { class: "record-meta" }, statusPill(mark.status)))));
    }
    content.append(list);
    if (results.length > state.listLimit) {
      content.append(button(`Показать ещё ${Math.min(PAGE_SIZE, results.length - state.listLimit)}`,
        "more", "secondary more-button"));
    }
  } else {
    content.append(button("К проверке", "resume", "secondary more-button"));
  }
  root.replaceChildren(heading("Отмеченные", state.session.filename), content);
}

function renderFiles() {
  const root = $("files-panel");
  const content = el("section", { class: "panel" },
    el("div", { class: "section-head" },
      el("div", {}, el("h2", {}, "На этом устройстве"), muted(
        state.files.length ? "Выберите выгрузку, чтобы продолжить проверку." : "Сохранённых выгрузок пока нет.",
      )),
    ),
  );
  if (state.files.length) {
    const list = el("ul", { class: "record-list" });
    for (const file of state.files) {
      list.append(el("li", {}, el("button", {
        type: "button", class: "record-button", "data-action": "open-file", "data-id": file.id,
      }, el("span", {},
        el("span", { class: "record-name" }, file.filename),
        el("span", { class: "record-detail" },
          `${dateFormat.format(new Date(file.addedAt))} · обработано ${file.checked} из ${file.count}`),
      ), file.id === state.session?.id ? el("span", { class: "pill record-active" }, "Текущая") : null)));
    }
    content.append(list);
  }
  const transfer = el("section", { class: "panel stack" },
    el("h2", {}, "Перенос прогресса"),
    muted("Сохраните резервную копию выгрузки и откройте её на другом устройстве."),
    state.session ? button("Сохранить копию текущей", "export-backup", "secondary") : null,
    button("Открыть резервную копию", "import-backup", "secondary"),
  );
  root.replaceChildren(heading("Выгрузки", "", button("Новый импорт", "new-import", "primary")),
    el("div", { class: "workspace-grid" }, content, transfer));
}

function render() {
  updateNav();
  if (state.panel === "review") renderReview();
  if (state.panel === "marked") renderMarked();
  if (state.panel === "files") renderFiles();
  $("choose-file").disabled = !state.db;
  $("load-demo").disabled = !state.db;
}

function workerOperation(payload, transfer = []) {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL("./sheet-worker.mjs", import.meta.url), { type: "module" });
    const timeout = setTimeout(() => finish(new ReviewError("Обработка заняла слишком много времени. Попробуйте меньший XLSX.")), 90000);
    const finish = (error, result) => {
      clearTimeout(timeout);
      worker.terminate();
      if (error) reject(error);
      else resolve(result);
    };
    worker.onmessage = ({ data }) => finish(data.error ? new ReviewError(data.error) : null, data.result);
    worker.onerror = () => finish(new ReviewError("Модуль Excel не загрузился. Откройте приложение при подключении к интернету."));
    try {
      worker.postMessage(payload, transfer);
    } catch (error) {
      finish(error);
    }
  });
}

async function busy(task, message = "") {
  if (state.busy || state.loading) return;
  if (!state.db) {
    notice("Локальное хранилище недоступно. Откройте приложение в обычном режиме Safari.", "error");
    return;
  }
  state.busy = true;
  app.setAttribute("aria-busy", "true");
  if (message) notice(message);
  try {
    await task();
  } catch (error) {
    notice(errorMessage(error), "error");
  } finally {
    state.busy = false;
    app.removeAttribute("aria-busy");
  }
}

function importOptions() {
  const values = Object.fromEntries(new FormData($("import-filters")));
  return validateFilters(values);
}

async function addWorkbook(file, demo = false) {
  await busy(async () => {
    if (demo) {
      const session = await workerOperation({ type: "demo" });
      setReview(await createReview(state.db, session));
    } else {
      if (!file || !/\.xlsx$/i.test(file.name)) throw new ReviewError("Выберите файл с расширением .xlsx.");
      if (file.size > INPUT_LIMIT) throw new ReviewError("Файл больше 20 МБ. Разделите выгрузку на несколько файлов.");
      const filters = importOptions();
      const bytes = await file.arrayBuffer();
      const session = await workerOperation({ type: "import", bytes, filename: file.name, filters }, [bytes]);
      setReview(await createReview(state.db, session));
    }
    state.markedFilter = "marked";
    state.listLimit = PAGE_SIZE;
    notice(demo ? "Открыта демонстрационная выгрузка." : "");
    go("review");
  }, "Читаем файл Excel…");
}

async function restoreBackup(file) {
  if (!file) return;
  await busy(async () => {
    if (file.size > BACKUP_LIMIT) throw new ReviewError("Файл резервной копии слишком большой.");
    const { session, progress } = readBackup(await file.text());
    setReview(await createReview(state.db, session, progress));
    state.markedFilter = "marked";
    state.listLimit = PAGE_SIZE;
    notice("Выгрузка с прогрессом восстановлена.");
    go("review");
  }, "Открываем резервную копию…");
}

async function changeProgress(action, { move = true, toList = false } = {}) {
  await busy(async () => {
    try {
      state.progress = await updateReview(state.db, state.session, action);
    } catch (error) {
      state.progress = (await readReview(state.db, state.session.id)).progress;
      render();
      throw error;
    }
    if (toList) state.editIndex = null;
    if (action.type === "status") notice("Статус сохранён.");
    else if (action.type === "note") notice(action.note.trim() ? "Заметка сохранена." : "Заметка удалена.");
    else notice("");
    render();
    if (move) focusView(true);
  });
}

function offerDownload(data, type, name) {
  notice("Файл готов.");
  const link = $("notice-link");
  state.download = URL.createObjectURL(new Blob([data], { type }));
  link.href = state.download;
  link.download = name;
  link.textContent = "Сохранить файл";
  link.hidden = false;
  link.click();
}

function fileStem(filename) {
  return filename.replace(/\.xlsx$/i, "").replace(/[\\/:*?"<>|\x00-\x1F]/g, "-").slice(0, 118) || "geolead";
}

async function exportFile(filter, backup = false) {
  if (!state.session) return;
  await busy(async () => {
    const { session, progress } = await readReview(state.db, state.session.id);
    const base = fileStem(session.filename);
    if (backup) {
      offerDownload(makeBackup(session, progress), "application/json", `${base}-прогресс.json`);
      return;
    }
    const data = await workerOperation({ type: "export", session, progress, filter });
    offerDownload(data, EXCEL_MIME, `${base}-${filter === "all" ? "проверка" : "выборка"}.xlsx`);
  }, backup ? "Готовим резервную копию…" : "Готовим файл Excel…");
}

async function handleAction(buttonNode) {
  const { action, index, id, status } = buttonNode.dataset;
  if (state.busy || state.loading) return;
  switch (action) {
    case "new-import":
      notice("");
      go("import");
      break;
    case "resume":
      notice("");
      go(state.session ? "review" : "import");
      break;
    case "marked":
      notice("");
      go("marked");
      break;
    case "open-candidate":
      state.editIndex = Number(index);
      renderMarked();
      focusView(true);
      break;
    case "more":
      state.listLimit += PAGE_SIZE;
      renderMarked();
      break;
    case "open-file":
      await busy(async () => {
        setReview(await activateReview(state.db, id));
        state.markedFilter = "marked";
        state.listLimit = PAGE_SIZE;
        notice("");
        go("review");
      });
      break;
    case "import-backup":
      $("backup-input").click();
      break;
    case "export-all":
      await exportFile("all");
      break;
    case "export-filter":
      await exportFile(state.markedFilter);
      break;
    case "export-backup":
      await exportFile("all", true);
      break;
    case "previous":
    case "next":
    case "batch":
      await changeProgress({ type: action, expectedCursor: state.progress.cursor });
      break;
    case "status": {
      const isQueue = state.panel === "review";
      await changeProgress({
        type: "status", status, index: Number(index), advance: isQueue,
        expectedCursor: isQueue ? Number(index) : undefined,
      }, { toList: !isQueue });
      break;
    }
  }
}

for (const tab of tabs) {
  tab.addEventListener("click", async () => {
    if (state.loading || state.busy) return;
    const target = tab.dataset.tab;
    notice("");
    if (target === "files" && state.db) {
      await busy(async () => {
        state.files = await listFiles(state.db);
        go(target);
      });
    } else {
      go(target === "review" && !state.session ? "import" : target);
    }
  });
}
app.addEventListener("click", event => {
  const action = event.target.closest("[data-action]");
  if (action) void handleAction(action);
});
app.addEventListener("submit", event => {
  event.preventDefault();
  const value = event.target.dataset.noteIndex;
  if (value === undefined) return;
  const index = Number(value);
  const note = event.target.querySelector("textarea").value;
  void changeProgress({
    type: "note", note, index,
    expectedCursor: state.panel === "review" ? index : undefined,
  }, { move: false });
});
app.addEventListener("change", event => {
  if (event.target.id !== "mark-filter") return;
  state.markedFilter = event.target.value;
  state.listLimit = PAGE_SIZE;
  notice("");
  renderMarked();
  $("mark-filter").focus({ preventScroll: true });
});
$("choose-file").addEventListener("click", () => {
  if (!state.busy && state.db) $("xlsx-input").click();
});
$("xlsx-input").addEventListener("change", event => {
  const [file] = event.target.files;
  event.target.value = "";
  if (file) void addWorkbook(file);
});
$("backup-input").addEventListener("change", event => {
  const [file] = event.target.files;
  event.target.value = "";
  if (file) void restoreBackup(file);
});
$("load-demo").addEventListener("click", () => void addWorkbook(null, true));
$("return-review").addEventListener("click", () => go("review"));
$("notice-close").addEventListener("click", () => notice(""));
for (const key of ["region", "category"]) {
  $(key).addEventListener("change", () => {
    $(`${key}-custom`).hidden = $(key).value !== "custom";
  });
}
const drop = $("dropzone");
drop.addEventListener("dragover", event => {
  event.preventDefault();
  if (state.db && !state.busy) drop.classList.add("is-dragging");
});
drop.addEventListener("dragleave", event => {
  if (!drop.contains(event.relatedTarget)) drop.classList.remove("is-dragging");
});
drop.addEventListener("drop", event => {
  event.preventDefault();
  drop.classList.remove("is-dragging");
  const [file] = event.dataTransfer.files;
  if (file) void addWorkbook(file);
});

const dialog = $("install-dialog");
$("install-button").addEventListener("click", () => {
  if (dialog.open) return;
  if (dialog.showModal) dialog.showModal();
  else dialog.setAttribute("open", "");
});
$("close-install").addEventListener("click", () => {
  if (dialog.close) dialog.close();
  else dialog.removeAttribute("open");
});
dialog.addEventListener("click", event => {
  if (event.target === dialog) dialog.close();
});

async function init() {
  try {
    state.db = await openDatabase();
    const id = await activeId(state.db);
    if (id) {
      setReview(await readReview(state.db, id));
      state.panel = "review";
    }
  } catch {
    notice("Локальное хранилище недоступно. Откройте приложение в обычном режиме Safari.", "error");
  } finally {
    state.loading = false;
    render();
  }
}

function registerOffline() {
  if (!("serviceWorker" in navigator)) return;
  navigator.serviceWorker.register("./sw.js", { updateViaCache: "none" }).then(() => {
    const update = () => { $("offline-status").hidden = !navigator.serviceWorker.controller; };
    navigator.serviceWorker.addEventListener("controllerchange", update);
    update();
  }).catch(() => {
    // The page can still import, check, and export files while it is open.
    $("offline-status").hidden = true;
  });
}

void init();
registerOffline();
