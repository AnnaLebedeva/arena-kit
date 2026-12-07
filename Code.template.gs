// Generated per arena. Keep the spreadsheet and the Apps Script project organizer-only.
const ARENA = __ARENA_CONFIG__;
const HEADERS = [
  "Ключ записи", "Время UTC", "Рецензент", "Строка источника", "Запрос",
  "Ответ A", "Ответ B", "Выбор A/B", "Номер исходного варианта",
  "Как называлась исходная колонка", "Комментарий",
];

function authorize_(key) {
  if (typeof key !== "string" || !/^[a-f0-9]{40}$/.test(key)) return null;
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, key)
    .map(byte => (byte & 255).toString(16).padStart(2, "0")).join("");
  return ARENA.reviewers[digest] || null;
}

function requireReviewer_(key) {
  const reviewer = authorize_(key);
  if (!reviewer) throw new Error("Недействительное приглашение");
  return reviewer;
}

function doGet(event) {
  if (!authorize_(event?.parameter?.key)) {
    return HtmlService.createHtmlOutput("<p>Откройте персональную ссылку, полученную от организатора.</p>")
      .setTitle(ARENA.title);
  }
  return HtmlService.createHtmlOutputFromFile("Index").setTitle(ARENA.title)
    .addMetaTag("viewport", "width=device-width,initial-scale=1");
}

// It returns nothing to the page. The results URL is printed only in editor logs.
function setupArena() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const props = PropertiesService.getScriptProperties();
    const settingsKey = "ARENA_RESULTS_" + ARENA.datasetId;
    let saved = JSON.parse(props.getProperty(settingsKey) || "null");
    let book;
    if (saved) {
      book = SpreadsheetApp.openById(saved.id);
    } else {
      book = ARENA.spreadsheetId
        ? SpreadsheetApp.openById(ARENA.spreadsheetId)
        : SpreadsheetApp.create("Голоса — " + ARENA.title);
      saved = {id: book.getId(), tab: "Голоса " + ARENA.datasetId.slice(0, 10)};
      props.setProperty(settingsKey, JSON.stringify(saved));
    }

    let sheet = book.getSheetByName(saved.tab);
    if (!sheet) sheet = book.insertSheet(saved.tab);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(5, 280);
      sheet.setColumnWidths(6, 2, 440);
      sheet.setColumnWidth(11, 360);
    }
    layout_(sheet);
    SpreadsheetApp.flush();
    console.log(book.getUrl() + "#gid=" + sheet.getSheetId());
  } finally {
    lock.releaseLock();
  }
}

function results_() {
  const settings = PropertiesService.getScriptProperties().getProperty("ARENA_RESULTS_" + ARENA.datasetId);
  if (!settings) throw new Error("Организатор ещё не запустил setupArena");
  const {id, tab} = JSON.parse(settings);
  const sheet = SpreadsheetApp.openById(id).getSheetByName(tab);
  if (!sheet) throw new Error("Лист голосов не найден");
  return sheet;
}

function layout_(sheet) {
  const names = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (new Set(names).size !== HEADERS.length || !HEADERS.every(header => names.includes(header))) {
    throw new Error("Проверьте заголовки первых 11 колонок листа голосов");
  }
  return names;
}

function unpack_(row, layout) {
  const value = (index) => row[layout.indexOf(HEADERS[index])];
  return {time: String(value(1)), pair: Number(value(3)), side: String(value(7)), comment: String(value(10))};
}

function getProgress(key) {
  const reviewer = requireReviewer_(key);
  const sheet = results_();
  const layout = layout_(sheet);
  const count = sheet.getLastRow() - 1;
  const idIndex = layout.indexOf(HEADERS[0]);
  const rows = count > 0 ? sheet.getRange(2, 1, count, HEADERS.length).getValues() : [];
  const votes = rows.filter(row => String(row[idIndex]).startsWith(reviewer.id + ":"))
    .map(row => unpack_(row, layout));
  return {reviewer, votes};
}

function swapFor_(reviewerId, pair) {
  let hash = 2166136261;
  for (const letter of reviewerId + ":" + pair) hash = Math.imul(hash ^ letter.charCodeAt(0), 16777619);
  hash = Math.imul(hash ^ (hash >>> 16), 0x85ebca6b);
  return ((hash ^ (hash >>> 13)) & 1) === 1;
}

function saveVote(key, entry) {
  const reviewer = requireReviewer_(key);
  const pair = entry && Number.isInteger(entry.pair) && ARENA.rows.find(row => row[0] === entry.pair);
  const hasComment = entry && Object.prototype.hasOwnProperty.call(entry, "comment");
  if (!pair || !["A", "B", ""].includes(entry.side) ||
      (hasComment && (typeof entry.comment !== "string" || entry.comment.length > 4000))) {
    throw new Error("Недопустимая запись");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = results_();
    const layout = layout_(sheet);
    const id = reviewer.id + ":" + entry.pair;
    const last = sheet.getLastRow();
    const hit = last > 1 ? sheet.getRange(2, layout.indexOf(HEADERS[0]) + 1, last - 1, 1)
      .createTextFinder(id).matchEntireCell(true).findNext() : null;
    const number = hit ? hit.getRow() : last + 1;
    if (number > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 100);
    const range = sheet.getRange(number, 1, 1, HEADERS.length);
    const previous = hit ? unpack_(range.getValues()[0], layout) : {side: "", comment: ""};
    const side = entry.side || previous.side;
    const comment = hasComment ? entry.comment : previous.comment;
    if (!hit && !side && !comment.trim()) throw new Error("Пустой ответ");

    const swapped = swapFor_(reviewer.id, entry.pair);
    const preferred = side ? ((side === "A") === swapped ? 2 : 1) : "";
    const time = new Date().toISOString();
    const values = [id, time, reviewer.label, entry.pair, pair[1], swapped ? pair[3] : pair[2],
      swapped ? pair[2] : pair[3], side, preferred, preferred ? ARENA.labels[preferred - 1] : "", comment];
    const cells = layout.map(header => SpreadsheetApp.newRichTextValue()
      .setText(String(values[HEADERS.indexOf(header)])).build());
    range.setRichTextValues([cells]);
    sheet.getRange(number, layout.indexOf(HEADERS[5]) + 1).setWrap(true).setVerticalAlignment("top");
    sheet.getRange(number, layout.indexOf(HEADERS[6]) + 1).setWrap(true).setVerticalAlignment("top");
    SpreadsheetApp.flush();
    return {pair: entry.pair, side, comment, time};
  } finally {
    lock.releaseLock();
  }
}
