/* global Office, Word, Checker */
const STORAGE_KEY = "autoformat.settings";
const PARAGRAPH_PROPS =
  "items/text,items/style,items/styleBuiltIn,items/alignment,items/lineSpacing,items/isListItem,items/tableNestingLevel,items/font/name,items/font/size";

const $ = (id) => document.getElementById(id);
let settings = loadSettings();
let results = [];
let checkedCount = 0;
const ignored = new Set(); // Texte von Absätzen, die der Nutzer ignoriert hat
const openChapters = new Set(); // aufgeklappte Kapitel bleiben nach erneuter Prüfung offen

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) {
    setStatus("Dieses Add-In funktioniert nur in Word.", "error");
    return;
  }
  $("check").disabled = false;
  $("check").onclick = () => run(checkDocument);
  $("fixAll").onclick = () => run(() => fix(results));
  $("settings").onsubmit = saveSettingsFromForm;
  $("resetSettings").onclick = resetSettings;
  fillSettingsForm();
});

// ---------- Einstellungen ----------

function loadSettings() {
  try {
    const stored = JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}");
    return { ...Checker.DEFAULT_SETTINGS, ...stored };
  } catch {
    return { ...Checker.DEFAULT_SETTINGS };
  }
}

function storeSettings() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
  } catch {
    // Speicher nicht verfügbar – Einstellungen gelten dann nur bis zum Schließen.
  }
}

function fillSettingsForm() {
  $("fontName").value = settings.fontName;
  $("fontSize").value = settings.fontSize;
  $("alignment").value = settings.alignment;
  $("lineSpacing").value = settings.lineSpacing;
  $("checkListAlignment").checked = settings.checkListAlignment;
  $("rule").textContent =
    `Regel: ${settings.fontName}, ${Checker.formatSize(settings.fontSize)} pt, ` +
    `${Checker.ALIGNMENT_LABELS[settings.alignment]}, ` +
    `Zeilenabstand ${Checker.formatNumber(settings.lineSpacing, 2)}`;
}

function saveSettingsFromForm(event) {
  event.preventDefault();
  settings = {
    ...settings,
    fontName: $("fontName").value.trim() || Checker.DEFAULT_SETTINGS.fontName,
    fontSize: parseFloat($("fontSize").value) || Checker.DEFAULT_SETTINGS.fontSize,
    alignment: $("alignment").value,
    lineSpacing: parseFloat($("lineSpacing").value) || Checker.DEFAULT_SETTINGS.lineSpacing,
    checkListAlignment: $("checkListAlignment").checked,
  };
  storeSettings();
  fillSettingsForm();
  clearResults("Einstellungen gespeichert. Bitte das Dokument neu prüfen.");
}

function resetSettings() {
  settings = { ...Checker.DEFAULT_SETTINGS };
  storeSettings();
  fillSettingsForm();
  clearResults("Standardeinstellungen wiederhergestellt.");
}

// ---------- Prüfen ----------

async function checkDocument() {
  setStatus("Prüfe Dokument …");
  await Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(PARAGRAPH_PROPS);
    await context.sync();
    const report = Checker.checkParagraphs(paragraphs.items.map(toPlain), settings);
    checkedCount = report.checked;
    results = report.results.filter((r) => !ignored.has(r.text));
    render();
  });
}

function toPlain(p) {
  return {
    text: p.text,
    style: p.style,
    styleBuiltIn: p.styleBuiltIn,
    alignment: p.alignment,
    lineSpacing: p.lineSpacing,
    isListItem: p.isListItem,
    tableNestingLevel: p.tableNestingLevel,
    fontName: p.font.name,
    fontSize: p.font.size,
  };
}

// Holt die Word-Absätze zu Ergebnissen. Der Index wird über den Text abgesichert,
// damit Änderungen am Dokument seit der Prüfung nicht den falschen Absatz treffen.
async function getParagraphs(context, list) {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load("items/text");
  await context.sync();
  return list.map((r) => {
    const same = (p) => p.text.trim() === r.text;
    let p = paragraphs.items[r.index];
    if (!p || !same(p)) p = paragraphs.items.find(same);
    if (!p) throw new Error("Absatz nicht mehr gefunden – das Dokument wurde geändert. Bitte neu prüfen.");
    return p;
  });
}

// ---------- Korrigieren ----------

function applyFix(paragraph, result) {
  for (const issue of result.issues) {
    if (issue.type === "font") paragraph.font.name = settings.fontName;
    if (issue.type === "size") paragraph.font.size = settings.fontSize;
    if (issue.type === "alignment") paragraph.alignment = settings.alignment;
    if (issue.type === "lineSpacing") paragraph.lineSpacing = Checker.toPoints(settings.lineSpacing);
  }
}

// Korrigiert die übergebenen Ergebnisse (ein Absatz, ein Kapitel oder alle) und prüft neu.
async function fix(list) {
  if (!list.length) return;
  setStatus(list.length === 1 ? "Korrigiere Absatz …" : `Korrigiere ${list.length} Absätze …`);
  await Word.run(async (context) => {
    const paragraphs = await getParagraphs(context, list);
    paragraphs.forEach((p, i) => applyFix(p, list[i]));
    await context.sync();
  });
  await checkDocument();
}

// Markiert im Dokument den Bereich vom ersten bis zum letzten betroffenen Absatz.
async function select(list) {
  await Word.run(async (context) => {
    const paragraphs = await getParagraphs(context, list);
    const first = paragraphs[0];
    const last = paragraphs[paragraphs.length - 1];
    const range = first === last ? first.getRange("Whole") : first.getRange("Start").expandTo(last.getRange("End"));
    range.select();
    await context.sync();
  });
}

function ignore(list) {
  list.forEach((r) => ignored.add(r.text));
  results = results.filter((r) => !ignored.has(r.text));
  render();
}

// ---------- Anzeige ----------

function render() {
  const groups = Checker.groupByChapter(results);
  $("results").replaceChildren(...groups.map(renderGroup));
  $("fixAll").disabled = results.length === 0;
  const hint = ignored.size ? ` (${ignored.size} ignoriert)` : "";
  if (results.length === 0) {
    setStatus(`✓ ${checkedCount} Absätze geprüft – keine offenen Abweichungen.${hint}`, "ok");
  } else {
    setStatus(
      `${checkedCount} Absätze geprüft: ${results.length} mit Abweichungen in ` +
        `${groups.length} ${groups.length === 1 ? "Kapitel" : "Kapiteln"}.${hint}`
    );
  }
}

function renderGroup(group) {
  const { chapter, results: list } = group;
  const li = document.createElement("li");
  li.className = "group";

  const head = document.createElement("div");
  head.className = "group-head";
  if (chapter.path) {
    const path = document.createElement("div");
    path.className = "path";
    path.textContent = chapter.path;
    head.append(path);
  }
  const title = document.createElement("button");
  title.className = "snippet title";
  title.title = "Betroffene Absätze im Dokument markieren";
  title.textContent = chapter.title;
  title.onclick = () => run(() => select(list));
  head.append(title);

  const chips = document.createElement("div");
  chips.className = "chips";
  for (const [label, count] of group.summary) {
    chips.append(chip(count > 1 ? `${label} (${count}×)` : label));
  }

  const actions = document.createElement("div");
  actions.className = "item-actions";
  actions.append(
    button("Anzeigen", () => run(() => select(list)), "link"),
    button("Ignorieren", () => ignore(list), "link"),
    button(list.length === 1 ? "Korrigieren" : "Kapitel korrigieren", () => run(() => fix(list)))
  );

  const details = document.createElement("details");
  details.className = "paragraphs";
  details.open = openChapters.has(chapter.key);
  details.ontoggle = () => (details.open ? openChapters.add(chapter.key) : openChapters.delete(chapter.key));
  const summary = document.createElement("summary");
  summary.textContent = list.length === 1 ? "1 Absatz" : `${list.length} Absätze`;
  const items = document.createElement("ul");
  items.append(...list.map(renderItem));
  details.append(summary, items);

  li.append(head, chips, actions, details);
  return li;
}

function renderItem(result) {
  const li = document.createElement("li");

  const snippet = document.createElement("button");
  snippet.className = "snippet";
  snippet.title = "Im Dokument anzeigen";
  snippet.textContent = result.text;
  snippet.onclick = () => run(() => select([result]));

  const chips = document.createElement("div");
  chips.className = "chips";
  if (result.kind === "list") chips.append(chip("Aufzählung", "kind"));
  result.issues.forEach((i) => chips.append(chip(i.label)));

  const actions = document.createElement("div");
  actions.className = "item-actions";
  actions.append(
    button("Ignorieren", () => ignore([result]), "link"),
    button("Korrigieren", () => run(() => fix([result])))
  );

  li.append(snippet, chips, actions);
  return li;
}

function chip(text, extra) {
  const span = document.createElement("span");
  span.className = "chip" + (extra ? " " + extra : "");
  span.textContent = text;
  return span;
}

function button(text, onclick, className) {
  const b = document.createElement("button");
  b.textContent = text;
  b.onclick = onclick;
  if (className) b.className = className;
  return b;
}

function clearResults(message) {
  results = [];
  $("results").replaceChildren();
  $("fixAll").disabled = true;
  setStatus(message);
}

function setStatus(text, kind) {
  const el = $("status");
  el.textContent = text;
  el.className = "status" + (kind ? " " + kind : "");
}

// Führt eine Aktion aus, sperrt währenddessen die Hauptbuttons und zeigt Fehler an.
async function run(action) {
  $("check").disabled = true;
  $("fixAll").disabled = true;
  try {
    await action();
  } catch (err) {
    console.error(err);
    setStatus(err.message || String(err), "error");
  } finally {
    $("check").disabled = false;
    $("fixAll").disabled = results.length === 0;
  }
}
