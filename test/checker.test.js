const test = require("node:test");
const assert = require("node:assert");
const C = require("../src/checker.js");

const S = C.DEFAULT_SETTINGS;
const body = {
  text: "Dies ist ein gewöhnlicher Absatz im Fließtext.",
  style: "Standard",
  styleBuiltIn: "Normal",
  alignment: "Justified",
  lineSpacing: 13.8, // 1,15 Zeilen
  isListItem: false,
  tableNestingLevel: 0,
  fontName: "Arial",
  fontSize: 11,
};

test("korrekter Fließtext hat keine Abweichungen", () => {
  assert.deepStrictEqual(C.checkParagraphs([body], S), { checked: 1, results: [] });
});

test("erkennt Schriftart, Größe und Ausrichtung", () => {
  const p = { ...body, fontName: "Calibri", fontSize: 10.5, alignment: "Left" };
  const [r] = C.checkParagraphs([p], S).results;
  assert.deepStrictEqual(r.issues.map((i) => i.type), ["font", "size", "alignment"]);
  assert.strictEqual(r.issues[1].label, "10,5 pt");
});

test("gemischte Formatierung gilt als Abweichung", () => {
  const [r] = C.checkParagraphs([{ ...body, fontName: "", fontSize: null }], S).results;
  assert.deepStrictEqual(r.issues.map((i) => i.label), ["Schriftart gemischt", "Schriftgröße gemischt"]);
});

test("überspringt leere Absätze, Tabellen, Überschriften und Verzeichnisse", () => {
  const skipped = [
    { ...body, text: "    " },
    { ...body, tableNestingLevel: 1 },
    { ...body, styleBuiltIn: "Heading2" },
    { ...body, styleBuiltIn: "Other", style: "Überschrift 2" },
    { ...body, styleBuiltIn: "Toc1" },
  ];
  assert.strictEqual(C.checkParagraphs(skipped, S).checked, 0);
});

test("überspringt kurze Zeilen ohne Satzende (Anschrift, Grußformel)", () => {
  for (const text of ["Musterstraße 1", "12345 Musterstadt", "Freundliche Grüße", "Datum: 01.01.2026"]) {
    assert.ok(C.classify({ ...body, text }, S).skip, text);
  }
  assert.strictEqual(C.classify({ ...body, text: "Das Ziel wurde teilweise erreicht." }, S).kind, "text");
});

test("Aufzählungen: Schrift wird geprüft, Ausrichtung nur auf Wunsch", () => {
  const li = { ...body, text: "Kurz", isListItem: true, alignment: "Left" };
  assert.strictEqual(C.checkParagraphs([li], S).results.length, 0);
  const [r] = C.checkParagraphs([li], { ...S, checkListAlignment: true }).results;
  assert.strictEqual(r.issues[0].type, "alignment");
  const [r2] = C.checkParagraphs([{ ...li, fontSize: 12 }], S).results;
  assert.strictEqual(r2.issues[0].type, "size");
});

test("Zeilenabstand: 1,15 ist korrekt, Abweichungen werden erkannt", () => {
  assert.strictEqual(C.checkParagraphs([body], S).results.length, 0);
  const [r] = C.checkParagraphs([{ ...body, lineSpacing: 12 }], S).results;
  assert.deepStrictEqual(r.issues, [{ type: "lineSpacing", label: "Zeilenabstand 1" }]);
  const [r2] = C.checkParagraphs([{ ...body, lineSpacing: 18 }], S).results;
  assert.strictEqual(r2.issues[0].label, "Zeilenabstand 1,5");
  assert.strictEqual(C.checkParagraphs([{ ...body, lineSpacing: 18 }], { ...S, lineSpacing: 1.5 }).results.length, 0);
  assert.strictEqual(C.toPoints(1.15).toFixed(1), "13.8");
});

test("Zeilenabstand wird auch bei Aufzählungen geprüft", () => {
  const li = { ...body, text: "Kurz", isListItem: true, lineSpacing: 12 };
  assert.strictEqual(C.checkParagraphs([li], S).results[0].issues[0].type, "lineSpacing");
});

test("Ergebnisse werden dem nächsten (Unter-)Kapitel zugeordnet", () => {
  const h = (level, text) => ({ ...body, text, styleBuiltIn: `Heading${level}` });
  const bad = (text) => ({ ...body, text, fontSize: 10.5 });
  const ps = [
    bad("Ein Satz vor der ersten Überschrift steht hier."),
    h(1, "Anamnese"),
    h(2, "Überweisungskontext"),
    bad("Erster abweichender Absatz im Unterkapitel."),
    { ...body, text: "Korrekter Absatz im Unterkapitel steht hier." },
    bad("Zweiter abweichender Absatz im Unterkapitel."),
    h(1, "Aktueller Stand"),
    { ...bad("Absatz mit anderer Schrift im Kapitel."), fontName: "Calibri" },
  ];
  const groups = C.groupByChapter(C.checkParagraphs(ps, S).results);
  assert.deepStrictEqual(
    groups.map((g) => [g.chapter.title, g.chapter.path, g.results.length]),
    [
      ["Vor dem ersten Kapitel", "", 1],
      ["Überweisungskontext", "Anamnese", 2],
      ["Aktueller Stand", "", 1],
    ]
  );
  assert.deepStrictEqual([...groups[1].summary], [["10,5 pt", 2]]);
});

test("Überschriften werden auch über den deutschen Vorlagennamen erkannt", () => {
  assert.strictEqual(C.headingLevel({ styleBuiltIn: "Other", style: "Überschrift 2" }), 2);
  assert.strictEqual(C.headingLevel({ styleBuiltIn: "Normal", style: "Standard" }), null);
});
