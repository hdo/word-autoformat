// Reine Prüflogik ohne Office.js – läuft im Browser und in Node (für Tests).
(function (root) {
  const DEFAULT_SETTINGS = {
    fontName: "Arial",
    fontSize: 11,
    alignment: "Justified",
    lineSpacing: 1.15,
    checkListAlignment: false,
    minLength: 40,
  };

  const ALIGNMENT_LABELS = {
    Justified: "Blocksatz",
    Left: "Linksbündig",
    Centered: "Zentriert",
    Right: "Rechtsbündig",
  };

  // Formatvorlagen, die nie Fließtext sind (Word-interne Namen aus styleBuiltIn).
  const SKIP_BUILTIN = /^(Heading\d|Title|Subtitle|Toc\d|TocHeading|Caption|Header|Footer|FootnoteText|EndnoteText|Quote|IntenseQuote)$/i;

  // Sprachabhängige Vorlagennamen als Fallback, falls styleBuiltIn "Other" liefert.
  const SKIP_STYLE_NAME = /^(Überschrift|Heading|Titel|Title|Untertitel|Subtitle|Verzeichnis|TOC|Inhaltsverzeichnis|Beschriftung|Caption|Kopfzeile|Header|Fußzeile|Footer)/i;

  /**
   * Entscheidet, ob ein Absatz geprüft wird.
   * @returns {{kind: "text"|"list"} | {skip: string}}
   */
  function classify(p, settings) {
    const text = (p.text || "").replace(/[\s ​ - ]+/g, " ").trim();
    if (!text) return { skip: "leer" };
    if (p.tableNestingLevel > 0) return { skip: "Tabelle" };
    if (p.styleBuiltIn && SKIP_BUILTIN.test(p.styleBuiltIn)) return { skip: "Formatvorlage" };
    if (p.style && SKIP_STYLE_NAME.test(p.style)) return { skip: "Formatvorlage" };
    if (p.isListItem) return { kind: "list" };
    if (looksLikeBodyText(text, settings)) return { kind: "text" };
    return { skip: "kein Fließtext" };
  }

  // Fließtext: ganzer Satz (endet mit Satzzeichen, mind. 4 Wörter) oder langer Absatz.
  // Damit fallen Anschriften, Datumszeilen, Grußformeln, Ankreuzfelder usw. heraus.
  function looksLikeBodyText(text, settings) {
    if (text.length >= Math.max(settings.minLength, 1) * 2) return true;
    const words = text.split(" ").length;
    return words >= 4 && /[.!?:;…)"“”»]$/.test(text);
  }

  /** Liefert die Liste der Abweichungen eines Absatzes (leer = in Ordnung). */
  function findIssues(p, kind, settings) {
    const issues = [];
    const fontName = p.fontName || "";
    if (fontName.toLowerCase() !== settings.fontName.toLowerCase()) {
      issues.push({ type: "font", label: fontName ? `Schriftart ${fontName}` : "Schriftart gemischt" });
    }
    if (p.fontSize == null || Math.abs(p.fontSize - settings.fontSize) > 0.01) {
      issues.push({
        type: "size",
        label: p.fontSize == null ? "Schriftgröße gemischt" : `${formatSize(p.fontSize)} pt`,
      });
    }
    if ((kind === "text" || settings.checkListAlignment) && p.alignment !== settings.alignment) {
      issues.push({ type: "alignment", label: ALIGNMENT_LABELS[p.alignment] || p.alignment || "Ausrichtung gemischt" });
    }
    const lines = toLines(p.lineSpacing);
    if (lines == null || Math.abs(lines - settings.lineSpacing) > 0.01) {
      issues.push({
        type: "lineSpacing",
        label: lines == null ? "Zeilenabstand gemischt" : `Zeilenabstand ${formatNumber(lines, 2)}`,
      });
    }
    return issues;
  }

  // Word.js liefert den Zeilenabstand in Punkt; 12 pt entsprechen einfachem Zeilenabstand.
  const POINTS_PER_LINE = 12;
  function toLines(points) {
    return typeof points === "number" && points > 0 ? points / POINTS_PER_LINE : null;
  }
  function toPoints(lines) {
    return lines * POINTS_PER_LINE;
  }

  function formatNumber(n, decimals) {
    const f = 10 ** decimals;
    return String(Math.round(n * f) / f).replace(".", ",");
  }

  function formatSize(n) {
    return formatNumber(n, 1);
  }

  /** Überschriftenebene (1–9) eines Absatzes oder null. */
  function headingLevel(p) {
    const builtIn = /^Heading(\d)$/i.exec(p.styleBuiltIn || "");
    if (builtIn) return Number(builtIn[1]);
    const named = /^(?:Überschrift|Heading)\s*(\d)$/i.exec(p.style || "");
    return named ? Number(named[1]) : null;
  }

  const DOCUMENT_START = { key: -1, title: "Vor dem ersten Kapitel", path: "" };

  /**
   * Prüft alle Absätze. Erwartet einfache Objekte mit den geladenen Eigenschaften.
   * Jedes Ergebnis erhält das (Unter-)Kapitel, also die nächste Überschrift davor.
   */
  function checkParagraphs(paragraphs, settings) {
    const results = [];
    let checked = 0;
    let headings = []; // aktueller Überschriftenpfad, z. B. [Kapitel 1, Unterkapitel 1.2]
    paragraphs.forEach((p, index) => {
      const level = headingLevel(p);
      const title = (p.text || "").trim();
      if (level && title) {
        headings = headings.filter((h) => h.level < level);
        headings.push({ level, title, index });
      }
      const c = classify(p, settings);
      if (c.skip) return;
      checked++;
      const issues = findIssues(p, c.kind, settings);
      if (issues.length) {
        const current = headings[headings.length - 1];
        const chapter = current
          ? { key: current.index, title: current.title, path: headings.slice(0, -1).map((h) => h.title).join(" › ") }
          : DOCUMENT_START;
        results.push({ index, kind: c.kind, text: p.text.trim(), issues, chapter });
      }
    });
    return { checked, results };
  }

  /** Fasst Ergebnisse je Kapitel zusammen (Reihenfolge wie im Dokument). */
  function groupByChapter(results) {
    const groups = new Map();
    for (const r of results) {
      if (!groups.has(r.chapter.key)) groups.set(r.chapter.key, { chapter: r.chapter, results: [], summary: new Map() });
      const g = groups.get(r.chapter.key);
      g.results.push(r);
      for (const i of r.issues) g.summary.set(i.label, (g.summary.get(i.label) || 0) + 1);
    }
    return [...groups.values()];
  }

  const api = {
    DEFAULT_SETTINGS,
    ALIGNMENT_LABELS,
    classify,
    findIssues,
    headingLevel,
    checkParagraphs,
    groupByChapter,
    formatSize,
    formatNumber,
    toPoints,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Checker = api;
})(typeof self !== "undefined" ? self : this);
