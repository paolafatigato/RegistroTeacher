// =====================================================================
//  SCHEDE DI VALUTAZIONE
//  Un documento Word (.docx, modificabile anche in Google Documenti) per
//  ogni alunno valutato: consegna, voto, voti e commenti voce per voce,
//  griglia di valutazione e, sotto il 6, l'invito a rifare il compito.
//  Tutto finisce in uno ZIP con una cartella, più l'elenco per l'invio.
//  Si usa dalla vista Genitori, dopo app.js (ne legge stato e funzioni).
// =====================================================================

const SCHEDA_REDO_DEFAULT =
  "Il voto è inferiore a 6: ti invito a rifare il compito tenendo conto dei commenti e della griglia di valutazione, e a riconsegnarlo.";

// ── ZIP (senza compressione): basta per i .docx e per la cartella ───────

const SCHEDA_CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

function schedaCrc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) crc = SCHEDA_CRC_TABLE[(crc ^ bytes[i]) & 255] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

/** files: [{ name, data }] con data stringa o Uint8Array. Torna un Uint8Array. */
function schedaZip(files) {
  const encoder = new TextEncoder();
  const now = new Date();
  const time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const date = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  // Record binario: lista di [valore, numero di byte] in little endian.
  const record = (fields) => {
    const out = [];
    fields.forEach(([value, size]) => {
      for (let i = 0; i < size; i++) out.push((value >>> (8 * i)) & 255);
    });
    return new Uint8Array(out);
  };
  const parts = [];
  const directory = [];
  let offset = 0;
  files.forEach((file) => {
    const name = encoder.encode(file.name);
    const data = typeof file.data === "string" ? encoder.encode(file.data) : file.data;
    // 0x0800 = nomi in UTF-8 (accenti nei cognomi)
    const common = [[20, 2], [0x0800, 2], [0, 2], [time, 2], [date, 2],
      [schedaCrc32(data), 4], [data.length, 4], [data.length, 4], [name.length, 2], [0, 2]];
    const local = record([[0x04034b50, 4], ...common]);
    directory.push(record([[0x02014b50, 4], [20, 2], ...common,
      [0, 2], [0, 2], [0, 2], [0, 4], [offset, 4]]), name);
    parts.push(local, name, data);
    offset += local.length + name.length + data.length;
  });
  const dirSize = directory.reduce((sum, part) => sum + part.length, 0);
  const end = record([[0x06054b50, 4], [0, 2], [0, 2], [files.length, 2], [files.length, 2],
    [dirSize, 4], [offset, 4], [0, 2]]);
  const all = [...parts, ...directory, end];
  const zip = new Uint8Array(all.reduce((sum, part) => sum + part.length, 0));
  let position = 0;
  all.forEach((part) => {
    zip.set(part, position);
    position += part.length;
  });
  return zip;
}

// ── DOCX: i pochi pezzi di WordprocessingML che servono ─────────────────

function schedaXml(text) {
  return String(text ?? "")
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

/** Un tratto di testo; gli "a capo" diventano interruzioni di riga. */
function schedaRun(text, { bold, italic, size, color } = {}) {
  const props =
    (bold ? "<w:b/>" : "") +
    (italic ? "<w:i/>" : "") +
    (color ? `<w:color w:val="${color}"/>` : "") +
    (size ? `<w:sz w:val="${size * 2}"/><w:szCs w:val="${size * 2}"/>` : "");
  const body = String(text ?? "")
    .split(/\r?\n/)
    .map((line) => `<w:t xml:space="preserve">${schedaXml(line)}</w:t>`)
    .join("<w:br/>");
  return `<w:r><w:rPr>${props}</w:rPr>${body}</w:r>`;
}

function schedaPara(runs, { before = 0, after = 120, center, keepNext } = {}) {
  return `<w:p><w:pPr>${keepNext ? "<w:keepNext/>" : ""}<w:spacing w:before="${before}" w:after="${after}"/>` +
    `${center ? '<w:jc w:val="center"/>' : ""}</w:pPr>${[].concat(runs).join("")}</w:p>`;
}

function schedaHeading(text) {
  return schedaPara(schedaRun(text, { bold: true, size: 13, color: "1F4E79" }), { before: 200, keepNext: true });
}

/** rows: [[{ text | paragraphs, bold, fill, center, span }]], widths in twip. */
function schedaTable(widths, rows, { size = 10, headerRows = 1 } = {}) {
  const border = (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`;
  const grid = widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
  const body = rows
    .map((row, rowIndex) => {
      let column = 0;
      const cells = row
        .map((cell) => {
          const span = cell.span || 1;
          const width = widths.slice(column, column + span).reduce((a, b) => a + b, 0);
          column += span;
          const paragraphs = (cell.paragraphs || [{ text: cell.text }])
            .map((p) => schedaPara(
              schedaRun(p.text, { bold: p.bold ?? cell.bold, italic: p.italic, size }),
              { after: 0, center: cell.center }
            ))
            .join("");
          return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>` +
            `${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ""}` +
            `${cell.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${cell.fill}"/>` : ""}` +
            `</w:tcPr>${paragraphs}</w:tc>`;
        })
        .join("");
      return `<w:tr><w:trPr><w:cantSplit/>${rowIndex < headerRows ? "<w:tblHeader/>" : ""}</w:trPr>${cells}</w:tr>`;
    })
    .join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/>` +
    `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(border).join("")}</w:tblBorders>` +
    `<w:tblLayout w:type="fixed"/>` +
    `<w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="90" w:type="dxa"/>` +
    `<w:bottom w:w="50" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
    `<w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`;
}

function schedaSectPr(landscape) {
  const [w, h] = landscape ? [16838, 11906] : [11906, 16838];
  return `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}"${landscape ? ' w:orient="landscape"' : ""}/>` +
    `<w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" w:header="400" w:footer="400" w:gutter="0"/></w:sectPr>`;
}

function schedaDocx(bodyXml) {
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const type = "application/vnd.openxmlformats-officedocument.wordprocessingml";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  return schedaZip([
    {
      name: "[Content_Types].xml",
      data: `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/>` +
        `<Override PartName="/word/styles.xml" ContentType="${type}.styles+xml"/></Types>`,
    },
    {
      name: "_rels/.rels",
      data: `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`,
    },
    {
      name: "word/_rels/document.xml.rels",
      data: `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
    },
    {
      name: "word/styles.xml",
      data: `${head}<w:styles ${ns}><w:docDefaults><w:rPrDefault><w:rPr>` +
        `<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/>` +
        `<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="it-IT"/></w:rPr></w:rPrDefault></w:docDefaults>` +
        `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    },
    { name: "word/document.xml", data: `${head}<w:document ${ns}><w:body>${bodyXml}</w:body></w:document>` },
  ]);
}

// ── Contenuto della scheda ──────────────────────────────────────────────

/** Versione svolta, voto e completezza di un alunno per la verifica. */
function schedaStudentResult(student, test) {
  const defaultVersion = getDefaultVersion(test);
  const versionId = isStudentFacilitated(student, test)
    ? getFacilitatedVersionId(test)
    : getStudentVersionId(student, test.id, defaultVersion?.id);
  const version = getVersionById(test, versionId) ?? defaultVersion;
  if (!hasAnyScoreEntered(student, test, version)) return null;
  const scores = student.scores?.[test.id] ?? {};
  const missing = (version.sections ?? []).reduce((count, section) => {
    const sc = scores[section.id];
    const subs = section.subsections ?? [];
    if (!subs.length) return count + (parseNumber(sc?.direct) === null ? 1 : 0);
    return count + subs.filter((sub) => parseNumber(sc?.subsections?.[sub.id]) === null).length;
  }, 0);
  const grade = formatScore(getFinalScore(student, test, version));
  return { student, version, grade, missing, redo: grade !== "" && grade < 6 };
}

/** Righe "Voce / Voto / Giudizio e commento" con quello che c'è in Valutazione. */
function schedaRows(result, test) {
  const { student, version } = result;
  const rows = [];
  (version.sections ?? []).forEach((section) => {
    const sc = student.scores?.[test.id]?.[section.id] ?? {};
    const comments = sc.comments ?? {};
    const subs = section.subsections ?? [];
    const sectionComment = String(comments.direct ?? "").trim();
    const sectionName = section.name || "Sezione";
    if (!subs.length) {
      rows.push({ key: `sec_${section.id}`, name: sectionName, section: true,
        value: sc.direct ?? "", max: formatScore(getSectionMax(section)),
        target: { sectionId: section.id, subId: null }, text: sectionComment });
      return;
    }
    // Sezione con una sola voce: basta una riga.
    const single = subs.length === 1;
    if (!single || sectionComment) {
      rows.push({ key: `sec_${section.id}`, name: sectionName, section: true,
        value: formatScore(getSectionScore(student, test, section)), max: formatScore(getSectionMax(section)),
        text: sectionComment });
    }
    const fallback = getSectionTotals(section).fallbackPerSubMax;
    subs.forEach((sub) => {
      const raw = sc.subsections?.[sub.id];
      const score = parseNumber(raw);
      const judgment = score === null ? "" : String(sub.rubric?.[score] ?? "").trim();
      const comment = String(comments[sub.id] ?? "").trim();
      rows.push({
        key: sub.id,
        name: single ? sectionName : sub.name || "Voce",
        value: score === null ? "" : raw, max: formatScore(getSubsectionMax(section, sub, fallback)),
        target: { sectionId: section.id, subId: sub.id },
        text: [judgment, comment !== judgment ? comment : ""].filter(Boolean).join("\n"),
      });
    });
  });
  rows.forEach((row) => { row.score = `${row.value === "" ? "—" : row.value} / ${row.max}`; });
  return rows;
}

/** Griglia intera, con segnata la casella del voto ottenuto. null se è vuota. */
function schedaRubric(result, test) {
  const grid = buildParentRubricGrid(result.student, test, result.version);
  if (!grid) return null;
  const columns = grid.sections.flatMap((section) => section.subsections);
  if (!columns.some((column) => Object.keys(column.judgments).length)) return null;
  const rows = [];
  for (let vote = grid.maxRow; vote >= 0; vote--) {
    // Righe senza alcun giudizio (e senza il voto dell'alunno): si saltano.
    if (!columns.some((c) => c.judgments[vote] || c.studentScore === vote)) continue;
    rows.push({
      vote,
      cells: columns.map((column) => {
        const mine = column.studentScore !== null && Math.round(column.studentScore) === vote;
        return { mine, text: vote > column.max ? "—" : String(column.judgments[vote] ?? (mine ? "✔" : "")) };
      }),
    });
  }
  const targets = (result.version.sections ?? []).flatMap((section) =>
    (section.subsections ?? []).map((sub) => ({ sectionId: section.id, subId: sub.id })));
  columns.forEach((column, i) => { column.target = targets[i]; });
  return { sections: grid.sections, columns, rows };
}

// Ciò che il docente cambia nell'anteprima vale solo per il documento (non
// tocca Valutazione) e sta in student.parentConfig[testId].scheda.

function schedaRedoDefault(test) {
  return test.redoNote ?? SCHEDA_REDO_DEFAULT;
}

/** Tutto ciò che compare nel documento di un alunno, modifiche comprese. */
function schedaModel(result, test, className) {
  const { student } = result;
  const edits = student.parentConfig?.[test.id]?.scheda ?? {};
  const bonus = getStudentCheckBonus(student, test);
  const label = [test.checkboxLabel, student.checks?.[test.id]?.note].filter(Boolean).join(" — ");
  const rubric = schedaRubric(result, test);
  return {
    testTitle: test.title || "Verifica",
    studentName: student.id || student.name,
    className,
    subject: test.subject || "",
    task: test.taskDescription ?? "",
    grade: result.grade,
    bonusText: bonus !== 0 ? `Il voto comprende ${formatCheckBonus(bonus)}${label ? ` (${label})` : ""}.` : "",
    rows: schedaRows(result, test).map((row) => {
      const custom = edits.comments?.[row.key];
      return { ...row, auto: row.text, text: custom ?? row.text, edited: custom !== undefined };
    }),
    note: edits.note ?? "",
    redo: result.redo,
    redoNote: edits.redo ?? schedaRedoDefault(test),
    rubric,
    showRubric: Boolean(rubric) && (edits.rubric ?? test.schedeShowRubric ?? true),
  };
}

// ── Il documento Word ───────────────────────────────────────────────────

function schedaResultsTable(model) {
  const head = ["Voce", "Voto", "Giudizio e commento"].map((text) => ({ text, bold: true, fill: "D9E2F3" }));
  const rows = model.rows.map((row) => {
    const fill = row.section ? "F2F2F2" : "";
    return [
      { text: row.name, bold: row.section, fill },
      { text: row.score, bold: row.section, center: true, fill },
      { text: row.text, fill },
    ];
  });
  return schedaTable([2300, 1000, 6900], [head, ...rows]);
}

function schedaRubricTable({ sections, columns, rows }) {
  const head = { bold: true, fill: "D9E2F3", center: true };
  const sectionRow = [{ ...head, text: "Voto" }];
  const subRow = [{ ...head, text: "" }];
  sections.forEach((section) => {
    sectionRow.push({ ...head, text: section.name, span: section.subsections.length });
    section.subsections.forEach((sub) => subRow.push({ ...head, text: `${sub.name} /${sub.max}` }));
  });
  const body = rows.map((row) => [
    { text: String(row.vote), bold: true, center: true },
    ...row.cells.map((cell) => ({ text: cell.text, bold: cell.mine, fill: cell.mine ? "FFE699" : "" })),
  ]);
  const voteWidth = 700;
  const columnWidth = Math.floor((15100 - voteWidth) / columns.length);
  const size = columns.length > 8 ? 7 : columns.length > 5 ? 8 : 9;
  return schedaTable([voteWidth, ...columns.map(() => columnWidth)], [sectionRow, subRow, ...body], { size, headerRows: 2 });
}

function schedaDocument(model) {
  const field = (label, value) => schedaPara([schedaRun(`${label}: `, { bold: true }), schedaRun(value)], { after: 0 });
  const parts = [
    schedaPara(schedaRun("Scheda di valutazione", { bold: true, size: 18, color: "1F4E79" }), { after: 60 }),
    field("Verifica", model.testTitle),
    field("Alunno/a", model.studentName),
    field("Classe", model.className),
  ];
  if (model.subject) parts.push(field("Materia", model.subject));
  if (model.task.trim()) {
    parts.push(schedaHeading("Il compito richiesto"), schedaPara(schedaRun(model.task.trim())));
  }
  parts.push(schedaPara(schedaRun(`Voto: ${model.grade} / 10`, { bold: true, size: 16 }), { before: 200 }));
  if (model.bonusText) parts.push(schedaPara(schedaRun(model.bonusText, { italic: true })));
  parts.push(schedaHeading("Voti e commenti"), schedaResultsTable(model));
  if (model.note.trim()) {
    parts.push(schedaHeading("Nota per te"), schedaPara(schedaRun(model.note.trim())));
  }
  if (model.redo && model.redoNote.trim()) {
    parts.push(schedaHeading("Da rifare"), schedaPara(schedaRun(model.redoNote.trim(), { bold: true })));
  }
  if (model.showRubric) {
    // Chiude la sezione verticale: la griglia va su pagina orizzontale.
    parts.push(
      `<w:p><w:pPr>${schedaSectPr(false)}</w:pPr></w:p>`,
      schedaHeading("Griglia di valutazione (in giallo il tuo livello)"),
      schedaRubricTable(model.rubric),
      schedaPara([], { after: 0 }),
      schedaSectPr(true)
    );
  } else {
    parts.push(schedaPara([], { after: 0 }), schedaSectPr(false));
  }
  return schedaDocx(parts.join(""));
}

// ── Cartella ZIP ────────────────────────────────────────────────────────

function schedaSafeName(text) {
  return String(text ?? "").replace(/[\\/:*?"<>|\u0000-\u001f]+/g, " ").replace(/\s+/g, " ").trim();
}

/** Email collegate agli alunni (sezione Genitori): { studentId: [email] }. */
function schedaLoadEmails() {
  if (!fbDb || !fbUser) return Promise.resolve({});
  const load = fbDb.ref(`/parentAccountsByTeacher/${fbUser.uid}`).once("value").then((snapshot) => {
    const byStudent = {};
    Object.values(snapshot.val() || {}).forEach((link) => {
      if (!link?.email) return;
      Object.keys(normalizeStudentsMap(link)).forEach((studentId) => {
        (byStudent[studentId] ||= []).push(link.email);
      });
    });
    return byStudent;
  });
  const timeout = new Promise((resolve) => setTimeout(() => resolve({}), 8000));
  return Promise.race([load, timeout]).catch(() => ({}));
}

function schedaFileName(model) {
  return `valutazione-${schedaSafeName(model.testTitle)}-${schedaSafeName(model.studentName)}-${schedaSafeName(model.className)}`;
}

function schedaSave(bytes, type, fileName) {
  const url = URL.createObjectURL(new Blob([bytes], { type }));
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function downloadScheda(result, test, className) {
  const model = schedaModel(result, test, className);
  schedaSave(schedaDocument(model),
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document", `${schedaFileName(model)}.docx`);
}

async function downloadSchede(results, test, className) {
  // I modelli prima dell'attesa: le email arrivano in modo asincrono.
  const models = results.map((result) => ({ result, model: schedaModel(result, test, className) }));
  const testTitle = test.title || "verifica";
  const folder = `valutazione-${schedaSafeName(testTitle)}-${schedaSafeName(className)}`;
  const emails = await schedaLoadEmails();
  const used = new Set();
  const list = [["Alunno", "Email", "Voto", "Da rifare", "File", "Invito a rifare"]];
  const files = models.map(({ result, model }) => {
    const base = schedaFileName(model);
    let name = `${base}.docx`;
    for (let n = 2; used.has(name.toLowerCase()); n++) name = `${base} (${n}).docx`;
    used.add(name.toLowerCase());
    list.push([
      model.studentName,
      (emails[result.student.id] || []).join("; "),
      String(model.grade),
      model.redo ? "sì" : "no",
      name,
      model.redo ? model.redoNote.trim() : "",
    ]);
    return { name: `${folder}/${name}`, data: schedaDocument(model) };
  });
  // BOM: Excel legge bene gli accenti.
  files.push({
    name: `${folder}/elenco-invio.csv`,
    data: "﻿" + list.map((row) => row.map(escapeCsv).join(",")).join("\r\n"),
  });
  files.push({
    name: `${folder}/messaggio-per-gemini.txt`,
    data:
`Nella cartella Drive "${folder}" ci sono il file "elenco-invio.csv" e un documento di valutazione per ogni alunno.
Per ogni riga dell'elenco prepara una email separata:
- destinatario: l'indirizzo nella colonna "Email" (se è vuoto, non preparare la email e segnalami il nome);
- oggetto: "Valutazione: ${testTitle}";
- testo: saluta l'alunno, indica il voto e riporta quello che c'è nel suo documento (compito richiesto, voti, commenti ed eventuale griglia);
- se "Da rifare" è "sì", aggiungi il testo della colonna "Invito a rifare";
- allega o collega solo il documento indicato nella colonna "File", mai quelli di altri alunni.
Prepara le bozze e fammele controllare prima dell'invio.
`,
  });
  schedaSave(schedaZip(files), "application/zip", `${folder}.zip`);
  return { count: results.length, withoutEmail: list.slice(1).filter((row) => !row[1]).length };
}

// ── Vista Genitori: barra, pulsanti per alunno e anteprima modificabile ──

var schedaPreview = null; // { testId, classId, studentId }

function schedaClassResults(classItem, test) {
  return (classItem?.students ?? []).map((student) => schedaStudentResult(student, test)).filter(Boolean);
}

/** Verifica, classe e risultato riletti dallo stato: Firebase può sostituire gli oggetti. */
function schedaLookup(ids) {
  const test = state.tests.find((t) => t.id === ids?.testId);
  const classItem = state.classes.find((c) => c.id === ids?.classId);
  const student = classItem?.students.find((s) => s.id === ids?.studentId);
  const result = test && student ? schedaStudentResult(student, test) : null;
  return { test, classItem, student, result };
}

/** Chiamata da renderParentsView(): aggiorna la barra "Schede di valutazione". */
function renderSchedeBar(classItem, test) {
  const bar = document.getElementById("schedeBar");
  if (!bar) return;
  bar.hidden = !classItem || !test;
  if (bar.hidden) return;
  document.getElementById("schedeTask").value = test.taskDescription ?? "";
  document.getElementById("schedeRedo").value = schedaRedoDefault(test);
  document.getElementById("schedeRubric").checked = test.schedeShowRubric ?? true;
  const count = schedaClassResults(classItem, test).length;
  const button = document.getElementById("schedeDownloadBtn");
  button.textContent = `⬇️ Scarica tutti (${count}) in una cartella ZIP`;
  button.disabled = !count;
  document.getElementById("schedeStatus").textContent = count
    ? `${count} alunni valutati su ${classItem.students.length}`
    : "Nessun alunno valutato per questa verifica.";
}

/** Chiamata da renderParentsView(): la scheda di un alunno, col bordo del colore del voto. */
function buildSchedaCard(student, classItem, test) {
  const ids = { testId: test.id, classId: classItem.id, studentId: student.id };
  const result = schedaStudentResult(student, test);
  const make = (tag, text, className) => {
    const el = document.createElement(tag);
    if (text != null) el.textContent = text;
    if (className) el.className = className;
    return el;
  };
  const editor = (value, placeholder, onChange) => {
    const area = make("textarea", null, "scheda-card-edit");
    area.value = value;
    area.placeholder = placeholder;
    area.rows = 1;
    area.addEventListener("input", () => autoResizeRubricInput(area));
    area.addEventListener("change", () => onChange(area.value));
    return area;
  };

  const card = make("div", null, `parent-student-card scheda-card ${result ? gradeTierClass(result.grade) : "not-graded"}`);
  const head = make("div", null, "parent-student-head");
  head.appendChild(make("span", student.name || "Studente", "parent-student-name"));
  const pdpMark = typeof pdpStar === "function" ? pdpStar(student, false, true) : null; // codici PDP: solo per l'insegnante
  if (pdpMark) head.appendChild(pdpMark);
  head.appendChild(make("span", result ? `Voto ${result.grade}` : "Non ancora valutato", "scheda-card-grade"));
  card.appendChild(head);
  if (!result) return card;

  const addButton = (text, title, action) => {
    const button = make("button", text, "btn btn-secondary btn-small");
    button.type = "button";
    button.title = title;
    button.addEventListener("click", action);
    head.appendChild(button);
  };
  addButton("📄 Anteprima", "Vedi e modifica il documento di valutazione", () => openSchedaPreview(ids));
  addButton("⬇️ Scarica documento", "Scarica il documento Word di questo alunno", () => {
    const found = schedaLookup(ids);
    if (found.result) downloadScheda(found.result, found.test, found.classItem.name);
  });

  card.appendChild(editor(student.parentConfig?.[test.id]?.scheda?.note ?? "", "Aggiungi qui una nota (compare nel documento)…",
    (value) => setSchedaEdit(ids, "note", value || undefined)));

  const table = make("table", null, "scheda-card-table");
  const headRow = table.insertRow();
  ["Sezione", "Voto", "Commento"].forEach((text) => headRow.appendChild(make("th", text)));
  const updates = [];
  // Si aggiorna sul posto: ridisegnando si perderebbe il campo cliccato dopo.
  const onScore = (target, value) => {
    if (!setSchedaScore(ids, target, value)) return;
    const found = schedaLookup(ids);
    if (!found.result) {
      renderParentsView();
      return;
    }
    const model = schedaModel(found.result, found.test, found.classItem.name);
    model.rows.forEach((row, i) => updates[i](row));
    card.className = `parent-student-card scheda-card ${gradeTierClass(model.grade)}`;
    head.querySelector(".scheda-card-grade").textContent = `Voto ${model.grade}`;
  };
  schedaModel(result, test, classItem.name).rows.forEach((row) => {
    const tr = table.insertRow();
    if (row.section) tr.className = "is-section";
    updates.push(schedaTableRow(tr, row, { ids: () => ids, editor, onScore }));
  });
  card.appendChild(table);
  return card;
}

function openSchedaPreview(ids) {
  schedaPreview = ids;
  renderSchedaPreview();
  const dialog = document.getElementById("schedaDialog");
  if (!dialog.open) dialog.showModal();
  const paper = document.getElementById("schedaPaper");
  paper.querySelectorAll("textarea.scheda-edit").forEach(autoResizeRubricInput);
  paper.scrollTop = 0;
}

/** Salva una modifica del documento; value === undefined torna al testo automatico. */
function setSchedaEdit(ids, key, value, rowKey) {
  const { student, test } = schedaLookup(ids);
  if (!student || !test) return;
  const cfg = ensureParentConfigStore(student, test.id);
  cfg.scheda ||= {};
  const target = rowKey ? (cfg.scheda.comments ||= {}) : cfg.scheda;
  const name = rowKey || key;
  if (value === undefined) delete target[name];
  else target[name] = value;
  saveState();
}

/** Cambia il voto vero (quello di Valutazione). false se non è cambiato nulla. */
function setSchedaScore(ids, target, value) {
  const { student, test } = schedaLookup(ids);
  if (!student || !test) return false;
  ensureScoreStore(student, test.id, target.sectionId);
  const store = student.scores[test.id][target.sectionId];
  const holder = target.subId ? store.subsections : store;
  const key = target.subId || "direct";
  if (parseNumber(holder[key]) === value) return false;
  holder[key] = value;
  saveState();
  renderTestTable();
  return true;
}

/** Cella "Voto": il numero si clicca e si cambia, "/ max" resta in grigio. */
function schedaScoreCell(cell, row, onChange) {
  cell.classList.add("scheda-score");
  const max = document.createElement("span");
  max.className = "scheda-max";
  max.textContent = `/ ${row.max}`;
  if (!row.target) {
    const total = document.createElement("span");
    total.className = "scheda-total";
    cell.append(total, max);
    return (next) => { total.textContent = next.value; };
  }
  const input = document.createElement("input");
  input.type = "text";
  input.inputMode = "decimal";
  input.className = "scheda-score-input";
  input.placeholder = "—";
  input.title = `Clicca per cambiare il voto (da 0 a ${row.max}), anche in Valutazione`;
  input.setAttribute("aria-label", `Voto ${row.name}`);
  let current = String(row.value);
  input.addEventListener("focus", () => input.select());
  input.addEventListener("keydown", (event) => {
    if (event.key === "Enter") input.blur();
  });
  input.addEventListener("change", () => {
    const text = input.value.trim().replace(",", ".");
    let value = parseNumber(text);
    if (text !== "" && value === null) {
      input.value = current;
      return;
    }
    if (value !== null) value = Math.max(0, Math.min(value, Number(row.max) || value));
    input.value = value ?? "";
    onChange(row.target, value);
  });
  cell.append(input, max);
  return (next) => {
    current = String(next.value);
    input.value = current;
  };
}

/** Riga di una tabella (scheda o anteprima); restituisce come aggiornarla. */
function schedaTableRow(tr, row, { ids, editor, onScore }) {
  tr.insertCell().textContent = row.name;
  const showScore = schedaScoreCell(tr.insertCell(), row, onScore);
  const cell = tr.insertCell();
  let auto = row.auto;
  const area = editor(row.text, "—", (value) => {
    const custom = value === auto ? undefined : value;
    setSchedaEdit(ids(), "comments", custom, row.key);
    cell.classList.toggle("is-edited", custom !== undefined);
  });
  cell.appendChild(area);
  const update = (next) => {
    auto = next.auto;
    showScore(next);
    area.value = next.text;
    cell.classList.toggle("is-edited", next.edited);
    autoResizeRubricInput(area);
  };
  showScore(row);
  cell.classList.toggle("is-edited", row.edited);
  return update;
}

function renderSchedaPreview() {
  const { test, classItem, result } = schedaLookup(schedaPreview);
  const paper = document.getElementById("schedaPaper");
  if (!result) {
    document.getElementById("schedaDialog").close();
    return;
  }
  const model = schedaModel(result, test, classItem.name);
  const make = (tag, text, className) => {
    const el = document.createElement(tag);
    if (text != null) el.textContent = text;
    if (className) el.className = className;
    return el;
  };
  const editor = (value, placeholder, onChange) => {
    const area = make("textarea", null, "scheda-edit");
    area.value = value;
    area.placeholder = placeholder;
    area.rows = 1;
    area.addEventListener("input", () => autoResizeRubricInput(area));
    area.addEventListener("change", () => onChange(area.value));
    return area;
  };

  paper.innerHTML = "";
  const page = make("div", null, "scheda-page");
  page.appendChild(make("h2", "Scheda di valutazione"));
  [["Verifica", model.testTitle], ["Alunno/a", model.studentName], ["Classe", model.className], ["Materia", model.subject]]
    .forEach(([label, value]) => {
      if (!value) return;
      const line = make("div");
      line.append(make("b", `${label}: `), value);
      page.appendChild(line);
    });

  page.appendChild(make("h4", "Il compito richiesto (uguale per tutti)"));
  page.appendChild(editor(model.task, "Facoltativo: spiega che cosa dovevano fare…", (value) => {
    const found = schedaLookup(schedaPreview);
    if (!found.test) return;
    found.test.taskDescription = value;
    document.getElementById("schedeTask").value = value;
    saveState();
  }));

  const updates = []; // da rifare quando cambia un voto
  const onScore = (target, value) => {
    if (!setSchedaScore(schedaPreview, target, value)) return;
    const found = schedaLookup(schedaPreview);
    if (!found.result) {
      renderSchedaPreview();
      return;
    }
    const next = schedaModel(found.result, found.test, found.classItem.name);
    updates.forEach((update) => update(next, found.result));
  };

  const grade = make("div", null, "scheda-grade");
  const bonusLine = make("em");
  const warning = make("div", null, "scheda-warning");
  const showTotals = (next, res) => {
    grade.textContent = "";
    grade.append(`Voto: ${next.grade} `, make("span", "/ 10", "scheda-max"));
    bonusLine.textContent = next.bonusText;
    bonusLine.hidden = !next.bonusText;
    warning.textContent = `⚠️ ${res.missing} voci senza voto, contano 0 (avviso solo per te)`;
    warning.hidden = !res.missing;
  };
  showTotals(model, result);
  updates.push(showTotals);
  page.append(grade, bonusLine, warning);

  page.appendChild(make("h4", "Voti e commenti"));
  const table = make("table");
  const headRow = table.insertRow();
  ["Voce", "Voto", "Giudizio e commento"].forEach((text) => headRow.appendChild(make("th", text)));
  model.rows.forEach((row, i) => {
    const tr = table.insertRow();
    if (row.section) tr.className = "scheda-section";
    const update = schedaTableRow(tr, row, { ids: () => schedaPreview, editor, onScore });
    updates.push((next) => update(next.rows[i]));
  });
  page.appendChild(table);

  page.appendChild(make("h4", "Nota personale per questo alunno (compare solo se scrivi qualcosa)"));
  page.appendChild(editor(model.note, "Aggiungi una nota personale…", (value) =>
    setSchedaEdit(schedaPreview, "note", value || undefined)));

  const redoBox = make("div");
  redoBox.hidden = !model.redo;
  updates.push((next) => {
    redoBox.hidden = !next.redo;
    redoBox.querySelectorAll("textarea").forEach(autoResizeRubricInput);
  });
  {
    redoBox.appendChild(make("h4", "Da rifare"));
    redoBox.appendChild(editor(model.redoNote, "Vuoto = nessun invito", (value) => {
      const found = schedaLookup(schedaPreview);
      if (!found.test) return;
      setSchedaEdit(schedaPreview, "redo", value === schedaRedoDefault(found.test) ? undefined : value);
    }));
  }
  page.appendChild(redoBox);
  paper.appendChild(page);

  if (model.showRubric) {
    const sheet = make("div", null, "scheda-page scheda-page--wide");
    sheet.appendChild(make("h4", "Griglia di valutazione (in giallo il tuo livello)"));
    sheet.appendChild(make("div", "Clicca una casella per dare quel voto (cambia anche in Valutazione).", "scheda-grid-hint"));
    let grid = null;
    let shownVotes = "";
    let cells = [];
    const showGrid = ({ rubric }) => {
      if (!rubric) return;
      const votes = rubric.rows.map((row) => row.vote).join();
      // Stesse righe: si cambiano solo le caselle, senza ricreare la tabella.
      if (votes !== shownVotes) {
        shownVotes = votes;
        cells = [];
        const table = make("table", null, "scheda-rubric");
        const sectionRow = table.insertRow();
        const subRow = table.insertRow();
        const voteTh = make("th", "Voto");
        voteTh.rowSpan = 2;
        sectionRow.appendChild(voteTh);
        rubric.sections.forEach((section) => {
          const th = make("th", section.name);
          th.colSpan = section.subsections.length;
          sectionRow.appendChild(th);
          section.subsections.forEach((sub) => {
            const subTh = make("th", `${sub.name} `);
            subTh.appendChild(make("span", `/${sub.max}`, "scheda-max"));
            subRow.appendChild(subTh);
          });
        });
        rubric.rows.forEach((row) => {
          const tr = table.insertRow();
          tr.appendChild(make("th", row.vote));
          cells.push(rubric.columns.map((column) => {
            const td = tr.insertCell();
            if (row.vote <= column.max) {
              td.classList.add("is-clickable");
              td.tabIndex = 0;
              td.addEventListener("click", () => onScore(column.target, row.vote));
              td.addEventListener("keydown", (event) => {
                if (event.key !== "Enter" && event.key !== " ") return;
                event.preventDefault();
                onScore(column.target, row.vote);
              });
            }
            return td;
          }));
        });
        if (grid) grid.replaceWith(table);
        else sheet.appendChild(table);
        grid = table;
      }
      rubric.rows.forEach((row, y) => row.cells.forEach((cell, x) => {
        cells[y][x].textContent = cell.text;
        cells[y][x].classList.toggle("is-mine", cell.mine);
      }));
    };
    showGrid(model);
    updates.push(showGrid);
    paper.appendChild(sheet);
  }
  paper.querySelectorAll("textarea.scheda-edit").forEach(autoResizeRubricInput);

  const rubricCheck = document.getElementById("schedaRubric");
  rubricCheck.checked = model.showRubric;
  rubricCheck.disabled = !model.rubric;
  rubricCheck.parentElement.title = model.rubric ? "" : "La griglia di questa verifica è vuota";

  const results = schedaClassResults(classItem, test);
  const index = results.findIndex((r) => r.student.id === schedaPreview.studentId);
  document.getElementById("schedaTitle").textContent = `${model.studentName} (${index + 1}/${results.length})`;
  document.getElementById("schedaPrevBtn").disabled = index <= 0;
  document.getElementById("schedaNextBtn").disabled = index >= results.length - 1;
}

(function initSchede() {
  const dialog = document.getElementById("schedaDialog");
  if (!dialog) return;
  const on = (id, event, handler) => document.getElementById(id).addEventListener(event, handler);
  // Salva il campo su cui si sta scrivendo prima di chiudere o cambiare alunno.
  const commit = () => document.activeElement?.blur?.();

  const saveShared = (key, value) => {
    const test = getSelectedTest();
    if (!test) return;
    test[key] = value;
    saveState();
  };
  on("schedeTask", "change", (e) => saveShared("taskDescription", e.target.value));
  on("schedeRedo", "change", (e) => saveShared("redoNote", e.target.value));
  on("schedeRubric", "change", (e) => {
    const test = getSelectedTest();
    if (!test) return;
    // Vale per tutta la classe: azzera le scelte fatte sui singoli documenti.
    getSelectedClass()?.students.forEach((s) => delete s.parentConfig?.[test.id]?.scheda?.rubric);
    saveShared("schedeShowRubric", e.target.checked);
  });
  on("schedeDownloadBtn", "click", async () => {
    const test = getSelectedTest();
    const classItem = getSelectedClass();
    if (!test || !classItem) return;
    const button = document.getElementById("schedeDownloadBtn");
    const status = document.getElementById("schedeStatus");
    button.disabled = true;
    status.textContent = "Preparo i documenti…";
    try {
      const done = await downloadSchede(schedaClassResults(classItem, test), test, classItem.name);
      status.textContent = `✅ ${done.count} documenti scaricati.` +
        (done.withoutEmail ? ` ${done.withoutEmail} senza email in "elenco-invio.csv".` : "");
    } catch (error) {
      console.error(error);
      status.textContent = "❌ Errore: " + error.message;
    } finally {
      button.disabled = false;
    }
  });

  const move = (step) => {
    commit();
    const { test, classItem } = schedaLookup(schedaPreview);
    if (!test || !classItem) return;
    const results = schedaClassResults(classItem, test);
    const next = results[results.findIndex((r) => r.student.id === schedaPreview.studentId) + step];
    if (next) openSchedaPreview({ ...schedaPreview, studentId: next.student.id });
  };
  on("schedaPrevBtn", "click", () => move(-1));
  on("schedaNextBtn", "click", () => move(1));
  on("schedaRubric", "change", (e) => {
    setSchedaEdit(schedaPreview, "rubric", e.target.checked);
    renderSchedaPreview();
  });
  on("schedaResetBtn", "click", () => {
    if (!confirm("Tornare al testo automatico? Le modifiche fatte a questo documento si perdono.")) return;
    const { student, test } = schedaLookup(schedaPreview);
    if (student?.parentConfig?.[test.id]) delete student.parentConfig[test.id].scheda;
    saveState();
    renderSchedaPreview();
  });
  on("schedaDownloadBtn", "click", () => {
    commit();
    const { test, classItem, result } = schedaLookup(schedaPreview);
    if (result) downloadScheda(result, test, classItem.name);
  });
  on("schedaCloseBtn", "click", () => {
    commit();
    dialog.close();
  });
  dialog.addEventListener("cancel", commit); // tasto Esc
  dialog.addEventListener("close", renderParentsView);

  // app.js parte prima di questo file: se si apre già su Genitori, ridisegna.
  if (document.getElementById("parentsView").classList.contains("active")) renderParentsView();
})();
