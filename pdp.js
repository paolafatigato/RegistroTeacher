// =====================================================================
//  CODICI PDP (solo per l'insegnante)
//  Ogni alunno può avere dei codici del PDP (D = misure dispensative,
//  C = strumenti compensativi, M = strategie e metodologie inclusive).
//  Sono salvati come testo ("D7 D8 C6") in student.pdp e sul cloud in
//  /grading/pdp/{studentId}, come i voti: stessa sincronizzazione.
//
//  Si vedono SOLO qui nel registro (asterisco accanto al nome in Classi,
//  Valutazione e Genitori): non entrano mai nei dati pubblicati per le
//  famiglie (genitori.js), né nel documento Word di valutazione, né nei CSV.
// =====================================================================

const PDP_CODES = {
  D: {
    title: "Misure dispensative",
    codes: {
      D1: "Dispensa dalla lettura ad alta voce in classe",
      D2: "Dispensa dall'uso dei quattro caratteri di scrittura",
      D3: "Dispensa dal corsivo e dallo stampato minuscolo",
      D4: "Dispensa dalla scrittura sotto dettatura di testi e/o appunti",
      D5: "Dispensa dal ricopiare testi o espressioni dalla lavagna",
      D6: "Dispensa dallo studio mnemonico (tabelline, forme verbali, poesie)",
      D7: "Dispensa dall'utilizzo di tempi standard",
      D8: "Riduzione delle consegne senza modificare gli obiettivi",
      D9: "Dispensa da un eccessivo carico di compiti (meno pagine da studiare)",
      D10: "Dispensa dalla sovrapposizione di compiti e interrogazioni di più materie",
      D11: "Lingua straniera scritta valutata meno dell'orale, senza errori di ortografia e spelling",
      D12: "Libri di testo integrati con appunti registrati/digitali, mappe, schemi, formulari",
      D13: "Accordo su modalità e tempi delle verifiche scritte (supporti multimediali)",
      D14: "Accordo su tempi e modalità delle interrogazioni",
      D15: "Nelle verifiche, meno esercizi senza modificare gli obiettivi",
      D16: "Verifiche scritte a risposta multipla, poche domande aperte",
      D17: "Consegne lette / prove digitali leggibili dalla sintesi vocale",
      D18: "Prove orali che sostituiscono o completano lo scritto (mappe consentite)",
      D19: "Controllo del diario da parte dei docenti",
      D20: "Valutazione dei procedimenti e non dei calcoli nei problemi",
      D21: "Valutazione del contenuto e non degli errori ortografici",
      D22: "Altro",
    },
  },
  C: {
    title: "Strumenti compensativi",
    codes: {
      C1: "Computer (possibilmente con stampante)",
      C2: "Videoscrittura con correttore ortografico e sintesi vocale",
      C3: "Risorse audio (file digitali, audiolibri)",
      C4: "Registratore digitale per uso personale",
      C5: "Ausili per il calcolo (tavola pitagorica, calcolatrice)",
      C6: "Schemi, tabelle, mappe e diagrammi durante compiti e verifiche scritte",
      C7: "Formulari, schemi e mappe delle discipline scientifiche",
      C8: "Mappe e schemi durante le interrogazioni",
      C9: "Dizionari digitali",
      C10: "Software didattici e compensativi",
      C11: "Altro",
    },
  },
  M: {
    title: "Strategie e metodologie inclusive",
    codes: {
      M1: "Sensibilizzare gli alunni sulle specificità dei compagni con BES",
      M2: "Operare in continuità con la classe precedente",
      M3: "Prove di rilevazione; screening DSA",
      M4: "Stesura del PDP e monitoraggio della sua efficacia",
      M5: "Linguaggi diversi dal codice scritto (immagini, disegni, riepiloghi a voce)",
      M6: "Utilizzare mappe e schemi concettuali",
      M7: "Insegnare l'uso dei dispositivi extratestuali (titolo, paragrafi, immagini)",
      M8: "Promuovere inferenze e collegamenti tra conoscenze e discipline",
      M9: "Dividere gli obiettivi di un compito in «sotto obiettivi»",
      M10: "Offrire in anticipo schemi grafici dell'argomento di studio",
      M11: "Apprendimento dall'esperienza e didattica laboratoriale",
      M12: "Processi metacognitivi: autocontrollo e autovalutazione",
      M13: "Apprendimento cooperativo",
      M14: "Supporti multimediali",
    },
  },
};

const PDP_LABELS = Object.assign({}, ...Object.values(PDP_CODES).map((g) => g.codes));
const pdpOrder = (code) => ({ D: 0, C: 1, M: 2 }[code[0]] * 100 + parseInt(code.slice(1), 10));

/** Codici di un alunno come elenco ordinato (D…, poi C…, poi M…). */
function getStudentPdp(student) {
  const text = typeof student?.pdp === "string" ? student.pdp : "";
  return [...new Set(text.toUpperCase().match(/[DCM]\d{1,2}/g) || [])]
    .filter((c) => PDP_LABELS[c])
    .sort((a, b) => pdpOrder(a) - pdpOrder(b));
}

function setStudentPdp(student, codes) {
  const list = [...new Set(codes)].filter((c) => PDP_LABELS[c]).sort((a, b) => pdpOrder(a) - pdpOrder(b));
  if (list.length) student.pdp = list.join(" ");
  else delete student.pdp;
}

/**
 * Asterisco cliccabile accanto al nome. Senza codici non compare (null),
 * tranne con always=true (vista Classi, dove si possono aggiungere).
 * Con inline=true è un pulsante con la scritta «PDP» (scheda in Genitori) invece del triangolino nell'angolo.
 */
function pdpStar(student, always = false, inline = false) {
  const codes = getStudentPdp(student);
  if (!codes.length && !always) return null;
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "pdp-star" + (inline ? " pdp-star-inline" : "") + (codes.length ? "" : " is-empty");
  btn.textContent = inline ? "* PDP" : "*";
  btn.title = codes.length ? `PDP: ${codes.join(" ")}` : "Nessun codice PDP: clicca per aggiungerli";
  btn.setAttribute("aria-label", btn.title);
  ["click", "mousedown", "dblclick"].forEach((type) =>
    btn.addEventListener(type, (event) => event.stopPropagation()));
  btn.addEventListener("click", (event) => {
    event.preventDefault();
    openPdpDialog(student);
  });
  return btn;
}

// ── Finestra: vedi / modifica i codici di un alunno ─────────────────

function pdpEl(tag, text, className) {
  const el = document.createElement(tag);
  if (text != null) el.textContent = text;
  if (className) el.className = className;
  return el;
}

function openPdpDialog(student) {
  document.getElementById("pdpDialog")?.remove();
  const dialog = pdpEl("dialog", null, "pdp-dialog");
  dialog.id = "pdpDialog";
  const inner = pdpEl("div", null, "pdp-dialog-inner");
  dialog.appendChild(inner);

  const close = () => { dialog.close(); dialog.remove(); };
  dialog.addEventListener("cancel", () => dialog.remove());

  const showView = () => {
    inner.innerHTML = "";
    const codes = getStudentPdp(student);
    inner.appendChild(pdpEl("h3", `* PDP · ${student.name || "Alunno"}`));
    inner.appendChild(pdpEl("p", "Solo per te: non compare nelle pagine dei genitori.", "pdp-private"));
    if (!codes.length) inner.appendChild(pdpEl("p", "Nessun codice.", "pdp-none"));
    Object.entries(PDP_CODES).forEach(([letter, group]) => {
      const mine = codes.filter((c) => c[0] === letter);
      if (!mine.length) return;
      inner.appendChild(pdpEl("h4", group.title));
      const ul = pdpEl("ul", null, "pdp-list-view");
      mine.forEach((c) => {
        const li = pdpEl("li");
        li.appendChild(pdpEl("b", c));
        li.appendChild(document.createTextNode(" " + PDP_LABELS[c]));
        ul.appendChild(li);
      });
      inner.appendChild(ul);
    });
    const actions = pdpEl("div", null, "pdp-actions");
    const edit = pdpEl("button", "✏️ Modifica", "btn btn-secondary");
    edit.type = "button";
    edit.addEventListener("click", showEdit);
    const ok = pdpEl("button", "Chiudi", "btn btn-primary");
    ok.type = "button";
    ok.addEventListener("click", close);
    actions.append(edit, ok);
    inner.appendChild(actions);
  };

  const showEdit = () => {
    inner.innerHTML = "";
    const current = new Set(getStudentPdp(student));
    inner.appendChild(pdpEl("h3", `* PDP · ${student.name || "Alunno"}`));
    const boxes = [];
    const scroller = pdpEl("div", null, "pdp-edit-scroll");
    Object.values(PDP_CODES).forEach((group) => {
      scroller.appendChild(pdpEl("h4", group.title));
      Object.entries(group.codes).forEach(([code, label]) => {
        const row = pdpEl("label", null, "pdp-check");
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.value = code;
        cb.checked = current.has(code);
        boxes.push(cb);
        row.appendChild(cb);
        row.appendChild(pdpEl("b", code));
        row.appendChild(document.createTextNode(" " + label));
        scroller.appendChild(row);
      });
    });
    inner.appendChild(scroller);
    const actions = pdpEl("div", null, "pdp-actions");
    const cancel = pdpEl("button", "Annulla", "btn btn-secondary");
    cancel.type = "button";
    cancel.addEventListener("click", showView);
    const save = pdpEl("button", "Salva", "btn btn-primary");
    save.type = "button";
    save.addEventListener("click", () => {
      setStudentPdp(student, boxes.filter((b) => b.checked).map((b) => b.value));
      saveState();
      close();
      render();
    });
    actions.append(cancel, save);
    inner.appendChild(actions);
  };

  document.body.appendChild(dialog);
  (getStudentPdp(student).length ? showView : showEdit)();
  dialog.showModal();
}

// ── Importazione: un alunno per riga, es. «Verde Giulia · D7, D8, C6, M9» ──

/** Righe di testo → [{ name, codes }]; il nome è ciò che sta prima del primo codice. */
function parsePdpImport(text) {
  const out = [];
  String(text || "").split(/\r?\n/).forEach((line) => {
    const first = line.search(/(^|[^A-Za-z0-9])[DCMdcm]\d{1,2}(?![A-Za-z0-9])/);
    if (first < 0) return;
    const codes = [...new Set((line.slice(first).toUpperCase().match(/(?<![A-Z0-9])[DCM]\d{1,2}(?![A-Z0-9])/g) || []))]
      .filter((c) => PDP_LABELS[c]);
    const name = line.slice(0, first).replace(/[;,:\t\-–—|"]+/g, " ").replace(/\s+/g, " ").trim();
    if (name && codes.length) out.push({ name, codes });
  });
  return out;
}

function pdpMatchStudents(students, rawName) {
  const norm = (s) => String(s ?? "").trim().toLowerCase().replace(/\s+/g, " ");
  const tokens = (s) => norm(s).replace(/\./g, " ").split(" ").filter(Boolean);
  const csv = tokens(rawName);
  // ogni parola del registro ("Giulia V." / "Verde Giulia") deve trovare una parola diversa nel nome scritto;
  // un'iniziale vale per ogni parola che inizia con quella lettera
  const full = (student) => [student.name, student.id].some((label) => {
    const used = new Set();
    const own = tokens(label);
    return own.length > 0 && own.every((tok) => {
      const i = csv.findIndex((c, k) => !used.has(k) && (tok.length === 1 ? c.startsWith(tok) : c === tok));
      if (i < 0) return false;
      used.add(i);
      return true;
    });
  });
  let found = students.filter(full);
  if (!found.length) {
    // solo parte del nome (es. «Giulia»): vale se è univoco
    found = students.filter((student) => csv.length > 0 && [student.name, student.id].some((label) => {
      const own = tokens(label);
      return csv.every((c) => own.some((tok) => (c.length === 1 ? tok.startsWith(c) : tok === c)));
    }));
  }
  return found;
}

function openPdpImportDialog() {
  const selectedClass = getSelectedClass();
  if (!selectedClass) { alert("Apri prima una classe."); return; }
  document.getElementById("pdpImportDialog")?.remove();
  const dialog = pdpEl("dialog", null, "pdp-dialog");
  dialog.id = "pdpImportDialog";
  const inner = pdpEl("div", null, "pdp-dialog-inner");
  dialog.appendChild(inner);
  inner.appendChild(pdpEl("h3", `* Importa codici PDP · ${selectedClass.name}`));
  inner.appendChild(pdpEl("p",
    "Un alunno per riga: cognome e nome, poi i codici (D, C, M), separati da virgole, spazi o trattini. "
    + "Esempio: Verde Giulia Pauline: D7, D8, D15, C6, M9. I codici di un alunno indicato sostituiscono quelli di prima.",
    "pdp-private"));
  const area = document.createElement("textarea");
  area.rows = 8;
  area.placeholder = "Rossi Mario; D7 D8 C6\nVerde Giulia Pauline: D8, D13, D14, C6, C8, M6";
  area.className = "pdp-import-text";
  inner.appendChild(area);
  const file = document.createElement("input");
  file.type = "file";
  file.accept = ".csv,.tsv,.txt,text/plain,text/csv";
  file.addEventListener("change", async () => {
    if (file.files[0]) { area.value = await file.files[0].text(); refresh(); }
  });
  inner.appendChild(file);
  const report = pdpEl("div", null, "pdp-import-report");
  inner.appendChild(report);

  const actions = pdpEl("div", null, "pdp-actions");
  const cancel = pdpEl("button", "Annulla", "btn btn-secondary");
  cancel.type = "button";
  const apply = pdpEl("button", "Importa", "btn btn-primary");
  apply.type = "button";
  apply.disabled = true;
  actions.append(cancel, apply);
  inner.appendChild(actions);

  let plan = [];
  const refresh = () => {
    report.innerHTML = "";
    plan = [];
    const lost = [];
    parsePdpImport(area.value).forEach(({ name, codes }) => {
      const found = pdpMatchStudents(selectedClass.students, name);
      if (found.length === 1) plan.push({ student: found[0], codes });
      else lost.push(found.length > 1 ? `${name} (più alunni con questo nome: aggiungi il cognome)` : name);
    });
    plan.forEach(({ student, codes }) => report.appendChild(pdpEl("p", `✓ ${student.name} (${student.id}): ${codes.sort((a, b) => pdpOrder(a) - pdpOrder(b)).join(" ")}`, "pdp-ok")));
    lost.forEach((name) => report.appendChild(pdpEl("p", `✗ non trovato: ${name}`, "pdp-lost")));
    apply.disabled = plan.length === 0;
    apply.textContent = plan.length ? `Importa (${plan.length})` : "Importa";
  };
  area.addEventListener("input", refresh);

  const close = () => { dialog.close(); dialog.remove(); };
  cancel.addEventListener("click", close);
  dialog.addEventListener("cancel", () => dialog.remove());
  apply.addEventListener("click", () => {
    plan.forEach(({ student, codes }) => setStudentPdp(student, codes));
    saveState();
    close();
    render();
  });

  document.body.appendChild(dialog);
  dialog.showModal();
}

document.getElementById("pdpImportBtn")?.addEventListener("click", openPdpImportDialog);
