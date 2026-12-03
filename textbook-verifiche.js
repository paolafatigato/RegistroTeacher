// ── Verifiche dal Textbook ──────────────────────────────────────────────────
// Le griglie del libro (Engl Text-book) pronte da usare in "Nuova verifica".
// Ogni criterio diventa una colonna con voto max 10 (voto finale = media) e i
// descrittori finiscono nella 📐 Griglia di valutazione.
// Se una griglia cambia nel libro, va cambiata anche qui:
//   Sonnet 130 orale  → pagina [scaf-shk-oral]
//   Sonetto scritto   → pagina [scaf-shk-sw-grid]
//   Present simple conversazione → pagina [scaf-ps-oral] (oral-exam.js, il suo CSV ha questi nomi)
//   Orwell orale      → capitoli/orwell/orwell-oral.js (i nomi delle colonne
//                       sono gli stessi del suo CSV, così i voti si importano)
// Per aggiungerne una: un nuovo oggetto in TEXTBOOK_TESTS. In "bands" la chiave
// è il voto (o più voti separati da spazio) e il valore è il giudizio.
(() => {
  const TEXTBOOK_TESTS = [
    {
      title: "Sonnet 130 · Oral test",
      category: "Speaking",
      section: "Sonnet 130",
      criteria: [
        ["Meaning", { "4 5": "cannot translate the line, even with help", "6": "translates the main words; the meaning is not clear", "7 8": "translates the line correctly", "9 10": "translates it and explains it clearly in English" }],
        ["Form", { "4 5": "does not know where the line is or what it rhymes with", "6": "gives one or two pieces of information", "7 8": "syllables, position and rhyme are correct", "9 10": "all correct, with the rhyme scheme and iambic pentameter" }],
        ["Figures of speech", { "4 5": "names none", "6": "names one, without explaining", "7 8": "names the main figures and quotes the words", "9 10": "names all of them and explains why they are there" }],
        ["Words & message", { "4 5": "no comment on the words", "6": "one simple comment", "7 8": "explains a key word and links it to the poem", "9 10": "double meanings, irony, the twist: makes connections on their own" }],
        ["Speaking", { "4 5": "needs constant questions; many mistakes", "6": "speaks with pauses, some mistakes", "7 8": "speaks in order, uses the sentence starters", "9 10": "fluent, accurate, uses the technical words naturally" }],
      ],
    },
    {
      title: "Your sonnet · Writing",
      category: "Writing",
      section: "Sonnet",
      criteria: [
        ["Grammar & vocabulary", { "4 5": "many mistakes make the meaning unclear", "6": "some mistakes; simple, repeated words", "7 8": "few mistakes; precise, varied words", "9 10": "accurate; rich and well-chosen vocabulary" }],
        ["Completeness", { "4 5": "one or two senses; no figures; not a sonnet", "6": "some senses, few figures; form not complete", "7 8": "almost all senses with figures; 14 lines, rhyme scheme", "9 10": "all the senses, varied figures, form complete, a real twist" }],
        ["Coherence", { "4 5": "images are not explained or random", "6": "some images explained, in a general way", "7 8": "images explained with personal reasons", "9 10": "every image has a clear, personal story; the poem fits together" }],
        ["Originality", { "4 5": "mostly clichés", "6": "some clichés, some personal images", "7 8": "personal images, very few clichés", "9 10": "surprising images only this pupil could write" }],
      ],
    },
    {
      title: "Orwell · Oral test",
      category: "Speaking",
      section: "Orwell",
      criteria: [
        ["Content", { "10": "all the facts to know + details, linked with because / so", "9 8": "almost all the facts to know + some details", "7 6": "most of the facts to know, a few gaps", "5": "few facts, many gaps", "4": "can’t answer" }],
        ["Language", { "10": "past simple always right, rich vocabulary", "9 8": "a few mistakes", "7 6": "mistakes, but you understand", "5": "many mistakes", "4": "only single words" }],
        ["Fluency", { "10": "fluent and clear", "9 8": "some pauses", "7 6": "slow, needs some help", "5": "very slow, needs a lot of help", "4": "doesn’t answer" }],
      ],
    },
    {
      title: "Present simple · Conversation",
      category: "Speaking",
      section: "Present simple",
      criteria: [
        ["Grammar", { "10": "sempre corretto (do / does, -s, to be / have)", "9 8": "pochi errori", "7 6": "errori, ma si capisce", "5": "molti errori", "4": "solo parole isolate / parla in italiano" }],
        ["Content", { "10": "risponde a tutte le domande viola, con risposte complete e pertinenti", "9 8": "risponde a tutte, qualche informazione manca", "7 6": "risponde, ma in modo parziale o serve aiuto", "5": "risponde a poche domande, o con una parola", "4": "non risponde" }],
        ["Fluency", { "10": "scorrevole: amplia e argomenta ogni risposta (perché, esempi) senza che glielo si chieda", "9 8": "qualche pausa; amplia e argomenta quasi sempre", "7 6": "lenta; risposte brevi (1–2 frasi), risponde e basta, non argomenta; serve un po’ di aiuto; se risponde prima in italiano e poi traduce: 5–6", "5": "molto lenta, risposte di una parola, serve molto aiuto; se risponde prima in italiano e poi traduce: 5–6", "4": "quasi in silenzio" }],
      ],
    },
  ];

  // Un "modello" nello stesso formato di una verifica archiviata, così lo usa
  // buildTestFromTemplate() di app.js senza altro codice.
  function toTemplate(t) {
    const sections = () => [{
      name: t.section,
      weight: 1,
      max: 10,
      subsections: t.criteria.map(([name, bands]) => {
        const rubric = {};
        Object.entries(bands).forEach(([votes, text]) => votes.split(" ").forEach((v) => { rubric[v] = text; }));
        return { name, category: "", weight: 1, max: 10, rubric };
      }),
    }];
    return {
      title: t.title,
      subject: "",
      categories: [t.category],
      versions: [
        { id: "std", name: "Standard", sections: sections() },
        { id: "fac", name: "Facilitata", sections: sections() },
      ],
      facilitatedVersionId: "fac",
    };
  }

  const form = document.getElementById("newTestForm");
  const dialog = document.getElementById("newTestDialog");
  if (!form || !dialog) return;

  const wrap = document.createElement("div");
  wrap.className = "field textbook-test-picker";
  wrap.innerHTML = `<label for="textbookTestSelect">📚 Griglia dal Textbook <small>(opzionale)</small></label>
    <select id="textbookTestSelect"><option value="">— Nessuna —</option>${TEXTBOOK_TESTS.map((t, i) => `<option value="${i}">${t.title}</option>`).join("")}</select>`;
  form.querySelector("h3").after(wrap);
  const select = wrap.querySelector("select");

  select.addEventListener("change", () => {
    const t = TEXTBOOK_TESTS[select.value];
    _selectedArchivedTestTemplate = t ? toTemplate(t) : null;
    const archived = document.getElementById("archivedTestTemplateSelect");
    if (archived) archived.value = "";
    setDuplicateFromHint(null);
    document.getElementById("newTestNameInput").value = t ? t.title : "";
    document.getElementById("newTestCategoryInput").value = t ? t.category : "";
  });

  // Se si sceglie invece una verifica archiviata, o si chiude la finestra, il menu torna vuoto.
  form.addEventListener("change", (e) => {
    if (e.target.id === "archivedTestTemplateSelect") select.value = "";
  });
  form.addEventListener("click", (e) => {
    if (e.target.closest(".archived-test-row button")) select.value = "";
  });
  dialog.addEventListener("close", () => { select.value = ""; });
})();
